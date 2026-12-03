"""Live state before an act tool writes (contracts §5.10 step 4, §5.11, §5.12).

An act tool reads every item live, in ``$batch``es, after it claims the plan and
before any write. Each item is classified here, from the plan's stored ``EventRef``
and the live read, by the row of §5.10's table it falls in:

- ``gone``: dropped and reported (the event was deleted or cancelled meanwhile);
- ``already_done``: this plan's earlier run did it (the store says so);
- ``already_so``: live state already is what the plan would make it;
- ``changed``: something material changed since the plan was made. It refuses the
  **whole** plan (``refuse_changes``): the person approved a plan made from a
  state that no longer holds;
- ``proceed``.

The attendee set is compared on every event item, even when nobody is notified,
so an event planned with no attendees must still have none. ``route`` is then
recomputed from the same live reads (``plans.check_live_route``).

A live event is a plain dict the act tool builds from its read: ``etag``, ``start``
and ``end`` (``When``), ``organizer`` (an address), ``attendees`` (addresses),
``is_cancelled``, ``response``, ``own_calendar``, and for an update the fields its
``after`` names (``online``, ``recurrence_end``, ``location``).
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from typing import Any

from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import shapes

# §5.11: tidy's precondition is one listing of the source folder, not a GET per
# message: at most 2 pages of 1,000 ids.
MEMBERSHIP_TOP = 1000
MEMBERSHIP_PAGES = 2

ROWS = (
    "cancel",
    "delete",
    "skip",
    "update",
    "end_series",
    "schedule_update",
    "propose_time",
    "respond",
    "schedule_create",
)
_CANCEL_ROWS = frozenset({"cancel", "delete", "skip"})
_UPDATE_ROWS = frozenset({"update", "end_series", "schedule_update"})


@dataclass(frozen=True)
class Verdict:
    """One item's classification, and for ``changed`` what changed, in server words."""

    status: str
    what: tuple[str, ...] = ()


_PROCEED = Verdict("proceed")


def attendee_set(addresses: Iterable[Any]) -> frozenset[str]:
    """Attendees as a set of addresses, compared without case (a ``Who`` gives its address)."""
    found = set()
    for entry in addresses or ():
        address = entry.get("address") if isinstance(entry, Mapping) else entry
        if isinstance(address, str):
            found.add(address.strip().casefold())
    return frozenset(found)


def _instant(value: Any) -> Any:
    """What a ``When`` means: its UTC instant, or its date when all-day."""
    if isinstance(value, Mapping):
        return value.get("utc") or value.get("date")
    return value


def _time_changed(planned: Mapping[str, Any], live: Mapping[str, Any]) -> bool:
    return _instant(planned["start"]) != _instant(live.get("start")) or _instant(
        planned["end"]
    ) != _instant(live.get("end"))


def _organizer_changed(planned: Mapping[str, Any], live: Mapping[str, Any]) -> bool:
    mine = planned["organizer"]["address"].casefold()
    theirs = live.get("organizer")
    return not isinstance(theirs, str) or theirs.strip().casefold() != mine


def _material(planned: Mapping[str, Any], live: Mapping[str, Any]) -> list[str]:
    what = []
    if _time_changed(planned, live):
        what.append("the time changed")
    if _organizer_changed(planned, live):
        what.append("the organizer changed")
    return what


def _equals_after(after: Mapping[str, Any], live: Mapping[str, Any]) -> bool:
    """Whether live state already is what ``after`` would make it."""
    for key, value in after.items():
        if key in ("start", "end"):
            same = _instant(value) == _instant(live.get(key))
        elif key == "attendees":
            same = attendee_set(value) == attendee_set(live.get("attendees"))
        elif key in ("others_wrote", "agent_wrote"):
            wanted = (value.get("location") or "").strip().casefold()
            same = wanted == (live.get("location") or "").strip().casefold()
        else:
            same = value == live.get(key)
        if not same:
            return False
    return True


def classify_event(
    row: str,
    planned: Mapping[str, Any] | None,
    live: Mapping[str, Any] | None,
    *,
    after: Mapping[str, Any] | None = None,
    response: str | None = None,
    done_earlier: bool = False,
    marker_found: bool = False,
) -> Verdict:
    """Classify one event item by its row of §5.10's table.

    ``planned`` is the item's stored ``EventRef`` and ``live`` the event as read now
    (``None`` for a 404). ``after`` is an update's target state; ``response`` an
    attendee answer's planned response as Graph names it (``accepted``…);
    ``done_earlier`` what the store says this plan already did; ``marker_found``
    whether a created event already carries this plan's marker (§5.12).
    """
    if row not in ROWS:
        raise ValueError(f"unknown precondition row {row!r}")
    if row == "schedule_create":
        return Verdict("already_done") if marker_found else _PROCEED
    if done_earlier and row in ("propose_time", "respond"):
        return Verdict("already_done")
    if live is None:
        if row in _CANCEL_ROWS or row == "respond":
            return Verdict("gone")
        return Verdict("changed", ("it was deleted",))
    if live.get("is_cancelled") is True and (row in _CANCEL_ROWS or row == "respond"):
        return Verdict("gone")
    if planned is None:
        raise ValueError("this row compares against the planned event")
    what = []
    if attendee_set(planned["attendees"]) != attendee_set(live.get("attendees")):
        what.append("the attendees changed")
    stale = live.get("etag") != planned["etag"]
    if row in _UPDATE_ROWS:
        if not what and after is not None and _equals_after(after, live):
            return Verdict("already_so")
        if stale:
            what.append("it was edited")
    elif row == "propose_time":
        if _time_changed(planned, live):
            what.append("the time changed")
    elif row == "respond":
        if not what and response is not None and live.get("response") == response:
            return Verdict("already_so")
        if stale:
            what += _material(planned, live)
    elif stale:
        what += _material(planned, live)
    return Verdict("changed", tuple(what)) if what else _PROCEED


def refuse_changes(verdicts: Mapping[str, Verdict]) -> None:
    """Refuse the whole plan (``plan_changed``) if any item changed, naming up to 10."""
    changed = [(ref, v) for ref, v in verdicts.items() if v.status == "changed"]
    if not changed:
        return
    shown = "; ".join(f"{ref}: {', '.join(v.what) or 'it changed'}" for ref, v in changed[:10])
    if len(changed) > 10:
        shown += f"; and {len(changed) - 10} more"
    raise PlanRefusedError("plan_changed", changes=shown)


def classify_membership(
    planned: list[str], listed: Iterable[str], done: Iterable[int]
) -> dict[int, str]:
    """tidy's move, archive and delete (§5.11): each planned id, by index.

    ``already_done`` when the store says an earlier run of this plan did it;
    ``gone`` when the source folder's membership listing no longer holds it (the
    person refiled it: a blind move would undo their filing); else ``proceed``.
    """
    present = set(listed)
    earlier = set(done)
    return {
        index: "already_done" if index in earlier else "proceed" if ref in present else "gone"
        for index, ref in enumerate(planned)
    }


def if_match(etag: str) -> dict[str, str]:
    """The ``If-Match`` header a write sends with the etag it read (§5.11)."""
    return {"If-Match": shapes.check_etag(etag)}
