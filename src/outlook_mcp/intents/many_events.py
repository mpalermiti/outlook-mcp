"""What a plan over many calendar events shares (contracts §12.8, §12.10, §12.11):
``outlook_answer_invites`` and ``outlook_clear_time``.

**Planning.** Who the person has written to among the organizers (``written_to``), which
invitations are never answered in bulk (``held_back``), and what a plan leaves out, each
with its reason (``Left``): counted on the summary (``left_lines``) and listed in the
answer.

**Carrying out** (``run``). One item at a time, through change_meeting's pieces, so a
meeting is answered, cancelled or moved the same way whichever tool planned it:

1. Every item still to do is read in one ``$batch``, looked for on the default calendar,
   and held to §5.10's table. Anything material that changed refuses the whole plan, before
   any write; so does an event that calendar doesn't list any more.
2. Each item is its own write, marked in flight first. Once one has been written, the next
   is read again just before its own write, and one that changed meanwhile is reported
   ``failed`` and left alone: the plan's other writes take time. An answer also names the
   version just read, which Graph holds it to; a cancellation has only the read. One that
   has begun by then is left alone too: a plan can be approved after it starts.
3. An item that fails never stops or repeats another: each has its own result, and a write
   whose outcome Graph never gave is never sent again.
4. Accepting one occurrence of a series nobody has answered, or marking it tentative, turns
   the others tentative (``rest_of_series``). One of them this plan is to answer tentative
   still gets its own answer: what it reads as is this plan's doing, and no answer
   was sent for it. One that read as answered before this plan touched its series is the
   person's own answer, and is left.
"""

from __future__ import annotations

import hashlib
import json
from collections import Counter
from collections.abc import Awaitable, Callable, Iterable, Mapping
from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import TYPE_CHECKING, Any

import httpx

from outlook_mcp.calendar_resolver import still_on
from outlook_mcp.errors import GraphAPIError, PlanRefusedError
from outlook_mcp.intents import act, change_meeting, plans, private, rest_of_series, shapes
from outlook_mcp.intents.budget import BudgetExhausted
from outlook_mcp.intents.change_meeting import Live
from outlook_mcp.intents.draft_summary import (
    LETTERS_CHECKED,
    letters_to,
    packed,
    unknown_recipients,
)
from outlook_mcp.intents.envelope import (
    BLOCKING_WARNINGS,
    build_envelope,
    build_next,
    others_wrote,
    section,
    suggestion,
    utc,
)
from outlook_mcp.intents.people import SentTable, plain_address
from outlook_mcp.intents.resolver import Lookup, _sender_warnings
from outlook_mcp.intents.shapes import Field
from outlook_mcp.intents.transport import IntentGraph

if TYPE_CHECKING:
    from outlook_mcp.config import Config
    from outlook_mcp.intents.store import Claim, PlanStore

VIEW = "/me/calendarView"  # the primary calendar's, where invitations land
VIEW_PAGES = 2
EVENTS_MAX = plans.CALENDAR_MAX_EVENTS
SKIPPED_MAX = 50
EVENT_QUERY = {"$select": change_meeting.EVENT_SELECT}
NOT_ALL_READ = (
    f"This calendar holds more events than the first {VIEW_PAGES * 100} read, in start order: "
    "later ones are not in this plan."
)
BY_HAND = {
    "stranger_invite": (
        "From people you haven't written to, so an answer would tell them this address reads its "
        "mail. outlook_change_meeting answers one without telling them."
    ),
    "gone": (
        "Not on your calendar any more: cancelled, deleted, or already declined, since Outlook "
        "takes a declined invitation off."
    ),
    "series_unchecked": (
        "unless_clash can't check a series past what was read, and answering it answers every "
        "occurrence. Answer it without unless_clash, or pass the ids of its occurrences."
    ),
    "unreadable": "Graph didn't return what this plan needs to know. Try again, or use Outlook.",
}


# ── Reading ───────────────────────────────────────────────────────────────


def event_read(event_id: str) -> tuple[str, dict]:
    return change_meeting.event_path(event_id), EVENT_QUERY


def unique(rows: Iterable[dict]) -> list[dict]:
    """Each event once: a page that shifted while it was read can give one twice."""
    found: dict[str, dict] = {}
    for row in rows:
        if isinstance(row.get("id"), str):
            found.setdefault(row["id"], row)
    return list(found.values())


# ── Whose invitations may be answered (§2.5) ──────────────────────────────


def organizer_address(row: Mapping[str, Any]) -> str | None:
    """The organizer's whole address, in lower case, or ``None`` for one that isn't a plain
    address: never a name, and never folded into an address it only looks like."""
    holder = row.get("organizer")
    email = holder.get("emailAddress") if isinstance(holder, Mapping) else None
    return plain_address(email.get("address")) if isinstance(email, Mapping) else None


@dataclass(frozen=True)
class Known:
    """The organizers the person has written to (§2.5's act-side test)."""

    addresses: frozenset[str]
    # Those past the five searched for: strangers by the sent table alone.
    unsearched: list[str]
    table: SentTable


async def written_to(lookup: Lookup, rows: Iterable[Mapping[str, Any]]) -> Known:
    """Which of these events' organizers Sent Items holds a letter to: the sent table, then
    a search for each of the first five it doesn't hold, in sorted order. Past five, an
    organizer it doesn't hold is a stranger. Names, contacts and what was answered before
    never count, and neither does the person's own address."""
    table = await lookup.sent_table()
    wanted = {a for a in map(organizer_address, rows) if a is not None and a not in table.me}
    unknown = unknown_recipients(wanted, table)
    letters = await letters_to(lookup.graph, unknown[:LETTERS_CHECKED])
    return Known(
        addresses=frozenset(a for a in wanted if table.get(a) is not None or a in letters),
        unsearched=unknown[LETTERS_CHECKED:],
        table=table,
    )


async def never_written_to(lookup: Lookup, addresses: Iterable[str]) -> frozenset[str]:
    """Which of these people Sent Items holds no letter to, in lower case: the sent table,
    then a search for each of the first five it doesn't hold, as ``invitees.look_up``."""
    table = await lookup.sent_table()
    unknown = unknown_recipients({a.lower() for a in addresses}, table)
    unknown = [a for a in unknown if a not in table.me]
    letters = await letters_to(lookup.graph, unknown[:LETTERS_CHECKED])
    return frozenset(a for a in unknown if a not in letters)


def held_back(row: Mapping[str, Any], known: Known) -> str | None:
    """Why an invitation is never answered in bulk, or ``None``: a stranger's, or one whose
    organizer carries a blocking warning (the warning's own code)."""
    address = organizer_address(row)
    if address is None or address not in known.addresses:
        return "stranger_invite"
    name = row["organizer"]["emailAddress"].get("name")
    name = name if isinstance(name, str) else None
    codes = [w["code"] for w in _sender_warnings(address, name, known.table)]
    return next((code for code in codes if code in BLOCKING_WARNINGS), None)


# ── What a plan leaves out ────────────────────────────────────────────────


@dataclass
class Left:
    """What a plan leaves out, each once, with why."""

    entries: list[tuple[datetime, dict]] = field(default_factory=list)

    def add(
        self,
        ref: str,
        reason: str,
        row: Mapping[str, Any] | None = None,
        start: datetime | None = None,
        clashes_with: list[str] | None = None,
    ) -> None:
        entry: dict[str, Any] = {"ref": ref, "reason": reason}
        if start is not None:
            entry["start"] = utc(start)
        if clashes_with:
            entry["clashes_with"] = clashes_with
        if row is not None and (words := others_wrote(subject=row.get("subject"))):
            entry["others_wrote"] = words
        # One with no time that could be read goes last.
        last = datetime.max.replace(tzinfo=timezone.utc)
        self.entries.append((start or last, entry))

    def listed(self) -> list[dict]:
        """In start order."""
        return [entry for _, entry in sorted(self.entries, key=lambda pair: pair[0])]

    def counts(self) -> dict[str, int]:
        """Every one left out, by reason."""
        return dict(Counter(entry["reason"] for _, entry in self.entries))

    def skipped(self) -> list[dict]:
        """The plan's ``skipped`` (§5.1): the first 50."""
        return [{"ref": e["ref"], "reason": e["reason"]} for e in self.listed()[:SKIPPED_MAX]]


def left_lines(counts: Mapping[str, int], words: Mapping[str, str], what: str, room: int) -> list:
    """What was left out, in fixed words and order, in at most ``room`` lines (1 or 2). When
    they don't fit, one line counts them all: it never refuses a plan. Every blocking
    warning counts as ``warning``."""
    if not counts:
        return []
    grouped: Counter[str] = Counter()
    for reason, n in counts.items():
        grouped[reason if reason in words else "warning"] += n
    parts = [text.format(n=grouped[key]) for key, text in words.items() if grouped[key]]
    lines = packed("Left out: ", "Also left out: ", parts)
    if len(lines) <= room:
        return lines
    n = sum(counts.values())
    return [f"Left out: {n} {what}{'' if n == 1 else 's'}, listed in the answer"]


def counts_field(words: Mapping[str, str]) -> Field:
    """The check of a plan's ``left_out``: a count for each reason its lines have words for."""

    def check(value: object, where: str) -> None:
        if not isinstance(value, Mapping):
            raise ValueError(f"{where}: must be an object")
        for reason, n in value.items():
            if reason == "warning" or reason not in {*words, *BLOCKING_WARNINGS}:
                raise ValueError(f"{where}: {reason!r} is not a reason this leaves something out")
            if isinstance(n, bool) or not isinstance(n, int) or not 1 <= n <= 1000:
                raise ValueError(f"{where}.{reason}: must be a count")

    return Field(check)


def check_left(plan: Mapping[str, Any]) -> None:
    """``skipped`` is ``left_out``'s first 50, and nothing planned is also left out."""
    listed, counts = Counter(entry["reason"] for entry in plan["skipped"]), plan["left_out"]
    if any(n > counts.get(reason, 0) for reason, n in listed.items()):
        raise ValueError("skipped is a part of left_out")
    if len(plan["skipped"]) != min(SKIPPED_MAX, sum(counts.values())):
        raise ValueError("skipped lists what left_out counts, up to 50")
    planned = [item["event"]["id"] for item in plan["items"]]
    if len(set(planned)) != len(planned) or set(planned) & {e["ref"] for e in plan["skipped"]}:
        raise ValueError("an event is planned once, and not left out too")


# ── The answer ────────────────────────────────────────────────────────────


def answered(
    *,
    tool: str,
    plan: Mapping[str, Any] | None,
    nothing: str,
    section_name: str,
    rows: list[dict],
    left: Left,
    understood: dict,
    config: Config,
    plan_store: PlanStore,
    moment: datetime,
    requests: int,
    loaded_tools: frozenset[str],
) -> dict:
    """The plan tool's answer: the plan stored, or blocked (§5.8), or nothing to do. Each
    item is listed once, under the number ``skip`` takes, so the plan shown leaves out its
    ``items`` and ``skipped``, as undo's does."""
    shown = stored_id = None
    offers: list[dict] = []
    if plan is None:
        outcome, understood["why"] = "nothing_to_do", nothing
    else:
        blocked = plans.blocked_for(config, plan)
        if blocked is not None:
            outcome, shown = "blocked", plans.review_only(plan, blocked)
        else:
            outcome, shown, stored_id = "planned", plan_store.issue(plan), plan["plan_id"]
            args = {"plan_id": stored_id}
            # Each act tool named as written, so the hint scan reads it.
            if plan["route"] == plans.FAR_REACHING:
                offers = [suggestion("carry_out", "outlook_carry_out_far_reaching", args)]
            else:
                offers = [suggestion("carry_out", "outlook_carry_out", args)]
        shown = {k: v for k, v in shown.items() if k not in ("items", "skipped")}
    listed = left.listed()
    if listed:
        understood["left_out"] = left.counts()
    if by_hand := {r: BY_HAND[r] for r in understood.get("left_out", {}) if r in BY_HAND}:
        understood["by_hand"] = by_hand
    env = build_envelope(
        tool=tool,
        outcome=outcome,
        as_of=moment,
        understood=understood,
        sections=[
            section(section_name, rows, cap=EVENTS_MAX),
            section("skipped", listed, cap=SKIPPED_MAX),
        ],
        failed_sections=[],
        graph_requests=requests,
        next=build_next(offers, loaded_tools),
    )
    return {**env, "plan": shown, "plan_id": stored_id}


# ── Carrying it out, one item at a time ───────────────────────────────────

NOT_READ = "It couldn't be read again before its write, so it was left alone."
# An invitation that reads 404: a declined one leaves the calendar, as a cancelled one does.
NOT_ON_CALENDAR = (
    "No longer on your calendar: cancelled, deleted, or already declined. Nothing was sent now."
)
BEGUN = "It had begun by the time its turn came, so it was left alone. Nothing was sent for it."
SERIES_BEGUN = (
    "Its next occurrence had begun by the time its turn came, so it was left alone. Nothing was "
    "sent for it. Plan it again to answer the rest."
)
CHANGED_SINCE = "It changed while the others were being done, so it was left alone ({what})."
# Kept as what an item read as (``Claim.saw``) when that was already as planned.
BY_HAND_ALREADY = "already_so"
# What an item ends as before any write: its status, code and message.
Held = Mapping[int, tuple[str, str, str]]


def one_change(
    event: Mapping[str, Any],
    role: str,
    action: str,
    notify: list[str],
    *,
    send_response: bool,
    note: str | None,
    move_to: Mapping[str, Any] | None = None,
    starts: Mapping[str, Any] | None = None,
) -> dict:
    """One item as change_meeting's plan holds it, for its ``settle`` and ``write_item``.
    ``starts`` is when it starts for the person, when that isn't the event's own start: a
    series' next occurrence."""
    series = event["type"] == "seriesMaster"
    return {
        "event": event,
        "scope": change_meeting.SERIES if series else change_meeting.OCCURRENCE,
        "role": role,
        "action": action,
        "before": {"start": event["start"], "end": event["end"]} if move_to else {},
        "after": dict(move_to or {}),
        "attendees_added": [],
        "attendees_removed": [],
        "notify": notify,
        "send_response": send_response,
        "agent_wrote": {"note": note, "title": None},
        "proposed": None,
        "starts": (starts or event["start"])["utc"],
    }


def _series(item: Mapping[str, Any]) -> str:
    """The series an item is one of, or its own id."""
    return item["event"]["series_master_id"] or item["event"]["id"]


def _digest(live: Live) -> str:
    """All an event read as but its version, as a digest."""
    content = {k: v for k, v in (live.body or {}).items() if not k.startswith("@odata.")}
    return hashlib.sha256(json.dumps(content, sort_keys=True).encode()).hexdigest()


def _as_read_first(item: Mapping[str, Any], first: str | None, again: Live) -> Mapping[str, Any]:
    """``item`` with its event's version now, when only the version moved since this plan
    first read it (``first``, its digest then): Outlook may give a series' occurrences a new
    one when another of them is moved, which this plan did. Anything else in it that moved
    keeps the old version, which refuses the change; so does one never read as planned."""
    version = private.etag((again.body or {}).get("@odata.etag"))
    if version is None or first != _digest(again):
        return item
    return {**item, "event": {**item["event"], "etag": version}}


async def _read_now(graph: IntentGraph, items: list[Mapping[str, Any]]) -> list[Live | None]:
    """Each item's event as it is now, and whether the default calendar, where it was
    planned from, still lists it (``still_on``): all of them together. ``None`` for one
    that couldn't be read. A calendar that couldn't be read is raised: whose events these
    are is never guessed."""
    replies = await graph.get_many([event_read(item["event"]["id"]) for item in items])
    there = [reply for reply in replies if not isinstance(reply, GraphAPIError)]
    own = iter(await still_on(graph, [(row, None) for row in there]))
    found: list[Live | None] = []
    for reply in replies:
        if isinstance(reply, GraphAPIError):
            found.append(Live(None, True) if reply.status_code == 404 else None)
        else:
            found.append(Live(reply, next(own)))
    return found


def _turned(claim: Claim, index: int, item: Mapping[str, Any], changed_series: set[str]) -> bool:
    """Whether this plan is why an item could read as answered as asked: it answered another
    occurrence of the series (``changed_series``), which turns the rest tentative, and this
    one didn't read so before that. A plan gives one answer, so the other's was this one's.
    A series answered before the plan counts too: what an answer does there isn't measured,
    and writing an answer that was approved is safer than dropping it."""
    return (
        item["action"] == rest_of_series.TURNED
        and _series(item) in changed_series
        and claim.seen(index) != BY_HAND_ALREADY
    )


def _settle(
    claim: Claim, index: int, item: Mapping[str, Any], live: Live, changed_series: set[str]
) -> dict | None:
    """``change_meeting.settle``, saying of an invitation that is gone what that can mean,
    and not taking this plan's own doing for an answer the person gave (``_turned``)."""
    turned = _turned(claim, index, item, changed_series)
    settled = change_meeting.settle(claim, index, item, live, turned)
    if settled is not None and settled["status"] == "already_so":
        claim.saw(index, BY_HAND_ALREADY)
    if settled is not None and live.body is None and item["role"] == "attendee":
        return act.item_result_for(claim, index, "gone", settled["code"], NOT_ON_CALENDAR)
    return settled


async def run(
    graph: IntentGraph,
    claim: Claim,
    deadline: plans.ActDeadline,
    changes: list[dict],
    *,
    order: Callable[[int], Any] = lambda index: index,
    hold: Callable[[IntentGraph, list[int]], Awaitable[Held]] | None = None,
) -> list[dict]:
    """Carry out a plan's items, each as ``one_change`` gives it, in ``order``: one
    ``ItemResult`` an item, in the plan's order. ``hold`` is asked once, after every item
    was read and before any write, which must not go ahead after all."""
    results: dict[int, dict] = {}
    changes = list(changes)

    def result(index: int, status: str, code: str | None = None, message: str | None = None):
        results[index] = act.item_result_for(claim, index, status, code, message)

    # The series one of whose occurrences this plan changed, or may have.
    changed_series: set[str] = set()
    for index, earlier in claim.earlier().items():
        if earlier in ("already_done", "unknown_outcome"):
            changed_series.add(_series(changes[index]))
        if earlier == "unknown_outcome":
            # An earlier call was cut short during its write: never sent again.
            results[index] = change_meeting.outcome_unknown(claim, index, changes[index])
        else:
            result(index, earlier)
    for index in claim.skip:
        if index not in results:
            result(index, "skipped_by_request")
    todo = claim.todo()
    # What nothing will be written to, for the route's live check.
    untouched = dict.fromkeys(range(len(changes)))
    ready: dict[int, Live] = {}
    changed: list[str] = []
    reads = await _read_now(graph, [changes[index] for index in todo])
    for index, live in zip(todo, reads, strict=True):
        if live is None:
            result(index, "not_attempted", "not_read", NOT_READ)
            continue
        if _series(changes[index]) in changed_series:
            changes[index] = _as_read_first(changes[index], claim.seen(index), live)
        try:
            settled = _settle(claim, index, changes[index], live, changed_series)
        except PlanRefusedError as refusal:
            changed.append(str(refusal.fields["changes"]))
            continue
        if settled is not None:
            results[index] = settled
        else:
            ready[index] = live
            claim.saw(index, _digest(live))
    if changed:
        more = f"; and {len(changed) - 10} more" if len(changed) > 10 else ""
        raise PlanRefusedError("plan_changed", changes="; ".join(changed[:10]) + more)
    facts = {index: change_meeting.facts_of(live) for index, live in ready.items()}
    claim.check_live_route({**untouched, **facts})
    if hold is not None and ready:
        for index, (status, code, message) in (await hold(graph, sorted(ready))).items():
            del ready[index]
            result(index, status, code, message)

    wrote = False
    for index in sorted(ready, key=order):
        live, item = ready[index], changes[index]
        if wrote and deadline.may_start():
            # The writes before this one took time: hold it to what was approved again.
            try:
                (again,) = await _read_now(graph, [item])
            except BudgetExhausted:
                results[index] = act.out_of_requests(claim, index)
                continue
            except (GraphAPIError, httpx.HTTPError):
                again = None
            if again is None:
                result(index, "not_attempted", "not_read", NOT_READ)
                continue
            if _series(item) in changed_series:
                item = _as_read_first(item, claim.seen(index), again)
            try:
                settled = _settle(claim, index, item, again, changed_series)
                claim.check_live_route({**untouched, index: change_meeting.facts_of(again)})
            except PlanRefusedError as refusal:
                what = CHANGED_SINCE.format(what=refusal.fields["changes"])
                result(index, "failed", "changed_since", what)
                continue
            if settled is not None:
                results[index] = settled
                continue
            live = again
        if not deadline.may_start():
            result(index, "not_attempted", "deadline")
            continue
        if shapes.check_utc(item["starts"]) <= claim.now():
            # Planned while it was still ahead: now there are people in it.
            begun = SERIES_BEGUN if item["event"]["type"] == "seriesMaster" else BEGUN
            result(index, "failed", "begun", begun)
            continue
        results[index], _ = await change_meeting.write_item(graph, claim, index, item, live)
        wrote = True
        if results[index]["status"] in ("done", "unknown_outcome"):
            changed_series.add(_series(item))
    return [results[index] for index in range(len(changes))]
