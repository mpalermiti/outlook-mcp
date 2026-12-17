"""What answering one occurrence does to the rest of its series (contracts §12.10).

Measured on Outlook.com, 2026-12-16 (evals probes p64 and p65, and
``test_live_intent_answer_times.py``), in a series nobody has answered, with answers that
told no one:

- ``accept``, or a tentative answer, for one occurrence turns the series itself and every
  other occurrence tentative. They stay on the calendar, and the organizer sees no answer.
- ``decline`` takes that one occurrence off the calendar, and changes no other.

So a plan that would do the first says so before anyone approves it (``lines``), and the
runner doesn't take what it did itself for an answer the person gave (``many_events.run``).
Whether a series is unanswered is read from its master (``read``) and kept with each
occurrence answered (``KEY``); one that couldn't be read is said to be so: "may mark".

``answer_invites``, ``clear_time`` and ``change_meeting`` share this.
"""

from __future__ import annotations

from collections.abc import Awaitable, Callable, Iterable, Mapping
from typing import Any
from urllib.parse import quote

from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents.shapes import Field

ONE_OF_A_SERIES = ("occurrence", "exception")
# The answers to one occurrence that reach the others, and what the others then read as.
_REACHING = ("accept", "tentative", "propose_time")
TURNED = "tentative"

# On a plan's item: whether anyone had answered its series when the plan was made.
KEY = "series_response"
UNANSWERED, ANSWERED, UNREAD = "unanswered", "answered", "unread"
_READS_AS = {
    "none": UNANSWERED,
    "notResponded": UNANSWERED,
    "accepted": ANSWERED,
    "tentativelyAccepted": ANSWERED,
    "declined": ANSWERED,
}

GetMany = Callable[..., Awaitable[list[Any]]]  # ``IntentGraph.get_many``, or the same


def reaches(action: object, kind: object) -> bool:
    """Whether this answer to an event of this type can change the rest of its series."""
    return action in _REACHING and kind in ONE_OF_A_SERIES


async def read(get_many: GetMany, rows: Iterable[Mapping[str, Any]], most: int) -> dict[str, str]:
    """Whether anyone has answered the series each occurrence is of, by the series' id. Each
    series is read once, all of them in one request; past the first ``most``, and where
    Graph doesn't say, it is ``unread``. No id is handed out from these reads, so they are
    never made again for the id family (``ids=False``)."""
    masters = [row.get("seriesMasterId") for row in rows if row.get("type") in ONE_OF_A_SERIES]
    masters = [master for master in dict.fromkeys(masters) if master]
    found = dict.fromkeys(masters, UNREAD)
    asked = masters[: max(most, 0)]
    if not asked:
        return found
    query = {"$select": "responseStatus"}
    reads = [(f"/me/events/{quote(master, safe='')}", query) for master in asked]
    for master, reply in zip(asked, await get_many(reads, ids=False), strict=True):
        if not isinstance(reply, GraphAPIError):
            response = (reply.get("responseStatus") or {}).get("response")
            found[master] = _READS_AS.get(response, UNREAD)
    return found


def _by_series(items: Iterable[Mapping[str, Any]]) -> dict[str, set[str]]:
    """What the plan holds of each series it answers an occurrence of."""
    found: dict[str, set[str]] = {}
    for item in items:
        if KEY in item:
            event = item["event"]
            found.setdefault(event["series_master_id"] or event["id"], set()).add(item[KEY])
    return found


def lines(items: Iterable[Mapping[str, Any]]) -> list[str]:
    """The summary's line for what these answers do beyond the events they name, or none.
    It counts series; "1 or 2" when one of two couldn't be read."""
    held = list(_by_series(items).values())
    sure = sum(UNANSWERED in answers for answers in held)
    most = sure + sum(UNREAD in answers for answers in held)
    if not most:
        return []
    if most == 1:
        rest = "the series"
    elif sure in (0, most):
        rest = f"{most} series"
    else:
        rest = f"{sure} {'or' if most == sure + 1 else 'to'} {most} series"
    return [f"Outlook {'marks' if sure else 'may mark'} the rest of {rest} tentative"]


def check(items: Iterable[Mapping[str, Any]]) -> None:
    """Every occurrence answered so that it reaches the others says what its series read as,
    nothing else does, and one series has one answer. ``ValueError`` otherwise."""
    items = list(items)
    for item in items:
        action = item.get("action", item.get("answer"))
        if (KEY in item) is not reaches(action, item["event"]["type"]):
            raise ValueError("an occurrence accepted or tentative says what its series read as")
    if any(len(answers) > 1 for answers in _by_series(items).values()):
        raise ValueError("a series is answered or it is not")


def _known(value: object, where: str) -> None:
    if value not in (UNANSWERED, ANSWERED, UNREAD):
        raise ValueError(f"{where}: must be {UNANSWERED}, {ANSWERED} or {UNREAD}")


FIELDS = {KEY: Field(_known)}
