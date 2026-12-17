"""``outlook_change_meeting``: plan a change to one meeting or event (contracts §5.4
change_meeting, §12.9).

A plan tool. It reads, builds a plan, stores it and writes nothing. The person approves
the plan's ``says`` lines, and an act tool carries out exactly the stored plan
(``run_change_meeting``, below).

**What a plan does.** One action on one event, named by its id:

- **an event they organize:** ``update`` (a new time, title or place, people added or
  removed), ``cancel``, ``skip`` (one occurrence), ``end_series``. ``cancel`` on an event
  with nobody on it is planned as ``delete``, and on one occurrence as ``skip``;
- **a meeting they're invited to:** ``accept``, ``decline``, ``tentative`` (with or
  without telling the organizer), ``propose_time`` (a tentative answer with a new time).

Who organizes it is read from the event, never taken from the agent, and the other
role's actions are refused. ``scope: series`` acts on the series master.

**Who it reaches.** Outlook emails everyone on a meeting that its organizer changes or
cancels, and the organizer of one that is answered. The plan says how many, counting
everyone who could be emailed, also when only people change: the count is never too low.
Such a plan routes ``far_reaching`` (§5.2), needs ``mail_send``, and
``outlook_carry_out_far_reaching`` carries it out; one that emails nobody is
``outlook_carry_out``'s. With ``mail_send`` withheld an answer is planned without telling
the organizer (D5), and everything else that emails comes back ``blocked``.

**A stranger's invitation** (§2.5's act-side test: no letter to the organizer's address in
Sent Items, whatever was answered before) is only ever answered without telling them.

**What this version refuses,** because it can't say or do it faithfully: a cancelled or
all-day event; one on a calendar that isn't the user's own; a new time for a whole
series; ending a series with edited or deleted occurrences, which Outlook restores when a
series' range changes (measured live, ``calendar_write``); and adding or removing people
on such a series, which nobody has measured.

**Ending a series.** ``end_after`` is a date in the plan's zone, the one the summary shows
times in. Graph reads a series' last date in the series' own zone, so the plan holds both:
the person's (``last_day``), and the one that keeps exactly the same occurrences there
(``recurrence_end``, ``_end_date``).

**Carrying it out.** The event and its calendar are read again and held to §5.10's table;
anything material that changed refuses the plan. Then one write: a PATCH with
``If-Match``, or a POST or DELETE, which take no precondition (§5.11). A write whose
outcome Graph didn't give is never sent again. The pieces (``read_live``, ``facts_of``,
``settle``, ``write_item``) each take one item, so a plan of several can use them.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from typing import TYPE_CHECKING, Any
from urllib.parse import quote
from zoneinfo import ZoneInfo

from outlook_mcp.calendar_resolver import event_calendars, still_on
from outlook_mcp.errors import GraphAPIError, PlanRefusedError
from outlook_mcp.intents import (
    act,
    budget,
    invitees,
    plans,
    preconditions,
    private,
    receipts,
    rest_of_series,
    shapes,
)
from outlook_mcp.intents import schedule as events
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.draft_summary import Unshowable, letters_to, packed
from outlook_mcp.intents.envelope import (
    OTHERS_WROTE_CAPS,
    build_envelope,
    build_next,
    others_wrote,
    section,
    suggestion,
)
from outlook_mcp.intents.people import plain_address
from outlook_mcp.intents.resolver import Lookup
from outlook_mcp.intents.rest_of_series import ONE_OF_A_SERIES
from outlook_mcp.intents.says import PROMPT_WIDTH, SAYS_MAX_LINES, cleaned, display_width, slot_line
from outlook_mcp.intents.shapes import Field
from outlook_mcp.intents.transport import IntentGraph, counted
from outlook_mcp.permissions import mail_send_withheld
from outlook_mcp.validation import has_control_characters, validate_graph_id

if TYPE_CHECKING:
    from outlook_mcp.config import Config
    from outlook_mcp.intents.store import Claim, PlanStore

TOOL = "outlook_change_meeting"
ORGANIZER_DO = ("update", "cancel", "skip", "end_series")
ATTENDEE_DO = ("accept", "decline", "tentative", "propose_time")
DO = ORGANIZER_DO + ATTENDEE_DO
OCCURRENCE, SERIES = "occurrence", "series"
NOTE_MAX = shapes.AGENT_WROTE_CAPS["note"]
EVENT_SELECT = f"{events.EVENT_SELECT},responseStatus,allowNewTimeProposals,recurrence"
# A series master's edited and deleted occurrences, which a plain read leaves out. The
# edited ones come with the fields asked for here, their attendees included.
SERIES_SELECT = f"{EVENT_SELECT},cancelledOccurrences,exceptionOccurrences"
# How far past a series' new last date to look for an occurrence it would lose. Graph
# takes a range of at most 1,825 days.
LATER_DAYS = 1_800
# How far from the last day an occurrence can fall on another date in another zone.
NEAR = timedelta(days=2)
PROPOSALS_OFF = "no_new_time_proposals"

# What each answer reads as in Graph's `responseStatus`.
RESPONSE = {"accept": "accepted", "decline": "declined", "tentative": "tentativelyAccepted"}
_ANSWER_PATH = {
    "accept": "accept",
    "decline": "decline",
    "tentative": "tentativelyAccept",
    "propose_time": "tentativelyAccept",
}
# Which `do` takes each argument.
_TAKEN_BY = {
    "start": ("update", "propose_time"),
    "end": ("update", "propose_time"),
    "length": ("update", "propose_time"),
    "title": ("update",),
    "place": ("update",),
    "add": ("update",),
    "remove": ("update",),
    "end_after": ("end_series",),
    "note": ("cancel", "skip", *ATTENDEE_DO),
}


# ── Refusals ──────────────────────────────────────────────────────────────

NOT_AN_ID = 'Pass the event\'s id: outlook_find(kind="event") finds it.'
NO_SUCH_EVENT = (
    "No event has that id: it may have been deleted. "
    'outlook_find(kind="event") finds the ones there are.'
)
NOT_YOURS = (
    "This event is on a calendar someone else owns, or that can't be told to be the user's. "
    "Change it in Outlook."
)
NO_NOTE = (
    "Outlook sends no note with {do}: a note goes only with cancel, skip, an answer or "
    "propose_time. Leave it out."
)
NOTE_NEEDS_A_RESPONSE = (
    "Only a response carries a note, and this answer isn't told to the organizer. Leave out note."
)
NOTE_WITHHELD = (
    "allow_categories withholds mail_send, so this answer can't be told to the organizer, and "
    "only a response carries a note. Leave out note, or answer in Outlook."
)
NOTE_FOR_NOBODY = "Nobody else is on this event, so no one would get a note. Leave it out."
STRANGER = (
    "You haven't written to this organizer: answering tells them this address reads its mail. "
    "Answer without telling them (tell_organizer: false), or in Outlook."
)
STRANGER_PROPOSAL = (
    "You haven't written to this organizer: proposing a time tells them this address reads its "
    "mail. Do it in Outlook, or answer without telling them (accept, decline or tentative with "
    "tell_organizer: false)."
)
SERIES_TIME = (
    "This version doesn't move a whole series: move one occurrence (scope: occurrence), or "
    "change the series' time in Outlook. Its title, place and people can be changed here."
)
EDITED_OCCURRENCES = (
    "This series has {n} edited or deleted occurrence{s}, and Outlook puts every one back as it "
    "was when a series' last date changes. End it in Outlook, or cancel the whole series."
)
PEOPLE_AND_EDITS = (
    "This series has {n} edited or deleted occurrence{s}, and whether Outlook keeps them when "
    "the people on the series change isn't known. Add or remove people in Outlook."
)
SERIES_ZONE = (
    "This series' own time zone can't be matched to yours, so this plan can't say which "
    "occurrences would stay. End the series in Outlook."
)
OTHERS_ON_AN_OCCURRENCE = (
    "An edited occurrence of this series has people the rest doesn't, so this plan can't say "
    "everyone it would email. Change the series in Outlook."
)
_OCCURRENCES_UNREAD = (
    "Graph returned the series without its edited and deleted occurrences, so nothing was "
    "planned. Try again, or change it in Outlook."
)
_TOO_MANY_LINES = (
    "This plan needs more lines than one approval shows, and a summary never hides what a plan does"
)
CHANGE_LESS = (
    f"{_TOO_MANY_LINES}. Change fewer things at once: the time, title and place in one plan, "
    "the people in another. If the people alone are too many, change fewer at once."
)
# A proposal reaches a ninth line only with a note, for one day of an unanswered series.
NOTE_LESS = f"{_TOO_MANY_LINES}. Leave out the note: the proposal fits without it."
CANT_NAME = (
    "This plan can't name everyone it would add, remove or answer ({reason}), so nothing was "
    "planned. Do it in Outlook."
)
UNRECORDABLE = (
    "What this change replaces can't be kept in an undo receipt, so the event was not changed. "
    "Change it in Outlook."
)
GONE = "Already cancelled or deleted: nothing was sent."
NO_VERSION = "Graph gave this event without its version, so nothing was sent. Try again."


# ── Typed input (§3, §12.9) ───────────────────────────────────────────────


@dataclass(frozen=True)
class Asked:
    """The call's arguments, checked before any request."""

    event_id: str
    do: str
    scope: str
    start: datetime | None
    end: datetime | None
    length: timedelta | None
    title: str | None
    # Why the summary can't show `title`, kept until the event is read: it may be the
    # event's own title, which isn't renamed (schedule's round 2, N2).
    title_held: ValueError | None
    place: str | None
    add: list[str]
    remove: list[str]
    end_after: date | None
    note: str | None
    tell: bool


def note_of(note: object) -> str | None:
    if note is None:
        return None
    if not isinstance(note, str):
        raise ValueError("note must be text.")
    text = note.strip()
    if len(text) > NOTE_MAX:
        raise ValueError(f"note is {len(text):,} characters; at most {NOTE_MAX:,}.")
    if has_control_characters(text.replace("\r", "").replace("\n", "").replace("\t", "")):
        raise ValueError("note must not hold control characters.")
    return text or None


def _last_date(value: object, zone: str, now: datetime) -> date:
    if not private.is_date_only(value):
        raise ValueError("end_after is the series' last date: 2026-12-19.")
    try:
        day = date.fromisoformat(str(value).strip())
    except ValueError:
        raise ValueError(f"end_after: {value} is not a real date.") from None
    if day < now.astimezone(ZoneInfo(zone)).date():
        raise ValueError("end_after is before today.")
    return day


def _ask(now: datetime, zone: str, *, meeting: object, do: str, scope: str, **given: Any) -> Asked:
    """Every argument checked as far as it can be without the event."""
    if do not in DO:
        raise ValueError(f"do is one of: {', '.join(DO)}.")
    if scope not in (OCCURRENCE, SERIES):
        raise ValueError("scope is occurrence or series.")
    try:
        event_id = validate_graph_id(meeting.strip() if isinstance(meeting, str) else "")
    except ValueError:
        raise ValueError(NOT_AN_ID) from None
    for name, takers in _TAKEN_BY.items():
        if given[name] in (None, []) or do in takers:
            continue
        if name == "note":
            raise ValueError(NO_NOTE.format(do=do))
        raise ValueError(f"{name} goes with do: {' or '.join(takers)}, not {do}.")
    if do == "end_series":
        scope = SERIES  # it has no other
        if given["end_after"] is None:
            raise ValueError("end_series needs end_after, the series' last date: 2026-12-19.")
    if scope == SERIES:
        if do == "skip":
            raise ValueError("skip takes one occurrence: leave out scope, or cancel the series.")
        if do == "propose_time":
            raise ValueError("A new time is proposed for one occurrence: leave out scope.")
        if any(given[name] is not None for name in ("start", "end", "length")):
            raise ValueError(SERIES_TIME)
    if given["end"] is not None and given["length"] is not None:
        raise ValueError("Pass end (a time) or length (45m, 2h), not both.")
    if do == "propose_time" and given["start"] is None:
        raise ValueError("propose_time needs start, the new time.")
    if given["tell"] is not True:
        if do in ORGANIZER_DO:
            raise ValueError(
                "tell_organizer is for an answer to someone else's meeting: Outlook emails the "
                "attendees of a meeting its organizer changes."
            )
        if do == "propose_time":
            raise ValueError("A proposal is sent to the organizer: leave out tell_organizer.")
    note = note_of(given["note"])
    if note is not None and given["tell"] is not True:
        raise ValueError(NOTE_NEEDS_A_RESPONSE)
    title = held = None
    if given["title"] is not None:
        typed = private.one_line(given["title"], "title", events.TITLE_MAX)
        try:
            title = events.as_shown(typed, "title")
        except ValueError as error:
            title, held = cleaned(typed), error
    add = invitees.parse(given["add"], "add")
    remove = invitees.parse(given["remove"], "remove")
    if both := sorted(set(add) & set(remove)):
        raise ValueError(f"{both[0]} is in add and in remove: which is it?")
    start, end, place = given["start"], given["end"], given["place"]
    asked = Asked(
        event_id=event_id,
        do=do,
        scope=scope,
        start=None if start is None else events.instant(start, "start", zone, now),
        end=None if end is None else events.instant(end, "end", zone, now),
        length=None if given["length"] is None else events.length_of(given["length"]),
        title=title,
        title_held=held,
        place=None
        if place is None
        else events.as_shown(private.one_line(place, "place", events.PLACE_MAX), "place"),
        add=add,
        remove=remove,
        end_after=None if given["end_after"] is None else _last_date(given["end_after"], zone, now),
        note=note,
        tell=given["tell"] is True,
    )
    if do == "update" and not any(
        (asked.start, asked.end, asked.length, asked.title is not None, asked.place, add, remove)
    ):
        raise ValueError("Say what to change: start, end or length, title, place, add or remove.")
    return asked


def _new_span(asked: Asked, event: Mapping[str, Any]) -> tuple[datetime, datetime] | None:
    """The time asked for, what wasn't given taken from the event: a start alone keeps
    its length. ``None`` when no time was asked for, or it is the time the event has."""
    if asked.start is None and asked.end is None and asked.length is None:
        return None
    was = shapes.check_utc(event["start"]["utc"]), shapes.check_utc(event["end"]["utc"])
    start = asked.start or was[0]
    end = asked.end or start + (asked.length or was[1] - was[0])
    if not start < end:
        raise ValueError("end must be after start.")
    if end - start > events.SPAN_MAX:
        raise ValueError("An event lasts at most 14 days.")
    return None if (start, end) == was else (start, end)


# ── Reading the event ─────────────────────────────────────────────────────


def event_path(event_id: str) -> str:
    return f"/me/events/{quote(event_id, safe='')}"


def _select(scope: str, organizes: bool) -> str:
    return SERIES_SELECT if organizes and scope == SERIES else EVENT_SELECT


async def _read(graph: IntentGraph, event_id: str, select: str) -> dict:
    """One event. An id that is no event's, or no id at all, says where to find one."""
    try:
        body = await graph.get(event_path(event_id), {"$select": select})
    except GraphAPIError as error:
        if error.status_code == 404:
            raise ValueError(NO_SUCH_EVENT) from None
        if error.status_code == 400 and error.error_code == events.ID_MALFORMED:
            raise ValueError(NOT_AN_ID) from None
        raise
    if not isinstance(body, Mapping) or not isinstance(body.get("id"), str) or "value" in body:
        raise ValueError(NOT_AN_ID)  # a word that names a route, such as "delta"
    return dict(body)


def _refuse_unchangeable(row: Mapping[str, Any]) -> None:
    if row.get("isCancelled") is True:
        raise ValueError("This meeting was cancelled: there is nothing to change or answer.")
    if row.get("isAllDay") is True:
        raise ValueError("This event lasts all day, which this version doesn't change or answer.")


def _refuse_wrong_role(do: str, row: Mapping[str, Any], account: str) -> None:
    """The other role's actions are refused, saying who organizes the event."""
    organizes = row.get("isOrganizer") is True
    if organizes and do in ATTENDEE_DO:
        raise ValueError(
            f"You organize this event, so there is nothing to answer ({do}): do is "
            f"{', '.join(ORGANIZER_DO)}."
        )
    if not organizes and do in ORGANIZER_DO:
        host = events.organizer_of(row, account)["address"]
        raise ValueError(
            f"{host} organizes this meeting, so only they can {do.replace('_', ' ')} it: do is "
            f"{', '.join(ATTENDEE_DO)}."
        )


def _refuse_wrong_scope(asked: Asked, row: Mapping[str, Any]) -> None:
    kind = row.get("type")
    if asked.scope == SERIES and kind not in (*ONE_OF_A_SERIES, "seriesMaster"):
        raise ValueError("This event doesn't repeat: leave out scope, or cancel it.")
    if asked.scope == OCCURRENCE and kind == "seriesMaster":
        raise ValueError(
            "That id is the whole series'. Pass one occurrence's id (outlook_agenda gives them), "
            "or scope: series to act on every occurrence."
        )
    if asked.do == "skip" and kind not in ONE_OF_A_SERIES:
        raise ValueError("This event doesn't repeat, so there is no occurrence to skip: cancel it.")


def _edited(master: Mapping[str, Any]) -> list[Mapping[str, Any]]:
    """A series' edited occurrences; refuses a read that left them, or the deleted ones,
    out: they can't be told to be none (``calendar_write``'s rule)."""
    edited, deleted = master.get("exceptionOccurrences"), master.get("cancelledOccurrences")
    if not isinstance(edited, list) or not isinstance(deleted, list):
        raise ValueError(_OCCURRENCES_UNREAD)
    return [row if isinstance(row, Mapping) else {} for row in edited]


def _lost(master: Mapping[str, Any]) -> int:
    """How many edited and deleted occurrences a series has."""
    return len(_edited(master)) + len(master["cancelledOccurrences"])


def _others_on_an_occurrence(master: Mapping[str, Any]) -> bool:
    """Whether an edited occurrence has an attendee the series doesn't, or one that can't
    be read: a change to the series could email someone the plan doesn't count."""
    there = preconditions.attendee_set(events.attendee_addresses(master))
    return any(
        not preconditions.attendee_set(events.attendee_addresses(row)) <= there
        for row in _edited(master)
    )


def _recurrence_end(row: Mapping[str, Any]) -> str | None:
    """The last date a series' range gives, or ``None`` (no end, or a count)."""
    span = (row.get("recurrence") or {}).get("range") or {}
    return span.get("endDate") if span.get("type") == "endDate" else None


def _ending(master: Mapping[str, Any], last: str) -> dict:
    """The recurrence an ``end_series`` writes: the series' own pattern and first day, and
    its new last date, in the series' zone. ``recurrenceTimeZone`` is left out, as the
    classic update leaves it: Graph takes the event's own, and refuses any other."""
    recurrence = master.get("recurrence")
    pattern = recurrence.get("pattern") if isinstance(recurrence, Mapping) else None
    span = recurrence.get("range") if isinstance(recurrence, Mapping) else None
    first = span.get("startDate") if isinstance(span, Mapping) else None
    if not isinstance(pattern, Mapping) or not isinstance(first, str):
        raise ValueError(
            "Graph returned the series without its pattern, so it can't be ended here."
        )
    return {
        "pattern": dict(pattern),
        "range": {"type": "endDate", "startDate": first, "endDate": last},
    }


def _series_zone(master: Mapping[str, Any]) -> ZoneInfo:
    """The zone Graph reads a series' dates in; refused when this server doesn't know it."""
    name = master.get("originalStartTimeZone")
    # Graph's other name for UTC, which the resolver reads so too.
    zone = events.zone_of("UTC" if name == "tzone://Microsoft/Utc" else name)
    if zone is None:
        raise ValueError(SERIES_ZONE)
    return ZoneInfo(zone)


def _starts(rows: Iterable[Mapping[str, Any]] | None) -> list[datetime]:
    """When each occurrence starts; refused when one can't be read."""
    whens = [private.when_from_graph(row.get("start")) for row in rows or []]
    if any(when is None for when in whens):
        raise ValueError("Graph returned part of the series without its time. Try again.")
    return [shapes.check_utc(when["utc"]) for when in whens if when]


def _day_after(last: date, zone: str) -> datetime:
    """The midnight that ends ``last`` in the plan's zone: the first instant dropped."""
    after = last + timedelta(days=1)
    midnight = datetime(after.year, after.month, after.day, tzinfo=ZoneInfo(zone))
    return midnight.astimezone(timezone.utc)


def _end_date(master: Mapping[str, Any], cut: datetime) -> date:
    """The last date, in the series' own zone, that keeps the occurrences starting before
    ``cut`` and no other. A series starts at one time of day in that zone, so only the day
    ``cut`` falls on there is in doubt."""
    own = _series_zone(master)
    (first,) = _starts([master])
    day = cut.astimezone(own).date()
    starts = datetime.combine(day, first.astimezone(own).time(), tzinfo=own)
    return day if starts < cut else day - timedelta(days=1)


async def _loses_something(
    graph: IntentGraph, master: Mapping[str, Any], last: date, zone: str, now: datetime
) -> tuple[date, bool]:
    """The last date to write for a series that ends after ``last``, a day in the plan's
    ``zone``, and whether an occurrence after it is dropped. One that has none left on or
    before ``last`` is refused: that is a cancellation. So is one whose occurrences near
    that day the written date would split any other way than ``last`` does."""
    cut = _day_after(last, zone)
    end = _end_date(master, cut)
    path = f"{event_path(master['id'])}/instances"

    def between(first: datetime, until: datetime, top: int = 5) -> tuple[str, dict]:
        span = {
            "startDateTime": shapes.when_at(first, "UTC")["utc"],
            "endDateTime": shapes.when_at(until, "UTC")["utc"],
        }
        return path, {**span, "$select": "id,start,end", "$top": top}

    replies = await graph.get_many(
        [
            between(now, cut),
            between(cut, cut + timedelta(days=LATER_DAYS)),
            between(cut - NEAR, cut + NEAR, top=20),
        ]
    )
    for reply in replies:
        if isinstance(reply, GraphAPIError):
            raise reply
    before, beyond, near = (_starts(reply.get("value")) for reply in replies)
    # An occurrence that runs past midnight is on both sides: only its start counts.
    if not any(start < cut for start in before):
        raise ValueError(
            f"This series has no occurrence left by {last.isoformat()}: cancel it "
            "(do: cancel, scope: series), or pass a later end_after."
        )
    own = _series_zone(master)
    if any((start.astimezone(own).date() <= end) is not (start < cut) for start in near):
        raise ValueError(SERIES_ZONE)
    return end, any(start >= cut for start in beyond)


async def _written_to(lookup: Lookup, organizer: str) -> bool:
    """§2.5's act-side test: whether Sent Items holds a letter to exactly this address
    (the sent table, then one search). Contacts, names and responses never count."""
    address = plain_address(organizer)
    if address is None:
        return False
    table = await lookup.sent_table()
    return table.get(address) is not None or address in await letters_to(lookup.graph, [address])


# ── The plan type (§5.4) ──────────────────────────────────────────────────

_ITEM_KEYS = frozenset(
    {
        "event",
        "scope",
        "role",
        "action",
        "before",
        "after",
        "attendees_added",
        "attendees_removed",
        "notify",
        "agent_wrote",
        "proposed",
        "conflicts",
        "subject_length",
    }
)
_WITH_A_NOTE = frozenset({"cancel", "skip", *ATTENDEE_DO})


def notify_of(item: Mapping[str, Any], account: str) -> list[str]:
    """Everyone the plan could email (§5.4): the organizer of a meeting that is answered
    and told; for the user's own, the people added and everyone on it now (so anyone
    removed too), whatever changes. Never too few: that Outlook emails only the people
    added or removed when nothing else changes is documented, not shown live."""
    event = item["event"]
    if item["role"] == "attendee":
        return [event["organizer"]["address"]] if item["send_response"] else []
    return invitees.told(item["attendees_added"], event["attendees"], account)


def _capped(event: Mapping[str, Any]) -> bool:
    return len(event["others_wrote"].get("subject") or "") >= OTHERS_WROTE_CAPS["subject"]


def _subject_length(row: Mapping[str, Any], event: Mapping[str, Any]) -> int:
    """The subject's length as the summary shows it: the whole of it, when the plan's
    copy is cut."""
    kept = len(cleaned(event["others_wrote"].get("subject")))
    return max(kept, len(cleaned(row.get("subject")))) if _capped(event) else kept


def _effect(item: Mapping[str, Any]) -> str:
    """Line 1: what the plan does and how many it emails. Everything but a change to an
    event nobody else is on opens "Can't be undone: "."""
    action, n = item["action"], len(item["notify"])
    people = f"{n} {'person' if n == 1 else 'people'}"
    if action == "propose_time":
        what = "answer tentative and propose a new time"
    elif action in RESPONSE:
        answer = "answer tentative" if action == "tentative" else action
        told = item["send_response"]
        what = answer + (", telling the organizer" if told else "; the organizer is not told")
    elif action == "update":
        if not n:
            return "Change your event"
        what = f"email this change to {people}"
    elif action == "cancel":
        what = f"cancel it, emailing {'1 attendee' if n == 1 else f'all {n} attendees'}"
    elif action == "delete":
        what = "delete your event"
    elif action == "skip":
        what = (
            f"skip one occurrence, emailing {people}"
            if n
            else "delete one occurrence of your event"
        )
    else:
        what = f"end the series, emailing {people}" if n else "end your event's series"
    return f"{events.CANT_UNDO}{what}"


def _event_line(item: Mapping[str, Any]) -> str:
    """ "Meeting «Dinner»", with its length when the slot cuts it. One occurrence of a
    series says that it is one."""
    event = item["event"]
    if event["type"] in ONE_OF_A_SERIES:
        label = "One occurrence of"
    else:
        mine = item["role"] == "organizer" and not event["attendees"]
        label = "Your event" if mine else "Meeting"
    subject = event["others_wrote"].get("subject")
    line = slot_line(f"{label} ", subject, width=PROMPT_WIDTH)
    shown, length = cleaned(subject), item["subject_length"]
    if not shown or (line == f"{label} «{shown}»" and len(shown) == length):
        return line
    return slot_line(f"{label} ({length:,} characters) ", subject, width=PROMPT_WIDTH)


def _timed(opening: str, start: Mapping[str, Any], end: Mapping[str, Any], zone: str) -> str:
    """ "Was Thu 27 Nov 2026, 19:00 to 21:00", or "Was from … to …" across days."""
    span = events.span_text(start, end, zone)
    return f"{opening} {span[3:] if span.startswith('On ') else span[0].lower() + span[1:]}"


def _time_lines(item: Mapping[str, Any], zone: str) -> list[str]:
    """When it is, and the new or proposed time; the zone ends the last line when it fits."""
    event, after, proposed = item["event"], item["after"], item["proposed"]
    now = event["start"], event["end"]
    if "start" in after:
        lines = [
            _timed("Was", *now, zone),
            _timed("Now", after["start"], after["end"], zone),
        ]
    else:
        span = events.span_text(*now, zone)
        # A series' own time is its first occurrence's.
        first = item["scope"] == SERIES
        lines = [f"First {span[0].lower()}{span[1:]}" if first else span]
    if proposed is not None:
        lines.append(_timed("Proposes", proposed["start"], proposed["end"], zone))
    with_zone = f"{lines[-1]} ({zone})"
    if display_width(with_zone) <= PROMPT_WIDTH:
        return [*lines[:-1], with_zone]
    return [*lines, f"Times in {zone}"]


def _people_lines(item: Mapping[str, Any]) -> list[str]:
    """Everyone added or removed, and the organizer of a meeting that is answered, in full."""
    try:
        lines = invitees.lines(
            item["attendees_added"], item.get("looks_like", []), "Adds: ", "Also adds: "
        )
        lines += packed("Removes: ", "Also removes: ", item["attendees_removed"])
        if item["role"] == "attendee":
            lines += packed("Organizer: ", "Organizer: ", [item["event"]["organizer"]["address"]])
    except Unshowable as error:
        raise ValueError(CANT_NAME.format(reason=error)) from None
    return lines


def summarize(plan: Mapping[str, Any]) -> list[str]:
    """``says`` for a change_meeting plan (§12.9), each line within ``PROMPT_WIDTH``: every
    effect keeps its line, and a plan that needs a ninth is refused."""
    (item,) = plan["items"]
    words, after = item["agent_wrote"], item["after"]
    lines = [_effect(item), _event_line(item), *_time_lines(item, plan["zone"])]
    if words["title"] is not None:
        lines.append(events.shown_line("Rename it", words["title"]))
    if "agent_wrote" in after:
        lines.append(events.shown_line("Where", after["agent_wrote"]["location"], colon=True))
    lines += _people_lines(item)
    if item["action"] == "end_series":
        last = date.fromisoformat(after["last_day"])
        # A date in the zone the lines above name. Never "the last one is on": it may be
        # a day the series skips.
        lines.append(f"No occurrence after {last:%a} {last.day} {last:%b %Y}")
    elif item["scope"] == SERIES:
        lines.append("Every occurrence of the series")
    lines += rest_of_series.lines(plan["items"])
    if words["note"] is not None:
        lines.append(events.shown_line("Note", words["note"], colon=True))
    if n := len(item["conflicts"]):
        many = f"{n} or more" if n >= events.CONFLICTS_MAX else str(n)
        lines.append(f"Overlaps {many} other event{'' if n == 1 else 's'}")
    if PROPOSALS_OFF in item.get("warnings", []):
        lines.append("Proposals are off, so this declines instead")
    if not item["event"]["organizer"]["known"]:
        lines.append("You haven't written to this organizer")
    if len(lines) > SAYS_MAX_LINES:
        raise ValueError(NOTE_LESS if item["action"] == "propose_time" else CHANGE_LESS)
    return lines


def _must(holds: object, rule: str) -> None:
    if not holds:
        raise ValueError(rule)


def _check_span(span: Mapping[str, Any], zone: str) -> None:
    _must(set(span) >= {"start", "end"}, "a new time has a start and an end")
    for when in (span["start"], span["end"]):
        _must(
            set(when) == {"utc", "local", "zone"} and when["zone"] == zone,
            "an event's times are in the plan's zone",
        )
    first, last = shapes.check_utc(span["start"]["utc"]), shapes.check_utc(span["end"]["utc"])
    _must(first < last <= first + events.SPAN_MAX, "an event ends after it starts, within 14 days")


def _check_update(item: Mapping[str, Any], zone: str, account: str) -> None:
    event, after, words = item["event"], item["after"], item["agent_wrote"]
    _must(set(after) <= {"start", "end", "agent_wrote"}, "an update changes its own fields")
    if "start" in after or "end" in after:
        _must(item["scope"] == OCCURRENCE, "a whole series' time is not changed")
        _check_span(after, zone)
        before = item["before"]
        _must(
            (before.get("start"), before.get("end")) == (event["start"], event["end"]),
            "what a move changes is the event's own time",
        )
    place = after["agent_wrote"]["location"] if "agent_wrote" in after else None
    # What is written is what the summary shows (#299, nit 8).
    for text in (words["title"], place):
        _must(text is None or (text and cleaned(text) == text), "words are written as shown")
    there = preconditions.attendee_set(event["attendees"])
    added = preconditions.attendee_set(item["attendees_added"])
    removed = item["attendees_removed"]
    _must(not added & there, "someone already on the event is not added again")
    _must(account not in added, "you are not added to your own event")
    _must(
        len(set(removed)) == len(removed) and all(plain_address(a) == a for a in removed),
        "each person removed is one address, in lower case, once",
    )
    _must(set(removed) <= there, "only people on the event are removed")
    _must(after or words["title"] is not None or added or removed, "an update changes something")


def check(plan: Mapping[str, Any]) -> None:
    """The change_meeting type's own strict check: every field agrees with the others, and
    what the rules above refuse is never in a stored plan."""
    (item,) = plan["items"]
    event, action, role = item["event"], item["action"], item["role"]
    answering, kind = role == "attendee", event["type"]
    wanted = _ITEM_KEYS | ({"send_response"} if answering else set())
    optional = {"looks_like", "warnings", "calendar_id", rest_of_series.KEY}
    _must(set(item) - optional == wanted, "a change has exactly its own fields")
    rest_of_series.check(plan["items"])
    _must(set(item["agent_wrote"]) == {"note", "title"}, "the agent's words are a note and a title")
    _must(event["own_calendar"] is True, "only an event on your own calendar is changed")
    note, organizer = item["agent_wrote"]["note"], event["organizer"]

    _must((item["scope"] == SERIES) is (kind == "seriesMaster"), "a series plan names its master")
    _must(action != "skip" or kind in ONE_OF_A_SERIES, "only an occurrence is skipped")
    _must(
        action not in ("cancel", "delete") or kind not in ONE_OF_A_SERIES,
        "cancelling one occurrence is skipping it",
    )
    _must(action != "cancel" or event["attendees"], "a meeting that is cancelled has attendees")
    _must(action != "delete" or not event["attendees"], "a meeting with attendees is cancelled")
    _must(action != "end_series" or item["scope"] == SERIES, "only a series is ended")

    invitees.check(item["attendees_added"], item.get("looks_like", []))
    if action == "update":
        _check_update(item, plan["zone"], plan["account"])
    else:
        wanted_after = {"recurrence_end", "last_day"} if action == "end_series" else set()
        _must(set(item["after"]) == wanted_after, "only an update changes the event's fields")
        if action == "end_series":
            end, last = (
                date.fromisoformat(item["after"][k]) for k in ("recurrence_end", "last_day")
            )
            _must(abs(end - last) <= timedelta(days=1), "its last date is the person's day")
        _must(
            not (item["attendees_added"] or item["attendees_removed"])
            and item["agent_wrote"]["title"] is None,
            "only an update changes the title or the people",
        )

    proposed = item["proposed"]
    _must((proposed is not None) is (action == "propose_time"), "a proposal has its new time")
    if proposed is not None:
        _check_span(proposed, plan["zone"])
    if answering:
        told = item["send_response"]
        _must(told or action != "propose_time", "a proposal is always sent")
        _must(told or note is None, "only a response carries a note")
        _must(organizer["known"] or not told, "a stranger is never told an answer")
        _must(
            organizer["known"] is ("first_time" not in organizer["warnings"]),
            "the organizer is first time exactly when not known",
        )
    else:
        _must(organizer["known"], "you know yourself")
        _must(note is None or action in _WITH_A_NOTE, "only a cancellation carries a note")
        _must(note is None or item["notify"], "a note is for someone")
    warnings = item.get("warnings", [])
    _must(not warnings or action == "decline", "only a decline stands in for a proposal")

    _must(item["notify"] == notify_of(item, plan["account"]), "notify is everyone it could email")
    _must(
        not item["conflicts"] or proposed is not None or "start" in item["after"],
        "only a new time has overlaps",
    )
    _must(len(item["conflicts"]) <= events.CONFLICTS_MAX, "at most ten overlaps")
    for conflict in item["conflicts"]:
        _must(set(conflict) == {"id", "start", "end"}, "an overlap is {id, start, end}")
        _must(conflict["id"] != event["id"], "an event doesn't overlap itself")
    kept, length = len(cleaned(event["others_wrote"].get("subject"))), item["subject_length"]
    _must(length >= kept if _capped(event) else length == kept, "the subject's length is its own")
    summarize(plan)


def _length(value: object, where: str) -> None:
    if isinstance(value, bool) or not isinstance(value, int) or not 0 <= value <= 100_000:
        raise ValueError(f"{where}: must be a length")


def _warnings(value: object, where: str) -> None:
    if value != [PROPOSALS_OFF]:
        raise ValueError(f"{where}: is the one warning this plan gives, or absent")


ITEM_FIELDS = {
    # The subject's full length, for "Meeting (212 characters) «…»": the plan keeps 120.
    "subject_length": Field(_length),
    "looks_like": invitees.LOOKS_LIKE,
    "warnings": Field(_warnings),
    **rest_of_series.FIELDS,
}
plans.register(
    "change_meeting", plans.PlanKind(summarize=summarize, check=check, item_fields=ITEM_FIELDS)
)


# ── The plan tool ─────────────────────────────────────────────────────────


def _people(
    asked: Asked, event: Mapping[str, Any], account: str
) -> tuple[list[str], list[str], dict[str, list]]:
    """Who to add and remove, and those left out with why, for ``understood``."""
    there = preconditions.attendee_set(event["attendees"])
    me = account.strip().casefold()
    add, left_out = [], []
    for address in asked.add:
        if address == me or address in there:
            why = "your_own_address" if address == me else "already_on_the_event"
            left_out.append({"address": address, "why": why})
        else:
            add.append(address)
    said: dict[str, list] = {"not_invited": left_out} if left_out else {}
    if missing := [a for a in asked.remove if a not in there]:
        said["not_on_the_event"] = missing
    return add, [a for a in asked.remove if a in there], said


def _was(item: Mapping[str, Any], row: Mapping[str, Any]) -> dict:
    """What an update's receipt keeps (§6.2.1): the fields it changes as they are now, the
    times in the event's own zone. Empty when only people change, or when anyone is
    removed: undo never puts people back, and with the last one gone it would put back the
    rest and call the event "as it was"."""
    was: dict[str, Any] = {}
    text: dict[str, str] = {}
    if item["attendees_removed"]:
        return was
    if "start" in item["after"]:
        was["start"] = events.when_of(row.get("start"), row.get("originalStartTimeZone"))
        was["end"] = events.when_of(row.get("end"), row.get("originalEndTimeZone"))
    if item["agent_wrote"]["title"] is not None:
        text["subject"] = row.get("subject") or ""
    if "agent_wrote" in item["after"]:
        text["location"] = events.place_of(row)
    if text:
        was["others_wrote"] = text
    return was


def _check_undoable(item: Mapping[str, Any], row: Mapping[str, Any]) -> None:
    """What an update replaces must fit its receipt, checked before anyone approves it."""
    was = _was(item, row)
    if not was:
        return
    try:
        receipts.updated("event", item["event"]["id"], was=was, etag_after=item["event"]["etag"])
    except (TypeError, ValueError) as error:
        raise ValueError(
            f"This change couldn't be undone: what it replaces can't be kept in an undo receipt "
            f"({error}). Change the event in Outlook."
        ) from None


async def plan_change(
    graph_client: Any,
    *,
    meeting: str,
    do: str,
    scope: str = OCCURRENCE,
    start: str | None = None,
    end: str | None = None,
    length: str | None = None,
    title: str | None = None,
    place: str | None = None,
    add: list[str] | None = None,
    remove: list[str] | None = None,
    end_after: str | None = None,
    note: str | None = None,
    tell_organizer: bool = True,
    config: Config,
    signed_in: str | None = None,
    loaded_tools: frozenset[str] = frozenset(),
    now: datetime | None = None,
    plan_store: PlanStore | None = None,
) -> dict:
    """Plan one change (§12.9) and answer with the plan and its ``plan_id``.

    Nothing is written: the plan is stored, unless it is blocked (§5.8) or there is
    nothing to do.
    """
    from outlook_mcp.intents.store import STORE

    plan_store = plan_store if plan_store is not None else STORE
    moment = (now or datetime.now(timezone.utc)).replace(microsecond=0)
    zone = private.write_zone(config.timezone)
    asked = _ask(
        moment,
        zone,
        meeting=meeting,
        do=do,
        scope=scope,
        start=start,
        end=end,
        length=length,
        title=title,
        place=place,
        add=add,
        remove=remove,
        end_after=end_after,
        note=note,
        tell=tell_organizer,
    )
    account = private.require_account(signed_in)

    spent = RequestBudget(budget.CEILINGS[TOOL])
    async with IntentGraph(graph_client.credential, spent) as graph:
        lookup = Lookup(
            graph=graph,
            sdk=counted(graph_client.sdk_client, spent, graph.limiter),
            now=moment,
            zone=zone,
            signed_in=account,
        )
        try:
            made = await _build(lookup, asked, config, account, moment, zone)
        except BudgetExhausted:
            raise ValueError(
                f"Planning used up this call's {spent.limit} requests reading the event, your "
                "calendar and sent mail."
            ) from None
        queries = list(graph.queries)

    understood = {
        "do": asked.do,
        "action": made.item["action"],
        "scope": asked.scope,
        "zone": zone,
        **made.understood,
        "queries": queries,
    }
    conflict_items = [
        {
            "id": c["id"],
            "start": c["start"]["utc"],
            "end": c["end"]["utc"],
            "others_wrote": others_wrote(subject=c["subject"]),
        }
        for c in made.conflicts
    ]
    # Only a new time is checked for overlaps: no section says none were found unread.
    checked = made.item["proposed"] is not None or "start" in made.item["after"]
    sections = [section("conflicts", conflict_items, cap=events.CONFLICTS_MAX)] if checked else []
    preview = stored_id = None
    offers: list[dict] = []
    if made.nothing_to_do is not None:
        outcome = "nothing_to_do"
        understood["why"] = made.nothing_to_do
    else:
        plan_id = plans.new_plan_id()
        plan = plans.make_plan(
            "change_meeting",
            plan_id=plan_id,
            account=account,
            zone=zone,
            made=moment,
            items=[made.item],
        )
        blocked = plans.blocked_for(config, plan)
        if blocked is not None:
            outcome, preview = "blocked", plans.review_only(plan, blocked)
        else:
            outcome, preview, stored_id = "planned", plan_store.issue(plan), plan_id
            args = {"plan_id": plan_id}
            if plan["route"] == plans.FAR_REACHING:
                offers = [suggestion("carry_out", "outlook_carry_out_far_reaching", args)]
            else:
                offers = [suggestion("carry_out", "outlook_carry_out", args)]
    env = build_envelope(
        tool=TOOL,
        outcome=outcome,
        as_of=moment,
        understood=understood,
        sections=sections,
        failed_sections=[],
        graph_requests=spent.spent,
        next=build_next(offers, loaded_tools),
    )
    return {**env, "plan": preview, "plan_id": stored_id}


@dataclass(frozen=True)
class Made:
    """What planning found: the plan's item, the overlaps with their subjects, what
    ``understood`` says, and why there is nothing to do, if so."""

    item: dict
    conflicts: list[dict]
    understood: dict
    nothing_to_do: str | None = None


async def _build(
    lookup: Lookup, asked: Asked, config: Config, account: str, now: datetime, zone: str
) -> Made:
    """Read the event and make the plan's one item, or refuse."""
    graph = lookup.graph
    given = await _read(graph, asked.event_id, EVENT_SELECT)
    _refuse_unchangeable(given)
    _refuse_wrong_role(asked.do, given, account)
    _refuse_wrong_scope(asked, given)
    row = given
    if asked.scope == SERIES:
        master_id = (
            given["id"] if given.get("type") == "seriesMaster" else given.get("seriesMasterId")
        )
        if not isinstance(master_id, str):
            raise ValueError("Graph returned this occurrence without its series. Try again.")
        row = await _read(graph, master_id, _select(asked.scope, asked.do in ORGANIZER_DO))
        _refuse_unchangeable(row)
        _refuse_wrong_role(asked.do, row, account)
        if row.get("type") != "seriesMaster":
            raise ValueError("Graph returned something other than the series. Try again.")
    ((own, calendar_id),) = await event_calendars(graph, [row])
    if not own:
        raise ValueError(NOT_YOURS)
    event = events.event_ref_of(row, own_calendar=True, account=account)
    item: dict[str, Any] = {
        "event": event,
        "scope": asked.scope,
        "role": "organizer" if event["is_organizer"] else "attendee",
        "action": asked.do,
        "before": {},
        "after": {},
        "attendees_added": [],
        "attendees_removed": [],
        "notify": [],
        "agent_wrote": {"note": asked.note, "title": None},
        "proposed": None,
        "conflicts": [],
        "subject_length": _subject_length(row, event),
    }
    if calendar_id is not None:
        item["calendar_id"] = calendar_id  # kept for the carry-out; left out: the default one
    if item["role"] == "attendee":
        made = await _answer(lookup, asked, config, item, row, zone)
    else:
        if asked.scope == SERIES and _others_on_an_occurrence(row):
            raise ValueError(OTHERS_ON_AN_OCCURRENCE)
        if asked.do == "update":
            made = await _update(lookup, asked, item, row, zone, account)
        elif asked.do == "end_series":
            made = await _end_series(graph, asked, item, row, zone, now)
        else:
            made = _cancel(asked, item)
        if asked.do != "update" and made.nothing_to_do is None:
            await _check_people(lookup, item, made.understood, [])
    span = made.item["proposed"] or made.item["after"]
    if made.nothing_to_do is None and "start" in span:
        first, last = (shapes.check_utc(span[key]["utc"]) for key in ("start", "end"))
        found, _ = await events.conflicts_on(graph, calendar_id, first, last, event["id"])
        item["conflicts"] = [{k: c[k] for k in ("id", "start", "end")} for c in found]
        made = Made(item, found, made.understood)
    item["notify"] = notify_of(item, account)
    return made


async def _answer(
    lookup: Lookup,
    asked: Asked,
    config: Config,
    item: dict[str, Any],
    row: Mapping[str, Any],
    zone: str,
) -> Made:
    """An answer to someone else's meeting: never one that tells a stranger (§2.5)."""
    event, said = item["event"], {}
    tell = asked.tell
    if tell and asked.do != "propose_time" and mail_send_withheld(config):
        # D5: an answer still works without its response; a proposal is nothing else.
        if asked.note is not None:
            raise ValueError(NOTE_WITHHELD)
        tell, said["told"] = False, "allow_categories withholds mail_send"
    host = event["organizer"]["address"]
    response = (row.get("responseStatus") or {}).get("response")
    no_proposals = asked.do == "propose_time" and row.get("allowNewTimeProposals") is False
    action = "decline" if no_proposals else asked.do
    answered_so = action in RESPONSE and response == RESPONSE[action]
    if rest_of_series.reaches(action, event["type"]) and not answered_so:
        # With the first page of sent mail, which the next line reads anyway.
        found = await rest_of_series.read(lookup.get_many_with_sent_table, [row], 1)
        item[rest_of_series.KEY] = found.get(event["series_master_id"], rest_of_series.UNREAD)
    known = await _written_to(lookup, host)
    if tell and not known:
        raise ValueError(STRANGER_PROPOSAL if asked.do == "propose_time" else STRANGER)
    event["organizer"] = shapes.who(host, known=known, warnings=[] if known else ["first_time"])
    item["send_response"] = tell
    if asked.do == "propose_time":
        span = _new_span(asked, event)
        if span is None:
            raise ValueError("That is the meeting's time already: propose another, or accept it.")
        if no_proposals:
            item["action"], item["warnings"] = action, [PROPOSALS_OFF]
            said["proposal"] = (
                "The organizer turned proposals off for this meeting, so this declines it. Only "
                "your note tells them a time that works: give it there."
            )
        else:
            item["proposed"] = {
                "start": shapes.when_at(span[0], zone),
                "end": shapes.when_at(span[1], zone),
            }
    said["organizer"] = host
    if answered_so:
        return Made(item, [], said, "The meeting is answered that way already: nothing to send.")
    return Made(item, [], said)


def _cancel(asked: Asked, item: dict[str, Any]) -> Made:
    """``cancel`` and ``skip``. One occurrence cancelled is one skipped; an event nobody
    else is on is deleted, and there is no one to read a note."""
    event = item["event"]
    if event["type"] in ONE_OF_A_SERIES:
        item["action"] = "skip"
    elif not event["attendees"]:
        item["action"] = "delete"
    if asked.note is not None and not event["attendees"]:
        raise ValueError(NOTE_FOR_NOBODY)
    return Made(item, [], {})


async def _end_series(
    graph: IntentGraph,
    asked: Asked,
    item: dict[str, Any],
    row: Mapping[str, Any],
    zone: str,
    now: datetime,
) -> Made:
    assert asked.end_after is not None  # `_ask` requires it
    if lost := _lost(row):
        raise ValueError(EDITED_OCCURRENCES.format(n=lost, s="" if lost == 1 else "s"))
    _ending(row, asked.end_after.isoformat())  # an unreadable pattern is refused here
    end, loses = await _loses_something(graph, row, asked.end_after, zone, now)
    item["after"] = {"recurrence_end": end.isoformat(), "last_day": asked.end_after.isoformat()}
    if was := _recurrence_end(row):
        item["before"] = {"recurrence_end": was}
    if not loses:
        return Made(item, [], {}, "The series has no occurrence after that date: it ends by then.")
    return Made(item, [], {})


async def _check_people(
    lookup: Lookup, item: dict[str, Any], said: dict[str, Any], add: list[str]
) -> None:
    """Whom the user has written to: each person added, for their mark, and how many of
    those on the event they haven't, which the summary has no room for."""
    there = item["event"]["attendees"]
    if not (add or there):
        return
    checked = await invitees.look_up(lookup, add, there)
    item["attendees_added"] = checked.whos
    if checked.looks_like:
        item["looks_like"] = checked.looks_like
    if checked.unconfirmed:
        # First time by the sent table alone: only five are searched for (as compose).
        said["first_time_unconfirmed"] = checked.unconfirmed
    if there:
        said["new_to_you"] = checked.new_to_you


async def _update(
    lookup: Lookup,
    asked: Asked,
    item: dict[str, Any],
    row: Mapping[str, Any],
    zone: str,
    account: str,
) -> Made:
    """The organizer's change: only what really changes goes in the plan."""
    event, after = item["event"], item["after"]
    add, remove, said = _people(asked, event, account)
    if asked.scope == SERIES and (add or remove) and (lost := _lost(row)):
        raise ValueError(PEOPLE_AND_EDITS.format(n=lost, s="" if lost == 1 else "s"))
    if asked.title is not None:
        own = cleaned(row.get("subject"))
        if asked.title and asked.title != own:
            if asked.title_held is not None:
                raise asked.title_held
            item["agent_wrote"]["title"] = asked.title
        elif asked.title_held is not None and not asked.title:
            raise asked.title_held
        elif asked.title != (row.get("subject") or ""):
            said["title"] = events.TITLE_KEPT
    if (span := _new_span(asked, event)) is not None:
        item["before"] = {"start": event["start"], "end": event["end"]}
        after["start"], after["end"] = (shapes.when_at(moment, zone) for moment in span)
    if asked.place is not None and asked.place != events.place_of(row):
        after["agent_wrote"] = {"location": asked.place}
        was = others_wrote(location=events.place_of(row) or None)
        if was:
            item["before"]["others_wrote"] = was
    item["attendees_removed"] = remove
    if not (after or item["agent_wrote"]["title"] is not None or add or remove):
        return Made(item, [], said, "The event is as asked already: nothing to change.")
    await _check_people(lookup, item, said, add)
    _check_undoable(item, row)
    return Made(item, [], said)


# ── Carrying it out (§5.10 to §5.12, §12.9), one item at a time ────────────

_ROWS = {
    "update": "update",
    "end_series": "end_series",
    "cancel": "cancel",
    "delete": "delete",
    "skip": "skip",
    "propose_time": "propose_time",
    "accept": "respond",
    "decline": "respond",
    "tentative": "respond",
}
# 4xx answers that don't say nothing went out: a 408 can follow a write Graph made, and
# so can a 409 to a POST: a stale version is refused with a 412 (P-B1 b), never a 409.
_POST_UNSURE = frozenset({408, 409})
_PATCH_UNSURE = frozenset({408})


@dataclass(frozen=True)
class Live:
    """One item's event as read at carry-out (``None`` for a 404), and whether it is still
    on the calendar the plan found it on, and that calendar the user's own."""

    body: dict | None
    own: bool


async def read_live(graph: IntentGraph, item: Mapping[str, Any]) -> Live:
    path = event_path(item["event"]["id"])
    select = _select(item["scope"], item["role"] == "organizer")
    try:
        body = await graph.get(path, {"$select": select})
    except GraphAPIError as error:
        if error.status_code == 404:
            return Live(None, True)
        raise
    (own,) = await still_on(graph, [(body, item.get("calendar_id"))])
    return Live(body, own)


def facts_of(live: Live) -> dict | None:
    """What ``plans.check_live_route`` reads of an item; ``None`` when its event is gone."""
    if live.body is None:
        return None
    return {
        "own_calendar": live.own,
        "attendees": events.attendee_addresses(live.body),
        "is_organizer": live.body.get("isOrganizer"),
    }


def _as_classified(body: Mapping[str, Any], account: str) -> dict:
    """The live event as ``preconditions.classify_event`` takes it."""
    try:
        organizer = events.organizer_of(body, account)["address"]
    except ValueError:
        organizer = None
    return {
        "etag": private.etag(body.get("@odata.etag")),
        "attendees": events.attendee_addresses(body),
        "start": private.when_from_graph(body.get("start")) or {},
        "end": private.when_from_graph(body.get("end")) or {},
        "organizer": organizer,
        "is_cancelled": body.get("isCancelled") is True,
        "response": (body.get("responseStatus") or {}).get("response"),
        "recurrence_end": _recurrence_end(body),
    }


def _wanted_people(item: Mapping[str, Any]) -> frozenset[str]:
    """Who an update leaves on the event: those on it, and added, without those removed."""
    people = preconditions.attendee_set([*item["event"]["attendees"], *item["attendees_added"]])
    return people - preconditions.attendee_set(item["attendees_removed"])


def _already_so(item: Mapping[str, Any], body: Mapping[str, Any]) -> bool:
    """Whether the event already is what an update would make it."""
    after, title = item["after"], item["agent_wrote"]["title"]
    return (
        preconditions.attendee_set(events.attendee_addresses(body)) == _wanted_people(item)
        and ("start" not in after or events.same_times(body, after))
        and (title is None or body.get("subject") == title)
        and (
            "agent_wrote" not in after or events.place_of(body) == after["agent_wrote"]["location"]
        )
    )


def _also_changed(item: Mapping[str, Any], live: Live, classified: Mapping[str, Any]) -> list[str]:
    """What refuses a plan beyond §5.10's table, each stricter: whose calendar or meeting
    it is, the name and kind of event the person read, and for a proposal what the table
    doesn't hold it to. For a series, occurrences edited since."""
    event, body, what = item["event"], live.body or {}, []
    if not live.own:
        what.append(events.LEFT_YOUR_CALENDAR)
    if body.get("isOrganizer") is not event["is_organizer"]:
        what.append("who organizes it changed")
    if body.get("type", event["type"]) != event["type"] and not (
        event["type"] in ONE_OF_A_SERIES and body.get("type") in ONE_OF_A_SERIES
    ):
        what.append("it repeats differently now")
    if body.get("isAllDay") is True:
        what.append("it lasts all day now")
    if others_wrote(subject=body.get("subject")) != event["others_wrote"]:
        what.append("it was renamed")
    if item["action"] == "propose_time":
        if classified["is_cancelled"]:
            what.append("it was cancelled")
        if classified["organizer"] != event["organizer"]["address"]:
            what.append("the organizer changed")
        if body.get("allowNewTimeProposals") is False:
            what.append("the organizer turned proposals off")
    if item["scope"] == SERIES and item["role"] == "organizer":
        try:
            lost = _lost(body)
            people = item["attendees_added"] or item["attendees_removed"]
            if lost and (item["action"] == "end_series" or people):
                what.append("an occurrence was edited or deleted")
            elif _others_on_an_occurrence(body):
                what.append("an occurrence has other people on it now")
        except ValueError:
            what.append("its edited occurrences can't be read")
    return what


def settle(
    claim: Claim, index: int, item: Mapping[str, Any], live: Live, turned: bool = False
) -> dict | None:
    """One item against its event as read now, before any write: its ``ItemResult`` when
    there is nothing to write (gone, or already so), ``None`` to go ahead. Anything
    material that changed refuses the whole plan (§5.10 step 4). ``turned``: its answer as
    read now is only what this plan's answer to another occurrence did
    (``rest_of_series``), so it is not ``already_so``; everything else is held the same."""
    event, action = item["event"], item["action"]
    body = live.body
    classified = None if body is None else _as_classified(body, claim.plan["account"])
    if classified is not None and action in ("update", "end_series"):
        if classified["is_cancelled"]:
            raise PlanRefusedError("plan_changed", changes=f"{event['id']}: it was cancelled")
        if action == "update" and _already_so(item, body):
            return act.item_result_for(claim, index, "already_so")
    verdict = preconditions.classify_event(
        _ROWS[action],
        event,
        classified,
        after={"recurrence_end": item["after"]["recurrence_end"]}
        if action == "end_series"
        else None,
        response=None if turned else RESPONSE.get(action),
    )
    if verdict.status == "gone":
        return act.item_result_for(claim, index, "gone", "already_gone", GONE)
    if verdict.status == "already_so":
        return act.item_result_for(claim, index, "already_so")
    what = [*verdict.what]
    if classified is not None:
        what += [w for w in _also_changed(item, live, classified) if w not in what]
    if what:
        raise PlanRefusedError("plan_changed", changes=f"{event['id']}: {', '.join(what)}")
    return None


def _patch_body(item: Mapping[str, Any], body: Mapping[str, Any]) -> dict:
    """An update's one PATCH: every field that changes, and nothing else. The attendee
    list is made from the live one (a PATCH replaces it whole): those on it, without
    those removed, with those added."""
    after, patch = item["after"], {}
    if item["agent_wrote"]["title"] is not None:
        patch["subject"] = item["agent_wrote"]["title"]
    if "start" in after:
        patch["start"] = events.graph_time(after["start"])
        patch["end"] = events.graph_time(after["end"])
    if "agent_wrote" in after:
        patch["location"] = {"displayName": after["agent_wrote"]["location"]}
    if item["attendees_added"] or item["attendees_removed"]:
        removed = set(item["attendees_removed"])
        kept = [
            row
            for row, address in zip(body["attendees"], events.attendee_addresses(body), strict=True)
            if address.strip().casefold() not in removed
        ]
        added = [who["address"] for who in item["attendees_added"]]
        patch["attendees"] = invitees.attendees(added, kept)
    return patch


def _answer_body(item: Mapping[str, Any]) -> dict:
    """An answer's POST. ``sendResponse`` is always written: left out, Graph sends one."""
    body: dict[str, Any] = {"sendResponse": item["send_response"]}
    if item["agent_wrote"]["note"] is not None:
        body["comment"] = item["agent_wrote"]["note"]
    if item["proposed"] is not None:
        body["proposedNewTime"] = {
            key: events.graph_time(item["proposed"][key]) for key in ("start", "end")
        }
    return body


def _received(item: Mapping[str, Any]) -> list[dict]:
    """The ``cannot_undo`` entry of anything that emailed someone."""
    return [receipts.cannot_undo("received", item["event"]["id"])] if item["notify"] else []


def outcome_unknown(
    claim: Claim, index: int, item: Mapping[str, Any], code: str | None = None
) -> dict:
    """A write whose outcome Graph never gave: in flight for good, never sent again."""
    sent = ", so its emails may have gone out" if item["notify"] else ""
    message = (
        f"Graph didn't say whether this was done{sent}. It was not sent again: look at the "
        "calendar in Outlook before planning it again."
    )
    return act.item_result_for(claim, index, "unknown_outcome", code or "no_answer", message)


async def write_item(
    graph: IntentGraph, claim: Claim, index: int, item: Mapping[str, Any], live: Live
) -> tuple[dict, bool]:
    """One item's one write, after ``settle`` let it through: its ``ItemResult``, and
    whether the run should stop. Never sent again unless Graph answered 429.

    An answer names the version ``live`` was read with, which Graph holds it to (P-B1 b,
    live 2026-12-15): one changed since is refused, and no one is told. Not the planned
    version, which Outlook moves by itself. ``/cancel`` names none: it is unmeasured."""
    event, action, body = item["event"], item["action"], live.body
    path = event_path(event["id"])
    etag = event["etag"]
    unsure, before = _POST_UNSURE, None
    if action == "update":
        unsure = _PATCH_UNSURE
        was = _was(item, body)
        if was:
            try:
                before = receipts.updated("event", event["id"], was=was, etag_after=etag)
            except (TypeError, ValueError):
                # Checked when planning, so only an event Graph now gives differently.
                failed = act.item_result_for(claim, index, "failed", "unrecordable", UNRECORDABLE)
                return failed, False
        patch = _patch_body(item, body)
        call = lambda: graph.write("PATCH", path, patch, if_match=etag)  # noqa: E731
    elif action == "end_series":
        unsure = _PATCH_UNSURE
        ending = {"recurrence": _ending(body, item["after"]["recurrence_end"])}
        call = lambda: graph.write("PATCH", path, ending, if_match=etag)  # noqa: E731
    elif item["role"] == "attendee":
        answer, read = _answer_body(item), private.etag(body.get("@odata.etag"))
        if read is None:
            failed = act.item_result_for(claim, index, "failed", "no_version", NO_VERSION)
            return failed, False
        to = f"{path}/{_ANSWER_PATH[action]}"
        call = lambda: graph.write("POST", to, answer, if_match=read)  # noqa: E731
    elif event["attendees"]:
        note = item["agent_wrote"]["note"]
        comment = {} if note is None else {"comment": note}
        call = lambda: graph.write("POST", f"{path}/cancel", comment)  # noqa: E731
    else:
        unsure = _PATCH_UNSURE
        call = lambda: graph.delete(path)  # noqa: E731

    def after(reply: Mapping[str, Any]) -> list[dict]:
        new = private.etag(reply.get("@odata.etag"))
        if before is None or not new:
            return []
        content = events.event_content(reply)
        return [{**before, "etag_after": new, "content_after": content}]

    done, stop = await act.send_one(
        claim,
        index,
        call,
        after=after,
        records=before is not None,
        cannot=lambda reply: _received(item),
        unsure=unsure,
    )
    if done["status"] == "unknown_outcome":
        return outcome_unknown(claim, index, item, done["code"]), stop
    return done, stop


async def run_change_meeting(
    graph: IntentGraph, claim: Claim, deadline: plans.ActDeadline
) -> list[dict]:
    """Carry out a change_meeting plan's one item; its ``ItemResult``."""
    (item,) = claim.plan["items"]
    earlier = claim.earlier()
    if earlier.get(0) == "unknown_outcome" and 0 not in claim.skip:
        # An earlier call was cut short during its write: never sent again.
        return [outcome_unknown(claim, 0, item)]
    if 0 in earlier:
        return [act.item_result_for(claim, 0, earlier[0])]
    if 0 in claim.skip:
        return [act.item_result_for(claim, 0, "skipped_by_request")]
    live = await read_live(graph, item)
    settled = settle(claim, 0, item, live)
    if settled is not None:
        return [settled]
    claim.check_live_route({0: facts_of(live)})
    if not deadline.may_start():
        return [act.item_result_for(claim, 0, "not_attempted", "deadline")]
    done, _ = await write_item(graph, claim, 0, item, live)
    return [done]


act.register_runner("change_meeting", run_change_meeting)
