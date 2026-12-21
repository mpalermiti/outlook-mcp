"""``outlook_clear_time``: plan freeing a window of time (contracts §5.4 clear_time, §12.11).

A plan tool. It reads, builds a plan, stores it and writes nothing. The person approves
the plan's ``says`` lines, and an act tool does exactly that (``run_clear_time``, below,
over ``many_events.run``).

**What is in the window.** The primary calendar's events that overlap it, one item an
occurrence: not those cancelled, declined or shown as free, which take no time. One that
has begun is left alone.

**What ``how`` does.** ``decline`` and ``tentative`` answer the invitations, and leave the
person's own events. ``cancel`` declines the invitations, cancels the person's meetings,
which emails everyone on them, and deletes their events nobody else is on. ``move`` puts
the person's own events in free slots of ``move_to``, inside their working hours and each
as near its own time of day as there is room, and leaves the invitations. A stranger's
invitation is never answered (§2.5).
``tentative`` on one occurrence of a series nobody has answered turns the rest of it
tentative too, outside the window, and the summary says so (``rest_of_series``).

**The summary** gives each kind of effect its own line, with how many people it emails.
The meetings it cancels are named by title, and each meeting it moves has a line with its
new time; more of those than fit refuse the plan.
"""

from __future__ import annotations

import itertools
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from datetime import datetime, time, timedelta, timezone
from types import SimpleNamespace
from typing import TYPE_CHECKING, Any
from zoneinfo import ZoneInfo

import httpx

from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import (
    act,
    budget,
    change_meeting,
    invitees,
    many_events,
    plans,
    private,
    rest_of_series,
    shapes,
)
from outlook_mcp.intents import schedule as events
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.change_meeting import ONE_OF_A_SERIES, RESPONSE
from outlook_mcp.intents.many_events import EVENTS_MAX, Left
from outlook_mcp.intents.reading import (
    ALL_DAY_BLOCKS,
    event_span,
    read_view,
    response_of,
    show_as_of,
)
from outlook_mcp.intents.resolver import Lookup
from outlook_mcp.intents.says import PROMPT_WIDTH, SAYS_MAX_LINES, display_width, slot_line
from outlook_mcp.intents.shapes import Field
from outlook_mcp.intents.transport import IntentGraph, counted
from outlook_mcp.permissions import mail_send_withheld
from outlook_mcp.validation import resolve_window

if TYPE_CHECKING:
    from outlook_mcp.config import Config
    from outlook_mcp.intents.store import Claim, PlanStore

TOOL = "outlook_clear_time"
HOWS = ("decline", "tentative", "cancel", "move")
WINDOW_DAYS = 14
# What finding out who the organizers are can take: the sent table's three pages, its first
# read again without the eventMessage cast, and five searches.
KNOWN_READS = 9
SLOT_STEP = timedelta(minutes=5)  # a new start is on a multiple of five minutes
WORKING_HOURS = "/me/mailboxSettings/workingHours"
_WEEKDAYS = ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")
Span = tuple[datetime, datetime]

WINDOW_OVER = (
    "That window is over: {name} takes time still ahead (a bare 2h is the last two hours, +2h "
    "the next two)."
)
MOVE_TO_WITH_MOVE = 'move_to goes with how="move", which needs it: the window to move things to.'
MOVE_ELSEWHERE = "move_to overlaps window: give a time outside the one to free."
NO_NOTE_ON_MOVE = "Moving a meeting can't carry a note: outlook_compose writes to the people on it."
MOVE_TELLS = (
    "Outlook emails everyone on a meeting that moves, so tell_organizer does nothing with move."
)
NOTE_FOR_NOBODY = "Nothing here emails anyone, so there is nobody to read a note. Leave it out."
MOVE_FEWER = (
    "Move fewer meetings at once: each needs its own line with its new time, and the summary "
    "holds 8. Pass a shorter window."
)
TOO_MANY = (
    f"This window holds more than the {many_events.VIEW_PAGES * 100} events one call reads. "
    "Pass a shorter one."
)
SLOT_TAKEN = "Something else is at its new time now, so it was not moved. Plan it again."
SLOT_UNCONFIRMED = "Its new time couldn't be checked again, so it was not moved."


# ── Typed input (§3, §12.11) ──────────────────────────────────────────────


@dataclass(frozen=True)
class Asked:
    """The call's arguments, checked before any request."""

    how: str
    window: Span
    move_to: Span | None
    note: str | None
    tell: bool


def _ahead(value: object, name: str, zone: str, now: datetime) -> Span:
    """A window, without the part of it that is over."""
    start, end = resolve_window(value, zone, now=now, max_days=WINDOW_DAYS)  # type: ignore[arg-type]
    if end <= now:
        raise ValueError(WINDOW_OVER.format(name=name))
    return max(start, now), end


def _ask(
    window: object,
    how: object,
    move_to: object,
    note: object,
    tell_organizer: object,
    zone: str,
    now: datetime,
) -> Asked:
    if how not in HOWS:
        raise ValueError(f"how is one of {', '.join(HOWS)}.")
    if not isinstance(tell_organizer, bool):
        raise ValueError("tell_organizer is true or false.")
    moving, words = how == "move", change_meeting.note_of(note)
    if moving is not (move_to is not None):
        raise ValueError(MOVE_TO_WITH_MOVE)
    if moving and words is not None:
        raise ValueError(NO_NOTE_ON_MOVE)
    if moving and not tell_organizer:
        raise ValueError(MOVE_TELLS)
    if words is not None and not tell_organizer and how != "cancel":
        raise ValueError(change_meeting.NOTE_NEEDS_A_RESPONSE)
    span = _ahead(window, "window", zone, now)
    to = _ahead(move_to, "move_to", zone, now) if moving else None
    if to is not None and _overlap(span, to):
        raise ValueError(MOVE_ELSEWHERE)
    return Asked(str(how), span, to, words, tell_organizer)


def _overlap(a: Span, b: Span) -> bool:
    return a[0] < b[1] and b[0] < a[1]


# ── Free slots, inside working hours (§12.11, §15.2 C8) ───────────────────


@dataclass(frozen=True)
class Hours:
    """When the person works: days (Monday is 0), from, to, in their own zone."""

    days: frozenset[int]
    start: time
    end: time
    tz: ZoneInfo
    theirs: bool  # read from the mailbox, not the default


def _clock(value: object) -> time:
    """``08:30:00.0000000``, as Graph gives a time of day, to the minute."""
    if not isinstance(value, str):
        raise ValueError("not a time")
    return datetime.strptime(value[:5], "%H:%M").time()


def _hours_of(body: Mapping[str, Any], zone: str) -> Hours:
    """The mailbox's working hours, or Monday to Friday, 09:00 to 17:00 in ``zone`` when
    they name no day, no zone this server knows, or no stretch of one day."""
    try:
        days = frozenset(_WEEKDAYS.index(str(day).lower()) for day in body["daysOfWeek"])
        start, end = _clock(body["startTime"]), _clock(body["endTime"])
        name = events.zone_of(body["timeZone"]["name"])
        if days and start < end and name is not None:
            return Hours(days, start, end, ZoneInfo(name), theirs=True)
    except (KeyError, TypeError, ValueError):
        pass
    return Hours(frozenset(range(5)), time(9), time(17), ZoneInfo(zone), theirs=False)


async def _working_hours(graph: IntentGraph, zone: str) -> Hours:
    try:
        body = await graph.get(WORKING_HOURS, ids=False)
    except (GraphAPIError, httpx.HTTPError):
        body = {}
    return _hours_of(body, zone)


def _working_time(span: Span, hours: Hours) -> list[Span]:
    """Each working day's hours inside ``span``, in order."""
    day, last = (moment.astimezone(hours.tz).date() for moment in span)
    found = []
    while day <= last:
        if day.weekday() in hours.days:
            opens, closes = (
                datetime.combine(day, at, tzinfo=hours.tz).astimezone(timezone.utc)
                for at in (hours.start, hours.end)
            )
            opens, closes = max(opens, span[0]), min(closes, span[1])
            if opens < closes:
                found.append((opens, closes))
        day += timedelta(days=1)
    return found


def _round_down(moment: datetime) -> datetime:
    return moment - (moment - datetime(2000, 1, 1, tzinfo=timezone.utc)) % SLOT_STEP


def _round_up(moment: datetime) -> datetime:
    down = _round_down(moment)
    return moment if down == moment else down + SLOT_STEP


def _free(working: Span, taken: Iterable[Span]) -> list[Span]:
    """What is left of one working day around ``taken``, in order."""
    at, closes = working
    found = []
    for start, end in sorted(taken):
        if start > at:
            found.append((at, min(start, closes)))
        at = max(at, end)
    return [span for span in (*found, (at, closes)) if span[0] < span[1]]


def nearest_slot(
    was: Span, working: list[Span], taken: Iterable[Span], tz: ZoneInfo
) -> Span | None:
    """The free stretch as long as ``was``, inside one working day, that starts nearest
    its own time of day in ``tz``, the zone the plan is told in; the earliest day when
    several are as near. So a lunch stays a lunch: the first free hour of a day is often 8
    in the morning. A working day kept in a far zone can touch two dates in ``tz``."""
    length, blocks = was[1] - was[0], list(taken)
    clock = was[0].astimezone(tz).time()
    best: tuple[timedelta, datetime] | None = None
    for day in working:
        dates = sorted({moment.astimezone(tz).date() for moment in day})
        its_time = [datetime.combine(d, clock, tzinfo=tz).astimezone(timezone.utc) for d in dates]
        for same, (start, end) in itertools.product(its_time, _free(day, blocks)):
            last = end - length
            if same < start:
                at = _round_up(start)
            else:
                at = same if same <= last else _round_down(last)
            if start <= at <= last:
                best = min(best or (timedelta.max, at), (abs(at - same), at))
    return None if best is None else (best[1], best[1] + length)


def _blocks(row: dict) -> bool:
    """Whether an event takes its time (§12.4, and one whose show-as Graph leaves out):
    an all-day one only when busy or away, as outlook_agenda reads free time."""
    if row.get("isCancelled") is True or response_of(row) == "declined":
        return False
    shown = show_as_of(row)
    if row.get("isAllDay") is True:
        return shown in (*ALL_DAY_BLOCKS, "unknown")
    return shown != "free"


def _span(row: Mapping[str, Any], tz: ZoneInfo) -> Span | None:
    start, end = event_span(dict(row), tz)
    return None if start is None or end is None else (start, end)


@dataclass(frozen=True)
class Taken:
    """What takes time in ``move_to``, by event, and the last start read when the view
    holds more than was read: nothing after it is known to be free."""

    spans: dict[str, Span]
    read_to: datetime | None


async def _taken(graph: IntentGraph, span: Span, tz: ZoneInfo) -> Taken:
    # `read_view` asks its lookup for the counted Graph path alone.
    rows, more = await read_view(
        SimpleNamespace(graph=graph),  # type: ignore[arg-type]
        many_events.VIEW,
        *span,
        change_meeting.EVENT_SELECT,
        pages=many_events.VIEW_PAGES,
    )
    spans = {row["id"]: at for row in rows if _blocks(row) and (at := _span(row, tz))}
    starts = [at[0] for row in rows if (at := _span(row, tz))]
    return Taken(spans, (max(starts, default=span[0]) if more else None))


# ── The plan type (§5.4) ──────────────────────────────────────────────────

_ITEM_KEYS = frozenset({"event", "role", "action", "notify", "send_response"})
# What each `how` does to an invitation, a meeting of yours and an event of your own.
ACTIONS = {
    "decline": ("decline", None, None),
    "tentative": ("tentative", None, None),
    "cancel": ("decline", "cancel", "delete"),
    "move": (None, "move", "move"),
}
# What the summary calls each reason, in order (§12.11).
LEFT_WORDS = {
    "yours": "{n} yours",
    "not_yours": "{n} not yours",
    "all_day": "{n} all day",
    "stranger_invite": "{n} from strangers",
    "warning": "{n} with a warning",
    "already_so": "{n} already so",
    "no_free_slot": "{n} with no free slot",
    "begun": "{n} already begun",
    "unreadable": "{n} unreadable",
    "over_cap": "{n} past 20",
}
TOLD, NOT_TOLD = "Each organizer is told", "The organizers are not told"


def _count(n: int, what: str) -> str:
    return f"{n} {what}{'' if n == 1 else 's'}"


def _emailing(items: list[Mapping[str, Any]]) -> str:
    """Everyone these could email, each person once."""
    n = len({address.casefold() for item in items for address in item["notify"]})
    return f", emailing {n} {'person' if n == 1 else 'people'}"


def _at(moment: Mapping[str, Any], tz: ZoneInfo) -> datetime:
    return shapes.check_utc(moment["utc"]).astimezone(tz)


def _day(moment: datetime, year: bool = True) -> str:
    return f"{moment:%a} {moment.day} {moment:%b}{f' {moment.year}' if year else ''}"


def window_lines(window: Mapping[str, str], zone: str) -> list[str]:
    """ "Window: Fri 12 Dec 2026, 13:00 to 18:00" in ``zone``, which ends the line when it
    fits and otherwise has one of its own."""
    tz = ZoneInfo(zone)
    first, last = (shapes.check_utc(window[key]).astimezone(tz) for key in ("start", "end"))
    if first.date() == last.date():
        line = f"Window: {_day(first)}, {first:%H:%M} to {last:%H:%M}"
    else:
        opens = f"{_day(first, first.year != last.year)} {first:%H:%M}"
        line = f"Window: {opens} to {_day(last)} {last:%H:%M}"
    with_zone = f"{line} ({zone})"
    if display_width(with_zone) <= PROMPT_WIDTH:
        return [with_zone]
    return [line, f"Times in {zone}"]


def _subject(item: Mapping[str, Any]) -> str | None:
    return item["event"]["others_wrote"].get("subject")


def cancel_lines(items: list[Mapping[str, Any]], room: int) -> list[str]:
    """The meetings cancelled, by title, in at most ``room`` lines (1 or more), the last
    counting those it doesn't name."""
    shown = items if len(items) <= room else items[:room]
    rest = len(items) - len(shown)
    lines = [slot_line("Cancel ", _subject(item), width=PROMPT_WIDTH) for item in shown]
    if rest:
        after = f" and {rest} more, listed in the answer"
        lines[-1] = slot_line("Cancel ", _subject(shown[-1]), after, width=PROMPT_WIDTH)
    return lines


def move_lines(items: list[Mapping[str, Any]], room: int, zone: str) -> list[str]:
    """Each event moved with its new start, in at most ``room`` lines. A meeting always has
    its own, since it emails people that time: ``ValueError`` when they don't all fit. The
    person's own events have one each when there is room for all, and otherwise none."""
    meetings = [item for item in items if item["notify"]]
    if len(meetings) > room:
        raise ValueError(MOVE_FEWER)
    tz, lines = ZoneInfo(zone), []
    for item in items if len(items) <= room else meetings:
        to = _at(item["move_to"]["start"], tz)
        after = f" to {_day(to)} {to:%H:%M}"
        lines.append(slot_line("Move ", _subject(item), after, width=PROMPT_WIDTH))
    return lines


def summarize(plan: Mapping[str, Any]) -> list[str]:
    """``says`` for a clear_time plan (§12.11), at most 8 lines of ``PROMPT_WIDTH``. Every
    kind of effect is counted, with everyone it could email; then what is cancelled or
    moved, the window, the note, and what was left out."""
    items, zone, note = plan["items"], plan["zone"], plan["agent_wrote"]["note"]

    def doing(*actions: str) -> list[Mapping[str, Any]]:
        return [item for item in items if item["action"] in actions]

    cancelled, deleted, answered = doing("cancel"), doing("delete"), doing("decline", "tentative")
    moved = doing("move")
    meetings, own = ([i for i in moved if bool(i["notify"]) is emails] for emails in (True, False))
    effects = []
    if cancelled:
        what = _count(len(cancelled), "meeting") + _emailing(cancelled)
        effects.append(f"{events.CANT_UNDO}cancel {what}")
    if deleted:
        effects.append(f"{events.CANT_UNDO}delete {_count(len(deleted), 'event')} of your own")
    if answered:
        verb = "decline" if answered[0]["action"] == "decline" else "say tentative to"
        told = answered[0]["send_response"]
        effects.append(f"{events.CANT_UNDO}{verb} {_count(len(answered), 'invitation')}")
        effects.append(TOLD if told else NOT_TOLD)
    if meetings:
        what = _count(len(meetings), "meeting") + _emailing(meetings)
        effects.append(f"{events.CANT_UNDO}move {what}")
    if own:
        effects.append(f"Move {_count(len(own), 'event')} of your own")
    then = window_lines(plan["window"], zone) + rest_of_series.lines(items)
    if moved:
        hours = plan["working_hours"] == "yours"
        within = "your working hours" if hours else "09:00 to 17:00 on weekdays"
        others = "; others' time not known" if meetings else ""
        then.append(f"Within {within}{others}")
    if note is not None:
        then.append(events.shown_line("Note", note, colon=True))

    left = plan["left_out"]
    room = SAYS_MAX_LINES - len(effects) - len(then) - (1 if left else 0)
    named: list[str] = []
    if cancelled:
        if room < 1:
            # The fullest plan: who is told joins the line it is about, so that at least
            # one of the meetings cancelled is named.
            at = effects.index(TOLD if told else NOT_TOLD)
            whether = "each organizer told" if told else "organizers not told"
            effects[at - 1 : at + 1] = [f"{effects[at - 1]}, {whether}"]
            room += 1
        named = cancel_lines(cancelled, room)
    elif moved:
        named = move_lines(moved, room, zone)
        if own and len(named) < len(moved):
            # No line each: the line that counts them says from when.
            first = min(_at(item["move_to"]["start"], ZoneInfo(zone)) for item in own)
            effects[-1] += f", from {_day(first)} {first:%H:%M}"
    used = len(effects) + len(named) + len(then)
    out = many_events.left_lines(left, LEFT_WORDS, "event", min(2, SAYS_MAX_LINES - used))
    return [*effects, *named, *then, *out]


def _must(holds: object, rule: str) -> None:
    if not holds:
        raise ValueError(rule)


def _utc_span(span: Mapping[str, Any], name: str) -> Span:
    _must(set(span) == {"start", "end"}, f"{name} has a start and an end")
    start, end = shapes.check_utc(span["start"]), shapes.check_utc(span["end"])
    _must(start < end <= start + timedelta(days=WINDOW_DAYS, hours=1), f"{name} is too long")
    return start, end


def _check_moves(plan: Mapping[str, Any], to: Span) -> None:
    """Each new time is the event's own length, ahead, inside ``move_to``, and no two
    overlap."""
    made, placed = shapes.check_utc(plan["made"]), []
    for item in plan["items"]:
        new = item["move_to"]
        _must(set(new) == {"start", "end"}, "a new time has a start and an end")
        for when in new.values():
            _must(
                set(when) == {"utc", "local", "zone"} and when["zone"] == plan["zone"],
                "new times are in the plan's zone",
            )
        span = (shapes.check_utc(new["start"]["utc"]), shapes.check_utc(new["end"]["utc"]))
        was = [shapes.check_utc(item["event"][key]["utc"]) for key in ("start", "end")]
        _must(span[1] - span[0] == was[1] - was[0], "a moved event keeps its length")
        _must(to[0] <= span[0] and span[1] <= to[1], "a moved event goes inside move_to")
        _must(span[0] >= made + plans.PLAN_TTL, "a new time is ahead when the plan is approved")
        _must(not any(_overlap(span, other) for other in placed), "two go to the same time")
        placed.append(span)


def check(plan: Mapping[str, Any]) -> None:
    """The clear_time type's own strict check: what each ``how`` never does, and whom the
    tool never answers, is never in a stored plan."""
    how, note, account = plan["how"], plan["agent_wrote"]["note"], plan["account"]
    moving = how == "move"
    _must(set(plan["agent_wrote"]) == {"note"}, "the agent's words are a note")
    _must(moving is ("move_to" in plan), "only a move has somewhere to go")
    _must(moving is ("working_hours" in plan), "only a move keeps to working hours")
    window = _utc_span(plan["window"], "window")
    answer, meeting, own = ACTIONS[how]
    told = set()
    for item in plan["items"]:
        event, role = item["event"], item["role"]
        keys = _ITEM_KEYS | ({"move_to", "availability"} if moving else frozenset())
        _must(set(item) - {rest_of_series.KEY} == keys, "an item has exactly its own fields")
        _must(event["own_calendar"] is True, "only the primary calendar's events are taken")
        _must(event["type"] != "seriesMaster", "a window holds occurrences, never a series")
        _must(
            shapes.check_utc(event["start"]["utc"]) < window[1]
            and shapes.check_utc(event["end"]["utc"]) > window[0],
            "every event is in the window",
        )
        if role == "attendee":
            _must(answer is not None and item["action"] == answer, "not what this how does")
            organizer = event["organizer"]
            _must(
                organizer["known"] and not organizer["warnings"],
                "only someone you have written to is answered",
            )
            told.add(item["send_response"])
            emails = [organizer["address"]] if item["send_response"] else []
        else:
            does = meeting if event["attendees"] else own
            _must(does is not None and item["action"] == does, "not what this how does")
            _must(item["send_response"] is False, "only an answer sends a response")
            emails = invitees.told([], event["attendees"], account)
        _must(item["notify"] == emails, "notify is everyone who could be emailed")
        if moving:
            others = "others_unknown" if event["attendees"] else "no_attendees"
            _must(item["availability"] == others, "whose time isn't known is said")
    rest_of_series.check(plan["items"])
    _must(len(told) <= 1, "the organizers are all told, or none is")
    _must(note is None or (not moving and _reads_note(plan["items"])), "a note has a reader")
    if moving:
        to = _utc_span(plan["move_to"], "move_to")
        _must(not _overlap(window, to), "move_to is outside the window")
        _check_moves(plan, to)
    starts = [(i["event"]["start"]["utc"], i["event"]["id"]) for i in plan["items"]]
    _must(starts == sorted(starts), "events are in start order")
    many_events.check_left(plan)
    summarize(plan)


def _reads_note(items: Iterable[Mapping[str, Any]]) -> bool:
    return any(item["notify"] for item in items)


def _check_hours(value: object, where: str) -> None:
    if value not in ("yours", "default"):
        raise ValueError(f"{where}: must be yours or default")


FIELDS = {
    "left_out": many_events.counts_field(LEFT_WORDS),
    # Whose hours a move keeps to: the mailbox's, or Monday to Friday, 09:00 to 17:00.
    "working_hours": Field(_check_hours),
}
plans.register(
    "clear_time",
    plans.PlanKind(
        summarize=summarize, check=check, fields=FIELDS, item_fields=rest_of_series.FIELDS
    ),
)


# ── The plan tool ─────────────────────────────────────────────────────────


def _takes_time(row: Mapping[str, Any]) -> bool:
    """§12.11: an event not cancelled, not shown as free and not declined."""
    return (
        row.get("isCancelled") is not True
        and response_of(dict(row)) != "declined"
        and show_as_of(dict(row)) != "free"
    )


def _left_alone(row: Mapping[str, Any], how: str, span: Span | None, now: datetime) -> str | None:
    """Why an event in the window is left out, whoever else is on it, or ``None``."""
    answer, meeting, _ = ACTIONS[how]
    mine = row.get("isOrganizer")
    if mine is True and meeting is None:
        return "yours"
    if mine is False and answer is None:
        return "not_yours"
    if row.get("isAllDay") is True:
        return "all_day"
    if mine not in (True, False) or span is None:
        return "unreadable"
    return "begun" if span[0] <= now else None


def _told(row: Mapping[str, Any], account: str) -> list[str]:
    """Everyone a change to a meeting of the user's could email."""
    return invitees.told([], events.attendee_addresses(row), account)


def _item(
    row: Mapping[str, Any], how: str, tell: bool, account: str, series: Mapping[str, str]
) -> dict[str, Any]:
    """One event as the plan acts on it. ``ValueError`` for one nobody can read whole.
    ``series``: what ``rest_of_series.read`` found."""
    event = events.event_ref_of(row, own_calendar=True, account=account)
    answer, meeting, own = ACTIONS[how]
    if event["is_organizer"]:
        return {
            "event": event,
            "role": "organizer",
            "action": meeting if event["attendees"] else own,
            "notify": invitees.told([], event["attendees"], account),
            "send_response": False,
        }
    event["organizer"] = shapes.who(event["organizer"]["address"], known=True)
    item = {
        "event": event,
        "role": "attendee",
        "action": answer,
        "notify": [event["organizer"]["address"]] if tell else [],
        "send_response": tell,
    }
    if rest_of_series.reaches(answer, event["type"]):
        read = series.get(str(event["series_master_id"]), rest_of_series.UNREAD)
        item[rest_of_series.KEY] = read
    return item


async def plan_clear(
    graph_client: Any,
    *,
    window: str,
    how: str,
    move_to: str | None = None,
    note: str | None = None,
    tell_organizer: bool = True,
    config: Config,
    signed_in: str | None = None,
    loaded_tools: frozenset[str] = frozenset(),
    now: datetime | None = None,
    plan_store: PlanStore | None = None,
) -> dict:
    """Plan freeing a window (§12.11). Nothing is written: the plan is stored, unless it
    is blocked (§5.8) or there is nothing to do."""
    from outlook_mcp.intents.store import STORE

    plan_store = plan_store if plan_store is not None else STORE
    moment = (now or datetime.now(timezone.utc)).replace(microsecond=0)
    zone = private.write_zone(config.timezone)
    asked = _ask(window, how, move_to, note, tell_organizer, zone, moment)
    account = private.require_account(signed_in)
    tz, left = ZoneInfo(zone), Left()
    # D5: without mail_send an answer still works untold. A note can't go untold, so that
    # plan stays as asked and comes back blocked, as a cancellation or a move does.
    withheld = asked.tell and asked.note is None and mail_send_withheld(config)
    tell = asked.tell and not withheld

    spent = RequestBudget(budget.CEILINGS[TOOL])
    hours = taken = known = None
    new: frozenset[str] = frozenset()
    series: dict[str, str] = {}
    async with IntentGraph(graph_client.credential, spent) as graph:
        lookup = Lookup(
            graph=graph,
            sdk=counted(graph_client.sdk_client, spent, graph.limiter),
            now=moment,
            zone=zone,
            signed_in=account,
        )
        try:
            rows, more = await read_view(
                lookup,
                many_events.VIEW,
                *asked.window,
                change_meeting.EVENT_SELECT,
                pages=many_events.VIEW_PAGES,
            )
            if more:
                # 20 of more than 200 wouldn't free it, and the rest couldn't be counted.
                raise ValueError(TOO_MANY)
            found: list[tuple[dict, Span]] = []
            free = 0
            for row in many_events.unique(rows):
                span = _span(row, tz)
                if span is not None and not _overlap(span, asked.window):
                    continue  # it only touches the window
                if not _takes_time(row):
                    free += 1
                    continue
                reason = _left_alone(row, asked.how, span, moment)
                if reason is None and span is not None:
                    found.append((row, span))
                else:
                    left.add(row["id"], str(reason), row, span and span[0])
            found.sort(key=lambda pair: (pair[1][0], pair[0]["id"]))
            invitations = [row for row, _ in found if row["isOrganizer"] is False]
            answer = ACTIONS[asked.how][0]
            due = [row for row in invitations if response_of(row) != RESPONSE.get(str(answer))]
            if rest_of_series.reaches(answer, "occurrence"):
                # With the first page of sent mail, and what it and the searches leave.
                most = spent.limit - spent.spent - KNOWN_READS
                series = await rest_of_series.read(lookup.get_many_with_sent_table, due, most)
            if invitations:
                known = await many_events.written_to(lookup, invitations)
            mine = [row for row, _ in found if row["isOrganizer"] is True]
            if people := {a for row in mine for a in _told(row, account)}:
                new = await many_events.never_written_to(lookup, people)
            if asked.move_to is not None and found:
                hours = await _working_hours(graph, zone)
                taken = await _taken(graph, asked.move_to, tz)
        except BudgetExhausted:
            raise ValueError(
                f"Planning used up this call's {spent.limit} requests reading your calendar and "
                "sent mail."
            ) from None
        queries = list(graph.queries)

    working: list[Span] = []
    if asked.move_to is not None and hours is not None and taken is not None:
        # A plan can be approved until it expires: no new time may have passed by then.
        opens = max(asked.move_to[0], moment + plans.PLAN_TTL)
        closes = min(asked.move_to[1], taken.read_to or asked.move_to[1])
        working = _working_time((opens, closes), hours) if opens < closes else []
    busy = list(taken.spans.values()) if taken is not None else []
    items: list[dict] = []
    for row, span in found:
        ref, reason = row["id"], None
        if row["isOrganizer"] is False and known is not None:
            reason = many_events.held_back(row, known)
            if reason is None and response_of(row) == RESPONSE.get(str(ACTIONS[asked.how][0])):
                reason = "already_so"
        item, slot = None, None
        if reason is None:
            try:
                item = _item(row, asked.how, tell, account, series)
            except (TypeError, ValueError):
                reason = "unreadable"  # never planned on a guess
        if item is not None and len(items) == EVENTS_MAX:
            reason = "over_cap"
        elif item is not None and asked.how == "move":
            slot = nearest_slot(span, working, busy, tz)
            if slot is None:
                reason = "no_free_slot"
        if item is None or reason is not None:
            left.add(ref, str(reason), row, span[0])
            continue
        if slot is not None:
            busy.append(slot)
            item["move_to"] = {
                "start": shapes.when_at(slot[0], zone),
                "end": shapes.when_at(slot[1], zone),
            }
            others = bool(item["event"]["attendees"])
            item["availability"] = "others_unknown" if others else "no_attendees"
        items.append(item)
    if asked.note is not None and items and not _reads_note(items):
        raise ValueError(NOTE_FOR_NOBODY)

    plan = None
    if items:
        fields: dict[str, Any] = {}
        if asked.move_to is not None and hours is not None:
            fields["move_to"] = {k: shapes.utc(m) for k, m in _named(asked.move_to)}
            fields["working_hours"] = "yours" if hours.theirs else "default"
        plan = plans.make_plan(
            "clear_time",
            plan_id=plans.new_plan_id(),
            account=account,
            zone=zone,
            made=moment,
            items=items,
            skipped=left.skipped(),
            window={k: shapes.utc(m) for k, m in _named(asked.window)},
            how=asked.how,
            agent_wrote={"note": asked.note},
            left_out=left.counts(),
            **fields,
        )
    understood: dict[str, Any] = {
        "window": {k: shapes.utc(m) for k, m in _named(asked.window)},
        "how": asked.how,
        "zone": zone,
        "queries": queries,
        "not_covered": ["secondary_calendars"],
    }
    if hours is not None:
        understood["working_hours"] = (
            "the mailbox's" if hours.theirs else "not read: Monday to Friday, 09:00 to 17:00"
        )
    if free:
        understood["already_free"] = free
    if emailed := {a.lower() for item in items for a in item["notify"]}:
        understood["new_to_you"] = len(emailed & new)
    if withheld and any(item["role"] == "attendee" for item in items):
        understood["told"] = "allow_categories withholds mail_send"
    if known is not None and known.unsearched:
        understood["strangers_not_searched"] = len(known.unsearched)
    return many_events.answered(
        tool=TOOL,
        plan=plan,
        nothing=f"Nothing in this window to {'answer' if how == 'tentative' else how}.",
        section_name="events",
        rows=[_shown(n, item) for n, item in enumerate(items, 1)],
        left=left,
        understood=understood,
        config=config,
        plan_store=plan_store,
        moment=moment,
        requests=spent.spent,
        loaded_tools=loaded_tools,
    )


def _named(span: Span) -> Iterable[tuple[str, datetime]]:
    return zip(("start", "end"), span, strict=True)


def _shown(n: int, item: Mapping[str, Any]) -> dict:
    """One planned event as the answer lists it, under the number ``skip`` takes."""
    event = item["event"]
    row = {
        "n": n,
        "start": event["start"]["utc"],
        "end": event["end"]["utc"],
        "action": item["action"],
        "emails": len(item["notify"]),
    }
    if event["type"] in ONE_OF_A_SERIES:
        row["series"] = True
    if item["role"] == "attendee":
        row["organizer"] = event["organizer"]["address"]
    if "move_to" in item:
        row["move_to"] = {key: item["move_to"][key]["utc"] for key in ("start", "end")}
    return {**row, "others_wrote": event["others_wrote"]}


# ── Carrying it out ───────────────────────────────────────────────────────


def _change(item: Mapping[str, Any], note: str | None) -> dict:
    """One item as change_meeting acts on it. A note goes where it has a reader."""
    moving = item["action"] == "move"
    return many_events.one_change(
        item["event"],
        item["role"],
        "update" if moving else item["action"],
        item["notify"],
        send_response=item["send_response"],
        note=note if item["notify"] else None,
        move_to=item["move_to"] if moving else None,
    )


async def run_clear_time(
    graph: IntentGraph, claim: Claim, deadline: plans.ActDeadline
) -> list[dict]:
    """Free the window, one write an event: those that email nobody first, then the rest
    (§12.8), each in start order; one ``ItemResult`` each, in the plan's order."""
    plan = claim.plan
    items, note, tz = plan["items"], plan["agent_wrote"]["note"], ZoneInfo(plan["zone"])

    async def slots_still_free(graph: IntentGraph, ready: list[int]) -> many_events.Held:
        """The new times, held to ``move_to`` as it is now."""
        start, end = (shapes.check_utc(plan["move_to"][key]) for key in ("start", "end"))
        taken = await _taken(graph, (start, end), tz)
        held = {}
        for index in ready:
            to = items[index]["move_to"]
            slot = (shapes.check_utc(to["start"]["utc"]), shapes.check_utc(to["end"]["utc"]))
            if any(_overlap(slot, at) for at in taken.spans.values()):
                held[index] = ("failed", "slot_taken", SLOT_TAKEN)
            elif taken.read_to is not None and slot[1] > taken.read_to:
                held[index] = ("not_attempted", "slot_unconfirmed", SLOT_UNCONFIRMED)
        return held

    return await many_events.run(
        graph,
        claim,
        deadline,
        [_change(item, note) for item in items],
        order=lambda index: (bool(items[index]["notify"]), index),
        hold=slots_still_free if plan["how"] == "move" else None,
    )


act.register_runner("clear_time", run_clear_time)
