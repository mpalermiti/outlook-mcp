"""``outlook_answer_invites``: plan one answer to up to 20 invitations (contracts §5.4
answer_invites, §12.10).

A plan tool. It reads, builds a plan, stores it and writes nothing. The person approves
the plan's ``says`` lines, and an act tool answers exactly those invitations
(``run_answer_invites``, below, over ``many_events.run``).

**Which invitations.** Those named by ``event_ids``; or the unanswered ones of the next 30
days from one address (``from``), or from everyone the person has written to
(``all_known``). Only the primary calendar's, where invitations land: one named by its id
is looked for there (``still_on``).

**A stranger's is never answered,** whether or not the organizer would be told and
whatever was answered before: an organizer counts as known only when Sent Items holds a
letter to exactly that address (§2.5). What is left out is counted by reason on the
summary and listed in the answer.

**A series.** The calendar view gives occurrences. When the series itself is unanswered,
its occurrences are one item, the series, and answering it answers every one, as the
summary says. When it is answered, an unanswered occurrence is answered alone. With
``unless_clash`` a whole series is left out: its later occurrences can't be checked.
``event_ids`` can also name one occurrence of an unanswered series. Accepting it, or
answering it tentative, turns the rest tentative, and the summary says so
(``rest_of_series``).

**Who is told.** Each invitation's organizer, once, unless ``tell_organizer`` is false or
``mail_send`` is withheld (D5), and then nobody: such a plan is ``outlook_carry_out``'s.

All-day invitations are left out, as change_meeting leaves them: this version doesn't
answer them.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, replace
from datetime import date, datetime, timedelta, timezone
from typing import TYPE_CHECKING, Any
from zoneinfo import ZoneInfo

import httpx

from outlook_mcp.calendar_resolver import still_on
from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import (
    act,
    budget,
    change_meeting,
    many_events,
    plans,
    private,
    rest_of_series,
    shapes,
)
from outlook_mcp.intents import schedule as events
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.change_meeting import ONE_OF_A_SERIES, RESPONSE
from outlook_mcp.intents.many_events import EVENTS_MAX, Known, Left
from outlook_mcp.intents.people import plain_address
from outlook_mcp.intents.reading import (
    event_span,
    is_open_invite,
    read_view,
    response_of,
    show_as_of,
)
from outlook_mcp.intents.resolver import Lookup
from outlook_mcp.intents.says import PROMPT_WIDTH, SAYS_MAX_LINES, display_width
from outlook_mcp.intents.shapes import Field
from outlook_mcp.intents.transport import IntentGraph, counted
from outlook_mcp.permissions import mail_send_withheld
from outlook_mcp.validation import validate_graph_id

if TYPE_CHECKING:
    from outlook_mcp.config import Config
    from outlook_mcp.intents.store import Claim, PlanStore

TOOL = "outlook_answer_invites"
ANSWERS = ("accept", "decline", "tentative")
AHEAD = timedelta(days=30)  # the window catch_up's invites come from
CLASH_SPAN = timedelta(days=31)
# Where a series' next occurrence is looked for, from now or from its first date if that is
# later. Every one in the first stretch fits one page, a series being at most daily. The
# second takes more pages only for a daily or weekly one with none in the first.
NEXT_IN = (timedelta(days=0), timedelta(days=31), timedelta(days=change_meeting.LATER_DAYS))
Span = tuple[datetime, datetime]

CHOOSE_ONE = (
    "Choose the invitations one way: event_ids, from (an address), or all_known (true: "
    "everyone you have written to)."
)
NOT_AN_ID = 'event_ids takes 1 to 20 event ids: outlook_find(kind="event") finds them.'
NOT_AN_ADDRESS = (
    "from takes one address, like sam@example.com, not a name: "
    'outlook_find(kind="person") finds it.'
)
CLASH_ON_DECLINE = "unless_clash goes with accept or tentative: declining takes no time."
CLASH_TOO_FAR = "With unless_clash, answer invitations within 31 days at once."
SERIES_AND_OCCURRENCE = (
    "event_ids names a series and one of its occurrences, and answering the series answers "
    "every occurrence. Pass one or the other."
)
NOTHING = "There is no invitation here to answer."


# ── Typed input (§3, §12.10) ──────────────────────────────────────────────


@dataclass(frozen=True)
class Asked:
    """The call's arguments, checked before any request."""

    answer: str
    event_ids: list[str]
    organizer: str | None
    note: str | None
    unless_clash: bool
    tell: bool


def _ask(
    answer: object,
    event_ids: object,
    from_: object,
    all_known: object,
    note: object,
    unless_clash: object,
    tell_organizer: object,
) -> Asked:
    if answer not in ANSWERS:
        raise ValueError(f"answer is one of {', '.join(ANSWERS)}.")
    for name, value in (("unless_clash", unless_clash), ("tell_organizer", tell_organizer)):
        if not isinstance(value, bool):
            raise ValueError(f"{name} is true or false.")
    chosen = [event_ids is not None, from_ is not None, all_known is True]
    if sum(chosen) != 1:
        raise ValueError(CHOOSE_ONE)
    ids: list[str] = []
    if event_ids is not None:
        if not isinstance(event_ids, list) or not 1 <= len(event_ids) <= EVENTS_MAX:
            raise ValueError(NOT_AN_ID)
        try:
            ids = list(dict.fromkeys(validate_graph_id(entry) for entry in event_ids))
        except (TypeError, ValueError):
            raise ValueError(NOT_AN_ID) from None
    organizer = None
    if from_ is not None and (organizer := plain_address(from_)) is None:
        raise ValueError(NOT_AN_ADDRESS)
    words = change_meeting.note_of(note)
    if words is not None and not tell_organizer:
        raise ValueError(change_meeting.NOTE_NEEDS_A_RESPONSE)
    if unless_clash and answer == "decline":
        raise ValueError(CLASH_ON_DECLINE)
    return Asked(str(answer), ids, organizer, words, bool(unless_clash), bool(tell_organizer))


# ── Which invitations ─────────────────────────────────────────────────────


@dataclass(frozen=True)
class Invite:
    """One invitation that may be answered: the event an answer names, and when it takes
    place (a series', its next unanswered occurrence). For one occurrence, whether anyone
    has answered its series, once known (``rest_of_series``)."""

    row: dict
    span: Span
    series_response: str | None = None

    @property
    def start(self) -> datetime:
        return self.span[0]


def _span(row: Mapping[str, Any], tz: ZoneInfo) -> Span | None:
    start, end = event_span(dict(row), tz)
    return None if start is None or end is None else (start, end)


def _barred(row: Mapping[str, Any]) -> str | None:
    """Why an event can't be answered, whoever organizes it, or ``None``."""
    if row.get("isCancelled") is True:
        return "gone"
    if row.get("isOrganizer") is True:
        return "yours"
    if row.get("isAllDay") is True:
        return "all_day"
    return None if row.get("isOrganizer") is False else "unreadable"


async def _next_occurrences(
    graph: IntentGraph, series: list[Invite], tz: ZoneInfo, now: datetime
) -> dict[str, Span | None]:
    """When each series next takes place after ``now``: the earliest of every occurrence in
    the stretch, whatever order Graph gives them in, so each page is read. ``None`` for one
    with none ahead; one that couldn't be read whole is left out."""
    begins = {i.row["id"]: max(now, i.start) for i in series}
    found: dict[str, Span | None] = dict.fromkeys(begins)
    for since, until in zip(NEXT_IN, NEXT_IN[1:], strict=False):
        wanted = [ref for ref, span in found.items() if span is None]
        reads = []
        for ref in wanted:
            window = {
                "startDateTime": shapes.utc(begins[ref] + since),
                "endDateTime": shapes.utc(begins[ref] + until),
            }
            query = {**window, "$select": "id,start,end,isAllDay,isCancelled", "$top": 100}
            reads.append((f"{change_meeting.event_path(ref)}/instances", query))
        replies = await graph.get_many(reads)
        for ref, reply in zip(wanted, replies, strict=True):
            try:
                rows = await _every_row(graph, reply)
            except GraphAPIError:
                del found[ref]
                continue
            ahead = [
                span
                for r in rows
                if r.get("isCancelled") is not True and (span := _span(r, tz)) and span[0] > now
            ]
            found[ref] = min(ahead, default=None)
    return found


async def _every_row(graph: IntentGraph, page: dict | GraphAPIError) -> list[dict]:
    """The rows of ``page`` and of each page after it."""
    rows: list[dict] = []
    while True:
        if isinstance(page, GraphAPIError):
            raise page
        rows += page.get("value") or []
        link = page.get("@odata.nextLink")
        if not link:
            return rows
        page = await graph.follow(link)


async def _from_ids(
    lookup: Lookup, asked: Asked, tz: ZoneInfo, now: datetime, left: Left
) -> tuple[list[Invite], Known]:
    """The invitations ``event_ids`` names, each as it is: an occurrence's id answers that
    occurrence, a master's the whole series, from its next occurrence on."""
    graph = lookup.graph
    reads = [many_events.event_read(event_id) for event_id in asked.event_ids]
    replies = await lookup.get_many_with_sent_table(reads)
    errors = [r for r in replies if isinstance(r, GraphAPIError)]
    if len(errors) == len(replies) and all(e.status_code not in (400, 404) for e in errors):
        raise errors[0]  # nothing could be read at all: say why, rather than "left out"
    rows = []
    for event_id, reply in zip(asked.event_ids, replies, strict=True):
        if isinstance(reply, GraphAPIError):
            left.add(event_id, "gone" if reply.status_code == 404 else "unreadable")
        else:
            rows.append(reply)
    ahead: list[Invite] = []
    for row in many_events.unique(rows):
        span = _span(row, tz)
        reason = _barred(row) or (None if span else "unreadable")
        if reason is None and row.get("type") != "seriesMaster" and span[0] <= now:
            reason = "begun"  # it would be left alone when its turn came
        if reason is not None:
            left.add(row["id"], reason, row, span and span[0])
        else:
            ahead.append(Invite(row, span))
    named: list[Invite] = []
    there = await still_on(graph, [(i.row, None) for i in ahead])
    for invite, listed in zip(ahead, there, strict=True):
        if listed:
            named.append(invite)
        else:  # another calendar of the user's own, or someone else's
            left.add(invite.row["id"], "not_your_calendar", invite.row, invite.start)
    masters = {i.row["id"] for i in named if i.row.get("type") == "seriesMaster"}
    if any(i.row.get("seriesMasterId") in masters for i in named):
        raise ValueError(SERIES_AND_OCCURRENCE)
    known = await many_events.written_to(lookup, [i.row for i in named])
    named = _answerable(named, known, RESPONSE[asked.answer], left)
    found = [i for i in named if i.row["id"] not in masters]
    series = [i for i in named if i.row["id"] in masters]
    if asked.unless_clash:
        for invite in series:
            left.add(invite.row["id"], "series_unchecked", invite.row)
        return found, known
    coming = await _next_occurrences(graph, series, tz, now)
    for invite in series:
        ref = invite.row["id"]
        if span := coming.get(ref):
            found.append(Invite(invite.row, span))
        else:
            left.add(ref, "begun" if ref in coming else "unreadable", invite.row)
    return found, known


def _answerable(invites: list[Invite], known: Known, response: str, left: Left) -> list[Invite]:
    """Those from someone the person has written to, not answered this way already."""
    kept = []
    for invite in invites:
        reason = many_events.held_back(invite.row, known)
        if reason is None and response_of(invite.row) == response:
            reason = "already_so"
        if reason is None:
            kept.append(invite)
        else:
            left.add(invite.row["id"], reason, invite.row, invite.start)
    return kept


async def _from_view(
    lookup: Lookup, asked: Asked, rows: list[dict], tz: ZoneInfo, now: datetime, left: Left
) -> tuple[list[Invite], Known]:
    """The view's unanswered invitations that start from now on, each series once."""
    groups: dict[str, list[tuple[dict, Span]]] = {}
    for row in rows:
        span = _span(row, tz)
        if not is_open_invite(row) or (span is not None and span[0] <= now):
            continue
        if asked.organizer and many_events.organizer_address(row) != asked.organizer:
            continue
        if span is None or (reason := _barred(row)) is not None:
            left.add(row["id"], "unreadable" if span is None else reason, row, span and span[0])
            continue
        series = row.get("seriesMasterId") if row.get("type") in ONE_OF_A_SERIES else None
        groups.setdefault(series or row["id"], []).append((row, span))
    known = await many_events.written_to(lookup, [g[0][0] for g in groups.values()])
    found: list[Invite] = []
    series: dict[str, list[tuple[dict, Span]]] = {}
    for key, group in groups.items():
        first, span = group[0]
        reasons = [many_events.held_back(row, known) for row, _ in group]
        reason = next((r for r in reasons if r is not None), None)
        if reason is not None:
            left.add(key, reason, first, span[0])
        elif key == first["id"]:
            found.append(Invite(first, span))
        elif len(series) == EVENTS_MAX:
            # One read of the series there is room for: the ones after it are past 20.
            left.add(key, "over_cap", first, span[0])
        else:
            series[key] = group
    masters = await lookup.graph.get_many([many_events.event_read(key) for key in series])
    for (key, group), master in zip(series.items(), masters, strict=True):
        first, span = group[0]
        if isinstance(master, GraphAPIError):
            gone = master.status_code == 404
            left.add(key, "gone" if gone else "unreadable", first, span[0])
            continue
        # What is answered is the master, so it is held to everything the rest were.
        reason = _barred(master) or many_events.held_back(master, known)
        if reason is not None or master.get("type") != "seriesMaster":
            left.add(key, reason or "unreadable", first, span[0])
        elif response_of(master) not in ("none", "notResponded"):
            found += [Invite(row, span, rest_of_series.ANSWERED) for row, span in group]
        elif asked.unless_clash:
            left.add(key, "series_unchecked", first, span[0])
        else:
            found.append(Invite(master, span))
    return found, known


async def _with_their_series(graph: IntentGraph, invites: list[Invite], most: int) -> list[Invite]:
    """The invitations, each occurrence named by its id with whether anyone has answered its
    series. One request, the last of the call and with what requests are left (``most``): a
    series that can't be read never costs the plan, and the summary says it "may" change.
    Nor does it cost time: a 429 or a 503 is taken as it comes, not waited out."""
    due = [i.row for i in invites if i.series_response is None]
    waits, graph.wait_when_throttled = graph.wait_when_throttled, False
    try:
        found = await rest_of_series.read(graph.get_many, due, most)
    except (GraphAPIError, httpx.HTTPError):
        found = {}
    finally:
        graph.wait_when_throttled = waits
    return [
        replace(i, series_response=found.get(i.row.get("seriesMasterId"), rest_of_series.UNREAD))
        if i.series_response is None
        else i
        for i in invites
    ]


# ── Clashes ───────────────────────────────────────────────────────────────


def _takes_time(row: dict) -> bool:
    """Whether the user is busy with an event: it shows busy, away or working elsewhere, or
    tentative unless that is only the block Outlook places for an unanswered invitation."""
    if row.get("isCancelled") is True or response_of(row) == "declined":
        return False
    shown = show_as_of(row)
    return shown != "free" and not (shown == "tentative" and is_open_invite(row))


def _overlap(a: Span, b: Span) -> bool:
    return a[0] < b[1] and b[0] < a[1]


def _without_clashes(
    invites: list[Invite], rows: list[dict], more: bool, tz: ZoneInfo, left: Left
) -> list[Invite]:
    """The invitations that overlap nothing the user is busy with, nor an earlier one kept
    here. A whole series is never among them: it can't be checked past what was read, and
    was left out (``series_unchecked``). ``more``: the view held more than was read, so one
    that ends after the last start read can't be checked either, and is left out."""
    blocks = [(row, span) for row in rows if _takes_time(row) and (span := _span(row, tz))]
    read_to = _span(rows[-1], tz) if more and rows else None
    kept: list[Invite] = []
    for invite in invites:
        ref = invite.row["id"]
        found = [
            row["id"] for row, span in blocks if row["id"] != ref and _overlap(span, invite.span)
        ]
        found += [k.row["id"] for k in kept if _overlap(k.span, invite.span)]
        if found:
            left.add(ref, "clash", invite.row, invite.start, clashes_with=found[:5])
        elif more and (read_to is None or invite.span[1] > read_to[0]):
            left.add(ref, "unreadable", invite.row, invite.start)
        else:
            kept.append(invite)
    return kept


# ── The plan type (§5.4) ──────────────────────────────────────────────────

_ITEM_KEYS = frozenset({"event", "organizer", "answer", "send_response", "clashes_with", "notify"})
_SERIES_KEYS = frozenset({"next", "last_day"})
# What the summary calls each reason, in order (§12.10).
LEFT_WORDS = {
    "stranger_invite": "{n} from strangers",
    "warning": "{n} with a warning",
    "already_so": "{n} already answered",
    "yours": "{n} yours",
    "not_your_calendar": "{n} on other calendars",
    "series_unchecked": "{n} series not fully checked",
    "clash": "{n} clashing",
    "all_day": "{n} all day",
    "gone": "{n} cancelled or gone",
    "begun": "{n} already begun",
    "unreadable": "{n} unreadable",
    "over_cap": "{n} past 20",
}
_ANSWER_WORDS = {"accept": "accept", "decline": "decline", "tentative": "say tentative to"}


def effect(answer: str, n: int) -> str:
    """ "Can't be undone: accept 4 invitations"."""
    many = f"{n} invitation{'' if n == 1 else 's'}"
    return f"{events.CANT_UNDO}{_ANSWER_WORDS[answer]} {many}"


def told_line(told: bool) -> str:
    return "Each organizer is told" if told else "The organizers are not told"


def _more(n: int) -> str:
    return f"{n} more organizer{'' if n == 1 else 's'}"


def _last_line(opening: str, parts: list[str]) -> str:
    """As many of ``parts`` as one line holds in full, ending with a count of the rest."""
    whole = opening + ", ".join(parts)
    if display_width(whole) <= PROMPT_WIDTH:
        return whole
    named: list[str] = []
    for part in parts:
        rest = len(parts) - len(named) - 1
        trial = opening + ", ".join([*named, part]) + (f", and {_more(rest)}" if rest else "")
        if display_width(trial) <= PROMPT_WIDTH:
            named.append(part)
    if named:
        return f"{opening}{', '.join(named)}, and {_more(len(parts) - len(named))}"
    if opening == _OPENINGS[0]:
        n = len(parts)
        return f"From {n} organizer{'' if n == 1 else 's'}, listed in the answer"
    return f"And {_more(len(parts))}"


_OPENINGS = ("From: ", "Also from: ")


def organizer_lines(addresses: Iterable[str], room: int) -> list[str]:
    """The organizers, the one with the most invitations first, each with how many when
    more than one, in at most ``room`` lines. Each is named in full; the last line ends
    "and N more organizers" when they don't all fit, and the answer lists every one."""
    many = sorted(Counter(addresses).items(), key=lambda pair: (-pair[1], pair[0]))
    rest = [address if n == 1 else f"{address} ({n})" for address, n in many]
    lines: list[str] = []
    while rest and len(lines) < room:
        opening = _OPENINGS[min(len(lines), 1)]
        if len(lines) == room - 1:
            return [*lines, _last_line(opening, rest)]
        named: list[str] = []
        for part in rest:
            if display_width(opening + ", ".join([*named, part])) <= PROMPT_WIDTH:
                named.append(part)
        if not named:  # none fits a line of its own
            return [*lines, _last_line(opening, rest)]
        lines.append(opening + ", ".join(named))
        rest = [part for part in rest if part not in named]
    return lines


def _day(moment: datetime, year: bool) -> str:
    return f"{moment:%a} {moment.day} {moment:%b}{f' {moment.year}' if year else ''}"


def _when(item: Mapping[str, Any]) -> datetime:
    """When an invitation starts: for a series, its first occurrence answered here."""
    return shapes.check_utc((item.get("next") or item["event"]["start"])["utc"])


def dates_line(items: list[Mapping[str, Any]], zone: str) -> str:
    """ "Between Mon 8 Dec and Fri 19 Dec 2026", in ``zone``, which ends the line when it
    fits; ", and later" when a series answered here goes on after the last date shown."""
    tz = ZoneInfo(zone)
    days = sorted(_when(item).astimezone(tz) for item in items)
    first, last = days[0], days[-1]
    if first.date() == last.date():
        line = f"On {_day(last, True)}"
    else:
        line = f"Between {_day(first, first.year != last.year)} and {_day(last, True)}"
    ends = [item["last_day"] for item in items if "last_day" in item]
    if any(end is None or date.fromisoformat(end) > last.date() for end in ends):
        line += ", and later"
    with_zone = f"{line} ({zone})"
    return with_zone if display_width(with_zone) <= PROMPT_WIDTH else line


def summarize(plan: Mapping[str, Any]) -> list[str]:
    """``says`` for an answer_invites plan (§12.10), at most 8 lines of ``PROMPT_WIDTH``.
    The organizers get at least two lines, or one when a plan answers both a whole series
    and an occurrence of another, with a note and something left out. What was left out gets
    a second one only when there is room: neither ever refuses a plan."""
    items, note = plan["items"], plan["agent_wrote"]["note"]
    first = [effect(plan["answer"], len(items)), told_line(plan["send_response"])]
    then = [dates_line(items, plan["zone"])]
    if n := sum(1 for item in items if item["event"]["type"] == "seriesMaster"):
        each = "every occurrence" if n == 1 else "every occurrence of each"
        then.append(f"Includes {n} series: {each} is answered")
    then += rest_of_series.lines(items)
    if note is not None:
        then.append(events.shown_line("Note", note, colon=True))
    room = SAYS_MAX_LINES - len(first) - len(then)
    addresses = [str(plain_address(item["organizer"]["address"])) for item in items]
    people = organizer_lines(addresses, room - (1 if plan["left_out"] else 0))
    left = many_events.left_lines(
        plan["left_out"], LEFT_WORDS, "invitation", min(2, room - len(people))
    )
    return [*first, *people, *then, *left]


def _must(holds: object, rule: str) -> None:
    if not holds:
        raise ValueError(rule)


def check(plan: Mapping[str, Any]) -> None:
    """The answer_invites type's own strict check: one answer, told or not, for every item,
    and what the tool never plans is never in a stored plan."""
    answer, told, note = plan["answer"], plan["send_response"], plan["agent_wrote"]["note"]
    _must(set(plan["agent_wrote"]) == {"note"}, "the agent's words are a note")
    _must(note is None or told, "only a response carries a note")
    _must(not (plan["unless_clash"] and answer == "decline"), "declining takes no time")
    masters = {i["event"]["id"] for i in plan["items"] if i["event"]["type"] == "seriesMaster"}
    _must(not (plan["unless_clash"] and masters), "a series can't be checked for every clash")
    for item in plan["items"]:
        event, organizer = item["event"], item["organizer"]
        series = event["type"] == "seriesMaster"
        _must(
            set(item) - {rest_of_series.KEY}
            == _ITEM_KEYS | (_SERIES_KEYS if series else frozenset()),
            "an answer has exactly its own fields",
        )
        _must((item["answer"], item["send_response"]) == (answer, told), "one answer for all")
        _must(event["is_organizer"] is False, "you can't answer a meeting you organize")
        _must(event["own_calendar"] is True, "only the primary calendar's are answered")
        _must(event["organizer"] == organizer, "the organizer is the event's")
        known = organizer["known"] and not organizer["warnings"]
        _must(
            known and plain_address(organizer["address"]),
            "only someone you have written to is answered",
        )
        _must(item["notify"] == ([organizer["address"]] if told else []), "notify is who is told")
        _must(item["clashes_with"] == [], "what clashes is left out")
        _must(event["series_master_id"] not in masters, "a series answers its occurrences")
    rest_of_series.check(plan["items"])
    starts = [(_when(item), item["event"]["id"]) for item in plan["items"]]
    _must(starts == sorted(starts), "invitations are in start order")
    many_events.check_left(plan)
    summarize(plan)


def _day_or_none(value: object, where: str) -> None:
    if value is not None:
        shapes.check_date(value, where)


FIELDS = {"left_out": many_events.counts_field(LEFT_WORDS)}
ITEM_FIELDS = {
    # A series' first occurrence answered here, and the last date it can fall on for the
    # person (null when it has none, or Graph gives only a count).
    "next": Field(shapes.check_when),
    "last_day": Field(_day_or_none),
    **rest_of_series.FIELDS,
}
plans.register(
    "answer_invites",
    plans.PlanKind(summarize=summarize, check=check, fields=FIELDS, item_fields=ITEM_FIELDS),
)


# ── The plan tool ─────────────────────────────────────────────────────────


def _last_day(master: Mapping[str, Any], zone: str) -> str | None:
    """The last date a series can fall on in ``zone``: its range's, a day later when the
    series is kept in another zone, where its date can differ from the person's."""
    span = (master.get("recurrence") or {}).get("range") or {}
    if span.get("type") != "endDate":
        return None
    try:
        last = date.fromisoformat(str(span.get("endDate"))[:10])
    except ValueError:
        return None
    if events.zone_of(span.get("recurrenceTimeZone")) != zone:
        last += timedelta(days=1)
    return last.isoformat()


def _item(invite: Invite, asked: Asked, tell: bool, zone: str, account: str) -> dict:
    event = events.event_ref_of(invite.row, own_calendar=True, account=account)
    event["organizer"] = shapes.who(event["organizer"]["address"], known=True)
    item = {
        "event": event,
        "organizer": event["organizer"],
        "answer": asked.answer,
        "send_response": tell,
        "clashes_with": [],
        "notify": [event["organizer"]["address"]] if tell else [],
    }
    if event["type"] == "seriesMaster":
        item["next"] = shapes.when_at(invite.start, zone)
        item["last_day"] = _last_day(invite.row, zone)
    if rest_of_series.reaches(asked.answer, event["type"]):
        # None for an occurrence from the view that doesn't name its series.
        item[rest_of_series.KEY] = invite.series_response or rest_of_series.UNREAD
    return item


async def plan_answers(
    graph_client: Any,
    *,
    answer: str,
    event_ids: list[str] | None = None,
    from_: str | None = None,
    all_known: bool | None = None,
    note: str | None = None,
    unless_clash: bool = False,
    tell_organizer: bool = True,
    config: Config,
    signed_in: str | None = None,
    loaded_tools: frozenset[str] = frozenset(),
    now: datetime | None = None,
    plan_store: PlanStore | None = None,
) -> dict:
    """Plan one answer to many invitations (§12.10). Nothing is written: the plan is
    stored, unless it is blocked (§5.8) or there is nothing to answer."""
    from outlook_mcp.intents.store import STORE

    plan_store = plan_store if plan_store is not None else STORE
    moment = (now or datetime.now(timezone.utc)).replace(microsecond=0)
    zone = private.write_zone(config.timezone)
    asked = _ask(answer, event_ids, from_, all_known, note, unless_clash, tell_organizer)
    account = private.require_account(signed_in)
    tz, left = ZoneInfo(zone), Left()
    # D5: without mail_send an answer still works untold. A note can't go untold, so that
    # plan stays as asked and comes back blocked.
    withheld = asked.tell and asked.note is None and mail_send_withheld(config)
    tell = asked.tell and not withheld

    spent = RequestBudget(budget.CEILINGS[TOOL])
    more = False
    async with IntentGraph(graph_client.credential, spent) as graph:
        lookup = Lookup(
            graph=graph,
            sdk=counted(graph_client.sdk_client, spent, graph.limiter),
            now=moment,
            zone=zone,
            signed_in=account,
        )
        try:
            if asked.event_ids:
                found, known = await _from_ids(lookup, asked, tz, moment, left)
                found.sort(key=lambda invite: (invite.start, invite.row["id"]))
                if asked.unless_clash and found:
                    first, last = found[0].start, max(i.span[1] for i in found)
                    if last - first > CLASH_SPAN:
                        raise ValueError(CLASH_TOO_FAR)
                    rows, more = await _view(lookup, first, last)
                if asked.answer != "decline":
                    found = await _with_their_series(graph, found, spent.limit - spent.spent)
            else:
                rows, more = await _view(lookup, moment, moment + AHEAD)
                found, known = await _from_view(lookup, asked, rows, tz, moment, left)
                found.sort(key=lambda invite: (invite.start, invite.row["id"]))
        except BudgetExhausted:
            raise ValueError(
                f"Planning used up this call's {spent.limit} requests reading the invitations, "
                "your calendar and sent mail. Name fewer at once."
            ) from None
        queries = list(graph.queries)
    if asked.unless_clash and found:
        found = _without_clashes(found, rows, more, tz, left)

    items = []
    for invite in found:
        if len(items) == EVENTS_MAX:
            left.add(invite.row["id"], "over_cap", invite.row, invite.start)
            continue
        try:
            items.append(_item(invite, asked, tell, zone, account))
        except (TypeError, ValueError):
            # No version, or someone on it nobody can name: never planned on a guess.
            left.add(invite.row["id"], "unreadable", invite.row, invite.start)
    plan = None
    if items:
        plan = plans.make_plan(
            "answer_invites",
            plan_id=plans.new_plan_id(),
            account=account,
            zone=zone,
            made=moment,
            items=items,
            skipped=left.skipped(),
            answer=asked.answer,
            unless_clash=asked.unless_clash,
            send_response=tell,
            agent_wrote={"note": asked.note},
            left_out=left.counts(),
        )
    understood: dict[str, Any] = {"answer": asked.answer, "zone": zone, "queries": queries}
    if not asked.event_ids:
        understood |= {"from": asked.organizer} if asked.organizer else {"all_known": True}
        understood["until"] = shapes.utc(moment + AHEAD)
        if more:
            understood["not_read"] = many_events.NOT_ALL_READ
    if withheld:
        understood["told"] = "allow_categories withholds mail_send"
    if known.unsearched:
        understood["strangers_not_searched"] = len(known.unsearched)
    rows_shown = [
        {
            "n": n,
            "start": shapes.utc(_when(item)),
            "organizer": item["organizer"]["address"],
            **({"series": True} if item["event"]["type"] == "seriesMaster" else {}),
            "others_wrote": item["event"]["others_wrote"],
        }
        for n, item in enumerate(items, 1)
    ]
    return many_events.answered(
        tool=TOOL,
        plan=plan,
        nothing=NOTHING,
        section_name="invites",
        rows=rows_shown,
        left=left,
        understood=understood,
        config=config,
        plan_store=plan_store,
        moment=moment,
        requests=spent.spent,
        loaded_tools=loaded_tools,
    )


async def _view(lookup: Lookup, start: datetime, end: datetime) -> tuple[list[dict], bool]:
    rows, more = await read_view(
        lookup,
        many_events.VIEW,
        start,
        end,
        change_meeting.EVENT_SELECT,
        pages=many_events.VIEW_PAGES,
    )
    return many_events.unique(rows), more


# ── Carrying it out ───────────────────────────────────────────────────────


async def run_answer_invites(
    graph: IntentGraph, claim: Claim, deadline: plans.ActDeadline
) -> list[dict]:
    """Answer each invitation, in start order; one ``ItemResult`` each."""
    note = claim.plan["agent_wrote"]["note"]
    changes = [
        many_events.one_change(
            item["event"],
            "attendee",
            item["answer"],
            item["notify"],
            send_response=item["send_response"],
            note=note,
            starts=item.get("next"),
        )
        for item in claim.plan["items"]
    ]
    return await many_events.run(graph, claim, deadline, changes)


act.register_runner("answer_invites", run_answer_invites)
