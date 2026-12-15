"""``outlook_schedule``: plan an event (contracts §5.4 schedule, §12.6, §12.12).

A plan tool. It reads, builds a plan, stores it (``store.STORE``) and writes nothing.
The person approves the plan's ``says`` lines, and an act tool carries out exactly the
stored plan (``run_schedule``, below).

**What a plan does.** One event:

- **create:** a new event, on your default calendar or another you name;
- **update_by_key:** ``key`` is a booking reference kept on the event
  (``calendar_read``'s EventKey). When one event on that calendar carries it, the plan
  changes that event instead of adding a second: its title and times, and its place,
  note and free/busy when given. A key no event carries that is an event's own id is
  refused (7a eval, B032): planned as a create, it would add a second event. An event
  booked without a key is ``outlook_change_meeting``'s to move.

**Overlaps** are events that really overlap the new time: one that only touches it,
ending as it starts or starting as it ends, is no conflict (7a eval, B032).

**Who it reaches** (7b-2 step 3). An event of your own with no attendees reaches no one,
and ``outlook_carry_out`` carries it out. A plan with ``people``, one for a calendar
someone else owns, or one that changes an event with attendees, emails people or writes
where someone else sees it: it routes ``far_reaching`` (§5.2), needs ``mail_send``, and
``outlook_carry_out_far_reaching`` carries it out. ``people`` are addresses (``find``
resolves a name), checked against Sent Items (``invitees``); your own address, on your
own calendar, and anyone already on the event are left out, and ``not_invited`` says so.

**Times are typed** (§3): ``start`` and ``end`` are instants (2026-12-04T15:00 in the
configured zone, an offset or ``Z``, ``+2h``), not before today; ``length`` is a duration
(``45m``, ``2h``; 5 minutes to 24 hours). The event is anchored in the configured zone
(a legacy abbreviation falls back to UTC, as the classic writes do). A date alone (an
all-day event), a repeating event and an online meeting are not built yet.

**What the person reads** (``summarize``): at most 8 lines (``SAYS_MAX_LINES``) of
``PROMPT_WIDTH`` columns, so the summary fits an 80x24 approval prompt with no line
wrapped (P-UI1; 8 since Claude Code 2.1.346 drew two more rows on the prompt). A plan is
one event, with nothing to aggregate, so one that would need more is refused, never cut,
and told what to leave out (``TOO_LONG``): without the place, the note and a free/busy
change, every plan that reaches no one fits. One that reaches people opens with its
effect, "Can't be undone: …", names every new invitee in full and counts those already
on the event; the people get whatever the other lines leave, and past 8 the refusal says
to invite fewer, or to change the event and add the people as two plans. The title,
place and note are the agent's words, a calendar's name the user's, and the keyed
event's subject someone's: each sits in its line's «…» slot (§5.1). Times, the zone,
counts and addresses are server text. After the review of #299: a title or place the
slot would change is refused (``as_shown``), so what is written is what was shown; a
note cut to fit gives its length; a change says "New note" (it replaces the old one) and
a changed free/busy what it was.

**Carrying it out** (``run_schedule``; §5.10 to §5.12). Whose calendar it is is read
again: anything but what the plan said refuses. A create looks for this plan's marker
first, then POSTs once, carrying the marker, ``transactionId`` and the people invited.
When Graph doesn't say whether the POST took, the marker is looked for once more, and
the POST is never sent again. An update reads the event again: gone, edited since (its
etag), or other attendees (or none given) refuses the plan; one already as planned is
``already_so``; otherwise one PATCH with ``If-Match``, which for a meeting carries only
what changes, and the attendees it now has with the people added. The receipt records
what undo needs: the created event and its etag, or the fields changed as they were, in
the event's own zone, the note in its own format, and a digest of what undo compares, as
the PATCH left it (``event_content``), so undo can tell Outlook.com's own later save of
the event from an edit (live fix of #299). Invitations and changes people were emailed,
and an event on someone else's calendar, are ``cannot_undo`` entries beside it.
"""

from __future__ import annotations

import base64
import hashlib
import json
import re
import unicodedata
from collections.abc import Mapping
from datetime import datetime, timedelta, timezone
from typing import TYPE_CHECKING, Any
from urllib.parse import quote
from zoneinfo import ZoneInfo

import httpx

from outlook_mcp._windows_zones import WINDOWS_TO_IANA
from outlook_mcp.calendar_resolver import (
    fetch_all_calendars,
    named_calendar,
    pick_calendar_for_write,
)
from outlook_mcp.errors import GraphAPIError, PlanRefusedError
from outlook_mcp.intents import (
    act,
    budget,
    invitees,
    plans,
    preconditions,
    private,
    receipts,
    shapes,
)
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.draft_summary import Unshowable
from outlook_mcp.intents.envelope import (
    build_envelope,
    build_next,
    others_wrote,
    section,
    suggestion,
)
from outlook_mcp.intents.resolver import Lookup
from outlook_mcp.intents.says import (
    PROMPT_WIDTH,
    SAYS_MAX_LINES,
    cleaned,
    display_width,
    slot_line,
    unshowable,
)
from outlook_mcp.intents.shapes import Field
from outlook_mcp.intents.transport import IntentGraph, counted
from outlook_mcp.tools.calendar_read import EVENT_KEY_PROPERTY_ID
from outlook_mcp.validation import (
    has_control_characters,
    validate_email,
    validate_event_key,
    validate_graph_id,
)

if TYPE_CHECKING:
    from outlook_mcp.config import Config
    from outlook_mcp.intents.store import Claim, PlanStore

TOOL = "outlook_schedule"
SHOW_AS = ("free", "tentative", "busy", "oof", "workingElsewhere")
_SHOW_AS_WORDS = {
    "free": "free",
    "tentative": "tentative",
    "busy": "busy",
    "oof": "out of office",
    "workingElsewhere": "working elsewhere",
}
SPAN_MAX = timedelta(days=14)
_LENGTH = re.compile(r"([0-9]{1,4})([mh])", re.IGNORECASE)
LENGTH_MIN = timedelta(minutes=5)
LENGTH_MAX = timedelta(hours=24)
TITLE_MAX = 255
PLACE_MAX = 255
BODY_MAX = 20_000
CONFLICTS_MAX = 10
EVENT_SELECT = (
    "id,subject,start,end,location,showAs,attendees,isOrganizer,organizer,type,"
    "seriesMasterId,isCancelled,isAllDay,originalStartTimeZone,originalEndTimeZone"
)
CALENDAR_SELECT = "id,isDefaultCalendar,owner"
_ITEM_KEYS = frozenset(
    {
        "op",
        "calendar_id",
        "calendar_name",
        "own_calendar",
        "fields",
        "attendees",
        "marker",
        "from_message_id",
        "availability",
        "conflicts",
        "notify",
    }
)
_FIELD_KEYS = frozenset({"agent_wrote", "start", "end", "online", "recurrence", "show_as", "key"})


# ── Typed input (§3) ──────────────────────────────────────────────────────


def instant(value: object, what: str, zone: str, now: datetime) -> datetime:
    """A typed instant as UTC; a date alone (an all-day event) is not built yet."""
    if private.is_date_only(value):
        raise ValueError(
            f"{what}: a date alone would make an all-day event, which this version doesn't "
            "plan. Pass a time: 2026-12-04T09:00."
        )
    return private.due_time(value, what, zone, now)["utc"]


def length_of(value: object) -> timedelta:
    """``45m`` or ``2h``: 5 minutes to 24 hours (§3.1 ``duration``)."""
    found = _LENGTH.fullmatch(value.strip()) if isinstance(value, str) else None
    if found is None:
        raise ValueError("length is minutes or hours: 45m, 90m, 2h.")
    amount = int(found.group(1))
    span = timedelta(minutes=amount) if found.group(2).lower() == "m" else timedelta(hours=amount)
    if not LENGTH_MIN <= span <= LENGTH_MAX:
        raise ValueError("length is 5 minutes to 24 hours.")
    return span


def as_shown(text: str, what: str) -> str:
    """A title or place exactly as the summary's «…» slot shows it, or refused (review of
    #299, nit 8): the slot takes out what a person can't read, so text holding any of it
    would be written other than it was approved. NFC and runs of spaces are taken as the
    slot shows them, since that changes no letter. An emoji's variation selector or
    joiner is shown, so kept (round 2, N2); the refusal names what it found."""
    shown = " ".join(unicodedata.normalize("NFC", text).split())
    if cleaned(shown) != shown:
        raise ValueError(_unshowable(shown, what))
    return shown


_EMOJI_PART_CODES = ("U+FE0E", "U+FE0F", "U+200D", "U+20E3", *(f"U+1F3F{c}" for c in "BCDEF"))


def _unknown(char: str) -> bool:
    """A code point this Python's Unicode table doesn't know yet: unassigned, and not a
    noncharacter (which no version will assign)."""
    code = ord(char)
    nonchar = 0xFDD0 <= code <= 0xFDEF or code & 0xFFFE == 0xFFFE
    return unicodedata.category(char) == "Cn" and not nonchar


def _unshowable(text: str, what: str) -> str:
    named = unshowable(text) or ["characters the summary would change"]
    listing = ", ".join(named[:5]) + (f" and {len(named) - 5} more" if len(named) > 5 else "")
    hint = ""
    if any(code.startswith(_EMOJI_PART_CODES) for code in named):
        hint = (
            " A variation selector, skin tone, keycap mark or zero-width joiner is kept only "
            "inside an emoji, which holds at most three joiners."
        )
    # Round 3, F3: an emoji newer than this Python's Unicode table can't be told from
    # an unassigned code point, so the summary can't vouch for how it is drawn.
    unknown = [f"U+{ord(c):04X}" for c in dict.fromkeys(text) if _unknown(c)]
    if unknown:
        hint += (
            f" This server's Unicode table (Unicode {unicodedata.unidata_version}) doesn't "
            f"know {', '.join(unknown[:5])} yet, so it can't tell how "
            f"{'it is' if len(unknown) == 1 else 'they are'} drawn."
        )
    return (
        f"{what} holds {listing}, which the summary can't show as written. Write it "
        f"without {'it' if len(named) == 1 else 'them'}.{hint}"
    )


def _note(body: object) -> str | None:
    if body is None:
        return None
    if not isinstance(body, str):
        raise ValueError("body must be text.")
    text = body.strip()
    if len(text) > BODY_MAX:
        raise ValueError(f"body is {len(text)} characters; at most {BODY_MAX}.")
    if has_control_characters(re.sub(r"[\r\n\t]", "", text)):
        raise ValueError("body must not hold control characters.")
    return text or None


# ── Reading events (raw Graph JSON) ───────────────────────────────────────


def property_filter(property_id: str, value: str) -> str:
    """The events carrying ``value`` in a hidden property: the key or a plan's marker
    (§5.12; ``find_events_by_key``'s shape, its quotes doubled)."""
    literal = value.replace("'", "''")
    return (
        f"singleValueExtendedProperties/Any(ep: ep/id eq '{property_id}' "
        f"and ep/value eq '{literal}')"
    )


def _events_path(calendar_id: str | None) -> str:
    """Where a calendar's events are: ``/me/events`` is the default calendar's."""
    if calendar_id is None:
        return "/me/events"
    return f"/me/calendars/{quote(calendar_id, safe='')}/events"


def _view_path(calendar_id: str | None) -> str:
    if calendar_id is None:
        return "/me/calendarView"
    return f"/me/calendars/{quote(calendar_id, safe='')}/calendarView"


def zone_of(name: object) -> str | None:
    """A Graph zone name (Windows or IANA) as an IANA key this server knows, or None."""
    if not isinstance(name, str) or not name:
        return None
    zone = "UTC" if name in ("UTC", "Etc/UTC") else WINDOWS_TO_IANA.get(name, name)
    try:
        return shapes.check_zone(zone)
    except ValueError:
        return None


def when_of(value: object, zone_name: object = None) -> dict | None:
    """Graph's ``{dateTime, timeZone}`` as a ``When``, shown in ``zone_name`` (the event's
    own zone) when this server knows it, else as Graph gave it."""
    when = private.when_from_graph(value)
    zone = zone_of(zone_name)
    if when is None or zone is None:
        return when
    return shapes.when_at(shapes.check_utc(when["utc"]), zone)


def attendee_addresses(row: Mapping[str, Any]) -> list[str]:
    """Every attendee's address as Graph gave it, an empty string when it gave none: a
    list that is empty only when the event has no attendees at all (fail closed). A
    reply without ``attendees``, or with something other than a list there, counts as
    one attendee nobody can name (review of #299, nit 7): never as nobody."""
    listed = row.get("attendees")
    if not isinstance(listed, list):
        return [""]
    found = []
    for attendee in listed:
        email = attendee.get("emailAddress") if isinstance(attendee, Mapping) else None
        address = email.get("address") if isinstance(email, Mapping) else None
        found.append(address if isinstance(address, str) else "")
    return found


def organizer_of(row: Mapping[str, Any], account: str) -> dict:
    email = (row.get("organizer") or {}).get("emailAddress") or {}
    address = email.get("address")
    try:
        return shapes.who(validate_email(address), known=True)
    except (TypeError, ValueError):
        if row.get("isOrganizer") is True:
            return shapes.who(account, known=True)
        raise ValueError("The event's organizer has no address this server can read.") from None


def event_ref_of(row: Mapping[str, Any], *, own_calendar: bool, account: str) -> dict:
    """An ``EventRef`` (§5.3) for a read event. An attendee whose address can't be read
    refuses it: dropping one would make a meeting look like an event with nobody on it."""
    etag = private.etag(row.get("@odata.etag"))
    if etag is None:
        raise ValueError("Graph returned the event without its version (etag).")
    if not isinstance(row.get("attendees"), list):
        raise ValueError(
            "Graph returned the event without its attendees, so a change to it could email "
            "someone this plan can't name. Try again, or change it in Outlook."
        )
    attendees = attendee_addresses(row)
    try:
        attendees = [validate_email(a) for a in attendees]
    except ValueError:
        raise ValueError(
            "The event has an attendee whose address can't be read, so a change to it could "
            "email someone this plan can't name. Change it in Outlook."
        ) from None
    start = private.when_from_graph(row.get("start"))
    end = private.when_from_graph(row.get("end"))
    if start is None or end is None:
        raise ValueError("Graph returned the event without times this server can read.")
    return shapes.event_ref(
        id=shapes.check_id(row.get("id")),
        etag=etag,
        series_master_id=row.get("seriesMasterId") or None,
        type=row.get("type") if row.get("type") in shapes.EVENT_TYPES else "singleInstance",
        is_organizer=row.get("isOrganizer") is True,
        own_calendar=own_calendar,
        start=start,
        end=end,
        organizer=organizer_of(row, account),
        attendees=attendees,
        subject=row.get("subject"),
    )


def owns(calendar: Mapping[str, Any], default: Mapping[str, Any] | None) -> bool:
    """Whether a calendar (Graph JSON) is the user's own: ``calendar_resolver``'s rule. The
    default calendar is; any other is when its owner's address is the default calendar's.
    Anything that can't be compared counts as someone else's."""
    if calendar.get("isDefaultCalendar") is True:
        return True

    def owner(cal: Mapping[str, Any] | None) -> str | None:
        address = ((cal or {}).get("owner") or {}).get("address")
        return address.lower() if isinstance(address, str) and address else None

    theirs, mine = owner(calendar), owner(default)
    return theirs is not None and mine is not None and theirs == mine


async def calendar_of(graph: IntentGraph, path: str) -> tuple[bool, str | None]:
    """Read a calendar (``/me/calendars/{id}``, or ``/me/events/{id}/calendar``): whether
    it is the user's own, and its id, ``None`` for the default one. A 403 on either read
    counts as someone else's; any other failure is raised, so nothing is written on a
    guess."""
    try:
        calendar = await graph.get(path, {"$select": CALENDAR_SELECT}, ids=False)
        if calendar.get("isDefaultCalendar") is True:
            return True, None
        default = await graph.get("/me/calendar", {"$select": "owner"}, ids=False)
    except GraphAPIError as error:
        if error.status_code == 403:
            return False, None
        raise
    return owns(calendar, default), calendar.get("id")


async def calendar_is_own(graph: IntentGraph, path: str) -> bool:
    """Whether the calendar at ``path`` is the user's own (``calendar_of``)."""
    return (await calendar_of(graph, path))[0]


# ── The plan type (§5.4) ──────────────────────────────────────────────────


def _date_time(moment: datetime) -> str:
    return f"{moment:%a} {moment.day} {moment:%b %Y}"


def span_text(start: Mapping[str, Any], end: Mapping[str, Any], zone: str) -> str:
    """ "On Fri 4 Dec 2026, 15:00 to 16:00", or "From … to …" across days, in ``zone``."""
    tz = ZoneInfo(zone)
    first = shapes.check_utc(start["utc"]).astimezone(tz)
    last = shapes.check_utc(end["utc"]).astimezone(tz)
    if first.date() == last.date():
        return f"On {_date_time(first)}, {first:%H:%M} to {last:%H:%M}"
    return f"From {_date_time(first)} {first:%H:%M} to {_date_time(last)} {last:%H:%M}"


CANT_UNDO = "Can't be undone: "
OWNER_SEES = "On someone else's calendar: its owner sees it"


def _titled(whole: str, short: str, title: str) -> list[str]:
    """``whole«title»``, or, when the slot would cut the title, ``short`` and the title on
    a line of its own, which gives its length if that cuts it too: an invitation's title
    goes to everyone invited, so the approver knows when more is written than shown."""
    line = slot_line(whole, title, width=PROMPT_WIDTH)
    if line == f"{whole}«{title}»":
        return [line]
    return [short, shown_line("Title", title, colon=True)]


def _effect(item: Mapping[str, Any]) -> list[str]:
    """What the plan adds or changes, opening with "Can't be undone: " when undo can't
    reverse it: anyone is emailed, or the event is on someone else's calendar."""
    title, own = item["fields"]["agent_wrote"]["subject"], item["own_calendar"]
    n = len(item["notify"])
    emailed = f"{n} {'person' if n == 1 else 'people'}"
    if item["op"] == "create":
        if n:
            return _titled(
                f"{CANT_UNDO}invite {emailed} to ", f"{CANT_UNDO}invite {emailed}", title
            )
        if not own:
            return _titled(f"{CANT_UNDO}add the event ", f"{CANT_UNDO}add this event", title)
        where = "your calendar" if item["calendar_id"] is None else "another of your calendars"
        return [shown_line("Add", title, f" to {where}")]
    change = "Change the event "
    lines = []
    if n:
        lines.append(f"{CANT_UNDO}email this change to {emailed}")
    elif not own:
        change = f"{CANT_UNDO}change the event "
    lines.append(
        slot_line(change, item["existing"]["others_wrote"].get("subject"), width=PROMPT_WIDTH)
    )
    if renames(item):
        lines.append(shown_line("Rename it", title))
    return lines


def _people_lines(item: Mapping[str, Any]) -> list[str]:
    """Every new invitee in full, or a refusal that says where to add them instead."""
    try:
        return invitees.lines(
            item["attendees"], item.get("looks_like", []), "Invites: ", "Also invites: "
        )
    except Unshowable as error:
        raise ValueError(CANT_NAME.format(reason=error)) from None


def summarize(plan: Mapping[str, Any]) -> list[str]:
    """``says`` for a schedule plan: what is added or changed, where, when, what else the
    person should know, then who is invited, each line within ``PROMPT_WIDTH``."""
    (item,) = plan["items"]
    fields, zone = item["fields"], plan["zone"]
    width = PROMPT_WIDTH
    lines = _effect(item)
    if item["calendar_id"] is not None:
        before = "Calendar: " if item["own_calendar"] else "Someone else's calendar: "
        lines.append(slot_line(before, item["calendar_name"], width=width))
    if not item["own_calendar"]:
        lines.append(OWNER_SEES)
    span = span_text(fields["start"], fields["end"], zone)
    with_zone = f"{span} ({zone})"
    if display_width(with_zone) <= width:
        lines.append(with_zone)
    else:
        lines += [span, f"Times in {zone}"]
    if item["op"] == "update_by_key":
        existing = item["existing"]
        was = span_text(existing["start"], existing["end"], zone)
        if was != span:
            lines.append(f"Was {was[0].lower()}{was[1:]}")
    if fields["agent_wrote"]["location"] is not None:
        lines.append(shown_line("Where", fields["agent_wrote"]["location"], colon=True))
    if fields["agent_wrote"]["body"] is not None:
        opening = "New note" if item["op"] == "update_by_key" else "Note"
        lines.append(shown_line(opening, fields["agent_wrote"]["body"], colon=True))
    status = []
    show, was = fields["show_as"], item.get("existing_show_as")
    if item["op"] == "update_by_key" and was != show:
        # A free/busy Graph gave as unknown, or one not in the list, says so (N5).
        status.append(f"show as {_SHOW_AS_WORDS[show]} (was {_SHOW_AS_WORDS.get(was, 'unknown')})")
    elif show != "busy":
        status.append(f"show as {_SHOW_AS_WORDS[show]}")
    if item["conflicts"]:
        n = len(item["conflicts"])
        many = f"{n} or more" if n >= CONFLICTS_MAX else str(n)
        status.append(f"overlaps {many} other event{'' if n == 1 else 's'}")
    joined = "; ".join(status)
    for text in [joined] if display_width(joined) <= width else status:
        if text:
            lines.append(text[0].upper() + text[1:])
    lines += _people_lines(item)
    if len(lines) > SAYS_MAX_LINES:
        raise ValueError(_too_long(item))
    return lines


_TOO_MANY_LINES = (
    "This plan needs more lines than one approval shows, and a summary never hides what a plan does"
)
TOO_LONG = (
    f"{_TOO_MANY_LINES}. Plan fewer changes at once: leave out the place, the note or show_as."
)
# The line budget at 8 with people (§12.12): the people get what the other lines leave.
INVITE_FEWER = (
    f"{_TOO_MANY_LINES} or who it invites. Invite fewer people here, or add them in "
    "Outlook, or leave out the place, the note or show_as."
)
CHANGE_THEN_INVITE = (
    f"{_TOO_MANY_LINES} or who it invites. Make the change and add the people as two plans. "
    "If the people alone are too many, invite fewer at once, or add them in Outlook."
)
CHANGE_LESS = (
    f"{_TOO_MANY_LINES}. Change fewer things at once: leave out the place, the note or "
    "show_as, or change the title and the time in two plans."
)
CANT_NAME = (
    "This plan can't name everyone it would invite ({reason}), so nothing was planned. "
    "Invite them in Outlook."
)


def _too_long(item: Mapping[str, Any]) -> str:
    """What to do about a plan that needs a ninth line."""
    if item["attendees"]:
        return INVITE_FEWER if item["op"] == "create" else CHANGE_THEN_INVITE
    if item["op"] == "update_by_key" and (item["notify"] or not item["own_calendar"]):
        return CHANGE_LESS
    return TOO_LONG


# Review of #299, round 3, F5: a plan of one event can't hold fewer items.
TOO_LARGE = (
    "The note makes this plan larger than the 64 KiB one plan may hold, so nothing was "
    "planned. Shorten body (an emoji takes four bytes, most letters one or two), or leave "
    "it out and add the note in Outlook."
)
# Round 3, F4: why a title given on a change made no "Rename it" line.
TITLE_KEPT = (
    "Taken as the event's own title: it differs only in what the summary doesn't show, so "
    "the event isn't renamed. To change only that, rename it in Outlook."
)


def shown_line(label: str, text: str, after: str = "", *, colon: bool = False) -> str:
    """``label«text»after`` ("Add «…» to your calendar", "Where: «…»" with ``colon``).

    When the slot doesn't show ``text`` exactly as it is written, the line gives its
    length, so the approver knows more is written than shown: "Note (1,240 characters):
    «…»" (review of #299, nit 9), and for a title or place cut to fit, "Add (212
    characters) «…» to your calendar", "Where (160 characters): «…»" (round 2, N5). A
    note's length is also given when the slot takes anything out of it, line breaks
    included (N4): a note is the agent's text and, unlike a title, may hold them."""
    opening = f"{label}{': ' if colon else ' '}"
    line = slot_line(opening, text, after, width=PROMPT_WIDTH)
    if line == f"{opening}«{text}»{after}":
        return line
    n = len(text)
    counted = f"{label} ({n:,} character{'' if n == 1 else 's'}){': ' if colon else ' '}"
    return slot_line(counted, text, after, width=PROMPT_WIDTH)


def renames(item: Mapping[str, Any]) -> bool:
    """Whether the plan writes the event's title: always for a create; for a change, only
    when the title differs from the keyed event's subject once both are cleaned (round
    2, N2). Otherwise the PATCH leaves ``subject`` out and the event keeps its own."""
    if item["op"] != "update_by_key":
        return True
    old = item["existing"]["others_wrote"].get("subject")
    return item["fields"]["agent_wrote"]["subject"] != cleaned(old)


def notify_of(item: Mapping[str, Any], account: str) -> list[str]:
    """Everyone the plan would email (§5.4): the people it invites and, for a change to
    an event, everyone already on it but you."""
    there = (item.get("existing") or {}).get("attendees") or []
    return invitees.told(item["attendees"], there, account)


def _availability(attendees: list, existing: Mapping[str, Any] | None) -> str:
    return "others_unknown" if attendees or (existing or {}).get("attendees") else "no_attendees"


def check(plan: Mapping[str, Any]) -> None:
    """The schedule type's own strict check: every field agrees with the others."""
    (item,) = plan["items"]
    op = item.get("op")
    wanted = _ITEM_KEYS | ({"existing", "existing_show_as"} if op == "update_by_key" else set())
    if set(item) - {"looks_like"} != wanted:
        raise ValueError("a schedule item has exactly its own fields")
    if op not in shapes.SCHEDULE_OPS:
        raise ValueError("a schedule item creates or updates by key")
    fields = item["fields"]
    if set(fields) != _FIELD_KEYS:
        raise ValueError("a schedule item's fields are exactly its own")
    words = fields["agent_wrote"]
    if set(words) != {"subject", "location", "body"}:
        raise ValueError("the agent's words are the subject, location and body")
    if not isinstance(words["subject"], str) or not words["subject"].strip():
        raise ValueError("an event has a subject")
    # What is written is what the summary shows (nit 8, N2).
    for text in (words["subject"], words["location"]):
        if text is not None and cleaned(text) != text:
            raise ValueError("a title or place is written as the summary shows it")
    if fields["online"] is not False or fields["recurrence"] is not None:
        raise ValueError("online meetings and repeating events are not built yet")
    start, end = fields["start"], fields["end"]
    for when in (start, end):
        if set(when) != {"utc", "local", "zone"} or when["zone"] != plan["zone"]:
            raise ValueError("an event's times are in the plan's zone")
    first, last = shapes.check_utc(start["utc"]), shapes.check_utc(end["utc"])
    if not first < last <= first + SPAN_MAX:
        raise ValueError("an event ends after it starts, within 14 days")
    if item["marker"] != plans.plan_marker(plan["plan_id"], 0):
        raise ValueError("the marker names this plan")
    if item["from_message_id"] is not None:
        raise ValueError("an event from a message is not built yet")
    if (item["calendar_id"] is None) != (item["calendar_name"] is None):
        raise ValueError("a calendar is named exactly when one is chosen")
    if item["calendar_id"] is None and item["own_calendar"] is not True:
        raise ValueError("the default calendar is your own")
    if not all(isinstance(a, Mapping) for a in item["attendees"]):
        raise ValueError("attendees are Whos")
    invitees.check(item["attendees"], item.get("looks_like", []))
    invited = preconditions.attendee_set(item["attendees"])
    if item["own_calendar"] is True and plan["account"].strip().casefold() in invited:
        raise ValueError("you are not invited to an event on your own calendar")
    existing = item.get("existing")
    if op == "update_by_key":
        if invited & preconditions.attendee_set(existing["attendees"]):
            raise ValueError("someone already on the event is not invited again")
        if fields["key"] is None:
            raise ValueError("an update by key has its key")
        if existing["is_organizer"] is not True or existing["type"] != "singleInstance":
            raise ValueError("only a single event you organize is changed by key")
        if existing["own_calendar"] is not item["own_calendar"]:
            raise ValueError("the event is on the plan's calendar")
    if item["notify"] != notify_of(item, plan["account"]):
        raise ValueError("notify is everyone the plan would email")
    if item["availability"] != _availability(item["attendees"], existing):
        raise ValueError("availability follows the attendees")
    if len(item["conflicts"]) > CONFLICTS_MAX:
        raise ValueError(f"at most {CONFLICTS_MAX} conflicts")
    for conflict in item["conflicts"]:
        if set(conflict) != {"id", "start", "end"}:
            raise ValueError("a conflict is {id, start, end}")
        if existing is not None and conflict["id"] == existing["id"]:
            raise ValueError("an event doesn't overlap itself")
    summarize(plan)


def _show_as_read(value: object, where: str) -> None:
    if value not in (*SHOW_AS, "unknown"):
        raise ValueError(f"{where}: is not a free/busy status Graph gives")


ITEM_FIELDS = {
    "calendar_name": Field(shapes.plain_text(255, optional=True)),
    # The keyed event's free/busy as read, for "Show as busy (was free)" (nit 9).
    "existing_show_as": Field(_show_as_read),
    "looks_like": invitees.LOOKS_LIKE,
}
plans.register(
    "schedule", plans.PlanKind(summarize=summarize, check=check, item_fields=ITEM_FIELDS)
)


# ── The plan tool ─────────────────────────────────────────────────────────


async def _find_by_key(
    graph: IntentGraph, calendar_id: str | None, key: str, *, note: bool = False
) -> dict | None:
    """The one event on the calendar carrying ``key``, or None. Two refuse: which one the
    person means is theirs to say. A repeating one, or one they don't organize, is
    refused too: those are ``outlook_change_meeting``'s.
    ``note``: read its note too, in its own format, to check its receipt can keep it (N3)."""
    body = await graph.get(
        _events_path(calendar_id),
        {
            "$filter": property_filter(EVENT_KEY_PROPERTY_ID, key),
            "$select": EVENT_SELECT + (",body" if note else ""),
            "$top": 2,
        },
    )
    rows = [r for r in body.get("value") or [] if isinstance(r, Mapping)]
    if len(rows) > 1:
        raise ValueError(
            f"2 events carry the key {key}. Change one by hand, or give each booking its own key."
        )
    if not rows:
        return None
    row = rows[0]
    if row.get("type") != "singleInstance" or row.get("isAllDay") is True:
        raise ValueError(
            f"The event with the key {key} repeats or lasts all day, which this version doesn't "
            "change."
        )
    if row.get("isOrganizer") is not True:
        raise ValueError(
            f"The event with the key {key} is a meeting you don't organize: answer it with "
            "outlook_change_meeting."
        )
    if row.get("isCancelled") is True:
        raise ValueError(f"The event with the key {key} is cancelled. Delete it by hand first.")
    return row


async def conflicts_on(
    graph: IntentGraph, calendar_id: str | None, start: datetime, end: datetime, skip: str | None
) -> tuple[list[dict], set[str]]:
    """Busy, tentative or away events on the same calendar that overlap, up to 10: ids
    and times for the plan, subjects (someone's words) for the answer only. The view also
    gives an event that only touches the new one, ending as it starts (7a eval, B032):
    that is no overlap, so it is left out. With them, the id of every event the view
    gave, for ``_is_an_event_id``."""
    body = await graph.get(
        _view_path(calendar_id),
        {
            "startDateTime": shapes.when_at(start, "UTC")["utc"],
            "endDateTime": shapes.when_at(end, "UTC")["utc"],
            "$select": "id,subject,start,end,showAs,isCancelled",
            "$top": CONFLICTS_MAX + 1,
        },
    )
    found, seen = [], set()
    for row in body.get("value") or []:
        if not isinstance(row, Mapping):
            continue
        if isinstance(row.get("id"), str):
            seen.add(row["id"])
        if row.get("id") == skip:
            continue
        if row.get("isCancelled") is True or row.get("showAs") == "free":
            continue
        first, last = (
            private.when_from_graph(row.get("start")),
            private.when_from_graph(row.get("end")),
        )
        try:
            event_id = shapes.check_id(row.get("id"))
        except ValueError:
            continue
        if first is None or last is None:
            continue
        if shapes.check_utc(last["utc"]) <= start or shapes.check_utc(first["utc"]) >= end:
            continue
        found.append({"id": event_id, "start": first, "end": last, "subject": row.get("subject")})
    return found[:CONFLICTS_MAX], seen


ID_MALFORMED = "ErrorInvalidIdMalformed"
KEY_IS_AN_EVENT_ID = (
    "key is your own booking reference, not an event id. To change an existing event, pass "
    'its id to outlook_change_meeting (meeting=<the id>, do="update").'
)


def _checked_key(key: object) -> str:
    """The key, checked whole. One that fails as a key but could be a Graph id (longer
    than a key can be, as many Outlook.com event ids are, or with ``=``, ``+`` or ``/``)
    is an event's id: "Invalid event key" alone invites booking again without it, which
    adds the duplicate B032 found, so it gets the plain refusal."""
    try:
        return validate_event_key(key)  # type: ignore[arg-type]
    except ValueError:
        if isinstance(key, str):
            try:
                validate_graph_id(key)
            except ValueError:
                pass
            else:
                raise ValueError(KEY_IS_AN_EVENT_ID) from None
        raise


async def _is_an_event_id(graph: IntentGraph, key: str, seen: set[str]) -> bool:
    """Whether a key no event carries is an event's own id (7a eval, B032: an agent found
    the event, passed its id as key to move it, and the plan added a second one). An id
    the calendar view just gave answers at once. Otherwise a key that can be a Graph id is
    read once as an event: a 404, or a 400 saying it is no id at all (``ID_MALFORMED``),
    says it isn't one, and any other failure fails the plan, as any read does. A booking
    key a person chose resolves only if it really is an event's id, and an answer that is
    no single item (a key such as ``delta`` names a route) is no event."""
    if key in seen:
        return True
    try:
        validate_graph_id(key)
    except ValueError:
        return False
    try:
        body = await graph.get(f"/me/events/{quote(key, safe='')}", {"$select": "id"})
    except GraphAPIError as error:
        if error.status_code == 404 or (
            error.status_code == 400 and error.error_code == ID_MALFORMED
        ):
            return False
        raise
    return isinstance(body, Mapping) and isinstance(body.get("id"), str) and "value" not in body


def same_times(row: Mapping[str, Any], fields: Mapping[str, Any]) -> bool:
    start = private.when_from_graph(row.get("start"))
    end = private.when_from_graph(row.get("end"))
    return (
        start is not None
        and end is not None
        and start["utc"] == fields["start"]["utc"]
        and end["utc"] == fields["end"]["utc"]
    )


def place_of(row: Mapping[str, Any]) -> str:
    return ((row.get("location") or {}).get("displayName")) or ""


def _already_so(existing_row: Mapping[str, Any], item: Mapping[str, Any]) -> bool:
    """Whether the keyed event already is what the plan would make it (nothing to do),
    its people aside."""
    fields = item["fields"]
    words = fields["agent_wrote"]
    if words["body"] is not None:
        return False
    return (
        same_times(existing_row, fields)
        and (not renames(item) or existing_row.get("subject") == words["subject"])
        and (words["location"] is None or place_of(existing_row) == words["location"])
        and existing_row.get("showAs") == fields["show_as"]
    )


def _to_invite(
    addresses: list[str], existing: Mapping[str, Any] | None, own: bool, account: str
) -> tuple[list[str], list[dict]]:
    """The people to add, and those left out with why: yourself, on your own calendar
    (you organize the event), and anyone already on it, who keeps their answer."""
    there = preconditions.attendee_set((existing or {}).get("attendees"))
    invited, left_out = [], []
    for address in addresses:
        why = None
        if own and address == account.strip().casefold():
            why = "your_own_address"
        elif address in there:
            why = "already_on_the_event"
        if why is None:
            invited.append(address)
        else:
            left_out.append({"address": address, "why": why})
    return invited, left_out


NOTE_TOO_LONG = (
    "The event's note is {n:,} characters, more than an undo receipt keeps ({cap:,}), so "
    "replacing it couldn't be undone. Leave out body, or change the note in Outlook."
)


def _check_undoable(row: Mapping[str, Any], item: Mapping[str, Any]) -> None:
    """What a change replaces must fit its receipt (round 2, N3): checked when planning,
    so a change the person approves is never failed afterwards as ``unrecordable``."""
    note = row.get("body") if isinstance(row.get("body"), Mapping) else {}
    content = note.get("content") if isinstance(note.get("content"), str) else ""
    cap = shapes.RESTORE_TEXT_CAPS["body"]
    if item["fields"]["agent_wrote"]["body"] is not None and len(content) > cap:
        raise ValueError(NOTE_TOO_LONG.format(n=len(content), cap=cap))
    try:
        receipts.updated(
            "event",
            item["existing"]["id"],
            was=was_of(row, item),
            etag_after=item["existing"]["etag"],
        )
    except (TypeError, ValueError) as error:
        raise ValueError(
            f"This change couldn't be undone: what it replaces can't be kept in an undo "
            f"receipt ({error}). Leave out body or place, or change the event in Outlook."
        ) from None


async def plan_schedule(
    graph_client: Any,
    *,
    title: str,
    start: str,
    end: str | None = None,
    length: str | None = None,
    place: str | None = None,
    body: str | None = None,
    show_as: str | None = None,
    key: str | None = None,
    people: list[str] | None = None,
    calendar: str | None = None,
    config: Config,
    signed_in: str | None = None,
    loaded_tools: frozenset[str] = frozenset(),
    now: datetime | None = None,
    plan_store: PlanStore | None = None,
) -> dict:
    """Plan one event (§5.4) and answer with the plan and its ``plan_id``.

    Every argument is checked before any request, but for a title the summary can't
    show on a change by ``key``: it may be the keyed event's own subject, which isn't
    renamed (round 2, N2), so it is checked once the event is read. Nothing is written:
    the plan is stored, unless it is blocked (§5.8) or the keyed event already is as
    planned.
    """
    from outlook_mcp.intents.store import STORE

    plan_store = plan_store if plan_store is not None else STORE
    moment = (now or datetime.now(timezone.utc)).replace(microsecond=0)
    given_title = private.one_line(title, "title", TITLE_MAX)
    held: ValueError | None = None
    try:
        subject = as_shown(given_title, "title")
    except ValueError as error:
        if key is None:
            raise
        subject, held = cleaned(given_title), error
    zone = private.write_zone(config.timezone)
    first = instant(start, "start", zone, moment)
    if (end is None) == (length is None):
        raise ValueError("Pass end (a time) or length (45m, 2h): one of them.")
    last = first + length_of(length) if length is not None else instant(end, "end", zone, moment)
    if not first < last:
        raise ValueError("end must be after start.")
    if last - first > SPAN_MAX:
        raise ValueError("An event lasts at most 14 days.")
    location = (
        None if place is None else as_shown(private.one_line(place, "place", PLACE_MAX), "place")
    )
    note = _note(body)
    if show_as is not None and show_as not in SHOW_AS:
        raise ValueError(f"show_as is one of: {', '.join(SHOW_AS)}.")
    if key is not None:
        key = _checked_key(key.strip() if isinstance(key, str) else key)
    addresses = invitees.parse(people, "people")
    account = private.require_account(signed_in)

    spent = RequestBudget(budget.CEILINGS[TOOL])
    async with IntentGraph(graph_client.credential, spent) as graph:
        sdk = counted(graph_client.sdk_client, spent, graph.limiter)
        try:
            calendar_id = calendar_name = None
            own = True
            trimmed = named_calendar(calendar)
            if trimmed is not None:
                found, theirs = pick_calendar_for_write(await fetch_all_calendars(sdk), trimmed)
                calendar_id, own = shapes.check_id(found.id), not theirs
                calendar_name = shapes.check_plain(
                    " ".join(str(found.name or trimmed).split()), "calendar", 255
                )
                if getattr(found, "is_default_calendar", None) is True:
                    calendar_id = calendar_name = None
            existing_row = (
                await _find_by_key(graph, calendar_id, key, note=note is not None) if key else None
            )
            conflicts, seen = await conflicts_on(
                graph, calendar_id, first, last, (existing_row or {}).get("id")
            )
            if key and existing_row is None and await _is_an_event_id(graph, key, seen):
                raise ValueError(KEY_IS_AN_EVENT_ID)
            existing = (
                event_ref_of(existing_row, own_calendar=own, account=account)
                if existing_row
                else None
            )
            invited, not_invited = _to_invite(addresses, existing, own, account)
            there = existing["attendees"] if existing else []
            checked = None
            if invited or there:
                lookup = Lookup(graph=graph, sdk=sdk, now=moment, zone=zone, signed_in=account)
                checked = await invitees.look_up(lookup, invited, there)
        except BudgetExhausted:
            raise ValueError(
                f"Planning used up this call's {spent.limit} requests reading your calendars "
                "and sent mail."
            ) from None
        queries = list(graph.queries)

    if show_as is None:
        live_show = (existing_row or {}).get("showAs")
        show_as = live_show if live_show in SHOW_AS else "busy"
    attendees = checked.whos if checked else []
    plan_id = plans.new_plan_id()
    item: dict[str, Any] = {
        "op": "update_by_key" if existing else "create",
        "calendar_id": calendar_id,
        "calendar_name": calendar_name,
        "own_calendar": own,
        "fields": {
            "agent_wrote": {"subject": subject, "location": location, "body": note},
            "start": shapes.when_at(first, zone),
            "end": shapes.when_at(last, zone),
            "online": False,
            "recurrence": None,
            "show_as": show_as,
            "key": key,
        },
        "attendees": attendees,
        "marker": plans.plan_marker(plan_id, 0),
        "from_message_id": None,
        "availability": _availability(attendees, existing),
        "conflicts": [{k: c[k] for k in ("id", "start", "end")} for c in conflicts],
    }
    if checked and checked.looks_like:
        item["looks_like"] = checked.looks_like
    if existing:
        item["existing"] = existing
        live_show = existing_row.get("showAs")
        item["existing_show_as"] = live_show if live_show in SHOW_AS else "unknown"
    item["notify"] = notify_of(item, account)
    # A title the summary can't show passes only as the keyed event's own, not renamed.
    if held is not None and (not existing or not subject or renames(item)):
        raise held
    understood = {
        "op": item["op"],
        "start": item["fields"]["start"],
        "end": item["fields"]["end"],
        "zone": zone,
        "key": key,
        "calendar": calendar_name,
        "people": invited,
        "queries": queries,
    }
    if not_invited:
        understood["not_invited"] = not_invited
    if checked and checked.unconfirmed:
        # First time by the sent table alone: only five are searched for (as compose).
        understood["first_time_unconfirmed"] = checked.unconfirmed
    if there:
        understood["new_to_you"] = checked.new_to_you
    if existing and not renames(item) and existing["others_wrote"].get("subject") != subject:
        understood["title"] = TITLE_KEPT
    conflict_items = [
        {
            "id": c["id"],
            "start": c["start"]["utc"],
            "end": c["end"]["utc"],
            "others_wrote": others_wrote(subject=c["subject"]),
        }
        for c in conflicts
    ]
    sections = [section("conflicts", conflict_items, cap=CONFLICTS_MAX)]
    if existing_row is not None and not invited and _already_so(existing_row, item):
        env = build_envelope(
            tool=TOOL,
            outcome="nothing_to_do",
            as_of=moment,
            understood=understood,
            sections=sections,
            failed_sections=[],
            graph_requests=spent.spent,
            next=[],
        )
        return {**env, "plan": None, "plan_id": None}

    if existing_row is not None:
        _check_undoable(existing_row, item)
    try:
        plan = plans.make_plan(
            "schedule", plan_id=plan_id, account=account, zone=zone, made=moment, items=[item]
        )
    except PlanRefusedError as error:
        # One event can't be split into fewer items: the note is what fills it (F5).
        if error.code != "plan_too_large" or note is None:
            raise
        raise ValueError(TOO_LARGE) from None
    blocked = plans.blocked_for(config, plan)
    if blocked is not None:
        preview = plans.review_only(plan, blocked)
        stored_id, outcome, offers = None, "blocked", []
    else:
        preview = plan_store.issue(plan)
        stored_id, outcome = plan_id, "planned"
        if plan["route"] == plans.FAR_REACHING:
            offer = suggestion("carry_out", "outlook_carry_out_far_reaching", {"plan_id": plan_id})
        else:
            offer = suggestion("carry_out", "outlook_carry_out", {"plan_id": plan_id})
        offers = [offer]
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


# ── Carrying it out (§5.10 to §5.12) ──────────────────────────────────────


def graph_time(when: Mapping[str, Any]) -> dict:
    """A ``When`` as Graph takes an event time: wall time in its zone, which keeps it."""
    return {"dateTime": when["local"], "timeZone": when["zone"]}


def _create_body(plan: Mapping[str, Any], item: Mapping[str, Any]) -> dict:
    fields, words = item["fields"], item["fields"]["agent_wrote"]
    properties = [{"id": plans.INTENT_PLAN_PROPERTY_ID, "value": item["marker"]}]
    if fields["key"] is not None:
        properties.append({"id": EVENT_KEY_PROPERTY_ID, "value": fields["key"]})
    body: dict[str, Any] = {
        "subject": words["subject"],
        "start": graph_time(fields["start"]),
        "end": graph_time(fields["end"]),
        "showAs": fields["show_as"],
        "transactionId": plans.transaction_id(plan["plan_id"], 0),
        "singleValueExtendedProperties": properties,
    }
    if words["location"] is not None:
        body["location"] = {"displayName": words["location"]}
    if words["body"] is not None:
        body["body"] = {"contentType": "text", "content": words["body"]}
    if item["attendees"]:
        body["attendees"] = invitees.attendees(_invited(item))
    return body


def _invited(item: Mapping[str, Any]) -> list[str]:
    return [who["address"] for who in item["attendees"]]


def _patch_body(item: Mapping[str, Any], live: Mapping[str, Any]) -> dict:
    """The PATCH of the event read as ``live``. A meeting's carries only what changes:
    Outlook emails everyone about a changed meeting, and Microsoft documents that
    ``attendees`` alone emails only the people added (§13, B1; not shown live, so the
    summary counts everyone)."""
    fields, words = item["fields"], item["fields"]["agent_wrote"]
    body: dict[str, Any] = {
        "start": graph_time(fields["start"]),
        "end": graph_time(fields["end"]),
        "showAs": fields["show_as"],
    }
    if renames(item):  # the same title once cleaned leaves the event's own (N2)
        body["subject"] = words["subject"]
    if words["location"] is not None:
        body["location"] = {"displayName": words["location"]}
    if words["body"] is not None:
        body["body"] = {"contentType": "text", "content": words["body"]}
    if not item["attendees"] and not item["existing"]["attendees"]:
        return body
    if same_times(live, fields):
        del body["start"], body["end"]
    if live.get("showAs") == fields["show_as"]:
        del body["showAs"]
    if words["location"] is not None and place_of(live) == words["location"]:
        del body["location"]
    if item["attendees"]:
        body["attendees"] = invitees.attendees(_invited(item), live["attendees"])
    return body


def note_of(live: Mapping[str, Any]) -> tuple[str, str]:
    """An event's note as read, in its own format: ``(content, "text" | "html")``.

    Read without asking Graph for a text rendering, so undo can put an HTML note back as
    it was, links and all (review of #299, R4). A note whose format Graph doesn't give
    is refused (``ValueError``): a receipt never records a guess."""
    note = live.get("body") if isinstance(live.get("body"), Mapping) else {}
    content = note.get("content") or ""
    kind = note.get("contentType")
    kind = kind.lower() if isinstance(kind, str) else None
    if kind not in NOTE_TYPES:
        if content:
            raise ValueError("Graph returned the event's note without its format.")
        kind = "text"
    return content, kind


NOTE_TYPES = ("text", "html")

# What undo compares of an event of their own with no attendees, as Graph names it,
# when its etag has moved on from the one a change left (live fix of #299). Outlook.com
# saves an event again by itself shortly after its note changes, which moves the etag
# and changes nothing here. In it: every field undo writes back, the place whole
# (`location` and `locations`: its address, coordinates and ids too, so a place picked
# or corrected under the same name is an edit), and more a person can change
# (importance, reminder, recurrence and the rest). Not in it: what the server keeps
# (`lastModifiedDateTime`, `changeKey`, `bodyPreview`), and what undo never writes, so
# never writes over (a second file while `hasAttachments` stays true, the online
# meeting's link, `hideAttendees`, the calendar, extended properties).
CONTENT_FIELDS = (
    "subject",
    "body",
    "start",
    "end",
    "originalStartTimeZone",
    "originalEndTimeZone",
    "isAllDay",
    "location",
    "locations",
    "showAs",
    "categories",
    "importance",
    "sensitivity",
    "isReminderOn",
    "reminderMinutesBeforeStart",
    "recurrence",
    "type",
    "seriesMasterId",
    "isCancelled",
    "attendees",
    "hasAttachments",
    "isOnlineMeeting",
    "responseRequested",
    "allowNewTimeProposals",
)
# The parts of an HTML note that say how Graph wrapped it, not what it says: the
# document's doctype, <head> (its meta and style), the <html> and <body> tags with
# their attributes, and comments.
_NOTE_WRAPPER = re.compile(
    r"<!--.*?-->|<!doctype[^>]*>|<head\b.*?</head\s*>|</?(?:html|head|body)\b[^>]*>|<meta\b[^>]*>",
    re.IGNORECASE | re.DOTALL,
)
# HTML's own whitespace (space, tab, line feed, form feed, carriage return), which a
# browser shows as one space outside a <pre>. Not str.split()'s: a no-break space, an
# ideographic space and the other Unicode spaces are text, shown as they are.
_HTML_SPACE = re.compile(r"[ \t\n\f\r]+")
# A <pre> block, whose whitespace is shown as it is: up to its end tag, or to the end of
# the note when it has none, as a browser reads it.
_PRE = re.compile(r"(<pre\b.*?(?:</pre\s*>|\Z))", re.IGNORECASE | re.DOTALL)


def _note_compared(value: object) -> list:
    """A note as undo compares it: its format, and its content as a person sees it.

    - an HTML note without the wrapper Graph puts round it (``_NOTE_WRAPPER``), and
      outside a ``<pre>`` each run of HTML's own whitespace taken as one space
      (``_HTML_SPACE``). Every word, tag and other character still counts, a no-break
      space included, and so does every character inside a ``<pre>``;
    - a text note exactly as given: its line breaks and spaces are what it shows.

    Review of the live fix of #299 (S2): the first form took every Unicode space as
    whitespace, in text notes and ``<pre>`` blocks too, so those edits went unseen."""
    note = value if isinstance(value, Mapping) else {}
    kind = note.get("contentType")
    kind = kind.lower() if isinstance(kind, str) else None
    content = note.get("content") if isinstance(note.get("content"), str) else ""
    if kind == "html":
        parts = _PRE.split(_NOTE_WRAPPER.sub(" ", content))
        # split() with one group: the <pre> blocks are the odd parts, kept as they are.
        content = "".join(
            part if n % 2 else _HTML_SPACE.sub(" ", part) for n, part in enumerate(parts)
        ).strip(" ")
    return [kind, content]


def compared_content(row: Mapping[str, Any]) -> dict[str, Any]:
    """What ``event_content`` digests: each of ``CONTENT_FIELDS`` as Graph gave it, the
    note as ``_note_compared`` takes it. A field Graph left out counts as null, so a read
    that didn't ask for one never matches a reply that held it. The place is compared
    whole, ``locations`` in Graph's order; its keys' order doesn't count, as JSON's
    doesn't (``sort_keys``), and nothing else of it is normalised."""
    return {
        name: _note_compared(row.get(name)) if name == "body" else row.get(name)
        for name in CONTENT_FIELDS
    }


def event_content(row: Mapping[str, Any]) -> str:
    """A digest of what undo compares of an event (``compared_content``): base64url
    SHA-256, 43 characters."""
    text = json.dumps(compared_content(row), sort_keys=True, ensure_ascii=False, default=repr)
    # Unkeyed: the receipt's seal covers it, and whoever holds the receipt can read the event.
    digest = hashlib.sha256(text.encode("utf-8", "surrogatepass")).digest()
    return base64.urlsafe_b64encode(digest).decode("ascii").rstrip("=")


def was_of(live: Mapping[str, Any], item: Mapping[str, Any]) -> dict:
    """An update's ``was`` (§6.2.1): the fields the PATCH changes, as they are now, the
    times in the event's own zone and the note in its own format (``bodyType``), so undo
    puts them back as they were."""
    words = item["fields"]["agent_wrote"]
    text: dict[str, Any] = {}
    if renames(item):
        text["subject"] = live.get("subject") or ""
    if words["location"] is not None:
        text["location"] = ((live.get("location") or {}).get("displayName")) or ""
    show = live.get("showAs")
    was: dict[str, Any] = {
        "start": when_of(live.get("start"), live.get("originalStartTimeZone")),
        "end": when_of(live.get("end"), live.get("originalEndTimeZone")),
        "showAs": show if show in (*SHOW_AS, "unknown") else "unknown",
    }
    if words["body"] is not None:
        text["body"], was["bodyType"] = note_of(live)
    if text:
        was["others_wrote"] = text
    return was


async def _marker_event(graph: IntentGraph, item: Mapping[str, Any]) -> dict | None:
    """An event an earlier run of this plan already created (§5.12), or None."""
    body = await graph.get(
        _events_path(item["calendar_id"]),
        {
            "$filter": property_filter(plans.INTENT_PLAN_PROPERTY_ID, item["marker"]),
            "$select": "id",
            "$top": 1,
        },
    )
    rows = [r for r in body.get("value") or [] if isinstance(r, Mapping) and r.get("id")]
    return rows[0] if rows else None


def _created_op(item: Mapping[str, Any], reply: Mapping[str, Any]) -> list[dict]:
    try:
        return [
            receipts.created(
                "event",
                reply.get("id"),
                parent=item["calendar_id"],
                etag_after=private.etag(reply.get("@odata.etag")),
            )
        ]
    except (TypeError, ValueError):
        return []


def _cannot_undo(item: Mapping[str, Any], event_id: object) -> list[dict]:
    """The ``cannot_undo`` entries: what people were emailed, when anyone was, and an
    event on someone else's calendar, whose owner sees it (line 1 says the same)."""
    reasons = ["received"] if item["notify"] else []
    if not item["own_calendar"]:
        reasons.append("others_calendar")
    try:
        return [receipts.cannot_undo(reason, event_id) for reason in reasons]
    except (TypeError, ValueError):
        return []


def _refuse_other_owner(item: Mapping[str, Any], own: bool, ref: str) -> None:
    """The summary says whose calendar it is, so any change of owner refuses the plan."""
    if own is not item["own_calendar"]:
        whose = "your own" if own else "someone else's"
        raise PlanRefusedError("plan_changed", changes=f"{ref}: the calendar is {whose} now")


# 4xx answers that don't say nothing went out: a 408 can follow a write Graph made, and
# on a POST a 409 can mean an event with this transactionId is there already.
_POST_UNSURE = frozenset({408, 409})
_PATCH_UNSURE = frozenset({408})


def _outcome_unknown(claim: Claim, item: Mapping[str, Any], code: str | None) -> dict:
    """A write whose outcome Graph never gave: in flight for good, never sent again."""
    create = item["op"] == "create"
    made = "the event was made" if create else "the change was made"
    sent = ""
    if item["notify"]:
        sent = f", so its {'invitations' if create else 'emails'} may have gone out"
    message = (
        f"Graph didn't say whether {made}{sent}. It was not sent again: look at the calendar "
        "in Outlook before planning it again."
    )
    return act.item_result_for(claim, 0, "unknown_outcome", code or "no_answer", message)


async def _look_for_event(
    graph: IntentGraph, claim: Claim, item: Mapping[str, Any], code: str | None
) -> dict:
    """A create whose POST's outcome is unknown, looked for by its marker, at once and on
    a rerun (§5.12): found, it is recorded as made, so undo and the receipt know it. Not
    found, or the look failed: ``unknown_outcome``. Never posted again either way."""
    try:
        found = await _marker_event(graph, item)
    except (GraphAPIError, httpx.HTTPError, BudgetExhausted, ValueError):
        found = None
    if found is None:
        return _outcome_unknown(claim, item, code)
    claim.done(0, _created_op(item, found), _cannot_undo(item, found["id"]))
    return act.item_result_for(claim, 0, "done", "found_after_unknown_outcome")


async def _create(
    graph: IntentGraph, claim: Claim, deadline: plans.ActDeadline, item: Mapping[str, Any]
) -> dict:
    own = True
    if item["calendar_id"] is not None:
        own = await calendar_is_own(graph, f"/me/calendars/{quote(item['calendar_id'], safe='')}")
    claim.check_live_route({0: {"own_calendar": own, "attendees": [], "is_organizer": True}})
    _refuse_other_owner(item, own, str(item["calendar_id"]))
    found = await _marker_event(graph, item)
    if found is not None:
        # An earlier run's create whose answer was lost: never a second event.
        claim.done(0, _created_op(item, found), _cannot_undo(item, found["id"]))
        return act.item_result_for(claim, 0, "already_done")
    if not deadline.may_start():
        return act.item_result_for(claim, 0, "not_attempted", "deadline")
    body = _create_body(claim.plan, item)
    done, _ = await act.send_one(
        claim,
        0,
        lambda: graph.write("POST", _events_path(item["calendar_id"]), body),
        after=lambda reply: _created_op(item, reply),
        cannot=lambda reply: _cannot_undo(item, reply.get("id")),
        unsure=_POST_UNSURE,
    )
    if done["status"] == "unknown_outcome":
        return await _look_for_event(graph, claim, item, done["code"])
    return done


UNRECORDABLE = (
    "What this change replaces can't be kept in an undo receipt, so the event was not "
    "changed. Change it in Outlook."
)


async def _update(
    graph: IntentGraph, claim: Claim, deadline: plans.ActDeadline, item: Mapping[str, Any]
) -> dict:
    existing = item["existing"]
    path = f"/me/events/{quote(existing['id'], safe='')}"
    select = EVENT_SELECT + (",body" if item["fields"]["agent_wrote"]["body"] is not None else "")
    try:
        # The note in its own format (`note_of`): never a text rendering of an HTML note.
        live = await graph.get(path, {"$select": select})
    except GraphAPIError as error:
        if error.status_code == 404:
            raise PlanRefusedError(
                "plan_changed", changes=f"{existing['id']}: it was deleted"
            ) from None
        raise
    attendees = attendee_addresses(live)
    wanted = preconditions.attendee_set([*existing["attendees"], *_invited(item)])
    if preconditions.attendee_set(attendees) == wanted and _already_so(live, item):
        return act.item_result_for(claim, 0, "already_so")
    own = await calendar_is_own(graph, f"{path}/calendar")
    claim.check_live_route(
        {0: {"own_calendar": own, "attendees": attendees, "is_organizer": live.get("isOrganizer")}}
    )
    _refuse_other_owner(item, own, existing["id"])
    if live.get("isOrganizer") is not True or live.get("isCancelled") is True:
        raise PlanRefusedError(
            "plan_changed", changes=f"{existing['id']}: it was cancelled, or isn't yours now"
        )
    view = {
        "etag": private.etag(live.get("@odata.etag")),
        "attendees": attendees,
        "start": private.when_from_graph(live.get("start")),
        "end": private.when_from_graph(live.get("end")),
    }
    verdict = preconditions.classify_event("schedule_update", existing, view)
    preconditions.refuse_changes({existing["id"]: verdict})
    try:
        before = receipts.updated(
            "event", existing["id"], was=was_of(live, item), etag_after=existing["etag"]
        )
    except (TypeError, ValueError):
        # Checked when planning (N3), so only an event Graph now gives differently.
        return act.item_result_for(claim, 0, "failed", "unrecordable", UNRECORDABLE)
    if not deadline.may_start():
        return act.item_result_for(claim, 0, "not_attempted", "deadline")

    def after(reply: Mapping[str, Any]) -> list[dict]:
        # The reply is the whole event as the PATCH left it: its etag, and the digest
        # of what undo compares, for when Outlook saves it again (live fix).
        etag = private.etag(reply.get("@odata.etag"))
        if not etag:
            return []
        return [{**before, "etag_after": etag, "content_after": event_content(reply)}]

    done, _ = await act.send_one(
        claim,
        0,
        lambda: graph.write("PATCH", path, _patch_body(item, live), if_match=existing["etag"]),
        after=after,
        cannot=lambda reply: _cannot_undo(item, existing["id"]),
        unsure=_PATCH_UNSURE,
    )
    if done["status"] == "unknown_outcome":
        return _outcome_unknown(claim, item, done["code"])
    return done


async def run_schedule(graph: IntentGraph, claim: Claim, deadline: plans.ActDeadline) -> list[dict]:
    """Carry out a schedule plan's one item; its ``ItemResult``."""
    (item,) = claim.plan["items"]
    earlier = claim.earlier()
    if earlier.get(0) == "unknown_outcome" and 0 not in claim.skip:
        # An earlier call was cut short during its write: looked for, never sent again.
        if item["op"] == "create":
            return [await _look_for_event(graph, claim, item, None)]
        return [_outcome_unknown(claim, item, None)]
    if 0 in earlier:
        return [act.item_result_for(claim, 0, earlier[0])]
    if 0 in claim.skip:
        return [act.item_result_for(claim, 0, "skipped_by_request")]
    if item["op"] == "create":
        return [await _create(graph, claim, deadline, item)]
    return [await _update(graph, claim, deadline, item)]


act.register_runner("schedule", run_schedule)
