"""The shapes plans and receipts are made of (contracts §5.3, §1.3), and their checks.

Plans (``plans.py``) and receipts (``receipts.py``) are plain dicts, built and
checked here, never through a separate validation model (the house rule against
unwired I/O layers). This module holds what both need:

- **Closed vocabularies:** plan types, event types, roles, actions, ops, kinds.
- **Scalar checks:** UTC and local times, dates, zones, ids, addresses, etags.
- **The sub-shapes of §5.3:** ``When``, ``Who``, ``EventRef`` and ``State``.
- **``check_fields``,** the walk that holds §1.3 for a whole plan or receipt. It is
  an **allow-list**: every field a plan, an item or a receipt may hold is named in
  a schema (``PLAN_FIELDS``, ``ITEM_FIELDS`` and the tables under them, plus what a
  plan type adds), with the check its value must pass, and a field no schema names
  is refused. So:

  * other people's words, and the agent's, can sit only under ``others_wrote`` or
    ``agent_wrote``, each key capped: a subject can never sit where an action
    reads its target, whatever key it hides under;
  * every field that steers an action (ids, addresses, who is notified, whether a
    response is sent, roles, actions, ops) has a typed check: an id is a Graph id,
    an address an address, a flag a real bool;
  * the few fields that hold the user's own words (a category, a folder path) are
    one line, with no control, format, separator or unassigned characters; values
    are JSON only (no floats, tuples or sets).
"""

from __future__ import annotations

import json
import re
import unicodedata
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from datetime import date, datetime, timezone
from typing import Any
from zoneinfo import ZoneInfo

from outlook_mcp.intents.envelope import (
    OTHERS_WROTE_CAPS,
    WARNING_CODES,
    is_domain,
    others_wrote,
    utc,
)
from outlook_mcp.permissions import VALID_CATEGORIES
from outlook_mcp.validation import (
    _known_zone_keys,
    validate_email,
    validate_event_key,
    validate_graph_id,
)

# ── Vocabularies ──────────────────────────────────────────────────────────

PLAN_TYPES = ("schedule", "change_meeting", "clear_time", "answer_invites", "tidy", "undo")
MAILBOX, FAR_REACHING = "mailbox", "far_reaching"
ROUTES = (MAILBOX, FAR_REACHING)
EVENT_TYPES = ("singleInstance", "occurrence", "exception", "seriesMaster")
ROLES = ("organizer", "attendee")
ORGANIZER_ACTIONS = ("update", "cancel", "delete", "skip", "end_series")
ATTENDEE_ACTIONS = ("propose_time", "decline", "accept", "tentative")
CLEAR_TIME_ACTIONS = ("decline", "tentative", "cancel", "delete", "move")
# tidy (§5.4), with the read state, category and flag actions 7a adds: mark_unread,
# flag and unflag beside the contracts' mark_read and categorize.
TIDY_ACTIONS = (
    "archive",
    "move",
    "delete",
    "mark_read",
    "mark_unread",
    "categorize",
    "flag",
    "unflag",
)
ACTIONS = frozenset(ORGANIZER_ACTIONS + ATTENDEE_ACTIONS + CLEAR_TIME_ACTIONS + TIDY_ACTIONS)
SCHEDULE_OPS = ("create", "update_by_key")
# §6.2.1: what undo can do. Rule and override reversals keep acting, so they route
# far_reaching (§5.2).
REVERSE_OPS = (
    "move_back",
    "restore_read_state",
    "restore_categories",
    "restore_flag",
    "draft_to_deleted_items",
    "delete_task",
    "delete_checklist_item",
    "delete_linked_resource",
    "delete_contact",
    "delete_event",
    "delete_rule",
    "delete_override",
    "restore_override",
    "patch_contact",
    "patch_event",
    "patch_task",
)
FAR_REVERSALS = frozenset({"delete_rule", "delete_override", "restore_override"})
OPS = frozenset(SCHEDULE_OPS + REVERSE_OPS)
# §6.1: what a receipt's ops act on.
RECEIPT_KINDS = (
    "message",
    "contact",
    "draft",
    "task",
    "checklist_item",
    "event",
    "rule",
    "override",
    "linked_resource",
    "attachment",
)
# Why undo leaves a reversal out of its plan (7a step 4, §6.2): the item changed since
# the receipt (or Graph gave no version to check that by), it is gone, reversing it
# would email someone or keep acting, or this version doesn't reverse its kind. After
# the review of #299: it could answer a read receipt (tidy's rule), or the folder a
# message goes back to is gone, now in a bin, or can't be used (Outbox, or its place
# can't be told). `already_so` (already as it was) is shared with the other types.
UNDO_LEFT_OUT = (
    "changed_since",
    "no_version",
    "gone",
    "would_notify",
    "keeps_acting",
    "not_built",
    "read_receipt",
    "folder_gone",
    "folder_in_bin",
    "folder_unusable",
)
# Why an event was left out of a plan over many (§12.10, §12.11): whose it is, no slot to
# move it to, it has begun, a series whose clashes can't all be checked, or something the
# plan needs to know that Graph didn't give.
MANY_EVENTS_LEFT_OUT = (
    "yours",
    "not_yours",
    "not_your_calendar",
    "no_free_slot",
    "begun",
    "series_unchecked",
    "unreadable",
)
# Why an item was left out of a plan (§5.1).
SKIPPED_REASONS = (
    WARNING_CODES
    | {"over_cap", "clash", "already_so"}
    | set(UNDO_LEFT_OUT)
    | set(MANY_EVENTS_LEFT_OUT)
)
FLAG_STATUSES = ("notFlagged", "flagged", "complete")
_ENUMS: dict[str, frozenset[str]] = {
    "role": frozenset(ROLES),
    "action": ACTIONS,
    "op": OPS,
    "kind": frozenset(RECEIPT_KINDS),
    "scope": frozenset({"occurrence", "series"}),
    "answer": frozenset({"accept", "decline", "tentative"}),
    "route": frozenset(ROUTES),
    "how": frozenset({"decline", "tentative", "cancel", "move"}),
    "availability": frozenset({"no_attendees", "others_unknown"}),
    "show_as": frozenset({"free", "tentative", "busy", "oof", "workingElsewhere"}),
    "classify_as": frozenset({"focused", "other"}),
    "showAs": frozenset({"free", "tentative", "busy", "oof", "workingElsewhere", "unknown"}),
    # An event note's format, kept so undo puts an HTML note back as HTML (#299 R4).
    "bodyType": frozenset({"text", "html"}),
    "importance": frozenset({"low", "normal", "high"}),
    "status": frozenset({"notStarted", "inProgress", "completed", "waitingOnOthers", "deferred"}),
    "category": frozenset(VALID_CATEGORIES),
    "reason": frozenset(SKIPPED_REASONS),
    "type": frozenset(PLAN_TYPES),
}

# ── Free text (§1.3) ──────────────────────────────────────────────────────

# The agent's own words, echoed back (schedule's subject, location and body; a
# meeting note). Caps from §5.4.
AGENT_WROTE_CAPS = {"subject": 255, "location": 255, "body": 20_000, "note": 2_000, "title": 255}
# What undo may restore (§6.2.1) and a receipt's `was` keeps: free text at its full
# length, since a cut value would be written back cut.
RESTORE_TEXT_CAPS = {
    "subject": 255,
    "location": 255,
    "body": 20_000,
    "title": 255,
    "givenName": 255,
    "surname": 255,
    "middleName": 255,
    "jobTitle": 255,
    "companyName": 255,
    "personalNotes": 20_000,
    "emailAddresses": 4_000,
    "phones": 1_000,
    "homeAddress": 1_000,
    "businessAddress": 1_000,
    "otherAddress": 1_000,
}
# Where a rule's name comes from (§5.4): never anyone's words.
RULE_NAME_RE = re.compile(r"outlook-mcp tidy [0-9]{4}-[0-9]{2}-[0-9]{2} [A-Za-z0-9_-]{6}")
# Containers whose free text is restore data (undo's `set`/`expect`, a receipt's
# `was` and `snapshot`), capped by RESTORE_TEXT_CAPS.
_RESTORE_CONTAINERS = frozenset({"set", "expect", "was", "snapshot"})
# Characters no plain string may hold: control, format (bidi overrides, zero-width),
# surrogate, private use, unassigned, line and paragraph separators.
_NOT_PLAIN = frozenset({"Cc", "Cf", "Cs", "Co", "Cn", "Zl", "Zp"})
NOT_PLAIN = _NOT_PLAIN
PLAIN_TEXT_MAX = 1_024
LIST_MAX = 1_000
ATTENDEES_AS_READ_MAX = 500
CALENDAR_ITEMS_MAX = 50
_KEY_RE = re.compile(r"[A-Za-z_][A-Za-z0-9_]{0,63}")

# ── Scalars ───────────────────────────────────────────────────────────────

_PLAN_ID_RE = re.compile(r"[A-Za-z0-9_-]{22}")
_UTC_RE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}Z")
_LOCAL_RE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}")
_DATE_RE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
_ETAG_RE = re.compile(r'W/"[A-Za-z0-9+/=_-]{1,512}"')
_MARKER_RE = re.compile(r"[A-Za-z0-9_-]{22}:[0-9]{1,3}")
# What undo compares of an event, as a change left it: base64url SHA-256, unpadded
# (`schedule.event_content`; live fix of #299).
_DIGEST_RE = re.compile(r"[A-Za-z0-9_-]{43}")


def is_plan_id(value: object) -> bool:
    """A ``plan_id``: 22 URL-safe characters, ``secrets.token_urlsafe(16)``'s shape."""
    return isinstance(value, str) and bool(_PLAN_ID_RE.fullmatch(value))


def _fail(where: str, what: str) -> ValueError:
    return ValueError(f"{where}: {what}")


def check_utc(value: object, where: str = "time") -> datetime:
    """``YYYY-MM-DDTHH:MM:SSZ``, a real instant; returns it as an aware datetime."""
    if not isinstance(value, str) or not _UTC_RE.fullmatch(value):
        raise _fail(where, "must be a UTC time, YYYY-MM-DDTHH:MM:SSZ")
    try:
        return datetime.strptime(value, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)
    except ValueError:
        raise _fail(where, "is not a real time") from None


def check_local(value: object, where: str = "local") -> datetime:
    if not isinstance(value, str) or not _LOCAL_RE.fullmatch(value):
        raise _fail(where, "must be a local time, YYYY-MM-DDTHH:MM:SS")
    try:
        return datetime.strptime(value, "%Y-%m-%dT%H:%M:%S")
    except ValueError:
        raise _fail(where, "is not a real time") from None


def check_date(value: object, where: str = "date") -> date:
    if not isinstance(value, str) or not _DATE_RE.fullmatch(value):
        raise _fail(where, "must be a date, YYYY-MM-DD")
    try:
        return date.fromisoformat(value)
    except ValueError:
        raise _fail(where, "is not a real date") from None


def check_zone(value: object, where: str = "zone") -> str:
    if not isinstance(value, str) or value not in _known_zone_keys():
        raise _fail(where, "must be an IANA zone")
    return value


def check_id(value: object, where: str = "id") -> str:
    if not isinstance(value, str):
        raise _fail(where, "must be a Graph id")
    try:
        return validate_graph_id(value)
    except ValueError:
        raise _fail(where, "must be a Graph id") from None


def check_address(value: object, where: str = "address") -> str:
    if not isinstance(value, str):
        raise _fail(where, "must be an address")
    try:
        return validate_email(value)
    except ValueError:
        raise _fail(where, "must be an address") from None


def check_etag(value: object, where: str = "etag") -> str:
    if not isinstance(value, str) or not _ETAG_RE.fullmatch(value):
        raise _fail(where, 'must be an etag, W/"…"')
    return value


def check_digest(value: object, where: str = "digest") -> str:
    if not isinstance(value, str) or not _DIGEST_RE.fullmatch(value):
        raise _fail(where, "must be a digest, 43 base64url characters")
    return value


def check_marker(value: object, where: str = "marker") -> str:
    if not isinstance(value, str) or not _MARKER_RE.fullmatch(value):
        raise _fail(where, "must be <plan_id>:<item>")
    return value


def check_bool(value: object, where: str) -> bool:
    if not isinstance(value, bool):
        raise _fail(where, "must be true or false")
    return value


def check_plain(value: object, where: str, limit: int = PLAIN_TEXT_MAX) -> str:
    """One line of server or user-own text: no control, format or separator characters."""
    if not isinstance(value, str):
        raise _fail(where, "must be text")
    if len(value) > limit:
        raise _fail(where, f"is longer than {limit} characters")
    if any(unicodedata.category(c) in _NOT_PLAIN for c in value):
        raise _fail(where, "holds a control, format or line-separator character")
    return value


def _check_list(value: object, where: str, limit: int, item: Callable[[Any, str], Any]) -> None:
    if not isinstance(value, list):
        raise _fail(where, "must be a list")
    if len(value) > limit:
        raise _fail(where, f"holds more than {limit} entries")
    for n, entry in enumerate(value):
        item(entry, f"{where}[{n}]")


# ── §5.3 sub-shapes ───────────────────────────────────────────────────────


def when_at(moment: datetime, zone: str) -> dict:
    """``When`` for an instant: UTC, and the wall time in ``zone`` the person reads."""
    check_zone(zone)
    return {
        "utc": utc(moment),
        "local": moment.astimezone(ZoneInfo(zone)).strftime("%Y-%m-%dT%H:%M:%S"),
        "zone": zone,
    }


def when_day(day: date) -> dict:
    """``When`` for an all-day date."""
    return {"date": day.isoformat(), "all_day": True}


def check_when(value: object, where: str = "when") -> None:
    """A ``When``, whose local time is its UTC time in its zone.

    The person reads the local time in ``says``; the action uses the UTC one. A
    plan in which they disagree would show one time and act at another.
    """
    if not isinstance(value, dict):
        raise _fail(where, "must be a When")
    if set(value) == {"date", "all_day"}:
        check_date(value["date"], f"{where}.date")
        if value["all_day"] is not True:
            raise _fail(where, "an all-day When has all_day: true")
        return
    if set(value) != {"utc", "local", "zone"}:
        raise _fail(where, "must be {utc, local, zone} or {date, all_day}")
    moment = check_utc(value["utc"], f"{where}.utc")
    zone = check_zone(value["zone"], f"{where}.zone")
    check_local(value["local"], f"{where}.local")
    if when_at(moment, zone)["local"] != value["local"]:
        raise _fail(where, "its local time is not its UTC time in its zone")


def who(address: str, *, known: bool, warnings: list[str] | tuple[str, ...] = ()) -> dict:
    """``Who``: an address, whether the person has written to it, and its warning codes."""
    value = {"address": address, "known": known, "warnings": list(warnings)}
    check_who(value)
    return value


def check_who(value: object, where: str = "who") -> None:
    if not isinstance(value, dict) or set(value) != {"address", "known", "warnings"}:
        raise _fail(where, "must be {address, known, warnings}")
    check_address(value["address"], f"{where}.address")
    check_bool(value["known"], f"{where}.known")
    _check_list(value["warnings"], f"{where}.warnings", 20, _check_warning)


def _check_warning(value: object, where: str) -> None:
    if value not in WARNING_CODES:
        raise KeyError(f"{where}: is not in the closed vocabulary")


def _address_or_who(value: object, where: str) -> None:
    if isinstance(value, dict):
        check_who(value, where)
    else:
        check_address(value, where)


_EVENT_REF_KEYS = frozenset(
    {
        "id",
        "etag",
        "series_master_id",
        "type",
        "is_organizer",
        "own_calendar",
        "start",
        "end",
        "organizer",
        "attendees",
        "others_wrote",
    }
)


def event_ref(
    *,
    id: str,
    etag: str,
    series_master_id: str | None,
    type: str,
    is_organizer: bool,
    own_calendar: bool,
    start: dict,
    end: dict,
    organizer: dict,
    attendees: list[str],
    subject: str | None,
) -> dict:
    """``EventRef`` (§5.3) as read: the subject under ``others_wrote``, nowhere else.

    ``own_calendar`` (not in the contracts' table) is whether the event is on a
    calendar the user owns, as ``calendar_resolver`` decides it: §5.2 routes a write
    to anyone else's calendar ``far_reaching``, and needs this fact to do so.
    """
    value = {
        "id": id,
        "etag": etag,
        "series_master_id": series_master_id,
        "type": type,
        "is_organizer": is_organizer,
        "own_calendar": own_calendar,
        "start": start,
        "end": end,
        "organizer": organizer,
        "attendees": list(attendees),
        "others_wrote": others_wrote(subject=subject),
    }
    check_event_ref(value)
    return value


def check_event_ref(value: object, where: str = "event") -> None:
    if not isinstance(value, dict) or set(value) != _EVENT_REF_KEYS:
        raise _fail(where, "must be an EventRef")
    check_id(value["id"], f"{where}.id")
    check_etag(value["etag"], f"{where}.etag")
    if value["series_master_id"] is not None:
        check_id(value["series_master_id"], f"{where}.series_master_id")
    if value["type"] not in EVENT_TYPES:
        raise _fail(f"{where}.type", "is not an event type")
    check_bool(value["is_organizer"], f"{where}.is_organizer")
    check_bool(value["own_calendar"], f"{where}.own_calendar")
    check_when(value["start"], f"{where}.start")
    check_when(value["end"], f"{where}.end")
    check_who(value["organizer"], f"{where}.organizer")
    _check_list(value["attendees"], f"{where}.attendees", ATTENDEES_AS_READ_MAX, check_address)
    if not isinstance(value["others_wrote"], dict) or set(value["others_wrote"]) - {"subject"}:
        raise _fail(f"{where}.others_wrote", "holds only the subject")
    _check_text_tree("others_wrote", value["others_wrote"], f"{where}.others_wrote", False)


_STATE_KEYS = frozenset(
    {
        "start",
        "end",
        "online",
        "attendees",
        "recurrence_end",
        "last_day",
        "others_wrote",
        "agent_wrote",
    }
)


def check_state(value: object, where: str = "state") -> None:
    """``State``: the before/after of a change, free text nested under its origin. A
    series' ``recurrence_end`` is in its own zone; ``last_day`` is the person's date."""
    if not isinstance(value, dict) or set(value) - _STATE_KEYS:
        raise _fail(
            where, "must be a State: start, end, online, attendees, recurrence_end, last_day"
        )
    for origin in ("others_wrote", "agent_wrote"):
        if origin in value and (
            not isinstance(value[origin], dict) or set(value[origin]) - {"location"}
        ):
            raise _fail(f"{where}.{origin}", "holds only the location")
    for key in ("recurrence_end", "last_day"):
        if key in value:
            check_date(value[key], f"{where}.{key}")
    if "online" in value:
        check_bool(value["online"], f"{where}.online")
    for key in ("start", "end"):
        if key in value:
            check_when(value[key], f"{where}.{key}")
    if "attendees" in value:
        _check_list(value["attendees"], f"{where}.attendees", ATTENDEES_AS_READ_MAX, check_address)
    for origin in ("others_wrote", "agent_wrote"):
        if origin in value:
            _check_text_tree(origin, value[origin], f"{where}.{origin}", False)


# ── The walk (§1.3): a schema allow-list ─────────────────────────────────

Check = Callable[[Any, str], Any]


@dataclass(frozen=True)
class Field:
    """One field a plan, item or receipt may hold: the check its value passes, and for
    an object (or a list of objects) the fields that object may hold in turn."""

    check: Check
    children: Mapping[str, Field] | None = None


def _object(value: object, where: str) -> None:
    if not isinstance(value, Mapping):
        raise _fail(where, "must be an object")


def _object_or_none(value: object, where: str) -> None:
    if value is not None:
        _object(value, where)


def _objects(limit: int) -> Check:
    def check(value: object, where: str) -> None:
        _check_list(value, where, limit, _object)

    return check


def _none(value: object, where: str) -> None:
    if value is not None:
        raise _fail(where, "is not used by any plan type yet")


def _int(value: object, where: str) -> None:
    if isinstance(value, bool) or not isinstance(value, int) or abs(value) > 2**53:
        raise _fail(where, "must be a whole number")


def _id_or_none(value: object, where: str) -> None:
    if value is not None:
        check_id(value, where)


def _etag_or_none(value: object, where: str) -> None:
    if value is not None:
        check_etag(value, where)


def _start_or_end(value: object, where: str) -> None:
    if value is None:  # a flag with no start or due
        return
    if isinstance(value, dict):
        check_when(value, where)
    else:
        check_utc(value, where)


def _when_or_none(value: object, where: str) -> None:
    if value is not None:
        check_when(value, where)


def _enum(key: str, *, optional: bool = False) -> Check:
    def check(value: object, where: str) -> None:
        if optional and value is None:
            return
        if value not in _ENUMS[key]:
            raise _fail(where, f"is not a known {key}")

    return check


def _list_of(limit: int, item: Check) -> Check:
    def check(value: object, where: str) -> None:
        _check_list(value, where, limit, item)

    return check


def plain_text(limit: int = PLAIN_TEXT_MAX, *, optional: bool = False) -> Check:
    """A check for a field holding one line of server or user-own text."""

    def check(value: object, where: str) -> None:
        if optional and value is None:
            return
        check_plain(value, where, limit)

    return check


def _domain(value: object, where: str) -> None:
    if not isinstance(value, str) or not is_domain(value):
        raise _fail(where, "must be a domain")


def _rule_name(value: object, where: str) -> None:
    if not isinstance(value, str) or not RULE_NAME_RE.fullmatch(value):
        raise _fail(where, "must be the server's rule name")


def _header_name(value: object, where: str) -> None:
    if value != "List-Unsubscribe":
        raise _fail(where, "must be List-Unsubscribe")


def _event_key(value: object, where: str) -> None:
    if value is None:
        return
    if not isinstance(value, str):
        raise _fail(where, "must be an event key")
    try:
        validate_event_key(value)
    except ValueError:
        raise _fail(where, "must be an event key") from None


def check_flag(value: object, where: str = "flag") -> None:
    """A follow-up flag as a receipt records it: ``{status, start, due}``."""
    if not isinstance(value, Mapping) or set(value) != {"status", "start", "due"}:
        raise _fail(where, "a flag is {status, start, due}")
    if value["status"] not in FLAG_STATUSES:
        raise _fail(f"{where}.status", "is not a flag status")
    for key in ("start", "due"):
        if value[key] is not None:
            check_when(value[key], f"{where}.{key}")


def _flag_or_none(value: object, where: str) -> None:
    if value is not None:
        check_flag(value, where)


def _exactly_one_of(*names: str) -> Check:
    def check(value: object, where: str) -> None:
        _object(value, where)
        if len(value) != 1 or next(iter(value)) not in names:  # type: ignore[arg-type]
            raise _fail(where, f"must hold exactly one of {', '.join(names)}")

    return check


def _one_of_or_none(*names: str) -> Check:
    def check(value: object, where: str) -> None:
        if value is not None:
            _exactly_one_of(*names)(value, where)

    return check


_IDS = Field(_list_of(LIST_MAX, check_id))
_ADDRESSES = Field(_list_of(ATTENDEES_AS_READ_MAX, check_address))
_CATEGORY_NAMES = Field(_list_of(25, plain_text(255)))
_SPAN = {"start": Field(_start_or_end), "end": Field(_start_or_end)}
_SPAN_WITH_ID = {**_SPAN, "id": Field(check_id)}

# A rule or override, as tidy plans it and a receipt's `snapshot` records it (§5.4).
CONDITION_FIELDS = {
    "from_addresses": Field(_list_of(10, check_address)),
    "sender_contains": Field(_list_of(5, _domain)),
    "header_contains": Field(_list_of(1, _header_name)),
}
ACTION_FIELDS = {
    "move_to_folder": Field(check_id),
    "delete": Field(check_bool),
    "mark_as_read": Field(check_bool),
    "assign_categories": _CATEGORY_NAMES,
}
RULE_FIELDS = {
    "name": Field(_rule_name),
    "conditions": Field(_object, CONDITION_FIELDS),
    "actions": Field(_object, ACTION_FIELDS),
    "deletes": Field(check_bool),
}
OVERRIDE_FIELDS = {
    "address": Field(check_address),
    "classify_as": Field(_enum("classify_as")),
    "was": Field(_enum("classify_as", optional=True)),
}
SNAPSHOT_FIELDS = {
    "name": Field(_rule_name),
    "conditions": Field(_object, CONDITION_FIELDS),
    "actions": Field(_object, ACTION_FIELDS),
    "address": Field(check_address),
    "classify_as": Field(_enum("classify_as")),
    "was": Field(_enum("classify_as", optional=True)),
}
# §6.2.1: what an undo writes back (`set`), what it expects to find (`expect`), and
# what it read live (`live`). Free text sits under others_wrote, at restore caps.
RESTORED_FIELDS = {
    "isRead": Field(check_bool),
    "categories": _CATEGORY_NAMES,
    "flag": Field(_flag_or_none),
    "classify_as": Field(_enum("classify_as")),
    "start": Field(_when_or_none),
    "end": Field(_when_or_none),
    "showAs": Field(_enum("showAs")),
    "bodyType": Field(_enum("bodyType")),
    "importance": Field(_enum("importance")),
    "status": Field(_enum("status")),
    "dueDateTime": Field(_when_or_none),
}
EXPECT_FIELDS = {
    "folder": Field(check_id),
    "isRead": Field(check_bool),
    "categories": _CATEGORY_NAMES,
    "flag": Field(_flag_or_none),
    "is_draft": Field(check_bool),
    "etag": Field(_etag_or_none),
    # An event change's `content_after`: what it left, for when only the etag moved.
    "content": Field(check_digest),
    "attendees": _ADDRESSES,
    "snapshot": Field(_object, SNAPSHOT_FIELDS),
    "classify_as": Field(_enum("classify_as", optional=True)),
}
LIVE_FIELDS = {
    "etag": Field(_etag_or_none),
    "last_modified": Field(check_utc),
    "is_organizer": Field(check_bool),
    "calendar_owner_is_user": Field(check_bool),
    "calendar_id": Field(_id_or_none),
    "attendees": _ADDRESSES,
}
SCHEDULE_FIELDS = {
    "start": Field(check_when),
    "end": Field(check_when),
    "online": Field(check_bool),
    "recurrence": Field(_none),
    "show_as": Field(_enum("show_as")),
    "key": Field(_event_key),
}

# Every field an item of any plan type may hold (§5.4, §6.2.1). A plan type adds its
# own (`PlanKind.item_fields`); nothing else is allowed.
ITEM_FIELDS: dict[str, Field] = {
    "op": Field(_enum("op")),
    "kind": Field(_enum("kind")),
    "id": Field(check_id),
    "parent": Field(_id_or_none),
    "calendar_id": Field(_id_or_none),
    "own_calendar": Field(check_bool),
    "event": Field(check_event_ref),
    "existing": Field(check_event_ref),
    "fields": Field(_object, SCHEDULE_FIELDS),
    "attendees": Field(_list_of(ATTENDEES_AS_READ_MAX, _address_or_who)),
    "attendees_added": Field(_list_of(ATTENDEES_AS_READ_MAX, check_who)),
    "attendees_removed": _ADDRESSES,
    "notify": _ADDRESSES,
    "send_response": Field(check_bool),
    "role": Field(_enum("role")),
    "action": Field(_enum("action")),
    "answer": Field(_enum("answer")),
    "organizer": Field(check_who),
    "scope": Field(_enum("scope")),
    "before": Field(check_state),
    "after": Field(check_state),
    "proposed": Field(_object_or_none, _SPAN),
    "move_to": Field(_object, _SPAN),
    "marker": Field(check_marker),
    "from_message_id": Field(_id_or_none),
    "availability": Field(_enum("availability")),
    "conflicts": Field(_objects(CALENDAR_ITEMS_MAX), _SPAN_WITH_ID),
    "clashes_with": Field(_objects(CALENDAR_ITEMS_MAX), _SPAN_WITH_ID),
    "from_folder": Field(check_id),
    "to_folder": Field(check_id),
    "set": Field(_object, RESTORED_FIELDS),
    "expect": Field(_object, EXPECT_FIELDS),
    "live": Field(_object, LIVE_FIELDS),
}
NEED_FIELDS = {
    "category": Field(_enum("category")),
    "doing": Field(plain_text(120, optional=True)),
    "emails": Field(check_bool),
}
SKIPPED_FIELDS = {"ref": Field(check_id), "reason": Field(_enum("reason"))}


def _plan_id(value: object, where: str) -> None:
    if not is_plan_id(value):
        raise _fail(where, "must be a plan id")


def _plan_id_or_none(value: object, where: str) -> None:
    if value is not None:
        _plan_id(value, where)


UNDO_RECEIPT_FIELDS = {
    "run": Field(_plan_id_or_none),
    "from_tool": Field(plain_text(64)),
    "made": Field(check_utc),
}


# Every field a plan may hold at the top (§5.1, §5.4). A plan type adds its own
# (`PlanKind.fields`). `says` is checked by says.check_says, apart from the walk.
PLAN_FIELDS: dict[str, Field] = {
    "plan_id": Field(_plan_id),
    "route": Field(_enum("route")),
    "type": Field(_enum("type")),
    "made": Field(check_utc),
    "expires": Field(check_utc),
    "account": Field(plain_text(320)),
    "needs": Field(_objects(20), NEED_FIELDS),
    "zone": Field(check_zone),
    "items": Field(_objects(LIST_MAX), ITEM_FIELDS),
    "skipped": Field(_objects(50), SKIPPED_FIELDS),
    "ids": _IDS,
    "action": Field(_enum("action")),
    "source_folder_id": Field(check_id),
    "as_of": Field(check_utc),
    "from_now_on": Field(
        _one_of_or_none("rule", "override"),
        {"rule": Field(_object, RULE_FIELDS), "override": Field(_object, OVERRIDE_FIELDS)},
    ),
    "window": Field(_object, _SPAN),
    "how": Field(_enum("how")),
    "move_to": Field(_object, _SPAN),
    "answer": Field(_enum("answer")),
    "unless_clash": Field(check_bool),
    "send_response": Field(check_bool),
    "receipt": Field(_object, UNDO_RECEIPT_FIELDS),
}


def _check_text_value(value: object, where: str, budget: list[int]) -> None:
    """A free-text value: text, null, or lists and maps of text, within a length budget."""
    if value is None:
        return
    if isinstance(value, str):
        if any(unicodedata.category(c) == "Cs" or c == "\x00" for c in value):
            raise _fail(where, "holds a lone surrogate or NUL")
        budget[0] -= len(value)
        if budget[0] < 0:
            raise _fail(where, "is over its cap")
        return
    if isinstance(value, list):
        for n, entry in enumerate(value):
            _check_text_value(entry, f"{where}[{n}]", budget)
        return
    if isinstance(value, dict):
        for key, entry in value.items():
            if not isinstance(key, str) or not _KEY_RE.fullmatch(key):
                raise _fail(where, "has a key that is not a plain name")
            _check_text_value(entry, f"{where}.{key}", budget)
        return
    raise _fail(where, "must be text")


def _check_text_tree(origin: str, value: object, where: str, restore: bool) -> None:
    if not isinstance(value, dict):
        raise _fail(where, f"{origin} must be an object")
    caps = dict(OTHERS_WROTE_CAPS if origin == "others_wrote" else AGENT_WROTE_CAPS)
    if restore:
        caps.update({k: max(v, caps.get(k, 0)) for k, v in RESTORE_TEXT_CAPS.items()})
    for key, text in value.items():
        if key not in caps:
            raise _fail(f"{where}.{key}", f"is not a key {origin} may hold")
        _check_text_value(text, f"{where}.{key}", [caps[key]])


def check_fields(
    node: object,
    fields: Mapping[str, Field],
    *,
    path: str = "plan",
    restore: bool = False,
) -> None:
    """Hold §1.3 over ``node`` against its schema (see the module docstring).

    Each key must be one ``fields`` names, or ``others_wrote``/``agent_wrote``; its
    value must pass the field's check; an object (or each object in a list) is walked
    against the field's children. ``restore`` marks undo's restore data, whose free
    text keeps its full length.
    """
    _object(node, path)
    for key, value in node.items():  # type: ignore[union-attr]
        where = f"{path}.{key}"
        if not isinstance(key, str) or not _KEY_RE.fullmatch(key):
            raise _fail(path, "has a key that is not a plain name")
        if key in ("others_wrote", "agent_wrote"):
            _check_text_tree(key, value, where, restore)
            continue
        field = fields.get(key)
        if field is None:
            raise _fail(where, "is not a field this may hold")
        field.check(value, where)
        if field.children is None:
            continue
        nested = restore or key in _RESTORE_CONTAINERS
        for n, child in enumerate(value if isinstance(value, list) else [value]):
            if isinstance(child, Mapping):
                spot = f"{where}[{n}]" if isinstance(value, list) else where
                check_fields(child, field.children, path=spot, restore=nested)


def canonical(value: Mapping[str, Any]) -> bytes:
    """The one serialization a plan or receipt is sized, stored and sealed in."""
    return json.dumps(
        value, ensure_ascii=False, sort_keys=True, separators=(",", ":"), allow_nan=False
    ).encode("utf-8")
