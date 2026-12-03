"""The shapes plans and receipts are made of (contracts §5.3, §1.3), and their checks.

Plans (``plans.py``) and receipts (``receipts.py``) are plain dicts, built and
checked here, never through a separate validation model (the house rule against
unwired I/O layers). This module holds what both need:

- **Closed vocabularies:** plan types, event types, roles, actions, ops, kinds.
- **Scalar checks:** UTC and local times, dates, zones, ids, addresses, etags.
- **The sub-shapes of §5.3:** ``When``, ``Who``, ``EventRef`` and ``State``.
- **``check_tree``,** the walk that holds §1.3 for a whole plan or receipt:

  * free text sits only under ``others_wrote`` (other people's words) or
    ``agent_wrote`` (the agent's), each key capped; a free-text key anywhere else
    is refused, so a subject can never sit where an action reads its target;
  * every field that steers an action (ids, addresses, who is notified, whether a
    response is sent, roles, actions, ops) is checked by type wherever it appears:
    an id is a Graph id, an address an address, a flag a real bool;
  * every other string is one line, with no control, format or separator
    characters; values are JSON only (no floats, tuples or sets).
"""

from __future__ import annotations

import json
import re
import unicodedata
from collections.abc import Callable, Mapping
from datetime import date, datetime, timezone
from typing import Any
from zoneinfo import ZoneInfo

from outlook_mcp.intents.envelope import OTHERS_WROTE_CAPS, WARNING_CODES, others_wrote, utc
from outlook_mcp.validation import _known_zone_keys, validate_email, validate_graph_id

# ── Vocabularies ──────────────────────────────────────────────────────────

PLAN_TYPES = ("schedule", "change_meeting", "clear_time", "answer_invites", "tidy", "undo")
MAILBOX, FAR_REACHING = "mailbox", "far_reaching"
ROUTES = (MAILBOX, FAR_REACHING)
EVENT_TYPES = ("singleInstance", "occurrence", "exception", "seriesMaster")
ROLES = ("organizer", "attendee")
ORGANIZER_ACTIONS = ("update", "cancel", "delete", "skip", "end_series")
ATTENDEE_ACTIONS = ("propose_time", "decline", "accept", "tentative")
CLEAR_TIME_ACTIONS = ("decline", "tentative", "cancel", "delete", "move")
TIDY_ACTIONS = ("archive", "move", "delete", "mark_read", "categorize")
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
# Keys that only ever hold free text, so they may appear only under `others_wrote`
# or `agent_wrote`. `name` is the one exception, for a rule's server-made name.
FREE_TEXT_KEYS = frozenset(
    set(OTHERS_WROTE_CAPS) | set(AGENT_WROTE_CAPS) | set(RESTORE_TEXT_CAPS) | {"displayName"}
)
# Where a rule's name comes from (§5.4): never anyone's words.
RULE_NAME_RE = re.compile(r"outlook-mcp tidy [0-9]{4}-[0-9]{2}-[0-9]{2} [A-Za-z0-9_-]{6}")
# Containers whose free text is restore data (undo's `set`/`expect`, a receipt's
# `was` and `snapshot`), capped by RESTORE_TEXT_CAPS.
_RESTORE_CONTAINERS = frozenset({"set", "expect", "was", "snapshot"})
# Characters no plain string may hold: control, format (bidi overrides, zero-width),
# surrogate, private use, line and paragraph separators.
_NOT_PLAIN = frozenset({"Cc", "Cf", "Cs", "Co", "Zl", "Zp"})
PLAIN_TEXT_MAX = 1_024
LIST_MAX = 1_000
ATTENDEES_AS_READ_MAX = 500
_KEY_RE = re.compile(r"[A-Za-z_][A-Za-z0-9_]{0,63}")

# ── Scalars ───────────────────────────────────────────────────────────────

_PLAN_ID_RE = re.compile(r"[A-Za-z0-9_-]{22}")
_UTC_RE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}Z")
_LOCAL_RE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}")
_DATE_RE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
_ETAG_RE = re.compile(r'W/"[A-Za-z0-9+/=_-]{1,512}"')
_MARKER_RE = re.compile(r"[A-Za-z0-9_-]{22}:[0-9]{1,3}")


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
        raise KeyError(f"{where}: {value!r} is not in the closed vocabulary")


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
    check_tree(value, path=where)


_STATE_KEYS = frozenset(
    {"start", "end", "online", "attendees", "recurrence_end", "others_wrote", "agent_wrote"}
)


def check_state(value: object, where: str = "state") -> None:
    """``State``: the before/after of a change, free text nested under its origin."""
    if not isinstance(value, dict) or set(value) - _STATE_KEYS:
        raise _fail(where, "must be a State: start, end, online, attendees, recurrence_end")
    for origin in ("others_wrote", "agent_wrote"):
        if origin in value and (
            not isinstance(value[origin], dict) or set(value[origin]) - {"location"}
        ):
            raise _fail(f"{where}.{origin}", "holds only the location")
    if "recurrence_end" in value:
        check_date(value["recurrence_end"], f"{where}.recurrence_end")
    if "online" in value:
        check_bool(value["online"], f"{where}.online")
    check_tree(value, path=where)


# ── The walk (§1.3) ───────────────────────────────────────────────────────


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


def _enum(key: str) -> Callable[[Any, str], None]:
    def check(value: object, where: str) -> None:
        if value not in _ENUMS[key]:
            raise _fail(where, f"{value!r} is not a known {key}")

    return check


def _list_of(limit: int, item: Callable[[Any, str], Any]) -> Callable[[Any, str], None]:
    def check(value: object, where: str) -> None:
        _check_list(value, where, limit, item)

    return check


# The fields that steer an action, checked by type wherever they appear.
STEERING: dict[str, Callable[[Any, str], Any]] = {
    **dict.fromkeys(
        (
            "id",
            "series_master_id",
            "calendar_id",
            "folder_id",
            "source_folder_id",
            "from_message_id",
            "parent",
            "ref",
            "from_folder",
            "to_folder",
            "move_to_folder",
        ),
        _id_or_none,
    ),
    "ids": _list_of(LIST_MAX, check_id),
    "address": check_address,
    **dict.fromkeys(
        ("notify", "attendees_removed", "from_addresses"),
        _list_of(ATTENDEES_AS_READ_MAX, check_address),
    ),
    "attendees": _list_of(ATTENDEES_AS_READ_MAX, _address_or_who),
    "attendees_added": _list_of(ATTENDEES_AS_READ_MAX, check_who),
    "organizer": check_who,
    "warnings": _list_of(20, _check_warning),
    **dict.fromkeys(
        (
            "send_response",
            "own_calendar",
            "is_organizer",
            "calendar_owner_is_user",
            "known",
            "is_cancelled",
        ),
        check_bool,
    ),
    **{key: _enum(key) for key in _ENUMS},
    "etag": _etag_or_none,
    "etag_after": _etag_or_none,
    "marker": check_marker,
    "event": check_event_ref,
    "existing": check_event_ref,
    "before": check_state,
    "after": check_state,
    "start": _start_or_end,
    "end": _start_or_end,
    **dict.fromkeys(("utc", "made", "expires", "as_of", "received"), check_utc),
    "local": check_local,
    "date": check_date,
    "zone": check_zone,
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


def check_tree(node: object, *, path: str = "plan", restore: bool = False) -> None:
    """Hold §1.3 over ``node`` and everything under it (see the module docstring)."""
    if isinstance(node, dict):
        for key, value in node.items():
            where = f"{path}.{key}"
            if not isinstance(key, str) or not _KEY_RE.fullmatch(key):
                raise _fail(path, "has a key that is not a plain name")
            if key in ("others_wrote", "agent_wrote"):
                _check_text_tree(key, value, where, restore)
                continue
            if key in FREE_TEXT_KEYS and not (
                key == "name" and isinstance(value, str) and RULE_NAME_RE.fullmatch(value)
            ):
                raise _fail(where, "free text belongs under others_wrote or agent_wrote")
            check = STEERING.get(key)
            if check is not None:
                check(value, where)
            check_tree(value, path=where, restore=restore or key in _RESTORE_CONTAINERS)
    elif isinstance(node, list):
        if len(node) > LIST_MAX:
            raise _fail(path, f"holds more than {LIST_MAX} entries")
        for n, value in enumerate(node):
            check_tree(value, path=f"{path}[{n}]", restore=restore)
    elif isinstance(node, str):
        check_plain(node, path)
    elif isinstance(node, bool) or node is None:
        return
    elif isinstance(node, int):
        if abs(node) > 2**53:
            raise _fail(path, "is out of range")
    else:
        raise TypeError(f"{path}: {type(node).__name__} is not plain JSON")


def canonical(value: Mapping[str, Any]) -> bytes:
    """The one serialization a plan or receipt is sized, stored and sealed in."""
    return json.dumps(
        value, ensure_ascii=False, sort_keys=True, separators=(",", ":"), allow_nan=False
    ).encode("utf-8")
