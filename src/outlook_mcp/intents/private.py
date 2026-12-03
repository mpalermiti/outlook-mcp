"""What the four private intent tools share (contracts §1.2, §6.1, §9.1).

``outlook_compose``, ``outlook_capture_task``, ``outlook_follow_up`` and
``outlook_save_contact`` each write once, in the user's own mailbox, and reach no
one: a draft, a task in one of their own To Do lists, a flag, a contact. They take
no plan and no approval step, so the rules that keep them safe live in each call:

- **The gate first.** ``read_only`` refuses (``ReadOnlyError``) and a withheld
  category refuses (``PermissionDeniedError``) before any Graph request (§9.1).
  None of them needs ``mail_send``: nothing they do sends or shows anything to
  anyone else.
- **Typed input.** Words only where a name is meant; ids are ids, and times are the
  typed forms of §3. Everything that can be checked without Graph is checked before
  the first request (§11).
- **Two outcomes** (§1.2): ``done``, or ``candidates`` when a name was unclear, with
  nothing written.
- **A receipt** (§6.1) for what was written, sealed under the process key, so
  ``outlook_undo`` can later verify it was this run's own. ``run`` is null: there
  is no plan. A write never goes out without one (review of #298, M1): the saved
  sign-in it names is required before any request (``require_account``), and each
  op is built before its write (``prepare``), so one that can't be made refuses the
  write (``receipt_unmade``). Only what Graph's reply alone can supply (the id of
  something created, the etag of something changed) can still be missing after the
  write, and then the answer says so in ``understood.no_receipt``, never a bare null.
- **Nothing after the write fails the call.** Once Graph has the draft, task, flag
  or contact, a later read that fails only leaves a field empty: an error then
  would read as "nothing happened", and a retry would write it twice.
"""

from __future__ import annotations

import re
from collections.abc import Awaitable, Callable
from datetime import date, datetime, timezone
from typing import Any, TypeVar
from zoneinfo import ZoneInfo

import httpx
from azure.core.exceptions import ClientAuthenticationError

from outlook_mcp._windows_zones import WINDOWS_TO_IANA
from outlook_mcp.errors import AuthRequiredError, OutlookMCPError, ReceiptError
from outlook_mcp.intents import receipts, shapes
from outlook_mcp.intents.budget import BudgetExhausted
from outlook_mcp.intents.envelope import build_envelope, cut
from outlook_mcp.permissions import check_permission
from outlook_mcp.validation import (
    has_control_characters,
    resolve_config_event_timezone,
    sanitize_output,
    validate_datetime,
)

OUTCOMES = frozenset({"done", "candidates"})

# The agent's own words, echoed back under `agent_wrote` (§1.3), each capped.
AGENT_ECHO_CAPS = {
    "title": 255,
    "given_name": 64,
    "surname": 64,
    "company": 80,
    "job_title": 80,
    "mobile_phone": 40,
    "business_phone": 40,
    "home_phone": 40,
    "birthday": 10,
    "notes": 160,
}

_DATE_ONLY = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
# A time without seconds, 2026-12-04T09:00 (the contracts' own example, §3.1), which
# `validate_datetime` reads once its seconds are written out.
_NO_SECONDS = re.compile(
    r"([0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2})(Z|[+-][0-9]{2}:[0-9]{2})?"
)
_GRAPH_LOCAL = re.compile(r"([0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2})")

T = TypeVar("T")

# What a request after a write may raise without failing the call: any anticipated
# failure (Graph's, a refused sign-in, a spent budget) and the transport's own. A
# second write's failure is one too, once a first has landed (review of #298, R2-1).
AFTER_WRITE_ERRORS = (
    OutlookMCPError,
    ClientAuthenticationError,
    BudgetExhausted,
    httpx.HTTPError,
    TimeoutError,
)


def gate(config: Any, category: str, tool: str) -> None:
    """``read_only`` and the tool's one category, before anything else (§9.1)."""
    check_permission(config, category, tool)


def require_account(signed_in: str | None) -> str:
    """The saved sign-in a receipt names. Without one there is no receipt to make, and
    no write goes out without its receipt, so the call stops before any request. A
    server that is signed in has one: it is the record the sign-in is kept under."""
    if not isinstance(signed_in, str) or not signed_in.strip():
        raise AuthRequiredError()
    return signed_in


def prepare(build: Callable[[], dict]) -> dict:
    """An op, built before its write; one that can't be made refuses the write."""
    try:
        return build()
    except ValueError as error:
        raise ReceiptError("receipt_unmade", str(error)) from None


async def after_write(read: Awaitable[T], default: T) -> T:
    """``read``'s answer, or ``default`` if Graph or the budget refuses it.

    Only for the reads that follow a write: the write happened, and the answer must
    say so whatever a later read does.
    """
    try:
        return await read
    except AFTER_WRITE_ERRORS:
        return default


def one_line(value: object, what: str, limit: int, *, empty: bool = False) -> str:
    """The agent's text for a one-line field: no control characters, within ``limit``."""
    if not isinstance(value, str):
        raise ValueError(f"{what} must be text.")
    text = value.strip()
    if not text and not empty:
        raise ValueError(f"{what} must not be empty.")
    if len(text) > limit:
        raise ValueError(f"{what} is {len(text)} characters; at most {limit}.")
    if has_control_characters(text) or any(c in text for c in "\r\n\t"):
        raise ValueError(f"{what} must be one line with no control characters.")
    return text


def agent_wrote(**fields: str | None) -> dict[str, str]:
    """The agent's words echoed back (§1.3): sanitized and capped, ``None`` left out."""
    return {
        key: cut(sanitize_output(str(value)), AGENT_ECHO_CAPS[key])
        for key, value in fields.items()
        if value is not None
    }


# ── Times (§3) ────────────────────────────────────────────────────────────


def write_zone(config_zone: str) -> str:
    """The IANA zone a written time is anchored in: the config's, as the classic
    writes anchor theirs (a legacy abbreviation falls back to UTC)."""
    return resolve_config_event_timezone(config_zone)


def due_time(value: object, what: str, zone: str, now: datetime) -> dict:
    """A typed instant or date (§3.1) as the wall time it names in ``zone``.

    A date is that day at 00:00 (§8.1). Anything before today in ``zone`` is refused:
    a bare ``3d`` means three days *ago*, and ``+3d`` three days from now.
    Returns ``{value, local, utc, zone, date_only}``.
    """
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{what} must be a date or a time: 2026-12-04, 2026-12-04T09:00, +3d.")
    value = value.strip()
    tz = ZoneInfo(zone)
    if _DATE_ONLY.fullmatch(value):
        try:
            day = date.fromisoformat(value)
        except ValueError:
            raise ValueError(f"{what}: {value} is not a real date.") from None
        local = datetime(day.year, day.month, day.day)
        moment = local.replace(tzinfo=tz).astimezone(timezone.utc)
        date_only = True
    else:
        short = _NO_SECONDS.fullmatch(value)
        spelled = f"{short.group(1)}:00{short.group(2) or ''}" if short else value
        try:
            instant = validate_datetime(spelled, zone, now=now)
        except ValueError as exc:
            raise ValueError(f"{what}: {exc}") from None
        moment = datetime.strptime(instant, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)
        local = moment.astimezone(tz).replace(tzinfo=None)
        date_only = False
    today = now.astimezone(tz).date()
    if local.date() < today:
        raise ValueError(
            f"{what} is before today ({today.isoformat()} in {zone}). A bare 3d means three "
            "days ago; +3d is three days from now."
        )
    return {
        "value": value,
        "local": local.strftime("%Y-%m-%dT%H:%M:%S"),
        "utc": moment,
        "zone": zone,
        "date_only": date_only,
    }


def is_date_only(value: object) -> bool:
    """A typed time that is a date and nothing more (``2026-12-04``)."""
    return isinstance(value, str) and bool(_DATE_ONLY.fullmatch(value.strip()))


def today_start(zone: str, now: datetime) -> str:
    """Today's 00:00 in ``zone``, as a Graph wall time."""
    day = now.astimezone(ZoneInfo(zone)).date()
    return f"{day.isoformat()}T00:00:00"


def graph_time(dated: dict) -> dict:
    """A Graph ``dateTimeTimeZone`` for a wall time from ``due_time``."""
    return {"dateTime": dated["local"], "timeZone": dated["zone"]}


def when_from_graph(value: object) -> dict | None:
    """Graph's ``{dateTime, timeZone}`` as a ``When`` (§5.3), or ``None``.

    ``None`` when it is missing or its zone is one this server can't name in IANA
    terms: a time it can't place is better left out than guessed.
    """
    if not isinstance(value, dict):
        return None
    stamp = _GRAPH_LOCAL.match(str(value.get("dateTime") or ""))
    name = value.get("timeZone")
    if stamp is None or not isinstance(name, str):
        return None
    zone = name if name in ("UTC", "Etc/UTC") else WINDOWS_TO_IANA.get(name, name)
    try:
        tz = ZoneInfo(zone)
        shapes.check_zone(zone)
    except (ValueError, KeyError, OSError):
        return None
    local = datetime.strptime(stamp.group(1), "%Y-%m-%dT%H:%M:%S")
    return shapes.when_at(local.replace(tzinfo=tz), zone)


def utc_of(when: dict | None) -> str | None:
    return when["utc"] if when else None


# ── Receipts and the answer ───────────────────────────────────────────────


def etag(value: object) -> str | None:
    """Graph's ``@odata.etag`` when it has a receipt's shape, else ``None``."""
    try:
        return shapes.check_etag(value)
    except ValueError:
        return None


# Why a write has no receipt, in the answer's `understood.no_receipt`: only what
# Graph's reply alone supplies can still be missing once the write has happened.
NO_ID = "Graph's reply did not name what was written, so no receipt could point at it."
NO_ETAG = (
    "Graph's reply carried no version (etag) for what was changed, so undo couldn't "
    "check it is still as written."
)
UNSEALED = "The receipt couldn't be sealed."


def seal(tool: str, ops: list[dict], *, signed_in: str, now: datetime) -> dict:
    """The sealed receipt for ``ops`` (§6.1). A private tool's ops are few (at most ten
    tasks), so one receipt holds them all."""
    return receipts.build_receipts(
        from_tool=tool,
        run=None,
        made=now,
        account=signed_in,
        id_family=receipts.id_family_now(),
        ops=ops,
    )[0]


def answer(
    tool: str,
    outcome: str,
    *,
    now: datetime,
    understood: dict,
    sections: list[dict],
    graph_requests: int,
    ops: list[dict] | None = None,
    signed_in: str | None = None,
    missing: list[str] | None = None,
    next: list[dict] | None = None,
    failed_sections: list[dict] | None = None,
) -> dict:
    """A private tool's envelope (§1.1): its sections, and the receipt beside them.

    ``ops`` are what was written; ``missing`` the reasons any write has no op. A write
    without a receipt always says why, in ``understood.no_receipt``.
    """
    receipt = None
    reasons = list(dict.fromkeys(missing or []))
    if ops:
        try:
            receipt = seal(tool, ops, signed_in=require_account(signed_in), now=now)
        except (ValueError, AuthRequiredError):
            # After the write: say so, never fail a call whose write happened.
            reasons.append(UNSEALED)
    if reasons:
        understood = {**understood, "no_receipt": " ".join(reasons)}
    env = build_envelope(
        tool=tool,
        outcome=outcome,
        as_of=now,
        understood=understood,
        sections=sections,
        failed_sections=list(failed_sections or []),
        graph_requests=graph_requests,
        next=list(next or []),
    )
    env["receipt"] = receipt
    return env
