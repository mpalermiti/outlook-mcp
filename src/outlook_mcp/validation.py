"""Input validation — patterns ported from olkcli (MIT)."""

import base64
import binascii
import logging
import re
from datetime import date, datetime, time, timedelta, timezone
from functools import lru_cache
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError, available_timezones

from outlook_mcp.config import DEFAULT_CONFIG_DIR

logger = logging.getLogger(__name__)

# Where a bad `config.timezone` is fixed. Kept next to the logger so the
# read path and the write path quote the same sentence.
CONFIG_REMEDY_TEXT = f"Set `timezone` in {DEFAULT_CONFIG_DIR}/config.json."


@lru_cache(maxsize=1)
def _known_zone_keys() -> frozenset[str]:
    """Every zone key this host's database holds, built once.

    Membership here, rather than "does ``ZoneInfo`` raise", because the two
    disagree by platform: macOS resolves names against a case-insensitive
    ``/usr/share/zoneinfo``, so ``ZoneInfo("america/los_angeles")`` succeeds
    there and the name goes to Graph exactly as written, while a Linux
    tzdata-only install refuses the same string. A validator built on the
    exception therefore passes on a contributor's laptop and rejects in
    production. ``available_timezones()`` is the same set everywhere.

    Cached because it walks the database — ~50 ms per call, and
    ``config.timezone`` is resolved on every calendar read.
    """
    return frozenset(available_timezones())


# Process-local latch so the legacy-zone substitution warns at most once per
# run rather than on every event created.
_warned_legacy_config_zone: set[str] = set()

# Graph API entity ID pattern: alphanumeric, =, +, /, -
# The three patterns below are applied with `fullmatch`, never `match`: with
# `match`, the closing `$` also matches before one final newline, so
# "AAMk…=\n" and "a@b.com\n" validated.
_GRAPH_ID_RE = re.compile(r"^[a-zA-Z0-9_=+/\-]{1,1024}$")

# A Message-ID header value, as Graph keeps it in `internetMessageId`: printable
# ASCII without spaces, at most a header line (998, RFC 5322), and an `@`. No
# Graph id can contain `@`, which is what tells the two apart. Angle brackets
# are usual but not required: Graph stores the value as the sender wrote it
# (3 of 200 measured had none) and matches it exactly, so nothing is added or
# stripped here.
_INTERNET_MESSAGE_ID_RE = re.compile(r"^[\x21-\x7e]{3,998}$")

# Email pattern (simplified but sufficient for validation)
_EMAIL_RE = re.compile(r"^[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}$")

# Phone pattern
_PHONE_RE = re.compile(r"^[0-9 ()+.\-]{1,30}$")

# An event key (`key` on the event tools) is stored in an extended property and
# found with `ep/value eq '<key>'` inside a `$filter` string literal. So it is
# held to characters no literal needs escaping for and no query string reads
# differently: no quote, space, slash, `+` (a space to some decoders) or `%`.
# 128 is room for a typed booking reference ("flight:AB12CD:LHR-JFK") with
# plenty to spare.
EVENT_KEY_MAX = 128
_EVENT_KEY_RE = re.compile(rf"^[A-Za-z0-9._:@\-]{{1,{EVENT_KEY_MAX}}}$")

# What a header's quoted string carries as written: printable ASCII except `"`,
# which would end it, and `\`, which escapes the next character (RFC 9110
# qdtext, less tab and the obsolete non-ASCII bytes). CR and LF, which would end
# the header line, are outside it, and so is anything the HTTP client cannot
# encode in a header at all.
_HEADER_QUOTED_TEXT_RE = re.compile(r"[ !#-\[\]-~]+")

# KQL characters to strip. The value is embedded as `$search="<value>"`, so the
# only real boundary is the string literal itself. Verified live against Graph:
#   "  MUST strip — an embedded quote makes Graph SILENTLY DISCARD $search and
#      return the whole mailbox (200, no error). This is the actual vector.
#   \  MUST strip — a real escape metachar. `\s` is a 400 (unrecognized escape)
#      and a trailing `\` escapes our closing quote (400, unterminated literal).
#   *  stripped — buys nothing (Graph already prefix-matches: `subject:Amaz` and
#      `subject:Amaz*` both return 50), and a bare `*` would become a silent
#      whole-mailbox read where it is currently a loud 400.
#   &|! stripped — not operators. Graph's operators are the uppercase words
#      AND/OR/NOT; the symbol forms silently zero out an otherwise-matching query.
# `:` `(` `)` are deliberately NOT stripped — they are the property-restriction and
# grouping syntax the tools document, and stripping `:` silently turned every
# documented query into a zero-result free-text phrase.
_KQL_DANGEROUS = re.compile(r'["&|!*\\]')

# Relative datetime offsets: `7d`, `-7d`, `+2h`, `30m`, `2w`, `now`.
# Bare and `-` mean before now; `+` means after. Bounded to 5 digits so a
# nonsense magnitude is a validation error rather than a datetime overflow.
_RELATIVE_RE = re.compile(r"^([+-]?)(\d{1,5})([mhdw])$", re.IGNORECASE)
_RELATIVE_UNITS = {"m": "minutes", "h": "hours", "d": "days", "w": "weeks"}

# Control characters (C0 + C1 + DEL), excluding \n and \t
_CONTROL_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]")
# ANSI escape sequences
_ANSI_ESCAPE = re.compile(r"\x1b\[[0-9;]*[a-zA-Z]")
# A lone UTF-16 surrogate is a legal code point in a str but has no UTF-8 encoding,
# so a reply carrying one cannot be written: on stdio the SDK's writer raises and the
# server process exits (#186). Senders reach one through a declared charset (utf-7
# `+2AA-`) and through a JSON `\ud800` escape in anything Graph returns.
_LONE_SURROGATE = re.compile(r"[\ud800-\udfff]")

# ISO 8601 datetime: strict pattern to reject injection attempts
_ISO_DATETIME_RE = re.compile(
    r"^\d{4}-\d{2}-\d{2}"  # date
    r"(?:T\d{2}:\d{2}:\d{2}"  # optional time
    r"(?:\.\d+)?"  # optional fractional seconds
    r"(?:Z|[+-]\d{2}:\d{2})?"  # optional timezone
    r")?$"
)

# Time zone abbreviations an agent reaches for when a user says "3pm Pacific".
# None of these resolve as IANA keys, so they land in `resolve_timezone`'s error
# path; naming them there turns "not a zone name the database contains" into the
# sentence that actually fixes the call.
#
# The invariant is "only abbreviations zoneinfo *cannot* resolve", and it is
# guarded in both directions by `test_the_abbreviation_table_holds_only_
# unresolvable_names`. It was false when this shipped: `CET`, `EET` and `WET`
# all resolve, so the refusal branch was dead for them and they were handed
# to Graph unchecked. They live in the table below now.
_TIME_ZONE_ABBREVIATIONS = frozenset(
    {
        "PT",
        "PST",
        "PDT",
        "MT",
        "MDT",
        "CT",
        "CST",
        "CDT",
        "ET",
        "EDT",
        "AKST",
        "AKDT",
        "ADT",
        "NST",
        "NDT",
        "BST",
        "CEST",
        "EEST",
        "WEST",
        "AEST",
        "AEDT",
        "ACST",
        "ACDT",
        "AWST",
        "NZST",
        "NZDT",
        "SGT",
        "PHT",
        "KST",
        "JST",
        "IST",
        "ICT",
    }
)

# Zone names the IANA database *does* resolve and Graph rejects with
# `400 TimeZoneNotSupportedException` — verified live 2026-09-21 (EST/MST/HST)
# and 2026-09-23 (CET/EET/WET), alongside `America/Los_Angeles`, `Pacific
# Standard Time`, `GMT`, `US/Pacific`, `Etc/UTC` and `UTC`, which are all
# accepted. Each maps to the zone a caller reaching for it meant.
_ZONES_GRAPH_REFUSES = {
    "EST": "America/New_York",
    "MST": "America/Denver",
    "HST": "Pacific/Honolulu",
    "CET": "Europe/Paris",
    "EET": "Europe/Athens",
    "WET": "Europe/Lisbon",
}

# Of those, the ones that are *also* fixed offsets which never observe daylight
# saving — so they would be the wrong anchor for a DST-crossing series even if
# Graph took them. `CET`/`EET`/`WET` are deliberately not here: tzdata gives
# them CEST/EEST/WEST, verified 2026-09-23 (Jan +1:00, Jul +2:00 for CET), so
# saying that of them would be false and the reason has to stay true per entry.
_FIXED_OFFSET_ZONES = frozenset({"EST", "MST", "HST"})

WELL_KNOWN_FOLDERS = {
    "inbox",
    "drafts",
    "sentitems",
    "deleteditems",
    "junkemail",
    "archive",
    "outbox",
}


def validate_graph_id(value: str) -> str:
    """Validate a Microsoft Graph entity ID."""
    if not value:
        raise ValueError("Graph ID must not be empty")
    if len(value) > 1024:
        raise ValueError("Graph ID too long (max 1024 chars)")
    if not _GRAPH_ID_RE.fullmatch(value):
        raise ValueError(f"Graph ID contains invalid characters: {value[:50]}")
    return value


def validate_internet_message_id(value: str) -> str:
    """Validate a Message-ID header value (``<id@host>``) for an exact lookup."""
    if "@" not in value or not _INTERNET_MESSAGE_ID_RE.fullmatch(value):
        raise ValueError(
            f"Invalid Message-ID: {value[:50]!r}. Pass the header value whole, "
            "e.g. <abc123@mail.example.com>."
        )
    return value


def validate_email(value: str) -> str:
    """Validate an email address."""
    if not _EMAIL_RE.fullmatch(value):
        raise ValueError(f"Invalid email address: {value[:50]}")
    return value


def has_time_zone_database() -> bool:
    """Whether *any* IANA database is reachable, asked by resolving a key that
    every database has.

    Importability of ``tzdata`` is a proxy for this, not the thing itself: a
    POSIX host with ``/usr/share/zoneinfo`` and no ``tzdata`` installed has a
    database, and would have been told its install was broken.
    """
    try:
        ZoneInfo("UTC")
    except (ZoneInfoNotFoundError, ValueError, OSError):
        return False
    return True


def resolve_timezone(name: str, remedy: str | None = None) -> ZoneInfo:
    """Return the ``ZoneInfo`` for ``name``, or say why it would not load.

    Shared by the calendar read path (where ``name`` is ``config.timezone``)
    and the calendar write path (where it is that or a caller-supplied
    ``timezone`` argument). An unhandled ``ZoneInfoNotFoundError`` reaches the
    model as a message-free ``Error executing tool …`` — ``_wrap_tool_errors``
    keeps the text of an *unexpected* exception on the server, which is right
    for a crash and wrong for a bad zone name. Raising ``ValueError`` routes it
    through ``ToolInputError`` instead, so the message survives the trip.

    The three ways the lookup fails need different fixes, so they get different
    messages: an abbreviation is the mistake an agent actually makes and the
    one Graph answers with an opaque ``TimeZoneNotSupportedException``; a name
    no database contains is a typo; no database at all is a broken install —
    ``tzdata`` is a dependency exactly so that Windows and slim Linux images
    have one.

    ``ValueError`` is caught alongside ``ZoneInfoNotFoundError`` because
    zoneinfo raises it, not the subclass, for a path-shaped key:
    ``/etc/localtime`` is a plausible thing to put in a config file and would
    otherwise escape both the truncation and the hint. ``OSError`` joins them
    because ``ZoneInfo`` resolves a name against the filesystem where one
    exists, so a name too long to be a path component fails there instead —
    ``'x' * 256`` raises ``OSError [Errno 63] File name too long`` on macOS
    while raising ``ZoneInfoNotFoundError`` on a Windows tzdata-only install.
    That platform split is why it went unnoticed: the escape is invisible on
    the machine this was written on, and reaches the model as a message-free
    crash on the maintainer's.

    ``remedy`` is appended to the not-a-zone message, and the caller supplies
    it because only the caller knows where the value came from. Naming
    ``config.json`` unconditionally told a *model* to go and edit the
    operator's config file to fix its own tool argument.
    """
    try:
        if name not in _known_zone_keys():
            raise ZoneInfoNotFoundError(f"No time zone found with key {name}")
        return ZoneInfo(name)
    except (ZoneInfoNotFoundError, ValueError, OSError) as exc:
        if not has_time_zone_database():
            raise ValueError(
                f"Invalid timezone: {name[:50]} — this host has no IANA time zone "
                "database, so no zone name would resolve. Reinstall "
                "outlook-graph-mcp to pick up its `tzdata` dependency."
            ) from exc
        if name.strip().upper() in _TIME_ZONE_ABBREVIATIONS:
            raise ValueError(
                f"Invalid timezone: {name[:50]} — that is a time zone "
                "abbreviation, not a zone name. Use the IANA name for the "
                "place, which carries the daylight-saving rules with it: "
                "America/Los_Angeles, America/New_York, Europe/London."
            ) from exc
        raise ValueError(
            f"Invalid timezone: {name[:50]} — not a zone name the IANA database "
            f"contains. Use an IANA name like America/Los_Angeles or UTC."
            + (f" {remedy}" if remedy else "")
        ) from exc


def validate_event_timezone(name: str) -> str:
    """Validate a zone name for the ``timeZone`` field of a Graph event.

    Stricter than :func:`resolve_timezone`, and deliberately a separate
    function rather than a stricter mode of it. ``resolve_timezone`` also
    answers for ``config.timezone``, which is loaded at startup: tightening it
    would turn a working install into one that dies on the next upgrade, and
    the rule there is accept-and-warn for legacy config, hard-error only where
    no stored config can carry the mistake. A ``timezone`` tool argument is
    written fresh on every call, so it can be held to the higher standard.

    What the extra standard buys: ``EST`` resolves perfectly well in Python and
    Graph answers it with ``400 TimeZoneNotSupportedException`` — a network
    round trip to learn what we already knew, reported in Graph's words rather
    than ours. Returns the name unchanged so callers rebind rather than
    validate-and-discard.
    """
    key = name.strip() if isinstance(name, str) else name
    if not key:
        # An empty string is a caller who meant something and sent nothing.
        # Falling back to the configured zone would anchor the event somewhere
        # they never named and report success, while a whitespace-only value
        # one keystroke away is refused — so refuse both, the same way.
        raise ValueError(
            "timezone is empty. Omit it to anchor the event in the server's "
            "configured zone, or pass an IANA zone name like America/Los_Angeles."
        )
    replacement = _ZONES_GRAPH_REFUSES.get(key.upper())
    if replacement:
        # The second clause is true of EST/MST/HST and false of CET/EET/WET,
        # which do observe daylight saving — so it is stated per entry rather
        # than of the table, and the table's own comment says why.
        also_fixed = (
            " and it is a fixed-offset zone that would not follow daylight saving even if it did"
            if key.upper() in _FIXED_OFFSET_ZONES
            else ""
        )
        raise ValueError(
            f"Invalid timezone: {key[:50]} — Microsoft Graph rejects it{also_fixed}. "
            f"Use {replacement}."
        )
    resolve_timezone(key, remedy="Pass it as the `timezone` argument.")
    return key


def resolve_config_event_timezone(name: str) -> str:
    """The zone to anchor an event in when the caller named none.

    Same standard as :func:`validate_event_timezone` with one exception, and
    the exception is the point: a *stored* ``config.timezone`` of ``EST`` came
    from an install that worked. Before events carried a real zone at all, the
    value was never sent — every event went out labelled ``UTC`` — so nothing
    ever rejected it, and a config file on disk today can perfectly well hold
    one. Refusing it here would leave that server running, reading calendars
    happily, and failing every ``outlook_create_event`` that does not pass an
    explicit ``timezone``. An upgrade must not do that.

    So such a value falls back to ``UTC`` — which is *exactly* what every event
    this server wrote was anchored in before 1.23.0 — and says so, once per run
    per name, naming the config key and the one-line change that earns the fix.
    Nothing about that install gets worse; it simply does not get better until
    someone edits the config.

    Translating ``EST`` to ``America/New_York`` was the obvious alternative and
    is wrong: they are not the same zone. ``EST`` is a fixed UTC−05:00 with no
    daylight saving, which is how ``resolve_timezone`` — and therefore every
    calendar *read* — already interprets that config value. Anchoring writes in
    a DST-observing zone would make the two halves of the server disagree about
    the same string every summer, and would be this function inventing a
    meaning the operator never asked for. The same argument is why a *typo* is
    refused rather than guessed at; it applies here too.

    An explicit ``timezone`` argument gets no tolerance at all — it is written
    fresh on every call and cannot be a legacy anything.
    """
    key = name.strip() if isinstance(name, str) else name
    if key and str(key).upper() in _ZONES_GRAPH_REFUSES:
        better = _ZONES_GRAPH_REFUSES[str(key).upper()]
        if key not in _warned_legacy_config_zone:
            _warned_legacy_config_zone.add(key)
            # The parenthetical is true of EST/MST/HST and false of CET/EET/WET,
            # so it is chosen per entry — the same split `validate_event_timezone`
            # makes. Telling an operator that CET "never observes daylight saving"
            # would be false diagnostic information in the one message they get.
            why = (
                f" (not {key!r}, which is a fixed offset that never observes daylight saving)"
                if str(key).upper() in _FIXED_OFFSET_ZONES
                else ""
            )
            logger.warning(
                "config.timezone is %r, which Microsoft Graph rejects for calendar "
                "events. Anchoring them in UTC, as this server did before it sent a "
                "zone at all — so recurring events will still shift an hour across a "
                "daylight-saving change. Set `timezone` in "
                f"{DEFAULT_CONFIG_DIR}/config.json "
                "to %s%s to fix that.",
                key,
                better,
                why,
            )
        return "UTC"
    # Not `validate_event_timezone`: its remedy names the `timezone` argument,
    # and this value came from the config file.
    resolve_timezone(name, remedy=CONFIG_REMEDY_TEXT)
    return name.strip()


def _resolve_relative(value: str, reference: datetime) -> str | None:
    """``value`` as a UTC instant if it is ``now`` or a relative offset, else None."""
    if value.strip().lower() == "now":
        return reference.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    relative = _RELATIVE_RE.match(value.strip())
    if relative is None:
        return None
    sign, magnitude, unit = relative.groups()
    offset = timedelta(**{_RELATIVE_UNITS[unit.lower()]: int(magnitude)})
    # Bare and `-` look backwards; only `+` looks forward.
    resolved = reference + offset if sign == "+" else reference - offset
    return resolved.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def resolve_relative_datetime(value: str, *, now: datetime | None = None) -> str:
    """Validate ``value``, resolving only the relative forms; ISO comes back as written.

    For the write paths that must not normalize ISO 8601 input (#74): a naive
    value has no instant until a zone resolves it, and an all-day event needs
    the midnight the caller wrote, not that midnight converted to UTC. A
    relative offset or ``now`` names an instant on its own, so it is resolved
    to UTC exactly as ``validate_datetime`` resolves it. Anything else is
    validated and returned unchanged — the same object, not a copy.
    """
    resolved = _resolve_relative(value, now or datetime.now(timezone.utc))
    if resolved is not None:
        return resolved
    validate_datetime(value)
    return value


def validate_datetime(value: str, tz: str = "UTC", *, now: datetime | None = None) -> str:
    """Validate and re-serialize a datetime string to UTC.

    Accepts ISO 8601, and relative offsets against the current instant:
    ``7d`` / ``-7d`` are seven days *ago*, ``+7d`` is seven days from now, and
    ``now`` is this moment. Units are ``m`` / ``h`` / ``d`` / ``w``, case
    insensitive. Bare-means-ago follows the convention every other CLI uses and
    the one agents reach for unprompted — but it is an asymmetry, so it is stated
    in every docstring that takes a date.

    Rejects injection attempts. Returns a safe ISO 8601 string suitable for
    OData filters.

    `tz` is the IANA zone that *zone-less* input is interpreted in — a naive
    datetime ("2026-10-22T12:30:00") or a bare date ("2026-10-22"), which the
    caller has told us nothing about. Input that already carries a `Z` or an
    offset pins its own instant and is unaffected.

    Callers with a Config pass `config.timezone`; the default keeps zone-less
    input meaning UTC. It must never be resolved against the host clock: that
    made an identical query mean different instants on a UTC container and on
    a laptop in California, silently skewing every date filter and the send
    time of every scheduled message.
    """
    resolved = _resolve_relative(value, now or datetime.now(timezone.utc))
    if resolved is not None:
        return resolved

    # First pass: reject anything that doesn't look like a date
    if not _ISO_DATETIME_RE.match(value):
        raise ValueError(
            f"Invalid datetime format: {value[:50]}. Use ISO 8601 "
            "(2026-10-22 or 2026-10-22T14:30:00Z), or a relative offset — "
            "7d for seven days ago, +7d for seven days from now, `now` for "
            "this moment (units: m, h, d, w)."
        )

    # `tz` is `config.timezone` on every caller, so the remedy is the config file.
    zone = resolve_timezone(tz, remedy=CONFIG_REMEDY_TEXT)

    # Second pass: actually parse it to ensure validity
    try:
        if "T" in value:
            # Full datetime
            if value.endswith("Z"):
                dt = datetime.fromisoformat(value.replace("Z", "+00:00"))
            else:
                dt = datetime.fromisoformat(value)
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=zone)
            # Re-serialize to UTC ISO 8601
            utc_dt = dt.astimezone(timezone.utc)
            return utc_dt.strftime("%Y-%m-%dT%H:%M:%SZ")
        else:
            # Date only — midnight in `tz`
            dt = datetime.strptime(value, "%Y-%m-%d").replace(tzinfo=zone)
            return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    except (ValueError, OverflowError) as e:
        raise ValueError(f"Invalid datetime: {value[:50]}") from e


def sanitize_kql(query: str) -> str:
    """Sanitize a KQL search query to prevent injection.

    The value is embedded as ``$search="<value>"``; the surrounding quotes are
    load-bearing (an unquoted ``:`` is a Graph 400), so the strip only has to
    protect the string-literal boundary. See ``_KQL_DANGEROUS``.
    """
    sanitized = _KQL_DANGEROUS.sub("", query)
    if not sanitized.strip():
        # Would send $search="" — Graph answers with an opaque BadRequest.
        raise ValueError(
            f"Search query is empty after sanitization: {query[:50]!r}. "
            "Quotes, backslashes and the characters & | ! * are removed; "
            "use KQL syntax like subject:budget or from:sarah@acme.com."
        )
    return f'"{sanitized}"'


# ── Typed time windows (intent contracts §3) ──────────────────────────────
#
# The intent tools take a window as one of a closed set of typed forms and parse
# no natural language: an agent that typed "tomorrow at 3" is told the exact
# value to pass instead, never guessed for. A window is a half-open
# ``[start, end)`` pair of UTC instants computed in one zone, the same zone that
# shows the times back.

_WINDOW_KEYWORDS = ("today", "tomorrow", "this_week", "next_week")

# Every accepted form, quoted whole in each refusal so the next call can be right.
WINDOW_FORMS = (
    "A window is one of: today, tomorrow, this_week or next_week (weeks start on "
    "Monday); an offset, where +7d is the next seven days and 7d or -7d the last "
    "seven (units m, h, d, w); a date such as 2026-11-27 for that whole day; or two "
    "times joined by '/', each a date, a date and time, an offset or now, such as "
    "now/+7d or 2026-11-27T09:00:00/2026-11-27T17:00:00."
)


def _first_instant_of_local_day(day: date, zone: ZoneInfo) -> datetime:
    """Local midnight of ``day`` in ``zone``, as a UTC instant.

    A midnight that falls in a daylight-saving gap does not exist (America/Santiago
    skips 00:00-01:00 on the day its clocks go forward). The day then starts at the
    first instant after the gap: the earliest instant whose wall time is at or past
    midnight, found by bisection between the two readings of the missing time.
    """
    wall = datetime.combine(day, time(0))
    early = wall.replace(tzinfo=zone, fold=0).astimezone(timezone.utc)
    if early.astimezone(zone).replace(tzinfo=None) == wall:
        return early
    late = wall.replace(tzinfo=zone, fold=1).astimezone(timezone.utc)
    low, high = min(early, late), max(early, late)
    # Invariant: wall(low) < midnight <= wall(high). One-second resolution is
    # finer than any zone's transition times.
    while high - low > timedelta(seconds=1):
        middle = low + (high - low) / 2
        if middle.astimezone(zone).replace(tzinfo=None) >= wall:
            high = middle
        else:
            low = middle
    return high.replace(microsecond=0)


def _window_refusal(value: str, now_local: datetime, why: str | None = None) -> ValueError:
    """The refusal for a window outside the grammar, with a typed value to pass instead."""
    example = (now_local + timedelta(days=1)).strftime("%Y-%m-%dT15:00")
    shown = sanitize_output(value[:60])
    reason = f" {why}" if why else ""
    return ValueError(
        f"Invalid window {shown!r}.{reason} {WINDOW_FORMS} Phrases are not read: for "
        f"'tomorrow at 3', pass {example} instead."
    )


def _instant(value: str, zone_name: str, now: datetime) -> datetime:
    """One side of an interval: ``validate_datetime`` read in ``zone_name``, as a datetime."""
    utc = validate_datetime(value, zone_name, now=now)
    return datetime.strptime(utc, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)


def resolve_window(
    value: str,
    zone: str,
    *,
    now: datetime | None = None,
    max_days: int | None = None,
    zone_remedy: str | None = CONFIG_REMEDY_TEXT,
) -> tuple[datetime, datetime]:
    """Resolve a typed window to ``(start, end)``: aware UTC datetimes, ``end`` exclusive.

    Forms (``WINDOW_FORMS``): a keyword (``today``, ``tomorrow``, ``this_week``,
    ``next_week``); an offset, where ``+N`` is ``[now, now + N]`` and a bare or
    ``-N`` is ``[now - N, now]``, as for every other relative time here; an ISO
    date, that local day; or ``A/B``, two instants as ``validate_datetime`` reads
    them, B later than A. Days and weeks are local to ``zone`` (weeks start on
    Monday), so a day is 23 or 25 hours long across a daylight-saving change.

    ``zone`` is an IANA name, checked by :func:`resolve_timezone` with
    ``zone_remedy`` appended to its refusal: the config file's remedy by default,
    since the intent tools read windows in ``config.timezone`` unless a tool takes
    its own zone argument. ``max_days`` is the calling tool's longest span.
    """
    reference = now or datetime.now(timezone.utc)
    tz = resolve_timezone(zone, remedy=zone_remedy)
    now_local = reference.astimezone(tz)
    if not isinstance(value, str) or has_control_characters(value) or not value.strip():
        raise _window_refusal(str(value), now_local)
    text = value.strip()
    lowered = text.lower()

    start: datetime
    end: datetime
    if lowered in _WINDOW_KEYWORDS:
        today = now_local.date()
        if lowered in ("today", "tomorrow"):
            first = today + timedelta(days=0 if lowered == "today" else 1)
            days = 1
        else:
            first = today - timedelta(days=today.weekday())
            if lowered == "next_week":
                first += timedelta(days=7)
            days = 7
        start = _first_instant_of_local_day(first, tz)
        end = _first_instant_of_local_day(first + timedelta(days=days), tz)
    elif (offset := _RELATIVE_RE.match(text)) is not None:
        sign, magnitude, unit = offset.groups()
        span = timedelta(**{_RELATIVE_UNITS[unit.lower()]: int(magnitude)})
        start, end = (reference, reference + span) if sign == "+" else (reference - span, reference)
    elif "/" in text:
        left, _, right = text.partition("/")
        if not left.strip() or not right.strip() or "/" in right:
            raise _window_refusal(text, now_local)
        try:
            start = _instant(left.strip(), zone, reference)
            end = _instant(right.strip(), zone, reference)
        except ValueError as exc:
            raise _window_refusal(text, now_local) from exc
        if end <= start:
            raise _window_refusal(text, now_local, "The second time must be later than the first.")
    else:
        try:
            day = datetime.strptime(text, "%Y-%m-%d").date()
        except ValueError as exc:
            raise _window_refusal(text, now_local) from exc
        start = _first_instant_of_local_day(day, tz)
        end = _first_instant_of_local_day(day + timedelta(days=1), tz)

    if max_days is not None and end - start > timedelta(days=max_days):
        raise ValueError(
            f"Window {sanitize_output(text[:60])!r} spans more than {max_days} days, the "
            "longest this tool reads. Pass a shorter window."
        )
    return start, end


_CLOCK_RE = re.compile(r"^([0-9]{2}):([0-9]{2})$")


def validate_clock(value: str, *, end_of_day: bool = False) -> int:
    """A wall-clock time, ``HH:MM`` (contracts §3.1), as minutes after midnight.

    ``00:00`` to ``23:59``; ``24:00`` only where ``end_of_day`` says the value ends a
    day (agenda's ``day_end``), meaning the next midnight.
    """
    match = _CLOCK_RE.fullmatch(value) if isinstance(value, str) else None
    hours, minutes = (int(match.group(1)), int(match.group(2))) if match else (-1, -1)
    if end_of_day and (hours, minutes) == (24, 0):
        return 1440
    if not 0 <= hours <= 23 or not 0 <= minutes <= 59:
        shown = sanitize_output(str(value)[:20])
        only = " 24:00 only ends a day." if (hours, minutes) == (24, 0) else ""
        raise ValueError(f"Invalid time {shown!r}: pass HH:MM, 00:00 to 23:59.{only}")
    return hours * 60 + minutes


def validate_header_zone(name: str, remedy: str | None = None) -> str:
    """Return ``name`` if it can be written inside ``Prefer: outlook.timezone="…"`` as is.

    The zone that header names is Graph's own spelling of an event's stored
    zone, which is usually a Windows name ("Pacific Standard Time") that
    :func:`resolve_timezone` refuses — that is why the header is sent at all. So
    the check here is on what the header can carry rather than on the zone
    database: a name that would end the quoted value or the header line, or that
    the HTTP client cannot encode, is refused before any request is built.

    ``remedy`` is appended to the refusal, as in :func:`resolve_timezone`, since
    only the caller knows what to do instead.
    """
    if not isinstance(name, str) or not _HEADER_QUOTED_TEXT_RE.fullmatch(name):
        shown = sanitize_output(str(name)[:50])
        raise ValueError(
            f"Time zone {shown!r} cannot be sent to Graph in a request header, which "
            'takes printable ASCII without " or \\.' + (f" {remedy}" if remedy else "")
        )
    return name


def validate_event_key(value: str) -> str:
    """Validate an event key: 1-128 letters, digits and ``. _ : @ -``, checked whole."""
    if not isinstance(value, str) or not _EVENT_KEY_RE.fullmatch(value):
        shown = sanitize_output(str(value)[:50])
        raise ValueError(
            f"Invalid event key '{shown}'. A key is 1-128 characters from letters, digits "
            "and . _ : @ - with no spaces, e.g. booking:ABC123."
        )
    return value


def validate_phone(value: str) -> str:
    """Validate a phone number."""
    if not _PHONE_RE.fullmatch(value):
        raise ValueError(f"Invalid phone number: {value[:30]}")
    return value


_BIRTHDAY_RE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")


def validate_birthday(value: str) -> datetime:
    """A contact's birthday, ``YYYY-MM-DD``, as the instant Graph stores: 11:59 UTC.

    Graph's ``birthday`` is a DateTimeOffset, so a date needs a time, and the time
    decides which day a client in another zone sees. Every birthday on the
    Exchange Online mailbox this was checked against is stored at 11:59 UTC, which
    is the same calendar date in every zone from UTC-11 to UTC+12. Midnight UTC,
    the obvious choice, is the day before everywhere west of Greenwich.

    Only a plain date is accepted. A time would be thrown away here, and the
    caller told "updated" with a value other than the one it sent.
    """
    refusal = f"Invalid birthday: {str(value)[:30]!r}. Use a date, YYYY-MM-DD (1990-05-01)."
    if not isinstance(value, str) or not _BIRTHDAY_RE.fullmatch(value):
        raise ValueError(refusal)
    try:
        day = date.fromisoformat(value)
    except ValueError:
        raise ValueError(refusal) from None
    return datetime(day.year, day.month, day.day, 11, 59, tzinfo=timezone.utc)


def replace_lone_surrogates(text: str) -> str:
    """``text`` with each lone surrogate replaced by U+FFFD, or ``text`` itself if it has none.

    A high and a low surrogate left side by side, unjoined, are joined back into the
    character they encode; only an unpaired one is replaced.
    """
    if text.isascii() or not _LONE_SURROGATE.search(text):
        return text
    return text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")


def strip_control_characters(text: str) -> str:
    """Strip ANSI escapes and C0/C1 control characters, and replace lone surrogates.

    Tab, CR and LF are kept, and so is every other character: this is the
    control-character rule of :func:`sanitize_output` without its whitespace
    handling, for text whose layout is part of it, such as an HTML body.
    """
    text = replace_lone_surrogates(text)
    text = _ANSI_ESCAPE.sub("", text)
    return _CONTROL_CHARS.sub("", text)


def strip_html_control_characters(html: str) -> str:
    """:func:`strip_control_characters` for an HTML body, with form feed made a space.

    Form feed is whitespace in HTML, the only control character that is: it can
    stand between a tag name and an attribute, and deleting it would join the two,
    so ``<a\\x0chref=...>`` would no longer be a link.
    """
    return strip_control_characters(html.replace("\x0c", " "))


def sanitize_output(text: str, multiline: bool = False) -> str:
    """Strip control characters and ANSI escapes, and replace lone surrogates, in output text."""
    text = strip_control_characters(text)
    if not multiline:
        # CR as well as LF: a lone CR returns a terminal's cursor to the line
        # start, so a sender-chosen name could overwrite what is printed before it.
        text = text.replace("\r", " ").replace("\n", " ").replace("\t", " ")
    else:
        text = text.replace("\t", " ")
    return text


def has_control_characters(text: str) -> bool:
    """True if ``text`` holds a character ``sanitize_output`` strips or replaces.

    Tab, CR and LF are allowed.
    """
    return _CONTROL_CHARS.search(text) is not None or _LONE_SURROGATE.search(text) is not None


def _one_line(text: str) -> bool:
    return not has_control_characters(text) and not any(c in text for c in "\r\n\t")


_INLINE_ATTACHMENT_KEYS = frozenset({"name", "content_base64", "content_type"})


def validate_inline_attachment(item: object, where: str) -> tuple[str, str | None, bytes]:
    """Validate one inline attachment, ``{name, content_base64, content_type?}``, and decode it.

    Returns ``(name, content_type or None, bytes)``. The size cap is the caller's, because it
    is a Graph limit rather than a shape. Unknown keys are refused, not ignored, so a misspelt
    ``content`` cannot send an attachment with nothing in it. A name that is a path is refused
    too: it reads no file, and a model that thinks it does should be told where paths go.
    """
    if not isinstance(item, dict):
        raise ValueError(f"{where} must be an object with name and content_base64.")
    unknown = sorted(set(item) - _INLINE_ATTACHMENT_KEYS)
    if unknown:
        raise ValueError(
            f"{where} has unknown key(s) {unknown}; it takes name, content_base64 and, "
            "optionally, content_type."
        )
    name = item.get("name")
    if not isinstance(name, str) or not name.strip() or not _one_line(name):
        raise ValueError(
            f"{where} needs a name: a non-empty file name on one line, without control characters."
        )
    name = name.strip()
    if name in {".", ".."}:
        raise ValueError(f"{where} name {name!r} is not a file name.")
    if len(name) > 255:
        raise ValueError(
            f"{where} name is {len(name)} characters long; a file name takes at most 255."
        )
    if "/" in name or "\\" in name:
        raise ValueError(
            f"{where} name {name!r} is a path. It is only the attachment's file name and reads "
            "no file; a file in attachments_dir goes in attachment_paths."
        )
    content_type = item.get("content_type")
    if content_type is not None and (
        not isinstance(content_type, str) or not content_type.strip() or not _one_line(content_type)
    ):
        raise ValueError(
            f"{where} content_type must be a MIME type such as application/pdf, or left out."
        )
    encoded = item.get("content_base64")
    if not isinstance(encoded, str):
        raise ValueError(f"{where} needs content_base64: the file's bytes, base64-encoded.")
    # Whitespace is dropped first, so line-wrapped (MIME-style) base64 decodes too.
    compact = "".join(encoded.split())
    if not compact:
        raise ValueError(f"{where} ({name}): content_base64 must not be empty.")
    try:
        content = base64.b64decode(compact, validate=True)
    except binascii.Error:
        raise ValueError(f"{where} ({name}): content_base64 is not valid base64.") from None
    return name, content_type, content
