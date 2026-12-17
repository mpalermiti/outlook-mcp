"""Resolve calendar references (display names or IDs) to Graph calendar IDs.

The sibling of ``folder_resolver``, with one deliberate difference. A mail
folder can be addressed by a well-known name that never needs a lookup, but a
calendar has no such names — only the default, which has its own URL — so
every non-default reference costs one ``/me/calendars`` listing. That listing
is what the ID check runs against too: an ID that is not one of the user's
calendars is refused here, with the real list in the message, instead of
going to Graph and coming back as a bare 400 or 404.

It also says whose a calendar is, for the writes that need ``mail_send`` when
it is not the user's own: whatever is written to a calendar someone shared is
shown to them, as an invitation would be. And it says which of the user's
calendars an event is on (``event_calendars``), for every tool, classic and
intent, that changes one by its id.
"""

from __future__ import annotations

import unicodedata
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Any
from urllib.parse import quote, urlencode

import httpx
from kiota_abstractions.api_error import APIError
from kiota_abstractions.method import Method
from kiota_abstractions.request_information import RequestInformation
from msgraph.generated.models.o_data_errors.o_data_error import ODataError

from outlook_mcp.errors import GraphAPIError, graph_json
from outlook_mcp.pagination import build_request_config
from outlook_mcp.validation import sanitize_output

# The one alias for the default calendar; blank means the same thing.
_PRIMARY = "primary"
_GRAPH = "https://graph.microsoft.com/v1.0"


def _fold(name: str) -> str:
    """Case- and normalization-insensitive key for a display name.

    ``casefold`` rather than ``lower`` so "STRASSE" finds "Straße"; NFC so a
    name typed with a combining accent (macOS, some models) matches the
    precomposed form Graph stores.
    """
    return unicodedata.normalize("NFC", name).casefold()


async def fetch_all_calendars(graph_client: Any, top: int = 100) -> list[Any]:
    """Every calendar in ``/me/calendars``, following ``@odata.nextLink``.

    Graph documents no page size for this collection, only that any collection
    may page; asking for ``$top`` and following the link is the contract that
    holds either way (``folder_resolver.fetch_all_top_level_folders`` does the
    same for mail folders).
    """
    from msgraph.generated.users.item.calendars.calendars_request_builder import (
        CalendarsRequestBuilder,
    )

    config = build_request_config(
        CalendarsRequestBuilder.CalendarsRequestBuilderGetQueryParameters, {"$top": top}
    )
    response = await graph_client.me.calendars.get(request_configuration=config)
    collected = list(response.value) if response and response.value else []
    while True:
        next_link = getattr(response, "odata_next_link", None)
        if not isinstance(next_link, str) or not next_link:
            break
        response = await graph_client.me.calendars.with_url(next_link).get()
        collected.extend(list(response.value) if response and response.value else [])
    return collected


def _named(calendar_ref: str | None) -> str | None:
    """The reference to look up, or ``None`` when it means the default calendar."""
    if calendar_ref is None:
        return None
    trimmed = calendar_ref.strip()
    if not trimmed or trimmed.casefold() == _PRIMARY:
        return None
    return trimmed


async def resolve_calendar_id(graph_client: Any, calendar_ref: str | None) -> str | None:
    """Resolve a caller-supplied calendar reference to a Graph calendar ID.

    Returns ``None`` for the default calendar — ``None``, blank, or "primary"
    in any case — so the caller keeps the single-round-trip ``/me/calendarView``
    path. Anything else is matched against the user's calendars: first as an
    exact ID, then as a display name (case-insensitive). Names are matched
    without first guessing whether the value "looks like" an ID, because
    calendar names routinely carry the characters and lengths such a guess
    trips on ("Kids + School", "Calendar - Jane Smith (jane@…)").

    Raises ValueError, naming the calendars that do exist, when nothing matches
    or more than one name does. A write resolves through
    ``resolve_calendar_for_write`` instead.
    """
    trimmed = _named(calendar_ref)
    if trimmed is None:
        return None
    return _match(await fetch_all_calendars(graph_client), trimmed).id


async def resolve_calendar_for_write(
    graph_client: Any, calendar_ref: str | None
) -> tuple[str | None, bool]:
    """The calendar a new event goes to, and whether it belongs to someone else.

    Resolved as ``resolve_calendar_id`` does, with two things more, both read
    off the same ``/me/calendars`` listing, so neither costs a request:

    - A calendar Graph lists with ``canEdit: false`` (a birthdays or holiday
      calendar, a view-only share) is refused here, naming the calendars that
      can be written, because Graph's own answer is a 403 whose hint blames the
      account type. Only an explicit ``false`` refuses: a calendar listed
      without ``canEdit`` goes through, and Graph has the last word.
    - Whose it is, by ``_belongs_to_someone_else``. The listing carries
      ``owner`` and ``isDefaultCalendar`` because it asks for no ``$select``.

    Returns ``(None, False)`` for the default calendar, with no listing: it is
    the user's own.
    """
    trimmed = _named(calendar_ref)
    if trimmed is None:
        return None, False
    found, someone_elses = pick_calendar_for_write(await fetch_all_calendars(graph_client), trimmed)
    return found.id, someone_elses


def named_calendar(calendar_ref: str | None) -> str | None:
    """The calendar ``calendar_ref`` names, trimmed, or ``None`` for the default one
    (``None``, blank, or "primary" in any case)."""
    return _named(calendar_ref)


def pick_calendar_for_write(calendars: list[Any], trimmed: str) -> tuple[Any, bool]:
    """From a ``/me/calendars`` listing, the calendar ``trimmed`` names and whether it is
    someone else's, refusing one Graph lists as read-only: ``resolve_calendar_for_write``'s
    rules, for a caller that also wants the calendar's name (``outlook_schedule``)."""
    found = _match(calendars, trimmed)
    if getattr(found, "can_edit", None) is False:
        name = sanitize_output((found.name or trimmed)[:50])
        others = ", ".join(
            sanitize_output(cal.name or "(unnamed)")
            for cal in calendars
            if cal is not found and getattr(cal, "can_edit", None) is not False
        )
        raise ValueError(
            f"Calendar '{name}' is read-only to this account (Graph lists it with "
            f"canEdit: false), so nothing can be written to it. Calendars you can "
            f"write to: {others or '(none listed)'}."
        )
    default = next((cal for cal in calendars if _is_default(cal)), None)
    return found, _belongs_to_someone_else(found, default)


def _is_default(calendar: Any) -> bool:
    """Only an explicit ``isDefaultCalendar: true`` counts."""
    return getattr(calendar, "is_default_calendar", None) is True


def _owner_address(calendar: Any) -> str | None:
    """The calendar owner's address, lower-cased, or ``None`` when Graph gave none.

    ``lower`` rather than ``casefold``: the comparison only has to ignore case,
    and casefold also maps distinct characters ("ß" and "ss") onto each other,
    which would let two different addresses compare equal.
    """
    address = getattr(getattr(calendar, "owner", None), "address", None)
    if not isinstance(address, str) or not address:
        return None
    return address.lower()


def _belongs_to_someone_else(calendar: Any, default_calendar: Any | None) -> bool:
    """Whether ``calendar`` is someone else's, judged against the default calendar.

    The default calendar is always the user's own. Any other calendar is the
    user's when its ``owner.address`` matches the default calendar's, ignoring
    case: verified live, a consumer account's own calendars all carry the same
    owner address as its default one. Anything that cannot be compared — no
    default calendar, or an owner without an address on either side — counts as
    someone else's, so the write needs ``mail_send`` rather than going through
    on a guess.
    """
    if _is_default(calendar):
        return False
    theirs = _owner_address(calendar)
    mine = _owner_address(default_calendar) if default_calendar is not None else None
    return theirs is None or mine is None or theirs != mine


def owns(calendar: Mapping[str, Any], default: Mapping[str, Any] | None) -> bool:
    """``_belongs_to_someone_else``'s rule on Graph JSON, the other way round: whether a
    calendar is the user's own. The default calendar is; any other is when its owner's
    address is the default calendar's. Anything that can't be compared is someone else's."""
    if calendar.get("isDefaultCalendar") is True:
        return True

    def owner(cal: Mapping[str, Any] | None) -> str | None:
        address = ((cal or {}).get("owner") or {}).get("address")
        return address.lower() if isinstance(address, str) and address else None

    theirs, mine = owner(calendar), owner(default)
    return theirs is not None and mine is not None and theirs == mine


# ── Which calendar an event is on ─────────────────────────────────────────
#
# Only a calendar's own view says what is on it. Measured on an Outlook.com account (p60,
# 2026-12-15): `/me/events/{id}/calendar` answers with the default calendar for an event of
# any calendar, the calendar in `/me/calendars/{id}/events/{id}` is ignored, and
# `$expand=calendar` gives a stub. So an event is looked for in the view round its own time.

# What the lookup needs of an event, for a caller that reads one only for this.
EVENT_PLACE_SELECT = "id,start,type"
_TOP = 100
# How far the view reaches either side of the event's start. An all-day event is a floating
# date, which Graph gives as UTC midnight: its day starts up to 14 hours away from that.
_MARGIN = timedelta(days=1)
# How far on to look for an occurrence of a series. Graph takes at most 1,825 days.
_SERIES_SPAN = timedelta(days=1_800)


@dataclass(frozen=True)
class _Sought:
    """What to look for in a view: an event, or an occurrence standing in for ``series``."""

    id: str
    start: datetime
    series: str | None = None

    def is_in(self, page: Mapping[str, Any]) -> bool:
        return any(
            row.get("id") == self.id
            or (self.series is not None and row.get("seriesMasterId") == self.series)
            for row in page.get("value") or []
        )


async def event_calendars(
    reads: Any, events: Sequence[Mapping[str, Any]]
) -> list[tuple[bool, str | None]]:
    """For each event, whether it is on a calendar of the user's own, and which one:
    ``(True, None)`` for the default calendar, ``(True, id)`` for another, and
    ``(False, None)`` for anything else.

    ``events`` are Graph JSON as just read, holding ``id``, ``start`` and ``type``
    (``EVENT_PLACE_SELECT``), read with the same id preference as ``reads`` sends: an id
    of the other family matches nothing. ``reads`` is an ``IntentGraph``, or anything with
    its ``get_many`` and ``follow`` (``_SdkReads``).

    The default calendar's view is read first. Only for events it doesn't list are the
    user's calendars listed, and the views of their own ones read, together. An event none
    of them lists counts as someone else's, and so does one nothing can be told of: no
    start, a series with no occurrence left, a view or a listing Graph answers with a 403
    or a 404. Any other failure is raised, so the call reports the real cause, unless the
    event is on another calendar than the one that failed. Never matched by ``iCalUId``:
    someone else's copy of a meeting has the same one.
    """
    sought = await _sought(reads, events)
    on_default = await _listed(reads, [(event, None) for event in sought])
    found: list[tuple[bool, str | None]] = [(_sure(on), None) for on in on_default]
    missing = [n for n, (own, _) in enumerate(found) if not own and sought[n] is not None]
    if not missing:
        return found
    pairs = [(n, calendar) for calendar in await _own_calendars(reads) for n in missing]
    listed = await _listed(reads, [(sought[n], calendar) for n, calendar in pairs])
    for (n, calendar), on in zip(pairs, listed, strict=True):
        if on is True:
            found[n] = (True, calendar)
    for (n, _), on in zip(pairs, listed, strict=True):
        if not found[n][0]:
            _sure(on)
    return found


async def still_on(
    reads: Any, placed: Sequence[tuple[Mapping[str, Any], str | None]]
) -> list[bool]:
    """For each ``(event, calendar)``, whether the calendar ``event_calendars`` found it on
    (its id, ``None`` for the default one) still lists it and is still the user's own: what
    a carry-out checks of its plan, and a plan that takes only the default calendar's
    events. No other calendar is looked at, so an event moved since is ``False``, as is one
    on someone else's calendar, which is never read."""
    sought = await _sought(reads, [event for event, _ in placed])
    calendars = [calendar for _, calendar in placed]
    own = await _own_calendars(reads) if any(calendars) else []
    looked = [
        event if calendar is None or calendar in own else None
        for event, calendar in zip(sought, calendars, strict=True)
    ]
    return [_sure(on) for on in await _listed(reads, list(zip(looked, calendars, strict=True)))]


def _sure(answer: bool | Exception) -> bool:
    if isinstance(answer, Exception):
        raise answer
    return answer


def _untold(error: Exception) -> bool:
    """A 403 or a 404: Graph won't say, so nothing is confirmed. Not a failure to report."""
    status = getattr(error, "status_code", None) or getattr(error, "response_status_code", None)
    return status in (403, 404)


def _start_of(event: Mapping[str, Any]) -> datetime | None:
    start = event.get("start")
    stamp = start.get("dateTime") if isinstance(start, Mapping) else None
    try:
        # UTC, as Graph gives every event read here, with seven digits of a second.
        return datetime.strptime(str(stamp)[:19], "%Y-%m-%dT%H:%M:%S")
    except ValueError:
        return None


def _span(first: datetime, last: datetime) -> dict[str, str]:
    return {"startDateTime": f"{first.isoformat()}Z", "endDateTime": f"{last.isoformat()}Z"}


def _event_path(event_id: str) -> str:
    return f"/me/events/{quote(event_id, safe='')}"


async def _sought(reads: Any, events: Sequence[Mapping[str, Any]]) -> list[_Sought | None]:
    """What to look for, for each event; ``None`` for one that can't be looked for. A view
    lists a series as its occurrences, and the first one may be deleted or moved, so one
    that is left stands in for the series."""
    found: list[_Sought | None] = []
    masters: list[tuple[int, _Sought]] = []
    for event in events:
        event_id, start = event.get("id"), _start_of(event)
        one = None
        if isinstance(event_id, str) and event_id and start is not None:
            one = _Sought(event_id, start)
            if event.get("type") == "seriesMaster":
                masters.append((len(found), one))
        found.append(one)
    if not masters:
        return found
    replies = await reads.get_many(
        [
            (
                f"{_event_path(one.id)}/instances",
                {
                    **_span(one.start - _MARGIN, one.start + _SERIES_SPAN),
                    "$select": "id,start",
                    "$top": 1,
                },
            )
            for _, one in masters
        ]
    )
    for (n, one), reply in zip(masters, replies, strict=True):
        if isinstance(reply, Exception) and not _untold(reply):
            raise reply
        rows = [] if isinstance(reply, Exception) else reply.get("value") or []
        first = rows[0] if rows else {}
        start = _start_of(first)
        found[n] = _Sought(first["id"], start, one.id) if first.get("id") and start else None
    return found


async def _listed(
    reads: Any, pairs: Sequence[tuple[_Sought | None, str | None]]
) -> list[bool | Exception]:
    """For each event and calendar (``None``: the default one), whether the calendar's view
    round the event's start lists it, or the failure that kept it from being told."""
    queries = []
    for event, calendar in pairs:
        if event is not None:
            of = "/me" if calendar is None else f"/me/calendars/{quote(calendar, safe='')}"
            span = _span(event.start - _MARGIN, event.start + _MARGIN)
            query = {**span, "$select": "id,seriesMasterId", "$top": _TOP}
            queries.append((f"{of}/calendarView", query))
    views = iter(await reads.get_many(queries) if queries else [])
    return [event is not None and await _holds(reads, next(views), event) for event, _ in pairs]


async def _holds(reads: Any, page: Any, event: _Sought) -> bool | Exception:
    while page is not None and not isinstance(page, Exception):
        if event.is_in(page):
            return True
        page = await _next_page(reads, page)
    return False if page is None or _untold(page) else page


async def _next_page(reads: Any, page: Mapping[str, Any], **how: Any) -> Any:
    """The page after ``page``, the error that answered it, or ``None`` after the last."""
    link = page.get("@odata.nextLink")
    if not isinstance(link, str) or not link:
        return None
    try:
        return await reads.follow(link, **how)
    except (APIError, GraphAPIError) as error:
        return error


async def _own_calendars(reads: Any) -> list[str]:
    """The ids of the user's own calendars besides the default one. None of them when Graph
    won't list them (403, 404), or marks more than one as the default: then whose address
    to compare with can't be told."""
    query = {"$select": "id,isDefaultCalendar,owner", "$top": _TOP}
    (page,) = await reads.get_many([("/me/calendars", query)], ids=False)
    calendars: list[Mapping[str, Any]] = []
    while page is not None and not isinstance(page, Exception):
        calendars += page.get("value") or []
        page = await _next_page(reads, page, ids=False)
    if page is not None and not _untold(page):
        raise page
    defaults = [cal for cal in calendars if cal.get("isDefaultCalendar") is True]
    default = defaults[0] if len(defaults) == 1 else None
    return [
        cal["id"]
        for cal in calendars
        if cal.get("isDefaultCalendar") is not True and cal.get("id") and owns(cal, default)
    ]


class _SdkReads:
    """``IntentGraph``'s two reads over the SDK client, one request at a time, for the classic
    tools: JSON bodies, through the same middleware as every SDK request."""

    def __init__(self, graph_client: Any) -> None:
        self._adapter = graph_client.request_adapter

    async def get_many(
        self, requests: Sequence[tuple[str, Mapping[str, Any]]], **_: Any
    ) -> list[Any]:
        replies: list[Any] = []
        for path, query in requests:
            try:
                replies.append(await self._get(f"{_GRAPH}{path}?{urlencode(query, safe='$,:')}"))
            except APIError as error:
                replies.append(error)
        return replies

    async def follow(self, link: str, **_: Any) -> Any:
        return await self._get(link)

    async def _get(self, url: str) -> dict:
        request = RequestInformation()
        request.url = url
        request.http_method = Method.GET
        request.headers.try_add("Accept", "application/json")
        raw = await self._adapter.send_primitive_async(request, "bytes", {"XXX": ODataError})
        return graph_json(httpx.Response(200, content=raw or b""))


async def event_calendar_belongs_to_someone_else(graph_client: Any, event_id: str) -> bool:
    """Whether event ``event_id`` is on a calendar not confirmed as the user's own
    (``event_calendars``), for the classic writes.

    The event is read first, for its time and its id as Graph gives it now. A 403 there
    leaves its calendar unconfirmed, so the write needs ``mail_send``. Any other failure,
    a 404 for a stale id among them, is raised as it is; no write happens either way.
    """
    reads = _SdkReads(graph_client)
    (event,) = await reads.get_many([(_event_path(event_id), {"$select": EVENT_PLACE_SELECT})])
    if isinstance(event, Exception):
        if getattr(event, "response_status_code", None) == 403:
            return True
        raise event
    ((own, _),) = await event_calendars(reads, [event])
    return not own


def _match(calendars: list[Any], trimmed: str) -> Any:
    """The one calendar ``trimmed`` names: an exact ID first, then a display name."""
    for cal in calendars:
        if cal.id and cal.id == trimmed:
            return cal

    wanted = _fold(trimmed)
    matches = [cal for cal in calendars if cal.name and _fold(cal.name) == wanted]
    shown = sanitize_output(trimmed[:50])

    if len(matches) == 1:
        if not matches[0].id:
            # None means "the default calendar" to the caller, so a calendar
            # Graph returned without an ID must not fall through as one.
            raise ValueError(f"Calendar '{shown}' was returned with no ID; cannot query it.")
        return matches[0]
    if len(matches) > 1:
        candidates = ", ".join(f"{sanitize_output(cal.name)} = {cal.id}" for cal in matches)
        raise ValueError(
            f"Calendar name '{shown}' is ambiguous ({len(matches)} matches): {candidates}. "
            "Pass the calendar ID instead."
        )
    available = ", ".join(sanitize_output(cal.name or "(unnamed)") for cal in calendars)
    raise ValueError(
        f"Calendar '{shown}' not found. Available calendars: {available}. "
        "Pass a display name or an ID from outlook_list_calendars."
    )
