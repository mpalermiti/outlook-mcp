"""Live query-shape guards for ``outlook_answer_invites`` and ``outlook_clear_time``
(7b-2 step 4). Read-only.

Run with ``scripts/live-tests.sh live``, against the project's test accounts. Deselected by
default, so the offline suite and CI never run them.

Two reads are new here, each built from the constant the tools use:

- an event by its id, as these tools read it, looked for on the default calendar
  (``calendar_resolver``). An event it isn't found for is left out ("on other calendars"),
  and at carry-out refuses the plan: the tools would fail closed, and do nothing;
- the mailbox's working hours, which ``how="move"`` keeps to. Read otherwise, or not at
  all, the default is used and the summary says so.

The calendar view, the sent table and the search for a letter are read as the tools before
these read them (``test_live_intent_read_queries.py``, ``test_live_intent_queries.py``).
"""

from __future__ import annotations

from collections import Counter
from datetime import date, datetime, timedelta, timezone

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.calendar_resolver import event_calendars, fetch_all_calendars, still_on
from outlook_mcp.config import Config
from outlook_mcp.intents import change_meeting, clear_time, many_events
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.reading import event_span, read_view
from outlook_mcp.intents.resolver import open_lookup
from outlook_mcp.intents.store import PlanStore
from outlook_mcp.intents.transport import IntentGraph
from tests import live_change_meeting as live

pytestmark = [pytest.mark.live, pytest.mark.asyncio]


@pytest.fixture
async def lookup(real_graph_client):
    """A counted lookup over the signed-in mailbox."""
    async with open_lookup(
        real_graph_client,
        RequestBudget(40),
        now=datetime.now(timezone.utc),
        zone="UTC",
        signed_in=None,
    ) as found:
        yield found


async def _first_events(lookup, view: str, days: int) -> list[dict]:
    """The first event of a calendar's view, the first day of a series, and that series,
    each read by its id as the tools read one."""
    now = datetime.now(timezone.utc)
    around = now - timedelta(days=days), now + timedelta(days=days)
    rows, _ = await read_view(lookup, view, *around, change_meeting.EVENT_SELECT, pages=1)
    repeats = next((r for r in rows if r.get("seriesMasterId")), None)
    named = [r["id"] for r in rows[:1]]
    if repeats:
        named = list(dict.fromkeys([*named, repeats["id"], repeats["seriesMasterId"]]))
    else:
        live.observe("no series in the days read: no day of one was looked for by its id")
    replies = await lookup.graph.get_many([many_events.event_read(ref) for ref in named])
    for reply in replies:
        assert isinstance(reply, dict), f"refused: {getattr(reply, 'status_code', reply)}"
    return replies


async def test_events_of_the_default_calendar_are_found_there(lookup):
    """Read by their ids, with the tools' own query and id preference, and looked for all at
    once: when planning, and as a carry-out checks them again."""
    found = await _first_events(lookup, many_events.VIEW, 30)
    if not found:
        pytest.skip("no events within 30 days of now")
    assert await event_calendars(lookup.graph, found) == [(True, None)] * len(found)
    assert await still_on(lookup.graph, [(row, None) for row in found]) == [True] * len(found)


async def test_events_of_another_calendar_are_not(lookup):
    """The other way round, or the check above would pass on any event. Outlook.com names the
    default calendar for these too, asked for an event's calendar (p60)."""
    calendars = await fetch_all_calendars(lookup.sdk)
    for calendar in [c for c in calendars if c.is_default_calendar is not True][:5]:
        found = await _first_events(lookup, f"/me/calendars/{calendar.id}/calendarView", 180)
        if found:
            assert (True, None) not in await event_calendars(lookup.graph, found)
            assert not any(await still_on(lookup.graph, [(row, None) for row in found]))
            return
    pytest.skip("no other calendar holds an event within 180 days of now")


async def test_the_mailbox_gives_its_working_hours(lookup):
    """Read as Graph has them, not the default: days, a start before an end, and a zone
    this server knows."""
    body = await lookup.graph.get(clear_time.WORKING_HOURS, ids=False)
    assert {"daysOfWeek", "startTime", "endTime", "timeZone"} <= set(body), sorted(body)
    hours = await clear_time._working_hours(lookup.graph, "UTC")
    assert hours.theirs, "the mailbox's working hours were read as none"
    assert hours.days and hours.start < hours.end


LOOK_AHEAD = 60  # days
MOVABLE = 4  # events a move always has the lines for


async def _a_day_to_clear(lookup) -> date | None:
    """The first whole day ahead with one to four events the tool would move: the account's
    own, timed, taking time, and one of them short enough to find a place."""
    now = datetime.now(timezone.utc)
    ahead = now + timedelta(days=1), now + timedelta(days=LOOK_AHEAD)
    rows, more = await read_view(
        lookup, many_events.VIEW, *ahead, change_meeting.EVENT_SELECT, pages=3
    )
    days: Counter[date] = Counter()
    short: set[date] = set()
    for row in rows:
        start, end = event_span(row, timezone.utc)
        mine = row.get("isOrganizer") is True and row.get("isAllDay") is False
        if mine and clear_time._takes_time(row) and start and end and start.date() == end.date():
            days[start.date()] += 1
            if end - start <= timedelta(hours=2):
                short.add(start.date())
    if more:
        days.pop(max(days, default=None), None)  # perhaps cut short
    whole = [d for d in sorted(short & days.keys()) if d > ahead[0].date()]
    return next((d for d in whole if days[d] <= MOVABLE), None)


async def test_a_day_to_clear_is_planned_and_nothing_is_written(
    real_graph_client, lookup, monkeypatch
):
    """The whole plan for a day that holds something to cancel and to move. A write would
    be refused by the guard. A move also reads the working hours and the window it moves
    things to, which a plan for an empty day never does."""
    signed_in = saved_username()
    if not signed_in:
        pytest.skip("No saved sign-in record: a plan names the account it was made for")
    day = await _a_day_to_clear(lookup)
    if day is None:
        pytest.skip(
            f"no day of the next {LOOK_AHEAD} holds one to {MOVABLE} timed events of the "
            "account's own, so there is nothing to plan: add one, then run again"
        )
    read: list[str] = []
    get, follow = IntentGraph.get, clear_time.read_view

    async def noted(self, path, params=None, **kwargs):
        read.append(path)
        return await get(self, path, params, **kwargs)

    async def viewed(at, path, start, end, *args, **kwargs):
        read.append(f"{path} {start.date()}")
        return await follow(at, path, start, end, *args, **kwargs)

    monkeypatch.setattr(IntentGraph, "get", noted)
    monkeypatch.setattr(clear_time, "read_view", viewed)
    there = day + timedelta(days=LOOK_AHEAD)
    for how, move_to in (("cancel", None), ("move", f"{there}/{there + timedelta(days=14)}")):
        read.clear()
        env = await clear_time.plan_clear(
            real_graph_client,
            window=f"{day}/{day + timedelta(days=1)}",
            how=how,
            move_to=move_to,
            config=Config(timezone="UTC"),
            signed_in=signed_in,
            plan_store=PlanStore(),
        )
        assert env["outcome"] == "planned", f"{how}: {env['outcome']}"
        (listed,) = [s for s in env["sections"] if s["name"] == "events"]
        assert listed["items"], f"{how}: a plan over a day with events lists none"
        assert f"{many_events.VIEW} {day}" in read, "the window wasn't read"
        moved = [clear_time.WORKING_HOURS in read, f"{many_events.VIEW} {there}" in read]
        assert moved == [how == "move"] * 2, f"{how}: hours and move_to read: {moved}"
    assert env["understood"]["working_hours"] == "the mailbox's"
