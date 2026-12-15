"""Live query-shape guards for ``outlook_answer_invites`` and ``outlook_clear_time``
(7b-2 step 4). Read-only.

Run with ``scripts/live-tests.sh live``, against the project's test accounts. Deselected by
default, so the offline suite and CI never run them.

Two reads are new here, each built from the constant the tools use:

- an event with the calendar it is on (``$expand=calendar($select=id)``). It is what says
  an invitation named by its id is on the primary calendar; a reply without it leaves every
  such event out ("on other calendars"), so the tool would fail closed, and do nothing;
- the mailbox's working hours, which ``how="move"`` keeps to. Read otherwise, or not at
  all, the default is used and the summary says so.

The calendar view, the sent table and the search for a letter are read as the tools before
these read them (``test_live_intent_read_queries.py``, ``test_live_intent_queries.py``).
"""

from __future__ import annotations

from datetime import datetime, timedelta, timezone

import pytest

from outlook_mcp.intents import change_meeting, clear_time, many_events
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.reading import read_view
from outlook_mcp.intents.resolver import open_lookup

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


async def test_an_event_read_says_which_calendar_it_is_on(lookup):
    """Events of the primary calendar, read by id with their calendar: the id Graph gives
    there is the one it gives for the primary calendar itself."""
    primary = await many_events.primary_id(lookup.graph)
    now = datetime.now(timezone.utc)
    rows, _ = await read_view(
        lookup,
        many_events.VIEW,
        now - timedelta(days=30),
        now + timedelta(days=30),
        change_meeting.EVENT_SELECT,
        pages=1,
    )
    if not rows:
        pytest.skip("no events within 30 days of now")
    some = rows[:3]
    masters = [r["seriesMasterId"] for r in rows if r.get("seriesMasterId")][:1]
    reads = [many_events.event_read(event_id) for event_id in [r["id"] for r in some] + masters]
    for reply in await lookup.graph.get_many(reads):
        assert isinstance(reply, dict), f"refused: {getattr(reply, 'status_code', reply)}"
        assert isinstance(reply.get("calendar"), dict), "the reply leaves the calendar out"
        assert many_events.on_primary(reply, primary), "a primary calendar's event isn't on it"
        assert "isOrganizer" in reply and "start" in reply, "the $expand took the place of $select"


async def test_an_event_of_another_calendar_is_not_on_the_primary(lookup):
    """The other way round, or the check above would pass on any id."""
    from outlook_mcp.calendar_resolver import fetch_all_calendars

    primary = await many_events.primary_id(lookup.graph)
    now = datetime.now(timezone.utc)
    others = [c for c in await fetch_all_calendars(lookup.sdk) if c.id != primary][:5]
    for calendar in others:
        rows, _ = await read_view(
            lookup,
            f"/me/calendars/{calendar.id}/calendarView",
            now - timedelta(days=180),
            now + timedelta(days=180),
            change_meeting.EVENT_SELECT,
            pages=1,
        )
        if rows:
            path, query = many_events.event_read(rows[0]["id"])
            assert not many_events.on_primary(await lookup.graph.get(path, query), primary)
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


async def test_a_day_to_clear_is_planned_and_nothing_is_written(real_graph_client):
    """The whole plan for whatever tomorrow holds: a write would be refused by the guard."""
    from outlook_mcp.auth import saved_username
    from outlook_mcp.config import Config
    from outlook_mcp.intents.store import PlanStore

    signed_in = saved_username()
    if not signed_in:
        pytest.skip("No saved sign-in record: a plan names the account it was made for")
    day = datetime.now(timezone.utc).date() + timedelta(days=1)
    for how, move_to in (
        ("decline", None),
        ("move", f"{day + timedelta(days=7)}/{day + timedelta(days=14)}"),
    ):
        try:
            env = await clear_time.plan_clear(
                real_graph_client,
                window=f"{day}/{day + timedelta(days=1)}",
                how=how,
                move_to=move_to,
                config=Config(timezone="UTC"),
                signed_in=signed_in,
                plan_store=PlanStore(),
            )
        except ValueError as refused:
            # More meetings that day than the summary has lines for: planned in full, though.
            assert str(refused) == clear_time.MOVE_FEWER, "refused for something else"
            continue
        assert env["outcome"] in ("planned", "nothing_to_do"), env["outcome"]
