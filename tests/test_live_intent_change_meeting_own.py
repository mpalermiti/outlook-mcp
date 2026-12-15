"""The write tier for ``outlook_change_meeting`` on events nobody else is on (7b-2 step
3b): what no send shows, and the reads of a series that only Graph can answer.

    scripts/live-tests.sh live_write -- tests/test_live_intent_change_meeting_own.py

Sends nothing: no event here has an attendee, every plan must route ``mailbox``, and
every request is held to the tier's guard (``live_guard.NeverSends``).

- **A series' edited and deleted occurrences** (``$select=cancelledOccurrences,
  exceptionOccurrences``) and its ``/instances``: one occurrence is skipped, and then
  ending the series must be refused, since Outlook would put the occurrence back.
- **``end_series``** on a whole one: the later occurrences are gone, the earlier ones
  stay, and asking again finds nothing to do.
- **``update``** and **``cancel``**, planned as ``delete``, on a single event.

Everything carries ``LIVE_WRITE_SUBJECT`` and is removed in a ``finally``.
"""

from __future__ import annotations

from datetime import timedelta

import pytest
from kiota_abstractions.api_error import APIError

from outlook_mcp.auth import saved_username
from outlook_mcp.graph import GraphClient
from outlook_mcp.intents import ids, store
from outlook_mcp.tools.calendar_write import create_event, delete_event
from tests import live_change_meeting as live
from tests.conftest import LIVE_WRITE_SUBJECT

pytestmark = [pytest.mark.live_write, pytest.mark.asyncio]


@pytest.fixture
def client(real_auth, monkeypatch):
    """A Graph client as a process with the intent tools loaded builds it."""
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", True)
    return GraphClient(real_auth.get_credential())


@pytest.fixture
def me():
    signed_in = saved_username()
    if not signed_in:
        pytest.skip("No saved sign-in record: a receipt names the account it was made for")
    return signed_in


async def _made(client, config, title: str, hour: int, **extra) -> str:
    made = await create_event(
        client.sdk_client,
        subject=title,
        start=f"{live.typed(live.slot(hour))}:00",
        end=f"{live.typed(live.slot(hour))[:-2]}30:00",
        timezone="UTC",
        config=config,
        **extra,
    )
    return made["event_id"]


def _daily(times: int) -> dict:
    return {
        "pattern": {"type": "daily", "interval": 1},
        "range": {
            "type": "numbered",
            "startDate": live.slot(0).date().isoformat(),
            "numberOfOccurrences": times,
        },
    }


async def _removed(client, config, event_ids) -> None:
    for event_id in event_ids:
        try:
            await delete_event(client.sdk_client, event_id, config=config)
        except APIError as error:
            # 400: in Deleted Items already, where /me/events doesn't reach.
            if error.response_status_code not in (400, 404):
                raise
        await live.purge_deleted(client, event_id)


async def test_one_occurrence_is_skipped_and_the_series_then_refuses_to_end(
    client, live_write_config, me
):
    config = live_write_config.model_copy(update={"timezone": "UTC"})
    run = (client, config, me, store.PlanStore())
    title = live.marker_for(LIVE_WRITE_SUBJECT, "skip")
    made = []
    try:
        made.append(await _made(client, config, title, 13, recurrence=_daily(4)))
        days = await live.events_titled(client, title, live.slot(0), days=6)
        assert len(days) == 4
        env, _ = await live.carried(*run, days[1]["id"], "skip")
        assert env["plan"]["route"] == "mailbox"
        assert env["plan"]["says"][0] == "Can't be undone: delete one occurrence of your event"
        left = await live.events_titled(client, title, live.slot(0), days=6)
        assert [row["id"] for row in left] == [days[i]["id"] for i in (0, 2, 3)]
        with pytest.raises(ValueError, match="1 edited or deleted occurrence"):
            await live.plan(
                *run,
                made[0],
                "end_series",
                scope="series",
                end_after=(live.slot(0) + timedelta(days=2)).date().isoformat(),
            )
    finally:
        await _removed(client, config, made)


async def test_a_series_ends_after_the_date_and_keeps_what_came_before(
    client, live_write_config, me
):
    config = live_write_config.model_copy(update={"timezone": "UTC"})
    run = (client, config, me, store.PlanStore())
    title = live.marker_for(LIVE_WRITE_SUBJECT, "end")
    ending = {
        "scope": "series",
        "end_after": (live.slot(0) + timedelta(days=1)).date().isoformat(),
    }
    made = []
    try:
        made.append(await _made(client, config, title, 14, recurrence=_daily(4)))
        days = await live.events_titled(client, title, live.slot(0), days=6)
        assert len(days) == 4
        # Named by an occurrence: the series is what ends.
        env, _ = await live.carried(*run, days[0]["id"], "end_series", **ending)
        assert env["plan"]["route"] == "mailbox"
        assert env["plan"]["says"][0] == "Can't be undone: end your event's series"
        left = await live.events_titled(client, title, live.slot(0), days=6)
        assert [r["start"] for r in left] == [r["start"] for r in days[:2]]
        again = await live.plan(*run, made[0], "end_series", **ending)
        assert again["outcome"] == "nothing_to_do", again["outcome"]
    finally:
        await _removed(client, config, made)


async def test_an_event_of_ones_own_is_changed_then_deleted(client, live_write_config, me):
    config = live_write_config.model_copy(update={"timezone": "UTC"})
    run = (client, config, me, store.PlanStore())
    title = live.marker_for(LIVE_WRITE_SUBJECT, "own")
    made = []
    try:
        made.append(await _made(client, config, title, 15))
        env, _ = await live.carried(
            *run, made[0], "update", start=live.typed(live.slot(16)), title=f"{title} moved"
        )
        assert env["plan"]["route"] == "mailbox"
        assert env["plan"]["says"][0] == "Change your event"
        row = await live.event(client, made[0])
        assert row["subject"] == f"{title} moved" and live.starts(row, live.slot(16))
        env, _ = await live.carried(*run, made[0], "cancel")
        assert env["plan"]["says"][0] == "Can't be undone: delete your event"
        with pytest.raises(ValueError):
            await live.plan(*run, made[0], "cancel")  # gone (P-EC1 for one's own event)
    finally:
        await _removed(client, config, made)
