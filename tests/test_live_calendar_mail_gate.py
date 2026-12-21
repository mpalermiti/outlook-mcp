"""The send tier for the classic calendar tools under a policy without ``mail_send`` (#279).

    scripts/live-tests.sh live_send --sends 4 -- tests/test_live_calendar_mail_gate.py

Two tests, two sends each, about 10 minutes. The policy only decides what the tools let
out; whether Outlook then stays quiet, and what Graph says about who is on an event, only a
live run can show:

- **An untold answer tells no one.** The pair invites the main account, which answers it
  tentative, accepted, then declined with ``outlook_rsvp``'s ``send_response=False``, under
  ``calendar_write`` alone. The SDK spells the key ``SendResponse``; the intent tools' check
  of 2026-12-15 sent ``sendResponse``. After the time a sent response takes to arrive, the
  pair holds what it did, and its meeting shows no answer. That such a look sees a response
  when one is sent is shown by ``tests/test_live_intent_change_meeting_attendee.py``.
- **A guest of one day of a series counts.** The main account's series has nobody on it, and
  one edited day: Graph must say that nobody is on that day, or no such series could be
  changed. Then the pair is invited to another day, and changing, ending or deleting the
  series, or attaching a file to it, is refused, though the series itself still lists nobody.

Everything carries ``LIVE_SEND_SUBJECT`` and is removed from both mailboxes. Nothing here
prints an address.
"""

from __future__ import annotations

import os
from datetime import timedelta

import pytest

from outlook_mcp.errors import PermissionDeniedError
from outlook_mcp.intents import ids
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.permissions import CATEGORY_CALENDAR_WRITE
from outlook_mcp.tools.calendar_attachments import attach_to_event
from outlook_mcp.tools.calendar_write import (
    create_event,
    delete_event,
    people_emailed,
    rsvp,
    update_event,
)
from tests import live_change_meeting as live
from tests import live_many_events as many
from tests.conftest import LIVE_SEND_SUBJECT
from tests.live_guard import PAIR_CAN_SEND_ENV, settings_from

pytestmark = [pytest.mark.live_send, pytest.mark.asyncio]

SENDS = 2  # each test: an invitation and its cancellation
DAYS = 3


@pytest.fixture
def client(request, monkeypatch):
    """Immutable ids, so what a test deletes can still be found and purged."""
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", True)
    return request.getfixturevalue("send_graph_client")


async def _days(client, series_id: str) -> list[dict]:
    """The days of a series, oldest first, each naming the series it is of."""
    window = {
        "startDateTime": f"{live.typed(live.slot(0))}:00Z",
        "endDateTime": f"{live.typed(live.slot(0, days=21 + DAYS))}:00Z",
        "$select": "id,start,attendees,seriesMasterId",
    }
    async with IntentGraph(client.credential, RequestBudget(10)) as graph:
        found = (await graph.get(f"/me/events/{series_id}/instances", window))["value"]
        # Asked of Graph, not assumed: a day may name its series by the other kind of id
        # than the create's reply did, and this read answers with the same kind.
        for row in found:
            series = await graph.get(f"/me/events/{row['seriesMasterId']}", {"$select": "id"})
            row["seriesMasterId"] = series["id"]
    return sorted(found, key=lambda row: row["start"]["dateTime"])


@pytest.fixture
def calendar_only(send_config):
    return send_config.model_copy(
        update={"timezone": "UTC", "allow_categories": [CATEGORY_CALENDAR_WRITE]}
    )


@pytest.mark.skipif(
    not settings_from(os.environ).pair_can_send,
    reason=f"Needs the pair account to send an invitation: set {PAIR_CAN_SEND_ENV}=1 "
    "in the live-tests env file once it can.",
)
async def test_an_untold_rsvp_tells_no_one(client, calendar_only, sends, pair_mailbox):
    """Two sends, both the pair's."""
    reason = sends.reserve(SENDS)
    if reason:
        pytest.skip(reason)
    account = settings_from(os.environ).account
    title = live.marker_for(LIVE_SEND_SUBJECT, "untold rsvp")
    invited, event_id = False, None
    try:
        invited = True
        many.invite(pair_mailbox, sends, account, title, 20)
        (event,) = await many.invitations(client, [title])
        event_id, left = event["id"], sends.reserved
        before = many.pair_holds(pair_mailbox, title)
        assert before[1:] == ([], {title: "none"}), "answered already"

        # Declined last: that takes the meeting off the calendar.
        for answer, reads in (("tentative", "tentativelyAccepted"), ("accept", "accepted")):
            await rsvp(
                client.sdk_client, event_id, answer, send_response=False, config=calendar_only
            )
            now = (await live.event(client, event_id))["responseStatus"]["response"]
            assert now == reads, f"{answer} reads as {now}"
        await rsvp(
            client.sdk_client, event_id, "decline", send_response=False, config=calendar_only
        )
        assert not await live.events_titled(client, title, live.slot(0)), (
            "the declined meeting is still on the calendar, where the refusals say it won't be"
        )

        # One wait for all three: whichever was sent would arrive, and say which it is.
        many.nothing_came(pair_mailbox, title, before)
        assert sends.reserved == left, "the guard counted a send"
    finally:
        if invited:
            many.call_off(pair_mailbox, sends, account, title)
            # Declined, the meeting is off the calendar, so no event shows when the
            # cancellation is in: wait for the message, or it arrives after the purge.
            told = ("--kind", "meetingCancelled", "--wait", live.DELIVERY_WAIT)
            pair_mailbox.run("main", "find", "--marker", title, *live.RECEIVED, *told)
        pair_mailbox.run("main", "remove-events", "--marker", title, "--wait", "180")
        if event_id is not None:
            await live.purge_deleted(client, event_id)
        pair_mailbox.run("pair", "purge", "--marker", title, *live.EVERYWHERE)
        pair_mailbox.run("main", "purge", "--marker", title, *live.EVERYWHERE)


async def test_a_guest_of_one_day_holds_back_the_series(
    client, send_config, calendar_only, sends, pair_mailbox, tmp_path
):
    """Two sends: the invitation to one day, and its cancellation."""
    reason = sends.reserve(SENDS)
    if reason:
        pytest.skip(reason)
    config = send_config.model_copy(update={"timezone": "UTC"})
    sdk, title = client.sdk_client, live.marker_for(LIVE_SEND_SUBJECT, "one day")
    start, series_id, guest_day = live.slot(17), None, None
    (tmp_path / "note.txt").write_text("Made by outlook-mcp's live tests.")
    files = calendar_only.model_copy(update={"attachments_dir": str(tmp_path)})
    try:
        made = await create_event(
            sdk,
            subject=title,
            start=f"{live.typed(start)}:00",
            end=f"{live.typed(start + timedelta(minutes=30))}:00",
            timezone="UTC",
            body=live.BODY,
            recurrence={
                "pattern": {"type": "daily", "interval": 1},
                "range": {
                    "type": "numbered",
                    "startDate": start.date().isoformat(),
                    "numberOfOccurrences": DAYS,
                },
            },
            config=config,
        )
        series_id = made["event_id"]
        series = sdk.me.events.by_event_id(series_id)
        days = [sends.own_day(row) for row in await _days(client, series_id)]
        assert len(days) == DAYS, f"{len(days)} of {DAYS} days are on the calendar"

        # ── One day edited, nobody on any: Graph says so, and the series can be changed ──
        await update_event(sdk, event_id=days[0], location="Room 1", config=calendar_only)
        nobody = await people_emailed(await series.get(), series)
        assert nobody == [], (
            "Graph leaves out who is on an edited day: every such series is refused"
        )
        await update_event(sdk, event_id=series_id, body="Checked.", config=calendar_only)

        # ── The pair is invited to another day ──
        guest_day = days[1]
        await update_event(sdk, event_id=guest_day, attendees=[live.pair_address()], config=config)
        assert sends.reserved == SENDS - 1, "inviting to one day is not the one send it should be"
        got = live.received(pair_mailbox, title, "meetingRequest")
        assert len(got) == 1, f"{len(got)} invitations reached the pair"

        master = await series.get()
        assert master.attendees == [], "the series lists the guest itself: this shows nothing"
        assert len(await people_emailed(master, series) or []) == 1, "the day's guest isn't seen"
        for refused in (
            lambda: update_event(sdk, event_id=series_id, body="Changed.", config=calendar_only),
            lambda: update_event(
                sdk, event_id=series_id, remove_recurrence=True, config=calendar_only
            ),
            lambda: delete_event(sdk, series_id, config=calendar_only),
            lambda: attach_to_event(sdk, series_id, ["note.txt"], config=files),
        ):
            with pytest.raises(PermissionDeniedError, match="mail_send"):
                await refused()
        assert sends.reserved == SENDS - 1, "a refused call sent something"
    finally:
        # The guest's day first, whose cancellation is counted: deleting the series with
        # them still on it would send one that isn't.
        if guest_day is not None:
            await delete_event(sdk, guest_day, config=config)
            live.received(pair_mailbox, title, "meetingCancelled")
        if series_id is not None:
            await delete_event(sdk, series_id, config=config)
            await live.purge_deleted(client, series_id)
        pair_mailbox.run("pair", "remove-events", "--marker", title, "--wait", "180")
        pair_mailbox.run("pair", "purge", "--marker", title, *live.EVERYWHERE)
        pair_mailbox.run("main", "purge", "--marker", title, *live.EVERYWHERE)
