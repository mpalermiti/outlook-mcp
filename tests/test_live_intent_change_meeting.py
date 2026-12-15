"""The send tier for ``outlook_change_meeting``, the organizer's side (7b-2 step 3b): the
main account moves a meeting with the pair, removes them, adds them back and cancels.

    scripts/live-tests.sh live_send --sends 5 -- tests/test_live_intent_change_meeting.py

Five sends, reserved before the first: the invitation (``outlook_create_event``), the new
time, the cancellation the pair gets when removed, the invitation when added back, and
the cancellation. Each change is planned and carried out through
``outlook_carry_out_far_reaching``, and the pair's mailbox says how many messages came.

- **Move**: one PATCH with ``If-Match``; the pair stays the one attendee.
- **Remove**: the list is sent without them, and nobody is left on the event.
- **Add**: the pair alone is on it again.
- **Cancel**, with a note: the pair's copy reads cancelled.
- **What a cancelled event reads as** (P-EC1): the organizer's copy read by each of its
  ids, then planned again, which must be refused. How it reads is a warning ("live
  observation").

Nothing here prints an address. Everything carries ``LIVE_SEND_SUBJECT`` and is removed
from both mailboxes; if the test stops before its cancellation, deleting the meeting
sends it.
"""

from __future__ import annotations

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import ids, store
from outlook_mcp.tools.calendar_write import create_event, delete_event
from tests import live_change_meeting as live
from tests.conftest import LIVE_SEND_SUBJECT

pytestmark = [pytest.mark.live_send, pytest.mark.asyncio]

SENDS = 5


@pytest.fixture
def client(request, monkeypatch):
    """The send tier's Graph client, as a process with the intent tools builds it."""
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", True)
    return request.getfixturevalue("send_graph_client")


@pytest.fixture
def me():
    signed_in = saved_username()
    if not signed_in:
        pytest.skip("No saved sign-in record: a receipt names the account it was made for")
    return signed_in


async def _reads_as(client, event_id: str) -> str:
    """How a cancelled event reads by one of its ids (P-EC1)."""
    try:
        row = await live.event(client, event_id)
    except GraphAPIError as error:
        if error.status_code == 404:
            return "gone (404)"
        raise
    return f"still there, isCancelled {row.get('isCancelled')}"


async def test_a_meeting_is_moved_the_pair_removed_and_added_back_then_cancelled(
    client, send_config, me, sends, pair_mailbox
):
    """Five sends."""
    reason = sends.reserve(SENDS)
    if reason:
        pytest.skip(reason)
    pair = live.pair_address()
    marker = live.marker_for(LIVE_SEND_SUBJECT, "change")
    config = send_config.model_copy(update={"timezone": "UTC"})
    run = (client, config, me, store.PlanStore())
    event_id, cancelled = None, False
    try:
        await live.calendar_is_told(client, config, marker)
        created = await create_event(
            client.sdk_client,
            subject=marker,
            start=f"{live.typed(live.slot(17))}:00",
            end=f"{live.typed(live.slot(18))}:00",
            timezone="UTC",
            body=live.BODY,
            attendees=[pair],
            config=config,
        )
        event_id = created["event_id"]
        assert sends.reserved == SENDS - 1
        got = live.received(pair_mailbox, marker, "meetingRequest")
        assert len(got) == 1, f"{len(got)} invitations reached the pair"

        # ── Move it ──
        env, result = await live.carried(
            *run, event_id, "update", start=live.typed(live.slot(19)), sends=sends
        )
        assert env["plan"]["route"] == "far_reaching"
        assert env["plan"]["says"][0] == "Can't be undone: email this change to 1 person"
        assert sends.reserved == SENDS - 2, "the move is not the one send it should be"
        row = await live.event(client, event_id)
        assert live.starts(row, live.slot(19)), "the meeting did not move"
        alone = live.only(row, pair)
        assert alone, "the move lost or added an attendee"
        got = live.received(pair_mailbox, marker, "meetingRequest", at_least=2)
        assert len(got) == 2, f"{len(got)} requests reached the pair, not the 2 sent"

        # The same plan again: its result, and nothing sent.
        again = await live.carry(*run, env)
        assert again["items"][0]["status"] in ("done", "already_done")
        assert sends.reserved == SENDS - 2, "carrying a plan out twice sent twice"

        # ── Remove the pair ──
        env, _ = await live.carried(*run, event_id, "update", remove=[pair], sends=sends)
        assert env["plan"]["says"][0] == "Can't be undone: email this change to 1 person"
        named = any(line == f"Removes: {pair.lower()}" for line in env["plan"]["says"])
        assert named, "the summary does not name who is removed in full"
        assert sends.reserved == SENDS - 3
        nobody = (await live.event(client, event_id))["attendees"] == []
        assert nobody, "the pair is still on the meeting"
        got = live.received(pair_mailbox, marker, "meetingCancelled")
        assert len(got) == 1, f"{len(got)} cancellations reached the pair"

        # ── Add them back ──
        env, _ = await live.carried(*run, event_id, "update", add=[pair], sends=sends)
        assert env["plan"]["says"][0] == "Can't be undone: email this change to 1 person"
        named = any(line.startswith(f"Adds: {pair.lower()}") for line in env["plan"]["says"])
        assert named, "the summary does not name who is added in full"
        assert sends.reserved == SENDS - 4
        alone = live.only(await live.event(client, event_id), pair)
        assert alone, "the pair is not the one attendee"
        got = live.received(pair_mailbox, marker, "meetingRequest", at_least=3)
        assert len(got) == 3, f"{len(got)} requests reached the pair, not the 3 sent"

        # ── Cancel it, with a note ──
        listed = pair_mailbox.run("main", "events", "--marker", marker)["events"]
        regular_id = listed[0]["id"]  # read without asking for immutable ids
        env, _ = await live.carried(*run, event_id, "cancel", note="See you soon.", sends=sends)
        cancelled = True
        assert env["plan"]["says"][0] == "Can't be undone: cancel it, emailing 1 attendee"
        assert sends.reserved == 0
        got = live.received(pair_mailbox, marker, "meetingCancelled", at_least=2)
        assert len(got) == 2, f"{len(got)} cancellations reached the pair, not the 2 sent"
        theirs = pair_mailbox.run("pair", "events", "--marker", marker)["events"]
        assert all(e["is_cancelled"] for e in theirs), "the pair's copy isn't cancelled"

        # ── What it reads as now (P-EC1) ──
        for family, known_as in (("immutable", event_id), ("regular", regular_id)):
            reads_as = await _reads_as(client, known_as)
            live.observe(f"P-EC1, the cancelled event by its {family} id is {reads_as}")
        listed = pair_mailbox.run("main", "events", "--marker", marker)["events"]
        live.observe(f"P-EC1, the organizer's calendar lists {len(listed)} of it")
        with pytest.raises(ValueError):
            await live.plan(*run, event_id, "cancel")
    finally:
        if event_id is not None and not cancelled:
            # The reserved cancellation: deleting the organizer's copy cancels for the pair.
            await delete_event(client.sdk_client, event_id, config=config)
        if event_id is not None:
            await live.purge_deleted(client, event_id)
        pair_mailbox.run("pair", "remove-events", "--marker", marker, "--wait", "180")
        pair_mailbox.run("pair", "purge", "--marker", marker, *live.EVERYWHERE)
        pair_mailbox.run("main", "purge", "--marker", marker, *live.EVERYWHERE)
