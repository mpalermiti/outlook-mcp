"""The send tier for ``outlook_schedule`` with people (7b-2 step 3): one invitation, and
one change that is emailed, between the two test accounts.

    scripts/live-tests.sh live_send --sends 3 -- tests/test_live_intent_schedule_people.py

Three sends, reserved before the first: the invitation, the change, and the cancellation
Outlook sends when the clean-up deletes the meeting.

- **Create with one invitee**: the plan names the pair in full and goes to
  ``outlook_carry_out_far_reaching``; its one POST invites the pair, who gets exactly one
  request; the event holds the pair alone; carrying the same plan out again sends nothing.
- **The request in Sent Items** (P-SI1, read-only): the sent table must tell the
  invitation's own copy from a letter, or inviting someone would make them "known" and take
  "(first time)" off the next summary. It has the event's title, so only its type can say.
- **Update that emails them**: the same booking key with a new time. The plan says the
  change is emailed to 1 person; its PATCH, with ``If-Match``, moves the one event and
  keeps the pair on it; the pair gets the update.

Outlook.com can save an event again by itself shortly after a write (found live, 7a step
4), and a moved etag refuses the change (``plan_changed``, nothing sent). The test then
plans it again, as a person would, and records that as a warning ("live observation").

Nothing here prints an address: checks are made on booleans, and a refusal is logged by
its code. Everything carries ``LIVE_SEND_SUBJECT`` and is removed from both mailboxes.
"""

from __future__ import annotations

import asyncio
import os
import secrets
import uuid
import warnings
from datetime import datetime, timedelta, timezone

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import act, ids, receipts, resolver, schedule, store
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.people import is_meeting_message
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.permissions import CATEGORY_CALENDAR_WRITE, CATEGORY_MAIL_SEND
from outlook_mcp.tools.calendar_write import delete_event
from tests.conftest import LIVE_SEND_SUBJECT
from tests.live_change_meeting import calendar_is_told
from tests.live_guard import settings_from

pytestmark = [pytest.mark.live_send, pytest.mark.asyncio]

SENDS = 3  # the invitation, the change, the cancellation
DELIVERY_WAIT = "240"
DELIVERED = ("--folder", "inbox", "--folder", "junkemail")
EVERYWHERE = (*DELIVERED, "--folder", "sentitems", "--folder", "deleteditems")
TOOLS = frozenset({"outlook_schedule", "outlook_carry_out", "outlook_carry_out_far_reaching"})
BODY = "Sent by outlook-mcp's live_send tier between its two test accounts. Safe to delete."
# How often the change is planned: until the key can be filtered on, and again after a
# refusal because Outlook.com saved the event by itself.
PLAN_TRIES = 15
CARRY_TRIES = 3
SENT_TRIES = 12  # 5 seconds apart: until the request's copy is in Sent Items


@pytest.fixture
def client(request, monkeypatch):
    """The send tier's Graph client, as a process with the intent tools builds it."""
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", True)
    return request.getfixturevalue("send_graph_client")


@pytest.fixture
def config(send_config):
    """The send tier's config in UTC, with what schedule needs allowed where a list is set."""
    update: dict = {"timezone": "UTC"}
    if send_config.allow_categories:
        needed = {CATEGORY_CALENDAR_WRITE, CATEGORY_MAIL_SEND}
        update["allow_categories"] = sorted(set(send_config.allow_categories) | needed)
    return send_config.model_copy(update=update)


@pytest.fixture
def me():
    signed_in = saved_username()
    if not signed_in:
        pytest.skip("No saved sign-in record: a receipt names the account it was made for")
    return signed_in


def _slot(hour: int) -> datetime:
    """``hour``:00 UTC, three weeks out."""
    day = datetime.now(timezone.utc) + timedelta(days=21)
    return day.replace(hour=hour, minute=0, second=0, microsecond=0)


async def _plan(client, config, me, plan_store, start: datetime, **extra) -> dict:
    return await schedule.plan_schedule(
        client,
        start=start.strftime("%Y-%m-%dT%H:%M"),
        length="30m",
        config=config,
        signed_in=me,
        loaded_tools=TOOLS,
        plan_store=plan_store,
        **extra,
    )


async def _carry(client, config, me, plan_store, env) -> dict:
    return await act.carry_out(
        client,
        tool=act.CARRY_OUT_FAR_REACHING,
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=None,
        config=config,
        account=me,
        plan_store=plan_store,
    )


async def _event(client, event_id: str) -> dict:
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        return await graph.get(
            f"/me/events/{event_id}", {"$select": "id,subject,start,attendees,isOrganizer"}
        )


async def _sent_copies(client, marker: str) -> list[dict]:
    """The main account's Sent Items rows titled ``marker``, read with the sent table's own
    query."""
    for _ in range(SENT_TRIES):
        async with IntentGraph(client.credential, RequestBudget(5)) as graph:
            body = await graph.get(resolver.SENT_PATH, resolver._SENT_QUERY)
        rows = [r for r in body.get("value") or [] if r.get("subject") == marker]
        if rows:
            return rows
        await asyncio.sleep(5)
    return []


def _only(event: dict, address: str) -> bool:
    """Whether ``address`` is the event's one attendee."""
    there = [(a.get("emailAddress") or {}).get("address") for a in event.get("attendees") or []]
    return [(a or "").casefold() for a in there] == [address.casefold()]


def _requests(mailbox, marker: str, *, at_least: int) -> list[dict]:
    """The meeting requests that reached the pair, Deleted Items too: Outlook files a
    request there once a newer one replaces it."""
    return mailbox.run(
        "pair",
        "find",
        "--marker",
        marker,
        *DELIVERED,
        "--folder",
        "deleteditems",
        "--kind",
        "meetingRequest",
        "--min",
        str(at_least),
        "--wait",
        DELIVERY_WAIT,
    )["messages"]


async def _planned_change(client, config, me, plan_store, event_id, start, **extra) -> dict:
    """A plan that changes the event the key names. A key just written can take a moment
    to be filterable, and until then the plan is a create: it is never carried out."""
    for _ in range(PLAN_TRIES):
        env = await _plan(client, config, me, plan_store, start, **extra)
        assert env["outcome"] == "planned", env["outcome"]
        item = env["plan"]["items"][0]
        if item["op"] == "update_by_key":
            assert item["existing"]["id"] == event_id, "the key named another event"
            return env
        await asyncio.sleep(2)
    pytest.fail("the key was not findable, so the change was never planned")


async def test_an_invitation_then_a_change_reach_the_pair(client, config, me, sends, pair_mailbox):
    """Create with one invitee, then an update that emails them. Three sends."""
    reason = sends.reserve(SENDS)
    if reason:
        pytest.skip(reason)
    pair = settings_from(os.environ).pair
    marker = f"{LIVE_SEND_SUBJECT} plan-invite {uuid.uuid4().hex[:8]}"
    key = f"livesend:{secrets.token_hex(4)}"
    common = {"title": marker, "key": key}
    plan_store = store.PlanStore()
    event_id = None
    try:
        # The change below goes ahead only if the calendar lists the event.
        await calendar_is_told(client, config, marker)

        # ── Create with one invitee ──
        env = await _plan(
            client, config, me, plan_store, _slot(17), people=[pair], body=BODY, **common
        )
        assert env["outcome"] == "planned", env["outcome"]
        assert env["plan"]["route"] == "far_reaching"
        says = env["plan"]["says"]
        assert says[0] == "Can't be undone: invite 1 person"  # the marker has its own line
        named = any(line.startswith(f"Invites: {pair.lower()}") for line in says)
        assert named, "the summary does not name the pair in full"
        assert sends.reserved == SENDS, "planning sent something"

        result = await _carry(client, config, me, plan_store, env)
        for op in receipts.expand(receipts.validate_receipt(result["receipt"], account=me)):
            if op["op"] == "created":
                event_id = op["id"]
        assert result["items"][0]["status"] == "done", result["items"][0]["status"]
        seen = event_id in sends.meetings  # not in the assertion: it holds the pair's address
        assert seen, "the guard did not see the invitation go out"
        assert sends.reserved == SENDS - 1

        event = await _event(client, event_id)
        assert event["subject"] == marker and event["isOrganizer"] is True
        alone = _only(event, pair)
        assert alone, "the event's attendees are not the pair alone"
        got = _requests(pair_mailbox, marker, at_least=1)
        assert len(got) == 1, f"{len(got)} invitations reached the pair"
        assert got[0]["from"] == "account"

        # ── Its copy in Sent Items is no letter (P-SI1) ──
        copies = await _sent_copies(client, marker)
        assert copies, "no copy of the invitation in Sent Items: P-SI1 is not settled by this"
        # A yes or no: a row in a failed assertion would print who it went to.
        typed = all(is_meeting_message(row) for row in copies)
        assert typed, "the sent table reads the invitation's copy as a letter"

        # The same plan again: its result, and nothing sent.
        again = await _carry(client, config, me, plan_store, env)
        assert again["items"][0]["status"] in ("done", "already_done")
        assert sends.reserved == SENDS - 1, "carrying a plan out twice sent twice"

        # ── An update that emails them ──
        for attempt in range(CARRY_TRIES):
            env = await _planned_change(
                client, config, me, plan_store, event_id, _slot(19), **common
            )
            assert env["plan"]["route"] == "far_reaching"
            assert env["plan"]["says"][0] == "Can't be undone: email this change to 1 person"
            try:
                result = await _carry(client, config, me, plan_store, env)
                break
            except PlanRefusedError as refused:
                assert sends.reserved == SENDS - 1, "a refused change sent something"
                warnings.warn(
                    f"live observation: change {attempt + 1} refused ({refused.code})",
                    stacklevel=2,
                )
                await asyncio.sleep(5)
        else:
            pytest.fail("the change was refused every time")
        assert result["items"][0]["status"] == "done", result["items"][0]["status"]
        assert sends.reserved == SENDS - 2, "the guard did not count the change"

        event = await _event(client, event_id)
        moved = event["start"]["dateTime"].startswith(_slot(19).strftime("%Y-%m-%dT%H:%M"))
        assert moved, "the event did not move"
        alone = _only(event, pair)
        assert alone, "the change lost or added an attendee"
        got = _requests(pair_mailbox, marker, at_least=2)
        assert len(got) == 2, f"{len(got)} requests reached the pair, not the 2 sent"
    finally:
        if event_id is not None:
            # The reserved cancellation: deleting the organizer's copy cancels for the pair.
            await delete_event(client.sdk_client, event_id, config=config)
        pair_mailbox.run("pair", "remove-events", "--marker", marker, "--wait", "180")
        pair_mailbox.run("pair", "purge", "--marker", marker, *EVERYWHERE)
        pair_mailbox.run("main", "purge", "--marker", marker, *EVERYWHERE, "--folder", "drafts")
