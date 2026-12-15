"""The send tier for ``outlook_change_meeting``, the attendee's side (7b-2 step 3b): the
pair invites the main account, which answers.

    scripts/live-tests.sh live_send --sends 6 -- tests/test_live_intent_change_meeting_attendee.py

Six sends at most, reserved before the first: the pair's invitation, a letter to the pair
(only when none is in Sent Items yet: §2.5 lets no one answer a stranger), the accept, the
proposal, the decline, and the pair's cancellation. In this order, so a failure early on
costs the fewest:

- **The no-response check**, which the mailbox route waits for (merge only once it
  passed): a tentative answer with ``tell_organizer: false``, carried out by
  ``outlook_carry_out``. The main account's copy reads tentative; after the time a
  response takes to arrive, the pair's Inbox and Junk Email hold as many messages as
  before, none of them marked, and the pair's meeting shows no answer. Later, the accept
  that is told must arrive alone: the same look does see a response when one is sent. It
  sends nothing beyond the invitation it answers.
- **A stranger's invitation**: with no letter to the pair, telling them is refused.
- **Accept**, telling them: one response, and the pair's meeting shows it.
- **An accept with a stale ``If-Match``** (P-B1 b), asked to tell no one, so it sends
  nothing whichever way Graph takes it: refused (412), or taken with the header ignored.
- **Propose a time** (P-E1): the response reaches the pair with the proposed time.
- **Decline with a note**: the note is in the response.
- **The responses in Sent Items** (P-SI1 a), GET only: Graph must give each copy a
  meeting type, or a response in another language could read as a letter, and answering
  someone would make them known.

What Graph did where either answer is fine is a warning ("live observation"). Nothing here
prints an address. Everything carries ``LIVE_SEND_SUBJECT`` and is removed from both
mailboxes. An unrelated message that reaches the pair during the check fails it: run it
again.
"""

from __future__ import annotations

import asyncio
import os

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import change_meeting, ids, resolver, store
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.people import is_meeting_type
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.tools.mail_write import send_message
from tests import live_change_meeting as live
from tests.conftest import LIVE_SEND_SUBJECT
from tests.live_guard import PAIR_CAN_SEND_ENV, settings_from

pytestmark = [
    pytest.mark.live_send,
    pytest.mark.asyncio,
    pytest.mark.skipif(
        not settings_from(os.environ).pair_can_send,
        reason=f"Needs the pair account to send an invitation: set {PAIR_CAN_SEND_ENV}=1 "
        "in the live-tests env file once it can.",
    ),
]

SENDS = 6  # the invitation, a letter if needed, the accept, proposal, decline, cancellation
NO_RESPONSE_WAIT = live.DELIVERY_WAIT  # as long as a sent one is given to arrive
NOTE = "Another time, the test says."
LETTER_TRIES = 12  # 5 seconds apart: until the letter's copy is in Sent Items
# Graph's own spelling of the tentative one.
RESPONSES = ("meetingAccepted", "meetingTenativelyAccepted", "meetingDeclined")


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


async def _invitation(client, marker: str) -> dict:
    """The pair's invitation on the main account's calendar, once it is there."""
    for _ in range(int(live.DELIVERY_WAIT) // 10):
        found = await live.events_titled(client, marker, live.slot(0))
        if found:
            invited_to = len(found) == 1 and found[0]["isOrganizer"] is False
            assert invited_to, "that isn't one invitation"
            return found[0]
        await asyncio.sleep(10)
    pytest.fail(
        "the pair's invitation made no event on the account's calendar: Outlook.com files a "
        "new sender's invitation in Junk Email without one. Mark the pair's mail as not junk "
        "in the account's mailbox, then run again."
    )


def _in_the_inbox(mailbox) -> int:
    return mailbox.run("pair", "count", *live.DELIVERED)["count"]


def _answer_the_pair_sees(mailbox, marker: str) -> str | None:
    """The main account's response on the pair's own meeting."""
    (meeting,) = mailbox.run("pair", "events", "--marker", marker)["events"]
    return next(a["response"] for a in meeting["attendees"] if a["who"] == "account")


async def _made_known(client, config, me, plan_store, event_id, sends, pair, marker) -> None:
    """Until telling the pair is allowed: with no letter to them it is refused, so one is
    sent and looked for."""
    run = (client, config, me, plan_store)
    try:
        await live.plan(*run, event_id, "accept")
        live.observe("a letter to the pair was in Sent Items already: no letter sent")
        return
    except ValueError as refused:
        assert str(refused) == change_meeting.STRANGER, "refused, but not as a stranger's"
    before = sends.reserved
    await send_message(
        client.sdk_client, to=[pair], subject=f"{marker} letter", body=live.BODY, config=config
    )
    assert sends.reserved == before - 1
    for _ in range(LETTER_TRIES):
        await asyncio.sleep(5)
        try:
            await live.plan(*run, event_id, "accept")
            return
        except ValueError as refused:
            assert str(refused) == change_meeting.STRANGER, "refused, but not as a stranger's"
    pytest.fail("the letter never made the pair someone written to")


async def _stale_accept(client, event_id: str, stale: str) -> str:
    """An accept that tells no one, with an etag the event no longer has (P-B1 b)."""
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        try:
            await graph.write(
                "POST", f"/me/events/{event_id}/accept", {"sendResponse": False}, if_match=stale
            )
        except GraphAPIError as error:
            return f"refused ({error.status_code})"
    return "taken: the header is ignored"


async def _responses_sent(client, marker: str) -> list[dict]:
    """The main account's Sent Items rows for its answers, read with the sent table's own
    query."""
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        body = await graph.get(resolver.SENT_PATH, {**resolver._SENT_QUERY, "$top": 25})
    rows = [r for r in body.get("value") or [] if marker in (r.get("subject") or "")]
    return [r for r in rows if r["subject"] != f"{marker} letter"]


async def test_an_invitation_is_answered_in_every_way(client, send_config, me, sends, pair_mailbox):
    """Six sends at most."""
    reason = sends.reserve(SENDS)
    if reason:
        pytest.skip(reason)
    settings = settings_from(os.environ)
    marker = live.marker_for(LIVE_SEND_SUBJECT, "answer")
    config = send_config.model_copy(update={"timezone": "UTC"})
    run = (client, config, me, store.PlanStore())
    invited, event_id = False, None
    try:
        sends.authorize("the pair's invitation", [settings.account], to=settings.account)
        invited = True
        pair_mailbox.run("pair", "invite", "--marker", marker, "--allow-send")
        first = await _invitation(client, marker)
        event_id, left = first["id"], sends.reserved

        # ── The no-response check: an answer that tells no one ──
        before = _in_the_inbox(pair_mailbox)
        env, result = await live.carried(
            *run, event_id, "tentative", tell_organizer=False, sends=sends
        )
        assert env["plan"]["route"] == "mailbox"
        assert env["plan"]["says"][0] == (
            "Can't be undone: answer tentative; the organizer is not told"
        )
        assert sends.reserved == left, "the guard counted a send"
        answered = (await live.event(client, event_id))["responseStatus"]["response"]
        assert answered == "tentativelyAccepted", answered
        marked = pair_mailbox.run(
            "pair", "find", "--marker", marker, *live.RECEIVED, "--wait", NO_RESPONSE_WAIT
        )["messages"]
        assert marked == [], "a response reached the pair"
        assert _in_the_inbox(pair_mailbox) == before, "a message reached the pair"
        seen = _answer_the_pair_sees(pair_mailbox, marker)
        assert seen in (None, "none", "notResponded"), f"the pair's meeting shows {seen!r}"

        # ── Accept, telling them, once they are someone written to ──
        await _made_known(*run, event_id, sends, settings.pair, marker)
        left = sends.reserved
        env, _ = await live.carried(*run, event_id, "accept", sends=sends)
        assert env["plan"]["route"] == "far_reaching"
        assert env["plan"]["says"][0] == "Can't be undone: accept, telling the organizer"
        assert sends.reserved == left - 1
        assert len(live.received(pair_mailbox, marker, "meetingAccepted")) == 1
        late = pair_mailbox.run("pair", "find", "--marker", marker, *live.RECEIVED)["messages"]
        kinds = [m["meeting_message_type"] for m in late if m["meeting_message_type"] in RESPONSES]
        assert kinds == ["meetingAccepted"], f"the pair also got {kinds}: the silent answer told"
        seen = _answer_the_pair_sees(pair_mailbox, marker)
        assert seen == "accepted", f"the pair's meeting shows {seen!r}"

        # ── An accept with a stale If-Match (P-B1 b): sends nothing either way ──
        now = await live.event(client, event_id)
        assert now["@odata.etag"] != first["@odata.etag"], "the answer left the etag as it was"
        took = await _stale_accept(client, event_id, first["@odata.etag"])
        live.observe(f"P-B1 b, an accept with a stale If-Match is {took}")
        assert sends.reserved == left - 1

        # ── Propose another time (P-E1) ──
        env, _ = await live.carried(
            *run, event_id, "propose_time", start=live.typed(live.slot(22)), sends=sends
        )
        assert env["plan"]["says"][0] == (
            "Can't be undone: answer tentative and propose a new time"
        )
        assert sends.reserved == left - 2
        (proposal,) = live.received(pair_mailbox, marker, "meetingTenativelyAccepted")
        assert proposal["proposes_a_time"], "the response reached the pair without the time"

        # ── Decline with a note ──
        env, _ = await live.carried(*run, event_id, "decline", note=NOTE, sends=sends)
        assert f"Note: «{NOTE}»" in env["plan"]["says"]
        assert sends.reserved == left - 3
        (declined,) = live.received(pair_mailbox, marker, "meetingDeclined", comment=NOTE)
        assert declined["holds_comment"], "the response reached the pair without the note"

        # ── The responses in Sent Items are no letters (P-SI1 a) ──
        rows = await _responses_sent(client, marker)
        live.observe(f"P-SI1 a, {len(rows)} of the 3 responses left a copy in Sent Items")
        # By its type alone: an English subject prefix would hide a localized one's gap.
        typed = all(is_meeting_type(r) for r in rows)
        assert typed, "a response's copy has no type: the sent table could read it as a letter"
    finally:
        if invited:
            sends.authorize("the pair's cancellation", [settings.account], to=settings.account)
            pair_mailbox.run("pair", "cancel-invite", "--marker", marker, "--allow-send")
        pair_mailbox.run("main", "remove-events", "--marker", marker, "--wait", "180")
        if event_id is not None:
            await live.purge_deleted(client, event_id)
        pair_mailbox.run("pair", "purge", "--marker", marker, *live.EVERYWHERE)
        pair_mailbox.run(
            "main", "purge", "--marker", marker, *live.EVERYWHERE, "--folder", "drafts"
        )
