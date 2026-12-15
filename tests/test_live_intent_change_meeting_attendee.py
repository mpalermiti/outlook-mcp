"""The send tier for ``outlook_change_meeting``, the attendee's side (7b-2 step 3b): the
pair invites the main account, which answers.

    scripts/live-tests.sh live_send --sends 6 -- tests/test_live_intent_change_meeting_attendee.py

Six sends at most, reserved before the first: the pair's invitation, a letter to the pair
(only when none is in Sent Items yet: §2.5 lets no one answer a stranger), the proposal,
the accept, a decline if the invitation is still there by then, and the pair's
cancellation. About 15 minutes, most of it waiting for nothing to arrive. In this order,
so a failure early on costs the fewest, and so nothing sent on purpose can hide a leak:

- **The no-response check**, which the mailbox route waits for (merge only once it
  passed): one answer of each kind that tells no one, each before any told one of its
  kind. After the time a sent response takes to arrive, the pair's Inbox, Junk Email and
  Deleted Items hold as many messages as before, the marked ones are the same, and the
  pair's meeting shows the same answer. It sends nothing beyond the invitation it answers.
  - **Tentative**, through ``outlook_carry_out``, first of all.
  - **Accept**: first with a stale ``If-Match`` (P-B1 b), which Graph refuses (412) or
    takes with the header ignored; refused, through ``outlook_carry_out``.
  - **Decline**, after the told answers below, since a declined invitation may leave the
    calendar. No decline has been sent by then.
- **A stranger's invitation**: with no letter to the pair, telling them is refused, though
  it was accepted before.
- **Propose a time** (P-E1): the one tentative response that reaches the pair, with the
  proposed time.
- **Accept with a note**, telling them: the one accept that reaches the pair, with the
  note, and the pair's meeting shows it. So the same look does see a response when one is
  sent, and the untold accept told no one late either.
- **Decline with a note**, telling them: only if the untold decline left the invitation on
  the calendar.
- **The responses in Sent Items** (P-SI1 a), GET only: Graph must give each copy a
  meeting type, or a response in another language could read as a letter, and answering
  someone would make them known.

What Graph did where either answer is fine is a warning ("live observation"). Nothing here
prints an address. Everything carries ``LIVE_SEND_SUBJECT`` and is removed from both
mailboxes. An unrelated message that reaches the pair during a check fails it: run it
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

SENDS = 6  # the invitation, a letter if needed, the proposal, accept, decline, cancellation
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


def _pair_holds(mailbox, marker: str, *wait: str) -> tuple[int, list[str], str]:
    """What the pair holds that a response would change: how many messages, marked or not;
    the kinds of the marked ones; and the main account's answer on the pair's meeting."""
    found = mailbox.run("pair", "find", "--marker", marker, *live.RECEIVED, *wait)["messages"]
    (meeting,) = mailbox.run("pair", "events", "--marker", marker)["events"]
    answer = next(a["response"] for a in meeting["attendees"] if a["who"] == "account")
    return (
        mailbox.run("pair", "count", *live.RECEIVED)["count"],
        sorted(m["meeting_message_type"] or "letter" for m in found),
        "none" if answer in (None, "notResponded") else answer,
    )


def _nothing_came(mailbox, marker: str, before: tuple[int, list[str], str]) -> None:
    """After as long as a sent response is given to arrive, the pair holds what it did."""
    one_more = ("--min", str(len(before[1]) + 1), "--wait", NO_RESPONSE_WAIT)
    count, kinds, answer = _pair_holds(mailbox, marker, *one_more)
    assert kinds == before[1], f"a response reached the pair: {kinds}, was {before[1]}"
    assert count == before[0], "a message reached the pair"
    assert answer == before[2], f"the pair's meeting shows {answer!r}, was {before[2]!r}"


async def _made_known(client, config, me, plan_store, event_id, sends, pair, marker) -> int:
    """Until telling the pair is allowed: with no letter to them it is refused, so one is
    sent and looked for. How many were sent."""
    run = (client, config, me, plan_store)
    try:
        await live.plan(*run, event_id, "accept")
        live.observe("a letter to the pair was in Sent Items already: no letter sent")
        return 0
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
            return 1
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

    async def untold(do: str) -> None:
        """An answer that tells no one, through ``outlook_carry_out``."""
        env, _ = await live.carried(*run, event_id, do, tell_organizer=False, sends=sends)
        assert env["plan"]["route"] == "mailbox"
        what = "answer tentative" if do == "tentative" else do
        says = f"Can't be undone: {what}; the organizer is not told"
        assert env["plan"]["says"][0] == says

    async def reads() -> str:
        return (await live.event(client, event_id))["responseStatus"]["response"]

    try:
        sends.authorize("the pair's invitation", [settings.account], to=settings.account)
        invited = True
        pair_mailbox.run("pair", "invite", "--marker", marker, "--allow-send")
        first = await _invitation(client, marker)
        event_id, left = first["id"], sends.reserved

        # ── Tentative, telling no one ──
        before = _pair_holds(pair_mailbox, marker)
        assert before[1:] == ([], "none"), f"the pair holds {before[1:]} before any answer"
        await untold("tentative")
        assert (answered := await reads()) == "tentativelyAccepted", answered
        _nothing_came(pair_mailbox, marker, before)

        # ── Accept, telling no one: with a stale If-Match first (P-B1 b) ──
        now = await live.event(client, event_id)
        assert now["@odata.etag"] != first["@odata.etag"], "the answer left the etag as it was"
        took = await _stale_accept(client, event_id, first["@odata.etag"])
        live.observe(f"P-B1 b, an accept with a stale If-Match is {took}")
        if await reads() != "accepted":
            await untold("accept")
        assert (answered := await reads()) == "accepted", answered
        _nothing_came(pair_mailbox, marker, before)
        assert sends.reserved == left, "the guard counted a send"

        # ── Propose another time (P-E1), once they are someone written to ──
        letters = await _made_known(*run, event_id, sends, settings.pair, marker)
        left = sends.reserved
        env, _ = await live.carried(
            *run, event_id, "propose_time", start=live.typed(live.slot(22)), sends=sends
        )
        assert env["plan"]["route"] == "far_reaching"
        assert env["plan"]["says"][0] == (
            "Can't be undone: answer tentative and propose a new time"
        )
        assert sends.reserved == left - 1
        tentative = live.received(pair_mailbox, marker, "meetingTenativelyAccepted")
        assert len(tentative) == 1, f"{len(tentative)} tentative responses, not the 1 sent"
        assert tentative[0]["proposes_a_time"], "the response reached the pair without the time"

        # ── Accept with a note, telling them ──
        env, _ = await live.carried(*run, event_id, "accept", note=NOTE, sends=sends)
        assert env["plan"]["says"][0] == "Can't be undone: accept, telling the organizer"
        assert f"Note: «{NOTE}»" in env["plan"]["says"]
        assert sends.reserved == left - 2
        accepted = live.received(pair_mailbox, marker, "meetingAccepted", comment=NOTE)
        assert len(accepted) == 1, f"{len(accepted)} accepts reached the pair, not the 1 sent"
        assert accepted[0]["holds_comment"], "the response reached the pair without the note"

        # ── Decline, telling no one: no decline was ever sent, so any is a leak ──
        # Waited for, the letter too: nothing sent before may arrive during the check.
        everything = ("--min", str(letters + 2), "--wait", live.DELIVERY_WAIT)
        before = _pair_holds(pair_mailbox, marker, *everything)
        assert len(before[1]) == letters + 2, f"the pair holds {before[1]}"
        told = [kind for kind in before[1] if kind in RESPONSES]
        assert told == ["meetingAccepted", "meetingTenativelyAccepted"], told
        assert before[2] == "accepted", f"the pair's meeting shows {before[2]!r}"
        await untold("decline")
        _nothing_came(pair_mailbox, marker, before)
        assert sends.reserved == left - 2, "the guard counted a send"

        # ── Decline with a note, telling them, if it can still be answered ──
        if await live.events_titled(client, marker, live.slot(0)):
            await untold("tentative")  # the same answer twice is nothing to do
            await live.carried(*run, event_id, "decline", note=NOTE, sends=sends)
            assert sends.reserved == left - 3
            declined = live.received(pair_mailbox, marker, "meetingDeclined", comment=NOTE)
            assert len(declined) == 1, f"{len(declined)} declines reached the pair, not the 1 sent"
            assert declined[0]["holds_comment"], "the response reached the pair without the note"
        else:
            live.observe("a declined invitation leaves the calendar: no told decline was sent")

        # ── The responses in Sent Items are no letters (P-SI1 a) ──
        rows = await _responses_sent(client, marker)
        live.observe(f"P-SI1 a, {len(rows)} told responses left a copy in Sent Items")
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
