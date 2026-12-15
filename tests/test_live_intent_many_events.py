"""The send tier for ``outlook_answer_invites`` and ``outlook_clear_time`` (7b-2 step 4).

    scripts/live-tests.sh live_send --sends 9 -- tests/test_live_intent_many_events.py

Nine sends, reserved before the first: the pair's two invitations, two answers that are
told, the main account's own invitation to the pair, what clearing the time sends (one
decline and one cancellation), and the pair's two cancellations at the end. About 15
minutes, most of it waiting. In this order, so a failure early on costs the fewest:

- **The pair is someone written to**: a letter to them is put in Sent Items, not sent, and
  looked for as the tools look, before anything goes out.
- **``from`` finds both invitations**, in a plan that is only made.
- **Answered without a response**: one plan answers both, through ``outlook_carry_out``.
  After the time a sent response takes to arrive, the pair's Inbox, Junk Email and Deleted
  Items hold as many messages as before, and its meetings show no answer.
- **Answered with one**: one plan accepts both, and two acceptances reach the pair, one for
  each meeting: no more, so neither write was repeated.
- **Clearing the time** around the second invitation and a meeting the main account
  organizes: one plan declines the one and cancels the other. One decline and one
  cancellation reach the pair. The plan is looked over before it is carried out, and
  anything else in the window (the account's calendar is seeded) fails the test instead.
- **The decline's copy in Sent Items** has a meeting type, as an accept's has (P-SI1 a,
  GET only): read as a letter, it would make a declined organizer someone written to.

What Graph did where either answer is fine is a warning ("live observation"). Nothing here
prints an address. Everything carries ``LIVE_SEND_SUBJECT`` and is removed from both
mailboxes.
"""

from __future__ import annotations

import asyncio
import os
from datetime import timedelta

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.intents import answer_invites, clear_time, ids, store
from outlook_mcp.intents.people import is_meeting_type
from outlook_mcp.tools.calendar_write import create_event, delete_event
from tests import live_change_meeting as live
from tests import live_many_events as many
from tests.conftest import LIVE_SEND_SUBJECT
from tests.live_guard import PAIR_CAN_SEND_ENV, settings_from

pytestmark = [
    pytest.mark.live_send,
    pytest.mark.asyncio,
    pytest.mark.skipif(
        not settings_from(os.environ).pair_can_send,
        reason=f"Needs the pair account to send invitations: set {PAIR_CAN_SEND_ENV}=1 "
        "in the live-tests env file once it can.",
    ),
]

SENDS = 9  # 2 invitations, 2 answers, 1 invitation, 1 decline, 1 cancellation, 2 cancellations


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


def _why(env: dict) -> str:
    return ", ".join(env["understood"]["left_out"])


async def test_invitations_are_answered_and_time_is_cleared(
    client, send_config, me, sends, pair_mailbox
):
    """Nine sends."""
    reason = sends.reserve(SENDS)
    if reason:
        pytest.skip(reason)
    settings = settings_from(os.environ)
    marker = live.marker_for(LIVE_SEND_SUBJECT, "many")
    first, second, mine = (f"{marker} {name}" for name in ("first", "second", "own"))
    config = send_config.model_copy(update={"timezone": "UTC"})
    plan_store = store.PlanStore()
    run = (client, config, me, plan_store)
    shared = {"config": config, "signed_in": me, "loaded_tools": many.TOOLS}
    shared["plan_store"] = plan_store
    invited: list[str] = []
    seen: list[str] = []
    own = None

    async def answer(how: str, **asked) -> dict:
        return await answer_invites.plan_answers(client, answer=how, **asked, **shared)

    def both(env: dict) -> None:
        assert many.planned_events(env, "invites") == [second, first], "not those two"

    async def responses() -> list[str]:
        return [(await live.event(client, e))["responseStatus"]["response"] for e in seen]

    try:
        await live.calendar_is_told(client, config, marker)
        await many.make_known(client, me, marker, settings.pair)
        # The second starts earlier, so a window can hold it and not the first.
        for title, hour in ((first, 20), (second, 18)):
            invited.append(title)
            many.invite(pair_mailbox, sends, settings.account, title, hour)
        seen += [row["id"] for row in await many.invitations(client, [first, second])]
        left = sends.reserved

        # ── Found by who sent them, in a plan that goes nowhere ──
        env = await answer("accept", from_=settings.pair)
        assert {first, second} <= set(many.planned_events(env, "invites")), "from missed one"

        # ── Answered, telling no one ──
        before = many.pair_holds(pair_mailbox, marker)
        assert before[1:] == ([], {first: "none", second: "none"}), "answered already"

        async def untold() -> dict:
            return await answer("tentative", event_ids=seen, tell_organizer=False)

        env, _ = await many.carried(run, untold, both, sends)
        assert env["plan"]["route"] == "mailbox"
        assert env["plan"]["says"][:2] == [
            "Can't be undone: say tentative to 2 invitations",
            "The organizers are not told",
        ]
        assert await responses() == ["tentativelyAccepted"] * 2
        many.nothing_came(pair_mailbox, marker, before)
        assert sends.reserved == left, "the guard counted a send"

        # ── Answered, telling them ──
        async def told() -> dict:
            return await answer("accept", event_ids=seen)

        env, result = await many.carried(run, told, both, sends)
        assert env["plan"]["route"] == "far_reaching"
        assert env["plan"]["says"][:2] == [
            "Can't be undone: accept 2 invitations",
            "Each organizer is told",
        ]
        assert len(result["receipt"]["cannot_undo"]) == 2
        assert sends.reserved == left - 2
        accepted = live.received(pair_mailbox, marker, "meetingAccepted", at_least=2)
        assert len(accepted) == 2, f"{len(accepted)} acceptances reached the pair, not 2"

        # ── The time cleared: one declined, one cancelled ──
        start = live.slot(19)
        created = await create_event(
            client.sdk_client,
            subject=mine,
            start=f"{live.typed(start)}:00",
            end=f"{live.typed(start + timedelta(minutes=30))}:00",
            timezone="UTC",
            body=live.BODY,
            attendees=[settings.pair],
            config=config,
        )
        own = created["event_id"]
        assert own in sends.meetings, "the guard did not see the invitation go out"
        assert sends.reserved == left - 3
        window = f"{live.typed(live.slot(18))}:00/{live.typed(start + timedelta(minutes=30))}:00"

        async def clear() -> dict:
            return await clear_time.plan_clear(client, window=window, how="cancel", **shared)

        def those_two(env: dict) -> None:
            assert many.planned_events(env, "events") == [second, mine], "not those two alone"

        env, result = await many.carried(run, clear, those_two, sends)
        assert env["plan"]["says"][:3] == [
            "Can't be undone: cancel 1 meeting, emailing 1 person",
            "Can't be undone: decline 1 invitation",
            "Each organizer is told",
        ]
        # By its title, cut by its slot: the live tests' marker is long.
        named = [line for line in env["plan"]["says"] if line.startswith("Cancel «")]
        assert len(named) == 1 and mine.startswith(named[0][len("Cancel «") : -len("…»")])
        assert len(result["receipt"]["cannot_undo"]) == 2
        assert sends.reserved == left - 5
        declined = live.received(pair_mailbox, marker, "meetingDeclined")
        assert len(declined) == 1, f"{len(declined)} declines reached the pair, not 1"
        cancelled = live.received(pair_mailbox, marker, "meetingCancelled")
        assert len(cancelled) == 1, f"{len(cancelled)} cancellations reached the pair, not 1"
        # The second meeting's answers left two copies: its accept's, and the decline's.
        for _ in range(many.LETTER_TRIES):
            copies = await live.responses_sent(client, second)
            if len(copies) >= 2:
                break
            await asyncio.sleep(5)
        assert len(copies) == 2, f"{len(copies)} copies of 2 answers in Sent Items"
        # By its type alone: an English subject prefix would hide a localized one's gap.
        assert all(is_meeting_type(row) for row in copies), "the decline's copy has no type"
        answers = many.pair_holds(pair_mailbox, marker)[2]
        assert answers == {first: "accepted", second: "declined"}, sorted(answers.values())
        # A declined invitation leaves the calendar: asked again, there is nothing to do.
        env = await answer("decline", event_ids=[seen[1]])
        assert (env["outcome"], env["plan_id"]) == ("nothing_to_do", None)
        live.observe(f"a declined invitation, named again, is left out as {_why(env)}")
    finally:
        if own is not None and await live.events_titled(client, mine, live.slot(19)):
            await delete_event(client.sdk_client, own, config=config)  # its cancellation
        for title in invited:
            many.call_off(pair_mailbox, sends, settings.account, title)
        pair_mailbox.run("main", "remove-events", "--marker", marker, "--wait", "180")
        for event_id in seen:
            await live.purge_deleted(client, event_id)
        pair_mailbox.run("pair", "purge", "--marker", marker, *live.EVERYWHERE)
        pair_mailbox.run(
            "main", "purge", "--marker", marker, *live.EVERYWHERE, "--folder", "drafts"
        )
