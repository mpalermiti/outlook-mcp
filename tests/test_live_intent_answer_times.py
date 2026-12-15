"""P-LAT1's response half: how long an answer takes, with ten invitations (contracts
§12.10, §14). The send tier.

    scripts/live-tests.sh live_send --sends 10 -- tests/test_live_intent_answer_times.py

**The same command, on two days**, ten sends each time: an invitation can't be taken back
without emailing a cancellation, and a run sends at most ten.

- **The first run** (ten sends: the pair's invitations) answers all ten with one
  ``outlook_answer_invites`` plan that tells no one, through ``outlook_carry_out``. It
  times each answer and the whole run, and works out 20 from them. Then it waits as long
  as a sent response is given to arrive: nothing reaches the pair. It leaves the ten
  meetings on both calendars, three weeks out, so the runner's check lists them as left
  over, and ``clean`` keeps them.
- **The second run** (as many sends as meetings are left, ten at most) has the pair cancel
  them, and removes everything from both mailboxes. Whatever the first run ended as, this
  is the one that cleans up after it.

**What it decides:** a plan holds 20 events (§5.9) as long as 20 answers and their reads
take under 45 s with twice that to spare. If not, the last assertion fails, saying what 20
would take: lower ``plans.CALENDAR_MAX_EVENTS``.

The guard reads each invitation's organizer before it lets the answer go; a real run
doesn't, so the time those reads take is measured and taken off.

No letter is sent either: one to the pair is put in Sent Items, so that they are someone
written to. The times are a warning ("live observation"). Nothing here prints an address.
"""

from __future__ import annotations

import asyncio
import os
import statistics
import time

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.intents import answer_invites, ids, plans, store
from outlook_mcp.intents.transport import IntentGraph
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

INVITATIONS = 10
# The same titles every time, so the second run finds what the first one left.
MARKER = f"{LIVE_SEND_SUBJECT} answer times"
TITLES = [f"{MARKER} {n:02d}" for n in range(1, INVITATIONS + 1)]
PAUSE = 20  # seconds between the pair's sends: Outlook.com locks an account that rushes
AT_MOST = 45.0  # seconds for a whole run, with twice the time to spare (§5.9)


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


def _left_by_a_run(mailbox) -> list[str]:
    """The titles of the ten the pair still has to cancel."""
    meetings = mailbox.run("pair", "events", "--marker", MARKER)["events"]
    return [m["subject"] for m in meetings if m["is_organizer"] and not m["is_cancelled"]]


async def test_ten_invitations_are_answered_in_time_and_no_one_is_told(
    client, send_config, me, sends, pair_mailbox, monkeypatch
):
    """Ten sends: the invitations."""
    if _left_by_a_run(pair_mailbox):
        pytest.skip("An earlier run's meetings are still to be cancelled: the next test does it")
    reason = sends.reserve(INVITATIONS)
    if reason:
        pytest.skip(reason)
    settings = settings_from(os.environ)
    plan_store = store.PlanStore()
    config = send_config.model_copy(update={"timezone": "UTC"})
    took: list[float] = []  # each write, less the guard's look
    looks: list[float] = []
    write, look, judge = IntentGraph.write, sends.draft_lookup, sends.before
    looking = None

    async def timed(self, *args, **kwargs):
        began, looked = time.monotonic(), sum(looks)
        try:
            return await write(self, *args, **kwargs)
        finally:
            took.append(time.monotonic() - began - (sum(looks) - looked))

    def look_begins(method, url):
        nonlocal looking
        found = look(method, url)
        looking = time.monotonic() if found is not None else None
        return found

    def look_ends(*args, **kwargs):
        nonlocal looking
        if looking is not None:
            looks.append(time.monotonic() - looking)
            looking = None
        return judge(*args, **kwargs)

    try:
        await many.make_known(client, me, MARKER, settings.pair)
        for title in TITLES:
            many.invite(pair_mailbox, sends, settings.account, title, 20)
            await asyncio.sleep(PAUSE)
        invited = [row["id"] for row in await many.invitations(client, TITLES)]
        before = many.pair_holds(pair_mailbox, MARKER)
        assert before[1:] == ([], dict.fromkeys(TITLES, "none")), "answered already"

        async def planned() -> dict:
            took.clear()
            looks.clear()
            return await answer_invites.plan_answers(
                client,
                answer="tentative",
                event_ids=invited,
                tell_organizer=False,
                config=config,
                signed_in=me,
                loaded_tools=many.TOOLS,
                plan_store=plan_store,
            )

        began = 0.0

        def all_ten(env: dict) -> None:
            nonlocal began
            assert sorted(many.planned_events(env, "invites")) == TITLES
            assert env["plan"]["route"] == "mailbox"
            began = time.monotonic()

        monkeypatch.setattr(IntentGraph, "write", timed)
        monkeypatch.setattr(sends, "draft_lookup", look_begins)
        monkeypatch.setattr(sends, "before", look_ends)
        await many.carried((client, config, me, plan_store), planned, all_ten, sends)
        whole = time.monotonic() - began - sum(looks)
        assert len(looks) == INVITATIONS, f"the guard looked {len(looks)} times"
        assert len(took) == INVITATIONS, f"{len(took)} writes for {INVITATIONS} answers"
        # Everything but the first read grows with the events, so this counts it twice.
        twenty = whole * plans.CALENDAR_MAX_EVENTS / INVITATIONS
        live.observe(
            f"P-LAT1, {INVITATIONS} answers in {whole:.1f} s; each write, median "
            f"{statistics.median(took):.2f} s and slowest {max(took):.2f} s; "
            f"{plans.CALENDAR_MAX_EVENTS} would take {twenty:.1f} s"
        )
        many.nothing_came(pair_mailbox, MARKER, before)
        assert sends.reserved == 0 and sends.used == INVITATIONS, "the guard counted a response"
        assert twenty * 2 < AT_MOST, f"20 answers would take {twenty:.1f} s: lower the cap"
    finally:
        pair_mailbox.run("main", "purge", "--marker", f"{MARKER} letter", "--folder", "sentitems")
        live.observe("the ten meetings stay until this file is run again, on another day")


async def test_the_meetings_an_earlier_run_left_are_cancelled(client, sends, pair_mailbox):
    """As many sends as there are meetings left: the pair's cancellations."""
    waiting = _left_by_a_run(pair_mailbox)
    if not waiting:
        pytest.skip("No meetings are left to cancel")
    reason = sends.reserve(len(waiting))
    if reason:
        pytest.skip(reason)
    settings = settings_from(os.environ)
    answered = await many.ids_of(client, TITLES, days=22)  # they are 21 days out at first
    try:
        for title in waiting:
            many.call_off(pair_mailbox, sends, settings.account, title)
            await asyncio.sleep(PAUSE)
        assert _left_by_a_run(pair_mailbox) == []
    finally:
        pair_mailbox.run("main", "remove-events", "--marker", MARKER, "--wait", "180")
        for event_id in answered:
            await live.purge_deleted(client, event_id)
        pair_mailbox.run("pair", "purge", "--marker", MARKER, *live.EVERYWHERE)
        pair_mailbox.run(
            "main", "purge", "--marker", MARKER, *live.EVERYWHERE, "--folder", "drafts"
        )
