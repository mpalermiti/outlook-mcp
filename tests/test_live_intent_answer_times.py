"""P-LAT1's response half: how long an answer takes, over the ten days of one series
(contracts §12.10, §14). The send tier.

    scripts/live-tests.sh live_send --sends 2 -- tests/test_live_intent_answer_times.py

Two sends, both the pair's: an invitation to a daily series of ten, and its cancellation,
which takes every day back. Nothing is left on either calendar. About 10 minutes.

- One ``outlook_answer_invites`` plan answers the ten occurrences, each named by its id, so
  each is an answer of its own, and tells no one, through ``outlook_carry_out``.
- Nobody has answered the series, so Outlook turns the other nine tentative after the first
  answer (2026-12-16, §14). The plan says so before it is approved, and each day still gets
  its own answer: ten writes, ten ``done``.
- It times each answer and the whole run, and works out 20 from them. **What it times is
  ten occurrences of one series,** not ten separate invitations, which would cost twenty
  sends over two days. Outlook may take longer, or shorter, over one series.
- Then it waits as long as a sent response is given to arrive: nothing reaches the pair.
- Last, it reads the ten days' ``type`` and says how many are an ``exception`` and how many
  still an ``occurrence``: whether a day with an answer of its own can be told by it
  (contracts §12.10, what can't be told apart).

**What it decides:** a plan holds 20 events (§5.9) as long as 20 answers and their reads
take under 45 s with twice that to spare. If not, the last assertion fails, saying what 20
would take: lower ``plans.CALENDAR_MAX_EVENTS``.

The guard reads each invitation's organizer before it lets the answer go; a real run
doesn't, so the time those reads take is measured and taken off.

No letter is sent either: one to the pair is put in Sent Items, so that they are someone
written to. The times are a warning ("live observation"). Nothing here prints an address.
"""

from __future__ import annotations

import os
import statistics
import time

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.intents import answer_invites, ids, plans, store
from outlook_mcp.intents.budget import RequestBudget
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

SENDS = 2  # the pair's invitation, and its cancellation
DAYS = 10
REST = "Outlook marks the rest of the series tentative"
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


async def test_ten_occurrences_are_answered_in_time_and_no_one_is_told(
    client, send_config, me, sends, pair_mailbox, monkeypatch
):
    """Two sends."""
    reason = sends.reserve(SENDS)
    if reason:
        pytest.skip(reason)
    settings = settings_from(os.environ)
    title = live.marker_for(LIVE_SEND_SUBJECT, "answer times")
    plan_store = store.PlanStore()
    config = send_config.model_copy(update={"timezone": "UTC"})
    took: list[float] = []  # each write, less the guard's look
    looks: list[float] = []
    write, look, judge = IntentGraph.write, sends.draft_lookup, sends.before
    looking = None
    invited, series = False, None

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
        # Ten days of a series are named by their own ids below.
        await live.calendar_is_told(client, config, title, daily=True)
        await many.make_known(client, me, title, settings.pair)
        invited = True
        many.invite(pair_mailbox, sends, settings.account, title, 20, daily=DAYS)
        days = [row["id"] for row in await many.occurrences(client, title, DAYS)]
        async with IntentGraph(client.credential, RequestBudget(5)) as graph:
            one = await graph.get(f"/me/events/{days[0]}", {"$select": "id,type,seriesMasterId"})
        series = one["seriesMasterId"]
        assert series, "the pair's invitation isn't to a series"
        before = many.pair_holds(pair_mailbox, title)
        assert before[1:] == ([], {title: "none"}), "answered already"

        async def planned() -> dict:
            took.clear()
            looks.clear()
            return await answer_invites.plan_answers(
                client,
                answer="tentative",
                event_ids=days,
                tell_organizer=False,
                config=config,
                signed_in=me,
                loaded_tools=many.TOOLS,
                plan_store=plan_store,
            )

        began = 0.0

        def all_ten(env: dict) -> None:
            nonlocal began
            assert many.planned_events(env, "invites") == [title] * DAYS
            assert env["plan"]["route"] == "mailbox"
            assert REST in env["plan"]["says"], "it doesn't say what happens to the rest"
            began = time.monotonic()

        monkeypatch.setattr(IntentGraph, "write", timed)
        monkeypatch.setattr(sends, "draft_lookup", look_begins)
        monkeypatch.setattr(sends, "before", look_ends)
        # Every item ends ``done``, none ``already_so``: ``carried`` holds them to it.
        _, result = await many.carried((client, config, me, plan_store), planned, all_ten, sends)
        assert len(result["items"]) == DAYS
        whole = time.monotonic() - began - sum(looks)
        assert len(looks) == DAYS, f"the guard looked {len(looks)} times"
        assert len(took) == DAYS, f"{len(took)} writes for {DAYS} answers"
        # Everything but the first read grows with the events, so this counts it twice.
        twenty = whole * plans.CALENDAR_MAX_EVENTS / DAYS
        live.observe(
            f"P-LAT1, {DAYS} occurrences answered in {whole:.1f} s; each write, median "
            f"{statistics.median(took):.2f} s and slowest {max(took):.2f} s; "
            f"{plans.CALENDAR_MAX_EVENTS} would take {twenty:.1f} s"
        )
        many.nothing_came(pair_mailbox, title, before)
        assert sends.used == 1, "the guard counted a response"
        # Ten reads, after everything timed or counted.
        async with IntentGraph(client.credential, RequestBudget(DAYS)) as graph:
            query = {"$select": "type"}
            kinds = [(await graph.get(f"/me/events/{day}", query)).get("type") for day in days]
        live.observe(
            f"{DAYS} days answered tentative, one by one: {kinds.count('exception')} read as "
            f"exception and {kinds.count('occurrence')} as occurrence"
        )
        assert twenty * 2 < AT_MOST, f"20 answers would take {twenty:.1f} s: lower the cap"
    finally:
        if invited:
            many.call_off(pair_mailbox, sends, settings.account, title)
        pair_mailbox.run("main", "remove-events", "--marker", title, "--wait", "180")
        if series is not None:
            await live.purge_deleted(client, series)
        pair_mailbox.run("pair", "purge", "--marker", title, *live.EVERYWHERE)
        pair_mailbox.run("main", "purge", "--marker", title, *live.EVERYWHERE, "--folder", "drafts")
    left = await live.events_titled(client, title, live.slot(0), days=DAYS)
    assert not left, f"{len(left)} of the series' days are still on the calendar"
