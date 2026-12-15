"""A carry-out that reaches its request ceiling (contracts §1.8, §5.10).

Each plan is cut short at every request it makes: while it is checked, at an item's read,
at the look at its calendar, at its write, and at whatever is read after one. Wherever that
falls, every item has its result. What went out is ``done``, and the rest is
``not_attempted``: never "may have gone out", since a request is counted before it leaves.
The next call does the rest, and nothing goes out twice.
"""

from __future__ import annotations

import json

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import (
    act,
    answer_invites,
    change_meeting,
    clear_time,
    ids,
    plans,
    schedule,
    store,
    tidy,
    transport,
)
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.undo import plan_undo
from tests.intent_fakes import error, letter
from tests.intent_schedule_fakes import HOST, ManyBox, MeetingBox
from tests.intent_tidy_fakes import ACCOUNT, NOW, ZONE, TidyMailbox, message

pytestmark = pytest.mark.asyncio

ROUTES = {plans.MAILBOX: "outlook_carry_out", plans.FAR_REACHING: "outlook_carry_out_far_reaching"}
CONFIG = Config(timezone=ZONE, mailbox_settings_write=True)
COMMON = {
    "config": CONFIG,
    "signed_in": ACCOUNT,
    "loaded_tools": frozenset({*plans.PLAN_TOOLS.values(), *ROUTES.values()}),
    "now": NOW,
}
DAY = 24 * 60
PEOPLE = ("sam@example.org", "kim@example.org", "lee@example.org")
RAN_OUT = ("not_attempted", "out_of_requests")


def open_box(monkeypatch, mailbox):
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph, mailbox.client = fake, fake.graph_client()
    return mailbox


def with_calendar(monkeypatch, kind):
    mailbox = kind()
    mailbox.sent = [letter([HOST, *PEOPLE], sender=ACCOUNT)]
    return open_box(monkeypatch, mailbox)


@pytest.fixture
def box(monkeypatch):
    return with_calendar(monkeypatch, ManyBox)


@pytest.fixture
def plan_store():
    return store.PlanStore(clock=lambda: NOW)


async def carry(box, plan_store, env, skip=None) -> dict:
    return await act.carry_out(
        box.client,
        tool=ROUTES[env["plan"]["route"]],
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=skip,
        config=CONFIG,
        account=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
    )


def writes(box) -> list[tuple[str, str]]:
    return [(w.method, w.path) for w in box.graph.operations if w.method != "GET"]


def planned_items(plan_store, env) -> list[dict]:
    return json.loads(plan_store._entries[env["plan_id"]].blob)["items"]


def statuses(done) -> list[tuple[str, str | None]]:
    return [(row["status"], row["code"]) for row in done["items"]]


# ── The plans ─────────────────────────────────────────────────────────────


async def cancelled(box, plan_store) -> dict:
    """Three of the user's own meetings, each with someone to tell."""
    for n, person in enumerate(PEOPLE, 1):
        box.event(n, start=DAY + 60 * n, attendees=(person,))
    return await clear_time.plan_clear(
        box.client, window="2026-12-04", how="cancel", plan_store=plan_store, **COMMON
    )


async def moved(box, plan_store) -> dict:
    for n, person in enumerate(PEOPLE, 1):
        box.event(n, start=DAY + 60 * n, attendees=(person,))
    return await clear_time.plan_clear(
        box.client,
        window="2026-12-04",
        how="move",
        move_to="2026-12-07/2026-12-12",
        plan_store=plan_store,
        **COMMON,
    )


async def answered(box, plan_store) -> dict:
    """An invitation, a series, and an invitation."""
    box.invitation(1, start=60)
    box.series(10, host=HOST, first=120)
    box.invitation(3, start=300)
    return await answer_invites.plan_answers(
        box.client, answer="accept", all_known=True, plan_store=plan_store, **COMMON
    )


async def changed(box, plan_store) -> dict:
    box.event(1, start=DAY, attendees=PEOPLE)
    return await change_meeting.plan_change(
        box.client,
        meeting="AAMkEvent001",
        do="update",
        start="2026-12-04T15:00",
        plan_store=plan_store,
        **COMMON,
    )


async def scheduled(box, plan_store, start="2026-12-04T15:00") -> dict:
    return await schedule.plan_schedule(
        box.client,
        title="Lunch",
        start=start,
        length="1h",
        people=[PEOPLE[0]],
        key="lunch",
        plan_store=plan_store,
        **COMMON,
    )


async def rescheduled(box, plan_store) -> dict:
    await carry(box, plan_store, await scheduled(box, plan_store))
    return await scheduled(box, plan_store, start="2026-12-04T17:00")


async def undone(box, plan_store) -> dict:
    """Three of the user's own events, moved by clear_time and put back."""
    for n in (1, 2, 3):
        box.event(n, start=DAY + 60 * n)
    env = await clear_time.plan_clear(
        box.client,
        window="2026-12-04",
        how="move",
        move_to="2026-12-07/2026-12-12",
        plan_store=plan_store,
        **COMMON,
    )
    done = await carry(box, plan_store, env)
    return await plan_undo(box.client, receipt=done["receipt"], plan_store=plan_store, **COMMON)


# Each plan, whether batches confirm the id family, and all the requests carrying it out
# takes: a call is cut short at each of them.
PLANS = {
    "cancel": (cancelled, True, 13),
    "cancel, ids not confirmed": (cancelled, False, 19),
    "move": (moved, True, 14),
    "answer, one a series": (answered, True, 15),
    "change_meeting": (changed, True, 3),
    "schedule": (scheduled, True, 2),
    "schedule, a change": (rescheduled, True, 3),
    "undo": (undone, True, 9),
}


def at_every_request():
    for name, (make, confirmed, total) in PLANS.items():
        for limit in range(total + 1):
            yield pytest.param(make, confirmed, total, limit, id=f"{name}-{limit}")


@pytest.mark.parametrize(("make", "confirmed", "total", "limit"), at_every_request())
async def test_a_call_cut_short_says_what_it_did_and_the_next_does_the_rest(
    plan_store, monkeypatch, make, confirmed, total, limit
):
    one_event = make in (changed, scheduled, rescheduled)
    box = with_calendar(monkeypatch, MeetingBox if one_event else ManyBox)
    box.graph.batch_preference_applied = confirmed
    env = await make(box, plan_store)
    box.told.clear()
    earlier = len(writes(box))
    ceiling = plans.act_ceiling
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: limit)
    done = await carry(box, plan_store, env)
    went_out = writes(box)[earlier:]
    count = len(done["items"])
    assert sorted(statuses(done)) == sorted(
        [("done", None)] * len(went_out) + [RAN_OUT] * (count - len(went_out))
    )
    assert done["graph_requests"] <= limit
    assert store.IN_FLIGHT not in plan_store._entries[env["plan_id"]].units
    emailed = sum(bool(item.get("notify")) for item in planned_items(plan_store, env))
    if make is scheduled:  # the fake doesn't list who a new event invites
        emailed = 0
    assert len(box.told) == (len(went_out) if emailed else 0)
    if limit == total:
        assert (len(went_out), done["graph_requests"]) == (count, total)
        return
    assert (done["outcome"], len(went_out) < count) == ("partly_carried_out", True)

    monkeypatch.setattr(plans, "act_ceiling", ceiling)
    again = await carry(box, plan_store, env)
    assert again["outcome"] == "carried_out"
    assert {row["status"] for row in again["items"]} <= {"done", "already_done"}
    assert len(writes(box)) - earlier == len(set(writes(box)[earlier:])) == count
    assert len(box.told) == emailed


async def test_one_that_may_have_gone_out_before_still_says_so(box, plan_store, monkeypatch):
    """The first call's second cancellation got no answer; the next call runs out while it
    checks the plan. That one may have gone out, and is never sent again; nor does it say
    so of the third."""
    env = await cancelled(box, plan_store)
    box.fail["POST", "/me/events/AAMkEvent002/cancel"] = error(503, "lost")
    ceiling = plans.act_ceiling
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: 10)
    first = await carry(box, plan_store, env)
    assert [row["status"] for row in first["items"]] == ["done", "unknown_outcome", RAN_OUT[0]]
    box.fail.clear()
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: 1)
    second = await carry(box, plan_store, env)
    assert [row["status"] for row in second["items"]] == [
        "already_done",
        "unknown_outcome",
        RAN_OUT[0],
    ]
    assert "any emails it sends" in second["items"][1]["message"]
    assert "nothing was sent" in second["items"][2]["message"]
    monkeypatch.setattr(plans, "act_ceiling", ceiling)
    await carry(box, plan_store, env)
    assert [path.split("/")[3][-1] for _, path in writes(box)] == ["1", "2", "3"]


async def test_one_that_failed_keeps_its_reason_when_a_later_one_runs_out(
    box, plan_store, monkeypatch
):
    env = await cancelled(box, plan_store)
    box.fail["POST", "/me/events/AAMkEvent001/cancel"] = error(400, "ErrorRefused")
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: 10)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("failed", "ErrorRefused"), ("done", None), RAN_OUT]


async def test_what_the_person_left_out_stays_left_out(box, plan_store, monkeypatch):
    env = await cancelled(box, plan_store)
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: 1)
    done = await carry(box, plan_store, env, skip=[2])
    assert statuses(done) == [RAN_OUT, ("skipped_by_request", None), RAN_OUT]
    # The next call doesn't repeat ``skip``, though nothing had gone out yet.
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: 100)
    done = await carry(box, plan_store, env)
    assert [row["status"] for row in done["items"]] == ["done", "skipped_by_request", "done"]
    assert len(writes(box)) == 2


async def test_an_undo_leaves_one_out_and_finishes_after_the_deadline(box, plan_store, monkeypatch):
    """An event the person left out, or one already put back, isn't read again, and that
    once refused the rest."""
    env = await undone(box, plan_store)
    before = len(writes(box))
    with monkeypatch.context() as slow:
        slow.setattr(plans.ActDeadline, "may_start", lambda self: len(writes(box)) == before)
        done = await carry(box, plan_store, env, skip=[1])
    left = ("not_attempted", "deadline")
    assert statuses(done) == [("skipped_by_request", None), ("done", None), left]
    done = await carry(box, plan_store, env)
    assert [row["status"] for row in done["items"]] == [
        "skipped_by_request",
        "already_done",
        "done",
    ]
    assert len(writes(box)) == before + 2


# ── Through the real ceilings ─────────────────────────────────────────────


@pytest.mark.parametrize(("meetings", "around", "confirmed"), [(17, 210, True), (20, 110, False)])
async def test_a_very_full_calendar_is_cleared_in_more_than_one_call(
    box, plan_store, meetings, around, confirmed
):
    """Each look for an event reads every page of two days, past what the ceiling allows
    for: the write that met it was once reported as one that may have gone out."""
    box.graph.batch_preference_applied = confirmed
    for n in range(1, meetings + 1):
        box.event(n, start=DAY + 15 * n, minutes=10, attendees=(f"p{n}@example.org",))
    for n in range(around):
        box.event(500 + n, start=DAY / 2 + n, minutes=1, show_as="free")
    env = await clear_time.plan_clear(
        box.client, window="2026-12-04", how="cancel", plan_store=plan_store, **COMMON
    )
    done = await carry(box, plan_store, env)
    assert statuses(done).count(("done", None)) == len(box.told) == len(writes(box))
    assert set(statuses(done)) <= {("done", None), RAN_OUT}
    assert RAN_OUT in statuses(done) and box.told
    done = await carry(box, plan_store, env)
    assert done["outcome"] == "carried_out"
    assert len(box.told) == len(set(writes(box))) == len(writes(box)) == meetings


async def test_a_meeting_changed_on_a_very_full_calendar_is_never_called_sent(box, plan_store):
    """change_meeting's ceiling is 6, and here the write would be the seventh."""
    box.event(1, start=DAY, attendees=PEOPLE)
    for n in range(410):
        box.event(500 + n, start=DAY / 2 + n, minutes=1, show_as="free")
    env = await change_meeting.plan_change(
        box.client, meeting="AAMkEvent001", do="cancel", plan_store=plan_store, **COMMON
    )
    done = await carry(box, plan_store, env)
    assert (statuses(done), writes(box), box.told) == ([RAN_OUT], [], [])
    assert store.IN_FLIGHT not in plan_store._entries[env["plan_id"]].units


# ── tidy: messages in one batch, then a rule ──────────────────────────────

TIDY_TOTAL = 13


async def tidied(monkeypatch, plan_store, lasting="rule") -> tuple[TidyMailbox, dict]:
    box = open_box(monkeypatch, TidyMailbox())
    box.messages = [message(n) for n in range(3)]
    return box, await tidy.plan_tidy(
        box.client,
        action="archive",
        sender=["news@example.com"],
        from_now_on=lasting,
        zone=ZONE,
        plan_store=plan_store,
        **COMMON,
    )


async def test_tidy_s_message_that_left_keeps_its_reason_when_the_rule_runs_out(
    monkeypatch, plan_store
):
    """Two messages moved, and no request left to list the rules with."""
    box, env = await tidied(monkeypatch, plan_store)
    del box.messages[0]
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: TIDY_TOTAL - 3)
    done = await carry(box, plan_store, env)
    assert sorted(statuses(done)[:3]) == [("done", None)] * 2 + [("gone", "not_in_folder")]
    assert statuses(done)[3] == RAN_OUT


@pytest.mark.parametrize(("lasting", "total"), [("rule", TIDY_TOTAL), ("other", TIDY_TOTAL - 1)])
async def test_one_whose_answer_was_lost_may_have_gone_out_with_no_request_to_look(
    monkeypatch, plan_store, lasting, total
):
    """The read after a write: the last request was the write itself, and it did leave."""
    box, env = await tidied(monkeypatch, plan_store, lasting)
    box.rule_post = box.override_write = error(503, "ServiceUnavailable")
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: total)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None)] * 3 + [("unknown_outcome", "ServiceUnavailable")]
    assert done["graph_requests"] == total and len(writes(box)) == 4


@pytest.mark.parametrize("limit", range(TIDY_TOTAL + 1))
async def test_tidy_cut_short_moves_each_message_once_and_then_makes_the_rule(
    monkeypatch, plan_store, limit
):
    box, env = await tidied(monkeypatch, plan_store)
    ceiling = plans.act_ceiling
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: limit)
    done = await carry(box, plan_store, env)
    assert statuses(done).count(("done", None)) == len(writes(box))
    assert {row["status"] for row in done["items"]} <= {"done", "not_attempted"}
    assert store.IN_FLIGHT not in plan_store._entries[env["plan_id"]].units
    if limit == TIDY_TOTAL:
        assert (done["outcome"], done["graph_requests"]) == ("carried_out", TIDY_TOTAL)
        return
    assert done["outcome"] == "partly_carried_out"
    monkeypatch.setattr(plans, "act_ceiling", ceiling)
    again = await carry(box, plan_store, env)
    assert again["outcome"] == "carried_out"
    assert len(writes(box)) == len(set(writes(box))) == 4


async def test_a_call_that_wrote_nothing_is_not_said_to_have_done_part(
    box, plan_store, monkeypatch
):
    """It ran out while it checked the plan, or at the first write. Refused later for
    something else, the plan is not called partly carried out."""
    env = await cancelled(box, plan_store)
    for limit in (1, 6):
        monkeypatch.setattr(plans, "act_ceiling", lambda plan, limit=limit: limit)
        assert statuses(await carry(box, plan_store, env)) == [RAN_OUT] * 3
    box.events["AAMkEvent001"]["subject"] = "Renamed"
    monkeypatch.setattr(plans, "act_ceiling", lambda plan: 100)
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert "earlier call" not in str(refused.value)
    assert writes(box) == []
