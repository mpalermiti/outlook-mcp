"""The plan store (contracts §5.5–§5.7, §5.12): bounds, expiry, tombstones and run state.

The store holds what the server proposed and the person may approve: at most 64
plans of 64 KiB, each usable for 15 minutes, in this process's memory only. An act
call claims a plan atomically, and the claim is released in a ``finally`` whatever
happens, so a plan is carried out at most once and a run cut short can be finished.
"""

import asyncio
import threading
from datetime import timedelta

import pytest

from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import plans, receipts, store
from outlook_mcp.intents.store import PlanStore, Replay, item_result
from tests.intent_plan_fakes import ACCOUNT, NOW, clear_item, make, register_kinds

CARRY_OUT = "outlook_carry_out"


class Clock:
    def __init__(self):
        self.now = NOW

    def __call__(self):
        return self.now

    def advance(self, **delta):
        self.now += timedelta(**delta)


@pytest.fixture(autouse=True)
def kinds(monkeypatch):
    register_kinds(monkeypatch)


@pytest.fixture
def clock():
    return Clock()


@pytest.fixture
def plan_store(clock):
    return PlanStore(clock=clock)


def _issue(plan_store, clock, n_items=2, **kw):
    plan = make("clear_time", [clear_item(n=n + 1) for n in range(n_items)], made=clock(), **kw)
    return plan_store.issue(plan)


def _claim(plan_store, preview, **kw):
    kw.setdefault("tool", CARRY_OUT)
    kw.setdefault("summary", preview["says"])
    kw.setdefault("account", ACCOUNT)
    return plan_store.claim(preview["plan_id"], **kw)


def _refused(code, call, *args, **kw):
    with pytest.raises(PlanRefusedError) as refused:
        call(*args, **kw)
    assert refused.value.code == code, str(refused.value)
    return refused.value


def _results(claim, status="done"):
    return [
        item_result(n + 1, plans.item_ref(claim.plan, n), status)
        for n in range(plans.item_count(claim.plan))
    ]


def _finish(claim):
    for index in claim.todo():
        claim.done(index, [receipts.moved(f"AAMkMoved{index}", "AAMkInbox", "AAMkArchive")])
    return claim.finish(_results(claim), None)


# ── Issue ─────────────────────────────────────────────────────────────────


def test_issue_returns_what_was_stored(plan_store, clock):
    plan = make("clear_time", [clear_item()], made=clock())
    preview = plan_store.issue(plan)
    assert preview == plan
    assert list(preview) == list(plan)
    assert preview is not plan


def test_a_changed_preview_changes_nothing_stored(plan_store, clock):
    preview = _issue(plan_store, clock)
    says = list(preview["says"])
    preview["items"].pop()
    preview["says"][0] = "something else"
    claim = _claim(plan_store, {"plan_id": preview["plan_id"], "says": says})
    assert plans.item_count(claim.plan) == 2


def test_a_plan_id_can_be_issued_once(plan_store, clock):
    plan = make("clear_time", [clear_item()], made=clock())
    plan_store.issue(plan)
    with pytest.raises(ValueError):
        plan_store.issue(plan)


def test_a_plan_made_too_long_ago_is_not_stored(plan_store, clock):
    plan = make("clear_time", [clear_item()], made=clock() - timedelta(minutes=15))
    with pytest.raises(ValueError):
        plan_store.issue(plan)


def test_a_blocked_plan_is_not_stored(plan_store, clock):
    from outlook_mcp.config import Config

    plan = make("clear_time", [clear_item()], made=clock())
    preview = plans.review_only(plan, plans.blocked_for(Config(read_only=True), plan))
    assert preview["plan_id"] is None
    with pytest.raises(ValueError):
        plan_store.issue(preview)
    with pytest.raises(ValueError):
        plan_store.issue({**plan, "blocked": preview["blocked"]})
    assert len(plan_store) == 0


def test_an_invalid_plan_is_not_stored(plan_store, clock):
    plan = make("clear_time", [clear_item()], made=clock())
    plan["items"][0]["notify"] = ["Sam Jones"]
    with pytest.raises(ValueError):
        plan_store.issue(plan)
    assert len(plan_store) == 0


# ── §5.5 Bounds ───────────────────────────────────────────────────────────


def test_the_65th_plan_evicts_the_oldest_issued_never_a_running_one(plan_store, clock):
    first = _issue(plan_store, clock)
    clock.advance(seconds=1)
    second = _issue(plan_store, clock)
    claim = _claim(plan_store, first)  # running: never evicted
    for _ in range(62):
        clock.advance(seconds=1)
        _issue(plan_store, clock)
    assert len(plan_store) == 64
    clock.advance(seconds=1)
    _issue(plan_store, clock)
    assert len(plan_store) == 64
    _refused("plan_evicted", _claim, plan_store, second)
    claim.release()
    assert plan_store.state_of(first["plan_id"]) == "issued"


def test_a_store_of_running_partly_and_finished_plans_is_full(clock):
    small = PlanStore(clock=clock, max_entries=3)
    a, b, c = (_issue(small, clock) for _ in range(3))
    held = _claim(small, a)
    partly = _claim(small, b)
    partly.done(0)
    partly.release()
    finished = _claim(small, c)
    _finish(finished)
    finished.release()
    _refused("plan_store_full", _issue, small, clock)
    held.release()  # back to issued: evictable again
    _issue(small, clock)
    _refused("plan_evicted", _claim, small, a)


def test_tombstones_are_capped_at_256_oldest_first(clock):
    small = PlanStore(clock=clock, max_entries=1)
    first = _issue(small, clock)
    for _ in range(257):
        _issue(small, clock)
    assert small.tombstone_count() == 256
    _refused("plan_unknown", _claim, small, first)


def test_tombstones_hold_no_plan_content(plan_store, clock):
    preview = _issue(plan_store, clock)
    clock.advance(minutes=16)
    plan_store.prune()
    tomb = plan_store.tombstone(preview["plan_id"])
    assert set(vars(tomb)) == {
        "plan_id",
        "kind",
        "state",
        "made",
        "finished_at",
        "evicted",
        "until",
    }
    text = repr(tomb)
    assert "Dinner" not in text and ACCOUNT not in text and "AAMkEvent" not in text


# ── §5.7 Expiry and tombstones ────────────────────────────────────────────


def test_a_plan_expires_after_15_minutes(plan_store, clock):
    preview = _issue(plan_store, clock)
    clock.advance(minutes=14, seconds=59)
    _claim(plan_store, preview).release()
    clock.advance(seconds=1)
    refused = _refused("plan_expired", _claim, plan_store, preview)
    assert "17:15 UTC" in str(refused)
    assert "outlook_clear_time" in str(refused)


def test_a_tombstone_lasts_45_minutes_then_the_plan_is_unknown(plan_store, clock):
    preview = _issue(plan_store, clock)
    clock.advance(minutes=15)
    _refused("plan_expired", _claim, plan_store, preview)
    clock.advance(minutes=44, seconds=59)
    _refused("plan_expired", _claim, plan_store, preview)
    clock.advance(seconds=1)
    _refused("plan_unknown", _claim, plan_store, preview)


def test_a_finished_plan_after_expiry_says_finished(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    _finish(claim)
    claim.release()
    clock.advance(minutes=20)
    refused = _refused("plan_finished", _claim, plan_store, preview)
    assert "17:00 UTC" in str(refused)


def test_a_fresh_store_knows_no_plan(plan_store, clock):
    preview = _issue(plan_store, clock)
    _refused("plan_unknown", _claim, PlanStore(clock=clock), preview)


@pytest.mark.parametrize("plan_id", ["", "x", None, 7, "x" * 22 + "\n", "A" * 23])
def test_a_malformed_plan_id_is_unknown(plan_store, plan_id):
    _refused(
        "plan_unknown",
        plan_store.claim,
        plan_id,
        tool=CARRY_OUT,
        summary=["x"],
        account=ACCOUNT,
    )


def test_pruning_happens_on_every_access(plan_store, clock):
    _issue(plan_store, clock)
    clock.advance(minutes=15)
    assert len(plan_store) == 0


# ── §5.6 Run states ───────────────────────────────────────────────────────


def test_issued_is_claimed_and_a_second_call_is_refused(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    assert plan_store.state_of(preview["plan_id"]) == "running"
    _refused("plan_running", _claim, plan_store, preview)
    claim.release()
    assert plan_store.state_of(preview["plan_id"]) == "issued"


def test_two_threads_claim_at_once_and_exactly_one_wins(plan_store, clock):
    preview = _issue(plan_store, clock)
    barrier = threading.Barrier(8)
    outcomes = []

    def race():
        barrier.wait()
        try:
            outcomes.append(_claim(plan_store, preview))
        except PlanRefusedError as refused:
            outcomes.append(refused.code)

    threads = [threading.Thread(target=race) for _ in range(8)]
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join()
    assert outcomes.count("plan_running") == 7
    assert sum(isinstance(o, store.Claim) for o in outcomes) == 1


@pytest.mark.asyncio
async def test_concurrent_act_calls_on_one_loop_are_refused(plan_store, clock):
    preview = _issue(plan_store, clock)

    async def act():
        claim = _claim(plan_store, preview)
        try:
            await asyncio.sleep(0.01)
            return _finish(claim)
        finally:
            claim.release()

    results = await asyncio.gather(act(), act(), return_exceptions=True)
    assert sorted(type(r).__name__ for r in results) == ["PlanRefusedError", "str"]


def test_a_refusal_before_any_write_leaves_the_plan_issued(plan_store, clock):
    preview = _issue(plan_store, clock)
    with pytest.raises(RuntimeError), _claim(plan_store, preview):
        raise RuntimeError("permission refused before any Graph call")
    assert plan_store.state_of(preview["plan_id"]) == "issued"


def test_a_cancelled_run_after_a_write_is_partly(plan_store, clock):
    preview = _issue(plan_store, clock)
    with pytest.raises(asyncio.CancelledError), _claim(plan_store, preview) as claim:
        claim.done(0, [receipts.moved("AAMkMoved0", "AAMkInbox", "AAMkArchive")])
        raise asyncio.CancelledError
    assert plan_store.state_of(preview["plan_id"]) == "partly"


def test_partly_runs_again_on_what_is_not_done(plan_store, clock):
    preview = _issue(plan_store, clock, n_items=3)
    first = _claim(plan_store, preview)
    assert first.todo() == [0, 1, 2]
    first.done(0, [receipts.moved("AAMkMoved0", "AAMkInbox", "AAMkArchive")])
    first.start(1)  # a call that can email someone, cut off mid-flight
    first.release()
    second = _claim(plan_store, preview)
    assert second.todo() == [2]
    assert second.earlier() == {0: "already_done", 1: "unknown_outcome"}
    second.done(2, [receipts.moved("AAMkMoved2", "AAMkInbox", "AAMkArchive")])
    assert [op["id"] for op in second.ops()] == ["AAMkMoved0", "AAMkMoved2"]


def test_an_in_flight_item_is_never_resent(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    claim.start(0)
    claim.release()
    again = _claim(plan_store, preview)
    assert 0 not in again.todo()
    with pytest.raises(ValueError):
        again.start(0)


def test_a_definite_failure_can_be_tried_again(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    claim.start(0)
    claim.failed(0)
    claim.release()
    assert 0 in _claim(plan_store, preview).todo()


def test_finished_with_the_same_summary_replays_without_acting(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    assert _finish(claim) == "carried_out"
    claim.release()
    replay = _claim(plan_store, preview)
    assert isinstance(replay, Replay)
    assert replay.outcome == "carried_out"
    assert replay.items == [
        item_result(n + 1, plans.item_ref(preview, n), "done")
        for n in range(plans.item_count(preview))
    ]
    assert replay.receipts is None
    assert plan_store.state_of(preview["plan_id"]) == "finished"


def test_finished_with_another_summary_is_refused(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    _finish(claim)
    claim.release()
    _refused("plan_finished", _claim, plan_store, preview, summary=["clear_time: 9 item(s)"])


def test_the_replayed_receipt_is_the_stored_one(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    for index in claim.todo():
        claim.done(index, [receipts.moved(f"AAMkMoved{index}", "AAMkInbox", "AAMkArchive")])
    made = receipts.build_receipts(
        from_tool=CARRY_OUT,
        run=preview["plan_id"],
        made=clock(),
        account=ACCOUNT,
        id_family="immutable",
        ops=claim.ops(),
    )
    claim.finish(_results(claim), made)
    claim.release()
    replay = _claim(plan_store, preview)
    assert replay.receipts == made
    replay.receipts[0]["ops"].clear()
    assert _claim(plan_store, preview).receipts == made


def test_a_run_with_failures_is_partly_and_reruns_them(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    claim.done(0)
    claim.start(1)
    claim.failed(1)
    results = [item_result(1, "AAMkEvent1", "done"), item_result(2, "AAMkEvent2", "failed")]
    assert claim.finish(results, None) == "partly_carried_out"
    claim.release()
    assert plan_store.state_of(preview["plan_id"]) == "partly"
    assert _claim(plan_store, preview).todo() == [1]


def test_a_run_past_the_deadline_leaves_partly(plan_store, clock):
    preview = _issue(plan_store, clock, n_items=3)
    ticks = [0.0]
    deadline = plans.ActDeadline(clock=lambda: ticks[0])
    claim = _claim(plan_store, preview)
    results = []
    for index in claim.todo():
        if not deadline.may_start():
            results.append(
                item_result(index + 1, plans.item_ref(claim.plan, index), "not_attempted")
            )
            continue
        claim.done(index)
        results.append(item_result(index + 1, plans.item_ref(claim.plan, index), "done"))
        ticks[0] += 30
    assert claim.finish(results, None) == "partly_carried_out"
    claim.release()
    assert plan_store.state_of(preview["plan_id"]) == "partly"
    assert _claim(plan_store, preview).todo() == [2]


def test_skip_only_removes(plan_store, clock):
    preview = _issue(plan_store, clock, n_items=3)
    claim = _claim(plan_store, preview, skip=[2])
    assert claim.todo() == [0, 2]
    assert claim.skip == frozenset({1})
    with pytest.raises(ValueError):
        claim.start(1)


def test_a_bad_skip_is_refused_before_the_claim(plan_store, clock):
    preview = _issue(plan_store, clock)
    with pytest.raises(ValueError):
        _claim(plan_store, preview, skip=[3])
    assert plan_store.state_of(preview["plan_id"]) == "issued"


def test_a_released_claim_can_do_nothing_more(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    claim.release()
    claim.release()  # idempotent
    for call in (lambda: claim.done(0), lambda: claim.start(0), lambda: claim.finish([], None)):
        with pytest.raises(RuntimeError):
            call()


def test_finish_needs_one_result_per_item(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    with pytest.raises(ValueError):
        claim.finish([item_result(1, "AAMkEvent1", "done")], None)


def test_an_op_is_checked_before_it_is_recorded(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    with pytest.raises(ValueError):
        claim.done(0, [{"op": "moved", "kind": "message", "id": "Sam Jones"}])


def test_needs_are_computed_at_claim_time(plan_store, clock, monkeypatch):
    preview = _issue(plan_store, clock)
    sentinel = [{"category": "todo_write", "doing": None, "emails": False}]
    monkeypatch.setattr(plans, "needs", lambda plan: sentinel)
    assert _claim(plan_store, preview).needs == sentinel


def test_the_account_must_be_the_current_sign_in(plan_store, clock):
    preview = _issue(plan_store, clock)
    _refused("plan_account", _claim, plan_store, preview, account="someone@example.com")
    _refused("plan_account", _claim, plan_store, preview, account="")
    claim = _claim(plan_store, preview, account=" OWNER@example.com ")
    claim.release()


# ── Item results (§5.10) ──────────────────────────────────────────────────


def test_item_results_are_closed_and_sanitized():
    result = item_result(2, "AAMkEvent2", "failed", code="ErrorX", message="bad\nthing\x1b[0m")
    assert result == {
        "index": 2,
        "ref": "AAMkEvent2",
        "status": "failed",
        "code": "ErrorX",
        "message": "bad thing",
    }
    with pytest.raises(ValueError):
        item_result(1, "AAMkEvent1", "probably_fine")
    with pytest.raises(ValueError):
        item_result(0, "AAMkEvent1", "done")
    with pytest.raises(ValueError):
        item_result(1, "Sam Jones", "done")


def test_outcome_of_results():
    done = item_result(1, "AAMkE1", "done")
    assert store.outcome_of([done, item_result(2, "AAMkE2", "gone")]) == "carried_out"
    assert store.outcome_of([done, item_result(2, "AAMkE2", "skipped_by_request")]) == (
        "carried_out"
    )
    for status in ("failed", "not_attempted", "unknown_outcome"):
        assert store.outcome_of([done, item_result(2, "AAMkE2", status)]) == ("partly_carried_out")


def test_finish_checks_each_result(plan_store, clock):
    preview = _issue(plan_store, clock)
    claim = _claim(plan_store, preview)
    done = item_result(1, "AAMkEvent1", "done")
    for bad in (
        [done, done],
        [done, {**item_result(2, "AAMkEvent2", "done"), "status": "fine"}],
        [done, {"index": 2, "status": "done"}],
    ):
        with pytest.raises(ValueError):
            claim.finish(bad, None)
