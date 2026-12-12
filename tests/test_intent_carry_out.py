"""``outlook_carry_out`` (contracts §5.10, §5.11, §5.12, §6.1, §9.1): the act tool.

Every refusal path, each asserting that nothing was written and the plan was left as
it was: a forged, unknown or altered plan, the wrong act tool, a summary that differs
by anything, a route made stricter, an expired plan, a rerun, a partly run plan, a
skip off by one, read-only, a withheld category and another sign-in. Then what a run
does: one membership listing, writes in batches of 20, results per item, and a sealed
receipt of every run.
"""

from __future__ import annotations

import asyncio
import json
from datetime import timedelta

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import (
    AuthRequiredError,
    PermissionDeniedError,
    PlanRefusedError,
    ReadOnlyError,
)
from outlook_mcp.intents import act, ids, plans, receipts, store, tidy, transport
from outlook_mcp.intents.ids import IdFamily
from tests.intent_tidy_fakes import (
    ACCOUNT,
    ARCHIVE,
    DELETED,
    INBOX,
    NOW,
    RECEIPTS,
    ZONE,
    TidyMailbox,
    message,
)

CARRY_OUT = "outlook_carry_out"
FAR = "outlook_carry_out_far_reaching"
ALL = frozenset({"outlook_tidy", CARRY_OUT})


class Clock:
    def __init__(self):
        self.now = NOW

    def __call__(self):
        return self.now


class Deadline:
    """An ``ActDeadline`` that allows ``batches`` batches, then no more."""

    def __init__(self, batches: int):
        self.left = batches

    def may_start(self) -> bool:
        self.left -= 1
        return self.left >= 0


@pytest.fixture
def box(monkeypatch):
    mailbox = TidyMailbox()
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake
    return mailbox


@pytest.fixture
def clock():
    return Clock()


@pytest.fixture
def plan_store(clock):
    return store.PlanStore(clock=clock)


async def make_plan(box, plan_store, n=3, config=None, **kwargs):
    if not box.messages:
        box.messages = [message(i) for i in range(n)]
    kwargs.setdefault("action", "archive")
    env = await tidy.plan_tidy(
        box.graph.graph_client(),
        config=config or Config(),
        zone=ZONE,
        signed_in=ACCOUNT,
        loaded_tools=ALL,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )
    assert env["outcome"] == "planned", env["outcome"]
    box.graph.seen.clear()
    return env


_SAYS = object()


async def run(box, plan_store, env, *, summary=_SAYS, config=None, account=ACCOUNT, **kwargs):
    return await act.carry_out(
        box.graph.graph_client(),
        tool=kwargs.pop("tool", CARRY_OUT),
        summary=env["plan"]["says"] if summary is _SAYS else summary,
        plan_id=kwargs.pop("plan_id", env["plan_id"]),
        skip=kwargs.pop("skip", None),
        config=config or Config(),
        account=account,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )


def writes(box) -> list:
    return [s for s in box.graph.operations if s.method != "GET"]


def requests(box) -> int:
    return box.graph.counted


def in_folder(box, folder) -> set[str]:
    return {m["id"] for m in box.in_folder(folder)}


# ── A run ─────────────────────────────────────────────────────────────────


async def test_an_archive_moves_every_message_and_returns_a_sealed_receipt(box, plan_store):
    env = await make_plan(box, plan_store)
    result = await run(box, plan_store, env)
    assert result["tool"] == CARRY_OUT and result["outcome"] == "carried_out"
    assert [i["status"] for i in result["items"]] == ["done"] * 3
    assert [i["index"] for i in result["items"]] == [1, 2, 3]
    assert in_folder(box, ARCHIVE) == {"AAMkMsg000", "AAMkMsg001", "AAMkMsg002"}
    # One membership listing, then one batch of three moves.
    (listing,) = [s for s in box.graph.operations if s.path.endswith("/messages")]
    assert listing.path == f"/me/mailFolders/{INBOX}/messages"
    assert listing.params["$select"] == "id,isRead,categories,flag"
    assert listing.params["$top"] == "1000"
    assert listing.params["$filter"].startswith("receivedDateTime ge 2026-11-03T")
    assert {(s.method, s.body["destinationId"]) for s in writes(box)} == {("POST", ARCHIVE)}
    assert all(s.in_batch for s in writes(box))
    # The listing, the target read again (5 well-known ids, the folder), three moves.
    assert result["graph_requests"] == 1 + 6 + 3
    verified = receipts.validate_receipt(result["receipt"], account=ACCOUNT)
    ops = receipts.expand(verified)
    assert [(op["op"], op["from"], op["to"]) for op in ops] == [("moved", INBOX, ARCHIVE)] * 3
    assert result["receipt"]["run"] == env["plan_id"]
    assert plan_store.state_of(env["plan_id"]) == "finished"


@pytest.mark.parametrize(
    ("action", "to", "row", "body", "op"),
    [
        ("delete", None, {}, {"destinationId": DELETED}, "deleted"),
        ("move", "Inbox/Receipts", {}, {"destinationId": RECEIPTS}, "moved"),
        ("mark_read", None, {"read": False}, {"isRead": True}, "read_state"),
        ("mark_unread", None, {"read": True}, {"isRead": False}, "read_state"),
        (
            "categorize",
            "Receipts",
            {"categories": ["Blue"]},
            {"categories": ["Blue", "Receipts"]},
            "categories",
        ),
        ("flag", None, {}, {"flag": {"flagStatus": "flagged"}}, "flag"),
        (
            "unflag",
            None,
            {"flag": {"flagStatus": "flagged", "dueDateTime": None}},
            {"flag": {"flagStatus": "notFlagged"}},
            "flag",
        ),
    ],
)
async def test_each_action_sends_one_write_per_message(box, plan_store, action, to, row, body, op):
    box.messages = [message(i, **row) for i in range(2)]
    env = await make_plan(box, plan_store, action=action, to=to)
    result = await run(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert [s.body for s in writes(box)] == [body, body]
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert [o["op"] for o in ops] == [op, op]
    if op == "read_state":
        assert ops[0]["was"] is (action == "mark_unread")
    if op == "categories":
        assert ops[0]["was"] == ["Blue"] and ops[0]["set"] == ["Blue", "Receipts"]
    if action == "unflag":
        assert ops[0]["was"]["status"] == "flagged" and ops[0]["set"]["status"] == "notFlagged"


async def test_a_message_refiled_since_the_plan_is_gone_and_untouched(box, plan_store):
    env = await make_plan(box, plan_store)
    box.by_id("AAMkMsg001")["parentFolderId"] = RECEIPTS
    result = await run(box, plan_store, env)
    statuses = [i["status"] for i in result["items"]]
    assert statuses == ["done", "gone", "done"]
    assert result["items"][1]["code"] == "not_in_folder"
    assert "AAMkMsg001" not in {s.path.split("/")[3] for s in writes(box)}
    assert box.by_id("AAMkMsg001")["parentFolderId"] == RECEIPTS
    assert result["outcome"] == "carried_out"


async def test_a_message_already_so_is_not_written(box, plan_store):
    box.messages = [message(i, categories=["Receipts"] if i == 0 else []) for i in range(2)]
    env = await make_plan(box, plan_store, action="categorize", to="receipts")
    result = await run(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["already_so", "done"]
    assert len(writes(box)) == 1


async def test_a_flag_whose_date_cant_be_read_is_not_written(box, plan_store):
    box.messages = [
        message(0, flag={"flagStatus": "flagged", "dueDateTime": {"dateTime": "soon"}}),
        message(1, flag={"flagStatus": "flagged"}),
    ]
    env = await make_plan(box, plan_store, action="unflag")
    result = await run(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["failed", "done"]
    assert result["items"][0]["code"] == "unrecordable"
    assert len(writes(box)) == 1


async def test_writes_go_in_batches_of_twenty(box, plan_store):
    env = await make_plan(box, plan_store, n=45)
    result = await run(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    envelopes = [s for s in box.graph.seen if s.path == "/$batch" and not s.in_batch]
    writes_ = [e for e in envelopes if e.body["requests"][0]["method"] == "POST"]
    assert [len(e.body["requests"]) for e in writes_] == [20, 20, 5]
    assert result["graph_requests"] == 1 + 6 + 45


# ── Refusals: nothing written, the plan left as it was ────────────────────


async def _refused(box, plan_store, env, code, **kwargs):
    with pytest.raises(PlanRefusedError) as refused:
        await run(box, plan_store, env, **kwargs)
    assert refused.value.code == code
    assert writes(box) == []
    return refused.value


async def test_a_plan_id_never_issued_is_unknown(box, plan_store):
    env = await make_plan(box, plan_store)
    for forged in (plans.new_plan_id(), env["plan_id"][:-1] + "x", "not-a-plan-id", None, 7):
        await _refused(box, plan_store, env, "plan_unknown", plan_id=forged)
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_an_altered_stored_plan_fails_its_seal_and_is_discarded(box, plan_store):
    env = await make_plan(box, plan_store)
    entry = plan_store._entries[env["plan_id"]]
    stored = json.loads(entry.blob)
    stored["target"]["folder_id"] = RECEIPTS
    entry.blob = json.dumps(stored, ensure_ascii=False, separators=(",", ":")).encode()
    await _refused(box, plan_store, env, "plan_integrity")
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) is None


async def test_a_far_reaching_plan_is_refused_as_the_wrong_tool(box, plan_store):
    # The tidy tool never stores one (it needs a later version); put one in directly.
    box.messages = [message(0, sender="n@example.com")]
    env = await tidy.plan_tidy(
        box.graph.graph_client(),
        action="mark_read",
        sender=["n@example.com"],
        from_now_on="rule",
        config=Config(),
        zone=ZONE,
        signed_in=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
    )
    shown = env["plan"]
    rebuilt = {k: v for k, v in shown.items() if k != "blocked"}
    rebuilt["says"] = shown["says"][1:]
    rebuilt["plan_id"] = plans.new_plan_id()
    rebuilt["from_now_on"]["rule"]["name"] = tidy.rule_name(rebuilt)
    rebuilt["ids"] = ["AAMkMsg000"]
    plan_store.issue(rebuilt)
    box.graph.seen.clear()
    refused = await _refused(
        box,
        plan_store,
        {"plan": rebuilt, "plan_id": rebuilt["plan_id"]},
        "plan_wrong_tool",
    )
    assert FAR in str(refused)
    assert requests(box) == 0
    assert plan_store.state_of(rebuilt["plan_id"]) == "issued"


async def test_the_far_tool_is_not_one_this_version_has(box, plan_store):
    env = await make_plan(box, plan_store)
    with pytest.raises(ValueError, match="not an act tool"):
        await run(box, plan_store, env, tool=FAR)
    assert requests(box) == 0


@pytest.mark.parametrize(
    "change",
    [
        lambda lines: [lines[0] + " "] + lines[1:],
        lambda lines: [lines[0].replace("3", "4")] + lines[1:],
        lambda lines: lines[:-1],
        lambda lines: [*lines, "Nothing else"],
        lambda lines: list(reversed(lines)),
        lambda lines: [lines[0].upper()] + lines[1:],
        lambda lines: [lines[0].replace("«", "")] + lines[1:],
        lambda lines: [lines[0].replace("A", "А", 1)] + lines[1:],
        lambda lines: [lines[0] + "​"] + lines[1:],
        lambda lines: "\n".join(lines),
        lambda lines: [],
        lambda lines: None,
    ],
)
async def test_a_summary_that_differs_in_anything_is_refused_before_any_request(
    box, plan_store, change
):
    env = await make_plan(box, plan_store)
    await _refused(
        box, plan_store, env, "plan_summary_mismatch", summary=change(list(env["plan"]["says"]))
    )
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"
    # The real summary still works afterwards.
    assert (await run(box, plan_store, env))["outcome"] == "carried_out"


async def test_a_stricter_route_from_live_state_refuses_before_any_write(
    box, plan_store, monkeypatch
):
    env = await make_plan(box, plan_store)

    def stricter(plan, tool, live):
        raise PlanRefusedError("plan_changed", changes="an item now reaches someone")

    monkeypatch.setattr(plans, "check_live_route", stricter)
    await _refused(box, plan_store, env, "plan_changed")
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_a_need_that_reaches_people_is_refused_even_past_the_route_check(
    box, plan_store, monkeypatch
):
    # Defence in depth: should the route check ever let one through, the gate refuses
    # a mailbox-route plan that needs mail_send, mail_rules or a setting.
    env = await make_plan(box, plan_store)
    for extra in (
        {"category": "mail_send", "doing": "x", "emails": True},
        {"category": "mail_rules", "doing": None, "emails": False},
    ):
        real = plans.needs
        monkeypatch.setattr(plans, "needs", lambda plan, extra=extra: [*real(plan), extra])
        await _refused(box, plan_store, env, "plan_wrong_tool")
        monkeypatch.setattr(plans, "needs", real)
    monkeypatch.setattr(plans, "needs_settings", lambda plan: ["mailbox_settings_write"])
    await _refused(box, plan_store, env, "plan_wrong_tool")
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_an_expired_plan_is_refused(box, plan_store, clock):
    env = await make_plan(box, plan_store)
    clock.now = NOW + timedelta(minutes=15)
    await _refused(box, plan_store, env, "plan_expired")
    clock.now = NOW + timedelta(hours=2)
    await _refused(box, plan_store, env, "plan_unknown")
    assert requests(box) == 0


async def test_a_finished_plan_replays_its_outcome_and_never_acts_again(box, plan_store):
    env = await make_plan(box, plan_store)
    first = await run(box, plan_store, env)
    moved = len(writes(box))
    again = await run(box, plan_store, env)
    assert again["understood"]["replayed"] is True
    assert again["items"] == first["items"] and again["receipt"] == first["receipt"]
    assert len(writes(box)) == moved
    await _refused_after(box, plan_store, env, "plan_finished", moved)


async def _refused_after(box, plan_store, env, code, before):
    with pytest.raises(PlanRefusedError) as refused:
        await run(box, plan_store, env, summary=[*env["plan"]["says"], "and more"])
    assert refused.value.code == code
    assert len(writes(box)) == before


async def test_a_concurrent_call_is_refused_while_one_runs(box, plan_store):
    env = await make_plan(box, plan_store)
    box.graph.delays.append((lambda seen: seen.method == "POST", 0.2))
    first = asyncio.ensure_future(run(box, plan_store, env))
    await asyncio.sleep(0.05)
    with pytest.raises(PlanRefusedError) as refused:
        await run(box, plan_store, env)
    assert refused.value.code == "plan_running"
    assert (await first)["outcome"] == "carried_out"
    assert len(writes(box)) == 3


async def test_a_plan_cut_short_finishes_on_a_rerun_and_never_repeats_an_item(box, plan_store):
    env = await make_plan(box, plan_store, n=45)
    first = await run(box, plan_store, env, deadline=Deadline(1))
    assert first["outcome"] == "partly_carried_out" and first["partial"] is True
    statuses = [i["status"] for i in first["items"]]
    assert statuses == ["done"] * 20 + ["not_attempted"] * 25
    assert plan_store.state_of(env["plan_id"]) == "partly"
    second = await run(box, plan_store, env)
    assert [i["status"] for i in second["items"]] == ["already_done"] * 20 + ["done"] * 25
    moved = [s.path for s in writes(box)]
    assert len(moved) == len(set(moved)) == 45
    ops = receipts.expand(receipts.validate_receipt(second["receipt"], account=ACCOUNT))
    assert len(ops) == 45  # the receipt covers both runs
    assert plan_store.state_of(env["plan_id"]) == "finished"


async def test_a_skip_is_by_item_number_from_one_and_stays_skipped(box, plan_store):
    env = await make_plan(box, plan_store, n=45)
    numbers = {item["n"]: item for item in env["sections"][0]["items"]}
    assert numbers[1]["received"] < numbers[2]["received"]
    first = await run(box, plan_store, env, skip=[1, 45], deadline=Deadline(1))
    assert first["items"][0]["status"] == "skipped_by_request"
    assert first["items"][44]["status"] == "skipped_by_request"
    assert first["items"][1]["status"] == "done"
    second = await run(box, plan_store, env)  # no skip this time
    assert second["items"][0]["status"] == "skipped_by_request"
    assert second["items"][44]["status"] == "skipped_by_request"
    assert "AAMkMsg000" in in_folder(box, INBOX) and "AAMkMsg044" in in_folder(box, INBOX)
    assert len(in_folder(box, ARCHIVE)) == 43


@pytest.mark.parametrize("skip", [[0], [4], [-1], [1, 1], ["1"], [True], "1", [1.0]])
async def test_a_skip_outside_the_plan_is_refused_before_any_request(box, plan_store, skip):
    env = await make_plan(box, plan_store)
    with pytest.raises(ValueError):
        await run(box, plan_store, env, skip=skip)
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_a_skip_too_long_for_one_row_is_refused_before_any_request(box, plan_store):
    """Review of #317, S1: P-UI1 on Claude Code 2.1.346 drew a skip of 18 numbers (72
    columns) on three rows, which hid line 1 of an 8-line summary. Whatever the prompt
    showed, that call does nothing; the plan stays, and a skip that fits one row runs."""
    env = await make_plan(box, plan_store, n=45)
    with pytest.raises(ValueError, match="one row"):
        await run(box, plan_store, env, skip=list(range(10, 28)))
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"
    result = await run(box, plan_store, env, skip=list(range(10, 26)))
    assert sum(i["status"] == "skipped_by_request" for i in result["items"]) == 16


async def test_skip_3_of_3_is_the_last_item(box, plan_store):
    env = await make_plan(box, plan_store)
    result = await run(box, plan_store, env, skip=[3])
    assert [i["status"] for i in result["items"]] == ["done", "done", "skipped_by_request"]
    assert "AAMkMsg002" in in_folder(box, INBOX)


async def test_read_only_refuses_before_any_request_and_leaves_the_plan(box, plan_store):
    env = await make_plan(box, plan_store)
    with pytest.raises(ReadOnlyError):
        await run(box, plan_store, env, config=Config(read_only=True))
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"
    assert (await run(box, plan_store, env))["outcome"] == "carried_out"


async def test_a_withheld_category_refuses_before_any_request(box, plan_store):
    env = await make_plan(box, plan_store)
    with pytest.raises(PermissionDeniedError) as refused:
        await run(box, plan_store, env, config=Config(allow_categories=["calendar_write"]))
    assert "mail_triage" in str(refused.value)
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_another_sign_in_is_refused(box, plan_store):
    env = await make_plan(box, plan_store)
    await _refused(box, plan_store, env, "plan_account", account="someone@example.com")
    with pytest.raises(AuthRequiredError):
        await run(box, plan_store, env, account=None)
    assert requests(box) == 0


# ── Graph's answers to the writes ─────────────────────────────────────────


async def test_a_lost_answer_is_unknown_and_never_sent_again(box, plan_store):
    env = await make_plan(box, plan_store)
    box.force["AAMkMsg001"] = (502, {"error": {"code": "BadGateway", "message": "x"}})
    first = await run(box, plan_store, env)
    assert [i["status"] for i in first["items"]] == ["done", "unknown_outcome", "done"]
    assert first["outcome"] == "partly_carried_out"
    box.force.clear()
    sent = len(writes(box))
    # Finished (nothing failed outright): a repeat replays; the item is never resent.
    again = await run(box, plan_store, env)
    assert again["understood"]["replayed"] is True
    assert len(writes(box)) == sent


async def test_a_404_on_the_write_is_gone_and_a_403_stops_the_run(box, plan_store):
    env = await make_plan(box, plan_store, n=45)
    box.force["AAMkMsg000"] = (404, {"error": {"code": "ErrorItemNotFound", "message": "x"}})
    box.force["AAMkMsg001"] = (403, {"error": {"code": "ErrorAccessDenied", "message": "no"}})
    result = await run(box, plan_store, env)
    statuses = [i["status"] for i in result["items"]]
    assert statuses[:2] == ["gone", "failed"]
    assert statuses[20:] == ["not_attempted"] * 25
    assert result["items"][20]["code"] == "stopped"
    assert plan_store.state_of(env["plan_id"]) == "partly"


async def test_a_failed_listing_writes_nothing_and_leaves_the_plan(box, plan_store):
    env = await make_plan(box, plan_store)
    box.graph.on(
        rf"/me/mailFolders/{INBOX}/messages",
        lambda s, m: (500, {"error": {"code": "InternalServerError", "message": "x"}}),
    )
    from outlook_mcp.errors import GraphAPIError

    with pytest.raises(GraphAPIError):
        await run(box, plan_store, env)
    assert writes(box) == []
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_the_receipt_names_the_id_the_move_returned(box, plan_store):
    env = await make_plan(box, plan_store, n=1)

    def moved_elsewhere(seen, match):
        return 201, {**box.by_id(match.group(1)), "id": "AAMkNewId"}

    box.graph.on(r"/me/messages/([^/]+)/move", moved_elsewhere, method="POST")
    result = await run(box, plan_store, env)
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert op["id"] == "AAMkNewId" and op["op"] == "moved"


# ── The tool's surface ────────────────────────────────────────────────────


def test_the_agent_never_supplies_a_plan():
    import outlook_mcp.server as server

    tools = {t.name: t for t in server.mcp._tool_manager.list_tools()}
    if CARRY_OUT not in tools:
        pytest.skip("intents not loaded in this selection")
    schema = tools[CARRY_OUT].parameters
    assert list(schema["properties"]) == ["summary", "plan_id", "skip"]
    assert schema["required"] == ["summary", "plan_id"]
    assert schema["properties"]["summary"]["type"] == "array"


async def test_a_run_cancelled_mid_batch_leaves_those_items_unknown_and_never_resends(
    box, plan_store
):
    """A client timeout cancels the call while a batch is out: Graph may have done it.
    Each item was marked in flight before its write, so the plan is `partly`, a rerun
    reports those items `unknown_outcome`, and nothing is sent again."""
    env = await make_plan(box, plan_store, action="mark_read")
    box.graph.delays.append((lambda seen: seen.in_batch, 0.5))
    task = asyncio.ensure_future(run(box, plan_store, env))
    await asyncio.sleep(0.1)
    task.cancel()
    with pytest.raises(asyncio.CancelledError):
        await task
    assert plan_store.state_of(env["plan_id"]) == "partly"
    sent = len(writes(box))
    box.graph.delays.clear()
    again = await run(box, plan_store, env)
    assert [i["status"] for i in again["items"]] == ["unknown_outcome"] * 3
    assert len(writes(box)) == sent


def test_the_description_takes_one_row_of_the_approval_prompt():
    """P-UI1 amendment rule 4: an act tool's description stays within what Claude Code
    shows folded. Measured at 80x24 (Claude Code 2.1.335): the box wraps a line past 70
    columns, and a third line is cut, so lines of at most 68. On Claude Code 2.1.346 the
    prompt has two rows more (evals far-reaching-1211), so the description takes one row,
    not two: a row to spare at 8 summary lines. It still says what the agent passes:
    the `says` the person approved as `summary`, as is, and item numbers as `skip`."""
    import outlook_mcp.server as server

    tool = server.mcp._tool_manager.get_tool(CARRY_OUT)
    if tool is None:
        pytest.skip("intents not loaded in this selection")
    (line,) = tool.description.splitlines()
    assert len(line) <= 68, line
    for needed in ("summary", "`says`", "the person approved", "as is", "skip", "item numbers"):
        assert needed in line, needed
