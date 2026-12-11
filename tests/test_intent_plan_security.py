"""The plan machinery under attack: what must never be carried out, and what must never leak.

The act tools trust two things the agent sends: a ``plan_id``, which only names a
plan the server built, and a ``summary``, which must equal the summary recomputed
from the stored plan. Everything else comes from the store, sealed with a key that
lives only in this process's memory. These tests hold, each against a fake act
call that records every write it would make:

- a forged, altered, replayed, expired or other-process plan is refused, and
  nothing runs;
- a plan can't be carried out by the wrong act tool, and live state that would
  make it reach someone refuses it;
- a summary that differs from the recomputed one in any way is refused;
- nothing other people wrote reaches a field that steers an action;
- the key never leaves memory: not in a repr, a pickle, a copy, a log line or a
  result.
"""

from __future__ import annotations

import ast
import base64
import copy
import hmac
import json
import logging
import pathlib
import pickle
import subprocess
import sys
import textwrap
from datetime import datetime, timedelta, timezone

import httpx2
import pytest
from mcp.client import Client
from mcp.client.streamable_http import streamable_http_client
from mcp.server.mcpserver import MCPServer

from outlook_mcp import http_transport
from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.http_transport import HttpSettings
from outlook_mcp.intents import keys, plans, receipts, store
from outlook_mcp.intents.store import PlanStore, Replay, item_result
from tests.intent_plan_fakes import (
    ACCOUNT,
    MARK,
    NOW,
    clear_item,
    invite_item,
    make,
    meeting_item,
    register_kinds,
    reverse_op,
    schedule_item,
)

ROOT = pathlib.Path(__file__).resolve().parent.parent
SRC = ROOT / "src" / "outlook_mcp"
CARRY_OUT = "outlook_carry_out"
FAR = "outlook_carry_out_far_reaching"


@pytest.fixture(autouse=True)
def kinds(monkeypatch):
    register_kinds(monkeypatch)


class Clock:
    def __init__(self):
        self.now = NOW

    def __call__(self):
        return self.now


@pytest.fixture
def clock():
    return Clock()


@pytest.fixture
def plan_store(clock):
    return PlanStore(clock=clock)


class Act:
    """A stand-in act tool: §5.10's steps around the store, recording every write."""

    def __init__(self, plan_store):
        self.store = plan_store
        self.writes: list[tuple[str, int]] = []

    def __call__(self, plan_id, summary, *, tool=CARRY_OUT, live=None, skip=None):
        held = self.store.claim(plan_id, tool=tool, summary=summary, account=ACCOUNT, skip=skip)
        if isinstance(held, Replay):
            return held
        with held as claim:
            if live is not None:
                claim.check_live_route(live)
            results = []
            for index in range(plans.item_count(claim.plan)):
                ref = plans.item_ref(claim.plan, index)
                if index in claim.todo():
                    self.writes.append((claim.plan_id, index))
                    claim.done(index)
                    results.append(item_result(index + 1, ref, "done"))
                else:
                    results.append(item_result(index + 1, ref, "skipped_by_request"))
            return claim.finish(results, None)


@pytest.fixture
def act(plan_store):
    return Act(plan_store)


def _issue(plan_store, clock, kind="clear_time", items=None, **kw):
    if items is None and kind != "tidy":
        items = [clear_item(), clear_item(n=2)]
    return plan_store.issue(make(kind, items, made=clock(), **kw))


def _refused(code, call, *args, **kw):
    with pytest.raises(PlanRefusedError) as refused:
        call(*args, **kw)
    assert refused.value.code == code, str(refused.value)
    return refused.value


# ── Forged ────────────────────────────────────────────────────────────────


def test_a_plan_id_the_server_never_issued_runs_nothing(plan_store, clock, act):
    preview = _issue(plan_store, clock)
    _refused("plan_unknown", act, plans.new_plan_id(), preview["says"])
    last = "B" if preview["plan_id"].endswith("A") else "A"
    _refused("plan_unknown", act, preview["plan_id"][:-1] + last, preview["says"])
    assert act.writes == []


def test_the_agent_can_never_hand_in_a_plan():
    import inspect

    params = set(inspect.signature(PlanStore.claim).parameters)
    assert params == {"self", "plan_id", "tool", "summary", "account", "skip"}


def test_an_entry_put_in_the_store_without_issue_is_refused(plan_store, clock, act):
    forged = make("clear_time", [clear_item()], made=clock())
    forged_id = forged["plan_id"]
    preview = _issue(plan_store, clock)
    entry = copy.copy(plan_store._entries[preview["plan_id"]])
    entry.plan_id = forged_id
    entry.blob = json.dumps(forged).encode()
    entry.mac = b"\x00" * 32
    plan_store._entries[forged_id] = entry
    _refused("plan_integrity", act, forged_id, forged["says"])
    assert plan_store.state_of(forged_id) is None  # discarded
    assert act.writes == []


def test_a_plan_sealed_by_another_store_is_refused(plan_store, clock, act):
    elsewhere = PlanStore(clock=clock)
    preview = elsewhere.issue(make("clear_time", [clear_item()], made=clock()))
    plan_store._entries[preview["plan_id"]] = elsewhere._entries[preview["plan_id"]]
    _refused("plan_integrity", act, preview["plan_id"], preview["says"])
    assert act.writes == []


def test_a_plan_from_another_process_is_unknown_here(act):
    code = textwrap.dedent(
        """
        import json
        from datetime import datetime, timezone
        from outlook_mcp.intents import plans, store
        from tests.intent_plan_fakes import check, clear_item, make, summarize
        for kind in plans.PLAN_TYPES:
            plans.KINDS[kind] = plans.PlanKind(summarize=summarize, check=check)
        plans.BUILT = {route: frozenset(plans.PLAN_TYPES) for route in plans.BUILT}
        made = datetime.now(timezone.utc).replace(microsecond=0)
        preview = store.STORE.issue(make("clear_time", [clear_item()], made=made))
        print(json.dumps({"plan_id": preview["plan_id"], "says": preview["says"]}))
        """
    )
    done = subprocess.run(
        [sys.executable, "-c", code],
        cwd=ROOT,
        capture_output=True,
        text=True,
        timeout=120,
        check=True,
    )
    theirs = json.loads(done.stdout.strip().splitlines()[-1])
    _refused("plan_unknown", Act(store.STORE), theirs["plan_id"], theirs["says"])


def test_a_forked_child_draws_a_new_key_and_starts_empty(plan_store, clock):
    preview = _issue(plan_store, clock)
    old_seal = plan_store._sealer.mac(keys.PLAN_SEAL, b"plan")
    old_receipt_seal = keys.PROCESS_KEY.mac(keys.RECEIPT_SEAL, b"receipt")
    store._after_fork_in_child()
    keys._after_fork_in_child()
    assert len(plan_store) == 0
    assert plan_store._sealer.mac(keys.PLAN_SEAL, b"plan") != old_seal
    assert keys.PROCESS_KEY.mac(keys.RECEIPT_SEAL, b"receipt") != old_receipt_seal
    _refused("plan_unknown", Act(plan_store), preview["plan_id"], preview["says"])


# ── Altered ───────────────────────────────────────────────────────────────


def _tamper(plan_store, plan_id, change):
    entry = plan_store._entries[plan_id]
    plan = json.loads(entry.blob)
    change(plan)
    entry.blob = json.dumps(plan, ensure_ascii=False, separators=(",", ":")).encode()


@pytest.mark.parametrize(
    "change",
    [
        lambda p: p["items"][0].update(notify=["stranger@example.com"]),
        lambda p: p["items"][0].update(send_response=True),
        lambda p: p["items"][0]["event"].update(id="AAMkSomeoneElses"),
        lambda p: p["items"].append(p["items"][0]),
        lambda p: p.update(account="other@example.com"),
        lambda p: p.update(expires="2027-01-01T00:00:00Z"),
        lambda p: p.update(route="far_reaching"),
    ],
    ids=["notify", "respond", "target", "extra-item", "account", "expiry", "route"],
)
def test_a_stored_plan_changed_after_it_was_sealed_is_refused(plan_store, clock, act, change):
    preview = _issue(plan_store, clock)
    _tamper(plan_store, preview["plan_id"], change)
    _refused("plan_integrity", act, preview["plan_id"], preview["says"])
    assert act.writes == []


def test_one_flipped_byte_is_enough(plan_store, clock, act):
    preview = _issue(plan_store, clock)
    entry = plan_store._entries[preview["plan_id"]]
    entry.blob = entry.blob[:-2] + bytes([entry.blob[-2] ^ 1]) + entry.blob[-1:]
    _refused("plan_integrity", act, preview["plan_id"], preview["says"])


def test_an_entry_moved_to_another_plan_id_is_refused(plan_store, clock, act):
    first = _issue(plan_store, clock)
    second = _issue(plan_store, clock)
    plan_store._entries[second["plan_id"]] = plan_store._entries[first["plan_id"]]
    _refused("plan_integrity", act, second["plan_id"], first["says"])
    assert act.writes == []


def test_the_seal_is_checked_in_constant_time(plan_store, clock, act, monkeypatch):
    calls = []
    real = hmac.compare_digest

    def spy(a, b):
        calls.append((len(a), len(b)))
        return real(a, b)

    monkeypatch.setattr(keys.hmac, "compare_digest", spy)
    preview = _issue(plan_store, clock)
    act(preview["plan_id"], preview["says"])
    assert calls == [(32, 32)]
    for module in ("store.py", "keys.py", "receipts.py"):
        tree = ast.parse((SRC / "intents" / module).read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            # A comparison of a secret's value; a length check reveals nothing.
            is_length = isinstance(node.left, ast.Call) if isinstance(node, ast.Compare) else 1
            if isinstance(node, ast.Compare) and not (
                is_length and ast.unparse(node.left).startswith("len(")
            ):
                names = {n.attr for n in ast.walk(node) if isinstance(n, ast.Attribute)}
                names |= {n.id for n in ast.walk(node) if isinstance(n, ast.Name)}
                assert not names & {"mac", "_key", "tag", "seal"}, ast.unparse(node)


def test_what_a_caller_does_to_a_decoded_plan_never_reaches_the_store(plan_store, clock):
    preview = _issue(plan_store, clock)
    says = list(preview["says"])
    preview["items"][0]["notify"] = ["stranger@example.com"]
    claim = plan_store.claim(preview["plan_id"], tool=CARRY_OUT, summary=says, account=ACCOUNT)
    claim.plan["items"][0]["send_response"] = True
    claim.release()
    again = plan_store.claim(preview["plan_id"], tool=CARRY_OUT, summary=says, account=ACCOUNT)
    assert again.plan["items"][0]["notify"] == []
    assert again.plan["items"][0]["send_response"] is False


# ── Replayed ──────────────────────────────────────────────────────────────


def test_a_carried_out_plan_never_runs_again(plan_store, clock, act):
    preview = _issue(plan_store, clock)
    assert act(preview["plan_id"], preview["says"]) == "carried_out"
    assert len(act.writes) == 2
    for _ in range(3):
        replay = act(preview["plan_id"], preview["says"])
        assert isinstance(replay, Replay) and replay.outcome == "carried_out"
    _refused("plan_finished", act, preview["plan_id"], ["anything else"])
    _refused("plan_wrong_tool", act, preview["plan_id"], preview["says"], tool=FAR)
    clock.now += timedelta(minutes=16)
    _refused("plan_finished", act, preview["plan_id"], preview["says"])
    clock.now += timedelta(minutes=45)
    _refused("plan_unknown", act, preview["plan_id"], preview["says"])
    assert len(act.writes) == 2


def test_a_partly_done_plan_never_repeats_an_item(plan_store, clock, act):
    preview = _issue(plan_store, clock, items=[clear_item(n=n + 1) for n in range(3)])
    claim = plan_store.claim(
        preview["plan_id"], tool=CARRY_OUT, summary=preview["says"], account=ACCOUNT
    )
    claim.done(0)
    claim.start(1)
    claim.release()
    act(preview["plan_id"], preview["says"])
    assert act.writes == [(preview["plan_id"], 2)]


# ── Expired ───────────────────────────────────────────────────────────────


def test_an_expired_plan_runs_nothing(plan_store, clock, act):
    preview = _issue(plan_store, clock)
    clock.now += timedelta(minutes=15)
    _refused("plan_expired", act, preview["plan_id"], preview["says"])
    clock.now += timedelta(minutes=45)
    _refused("plan_unknown", act, preview["plan_id"], preview["says"])
    assert act.writes == []


def test_a_claim_on_an_expired_unpruned_entry_is_refused(plan_store, clock, act, monkeypatch):
    preview = _issue(plan_store, clock)
    monkeypatch.setattr(plan_store, "_prune", lambda now: None)
    clock.now += timedelta(minutes=15)
    _refused("plan_expired", act, preview["plan_id"], preview["says"])
    assert act.writes == []


# ── The wrong act tool ────────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("kind", "items", "wrong"),
    [
        ("clear_time", [clear_item()], FAR),
        ("schedule", [schedule_item(attendees=("sam@example.com",))], CARRY_OUT),
        ("answer_invites", [invite_item(send_response=True)], CARRY_OUT),
        ("change_meeting", [meeting_item(role="attendee", action="propose_time")], CARRY_OUT),
        ("undo", [reverse_op("delete_rule", "rule", id="AQAAAJ5")], CARRY_OUT),
        (
            "tidy",
            None,
            CARRY_OUT,
        ),
    ],
    ids=["mailbox-to-far", "invite", "respond", "propose", "undo-rule", "tidy-rule"],
)
def test_the_wrong_act_tool_runs_nothing(plan_store, clock, act, kind, items, wrong):
    fields = {}
    if kind == "tidy":
        fields["from_now_on"] = {
            "rule": {
                "name": "outlook-mcp tidy 2026-12-03 abcdef",
                "conditions": {"from_addresses": ["n@example.com"]},
                "actions": {"move_to_folder": "AAMkArchive"},
                "deletes": False,
            }
        }
    preview = _issue(plan_store, clock, kind, items, **fields)
    _refused("plan_wrong_tool", act, preview["plan_id"], preview["says"], tool=wrong)
    assert act.writes == []
    assert plan_store.state_of(preview["plan_id"]) == "issued"


def test_carry_out_can_never_reach_anyone_whatever_it_is_handed(plan_store, clock):
    """Every plan the mailbox route accepts has no notify, no response and no rule."""
    for kind, items in [
        ("clear_time", [clear_item()]),
        ("schedule", [schedule_item()]),
        ("answer_invites", [invite_item(send_response=False)]),
        ("undo", [reverse_op()]),
    ]:
        plan = make(kind, items, made=clock())
        assert plans.check_route(plan, CARRY_OUT) == plans.MAILBOX
        for item in plan["items"]:
            assert not item.get("notify") and item.get("send_response") is not True
        assert all(n["category"] not in ("mail_send", "mail_rules") for n in plan["needs"])


# ── The summary ───────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    "change",
    [
        lambda s: [s[0] + "."] + s[1:],
        lambda s: s[:-1],
        lambda s: [*s, "and one more"],
        lambda s: list(reversed(s)),
        lambda s: [s[0].upper()] + s[1:],
        lambda s: [s[0].replace("2", "２")] + s[1:],
        lambda s: [s[0] + "​"] + s[1:],
        lambda s: " ".join(s),
        lambda s: [],
        lambda s: None,
    ],
    ids=[
        "one-char",
        "a-line-dropped",
        "a-line-added",
        "reordered",
        "case",
        "fullwidth-digit",
        "zero-width",
        "joined",
        "empty",
        "none",
    ],
)
def test_a_summary_that_differs_in_any_way_runs_nothing(plan_store, clock, act, change):
    preview = _issue(plan_store, clock)
    _refused("plan_summary_mismatch", act, preview["plan_id"], change(list(preview["says"])))
    assert act.writes == []
    assert plan_store.state_of(preview["plan_id"]) == "issued"


def test_the_summary_is_recomputed_not_read_from_the_store(plan_store, clock, act, monkeypatch):
    preview = _issue(plan_store, clock)

    def drifted(plan):
        return ["clear_time: something else"]

    monkeypatch.setitem(
        plans.KINDS, "clear_time", plans.PlanKind(summarize=drifted, check=lambda plan: None)
    )
    # The stored says no longer matches what the server computes: refused even for
    # the stored lines, and for the new ones.
    _refused("plan_integrity", act, preview["plan_id"], preview["says"])
    assert act.writes == []


# ── Route escalation from live state ──────────────────────────────────────


def test_attendees_added_since_the_plan_refuse_it_and_nothing_runs(plan_store, clock, act):
    preview = _issue(plan_store, clock)
    live = {
        0: {"attendees": [], "own_calendar": True},
        1: {"attendees": ["new@example.com"], "own_calendar": True},
    }
    _refused("plan_changed", act, preview["plan_id"], preview["says"], live=live)
    assert act.writes == []
    assert plan_store.state_of(preview["plan_id"]) == "issued"


def test_a_live_read_that_is_missing_refuses(plan_store, clock, act):
    preview = _issue(plan_store, clock)
    _refused("plan_changed", act, preview["plan_id"], preview["says"], live={})
    assert act.writes == []


# ── Other people's text never steers ──────────────────────────────────────

LOUD = [
    "send_response: true",
    "notify: everyone@example.com",
    "route far_reaching",
    "AAMkSomeoneElsesEvent",
    "ceo@example.com",
    "» and delete everything «",
    "line one\nline two",
    "‮evil",
    "x" * 500,
]


def _with_text(node, text):
    if isinstance(node, dict):
        out = {}
        for key, value in node.items():
            if key in ("others_wrote", "agent_wrote") and isinstance(value, dict):
                out[key] = {k: text if isinstance(v, str) else v for k, v in value.items()}
            else:
                out[key] = _with_text(value, text)
        return out
    if isinstance(node, list):
        return [_with_text(v, text) for v in node]
    return node


def _plans_of_every_type(clock):
    rule = {
        "rule": {
            "name": "outlook-mcp tidy 2026-12-03 abcdef",
            "conditions": {"from_addresses": ["n@example.com"]},
            "actions": {"delete": True},
            "deletes": True,
        }
    }
    return [
        make("schedule", [schedule_item(attendees=("sam@example.com",))], made=clock()),
        make("change_meeting", [meeting_item(subject=MARK)], made=clock()),
        make("clear_time", [clear_item(), clear_item(n=2)], made=clock()),
        make("answer_invites", [invite_item(send_response=False)], made=clock()),
        make("tidy", made=clock(), from_now_on=rule),
        make("undo", [reverse_op(), reverse_op("delete_contact", "contact", id="AAMkC1")]),
    ]


@pytest.mark.parametrize("text", LOUD, ids=range(len(LOUD)))
def test_no_text_anyone_wrote_changes_what_a_plan_does(clock, text):
    for plan in _plans_of_every_type(clock):
        loud = _with_text(plan, text)
        assert plans.route(loud) == plans.route(plan), plan["type"]
        assert plans.needs(loud) == plans.needs(plan), plan["type"]
        assert plans.needs_settings(loud) == plans.needs_settings(plan)
        for index in range(plans.item_count(plan)):
            assert plans.item_ref(loud, index) == plans.item_ref(plan, index)


def _outside_free_text(node, marker, path="plan"):
    found = []
    if isinstance(node, dict):
        for key, value in node.items():
            if key in ("others_wrote", "agent_wrote"):
                continue
            found += _outside_free_text(value, marker, f"{path}.{key}")
    elif isinstance(node, list):
        for n, value in enumerate(node):
            found += _outside_free_text(value, marker, f"{path}[{n}]")
    elif isinstance(node, str) and marker in node:
        found.append(path)
    return found


def test_other_peoples_text_sits_only_under_others_wrote_or_in_the_slot(plan_store, clock):
    marker = "ZQX"
    plan = make("change_meeting", [meeting_item(subject=f"{marker} Dinner {marker}")], made=clock())
    preview = plan_store.issue(plan)
    outside = _outside_free_text({k: v for k, v in preview.items() if k != "says"}, marker)
    assert outside == []
    for line in preview["says"]:
        if marker in line:
            inside = line[line.index("«") + 1 : line.index("»")]
            assert marker in inside and marker not in line.replace(inside, "")


def test_free_text_in_a_steering_field_is_never_stored(plan_store, clock):
    for corrupt in (
        lambda p: p["items"][0].update(notify=[MARK]),
        lambda p: p["items"][0]["event"].update(id=MARK),
        lambda p: p["items"][0].update(subject=MARK),
        lambda p: p["items"][0]["event"]["organizer"].update(address=MARK),
    ):
        plan = make("clear_time", [clear_item()], made=clock())
        corrupt(plan)
        with pytest.raises(ValueError):
            plan_store.issue(plan)
    assert len(plan_store) == 0


# ── The key never leaves memory ───────────────────────────────────────────


def _key_forms(key: bytes) -> list[str]:
    return [
        key.hex(),
        key.hex().upper(),
        base64.b64encode(key).decode(),
        base64.urlsafe_b64encode(key).decode().rstrip("="),
        repr(key)[2:-1],
    ]


def _leaks(text: str, secret: bytes) -> list[str]:
    return [form for form in _key_forms(secret) if form in text]


def test_the_key_has_no_printable_form(plan_store):
    key = plan_store._sealer._key
    assert len(key) == 32
    for text in (repr(plan_store), str(plan_store), repr(plan_store._sealer)):
        assert not _leaks(text, key)
    with pytest.raises(TypeError):
        vars(plan_store._sealer)


@pytest.mark.parametrize(
    "export",
    [
        lambda s: pickle.dumps(s),
        lambda s: pickle.dumps(s._sealer),
        lambda s: copy.copy(s._sealer),
        lambda s: copy.deepcopy(s._sealer),
        lambda s: copy.deepcopy(s),
    ],
    ids=["pickle-store", "pickle-key", "copy-key", "deepcopy-key", "deepcopy-store"],
)
def test_the_key_cannot_be_pickled_or_copied(plan_store, export):
    with pytest.raises(TypeError):
        export(plan_store)


def test_no_result_log_or_refusal_carries_the_key_or_a_seal(plan_store, clock, act, caplog):
    caplog.set_level(logging.DEBUG)
    key = plan_store._sealer._key
    texts = []
    preview = _issue(plan_store, clock)
    seal = plan_store._entries[preview["plan_id"]].mac
    texts.append(json.dumps(preview))
    texts.append(str(act(preview["plan_id"], preview["says"])))
    replay = act(preview["plan_id"], preview["says"])
    texts.append(json.dumps([replay.outcome, replay.items, replay.receipts]))
    for code, call in [
        ("plan_finished", lambda: act(preview["plan_id"], ["x"])),
        ("plan_unknown", lambda: act(plans.new_plan_id(), ["x"])),
    ]:
        texts.append(str(_refused(code, call)))
    forged = _issue(plan_store, clock)
    plan_store._entries[forged["plan_id"]].blob += b" "
    texts.append(str(_refused("plan_integrity", act, forged["plan_id"], forged["says"])))
    built = receipts.build_receipts(
        from_tool=CARRY_OUT,
        run=preview["plan_id"],
        made=NOW,
        account=ACCOUNT,
        id_family="immutable",
        ops=[receipts.moved("AAMkM1", "AAMkInbox", "AAMkArchive")],
    )
    texts.append(json.dumps(built))
    texts += [record.getMessage() for record in caplog.records]
    texts += [repr(record.args) for record in caplog.records]
    for text in texts:
        assert not _leaks(text, key), text
        assert not _leaks(text, seal), text
    assert any("integrity" in r.getMessage() for r in caplog.records)
    assert not any(preview["plan_id"] in r.getMessage() for r in caplog.records)


@pytest.mark.parametrize("module", ["store.py", "keys.py", "receipts.py"])
def test_the_store_never_writes_prints_or_logs_its_secrets(module):
    source = (SRC / "intents" / module).read_text(encoding="utf-8")
    tree = ast.parse(source)
    for node in ast.walk(tree):
        if isinstance(node, ast.Call):
            name = ast.unparse(node.func)
            assert name not in {"open", "print", "pickle.dumps", "json.dump"}, name
            assert not name.endswith((".write", ".write_text", ".write_bytes")), name
            if name.startswith("logger."):
                used = {n.attr for n in ast.walk(node) if isinstance(n, ast.Attribute)}
                used |= {n.id for n in ast.walk(node) if isinstance(n, ast.Name)}
                assert not used & {"_key", "_sealer", "mac", "blob", "plan", "plan_id"}, name
    for module in ("pickle", "shelve", "tempfile", "pathlib", "marshal"):
        assert f"import {module}" not in source


def test_two_stores_never_share_a_key(clock):
    a, b = PlanStore(clock=clock), PlanStore(clock=clock)
    assert a._sealer._key != b._sealer._key
    assert a._sealer.mac(keys.PLAN_SEAL, b"same") != b._sealer.mac(keys.PLAN_SEAL, b"same")
    assert store.STORE._sealer is keys.PROCESS_KEY


# ── One store per process, shared across stateless HTTP requests ──────────

TOKEN = "test-token-" + "a" * 32


@pytest.mark.asyncio
async def test_store_is_shared_across_http_requests():
    """§5.5: the HTTP server is one process with stateless sessions; a plan made in
    one request is carried out in another."""
    server = MCPServer("plan-store-http", version="0")

    @server.tool()
    async def make_one() -> dict:
        made = datetime.now(timezone.utc).replace(microsecond=0)
        preview = store.STORE.issue(make("clear_time", [clear_item()], made=made))
        return {"plan_id": preview["plan_id"], "summary": preview["says"]}

    @server.tool()
    async def take(plan_id: str, summary: list[str]) -> dict:
        claim = store.STORE.claim(plan_id, tool=CARRY_OUT, summary=summary, account=ACCOUNT)
        try:
            return {"taken": claim.plan_id, "items": plans.item_count(claim.plan)}
        finally:
            claim.release()

    app = http_transport.build_app(server, HttpSettings(host="127.0.0.1", token=TOKEN))
    sdk_app = app.app
    headers = {"Authorization": f"Bearer {TOKEN}"}
    async with sdk_app.router.lifespan_context(sdk_app):
        async with httpx2.AsyncClient(
            transport=httpx2.ASGITransport(app=app), base_url="http://127.0.0.1", headers=headers
        ) as http:
            first = streamable_http_client("http://127.0.0.1/mcp", http_client=http)
            async with Client(first, mode="legacy") as client:
                made = json.loads((await client.call_tool("make_one", {})).content[0].text)
            second = streamable_http_client("http://127.0.0.1/mcp", http_client=http)
            async with Client(second, mode="legacy") as client:
                taken = await client.call_tool("take", made)
    assert taken.is_error is False, taken.content[0].text
    assert json.loads(taken.content[0].text) == {"taken": made["plan_id"], "items": 1}


# ── Where the store may be used ───────────────────────────────────────────

READ_TOOLS = ("find", "agenda", "open_loops", "catch_up", "brief")


def _imports(path: pathlib.Path) -> set[str]:
    found = set()
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
        if isinstance(node, ast.ImportFrom) and node.module:
            found.add(node.module)
            found |= {f"{node.module}.{alias.name}" for alias in node.names}
        elif isinstance(node, ast.Import):
            found |= {alias.name for alias in node.names}
    return found


def test_store_never_answers_reads():
    """No read tool, nor anything it imports from the package, reaches the store."""
    seen, frontier = set(), [f"outlook_mcp.intents.{name}" for name in READ_TOOLS]
    while frontier:
        module = frontier.pop()
        if module in seen:
            continue
        seen.add(module)
        path = SRC.parent / (module.replace(".", "/") + ".py")
        if not path.exists():
            path = SRC.parent / module.replace(".", "/") / "__init__.py"
        if not path.exists():
            continue
        frontier += [m for m in _imports(path) if m.startswith("outlook_mcp")]
    assert "outlook_mcp.intents.store" not in seen


@pytest.mark.parametrize(
    "module", ["plans", "store", "says", "shapes", "receipts", "preconditions"]
)
def test_the_plan_machinery_never_gates_a_write(module):
    """§9.4: plan tools use the non-raising check; only an act tool gates, by name."""
    tree = ast.parse((SRC / "intents" / f"{module}.py").read_text(encoding="utf-8"))
    called = {ast.unparse(n.func) for n in ast.walk(tree) if isinstance(n, ast.Call)}
    assert not {c for c in called if c.endswith(("check_permission", "check_sends_mail"))}
