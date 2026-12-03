"""What the four private intent tools share (contracts §1.2, §6.1, §9.1).

``outlook_compose``, ``outlook_capture_task``, ``outlook_follow_up`` and
``outlook_save_contact`` write in the user's own mailbox and nowhere else, one call
each, with no plan and no approval step. So every one of them:

- refuses under ``read_only`` (``ReadOnlyError``) and without its category
  (``PermissionDeniedError``) before any Graph request goes out;
- is an additive write: neither read-only nor destructive, and never idempotent;
- answers ``done`` with a sealed receipt a later undo can verify, or ``candidates``
  having written nothing;
- writes through the counted path, which re-sends a write only after a 429.
"""

from __future__ import annotations

import inspect
import json
from datetime import datetime, timezone

import httpx
import pytest
from mcp.types import TextContent

from outlook_mcp import toolsets
from outlook_mcp.config import Config
from outlook_mcp.errors import GraphAPIError, PermissionDeniedError, ReadOnlyError
from outlook_mcp.intents import (
    capture_task,
    compose,
    follow_up,
    ids,
    receipts,
    save_contact,
    transport,
)
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.permissions import (
    CATEGORY_CONTACTS_WRITE,
    CATEGORY_MAIL_DRAFTS,
    CATEGORY_MAIL_TRIAGE,
    CATEGORY_TODO_WRITE,
)
from tests.intent_fakes import ME, FakeGraph

NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)
MESSAGE = "AAMkAD" + "m" * 40
PRIVATE = {
    "outlook_compose": (CATEGORY_MAIL_DRAFTS, compose.compose),
    "outlook_capture_task": (CATEGORY_TODO_WRITE, capture_task.capture_task),
    "outlook_follow_up": (CATEGORY_MAIL_TRIAGE, follow_up.follow_up),
    "outlook_save_contact": (CATEGORY_CONTACTS_WRITE, save_contact.save_contact),
}
# Arguments that would write if the gate let them through.
CALLS = {
    "outlook_compose": {"body": "hello", "to": ["sam@example.com"], "subject": "Hi"},
    "outlook_capture_task": {"titles": ["Send the invoice"]},
    "outlook_follow_up": {"message_id": MESSAGE, "by": "+3d"},
    "outlook_save_contact": {"person": "sam@example.com", "fields": {"company": "Acme"}},
}


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    return graph


# ── §9.1: annotations and hints ───────────────────────────────────────────


@pytest.mark.parametrize("tool", sorted(PRIVATE))
def test_each_is_an_opt_in_additive_write(tool):
    assert toolsets.TOOL_GROUPS[tool] == toolsets.INTENTS
    assert tool not in toolsets.READ_ONLY
    assert tool not in toolsets.DESTRUCTIVE
    hint = toolsets.annotation_for(tool)
    assert hint.read_only_hint is False and hint.destructive_hint is False


def test_none_is_idempotent():
    """§9.1: compose and capture_task make something new each time; follow_up's
    `thread` flags whichever message is latest; save_contact's duplicate check can
    miss a contact made a moment ago (#259)."""
    assert not set(PRIVATE) & toolsets.IDEMPOTENT
    assert all(toolsets.annotation_for(t).idempotent_hint is None for t in PRIVATE)


# ── §9.1: the gate comes before any request ───────────────────────────────


@pytest.mark.asyncio
@pytest.mark.parametrize("tool", sorted(PRIVATE))
async def test_read_only_refuses_before_any_request(fake, tool):
    category, run = PRIVATE[tool]
    with pytest.raises(ReadOnlyError):
        await run(fake.graph_client(), config=Config(read_only=True), now=NOW, **CALLS[tool])
    assert fake.seen == []


@pytest.mark.asyncio
@pytest.mark.parametrize("tool", sorted(PRIVATE))
async def test_a_withheld_category_refuses_before_any_request(fake, tool):
    category, run = PRIVATE[tool]
    others = sorted({"mail_drafts", "mail_triage", "contacts_write", "todo_write"} - {category})
    with pytest.raises(PermissionDeniedError) as refused:
        await run(
            fake.graph_client(), config=Config(allow_categories=others), now=NOW, **CALLS[tool]
        )
    assert category in str(refused.value)
    assert tool in str(refused.value)
    assert fake.seen == []


@pytest.mark.parametrize("tool", sorted(PRIVATE))
def test_the_gate_names_only_the_tools_own_category(tool):
    """None of them needs mail_send: nothing they do reaches anyone else."""
    category, run = PRIVATE[tool]
    source = inspect.getsource(inspect.getmodule(run))
    assert "check_sends_mail" not in source
    assert "CATEGORY_MAIL_SEND" not in source


# ── The counted write path ────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_a_write_is_counted_and_asks_for_immutable_ids(fake):
    fake.on("/me/contacts", lambda seen, m: (201, {"id": "c1", "@odata.etag": 'W/"e1"'}), "POST")
    spent = RequestBudget(3)
    async with transport.IntentGraph(fake.graph_client().credential, spent) as graph:
        body = await graph.write("POST", "/me/contacts", {"givenName": "Sam"})
    assert body["id"] == "c1"
    assert spent.spent == 1
    (seen,) = fake.seen
    assert seen.method == "POST" and seen.body == {"givenName": "Sam"}
    assert 'IdType="ImmutableId"' in seen.headers["prefer"]
    assert ids.ID_FAMILY.family == "immutable"


@pytest.mark.asyncio
async def test_a_write_answered_503_is_not_sent_again(fake):
    """A 503 may follow a write that happened; only a 429 says it did not."""
    fake.on("/me/contacts", lambda seen, m: (503, {"error": {"code": "x", "message": "y"}}), "POST")
    async with transport.IntentGraph(fake.graph_client().credential, RequestBudget(5)) as graph:
        with pytest.raises(GraphAPIError):
            await graph.write("POST", "/me/contacts", {"givenName": "Sam"})
    assert len(fake.seen) == 1


@pytest.mark.asyncio
async def test_a_write_carries_if_match_and_takes_only_post_and_patch(fake):
    fake.on(r"/me/contacts/c1", lambda seen, m: {"id": "c1"}, "PATCH")
    async with transport.IntentGraph(fake.graph_client().credential, RequestBudget(5)) as graph:
        await graph.write("PATCH", "/me/contacts/c1", {"jobTitle": "x"}, if_match='W/"e1"')
        with pytest.raises(ValueError):
            await graph.write("DELETE", "/me/contacts/c1", None)
    assert fake.seen[0].headers["if-match"] == 'W/"e1"'
    assert len(fake.seen) == 1


@pytest.mark.asyncio
async def test_a_write_with_no_reply_body_answers_an_empty_object(fake):
    async def empty(request: httpx.Request) -> httpx.Response:
        return httpx.Response(204)

    async with transport.IntentGraph(fake.graph_client().credential, RequestBudget(5)) as graph:
        graph._client = httpx.AsyncClient(transport=httpx.MockTransport(empty))
        assert await graph.write("PATCH", "/me/messages/x", {"flag": {}}) == {}


# ── Receipts: sealed, and only the ops performed ──────────────────────────


def test_every_private_tool_returns_receipts():
    assert set(PRIVATE) <= receipts.RECEIPT_TOOLS


def test_a_private_receipt_verifies_and_names_no_run(fake):
    from outlook_mcp.intents import private

    receipt = private.seal(
        "outlook_save_contact",
        [receipts.created("contact", "c" * 40, etag_after='W/"e1"')],
        signed_in=ME,
        now=NOW,
    )
    assert receipt["run"] is None
    assert receipt["from_tool"] == "outlook_save_contact"
    verified = receipts.validate_receipt(receipt, account=ME)
    assert receipts.reverse_ops(verified)[0]["op"] == "delete_contact"


@pytest.mark.asyncio
@pytest.mark.parametrize("tool", sorted(PRIVATE))
async def test_without_a_saved_sign_in_nothing_is_written(fake, tool):
    """A receipt names the sign-in it was made for. With no saved sign-in there is no
    receipt to make, and a write never goes out without one (review of #298, M1): the
    call refuses before any request."""
    from outlook_mcp.errors import AuthRequiredError

    category, run = PRIVATE[tool]
    with pytest.raises(AuthRequiredError):
        await run(fake.graph_client(), config=Config(), now=NOW, signed_in=None, **CALLS[tool])
    assert fake.seen == []


def test_a_receipt_that_cannot_be_made_refuses_the_write():
    """`prepare` builds an op before its write; one that fails refuses the write."""
    from outlook_mcp.errors import ReceiptError
    from outlook_mcp.intents import private

    with pytest.raises(ReceiptError) as refused:
        private.prepare(lambda: receipts.created("contact", "not an id!", etag_after=None))
    assert refused.value.code == "receipt_unmade"
    assert "Nothing was written" in str(refused.value)


def test_a_write_without_a_receipt_always_says_why():
    """After a write, a missing receipt is named in `understood.no_receipt`, never left
    as a bare null."""
    from outlook_mcp.intents import private

    env = private.answer(
        "outlook_save_contact",
        "done",
        now=NOW,
        understood={},
        sections=[],
        graph_requests=2,
        ops=[],
        signed_in=ME,
        missing=[private.NO_ETAG],
    )
    assert env["receipt"] is None
    assert env["understood"]["no_receipt"] == private.NO_ETAG
    # Nothing written, nothing missing: no receipt, and nothing to explain.
    quiet = private.answer(
        "outlook_save_contact", "done", now=NOW, understood={}, sections=[], graph_requests=1
    )
    assert quiet["receipt"] is None and "no_receipt" not in quiet["understood"]


def test_the_envelope_answers_done_or_candidates():
    from outlook_mcp.intents import envelope

    for tool in PRIVATE:
        assert envelope.OUTCOMES[tool] == frozenset({"done", "candidates"})


def test_a_private_answer_keeps_the_receipt_out_of_the_size_cap():
    from outlook_mcp.intents import private

    env = private.answer(
        "outlook_save_contact",
        "done",
        now=NOW,
        understood={},
        sections=[],
        graph_requests=2,
        ops=[receipts.created("contact", "c" * 40, etag_after='W/"e1"')],
        signed_in=ME,
    )
    assert env["receipt"]["from_tool"] == "outlook_save_contact"
    assert env["outcome"] == "done"
    assert json.loads(json.dumps(env)) == env


# ── Wiring ────────────────────────────────────────────────────────────────


def _ctx(config: Config):
    from types import SimpleNamespace

    return SimpleNamespace(
        request_context=SimpleNamespace(lifespan_context={"config": config, "auth": None})
    )


@pytest.mark.parametrize(
    ("tool", "module", "function", "args"),
    [
        ("outlook_compose", compose, "compose", {"body": "x", "to": ["a@example.com"]}),
        ("outlook_capture_task", capture_task, "capture_task", {"titles": ["x"]}),
        ("outlook_follow_up", follow_up, "follow_up", {"message_id": MESSAGE, "by": "+1d"}),
        ("outlook_save_contact", save_contact, "save_contact", {"person": "a@example.com"}),
    ],
)
def test_the_server_passes_the_config_and_the_saved_sign_in(
    monkeypatch, tool, module, function, args
):
    import asyncio

    from outlook_mcp import auth, server

    seen = {}

    async def stand_in(graph_client, **kwargs):
        seen.update(kwargs)
        return {"tool": tool}

    config = Config(timezone="Europe/Paris")
    monkeypatch.setattr(module, function, stand_in)
    monkeypatch.setattr(server, "_get_graph_client", lambda ctx: object())
    monkeypatch.setattr(auth, "saved_username", lambda: ME)
    result = asyncio.run(getattr(server, tool)(_ctx(config), **args))
    # Sent as one block of compact JSON, as every intent answer is (#296).
    assert isinstance(result, TextContent)
    assert result.text == json.dumps({"tool": tool}, ensure_ascii=False, separators=(",", ":"))
    assert seen["config"] is config
    assert seen["signed_in"] == ME
    assert {k: seen[k] for k in args} == args


def _private_suggestions() -> list[tuple[str, str, set[str], set[str], str]]:
    """Every `suggestion(...)` the intents modules build for a private tool, read from
    their source: (template, tool, argument names, needs, where)."""
    import ast
    from pathlib import Path

    import outlook_mcp.intents as package

    found = []
    for path in sorted(Path(package.__file__).parent.glob("*.py")):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if not (
                isinstance(node, ast.Call)
                and getattr(node.func, "id", getattr(node.func, "attr", None)) == "suggestion"
                and len(node.args) >= 3
                and isinstance(node.args[1], ast.Constant)
                and node.args[1].value in PRIVATE
            ):
                continue
            template, tool, args = node.args[0], node.args[1], node.args[2]
            assert isinstance(args, ast.Dict), f"{path.name}:{node.lineno} builds args unread"
            keys = {k.value for k in args.keys if isinstance(k, ast.Constant)}
            assert len(keys) == len(args.keys), f"{path.name}:{node.lineno}"
            needs = set()
            if len(node.args) > 3:
                assert isinstance(node.args[3], ast.List), f"{path.name}:{node.lineno}"
                needs = {e.value for e in node.args[3].elts if isinstance(e, ast.Constant)}
            found.append((template.value, tool.value, keys, needs, f"{path.name}:{node.lineno}"))
    return found


def test_the_read_tools_suggestions_fit_the_private_tools_arguments():
    """`draft_reply`, `set_follow_up` and `clear_follow_up` (§1.7) light up now that
    their tools exist. Read from the code that builds them, not from a table: every
    argument a suggestion carries, and every one it says is needed, is one its tool
    takes (review of #298, S7)."""
    from outlook_mcp import server

    found = _private_suggestions()
    templates = {template for template, *_ in found}
    assert {"draft_reply", "set_follow_up", "clear_follow_up"} <= templates
    for template, tool, keys, needs, where in found:
        taken = set(inspect.signature(getattr(server, tool)).parameters) - {"ctx"}
        assert keys | needs <= taken, (template, where, sorted(keys | needs - taken))


def test_the_docstrings_stay_self_sufficient_and_short():
    """About 200 proxy tokens each, the owner's budget: the description's share stays
    under 450 characters, as the read tools' does (§12)."""
    from outlook_mcp import server

    for tool in PRIVATE:
        doc = " ".join((getattr(server, tool).__doc__ or "").split())
        assert 0 < len(doc) <= 450, tool
