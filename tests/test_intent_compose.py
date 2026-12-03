"""``outlook_compose``: a draft for the user to review, and never a send (§12.6, §9.1).

What these hold:

- **It never sends.** Every request it makes, in every mode, is one the live-test
  guard classifies as not a send (``live_guard.classify``), and the module names no
  sending call or endpoint. A send of the draft it made is refused by that guard.
- **Names act only on a clear match** (§2.2): a name the user has written to, alone,
  is used; two people, or someone never written to, come back as ``candidates`` and
  nothing is written; a name matching nobody raises ``NoMatchError``.
- **Who** for every recipient on the draft as stored, a reply's included: known or
  not, and its warnings.
- **Receipt**: the draft, and the original's read state when drafting a reply
  marked it read.
"""

from __future__ import annotations

import ast
import inspect
from datetime import datetime, timezone

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import NoMatchError
from outlook_mcp.intents import compose as compose_module
from outlook_mcp.intents import ids, receipts, transport
from outlook_mcp.intents.compose import compose
from outlook_mcp.intents.ids import IdFamily
from tests.intent_fakes import GRAPH, ME, FakeGraph, Mailbox, addr, letter, received
from tests.live_guard import NeverSends, SendRefused, classify

NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)
SOURCE = "AAMkAD" + "s" * 40
DRAFT = "AAMkAD" + "d" * 40
TOOLS = frozenset({"outlook_compose"})
QUOTE = "<html><body><hr><p>the original {marker}</p></body></html>"


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    source = received(
        SOURCE,
        "sam.jones@example.com",
        "Budget {marker}",
        name="Sam Jones",
        conversation="conv-budget",
    )
    graph.box = Mailbox(
        sent=[
            letter([("sam.jones@example.com", "Sam Jones")], sent="2026-11-20T10:00:00Z"),
            letter([("sam.smith@example.com", "Sam Smith")], sent="2026-11-19T10:00:00Z"),
            letter(["pat@example.org"], sent="2026-11-18T10:00:00Z"),
        ],
        received=[source],
    )
    graph.box.install(graph)
    graph.draft = None

    def stored(seen, match):
        return graph.draft if graph.draft else (404, {"error": {"code": "ErrorItemNotFound"}})

    def create(seen, match):
        graph.draft = {
            "id": DRAFT,
            "@odata.etag": 'W/"draft-1"',
            "conversationId": "conv-new",
            "isDraft": True,
            "subject": seen.body.get("subject"),
            "toRecipients": seen.body.get("toRecipients") or [],
            "ccRecipients": seen.body.get("ccRecipients") or [],
            "bccRecipients": seen.body.get("bccRecipients") or [],
            "body": seen.body.get("body"),
        }
        return 201, dict(graph.draft)

    def in_thread(seen, match):
        source["isRead"] = True  # Exchange marks the original read as part of the create
        # The SDK writes the action's body capitalised: {"Message": {...}}.
        message = (seen.body or {}).get("Message") or (seen.body or {}).get("message") or {}
        graph.draft = {
            "id": DRAFT,
            "@odata.etag": 'W/"draft-1"',
            "conversationId": "conv-budget",
            "isDraft": True,
            "subject": message.get("subject") or "RE: Budget {marker}",
            "toRecipients": message.get("toRecipients") or [addr("sam.jones@example.com")],
            "ccRecipients": message.get("ccRecipients") or [],
            "bccRecipients": message.get("bccRecipients") or [],
            "body": {"contentType": "html", "content": QUOTE},
        }
        return 201, dict(graph.draft)

    def patch(seen, match):
        graph.draft.update(seen.body)
        graph.draft["@odata.etag"] = 'W/"draft-2"'
        return dict(graph.draft)

    graph.on("/me/messages", create, "POST")
    for action in ("createReply", "createReplyAll", "createForward"):
        graph.on(rf"/me/messages/{SOURCE}/{action}", in_thread, "POST")
    graph.on(rf"/me/messages/{DRAFT}", stored)
    graph.on(rf"/me/messages/{DRAFT}", patch, "PATCH")
    return graph


async def run(fake, *, config=None, **args):
    return await compose(
        fake.graph_client(),
        config=config or Config(),
        signed_in=ME,
        loaded_tools=TOOLS,
        now=NOW,
        **args,
    )


def writes(fake):
    """Every request that writes: a batch of reads and an id translation don't."""
    reads = ("/$batch", "/me/translateExchangeIds")
    return [s for s in fake.seen if s.method in ("POST", "PATCH") and s.path not in reads]


def draft_item(env) -> dict:
    (section,) = env["sections"]
    assert section["name"] == "draft"
    return section["items"][0]


# ── A new draft ───────────────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_a_new_draft_to_an_address(fake):
    env = await run(fake, body="Hi **Pat**", to=["Pat@Example.org"], subject="Lunch")
    (sent,) = writes(fake)
    assert sent.path == "/me/messages"
    assert sent.body["subject"] == "Lunch"
    assert sent.body["toRecipients"] == [{"emailAddress": {"address": "pat@example.org"}}]
    # The body is read as Markdown: plain text reads the same, and **bold** is bold.
    assert sent.body["body"]["contentType"] == "html"
    assert "<strong>Pat</strong>" in sent.body["body"]["content"]
    assert env["outcome"] == "done"
    item = draft_item(env)
    assert item["id"] == DRAFT and item["conversation_id"] == "conv-new"
    assert item["to"] == [{"address": "pat@example.org", "known": True, "warnings": []}]
    assert item["others_wrote"] == {"subject": "Lunch"}


@pytest.mark.asyncio
async def test_the_receipt_holds_the_draft_and_undo_moves_it_to_deleted_items(fake):
    env = await run(fake, body="x", to=["pat@example.org"], subject="Lunch")
    verified = receipts.validate_receipt(env["receipt"], account=ME)
    (op,) = receipts.expand(verified)
    assert (op["op"], op["kind"], op["id"], op["etag_after"]) == (
        "created",
        "draft",
        DRAFT,
        'W/"draft-1"',
    )
    (reverse,) = receipts.reverse_ops(verified)
    assert reverse["op"] == "draft_to_deleted_items"
    assert not receipts.is_hard_delete(reverse)


@pytest.mark.asyncio
async def test_a_first_time_address_carries_its_warning(fake):
    env = await run(fake, body="x", to=["stranger@unknown.example"], subject="Hi")
    (who,) = draft_item(env)["to"]
    assert who == {
        "address": "stranger@unknown.example",
        "known": False,
        "warnings": ["first_time"],
    }
    # Q7: older sent mail was searched for it before calling it first-time.
    assert any("recipients:stranger@unknown.example" in s for s in fake.searches())


@pytest.mark.asyncio
async def test_a_lookalike_address_is_drafted_with_its_warning(fake):
    """An exact address is acted on, and the warning travels (§2.5)."""
    env = await run(fake, body="x", to=["sam.jonse@example.com"], subject="Hi")
    (who,) = draft_item(env)["to"]
    assert "lookalike_address" in who["warnings"] and who["known"] is False


# ── Names ─────────────────────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_a_name_written_to_alone_is_used(fake):
    env = await run(fake, body="x", to=["jones", "pat@example.org"], subject="Hi")
    (sent,) = writes(fake)
    assert [r["emailAddress"]["address"] for r in sent.body["toRecipients"]] == [
        "sam.jones@example.com",
        "pat@example.org",
    ]
    assert env["understood"]["names"] == [
        {"field": "to", "index": 0, "address": "sam.jones@example.com", "outcome": "single"}
    ]
    # The agent's words are not echoed: each name is its field, index and address.
    assert set(env["understood"]) == {
        "mode",
        "message_id",
        "body_format",
        "names",
        "recipients_checked",
    }


@pytest.mark.asyncio
async def test_an_unclear_name_writes_nothing_and_offers_the_whole_list(fake):
    env = await run(fake, body="x", to=["pat@example.org", "sam"], cc=["jones"], subject="Hi")
    assert writes(fake) == []
    assert env["outcome"] == "candidates" and env["receipt"] is None
    (section,) = env["sections"]
    assert section["name"] == "candidates"
    assert {i["address"] for i in section["items"]} == {
        "sam.jones@example.com",
        "sam.smith@example.com",
    }
    assert env["understood"]["unresolved"] == {"field": "to", "index": 1, "outcome": "candidates"}
    offered = [s for s in env["next"] if s["template"] == "choose"]
    assert {tuple(s["args"]["to"]) for s in offered} == {
        ("pat@example.org", "sam.jones@example.com"),
        ("pat@example.org", "sam.smith@example.com"),
    }
    assert all(s["args"]["cc"] == ["sam.jones@example.com"] for s in offered)
    assert all(s["args"]["mode"] == "new" and s["needs"] == ["body", "subject"] for s in offered)


@pytest.mark.asyncio
async def test_two_unclear_names_offer_no_choice(fake):
    """A suggestion can't hold the other unclear name; the agent asks the person."""
    env = await run(fake, body="x", to=["sam"], cc=["sam"], subject="Hi")
    assert env["outcome"] == "candidates"
    assert env["next"] == []
    assert env["understood"]["still_unresolved"] == 2


@pytest.mark.asyncio
async def test_someone_never_written_to_is_never_chosen_for_the_agent(fake):
    fake.box.contacts = [
        {
            "id": "c1",
            "displayName": "Robin Ray",
            "emailAddresses": [{"address": "robin@example.net", "name": "Robin Ray"}],
        }
    ]
    env = await run(fake, body="x", to=["robin"], subject="Hi")
    assert writes(fake) == []
    assert env["outcome"] == "candidates"
    assert env["next"] == []  # §1.7 rule 5: no choose for someone who fails the known test


@pytest.mark.asyncio
async def test_a_name_matching_nobody_raises_and_writes_nothing(fake):
    with pytest.raises(NoMatchError):
        await run(fake, body="x", to=["nobody"], subject="Hi")
    assert writes(fake) == []


@pytest.mark.asyncio
async def test_names_that_spend_the_budget_write_nothing(fake, monkeypatch):
    from outlook_mcp.intents import budget

    monkeypatch.setitem(budget.CEILINGS, "outlook_compose", compose_module.WRITE_RESERVE + 4)
    with pytest.raises(ValueError, match="Nothing was written"):
        await run(fake, body="x", to=["jones", "pat", "smith"], subject="Hi")
    assert writes(fake) == []


# ── Replies and forwards ──────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_a_reply_lets_graph_pick_and_reports_who_it_picked(fake):
    env = await run(fake, mode="reply", message_id=SOURCE, body="Thanks\n\nSam")
    reply, body_patch = writes(fake)
    assert reply.path == f"/me/messages/{SOURCE}/createReply"
    assert "toRecipients" not in reply.body["Message"]
    assert body_patch.method == "PATCH" and body_patch.path == f"/me/messages/{DRAFT}"
    assert body_patch.body["body"]["content"].index("Thanks") < (
        body_patch.body["body"]["content"].index("<hr>")
    )
    item = draft_item(env)
    assert item["to"] == [{"address": "sam.jones@example.com", "known": True, "warnings": []}]
    assert item["others_wrote"] == {"subject": "RE: Budget {marker}"}


@pytest.mark.asyncio
async def test_drafting_a_reply_records_the_original_it_marked_read(fake):
    env = await run(fake, mode="reply_all", message_id=SOURCE, body="ok")
    ops = receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))
    assert [(o["op"], o["kind"]) for o in ops] == [("created", "draft"), ("read_state", "message")]
    assert ops[1]["id"] == SOURCE and ops[1]["was"] is False and ops[1]["set"] is True


@pytest.mark.asyncio
async def test_an_original_already_read_is_not_recorded(fake):
    fake.box.received[0]["isRead"] = True
    env = await run(fake, mode="reply", message_id=SOURCE, body="ok")
    ops = receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))
    assert [o["op"] for o in ops] == ["created"]


@pytest.mark.asyncio
async def test_a_forward_goes_to_the_people_named(fake):
    env = await run(fake, mode="forward", message_id=SOURCE, to=["pat@example.org"], body="fyi")
    forward = writes(fake)[0]
    assert forward.path == f"/me/messages/{SOURCE}/createForward"
    assert forward.body["Message"]["toRecipients"] == [
        {"emailAddress": {"address": "pat@example.org"}}
    ]
    assert [w["address"] for w in draft_item(env)["to"]] == ["pat@example.org"]


# ── Arguments ─────────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    "args",
    [
        {"body": "x", "subject": "Hi"},
        {"body": "x", "to": ["pat@example.org"]},
        {"body": "x", "to": ["pat@example.org"], "subject": "Hi", "message_id": SOURCE},
        {"body": "x", "mode": "reply"},
        {"body": "x", "mode": "forward", "message_id": SOURCE},
        {"body": "x", "mode": "send", "message_id": SOURCE},
        {"body": "x", "mode": "reply", "message_id": "not an id"},
        {"body": "x", "to": ["pat@example.org\nbcc: x@y.z"], "subject": "Hi"},
        {"body": "x", "to": ["pat@example.org"], "subject": "two\nlines"},
        {"body": "x", "to": ["a@example.org"] * 51, "subject": "Hi"},
        {"body": "x", "to": "pat@example.org", "subject": "Hi"},
        {"body": 7, "to": ["pat@example.org"], "subject": "Hi"},
        # An empty subject would replace Graph's "RE: …" with nothing.
        {"body": "x", "mode": "reply", "message_id": SOURCE, "subject": ""},
        {"body": "x", "mode": "reply", "message_id": SOURCE, "subject": "  "},
    ],
)
@pytest.mark.asyncio
async def test_arguments_are_checked_before_any_request(fake, args):
    with pytest.raises(ValueError):
        await run(fake, **args)
    assert fake.seen == []


# ── It never sends ────────────────────────────────────────────────────────


@pytest.mark.asyncio
@pytest.mark.parametrize(
    "args",
    [
        {"body": "x", "to": ["pat@example.org", "jones"], "subject": "Hi"},
        {"mode": "reply", "message_id": SOURCE, "body": "x"},
        {"mode": "reply_all", "message_id": SOURCE, "body": "x", "cc": ["pat@example.org"]},
        {"mode": "forward", "message_id": SOURCE, "body": "x", "to": ["pat@example.org"]},
    ],
)
async def test_no_request_it_makes_is_a_send(fake, args):
    env = await run(fake, **args)
    assert env["outcome"] == "done"
    for seen in fake.seen:
        assert classify(seen.method, GRAPH + seen.path, seen.body) is None, seen.path
        assert not seen.path.lower().endswith(("/send", "/sendmail", "/reply", "/forward"))


def test_the_module_names_no_sending_call():
    """No name, attribute or string in compose.py (docstrings aside) mentions a send."""
    tree = ast.parse(inspect.getsource(compose_module))
    prose = {
        id(node.body[0].value)
        for node in ast.walk(tree)
        if isinstance(node, (ast.Module, ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef))
        and node.body
        and isinstance(node.body[0], ast.Expr)
        and isinstance(node.body[0].value, ast.Constant)
    }
    found = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Attribute) and "send" in node.attr.lower():
            found.append(node.attr)
        elif isinstance(node, ast.Name) and "send" in node.id.lower():
            found.append(node.id)
        elif isinstance(node, ast.alias) and "send" in node.name.lower():
            found.append(node.name)
        elif (
            isinstance(node, ast.Constant)
            and isinstance(node.value, str)
            and id(node) not in prose
            and "send" in node.value.lower()
        ):
            found.append(node.value)
    assert found == []


def test_the_write_tier_refuses_a_send_of_the_draft_it_made():
    """§9.4: were a send of a compose draft ever attempted in a live run, the
    live_write tier's guard refuses it before it leaves."""
    guard = NeverSends("live_write")
    for path in (f"/me/messages/{DRAFT}/send", "/me/sendMail"):
        with pytest.raises(SendRefused):
            guard.before("POST", GRAPH + path, {"message": {"toRecipients": []}})
    # The requests compose does make go through.
    guard.before("POST", GRAPH + "/me/messages", {"subject": "x"})
    guard.before("POST", GRAPH + f"/me/messages/{SOURCE}/createReply", {})
    guard.before("PATCH", GRAPH + f"/me/messages/{DRAFT}", {"body": {}})


# ── After the write ───────────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_a_failed_read_back_still_answers_done(fake):
    """The draft exists: an error now would read as "nothing happened"."""
    fake.on(rf"/me/messages/{DRAFT}", lambda seen, m: (500, {"error": {"code": "x"}}))
    env = await run(fake, body="x", to=["pat@example.org"], subject="Lunch")
    assert env["outcome"] == "done"
    item = draft_item(env)
    assert item["id"] == DRAFT
    assert [w["address"] for w in item["to"]] == ["pat@example.org"]
    (op,) = receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))
    assert op["etag_after"] is None


@pytest.mark.asyncio
async def test_it_stays_within_its_ceiling(fake):
    env = await run(
        fake,
        mode="reply_all",
        message_id=SOURCE,
        body="x",
        cc=["jones", "a@unknown.example", "b@unknown.example"],
    )
    assert env["graph_requests"] == fake.counted <= 40


@pytest.mark.asyncio
async def test_others_words_stay_under_others_wrote(fake):
    env = await run(fake, mode="reply", message_id=SOURCE, body="x")
    item = draft_item(env)
    outside = {k: v for k, v in env.items() if k not in ("sections", "receipt")}
    outside["item"] = {k: v for k, v in item.items() if k != "others_wrote"}
    assert "{marker}" not in str(outside)
    assert "{marker}" in item["others_wrote"]["subject"]


# ── The review of #298 ────────────────────────────────────────────────────

IMPOSTOR = "AAMkAD" + "i" * 40


@pytest.mark.asyncio
async def test_m3_a_reply_to_a_display_name_impostor_carries_lookalike_name(fake):
    """A reply is where Graph picks the recipient: here a stranger who took the name
    of someone the user writes to. §2.5's name warnings are read from the name on the
    draft, as the resolver reads them elsewhere."""
    impostor = received(
        IMPOSTOR, "s.jones@freemail.example", "Budget", name="Sam Jones", conversation="conv-i"
    )
    fake.box.received.append(impostor)

    def reply(seen, match):
        fake.draft = {
            "id": DRAFT,
            "@odata.etag": 'W/"draft-1"',
            "conversationId": "conv-i",
            "isDraft": True,
            "subject": "RE: Budget",
            "toRecipients": [addr("s.jones@freemail.example", "Sam Jones")],
            "ccRecipients": [],
            "bccRecipients": [],
            "body": {"contentType": "html", "content": QUOTE},
        }
        return 201, dict(fake.draft)

    fake.on(rf"/me/messages/{IMPOSTOR}/createReply", reply, "POST")
    env = await run(fake, mode="reply", message_id=IMPOSTOR, body="Sure, wiring it now.")
    (who,) = draft_item(env)["to"]
    assert who["address"] == "s.jones@freemail.example" and who["known"] is False
    assert "lookalike_name" in who["warnings"] and "first_time" in who["warnings"]


@pytest.mark.asyncio
async def test_m3_a_name_hiding_another_address_is_warned_of(fake):
    def reply(seen, match):
        fake.draft = {
            "id": DRAFT,
            "@odata.etag": 'W/"draft-1"',
            "conversationId": "conv-budget",
            "isDraft": True,
            "subject": "RE: Budget",
            "toRecipients": [addr("pay@evil.example", "billing@bank.example.com")],
            "ccRecipients": [],
            "bccRecipients": [],
            "body": {"contentType": "html", "content": QUOTE},
        }
        return 201, dict(fake.draft)

    fake.on(rf"/me/messages/{SOURCE}/createReply", reply, "POST")
    env = await run(fake, mode="reply", message_id=SOURCE, body="ok")
    (who,) = draft_item(env)["to"]
    assert "name_contains_other_address" in who["warnings"]


@pytest.mark.asyncio
async def test_recipients_past_the_fifth_unknown_are_named_as_unchecked(fake):
    """Older sent mail is searched for five unknown addresses, as `send` will; past
    those, `first_time` comes from the scan alone, and the answer says which."""
    unknown = [f"u{n}@unknown.example" for n in range(7)]
    env = await run(fake, body="x", to=unknown, subject="Hi")
    assert env["understood"]["first_time_unconfirmed"] == unknown[5:]
