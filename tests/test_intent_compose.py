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
import re
from datetime import datetime, timezone

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import NoMatchError
from outlook_mcp.intents import compose as compose_module
from outlook_mcp.intents import draft_summary, ids, receipts, shapes, transport
from outlook_mcp.intents.compose import compose
from outlook_mcp.intents.ids import IdFamily
from tests.intent_fakes import (
    GRAPH,
    ME,
    WELL_KNOWN,
    FakeGraph,
    Mailbox,
    addr,
    letter,
    received,
)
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
    monkeypatch.setattr(draft_summary, "HANDLES", draft_summary.DraftHandles())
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
            "parentFolderId": WELL_KNOWN["drafts"],
            "from": addr(ME),
            "subject": seen.body.get("subject"),
            "toRecipients": seen.body.get("toRecipients") or [],
            "ccRecipients": seen.body.get("ccRecipients") or [],
            "bccRecipients": seen.body.get("bccRecipients") or [],
            "replyTo": [],
            "body": seen.body.get("body"),
            "bodyPreview": "a preview {marker}",
            "singleValueExtendedProperties": list(
                seen.body.get("singleValueExtendedProperties") or []
            ),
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
            "parentFolderId": WELL_KNOWN["drafts"],
            "from": addr(ME),
            "subject": message.get("subject") or "RE: Budget {marker}",
            "toRecipients": message.get("toRecipients") or [addr("sam.jones@example.com")],
            "ccRecipients": message.get("ccRecipients") or [],
            "bccRecipients": message.get("bccRecipients") or [],
            "replyTo": [],
            "body": {"contentType": "html", "content": QUOTE},
            "bodyPreview": "the original {marker}",
            "singleValueExtendedProperties": [],
        }
        return 201, dict(graph.draft)

    def patch(seen, match):
        # Graph keeps each hidden property by its id: a PATCH of one leaves the others.
        written = dict(seen.body)
        properties = {
            p["id"].casefold(): p for p in graph.draft.get("singleValueExtendedProperties") or []
        }
        for prop in written.pop("singleValueExtendedProperties", None) or []:
            properties[prop["id"].casefold()] = prop
        graph.draft.update(written)
        graph.draft["singleValueExtendedProperties"] = list(properties.values())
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


def _is_seal(seen) -> bool:
    """The PATCH that marks the draft as compose's (§12.12): the seal and nothing else."""
    body = seen.body or {}
    return (
        seen.method == "PATCH"
        and list(body) == ["singleValueExtendedProperties"]
        and [p["id"] for p in body["singleValueExtendedProperties"]]
        == [draft_summary.COMPOSE_PROPERTY_ID]
    )


def writes(fake):
    """Every request that makes the draft: a batch of reads and an id translation don't,
    and the seal is `seals`'."""
    reads = ("/$batch", "/me/translateExchangeIds")
    return [
        s
        for s in fake.seen
        if s.method in ("POST", "PATCH") and s.path not in reads and not _is_seal(s)
    ]


def seals(fake):
    return [s for s in fake.seen if _is_seal(s)]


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
    # The version is read after the seal's PATCH (§12.12), so undo still matches.
    assert (op["op"], op["kind"], op["id"], op["etag_after"]) == (
        "created",
        "draft",
        DRAFT,
        'W/"draft-2"',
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


# What compose.py may name with "send" in it (7b): its answer's `ready_to_send`, the
# `send_at` a draft holds, and the `next` suggestion naming `outlook_send` (template
# "send"), each data, never a call. Nothing here sends:
# `test_no_request_it_makes_is_a_send` checks every request on the wire.
SEND_WORDS_ALLOWED = ("ready_to_send", "outlook_send", "send_at")


def _names_a_send(text: str) -> bool:
    """Whether ``text`` names a send beyond those words, each taken only whole."""
    if text == "send":  # the `next` template's name
        return False
    rest = re.sub(r"\b(?:" + "|".join(SEND_WORDS_ALLOWED) + r")\b", "", text)
    return "send" in rest.lower()


def test_the_module_names_no_sending_call():
    """No name, attribute or string in compose.py (docstrings aside) mentions a send,
    apart from the few words above, each the name of data, never a call."""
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
    assert [f for f in found if _names_a_send(f)] == []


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
    # Unread, it can't be vouched for: no summary, and the answer says why.
    assert env["ready_to_send"] is None and env["understood"]["not_ready"] == "unread"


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
    """Under `others_wrote`, and in `ready_to_send`'s summary only inside a line's one
    «…» slot (§5.1, §9.3): the subject and the start of the text, a reply's quoting the
    sender's."""
    env = await run(fake, mode="reply", message_id=SOURCE, body="x")
    item = draft_item(env)
    outside = {k: v for k, v in env.items() if k not in ("sections", "receipt", "ready_to_send")}
    outside["item"] = {k: v for k, v in item.items() if k != "others_wrote"}
    assert "{marker}" not in str(outside)
    assert "{marker}" in item["others_wrote"]["subject"]
    lines = env["ready_to_send"]["summary"]
    for line in lines:
        before, _, rest = line.partition("«")
        inside, _, after = rest.partition("»")
        assert "{marker}" not in before + after, line
    assert any("{marker}" in line for line in lines)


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


# ── 7b step 1: the seal, `ready_to_send` and `send_at` (§12.12) ───────────

SEND_TOOLS = frozenset({"outlook_compose", "outlook_send"})


@pytest.mark.parametrize(
    "args",
    [
        {"body": "x", "to": ["pat@example.org"], "subject": "Lunch"},
        {"mode": "reply", "message_id": SOURCE, "body": "x"},
        {"mode": "forward", "message_id": SOURCE, "body": "x", "to": ["pat@example.org"]},
    ],
)
@pytest.mark.asyncio
async def test_every_draft_is_sealed_for_this_account_and_this_id(fake, args):
    """One PATCH after the draft exists, of the seal and nothing else (§12.12): the
    only way outlook_send knows the draft is compose's."""
    await run(fake, **args)
    (seal,) = seals(fake)
    (prop,) = seal.body["singleValueExtendedProperties"]
    assert seal.path == f"/me/messages/{DRAFT}"
    assert draft_summary.seal_verifies(prop["value"], ME, DRAFT)
    assert not draft_summary.seal_verifies(prop["value"], ME, SOURCE)
    # The seal goes on before the draft is read back.
    order = [s for s in fake.seen if s is seal or s.path == "/$batch"]
    assert order[0] is seal


@pytest.mark.asyncio
async def test_the_read_back_reads_what_send_reads_in_one_request(fake):
    """The draft with its hidden properties and its body as HTML, its files and Drafts'
    id, in one batch, so the summary is computed from what outlook_send reads."""
    await run(fake, body="x", to=["pat@example.org"], subject="Lunch")
    batched = [
        s
        for s in fake.seen
        if s.in_batch and s.path.startswith(("/me/messages/", "/me/mailFolders/drafts"))
    ]
    paths = {s.path for s in batched}
    assert paths == {
        f"/me/messages/{DRAFT}",
        f"/me/messages/{DRAFT}/attachments",
        "/me/mailFolders/drafts",
    }
    (draft,) = [s for s in batched if s.path == f"/me/messages/{DRAFT}"]
    assert draft.params["$expand"] == draft_summary.EXPAND
    assert draft.params["$select"].startswith(draft_summary.DRAFT_SELECT)
    assert all('outlook.body-content-type="html"' in s.headers["prefer"] for s in batched)


@pytest.mark.asyncio
async def test_ready_to_send_is_the_summary_send_accepts(fake):
    env = await run(fake, body="Hi", to=["pat@example.org", "new@unknown.example"], subject="Lunch")
    content = fake.draft["body"]["content"]
    handle = env["ready_to_send"]["handle"]
    assert env["ready_to_send"] == {
        "summary": [
            "Can't be undone: send this email now",
            "Subject: «Lunch»",
            "To: pat@example.org, new@unknown.example (first time)",
            "No files",
            f"Text «a preview {{marker}}» check {draft_summary.text_check(content)}",
        ],
        "handle": handle,
    }
    assert "not_ready" not in env["understood"]
    # The handle, never the Graph id, is what outlook_send takes (decided after P-UI1):
    # 22 random characters that map to this draft, for this account, in this process.
    assert shapes.is_plan_id(handle) and DRAFT not in handle
    assert draft_summary.HANDLES.draft_for(handle, ME, NOW) == DRAFT
    assert draft_item(env)["id"] == DRAFT  # the draft's own id stays in its item


@pytest.mark.asyncio
async def test_next_offers_send_only_when_it_is_loaded(fake):
    env = await run(fake, body="x", to=["pat@example.org"], subject="Lunch")
    assert env["next"] == []
    env = await compose(
        fake.graph_client(),
        body="x",
        to=["pat@example.org"],
        subject="Lunch",
        config=Config(),
        signed_in=ME,
        loaded_tools=SEND_TOOLS,
        now=NOW,
    )
    assert env["next"] == [
        {
            "template": "send",
            "tool": "outlook_send",
            "args": {"handle": env["ready_to_send"]["handle"]},
            "needs": ["summary"],
        }
    ]


@pytest.mark.asyncio
async def test_a_seal_that_cannot_be_written_leaves_ready_to_send_null(fake):
    """The draft stays, for the person to send from Outlook; nothing fails the call."""
    plain = next(r.handler for r in fake.routes if r.method == "PATCH")

    def refuse_the_seal(seen, match):
        if _is_seal(seen):
            return 500, {"error": {"code": "InternalServerError"}}
        return plain(seen, match)

    fake.on(rf"/me/messages/{DRAFT}", refuse_the_seal, "PATCH")
    env = await compose(
        fake.graph_client(),
        body="x",
        to=["pat@example.org"],
        subject="Lunch",
        config=Config(),
        signed_in=ME,
        loaded_tools=SEND_TOOLS,
        now=NOW,
    )
    assert env["outcome"] == "done" and draft_item(env)["id"] == DRAFT
    assert env["ready_to_send"] is None
    assert env["understood"]["not_ready"] == "unsealed"
    assert env["next"] == [] and env["receipt"] is not None
    assert len(draft_summary.HANDLES) == 0  # no handle for a draft send would refuse


@pytest.mark.asyncio
async def test_a_draft_that_cannot_be_shown_whole_is_not_ready(fake):
    many = [f"person.number.{n}@example.org" for n in range(30)]
    env = await run(fake, body="x", to=many, subject="Lunch")
    assert env["ready_to_send"] is None
    assert env["understood"]["not_ready"] == "unshowable"
    assert "approval shows 8" in env["understood"]["not_ready_why"]
    assert len(draft_summary.HANDLES) == 0


@pytest.mark.asyncio
async def test_a_draft_that_needs_a_ninth_line_is_not_ready(fake):
    """8 lines at most (after P-UI1 on Claude Code 2.1.346). Each first-time address
    takes a line of its own: four, with "can't be undone", the subject, the files and the
    text, make eight; a fifth would be the ninth, and no recipient is ever left out to
    make room."""
    four = [f"person{n}@unknown.example" for n in range(4)]
    env = await run(fake, body="x", to=four, subject="Lunch")
    assert len(env["ready_to_send"]["summary"]) == 8
    env = await run(fake, body="x", to=[*four, "person4@unknown.example"], subject="Lunch")
    assert env["ready_to_send"] is None
    assert env["understood"]["not_ready"] == "unshowable"
    assert "needs 9 lines, and an approval shows 8" in env["understood"]["not_ready_why"]


@pytest.mark.asyncio
async def test_a_reply_graph_addressed_to_no_valid_address_is_not_ready(fake):
    def reply(seen, match):
        fake.draft = {
            "id": DRAFT,
            "@odata.etag": 'W/"draft-1"',
            "conversationId": "conv-budget",
            "isDraft": True,
            "parentFolderId": WELL_KNOWN["drafts"],
            "subject": "RE: Budget",
            "toRecipients": [addr("not-an-address", "Sam")],
            "ccRecipients": [],
            "bccRecipients": [],
            "body": {"contentType": "html", "content": QUOTE},
            "bodyPreview": "x",
            "singleValueExtendedProperties": [],
        }
        return 201, dict(fake.draft)

    fake.on(rf"/me/messages/{SOURCE}/createReply", reply, "POST")
    env = await run(fake, mode="reply", message_id=SOURCE, body="ok")
    assert env["ready_to_send"] is None
    assert env["understood"]["not_ready"] == "not_sendable"
    assert "not-an-address" not in env["understood"]["not_ready_why"]


@pytest.mark.asyncio
async def test_older_sent_mail_is_searched_in_sorted_order_as_send_searches_it(fake):
    """The same five, in the same order, as outlook_send: the marks agree."""
    to = ["z@unknown.example", "a@unknown.example", "m@unknown.example"]
    await run(fake, body="x", to=to, subject="Hi")
    assert fake.searches() == [f'"recipients:{a}"' for a in sorted(to)]


@pytest.mark.parametrize(
    ("send_at", "utc"),
    [("2026-12-04T09:00", "2026-12-04T09:00:00Z"), ("+2h", "2026-12-03T19:00:00Z")],
)
@pytest.mark.asyncio
async def test_a_send_time_is_written_on_a_new_draft(fake, send_at, utc):
    env = await run(fake, body="x", to=["pat@example.org"], subject="Lunch", send_at=send_at)
    (created,) = writes(fake)
    assert created.body["singleValueExtendedProperties"] == [
        {"id": draft_summary.SEND_TIME_PROPERTY_ID, "value": utc}
    ]
    assert env["understood"]["send_at"] == utc
    assert env["ready_to_send"]["summary"][0].startswith("Can't be undone: send this email on ")
    assert env["ready_to_send"]["summary"][1] == "Times in UTC"


@pytest.mark.asyncio
async def test_a_send_time_goes_in_a_replys_body_patch(fake):
    env = await run(
        fake, mode="reply", message_id=SOURCE, body="Thanks", send_at="2026-12-05T08:30"
    )
    _, body_patch = writes(fake)
    assert {"id": draft_summary.SEND_TIME_PROPERTY_ID, "value": "2026-12-05T08:30:00Z"} in (
        body_patch.body["singleValueExtendedProperties"]
    )
    assert "body" in body_patch.body
    assert env["ready_to_send"]["summary"][0] == (
        "Can't be undone: send this email on Sat 5 Dec 2026 at 08:30"
    )


@pytest.mark.parametrize(
    "send_at",
    ["2026-12-04", "+2m", "+31d", "soon", "2026-12-03T16:00", 7],
)
@pytest.mark.asyncio
async def test_a_send_time_out_of_range_is_refused_before_any_request(fake, send_at):
    """An instant, 5 minutes to 30 days ahead (§12.12)."""
    with pytest.raises(ValueError):
        await run(fake, body="x", to=["pat@example.org"], subject="Lunch", send_at=send_at)
    assert fake.seen == []


def test_the_send_name_check_still_sees_a_send():
    """Control for `test_the_module_names_no_sending_call`'s allowance."""
    for text in ("/me/messages/x/send", "sendMail", "send_draft", "outlook_send_draft"):
        assert _names_a_send(text), text
    for text in ("ready_to_send", "send_at", "outlook_send", "send"):
        assert not _names_a_send(text), text
