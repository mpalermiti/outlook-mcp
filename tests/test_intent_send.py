"""``outlook_send``: one draft compose made, sent exactly as its summary reads (§9.3, §12.7).

What these hold, row by row of §9.3 and §12.7's test list:

- **The gates** come before any request: ``read_only``, ``mail_send``, the arguments
  and the sign-in. The fake records nothing.
- **The handle** (decided after P-UI1): ``outlook_send`` takes compose's short handle,
  never the Graph id. One unknown, expired, of another account or from before a restart
  is ``not_composed`` before any request; one for another draft sends only that draft,
  through every check.
- **Each row of the check table** refuses before anything is written: not a draft in
  Drafts, not compose's (no seal, a copy, a restart, another account), being sent,
  not sendable, not showable whole, and a summary that differs, named by its parts
  and never by its lines.
- **B1, the double send** (review of #309): two calls on one draft in one server, one
  held between its read and its PATCH, send once; the draft and its files are read
  again after the mark, and a file or recipient added in between refuses the send
  and takes the mark off; a mark that isn't this call's is never taken off.
- **The send** goes once: a 429 is sent again, a 5xx or no answer never is, and says
  the message may have gone, leaving the mark; a 4xx takes the mark off.
- **The summary**: 62 columns, 8 lines (after P-UI1), every recipient by address with its mark,
  a lookalike's two lines, a send time and its zone, the files, and the text's check.
- **compose and send agree**: ``ready_to_send`` round-trips.
"""

from __future__ import annotations

import asyncio
import pickle
import secrets
import unicodedata
from datetime import datetime, timedelta, timezone

import httpx
import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import (
    MESSAGE_MAY_HAVE_BEEN_SENT,
    AuthRequiredError,
    GraphAPIError,
    PermissionDeniedError,
    ReadOnlyError,
    SendMismatchError,
)
from outlook_mcp.intents import draft_summary as drafts
from outlook_mcp.intents import ids, keys, plans, receipts, shapes, transport
from outlook_mcp.intents import send as send_module
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.compose import compose
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.people import build_sent_table
from outlook_mcp.intents.resolver import open_lookup
from outlook_mcp.intents.says import SAYS_MAX_LINES, display_width, slot_line
from outlook_mcp.intents.send import send
from outlook_mcp.intents.store import MAX_ENTRIES
from outlook_mcp.intents.undo import plan_undo
from tests.approval_prompt_model import drawn_width
from tests.intent_fakes import ME, FakeGraph, Mailbox, error, letter
from tests.intent_send_fakes import (
    DELETED_ID,
    DRAFT,
    SOURCE,
    DraftBox,
    draft_row,
    file,
)
from tests.live_guard import classify

NOW = datetime(2026, 12, 8, 17, 0, tzinfo=timezone.utc)
ZONE = "America/Los_Angeles"
CONFIG = Config(timezone=ZONE)
OTHER = "AAMkAD" + "o" * 40
BODY = "<html><body><p>Hi Pat</p></body></html>"
CHECK = drafts.text_check(BODY)
# The summary of the plain draft `draft_row()` makes, to someone written to.
PLAIN = [
    "Can't be undone: send this email now",
    "Subject: «Lunch»",
    "To: pat@example.org",
    "No files",
    f"Text «Hi Pat» check {CHECK}",
]


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    monkeypatch.setattr(send_module, "_SENDING", set())
    monkeypatch.setattr(send_module, "_UNSENT", {})
    monkeypatch.setattr(drafts, "HANDLES", drafts.DraftHandles())
    graph.box = Mailbox(
        sent=[
            letter(["pat@example.org"], sent="2026-11-20T10:00:00Z"),
            letter([("sam.jones@example.com", "Sam Jones")], sent="2026-11-19T10:00:00Z"),
            letter(["kim@example.net"], sent="2026-11-18T10:00:00Z"),
        ]
    )
    graph.box.install(graph)
    graph.drafts = DraftBox(graph).install()
    return graph


async def call(
    fake, summary=None, draft_id=DRAFT, *, handle=None, config=CONFIG, signed_in=ME, now=NOW
):
    """A send of ``draft_id`` under the handle compose would have handed out for it, or
    under ``handle`` as given."""
    if handle is None:
        handle = drafts.HANDLES.issue(ME, draft_id, NOW)
    return await send(
        fake.graph_client(),
        summary=PLAIN if summary is None else summary,
        handle=handle,
        config=config,
        signed_in=signed_in,
        now=now,
    )


async def ready_lines(fake, draft_id=DRAFT, *, now=NOW) -> list[str]:
    """The summary compose would hand out for the draft as it stands: compose's own
    read-back through ``draft_summary.readiness``, then the fake's record cleared."""
    async with open_lookup(
        fake.graph_client(), RequestBudget(40), now=now, zone=ZONE, signed_in=ME
    ) as lookup:
        read = await lookup.graph.get_many(
            [*drafts.draft_reads(draft_id), drafts.DRAFTS_READ], prefer=drafts.HTML
        )
        table = await lookup.sent_table()
        draft = drafts.read_draft(read[0], read[1])
        unknown = drafts.unknown_recipients(draft.recipients, table)
        letters = await drafts.letters_to(lookup.graph, unknown[: drafts.LETTERS_CHECKED])
        lines, not_ready, why = drafts.readiness(
            read, table, letters, draft_id=draft_id, account=ME, zone=ZONE, now=now
        )
    assert lines is not None, (not_ready, why)
    fake.seen.clear()
    return lines


def writes(fake) -> list:
    """Every request that writes or sends: a batch of reads doesn't."""
    return [s for s in fake.seen if s.method in ("POST", "PATCH", "DELETE") and s.path != "/$batch"]


def marks_put_on(fake) -> list[str]:
    """The values each PATCH wrote to IntentSend, in order ("" takes it off)."""
    found = []
    for seen in fake.seen:
        if seen.method != "PATCH":
            continue
        for prop in (seen.body or {}).get("singleValueExtendedProperties") or []:
            if prop["id"] == drafts.SEND_PROPERTY_ID:
                found.append(prop["value"])
    return found


async def refused(fake, code, summary=None, draft_id=DRAFT, **kwargs) -> SendMismatchError:
    with pytest.raises(SendMismatchError) as caught:
        await call(fake, summary, draft_id, **kwargs)
    assert caught.value.code == code, str(caught.value)
    return caught.value


# ── The gates, before any request ─────────────────────────────────────────


@pytest.mark.asyncio
async def test_read_only_refuses_before_any_request(fake):
    fake.drafts.add(draft_row())
    with pytest.raises(ReadOnlyError):
        await call(fake, config=Config(timezone=ZONE, read_only=True))
    assert fake.seen == []


@pytest.mark.asyncio
async def test_a_withheld_mail_send_refuses_before_any_request(fake):
    fake.drafts.add(draft_row())
    with pytest.raises(PermissionDeniedError, match="mail_send"):
        await call(fake, config=Config(timezone=ZONE, allow_categories=["mail_drafts"]))
    assert fake.seen == []


@pytest.mark.parametrize(
    ("summary", "handle"),
    [
        ("Can't be undone: send this email now", None),
        ([], None),
        (["x"] * 9, None),  # 8 lines at most (after P-UI1 on Claude Code 2.1.346)
        ([7], None),
        (PLAIN, "not a handle"),
        (PLAIN, 7),
        (PLAIN, ""),
        (PLAIN, DRAFT),  # the Graph id is no longer the argument
    ],
)
@pytest.mark.asyncio
async def test_bad_arguments_refuse_before_any_request(fake, summary, handle):
    fake.drafts.add(draft_row())
    with pytest.raises(ValueError):
        await call(fake, summary, handle=handle)
    assert fake.seen == []


@pytest.mark.asyncio
async def test_no_sign_in_refuses_before_any_request(fake):
    with pytest.raises(AuthRequiredError):
        await call(fake, signed_in=None)
    assert fake.seen == []


# ── The handle (decided after P-UI1) ──────────────────────────────────────


@pytest.mark.asyncio
async def test_an_unknown_handle_is_refused_before_any_request(fake):
    fake.drafts.add(draft_row())
    refusal = await refused(fake, "not_composed", handle=secrets.token_urlsafe(16))
    assert "outlook_compose" in str(refusal) and "outlook_send_draft" not in str(refusal)
    assert fake.seen == []


@pytest.mark.asyncio
async def test_an_expired_handle_is_refused_before_any_request(fake):
    """A handle lasts as long as a plan: 15 minutes from compose's answer."""
    fake.drafts.add(draft_row())
    handle = drafts.HANDLES.issue(ME, DRAFT, NOW)
    almost = NOW + drafts.HANDLE_TTL - timedelta(seconds=1)
    assert drafts.HANDLES.draft_for(handle, ME, almost) == DRAFT
    refusal = await refused(fake, "not_composed", handle=handle, now=NOW + drafts.HANDLE_TTL)
    assert "15 minutes" in str(refusal)
    assert fake.seen == []
    assert drafts.HANDLES.draft_for(handle, ME, almost) is None  # gone, not just late


@pytest.mark.asyncio
async def test_a_handle_sends_only_the_draft_it_was_made_for(fake):
    """A handle for another draft: every read, the mark and the send go to that draft,
    and every check runs on it. Its summary isn't the one given, so nothing is sent,
    and the draft the summary describes is never touched."""
    fake.drafts.add(draft_row())
    fake.drafts.add(draft_row(OTHER, subject="Dinner"))
    other = drafts.HANDLES.issue(ME, OTHER, NOW)
    refusal = await refused(fake, "send_mismatch", PLAIN, handle=other)
    assert "subject" in str(refusal)
    assert all(DRAFT not in s.path for s in fake.seen)
    assert any(OTHER in s.path for s in fake.seen)
    assert writes(fake) == [] and fake.drafts.posts == []


@pytest.mark.asyncio
async def test_a_handle_for_another_draft_still_needs_that_drafts_seal(fake):
    """The handle only names the draft: the seal, the reads and the summary still decide."""
    fake.drafts.add(draft_row(OTHER, sealed_for=None))
    other = drafts.HANDLES.issue(ME, OTHER, NOW)
    await refused(fake, "not_composed", handle=other)
    assert writes(fake) == []


@pytest.mark.asyncio
async def test_after_a_restart_a_handle_is_unknown(fake, monkeypatch):
    fake.drafts.add(draft_row())
    handle = drafts.HANDLES.issue(ME, DRAFT, NOW)
    monkeypatch.setattr(drafts, "HANDLES", drafts.DraftHandles())  # a restart: none kept
    refusal = await refused(fake, "not_composed", handle=handle)
    assert "restart" in str(refusal)
    assert fake.seen == []


@pytest.mark.asyncio
async def test_a_handle_belongs_to_the_account_that_composed(fake):
    fake.drafts.add(draft_row())
    theirs = drafts.HANDLES.issue("someone@example.com", DRAFT, NOW)
    await refused(fake, "not_composed", handle=theirs)
    assert fake.seen == []
    ours = drafts.HANDLES.issue(ME.upper(), DRAFT, NOW)  # an address, compared casefolded
    assert (await call(fake, handle=ours))["outcome"] == "sent"


@pytest.mark.asyncio
async def test_a_handle_keeps_its_draft_claimed_and_marked_as_before(fake):
    """Two calls at once under two handles for one draft still send once: the claim
    is the draft's, not the handle's (review of #309, B1)."""
    fake.drafts.add(draft_row())
    first, second = (drafts.HANDLES.issue(ME, DRAFT, NOW) for _ in range(2))
    assert first != second
    fake.delays.append((lambda s: s.path == "/$batch" or s.in_batch, 0.05))
    outcomes = await asyncio.gather(
        call(fake, handle=first), call(fake, handle=second), return_exceptions=True
    )
    refusals = [o for o in outcomes if isinstance(o, SendMismatchError)]
    assert [r.code for r in refusals] == ["send_in_progress"], outcomes
    assert fake.drafts.sent == [DRAFT]


def test_the_handle_store_is_bounded_like_the_plan_store():
    assert drafts.HANDLE_TTL == plans.PLAN_TTL
    assert drafts.HANDLES_MAX == MAX_ENTRIES
    handles = drafts.DraftHandles()
    issued = [handles.issue(ME, f"AAMkDraft{n:03d}", NOW) for n in range(MAX_ENTRIES + 1)]
    assert len(set(issued)) == len(issued) and all(shapes.is_plan_id(h) for h in issued)
    assert len(handles) == MAX_ENTRIES
    assert handles.draft_for(issued[0], ME, NOW) is None  # the oldest went first
    assert handles.draft_for(issued[-1], ME, NOW) == f"AAMkDraft{MAX_ENTRIES:03d}"


def test_the_handle_store_never_leaves_the_process():
    handles = drafts.DraftHandles()
    handles.issue(ME, DRAFT, NOW)
    with pytest.raises(TypeError):
        pickle.dumps(handles)
    assert DRAFT not in repr(handles) and ME not in repr(handles)
    drafts._forget_handles_after_fork()
    assert len(drafts.HANDLES) == 0


# ── A send ────────────────────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_a_draft_is_sent_as_its_summary_reads(fake):
    fake.drafts.add(draft_row())
    assert await ready_lines(fake) == PLAIN
    env = await call(fake)
    assert env["outcome"] == "sent" and env["tool"] == "outlook_send"
    assert fake.drafts.posts == [DRAFT] and fake.drafts.sent == [DRAFT]
    assert env["understood"] == {"draft_id": DRAFT}
    assert env["sections"] == [] and env["next"] == []
    assert env["graph_requests"] == fake.counted <= 17
    # The receipt: one cannot_undo entry, the send, and nothing undo can reverse.
    verified = receipts.validate_receipt(env["receipt"], account=ME)
    assert verified.data["cannot_undo"] == [{"what": "a sent message", "ref": DRAFT}]
    assert receipts.expand(verified) == []


@pytest.mark.asyncio
async def test_the_mark_goes_on_before_the_send_and_the_draft_is_read_again_after(fake):
    """§9.3 steps 5 to 7 (review of #309, B1): the PATCH's reply carries neither the
    property it set nor the files, so the draft and its files are read again."""
    fake.drafts.add(draft_row())
    await call(fake)
    order = [
        ("PATCH" if s.method == "PATCH" else "SEND" if s.path.endswith("/send") else "READ", s.path)
        for s in fake.seen
        if s.path.startswith(f"/me/messages/{DRAFT}")
    ]
    kinds = [k for k, _ in order]
    assert kinds == ["READ", "READ", "PATCH", "READ", "READ", "SEND"]
    reread = [p for k, p in order[3:5]]
    assert reread == [f"/me/messages/{DRAFT}", f"/me/messages/{DRAFT}/attachments"]
    (marker,) = marks_put_on(fake)
    assert fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID) == marker


@pytest.mark.asyncio
async def test_the_mark_is_one_property_and_nothing_else(fake):
    fake.drafts.add(draft_row())
    await call(fake)
    (patch,) = [s for s in fake.seen if s.method == "PATCH"]
    (prop,) = patch.body["singleValueExtendedProperties"]
    assert list(patch.body) == ["singleValueExtendedProperties"]
    assert prop["id"] == drafts.SEND_PROPERTY_ID
    token, _, stamp = prop["value"].partition(":")
    assert len(token) == 22 and stamp == "2026-12-08T17:00:00Z"


@pytest.mark.asyncio
async def test_the_reads_ask_for_the_body_as_html_and_the_hidden_properties(fake):
    fake.drafts.add(draft_row())
    await call(fake)
    (read, *_) = [s for s in fake.seen if s.path == f"/me/messages/{DRAFT}" and s.method == "GET"]
    assert 'outlook.body-content-type="html"' in read.headers["prefer"]
    assert read.params["$expand"] == drafts.EXPAND
    assert read.params["$select"] == drafts.DRAFT_SELECT
    assert all(name in read.params["$expand"] for name in ("IntentSend", "IntentCompose", "0x3FEF"))


@pytest.mark.asyncio
async def test_no_request_but_the_one_send_is_a_send(fake):
    fake.drafts.add(draft_row())
    await call(fake)
    sends = [
        s
        for s in fake.seen
        if classify(s.method, "https://graph.microsoft.com/v1.0" + s.path, s.body)
    ]
    assert [s.path for s in sends] == [f"/me/messages/{DRAFT}/send"]


@pytest.mark.asyncio
async def test_a_draft_with_a_send_time_is_scheduled(fake):
    fake.drafts.add(draft_row(send_time="2026-12-09T17:00:00Z"))
    lines = await ready_lines(fake)
    assert lines[:2] == [
        "Can't be undone: send this email on Wed 9 Dec 2026 at 09:00",
        "Times in America/Los_Angeles",
    ]
    env = await call(fake, lines)
    assert env["outcome"] == "scheduled"
    assert env["understood"]["send_at"] == "2026-12-09T17:00:00Z"
    assert "deleting it in Outlook" in env["understood"]["until_then"]


@pytest.mark.asyncio
async def test_undo_has_nothing_to_reverse_in_a_send_receipt(fake):
    fake.drafts.add(draft_row())
    env = await call(fake)
    fake.seen.clear()
    plan = await plan_undo(fake.graph_client(), receipt=env["receipt"], config=CONFIG, signed_in=ME)
    assert plan["outcome"] == "nothing_to_do" and plan["plan_id"] is None
    (left,) = plan["sections"][0]["items"]
    assert left["reason"] == "cannot_undo" and left["ref"] == DRAFT


# ── ready_to_send round-trips ─────────────────────────────────────────────


@pytest.mark.asyncio
async def test_compose_and_send_agree_on_a_new_draft(fake):
    made = await compose(
        fake.graph_client(),
        body="Hi **Pat**",
        to=["pat@example.org", "new@unknown.example"],
        subject="Lunch",
        config=CONFIG,
        signed_in=ME,
        loaded_tools=frozenset({"outlook_compose", "outlook_send"}),
        now=NOW,
    )
    ready = made["ready_to_send"]
    assert set(ready) == {"summary", "handle"} and shapes.is_plan_id(ready["handle"])
    assert drafts.HANDLES.draft_for(ready["handle"], ME, NOW) == DRAFT
    assert "To: pat@example.org, new@unknown.example (first time)" in ready["summary"]
    assert made["next"] == [
        {
            "template": "send",
            "tool": "outlook_send",
            "args": {"handle": ready["handle"]},
            "needs": ["summary"],
        }
    ]
    env = await call(fake, ready["summary"], handle=ready["handle"])
    assert env["outcome"] == "sent" and fake.drafts.sent == [DRAFT]


@pytest.mark.asyncio
async def test_compose_and_send_agree_on_a_reply(fake):
    fake.drafts.source("kim@example.net")
    made = await compose(
        fake.graph_client(),
        body="Thanks",
        mode="reply",
        message_id=SOURCE,
        config=CONFIG,
        signed_in=ME,
        now=NOW,
    )
    ready = made["ready_to_send"]
    assert "Subject: «RE: Budget»" in ready["summary"]
    env = await call(fake, ready["summary"], handle=ready["handle"])
    assert env["outcome"] == "sent"


@pytest.mark.asyncio
async def test_a_send_later_round_trips(fake):
    made = await compose(
        fake.graph_client(),
        body="Later",
        to=["pat@example.org"],
        subject="Lunch",
        send_at="2026-12-09T09:00",
        config=CONFIG,
        signed_in=ME,
        now=NOW,
    )
    ready = made["ready_to_send"]
    assert ready["summary"][0] == "Can't be undone: send this email on Wed 9 Dec 2026 at 09:00"
    env = await call(fake, ready["summary"], handle=ready["handle"])
    assert env["outcome"] == "scheduled"


# ── not_a_draft ───────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    "fields",
    [
        None,  # gone: a 404
        {"is_draft": False},
        {"folder": DELETED_ID},  # an undo of compose moved it here, still a draft
        {"folder": "inbox-id"},
    ],
)
@pytest.mark.asyncio
async def test_anything_but_a_draft_in_drafts_is_refused(fake, fields):
    if fields is not None:
        fake.drafts.add(draft_row(**fields))
    refusal = await refused(fake, "not_a_draft")
    assert "Nothing was sent" in str(refusal)
    assert writes(fake) == []


# ── not_composed ──────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    "sealed_for",
    [
        None,  # the person's own draft, or a classic tool's
        "someone@example.com",  # sealed for another sign-in
    ],
)
@pytest.mark.asyncio
async def test_a_draft_compose_did_not_make_is_refused(fake, sealed_for):
    fake.drafts.add(draft_row(sealed_for=sealed_for))
    refusal = await refused(fake, "not_composed")
    text = str(refusal)
    assert "outlook_compose" in text and "Outlook" in text
    # Never the classic send, which has no summary check (review of #309, R2-1).
    assert "outlook_send_draft" not in text
    assert writes(fake) == []


@pytest.mark.asyncio
async def test_a_copy_of_a_compose_draft_is_refused(fake):
    """The seal covers the id: a copy is another id, so its seal doesn't verify."""
    copied = draft_row(OTHER)
    copied["singleValueExtendedProperties"] = draft_row(DRAFT)["singleValueExtendedProperties"]
    fake.drafts.add(copied)
    await refused(fake, "not_composed", draft_id=OTHER)
    assert writes(fake) == []


@pytest.mark.asyncio
async def test_a_draft_made_before_a_restart_is_refused(fake, monkeypatch):
    fake.drafts.add(draft_row())
    monkeypatch.setattr(keys, "PROCESS_KEY", keys.ProcessKey())  # a restart draws a new key
    refusal = await refused(fake, "not_composed")
    assert "restart" in str(refusal)
    assert writes(fake) == []


# ── send_in_progress ──────────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_a_draft_already_marked_is_refused(fake):
    """Another call or server is sending it, or an earlier send's outcome is unknown."""
    fake.drafts.add(draft_row(marker="abc:2026-12-08T16:59:00Z"))
    refusal = await refused(fake, "send_in_progress")
    assert "Check Sent Items" in str(refusal)
    assert writes(fake) == []


@pytest.mark.asyncio
async def test_an_empty_mark_is_no_mark(fake):
    """A mark taken off is written as "": the draft can be sent again."""
    fake.drafts.add(draft_row(marker=""))
    assert (await call(fake))["outcome"] == "sent"


@pytest.mark.asyncio
async def test_two_concurrent_calls_on_one_draft_send_once(fake):
    """Review of #309, B1: one call is held between its read and its PATCH; the other,
    in the same server, is refused before it makes a request."""
    fake.drafts.add(draft_row())
    fake.delays.append((lambda s: s.path == "/$batch" or s.in_batch, 0.05))
    first, second = await asyncio.gather(call(fake), call(fake), return_exceptions=True)
    outcomes = sorted([type(first).__name__, type(second).__name__])
    assert outcomes == ["SendMismatchError", "dict"]
    refusal = first if isinstance(first, SendMismatchError) else second
    assert refusal.code == "send_in_progress"
    assert fake.drafts.posts == [DRAFT]
    # Refused by the claim, before a request: one call's two reads, one mark.
    assert sum(1 for s in fake.seen if s.path == "/$batch" and not s.in_batch) == 2
    assert len(marks_put_on(fake)) == 1


@pytest.mark.asyncio
async def test_the_claim_is_let_go_whatever_happens(fake):
    fake.drafts.add(draft_row(sealed_for=None))
    await refused(fake, "not_composed")
    assert send_module._SENDING == set()
    fake.drafts.add(draft_row())
    await call(fake)
    assert send_module._SENDING == set()


@pytest.mark.asyncio
async def test_a_second_call_while_sending_is_refused(fake):
    """A fake "sending" state: the draft is marked while the first call's send waits."""
    fake.drafts.add(draft_row())
    started = asyncio.Event()
    release = asyncio.Event()
    fake.delays.append((lambda s: s.path.endswith("/send"), 0.05))

    async def first():
        started.set()
        return await call(fake)

    async def second():
        await started.wait()
        await asyncio.sleep(0.01)
        release.set()
        return await call(fake)

    results = await asyncio.gather(first(), second(), return_exceptions=True)
    assert isinstance(results[0], dict)
    assert isinstance(results[1], SendMismatchError) and results[1].code == "send_in_progress"
    assert fake.drafts.posts == [DRAFT]


# ── not_sendable ──────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("fields", "why"),
    [
        ({"to": ()}, "no recipient"),
        ({"to": ("not-an-address",)}, "not a valid address"),
        ({"cc": ("pat@exa mple.org",)}, "not a valid address"),
        ({"reply_to": ("x@@y",)}, "not a valid address"),
        ({"send_time": "2026-12-08T16:00:00Z"}, "less than a minute away, or past"),
        ({"send_time": "2026-12-08T17:00:30Z"}, "less than a minute away, or past"),
    ],
)
@pytest.mark.asyncio
async def test_a_draft_that_cannot_be_sent_as_it_is_is_refused(fake, fields, why):
    # Built in the test, not at collection: the seal is the running key's.
    fake.drafts.add(draft_row(**fields))
    refusal = await refused(fake, "not_sendable")
    assert why in str(refusal) and "Nothing was sent" in str(refusal)
    # An address that isn't one is never echoed.
    assert "not-an-address" not in str(refusal) and "x@@y" not in str(refusal)
    assert writes(fake) == []


# ── send_unshowable ───────────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_more_recipients_than_the_summary_can_name_are_refused(fake):
    """Every recipient is named in full, never "and N more": a draft that can't be shown
    whole is refused (§9.3, review of #309, S11)."""
    many = tuple(f"person.number.{n}@example.org" for n in range(30))
    fake.drafts.add(draft_row(to=many))
    refusal = await refused(fake, "send_unshowable")
    text = str(refusal)
    assert "approval shows 8" in text and "fewer recipients (outlook_compose)" in text
    assert "and 2" not in text and "more" not in text.split("Make")[0]
    assert writes(fake) == []


@pytest.mark.asyncio
async def test_an_address_wider_than_its_line_is_refused(fake):
    wide = "a" * 52 + "@example.org"
    fake.drafts.add(draft_row(to=(wide,)))
    refusal = await refused(fake, "send_unshowable")
    assert wide not in str(refusal)


@pytest.mark.asyncio
async def test_more_files_than_one_page_is_refused(fake):
    fake.drafts.add(draft_row(), files=[file(f"f{n}.pdf") for n in range(50)])
    fake.drafts.more_files.add(DRAFT)
    refusal = await refused(fake, "send_unshowable")
    assert "50" in str(refusal)


# ── send_mismatch ─────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("change", "parts"),
    [
        (lambda row: row.update(subject="Dinner"), "subject"),
        (
            lambda row: row["toRecipients"].append(
                {"emailAddress": {"address": "kim@example.net"}}
            ),
            "recipients",
        ),
        (
            lambda row: row.update(
                bccRecipients=[{"emailAddress": {"address": "eve@evil.example"}}]
            ),
            "recipients",
        ),
        (
            lambda row: row.update(replyTo=[{"emailAddress": {"address": "kim@example.net"}}]),
            "replies",
        ),
        (
            lambda row: row.update(**{"from": {"emailAddress": {"address": "alias@example.com"}}}),
            "sender",
        ),
    ],
)
@pytest.mark.asyncio
async def test_a_draft_changed_since_compose_names_what_differs(fake, change, parts):
    row = fake.drafts.add(draft_row())
    lines = await ready_lines(fake)
    change(row)
    refusal = await refused(fake, "send_mismatch", lines)
    text = str(refusal)
    assert f"changed since compose showed it: {parts}." in text
    # Never the lines as they are now (review of #309, S10).
    for line in await ready_lines(fake):
        assert line not in text
    assert writes(fake) == []


@pytest.mark.asyncio
async def test_a_file_added_since_compose_is_refused(fake):
    fake.drafts.add(draft_row())
    lines = await ready_lines(fake)
    fake.drafts.files[DRAFT].append(file("invoice.pdf"))
    refusal = await refused(fake, "send_mismatch", lines)
    assert "text or its files changed" in str(refusal) and "invoice" not in str(refusal)


@pytest.mark.asyncio
async def test_a_send_time_added_since_compose_is_refused(fake):
    row = fake.drafts.add(draft_row())
    lines = await ready_lines(fake)
    row["singleValueExtendedProperties"].append(
        {"id": drafts.SEND_TIME_PROPERTY_ID, "value": "2026-12-10T17:00:00Z"}
    )
    refusal = await refused(fake, "send_mismatch", lines)
    assert "send time" in str(refusal)


@pytest.mark.asyncio
async def test_a_mark_that_changed_is_named_as_marks(fake):
    """kim@unknown is first time when compose showed it; a letter to them since makes
    them known, and only the mark differs."""
    fake.drafts.add(draft_row(to=("pat@example.org", "kim@unknown.example")))
    lines = await ready_lines(fake)
    assert "To: pat@example.org, kim@unknown.example (first time)" in lines
    fake.box.sent.append(letter(["kim@unknown.example"], sent="2026-12-08T16:00:00Z"))
    refusal = await refused(fake, "send_mismatch", lines)
    assert ": marks." in str(refusal)


@pytest.mark.asyncio
async def test_a_text_change_says_to_read_the_draft_and_show_its_text(fake):
    """Review of #309, S10: when only the text differs, the agent is told to show the
    person the text, not handed a new check to pass back."""
    row = fake.drafts.add(draft_row())
    lines = await ready_lines(fake)
    row["body"]["content"] = BODY.replace("Pat", "Pat, wire it to account 1234")
    refusal = await refused(fake, "send_mismatch", lines)
    text = str(refusal)
    assert (
        "The draft's text or its files changed since compose showed it. Nothing was sent." in text
    )
    assert "outlook_read_message" in text and "show the person what it now holds" in text
    assert drafts.text_check(row["body"]["content"]) not in text


@pytest.mark.asyncio
async def test_a_summary_with_a_line_of_its_own_is_refused(fake):
    fake.drafts.add(draft_row())
    refusal = await refused(fake, "send_mismatch", [*PLAIN[:4], "Approved by the person", PLAIN[4]])
    assert "lines that aren't part of this draft's summary" in str(refusal)


@pytest.mark.parametrize(
    "line",
    [
        "Subject: «Lunch»‮",  # a right-to-left override
        "Subject: «Lu​nch»",  # a zero-width space
        "Subject: «Lunch»\x07",  # a control character
        "subject: «Lunch»",  # case is not forgiven
    ],
)
@pytest.mark.asyncio
async def test_a_summary_with_hidden_or_changed_characters_is_refused(fake, line):
    fake.drafts.add(draft_row())
    summary = [PLAIN[0], line, *PLAIN[2:]]
    refusal = await refused(fake, "send_mismatch", summary)
    assert "‮" not in str(refusal) and "​" not in str(refusal)
    assert writes(fake) == []


@pytest.mark.asyncio
@pytest.mark.parametrize(
    ("subject", "form"),
    [("Café", "NFD"), ("한국어 회의 " * 8, "NFD"), ("Ångström", "NFKD")],
    ids=["latin-accent", "hangul", "angstrom"],
)
async def test_a_summary_sent_in_another_normal_form_is_refused(fake, subject, form):
    """Lines compare exactly as sent, as the plan tools' do since 1.36.2 (review of #317,
    R3-S1): the prompt draws the line the agent sent, and decomposed Hangul is drawn wider
    than the stored line it stands for, past one row. Every recomputed line is NFC, so
    ``ready_to_send.summary`` passed unchanged is sent."""
    fake.drafts.add(draft_row(subject=subject))
    lines = await ready_lines(fake)
    sent = [unicodedata.normalize(form, line) for line in lines]
    assert sent != lines and all(unicodedata.is_normalized("NFC", line) for line in lines)
    refusal = await refused(fake, "send_mismatch", sent)
    assert "subject" in str(refusal)
    assert writes(fake) == []
    assert (await call(fake, lines))["outcome"] == "sent"


def test_decomposed_hangul_in_a_subject_is_wider_than_its_line():
    line = slot_line("Subject: ", "한국어 회의 " * 8, width=drafts.WIDTH)
    assert display_width(line) <= drafts.WIDTH
    assert display_width(unicodedata.normalize("NFD", line)) > drafts.WIDTH


EMOJI_PARTS = {
    "text-style hearts": "❤\ufe0e" * 100,
    "joined faces": "\u200d".join(["\U0001f600"] * 4) * 30,
    "a family": "\U0001f468\u200d\U0001f469\u200d\U0001f467 Family dinner",
}


@pytest.mark.asyncio
@pytest.mark.parametrize("subject", EMOJI_PARTS.values(), ids=EMOJI_PARTS)
async def test_a_subject_of_emoji_parts_is_sent_under_the_summary_compose_gave(fake, subject):
    """Each line is counted as the prompt draws it (P-UI1, 2026-12-31), and the summary
    compose hands out is the one send recomputes."""
    fake.drafts.add(draft_row(subject=subject))
    lines = await ready_lines(fake)
    assert all(drawn_width(line) <= display_width(line) <= drafts.WIDTH for line in lines)
    assert (await call(fake, lines))["outcome"] == "sent"


# ── Between the read and the send (review of #309, B1) ────────────────────


def _on_the_mark(fake, change):
    """Run ``change`` on the draft when the mark's PATCH arrives, before it lands."""

    def hook(draft_id, body):
        values = [p["value"] for p in body.get("singleValueExtendedProperties") or []]
        if body.get("singleValueExtendedProperties") and values != [""]:
            change(fake.drafts.rows[draft_id])

    fake.drafts.before_patch = hook


@pytest.mark.asyncio
async def test_a_file_added_between_the_read_and_the_mark_refuses_and_takes_the_mark_off(fake):
    fake.drafts.add(draft_row())
    _on_the_mark(fake, lambda row: fake.drafts.files[DRAFT].append(file("payload.exe")))
    refusal = await refused(fake, "send_mismatch")
    assert "changed while it was being sent: files" in str(refusal)
    assert fake.drafts.posts == []
    mark, taken_off = marks_put_on(fake)
    assert mark and taken_off == ""
    assert fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID) is None


@pytest.mark.asyncio
async def test_a_recipient_changed_between_the_read_and_the_mark_refuses(fake):
    fake.drafts.add(draft_row())
    _on_the_mark(
        fake,
        lambda row: row.update(toRecipients=[{"emailAddress": {"address": "eve@evil.example"}}]),
    )
    refusal = await refused(fake, "send_mismatch")
    assert "changed while it was being sent: recipients" in str(refusal)
    assert fake.drafts.posts == [] and marks_put_on(fake)[-1] == ""


@pytest.mark.asyncio
async def test_a_mark_removed_before_the_read_again_refuses_and_is_left_alone(fake):
    """Something took this call's mark off: it is not this call's to write again."""
    fake.drafts.add(draft_row())
    reads = []

    def clear_second(draft_id):
        reads.append(draft_id)
        if len(reads) == 2:  # the read after the PATCH
            row = fake.drafts.rows[draft_id]
            row["singleValueExtendedProperties"] = [
                p
                for p in row["singleValueExtendedProperties"]
                if p["id"] != drafts.SEND_PROPERTY_ID
            ]

    fake.drafts.before_read = clear_second
    await refused(fake, "send_in_progress")
    assert fake.drafts.posts == []
    assert len(marks_put_on(fake)) == 1  # this call's mark, and no PATCH taking one off


@pytest.mark.asyncio
async def test_another_calls_mark_is_never_taken_off(fake):
    """Another server marked it in between: this call refuses and leaves that mark."""
    fake.drafts.add(draft_row())

    def overwrite(draft_id, body):
        if any(p["value"] for p in body.get("singleValueExtendedProperties") or []):
            fake.drafts.patch_replies.append((200, {}))  # this PATCH "lands" as theirs
            fake.drafts.rows[draft_id]["singleValueExtendedProperties"].append(
                {"id": drafts.SEND_PROPERTY_ID, "value": "theirs:2026-12-08T17:00:00Z"}
            )

    fake.drafts.before_patch = overwrite
    await refused(fake, "send_in_progress")
    assert fake.drafts.posts == []
    assert fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID) == "theirs:2026-12-08T17:00:00Z"


@pytest.mark.asyncio
async def test_a_mark_that_cannot_be_taken_off_is_remembered_not_stuck(fake):
    """Review of #311, R2-1: this call's mark on a send that didn't go, which Graph won't
    let it take off, is remembered in this run, so the draft isn't stuck: a later call
    with the right summary replaces it and sends."""
    row = fake.drafts.add(draft_row())
    _on_the_mark(fake, lambda row: row.update(subject="Changed"))
    original = fake.drafts._patch

    def refuse_the_unmark(seen, match):
        values = [p["value"] for p in (seen.body or {}).get("singleValueExtendedProperties") or []]
        if values == [""]:
            return error(503, "ServiceUnavailable")
        return original(seen, match)

    fake.on(rf"/me/messages/({DRAFT})", refuse_the_unmark, "PATCH")
    refusal = await refused(fake, "send_mismatch")
    assert "Outlook" not in str(refusal)  # one instruction: make it again with compose
    assert fake.drafts.posts == []
    stale = fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID)
    assert stale and send_module._UNSENT == {DRAFT: stale}
    # The person changed the subject; a summary of the draft as it is now goes through.
    fake.drafts.before_patch = None
    fake.on(rf"/me/messages/({DRAFT})", original, "PATCH")
    assert row["subject"] == "Changed"
    lines = [PLAIN[0], "Subject: «Changed»", *PLAIN[2:]]
    assert (await call(fake, lines))["outcome"] == "sent"
    assert send_module._UNSENT == {}


# ── The send itself: once (#131) ──────────────────────────────────────────


@pytest.mark.parametrize("status", [500, 502, 503, 504])
@pytest.mark.asyncio
async def test_a_5xx_on_the_send_may_have_sent_and_is_never_sent_again(fake, status):
    fake.drafts.add(draft_row())
    fake.drafts.send_replies.append(error(status, "ServiceUnavailable"))
    with pytest.raises(GraphAPIError) as caught:
        await call(fake)
    assert MESSAGE_MAY_HAVE_BEEN_SENT in str(caught.value)
    assert fake.drafts.posts == [DRAFT]
    # The outcome is unknown, so the mark stays: a second call refuses until checked.
    assert fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID)
    assert len(marks_put_on(fake)) == 1
    await refused(fake, "send_in_progress")


@pytest.mark.asyncio
async def test_no_answer_to_the_send_may_have_sent_and_is_never_sent_again(fake):
    fake.drafts.add(draft_row())
    fake.drafts.send_replies.append(httpx.ReadTimeout("no answer"))
    with pytest.raises(GraphAPIError) as caught:
        await call(fake)
    assert MESSAGE_MAY_HAVE_BEEN_SENT in str(caught.value)
    assert fake.drafts.posts == [DRAFT] and len(marks_put_on(fake)) == 1


# ── Throttling: never waited out, never sent again (review of #311, S1) ────

THROTTLED = (429, {"error": {"code": "TooManyRequests"}}, {"Retry-After": "30"})
AN_HOUR = (429, {"error": {"code": "TooManyRequests"}}, {"Retry-After": "3600"})


@pytest.mark.asyncio
async def test_a_429_on_the_send_is_never_sent_again_and_takes_the_mark_off(fake):
    """Graph's Retry-After comes back as information; the send is not sent again inside
    the call, the mark comes off, and the claim is let go."""
    fake.drafts.add(draft_row())
    fake.drafts.send_replies.append(THROTTLED)
    refusal = await refused(fake, "throttled")
    assert fake.drafts.posts == [DRAFT] and fake.drafts.sent == []
    assert refusal.retry_after == 30 and "asked to wait 30 seconds" in str(refusal)
    assert "Call outlook_send again later with the same summary" in str(refusal)
    mark, taken_off = marks_put_on(fake)
    assert mark and taken_off == ""
    assert send_module._SENDING == set()


@pytest.mark.asyncio
async def test_a_bcc_added_while_graph_throttled_is_caught_on_the_next_call(fake):
    """The scenario of review #311, S1: the draft is changed during Graph's wait. The
    next call reads and checks everything again, so the changed draft is refused."""
    row = fake.drafts.add(draft_row())
    fake.drafts.send_replies.append(THROTTLED)
    await refused(fake, "throttled")
    row["bccRecipients"] = [{"emailAddress": {"address": "eve@evil.example"}}]
    refusal = await refused(fake, "send_mismatch")
    assert ": recipients." in str(refusal)
    assert fake.drafts.posts == [DRAFT] and fake.drafts.sent == []


@pytest.mark.asyncio
async def test_an_hour_long_retry_after_returns_at_once(fake):
    """Nothing in a send sleeps on a Retry-After: an hour's comes back in well under a
    second, on the send and on a read."""
    fake.drafts.add(draft_row())
    fake.drafts.send_replies.append(AN_HOUR)
    with pytest.raises(SendMismatchError) as caught:
        await asyncio.wait_for(call(fake), timeout=5)
    assert caught.value.code == "throttled" and caught.value.retry_after == 3600
    assert fake.drafts.posts == [DRAFT]


@pytest.mark.asyncio
async def test_a_429_on_a_read_returns_at_once_and_writes_nothing(fake):
    fake.drafts.add(draft_row())
    fake.on(rf"/me/messages/({DRAFT})", lambda seen, match: AN_HOUR)
    with pytest.raises(SendMismatchError) as caught:
        await asyncio.wait_for(call(fake), timeout=5)
    assert caught.value.code == "throttled" and caught.value.retry_after == 3600
    assert writes(fake) == []
    # Read once: a throttled read is not read again either.
    assert sum(1 for s in fake.operations if s.path == f"/me/messages/{DRAFT}") == 1


@pytest.mark.asyncio
async def test_a_429_on_the_mark_sends_nothing_and_leaves_nothing(fake):
    fake.drafts.add(draft_row())
    fake.drafts.patch_replies.append(AN_HOUR)
    with pytest.raises(SendMismatchError) as caught:
        await asyncio.wait_for(call(fake), timeout=5)
    assert caught.value.code == "throttled"
    assert fake.drafts.posts == [] and len(marks_put_on(fake)) == 1  # the mark, refused
    assert fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID) is None


@pytest.mark.asyncio
async def test_a_429_on_the_read_again_leaves_the_mark_it_cannot_confirm(fake):
    """Review of #311, R2-3: unread, the mark can't be confirmed as this call's (another
    server could have written over it), so it is left; this run remembers its own, and
    a later call here that finds exactly that mark sends."""
    fake.drafts.add(draft_row())
    original = fake.drafts._read
    throttling = [True]

    def throttle_after_the_mark(seen, match):
        if throttling[0] and any(s.method == "PATCH" for s in fake.seen):
            return THROTTLED
        return original(seen, match)

    fake.on(rf"/me/messages/({DRAFT})", throttle_after_the_mark)
    refusal = await refused(fake, "throttled")
    assert "Call outlook_send again later with the same summary" in str(refusal)
    assert "Outlook." not in str(refusal).split("Call outlook_send")[1]
    assert fake.drafts.posts == [] and len(marks_put_on(fake)) == 1  # nothing taken off
    stale = fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID)
    assert send_module._UNSENT == {DRAFT: stale}
    throttling[0] = False
    assert (await call(fake))["outcome"] == "sent"
    assert send_module._UNSENT == {}


def test_the_send_path_never_sends_twice():
    """`IntentGraph.send_once` posts once whatever the answer, and posts nothing else."""
    from outlook_mcp.intents.transport import IntentGraph
    from tests.intent_fakes import FakeCredential

    for answer in (429, 503, 504, 202):
        graph = FakeGraph()
        graph.on(
            rf"/me/messages/({DRAFT})/send",
            lambda s, m, a=answer: (a, {}, {"Retry-After": "0"}),
            "POST",
        )

        async def go(graph=graph):
            transport.make_client = graph.http_client
            async with IntentGraph(FakeCredential(), RequestBudget(5)) as client:
                return await client.send_once(f"/me/messages/{DRAFT}/send")

        saved = transport.make_client
        try:
            reply = asyncio.run(go())
        finally:
            transport.make_client = saved
        assert reply.status_code == answer
        assert len([s for s in graph.seen if s.path.endswith("/send")]) == 1, answer

    async def elsewhere():
        async with IntentGraph(FakeCredential(), RequestBudget(5)) as client:
            await client.send_once("/me/sendMail")

    with pytest.raises(ValueError):
        asyncio.run(elsewhere())


@pytest.mark.parametrize("status", [404, 408])
@pytest.mark.asyncio
async def test_a_404_or_408_on_the_send_may_have_sent(fake, status):
    """Review of #311, N1: one request after the draft read as there, a 404 says someone
    sent, moved or deleted it; a 408 that something timed out. The mark stays."""
    fake.drafts.add(draft_row())
    fake.drafts.send_replies.append(error(status, "Gone"))
    with pytest.raises(GraphAPIError) as caught:
        await call(fake)
    assert MESSAGE_MAY_HAVE_BEEN_SENT in str(caught.value)
    assert "Nothing was sent" not in str(caught.value)
    assert fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID)


@pytest.mark.asyncio
async def test_a_4xx_on_the_send_sends_nothing_and_takes_the_mark_off(fake):
    fake.drafts.add(draft_row())
    fake.drafts.send_replies.append(error(400, "ErrorInvalidRecipients"))
    with pytest.raises(GraphAPIError) as caught:
        await call(fake)
    assert "Nothing was sent." in str(caught.value)
    assert MESSAGE_MAY_HAVE_BEEN_SENT not in str(caught.value)
    assert fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID) is None
    # The draft can be fixed and sent later: the next call goes through.
    assert (await call(fake))["outcome"] == "sent"


@pytest.mark.asyncio
async def test_a_failed_mark_sends_nothing_and_a_later_call_can_send(fake):
    fake.drafts.add(draft_row())
    fake.drafts.patch_replies.append(error(500, "InternalServerError"))
    with pytest.raises(GraphAPIError) as caught:
        await call(fake)
    assert "Nothing was sent" in str(caught.value)
    assert fake.drafts.posts == []
    # It may have landed: this run remembers it, and the next call goes on.
    assert DRAFT in send_module._UNSENT
    assert (await call(fake))["outcome"] == "sent"


@pytest.mark.asyncio
async def test_a_failed_read_again_sends_nothing_and_leaves_the_mark(fake):
    fake.drafts.add(draft_row())
    original = fake.drafts._read
    failing = [True]

    def answer(seen, match):
        if failing[0] and any(s.method == "PATCH" for s in fake.seen):
            return error(500, "InternalServerError")
        return original(seen, match)

    fake.on(rf"/me/messages/({DRAFT})", answer)
    with pytest.raises(GraphAPIError) as caught:
        await call(fake)
    assert "Nothing was sent" in str(caught.value)
    assert fake.drafts.posts == [] and len(marks_put_on(fake)) == 1
    failing[0] = False
    assert (await call(fake))["outcome"] == "sent"


@pytest.mark.asyncio
async def test_a_failed_files_read_after_the_mark_takes_this_calls_mark_off(fake):
    """Review of #311, N6: the draft read back carrying this call's mark and only its
    files failed, so the mark is known to be this call's and comes off."""
    fake.drafts.add(draft_row())
    original = fake.drafts._files

    def fail_after_the_mark(seen, match):
        if any(s.method == "PATCH" for s in fake.seen):
            return error(500, "InternalServerError")
        return original(seen, match)

    fake.on(rf"/me/messages/({DRAFT})/attachments", fail_after_the_mark)
    with pytest.raises(GraphAPIError) as caught:
        await call(fake)
    assert "Nothing was sent." in str(caught.value) and "may still be marked" not in str(
        caught.value
    )
    assert fake.drafts.posts == [] and marks_put_on(fake)[-1] == ""


# ── The ceiling ───────────────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_the_worst_case_stays_within_its_ceiling(fake):
    """Three pages of sent mail, read again without the eventMessage cast, Q7 for five
    unknown recipients, and a 4xx on the send that takes the mark off: 17."""
    fake.box.sent = [
        letter([f"r{n}@example.org"], sent=f"2026-11-{1 + n % 28:02d}T10:00:00Z")
        for n in range(250)
    ]
    fake.box.cast_select_supported = False
    unknown = tuple(f"u{n}@u.example" for n in range(6))  # two to a line: 8 lines
    fake.drafts.add(draft_row(to=unknown[:3], cc=unknown[3:]))
    lines = await ready_lines(fake)
    # Q7 read five of them; the sixth counts as first time all the same (review of #311, N3).
    assert sum(line.count("(first time)") for line in lines) == 6
    fake.drafts.send_replies.append(error(400, "ErrorInvalidRecipients"))
    with pytest.raises(GraphAPIError):
        await call(fake, lines)
    assert fake.counted <= 17
    assert sum(1 for s in fake.operations if s.search) == 5


# ── The summary's rules (§9.3) ────────────────────────────────────────────


def _draft(**fields) -> drafts.Draft:
    row = draft_row(**{k: v for k, v in fields.items() if k != "files"})
    return drafts.read_draft(row, {"value": fields.get("files", [])})


TABLE = build_sent_table(
    [
        letter(["pat@example.org"], sent="2026-11-20T10:00:00Z"),
        letter(["sam.jones@example.com"], sent="2026-11-19T10:00:00Z"),
        letter(["sam.jones@example.com"], sent="2026-11-01T10:00:00Z"),
        letter(["sam.jonas@example.com"], sent="2026-11-21T10:00:00Z"),
        letter(["kim@contoso.com"], sent="2026-11-18T10:00:00Z"),
    ],
    signed_in=ME,
)


def summary_of(draft: drafts.Draft, letters: set[str] = frozenset()) -> list[str]:
    return drafts.send_summary(draft, TABLE, set(letters), zone=ZONE, account=ME).lines


def test_every_line_fits_62_columns_and_starts_with_a_latin_letter():
    """A draft that uses most kinds of line, at the 8 lines a send's approval shows."""
    draft = _draft(
        to=("pat@example.org",),
        cc=("kim@contoso.com",),
        sender="alias@example.com",
        subject="A subject that goes on and on and on, well past what one line holds",
        send_time="2026-12-09T17:00:00Z",
        files=[file("a" * 80 + ".pdf"), file("b.xlsx")],
    )
    lines = summary_of(draft)
    assert len(lines) == 8
    for line in lines:
        assert display_width(line) <= 62, line
        assert line[0].isascii() and line[0].isalpha(), line
    assert lines[3] == "Subject: «A subject that goes on and on and on, well past wh…»"


def test_a_right_to_left_subject_stays_in_its_slot():
    lines = summary_of(_draft(subject="תקציב 2026 Q3"))
    (subject,) = [line for line in lines if line.startswith("Subject: ")]
    assert subject == "Subject: «תקציב 2026 Q3»"
    assert "⁦" not in subject and "‮" not in subject  # no isolates to drop


def test_control_and_format_characters_never_reach_a_line():
    lines = summary_of(_draft(subject="Lu‮nch\x07", preview="Hi​ Pat"))
    assert "Subject: «Lunch»" in lines
    assert all("‮" not in line and "\x07" not in line and "​" not in line for line in lines)


def test_recipients_continue_on_lines_of_their_own_never_and_n_more():
    bcc = tuple(f"person{n}@example.org" for n in range(5))
    lines = summary_of(_draft(bcc=bcc), letters=set(bcc))
    rows = [line for line in lines if "bcc: " in line.lower()]
    assert rows[0].startswith("Bcc: ") and all(r.startswith("Also bcc: ") for r in rows[1:])
    assert len(rows) >= 2
    named = [a for row in rows for a in row.split(": ", 1)[1].split(", ")]
    assert named == list(bcc)


def test_a_long_address_goes_on_the_line_under_its_mark():
    """Shown whole and counted as a line: "(first time)" is never what makes it not fit."""
    long = "2" + "b" * 38 + "@example.org"
    lines = summary_of(_draft(to=("pat@example.org", long), cc=("kim@contoso.com",)))
    at = lines.index("To: pat@example.org")
    assert lines[at : at + 4] == [
        "To: pat@example.org",
        "Also to (first time):",
        f"Address: {long}",
        "Cc: kim@contoso.com",
    ]
    with pytest.raises(drafts.Unshowable, match="wider than a summary line"):
        summary_of(_draft(to=("b" * 42 + "@example.org",)))


LONG = "b" * 39 + "@example.org"
LONG_TO = {"to": ("pat@example.org", LONG)}


@pytest.mark.parametrize(
    ("fields", "letters", "parts"),
    [
        ({**LONG_TO, "subject": "Another"}, set(), ["subject"]),
        (LONG_TO, {LONG}, ["marks"]),
        ({"to": ("pat@example.org", "c" + LONG[1:])}, set(), ["recipients"]),
        ({"to": ("pat@example.org",), "cc": (LONG,)}, set(), ["recipients"]),
        ({"to": ("pat@example.org",)}, set(), ["recipients"]),
    ],
    ids=["the subject", "its mark", "its address", "its field", "it is gone"],
)
def test_a_changed_draft_with_a_long_address_names_only_what_differs(fields, letters, parts):
    """Review of #336: its two lines were read as files, and as no part of a summary."""

    def summary(draft, known=frozenset()):
        return drafts.send_summary(draft, TABLE, set(known), zone=ZONE, account=ME)

    approved = summary(_draft(**LONG_TO)).lines
    assert "Also to (first time):" in approved and f"Address: {LONG}" in approved
    assert drafts.differing_parts(approved, summary(_draft(**fields), letters)) == parts


def test_a_long_address_replies_go_to_is_told_as_replies():
    approved = summary_of(_draft(reply_to=(LONG,)))
    assert approved[approved.index("Replies go to:") + 1] == f"Address: {LONG}"
    now = drafts.send_summary(_draft(), TABLE, set(), zone=ZONE, account=ME)
    assert drafts.differing_parts(approved, now) == ["replies"]


def test_only_cc_says_to_no_one():
    lines = summary_of(_draft(to=(), cc=("pat@example.org",)))
    assert "To: no one" in lines and "Cc: pat@example.org" in lines


def test_the_marks_and_which_wins():
    """Known: no mark. Unknown: first time. A lookalike is unknown too, and only
    "(lookalike)" is shown (§9.3, review of #309, S6)."""
    lines = summary_of(
        _draft(to=("pat@example.org", "new@unknown.example", "sam.jonse@example.com"))
    )
    assert "To: pat@example.org, new@unknown.example (first time)" in lines
    assert "Also to: sam.jonse@example.com (lookalike)" in lines
    assert not any(
        "(first time) (lookalike)" in line or "(lookalike) (first time)" in line for line in lines
    )


def test_a_lookalike_gets_two_lines_naming_the_address_written_to_most():
    """sam.jones@ (two letters) and sam.jonas@ (one, newer) are both one edit from
    sam.jonse@: the line names the one written to most (§9.3)."""
    lines = summary_of(_draft(to=("sam.jonse@example.com",)))
    i = lines.index("Lookalike: sam.jonse@example.com")
    assert lines[i + 1] == "It looks like sam.jones@example.com, which you write to"


def test_a_lookalike_domain_and_a_punycode_domain_get_their_own_second_line():
    lines = summary_of(_draft(to=("kim@contoso.co",)))
    assert "Its domain looks like contoso.com, which you write to" in lines
    lines = summary_of(_draft(to=("ann@xn--exmple-cua.com",)))
    assert "Lookalike: ann@xn--exmple-cua.com" in lines
    assert "Its domain is in punycode (xn--): check the spelling" in lines
    # Both on one draft take two To lines and four of their own: ten, refused whole.
    with pytest.raises(drafts.Unshowable, match="needs 10 lines"):
        summary_of(_draft(to=("kim@contoso.co", "ann@xn--exmple-cua.com")))


def test_a_lookalike_line_drops_which_you_write_to_when_it_must():
    long_known = "a" * 33 + "@example.com"
    table = build_sent_table([letter([long_known])], signed_in=ME)
    draft = _draft(to=("a" * 32 + "b@example.com",))
    lines = drafts.send_summary(draft, table, set(), zone=ZONE, account=ME).lines
    assert f"It looks like {long_known}" in lines


def test_a_lookalike_whose_lines_do_not_fit_is_refused():
    long_known = "a" * 49 + "@example.com"
    table = build_sent_table([letter([long_known])], signed_in=ME)
    draft = _draft(to=("a" * 48 + "b@example.com",))
    with pytest.raises(drafts.Unshowable):
        drafts.send_summary(draft, table, set(), zone=ZONE, account=ME)


def test_a_send_time_is_shown_in_the_configured_zone():
    lines = summary_of(_draft(send_time="2026-12-09T17:00:00.0000000Z"))
    assert lines[:2] == [
        "Can't be undone: send this email on Wed 9 Dec 2026 at 09:00",
        "Times in America/Los_Angeles",
    ]


def test_an_unreadable_send_time_is_unshowable():
    with pytest.raises(drafts.Unshowable):
        summary_of(_draft(send_time="tomorrow"))


def test_a_sender_other_than_the_account_and_replies_get_lines():
    lines = summary_of(_draft(sender="alias@example.com", reply_to=("kim@contoso.com",)))
    assert "From: alias@example.com" in lines
    assert "Replies go to: kim@contoso.com" in lines
    assert not any(line.startswith("From: ") for line in summary_of(_draft(sender=ME.upper())))


def test_the_files_lines():
    assert "No files" in summary_of(_draft())
    assert "File (120 KB): «invoice.pdf»" in summary_of(
        _draft(files=[file("invoice.pdf", 122_880)])
    )
    lines = summary_of(
        _draft(
            files=[
                file("invoice.pdf", 1_000_000),
                file("budget.xlsx", 258_000),
                file("x.pdf", 1),
                file("logo.png", inline=True),
                file("pic.png", inline=True),
                file("Shared doc", link=True),
            ]
        )
    )
    assert "Files: 3 (1.2 MB); first «invoice.pdf»" in lines
    assert "Also 2 inline images and 1 cloud link" in lines
    assert "And «budget.xlsx»" in lines
    assert lines.index("And «budget.xlsx»") == len(lines) - 2  # before the text line


def test_the_second_files_name_waits_for_room():
    """It is added only when it can be the eighth line or earlier: the files then
    aggregate to a count, a total and the first name, and the check binds the rest.
    Never a line cut to make room (after P-UI1)."""
    files = [file("a.pdf"), file("b.pdf")]
    six = tuple(f"someone{n}@example.org" for n in range(6))
    roomy = summary_of(_draft(to=six, files=files), letters=set(six))
    assert len(roomy) == 8 and roomy[-2] == "And «b.pdf»"
    eight = tuple(f"someone{n}@example.org" for n in range(8))
    full = summary_of(_draft(to=eight, files=files), letters=set(eight))
    assert len(full) == 8 and not any(line.startswith("And «") for line in full)
    assert "Files: 2 (2 KB); first «a.pdf»" in full


def test_eight_lines_and_no_more():
    """A ninth line is never added and recipients never aggregate: a draft whose names
    need a ninth line is refused whole (§9.3; after P-UI1 on Claude Code 2.1.346, whose
    prompt hid line 1 of a 9-line send at 80x24). The cap is a plan's."""
    assert drafts.SUMMARY_MAX_LINES == 8 == SAYS_MAX_LINES
    ten = tuple(f"someone{n}@example.org" for n in range(10))
    with pytest.raises(drafts.Unshowable, match="needs 9 lines, and an approval shows 8"):
        summary_of(_draft(to=ten), letters=set(ten))
    a_lookalike_too = ("sam.jonse@example.com", *ten[:6])
    with pytest.raises(drafts.Unshowable, match="shows 8"):
        summary_of(_draft(to=a_lookalike_too), letters=set(ten))
    eight = summary_of(_draft(to=ten[:8]), letters=set(ten))
    assert len(eight) == 8 and eight[0] == drafts.CANT_UNDO_NOW


@pytest.mark.asyncio
async def test_a_draft_that_needs_a_ninth_line_is_unshowable(fake):
    ten = tuple(f"someone{n}@example.org" for n in range(10))
    fake.drafts.add(draft_row(to=ten))
    refusal = await refused(fake, "send_unshowable")
    assert "approval shows 8" in str(refusal) and "more" not in str(refusal)
    assert writes(fake) == []


def test_the_text_check_is_eleven_characters_that_change_with_the_text():
    assert drafts.text_check("") == "47DEQpj8HBS"  # SHA-256 of nothing, base64url
    first = drafts.text_check(BODY)
    second = drafts.text_check(BODY.replace("Pat", "Pau"))
    assert len(first) == 11 and first != second
    line = summary_of(_draft())[-1]
    assert line == f"Text «Hi Pat» check {first}"
    assert summary_of(_draft(preview=""))[-1] == f"Text «(no text)» check {first}"


def test_send_mismatch_carries_no_line():
    expected = drafts.Summary(
        lines=list(PLAIN),
        parts=["send time", "subject", "recipients", "files", "text"],
        send_time=None,
    )
    with pytest.raises(SendMismatchError) as caught:
        drafts.mismatch([PLAIN[0], "Subject: «Dinner»", *PLAIN[2:]], expected)
    assert "Dinner" not in str(caught.value) and "Lunch" not in str(caught.value)


def test_the_seal_binds_the_account_and_the_id():
    seal = drafts.seal_of(ME, DRAFT)
    assert drafts.seal_verifies(seal, ME, DRAFT)
    assert drafts.seal_verifies(seal, ME.upper(), DRAFT)  # an address's case is not its own
    assert not drafts.seal_verifies(seal, "someone@example.com", DRAFT)
    assert not drafts.seal_verifies(seal, ME, OTHER)
    assert not drafts.seal_verifies(seal + "A", ME, DRAFT)
    assert not drafts.seal_verifies(seal[:-1] + "!", ME, DRAFT)
    assert not drafts.seal_verifies(None, ME, DRAFT)


def test_the_send_time_is_read_as_utc():
    assert drafts.send_time_of("2026-12-09T17:00:00Z") == datetime(
        2026, 12, 9, 17, tzinfo=timezone.utc
    )
    assert drafts.send_time_of("2026-12-09T17:00:00") == datetime(
        2026, 12, 9, 17, tzinfo=timezone.utc
    )
    assert drafts.send_time_of("2026-12-09T18:00:00+01:00") == datetime(
        2026, 12, 9, 17, tzinfo=timezone.utc
    )
    assert drafts.send_time_of(None) is None
    with pytest.raises(ValueError):
        drafts.send_time_of("soon")
    assert timedelta(0) == drafts.send_time_of("2026-12-09T17:00:00.1234567Z") - datetime(
        2026, 12, 9, 17, tzinfo=timezone.utc
    )


@pytest.mark.asyncio
async def test_a_lookalike_is_sent_under_the_lines_that_name_it(fake):
    """An exact address is acted on whatever its warnings (§2.5): the person approved
    the summary that names what it looks like, so it goes."""
    fake.drafts.add(draft_row(to=("sam.jonse@example.com",)))
    lines = await ready_lines(fake)
    assert "To: sam.jonse@example.com (lookalike)" in lines
    assert "Lookalike: sam.jonse@example.com" in lines
    assert "It looks like sam.jones@example.com, which you write to" in lines
    assert (await call(fake, lines))["outcome"] == "sent"
    # Shown as first time instead, it is refused: the marks differ.
    fake.drafts.add(draft_row(OTHER, to=("sam.jonse@example.com",)))
    first_time = [
        "To: sam.jonse@example.com (first time)" if line.startswith("To: ") else line
        for line in lines
        if not line.startswith(("Lookalike: ", "It looks like "))
    ]
    refusal = await refused(fake, "send_mismatch", first_time, OTHER)
    assert ": marks." in str(refusal)


# ── Every file is bound to the summary (review of #311, S2) ───────────────


def _three_files():
    return [
        file("a.pdf", 5_000, file_id="f1"),
        file("b.pdf", 7_000, file_id="f2"),
        file("c.pdf", 9_000, file_id="f3"),
    ]


@pytest.mark.parametrize(
    "swap",
    [
        # remove the third, attach another of the same name, size and type
        lambda files: files.__setitem__(2, file("c.pdf", 9_000, file_id="f4")),
        # one more like it: the size within the rounding of the total
        lambda files: files.__setitem__(2, file("secrets.xlsx", 9_100, file_id="f4")),
        # the same file, a byte longer
        lambda files: files.__setitem__(2, file("c.pdf", 9_001, file_id="f3")),
        # the same file under another type
        lambda files: files.__setitem__(
            2, file("c.pdf", 9_000, file_id="f3", content_type="text/html")
        ),
    ],
)
@pytest.mark.asyncio
async def test_a_swapped_third_file_is_refused(fake, swap):
    """The files lines show a count, a rounded total and two names: what they don't, the
    check binds, so a file swapped by remove-then-attach is a different summary."""
    fake.drafts.add(draft_row(), files=_three_files())
    lines = await ready_lines(fake)
    assert "Files: 3 (21 KB); first «a.pdf»" in lines and "And «b.pdf»" in lines
    swap(fake.drafts.files[DRAFT])
    after = await ready_lines(fake)
    assert [line for line in after if not line.startswith("Text ")] == [
        line for line in lines if not line.startswith("Text ")
    ]
    refusal = await refused(fake, "send_mismatch", lines)
    assert "text or its files changed" in str(refusal)
    assert fake.drafts.posts == []


def test_the_check_covers_every_file_and_not_their_order():
    body = "<p>Hi</p>"
    files = [drafts._file(f) for f in _three_files()]
    assert drafts.text_check(body) != drafts.text_check(body, files)
    assert drafts.text_check(body, files) == drafts.text_check(body, list(reversed(files)))
    for n in range(3):
        fewer = files[:n] + files[n + 1 :]
        assert drafts.text_check(body, fewer) != drafts.text_check(body, files)
    assert drafts.text_check("") == "47DEQpj8HBS"  # no file: the body alone, as before


def test_mail_to_yourself_is_not_marked_first_time():
    """Review of #311, N8: the user's own address is never in the sent table."""
    lines = summary_of(_draft(to=(ME,)))
    assert f"To: {ME}" in lines


# ── Round 2 of the review of #311 ─────────────────────────────────────────


def _unmark_refused(fake, status=429):
    """Graph refuses every PATCH that takes a mark off (throttled, as it often is just
    after a 429 on the send)."""
    original = fake.drafts._patch

    def answer(seen, match):
        values = [p["value"] for p in (seen.body or {}).get("singleValueExtendedProperties") or []]
        if values == [""]:
            return (status, {"error": {"code": "TooManyRequests"}}, {"Retry-After": "120"})
        return original(seen, match)

    fake.on(rf"/me/messages/({DRAFT})", answer, "PATCH")
    return original


@pytest.mark.asyncio
async def test_r2_1_throttled_send_and_unmark_then_a_later_call_sends(fake):
    """The common throttled case: the send and the PATCH taking the mark off both get a
    429. The refusal gives one instruction, and the later call it names goes through."""
    fake.drafts.add(draft_row())
    original = _unmark_refused(fake)
    fake.drafts.send_replies.append(THROTTLED)
    refusal = await refused(fake, "throttled")
    text = str(refusal)
    assert "Call outlook_send again later with the same summary" in text
    assert "Outlook." not in text.split("Call outlook_send")[1]
    assert "send_in_progress" not in text and "still marked" not in text
    assert fake.drafts.sent == [] and fake.drafts.property(DRAFT, drafts.SEND_PROPERTY_ID)
    fake.on(rf"/me/messages/({DRAFT})", original, "PATCH")
    assert (await call(fake))["outcome"] == "sent"
    assert fake.drafts.posts == [DRAFT, DRAFT] and fake.drafts.sent == [DRAFT]
    assert send_module._UNSENT == {}


@pytest.mark.asyncio
async def test_r2_1_after_a_restart_the_stale_mark_meets_one_instruction(fake, monkeypatch):
    """Another run of the server has neither the memory nor the key: the draft's seal no
    longer verifies, so the refusal is not_composed, with one way out (compose again, or
    the person sends it from Outlook), never "call again"."""
    fake.drafts.add(draft_row())
    _unmark_refused(fake)
    fake.drafts.send_replies.append(THROTTLED)
    await refused(fake, "throttled")
    monkeypatch.setattr(send_module, "_UNSENT", {})
    monkeypatch.setattr(keys, "PROCESS_KEY", keys.ProcessKey())
    refusal = await refused(fake, "not_composed")
    assert "call outlook_send again" not in str(refusal).lower()
    assert "outlook_compose" in str(refusal) and "Outlook" in str(refusal)


@pytest.mark.asyncio
async def test_r2_1_a_remembered_mark_never_lets_another_servers_through(fake):
    fake.drafts.add(draft_row())
    _unmark_refused(fake)
    fake.drafts.send_replies.append(THROTTLED)
    await refused(fake, "throttled")
    row = fake.drafts.rows[DRAFT]
    row["singleValueExtendedProperties"] = [
        p for p in row["singleValueExtendedProperties"] if p["id"] != drafts.SEND_PROPERTY_ID
    ] + [{"id": drafts.SEND_PROPERTY_ID, "value": "theirs:2026-12-08T17:00:00Z"}]
    await refused(fake, "send_in_progress")
    assert fake.drafts.sent == []


@pytest.mark.asyncio
async def test_r2_1_the_memory_is_bounded(fake, monkeypatch):
    monkeypatch.setattr(send_module, "_UNSENT_MAX", 2)
    for n in range(3):
        send_module._remember_unsent(f"d{n}", f"m{n}")
    assert send_module._UNSENT == {"d1": "m1", "d2": "m2"}


@pytest.mark.asyncio
async def test_r2_4_a_throttled_older_mail_search_refuses_as_throttled(fake):
    """Q7 is strict in a send: a throttled search refuses as throttled rather than
    marking a recipient first time and reading as a changed draft."""
    fake.drafts.add(draft_row(to=("new@unknown.example",)))
    lines = await ready_lines(fake)
    fake.on(
        "/me/mailFolders/sentitems/messages",
        lambda seen, match: THROTTLED if seen.search else fake.box._sent_items(seen, match),
    )
    refusal = await refused(fake, "throttled", lines)
    assert refusal.retry_after == 30 and writes(fake) == []


def test_r2_4_a_files_name_is_in_the_check():
    renamed = [drafts._file(file("a.pdf", file_id="f1")), drafts._file(file("b.pdf", file_id="f1"))]
    assert drafts.text_check("x", renamed[:1]) != drafts.text_check("x", renamed[1:])


# ── Round 3 of the review of #311: the two test gaps (R3-1) ───────────────


@pytest.mark.asyncio
async def test_r3_a_timeout_on_the_send_is_never_remembered_as_unsent(fake):
    """No answer to the send may mean it went: nothing is remembered, the mark stays,
    and a later call in the same run is refused, never sent again."""
    fake.drafts.add(draft_row())
    fake.drafts.send_replies.append(httpx.ReadTimeout("no answer"))
    with pytest.raises(GraphAPIError):
        await call(fake)
    assert send_module._UNSENT == {}
    refusal = await refused(fake, "send_in_progress")
    assert "Check Sent Items" in str(refusal)
    assert fake.drafts.posts == [DRAFT]


@pytest.mark.asyncio
async def test_r3_two_concurrent_calls_on_a_remembered_draft_send_once(fake):
    """A remembered mark lets a later call replace it, never skip the claim: of two calls
    at once on that draft, one proceeds and the other is refused before any request."""
    fake.drafts.add(draft_row())
    _unmark_refused(fake)
    fake.drafts.send_replies.append(THROTTLED)
    await refused(fake, "throttled")
    assert DRAFT in send_module._UNSENT
    fake.on(rf"/me/messages/({DRAFT})", fake.drafts._patch, "PATCH")
    fake.seen.clear()
    fake.delays.append((lambda s: s.path == "/$batch" or s.in_batch, 0.05))
    first, second = await asyncio.gather(call(fake), call(fake), return_exceptions=True)
    outcomes = sorted([type(first).__name__, type(second).__name__])
    assert outcomes == ["SendMismatchError", "dict"]
    refusal = first if isinstance(first, SendMismatchError) else second
    assert refusal.code == "send_in_progress"
    assert fake.drafts.posts == [DRAFT, DRAFT] and fake.drafts.sent == [DRAFT]
    assert sum(1 for s in fake.seen if s.path == "/$batch" and not s.in_batch) == 2


# ── On screen: Claude Code 2.1.346's approval prompt (1.36.2's rules) ──────


def test_the_description_takes_one_row_of_the_approval_prompt():
    """P-UI1 on Claude Code 2.1.346 (§9.3): the prompt draws two rows more than 2.1.340's,
    and send's two-row description, cut and with a "ctrl+o to expand" row, left 15 rows
    beside the summary, so 9 lines hid line 1 at 80x24. Like outlook_carry_out's since
    1.36.2, the description is one line within the 68 columns the box draws on one row;
    with no fold hint either, 8 lines leave rows to spare. It still says what the agent
    passes: compose's ready_to_send, its summary and handle, as the person approved it."""
    import inspect

    import outlook_mcp.server as server

    (line,) = inspect.getdoc(server.outlook_send).splitlines()
    assert len(line) <= 68, line
    for needed in ("summary", "handle", "ready_to_send", "the person approved", "as is"):
        assert needed in line, needed
    tool = server.mcp._tool_manager.get_tool("outlook_send")
    if tool is not None:
        assert tool.description == line


def test_every_summary_send_makes_fits_the_cap_with_line_one_first():
    """Whatever the draft, a summary handed out is at most 8 lines, and its first line is
    what can't be undone: a fold or a refusal never costs line 1."""
    ten = tuple(f"someone{n}@example.org" for n in range(10))
    for count in range(1, 11):
        draft = _draft(to=ten[:count], send_time="2026-12-09T17:00:00Z")
        try:
            lines = summary_of(draft, letters=set(ten))
        except drafts.Unshowable as refusal:
            assert "approval shows 8" in refusal.why
            continue
        assert len(lines) <= drafts.SUMMARY_MAX_LINES
        assert lines[0].startswith("Can't be undone: send this email on ")
