"""The send tier for ``outlook_send`` (7b step 1): real sends between the two test accounts.

    scripts/live-tests.sh live_send --sends 6 -- tests/test_live_intent_send.py

Six sends in all, each test reserving its own first (``tests/live_guard.SendGuard``):

- **Send now** (1): ``outlook_compose`` writes a draft to the pair and hands out
  ``ready_to_send``; the seal it wrote reads back unchanged and verifies; ``outlook_send``
  accepts compose's summary on the live draft (a refusal here is a finding, not a pass:
  the body as Graph gives it must read the same twice, or the text check refuses every
  send); the pair receives exactly one copy. **P-F7:** five seconds after the send, the
  same immutable id reads ``isDraft: false``, in Sent Items.
- **Send later** (1): a draft holding a send time six minutes ahead is ``scheduled``,
  reaches nobody in the first minute, and reaches the pair once its time has passed.
- **P-S2 (a)** (2): two ``/send`` on one draft, at once, around ``outlook_send`` (whose
  in-process claim would refuse the second): how many copies reach the pair says
  whether Graph alone sends once. Two servers on one mailbox rest on this.
- **P-S2 (b)** (2): the same on a draft deferred ten minutes, where a draft reads
  ``isDraft: true`` for the whole wait.

P-S2 records what Graph did as a warning ("live observation") and fails only when no
copy arrives: one copy or two are both findings, and the mark is kept either way.

Everything carries ``LIVE_SEND_SUBJECT`` and is purged from both mailboxes afterwards.
A deferred message that a failed test leaves in the Outbox still goes to the pair at its
time; ``scripts/live-tests.sh leftovers`` lists it, and ``clean`` removes it.
"""

from __future__ import annotations

import asyncio
import os
import uuid
import warnings
from datetime import datetime, timedelta, timezone

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.intents import draft_summary, ids
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.compose import compose
from outlook_mcp.intents.send import send
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.permissions import CATEGORY_MAIL_DRAFTS, CATEGORY_MAIL_SEND
from outlook_mcp.tools.mail_drafts import send_draft
from tests.conftest import LIVE_SEND_SUBJECT
from tests.live_guard import settings_from

pytestmark = [pytest.mark.live_send, pytest.mark.asyncio]

# Seconds to wait for mail to reach the other mailbox.
DELIVERY_WAIT = "240"
DELIVERED = ("--folder", "inbox", "--folder", "junkemail")
EVERYWHERE = (*DELIVERED, "--folder", "sentitems", "--folder", "deleteditems")
BODY = "Sent by outlook-mcp's live_send tier between its two test accounts. Safe to delete."
TOOLS = frozenset({"outlook_compose", "outlook_send"})


@pytest.fixture
def client(send_graph_client, monkeypatch):
    """The send tier's Graph client, as a process with the intent tools builds it: every
    SDK request asks for immutable ids too (decision D2), so P-F7 reads the same id."""
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", True)
    return send_graph_client


@pytest.fixture
def config(send_config):
    """The send tier's config, with drafts allowed too where a list limits writes."""
    if not send_config.allow_categories:
        return send_config
    allowed = set(send_config.allow_categories) | {CATEGORY_MAIL_DRAFTS, CATEGORY_MAIL_SEND}
    return send_config.model_copy(update={"allow_categories": sorted(allowed)})


@pytest.fixture
def me():
    signed_in = saved_username()
    if not signed_in:
        pytest.skip("No saved sign-in record: compose's seal and the receipt name the account")
    return signed_in


def _pair() -> str:
    return settings_from(os.environ).pair


def _marker(what: str) -> str:
    return f"{LIVE_SEND_SUBJECT} {what} {uuid.uuid4().hex[:8]}"


def _reserve(sends, count: int) -> None:
    reason = sends.reserve(count)
    if reason:
        pytest.skip(reason)


def _utc(moment: datetime) -> str:
    return moment.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _clean_up(mailbox, marker: str) -> None:
    """Purge every marked message from both mailboxes, Drafts included."""
    mailbox.run("pair", "purge", "--marker", marker, *EVERYWHERE)
    mailbox.run("main", "purge", "--marker", marker, *EVERYWHERE, "--folder", "drafts")


async def _ready(client, config, me, marker: str, **extra) -> dict:
    """A draft to the pair, written by compose: its `ready_to_send` (the summary and the
    handle send takes), with the draft's Graph id from compose's draft item added as
    `draft_id` for the checks and P-S2's classic sends."""
    env = await compose(
        client,
        body=BODY,
        to=[_pair()],
        subject=marker,
        config=config,
        signed_in=me,
        loaded_tools=TOOLS,
        **extra,
    )
    assert env["outcome"] == "done"
    ready = env["ready_to_send"]
    assert ready is not None, f"compose has no summary to send: {env['understood']}"
    (section,) = env["sections"]
    draft_id = section["items"][0]["id"]
    now = datetime.now(timezone.utc)
    assert draft_summary.HANDLES.draft_for(ready["handle"], me, now) == draft_id
    return {**ready, "draft_id": draft_id}


async def _read(client, path: str, params: dict) -> dict:
    async with IntentGraph(client.credential, RequestBudget(2)) as graph:
        return await graph.get(path, params, ids=False, prefer=draft_summary.HTML)


async def _draft(client, draft_id: str) -> dict:
    path, params = draft_summary.draft_reads(draft_id)[0]
    return await _read(client, path, params)


def _arrived(mailbox, marker: str, *, at_least: int, wait: str, timeout: float = 420) -> list:
    return mailbox.run(
        "pair",
        "find",
        "--marker",
        marker,
        *DELIVERED,
        "--min",
        str(at_least),
        "--wait",
        wait,
        timeout=timeout,
    )["messages"]


async def test_send_now_reaches_the_pair_once_and_reads_as_sent(
    client, config, me, sends, pair_mailbox
):
    """compose's summary is send's on a live draft, the seal reads back, one copy
    arrives, and P-F7: the same immutable id reads `isDraft: false` in Sent Items."""
    _reserve(sends, 1)
    marker = _marker("send-now")
    try:
        ready = await _ready(client, config, me, marker)
        draft_id = ready["draft_id"]
        seal = draft_summary.property_value(
            await _draft(client, draft_id), draft_summary.COMPOSE_PROPERTY_ID
        )
        assert seal == draft_summary.seal_of(me, draft_id), "the seal did not read back as written"
        assert draft_summary.seal_verifies(seal, me, draft_id)

        env = await send(
            client, summary=ready["summary"], handle=ready["handle"], config=config, signed_in=me
        )
        assert env["outcome"] == "sent"
        assert sends.reserved == 0, "the guard did not count the send"

        await asyncio.sleep(5)
        after = await _draft(client, draft_id)
        sent_items = await _read(client, "/me/mailFolders/sentitems", {"$select": "id"})
        assert after["isDraft"] is False, "P-F7: the sent draft's id still reads as a draft"
        assert after["parentFolderId"] == sent_items["id"], "P-F7: not in Sent Items"

        got = _arrived(pair_mailbox, marker, at_least=2, wait=DELIVERY_WAIT)
        assert len(got) == 1, f"{len(got)} copies reached the pair's Inbox or Junk Email"
        assert got[0]["from"] == "account"
    finally:
        _clean_up(pair_mailbox, marker)


async def test_send_later_holds_the_mail_until_its_time(client, config, me, sends, pair_mailbox):
    _reserve(sends, 1)
    marker = _marker("send-later")
    at = datetime.now(timezone.utc).replace(microsecond=0) + timedelta(minutes=6)
    try:
        ready = await _ready(client, config, me, marker, send_at=_utc(at))
        assert ready["summary"][0].startswith("Can't be undone: send this email on ")
        env = await send(
            client,
            summary=ready["summary"],
            handle=ready["handle"],
            config=config,
            signed_in=me,
        )
        assert env["outcome"] == "scheduled"
        assert env["understood"]["send_at"] == _utc(at)

        early = _arrived(pair_mailbox, marker, at_least=1, wait="60")
        assert early == [], "the mail arrived before its send time"
        late = _arrived(pair_mailbox, marker, at_least=1, wait="600", timeout=720)
        assert len(late) == 1, "the mail did not arrive after its send time"
    finally:
        _clean_up(pair_mailbox, marker)


async def _two_sends_at_once(client, config, draft_id: str) -> list[str]:
    """P-S2: `/send` twice on one draft, with no wait between. What each answered."""
    answers = await asyncio.gather(
        send_draft(client.sdk_client, draft_id, config=config),
        send_draft(client.sdk_client, draft_id, config=config),
        return_exceptions=True,
    )
    return [
        "sent"
        if isinstance(a, dict)
        else f"{type(a).__name__} {getattr(a, 'status_code', '')}".strip()
        for a in answers
    ]


async def test_p_s2_a_two_sends_of_one_draft(client, config, me, sends, pair_mailbox):
    """Whether Graph alone sends a draft once when `/send` comes twice at once."""
    _reserve(sends, 2)
    marker = _marker("p-s2-a")
    try:
        ready = await _ready(client, config, me, marker)
        answers = await _two_sends_at_once(client, config, ready["draft_id"])
        got = _arrived(pair_mailbox, marker, at_least=2, wait=DELIVERY_WAIT)
        warnings.warn(
            f"live observation (P-S2 a): {len(got)} copies reached the pair; "
            f"the two sends answered {answers}",
            stacklevel=2,
        )
        assert 1 <= len(got) <= 2, f"{len(got)} copies reached the pair"
    finally:
        _clean_up(pair_mailbox, marker)


async def test_p_s2_b_two_sends_of_one_deferred_draft(client, config, me, sends, pair_mailbox):
    """The same on a draft deferred ten minutes, which reads as a draft while it waits."""
    _reserve(sends, 2)
    marker = _marker("p-s2-b")
    at = datetime.now(timezone.utc).replace(microsecond=0) + timedelta(minutes=10)
    try:
        ready = await _ready(client, config, me, marker, send_at=_utc(at))
        answers = await _two_sends_at_once(client, config, ready["draft_id"])
        got = _arrived(pair_mailbox, marker, at_least=2, wait="900", timeout=1020)
        warnings.warn(
            f"live observation (P-S2 b): {len(got)} copies reached the pair; "
            f"the two sends answered {answers}",
            stacklevel=2,
        )
        assert 1 <= len(got) <= 2, f"{len(got)} copies reached the pair"
    finally:
        _clean_up(pair_mailbox, marker)
