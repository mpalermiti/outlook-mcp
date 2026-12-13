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
  ``isDraft: true`` for the whole wait. The pair is watched until 12 minutes past the
  draft's send time, and nothing purges Drafts before then: a deferred message waits in
  Drafts until Exchange sends it, and run 3 (12-11) stopped watching about 5 minutes past
  the time and then purged Drafts, so its copy never went.

P-S2 records what Graph did as a warning ("live observation") and fails only when no
copy arrives: one copy or two are both findings, and the mark is kept either way.

Everything carries ``LIVE_SEND_SUBJECT`` and is purged from both mailboxes afterwards.
A deferred message waits in Drafts until it goes (P-S2 run 3, 12-11), so purging Drafts
takes it; one a failed run leaves there still goes to the pair at its time.
``scripts/live-tests.sh leftovers`` lists it, and ``clean`` removes it.
"""

from __future__ import annotations

import asyncio
import math
import os
import uuid
import warnings
from datetime import datetime, timedelta, timezone

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import draft_summary, ids
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.compose import compose
from outlook_mcp.intents.send import send
from outlook_mcp.intents.transport import IntentGraph, not_found
from outlook_mcp.permissions import CATEGORY_MAIL_DRAFTS, CATEGORY_MAIL_SEND
from outlook_mcp.tools.mail_drafts import send_draft
from tests.conftest import LIVE_SEND_SUBJECT
from tests.live_guard import SendRefused, settings_from

pytestmark = [pytest.mark.live_send, pytest.mark.asyncio]

# Seconds to wait for mail to reach the other mailbox.
DELIVERY_WAIT = "240"
DELIVERED = ("--folder", "inbox", "--folder", "junkemail")
EVERYWHERE = (*DELIVERED, "--folder", "sentitems", "--folder", "deleteditems")
BODY = "Sent by outlook-mcp's live_send tier between its two test accounts. Safe to delete."
TOOLS = frozenset({"outlook_compose", "outlook_send"})
# P-F7: how long the sent draft's id is read for, and how often. Microsoft: "Getting the
# message in Sent Items might not succeed immediately after sending the message. The
# copy of the message is not created until the message successfully sends."
SENT_COPY_WAIT = 60
SENT_COPY_POLL = 5
# P-S2 (b): how far past the deferred draft's send time the pair is watched for copies,
# and the earliest the clean-up may purge Drafts. Counted from the send time, never from
# the sends: a deferred message waits in Drafts until Exchange sends it, which can be
# minutes late, and live run 3 (12-11) watched 900 s from the sends, about 5 minutes past
# the time, then purged Drafts before the copy went (inconclusive).
DEFERRED_GRACE = timedelta(minutes=12)
# What the find's own process may take beyond its wait, so its timeout is never the
# shorter of the two.
FIND_SLACK = 120


@pytest.fixture
def client(request, monkeypatch):
    """The send tier's Graph client, as a process with the intent tools builds it: every
    SDK request asks for immutable ids too (decision D2), so compose's draft id is
    immutable and P-F7 reads the same id. The switch goes on before the client is built:
    GraphClient reads it once, in its constructor, and one built first asks for nothing
    (live 7b step 1: compose handed out a regular id, and P-F7 read a 404)."""
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", True)
    return request.getfixturevalue("send_graph_client")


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


def _seconds_until(moment: datetime) -> int:
    """Whole seconds from now to ``moment``, at least one."""
    return max(1, math.ceil((moment - datetime.now(timezone.utc)).total_seconds()))


async def _until(moment: datetime) -> None:
    """Sleep until ``moment``, when it is still ahead."""
    left = (moment - datetime.now(timezone.utc)).total_seconds()
    if left > 0:
        await asyncio.sleep(left)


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
    """The pair's copies of ``marker``, in its Inbox or Junk Email. Where each landed is
    recorded as a warning: the clean-up purges Junk Email too, so a junked send would
    otherwise leave no trace in the log."""
    got = mailbox.run(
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
    if got:
        warnings.warn(
            f"live observation ({marker.split()[-2]}): {len(got)} copy(ies) landed in "
            + ", ".join(sorted(m["folder"] for m in got)),
            stacklevel=2,
        )
    return got


async def _sent_copy(client, draft_id: str, marker: str) -> dict:
    """P-F7: the sent draft, read by its own id while Graph answers 404 or the id still
    reads as a draft (on its way out), for up to ``SENT_COPY_WAIT`` seconds. When it
    never reads as sent, Sent Items is listed (a GET) to tell a copy filed under another
    id, which no code here can change, from none yet."""
    waited = 0
    while waited < SENT_COPY_WAIT:
        await asyncio.sleep(SENT_COPY_POLL)
        waited += SENT_COPY_POLL
        try:
            row = await _draft(client, draft_id)
        except GraphAPIError as error:
            if not not_found(error):
                raise
            continue
        if row.get("isDraft") is not False:
            continue
        warnings.warn(
            f"live observation (P-F7): the id read as sent after {waited} s", stacklevel=2
        )
        return row
    listing = await _read(
        client,
        "/me/mailFolders/sentitems/messages",
        {"$select": "id,subject,isDraft", "$orderby": "sentDateTime desc", "$top": "25"},
    )
    copies = [m for m in listing.get("value", []) if marker in (m.get("subject") or "")]
    same = sum(m.get("id") == draft_id for m in copies)
    pytest.fail(
        f"P-F7: the draft's id did not read as sent for {SENT_COPY_WAIT} s after the send. "
        f"Sent Items holds {len(copies)} copy(ies), {same} under the draft's id"
    )


def _answer(answer: object) -> str:
    """One `/send`'s answer for the log: "sent", or the error's class, HTTP status and
    Graph's error code. Only the guard's own refusal adds its first line, which says why
    it stopped the request and names roles, never an address. Graph's text never: an
    Exchange recipient error can name the recipient (review of 2f665e4, S3)."""
    if isinstance(answer, dict):
        return "sent"
    parts = (getattr(answer, "status_code", None), getattr(answer, "error_code", None))
    head = " ".join([type(answer).__name__, *(str(p) for p in parts if p not in (None, ""))])
    if not isinstance(answer, SendRefused):
        return head
    lines = str(answer).strip().splitlines()
    return f"{head}: {lines[0]}" if lines else head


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
        before = await _draft(client, draft_id)
        # P-F7 needs an immutable id; a read asking for immutable ids answers with one.
        assert before["id"] == draft_id, "compose handed out an id of another family"
        seal = draft_summary.property_value(before, draft_summary.COMPOSE_PROPERTY_ID)
        assert seal == draft_summary.seal_of(me, draft_id), "the seal did not read back as written"
        assert draft_summary.seal_verifies(seal, me, draft_id)

        env = await send(
            client, summary=ready["summary"], handle=ready["handle"], config=config, signed_in=me
        )
        assert env["outcome"] == "sent"
        assert sends.reserved == 0, "the guard did not count the send"

        after = await _sent_copy(client, draft_id, marker)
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
    """P-S2: `/send` twice on one draft, with no wait between. What each answered.

    Fails at once when the guard stopped both: neither left, so there is nothing to
    wait for (live 7b step 1 waited 4 and 15 minutes for copies that could not come)."""
    answers = await asyncio.gather(
        send_draft(client.sdk_client, draft_id, config=config),
        send_draft(client.sdk_client, draft_id, config=config),
        return_exceptions=True,
    )
    said = [_answer(a) for a in answers]
    if all(s.startswith("SendRefused") for s in said):
        pytest.fail(f"P-S2: the guard stopped both sends before they left: {said}")
    return said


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
    """The same on a draft deferred ten minutes, which reads as a draft while it waits.

    The pair is watched until ``DEFERRED_GRACE`` past the send time (the find returns
    early only once both copies are in), and Drafts is never purged before then, whatever
    ends the test: a purge would take a copy that hadn't gone yet.

    What this holds is the double send: never two copies. Live on 2026-12-11 and
    2026-12-12, no copy came at all: the sends answered `sent` and 403
    `ErrorAccessDenied`, and 733 s past the send time nothing had reached the pair, A's
    Sent Items or Outbox, and no delivery report had come back (evals probe p48), while a
    single deferred send through `outlook_send` that afternoon arrived once after its
    time. So a deferred draft sent twice at once is not sent (contracts §18); zero copies
    is recorded, not failed."""
    _reserve(sends, 2)
    marker = _marker("p-s2-b")
    at = datetime.now(timezone.utc).replace(microsecond=0) + timedelta(minutes=10)
    deadline = at + DEFERRED_GRACE
    left = False
    try:
        ready = await _ready(client, config, me, marker, send_at=_utc(at))
        answers = await _two_sends_at_once(client, config, ready["draft_id"])
        left = True  # at least one /send went out (the guard did not stop both)
        wait = _seconds_until(deadline)
        got = _arrived(pair_mailbox, marker, at_least=2, wait=str(wait), timeout=wait + FIND_SLACK)
        warnings.warn(
            f"live observation (P-S2 b): {len(got)} copies reached the pair; "
            f"the two sends answered {answers}; watched until "
            f"{round((datetime.now(timezone.utc) - at).total_seconds())} s past the send time",
            stacklevel=2,
        )
        assert len(got) <= 1, f"{len(got)} copies reached the pair: Graph sent it twice"
    finally:
        # The purge runs however the wait ends: interrupted (Ctrl-C), the copy still in
        # Drafts is purged before it can go, rather than left to send after the run
        # (review of dbf3949, N1).
        try:
            if left:
                await _until(deadline)
        finally:
            _clean_up(pair_mailbox, marker)
