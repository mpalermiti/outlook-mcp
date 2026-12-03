"""Write-tier live guards for the four private intent tools (7a step 2).

The offline tests (``test_intent_compose.py`` and the others) prove what each tool
sends. Only Graph can say that it is taken as sent and lands as built:

- ``outlook_compose``: a new draft whose Markdown body arrives as HTML, and a reply
  draft above its quote, each read back; the draft's etag has the shape the
  receipt keeps.
- ``outlook_capture_task``: a task with a due date, a reminder and a link back to
  a message, all in one POST (``linkedResources`` on the create), read back.
- ``outlook_follow_up``: a dated flag whose start and due, sent as wall times in an
  IANA zone, read back as the same instants (P-D4), then cleared by its
  conversation, the thread form's open-flag read finding it.
- ``outlook_save_contact``: a contact created with a birthday, then updated by its
  address rather than made twice, the Q3 lookup (§2.6) finding it, a new birthday
  keeping its receipt (Graph stores the old one as a date-time); and a contact
  saved with its address in mixed case, found by the address in lower case.

Every receipt is checked to verify under this process's key.

Nothing is sent: no test here calls a send, and every request is held to the
tier's guard (``live_guard.NeverSends``). Drafts are addressed to
``live.write.guard@example.com`` with LIVE_WRITE_SUBJECT as their subject, a reply's
included, so none names a real correspondent; the flag goes on such a draft; the
task and the contact carry LIVE_WRITE_NAME. Each is deleted in a ``finally``, and a
reply's original gets its read state back.

    scripts/live-tests.sh live_write -- tests/test_live_intent_private_write.py
"""

from __future__ import annotations

import asyncio
from datetime import datetime, timedelta, timezone
from urllib.parse import quote
from zoneinfo import ZoneInfo

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.graph import GraphClient
from outlook_mcp.intents import ids, receipts
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.capture_task import capture_task
from outlook_mcp.intents.compose import compose
from outlook_mcp.intents.follow_up import follow_up
from outlook_mcp.intents.save_contact import save_contact
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.tools.contacts import create_contact, delete_contact
from outlook_mcp.tools.mail_drafts import create_draft, delete_draft
from outlook_mcp.tools.todo import delete_task
from tests.conftest import LIVE_WRITE_NAME, LIVE_WRITE_SUBJECT

pytestmark = [pytest.mark.live_write, pytest.mark.asyncio]

GUARD = "live.write.guard@example.com"
CONTACT = "live.write.contact@example.com"
MIXED = "Live.Write.Case@Example.com"
TOOLS = frozenset({"outlook_compose", "outlook_save_contact"})


@pytest.fixture
def client(real_auth, monkeypatch):
    """A Graph client as a process with the intent tools loaded builds it: every SDK
    request asks for immutable ids too (decision D2)."""
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", True)
    return GraphClient(real_auth.get_credential())


@pytest.fixture
def me():
    signed_in = saved_username()
    if not signed_in:
        pytest.skip("No saved sign-in record: a receipt names the account it was made for")
    return signed_in


async def _get(client, path: str, params: dict | None = None) -> dict:
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        return await graph.get(path, params)


def _op_kinds(env: dict, me: str) -> list[tuple[str, str]]:
    verified = receipts.validate_receipt(env["receipt"], account=me)
    return [(op["op"], op["kind"]) for op in receipts.expand(verified)]


async def _recent_inbox_message(client) -> dict:
    body = await _get(
        client,
        "/me/mailFolders/inbox/messages",
        {"$top": 10, "$select": "id,isRead,subject,isDraft"},
    )
    for row in body.get("value") or []:
        if row.get("isDraft") is not True:
            return row
    pytest.skip("The Inbox has no message to draft a reply from or link a task to")


async def _put_back_read_state(client, message: dict) -> None:
    """A reply draft marks its original read; the mailbox is left as it was found."""
    if message.get("isRead") is False:
        async with IntentGraph(client.credential, RequestBudget(2)) as graph:
            await graph.write(
                "PATCH", f"/me/messages/{quote(message['id'], safe='')}", {"isRead": False}
            )


# ── outlook_compose ───────────────────────────────────────────────────────


async def test_compose_writes_a_new_draft_that_reads_back_as_built(client, live_write_config, me):
    env = await compose(
        client,
        body=f"{LIVE_WRITE_SUBJECT}\n\n**bold** and - a list:\n\n- one\n- two",
        to=[GUARD],
        subject=LIVE_WRITE_SUBJECT,
        config=live_write_config,
        signed_in=me,
        loaded_tools=TOOLS,
    )
    draft_id = env["sections"][0]["items"][0]["id"]
    try:
        assert env["outcome"] == "done"
        (who,) = env["sections"][0]["items"][0]["to"]
        assert who["address"] == GUARD
        assert ("first_time" in who["warnings"]) is (not who["known"])
        stored = await _get(
            client, f"/me/messages/{quote(draft_id, safe='')}", {"$select": "isDraft,subject,body"}
        )
        assert stored["isDraft"] is True and stored["subject"] == LIVE_WRITE_SUBJECT
        assert "<strong>bold</strong>" in stored["body"]["content"]
        assert _op_kinds(env, me) == [("created", "draft")]
        (op,) = receipts.expand(receipts.validate_receipt(env["receipt"], account=me))
        assert op["etag_after"], "Graph's etag for the draft did not have a receipt's shape"
    finally:
        await delete_draft(client.sdk_client, draft_id, config=live_write_config)


async def test_compose_drafts_a_reply_above_the_quote(client, live_write_config, me):
    original = await _recent_inbox_message(client)
    env = None
    try:
        env = await compose(
            client,
            mode="reply",
            message_id=original["id"],
            to=[GUARD],
            subject=LIVE_WRITE_SUBJECT,
            body=f"{LIVE_WRITE_SUBJECT} above the quote",
            config=live_write_config,
            signed_in=me,
            loaded_tools=TOOLS,
        )
        item = env["sections"][0]["items"][0]
        assert [w["address"] for w in item["to"]] == [GUARD]
        stored = await _get(
            client,
            f"/me/messages/{quote(item['id'], safe='')}",
            {"$select": "isDraft,subject,body,conversationId"},
        )
        assert stored["isDraft"] is True and stored["subject"] == LIVE_WRITE_SUBJECT
        assert item["conversation_id"] == stored["conversationId"]
        content = stored["body"]["content"]
        assert f"{LIVE_WRITE_SUBJECT} above the quote" in content
        kinds = _op_kinds(env, me)
        assert kinds[0] == ("created", "draft")
        # Exchange marks the original read when the draft is made; the receipt says so.
        assert (("read_state", "message") in kinds) is (original.get("isRead") is False)
    finally:
        if env is not None:
            await delete_draft(
                client.sdk_client, env["sections"][0]["items"][0]["id"], config=live_write_config
            )
        await _put_back_read_state(client, original)


# ── outlook_capture_task ──────────────────────────────────────────────────


async def test_capture_task_takes_due_reminder_and_link_in_one_post(client, live_write_config, me):
    source = await _recent_inbox_message(client)
    zone = live_write_config.timezone
    tomorrow = (datetime.now(ZoneInfo(zone)) + timedelta(days=1)).strftime("%Y-%m-%d")
    env = await capture_task(
        client,
        titles=[LIVE_WRITE_NAME],
        due=f"{tomorrow}T09:30",
        reminder=True,
        from_message_id=source["id"],
        config=live_write_config,
        signed_in=me,
    )
    (item,) = env["sections"][0]["items"]
    try:
        assert env["outcome"] == "done" and item["due"] == tomorrow
        task = await _get(
            client,
            f"/me/todo/lists/{quote(item['list_id'], safe='')}/tasks/{quote(item['id'], safe='')}",
            {"$expand": "linkedResources"},
        )
        assert task["title"] == LIVE_WRITE_NAME
        assert task["dueDateTime"]["dateTime"].startswith(tomorrow)
        assert task["isReminderOn"] is True
        (link,) = task["linkedResources"]
        assert link["externalId"] == source["id"]
        assert link["webUrl"].startswith("https://")
        assert _op_kinds(env, me) == [("created", "task")]
    finally:
        await delete_task(client.sdk_client, item["id"], item["list_id"], config=live_write_config)


# ── outlook_follow_up ─────────────────────────────────────────────────────


async def test_follow_up_flags_by_a_date_and_clears(client, live_write_config, me):
    draft = await create_draft(
        client.sdk_client,
        to=[GUARD],
        subject=LIVE_WRITE_SUBJECT,
        body=LIVE_WRITE_SUBJECT,
        config=live_write_config,
    )
    draft_id = draft["draft_id"]
    try:
        zone = live_write_config.timezone
        by = (datetime.now(ZoneInfo(zone)) + timedelta(days=3)).strftime("%Y-%m-%d")
        env = await follow_up(
            client, message_id=draft_id, by=by, config=live_write_config, signed_in=me
        )
        flag = (
            await _get(client, f"/me/messages/{quote(draft_id, safe='')}", {"$select": "flag"})
        )["flag"]
        assert flag["flagStatus"] == "flagged"
        # P-D4: the due date went out as a wall time in an IANA zone; whatever zone
        # Graph answers in, it names the same instant.
        sent_due = datetime.fromisoformat(f"{by}T00:00:00").replace(tzinfo=ZoneInfo(zone))
        shown = env["sections"][0]["items"][0]["flag"]["due"]
        assert shown == sent_due.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        assert flag["dueDateTime"]["dateTime"][:10] in {
            by,
            sent_due.astimezone(timezone.utc).strftime("%Y-%m-%d"),
        }
        assert _op_kinds(env, me) == [("flag", "message")]

        conversation = (
            await _get(
                client, f"/me/messages/{quote(draft_id, safe='')}", {"$select": "conversationId"}
            )
        )["conversationId"]
        cleared = await follow_up(
            client, thread=conversation, clear=True, config=live_write_config, signed_in=me
        )
        flag = (
            await _get(client, f"/me/messages/{quote(draft_id, safe='')}", {"$select": "flag"})
        )["flag"]
        assert flag["flagStatus"] == "complete"
        assert [i["id"] for i in cleared["sections"][0]["items"]] == [draft_id]
        assert cleared["sections"][0]["items"][0]["flag"]["status"] == "complete"
        assert _op_kinds(cleared, me) == [("flag", "message")]
    finally:
        await delete_draft(client.sdk_client, draft_id, config=live_write_config)


# ── outlook_save_contact ──────────────────────────────────────────────────


async def _contacts_with(client, address: str) -> list[dict]:
    body = await _get(
        client,
        "/me/contacts",
        {"$filter": f"emailAddresses/any(a:a/address eq '{address}')", "$select": "id"},
    )
    return body.get("value") or []


async def test_save_contact_creates_then_updates_never_twice(client, live_write_config, me):
    made: set[str] = set()
    try:
        first = await save_contact(
            client,
            person=CONTACT,
            fields={
                "given_name": LIVE_WRITE_NAME,
                "company": "Guard Co",
                "birthday": "1990-05-01",
            },
            config=live_write_config,
            signed_in=me,
            loaded_tools=TOOLS,
        )
        made.add(first["sections"][0]["items"][0]["contact_id"])
        assert first["sections"][0]["items"][0]["created"] is True
        assert _op_kinds(first, me) == [("created", "contact")]
        # #259: a contact made a moment ago can take a while to show in a lookup.
        for _ in range(10):
            if await _contacts_with(client, CONTACT):
                break
            await asyncio.sleep(1)

        second = await save_contact(
            client,
            person=CONTACT,
            fields={"job_title": "Guard", "company": "Guard Co", "birthday": "1991-06-02"},
            config=live_write_config,
            signed_in=me,
            loaded_tools=TOOLS,
        )
        item = second["sections"][0]["items"][0]
        made.add(item["contact_id"])
        assert item["created"] is False
        assert item["after"] == {"agent_wrote": {"job_title": "Guard", "birthday": "1991-06-02"}}
        assert _op_kinds(second, me) == [("updated", "contact")]
        (op,) = receipts.expand(receipts.validate_receipt(second["receipt"], account=me))
        assert op["was"]["others_wrote"]["birthday"] == "1990-05-01"
        assert len(await _contacts_with(client, CONTACT)) == 1
        stored = await _get(client, f"/me/contacts/{quote(item['contact_id'], safe='')}")
        assert stored["jobTitle"] == "Guard" and stored["companyName"] == "Guard Co"
        assert stored["birthday"].startswith("1991-06-02")
    finally:
        for row in await _contacts_with(client, CONTACT):
            made.add(row["id"])
        for contact_id in made:
            if contact_id:
                await delete_contact(client.sdk_client, contact_id, config=live_write_config)


async def test_save_contact_finds_an_address_saved_in_mixed_case(client, live_write_config, me):
    """The lookup goes out in lower case; a contact saved with capitals in its address
    must still be found and updated, not joined by a second."""
    made = await create_contact(
        client.sdk_client, first_name=LIVE_WRITE_NAME, email=MIXED, config=live_write_config
    )
    ids = {made["id"]} if made.get("id") else set()
    try:
        for _ in range(10):
            if await _contacts_with(client, MIXED.lower()):
                break
            await asyncio.sleep(1)
        env = await save_contact(
            client,
            person=MIXED.lower(),
            fields={"job_title": "Guard"},
            config=live_write_config,
            signed_in=me,
            loaded_tools=TOOLS,
        )
        item = env["sections"][0]["items"][0]
        ids.add(item["contact_id"])
        assert item["created"] is False, "the lower-case lookup missed the mixed-case address"
        assert len(await _contacts_with(client, MIXED.lower())) == 1
    finally:
        for row in await _contacts_with(client, MIXED.lower()):
            ids.add(row["id"])
        for contact_id in ids:
            if contact_id:
                await delete_contact(client.sdk_client, contact_id, config=live_write_config)
