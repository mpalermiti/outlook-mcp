"""Write-tier live guards for ``outlook_undo``'s reversals that no other live test
carries out (7a step 5).

``test_live_intent_schedule_undo.py`` undoes a created event, a changed event, a tidy
move and a created contact. Every other reversal undo can build is proven offline only
(``test_intent_undo.py`` asserts what undo *sends*). These carry each one out against
Graph and read the result back:

- tidy's changes to messages: ``restore_read_state``, ``restore_categories`` and
  ``restore_flag`` (PATCHes in a ``$batch``), and ``move_back`` from Archive and from
  Deleted Items after a tidy archive and delete, the folder read again first;
- ``draft_to_deleted_items``: a draft ``outlook_compose`` made goes to Deleted Items
  (the house rule), still a draft;
- ``delete_task``: a task ``outlook_capture_task`` made is deleted, with no
  ``If-Match`` (P-B4);
- ``restore_flag`` for ``outlook_follow_up``: a dated flag set by the tool goes back to
  none, and a flag the tool cleared goes back to flagged with its dates, the
  comparison of the flag as read with the receipt's holding across Graph's own zone
  (P-D4);
- ``patch_contact``: a contact ``outlook_save_contact`` updated gets its fields back,
  with ``If-Match``. No birthday: Outlook.com makes a read-only event on its Birthdays
  calendar from one, and in this file's first run (7a step 5) that event outlived the
  contact's delete (which only moves it to Deleted Items) and Graph won't delete it
  ("Read-only calendars can't be modified"); purging the contact removed it. The
  birthday's own restore passed in that run.

Nothing is sent: no test calls a send, drafts are addressed to
``live.write.guard@example.com``, and every request is held to the tier's guard
(``live_guard.NeverSends``). Everything carries the live-write markers and is removed in
a ``finally``.

    scripts/live-tests.sh live_write -- tests/test_live_intent_undo_write.py
"""

from __future__ import annotations

import asyncio
from datetime import datetime, timedelta, timezone
from urllib.parse import quote
from zoneinfo import ZoneInfo

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.config import Config
from outlook_mcp.errors import GraphAPIError
from outlook_mcp.graph import GraphClient
from outlook_mcp.intents import act, ids, receipts, store, tidy, undo
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.capture_task import capture_task
from outlook_mcp.intents.compose import compose
from outlook_mcp.intents.follow_up import follow_up
from outlook_mcp.intents.save_contact import address_filter, save_contact
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.tools.contacts import delete_contact
from outlook_mcp.tools.mail_drafts import create_draft, delete_draft
from outlook_mcp.tools.todo import delete_task
from tests.conftest import LIVE_WRITE_NAME, LIVE_WRITE_SUBJECT

pytestmark = [pytest.mark.live_write, pytest.mark.asyncio]

ZONE = "UTC"
GUARD = "live.write.guard@example.com"
UNDO_CONTACT = "live.write.undo.update@example.com"
TOOLS = frozenset(
    {
        "outlook_compose",
        "outlook_capture_task",
        "outlook_follow_up",
        "outlook_save_contact",
        "outlook_tidy",
        "outlook_undo",
        "outlook_carry_out",
    }
)


@pytest.fixture
def client(real_auth, monkeypatch):
    """A Graph client as a process with the intent tools loaded builds it."""
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", True)
    return GraphClient(real_auth.get_credential())


@pytest.fixture
def me():
    signed_in = saved_username()
    if not signed_in:
        pytest.skip("No saved sign-in record: a receipt names the account it was made for")
    return signed_in


def _q(value: str) -> str:
    return quote(value, safe="")


async def _get(client, path: str, params: dict | None = None) -> dict:
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        return await graph.get(path, params)


def _ops(receipt: dict, me: str) -> list[dict]:
    return receipts.expand(receipts.validate_receipt(receipt, account=me))


async def _undo(client, plan_store, me, receipt) -> tuple[dict, dict]:
    """Plan reversing ``receipt`` and carry the plan out: (the plan's answer, the run's)."""
    planned = await undo.plan_undo(
        client,
        receipt=receipt,
        config=Config(timezone=ZONE),
        signed_in=me,
        loaded_tools=TOOLS,
        plan_store=plan_store,
    )
    assert planned["outcome"] == "planned", planned
    assert planned["plan"]["route"] == "mailbox", planned
    done = await act.carry_out(
        client,
        tool="outlook_carry_out",
        summary=planned["plan"]["says"],
        plan_id=planned["plan_id"],
        skip=None,
        config=Config(timezone=ZONE),
        account=me,
        plan_store=plan_store,
    )
    return planned, done


# What To Do answers for a task that is no longer there (seen live, 7a step 5): a 400
# `invalidRequest`, inner `ParentFolderDoesNotContainTaskWithGivenId`, not a 404.
TODO_GONE = "does not contain a Task with given Id"


async def _gone(client, path: str) -> bool:
    try:
        await _get(client, path, {"$select": "id"})
    except GraphAPIError as error:
        if error.status_code == 404 or TODO_GONE in str(error):
            return True
        raise
    return False


async def _purge_message(client, message_id: str) -> None:
    from kiota_abstractions.api_error import APIError

    try:
        await client.sdk_client.me.messages.by_message_id(message_id).permanent_delete.post()
    except APIError as error:
        if error.response_status_code != 404:
            raise


# ── tidy's changes to messages ────────────────────────────────────────────


async def test_tidys_changes_to_messages_are_undone(real_graph_client, live_write_config, me):
    """Read state, a category, a flag, an archive and a delete, each carried out on two
    messages the test made and undone, the messages read back as they were."""
    from tests.test_live_intent_tidy import (
        _Made,
        _make_folder,
        _make_message,
        _remove,
        _settle,
        _state,
    )

    sdk = real_graph_client.sdk_client
    made = _Made()
    plan_store = store.PlanStore()

    async def tidy_then_undo(action: str, folder: str, **kwargs) -> tuple[dict, dict]:
        env = await tidy.plan_tidy(
            real_graph_client,
            action=action,
            folder=folder,
            config=Config(timezone=ZONE),
            zone=ZONE,
            signed_in=me,
            plan_store=plan_store,
            **kwargs,
        )
        assert env["outcome"] == "planned", env
        done = await act.carry_out(
            real_graph_client,
            tool="outlook_carry_out",
            summary=env["plan"]["says"],
            plan_id=env["plan_id"],
            skip=None,
            config=Config(timezone=ZONE),
            account=me,
            plan_store=plan_store,
        )
        assert done["outcome"] == "carried_out", done
        if action in tidy.MOVES:
            # Only a move can give a message a new id. A PATCH's receipt names the same
            # message, perhaps in the other id family: purging it twice is refused (403,
            # "Object cannot be deleted", seen live), not a 404.
            made.messages += [
                o["id"] for o in _ops(done["receipt"], me) if o["id"] not in made.messages
            ]
        _, back = await _undo(real_graph_client, plan_store, me, done["receipt"])
        assert [i["status"] for i in back["items"]] == ["done", "done"], back
        return done, back

    try:
        source = await _make_folder(sdk, made, "undo-patches")
        ids_ = [await _make_message(sdk, made, source, n) for n in range(2)]
        await _settle()

        await tidy_then_undo("mark_read", source)
        assert [(await _state(sdk, i)).is_read for i in ids_] == [False, False]

        category = "outlook-mcp live-write guard"
        await tidy_then_undo("categorize", source, to=category)
        tags = [(await _state(sdk, i)).categories or [] for i in ids_]
        assert all(category not in t for t in tags), tags

        await tidy_then_undo("flag", source)
        assert [(await _state(sdk, i)).flag.flag_status.value for i in ids_] == ["notFlagged"] * 2

        # An archive and a delete, each undone: from Archive, then from Deleted Items,
        # back to the folder they came from.
        for action in ("archive", "delete"):
            _, back = await tidy_then_undo(action, source)
            returned = [o["id"] for o in _ops(back["receipt"], me)]
            made.messages += [i for i in returned if i not in made.messages]
            assert [(await _state(sdk, i)).parent_folder_id for i in returned] == [source] * 2
    finally:
        await _remove(sdk, made)


# ── the private tools ─────────────────────────────────────────────────────


async def test_a_composed_draft_is_undone_to_deleted_items(client, live_write_config, me):
    env = await compose(
        client,
        body=f"{LIVE_WRITE_SUBJECT} undo",
        to=[GUARD],
        subject=LIVE_WRITE_SUBJECT,
        config=live_write_config,
        signed_in=me,
        loaded_tools=TOOLS,
    )
    draft_id = env["sections"][0]["items"][0]["id"]
    plan_store = store.PlanStore()
    try:
        assert env["outcome"] == "done", env
        _, back = await _undo(client, plan_store, me, env["receipt"])
        assert [i["status"] for i in back["items"]] == ["done"], back
        bin_id = (await _get(client, "/me/mailFolders/deleteditems", {"$select": "id"}))["id"]
        row = await _get(
            client, f"/me/messages/{_q(draft_id)}", {"$select": "parentFolderId,isDraft"}
        )
        assert row["parentFolderId"] == bin_id and row["isDraft"] is True, row
    finally:
        await _purge_message(client, draft_id)


async def test_a_captured_task_is_undone(client, live_write_config, me):
    env = await capture_task(
        client, titles=[LIVE_WRITE_NAME], config=live_write_config, signed_in=me
    )
    (item,) = env["sections"][0]["items"]
    path = f"/me/todo/lists/{_q(item['list_id'])}/tasks/{_q(item['id'])}"
    plan_store = store.PlanStore()
    try:
        assert env["outcome"] == "done", env
        planned, gone = await _undo(client, plan_store, me, env["receipt"])
        assert planned["plan"]["says"][0].startswith("Can't be undone: delete "), planned
        assert [i["status"] for i in gone["items"]] == ["done"], gone
        assert await _gone(client, path)
    finally:
        if not await _gone(client, path):
            await delete_task(
                client.sdk_client, item["id"], item["list_id"], config=live_write_config
            )


async def test_a_follow_up_flag_and_its_clearing_are_undone(client, live_write_config, me):
    draft = await create_draft(
        client.sdk_client,
        to=[GUARD],
        subject=LIVE_WRITE_SUBJECT,
        body=LIVE_WRITE_SUBJECT,
        config=live_write_config,
    )
    draft_id = draft["draft_id"]
    plan_store = store.PlanStore()
    zone = live_write_config.timezone
    by = (datetime.now(ZoneInfo(zone)) + timedelta(days=3)).strftime("%Y-%m-%d")

    async def flag_now() -> dict:
        row = await _get(client, f"/me/messages/{_q(draft_id)}", {"$select": "flag"})
        return row["flag"]

    try:
        # A flag the tool set, undone: no flag again.
        flagged = await follow_up(
            client, message_id=draft_id, by=by, config=live_write_config, signed_in=me
        )
        assert (await flag_now())["flagStatus"] == "flagged"
        _, back = await _undo(client, plan_store, me, flagged["receipt"])
        assert [i["status"] for i in back["items"]] == ["done"], back
        assert (await flag_now())["flagStatus"] == "notFlagged"

        # A flag the tool cleared, undone: flagged again, by the same day.
        await follow_up(client, message_id=draft_id, by=by, config=live_write_config, signed_in=me)
        cleared = await follow_up(
            client, message_id=draft_id, clear=True, config=live_write_config, signed_in=me
        )
        assert (await flag_now())["flagStatus"] == "complete"
        _, back = await _undo(client, plan_store, me, cleared["receipt"])
        assert [i["status"] for i in back["items"]] == ["done"], back
        flag = await flag_now()
        assert flag["flagStatus"] == "flagged", flag
        due = datetime.fromisoformat(f"{by}T00:00:00").replace(tzinfo=ZoneInfo(zone))
        assert flag["dueDateTime"]["dateTime"][:10] in {
            by,
            due.astimezone(timezone.utc).strftime("%Y-%m-%d"),
        }, flag
    finally:
        await delete_draft(client.sdk_client, draft_id, config=live_write_config)


async def _contacts_with(client, address: str) -> list[dict]:
    body = await _get(client, "/me/contacts", {"$filter": address_filter(address), "$select": "id"})
    return body.get("value") or []


async def test_a_contact_update_is_undone(client, live_write_config, me):
    made: set[str] = set()
    plan_store = store.PlanStore()
    try:
        first = await save_contact(
            client,
            person=UNDO_CONTACT,
            fields={"given_name": LIVE_WRITE_NAME, "company": "Undo Co"},
            config=live_write_config,
            signed_in=me,
            loaded_tools=TOOLS,
        )
        made.add(first["sections"][0]["items"][0]["contact_id"])
        # #259: a contact made a moment ago can take a while to show in a lookup.
        for _ in range(10):
            if await _contacts_with(client, UNDO_CONTACT):
                break
            await asyncio.sleep(1)

        second = await save_contact(
            client,
            person=UNDO_CONTACT,
            fields={"job_title": "Guard", "company": "Guard Co"},
            config=live_write_config,
            signed_in=me,
            loaded_tools=TOOLS,
        )
        item = second["sections"][0]["items"][0]
        made.add(item["contact_id"])
        assert item["created"] is False, second
        _, back = await _undo(client, plan_store, me, second["receipt"])
        assert [i["status"] for i in back["items"]] == ["done"], back
        stored = await _get(client, f"/me/contacts/{_q(item['contact_id'])}")
        assert not stored.get("jobTitle"), stored
        assert stored["companyName"] == "Undo Co", stored
    finally:
        for row in await _contacts_with(client, UNDO_CONTACT):
            made.add(row["id"])
        for contact_id in made:
            if contact_id:
                await delete_contact(client.sdk_client, contact_id, config=live_write_config)
