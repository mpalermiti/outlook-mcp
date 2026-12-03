"""Live guards for ``outlook_tidy`` and ``outlook_carry_out``: the queries, and a run.

Run with ``scripts/live-tests.sh live`` (the read-only guards) and
``scripts/live-tests.sh live_write`` (a tidy carried out), against the project's test
accounts. Deselected by default, so the offline suite and CI never run them.

The offline tests (``test_intent_tidy.py``, ``test_intent_carry_out.py``) assert what
the tools *send*. These assert what Graph *does* with it:

- ``live``: every new ``$filter`` shape tidy builds, oldest first: the OR'd senders with
  ``isRead`` and ``$count`` (P-F1), the scan's dates alone, the flagged clause, and
  the carry-out's membership listing with its ``$select`` (§5.11); the Focused Inbox
  overrides read; and a whole plan made against the Inbox, with no write.
- ``live_write``: a tidy planned and carried out on messages the test makes in a
  folder of its own: read state, flags, a category, a move and a delete, each read
  back, and a summary that differs refused with nothing changed. Nothing is sent: the
  messages are unsent items, and every request is held to ``NeverSends``. Everything
  carries the live-write markers and is removed in a ``finally``, messages first,
  then the folders.
"""

from __future__ import annotations

import secrets
from datetime import datetime, timezone

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import act, receipts, store, tidy
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.envelope import utc
from outlook_mcp.intents.people import parse_time, sender_of
from outlook_mcp.intents.transport import IntentGraph
from tests.conftest import LIVE_WRITE_NAME, LIVE_WRITE_SUBJECT

ZONE = "UTC"


def _now() -> datetime:
    return datetime.now(timezone.utc).replace(microsecond=0)


def _selection(**fields) -> dict:
    base = {"from": [], "from_domain": [], "older_than": None, "newer_than": None, "unread": None}
    return {**base, **fields}


async def _inbox_rows(graph: IntentGraph, top: int = 50) -> list[dict]:
    body = await graph.get(
        "/me/mailFolders/inbox/messages",
        {"$select": "id,from,receivedDateTime,isRead,flag", "$top": top},
    )
    return [r for r in body.get("value") or [] if isinstance(r, dict)]


def _senders(rows: list[dict]) -> list[str]:
    found = []
    for row in rows:
        address, _ = sender_of(row)
        if address and "@" in address and address not in found:
            found.append(address)
    return found


# ── live: the queries (read-only) ─────────────────────────────────────────


@pytest.mark.live
@pytest.mark.asyncio
class TestTidyQueries:
    async def test_filter_mode_ors_senders_counts_and_orders_oldest_first(self, real_graph_client):
        """P-F1 and §4.2: two OR'd senders with isRead, `$count` and oldest first."""
        async with IntentGraph(real_graph_client.credential, RequestBudget(20)) as graph:
            senders = _senders(await _inbox_rows(graph))
            if len(senders) < 2:
                pytest.skip("the Inbox has fewer than two senders")
            selection = _selection(**{"from": senders[:2]}, unread=False)
            inbox = await graph.get("/me/mailFolders/inbox", {"$select": "id"}, ids=False)
            rows, total, exact, _ = await tidy._listing(
                graph, inbox["id"], selection, "mark_unread", utc(_now())
            )
        assert exact is True and isinstance(total, int) and total >= len(rows)
        times = [parse_time(r["receivedDateTime"]) for r in rows]
        assert times == sorted(times)
        assert {sender_of(r)[0] for r in rows} <= set(senders[:2])

    async def test_scan_mode_sends_dates_only_and_matches_a_domain(self, real_graph_client):
        async with IntentGraph(real_graph_client.credential, RequestBudget(20)) as graph:
            senders = _senders(await _inbox_rows(graph))
            if not senders:
                pytest.skip("the Inbox has no sender")
            domain = senders[0].split("@", 1)[1]
            selection = _selection(from_domain=[domain])
            inbox = await graph.get("/me/mailFolders/inbox", {"$select": "id"}, ids=False)
            rows, total, _, scanned = await tidy._listing(
                graph, inbox["id"], selection, "archive", utc(_now())
            )
        assert rows, "the domain of an Inbox sender matched nothing"
        assert all(sender_of(r)[0].endswith("@" + domain) for r in rows)
        assert scanned and scanned >= len(rows)

    async def test_the_flagged_clause_keeps_only_flagged_mail(self, real_graph_client):
        async with IntentGraph(real_graph_client.credential, RequestBudget(20)) as graph:
            inbox = await graph.get("/me/mailFolders/inbox", {"$select": "id"}, ids=False)
            body = await graph.get(
                f"/me/mailFolders/{inbox['id']}/messages",
                {
                    "$filter": tidy.plan_filter(_selection(), "unflag", utc(_now())),
                    "$orderby": "receivedDateTime asc",
                    "$select": "id,flag",
                    "$top": 25,
                },
            )
        for row in body.get("value") or []:
            assert row["flag"]["flagStatus"] == "flagged"

    async def test_the_membership_listing_returns_the_planned_messages(self, real_graph_client):
        """§5.11: the carry-out listing, bounded by a plan's own window, with its select."""
        async with IntentGraph(real_graph_client.credential, RequestBudget(20)) as graph:
            inbox = await graph.get("/me/mailFolders/inbox", {"$select": "id"}, ids=False)
            selection = _selection()
            rows, _, _, _ = await tidy._listing(
                graph, inbox["id"], selection, "archive", utc(_now())
            )
            if not rows:
                pytest.skip("the Inbox is empty")
            rows = rows[:5]
            plan = {
                "source_folder_id": inbox["id"],
                "selection": selection,
                "action": "archive",
                "oldest": {"received": utc(parse_time(rows[0]["receivedDateTime"]))},
                "newest": {"received": utc(parse_time(rows[-1]["receivedDateTime"]))},
            }
            listed, whole = await act._membership(graph, plan)
        assert {r["id"] for r in rows} <= set(listed)
        row = listed[rows[0]["id"]]
        assert {"isRead", "categories", "flag"} <= set(row)
        assert whole in (True, False)

    async def test_the_overrides_read(self, real_graph_client):
        async with IntentGraph(real_graph_client.credential, RequestBudget(10)) as graph:
            assert await tidy._override_was(graph, "nobody.at.all@example.com") is None

    async def test_a_whole_plan_against_the_inbox_writes_nothing(self, real_graph_client):
        plan_store = store.PlanStore()
        env = await tidy.plan_tidy(
            real_graph_client,
            action="mark_read",
            folder="inbox",
            config=Config(),
            zone=ZONE,
            signed_in="owner@example.com",
            plan_store=plan_store,
        )
        assert env["outcome"] in ("planned", "nothing_to_do")
        if env["outcome"] == "planned":
            assert env["plan"]["resolved"]["folder_path"] == "Inbox"
            assert env["plan"]["route"] == "mailbox"
            assert plan_store.state_of(env["plan_id"]) == "issued"
            assert env["graph_requests"] <= 30


# ── live_write: a tidy carried out ────────────────────────────────────────


class _Made:
    """What the test made, so the `finally` removes all of it, whatever failed."""

    def __init__(self) -> None:
        self.folders: list[str] = []
        self.messages: list[str] = []


async def _make_folder(sdk, made: _Made, label: str) -> str:
    from msgraph.generated.models.mail_folder import MailFolder

    name = f"{LIVE_WRITE_NAME} tidy {label} {secrets.token_hex(3)}"
    folder = await sdk.me.mail_folders.post(MailFolder(display_name=name))
    made.folders.append(folder.id)
    return folder.id


async def _make_message(sdk, made: _Made, folder_id: str, n: int) -> str:
    from msgraph.generated.models.body_type import BodyType
    from msgraph.generated.models.item_body import ItemBody
    from msgraph.generated.models.message import Message

    message = await sdk.me.mail_folders.by_mail_folder_id(folder_id).messages.post(
        Message(
            subject=f"{LIVE_WRITE_SUBJECT} tidy {n}",
            body=ItemBody(content_type=BodyType.Text, content=LIVE_WRITE_SUBJECT),
            is_read=False,
        )
    )
    made.messages.append(message.id)
    # Unread, whatever a create leaves it as, so mark_read has something to do.
    await sdk.me.messages.by_message_id(message.id).patch(Message(is_read=False))
    return message.id


async def _remove(sdk, made: _Made) -> None:
    """Every message the test made, wherever it is now, then its folders."""
    from kiota_abstractions.api_error import APIError

    for message_id in made.messages:
        try:
            await sdk.me.messages.by_message_id(message_id).permanent_delete.post()
        except APIError as exc:
            if exc.response_status_code != 404:
                raise
    for folder_id in made.folders:
        try:
            await sdk.me.mail_folders.by_mail_folder_id(folder_id).permanent_delete.post()
        except APIError as exc:
            if exc.response_status_code != 404:
                await sdk.me.mail_folders.by_mail_folder_id(folder_id).delete()


async def _state(sdk, message_id: str):
    from msgraph.generated.users.item.messages.item.message_item_request_builder import (
        MessageItemRequestBuilder,
    )

    from outlook_mcp.pagination import build_request_config

    config = build_request_config(
        MessageItemRequestBuilder.MessageItemRequestBuilderGetQueryParameters,
        {"$select": "id,isRead,categories,flag,parentFolderId"},
    )
    return await sdk.me.messages.by_message_id(message_id).get(request_configuration=config)


async def _plan_and_run(client, plan_store, account, folder_id, **kwargs) -> tuple[dict, dict]:
    env = await tidy.plan_tidy(
        client,
        folder=folder_id,
        config=Config(),
        zone=ZONE,
        signed_in=account,
        plan_store=plan_store,
        **kwargs,
    )
    assert env["outcome"] == "planned", env["outcome"]
    result = await act.carry_out(
        client,
        tool="outlook_carry_out",
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=None,
        config=Config(),
        account=account,
        plan_store=plan_store,
    )
    return env, result


@pytest.mark.live_write
@pytest.mark.asyncio
async def test_a_tidy_is_planned_carried_out_and_read_back(real_graph_client):
    """Read state, a flag, a category, a move and a delete, each carried out on three
    messages the test made, read back, and recorded in a sealed receipt."""
    sdk = real_graph_client.sdk_client
    me = await sdk.me.get()
    account = (me.user_principal_name or me.mail or "").lower()
    assert account, "the signed-in account has no name"
    made = _Made()
    plan_store = store.PlanStore()
    try:
        source = await _make_folder(sdk, made, "from")
        target = await _make_folder(sdk, made, "to")
        ids = [await _make_message(sdk, made, source, n) for n in range(3)]
        # Messages made a moment ago: give the store's clock a second to pass them.
        await _settle()

        # A summary that differs changes nothing.
        env = await tidy.plan_tidy(
            real_graph_client,
            action="mark_read",
            folder=source,
            config=Config(),
            zone=ZONE,
            signed_in=account,
            plan_store=plan_store,
        )
        assert env["outcome"] == "planned" and env["plan"]["count"]["covered"] == 3
        with pytest.raises(PlanRefusedError) as refused:
            await act.carry_out(
                real_graph_client,
                tool="outlook_carry_out",
                summary=[*env["plan"]["says"][:-1], env["plan"]["says"][-1] + "."],
                plan_id=env["plan_id"],
                skip=None,
                config=Config(),
                account=account,
                plan_store=plan_store,
            )
        assert refused.value.code == "plan_summary_mismatch"
        assert [(await _state(sdk, i)).is_read for i in ids] == [False] * 3

        # Read state, skipping item 3 by its number.
        result = await act.carry_out(
            real_graph_client,
            tool="outlook_carry_out",
            summary=env["plan"]["says"],
            plan_id=env["plan_id"],
            skip=[3],
            config=Config(),
            account=account,
            plan_store=plan_store,
        )
        assert [i["status"] for i in result["items"]] == ["done", "done", "skipped_by_request"]
        planned = plans_ids(plan_store, env["plan_id"])
        read = {i: (await _state(sdk, i)).is_read for i in planned}
        assert [read[i] for i in planned] == [True, True, False]
        ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=account))
        assert [o["op"] for o in ops] == ["read_state", "read_state"]

        # A flag, then a category.
        _, flagged = await _plan_and_run(
            real_graph_client, plan_store, account, source, action="flag"
        )
        assert flagged["outcome"] == "carried_out"
        assert [(await _state(sdk, i)).flag.flag_status.value for i in ids] == ["flagged"] * 3
        category = "outlook-mcp live-write guard"
        _, tagged = await _plan_and_run(
            real_graph_client, plan_store, account, source, action="categorize", to=category
        )
        assert tagged["outcome"] == "carried_out"
        tags = [(await _state(sdk, i)).categories or [] for i in ids]
        assert all(category in t for t in tags)

        # A move to the test's other folder: each message is found where the move put it.
        _, moved = await _plan_and_run(
            real_graph_client, plan_store, account, source, action="move", to=target
        )
        assert moved["outcome"] == "carried_out"
        ops = receipts.expand(receipts.validate_receipt(moved["receipt"], account=account))
        assert [o["op"] for o in ops] == ["moved"] * 3
        new_ids = [o["id"] for o in ops]
        made.messages += [i for i in new_ids if i not in made.messages]
        assert [(await _state(sdk, i)).parent_folder_id for i in new_ids] == [target] * 3

        # A delete, from there: to Deleted Items, never a hard delete.
        _, deleted = await _plan_and_run(
            real_graph_client, plan_store, account, target, action="delete"
        )
        assert deleted["outcome"] == "carried_out"
        ops = receipts.expand(receipts.validate_receipt(deleted["receipt"], account=account))
        assert [o["op"] for o in ops] == ["deleted"] * 3
        made.messages += [o["id"] for o in ops if o["id"] not in made.messages]
        bin_id = (await sdk.me.mail_folders.by_mail_folder_id("deleteditems").get()).id
        assert [(await _state(sdk, o["id"])).parent_folder_id for o in ops] == [bin_id] * 3
    finally:
        await _remove(sdk, made)


def plans_ids(plan_store: store.PlanStore, plan_id: str) -> list[str]:
    """The ids a stored plan acts on, read back from the store (the preview omits them)."""
    import json

    return list(json.loads(plan_store._entries[plan_id].blob)["ids"])


async def _settle() -> None:
    import asyncio

    await asyncio.sleep(2)
