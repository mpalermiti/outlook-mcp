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
- 7b step 2 (§12.12; the rule test's undo check changed after its run of 2026-12-13,
  where a GET of the deleted rule answered 500, not 404): ``live`` reads the inbox rules in the
  plan's terms, a listing row and the same rule read by its id; ``live_write`` carries
  out, with ``outlook_carry_out_far_reaching``, a tidy that adds a rule and one that sets
  a Focused Inbox override (posted, then changed in place), both for
  ``live_guard.LIVE_RULE_SENDER``, a made-up sender no real mail comes from; reads each
  back as Graph holds it; and undoes the rule. Each test sweeps the live tests' rules or
  overrides before it starts and in its ``finally`` (``live_mailbox.is_test_rule``,
  ``is_test_override``: never another), and ``scripts/live-tests.sh leftovers`` and
  ``clean`` list and remove what a killed run left.
"""

from __future__ import annotations

import secrets
from datetime import datetime, timezone

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import GraphAPIError, PlanRefusedError
from outlook_mcp.intents import act, inbox_rules, receipts, store, tidy, undo
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.envelope import utc
from outlook_mcp.intents.people import parse_time, sender_of
from outlook_mcp.intents.transport import IntentGraph, not_found
from tests import live_mailbox
from tests.conftest import LIVE_WRITE_NAME, LIVE_WRITE_SUBJECT
from tests.live_guard import LIVE_RULE_SENDER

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
            rows, total, exact, _, outside = await tidy._listing(
                graph, inbox["id"], selection, "mark_unread", utc(_now())
            )
        # Every row Graph listed holds to the selection locally (`in_selection`): its
        # parentFolderId reads in the same form as the folder's own id, and its sender
        # matches (review of 07e17c3). If not, every tidy would be nothing_to_do.
        assert outside == 0, f"{outside} listed row(s) failed the local selection hold"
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
            rows, total, _, scanned, outside = await tidy._listing(
                graph, inbox["id"], selection, "archive", utc(_now())
            )
        assert outside == 0, f"{outside} scanned row(s) of the domain failed the local hold"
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
            rows, _, _, _, outside = await tidy._listing(
                graph, inbox["id"], selection, "archive", utc(_now())
            )
            # No sender in this selection: each row is held on its folder and window alone.
            assert outside == 0, f"{outside} Inbox row(s) failed the local folder hold"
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

    async def test_the_inbox_rules_read_in_the_plans_terms(self, real_graph_client):
        """7b step 2: the rules listing (at most 10 pages) reaches its end, and a rule read
        by its id gives what its listing row gives, as `inbox_rules.view` reads them:
        undo compares a rule's listing row with the snapshot of a POST's reply (it read
        the rule by id until a missing rule's GET answered 500, live 2026-12-13). Rows a tidy
        rule never matches (`view` is None) are counted, not shown: their names are the
        account owner's."""
        async with IntentGraph(real_graph_client.credential, RequestBudget(12)) as graph:
            rows, whole = await inbox_rules.list_rules(graph)
            assert whole, "the inbox rules listing didn't end within 10 pages"
            if not rows:
                pytest.skip("the account has no inbox rule")
            first = rows[0]
            by_id = await graph.get(inbox_rules.rule_path(first["id"]), ids=False)
        assert by_id.get("id") == first["id"]
        # Compared into a bool first: a failed assert must not print the owner's rules
        # (their names, addresses and folder ids) in own-mailbox mode (review N5).
        same = inbox_rules.view(by_id) == inbox_rules.view(first)
        assert same, "a rule read by its id reads unlike its listing row"
        unreadable = sum(1 for r in rows if inbox_rules.view(r) is None)
        assert 0 <= unreadable <= len(rows)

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

    # A plan that keeps acting shows its folders whole or is refused (FOLDER_CUT): a rule's
    # target has 39 columns, so the keep-acting tests pass 2-letter labels (37 here).
    name = f"{LIVE_WRITE_NAME} {label} {secrets.token_hex(3)}"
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


# ── live_write: a rule and an override, carried out far-reaching (7b step 2) ──

FAR = "outlook_carry_out_far_reaching"
# A made-up sender at a reserved domain no mail comes from (`live_guard.LIVE_RULE_SENDER`):
# the rule and override this test makes can't act on the account's own or seeded mail,
# and `scripts/live-tests.sh leftovers` and `clean` find exactly them by it.
RULE_SENDER = LIVE_RULE_SENDER


async def _make_message_from(sdk, made: _Made, folder_id: str, n: int, sender: str) -> str:
    """An unsent item in ``folder_id`` whose `from` is ``sender``, so a tidy selection by
    sender finds it. Nothing is sent: it is only saved."""
    from msgraph.generated.models.body_type import BodyType
    from msgraph.generated.models.email_address import EmailAddress
    from msgraph.generated.models.item_body import ItemBody
    from msgraph.generated.models.message import Message
    from msgraph.generated.models.recipient import Recipient

    message = await sdk.me.mail_folders.by_mail_folder_id(folder_id).messages.post(
        Message(
            subject=f"{LIVE_WRITE_SUBJECT} rule {n}",
            body=ItemBody(content_type=BodyType.Text, content=LIVE_WRITE_SUBJECT),
            from_=Recipient(email_address=EmailAddress(address=sender)),
            is_read=False,
        )
    )
    made.messages.append(message.id)
    # Unread, whatever a create leaves it as, so mark_read has something to do.
    await sdk.me.messages.by_message_id(message.id).patch(Message(is_read=False))
    return message.id


async def _sweep_test_rules(client, *ids: str) -> None:
    """Delete this test's rules: each id given, and every rule `live_mailbox` counts as a
    live test's (tidy's name, and mail from `RULE_SENDER` its only condition), so a rule
    an earlier run left, or one renamed by Graph but found by id, goes too (review S4).
    Never any other rule. A listing that doesn't end, or is refused, fails the test.
    Only a rule the whole listing holds is deleted: an id it doesn't hold is gone already
    (undo deleted it), and what Graph answers a DELETE of a missing rule is unproven (its
    GET answers 500, live 2026-12-13)."""
    async with IntentGraph(client.credential, RequestBudget(40)) as graph:
        rows, whole = await inbox_rules.list_rules(graph)
        assert whole, "the inbox rules listing didn't end: test rules may be left behind"
        doomed = {r.get("id") for r in rows if live_mailbox.is_test_rule(r) or r.get("id") in ids}
        for rule_id in sorted(i for i in doomed if isinstance(i, str)):
            try:
                await graph.delete(inbox_rules.rule_path(rule_id))
            except GraphAPIError as error:
                if not not_found(error):
                    raise


async def _sweep_test_overrides(client) -> None:
    """Delete every override `live_mailbox` counts as a live test's (for `RULE_SENDER`),
    through the SDK, as the classic `outlook_delete_inbox_override` removes one."""
    async with IntentGraph(client.credential, RequestBudget(10)) as graph:
        row, whole = await inbox_rules.read_override(graph, RULE_SENDER)
    assert row is not None or whole, "the overrides listing didn't end"
    if row is not None and live_mailbox.is_test_override(row):
        overrides = client.sdk_client.me.inference_classification.overrides
        await overrides.by_inference_classification_override_id(row["id"]).delete()


async def _rules_or_skip(client) -> None:
    """An account that refuses its rules listing can't hold a rule: skip, writing nothing."""
    async with IntentGraph(client.credential, RequestBudget(2)) as graph:
        try:
            await graph.get(inbox_rules.RULES, ids=False)
        except GraphAPIError as error:
            if error.status_code == 403:
                pytest.skip("this account refuses its inbox rules listing (RULE_LIST_DENIED)")
            raise


async def _carry(client, plan_store, account, env, config, tool=FAR) -> dict:
    return await act.carry_out(
        client,
        tool=tool,
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=None,
        config=config,
        account=account,
        plan_store=plan_store,
    )


@pytest.mark.live_write
@pytest.mark.asyncio
async def test_a_rule_is_carried_out_far_reaching_read_back_and_undone(real_graph_client):
    """§12.12: a tidy that moves three messages the test made and adds a rule for a
    made-up sender. The mailbox tool refuses it; the far-reaching tool moves the messages,
    then writes the rule, asked to go after every existing one. The rule, read by its id
    and in the listing, is what the receipt's snapshot says (the shape undo relies on).
    Undo then deletes it, and puts the messages back; the deleted rule is absent from a
    whole rules listing, and undo reads its reversal as gone (review S4's path), both
    reading the rule straight after and planning the receipt's undo again. About 21
    writes on the main account; nothing is sent.

    Observed live on 2026-12-13, not asserted: Graph answers a GET of an inbox rule that
    doesn't exist, ``/me/mailFolders/inbox/messageRules/{id}``, with 500
    ``ErrorInternalServerError`` ("An internal server error occurred. The operation
    failed.", no innerError), never 404: for the rule undo had just deleted and for
    made-up ids, each read twice. The listing answers as usual. This test's last check
    expected a 404 there and failed on it; undo now finds a rule in the listing."""
    sdk = real_graph_client.sdk_client
    me = await sdk.me.get()
    account = (me.user_principal_name or me.mail or "").lower()
    assert account, "the signed-in account has no name"
    await _rules_or_skip(real_graph_client)
    await _sweep_test_rules(real_graph_client)  # what an earlier run may have left
    config = Config(mailbox_settings_write=True)
    made = _Made()
    plan_store = store.PlanStore()
    rule_ids: list[str] = []
    try:
        try:
            source = await _make_folder(sdk, made, "rf")
            target = await _make_folder(sdk, made, "rt")
            ids = [await _make_message_from(sdk, made, source, n, RULE_SENDER) for n in range(3)]
            await _settle()
            env = await tidy.plan_tidy(
                real_graph_client,
                action="move",
                folder=source,
                to=target,
                sender=[RULE_SENDER],
                from_now_on="rule",
                config=config,
                zone=ZONE,
                signed_in=account,
                plan_store=plan_store,
            )
            assert env["outcome"] == "planned", (env["outcome"], env.get("understood"))
            assert env["plan"]["route"] == "far_reaching"
            assert env["plan"]["says"][0] == (
                "From now on, without asking: move new mail from 1 sender"
            )
            assert len(env["plan"]["says"]) <= 8
            rule_name = env["plan"]["from_now_on"]["rule"]["name"]

            # The mailbox tool refuses it, with nothing written.
            with pytest.raises(PlanRefusedError) as refused:
                await _carry(
                    real_graph_client, plan_store, account, env, config, tool="outlook_carry_out"
                )
            assert refused.value.code == "plan_wrong_tool"

            result = await _carry(real_graph_client, plan_store, account, env, config)
            ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=account))
            made.messages += [o["id"] for o in ops if o["op"] == "moved"]
            rule_ids += [o["id"] for o in ops if o["op"] == "created"]
            assert [i["status"] for i in result["items"]] == ["done"] * 4, result["items"]
            assert [o["op"] for o in ops] == ["moved"] * 3 + ["created"]
            created = ops[-1]
            assert created["kind"] == "rule"
            assert result["receipt"]["cannot_undo"][0]["ref"] == created["id"]
            # Graph kept the rule as approved, where it was asked to go (S3).
            assert "rule_stored_unlike_approved" not in result["understood"], result["understood"]

            # The rule as Graph holds it, by its id and in the listing: the snapshot.
            async with IntentGraph(real_graph_client.credential, RequestBudget(12)) as graph:
                live = await graph.get(inbox_rules.rule_path(created["id"]), ids=False)
                rows, whole = await inbox_rules.list_rules(graph)
            assert whole
            (row,) = [r for r in rows if r.get("id") == created["id"]]
            assert inbox_rules.matches_snapshot(live, created["snapshot"]), "by id"
            assert inbox_rules.matches_snapshot(row, created["snapshot"]), "in the listing"
            assert inbox_rules.same_rule(row, env["plan"]["from_now_on"]["rule"])
            assert live_mailbox.is_test_rule(row), "leftovers and clean would find it"
            assert live["displayName"] == rule_name and live["isEnabled"] is True
            assert inbox_rules.view(live)["conditions"] == {"from_addresses": [RULE_SENDER]}
            assert inbox_rules.view(live)["actions"] == {"move_to_folder": target}

            # Undo deletes the rule and moves the messages back.
            undo_env = await undo.plan_undo(
                real_graph_client,
                receipt=result["receipt"],
                config=config,
                signed_in=account,
                plan_store=plan_store,
            )
            assert undo_env["outcome"] == "planned", undo_env["understood"]
            assert undo_env["plan"]["says"][:2] == [
                "Can't be undone: delete your rule from tidy",
                f"Rule: {rule_name}",
            ]
            undone = await _carry(real_graph_client, plan_store, account, undo_env, config)
            redo = receipts.expand(receipts.validate_receipt(undone["receipt"], account=account))
            made.messages += [o["id"] for o in redo if o["id"] not in made.messages]
            assert [i["status"] for i in undone["items"]] == ["done"] * 4, undone["items"]
            # A rule deleted since reads as undo's "gone", or every undo of a receipt whose
            # rule was removed by hand would refuse (review S4). Undo finds a rule in the
            # inbox rules listing, never by its id (a GET of it answers 500: docstring).
            verified = receipts.validate_receipt(result["receipt"], account=account)
            (rule_rev,) = [r for r in receipts.reverse_ops(verified) if r["op"] == "delete_rule"]
            async with IntentGraph(real_graph_client.credential, RequestBudget(20)) as graph:
                rows, whole = await inbox_rules.list_rules(graph)
                (gone,) = await undo.read_items(graph, [rule_rev])
            assert whole, "the inbox rules listing didn't end within 10 pages"
            assert created["id"] not in {r.get("id") for r in rows}, "the rule is still listed"
            assert gone.body is None, "undo doesn't read the deleted rule as gone"
            # And through the tool: undoing the receipt again plans nothing, and says the
            # rule is gone (reads only).
            again = await undo.plan_undo(
                real_graph_client,
                receipt=result["receipt"],
                config=config,
                signed_in=account,
                plan_store=plan_store,
            )
            (left,) = [s for s in again["sections"] if s["name"] == "left_out"]
            (entry,) = [
                i
                for i in left["items"]
                if i["ref"] == created["id"] and i.get("op") == "delete_rule"
            ]
            assert entry["reason"] == "gone", entry
            assert [(await _state(sdk, o["id"])).parent_folder_id for o in redo] == [source] * 3
            assert len(ids) == 3
        finally:
            await _sweep_test_rules(real_graph_client, *rule_ids)
    finally:
        await _remove(sdk, made)


@pytest.mark.live_write
@pytest.mark.asyncio
async def test_an_override_is_posted_then_changed_in_place(real_graph_client):
    """§12.12: a tidy that marks three test messages read and sends their made-up sender's
    mail to Focused Inbox's Other: no override yet, so it is posted. Then the sender is
    set back to Focused by hand, and a tidy marking them unread again sends it to Other:
    the override is PATCHed in place (decided in 7b step 2; the review asked the live
    run to cover both halves). Each read back; the test removes it (undo leaves an
    override by hand in 7b). About 21 writes on the main account; nothing is sent."""
    from msgraph.generated.models.inference_classification_override import (
        InferenceClassificationOverride,
    )
    from msgraph.generated.models.inference_classification_type import (
        InferenceClassificationType,
    )

    sdk = real_graph_client.sdk_client
    me = await sdk.me.get()
    account = (me.user_principal_name or me.mail or "").lower()
    assert account, "the signed-in account has no name"
    await _sweep_test_overrides(real_graph_client)  # what an earlier run may have left
    made = _Made()
    plan_store = store.PlanStore()
    try:
        try:
            source = await _make_folder(sdk, made, "ov")
            for n in range(3):
                await _make_message_from(sdk, made, source, n, RULE_SENDER)
            await _settle()

            async def plan_and_carry(action: str) -> tuple[dict, dict]:
                env = await tidy.plan_tidy(
                    real_graph_client,
                    action=action,
                    folder=source,
                    sender=[RULE_SENDER],
                    from_now_on="other",
                    config=Config(),
                    zone=ZONE,
                    signed_in=account,
                    plan_store=plan_store,
                )
                assert env["outcome"] == "planned", (env["outcome"], env.get("understood"))
                assert env["plan"]["says"][0] == (
                    "From now on, without asking: one sender's mail goes to Other"
                )
                result = await _carry(real_graph_client, plan_store, account, env, Config())
                assert [i["status"] for i in result["items"]] == ["done"] * 4, result["items"]
                return env, result

            # No override yet: posted.
            env, result = await plan_and_carry("mark_read")
            assert env["plan"]["from_now_on"]["override"]["was"] is None
            ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=account))
            assert ops[-1]["kind"] == "override"
            assert ops[-1]["snapshot"] == {
                "address": RULE_SENDER,
                "classify_as": "other",
                "was": None,
            }
            async with IntentGraph(real_graph_client.credential, RequestBudget(10)) as graph:
                after, _ = await inbox_rules.read_override(graph, RULE_SENDER)
            assert inbox_rules.classify_as(after) == "other"
            assert after.get("id") == ops[-1]["id"]
            assert live_mailbox.is_test_override(after), "leftovers and clean would find it"

            # Set back to Focused by hand; the next plan changes that override in place.
            focused = InferenceClassificationOverride(
                classify_as=InferenceClassificationType.Focused
            )
            overrides = sdk.me.inference_classification.overrides
            await overrides.by_inference_classification_override_id(after["id"]).patch(focused)
            env, result = await plan_and_carry("mark_unread")
            assert env["plan"]["from_now_on"]["override"]["was"] == "focused"
            ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=account))
            assert ops[-1]["id"] == after["id"], "the same override, changed in place"
            async with IntentGraph(real_graph_client.credential, RequestBudget(10)) as graph:
                again, _ = await inbox_rules.read_override(graph, RULE_SENDER)
            assert inbox_rules.classify_as(again) == "other" and again["id"] == after["id"]
        finally:
            await _sweep_test_overrides(real_graph_client)
    finally:
        await _remove(sdk, made)
