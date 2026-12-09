"""Live guards for ``outlook_schedule`` and ``outlook_undo`` (7a step 4).

Run with ``scripts/live-tests.sh live`` (the read-only guards) and
``scripts/live-tests.sh live_write`` (events, a tidy and a contact made, changed and
undone), against the project's test accounts. Deselected by default, so the offline
suite and CI never run them.

The offline tests (``test_intent_schedule.py``, ``test_intent_undo.py``) assert what the
tools *send*. These assert what Graph *does* with it:

- ``live``: schedule's reads (the key ``$filter`` on ``/me/events``, the calendar
  view) answer, and a plan is made with no write; undo's reads (messages in a
  ``$batch``, the well-known folders and a folder walked to the top, an event and its
  calendar, the default calendar's owner) answer, and a plan is made with no write.
- ``live_write``:
  - an own event with no attendees is planned and created (one POST, carrying the
    plan's marker and ``transactionId``), read back, its marker found (P-MK1), and
    undone: deleted with ``If-Match`` (P-B6 with a current etag), then gone from the
    calendar (it goes to Deleted Items, so the ``finally`` purges it);
  - the same booking key planned again changes that event (a PATCH with ``If-Match``)
    rather than adding a second; undoing the change puts the time, place and note back,
    the note in the format Graph held it in (review of #299, R4), though Outlook.com
    has saved the event again by itself since (its etag moved on, nothing else: the
    live fix of #299, whose observation the run's warnings give, with what of the note
    and place differed between the change's reply and undo's read); after that, undoing
    the create is left out as changed since;
  - a tidy move of messages the test made, undone: the folder they go back to is read
    again (review of #299, R1) and they go back to it;
  - a contact ``outlook_save_contact`` made, undone: deleted with ``If-Match``, and no
    longer among the contacts. The delete only moves it to Deleted Items, so the
    ``finally`` purges it from there, found by its marker and its address
    (``tests/live_mailbox.purge_test_contacts``).

Nothing is sent: no event has attendees, and every request is held to the tier's
guard (``live_guard.NeverSends``). Everything carries the live-write markers and is
removed in a ``finally``.
"""

from __future__ import annotations

import asyncio
import copy
import secrets
import warnings
from datetime import datetime, timedelta, timezone
from urllib.parse import quote

import pytest

from outlook_mcp.auth import saved_username
from outlook_mcp.config import Config
from outlook_mcp.errors import GraphAPIError
from outlook_mcp.graph import GraphClient
from outlook_mcp.intents import act, ids, plans, receipts, schedule, store, tidy, undo
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.save_contact import address_filter, save_contact
from outlook_mcp.intents.transport import IntentGraph
from tests.conftest import LIVE_WRITE_NAME, LIVE_WRITE_SUBJECT
from tests.live_mailbox import purge_test_contacts

ZONE = "UTC"
TOOLS = frozenset(
    {
        "outlook_schedule",
        "outlook_undo",
        "outlook_tidy",
        "outlook_carry_out",
        "outlook_save_contact",
    }
)
UNDO_CONTACT = "live.write.undo@example.com"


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


async def _get(client, path: str, params: dict | None = None) -> dict:
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        return await graph.get(path, params)


async def _carry(client, plan_store, env, me) -> dict:
    # A plan tool's whole answer when it made nothing to carry out (live fix of #299).
    assert env.get("plan") is not None and env.get("plan_id"), env
    return await act.carry_out(
        client,
        tool="outlook_carry_out",
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=None,
        config=Config(timezone=ZONE),
        account=me,
        plan_store=plan_store,
    )


async def _plan_event(client, plan_store, me, **kwargs) -> dict:
    return await schedule.plan_schedule(
        client,
        config=Config(timezone=ZONE),
        signed_in=me,
        loaded_tools=TOOLS,
        plan_store=plan_store,
        **kwargs,
    )


async def _plan_undo(client, plan_store, me, receipt) -> dict:
    return await undo.plan_undo(
        client,
        receipt=receipt,
        config=Config(timezone=ZONE),
        signed_in=me,
        loaded_tools=TOOLS,
        plan_store=plan_store,
    )


def _ops(receipt: dict, me: str) -> list[dict]:
    return receipts.expand(receipts.validate_receipt(receipt, account=me))


# ── live: the reads (read-only) ───────────────────────────────────────────


@pytest.mark.live
@pytest.mark.asyncio
class TestReads:
    async def test_a_schedule_plan_reads_the_key_and_the_calendar_view(self, client, me):
        """The key $filter on /me/events and the calendar view answer; nothing is written."""
        plan_store = store.PlanStore()
        env = await _plan_event(
            client,
            plan_store,
            me,
            title="Live read guard",
            start="+30d",
            length="30m",
            key=f"livecheck:{secrets.token_hex(4)}",
        )
        assert env["outcome"] == "planned" and env["plan"]["items"][0]["op"] == "create", env
        assert any("EventKey" in q for q in env["understood"]["queries"])
        assert env["graph_requests"] <= 10
        assert plan_store.state_of(env["plan_id"]) == "issued"

    async def test_a_new_key_that_could_be_an_id_is_read_as_one_then_booked(self, client, me):
        """A key no event carries, with nothing a Graph id can't hold, is read once as an
        event (7a eval, B032). Graph must answer that read with a 404 or a 400, which the
        plan takes as "not an event id": a create carrying the key."""
        plan_store = store.PlanStore()
        env = await _plan_event(
            client,
            plan_store,
            me,
            title="Live read guard",
            start="+30d",
            length="30m",
            key=f"livecheck-{secrets.token_hex(4)}",
        )
        assert env["outcome"] == "planned" and env["plan"]["items"][0]["op"] == "create", env
        assert env["graph_requests"] == 3, env

    async def test_a_real_event_id_as_key_is_refused(self, client, me):
        """Review of #302, S3: an event's own id, as a read with the intent tools loaded
        gives it, passed as key is refused, whichever way it is caught: by its shape, or
        by the one read of it as an event, which Graph must answer for a real id. The plan
        is put far from the event, so the calendar view can't give the id first."""
        start = datetime.now(timezone.utc)
        view = await _get(
            client,
            "/me/calendarView",
            {
                "startDateTime": start.strftime("%Y-%m-%dT%H:%M:%SZ"),
                "endDateTime": (start + timedelta(days=60)).strftime("%Y-%m-%dT%H:%M:%SZ"),
                "$select": "id",
                "$top": 1,
            },
        )
        rows = view.get("value") or []
        if not rows:
            pytest.skip("No event in the next 60 days to take an id from")
        # The one read itself, whatever the id's shape: Graph answers a real id with the
        # event, so the refusal never rests on the shape check alone.
        async with IntentGraph(client.credential, RequestBudget(5)) as graph:
            assert await schedule._is_an_event_id(graph, rows[0]["id"], set())
        plan_store = store.PlanStore()
        with pytest.raises(ValueError, match="not an event id"):
            await _plan_event(
                client,
                plan_store,
                me,
                title="Live read guard",
                start="+120d",
                length="30m",
                key=rows[0]["id"],
            )
        assert len(plan_store) == 0

    async def test_an_undo_plan_reads_messages_folders_and_an_event(self, client, me):
        """Undo's reads, from a receipt this process seals: an Inbox message (in a
        $batch), the well-known folders and a folder walked to the top, and, when the
        calendar has one, an event, its calendar and the default calendar's owner. The
        plan is made and never carried out."""
        inbox = await _get(client, "/me/mailFolders/inbox", {"$select": "id"})
        rows = await _get(
            client, "/me/mailFolders/inbox/messages", {"$select": "id,isRead", "$top": 2}
        )
        messages = [r for r in rows.get("value") or [] if r.get("id")]
        if not messages:
            pytest.skip("The Inbox has no message to read")
        sent = await _get(client, "/me/mailFolders/sentitems", {"$select": "id"})
        ops = [receipts.moved(messages[0]["id"], sent["id"], inbox["id"])]
        events = await _get(client, "/me/events", {"$select": "id", "$top": 1})
        event_ids = [e["id"] for e in events.get("value") or [] if e.get("id")]
        if event_ids:
            ops.append(receipts.created("event", event_ids[0], etag_after='W/"not-current"'))
        receipt = receipts.build_receipts(
            from_tool="outlook_carry_out",
            run=plans.new_plan_id(),
            made=datetime.now(timezone.utc),
            account=me,
            id_family=receipts.id_family_now(),
            ops=ops,
        )[0]
        plan_store = store.PlanStore()
        env = await _plan_undo(client, plan_store, me, receipt)
        assert env["outcome"] in ("planned", "nothing_to_do"), env
        if env["outcome"] == "planned":
            assert env["plan"]["says"][0].startswith("Move 1 message back to «"), env
        if event_ids:
            left = {i["ref"]: i["reason"] for i in env["sections"][-1]["items"]}
            assert left.get(event_ids[0]) in ("changed_since", "would_notify"), env


# ── live_write ────────────────────────────────────────────────────────────


async def _event_or_none(client, event_id: str) -> dict | None:
    try:
        return await _get(
            client,
            f"/me/events/{quote(event_id, safe='')}",
            {"$select": "id,subject,start,end,location,attendees,showAs"},
        )
    except GraphAPIError as error:
        if error.status_code == 404:
            return None
        raise


async def _note(client, event_id: str) -> str:
    """An event's note as Graph holds it (no text rendering asked for)."""
    row = await _get(client, f"/me/events/{quote(event_id, safe='')}", {"$select": "body"})
    return (row.get("body") or {}).get("content") or ""


@pytest.fixture
def compared(monkeypatch) -> list[tuple[dict, dict]]:
    """Each event ``schedule.event_content`` digests, as (the row Graph gave, what was
    compared of it): the change's PATCH reply, then undo's read when the etag had moved
    (live fix of #299). What the two held is the evidence for the comparison."""
    seen: list[tuple[dict, dict]] = []
    real = schedule.compared_content

    def recording(row):
        out = real(row)
        seen.append((copy.deepcopy(dict(row)), copy.deepcopy(out)))
        return out

    monkeypatch.setattr(schedule, "compared_content", recording)
    return seen


def _differences(reply: tuple[dict, dict] | None, read: tuple[dict, dict] | None) -> dict:
    """What undo compared and found different between the change's reply and its read,
    each as (reply, read)."""
    if reply is None or read is None:
        return {}
    return {k: (reply[1][k], read[1][k]) for k in reply[1] if reply[1][k] != read[1].get(k)}


def _observe_resave(
    event: dict | None,
    update: dict,
    reply: tuple[dict, dict] | None,
    read: tuple[dict, dict] | None,
) -> None:
    """Say in the run's warnings whether Outlook.com had saved the changed event again
    by itself before undo read it (its etag moved on from the change's reply), what of
    the note and place it changed as Graph gave them, and what of it undo's comparison
    saw: the evidence for the live fix of #299 and its review (S1, S2), which a pass
    alone doesn't show."""
    moved = (event or {}).get("@odata.etag") != update["etag_after"]
    said = f"the changed event's etag {'had moved on' if moved else 'had not moved'}"
    if reply is not None and read is not None:
        raw = [f for f in ("body", "location", "locations") if reply[0].get(f) != read[0].get(f)]
        said += (
            "; between the change's reply and undo's read, as Graph gave them, of body, "
            f"location and locations: {', '.join(raw) or 'none'} differed; as undo "
            f"compares them: {', '.join(_differences(reply, read)) or 'nothing'} differed"
        )
    warnings.warn(f"live observation (#299 live fix): {said}", stacklevel=2)


async def _purge_event(client, event_id: str) -> None:
    """Remove an event the test made for good, wherever it is. A deleted event goes to
    Deleted Items on Outlook.com (found live, 7a step 4), where ``/me/events`` no longer
    reaches it ("does not support binding to a non-calendar folder") and only
    ``/me/messages/{id}/permanentDelete`` removes it."""
    from kiota_abstractions.api_error import APIError

    sdk = client.sdk_client
    try:
        await sdk.me.events.by_event_id(event_id).delete()
    except APIError as error:
        if error.response_status_code not in (400, 404):
            raise
    try:
        await sdk.me.messages.by_message_id(event_id).permanent_delete.post()
    except APIError as error:
        if error.response_status_code != 404:
            raise


async def _remove_events(client, event_ids: set[str], key: str) -> None:
    """Every event the test made, by id and by its key; none has attendees."""
    found = await _get(
        client,
        "/me/events",
        {
            "$filter": schedule.property_filter(schedule.EVENT_KEY_PROPERTY_ID, key),
            "$select": "id",
        },
    )
    event_ids |= {e["id"] for e in found.get("value") or [] if e.get("id")}
    for event_id in event_ids:
        await _purge_event(client, event_id)


@pytest.mark.live_write
@pytest.mark.asyncio
async def test_an_event_is_scheduled_read_back_and_undone(client, live_write_config, me):
    key = f"livewrite:{secrets.token_hex(4)}"
    made: set[str] = set()
    plan_store = store.PlanStore()
    try:
        env = await _plan_event(
            client,
            plan_store,
            me,
            title=f"{LIVE_WRITE_SUBJECT} schedule",
            start="+26h",
            length="30m",
            place="Guard room",
            key=key,
        )
        assert env["outcome"] == "planned" and env["plan"]["route"] == "mailbox", env
        result = await _carry(client, plan_store, env, me)
        assert result["outcome"] == "carried_out", result
        (op,) = _ops(result["receipt"], me)
        made.add(op["id"])
        assert op["op"] == "created" and op["kind"] == "event" and op["etag_after"]
        event = await _event_or_none(client, op["id"])
        assert event is not None and event["attendees"] == []
        assert event["subject"] == f"{LIVE_WRITE_SUBJECT} schedule"
        assert event["location"]["displayName"] == "Guard room"
        planned_start = env["plan"]["items"][0]["fields"]["start"]["utc"]
        assert event["start"]["dateTime"].startswith(planned_start[:16].replace("Z", ""))
        # P-MK1: the plan's marker is findable (§5.12), polled for up to 30 seconds.
        marker = env["plan"]["items"][0]["marker"]
        for _ in range(15):
            found = await _get(
                client,
                "/me/events",
                {
                    "$filter": schedule.property_filter(plans.INTENT_PLAN_PROPERTY_ID, marker),
                    "$select": "id",
                },
            )
            if [e["id"] for e in found.get("value") or []] == [op["id"]]:
                break
            await asyncio.sleep(2)
        else:
            pytest.fail("P-MK1: the plan's marker was not findable within 30 seconds")

        # Undo it: a hard delete, said first, with If-Match.
        undone = await _plan_undo(client, plan_store, me, result["receipt"])
        assert undone["outcome"] == "planned", undone
        assert undone["plan"]["says"][0].startswith("Can't be undone: delete your event «"), undone
        gone = await _carry(client, plan_store, undone, me)
        assert [i["status"] for i in gone["items"]] == ["done"], gone
        for _ in range(5):
            if await _event_or_none(client, op["id"]) is None:
                break
            await asyncio.sleep(1)
        assert await _event_or_none(client, op["id"]) is None
    finally:
        await _remove_events(client, made, key)


@pytest.mark.live_write
@pytest.mark.asyncio
async def test_a_keyed_event_is_changed_not_doubled_and_the_change_undone(
    client, live_write_config, me, compared
):
    key = f"livewrite:{secrets.token_hex(4)}"
    made: set[str] = set()
    plan_store = store.PlanStore()
    title = f"{LIVE_WRITE_SUBJECT} keyed"
    try:
        first = await _plan_event(
            client, plan_store, me, title=title, start="+50h", length="30m", key=key
        )
        assert first["outcome"] == "planned", first
        created = await _carry(client, plan_store, first, me)
        assert created["outcome"] == "carried_out", created
        (op,) = _ops(created["receipt"], me)
        made.add(op["id"])
        # A key just written can take a moment to be filterable.
        for _ in range(15):
            second = await _plan_event(
                client,
                plan_store,
                me,
                title=title,
                start="+51h",
                length="45m",
                place="Moved room",
                body="Live note",
                key=key,
            )
            assert second["outcome"] == "planned", second
            if second["plan"]["items"][0]["op"] == "update_by_key":
                break
            await asyncio.sleep(2)
        assert second["plan"]["items"][0]["op"] == "update_by_key", (
            "the key was not found",
            second,
        )
        assert second["plan"]["items"][0]["existing"]["id"] == op["id"], second
        compared.clear()
        changed = await _carry(client, plan_store, second, me)
        reply = compared[0] if compared else None
        assert changed["outcome"] == "carried_out", changed
        (update,) = _ops(changed["receipt"], me)
        assert update["op"] == "updated" and update["id"] == op["id"], update
        # The note it replaced is kept in the format Graph holds it in (review of #299, R4),
        # and what the change left as a digest of the PATCH's reply (live fix of #299).
        assert update["was"]["bodyType"] in ("text", "html"), update
        assert len(update.get("content_after") or "") == 43, update
        event = await _event_or_none(client, op["id"])
        assert event["location"]["displayName"] == "Moved room", event
        assert "Live note" in await _note(client, op["id"])
        keyed = await _get(
            client,
            "/me/events",
            {"$filter": schedule.property_filter(schedule.EVENT_KEY_PROPERTY_ID, key)},
        )
        assert len(keyed.get("value") or []) == 1, "the change made a second event"

        # Undo the change: the time, place and note go back. Live, Outlook.com saves an
        # event again by itself shortly after its note changes: the etag the change's
        # reply gave is gone, with nothing a person can see changed (live fix of #299).
        compared.clear()
        undone = await _plan_undo(client, plan_store, me, changed["receipt"])
        read = compared[0] if compared else None
        _observe_resave(await _event_or_none(client, op["id"]), update, reply, read)
        # Failing, it shows what undo compared and found different (review of the live fix).
        assert undone["outcome"] == "planned", (undone, _differences(reply, read))
        assert undone["plan"]["says"] == [
            undo.slot_line("Put back your event ", title, " as it was", width=undo.PROMPT_WIDTH)
        ], undone
        back = await _carry(client, plan_store, undone, me)
        assert [i["status"] for i in back["items"]] == ["done"], back
        event = await _event_or_none(client, op["id"])
        assert event["location"]["displayName"] == "", event
        assert "Live note" not in await _note(client, op["id"])
        assert event["start"]["dateTime"].startswith(
            first["plan"]["items"][0]["fields"]["start"]["utc"][:16]
        ), event

        # The create's receipt is now out of date: undo leaves the event alone.
        stale = await _plan_undo(client, plan_store, me, created["receipt"])
        assert stale["outcome"] == "nothing_to_do", stale
        assert stale["sections"][-1]["items"][0]["reason"] == "changed_since", stale
        assert await _event_or_none(client, op["id"]) is not None
    finally:
        await _remove_events(client, made, key)


@pytest.mark.live_write
@pytest.mark.asyncio
async def test_a_tidy_move_is_undone(real_graph_client, live_write_config, me):
    from tests.test_live_intent_tidy import _Made, _make_folder, _make_message, _remove, _settle

    sdk = real_graph_client.sdk_client
    made = _Made()
    plan_store = store.PlanStore()
    try:
        source = await _make_folder(sdk, made, "undo-from")
        target = await _make_folder(sdk, made, "undo-to")
        for n in range(2):
            await _make_message(sdk, made, source, n)
        await _settle()
        env = await tidy.plan_tidy(
            real_graph_client,
            action="move",
            folder=source,
            to=target,
            config=Config(timezone=ZONE),
            zone=ZONE,
            signed_in=me,
            plan_store=plan_store,
        )
        assert env["outcome"] == "planned", env
        moved = await _carry(real_graph_client, plan_store, env, me)
        assert moved["outcome"] == "carried_out", moved
        new_ids = [o["id"] for o in _ops(moved["receipt"], me)]
        made.messages += [i for i in new_ids if i not in made.messages]

        undone = await _plan_undo(real_graph_client, plan_store, me, moved["receipt"])
        assert undone["outcome"] == "planned", undone
        assert undone["plan"]["says"][0].startswith("Move 2 messages back to «"), undone
        back = await _carry(real_graph_client, plan_store, undone, me)
        assert [i["status"] for i in back["items"]] == ["done", "done"], back
        redo = _ops(back["receipt"], me)
        made.messages += [o["id"] for o in redo if o["id"] not in made.messages]
        for o in redo:
            row = await _get(real_graph_client, f"/me/messages/{quote(o['id'], safe='')}")
            assert row["parentFolderId"] == source
    finally:
        await _remove(sdk, made)


@pytest.mark.live_write
@pytest.mark.asyncio
async def test_a_saved_contact_is_undone(client, live_write_config, me):
    made: set[str] = set()
    plan_store = store.PlanStore()
    try:
        saved = await save_contact(
            client,
            person=UNDO_CONTACT,
            fields={"given_name": LIVE_WRITE_NAME, "company": "Undo Co"},
            config=live_write_config,
            signed_in=me,
            loaded_tools=TOOLS,
        )
        (op,) = _ops(saved["receipt"], me)
        made.add(op["id"])
        assert op["op"] == "created" and op["kind"] == "contact" and op["etag_after"]
        undone = await _plan_undo(client, plan_store, me, saved["receipt"])
        assert undone["outcome"] == "planned", undone
        assert undone["plan"]["says"][0].startswith("Can't be undone: delete the contact «"), undone
        gone = await _carry(client, plan_store, undone, me)
        assert [i["status"] for i in gone["items"]] == ["done"], gone
        # A deleted contact goes to Deleted Items (it stays readable by its immutable
        # id): it is no longer among the contacts.
        listed = await _get(
            client, "/me/contacts", {"$filter": address_filter(UNDO_CONTACT), "$select": "id"}
        )
        assert op["id"] not in {c["id"] for c in listed.get("value") or []}
    finally:
        # Undo's delete moved the contact to Deleted Items: purge it there, by its id
        # and by its marker and address, in case the move gave it another id.
        purge_test_contacts(client.credential, made, address=UNDO_CONTACT)
