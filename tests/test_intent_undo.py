"""``outlook_undo`` (contracts §6.1, §6.2, §5.4 undo, §5.10), and carrying its plan out.

undo plans from a receipt this run of the server sealed, and only from one: a forged
or changed receipt, one from before a restart, one for another sign-in, and a ``$ref``
are refused before any request. Every item is read live first:

- what changed since the receipt (an etag, a folder, a state) is left out and said so,
  never reversed over the person's own change, and the same holds at carry-out;
- an event that now has attendees, or sits on someone else's calendar, is not undone:
  undoing it would email people, so it is listed with what to do by hand;
- a hard delete (a task, contact or event undo made) is a "Can't be undone" line, first.

Receipts come from the real tools where a fake can run them (tidy, schedule) and are
sealed with the ops the private tools record otherwise.
"""

from __future__ import annotations

import json

import httpx
import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import (
    GraphAPIError,
    PlanRefusedError,
    ReceiptError,
    wrap_http_status_error,
)
from outlook_mcp.intents import (
    act,
    budget,
    ids,
    inbox_rules,
    keys,
    plans,
    receipts,
    schedule,
    store,
    tidy,
    transport,
    undo,
)
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.says import PROMPT_WIDTH, display_width
from outlook_mcp.permissions import (
    CATEGORY_CALENDAR_WRITE,
    CATEGORY_CONTACTS_WRITE,
    CATEGORY_MAIL_DRAFTS,
    CATEGORY_MAIL_TRIAGE,
    CATEGORY_TODO_WRITE,
)
from tests.intent_fakes import error as graph_error
from tests.intent_schedule_fakes import (
    KIDS,
    PRIMARY,
    SHARED,
    TASK_LIST,
    OutlookComBox,
    OwnBox,
    task_not_in_list,
    utc,
)
from tests.intent_tidy_fakes import ACCOUNT, ARCHIVE, DELETED, INBOX, NOW, ZONE, message

CARRY_OUT = "outlook_carry_out"
LOADED = frozenset(
    {
        "outlook_undo",
        "outlook_tidy",
        "outlook_schedule",
        CARRY_OUT,
        "outlook_carry_out_far_reaching",
    }
)
CONFIG = Config(timezone=ZONE)


@pytest.fixture
def box(monkeypatch):
    mailbox = OwnBox()
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake
    return mailbox


@pytest.fixture
def plan_store():
    return store.PlanStore(clock=lambda: NOW)


def sealed(tool: str, ops: list[dict], run: str | None = None) -> dict:
    return receipts.build_receipts(
        from_tool=tool, run=run, made=NOW, account=ACCOUNT, id_family="immutable", ops=ops
    )[0]


async def plan(box, plan_store, receipt, config=CONFIG, account=ACCOUNT):
    return await undo.plan_undo(
        box.graph.graph_client(),
        receipt=receipt,
        config=config,
        signed_in=account,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
    )


async def carry(box, plan_store, env, *, summary=None):
    return await act.carry_out(
        box.graph.graph_client(),
        tool=CARRY_OUT,
        summary=env["plan"]["says"] if summary is None else summary,
        plan_id=env["plan_id"],
        skip=None,
        config=CONFIG,
        account=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
    )


def writes(box) -> list:
    return [s for s in box.graph.operations if s.method != "GET"]


async def tidied(box, plan_store, action="archive", n=3, **kwargs):
    """A tidy carried out on ``n`` Inbox messages; its run's receipt."""
    if not box.messages:
        box.messages = [message(i) for i in range(n)]
    env = await tidy.plan_tidy(
        box.graph.graph_client(),
        action=action,
        config=CONFIG,
        zone=ZONE,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    box.graph.seen.clear()
    return result["receipt"]


async def scheduled(box, plan_store, **kwargs):
    kwargs.setdefault("title", "Dentist")
    env = await schedule.plan_schedule(
        box.graph.graph_client(),
        start="2026-12-04T15:00",
        length="1h",
        config=CONFIG,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    box.graph.seen.clear()
    return result["receipt"]


def by_hand(env) -> dict:
    (left,) = [s for s in env["sections"] if s["name"] == "left_out"]
    return {item["ref"]: item for item in left["items"]}


def stored_plan(plan_store, env) -> dict:
    """The plan as stored: the answer shows it without its items (review of #299, R3),
    which its ``reversals`` section lists by number."""
    return json.loads(plan_store._entries[env["plan_id"]].blob)


# ── Receipts it plans from ────────────────────────────────────────────────


async def test_a_changed_or_forged_receipt_is_refused_before_any_request(box, plan_store):
    receipt = await tidied(box, plan_store)
    forged = {**receipt, "folders": {"f0": ARCHIVE, "f1": "AAMkSomewhereElse"}}
    for bad, code in (
        (forged, "receipt_unverified"),
        ({**receipt, "seal": "A" * 43}, "receipt_unverified"),
        ({"$ref": "/receipt"}, "ref_literal"),
    ):
        with pytest.raises(ReceiptError) as refused:
            await plan(box, plan_store, bad)
        assert refused.value.code == code
    with pytest.raises(ReceiptError) as refused:
        await plan(box, plan_store, receipt, account="someone@example.com")
    assert refused.value.code == "receipt_account"
    assert box.graph.seen == [] and len(plan_store) == 1  # only the tidy that made it


async def test_a_receipt_from_before_a_restart_is_refused(box, plan_store, monkeypatch):
    receipt = await tidied(box, plan_store)
    monkeypatch.setattr(keys, "PROCESS_KEY", keys.ProcessKey())
    with pytest.raises(ReceiptError) as refused:
        await plan(box, plan_store, receipt)
    assert refused.value.code == "receipt_unverified"
    assert "restarted" in str(refused.value)


# ── tidy's receipts ───────────────────────────────────────────────────────


async def test_an_archive_is_moved_back_and_the_undo_can_be_redone(box, plan_store):
    receipt = await tidied(box, plan_store)
    env = await plan(box, plan_store, receipt)
    assert env["outcome"] == "planned" and env["tool"] == "outlook_undo"
    assert writes(box) == []
    stored = stored_plan(plan_store, env)
    assert "items" not in env["plan"] and env["plan"]["says"] == stored["says"]
    assert stored["type"] == "undo" and stored["route"] == plans.MAILBOX
    assert stored["needs"] == [{"category": CATEGORY_MAIL_TRIAGE, "doing": None, "emails": False}]
    assert stored["says"] == ["Move 3 messages back to «Inbox»"]
    assert stored["receipt"] == {
        "run": receipt["run"],
        "from_tool": CARRY_OUT,
        "made": receipt["made"],
    }
    assert [i["op"] for i in stored["items"]] == ["move_back"] * 3
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert {m["parentFolderId"] for m in box.messages} == {INBOX}
    assert result["graph_requests"] <= plans.act_ceiling(stored)
    # The undo's own receipt allows a redo.
    redo = await plan(box, plan_store, result["receipt"])
    assert redo["plan"]["says"] == ["Move 3 messages back to «Archive»"]


async def test_a_delete_comes_back_out_of_deleted_items(box, plan_store):
    receipt = await tidied(box, plan_store, action="delete")
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Restore 3 messages from Deleted Items to «Inbox»"]
    await carry(box, plan_store, env)
    assert {m["parentFolderId"] for m in box.messages} == {INBOX}


async def test_read_state_is_set_back(box, plan_store):
    receipt = await tidied(box, plan_store, action="mark_read")
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Mark 3 messages unread again"]
    result = await carry(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"] * 3
    assert {m["isRead"] for m in box.messages} == {False}


async def test_mail_refiled_since_is_left_where_the_person_put_it(box, plan_store):
    receipt = await tidied(box, plan_store)
    box.messages[0]["parentFolderId"] = DELETED  # the person filed one elsewhere
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == [
        "Move 2 messages back to «Inbox»",
        "Left out: 1 changed since",
    ]
    assert env["plan"]["not_undone"] == {"changed_since": 1}
    assert by_hand(env)[box.messages[0]["id"]]["reason"] == "changed_since"
    assert "by hand" in env["understood"]["by_hand"]["changed_since"]
    # One more is refiled after the plan: reported, and left where it is.
    box.messages[1]["parentFolderId"] = DELETED
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "partly_carried_out"
    statuses = sorted((i["status"], i["code"]) for i in result["items"])
    assert statuses == [("done", None), ("failed", "changed_since")]
    assert box.messages[1]["parentFolderId"] == DELETED


async def test_an_undo_done_twice_has_nothing_to_do(box, plan_store):
    receipt = await tidied(box, plan_store)
    await carry(box, plan_store, await plan(box, plan_store, receipt))
    again = await plan(box, plan_store, receipt)
    assert again["outcome"] == "nothing_to_do" and again["plan_id"] is None
    assert {i["reason"] for i in by_hand(again).values()} == {"already_so"}


# ── schedule's receipts ───────────────────────────────────────────────────


async def test_a_created_event_is_deleted_with_if_match_and_says_so_first(box, plan_store):
    receipt = await scheduled(box, plan_store)
    (event,) = box.events.values()
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Can't be undone: delete your event «Dentist»"]
    assert env["plan"]["needs"] == [
        {"category": CATEGORY_CALENDAR_WRITE, "doing": None, "emails": False}
    ]
    (item,) = stored_plan(plan_store, env)["items"]
    assert item["live"] == {
        "etag": event["@odata.etag"],
        "is_organizer": True,
        "calendar_owner_is_user": True,
        "attendees": [],
    }
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    (delete,) = writes(box)
    assert delete.method == "DELETE" and delete.headers["if-match"] == event["@odata.etag"]
    assert box.events == {}
    assert result["receipt"] is None  # a hard delete leaves nothing to redo


async def test_an_event_on_another_of_your_calendars_is_undone_there(box, plan_store):
    receipt = await scheduled(box, plan_store, calendar="Kids")
    env = await plan(box, plan_store, receipt)
    (item,) = stored_plan(plan_store, env)["items"]
    assert item["live"]["calendar_id"] == KIDS and KIDS not in json.dumps(env["plan"])
    box.graph.seen.clear()
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out" and box.events == {}
    reads = [s.path for s in box.graph.operations if s.method == "GET"]
    assert reads[1:] == ["/me/calendars", f"/me/calendars/{KIDS}/calendarView"]


@pytest.mark.parametrize("unsure", ["someone_elses", "unreadable"])
async def test_an_event_not_known_to_be_on_your_calendar_is_by_hand_only(box, plan_store, unsure):
    """Its owner would see the change."""
    receipt = await scheduled(box, plan_store)
    (event,) = box.events.values()
    if unsure == "someone_elses":
        box.onto(event, SHARED)
    else:
        box.graph.on("/me/calendarView", lambda s, m: graph_error(403, "ErrorAccessDenied"))
    env = await plan(box, plan_store, receipt)
    assert env["outcome"] == "nothing_to_do" and env["plan_id"] is None
    assert by_hand(env)[event["id"]]["reason"] == "would_notify"
    assert box.events and writes(box) == []


@pytest.mark.parametrize("to", [PRIMARY, SHARED, "handed_over"])
async def test_an_event_off_the_calendar_the_undo_found_is_left_alone(box, plan_store, to):
    receipt = await scheduled(box, plan_store, calendar="Kids")
    (event,) = box.events.values()
    env = await plan(box, plan_store, receipt)
    if to == "handed_over":
        box.calendars[KIDS]["owner"] = {"name": "Boss", "address": "boss@example.com"}
    else:
        box.onto(event, to)
    with pytest.raises(PlanRefusedError):
        await carry(box, plan_store, env)
    assert box.events and writes(box) == []


async def test_an_event_edited_since_is_left_out_and_never_deleted(box, plan_store):
    receipt = await scheduled(box, plan_store)
    (event,) = box.events.values()
    event["subject"] = "Moved by hand"
    event["@odata.etag"] = box.etag()
    env = await plan(box, plan_store, receipt)
    assert env["outcome"] == "nothing_to_do"
    assert by_hand(env)[event["id"]]["reason"] == "changed_since"
    assert box.events and writes(box) == []


async def test_an_event_edited_after_the_plan_is_reported_not_deleted(box, plan_store):
    receipt = await scheduled(box, plan_store)
    (event,) = box.events.values()
    env = await plan(box, plan_store, receipt)
    event["@odata.etag"] = box.etag()
    result = await carry(box, plan_store, env)
    assert [(i["status"], i["code"]) for i in result["items"]] == [("failed", "changed_since")]
    assert box.events and writes(box) == []


async def test_an_event_with_attendees_is_by_hand_only(box, plan_store):
    receipt = await scheduled(box, plan_store)
    (event,) = box.events.values()
    event["attendees"] = [{"emailAddress": {"address": "sam@example.com"}}]
    env = await plan(box, plan_store, receipt)
    assert env["outcome"] == "nothing_to_do"
    left = by_hand(env)[event["id"]]
    assert left["reason"] == "would_notify"
    assert "Outlook" in env["understood"]["by_hand"]["would_notify"]
    assert writes(box) == []


async def test_attendees_added_after_the_plan_refuse_the_whole_plan(box, plan_store):
    receipt = await scheduled(box, plan_store)
    (event,) = box.events.values()
    env = await plan(box, plan_store, receipt)
    event["attendees"] = [{"emailAddress": {"address": "sam@example.com"}}]
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert box.events and writes(box) == []
    assert plan_store.state_of(env["plan_id"]) == store.ISSUED


async def test_a_changed_event_is_patched_back_in_its_own_zone(box, plan_store):
    box.event(1, subject="Dentist (old)", start=24 * 60, key="bk:1", location="Old St")
    receipt = await scheduled(box, plan_store, key="bk:1", place="Suite 2")
    event = box.events["AAMkEvent001"]
    assert event["subject"] == "Dentist"
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Put back your event «Dentist» as it was"]
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    (patch,) = writes(box)
    assert patch.headers["if-match"] != ""
    assert patch.body["subject"] == "Dentist (old)"
    assert patch.body["location"] == {"displayName": "Old St"}
    assert patch.body["start"] == {"dateTime": "2026-12-04T09:00:00", "timeZone": ZONE}
    # And that patch can be undone again.
    redo = await plan(box, plan_store, result["receipt"])
    assert redo["plan"]["says"] == ["Put back your event «Dentist (old)» as it was"]


# ── Outlook.com saves a changed event again by itself (live fix of #299) ─────
#
# Live, undoing a keyed change of time, place and note came back with no plan: the
# event's etag had moved on from the one the change's reply gave, with nobody editing
# it, after Outlook.com saved the event again by itself once its note changed. The
# fake that mirrors it is ``OutlookComBox``.


@pytest.fixture
def outlook(monkeypatch):
    mailbox = OutlookComBox()
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake
    return mailbox


async def keyed_change(box, plan_store) -> tuple[dict, dict, dict]:
    """The live test's steps: an event booked by key, then changed by key (its time,
    place and note); the change's receipt, its one op, and the event."""
    box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    receipt = await scheduled(box, plan_store, key="bk:1", place="Moved room", body="Live note")
    (op,) = receipts.expand(receipts.validate_receipt(receipt, account=ACCOUNT))
    return receipt, op, box.events["AAMkEvent001"]


async def test_live_a_change_outlook_saved_again_by_itself_is_still_undone(outlook, plan_store):
    receipt, op, event = await keyed_change(outlook, plan_store)
    assert "Live note" in event["body"]["content"] and event["body"]["contentType"] == "html"
    env = await plan(outlook, plan_store, receipt)
    # Outlook saved it again before undo read it: a new etag, the same event.
    assert event["@odata.etag"] != op["etag_after"]
    assert env["outcome"] == "planned", env
    assert env["plan"]["says"] == ["Put back your event «Dentist» as it was"]
    read = event["@odata.etag"]
    result = await carry(outlook, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"], result
    (patch,) = writes(outlook)
    # Written over nothing but what it read: If-Match is the etag undo just read.
    assert patch.headers["if-match"] == read
    assert event["location"]["displayName"] == ""
    assert "Live note" not in event["body"]["content"]
    assert patch.body["start"] == {"dateTime": "2026-12-04T09:00:00", "timeZone": ZONE}
    # Undoing the undo works the same way, after Outlook saves it again too.
    redo = await plan(outlook, plan_store, result["receipt"])
    assert redo["outcome"] == "planned", redo
    assert redo["plan"]["says"] == ["Put back your event «Dentist» as it was"]


def _note(event: dict, old: str, new: str) -> None:
    event["body"] = {**event["body"], "content": event["body"]["content"].replace(old, new)}


# Edits a person can make in Outlook, after Outlook's own save: each is an edit.
EDITS = {
    "subject": lambda e: e.update(subject="Dentist (moved by hand)"),
    "note text": lambda e: _note(e, "Live note", "Live note, and the forms"),
    "note markup": lambda e: _note(e, "Live note", "<b>Live</b> note"),
    "place": lambda e: e.update(location={"displayName": "Room 4"}),
    "start": lambda e: e.update(start={"dateTime": utc(30), "timeZone": "UTC"}),
    "all day": lambda e: e.update(isAllDay=True),
    "free/busy": lambda e: e.update(showAs="free"),
    "categories": lambda e: e.update(categories=["Red category"]),
    "reminder": lambda e: e.update(isReminderOn=False),
    "importance": lambda e: e.update(importance="high"),
    "private": lambda e: e.update(sensitivity="private"),
    "a file": lambda e: e.update(hasAttachments=True),
    # The two the first digest didn't see (the live fix's security review, S1 and S2): the
    # real place of the same name picked, or its address corrected; spacing made of
    # no-break spaces.
    "place: same name, other address": lambda e: e.update(
        location={
            "displayName": "Moved room",
            "address": {"street": "1 Other St", "city": "Elsewhere"},
            "coordinates": {"latitude": 1.0, "longitude": 2.0},
            "uniqueId": "other",
            "locationType": "default",
        }
    ),
    "note: no-break spaces": lambda e: _note(e, "Live note", "Live\u00a0\u00a0\u00a0\u00a0note"),
    # More of the same two kinds.
    "place: an address added": lambda e: e.update(
        location={**e["location"], "address": {"street": "1 Main St"}}
    ),
    "places: a second one": lambda e: e.update(
        locations=[*e["locations"], {"displayName": "Room 9"}]
    ),
    "note: an ideographic space": lambda e: _note(e, "Live note", "Live\u3000note"),
}


@pytest.mark.parametrize("edit", list(EDITS))
async def test_live_an_edit_after_outlooks_own_save_is_still_left_out(outlook, plan_store, edit):
    receipt, _, event = await keyed_change(outlook, plan_store)
    outlook._settle()
    EDITS[edit](event)
    event["@odata.etag"] = outlook.etag()
    env = await plan(outlook, plan_store, receipt)
    assert env["outcome"] == "nothing_to_do", env
    assert by_hand(env)[event["id"]]["reason"] == "changed_since"
    assert writes(outlook) == []


async def test_live_an_edit_between_the_plan_and_the_carry_out_is_reported(outlook, plan_store):
    receipt, _, event = await keyed_change(outlook, plan_store)
    env = await plan(outlook, plan_store, receipt)
    assert env["outcome"] == "planned", env
    EDITS["note text"](event)
    event["@odata.etag"] = outlook.etag()
    result = await carry(outlook, plan_store, env)
    assert [(i["status"], i["code"]) for i in result["items"]] == [("failed", "changed_since")]
    assert writes(outlook) == []


async def test_live_an_event_read_without_its_version_is_left_out(outlook, plan_store):
    """Undo writes with If-Match the etag it read: none read, nothing written."""
    receipt, _, event = await keyed_change(outlook, plan_store)
    outlook._settle()
    del event["@odata.etag"]
    env = await plan(outlook, plan_store, receipt)
    assert env["outcome"] == "nothing_to_do", env
    assert by_hand(env)[event["id"]]["reason"] == "changed_since"


async def test_live_the_receipt_keeps_the_event_as_the_change_left_it(outlook, plan_store):
    _, op, event = await keyed_change(outlook, plan_store)
    # The digest of the PATCH's own reply, before Outlook's own save: what a person can
    # change, as the change left it. Nothing else of the event is kept.
    replied = event["body"]["content"]
    assert op["content_after"] == schedule.event_content(event)
    outlook._settle()
    assert event["body"]["content"] != replied  # wrapped again, the same note
    assert schedule.event_content(event) == op["content_after"]


async def test_live_undo_reads_every_field_it_compares(outlook, plan_store):
    receipt, _, event = await keyed_change(outlook, plan_store)
    await plan(outlook, plan_store, receipt)
    (read,) = [
        s for s in outlook.graph.operations if s.method == "GET" and s.path.endswith(event["id"])
    ]
    assert set(schedule.CONTENT_FIELDS) <= set(read.params["$select"].split(","))
    # The whole place, the list of them too (the live fix's security review, S1).
    assert {"location", "locations"} <= set(schedule.CONTENT_FIELDS)


async def test_live_a_pre_block_reindented_after_an_undo_is_left_out_of_the_redo(
    outlook, plan_store
):
    """A note's ``<pre>`` block keeps its whitespace (the live fix's security review, S2).
    Undo puts back the HTML note the change replaced, one with a ``<pre>``: Outlook's save
    after it still isn't an edit, and a person re-indenting the block is one."""
    event = outlook.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    event["body"] = {
        "contentType": "html",
        "content": "<html><body><pre>if x:\n    y</pre></body></html>",
    }
    receipt = await scheduled(outlook, plan_store, key="bk:1", place="Moved room", body="Live note")
    result = await carry(outlook, plan_store, await plan(outlook, plan_store, receipt))
    assert [i["status"] for i in result["items"]] == ["done"], result
    assert "<pre>if x:\n    y</pre>" in event["body"]["content"]
    redo = await plan(outlook, plan_store, result["receipt"])
    assert event["@odata.etag"] != result["receipt"]["ops"][0]["etag_after"]
    assert redo["outcome"] == "planned", redo
    outlook.graph.seen.clear()
    _note(event, "if x:\n    y", "if x:\ny")
    event["@odata.etag"] = outlook.etag()
    redo = await plan(outlook, plan_store, result["receipt"])
    assert redo["outcome"] == "nothing_to_do", redo
    assert by_hand(redo)[event["id"]]["reason"] == "changed_since"
    assert writes(outlook) == []


def _html(inner: str) -> dict:
    """An event whose note is HTML, ``inner`` its body."""
    return {"body": {"contentType": "html", "content": f"<html><body>{inner}</body></html>"}}


def _text(content: str) -> dict:
    """An event whose note is text."""
    return {"body": {"contentType": "text", "content": content}}


# Pairs a person can tell apart, each of which the first digest took as the same (the
# live fix's security review, S1 and S2): each must change the digest.
TOLD_APART = {
    "place: address": (
        {"location": {"displayName": "Room 1", "address": {"street": "A"}}},
        {"location": {"displayName": "Room 1", "address": {"street": "B"}}},
    ),
    "place: coordinates": (
        {"location": {"displayName": "Room 1", "coordinates": {"latitude": 1.0}}},
        {"location": {"displayName": "Room 1", "coordinates": {"latitude": 2.0}}},
    ),
    "place: picked from suggestions": (
        {"location": {"displayName": "Room 1", "uniqueId": "Room 1", "uniqueIdType": "private"}},
        {
            "location": {
                "displayName": "Room 1",
                "uniqueId": "b6f0",
                "uniqueIdType": "locationStore",
            }
        },
    ),
    "places: one more": (
        {"locations": [{"displayName": "Room 1"}]},
        {"locations": [{"displayName": "Room 1"}, {"displayName": "Room 9"}]},
    ),
    "places: another order": (
        {"locations": [{"displayName": "Room 1"}, {"displayName": "Room 9"}]},
        {"locations": [{"displayName": "Room 9"}, {"displayName": "Room 1"}]},
    ),
    "html note: no-break spaces": (_html("a\u00a0\u00a0\u00a0b"), _html("a b")),
    "html note: a no-break space for a space": (_html("a\u00a0b"), _html("a b")),
    "html note: an ideographic space": (_html("a\u3000b"), _html("a b")),
    "html note: an em space": (_html("a\u2003b"), _html("a b")),
    "html note: pre indentation": (_html("<pre>if x:\n    y</pre>"), _html("<pre>if x:\ny</pre>")),
    "html note: pre line breaks": (_html("<pre>a\n\nb</pre>"), _html("<pre>a\nb</pre>")),
    "html note: pre with attributes": (
        _html('<PRE class="c">a  b</PRE>'),
        _html('<PRE class="c">a b</PRE>'),
    ),
    "html note: pre left open": (_html("<pre>a\n    b"), _html("<pre>a\nb")),
    "text note: line breaks": (_text("Call Bob\n\nBring forms"), _text("Call Bob Bring forms")),
    "text note: spaces": (_text("a  b"), _text("a b")),
    "text note: line endings": (_text("a\r\nb"), _text("a\nb")),
    "text note: at its ends": (_text(" a\n"), _text("a")),
}
# Pairs only Graph's wrapping, HTML's own whitespace outside a <pre>, or JSON key order
# tell apart: each must keep the digest, or Outlook's own save would count as an edit.
KEPT = {
    "html note: whitespace runs": (
        _html("<p>Hi \t <b>there</b></p>\r\n\r\n<p>x</p>\f"),
        _html("<p>Hi <b>there</b></p> <p>x</p>"),
    ),
    "html note: whitespace round a pre": (
        _html("\r\n  <pre>a\n  b</pre>\r\n"),
        _html("<pre>a\n  b</pre>"),
    ),
    "html note: the wrapper": (
        {
            "body": {
                "contentType": "html",
                "content": (
                    '<html>\r\n<head>\r\n<meta http-equiv="Content-Type" content="text/html">'
                    "\r\n</head>\r\n<body>\r\n<div>a</div>\r\n</body>\r\n</html>\r\n"
                ),
            }
        },
        {
            "body": {
                "contentType": "HTML",
                "content": (
                    '<html><head>\r\n<style type="text/css" style="display:none">\r\n<!--\r\n'
                    'p {margin-top:0}\r\n-->\r\n</style></head>\r\n<body dir="ltr">\r\n'
                    "<div>a</div>\r\n</body></html>"
                ),
            }
        },
    ),
    "place: the order of its keys": (
        {"location": {"displayName": "Room 1", "uniqueId": "Room 1"}},
        {"location": {"uniqueId": "Room 1", "displayName": "Room 1"}},
    ),
}


@pytest.mark.parametrize("name", list(TOLD_APART))
def test_live_what_a_person_can_tell_apart_changes_the_digest(name):
    before, after = TOLD_APART[name]
    assert before.keys() == after.keys() <= set(schedule.CONTENT_FIELDS)
    assert schedule.event_content(before) != schedule.event_content(after)


@pytest.mark.parametrize("name", list(KEPT))
def test_live_what_only_graph_or_html_tells_apart_keeps_the_digest(name):
    before, after = KEPT[name]
    assert before.keys() == after.keys() <= set(schedule.CONTENT_FIELDS)
    assert json.dumps(before) != json.dumps(after)  # a real difference, key order included
    assert schedule.event_content(before) == schedule.event_content(after)


def test_live_the_content_compared_ignores_only_how_graph_wraps_a_note():
    row = {
        "subject": "Dentist",
        "location": {"displayName": "Room 1", "locationType": "default"},
        "body": {
            "contentType": "html",
            "content": (
                '<html><head><meta charset="utf-8"></head><body>\r\n'
                "<p>Hi <b>there</b></p>\r\n</body></html>"
            ),
        },
    }
    same = {
        **row,
        "location": {"locationType": "default", "displayName": "Room 1"},
        "body": {
            "contentType": "HTML",
            "content": (
                "<!-- c --><html>\n<head>\n<style>p {}</style></head>\n"
                '<body dir="ltr"><p>Hi  <b>there</b></p></body>\n</html>\n'
            ),
        },
        "lastModifiedDateTime": "2026-12-03T16:00:05Z",
        "changeKey": "CQAAABYAAA0099",
        "@odata.etag": 'W/"CQAAABYAAA0099"',
    }
    assert schedule.event_content(row) == schedule.event_content(same)
    for other in (
        {**row, "body": {"contentType": "html", "content": "<p>Hi there</p>"}},
        {**row, "body": {"contentType": "html", "content": "<p>Hi <i>there</i></p>"}},
        {**row, "body": {"contentType": "text", "content": "<p>Hi <b>there</b></p>"}},
        {**row, "location": {"displayName": "Room 2"}},
        {**row, "location": {"displayName": "Room 1", "uniqueId": "Room 1"}},
        {**row, "subject": "dentist"},
        {**row, "categories": []},
    ):
        assert schedule.event_content(other) != schedule.event_content(row)
    digest = schedule.event_content(row)
    assert len(digest) == 43 and digest.replace("-", "").replace("_", "").isalnum()


def test_live_only_an_event_change_keeps_its_content_and_only_as_a_digest():
    when = {"utc": "2026-12-04T17:00:00Z", "local": "2026-12-04T09:00:00", "zone": ZONE}
    etag = 'W/"CQAAABYAAA0001"'
    digest = schedule.event_content({"subject": "Dentist"})
    op = receipts.updated(
        "event", "AAMkEvent001", was={"start": when}, etag_after=etag, content_after=digest
    )
    assert receipts.reverse_op(op)["expect"] == {"etag": etag, "content": digest}
    with pytest.raises(ValueError):
        receipts.updated(
            "event", "AAMkEvent001", was={"start": when}, etag_after=etag, content_after="Dentist"
        )
    with pytest.raises(ValueError):
        receipts.updated(
            "contact",
            "AAMkContact001",
            was={"others_wrote": {"companyName": "Acme"}},
            etag_after=etag,
            content_after=digest,
        )


# ── The private tools' receipts ───────────────────────────────────────────


async def test_a_created_contact_is_deleted_with_if_match(box, plan_store):
    contact = box.contact(1, name="Ann Lee")
    receipt = sealed(
        "outlook_save_contact",
        [receipts.created("contact", contact["id"], etag_after=contact["@odata.etag"])],
    )
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Can't be undone: delete the contact «Ann Lee»"]
    assert env["plan"]["needs"][0]["category"] == CATEGORY_CONTACTS_WRITE
    await carry(box, plan_store, env)
    (delete,) = writes(box)
    assert delete.headers["if-match"] == contact["@odata.etag"] and box.contacts == {}


async def test_a_contact_without_a_version_is_left_out(box, plan_store):
    contact = box.contact(1)
    receipt = sealed("outlook_save_contact", [receipts.created("contact", contact["id"])])
    env = await plan(box, plan_store, receipt)
    assert env["outcome"] == "nothing_to_do"
    assert by_hand(env)[contact["id"]]["reason"] == "no_version"
    assert box.graph.seen == []


async def test_an_updated_contact_is_patched_back(box, plan_store):
    contact = box.contact(
        1, name="Ann Lee", companyName="Acme", birthday="1990-05-01T11:59:00Z", businessPhones=["1"]
    )
    was = {
        "companyName": "Old Co",
        "birthday": "1989-01-02",
        "phones": {"businessPhones": ["555 0100", "555 0101"]},
    }
    receipt = sealed(
        "outlook_save_contact",
        [
            receipts.updated(
                "contact",
                contact["id"],
                was={"others_wrote": was},
                etag_after=contact["@odata.etag"],
            )
        ],
    )
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Put back the contact «Ann Lee» as it was"]
    etag = contact["@odata.etag"]
    result = await carry(box, plan_store, env)
    (patch,) = writes(box)
    assert patch.headers["if-match"] == etag
    assert patch.body == {
        "companyName": "Old Co",
        "birthday": "1989-01-02T11:59:00Z",
        "businessPhones": ["555 0100", "555 0101"],
    }
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert op["op"] == "updated" and op["was"]["others_wrote"]["companyName"] == "Acme"
    assert op["was"]["others_wrote"]["birthday"] == "1990-05-01"


async def test_created_tasks_are_deleted_and_one_edited_since_is_kept(box, plan_store):
    first, second = box.task(1, title="Send the invoice"), box.task(2, title="Call Sam")
    receipt = sealed(
        "outlook_capture_task",
        [
            receipts.created("task", t["id"], parent=TASK_LIST, etag_after=t["@odata.etag"])
            for t in (first, second)
        ],
    )
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Can't be undone: delete 2 tasks you added"]
    assert env["plan"]["needs"][0]["category"] == CATEGORY_TODO_WRITE
    second["@odata.etag"] = box.etag()  # edited after the plan
    result = await carry(box, plan_store, env)
    statuses = {i["ref"]: (i["status"], i["code"]) for i in result["items"]}
    assert statuses == {first["id"]: ("done", None), second["id"]: ("failed", "changed_since")}
    assert list(box.tasks) == [second["id"]]
    (delete,) = writes(box)
    assert delete.path == f"/me/todo/lists/{TASK_LIST}/tasks/{first['id']}"


async def test_a_draft_goes_to_deleted_items_and_the_original_is_unread_again(box, plan_store):
    original = message(1, read=True)
    box.messages = [original]
    draft = box.draft(1, subject="Re: lunch")
    receipt = sealed(
        "outlook_compose",
        [
            receipts.created("draft", draft["id"], etag_after=draft["@odata.etag"]),
            receipts.read_state(original["id"], was=False, now=True),
        ],
    )
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == [
        "Move the draft «Re: lunch» to Deleted Items",
        "Mark 1 message unread again",
    ]
    assert {n["category"] for n in env["plan"]["needs"]} == {
        CATEGORY_MAIL_DRAFTS,
        CATEGORY_MAIL_TRIAGE,
    }
    await carry(box, plan_store, env)
    assert draft["parentFolderId"] == DELETED and original["isRead"] is False


async def test_a_draft_edited_since_stays(box, plan_store):
    draft = box.draft(1)
    receipt = sealed(
        "outlook_compose", [receipts.created("draft", draft["id"], etag_after=draft["@odata.etag"])]
    )
    draft["@odata.etag"] = box.etag()
    env = await plan(box, plan_store, receipt)
    assert env["outcome"] == "nothing_to_do"
    assert by_hand(env)[draft["id"]]["reason"] == "changed_since"


async def test_a_follow_up_flag_is_put_back(box, plan_store):
    flagged = message(1, flag={"flagStatus": "flagged"})
    box.messages = [flagged]
    receipt = sealed(
        "outlook_follow_up",
        [
            receipts.flag(
                flagged["id"],
                was={"status": "notFlagged", "start": None, "due": None},
                now={"status": "flagged", "start": None, "due": None},
            )
        ],
    )
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Put back the follow-up flag on 1 message"]
    await carry(box, plan_store, env)
    assert flagged["flag"]["flagStatus"] == "notFlagged"


async def test_a_kind_this_version_does_not_reverse_is_by_hand(box, plan_store):
    contact = box.contact(1)
    receipt = sealed(
        "outlook_save_contact",
        [receipts.categories("contact", contact["id"], was=[], now=["Family"])],
    )
    env = await plan(box, plan_store, receipt)
    assert env["outcome"] == "nothing_to_do"
    assert by_hand(env)[contact["id"]]["reason"] == "not_built"


# ── The plan: order, summary, permissions ─────────────────────────────────


async def test_hard_deletes_come_last_in_the_plan_and_first_in_the_summary(box, plan_store):
    task = box.task(1)
    flagged = message(1, flag={"flagStatus": "flagged"})
    box.messages = [flagged]
    receipt = sealed(
        "outlook_capture_task",
        [
            receipts.created("task", task["id"], parent=TASK_LIST, etag_after=task["@odata.etag"]),
            receipts.flag(
                flagged["id"],
                was={"status": "notFlagged", "start": None, "due": None},
                now={"status": "flagged", "start": None, "due": None},
            ),
        ],
    )
    env = await plan(box, plan_store, receipt)
    assert [i["op"] for i in stored_plan(plan_store, env)["items"]] == [
        "restore_flag",
        "delete_task",
    ]
    (numbered,) = [s for s in env["sections"] if s["name"] == "reversals"]
    assert [i["op"] for i in numbered["items"]] == ["restore_flag", "delete_task"]
    assert env["plan"]["says"][0] == "Can't be undone: delete the task «Send the invoice»"


async def test_read_only_and_a_withheld_category_are_review_only(box, plan_store):
    receipt = await tidied(box, plan_store)
    env = await plan(box, plan_store, receipt, config=Config(timezone=ZONE, read_only=True))
    assert env["outcome"] == "blocked" and env["plan_id"] is None
    env = await plan(
        box, plan_store, receipt, config=Config(timezone=ZONE, allow_categories=["calendar_write"])
    )
    assert env["outcome"] == "blocked" and env["plan"]["says"][0].endswith("needs mail_triage")
    assert env["plan_id"] is None and env["plan"]["plan_id"] is None


async def test_every_line_holds_to_the_prompt_width(box, plan_store):
    receipt = await scheduled(box, plan_store, title="פגישה עם דנה 2 " * 8)
    env = await plan(box, plan_store, receipt)
    (line,) = env["plan"]["says"]
    assert display_width(line) <= PROMPT_WIDTH
    assert line.startswith("Can't be undone: delete your event «")


def test_the_plan_type_is_registered_with_its_own_check():
    kind = plans.KINDS["undo"]
    assert kind.check is undo.check and kind.summarize is undo.summarize
    assert act.RUNNERS["undo"] is undo.run_undo


async def test_the_check_refuses_a_hard_delete_before_a_reversible_item(box, plan_store):
    task = box.task(1)
    flagged = message(1, flag={"flagStatus": "flagged"})
    box.messages = [flagged]
    receipt = sealed(
        "outlook_capture_task",
        [
            receipts.created("task", task["id"], parent=TASK_LIST, etag_after=task["@odata.etag"]),
            receipts.flag(
                flagged["id"],
                was={"status": "notFlagged", "start": None, "due": None},
                now={"status": "flagged", "start": None, "due": None},
            ),
        ],
    )
    env = await plan(box, plan_store, receipt)
    stored = stored_plan(plan_store, env)
    bad = {**stored, "items": list(reversed(stored["items"]))}
    with pytest.raises(ValueError):
        undo.check(bad)
    no_etag = {**stored}
    no_etag["items"] = [dict(i) for i in stored["items"]]
    no_etag["items"][1] = {**no_etag["items"][1], "expect": {"etag": None}}
    with pytest.raises(ValueError):
        undo.check(no_etag)


def test_a_summary_never_hides_a_change_it_would_make():
    """P-UI1 (7a step 4): a line standing for "more kinds of change" left the approver
    unable to say what they approved, so a plan that can't show every effect in 8
    lines (10 until Claude Code 2.1.346's prompt drew two more rows) is refused rather
    than cut."""
    etag = {"etag": 'W/"CQAAABYAAA0009"'}

    def rev(op, kind, n, **extra):
        base = {"op": op, "kind": kind, "id": f"AAMk{kind}{n:03d}", "parent": None}
        return {**base, "set": {}, "expect": {}, "live": {}, **extra}

    items = [
        rev("restore_read_state", "message", 1, set={"isRead": False}, expect={"isRead": True}),
        rev("restore_read_state", "message", 2, set={"isRead": True}, expect={"isRead": False}),
        rev(
            "restore_categories", "message", 3, set={"categories": []}, expect={"categories": ["A"]}
        ),
        rev(
            "restore_flag",
            "message",
            4,
            set={"flag": None},
            expect={"flag": {"status": "flagged", "start": None, "due": None}},
        ),
        rev("draft_to_deleted_items", "draft", 5, expect={"is_draft": True, **etag}),
        rev("patch_contact", "contact", 6, set={"others_wrote": {"jobTitle": "x"}}, expect=etag),
        rev("delete_contact", "contact", 7, expect=etag),
        rev("delete_task", "task", 8, parent="AAMkList", expect=etag),
    ]
    receipt = {"run": None, "from_tool": "outlook_compose", "made": "2026-12-03T16:00:00Z"}
    counts = {"changed_since": 3, "no_version": 1, "would_notify": 2, "gone": 4}

    def make(rows):
        return plans.make_plan(
            "undo",
            plan_id=plans.new_plan_id(),
            account=ACCOUNT,
            zone=ZONE,
            made=NOW,
            items=rows,
            receipt=receipt,
            not_undone=counts,
        )

    # Eight effects and two lines of what was left out: 10 lines, past the 8.
    with pytest.raises(ValueError, match="never hides"):
        make(items)
    # Without the read-again and categories lines, 8: every effect still has its line.
    fits = [items[0], *items[3:]]
    assert len(make(fits)["says"]) == plans.SAYS_MAX_LINES
    with pytest.raises(ValueError, match="never hides"):
        make(
            [
                *fits[:4],
                rev(
                    "patch_event",
                    "event",
                    9,
                    set={"others_wrote": {"subject": "x"}},
                    expect={**etag},
                    live={
                        "etag": etag["etag"],
                        "is_organizer": True,
                        "calendar_owner_is_user": True,
                        "attendees": [],
                    },
                ),
                *fits[4:],
            ]
        )


async def test_the_delete_path_removes_only_an_event_contact_or_task(box):
    """``IntentGraph.delete``: undo's hard deletes, and nothing else (a message is only
    ever moved to Deleted Items). Counted, ``If-Match`` when given, sent once."""
    contact = box.contact(1)
    budget = transport.RequestBudget(5)
    async with transport.IntentGraph(box.graph.graph_client().credential, budget) as graph:
        for path in ("/me/messages/AAMkMsg000", "/me/mailFolders/inbox", "/me/events"):
            with pytest.raises(ValueError):
                await graph.delete(path)
        await graph.delete(f"/me/contacts/{contact['id']}", if_match=contact["@odata.etag"])
    (sent,) = writes(box)
    assert sent.method == "DELETE" and sent.headers["if-match"] == contact["@odata.etag"]
    assert budget.spent == 1 and box.contacts == {}


# ── A task deleted since (7a step 5, P-B4) ────────────────────────────────
# To Do answers a GET of a deleted task with a 400 whose inner code names it, not a 404
# (evals `probes/p41_if_match_a.results.md`). On a task read, that code and only that
# code is gone, as a 404 is; any other 400 still raises, and so does that code elsewhere.

TASK_GONE = "ParentFolderDoesNotContainTaskWithGivenId"


def task_rev(task: dict) -> dict:
    return {"id": task["id"], "kind": "task", "parent": TASK_LIST}


async def read(box, revs: list[dict]) -> list[undo.Live]:
    budget = transport.RequestBudget(10)
    async with transport.IntentGraph(box.graph.graph_client().credential, budget) as graph:
        return await undo.read_items(graph, revs)


def test_a_graph_error_keeps_to_dos_inner_code_on_both_read_paths():
    """A lone GET's reply and a ``$batch`` sub-response both carry the inner code."""
    status, body = task_not_in_list()
    request = httpx.Request("GET", "https://graph.microsoft.com/v1.0/me/todo/lists/L/tasks/T")
    response = httpx.Response(status, json=body, request=request)
    lone = wrap_http_status_error(httpx.HTTPStatusError("400", request=request, response=response))
    batched = transport.sub_error({"id": "1", "status": status, "body": body})
    for error in (lone, batched):
        assert (error.status_code, error.error_code, error.inner_code) == (
            400,
            "invalidRequest",
            TASK_GONE,
        )
    # Exchange spells the key `innererror`; read the same.
    other = {"error": {"code": "x", "message": "m", "innererror": {"code": "Inner"}}}
    assert transport.sub_error({"status": 400, "body": other}).inner_code == "Inner"
    bare = transport.sub_error({"status": 400, "body": {"error": {"code": "invalidRequest"}}})
    assert bare.inner_code is None


@pytest.mark.parametrize(
    ("status", "inner", "task", "gone"),
    [
        (404, None, False, True),
        (404, None, True, True),
        (400, TASK_GONE, True, True),
        (400, TASK_GONE, False, False),  # only on a task read
        (400, None, True, False),  # a bare 400
        (400, "InvalidTaskId", True, False),
        (400, TASK_GONE.lower(), True, False),  # that exact code
        (403, TASK_GONE, True, False),
        (500, TASK_GONE, True, False),
    ],
)
def test_only_a_404_or_to_dos_own_400_on_a_task_read_is_not_found(status, inner, task, gone):
    error = GraphAPIError(status, "invalidRequest", "refused", inner_code=inner)
    assert transport.not_found(error, task=task) is gone


async def test_a_task_deleted_since_reads_as_gone_alone_and_in_a_batch(box):
    kept, deleted = box.task(1), box.task(2, title="Call Sam")
    del box.tasks[deleted["id"]]
    (alone,) = await read(box, [task_rev(deleted)])
    assert alone.body is None
    both = await read(box, [task_rev(kept), task_rev(deleted)])
    assert both[0].body["id"] == kept["id"] and both[1].body is None
    assert [s.in_batch for s in box.graph.operations][-2:] == [True, True]


@pytest.mark.parametrize("inner", [None, "InvalidTaskId"])
async def test_any_other_400_on_a_task_read_still_raises(box, inner):
    task = box.task(1)
    refusal = {"code": "invalidRequest", "message": "refused"}
    if inner:
        refusal["innerError"] = {"code": inner}
    box.fail[("GET", f"/me/todo/lists/{TASK_LIST}/tasks/{task['id']}")] = (400, {"error": refusal})
    with pytest.raises(GraphAPIError) as info:
        await read(box, [task_rev(task)])
    assert info.value.status_code == 400 and info.value.inner_code == inner


async def test_to_dos_inner_code_on_a_contact_read_still_raises(box):
    contact = box.contact(1)
    box.fail[("GET", f"/me/contacts/{contact['id']}")] = task_not_in_list()
    with pytest.raises(GraphAPIError):
        await read(box, [{"id": contact["id"], "kind": "contact", "set": {}}])


async def test_an_undo_plan_leaves_out_a_task_deleted_since_as_gone(box, plan_store):
    deleted, kept = box.task(1, title="Send the invoice"), box.task(2, title="Call Sam")
    receipt = sealed(
        "outlook_capture_task",
        [
            receipts.created("task", t["id"], parent=TASK_LIST, etag_after=t["@odata.etag"])
            for t in (deleted, kept)
        ],
    )
    del box.tasks[deleted["id"]]  # deleted in To Do since the capture
    env = await plan(box, plan_store, receipt)
    assert env["plan"]["says"] == [
        "Can't be undone: delete the task «Call Sam»",
        "Left out: 1 gone",
    ]
    assert by_hand(env)[deleted["id"]]["reason"] == "gone"
    assert env["understood"]["left_out"] == {"gone": 1}
    assert env["understood"]["by_hand"] == {"gone": "It no longer exists."}
    assert [i["id"] for i in stored_plan(plan_store, env)["items"]] == [kept["id"]]


async def test_a_task_deleted_after_the_plan_is_gone_at_carry_out(box, plan_store):
    first, second = box.task(1, title="Send the invoice"), box.task(2, title="Call Sam")
    receipt = sealed(
        "outlook_capture_task",
        [
            receipts.created("task", t["id"], parent=TASK_LIST, etag_after=t["@odata.etag"])
            for t in (first, second)
        ],
    )
    env = await plan(box, plan_store, receipt)
    del box.tasks[second["id"]]  # deleted between the plan and its carry-out
    result = await carry(box, plan_store, env)
    statuses = {i["ref"]: (i["status"], i["code"]) for i in result["items"]}
    assert statuses == {first["id"]: ("done", None), second["id"]: ("gone", "not_found")}
    (delete,) = writes(box)
    assert delete.path == f"/me/todo/lists/{TASK_LIST}/tasks/{first['id']}"


# ── 7b step 2: undoing a rule tidy made (§12.12) ──────────────────────────

FAR = "outlook_carry_out_far_reaching"
RULES_ON = Config(timezone=ZONE, mailbox_settings_write=True)
RULES_PATH = "/me/mailFolders/inbox/messageRules"


def rule_reads(box) -> list[str]:
    """The paths of every GET of the inbox rules, by id or listed."""
    return [
        s.path for s in box.graph.operations if s.method == "GET" and s.path.startswith(RULES_PATH)
    ]


def left_rule(env, rule_id: str) -> dict:
    """The rule's own left-out entry: its receipt's `cannot_undo` line (a rule may already
    have acted) names the same id."""
    (left,) = [s for s in env["sections"] if s["name"] == "left_out"]
    (entry,) = [i for i in left["items"] if i["ref"] == rule_id and i.get("op") == "delete_rule"]
    return entry


async def carry_far(box, plan_store, env, *, config=RULES_ON, deadline=None, tool=FAR):
    return await act.carry_out(
        box.graph.graph_client(),
        tool=tool,
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=None,
        config=config,
        account=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
        deadline=deadline,
    )


async def ruled(box, plan_store, n=3, **kwargs):
    """A tidy that archives ``n`` Inbox messages and adds a rule, carried out; its
    receipt and the rule as Graph holds it."""
    box.messages = [message(i) for i in range(n)]
    env = await tidy.plan_tidy(
        box.graph.graph_client(),
        action=kwargs.pop("action", "archive"),
        sender=["news@example.com"],
        from_now_on="rule",
        config=RULES_ON,
        zone=ZONE,
        signed_in=ACCOUNT,
        loaded_tools=LOADED | {FAR},
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )
    assert env["outcome"] == "planned"
    result = await carry_far(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    box.graph.seen.clear()
    (rule,) = box.rules
    return result["receipt"], rule


async def test_a_rule_tidy_made_is_planned_for_deleting_on_the_far_reaching_tool(box, plan_store):
    receipt, rule = await ruled(box, plan_store)
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert env["outcome"] == "planned"
    says = env["plan"]["says"]
    assert says[:2] == [
        "Can't be undone: delete your rule from tidy",
        f"Rule: {rule['displayName']}",
    ]
    assert says[2] == "Move 3 messages back to «Inbox»"
    assert all(display_width(line) <= PROMPT_WIDTH for line in says)
    assert env["plan"]["route"] == "far_reaching"
    assert {n["category"] for n in env["plan"]["needs"]} == {"mail_triage", "mail_rules"}
    assert [s["tool"] for s in env["next"]] == [FAR]
    items = stored_plan(plan_store, env)["items"]
    # The rule's delete keeps acting no longer: it comes last, after every reversal.
    assert [i["op"] for i in items] == ["move_back"] * 3 + ["delete_rule"]
    assert items[-1]["expect"]["snapshot"]["name"] == rule["displayName"]
    # The rule is read live, as Graph holds it: found in the inbox rules listing, read
    # once, never by its id (a GET of a missing rule answers 500, live 2026-12-13).
    assert rule_reads(box) == [RULES_PATH]
    box.graph.seen.clear()

    result = await carry_far(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert [i["status"] for i in result["items"]] == ["done"] * 4
    assert box.rules == []
    last = writes(box)[-1]
    assert (last.method, last.path) == ("DELETE", f"{RULES_PATH}/{rule['id']}")
    assert "if-match" not in last.headers
    # Read again at carry-out the same way: the listing once, then the DELETE.
    assert rule_reads(box) == [RULES_PATH]
    assert result["graph_requests"] <= plans.act_ceiling(stored_plan(plan_store, env))
    # A hard delete records nothing: the redo receipt holds the three moves.
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert [o["op"] for o in ops] == ["moved"] * 3


async def test_the_mailbox_tool_refuses_an_undo_that_deletes_a_rule(box, plan_store):
    receipt, rule = await ruled(box, plan_store)
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    with pytest.raises(PlanRefusedError) as refused:
        await carry_far(box, plan_store, env, tool=CARRY_OUT)
    assert refused.value.code == "plan_wrong_tool"
    assert FAR in str(refused.value)
    assert writes(box) == [] and box.rules == [rule]


async def test_without_the_setting_undoing_a_rule_is_review_only(box, plan_store):
    receipt, _ = await ruled(box, plan_store)
    env = await plan(box, plan_store, receipt, config=CONFIG)
    assert env["outcome"] == "blocked" and env["plan_id"] is None
    assert env["plan"]["blocked"]["needs_setting"] == ["mailbox_settings_write"]


@pytest.mark.parametrize(
    "change",
    [
        lambda r: r.update(isEnabled=False),
        lambda r: r.update(displayName="renamed by hand"),
        lambda r: r.update(exceptions={"subjectContains": ["keep"]}),
        lambda r: r["conditions"].update(senderContains=["@example.org"]),
        lambda r: r["actions"].update(stopProcessingRules=True),
        lambda r: r["actions"].update(markAsRead=True),
        lambda r: r["actions"].update(moveToFolder="AAMkSomewhereElse"),
        lambda r: r["conditions"].update(fromAddresses=[]),
        lambda r: r.update(somethingNew={"x": 1}),
    ],
    ids=[
        "disabled",
        "renamed",
        "exception",
        "condition",
        "stops",
        "action",
        "folder",
        "emptied",
        "unknown",
    ],
)
async def test_a_rule_changed_since_is_left_as_the_person_has_it(box, plan_store, change):
    """Anything but its place in the order that differs from the snapshot, or a rule
    switched off, is `changed_since`: never deleted from under the person (§12.12). The
    rule as the listing holds it is judged as the read by id was."""
    receipt, rule = await ruled(box, plan_store)
    change(rule)
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert left_rule(env, rule["id"])["reason"] == "changed_since"
    assert env["plan"]["route"] == "mailbox"
    assert "Can't be undone: delete your rule from tidy" not in env["plan"]["says"]
    assert rule_reads(box) == [RULES_PATH]
    assert [i["op"] for i in stored_plan(plan_store, env)["items"]] == ["move_back"] * 3


async def test_a_rule_moved_in_the_order_is_still_deleted(box, plan_store):
    receipt, rule = await ruled(box, plan_store)
    rule["sequence"] = 40
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert env["plan"]["says"][0] == "Can't be undone: delete your rule from tidy"


async def test_a_rule_already_gone_is_left_out(box, plan_store):
    """Review S4, live 2026-12-13: the person deleted tidy's rule in Outlook. Graph
    answers a GET of it 500, never 404 (the fake does too), so undo finds the rule in the
    inbox rules listing: absent from a listing that reached its end, it is `gone`, and
    the messages are still put back, on the mailbox tool."""
    receipt, rule = await ruled(box, plan_store)
    box.rules.clear()
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert env["outcome"] == "planned"
    assert left_rule(env, rule["id"])["reason"] == "gone"
    assert env["understood"]["left_out"] == {"gone": 1}
    assert env["plan"]["route"] == "mailbox"
    assert env["plan"]["says"][0] == "Move 3 messages back to «Inbox»"
    assert [i["op"] for i in stored_plan(plan_store, env)["items"]] == ["move_back"] * 3
    assert rule_reads(box) == [RULES_PATH]

    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert [i["status"] for i in result["items"]] == ["done"] * 3
    assert {m["parentFolderId"] for m in box.messages} == {INBOX}
    assert not [s for s in writes(box) if s.path.startswith(RULES_PATH)]


async def test_a_rule_deleted_after_the_plan_is_gone_at_carry_out(box, plan_store):
    """Deleted by hand between the plan and the carry-out: the carry-out's listing doesn't
    hold it, so it is `gone`, no DELETE is sent, and the messages go back."""
    receipt, rule = await ruled(box, plan_store)
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    box.rules.clear()
    box.graph.seen.clear()
    result = await carry_far(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"] * 3 + ["gone"]
    assert result["items"][-1]["code"] == "not_found"
    assert not [s for s in writes(box) if s.method == "DELETE"]
    assert {m["parentFolderId"] for m in box.messages} == {INBOX}
    assert rule_reads(box) == [RULES_PATH]


async def test_a_rule_listing_that_does_not_end_refuses_when_the_rule_is_not_in_it(box, plan_store):
    """Not in a listing that stopped at its 10 pages: whether the rule is still there
    can't be told, so nothing is planned (nor anything else of the receipt)."""
    receipt, _ = await ruled(box, plan_store)
    box.rules.clear()
    box.rules_page, box.rules_endless = 1, True
    held = len(plan_store)
    with pytest.raises(ValueError, match="more rules than this server lists"):
        await plan(box, plan_store, receipt, config=RULES_ON)
    assert len(plan_store) == held
    assert rule_reads(box) == [RULES_PATH] * inbox_rules.RULE_PAGES


async def test_a_rule_found_in_a_listing_that_does_not_end_is_the_live_rule(box, plan_store):
    """Found before the listing stopped, the row is the rule as Graph holds it: judged and
    deleted as when the listing ends."""
    receipt, rule = await ruled(box, plan_store)
    box.rules_page, box.rules_endless = 1, True
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert env["plan"]["says"][0] == "Can't be undone: delete your rule from tidy"
    result = await carry_far(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"] * 4
    assert box.rules == []


async def test_a_rule_listing_that_fails_refuses_with_nothing_planned_or_written(box, plan_store):
    """A failed listing (a 500 here) is raised, at plan time and at carry-out: nothing is
    planned or written on a guess, the messages included."""
    receipt, rule = await ruled(box, plan_store)
    box.rules_listing = graph_error(500, "ErrorInternalServerError")
    held = len(plan_store)
    with pytest.raises(GraphAPIError) as failed:
        await plan(box, plan_store, receipt, config=RULES_ON)
    assert failed.value.status_code == 500
    assert len(plan_store) == held

    box.rules_listing = None
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    box.rules_listing = graph_error(500, "ErrorInternalServerError")
    box.graph.seen.clear()
    with pytest.raises(GraphAPIError):
        await carry_far(box, plan_store, env)
    assert writes(box) == [] and box.rules == [rule]
    assert {m["parentFolderId"] for m in box.messages} == {ARCHIVE}


async def carry_out_refused(box, plan_store, receipt, fail) -> Exception:
    """Planned against a good listing, then ``fail(box)``: the carry-out raises before any
    write, so no rule is deleted and the messages stay where tidy put them."""
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert env["outcome"] == "planned"
    assert env["plan"]["says"][0] == "Can't be undone: delete your rule from tidy"
    fail(box)
    box.graph.seen.clear()
    with pytest.raises((GraphAPIError, ValueError)) as refused:
        await carry_far(box, plan_store, env)
    assert writes(box) == []
    assert {m["parentFolderId"] for m in box.messages} == {ARCHIVE}
    return refused.value


# Review of 0383c90, M1: 200 replies that aren't a rules listing. Read leniently, each was
# a whole, empty listing, and the rule read as gone on a guess.
NOT_A_LISTING = {
    "no-value": {},
    "value-null": {"value": None},
    "value-an-object": {"value": {"id": "AQAAARule1="}},
    "error-body": {"error": {"code": "ErrorInternalServerError", "message": "failed"}},
    "row-without-id": {"value": [{"displayName": "Mine"}]},
    "id-not-a-string": {"value": [{"id": 7}]},
    "row-not-an-object": {"value": ["AQAAARule1="]},
    "empty-id": {"value": [{"id": ""}]},
    "next-link-not-a-string": {"value": [], "@odata.nextLink": 7},
}


@pytest.mark.parametrize("body", list(NOT_A_LISTING.values()), ids=list(NOT_A_LISTING))
async def test_m1_a_200_that_is_not_a_rules_listing_refuses_and_never_reads_as_gone(
    box, plan_store, body
):
    receipt, rule = await ruled(box, plan_store)
    box.rules_listing = (200, body)
    held = len(plan_store)
    with pytest.raises(GraphAPIError) as refused:
        await plan(box, plan_store, receipt, config=RULES_ON)
    assert refused.value.error_code == "RulesListingUnreadable"
    assert len(plan_store) == held

    box.rules_listing = None
    error = await carry_out_refused(
        box, plan_store, receipt, lambda b: setattr(b, "rules_listing", (200, body))
    )
    assert isinstance(error, GraphAPIError) and error.error_code == "RulesListingUnreadable"
    assert box.rules == [rule]


async def test_s1_a_listing_that_does_not_end_without_the_rule_refuses_at_carry_out(
    box, plan_store
):
    """Deleted by hand after the plan, in a mailbox whose listing then passes 10 pages:
    whether it is gone can't be told, so nothing is written, the messages included."""
    receipt, _ = await ruled(box, plan_store)

    def endless_without_the_rule(b):
        b.rules.clear()
        b.rules_page, b.rules_endless = 1, True

    error = await carry_out_refused(box, plan_store, receipt, endless_without_the_rule)
    assert isinstance(error, ValueError)
    assert "more rules than this server lists" in str(error)
    assert rule_reads(box) == [RULES_PATH] * inbox_rules.RULE_PAGES


async def test_s1_a_throttled_listing_is_waited_on_and_never_read_as_empty(box, plan_store):
    receipt, rule = await ruled(box, plan_store)
    box.rules_throttled = 2
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert env["plan"]["says"][0] == "Can't be undone: delete your rule from tidy"
    assert rule_reads(box) == [RULES_PATH] * 3  # two 429s waited out, then the listing
    # Still throttled after the transport's retries: raised, nothing planned.
    box.rules_throttled = 10
    held = len(plan_store)
    with pytest.raises(GraphAPIError) as throttled:
        await plan(box, plan_store, receipt, config=RULES_ON)
    assert throttled.value.status_code == 429
    assert len(plan_store) == held
    assert box.rules == [rule]


OTHER_RULE = {
    "id": "AQAAAOtherRule=",
    "displayName": "The person's own",
    "sequence": 1,
    "isEnabled": True,
    "conditions": {"subjectContains": ["invoice"]},
    "actions": {"markAsRead": True},
}


@pytest.mark.parametrize(
    "reply",
    [graph_error(500, "ErrorInternalServerError"), (200, {"value": None})],
    ids=["5xx", "not-a-listing"],
)
async def test_s2_a_later_page_that_fails_or_is_not_a_listing_refuses(box, plan_store, reply):
    """Page 1 answers, page 2 doesn't, and the rule is on page 2: a listing taken to end at
    page 1 would read it as gone. Refused at plan time and at carry-out."""
    receipt, rule = await ruled(box, plan_store)
    box.rules.insert(0, dict(OTHER_RULE))
    box.rules_page = 1
    box.rules_listing, box.rules_listing_from = reply, 1
    held = len(plan_store)
    with pytest.raises(GraphAPIError):
        await plan(box, plan_store, receipt, config=RULES_ON)
    assert len(plan_store) == held
    assert rule_reads(box) == [RULES_PATH] * 2

    box.rules_listing = None
    error = await carry_out_refused(
        box, plan_store, receipt, lambda b: setattr(b, "rules_listing", reply)
    )
    assert isinstance(error, GraphAPIError)
    assert box.rules == [OTHER_RULE, rule]


async def test_n2_one_rule_id_listed_twice_with_different_contents_refuses(box, plan_store):
    receipt, rule = await ruled(box, plan_store)
    box.rules.append({**rule, "displayName": "renamed between pages"})
    with pytest.raises(GraphAPIError, match="twice"):
        await plan(box, plan_store, receipt, config=RULES_ON)
    # The same row twice says nothing new: the rule is found.
    box.rules[-1] = dict(rule)
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert env["plan"]["says"][0] == "Can't be undone: delete your rule from tidy"


async def test_the_rules_listing_is_read_once_however_many_rules(box, plan_store):
    """`read_items` reads the listing once for every rule reversal: present is the row,
    absent from a listing that ended is None. No rule is read by its id."""
    _, rule = await ruled(box, plan_store)
    revs = [
        {"id": rule["id"], "kind": "rule"},
        {"id": "AQAAARuleGone=", "kind": "rule"},
        {"id": rule["id"], "kind": "rule"},
    ]
    found = await read(box, revs)
    assert [live.body and live.body["id"] for live in found] == [rule["id"], None, rule["id"]]
    assert rule_reads(box) == [RULES_PATH]


async def test_reading_a_missing_rule_by_its_id_is_what_undo_avoids(box, plan_store):
    """The fake answers as Graph did live on 2026-12-13: a GET of a rule that doesn't
    exist is 500 ErrorInternalServerError, which `not_found` can't read as gone."""
    budget = transport.RequestBudget(2)
    async with transport.IntentGraph(box.graph.graph_client().credential, budget) as graph:
        with pytest.raises(GraphAPIError) as missing:
            await graph.get(inbox_rules.rule_path("AQAAARuleGone="), ids=False)
    assert (missing.value.status_code, missing.value.error_code) == (
        500,
        "ErrorInternalServerError",
    )
    assert not transport.not_found(missing.value)


def test_planning_counts_the_rules_listing_once():
    """§1.8: 40, 2 per reversal read by its id, 3 for an event, and the listing's 10 pages
    when a rule is read; the ceiling, 250, is 100 changes and the rule's listing."""
    moves = [{"kind": "message"}] * 3
    rule = {"kind": "rule"}
    assert undo._planning_limit(moves) == 46
    assert undo._planning_limit([*moves, rule]) == 46 + inbox_rules.RULE_PAGES
    assert undo._planning_limit([{"kind": "message"}] * 100) == 240
    assert undo._planning_limit([{"kind": "event"}] * 20) == 100
    assert undo._planning_limit([{"kind": "message"}] * 100 + [rule]) == 250
    assert budget.CEILINGS[undo.TOOL] == 40 + 2 * undo.UNDO_MAX + inbox_rules.RULE_PAGES
    assert plans.UNDO_RULE_LISTING_READS == inbox_rules.RULE_PAGES


async def test_a_rule_changed_after_the_plan_is_not_deleted(box, plan_store):
    receipt, rule = await ruled(box, plan_store)
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    rule["isEnabled"] = False
    result = await carry_far(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"] * 3 + ["failed"]
    assert result["items"][-1]["code"] == "changed_since"
    assert box.rules == [rule]
    assert not [s for s in writes(box) if s.method == "DELETE"]


async def test_the_rule_waits_until_no_reversal_is_left_unattempted(box, plan_store):
    receipt, rule = await ruled(box, plan_store)
    env = await plan(box, plan_store, receipt, config=RULES_ON)

    class NoTime:
        def may_start(self):
            return False

        def left(self):
            return 0.0

    result = await carry_far(box, plan_store, env, deadline=NoTime())
    assert [i["status"] for i in result["items"]] == ["not_attempted"] * 4
    assert box.rules == [rule] and writes(box) == []


async def test_a_receipt_that_kept_no_snapshot_of_its_rule_is_by_hand(box, plan_store):
    bare = receipts.created("rule", "AQAAARule9=")
    run = plans.new_plan_id()
    receipt = sealed(FAR, [bare], run=run)
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert env["outcome"] == "nothing_to_do"
    assert left_rule(env, "AQAAARule9=")["reason"] == "no_version"


async def test_an_override_is_still_put_back_by_hand(box, plan_store):
    """§12.12: the approved plan names a rule only; an override's undo is by hand, its
    `was` kept in the receipt for a later version."""
    box.messages = [message(i) for i in range(2)]
    env = await tidy.plan_tidy(
        box.graph.graph_client(),
        action="archive",
        sender=["news@example.com"],
        from_now_on="other",
        config=CONFIG,
        zone=ZONE,
        signed_in=ACCOUNT,
        loaded_tools=LOADED | {FAR},
        now=NOW,
        plan_store=plan_store,
    )
    result = await carry_far(box, plan_store, env, config=CONFIG)
    assert result["outcome"] == "carried_out"
    box.graph.seen.clear()
    undo_env = await plan(box, plan_store, result["receipt"])
    (override,) = box.overrides
    left = by_hand(undo_env)[override["id"]]
    assert left["reason"] == "keeps_acting"
    assert "Focused Inbox" in undo_env["understood"]["by_hand"]["keeps_acting"]
    assert undo_env["plan"]["route"] == "mailbox"


# ── Fix round 1: a plan that can be carried out can be undone; 8 lines ───


async def test_a_100_message_tidy_with_a_rule_can_be_undone(box, plan_store):
    """P-UI1's side finding: 100 moves and the rule are 101 changes. Undo takes 100
    changes and the one rule or override beside them (decided in 7b step 2)."""
    receipt, rule = await ruled(box, plan_store, n=100)
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    assert env["outcome"] == "planned"
    items = stored_plan(plan_store, env)["items"]
    assert len(items) == 101 and items[-1]["op"] == "delete_rule"
    assert len(env["plan"]["says"]) <= 8
    result = await carry_far(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert box.rules == []


async def test_a_100_message_tidy_with_an_override_can_be_planned(box, plan_store):
    box.messages = [message(i) for i in range(100)]
    env = await tidy.plan_tidy(
        box.graph.graph_client(),
        action="archive",
        sender=["news@example.com"],
        from_now_on="other",
        config=CONFIG,
        zone=ZONE,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
    )
    result = await carry_far(box, plan_store, env, config=CONFIG)
    box.graph.seen.clear()
    undo_env = await plan(box, plan_store, result["receipt"])
    assert undo_env["outcome"] == "planned"
    assert len(stored_plan(plan_store, undo_env)["items"]) == 100
    assert undo_env["understood"]["left_out"] == {"keeps_acting": 1}


def test_undo_takes_at_most_one_rule_or_override_beside_its_100():
    two = [
        {"op": "delete_rule", "kind": "rule"},
        {"op": "restore_override", "kind": "override"},
    ]
    assert undo._counted(two) == (0, 2)
    assert undo._counted([{"op": "move_back", "kind": "message"}] * 3) == (3, 0)


async def test_n3_an_undo_that_deletes_a_rule_holds_to_62_columns_as_drawn(box, plan_store):
    """Review of #317, N3: an undo of a rule is carried out by the far-reaching tool, so
    every line holds to 62 columns as the prompt draws it (a quote or backslash counts 2)
    and to 8 lines: the rule's two lines first, and mail going back to a folder whose name
    is quotes and backslashes."""
    import json

    def drawn(line: str) -> int:
        body = json.dumps(line, ensure_ascii=False)[1:-1]
        return display_width(body.translate({ord('"'): "x", ord("\\"): "x"}))

    receipt, rule = await ruled(box, plan_store)
    # Renamed after the tidy: a plan that keeps acting shows its source whole, so a name
    # this long could not have been tidied with a rule; undo reads the folder as it is.
    box.folders[INBOX]["displayName"] = '"News" \\ ' * 8
    env = await plan(box, plan_store, receipt, config=RULES_ON)
    says = env["plan"]["says"]
    assert says[:2] == [
        "Can't be undone: delete your rule from tidy",
        f"Rule: {rule['displayName']}",
    ]
    assert says[2].startswith("Move 3 messages back to «") and '"News" \\ ' in says[2]
    assert len(says) <= tidy.FAR_REACHING_MAX_LINES
    assert all(display_width(line) <= PROMPT_WIDTH for line in says), says
    assert all(drawn(line) <= PROMPT_WIDTH for line in says), says
    assert (await carry_far(box, plan_store, env))["outcome"] == "carried_out"
    assert box.rules == []


async def test_an_undo_that_deletes_a_rule_is_held_to_eight_lines(box, plan_store, monkeypatch):
    receipt, _ = await ruled(box, plan_store)
    monkeypatch.setattr(tidy, "FAR_REACHING_MAX_LINES", 2)
    # Its own words: the cause is the 8-line cap, not the kinds of change (review N-d).
    with pytest.raises(ValueError, match="lines an approval of removing a rule shows whole"):
        await plan(box, plan_store, receipt, config=RULES_ON)
