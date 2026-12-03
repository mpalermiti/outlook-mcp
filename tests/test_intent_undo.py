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

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import PlanRefusedError, ReceiptError
from outlook_mcp.intents import (
    act,
    ids,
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
from tests.intent_schedule_fakes import TASK_LIST, OwnBox
from tests.intent_tidy_fakes import ACCOUNT, ARCHIVE, DELETED, INBOX, NOW, ZONE, message

CARRY_OUT = "outlook_carry_out"
LOADED = frozenset({"outlook_undo", "outlook_tidy", "outlook_schedule", CARRY_OUT})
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
    unable to say what they approved, so a plan that can't show every effect in 10
    lines is refused rather than cut."""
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

    assert len(make(items)["says"]) == 10
    with pytest.raises(ValueError, match="never hides"):
        make(
            [
                *items[:6],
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
                *items[6:],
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
