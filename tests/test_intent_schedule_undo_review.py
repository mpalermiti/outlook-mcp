"""The security review of PR #299 (``outlook_schedule`` and ``outlook_undo``), rounds 1 to 3.

Each test is a finding, written red before its fix; the reviewer's repro names are kept.

- **R1, R1b, R1c (and nit 5):** undo reads the folder mail goes back to, at plan time and
  again at carry-out, as tidy reads its target (the folder ids walked to the top). A
  folder that is now inside Deleted Items or Junk Email, gone, Outbox, or one whose place
  can't be told is left out with what to do by hand, and at carry-out is never written:
  each such item is reported, the rest go ahead.
- **R2:** undo keeps tidy's read-receipt guard (reviews S5, R2-3, R2-4): it never marks
  read, and never moves into Junk Email or Deleted Items, unread mail that may ask for
  a read receipt. A row without ``isReadReceiptRequested`` counts as asking.
- **R3:** a 100-item undo answer fits the 24,000-character cap: the plan goes out without
  its items, and each item is listed once, by number, with no field it doesn't need.
- **R4:** an event's note is put back in its own format (HTML stays HTML).
- **Nit 7:** an event read without its ``attendees`` counts as having some.
- **Nit 8:** schedule refuses a title or place the summary's slot would change.
- **Nit 9:** schedule's summary gives a cut note's length and a free/busy change.

Round 2, the re-check of 4e80555 (N1 to N8, at the end of the file): an undo of a
100-message tidy fits the store with Outlook's id lengths (each folder once per plan);
emoji titles are written as shown, and a refusal names its code points; a note the
receipt can't keep is refused when planning; lengths and "(was unknown)" in the summary;
a failed folder read at carry-out fails only its moves.

Round 3, the re-check of 0df5bf1 (F1 to F5, after round 2): a title or place is never
approved with nothing of it shown (an emoji is bounded, and a cut too narrow for one
falls inside it); only Unicode's emoji take a joiner, selector, keycap mark or skin
tone; a code point the server's Unicode table doesn't know is refused saying so; a
title taken as the event's own says so in ``understood``; a note too big for a plan
says the note is.
"""

from __future__ import annotations

import json
import random
import unicodedata
from itertools import product

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import (
    act,
    envelope,
    ids,
    plans,
    receipts,
    says,
    schedule,
    store,
    tidy,
    transport,
    undo,
)
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.says import PROMPT_WIDTH, SAYS_MAX_LINES, display_width
from tests.intent_schedule_fakes import KIDS, OwnBox
from tests.intent_tidy_fakes import (
    ACCOUNT,
    ARCHIVE,
    DELETED,
    INBOX,
    JUNK,
    NOW,
    OUTBOX,
    RECEIPTS,
    ROOT,
    ZONE,
    message,
)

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


def sealed(ops: list[dict]) -> dict:
    """A receipt this run sealed, as ``outlook_carry_out`` would return it."""
    return receipts.build_receipts(
        from_tool=CARRY_OUT,
        run=plans.new_plan_id(),
        made=NOW,
        account=ACCOUNT,
        id_family="immutable",
        ops=ops,
    )[0]


async def plan_undo(box, plan_store, receipt):
    return await undo.plan_undo(
        box.graph.graph_client(),
        receipt=receipt,
        config=CONFIG,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
    )


async def plan_schedule(box, plan_store, config=CONFIG, **kwargs):
    kwargs.setdefault("title", "Dentist")
    kwargs.setdefault("start", "2026-12-04T15:00")
    if "end" not in kwargs:
        kwargs.setdefault("length", "1h")
    return await schedule.plan_schedule(
        box.graph.graph_client(),
        config=config,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )


async def carry(box, plan_store, env, *, skip=None):
    return await act.carry_out(
        box.graph.graph_client(),
        tool=CARRY_OUT,
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=skip,
        config=CONFIG,
        account=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
    )


async def tidied(box, plan_store, action="archive", **kwargs):
    """A tidy carried out on the box's messages; its run's receipt."""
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
    assert env["outcome"] == "planned", env
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out", result
    box.graph.seen.clear()
    return result["receipt"]


async def scheduled(box, plan_store, **kwargs):
    env = await plan_schedule(box, plan_store, **kwargs)
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out", result
    box.graph.seen.clear()
    return env, result


def writes(box) -> list:
    return [s for s in box.graph.operations if s.method != "GET"]


def stored(plan_store, env) -> dict:
    """The plan as the store holds it (the answer leaves its items out, finding R3)."""
    return json.loads(plan_store._entries[env["plan_id"]].blob)


def left_out(env) -> dict:
    (section,) = [s for s in env["sections"] if s["name"] == "left_out"]
    return {item["ref"]: item for item in section["items"]}


def statuses(result) -> set:
    return {(i["status"], i["code"]) for i in result["items"]}


# ── R1: undo reads the folder mail goes back to ───────────────────────────


async def test_r1_undo_moves_mail_into_a_folder_deleted_after_the_plan(box, plan_store):
    """Approved as "back to «Inbox/Receipts»"; the folder is deleted (so it sits in
    Deleted Items, same id) before carry-out. Nothing is moved, each item says why, and
    the run is partly carried out. tidy refuses the same change (act._check_target)."""
    box.messages = [message(i, folder=RECEIPTS) for i in range(3)]
    receipt = await tidied(box, plan_store, folder="Inbox/Receipts")
    env = await plan_undo(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Move 3 messages back to «Inbox/Receipts»"]
    plan = stored(plan_store, env)
    box.folders[RECEIPTS]["parentFolderId"] = DELETED  # the person deletes the folder
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "partly_carried_out"
    assert statuses(result) == {("failed", "folder_changed")}
    assert {m["parentFolderId"] for m in box.messages} == {ARCHIVE}
    assert writes(box) == []
    assert result["graph_requests"] <= plans.act_ceiling(plan)


async def test_r1_a_folder_renamed_after_the_plan_gets_no_mail(box, plan_store):
    box.messages = [message(i, folder=RECEIPTS) for i in range(2)]
    receipt = await tidied(box, plan_store, folder="Inbox/Receipts")
    env = await plan_undo(box, plan_store, receipt)
    box.folders[RECEIPTS]["displayName"] = "Old receipts"
    result = await carry(box, plan_store, env)
    assert statuses(result) == {("failed", "folder_changed")}
    assert writes(box) == []


async def test_r1b_a_destination_already_in_deleted_items_gets_no_line_of_its_own(box, plan_store):
    """Deleted before the undo is planned: left out with what to do by hand, never
    planned behind a path whose first part is the only sign of the bin."""
    box.messages = [message(i, folder=RECEIPTS) for i in range(3)]
    receipt = await tidied(box, plan_store, folder="Inbox/Receipts")
    box.folders[RECEIPTS]["parentFolderId"] = DELETED
    env = await plan_undo(box, plan_store, receipt)
    assert env["outcome"] == "nothing_to_do" and env["plan_id"] is None
    assert {i["reason"] for i in left_out(env).values()} == {"folder_in_bin"}
    assert "Deleted Items" in env["understood"]["by_hand"]["folder_in_bin"]
    assert writes(box) == []


async def test_r1b_a_destination_in_junk_is_left_out_and_said_in_the_summary(box, plan_store):
    junk_folder = "junk-sub-id"
    box.folders[junk_folder] = {
        "id": junk_folder,
        "displayName": "Held",
        "parentFolderId": JUNK,
    }
    moved, flagged = message(1, folder=ARCHIVE), message(2, flag={"flagStatus": "flagged"})
    box.messages = [moved, flagged]
    receipt = sealed(
        [
            receipts.moved(moved["id"], junk_folder, ARCHIVE),
            receipts.flag(
                flagged["id"],
                was={"status": "notFlagged", "start": None, "due": None},
                now={"status": "flagged", "start": None, "due": None},
            ),
        ]
    )
    env = await plan_undo(box, plan_store, receipt)
    assert env["plan"]["says"] == [
        "Put back the follow-up flag on 1 message",
        "Left out: 1 whose folder is in a bin",
    ]
    assert left_out(env)[moved["id"]]["reason"] == "folder_in_bin"


async def test_r1c_a_destination_that_is_gone_fails_the_whole_undo_plan(box, plan_store):
    """Nit 5: one folder hard-deleted leaves out only the moves into it, with a by-hand
    line; everything else in the receipt is still planned."""
    moved, read = message(1, folder=ARCHIVE), message(2, read=True)
    box.messages = [moved, read]
    receipt = sealed(
        [
            receipts.moved(moved["id"], RECEIPTS, ARCHIVE),
            receipts.read_state(read["id"], was=False, now=True),
        ]
    )
    del box.folders[RECEIPTS]
    env = await plan_undo(box, plan_store, receipt)
    assert env["outcome"] == "planned"
    assert env["plan"]["says"] == [
        "Mark 1 message unread again",
        "Left out: 1 whose folder is gone",
    ]
    assert left_out(env)[moved["id"]]["reason"] == "folder_gone"
    assert "no longer exists" in env["understood"]["by_hand"]["folder_gone"]


async def test_r1c_a_folder_gone_after_the_plan_fails_only_its_moves(box, plan_store):
    moved, read = message(1, folder=ARCHIVE), message(2, read=True)
    box.messages = [moved, read]
    receipt = sealed(
        [
            receipts.moved(moved["id"], RECEIPTS, ARCHIVE),
            receipts.read_state(read["id"], was=False, now=True),
        ]
    )
    env = await plan_undo(box, plan_store, receipt)
    assert env["plan"]["says"] == [
        "Move 1 message back to «Inbox/Receipts»",
        "Mark 1 message unread again",
    ]
    del box.folders[RECEIPTS]
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "partly_carried_out"
    by_ref = {i["ref"]: (i["status"], i["code"]) for i in result["items"]}
    assert by_ref == {moved["id"]: ("failed", "folder_gone"), read["id"]: ("done", None)}
    assert moved["parentFolderId"] == ARCHIVE and read["isRead"] is False


async def test_r1d_a_folder_whose_place_cant_be_told_is_never_written(box, plan_store):
    """A walk that can't reach the top (a parent missing) leaves the move out at plan
    time, and fails it at carry-out: never "not in a bin" on a guess (review R2-1)."""
    box.messages = [message(i, folder=RECEIPTS) for i in range(2)]
    receipt = await tidied(box, plan_store, folder="Inbox/Receipts")
    env = await plan_undo(box, plan_store, receipt)
    box.folders[RECEIPTS]["parentFolderId"] = None
    result = await carry(box, plan_store, env)
    assert statuses(result) == {("failed", "folder_unusable")}
    assert writes(box) == []
    again = await plan_undo(box, plan_store, receipt)
    assert again["outcome"] == "nothing_to_do"
    assert {i["reason"] for i in left_out(again).values()} == {"folder_unusable"}


async def test_r1d_mail_never_goes_back_into_outbox(box, plan_store):
    """No 7a tool moves mail out of Outbox, but a move back there could send it."""
    moved = message(1, folder=ARCHIVE)
    box.messages = [moved]
    env = await plan_undo(box, plan_store, sealed([receipts.moved(moved["id"], OUTBOX, ARCHIVE)]))
    assert env["outcome"] == "nothing_to_do"
    assert left_out(env)[moved["id"]]["reason"] == "folder_unusable"
    assert "Outbox" in env["understood"]["by_hand"]["folder_unusable"]


async def test_r1_the_plan_records_where_each_folder_was_read(box, plan_store):
    box.messages = [message(i, folder=RECEIPTS) for i in range(2)]
    receipt = await tidied(box, plan_store, folder="Inbox/Receipts")
    env = await plan_undo(box, plan_store, receipt)
    plan = stored(plan_store, env)
    # Once per plan, not per move (round 2, N1).
    assert plan["folders"] == [
        {
            "to_folder": RECEIPTS,
            "folder_id": RECEIPTS,
            "folder_path": "Inbox/Receipts",
            "well_known": None,
            "within": None,
        }
    ]
    bad = json.loads(json.dumps(plan))
    bad["folders"][0]["within"] = "deleteditems"
    with pytest.raises(ValueError):
        undo.check(bad)


# ── R2: undo keeps tidy's read-receipt guard ──────────────────────────────


async def test_r2a_undo_marks_read_mail_that_asks_for_a_read_receipt(box, plan_store):
    """tidy never marks read unread mail that may ask for a read receipt; neither does
    the undo of a mark_unread. A row without the field counts as asking."""
    box.messages = [message(i, read=True) for i in range(4)]
    for row in box.messages[:2]:
        row["isReadReceiptRequested"] = True
    receipt = await tidied(box, plan_store, action="mark_unread")
    del box.messages[2]["isReadReceiptRequested"]
    env = await plan_undo(box, plan_store, receipt)
    assert env["plan"]["says"] == [
        "Mark 1 message read again",
        "Left out: 3 asking for a read receipt",
    ]
    reasons = {ref: i["reason"] for ref, i in left_out(env).items()}
    assert reasons == {box.messages[n]["id"]: "read_receipt" for n in range(3)}
    assert "read receipt" in env["understood"]["by_hand"]["read_receipt"]
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert [m["isRead"] for m in box.messages] == [False, False, False, True]


async def test_r2a_a_receipt_asked_for_after_the_plan_is_not_marked_read(box, plan_store):
    box.messages = [message(i, read=True) for i in range(2)]
    receipt = await tidied(box, plan_store, action="mark_unread")
    env = await plan_undo(box, plan_store, receipt)
    assert env["plan"]["says"] == ["Mark 2 messages read again"]
    del box.messages[0]["isReadReceiptRequested"]  # can no longer be told
    result = await carry(box, plan_store, env)
    by_ref = {i["ref"]: (i["status"], i["code"]) for i in result["items"]}
    assert by_ref == {
        box.messages[0]["id"]: ("failed", "read_receipt"),
        box.messages[1]["id"]: ("done", None),
    }
    assert [m["isRead"] for m in box.messages] == [False, True]


async def test_r2b_undo_moves_unread_receipt_mail_back_into_a_bin(box, plan_store):
    """A rescue out of Junk Email, undone: unread mail asking for a read receipt stays in
    the Inbox; mail already read goes back."""
    box.messages = [message(i, folder=JUNK) for i in range(3)] + [message(3, folder=JUNK)]
    for row in box.messages:
        row["isReadReceiptRequested"] = True
    receipt = await tidied(box, plan_store, action="move", folder="junkemail", to="inbox")
    assert {m["parentFolderId"] for m in box.messages} == {INBOX}
    box.messages[3]["isRead"] = True
    box.messages[3]["@odata.etag"] = box.etag()
    env = await plan_undo(box, plan_store, receipt)
    assert env["plan"]["says"] == [
        "Move 1 message back to «Junk Email»",
        "Left out: 3 asking for a read receipt",
    ]
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert [m["parentFolderId"] for m in box.messages] == [INBOX, INBOX, INBOX, JUNK]


async def test_r2b_undo_never_puts_unread_receipt_mail_back_in_deleted_items(box, plan_store):
    """The redo of a restore out of Deleted Items is a delete again: tidy's delete guard."""
    box.messages = [message(i) for i in range(2)]
    receipt = await tidied(box, plan_store, action="delete")
    restore = await plan_undo(box, plan_store, receipt)
    restored = await carry(box, plan_store, restore)
    assert {m["parentFolderId"] for m in box.messages} == {INBOX}
    box.messages[0]["isReadReceiptRequested"] = True
    redo = await plan_undo(box, plan_store, restored["receipt"])
    assert redo["plan"]["says"] == [
        "Move 1 message back to «Deleted Items»",
        "Left out: 1 asking for a read receipt",
    ]
    await carry(box, plan_store, redo)
    assert [m["parentFolderId"] for m in box.messages] == [INBOX, DELETED]


# ── R3: the size of a 100-item undo answer ────────────────────────────────

# As long as a real immutable message id, and then some (about 152 characters).
_ID_PART = "AAkALgAAAAAAHYQDEapmEc2byACqAC-EWg0AABZ8hCC5ZQBUSA0GdTZDPgAAAA"
LONG_ID = _ID_PART * 2 + "A" * 24 + "{:04d}=="


def _long_ids(box) -> None:
    for n, row in enumerate(box.messages):
        row["id"] = LONG_ID.format(n)
    assert len(box.messages[0]["id"]) == 154


async def test_r3_a_100_item_undo_answer_is_far_over_the_envelope_cap(box, plan_store):
    box.messages = [message(i) for i in range(100)]
    _long_ids(box)
    receipt = await tidied(box, plan_store)
    env = await plan_undo(box, plan_store, receipt)
    assert len(envelope.wire(env)) <= envelope.SIZE_CAP
    assert env["trimmed"] is False and env["partial"] is False
    assert "items" not in env["plan"] and "skipped" not in env["plan"]
    (numbered,) = [s for s in env["sections"] if s["name"] == "reversals"]
    assert [i["n"] for i in numbered["items"]] == list(range(1, 101))
    assert set(numbered["items"][0]) == {"n", "op", "ref"}
    plan = stored(plan_store, env)
    assert [i["n"] for i in numbered["items"]] == list(range(1, len(plan["items"]) + 1))
    assert [i["ref"] for i in numbered["items"]] == [i["id"] for i in plan["items"]]
    # Done, then asked again: all 100 are listed as left out, and still within the cap.
    await carry(box, plan_store, env)
    again = await plan_undo(box, plan_store, receipt)
    assert again["outcome"] == "nothing_to_do"
    assert len(envelope.wire(again)) <= envelope.SIZE_CAP
    assert again["trimmed"] is False
    assert len(left_out(again)) == 100
    assert set(next(iter(left_out(again).values()))) == {"ref", "op", "reason"}


async def test_r3_a_left_out_item_keeps_its_name_and_the_by_hand_line_is_given_once(
    box, plan_store
):
    _, done = await scheduled(box, plan_store)
    receipt = done["receipt"]
    (event,) = box.events.values()
    event["subject"] = "Moved by hand"
    event["@odata.etag"] = box.etag()
    env = await plan_undo(box, plan_store, receipt)
    item = left_out(env)[event["id"]]
    assert item == {
        "ref": event["id"],
        "op": "delete_event",
        "reason": "changed_since",
        "others_wrote": {"subject": "Moved by hand"},
    }
    assert set(env["understood"]["by_hand"]) == {"changed_since"}


# ── R4: an event's note comes back in its own format ──────────────────────

HTML = '<html><body><p>Join: <a href="https://example.com/j/1">link</a></p></body></html>'


async def test_r4_undo_of_a_changed_note_writes_text_and_says_as_it_was(box, plan_store):
    old = box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    box.events[old["id"]]["body"] = {"contentType": "html", "content": HTML}
    _, done = await scheduled(box, plan_store, key="bk:1", body="Bring the forms")
    # The update read the note in its own format, not as text.
    (op,) = receipts.expand(receipts.validate_receipt(done["receipt"], account=ACCOUNT))
    assert op["was"]["others_wrote"]["body"] == HTML and op["was"]["bodyType"] == "html"
    assert box.events[old["id"]]["body"] == {"contentType": "text", "content": "Bring the forms"}
    back = await plan_undo(box, plan_store, done["receipt"])
    assert back["plan"]["says"] == ["Put back your event «Dentist» as it was"]
    result = await carry(box, plan_store, back)
    assert result["outcome"] == "carried_out"
    assert box.events[old["id"]]["body"] == {"contentType": "html", "content": HTML}
    # The redo keeps the note it replaced, and its format.
    (redo,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert redo["was"]["others_wrote"]["body"] == "Bring the forms"
    assert redo["was"]["bodyType"] == "text"


async def test_r4_the_event_read_before_a_note_changes_asks_for_no_text_rendering(box, plan_store):
    box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    env = await plan_schedule(box, plan_store, key="bk:1", body="Bring the forms")
    box.graph.seen.clear()
    await carry(box, plan_store, env)
    reads = [s for s in box.graph.operations if s.method == "GET" and "/me/events/" in s.path]
    assert reads and all("body-content-type" not in s.headers.get("prefer", "") for s in reads)


def test_r4_a_note_format_needs_a_note_and_is_text_or_html():
    when = {"utc": "2026-12-04T17:00:00Z", "local": "2026-12-04T09:00:00", "zone": ZONE}
    receipts.updated(
        "event",
        "AAMkEvent001",
        was={"start": when, "others_wrote": {"body": HTML}, "bodyType": "html"},
        etag_after='W/"CQAAABYAAA0001"',
    )
    for was in (
        {"start": when, "bodyType": "html"},  # a format with no note
        {"others_wrote": {"body": HTML}, "bodyType": "rtf"},
    ):
        with pytest.raises(ValueError):
            receipts.updated("event", "AAMkEvent001", was=was, etag_after='W/"CQAAABYAAA0001"')


# ── Nit 7: an event read without its attendees ────────────────────────────


@pytest.mark.parametrize("attendees", ["missing", None, "sam@example.com", {"a": 1}])
async def test_r9_an_event_read_without_its_attendees_field_counts_as_nobody(
    box, plan_store, attendees
):
    """At plan time it is left out as an event that would email someone; at carry-out
    it refuses the whole plan. Nothing is deleted."""
    _, done = await scheduled(box, plan_store)
    (event,) = box.events.values()

    def unreadable():
        if attendees == "missing":
            del event["attendees"]
        else:
            event["attendees"] = attendees

    unreadable()
    env = await plan_undo(box, plan_store, done["receipt"])
    assert env["outcome"] == "nothing_to_do"
    assert left_out(env)[event["id"]]["reason"] == "would_notify"
    event["attendees"] = []
    env = await plan_undo(box, plan_store, done["receipt"])
    assert env["outcome"] == "planned"
    unreadable()
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert box.events and writes(box) == []


async def test_r9_a_keyed_event_read_without_its_attendees_is_never_changed(box, plan_store):
    old = box.event(1, subject="Old", start=24 * 60, key="bk:9")
    del box.events[old["id"]]["attendees"]
    with pytest.raises(ValueError, match="attendees"):
        await plan_schedule(box, plan_store, key="bk:9")
    box.events[old["id"]]["attendees"] = []
    env = await plan_schedule(box, plan_store, key="bk:9")
    assert env["outcome"] == "planned"
    box.events[old["id"]]["attendees"] = None
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert [w for w in box.writes if w.method == "PATCH"] == []


# ── Nit 8: what lands on the calendar is what the summary showed ──────────

UNSHOWABLE = [
    "Pay \u202egnitirw\u202c rent",  # a bidi override
    "Pay\u200b rent",  # a zero-width space (format)
    "Pay \ue000 rent",  # private use
    "Pay \u2800 rent",  # an invisible braille blank
    "Lunch «with» Sam",  # the slot's own brackets
    "Pay >> rent",  # a run of angle brackets the slot shrinks
]


@pytest.mark.parametrize("text", UNSHOWABLE)
async def test_r7_a_title_with_bidi_controls_is_written_as_sent(box, plan_store, text):
    with pytest.raises(ValueError, match="title"):
        await plan_schedule(box, plan_store, title=text)
    with pytest.raises(ValueError, match="place"):
        await plan_schedule(box, plan_store, place=text)
    assert box.graph.seen == [] and len(plan_store) == 0


async def test_r7_a_title_is_written_exactly_as_the_summary_shows_it(box, plan_store):
    """Canonical forms are taken as the summary shows them: NFC, and runs of spaces as
    one. A right-to-left title is fine: it holds nothing the slot takes out."""
    title = "Café  with   Sam"
    env = await plan_schedule(box, plan_store, title=title, place="פגישה עם דנה")
    assert env["plan"]["says"][0] == "Add «Café with Sam» to your calendar"
    await carry(box, plan_store, env)
    (event,) = box.events.values()
    assert event["subject"] == "Café with Sam"
    assert unicodedata.is_normalized("NFC", event["subject"])
    assert event["location"] == {"displayName": "פגישה עם דנה"}


# ── Nit 9: what the schedule summary shows ────────────────────────────────


async def test_r6_the_note_line_shows_a_sliver_of_what_is_written(box, plan_store):
    note = "Bring the forms. " + "x" * 200 + " AND THE DOOR CODE IS 4411"
    env = await plan_schedule(box, plan_store, body=note)
    (line,) = [s for s in env["plan"]["says"] if s.startswith("Note")]
    assert line.startswith(f"Note ({len(note):,} characters): «Bring the forms")
    assert display_width(line) <= PROMPT_WIDTH
    short = await plan_schedule(box, plan_store, body="Bring the card")
    assert "Note: «Bring the card»" in short["plan"]["says"]


async def test_r6_a_changed_note_says_it_replaces_the_old_one(box, plan_store):
    box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    env = await plan_schedule(box, plan_store, key="bk:1", body="Bring the forms")
    assert "New note: «Bring the forms»" in env["plan"]["says"]


async def test_r9_a_change_to_busy_says_what_it_was(box, plan_store):
    box.event(1, subject="Dentist", start=24 * 60 + 6 * 60, key="bk:1", show_as="free")
    env = await plan_schedule(box, plan_store, key="bk:1", show_as="busy")
    assert env["plan"]["says"] == [
        "Change the event «Dentist»",
        "On Fri 4 Dec 2026, 15:00 to 16:00 (America/Los_Angeles)",
        "Show as busy (was free)",
    ]
    # Not given, show_as stays as the event has it, and nothing is said.
    same = await plan_schedule(box, plan_store, key="bk:1", title="Dentist 2")
    assert same["plan"]["says"][-1] == "Show as free"
    assert not any("(was" in line for line in same["plan"]["says"])


def _crowd(box, n: int = schedule.CONFLICTS_MAX) -> None:
    for k in range(n):
        box.event(100 + k, subject=f"Busy {k}", start=24 * 60 + 6 * 60 + 5, minutes=30, cal=KIDS)


@pytest.mark.parametrize(
    ("was", "now"), list(product((*schedule.SHOW_AS, "unknown"), schedule.SHOW_AS))
)
async def test_r9_every_line_fits_and_a_plan_that_can_be_done_fits_eight(box, plan_store, was, now):
    """The longest plan that can be carried out: another calendar, a long zone, a rename,
    a new time, a free/busy change and 10 overlaps. With a place and a note too it needed
    10 lines, which Claude Code 2.1.346's prompt can't show at 80x24: refused, never cut
    (``test_intent_eight_lines.py``), and the refusal says to leave them out."""
    _crowd(box)
    box.event(1, subject="ת" * 80, start=24 * 60, key="bk:1", cal=KIDS, show_as=was)
    zone = "America/Argentina/ComodRivadavia"
    common = {
        "config": Config(timezone=zone),
        "title": "פגישה עם דנה 2" * 6,
        "start": "2026-12-04T15:00",
        "end": "2026-12-05T10:00",
        "show_as": now,
        "key": "bk:1",
        "calendar": "Kids",
    }
    with pytest.raises(ValueError, match="leave out the place, the note or show_as"):
        await plan_schedule(box, plan_store, place="ת" * 90, body="x" * 900, **common)
    env = await plan_schedule(box, plan_store, **common)
    assert env["outcome"] == "planned"
    lines = env["plan"]["says"]
    assert len(lines) <= SAYS_MAX_LINES
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines), lines
    if was != now:
        words = {"oof": "out of office", "workingElsewhere": "working elsewhere"}
        assert any(f"(was {words.get(was, was)})" in line for line in lines), lines


async def test_r9_a_plan_with_people_too_long_to_show_is_refused_not_cut(box, plan_store):
    """A plan that fills the 8 lines without people needs more with one: refused, never
    cut, and told to add the people as a plan of their own."""
    _crowd(box)
    box.event(1, subject="Old", start=24 * 60, key="bk:1", cal=KIDS, show_as="oof")
    common = {
        "config": Config(timezone="America/Argentina/ComodRivadavia"),
        "title": "New",
        "start": "2026-12-04T15:00",
        "end": "2026-12-05T10:00",
        "show_as": "workingElsewhere",
        "key": "bk:1",
        "calendar": "Kids",
    }
    env = await plan_schedule(box, plan_store, **common)
    assert env["outcome"] == "planned" and len(env["plan"]["says"]) == SAYS_MAX_LINES
    with pytest.raises(ValueError) as refused:
        await plan_schedule(box, plan_store, people=["sam@example.com"], **common)
    assert str(refused.value) == schedule.CHANGE_THEN_INVITE
    assert len(plan_store) == 1


# ── The left-out lines never drop a reason ────────────────────────────────


def test_every_left_out_reason_gets_a_line_or_the_plan_is_refused():
    counts = {reason: 100 for reason in undo._LEFT_WORDS}
    lines = undo._left_lines(counts)
    shown = " ".join(lines)
    for reason in counts:
        assert undo._LEFT_WORDS[reason].format(n=100) in shown, reason
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines)


# ══ Round 2: the re-check of 4e80555 (N1 to N8) ══════════════════════════

# Ids as long as Outlook's (N1): a message id runs to about 152 characters and a folder
# id to about 120. The fakes' own are a dozen, which hid the plan's size.
OUTLOOK_FOLDER = "AQMkADAwATM0MDAAMS1iNjY3LTQ3ZjEtMDACLTAwCgAuAAAD" + "F" * 72
OUTLOOK_ARCHIVE = "AQMkADAwATM0MDAAMS1iNjY3LTQ3ZjEtMDACLTAwCgAuAAAD" + "A" * 72


def _outlook_sized(box, n: int, name: str = "Receipts") -> str:
    """``n`` messages in a folder under Inbox, every id as long as Outlook's; the path."""
    assert len(OUTLOOK_FOLDER) == len(OUTLOOK_ARCHIVE) == 120
    del box.folders[RECEIPTS]  # the fixture's own Inbox/Receipts, with a short id
    box.folders[OUTLOOK_FOLDER] = {
        "id": OUTLOOK_FOLDER,
        "displayName": name,
        "parentFolderId": INBOX,
    }
    box.folders[OUTLOOK_ARCHIVE] = {**box.folders.pop(ARCHIVE), "id": OUTLOOK_ARCHIVE}
    box.WELL_KNOWN = {**box.WELL_KNOWN, "archive": OUTLOOK_ARCHIVE}
    box.messages = [message(i, folder=OUTLOOK_FOLDER) for i in range(n)]
    for k, row in enumerate(box.messages):
        row["id"] = f"AAMkADAwATM0MDAAMS1iNjY3{k:03d}" + "x" * 125
        assert len(row["id"]) == 152
    return f"Inbox/{name}"


@pytest.mark.parametrize("name", ["Receipts", "Receipts " + "r" * 240])
async def test_n1_a_100_message_tidy_can_be_undone_with_outlooks_id_lengths(box, plan_store, name):
    """N1: at 4e80555 each move held its folder five times, and a 100-message undo
    was over the store's 64 KiB, with "ask for fewer" the only advice."""
    path = _outlook_sized(box, 100, name)
    receipt = await tidied(box, plan_store, folder=path)
    env = await plan_undo(box, plan_store, receipt)
    assert env["outcome"] == "planned" and env["plan_id"] is not None
    assert len(plan_store._entries[env["plan_id"]].blob) <= plans.PLAN_MAX_BYTES
    assert env["plan"]["says"][0].startswith("Move 100 messages back to «Inbox/")
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert {m["parentFolderId"] for m in box.messages} == {OUTLOOK_FOLDER}


async def test_n1_each_folder_is_stored_once_per_plan(box, plan_store):
    _outlook_sized(box, 3)
    receipt = await tidied(box, plan_store, folder="Inbox/Receipts")
    env = await plan_undo(box, plan_store, receipt)
    plan = stored(plan_store, env)
    assert plan["folders"] == [
        {
            "to_folder": OUTLOOK_FOLDER,
            "folder_id": OUTLOOK_FOLDER,
            "folder_path": "Inbox/Receipts",
            "well_known": None,
            "within": None,
        }
    ]
    for item in plan["items"]:
        assert item["to_folder"] == OUTLOOK_FOLDER
        assert item["expect"] == {"folder": OUTLOOK_ARCHIVE}
        assert "folder" not in item and "from_folder" not in item
    # Three moves' `to_folder`, and the folder's entry: nothing else repeats it.
    assert plan_store._entries[env["plan_id"]].blob.count(OUTLOOK_FOLDER.encode()) == 5
    assert "folders" not in env["plan"]  # the answer leaves it out, as it does the items


async def test_n1_the_plans_folders_are_exactly_those_its_moves_go_back_to(box, plan_store):
    box.messages = [message(i, folder=RECEIPTS) for i in range(2)]
    receipt = await tidied(box, plan_store, folder="Inbox/Receipts")
    env = await plan_undo(box, plan_store, receipt)
    plan = stored(plan_store, env)
    undo.check(plan)
    entry = plan["folders"][0]
    changes = [
        lambda p: p["folders"].clear(),  # a move with no folder
        lambda p: p["folders"].append(dict(entry)),  # the same folder twice
        lambda p: p["folders"].append({**entry, "to_folder": INBOX, "folder_id": INBOX}),
        lambda p: p["folders"][0].update(within="deleteditems"),
        lambda p: p["folders"][0].update(well_known="outbox"),
        lambda p: p["folders"][0].update(folder_id=INBOX),
        lambda p: p["folders"][0].pop("within"),
        lambda p: p["items"][0].update(from_folder=ARCHIVE),  # the duplicate is gone
        lambda p: p["items"][0].update(folder=dict(entry)),
    ]
    for n, change in enumerate(changes):
        bad = json.loads(json.dumps(plan))
        change(bad)
        with pytest.raises(ValueError):
            undo.check(bad)
            pytest.fail(f"change {n} was not refused")


async def test_n1_an_undo_too_large_to_hold_says_to_reverse_it_by_hand(
    box, plan_store, monkeypatch
):
    """Undo takes a receipt, so "ask for fewer items" can't be done: the refusal says
    what can."""
    box.messages = [message(i, folder=RECEIPTS) for i in range(20)]
    receipt = await tidied(box, plan_store, folder="Inbox/Receipts")
    held = len(plan_store)
    monkeypatch.setattr(plans, "PLAN_MAX_BYTES", 3_000)
    with pytest.raises(ValueError) as refused:
        await plan_undo(box, plan_store, receipt)
    text = str(refused.value)
    assert "by hand" in text and "fewer" not in text
    assert len(plan_store) == held and writes(box) == []


# N2: emoji in a title or place.
EMOJI_TITLES = [
    "✈\ufe0f Flight to SFO",  # a variation selector
    "Anniversary ❤\ufe0f",
    "1\ufe0f\u20e3 on 1",  # a keycap
    "\U0001f468\u200d\U0001f469\u200d\U0001f467 Family dinner",  # joiners
    "\U0001f3f3\ufe0f\u200d\U0001f308 Pride brunch",  # a selector, then a joiner
    "\U0001f469\U0001f3fd\u200d\U0001f4bb Code review",  # a skin tone, then a joiner
    "\U0001f1fa\U0001f1f8 Independence Day",  # a flag
    "#\ufe0f\u20e3 Hash night",
]


@pytest.mark.parametrize("title", EMOJI_TITLES)
async def test_n2_a_title_or_place_with_emoji_is_written_as_shown(box, plan_store, title):
    env = await plan_schedule(box, plan_store, title=title, place=title)
    lines = env["plan"]["says"]
    assert lines[0] == f"Add «{title}» to your calendar"
    assert f"Where: «{title}»" in lines
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines)
    await carry(box, plan_store, env)
    (event,) = box.events.values()
    assert event["subject"] == title and event["location"] == {"displayName": title}


@pytest.mark.parametrize(
    ("text", "named"),
    [
        ("Den\u200dtist", ["U+200D"]),  # a joiner between letters
        ("\u200d✈ Flight", ["U+200D"]),  # a joiner with nothing before it
        ("✈\u200d Flight", ["U+200D"]),  # a joiner with no emoji after it
        ("✈\u200d\u200d✈ Flight", ["U+200D"]),  # two joiners
        ("Dentist\ufe0f", ["U+FE0F"]),  # a selector after a letter
        ("✈\ufe0f\ufe0f Flight", ["U+FE0F"]),  # two selectors
        ("1\ufe0f on 1", ["U+FE0F"]),  # a keycap without its mark
        ("✈\U000e0100 Flight", ["U+E0100"]),  # a selector that isn't an emoji's
        ("Pay \u202egnitirw\u202c rent", ["U+202E", "U+202C"]),
        ("Pay\u200b rent", ["U+200B"]),
    ],
)
async def test_n2_a_stray_joiner_or_selector_is_refused_and_named(box, plan_store, text, named):
    for what in ("title", "place"):
        with pytest.raises(ValueError, match=what) as refused:
            await plan_schedule(box, plan_store, **{what: text})
        for code in named:
            assert code in str(refused.value)
    assert box.graph.seen == [] and len(plan_store) == 0


async def test_n2_moving_an_event_whose_title_has_an_emoji_keeps_its_title(box, plan_store):
    """The reviewer's scenario: the agent moves "✈\ufe0f Flight to SFO" and passes its title
    back. It plans, says no rename, and the PATCH leaves the subject alone."""
    title = EMOJI_TITLES[0]
    old = box.event(1, subject=title, start=24 * 60, key="flight-1")
    env = await plan_schedule(
        box, plan_store, key="flight-1", title=title, start="2026-12-04T17:00"
    )
    assert env["plan"]["says"][0] == f"Change the event «{title}»"
    assert not any(line.startswith("Rename") for line in env["plan"]["says"])
    await carry(box, plan_store, env)
    (patch,) = [w for w in box.writes if w.method == "PATCH"]
    assert "subject" not in patch.body
    assert box.events[old["id"]]["subject"] == title


@pytest.mark.parametrize("given", ["Dentist", "Dentist\u200b"])
async def test_n2_a_title_equal_to_the_subject_once_cleaned_is_no_rename(box, plan_store, given):
    old = box.event(1, subject="Dentist\u200b", start=24 * 60, key="bk:1")
    env = await plan_schedule(box, plan_store, key="bk:1", title=given, show_as="free")
    assert env["outcome"] == "planned"
    assert not any(line.startswith("Rename") for line in env["plan"]["says"])
    result = await carry(box, plan_store, env)
    (patch,) = [w for w in box.writes if w.method == "PATCH"]
    assert "subject" not in patch.body
    assert box.events[old["id"]]["subject"] == "Dentist\u200b"
    # Nothing to put back: the receipt records only what the PATCH changed.
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert "subject" not in (op["was"].get("others_wrote") or {})


async def test_n2_a_new_title_the_summary_cant_show_is_refused_on_a_change_too(box, plan_store):
    box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    with pytest.raises(ValueError, match=r"U\+200B"):
        await plan_schedule(box, plan_store, key="bk:1", title="Orthodontist\u200b")
    with pytest.raises(ValueError, match=r"U\+200B"):
        await plan_schedule(box, plan_store, key="bk:2", title="Dentist\u200b")
    assert len(plan_store) == 0 and writes(box) == []


def test_n2_the_slot_keeps_an_emoji_sequence_and_nothing_more():
    for text in EMOJI_TITLES:
        assert says.cleaned(text) == text
        line = says.slot_line("Add ", text, " to your calendar", width=PROMPT_WIDTH)
        assert says.check_says([line]) == [line]
    assert says.cleaned("Den\u200dtist") == "Dentist"
    assert says.cleaned("✈\ufe0f\ufe0f") == "✈\ufe0f"
    assert says.cleaned("✈\u200d\u2800 x") == "✈ x"  # a blank isn't an emoji
    with pytest.raises(ValueError):
        says.check_says(["Add «Den\u200dtist»"])
    with pytest.raises(ValueError):
        says.check_says(["Add «Dentist\ufe0f»"])


@pytest.mark.parametrize(
    ("text", "least"),
    [
        ("✈\ufe0f", 2),
        ("❤\ufe0f", 2),
        ("1\ufe0f\u20e3", 2),
        ("\U0001f468\u200d\U0001f469\u200d\U0001f467", 6),  # three emoji if not joined
        ("\U0001f469\U0001f3fd\u200d\U0001f4bb", 6),
        ("\U0001f1fa\U0001f1f8", 4),  # two letters if not a flag
    ],
)
def test_n2_an_emoji_is_never_measured_narrower_than_a_terminal_may_draw_it(text, least):
    assert display_width(text) >= least


def test_n2_a_cut_never_splits_an_emoji_sequence():
    family = "\U0001f468\u200d\U0001f469\u200d\U0001f467"
    for text in (family * 20, "x" + "1\ufe0f\u20e3" * 30, "✈\ufe0f" * 40, "a" + family * 9):
        for width in range(6 + says.SLOT_MIN_WIDTH, says.SAYS_MAX_WIDTH + 1):
            line = says.slot_line("Add ", text, width=width)
            says.check_says([line])
            assert display_width(line) <= width


def test_n2_no_random_emoji_sequence_breaks_the_line_rules():
    rng = random.Random(299)
    parts = [
        *"\u200d\ufe0f\ufe0e\u20e3✈❤\u2800\u200b\u202e«1#a ",
        "\U0001f468",
        "\U0001f3fd",
        "\U0001f1fa",
        "\U000e0100",
        "\u0301",
    ]
    for _ in range(5_000):
        text = "".join(rng.choice(parts) for _ in range(rng.randint(0, 60)))
        shown = says.cleaned(text)
        assert says.cleaned(shown) == shown
        line = says.slot_line("Add ", text, " to your calendar", width=PROMPT_WIDTH)
        says.check_says([line])
        assert display_width(line) <= PROMPT_WIDTH


# N3: a note the receipt couldn't keep is refused when planning.


async def test_n3_a_note_too_long_for_a_receipt_is_refused_when_planning(box, plan_store):
    old = box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    old["body"] = {"contentType": "html", "content": "<p>" + "x" * 20_001 + "</p>"}
    with pytest.raises(ValueError, match="note") as refused:
        await plan_schedule(box, plan_store, key="bk:1", body="Bring the forms")
    assert "20,000" in str(refused.value)
    assert len(plan_store) == 0 and writes(box) == []
    # The keyed event is read with its note when one is given, so the check sees it.
    (read,) = [s for s in box.graph.operations if "EventKey" in s.params.get("$filter", "")]
    assert "body" in read.params["$select"].split(",")
    old["body"]["content"] = "<p>" + "x" * 19_000 + "</p>"
    env = await plan_schedule(box, plan_store, key="bk:1", body="Bring the forms")
    assert (await carry(box, plan_store, env))["outcome"] == "carried_out"


async def test_n3_without_a_note_the_keyed_event_is_read_without_its_note(box, plan_store):
    box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    await plan_schedule(box, plan_store, key="bk:1", show_as="free")
    (read,) = [s for s in box.graph.operations if "EventKey" in s.params.get("$filter", "")]
    assert "body" not in read.params["$select"].split(",")


async def test_n3_a_note_within_the_cap_but_too_big_for_a_receipt_is_refused_too(box, plan_store):
    """17,000 four-byte characters pass the 20,000-character cap, but no receipt of
    64 KiB can hold them: refused when planning, never after the PATCH."""
    old = box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    old["body"] = {"contentType": "text", "content": "\U0001f600" * 17_000}
    with pytest.raises(ValueError, match="undo receipt"):
        await plan_schedule(box, plan_store, key="bk:1", body="Bring the forms")
    assert len(plan_store) == 0 and writes(box) == []


def test_n3_an_op_no_receipt_could_hold_is_refused_before_its_write():
    etag = 'W/"CQAAABYAAA0001"'
    fits = {"others_wrote": {"body": "x" * 20_000}, "bodyType": "text"}
    assert receipts.build_receipts(
        from_tool=CARRY_OUT,
        run=plans.new_plan_id(),
        made=NOW,
        account=ACCOUNT,
        id_family="immutable",
        ops=[receipts.updated("event", "AAMkEvent001", was=fits, etag_after=etag)],
    )
    too_big = {"others_wrote": {"body": "\U0001f600" * 17_000}, "bodyType": "text"}
    with pytest.raises(ValueError, match="whole receipt"):
        receipts.updated("event", "AAMkEvent001", was=too_big, etag_after=etag)


# N4: the note's length whenever what is shown isn't what is written.


@pytest.mark.parametrize(
    ("note", "line"),
    [
        ("ok" + "\u200b" * 500, "Note (502 characters): «ok»"),
        ("Bring\nthe forms", "Note (15 characters): «Bring the forms»"),
        ("Bring  the forms", "Note (16 characters): «Bring the forms»"),
        ("Bring the forms", "Note: «Bring the forms»"),
        ("✈\ufe0f Bring the forms", "Note: «✈\ufe0f Bring the forms»"),
    ],
)
async def test_n4_a_note_the_slot_changes_gives_its_length(box, plan_store, note, line):
    env = await plan_schedule(box, plan_store, body=note)
    assert line in env["plan"]["says"]


# N5: what the schedule summary didn't say.


@pytest.mark.parametrize("was", ["unknown", "notListed"])
async def test_n5_busy_from_a_free_busy_graph_gave_as_unknown_says_so(box, plan_store, was):
    row = box.event(1, subject="Dentist", start=24 * 60 + 6 * 60, key="bk:1")
    row["showAs"] = was
    env = await plan_schedule(box, plan_store, key="bk:1")
    assert env["plan"]["says"] == [
        "Change the event «Dentist»",
        "On Fri 4 Dec 2026, 15:00 to 16:00 (America/Los_Angeles)",
        "Show as busy (was unknown)",
    ]


async def test_n5_a_cut_title_or_place_gives_its_length(box, plan_store):
    title, place = "Dentist " + "x" * 200, "Room " + "y" * 150
    env = await plan_schedule(box, plan_store, title=title, place=place)
    lines = env["plan"]["says"]
    assert lines[0].startswith(f"Add ({len(title)} characters) «Dentist x")
    assert lines[0].endswith("…» to your calendar")
    assert any(s.startswith(f"Where ({len(place)} characters): «Room y") for s in lines)
    assert all(display_width(s) <= PROMPT_WIDTH for s in lines)
    short = await plan_schedule(box, plan_store, title="Dentist", place="Room 4")
    assert short["plan"]["says"][0] == "Add «Dentist» to your calendar"
    assert "Where: «Room 4»" in short["plan"]["says"]
    box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    renamed = await plan_schedule(box, plan_store, key="bk:1", title=title)
    assert any(
        s.startswith(f"Rename it ({len(title)} characters) «Dentist x")
        for s in renamed["plan"]["says"]
    )
    for calendar, line, label in (("Kids", 0, "Add"), ("Team", 1, "Title")):
        other = await plan_schedule(box, plan_store, title=title, calendar=calendar)
        shown = other["plan"]["says"][line]
        assert shown.startswith(f"{label} ({len(title)} characters)") and "«Dentist" in shown
        assert display_width(shown) <= PROMPT_WIDTH


# N8: a folder read that fails at carry-out fails only its moves.


@pytest.mark.parametrize("status", [403, 500])
async def test_n8_a_folder_read_that_fails_at_carry_out_fails_only_its_moves(
    box, plan_store, status
):
    other = "other-id"
    box.folders[other] = {"id": other, "displayName": "Other", "parentFolderId": ROOT}
    one, two, read = message(1, folder=ARCHIVE), message(2, folder=ARCHIVE), message(3, read=True)
    box.messages = [one, two, read]
    receipt = sealed(
        [
            receipts.moved(one["id"], RECEIPTS, ARCHIVE),
            receipts.moved(two["id"], other, ARCHIVE),
            receipts.read_state(read["id"], was=False, now=True),
        ]
    )
    env = await plan_undo(box, plan_store, receipt)
    assert env["outcome"] == "planned"
    real = box._folder

    def failing(seen, match):
        if match.group(1) == INBOX:  # the folder above Receipts
            return status, {"error": {"code": "Boom", "message": "x"}}
        return real(seen, match)

    box.graph.on(r"/me/mailFolders/([^/]+)", failing)
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "partly_carried_out"
    by_ref = {i["ref"]: (i["status"], i["code"]) for i in result["items"]}
    assert by_ref == {
        one["id"]: ("failed", "folder_unusable"),
        two["id"]: ("done", None),
        read["id"]: ("done", None),
    }
    assert (one["parentFolderId"], two["parentFolderId"]) == (ARCHIVE, other)
    assert read["isRead"] is False


# ══ Round 3: the re-check of 0df5bf1 (F1 to F5) ══════════════════════════

ZWJ, VS16, TONE, GRIN = "\u200d", "\ufe0f", "\U0001f3fd", "\U0001f600"
# The widest emoji the bounds allow: four people with skin tones, three joiners (19 columns).
FAMILY_TONED = ZWJ.join(
    p + "\U0001f3fb" for p in ("\U0001f468", "\U0001f469", "\U0001f467", "\U0001f466")
)


def _circled(words: str) -> str:
    """Words in circled capital letters (U+24B6 on), each joined to the next by U+200D:
    the reviewer's title that the summary showed nothing of."""
    return ZWJ.join(chr(0x24B6 + ord(c) - ord("A")) for c in words.upper() if c.isalpha())


def _slots(lines: list[str]) -> list[str]:
    return [line[line.index("«") + 1 : line.index("»")] for line in lines if "«" in line]


# F1: a title or place is never approved with nothing of it shown.
SHOWN_NOTHING_OF = [
    (_circled("wire five thousand to bob today"), "U+200D"),  # letters, not emoji
    ("X" + TONE * 30, "U+1F3FD"),  # a skin tone only right after an emoji, once
    (ZWJ.join([GRIN] * 85), "U+200D"),  # at most three joiners in one emoji
]


@pytest.mark.parametrize(("text", "named"), SHOWN_NOTHING_OF)
async def test_f1_a_title_or_place_the_summary_would_show_nothing_of_is_refused(
    box, plan_store, text, named
):
    for what in ("title", "place"):
        with pytest.raises(ValueError, match=what) as refused:
            await plan_schedule(box, plan_store, **{what: text})
        assert named in str(refused.value)
    assert box.graph.seen == [] and len(plan_store) == 0


async def test_f1_every_planned_title_or_place_shows_how_it_starts(box, plan_store):
    """Property: whatever title or place is planned, its «…» slot shows at least its first
    character, never "«…»" alone. Random titles of emoji (whole, and now and then a loose
    part), circled letters and plain text, on your calendar, on someone else's, and on
    another of yours, whose slot is narrower than the widest emoji (19) when the line
    gives the title's length too."""
    rng = random.Random(303)
    whole = [
        *(GRIN, GRIN + TONE, "✈" + VS16, "❤", "1\ufe0f\u20e3", "#", "x", "y", " ", "会"),
        *("\U0001f1fa\U0001f1f8", "\u24b6", "\u24c2" + VS16, "\U0001f469" + ZWJ + "\U0001f4bb"),
        FAMILY_TONED,
    ]
    loose = [ZWJ, VS16, TONE, "\u20e3"]
    cases = [text for text, _ in SHOWN_NOTHING_OF]
    cases += [FAMILY_TONED * n for n in (1, 3, 13)] + ["x" * 40 + FAMILY_TONED * 5]
    for _ in range(300):
        size = rng.randint(1, 24)
        cases.append(
            "".join(rng.choice(loose if rng.random() < 0.04 else whole) for _ in range(size))
        )
    planned = 0
    for n, text in enumerate(cases):
        calendar = (None, "Kids", "Team")[n % 3]
        try:
            env = await plan_schedule(box, plan_store, title=text, place=text, calendar=calendar)
        except ValueError:
            continue
        planned += 1
        written = " ".join(text.split())
        lines = env["plan"]["says"]
        assert len(lines) <= SAYS_MAX_LINES
        assert env["outcome"] == "planned"
        assert all(display_width(line) <= PROMPT_WIDTH for line in lines)
        slots = _slots(lines)
        for shown in (slots[0], slots[-1]):  # the title's, the place's
            start = shown.removesuffix("…")
            assert start and written.startswith(start), (text, shown)
    assert planned >= 150
    # The widest emoji on the narrowest template is cut inside, from its start.
    env = await plan_schedule(box, plan_store, title=FAMILY_TONED * 2, calendar="Kids")
    assert _slots(env["plan"]["says"])[0].startswith("\U0001f468\U0001f3fb")


def test_f1_an_emoji_wider_than_the_slot_is_cut_inside_and_shows_how_it_starts():
    for text in (FAMILY_TONED, FAMILY_TONED * 3, "1\ufe0f\u20e3" + FAMILY_TONED):
        for width in range(says.SLOT_MIN_WIDTH, 30):
            shown = says.slot(text, width)
            start = shown.removesuffix("…")
            assert start and text.startswith(start), (width, shown)
            assert display_width(shown) <= width
            line = says.slot_line("Add ", text, width=width + 6)
            assert says.check_says([line]) == [line]


def test_f1_an_emoji_sequence_is_bounded():
    family = ZWJ.join(["\U0001f468", "\U0001f469", "\U0001f467", "\U0001f466"])
    assert says.cleaned(family) == family  # three joiners: the longest emoji there is
    five = ZWJ.join([GRIN] * 5)
    assert says.cleaned(five) == ZWJ.join([GRIN] * 4) + GRIN  # a fourth isn't kept
    assert says.cleaned(FAMILY_TONED) == FAMILY_TONED
    assert says.cleaned("X" + TONE) == "X"  # a skin tone only right after an emoji
    assert says.cleaned(GRIN + TONE + TONE) == GRIN + TONE  # and once
    assert says.cleaned("✈" + VS16 + TONE) == "✈" + VS16
    assert says.cleaned(TONE + " x") == "x"
    assert says.unshowable("X" + TONE) == ["U+1F3FD EMOJI MODIFIER FITZPATRICK TYPE-4"]
    assert says.unshowable(five) == ["U+200D ZERO WIDTH JOINER"]
    for line in (f"Add «X{TONE}»", f"Add «{five}»", f"Add «{GRIN}{TONE}{TONE}»"):
        with pytest.raises(ValueError):
            says.check_says([line])


# F2: only a real emoji takes a joiner, a selector, a keycap mark or a skin tone.


@pytest.mark.parametrize(
    ("text", "kept"),
    [
        ("\u24b6\u200d\u24b7", "\u24b6\u24b7"),  # circled letters aren't emoji
        ("\u24b6\ufe0f", "\u24b6"),
        ("\ufffc\u200d\ufffc", "\ufffc\ufffc"),  # drawn as nothing
        ("\U0001d159\u200d\U0001d159", "\U0001d159\U0001d159"),
        ("\U0001f1fa\u200d\U0001f1f8", "\U0001f1fa\U0001f1f8"),  # a joiner splits a flag
        ("\u2500\ufe0f", "\u2500"),  # box drawing
        ("1\ufe0f\u20e3\u20e3", "1\ufe0f\u20e3"),  # a second keycap mark
        ("A\u20e3", "A"),  # a keycap mark on a letter
        ("X\U0001f3fd\u200d✈", "X✈"),  # a joiner after a skin tone on a letter
    ],
)
def test_f2_only_a_real_emoji_takes_a_joiner_selector_or_keycap(text, kept):
    assert says.cleaned(text) == kept


@pytest.mark.parametrize(
    "text", ["\u24c2\ufe0f", "\u00a9\ufe0f", "\u2122\ufe0f", "\u203c\ufe0f", "1\u20e3"]
)
def test_f2_the_emoji_among_the_symbols_keep_theirs(text):
    assert says.cleaned(text) == text


async def test_f2_a_joiner_between_circled_letters_is_refused_and_named(box, plan_store):
    with pytest.raises(ValueError, match=r"U\+200D") as refused:
        await plan_schedule(box, plan_store, title="\u24b6\u200d\u24b7 lunch")
    assert "emoji" in str(refused.value)
    assert box.graph.seen == [] and len(plan_store) == 0


# F3: a code point this server's Unicode table doesn't know yet.


def _unknown_to_this_python() -> str | None:
    """A code point in or near the emoji blocks that this Python's Unicode table doesn't
    know (CI's 3.10 has Unicode 13.0, 3.13 has 15.1), or None once every one is known."""
    for code in (0x1FAE9, 0x1FAFF, 0x1FBFF, 0x1FFFD):
        if unicodedata.category(chr(code)) == "Cn":
            return chr(code)
    return None


async def test_f3_an_emoji_newer_than_the_servers_unicode_table_is_refused_saying_why(
    box, plan_store
):
    char = _unknown_to_this_python()
    if char is None:
        pytest.skip(f"Unicode {unicodedata.unidata_version} knows every candidate")
    for what in ("title", "place"):
        with pytest.raises(ValueError, match=what) as refused:
            await plan_schedule(box, plan_store, **{what: f"{char} Nap"})
        text = str(refused.value)
        assert f"doesn't know U+{ord(char):04X} yet" in text
        assert f"Unicode {unicodedata.unidata_version}" in text
    assert box.graph.seen == [] and len(plan_store) == 0


async def test_f3_a_known_character_gets_no_unicode_line(box, plan_store):
    with pytest.raises(ValueError) as refused:
        await plan_schedule(box, plan_store, title="Pay\u200b rent")
    assert "Unicode table" not in str(refused.value)


# F4: a title taken as the event's own says so.

TITLE_KEPT = "isn't renamed"


@pytest.mark.parametrize("subject", ["Den\u200dtist", "«Dentist»"])
async def test_f4_a_title_taken_as_the_events_own_says_so(box, plan_store, subject):
    box.event(1, subject=subject, start=24 * 60, key="bk:1")
    moved = await plan_schedule(
        box, plan_store, key="bk:1", title="Dentist", start="2026-12-04T17:00"
    )
    assert moved["outcome"] == "planned"
    assert not any(line.startswith("Rename") for line in moved["plan"]["says"])
    assert TITLE_KEPT in moved["understood"]["title"]
    same = await plan_schedule(
        box, plan_store, key="bk:1", title="Dentist", start="2026-12-04T09:00"
    )
    assert same["outcome"] == "nothing_to_do"
    assert TITLE_KEPT in same["understood"]["title"]
    assert subject not in json.dumps(same["understood"], ensure_ascii=False)


async def test_f4_a_title_that_is_the_events_own_as_written_needs_no_line(box, plan_store):
    box.event(1, subject="Dentist", start=24 * 60, key="bk:1")
    env = await plan_schedule(
        box, plan_store, key="bk:1", title="Dentist", start="2026-12-04T17:00"
    )
    assert "title" not in env["understood"]
    renamed = await plan_schedule(box, plan_store, key="bk:1", title="Orthodontist")
    assert "title" not in renamed["understood"]


# F5: a note too big for one plan says so.


async def test_f5_a_new_note_too_big_for_one_plan_says_the_note_is_too_long(box, plan_store):
    """17,000 four-byte characters pass the 20,000-character cap, but the plan holding them
    is over 64 KiB. There is one item, so "ask for fewer items" can't be done."""
    with pytest.raises(ValueError, match="note") as refused:
        await plan_schedule(box, plan_store, body=GRIN * 17_000)
    text = str(refused.value)
    assert "64 KiB" in text and "fewer" not in text
    assert len(plan_store) == 0 and writes(box) == []
    env = await plan_schedule(box, plan_store, body=GRIN * 15_000)
    assert env["outcome"] == "planned"
