"""The security review of PR #299 (``outlook_schedule`` and ``outlook_undo``), round 1.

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
"""

from __future__ import annotations

import json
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
    assert {json.dumps(i["folder"], sort_keys=True) for i in plan["items"]} == {
        json.dumps(
            {
                "folder_id": RECEIPTS,
                "folder_path": "Inbox/Receipts",
                "well_known": None,
                "within": None,
            },
            sort_keys=True,
        )
    }
    bad = json.loads(json.dumps(plan))
    bad["items"][0]["folder"]["within"] = "deleteditems"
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
    "Pay ‮gnitirw‬ rent",  # a bidi override
    "Pay​ rent",  # a zero-width space (format)
    "Pay  rent",  # private use
    "Pay ⠀ rent",  # an invisible braille blank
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


@pytest.mark.parametrize(("was", "now"), list(product(schedule.SHOW_AS, repeat=2)))
async def test_r9_every_line_fits_and_a_plan_that_can_be_done_fits_ten(box, plan_store, was, now):
    """The longest plan that can be carried out: another calendar, a long zone, a rename,
    a new time, a place, a long note, a free/busy change and 10 overlaps."""
    _crowd(box)
    box.event(1, subject="ת" * 80, start=24 * 60, key="bk:1", cal=KIDS, show_as=was)
    zone = "America/Argentina/ComodRivadavia"
    env = await plan_schedule(
        box,
        plan_store,
        config=Config(timezone=zone),
        title="פגישה עם דנה 2" * 6,
        start="2026-12-04T15:00",
        end="2026-12-05T10:00",
        place="ת" * 90,
        body="x" * 900,
        show_as=now,
        key="bk:1",
        calendar="Kids",
    )
    assert env["outcome"] == "planned"
    lines = env["plan"]["says"]
    assert len(lines) <= SAYS_MAX_LINES
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines), lines
    if was != now:
        words = {"oof": "out of office", "workingElsewhere": "working elsewhere"}
        assert any(f"(was {words.get(was, was)})" in line for line in lines), lines


async def test_r9_a_review_only_plan_too_long_to_show_is_refused_not_cut(box, plan_store):
    """With people, the same plan needs an eleventh line: refused, never cut."""
    _crowd(box)
    box.event(1, subject="Old", start=24 * 60, key="bk:1", cal=KIDS, show_as="oof")
    with pytest.raises(ValueError, match="hides"):
        await plan_schedule(
            box,
            plan_store,
            config=Config(timezone="America/Argentina/ComodRivadavia"),
            title="New",
            start="2026-12-04T15:00",
            end="2026-12-05T10:00",
            place="Room",
            body="Bring it",
            show_as="workingElsewhere",
            key="bk:1",
            calendar="Kids",
            people=["sam@example.com"],
        )
    assert len(plan_store) == 0


# ── The left-out lines never drop a reason ────────────────────────────────


def test_every_left_out_reason_gets_a_line_or_the_plan_is_refused():
    counts = {reason: 100 for reason in undo._LEFT_WORDS}
    lines = undo._left_lines(counts)
    shown = " ".join(lines)
    for reason in counts:
        assert undo._LEFT_WORDS[reason].format(n=100) in shown, reason
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines)
