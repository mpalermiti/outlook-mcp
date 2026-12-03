"""``outlook_follow_up`` writes the follow-up marker (contracts §8.1, §8.4).

The marker is a dated follow-up flag on one message, one PATCH: ``startDateTime``
always (a due date without one is a 400), ``dueDateTime`` at ``by``, both in the
config's zone. ``clear`` marks the flag complete. Its receipt holds the flag as it
was and as it is now, so undo can put it back. It creates no To Do task: To Do
mirrors flagged mail into its ``flaggedEmails`` list, which the read tools skip, so
catch_up and open_loops count the marker once (§8.3).
"""

from __future__ import annotations

import inspect
from datetime import datetime, timezone

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import GraphAPIError, NoMatchError
from outlook_mcp.intents import follow_up as follow_up_module
from outlook_mcp.intents import ids, receipts, transport
from outlook_mcp.intents.follow_up import follow_up
from outlook_mcp.intents.ids import IdFamily
from tests.intent_fakes import ME, FakeGraph, Mailbox, addr, error

NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)  # 09:00 in Los Angeles
ZONE = "America/Los_Angeles"
MESSAGE = "AAMkAD" + "m" * 40
OLDER = "AAMkAD" + "o" * 40
DRAFT = "AAMkAD" + "d" * 40
CONVERSATION = "AAQkAD" + "c" * 40
NOT_FLAGGED = {"flagStatus": "notFlagged"}


def message(
    message_id: str,
    *,
    flag=None,
    when="2026-12-01T10:00:00Z",
    draft=False,
    folder="inbox-id",
    sender="sam@example.com",
) -> dict:
    return {
        "id": message_id,
        "conversationId": CONVERSATION,
        "subject": "Budget {marker}",
        "from": addr(sender, "Sam {marker}"),
        "receivedDateTime": when,
        "isDraft": draft,
        "parentFolderId": folder,
        "flag": flag or dict(NOT_FLAGGED),
    }


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    rows = {
        MESSAGE: message(MESSAGE, when="2026-12-02T10:00:00Z"),
        OLDER: message(OLDER, when="2026-11-30T10:00:00Z"),
        DRAFT: message(DRAFT, when="2026-12-03T10:00:00Z", draft=True),
    }
    graph.rows = rows
    graph.box = Mailbox(received=list(rows.values()))
    graph.box.install(graph)

    def patch(seen, match):
        row = rows[match.group(1)]
        flag = dict(seen.body["flag"])
        if flag.get("flagStatus") == "complete":
            flag = {**row["flag"], "flagStatus": "complete"}
        row["flag"] = flag
        return {**row}

    graph.on(r"/me/messages/([^/]+)", patch, "PATCH")
    return graph


async def run(fake, **args):
    return await follow_up(
        fake.graph_client(),
        config=Config(timezone=ZONE),
        signed_in=ME,
        now=NOW,
        **args,
    )


def patches(fake):
    return [s for s in fake.seen if s.method == "PATCH"]


@pytest.mark.asyncio
async def test_the_patch_body_always_carries_start(fake):
    env = await run(fake, message_id=MESSAGE, by="2026-12-10")
    (sent,) = patches(fake)
    assert sent.body == {
        "flag": {
            "flagStatus": "flagged",
            "startDateTime": {"dateTime": "2026-12-03T00:00:00", "timeZone": ZONE},
            "dueDateTime": {"dateTime": "2026-12-10T00:00:00", "timeZone": ZONE},
        }
    }
    assert env["outcome"] == "done"
    (item,) = env["sections"][0]["items"]
    assert item["id"] == MESSAGE
    assert item["flag"] == {
        "status": "flagged",
        "start": "2026-12-03T08:00:00Z",
        "due": "2026-12-10T08:00:00Z",
    }


@pytest.mark.asyncio
async def test_a_time_by_is_its_wall_time_in_the_zone(fake):
    await run(fake, message_id=MESSAGE, by="+3d")
    (sent,) = patches(fake)
    assert sent.body["flag"]["dueDateTime"] == {"dateTime": "2026-12-06T09:00:00", "timeZone": ZONE}


@pytest.mark.parametrize("by", ["2026-12-02", "3d", "2026-12-02T23:00", "tomorrow at 3"])
@pytest.mark.asyncio
async def test_a_by_before_today_or_in_words_is_refused_before_any_request(fake, by):
    with pytest.raises(ValueError):
        await run(fake, message_id=MESSAGE, by=by)
    assert fake.seen == []


@pytest.mark.asyncio
async def test_today_is_allowed(fake):
    await run(fake, message_id=MESSAGE, by="2026-12-03")
    assert len(patches(fake)) == 1


@pytest.mark.parametrize(
    "args",
    [
        {},
        {"message_id": MESSAGE, "thread": CONVERSATION, "by": "+1d"},
        {"message_id": MESSAGE},
        {"message_id": MESSAGE, "by": "+1d", "clear": True},
        {"message_id": "not an id", "by": "+1d"},
    ],
)
@pytest.mark.asyncio
async def test_arguments_are_checked_before_any_request(fake, args):
    with pytest.raises(ValueError):
        await run(fake, **args)
    assert fake.seen == []


@pytest.mark.asyncio
async def test_thread_flags_the_latest_message_that_is_not_a_draft(fake):
    env = await run(fake, thread=CONVERSATION, by="+2d")
    (sent,) = patches(fake)
    assert sent.path == f"/me/messages/{MESSAGE}"
    open_flags, latest = [s for s in fake.seen if s.method == "GET" and s.filter]
    assert open_flags.filter == (
        f"receivedDateTime ge 1900-01-01T00:00:00Z and conversationId eq '{CONVERSATION}' "
        "and flag/flagStatus eq 'flagged'"
    )
    assert latest.filter == (
        f"receivedDateTime ge 1900-01-01T00:00:00Z and conversationId eq '{CONVERSATION}'"
    )
    assert open_flags.params["$orderby"] == latest.params["$orderby"] == "receivedDateTime desc"
    assert env["understood"]["thread"] == CONVERSATION


@pytest.mark.asyncio
async def test_a_thread_with_nothing_in_it_matches_nothing(fake):
    with pytest.raises(NoMatchError):
        await run(fake, thread="AAQkAD" + "z" * 40, by="+2d")
    assert patches(fake) == []


@pytest.mark.asyncio
async def test_clear_sends_complete(fake):
    fake.rows[MESSAGE]["flag"] = {
        "flagStatus": "flagged",
        "startDateTime": {"dateTime": "2026-12-01T00:00:00.0000000", "timeZone": "UTC"},
        "dueDateTime": {"dateTime": "2026-12-05T00:00:00.0000000", "timeZone": "UTC"},
    }
    env = await run(fake, message_id=MESSAGE, clear=True)
    (sent,) = patches(fake)
    assert sent.body == {"flag": {"flagStatus": "complete"}}
    assert env["sections"][0]["items"][0]["flag"]["status"] == "complete"


@pytest.mark.asyncio
async def test_clearing_a_message_with_no_open_flag_writes_nothing(fake):
    env = await run(fake, message_id=MESSAGE, clear=True)
    assert patches(fake) == []
    assert env["outcome"] == "done"
    assert env["receipt"] is None
    assert env["understood"]["changed"] is False


@pytest.mark.asyncio
async def test_the_receipt_holds_the_flag_before_and_after_and_undo_restores_it(fake):
    fake.rows[MESSAGE]["flag"] = {
        "flagStatus": "flagged",
        "startDateTime": {"dateTime": "2026-12-01T00:00:00.0000000", "timeZone": "UTC"},
        "dueDateTime": {"dateTime": "2026-12-05T00:00:00.0000000", "timeZone": "UTC"},
    }
    env = await run(fake, message_id=MESSAGE, by="2026-12-10")
    verified = receipts.validate_receipt(env["receipt"], account=ME)
    (op,) = receipts.expand(verified)
    assert op["op"] == "flag" and op["id"] == MESSAGE
    assert op["was"]["status"] == "flagged"
    assert op["was"]["due"]["utc"] == "2026-12-05T00:00:00Z"
    assert op["set"]["due"] == {
        "utc": "2026-12-10T08:00:00Z",
        "local": "2026-12-10T00:00:00",
        "zone": ZONE,
    }
    (reverse,) = receipts.reverse_ops(verified)
    assert reverse["op"] == "restore_flag"
    assert reverse["set"] == {"flag": op["was"]}
    assert reverse["expect"] == {"flag": op["set"]}


@pytest.mark.asyncio
async def test_an_unflagged_message_is_recorded_as_not_flagged(fake):
    env = await run(fake, message_id=MESSAGE, by="+1d")
    (op,) = receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))
    assert op["was"] == {"status": "notFlagged", "start": None, "due": None}


@pytest.mark.asyncio
async def test_the_subject_is_someone_elses_words(fake):
    env = await run(fake, message_id=MESSAGE, by="+1d")
    item = env["sections"][0]["items"][0]
    assert item["others_wrote"] == {"subject": "Budget {marker}", "name": "Sam {marker}"}
    assert "{marker}" not in str({k: v for k, v in item.items() if k != "others_wrote"})


@pytest.mark.asyncio
async def test_it_creates_no_to_do_task(fake):
    """§8.3: To Do mirrors flagged mail itself; a task as well would be counted twice."""
    await run(fake, message_id=MESSAGE, by="+1d")
    assert not [s for s in fake.seen if "/todo/" in s.path]
    assert "/todo" not in inspect.getsource(follow_up_module)


@pytest.mark.asyncio
async def test_it_stays_within_its_ceiling(fake):
    env = await run(fake, thread=CONVERSATION, by="+1d")
    assert env["graph_requests"] == fake.counted <= 6


@pytest.mark.asyncio
async def test_a_failed_read_after_the_write_still_answers_done(fake):
    """The PATCH happened: an answer without the flag read back still says so."""
    fake.on(r"/me/messages/([^/]+)", lambda seen, m: (204, None), "PATCH")
    env = await run(fake, message_id=MESSAGE, by="2026-12-10")
    assert env["outcome"] == "done"
    assert env["sections"][0]["items"][0]["flag"]["due"] == "2026-12-10T08:00:00Z"
    assert env["receipt"] is not None


@pytest.mark.asyncio
@pytest.mark.parametrize("tool", ["agenda", "catch_up", "brief", "find"])
async def test_the_read_tools_never_read_the_flagged_email_list(fake, tool):
    """§8.3, by behaviour (review of #298, S7): each read tool that lists tasks runs on
    a mailbox whose `flaggedEmails` list holds a task due now, and never reads that
    list, so a marker shows once, as flagged mail, and never again as a task."""
    from tests import test_intent_agenda as agenda_t
    from tests import test_intent_brief as brief_t
    from tests import test_intent_catch_up as catch_up_t
    from tests import test_intent_find as find_t

    fake.routes.clear()
    runs = {
        "agenda": lambda: agenda_t.run(fake, agenda_t.mailbox(), window="this_week"),
        "catch_up": lambda: catch_up_t.run(fake, catch_up_t.mailbox()),
        "brief": lambda: brief_t.run(fake, brief_t.mailbox(), topic="budget"),
        "find": lambda: find_t.run(fake, find_t.mailbox(), kind="task", words="budget"),
    }
    await runs[tool]()
    task_reads = [s.path for s in fake.operations if "/todo/lists/" in s.path]
    assert task_reads, "the run read no task list at all, so it proves nothing"
    assert not [path for path in task_reads if "list-f" in path]


# ── The review of #298 ────────────────────────────────────────────────────

REPLY = "AAMkAD" + "r" * 40
JUNK = "AAMkAD" + "j" * 40
FLAG = {
    "flagStatus": "flagged",
    "startDateTime": {"dateTime": "2026-12-01T00:00:00.0000000", "timeZone": "UTC"},
    "dueDateTime": {"dateTime": "2026-12-05T08:00:00.0000000", "timeZone": "UTC"},
}


def arrives(fake, message_id: str, **fields) -> None:
    row = message(message_id, **fields)
    fake.rows[message_id] = row
    fake.box.received.append(row)


def open_flags(fake) -> list[str]:
    return sorted(m for m, r in fake.rows.items() if r["flag"].get("flagStatus") == "flagged")


@pytest.mark.asyncio
async def test_m2_clearing_by_thread_after_a_reply_arrived_clears_the_open_flag(fake):
    """The moment one clears a follow-up is when the reply has come: the latest message
    is the reply, and the flag is on the one before it."""
    first = await run(fake, thread=CONVERSATION, by="+2d")
    assert first["sections"][0]["items"][0]["id"] == MESSAGE
    arrives(fake, REPLY, when="2026-12-03T16:00:00Z")

    cleared = await run(fake, thread=CONVERSATION, clear=True)
    assert open_flags(fake) == []
    assert fake.rows[MESSAGE]["flag"]["flagStatus"] == "complete"
    assert cleared["understood"]["changed"] is True
    assert [i["id"] for i in cleared["sections"][0]["items"]] == [MESSAGE]
    (op,) = receipts.expand(receipts.validate_receipt(cleared["receipt"], account=ME))
    assert (op["op"], op["id"], op["set"]["status"]) == ("flag", MESSAGE, "complete")


@pytest.mark.asyncio
async def test_m2_clearing_by_thread_clears_every_open_flag_in_it(fake):
    fake.rows[MESSAGE]["flag"] = dict(FLAG)
    fake.rows[OLDER]["flag"] = dict(FLAG)
    env = await run(fake, thread=CONVERSATION, clear=True)
    assert open_flags(fake) == []
    assert sorted(i["id"] for i in env["sections"][0]["items"]) == sorted([MESSAGE, OLDER])
    ops = receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))
    assert sorted(o["id"] for o in ops) == sorted([MESSAGE, OLDER])


@pytest.mark.asyncio
async def test_m2_clearing_a_thread_with_no_open_flag_writes_nothing_and_says_so(fake):
    env = await run(fake, thread=CONVERSATION, clear=True)
    assert patches(fake) == []
    assert env["understood"]["changed"] is False and env["understood"]["open_flags"] == 0
    assert env["sections"][0]["items"] == []


@pytest.mark.asyncio
async def test_m2_more_open_flags_than_it_can_clear_is_refused_before_writing(fake):
    """It never answers `done` with a marker still open."""
    for n in range(5):
        arrives(fake, "AAMkAD" + str(n) * 40, when=f"2026-11-2{n}T10:00:00Z", flag=dict(FLAG))
    with pytest.raises(ValueError, match="one at a time"):
        await run(fake, thread=CONVERSATION, clear=True)
    assert patches(fake) == []


@pytest.mark.asyncio
async def test_s1_re_dating_by_thread_moves_its_open_flag_rather_than_adding_one(fake):
    await run(fake, thread=CONVERSATION, by="+2d")
    arrives(fake, REPLY, when="2026-12-03T16:00:00Z")
    env = await run(fake, thread=CONVERSATION, by="+5d")
    assert open_flags(fake) == [MESSAGE]
    assert fake.rows[MESSAGE]["flag"]["dueDateTime"]["dateTime"] == "2026-12-08T09:00:00"
    assert env["understood"]["redated"] is True


@pytest.mark.asyncio
async def test_s1_the_thread_form_skips_junk_and_deleted_items_and_says_whose(fake):
    names = {"inbox-id": "Inbox", "junk-id": "Junk Email", "deleted-id": "Deleted Items"}
    ids = {"junkemail": "junk-id", "deleteditems": "deleted-id"}

    def folder(seen, match):
        key = match.group(1)
        if key in ids:
            return {"id": ids[key]}
        return {"id": key, "displayName": names[key]} if key in names else (404, {})

    fake.on(r"/me/mailFolders/([^/]+)", folder)
    arrives(
        fake, JUNK, when="2026-12-03T16:30:00Z", sender="stranger@evil.example", folder="junk-id"
    )
    arrives(fake, REPLY, when="2026-12-03T16:20:00Z", folder="deleted-id")
    env = await run(fake, thread=CONVERSATION, by="+2d")
    (item,) = env["sections"][0]["items"]
    assert item["id"] == MESSAGE
    assert item["from"] == {"address": "sam@example.com"}
    assert item["received"] == "2026-12-02T10:00:00Z"
    assert item["folder"] == "Inbox"  # #296 sends no opaque folder id; the name says it
    assert open_flags(fake) == [MESSAGE]


@pytest.mark.asyncio
async def test_s1_a_thread_with_only_junk_and_drafts_matches_nothing(fake):
    for row in fake.rows.values():
        row["parentFolderId"] = "junk-id"
    with pytest.raises(NoMatchError):
        await run(fake, thread=CONVERSATION, by="+2d")
    assert patches(fake) == []


# ── The marker, read back by the read tools (after #296's lighter answers) ──


def _patch_rows(fake, rows: list[dict]) -> None:
    """A PATCH of a message's flag lands on the fixture's row, as Graph would keep it."""

    def patch(seen, match):
        row = next(r for r in rows if r["id"] == match.group(1))
        row["flag"] = dict(seen.body["flag"])
        return dict(row)

    fake.on(r"/me/messages/([^/]+)", patch, "PATCH")


@pytest.mark.asyncio
async def test_catch_up_reads_the_marker_follow_up_wrote_as_one_follow_up(fake):
    """§8.2: the flag follow_up writes is what catch_up's F1 read finds, due today, in
    `follow_ups`, once, through the lighter answer #296 sends."""
    from tests import test_intent_catch_up as catch_up_t

    fake.routes.clear()
    parts = catch_up_t.mailbox()
    catch_up_t.install(fake, parts)
    _patch_rows(fake, parts[0].received)
    written = await follow_up(
        fake.graph_client(),
        message_id="old",
        by="2026-11-26T18:00",  # later today; a date alone is due at 00:00, overdue by noon
        config=Config(timezone="UTC"),
        signed_in=ME,
        now=catch_up_t.NOW,
    )
    assert written["understood"]["changed"] is True
    env = await catch_up_t.run(fake, parts, install_it=False)
    shown = [
        (s["name"], i["id"]) for s in env["sections"] for i in s["items"] if i.get("id") == "old"
    ]
    assert shown == [("follow_ups", "old")]
    (item,) = [i for i in catch_up_t.section(env, "follow_ups")["items"] if i["id"] == "old"]
    assert {"code": "flag_due", "due": "2026-11-26T18:00:00Z"} in item["why"]
    assert item["flag"]["status"] == "flagged"


@pytest.mark.asyncio
async def test_open_loops_reads_the_marker_follow_up_wrote_once(fake):
    """The same marker in open_loops, flagged mail first since #294: its conversation
    shows once, with the flag's due date as its reason."""
    from tests import test_intent_open_loops as open_loops_t

    fake.routes.clear()
    box = open_loops_t.mailbox()
    box.install(fake)
    _patch_rows(fake, box.received)
    await follow_up(
        fake.graph_client(),
        message_id="r1",
        by="2026-11-28",
        config=Config(timezone="UTC"),
        signed_in=ME,
        now=open_loops_t.NOW,
    )
    env = await open_loops_t.run(fake, box)
    conversation = next(r["conversationId"] for r in box.received if r["id"] == "r1")
    found = [
        (s["name"], i)
        for s in env["sections"]
        for i in s["items"]
        if conversation in (i.get("id"), i.get("conversation_id"))
    ]
    assert len(found) == 1, [name for name, _ in found]
    codes = {w["code"] for w in found[0][1]["why"]}
    assert codes & {"flag_due", "flagged", "flag_overdue"}, codes


# ── Round 2 of the review of #298 ─────────────────────────────────────────


@pytest.mark.asyncio
async def test_r2_a_later_patch_that_fails_keeps_what_was_cleared_reported_and_receipted(fake):
    """Clearing by thread writes one PATCH per open flag. One that fails after the
    first must not hide the flags already completed: the answer is `done` and
    `partial`, lists what was cleared, keeps their receipt, names the failure and
    which flags are still open, as capture_task does for its tasks."""
    fake.rows[MESSAGE]["flag"] = dict(FLAG)
    fake.rows[OLDER]["flag"] = dict(FLAG)

    def patch(seen, match):
        if match.group(1) == OLDER:
            return error(503, "ServiceUnavailable", "try later")
        row = fake.rows[match.group(1)]
        row["flag"] = {**row["flag"], "flagStatus": "complete"}
        return dict(row)

    fake.on(r"/me/messages/([^/]+)", patch, "PATCH")
    env = await run(fake, thread=CONVERSATION, clear=True)
    assert fake.rows[MESSAGE]["flag"]["flagStatus"] == "complete"
    assert fake.rows[OLDER]["flag"]["flagStatus"] == "flagged"
    assert env["outcome"] == "done" and env["partial"] is True
    assert [i["id"] for i in env["sections"][0]["items"]] == [MESSAGE]
    (op,) = receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))
    assert (op["id"], op["set"]["status"]) == (MESSAGE, "complete")
    (failed,) = env["failed_sections"]
    assert failed["section"] == "messages" and failed["code"] == "ServiceUnavailable"
    assert env["understood"]["still_open"] == [OLDER]
    assert env["understood"]["changed"] is True


@pytest.mark.asyncio
async def test_r2_a_first_patch_that_fails_raises_with_nothing_written(fake):
    fake.rows[MESSAGE]["flag"] = dict(FLAG)
    fake.rows[OLDER]["flag"] = dict(FLAG)
    fake.on(r"/me/messages/([^/]+)", lambda seen, m: error(503, "ServiceUnavailable"), "PATCH")
    with pytest.raises(GraphAPIError):
        await run(fake, thread=CONVERSATION, clear=True)
    assert open_flags(fake) == sorted([MESSAGE, OLDER])


@pytest.mark.asyncio
async def test_r2_naming_folders_after_the_writes_never_fails_the_call(fake, monkeypatch):
    """The folder names are read after the writes; any failure there, an expired
    sign-in included, leaves `folder` out rather than failing a call whose write
    happened."""
    from outlook_mcp.errors import AuthRequiredError
    from outlook_mcp.intents import follow_up as module

    async def refused(lookup, rows):
        raise AuthRequiredError()

    monkeypatch.setattr(module, "_folder_names", refused)
    env = await run(fake, message_id=MESSAGE, by="+2d")
    assert env["outcome"] == "done" and env["understood"]["changed"] is True
    assert "folder" not in env["sections"][0]["items"][0]
    assert env["receipt"] is not None
