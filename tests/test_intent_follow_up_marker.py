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
from outlook_mcp.errors import NoMatchError
from outlook_mcp.intents import follow_up as follow_up_module
from outlook_mcp.intents import ids, receipts, transport
from outlook_mcp.intents.follow_up import follow_up
from outlook_mcp.intents.ids import IdFamily
from tests.intent_fakes import ME, FakeGraph, Mailbox, addr

NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)  # 09:00 in Los Angeles
ZONE = "America/Los_Angeles"
MESSAGE = "AAMkAD" + "m" * 40
OLDER = "AAMkAD" + "o" * 40
DRAFT = "AAMkAD" + "d" * 40
CONVERSATION = "AAQkAD" + "c" * 40
NOT_FLAGGED = {"flagStatus": "notFlagged"}


def message(message_id: str, *, flag=None, when="2026-12-01T10:00:00Z", draft=False) -> dict:
    return {
        "id": message_id,
        "conversationId": CONVERSATION,
        "subject": "Budget {marker}",
        "from": addr("sam@example.com", "Sam"),
        "receivedDateTime": when,
        "isDraft": draft,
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
    Mailbox(received=list(rows.values())).install(graph)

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
    (lookup,) = [s for s in fake.seen if s.method == "GET" and s.filter]
    assert lookup.filter == (
        f"receivedDateTime ge 1900-01-01T00:00:00Z and conversationId eq '{CONVERSATION}'"
    )
    assert lookup.params["$orderby"] == "receivedDateTime desc"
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
    assert item["others_wrote"] == {"subject": "Budget {marker}"}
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


def test_the_flagged_emails_list_is_skipped_by_the_read_tools():
    """§8.3, held where the read tools build their task reads."""
    from outlook_mcp.intents import reading, resolver

    sources = inspect.getsource(reading) + inspect.getsource(resolver)
    assert "flaggedEmails" in sources
