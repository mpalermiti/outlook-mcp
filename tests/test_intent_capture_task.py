"""``outlook_capture_task``: tasks in one of the user's own To Do lists (§12.6, §9.1).

One to ten titles, one POST each, in the default list or the one ``task_list``
names. A list someone else owns is refused outright: a task there shows the owner
what was written. ``from_message_id`` or ``from_event_id`` links each task back to
its source (``linkedResources``, created with the task). Each created task is one
``created task`` op on the receipt; undo deletes it, which To Do can't take back.
"""

from __future__ import annotations

from datetime import datetime, timezone

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import GraphAPIError, NoMatchError
from outlook_mcp.intents import ids, receipts, transport
from outlook_mcp.intents.capture_task import capture_task
from outlook_mcp.intents.ids import IdFamily
from tests.intent_fakes import ME, FakeGraph, Mailbox, error

NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)  # 09:00 in Los Angeles
ZONE = "America/Los_Angeles"
DEFAULT = "AAMkAD" + "l" * 40
WORK = "AAMkAD" + "w" * 40
SHARED = "AAMkAD" + "x" * 40
FLAGGED = "AAMkAD" + "f" * 40
MESSAGE = "AAMkAD" + "m" * 40
EVENT = "AAMkAD" + "e" * 40


def task_list(list_id, name, *, owner=True, known="none"):
    return {"id": list_id, "displayName": name, "isOwner": owner, "wellknownListName": known}


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    Mailbox(
        task_lists=[
            task_list(DEFAULT, "Tasks", known="defaultList"),
            task_list(WORK, "Work"),
            task_list(SHARED, "Family", owner=False),
            task_list(FLAGGED, "Flagged email", known="flaggedEmails"),
        ],
        received=[
            {
                "id": MESSAGE,
                "subject": "Invoice {marker}",
                "webLink": "https://outlook.live.com/owa/?ItemID=m",
                "receivedDateTime": "2026-12-01T10:00:00Z",
            }
        ],
    ).install(graph)
    graph.on(
        rf"/me/events/{EVENT}",
        lambda seen, m: {
            "id": EVENT,
            "subject": "Review {marker}",
            "webLink": "https://outlook.live.com/calendar/item/e",
        },
    )
    graph.made = 0

    def create(seen, match):
        graph.made += 1
        return 201, {
            "id": f"task-{graph.made}-" + "t" * 30,
            "@odata.etag": f'W/"task{graph.made}"',
            "status": "notStarted",
            "importance": "normal",
            **seen.body,
        }

    graph.on(r"/me/todo/lists/([^/]+)/tasks", create, "POST")
    return graph


async def run(fake, **args):
    return await capture_task(
        fake.graph_client(), config=Config(timezone=ZONE), signed_in=ME, now=NOW, **args
    )


def posts(fake):
    return [s for s in fake.seen if s.method == "POST"]


@pytest.mark.asyncio
async def test_a_task_goes_to_the_default_list(fake):
    env = await run(fake, titles=["Send the invoice"])
    (sent,) = posts(fake)
    assert sent.path == f"/me/todo/lists/{DEFAULT}/tasks"
    assert sent.body == {"title": "Send the invoice"}
    assert env["outcome"] == "done"
    (item,) = env["sections"][0]["items"]
    assert item["kind"] == "task" and item["list_id"] == DEFAULT
    assert item["agent_wrote"] == {"title": "Send the invoice"}
    assert item["others_wrote"] == {"task_list": "Tasks"}


@pytest.mark.asyncio
async def test_due_and_reminder_are_wall_times_in_the_zone(fake):
    env = await run(fake, titles=["Pay rent"], due="2026-12-05T09:30", reminder=True)
    (sent,) = posts(fake)
    when = {"dateTime": "2026-12-05T09:30:00", "timeZone": ZONE}
    assert sent.body == {
        "title": "Pay rent",
        "dueDateTime": when,
        "isReminderOn": True,
        "reminderDateTime": when,
    }
    assert env["sections"][0]["items"][0]["due"] == "2026-12-05"


@pytest.mark.asyncio
async def test_several_titles_make_several_tasks_and_one_receipt(fake):
    env = await run(fake, titles=["One", "Two", "Three"], task_list="work")
    assert [s.body["title"] for s in posts(fake)] == ["One", "Two", "Three"]
    assert {s.path for s in posts(fake)} == {f"/me/todo/lists/{WORK}/tasks"}
    verified = receipts.validate_receipt(env["receipt"], account=ME)
    ops = receipts.expand(verified)
    assert [(o["op"], o["kind"], o["parent"]) for o in ops] == [("created", "task", WORK)] * 3
    assert [o["etag_after"] for o in ops] == ['W/"task1"', 'W/"task2"', 'W/"task3"']
    reverse = receipts.reverse_ops(verified)
    assert [r["op"] for r in reverse] == ["delete_task"] * 3
    assert reverse[0]["id"] == ops[-1]["id"]  # newest first


@pytest.mark.asyncio
async def test_a_message_link_rides_on_the_task(fake):
    env = await run(fake, titles=["Pay it"], from_message_id=MESSAGE)
    (sent,) = posts(fake)
    assert sent.body["linkedResources"] == [
        {
            "webUrl": "https://outlook.live.com/owa/?ItemID=m",
            "applicationName": "Outlook",
            "displayName": "Invoice {marker}",
            "externalId": MESSAGE,
        }
    ]
    item = env["sections"][0]["items"][0]
    assert item["linked_message_id"] == MESSAGE
    assert [w["code"] for w in item["why"]] == ["linked_to_message"]
    assert "{marker}" not in str(env["understood"])


@pytest.mark.asyncio
async def test_an_event_link_rides_on_the_task(fake):
    env = await run(fake, titles=["Prep"], from_event_id=EVENT)
    (sent,) = posts(fake)
    assert sent.body["linkedResources"][0]["externalId"] == EVENT
    assert env["sections"][0]["items"][0]["linked_event_id"] == EVENT


@pytest.mark.asyncio
async def test_a_list_someone_else_owns_is_refused_outright(fake):
    with pytest.raises(ValueError, match="your own"):
        await run(fake, titles=["x"], task_list="Family")
    assert posts(fake) == []


@pytest.mark.asyncio
async def test_the_flagged_email_list_is_not_a_place_for_tasks(fake):
    with pytest.raises(NoMatchError):
        await run(fake, titles=["x"], task_list="Flagged email")
    assert posts(fake) == []


@pytest.mark.asyncio
async def test_a_list_named_twice_is_refused_with_its_ids(fake):
    fake.routes.clear()
    Mailbox(task_lists=[task_list(DEFAULT, "Work"), task_list(WORK, "work")]).install(fake)
    with pytest.raises(ValueError) as refused:
        await run(fake, titles=["x"], task_list="Work")
    assert DEFAULT in str(refused.value) and WORK in str(refused.value)


@pytest.mark.asyncio
async def test_a_list_id_is_taken_as_is(fake):
    await run(fake, titles=["x"], task_list=WORK)
    assert posts(fake)[0].path == f"/me/todo/lists/{WORK}/tasks"


@pytest.mark.parametrize(
    "args",
    [
        {"titles": []},
        {"titles": ["x"] * 11},
        {"titles": ["line\nbreak"]},
        {"titles": [""]},
        {"titles": ["x" * 256]},
        {"titles": "just one"},
        {"titles": ["x"], "reminder": True},
        # A date has no time to ring at: it would ring at midnight.
        {"titles": ["x"], "due": "2026-12-05", "reminder": True},
        {"titles": ["x"], "due": "3d"},
        {"titles": ["x"], "due": "next friday"},
        {"titles": ["x"], "from_message_id": MESSAGE, "from_event_id": EVENT},
        {"titles": ["x"], "from_message_id": "not an id"},
    ],
)
@pytest.mark.asyncio
async def test_arguments_are_checked_before_any_request(fake, args):
    with pytest.raises(ValueError):
        await run(fake, **args)
    assert fake.seen == []


@pytest.mark.asyncio
async def test_a_failure_after_the_first_task_keeps_what_was_made(fake):
    """Raising then would hide two tasks that exist, and a retry would make them twice."""

    def flaky(seen, match):
        if seen.body["title"] == "Three":
            return error(500, "InternalServerError")
        fake.made += 1
        return 201, {"id": f"task-{fake.made}-" + "t" * 30, "@odata.etag": 'W/"t"', **seen.body}

    fake.on(r"/me/todo/lists/([^/]+)/tasks", flaky, "POST")
    env = await run(fake, titles=["One", "Two", "Three", "Four"])
    assert env["outcome"] == "done" and env["partial"] is True
    assert [i["agent_wrote"]["title"] for i in env["sections"][0]["items"]] == ["One", "Two"]
    assert env["understood"]["not_created"] == [2, 3]
    assert env["failed_sections"][0]["code"] == "InternalServerError"
    assert len(receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))) == 2


@pytest.mark.asyncio
async def test_a_first_task_that_fails_raises(fake):
    fake.on(r"/me/todo/lists/([^/]+)/tasks", lambda s, m: error(500, "InternalServerError"), "POST")
    with pytest.raises(GraphAPIError):
        await run(fake, titles=["One"])


@pytest.mark.asyncio
async def test_it_stays_within_its_ceiling(fake):
    env = await run(fake, titles=["x"] * 10, from_message_id=MESSAGE)
    assert env["graph_requests"] == fake.counted <= 30
