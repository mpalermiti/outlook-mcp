"""What each intent answer costs: characters sent and Graph requests, pinned per tool.

Test 4 of the step-6 eval (intent tools alone) used fewer tokens than the classic
tools and still cost more. The answers were large and new on every call, so the
prompt cache wrote them in full, and they made 3.7 times classic's Graph requests.
Step 7a's step 0 cut both:

- **Size.** Answers go out as compact JSON (``server._compact_answer``; the SDK's
  default indent=2 was a third of the characters), without the fields that repeat
  another or say nothing (``envelope.lighten``), with shorter previews past a
  section's first items. Over test 4's 380 recorded intent results, re-rendered by
  ``scripts/intent_answer_sizes.py``: 3.71M characters before, 2.05M after (-45%).
- **Requests.** Reads that don't depend on one another go out in one ``$batch``
  (``IntentGraph.get_many``): agenda's calendar views and To Do lists, find's and
  brief's search with the sent table, open_loops' three window reads, brief's two
  mail reads for a person. Each sub-request still counts against the call's budget
  and the §1.8 ceilings, as before.

The budgets below are each scenario's size and request counts at the time, on the
shared fixtures, so an answer or a fan-out that grows back fails here. Raise one
only on purpose, saying why, as ``test_tool_surface_budget.py`` does for schemas.
"""

from __future__ import annotations

import pytest

from outlook_mcp.intents import envelope
from tests import test_intent_agenda as agenda_t
from tests import test_intent_brief as brief_t
from tests import test_intent_catch_up as catch_up_t
from tests import test_intent_find as find_t
from tests import test_intent_open_loops as open_loops_t
from tests.intent_fakes import letter

fake = agenda_t.fake  # the same FakeGraph fixture every intent test uses

# name: (how to run it on the fake, characters sent, HTTP requests, counted operations).
# Before step 0 (29d5d5d), on the same fixtures: characters as the SDK sent them
# (indent=2), then HTTP requests; counted operations are unchanged.
#   find message 1073/2, find person 3250/6, find event 1098/2, find task 852/2,
#   agenda week 13867/5, open_loops 7563/8, catch_up 12615/11,
#   brief person 10683/14, brief topic 4478/7, brief meeting 4936/7; and, measured on
#   5ba2da4 (#294 merged), open_loops flagged 24662/7.
# The first ten in all: 60,415 characters and 64 requests then; 32,195 and 58 now
# (open_loops flagged: 24,662 and 7, now 11,098 and 5). The fixtures
# hold two calendars and one To Do list, where the test account holds three and
# four, so the request saving here is the floor of it.
SCENARIOS = {
    # 600 until the line said which folders a search skips (+57, p51): "every folder" was untrue.
    "find message": (lambda f: find_t.run(f, kind="message", words="invoice"), 657, 1, 2),
    "find person": (lambda f: find_t.run(f, kind="person", words="sam"), 1818, 6, 9),
    "find event": (
        lambda f: find_t.run(f, kind="event", words="standup", window="+7d"),
        742,
        2,
        2,
    ),
    "find task": (lambda f: find_t.run(f, kind="task", words="report"), 537, 2, 2),
    # 1.36.1: a folder listed with no words, 25 of 30: the folder's name looked up, then
    # the list and the sent table in one batch; senders checked off the rows' own headers.
    # 11,162 once the fixture's dates were all real days (nine had none) and the line
    # names the `before` for the other five (review of #310).
    "find listing": (
        lambda f: find_t.run(
            f, find_t.listing_box(30), kind="message", words=None, folder="Receipts", limit=25
        ),
        11162,
        2,
        3,
    ),
    "agenda week": (lambda f: agenda_t.run(f, window="this_week"), 6932, 4, 5),
    "open_loops": (lambda f: open_loops_t.run(f), 3903, 6, 14),
    # #294's flagged-first path: three flagged threads ahead of thirty waits.
    "open_loops flagged": (
        lambda f: open_loops_t.run(f, open_loops_t.flagged_mailbox()),
        11098,
        5,
        15,
    ),
    "catch_up": (lambda f: catch_up_t.run(f), 6899, 11, 16),
    "brief person": (lambda f: brief_t.run(f, person=brief_t.SAM), 5577, 13, 15),
    "brief topic": (lambda f: brief_t.run(f, topic="budget"), 2425, 6, 7),
    "brief meeting": (lambda f: brief_t.run(f, meeting="budget sync"), 2762, 7, 7),
}


async def measured(fake, name: str) -> tuple[int, int, int]:
    """One scenario's characters sent, HTTP requests (a ``$batch`` is one) and counted
    operations (a ``$batch`` counts its sub-requests, §1.8)."""
    run = SCENARIOS[name][0]
    env = await run(fake)
    http = len([s for s in fake.seen if not s.in_batch])
    return len(envelope.wire(env)), http, fake.counted


def account_shaped_agenda():
    """The agenda fixture with the test account's shape: three calendars, four To Do
    lists besides the flagged-mail one."""
    box = agenda_t.mailbox()
    box.calendars.append({"id": "cal-3", "name": "Birthdays", "isDefaultCalendar": False})
    box.events["cal-3"] = []
    for n in range(2, 5):
        box.task_lists.append(
            {"id": f"list-{n}", "displayName": f"List {n}", "wellknownListName": "none"}
        )
        box.tasks[f"list-{n}"] = []
    return box


async def test_agenda_reads_every_calendar_and_list_in_two_requests_more(fake):
    """Before step 0 this took nine requests (the calendars, three views, the lists,
    four task reads); now five: the views in one, the first list alone (to learn
    whether To Do takes the filter, P-H1a), the other three in one."""
    await agenda_t.run(fake, account_shaped_agenda(), window="this_week")
    http = [s for s in fake.seen if not s.in_batch]
    assert len(http) == 5 and fake.counted == 9
    assert sum(1 for s in http if s.path == "/$batch") == 2


@pytest.mark.parametrize("name", list(SCENARIOS))
async def test_an_answer_stays_within_its_size_and_request_budget(fake, name):
    _, chars, http, operations = SCENARIOS[name]
    sent, requests, counted = await measured(fake, name)
    assert sent <= chars, f"{name}: {sent} characters, budget {chars}"
    assert requests <= http, f"{name}: {requests} requests, budget {http}"
    assert counted <= operations, f"{name}: {counted} operations, budget {operations}"


# ── The plan tools that came after (7a step 4; review of #299, R3) ────────
#
# Measured on the schedule and undo fakes: characters sent and counted operations for the
# plan call alone. Before the review's fix the 100-message undo answer was 54,232
# characters (the plan's items, then the same items numbered again): over the 24,000
# cap of §1.5. It now sends the plan without its items and lists each once.
PLAN_SCENARIOS = {
    "schedule create": (1723, 1),
    "schedule update by key": (2366, 2),
    # 7b-2 step 3: six new people is as many as a plan's 8 lines name; the sent table
    # and five searches. A change to a meeting of 12 looks up its people too.
    "schedule with six new people": (2837, 7),
    "schedule change to a meeting of 12": (3091, 8),
    # 7b-2 step 3b: the note's and the people's lines, and who on it is new to the user.
    "change_meeting cancel a meeting of 12": (2440, 8),
    "change_meeting add six to a meeting of 12": (3139, 8),
    # 7b-2 step 4: 20 invitations planned and 50 strangers' listed, with ids as long as
    # Outlook.com's; the view, the sent table and five searches.
    "answer_invites 20 and 50 strangers": (17490, 7),
    # A window holding 20 meetings of 10 people, all cancelled, and 50 events left out: the
    # view, then the sent table and five searches for how many are new to the user.
    "clear_time 20 and 50 left out": (17347, 7),
    "undo 100 moves": (20012, 106),
    "undo 100 already undone": (20940, 105),
}
# The plans over many events, whose reads `ManyBox` answers.
MANY_EVENTS = ("answer_invites", "clear_time")


@pytest.fixture
def own_box(monkeypatch, name):
    from outlook_mcp.intents import ids, transport
    from outlook_mcp.intents.ids import IdFamily
    from tests.intent_schedule_fakes import ManyBox, OwnBox

    mailbox = ManyBox() if name.startswith(MANY_EVENTS) else OwnBox()
    fake_graph = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake_graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake_graph
    mailbox.client = fake_graph.graph_client()
    return mailbox


def _long_event_ids(box) -> None:
    """Ids as long as Outlook.com's immutable ones."""
    from tests.test_intent_schedule_undo_review import LONG_ID

    for n, row in enumerate(list(box.events.values())):
        del box.events[row["id"]]
        row["id"] = LONG_ID.format(n)
        box.events[row["id"]] = row


async def _plan_scenario(box, name: str) -> dict:
    from outlook_mcp.intents import store
    from tests import test_intent_answer_invites as answers
    from tests import test_intent_change_meeting as change
    from tests import test_intent_clear_time as clear
    from tests import test_intent_schedule_undo_review as review
    from tests.intent_tidy_fakes import NOW, message

    plan_store = store.PlanStore(clock=lambda: NOW)
    if name.startswith("change_meeting"):
        there = tuple(f"person{n}@example.com" for n in range(12))
        box.event(1, subject="Dinner", attendees=there)
        if "cancel" in name:
            return await change.plan(box, plan_store, "cancel", note="Sorry, I can't make it.")
        people = [f"n{n}@example.net" for n in range(6)]
        return await change.plan(box, plan_store, "update", add=people)
    if name.startswith("answer_invites"):
        box.sent = [letter(["host@example.com"], sender="owner@example.com")]
        for n in range(70):
            host = "host@example.com" if n < 20 else f"stranger{n}@example.net"
            box.invitation(n + 1, host=host, start=120 + n * 60, subject="Weekly planning")
        _long_event_ids(box)
        return await answers.plan(box, plan_store)
    if name.startswith("clear_time"):
        people = tuple(f"person{n}@example.com" for n in range(10))
        for n in range(70):
            kwargs = {"attendees": people} if n < 20 else {}
            box.event(n + 1, start=24 * 60 + n * 20, minutes=20, subject="Weekly sync", **kwargs)
            if n >= 20:
                box.events[f"AAMkEvent{n + 1:03d}"]["isAllDay"] = True
        _long_event_ids(box)
        return await clear.plan(box, plan_store, window="2026-12-04/2026-12-07")
    if name == "schedule create":
        return await review.plan_schedule(box, plan_store, place="Main St 4", body="Bring it")
    if name == "schedule update by key":
        box.event(1, subject="Dentist (old)", start=24 * 60, key="bk:1", location="Old St")
        return await review.plan_schedule(box, plan_store, key="bk:1", place="Suite 2")
    if name == "schedule with six new people":
        people = [f"guest{n}@example.net" for n in range(6)]
        return await review.plan_schedule(box, plan_store, people=people)
    if name == "schedule change to a meeting of 12":
        there = tuple(f"guest{n}@example.net" for n in range(12))
        box.event(1, subject="Dentist (old)", start=24 * 60, key="bk:1", attendees=there)
        return await review.plan_schedule(box, plan_store, key="bk:1")
    box.messages = [message(i) for i in range(100)]
    review._long_ids(box)  # about as long as real immutable ids
    receipt = await review.tidied(box, plan_store)  # clears what the fake saw
    env = await review.plan_undo(box, plan_store, receipt)
    if name == "undo 100 moves":
        return env
    await review.carry(box, plan_store, env)
    box.graph.seen.clear()
    return await review.plan_undo(box, plan_store, receipt)


@pytest.mark.parametrize("name", list(PLAN_SCENARIOS))
async def test_a_plan_answer_stays_within_its_size_and_request_budget(own_box, name):
    chars, operations = PLAN_SCENARIOS[name]
    env = await _plan_scenario(own_box, name)
    sent = len(envelope.wire(env))
    assert sent <= chars, f"{name}: {sent} characters, budget {chars}"
    assert sent <= envelope.SIZE_CAP and env["trimmed"] is False
    assert own_box.graph.counted <= operations, f"{name}: {own_box.graph.counted} operations"
