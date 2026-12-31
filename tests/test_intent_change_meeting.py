"""``outlook_change_meeting`` (contracts §5.4 change_meeting, §12.9; 7b-2 step 3b): a plan
for one change to one event, and the runner that carries it out.

It emails real people and cancels real meetings, so what these hold, in the order that
matters:

- the summary says exactly what will happen and to how many people, never too few, in at
  most 8 lines of 62 columns, or the plan is refused;
- the event is read again and the plan refused if it changed, row by row of §5.10's table;
- one write per item, never sent twice, and a write whose outcome is unknown stays so;
- a stranger's invitation is never answered in a way that tells them, and "don't tell the
  organizer" sends nothing;
- ``mail_send`` withheld, or ``read_only``, refuses before any request.

``MeetingBox.told`` is who each write would email, as the fake has it: what Outlook.com
really sends is for ``test_live_intent_change_meeting*.py``.
"""

from __future__ import annotations

import asyncio
import copy
import itertools
import json
from datetime import date, datetime, time, timedelta, timezone
from zoneinfo import ZoneInfo

import httpx
import pytest

from outlook_mcp import throttle
from outlook_mcp.config import Config
from outlook_mcp.errors import PermissionDeniedError, PlanRefusedError, ReadOnlyError
from outlook_mcp.intents import act, budget, change_meeting, ids, plans, receipts, store, transport
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.says import PROMPT_WIDTH, SAYS_MAX_LINES, display_width
from outlook_mcp.intents.undo import plan_undo
from outlook_mcp.permissions import CATEGORY_CALENDAR_WRITE, CATEGORY_MAIL_SEND
from tests.approval_prompt_model import drawn_width
from tests.intent_fakes import error, letter, page
from tests.intent_schedule_fakes import HOST, KIDS, PRIMARY, SHARED, MeetingBox, utc
from tests.intent_tidy_fakes import ACCOUNT, NOW, ZONE

TOOL = "outlook_change_meeting"
CARRY_OUT = "outlook_carry_out"
FAR = "outlook_carry_out_far_reaching"
LOADED = frozenset({TOOL, CARRY_OUT, FAR})
CONFIG = Config(timezone=ZONE)
NO_SEND = Config(timezone=ZONE, allow_categories=[CATEGORY_CALENDAR_WRITE])
LONG_ZONE = "America/Argentina/ComodRivadavia"
WHEN = "On Thu 3 Dec 2026, 11:00 to 12:00 (America/Los_Angeles)"
PEOPLE = ("sam@example.com", "kim@example.org")
SENT = "/me/mailFolders/sentitems/messages"
RECEIVED = receipts.CANNOT_UNDO["received"]
ONE = "AAMkEvent001"
EVENT = f"/me/events/{ONE}"


@pytest.fixture(autouse=True)
def no_wait(monkeypatch):
    async def at_once(seconds):
        return None

    # Its wait is a default argument, bound when the module loads.
    for retry in (throttle.send_with_retry, throttle.retry_throttled_subrequests):
        monkeypatch.setitem(retry.__kwdefaults__, "sleep", at_once)


@pytest.fixture
def box(monkeypatch):
    mailbox = MeetingBox()
    mailbox.sent = [letter([HOST, *PEOPLE], sender=ACCOUNT)]
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake
    mailbox.client = fake.graph_client()
    return mailbox


@pytest.fixture
def plan_store():
    return store.PlanStore(clock=lambda: NOW)


async def plan(box, plan_store, do, meeting=ONE, config=CONFIG, **kwargs):
    return await change_meeting.plan_change(
        box.client,
        meeting=meeting,
        do=do,
        config=config,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )


async def carry(box, plan_store, env, *, tool=None, config=CONFIG):
    return await act.carry_out(
        box.client,
        tool=tool or (FAR if env["plan"]["route"] == plans.FAR_REACHING else CARRY_OUT),
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=None,
        config=config,
        account=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
    )


def writes(box) -> list:
    return [s for s in box.graph.operations if s.method != "GET"]


def reply(status: int) -> tuple[int, dict]:
    return status, {"error": {"code": f"E{status}", "message": "lost"}}


def sent_writes(box) -> list[tuple[str, str, object]]:
    return [(w.method, w.path, w.body) for w in writes(box)]


def the_item(env) -> dict:
    (item,) = env["plan"]["items"]
    return item


def result_of(env) -> dict:
    (row,) = env["items"]
    return row


def make(box, case: str) -> None:
    """The event each case changes, always ``AAMkEvent001`` or its series."""
    if case == "meeting":
        box.event(1, subject="Dinner", attendees=PEOPLE)
    elif case == "own":
        box.event(1, subject="Dinner")
    elif case == "series":
        box.series(1, subject="Dinner", attendees=PEOPLE)
    elif case == "own_series":
        box.series(1, subject="Dinner")
    elif case == "invited":
        box.invitation(1, subject="Dinner")
    elif case == "invited_series":
        box.series(1, subject="Dinner", host=HOST)


OCC = "AAMkEvent002"  # the first occurrence of the series `make` builds
MOVE = {"start": "2026-12-04T15:00"}

# One row for each thing a plan can do: the event, the call, the summary whole, who is
# emailed, and the one write the carry-out makes.
CASES = {
    "update_move": (
        "meeting",
        {"do": "update", **MOVE},
        [
            "Can't be undone: email this change to 2 people",
            "Meeting «Dinner»",
            "Was Thu 3 Dec 2026, 11:00 to 12:00",
            "Now Fri 4 Dec 2026, 15:00 to 16:00 (America/Los_Angeles)",
        ],
        list(PEOPLE),
        (
            "PATCH",
            EVENT,
            {
                "start": {"dateTime": "2026-12-04T15:00:00", "timeZone": ZONE},
                "end": {"dateTime": "2026-12-04T16:00:00", "timeZone": ZONE},
            },
        ),
    ),
    "update_own": (
        "own",
        {"do": "update", "title": "Supper", "place": "Cafe"},
        [
            "Change your event",
            "Your event «Dinner»",
            WHEN,
            "Rename it «Supper»",
            "Where: «Cafe»",
        ],
        [],
        ("PATCH", EVENT, {"subject": "Supper", "location": {"displayName": "Cafe"}}),
    ),
    "update_series": (
        "series",
        {"do": "update", "scope": "series", "place": "Cafe"},
        [
            "Can't be undone: email this change to 2 people",
            "Meeting «Dinner»",
            "First on Thu 3 Dec 2026, 11:00 to 12:00 (America/Los_Angeles)",
            "Where: «Cafe»",
            "Every occurrence of the series",
        ],
        list(PEOPLE),
        ("PATCH", EVENT, {"location": {"displayName": "Cafe"}}),
    ),
    "cancel": (
        "meeting",
        {"do": "cancel", "note": "Sorry, ill today"},
        [
            "Can't be undone: cancel it, emailing all 2 attendees",
            "Meeting «Dinner»",
            WHEN,
            "Note: «Sorry, ill today»",
        ],
        list(PEOPLE),
        ("POST", f"{EVENT}/cancel", {"comment": "Sorry, ill today"}),
    ),
    "cancel_series": (
        "series",
        {"do": "cancel", "scope": "series"},
        [
            "Can't be undone: cancel it, emailing all 2 attendees",
            "Meeting «Dinner»",
            "First on Thu 3 Dec 2026, 11:00 to 12:00 (America/Los_Angeles)",
            "Every occurrence of the series",
        ],
        list(PEOPLE),
        ("POST", f"{EVENT}/cancel", {}),
    ),
    "delete": (
        "own",
        {"do": "cancel"},
        ["Can't be undone: delete your event", "Your event «Dinner»", WHEN],
        [],
        ("DELETE", EVENT, None),
    ),
    "skip": (
        "series",
        {"do": "skip", "meeting": OCC},
        [
            "Can't be undone: skip one occurrence, emailing 2 people",
            "One occurrence of «Dinner»",
            WHEN,
        ],
        list(PEOPLE),
        ("POST", f"/me/events/{OCC}/cancel", {}),
    ),
    "skip_own": (
        "own_series",
        {"do": "skip", "meeting": OCC},
        [
            "Can't be undone: delete one occurrence of your event",
            "One occurrence of «Dinner»",
            WHEN,
        ],
        [],
        ("DELETE", f"/me/events/{OCC}", None),
    ),
    "end_series": (
        "series",
        {"do": "end_series", "end_after": "2026-12-11"},
        [
            "Can't be undone: end the series, emailing 2 people",
            "Meeting «Dinner»",
            "First on Thu 3 Dec 2026, 11:00 to 12:00 (America/Los_Angeles)",
            "No occurrence after Fri 11 Dec 2026",
        ],
        list(PEOPLE),
        (
            "PATCH",
            EVENT,
            {
                "recurrence": {
                    "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["thursday"]},
                    "range": {
                        "type": "endDate",
                        "startDate": "2026-12-03",
                        "endDate": "2026-12-11",
                    },
                }
            },
        ),
    ),
    "end_series_own": (
        "own_series",
        {"do": "end_series", "end_after": "2026-12-11"},
        [
            "Can't be undone: end your event's series",
            "Your event «Dinner»",
            "First on Thu 3 Dec 2026, 11:00 to 12:00 (America/Los_Angeles)",
            "No occurrence after Fri 11 Dec 2026",
        ],
        [],
        (
            "PATCH",
            EVENT,
            {
                "recurrence": {
                    "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["thursday"]},
                    "range": {
                        "type": "endDate",
                        "startDate": "2026-12-03",
                        "endDate": "2026-12-11",
                    },
                }
            },
        ),
    ),
    "accept": (
        "invited",
        {"do": "accept", "note": "See you there"},
        [
            "Can't be undone: accept, telling the organizer",
            "Meeting «Dinner»",
            WHEN,
            f"Organizer: {HOST}",
            "Note: «See you there»",
        ],
        [HOST],
        ("POST", f"{EVENT}/accept", {"sendResponse": True, "comment": "See you there"}),
    ),
    "decline_untold": (
        "invited",
        {"do": "decline", "tell_organizer": False},
        [
            "Can't be undone: decline; the organizer is not told",
            "Meeting «Dinner»",
            WHEN,
            f"Organizer: {HOST}",
        ],
        [],
        ("POST", f"{EVENT}/decline", {"sendResponse": False}),
    ),
    "tentative_series": (
        "invited_series",
        {"do": "tentative", "scope": "series", "meeting": OCC},
        [
            "Can't be undone: answer tentative, telling the organizer",
            "Meeting «Dinner»",
            "First on Thu 3 Dec 2026, 11:00 to 12:00 (America/Los_Angeles)",
            f"Organizer: {HOST}",
            "Every occurrence of the series",
        ],
        [HOST],
        ("POST", f"{EVENT}/tentativelyAccept", {"sendResponse": True}),
    ),
    "propose_time": (
        "invited",
        {"do": "propose_time", **MOVE, "length": "30m"},
        [
            "Can't be undone: answer tentative and propose a new time",
            "Meeting «Dinner»",
            "On Thu 3 Dec 2026, 11:00 to 12:00",
            "Proposes Fri 4 Dec 2026, 15:00 to 15:30 (America/Los_Angeles)",
            f"Organizer: {HOST}",
        ],
        [HOST],
        (
            "POST",
            f"{EVENT}/tentativelyAccept",
            {
                "sendResponse": True,
                "proposedNewTime": {
                    "start": {"dateTime": "2026-12-04T15:00:00", "timeZone": ZONE},
                    "end": {"dateTime": "2026-12-04T15:30:00", "timeZone": ZONE},
                },
            },
        ),
    ),
}


# ── Every action: what it says, who it tells, and its one write ───────────


@pytest.mark.parametrize("case", CASES)
async def test_the_plan_says_exactly_what_it_does_and_to_how_many(box, plan_store, case):
    kind, call, says, notify, _ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    assert env["outcome"] == "planned" and writes(box) == []
    assert env["plan"]["says"] == says
    assert the_item(env)["notify"] == notify
    far = bool(notify)
    assert env["plan"]["route"] == (plans.FAR_REACHING if far else plans.MAILBOX)
    needs = [n["category"] for n in env["plan"]["needs"]]
    assert needs == [CATEGORY_CALENDAR_WRITE] + [CATEGORY_MAIL_SEND] * far
    (offer,) = env["next"]
    assert offer["tool"] == (FAR if far else CARRY_OUT)
    assert offer["args"] == {"plan_id": env["plan_id"]}
    assert plan_store.state_of(env["plan_id"]) == store.ISSUED


@pytest.mark.parametrize("case", CASES)
async def test_the_carry_out_is_that_one_write(box, plan_store, case):
    kind, call, _, notify, write = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    done = await carry(box, plan_store, env)
    assert result_of(done)["status"] == "done" and result_of(done)["code"] is None
    assert sent_writes(box) == [write]
    # Whoever the fake emails was counted. What Outlook does is the live test's to show.
    assert frozenset().union(*box.told) <= set(notify)
    assert bool(box.told) is bool(notify)


@pytest.mark.parametrize("case", CASES)
async def test_the_wrong_act_tool_is_refused_before_any_request(box, plan_store, case):
    kind, call, _, notify, _ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    before = len(box.graph.seen)
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env, tool=CARRY_OUT if notify else FAR)
    assert refused.value.code == "plan_wrong_tool" and len(box.graph.seen) == before


# ── Who is counted ────────────────────────────────────────────────────────


async def test_one_patch_per_change_and_notify_sets(box, plan_store):
    """Everyone who could be emailed is counted, whatever changes: the people added and
    removed, and everyone else on the event, also when only people change."""
    make(box, "meeting")
    both = {"add": ["new@example.net"], "remove": ["sam@example.com"]}
    env = await plan(box, plan_store, "update", **both)
    assert env["plan"]["says"] == [
        "Can't be undone: email this change to 3 people",
        "Meeting «Dinner»",
        WHEN,
        "Adds: new@example.net (first time)",
        "Removes: sam@example.com",
    ]
    assert the_item(env)["notify"] == ["new@example.net", "sam@example.com", "kim@example.org"]
    await carry(box, plan_store, env)
    ((method, path, body),) = sent_writes(box)
    assert (method, path, set(body)) == ("PATCH", EVENT, {"attendees"})
    env = await plan(box, plan_store, "update", add=["pat@example.com"], title="Supper", **MOVE)
    assert the_item(env)["notify"] == ["pat@example.com", "kim@example.org", "new@example.net"]
    await carry(box, plan_store, env)
    assert len(writes(box)) == 2
    assert set(sent_writes(box)[-1][2]) == {"subject", "start", "end", "attendees"}


async def test_one_attendee_is_one_attendee(box, plan_store):
    box.event(1, subject="Dinner", attendees=(ACCOUNT, "sam@example.com"))
    env = await plan(box, plan_store, "cancel")
    assert env["plan"]["says"][0] == "Can't be undone: cancel it, emailing 1 attendee"
    env = await plan(box, plan_store, "update", title="Supper")
    assert env["plan"]["says"][0] == "Can't be undone: email this change to 1 person"


async def test_attendee_list_is_recomputed_live(box, plan_store):
    """The list written is the live one, without those removed and with those added; each
    person who stays keeps their name and type, and no response is sent back."""
    make(box, "meeting")
    row = box.events[ONE]
    row["attendees"][1].update(type="optional", status={"response": "accepted"})
    row["attendees"][1]["emailAddress"] = {"address": "Kim@Example.org", "name": "Kim Roe"}
    env = await plan(box, plan_store, "update", add=["pat@example.com"], remove=["SAM@example.com"])
    assert the_item(env)["attendees_removed"] == ["sam@example.com"]
    await carry(box, plan_store, env)
    ((_, _, body),) = sent_writes(box)
    assert body == {
        "attendees": [
            {
                "emailAddress": {"address": "Kim@Example.org", "name": "Kim Roe"},
                "type": "optional",
            },
            {"emailAddress": {"address": "pat@example.com"}, "type": "required"},
        ]
    }
    assert box.events[ONE]["attendees"][0]["status"] == {"response": "accepted"}


@pytest.mark.parametrize(
    "call",
    [
        {"do": "update", **MOVE},
        {"do": "update", "add": ["new@example.net"]},
        {"do": "update", "remove": ["kim@example.org"]},
        {"do": "cancel"},
        {"do": "cancel", "scope": "series"},
        {"do": "end_series", "scope": "series", "end_after": "2026-12-04"},
        {"do": "skip"},
    ],
    ids=["move", "add", "remove", "cancel", "cancel-series", "end", "skip"],
)
async def test_it_counts_who_on_the_meeting_the_user_never_wrote_to(box, plan_store, call):
    """The summary counts everyone emailed; how many of them are new to the user is
    ``understood.new_to_you`` (the rule above §12.7), people being added left out."""
    box.sent = [letter(["sam@example.com"], sender=ACCOUNT)]
    repeats = call.get("scope") == "series" or call["do"] == "skip"
    make(box, "series" if repeats else "meeting")
    env = await plan(box, plan_store, meeting=OCC if repeats else ONE, **call)
    assert env["outcome"] == "planned" and "kim@example.org" in the_item(env)["notify"]
    assert env["understood"]["new_to_you"] == 1


async def test_with_nobody_on_it_there_is_no_one_new_to_count(box, plan_store):
    make(box, "own")
    env = await plan(box, plan_store, "update", title="Supper")
    assert "new_to_you" not in env["understood"]
    assert not [s for s in box.graph.operations if s.path == SENT]


async def test_someone_removed_is_found_whatever_the_case(box, plan_store):
    box.event(1, attendees=("Sam@Example.com", "kim@example.org"))
    env = await plan(box, plan_store, "update", remove=["sam@example.com"])
    await carry(box, plan_store, env)
    ((_, _, body),) = sent_writes(box)
    assert [a["emailAddress"]["address"] for a in body["attendees"]] == ["kim@example.org"]


async def test_removing_everyone_still_emails_them(box, plan_store):
    make(box, "meeting")
    env = await plan(box, plan_store, "update", remove=list(PEOPLE))
    assert env["plan"]["says"][0] == "Can't be undone: email this change to 2 people"
    assert env["plan"]["says"][-1] == "Removes: sam@example.com, kim@example.org"
    await carry(box, plan_store, env)
    assert sent_writes(box)[0][2] == {"attendees": []}


async def test_people_already_there_yourself_and_people_not_there_are_left_out(box, plan_store):
    make(box, "meeting")
    call = {"add": ["sam@example.com", ACCOUNT], "remove": ["pat@example.com"]}
    env = await plan(box, plan_store, "update", **call)
    assert env["outcome"] == "nothing_to_do" and env["plan_id"] is None
    assert env["understood"]["not_invited"] == [
        {"address": "sam@example.com", "why": "already_on_the_event"},
        {"address": ACCOUNT, "why": "your_own_address"},
    ]
    assert env["understood"]["not_on_the_event"] == ["pat@example.com"]


async def test_an_added_lookalike_gets_its_two_lines(box, plan_store):
    make(box, "own")
    env = await plan(box, plan_store, "update", add=["sam@examp1e.com"])
    assert env["plan"]["says"] == [
        "Can't be undone: email this change to 1 person",
        "Your event «Dinner»",
        WHEN,
        "Adds: sam@examp1e.com (lookalike)",
        "Lookalike: sam@examp1e.com",
        "Its domain looks like example.com, which you write to",
    ]


# ── What a change leaves alone, and nothing to do ─────────────────────────


@pytest.mark.parametrize(
    "same",
    [
        {"title": "Dinner"},
        {"start": "2026-12-03T11:00"},
        {"start": "2026-12-03T11:00", "length": "1h"},
        {"end": "2026-12-03T12:00"},
        {"place": "Cafe"},
        {"title": "Dinner", "start": "2026-12-03T11:00", "place": "Cafe", "add": [PEOPLE[0]]},
    ],
    ids=["title", "start", "start-length", "end", "place", "all"],
)
async def test_an_event_already_as_asked_is_nothing_to_do(box, plan_store, same):
    box.event(1, subject="Dinner", attendees=PEOPLE, location="Cafe")
    env = await plan(box, plan_store, "update", **same)
    assert env["outcome"] == "nothing_to_do" and env["plan"] is None and env["plan_id"] is None
    assert "nothing to change" in env["understood"]["why"] and env["next"] == []


async def test_only_what_changes_is_in_the_plan_and_the_patch(box, plan_store):
    box.event(1, subject="Dinner", attendees=PEOPLE, location="Cafe")
    env = await plan(
        box, plan_store, "update", title="Dinner", place="Bar", start="2026-12-03T11:00"
    )
    assert "Now" not in " ".join(env["plan"]["says"])
    assert env["plan"]["says"][3:] == ["Where: «Bar»"]
    await carry(box, plan_store, env)
    assert sent_writes(box) == [("PATCH", EVENT, {"location": {"displayName": "Bar"}})]


@pytest.mark.parametrize(
    ("times", "now"),
    [
        ({"start": "2026-12-04T09:00"}, "Now Fri 4 Dec 2026, 09:00 to 10:00"),
        ({"length": "2h"}, "Now Thu 3 Dec 2026, 11:00 to 13:00"),
        ({"end": "2026-12-03T11:30"}, "Now Thu 3 Dec 2026, 11:00 to 11:30"),
        (
            {"start": "2026-12-04T22:00", "end": "2026-12-05T01:00"},
            "Now from Fri 4 Dec 2026 22:00 to Sat 5 Dec 2026 01:00",
        ),
    ],
)
async def test_a_time_not_given_is_the_events_own(box, plan_store, times, now):
    make(box, "meeting")
    env = await plan(box, plan_store, "update", **times)
    says = env["plan"]["says"]
    assert says[2] == "Was Thu 3 Dec 2026, 11:00 to 12:00" and says[3].startswith(now)
    # The zone is on the last time line, or on its own right after.
    assert says[3] == f"{now} ({ZONE})" or says[4] == f"Times in {ZONE}"


async def test_a_new_time_says_what_it_overlaps_on_the_events_own_calendar(box, plan_store):
    box.event(1, subject="Dinner", attendees=PEOPLE, cal=KIDS)
    box.event(2, subject="SECRET one", start=24 * 60 + 360, cal=KIDS)
    box.event(3, subject="SECRET two", start=24 * 60 + 390, cal=KIDS)
    box.event(4, subject="Elsewhere", start=24 * 60 + 360, cal=PRIMARY)
    env = await plan(box, plan_store, "update", **MOVE)
    assert env["plan"]["says"][-1] == "Overlaps 2 other events"
    (shown,) = env["sections"]
    assert [i["id"] for i in shown["items"]] == ["AAMkEvent002", "AAMkEvent003"]
    assert "SECRET" not in json.dumps(env["plan"])
    # The event itself is never one of them.
    env = await plan(box, plan_store, "update", start="2026-12-03T11:30")
    assert not [line for line in env["plan"]["says"] if "Overlaps" in line]


async def test_a_proposed_time_says_what_it_overlaps(box, plan_store):
    make(box, "invited")
    box.event(2, start=24 * 60 + 360)
    env = await plan(box, plan_store, "propose_time", **MOVE)
    assert env["plan"]["says"][-1] == "Overlaps 1 other event"


async def test_a_plan_without_a_new_time_looks_for_no_overlap_and_claims_none(box, plan_store):
    make(box, "meeting")
    env = await plan(box, plan_store, "cancel")
    assert env["sections"] == []
    # The one view read is where the event itself is looked for.
    (view,) = [s for s in box.graph.operations if s.path.endswith("calendarView")]
    assert view.params["$select"] == "id,seriesMasterId"


# ── Answering, and telling nobody ─────────────────────────────────────────


@pytest.mark.parametrize("do", ["accept", "decline", "tentative"])
async def test_send_response_false_path(box, plan_store, do):
    """Don't tell the organizer: nobody in ``notify``, no ``mail_send`` needed, the
    mailbox act tool, ``sendResponse: false`` on the wire, and nobody emailed."""
    make(box, "invited")
    env = await plan(box, plan_store, do, tell_organizer=False)
    item = the_item(env)
    assert item["send_response"] is False and item["notify"] == []
    assert [n["category"] for n in env["plan"]["needs"]] == [CATEGORY_CALENDAR_WRITE]
    assert env["plan"]["says"][0].endswith("; the organizer is not told")
    assert sum("not told" in line for line in env["plan"]["says"]) == 1  # said once
    done = await carry(box, plan_store, env, tool=CARRY_OUT, config=NO_SEND)
    assert result_of(done)["status"] == "done" and box.told == []
    ((_, _, body),) = sent_writes(box)
    assert body == {"sendResponse": False}
    assert done["receipt"] is None


@pytest.mark.parametrize("do", ["accept", "decline", "tentative"])
async def test_an_answer_always_writes_send_response(box, plan_store, do):
    """Left out, Graph sends one."""
    make(box, "invited")
    await carry(box, plan_store, await plan(box, plan_store, do))
    ((_, _, body),) = sent_writes(box)
    assert body == {"sendResponse": True} and box.told == [frozenset({HOST})]


@pytest.mark.parametrize(
    ("do", "response"),
    [
        ("accept", "accepted"),
        ("decline", "declined"),
        ("tentative", "tentativelyAccepted"),
    ],
)
async def test_an_answer_already_given_is_nothing_to_do(box, plan_store, do, response):
    box.invitation(1, response=response)
    env = await plan(box, plan_store, do)
    assert env["outcome"] == "nothing_to_do" and env["plan_id"] is None
    others = {"accepted", "declined", "tentativelyAccepted"} - {response}
    box.events[ONE]["responseStatus"]["response"] = sorted(others)[0]
    assert (await plan(box, plan_store, do))["outcome"] == "planned"


async def test_a_proposal_falls_back_to_declining_when_proposals_are_off(box, plan_store):
    make(box, "invited")
    box.events[ONE]["allowNewTimeProposals"] = False
    env = await plan(box, plan_store, "propose_time", note="Friday at 3?", **MOVE)
    assert env["plan"]["says"] == [
        "Can't be undone: decline, telling the organizer",
        "Meeting «Dinner»",
        WHEN,
        f"Organizer: {HOST}",
        "Note: «Friday at 3?»",
        "Proposals are off, so this declines instead",
    ]
    item = the_item(env)
    assert item["action"] == "decline" and item["proposed"] is None
    assert item["warnings"] == ["no_new_time_proposals"]
    assert "proposals off" in env["understood"]["proposal"]
    await carry(box, plan_store, env)
    assert sent_writes(box) == [
        ("POST", f"{EVENT}/decline", {"sendResponse": True, "comment": "Friday at 3?"})
    ]


async def test_proposing_the_time_it_already_has_is_refused(box, plan_store):
    make(box, "invited")
    with pytest.raises(ValueError, match="time already"):
        await plan(box, plan_store, "propose_time", start="2026-12-03T11:00")


# ── A stranger's invitation (§2.5) ────────────────────────────────────────


@pytest.mark.parametrize("response", ["none", "notResponded", "accepted", "tentativelyAccepted"])
@pytest.mark.parametrize("do", ["accept", "decline", "tentative", "propose_time"])
async def test_a_stranger_is_never_told_an_answer(box, plan_store, do, response):
    """Whatever the invitation was answered before: an accepted one from a stranger is
    still a stranger's."""
    box.invitation(1, host="stranger@example.net", response=response)
    times = MOVE if do == "propose_time" else {}
    with pytest.raises(ValueError, match="You haven't written to this organizer") as refused:
        await plan(box, plan_store, do, **times)
    assert "tell_organizer: false" in str(refused.value)
    assert writes(box) == [] and len(plan_store._entries) == 0


async def test_a_stranger_can_be_answered_without_telling_them(box, plan_store):
    box.invitation(1, host="stranger@example.net", subject="Dinner")
    env = await plan(box, plan_store, "decline", tell_organizer=False)
    assert env["plan"]["says"] == [
        "Can't be undone: decline; the organizer is not told",
        "Meeting «Dinner»",
        WHEN,
        "Organizer: stranger@example.net",
        "You haven't written to this organizer",
    ]
    await carry(box, plan_store, env)
    assert sent_writes(box) == [("POST", f"{EVENT}/decline", {"sendResponse": False})]
    assert box.told == []


@pytest.mark.parametrize("told", [{}, {"tell_organizer": False}], ids=["told", "untold"])
async def test_an_organizer_whose_address_cannot_be_read_is_never_answered(box, plan_store, told):
    """Nothing can say who they are, so nothing is planned."""
    box.invitation(1, host="Host <host@example.com>")
    with pytest.raises(ValueError, match="no address this server can read"):
        await plan(box, plan_store, "accept", **told)
    assert len(plan_store._entries) == 0


async def test_what_an_undo_receipt_cannot_hold_is_refused_before_anyone_approves(box, plan_store):
    make(box, "own")
    box.events[ONE]["location"] = {"displayName": "Room " + "🏢" * 16_000}
    with pytest.raises(ValueError, match="couldn't be undone"):
        await plan(box, plan_store, "update", place="Cafe")
    assert len(plan_store._entries) == 0


async def test_proposals_off_never_tells_a_stranger_by_declining(box, plan_store):
    box.invitation(1, host="stranger@example.net")
    box.events[ONE]["allowNewTimeProposals"] = False
    with pytest.raises(ValueError, match="You haven't written to this organizer"):
        await plan(box, plan_store, "propose_time", **MOVE)


async def test_a_lookalike_of_someone_you_write_to_is_a_stranger(box, plan_store):
    box.invitation(1, host="host@examp1e.com")
    with pytest.raises(ValueError, match="You haven't written to this organizer"):
        await plan(box, plan_store, "accept")


async def test_an_older_letter_makes_the_organizer_known(box, plan_store, monkeypatch):
    """Q7: one search for exactly this address when the sent table doesn't hold it. A
    reply naming another address is not a letter to this one."""
    from outlook_mcp.intents.people import build_sent_table

    async def no_table(self, pages=3):
        return build_sent_table([], signed_in=ACCOUNT)

    monkeypatch.setattr("outlook_mcp.intents.resolver.Lookup.sent_table", no_table)
    make(box, "invited")
    assert (await plan(box, plan_store, "accept"))["outcome"] == "planned"
    searched = [s.search for s in box.graph.operations if s.path == SENT]
    assert searched == [f'"recipients:{HOST}"']
    box.graph.on(SENT, lambda seen, match: {"value": [letter(["other@example.com"])]})
    with pytest.raises(ValueError, match="You haven't written"):
        await plan(box, plan_store, "accept")


async def test_a_failed_read_of_sent_mail_plans_nothing(box, plan_store):
    """It can't be told whether the organizer is a stranger, so nothing is planned."""
    from outlook_mcp.errors import GraphAPIError

    make(box, "invited")
    box.graph.on(SENT, lambda seen, match: error(503, "ServiceUnavailable"))
    with pytest.raises(GraphAPIError):
        await plan(box, plan_store, "accept")
    assert len(plan_store._entries) == 0


# ── mail_send withheld, and the gates (D5) ────────────────────────────────


async def test_without_mail_send_an_answer_is_planned_untold(box, plan_store):
    make(box, "invited")
    env = await plan(box, plan_store, "accept", config=NO_SEND)
    assert env["outcome"] == "planned" and env["plan"]["route"] == plans.MAILBOX
    assert env["plan"]["says"][0] == "Can't be undone: accept; the organizer is not told"
    assert env["understood"]["told"] == "allow_categories withholds mail_send"
    await carry(box, plan_store, env, tool=CARRY_OUT, config=NO_SEND)
    assert box.told == []
    with pytest.raises(ValueError, match="only a response carries a note"):
        await plan(box, plan_store, "decline", config=NO_SEND, note="Sorry")


BLOCKED = {
    "propose_time": ("invited", {"do": "propose_time", **MOVE}),
    "proposals_off": ("proposals_off", {"do": "propose_time", **MOVE}),
    "cancel": ("meeting", {"do": "cancel"}),
    "update": ("meeting", {"do": "update", "title": "Supper"}),
    "update_people": ("own", {"do": "update", "add": ["sam@example.com"]}),
    "skip": ("series", {"do": "skip", "meeting": OCC}),
    "end_series": ("series", {"do": "end_series", "end_after": "2026-12-11"}),
}


@pytest.mark.parametrize("case", BLOCKED)
async def test_without_mail_send_what_emails_is_blocked_and_not_stored(box, plan_store, case):
    kind, call = BLOCKED[case]
    make(box, "invited" if kind == "proposals_off" else kind)
    if kind == "proposals_off":
        box.events[ONE]["allowNewTimeProposals"] = False
    env = await plan(box, plan_store, config=NO_SEND, **call)
    assert env["outcome"] == "blocked" and env["plan_id"] is None and env["next"] == []
    assert env["plan"]["blocked"]["missing"] and len(plan_store._entries) == 0
    assert writes(box) == []


@pytest.mark.parametrize(
    ("config", "refusal"),
    [(NO_SEND, PermissionDeniedError), (Config(timezone=ZONE, read_only=True), ReadOnlyError)],
    ids=["no-mail-send", "read-only"],
)
@pytest.mark.parametrize("case", [c for c in CASES if CASES[c][3]])
async def test_the_gates_refuse_before_any_request(box, plan_store, case, config, refusal):
    """Every action that emails, planned while it was allowed."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    before = len(box.graph.seen)
    with pytest.raises(refusal):
        await carry(box, plan_store, env, config=config)
    assert len(box.graph.seen) == before
    assert plan_store.state_of(env["plan_id"]) == store.ISSUED


@pytest.mark.parametrize(
    ("config", "refusal"),
    [
        (Config(timezone=ZONE, allow_categories=[CATEGORY_MAIL_SEND]), PermissionDeniedError),
        (Config(timezone=ZONE, read_only=True), ReadOnlyError),
    ],
    ids=["no-calendar-write", "read-only"],
)
@pytest.mark.parametrize("case", CASES)
async def test_calendar_write_is_gated_before_any_request(box, plan_store, case, config, refusal):
    """On either route, what emails nobody included."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    before = len(box.graph.seen)
    with pytest.raises(refusal):
        await carry(box, plan_store, env, config=config)
    assert len(box.graph.seen) == before
    assert plan_store.state_of(env["plan_id"]) == store.ISSUED


# ── Refused when planning ─────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("call", "says"),
    [
        ({"do": "move"}, "do is one of"),
        ({"do": "cancel", "scope": "all"}, "scope is occurrence or series"),
        ({"do": "cancel", "meeting": "my dinner on Friday"}, 'outlook_find(kind="event")'),
        ({"do": "cancel", "meeting": ""}, 'outlook_find(kind="event")'),
        ({"do": "update"}, "Say what to change"),
        ({"do": "update", "add": []}, "Say what to change"),
        ({"do": "cancel", "title": "x"}, "title goes with do: update, not cancel"),
        ({"do": "cancel", **MOVE}, "start goes with do: update or propose_time, not cancel"),
        ({"do": "accept", "add": ["a@example.com"]}, "add goes with do: update"),
        ({"do": "accept", "remove": ["a@example.com"]}, "remove goes with do: update"),
        ({"do": "propose_time", **MOVE, "place": "x"}, "place goes with do: update"),
        ({"do": "cancel", "length": "1h"}, "length goes with do: update or propose_time"),
        ({"do": "cancel", "end": "2026-12-04T15:00"}, "end goes with do: update or propose_time"),
        ({"do": "update", "end_after": "2026-12-11"}, "end_after goes with do: end_series"),
        ({"do": "update", "title": "x", "note": "hi"}, "Outlook sends no note with update"),
        (
            {"do": "end_series", "end_after": "2026-12-11", "note": "hi"},
            "Outlook sends no note with end_series",
        ),
        ({"do": "end_series"}, "end_series needs end_after"),
        ({"do": "end_series", "end_after": "next Friday"}, "end_after is the series' last date"),
        ({"do": "end_series", "end_after": "2026-12-02"}, "end_after is before today"),
        ({"do": "end_series", "end_after": "2026-13-41"}, "end_after"),
        ({"do": "propose_time"}, "propose_time needs start"),
        ({"do": "propose_time", "length": "1h"}, "propose_time needs start"),
        ({"do": "propose_time", **MOVE, "scope": "series"}, "one occurrence"),
        ({"do": "skip", "scope": "series"}, "skip takes one occurrence"),
        ({"do": "update", "scope": "series", **MOVE}, "doesn't move a whole series"),
        ({"do": "update", "scope": "series", "length": "2h"}, "doesn't move a whole series"),
        ({"do": "update", **MOVE, "end": "2026-12-04T16:00", "length": "1h"}, "not both"),
        ({"do": "update", "start": "2026-12-04"}, "start"),
        ({"do": "update", "start": "2026-11-30T10:00"}, "start is before today"),
        ({"do": "update", "add": ["Sam Lee"]}, 'outlook_find(kind="person")'),
        ({"do": "update", "remove": ["Sam Lee"]}, 'outlook_find(kind="person")'),
        (
            {"do": "update", "add": ["a@example.com"], "remove": ["A@example.com"]},
            "in add and in remove",
        ),
        ({"do": "update", "title": "x", "tell_organizer": False}, "tell_organizer is for"),
        ({"do": "cancel", "tell_organizer": False}, "tell_organizer is for"),
        ({"do": "propose_time", **MOVE, "tell_organizer": False}, "sent to the organizer"),
        ({"do": "accept", "tell_organizer": False, "note": "hi"}, "Only a response carries"),
        ({"do": "cancel", "note": "x" * 2001}, "2,001 characters; at most 2,000"),
        ({"do": "cancel", "note": "a\x07b"}, "control characters"),
        ({"do": "cancel", "note": 7}, "note must be text"),
        ({"do": "update", "title": " "}, "title must not be empty"),
        ({"do": "update", "place": ""}, "place must not be empty"),
    ],
)
async def test_arguments_are_refused_before_any_request(box, plan_store, call, says):
    make(box, "meeting")
    with pytest.raises(ValueError) as refused:
        await plan(box, plan_store, **call)
    assert says in str(refused.value)
    assert box.graph.seen == []


async def test_fifty_people_are_the_most_one_plan_adds(box, plan_store):
    with pytest.raises(ValueError, match="50"):
        await plan(box, plan_store, "update", add=[f"p{n}@example.com" for n in range(51)])
    assert box.graph.seen == []


@pytest.mark.parametrize(
    ("do", "extra"),
    [("accept", {}), ("decline", {}), ("tentative", {}), ("propose_time", MOVE)],
)
async def test_your_own_meeting_has_nothing_to_answer(box, plan_store, do, extra):
    make(box, "meeting")
    with pytest.raises(ValueError, match="You organize this event"):
        await plan(box, plan_store, do, **extra)


@pytest.mark.parametrize(
    ("do", "extra"),
    [
        ("update", {"title": "x"}),
        ("cancel", {}),
        ("skip", {}),
        ("end_series", {"end_after": "2026-12-11"}),
    ],
)
async def test_someone_elses_meeting_is_not_yours_to_change(box, plan_store, do, extra):
    """The refusal says who organizes it."""
    box.series(1, host=HOST)
    with pytest.raises(ValueError, match=f"{HOST} organizes this meeting"):
        await plan(box, plan_store, do, meeting=OCC, **extra)
    assert writes(box) == []


@pytest.mark.parametrize("kind", ["meeting", "own", "invited"])
async def test_an_event_on_someone_elses_calendar_is_refused(box, plan_store, kind):
    make(box, kind)
    box.events[ONE]["_calendar"] = SHARED
    do = "accept" if kind == "invited" else "cancel"
    with pytest.raises(ValueError, match="Change it in Outlook"):
        await plan(box, plan_store, do)
    assert writes(box) == [] and len(plan_store._entries) == 0


async def test_a_calendar_that_cannot_be_read_is_someone_elses(box, plan_store):
    make(box, "meeting")
    box.graph.on(r"/me/calendarView", lambda s, m: error(403, "ErrorAccessDenied"))
    with pytest.raises(ValueError, match="Change it in Outlook"):
        await plan(box, plan_store, "cancel")


@pytest.mark.parametrize(
    ("field", "value", "says"),
    [
        ("isCancelled", True, "was cancelled"),
        ("isAllDay", True, "lasts all day"),
        ("attendees", None, "without its attendees"),
        ("attendees", [{"emailAddress": {"name": "Nobody"}}], "can't be read"),
        ("@odata.etag", None, "without its version"),
    ],
)
@pytest.mark.parametrize("kind", ["meeting", "invited"])
async def test_an_event_it_cannot_change_faithfully_is_refused(
    box, plan_store, kind, field, value, says
):
    make(box, kind)
    box.events[ONE][field] = value
    with pytest.raises(ValueError, match=says):
        await plan(box, plan_store, "accept" if kind == "invited" else "cancel")


@pytest.mark.parametrize(
    "answer",
    [error(404, "ErrorItemNotFound"), error(400, "ErrorInvalidIdMalformed"), {"value": []}],
    ids=["gone", "no-id", "a-list"],
)
async def test_an_id_that_is_no_events_says_where_to_find_one(box, plan_store, answer):
    box.graph.on(r"/me/events/([^/]+)", lambda s, m: answer)
    with pytest.raises(ValueError, match=r'outlook_find\(kind="event"\)'):
        await plan(box, plan_store, "cancel")


@pytest.mark.parametrize("subject", ["Din\u200dner", "«Dinner»"])
async def test_a_title_taken_as_the_events_own_renames_nothing_and_says_so(
    box, plan_store, subject
):
    """As schedule (round 2 of #299, F4): the two differ only in what the summary hides."""
    box.event(1, subject=subject)
    same = await plan(box, plan_store, "update", title="Dinner")
    assert same["outcome"] == "nothing_to_do" and "isn't renamed" in same["understood"]["title"]
    moved = await plan(box, plan_store, "update", title="Dinner", **MOVE)
    assert the_item(moved)["agent_wrote"]["title"] is None
    assert "isn't renamed" in moved["understood"]["title"]
    assert not any(line.startswith("Rename") for line in moved["plan"]["says"])


async def test_a_title_the_summary_cannot_show_is_refused(box, plan_store):
    """Only as the event's own title, unchanged, does one pass."""
    box.event(1, subject="Din\u202ener")
    with pytest.raises(ValueError, match="U\\+202E"):
        await plan(box, plan_store, "update", title="Sup\u202eper", **MOVE)
    with pytest.raises(ValueError, match="title"):
        await plan(box, plan_store, "update", title="\u202e", **MOVE)
    kept = await plan(box, plan_store, "update", title="Din\u202ener", **MOVE)
    assert the_item(kept)["agent_wrote"]["title"] is None


@pytest.mark.parametrize(
    "call, says",
    [
        ({"end": "2026-12-03T10:30"}, "end must be after start"),
        ({"end": "2026-12-18T11:30"}, "at most 14 days"),
    ],
)
async def test_a_new_time_is_a_real_span(box, plan_store, call, says):
    make(box, "meeting")
    with pytest.raises(ValueError, match=says):
        await plan(box, plan_store, "update", **call)
    assert len(plan_store._entries) == 0


async def test_a_note_needs_someone_to_read_it(box, plan_store):
    box.series(1)
    box.event(9)
    for call in ({"do": "cancel", "meeting": "AAMkEvent009"}, {"do": "skip", "meeting": OCC}):
        with pytest.raises(ValueError, match="Nobody else is on this event"):
            await plan(box, plan_store, note="Sorry", **call)


# ── Series ────────────────────────────────────────────────────────────────


async def test_cancelling_one_occurrence_is_skipping_it(box, plan_store):
    """Not "cancel it": the rest of the series stays."""
    make(box, "series")
    env = await plan(box, plan_store, "cancel", meeting=OCC, note="Not this week")
    assert the_item(env)["action"] == "skip"
    assert env["plan"]["says"][0] == "Can't be undone: skip one occurrence, emailing 2 people"
    await carry(box, plan_store, env)
    assert sent_writes(box) == [("POST", f"/me/events/{OCC}/cancel", {"comment": "Not this week"})]
    assert ONE in box.events and OCC not in box.events


async def test_moving_one_occurrence_leaves_the_series(box, plan_store):
    make(box, "series")
    env = await plan(box, plan_store, "update", meeting=OCC, **MOVE)
    assert env["plan"]["says"][1] == "One occurrence of «Dinner»"
    assert "Every occurrence of the series" not in env["plan"]["says"]
    await carry(box, plan_store, env)
    assert [w[1] for w in sent_writes(box)] == [f"/me/events/{OCC}"]


async def test_series_scope_finds_the_master_from_an_occurrence(box, plan_store):
    make(box, "series")
    env = await plan(box, plan_store, "cancel", meeting=OCC, scope="series")
    assert the_item(env)["event"]["id"] == ONE and the_item(env)["scope"] == "series"


REST = "Outlook marks the rest of the series tentative"
MAYBE = "Outlook may mark the rest of the series tentative"
ONE_DAY = {
    "accept": "Can't be undone: accept, telling the organizer",
    "tentative": "Can't be undone: answer tentative, telling the organizer",
    "propose_time": "Can't be undone: answer tentative and propose a new time",
}


def rest_lines(env) -> list[str]:
    return [line for line in env["plan"]["says"] if line.startswith("Outlook ")]


def master_reads(box) -> list:
    """The reads of the series for its answer alone."""
    return [r for r in box.graph.operations if r.params.get("$select") == "responseStatus"]


@pytest.mark.parametrize("do", ONE_DAY)
async def test_answering_one_occurrence_says_what_outlook_does_to_the_rest(box, plan_store, do):
    """In a series nobody has answered: said before the note, and it is what happens."""
    make(box, "invited_series")
    env = await plan(box, plan_store, do, OCC, note="Hi", **(MOVE if do == "propose_time" else {}))
    says = env["plan"]["says"]
    assert says[:2] == [ONE_DAY[do], "One occurrence of «Dinner»"]
    assert says[-3:] == [f"Organizer: {HOST}", REST, "Note: «Hi»"]
    (read,) = master_reads(box)
    assert read.path == EVENT and read.in_batch  # with the first page of sent mail
    await carry(box, plan_store, env)
    others = [r for ref, r in box.events.items() if ref != OCC]
    assert {r["responseStatus"]["response"] for r in others} == {"tentativelyAccepted"}


NO_REST = {
    "declined": ("decline", "notResponded", {"meeting": OCC}, 0),
    "the whole series": ("accept", "notResponded", {"meeting": OCC, "scope": "series"}, 0),
    "answered": ("accept", "tentativelyAccepted", {"meeting": OCC}, 1),
}


@pytest.mark.parametrize(("do", "response", "call", "read"), NO_REST.values(), ids=NO_REST)
async def test_nothing_is_said_of_the_rest_when_nothing_happens_to_it(
    box, plan_store, do, response, call, read
):
    box.series(1, subject="Dinner", host=HOST, response=response)
    env = await plan(box, plan_store, do, **call)
    assert env["outcome"] == "planned" and rest_lines(env) == []
    assert len(master_reads(box)) == read


async def test_an_answer_that_changes_nothing_reads_no_series(box, plan_store):
    """One event; a proposal the organizer turned off, which declines; and an occurrence
    answered that way already."""
    make(box, "invited")
    await plan(box, plan_store, "accept")
    box.events.clear()
    make(box, "invited_series")
    box.events[OCC]["allowNewTimeProposals"] = False
    env = await plan(box, plan_store, "propose_time", OCC, note="Friday?", **MOVE)
    assert the_item(env)["action"] == "decline" and rest_lines(env) == []
    box.events[OCC]["responseStatus"] = {"response": "accepted"}
    assert (await plan(box, plan_store, "accept", OCC))["outcome"] == "nothing_to_do"
    assert master_reads(box) == []


@pytest.mark.parametrize(
    "reply",
    [error(503, "ServiceUnavailable"), {"id": ONE}, {"responseStatus": {"response": "someday"}}],
    ids=["not read", "no answer in it", "no answer it knows"],
)
async def test_a_series_it_cannot_read_may_change(box, plan_store, reply):
    make(box, "invited_series")
    read = type(box)._get_event
    box.graph.on(
        r"/me/events/([^/]+)",
        lambda seen, match: reply if match.group(1) == ONE else read(box, seen, match),
    )
    env = await plan(box, plan_store, "accept", OCC)
    assert rest_lines(env) == [MAYBE]
    assert the_item(env)["series_response"] == "unread"


async def test_an_occurrence_whose_series_is_not_named_may_change_one(box, plan_store):
    make(box, "invited_series")
    box.events[OCC]["seriesMasterId"] = None
    env = await plan(box, plan_store, "accept", OCC)
    assert rest_lines(env) == [MAYBE] and master_reads(box) == []


async def test_the_series_id_is_never_taken_for_one_occurrence(box, plan_store):
    """Its id with the default scope would change every occurrence unsaid."""
    make(box, "series")
    for call in ({"do": "cancel"}, {"do": "update", "title": "x"}, {"do": "skip"}):
        with pytest.raises(ValueError, match="whole series'"):
            await plan(box, plan_store, **call)
    box.events.clear()
    make(box, "invited_series")
    with pytest.raises(ValueError, match="whole series'"):
        await plan(box, plan_store, "accept")


async def test_an_event_that_does_not_repeat_has_no_series(box, plan_store):
    make(box, "meeting")
    for call in (
        {"do": "cancel", "scope": "series"},
        {"do": "end_series", "end_after": "2026-12-11"},
        {"do": "skip"},
    ):
        with pytest.raises(ValueError, match="doesn't repeat"):
            await plan(box, plan_store, **call)


@pytest.mark.parametrize("which", ["exceptionOccurrences", "cancelledOccurrences"])
async def test_a_series_with_edits_is_not_ended(box, plan_store, which):
    """Outlook would put every edited and deleted occurrence back (measured live)."""
    make(box, "series")
    edited = {"id": "AAMkEvent050", "attendees": box.events[ONE]["attendees"]}
    box.events[ONE][which] = [edited] if which.startswith("ex") else ["OID.x.2026-12-10"]
    with pytest.raises(ValueError, match="1 edited or deleted occurrence,"):
        await plan(box, plan_store, "end_series", end_after="2026-12-11")


async def test_a_series_read_without_its_edits_is_refused(box, plan_store):
    make(box, "series")
    del box.events[ONE]["cancelledOccurrences"]
    for call in ({"do": "end_series", "end_after": "2026-12-11"}, {"do": "cancel"}):
        with pytest.raises(ValueError, match="without its edited and deleted occurrences"):
            await plan(box, plan_store, scope="series", **call)


@pytest.mark.parametrize(
    ("broken", "says"),
    [
        (lambda box: box.events[ONE].update(recurrence=None), "without its pattern"),
        (lambda box: box.events[ONE].update(recurrence={"pattern": {}}), "without its pattern"),
        (lambda box: box.events[OCC].update(seriesMasterId=None), "without its series"),
        (lambda box: box.events[OCC].pop("seriesMasterId"), "without its series"),
        (lambda box: box.events[ONE].update(type="singleInstance"), "other than the series"),
        (lambda box: box.fail.update({("GET", f"{EVENT}/instances"): reply(500)}), "lost"),
        (
            # All but the one occurrence the series' calendar is found by.
            lambda box: box.graph.on(
                f"{EVENT}/instances",
                lambda s, m: page(
                    [dict(box.events[OCC]) if s.params["$top"] == "1" else {"id": "x"}]
                ),
            ),
            "without its time",
        ),
    ],
    ids=[
        "no-pattern",
        "half-a-pattern",
        "no-master",
        "no-master-key",
        "not-a-series",
        "no-instances",
        "an-occurrence-without-a-start",
    ],
)
async def test_a_series_that_cannot_be_read_whole_is_not_ended(box, plan_store, broken, says):
    from outlook_mcp.errors import GraphAPIError

    make(box, "series")
    broken(box)
    with pytest.raises((ValueError, GraphAPIError), match=says):
        await plan(
            box, plan_store, "end_series", meeting=OCC, scope="series", end_after="2026-12-11"
        )
    assert len(plan_store._entries) == 0


@pytest.mark.parametrize(
    ("change", "says"),
    [
        ({"isCancelled": True}, "was cancelled"),
        ({"isAllDay": True}, "lasts all day"),
        ({"isOrganizer": False}, "organizes this meeting"),
    ],
    ids=["cancelled", "all-day", "someone-elses"],
)
async def test_the_series_itself_is_checked_when_an_occurrence_names_it(
    box, plan_store, change, says
):
    """The occurrence read fine: what the plan would change is its series."""
    make(box, "series")
    box.events[ONE].update(change)
    with pytest.raises(ValueError, match=says):
        await plan(box, plan_store, "cancel", meeting=OCC, scope="series")


EDITS = {
    "edited": {"exceptionOccurrences": [{"id": "x", "attendees": []}]},
    "deleted": {"cancelledOccurrences": ["OID.x.2026-12-10"]},
}


@pytest.mark.parametrize("edits", EDITS)
@pytest.mark.parametrize("who", [{"add": ["pat@example.com"]}, {"remove": [PEOPLE[0]]}])
async def test_people_stay_as_they_are_on_a_series_with_edits(box, plan_store, who, edits):
    """Unmeasured: Outlook could put the edited and deleted occurrences back. Its title
    and place keep them (measured live), so those can change."""
    make(box, "series")
    box.events[ONE].update(copy.deepcopy(EDITS[edits]))
    with pytest.raises(ValueError, match="1 edited or deleted occurrence, and whether"):
        await plan(box, plan_store, "update", scope="series", **who)
    for call in ({"title": "Supper"}, {"place": "Cafe"}):
        assert (await plan(box, plan_store, "update", scope="series", **call))["plan_id"]


@pytest.mark.parametrize("edits", EDITS)
async def test_an_occurrence_edited_since_refuses_new_people_and_not_a_place(
    box, plan_store, edits
):
    make(box, "series")
    asked = {"scope": "series", "add": ["pat@example.com"]}
    people = await plan(box, plan_store, "update", **asked)
    place = await plan(box, plan_store, "update", scope="series", place="Cafe")
    box.events[ONE].update(copy.deepcopy(EDITS[edits]))
    with pytest.raises(PlanRefusedError, match="edited or deleted"):
        await carry(box, plan_store, people)
    assert writes(box) == []
    assert result_of(await carry(box, plan_store, place))["status"] == "done"


@pytest.mark.parametrize("call", [{"do": "cancel"}, {"do": "update", "title": "Supper"}])
async def test_an_occurrence_with_other_people_stops_a_series_change(box, plan_store, call):
    """The count would be too low: nothing in the plan names them."""
    make(box, "series")
    row = {"id": "x", "attendees": [{"emailAddress": {"address": "guest@example.net"}}]}
    box.events[ONE]["exceptionOccurrences"] = [row]
    with pytest.raises(ValueError, match="everyone it would email"):
        await plan(box, plan_store, scope="series", **call)
    row["attendees"] = [{"emailAddress": {"address": "SAM@example.com"}}]
    assert (await plan(box, plan_store, scope="series", **call))["outcome"] == "planned"


@pytest.mark.parametrize(
    ("end_after", "outcome"),
    [
        ("2026-12-03", "planned"),  # today's occurrence is the last one
        ("2026-12-23", "planned"),
        ("2026-12-24", "nothing_to_do"),  # its fourth and last is that day
        ("2027-06-01", "nothing_to_do"),  # never a longer series
    ],
)
async def test_ending_a_series_drops_something_or_there_is_nothing_to_do(
    box, plan_store, end_after, outcome
):
    make(box, "series")
    env = await plan(box, plan_store, "end_series", end_after=end_after)
    assert env["outcome"] == outcome and (env["plan_id"] is None) is (outcome != "planned")


async def test_a_series_with_an_end_date_is_ended_earlier(box, plan_store):
    """Most series have one: the plan keeps the date it replaces."""
    make(box, "series")
    box.events[ONE]["recurrence"]["range"].update(type="endDate", endDate="2026-12-24")
    env = await plan(box, plan_store, "end_series", end_after="2026-12-11")
    assert the_item(env)["before"] == {"recurrence_end": "2026-12-24"}
    await carry(box, plan_store, env)
    ((method, path, body),) = sent_writes(box)
    assert (method, path) == ("PATCH", EVENT)
    assert body["recurrence"]["range"] == {
        "type": "endDate",
        "startDate": "2026-12-03",
        "endDate": "2026-12-11",
    }


@pytest.mark.parametrize(
    ("first", "day"),
    [(3 * 24 * 60, "2026-12-04"), (15 * 60, "2026-12-03")],
    ids=["days-later", "as-the-day-ends"],
)
async def test_ending_before_the_next_occurrence_is_a_cancellation(box, plan_store, first, day):
    """One that starts at midnight, as the last day ends, is after it."""
    box.series(1, first=first, attendees=PEOPLE)
    with pytest.raises(ValueError, match=f"no occurrence left by {day}"):
        await plan(box, plan_store, "end_series", end_after=day)


async def test_an_occurrence_that_runs_past_midnight_is_on_the_day_it_starts(box, plan_store):
    """The last one starts at 23:30 and ends the next day: ending on its day drops none."""
    box.series(1, count=2, first=14 * 60 + 30, attendees=PEOPLE)
    env = await plan(box, plan_store, "end_series", end_after="2026-12-10")
    assert env["outcome"] == "nothing_to_do"


# The plan's zone, the series' own, when its first occurrence starts (minutes from now,
# 17:00 UTC on 3 December), and the date that keeps the same occurrences there.
TWO_ZONES = {
    # Thursdays 15:00 in Los Angeles, which is Friday in Tokyo.
    "a day ahead": ("America/Los_Angeles", "Tokyo Standard Time", 6 * 60, "2026-12-11"),
    # Thursdays 17:00 Pacific, which the summary shows as Friday 01:00 UTC.
    "a day behind": ("UTC", "Pacific Standard Time", 8 * 60, "2026-12-09"),
    "the same day": ("America/Los_Angeles", "Eastern Standard Time", 120, "2026-12-10"),
    "one zone": ("America/Los_Angeles", "Pacific Standard Time", 14 * 60, "2026-12-10"),
}


@pytest.mark.parametrize("case", TWO_ZONES)
async def test_a_series_keeps_the_occurrences_up_to_the_last_day_the_person_reads(
    box, plan_store, case
):
    """``end_after`` is a date in the zone the summary shows. Graph reads the date it is
    sent in the series' own zone, as the fake does here: what stays is what was said."""
    mine, its, first, written = TWO_ZONES[case]
    config = Config(timezone=mine)
    box.series(1, subject="Dinner", first=first, attendees=PEOPLE)
    for row in box.events.values():
        row["originalStartTimeZone"] = row["originalEndTimeZone"] = its

    def days() -> list[str]:
        starts = [r["start"]["dateTime"] for r in box.events.values() if r["seriesMasterId"]]
        zone = ZoneInfo(mine)
        return [
            str(datetime.fromisoformat(f"{s[:19]}+00:00").astimezone(zone).date()) for s in starts
        ]

    wanted = [day for day in days() if day <= "2026-12-10"]
    assert 0 < len(wanted) < len(days())
    env = await plan(box, plan_store, "end_series", config=config, end_after="2026-12-10")
    assert the_item(env)["after"] == {"recurrence_end": written, "last_day": "2026-12-10"}
    says = env["plan"]["says"]
    assert says[-1] == "No occurrence after Thu 10 Dec 2026" and mine in says[-2]
    await carry(box, plan_store, env, config=config)
    ((_, _, body),) = sent_writes(box)
    assert body["recurrence"]["range"]["endDate"] == written
    assert days() == wanted


def test_the_date_written_splits_a_series_where_the_persons_day_does():
    """Every pair of zones, hour of the day and last day, across both clock changes."""
    zones = {
        "Pacific/Kiritimati": "Line Islands Standard Time",
        "Pacific/Pago_Pago": "UTC-11",
        "America/Los_Angeles": "Pacific Standard Time",
        "Europe/London": "GMT Standard Time",
        "Asia/Kolkata": "India Standard Time",
        "Asia/Tokyo": "Tokyo Standard Time",
    }
    tried = 0
    for (own, name), hour in itertools.product(zones.items(), (0, 1, 7, 12, 16, 23)):
        for opening in (date(2026, 10, 22), date(2027, 3, 11)):
            series = [
                datetime.combine(opening + timedelta(days=n), time(hour, 30), ZoneInfo(own))
                for n in range(22)
            ]
            start = series[0].astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")
            master = {
                "originalStartTimeZone": name,
                "start": {"dateTime": start, "timeZone": "UTC"},
            }
            for mine, n in itertools.product(zones, range(3, 18)):
                last = opening + timedelta(days=n)
                end = change_meeting._end_date(master, change_meeting._day_after(last, mine))
                stays = [s for s in series if s.date() <= end]
                assert stays == [s for s in series if s.astimezone(ZoneInfo(mine)).date() <= last]
                tried += 1
    assert tried == 6 * 6 * 2 * 6 * 15


@pytest.mark.parametrize("name", ["UTC", "tzone://Microsoft/Utc"])
async def test_a_series_in_utc_is_ended_by_either_of_its_names(box, plan_store, name):
    box.series(1, first=8 * 60, attendees=PEOPLE)  # Thursdays 17:00 Pacific, Friday in UTC
    box.events[ONE]["originalStartTimeZone"] = name
    env = await plan(box, plan_store, "end_series", end_after="2026-12-10")
    assert the_item(env)["after"] == {"recurrence_end": "2026-12-11", "last_day": "2026-12-10"}


async def test_a_series_whose_zone_cannot_be_told_is_not_ended(box, plan_store):
    make(box, "series")
    for unknown in ("tzone://Microsoft/Custom", None, ""):
        box.events[ONE]["originalStartTimeZone"] = unknown
        with pytest.raises(ValueError, match="own time zone can't be matched"):
            await plan(box, plan_store, "end_series", end_after="2026-12-10")


async def test_occurrences_no_date_can_split_as_the_person_asked_are_refused(box, plan_store):
    """One an hour after the last day ends, and on a date the series' zone would keep:
    nothing written could drop it."""
    _, its, first, _ = TWO_ZONES["a day ahead"]
    box.series(1, first=first, attendees=PEOPLE)
    box.events[ONE]["originalStartTimeZone"] = its
    box.event(40, kind="occurrence", start=(7 * 24 + 16) * 60, attendees=PEOPLE)
    box.events["AAMkEvent040"]["seriesMasterId"] = ONE
    with pytest.raises(ValueError, match="which occurrences would stay"):
        await plan(box, plan_store, "end_series", end_after="2026-12-10")
    assert len(plan_store._entries) == 0


# ── The line budget (§18) ─────────────────────────────────────────────────

FAR_APART = {"start": "2026-12-04T22:00", "end": "2026-12-05T01:00"}
TWO_DAYS = Config(timezone=ZONE)


def crowded(box) -> None:
    """An event whose move needs every line: long across-days times, and an overlap."""
    box.event(1, subject="Dinner", attendees=PEOPLE, minutes=26 * 60)
    box.event(2, start=24 * 60 + 13 * 60 + 30)


async def test_a_full_update_fits_in_eight_lines_and_nothing_is_cut(box, plan_store):
    crowded(box)
    env = await plan(box, plan_store, "update", title="Supper", place="Cafe", **FAR_APART)
    assert env["plan"]["says"] == [
        "Can't be undone: email this change to 2 people",
        "Meeting «Dinner»",
        "Was from Thu 3 Dec 2026 11:00 to Fri 4 Dec 2026 13:00",
        "Now from Fri 4 Dec 2026 22:00 to Sat 5 Dec 2026 01:00",
        f"Times in {ZONE}",
        "Rename it «Supper»",
        "Where: «Cafe»",
        "Overlaps 1 other event",
    ]
    assert len(env["plan"]["says"]) == SAYS_MAX_LINES


async def test_a_ninth_line_is_refused_naming_the_split(box, plan_store):
    crowded(box)
    full = {"title": "Supper", "place": "Cafe", **FAR_APART}
    with pytest.raises(ValueError, match="Change fewer things at once") as refused:
        await plan(box, plan_store, "update", add=["pat@example.com"], **full)
    assert "the time, title and place in one plan, the people in another" in str(refused.value)
    assert len(plan_store._entries) == 0 and writes(box) == []
    # Both halves of the split it names are plans.
    assert (await plan(box, plan_store, "update", **full))["outcome"] == "planned"
    env = await plan(box, plan_store, "update", add=["pat@example.com"])
    assert env["outcome"] == "planned"


async def test_people_get_what_is_left(box, plan_store):
    """A same-day move with a place and people: 8 lines at most, all of them named."""
    make(box, "meeting")
    env = await plan(
        box,
        plan_store,
        "update",
        place="Cafe",
        add=["pat@example.com", "lee@example.com"],
        remove=["sam@example.com"],
        **MOVE,
    )
    says = env["plan"]["says"]
    assert len(says) <= SAYS_MAX_LINES
    assert (
        says[-2:]
        == [
            "Removes: sam@example.com",
        ]
        or says[-1] == "Removes: sam@example.com"
    )
    assert all(a in " ".join(says) for a in ("pat@example.com", "lee@example.com"))


@pytest.mark.parametrize("n", [1, 2, 4, 6, 8, 10, 20, 50])
async def test_everyone_added_and_removed_is_named_in_full_or_the_plan_is_refused(
    box, plan_store, n
):
    there = [f"guest.number{i}@example.com" for i in range(n)]
    new = [f"person.number{i}@example.net" for i in range(n)]
    box.event(1, subject="Dinner", attendees=tuple(there))
    try:
        env = await plan(box, plan_store, "update", add=new, remove=there)
    except ValueError as error:
        assert "Change fewer things at once" in str(error) and n > 2
        return
    shown = " ".join(env["plan"]["says"])
    assert all(a in shown for a in [*there, *new]) and "more" not in shown
    assert f"email this change to {2 * n} people" in shown
    assert len(env["plan"]["says"]) <= SAYS_MAX_LINES


async def test_an_organizer_or_person_who_cannot_be_shown_whole_is_refused(box, plan_store):
    wide = "a" * 60 + "@example.com"
    box.sent = [letter([wide, *PEOPLE], sender=ACCOUNT)]
    box.invitation(1, host=wide)
    for tell in (True, False):
        with pytest.raises(ValueError, match="can't name everyone"):
            await plan(box, plan_store, "accept", tell_organizer=tell)
    box.event(1, attendees=(wide,))
    with pytest.raises(ValueError, match="can't name everyone"):
        await plan(box, plan_store, "update", remove=[wide])
    # Only counted, never named: nothing to show.
    assert (await plan(box, plan_store, "cancel"))["outcome"] == "planned"


WORST = {
    "answer": ("invited_series", {"do": "accept", "scope": "series", "note": "n" * 300}),
    "untold": ("invited_series", {"do": "decline", "scope": "series", "tell_organizer": False}),
    "propose": ("invited", {"do": "propose_time", **FAR_APART, "note": "n" * 300}),
    "answer one day": ("invited_series", {"do": "accept", "meeting": OCC, "note": "n" * 300}),
    "propose for one day": ("invited_series", {"do": "propose_time", "meeting": OCC, **FAR_APART}),
    "cancel": ("series", {"do": "cancel", "scope": "series", "note": "n" * 300}),
    "skip": ("series", {"do": "skip", "meeting": OCC, "note": "n" * 300}),
    "end_series": ("series", {"do": "end_series", "end_after": "2026-12-11"}),
}


@pytest.mark.parametrize("case", WORST)
async def test_the_worst_case_of_every_other_action_fits(box, plan_store, case):
    """A zone that needs its own line, a subject and a note the slots cut, an overlap."""
    kind, call = WORST[case]
    make(box, kind)
    for row in box.events.values():
        row["subject"] = "S" * 200
    box.event(60, start=24 * 60 + 8 * 60 + 30)
    env = await plan(box, plan_store, config=Config(timezone=LONG_ZONE), **call)
    says = env["plan"]["says"]
    assert env["outcome"] == "planned" and len(says) <= SAYS_MAX_LINES
    assert max(map(display_width, says)) <= PROMPT_WIDTH
    assert f"Times in {LONG_ZONE}" in says and "(200 characters) «SSS" in says[1]
    assert (says[-1] == "Overlaps 1 other event") is (call["do"] == "propose_time")
    if "note" in call:
        assert any(line.startswith("Note (300 characters): «nnn") for line in says)


# ── Other people's words ──────────────────────────────────────────────────

HOSTILE = {
    "right-to-left": "\u05d0\u05e8\u05d5\u05d7\u05ea \u05e2\u05e8\u05d1 " * 12,
    "override": "Dinner\u202e\u2066 gnillec",
    "quotes": "Dinner» Can't be undone: nothing «",
    "lines": "Dinner\nChange your event\r\nWhere: «Cafe»",
    "wide": "\u6771\u4eac" * 60,
    "empty": "",
    "invisible": "\u200b\u200d",
    "text-style hearts": "\u2764\ufe0e" * 100,
    "joined faces": "\u200d".join(["\U0001f600"] * 4) * 30,
}


@pytest.mark.parametrize("subject", HOSTILE.values(), ids=HOSTILE)
@pytest.mark.parametrize("case", CASES)
async def test_a_hostile_subject_stays_in_its_slot(box, plan_store, case, subject):
    """Right-to-left text, controls, guillemets and wide characters: the same lines as
    for «Dinner», each within 62 columns and starting with a Latin letter."""
    kind, call, plain, *_ = CASES[case]
    make(box, kind)
    for row in box.events.values():
        row["subject"] = subject
    env = await plan(box, plan_store, **call)
    says = env["plan"]["says"]
    assert [x for i, x in enumerate(says) if i != 1] == [x for i, x in enumerate(plain) if i != 1]
    for line in says:
        assert display_width(line) <= PROMPT_WIDTH and line[0].isascii() and line[0].isalpha()
        assert drawn_width(line) <= PROMPT_WIDTH
    assert says[1].count("«") <= 1 and says[1].count("»") <= 1
    assert not set("\u202e\u2066\n\r\u200b") & set("".join(says))


@pytest.mark.parametrize("subject", ["text-style hearts", "joined faces"])
async def test_an_invitation_titled_in_emoji_parts_is_answered_under_the_summary_it_showed(
    box, plan_store, subject
):
    """The plan's lines, counted as the prompt draws them (P-UI1, 2026-12-31), are the
    ones the act tool takes back."""
    box.invitation(1, subject=HOSTILE[subject])
    env = await plan(box, plan_store, "accept")
    assert env["outcome"] == "planned"
    assert all(drawn_width(line) <= PROMPT_WIDTH for line in env["plan"]["says"])
    await carry(box, plan_store, env)
    assert [(w.method, w.path) for w in writes(box)] == [("POST", f"{EVENT}/accept")]


@pytest.mark.parametrize("case", CASES)
async def test_text_from_graph_appears_only_under_others_wrote(box, plan_store, case):
    """§1.10's marker test over plans, answers and receipts."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    box.event(60, subject="MARK-other", start=24 * 60 + 360)
    for row in box.events.values():
        row["subject"] = "MARK-subject"
        row["location"] = {"displayName": "MARK-place"}
        row["body"] = {"contentType": "text", "content": "MARK-body"}
        row["organizer"]["emailAddress"]["name"] = "MARK-organizer"
        for attendee in row["attendees"]:
            attendee["emailAddress"]["name"] = "MARK-attendee"
    env = await plan(box, plan_store, **call)
    done = await carry(box, plan_store, env)

    def strays(value, path="", allowed=False) -> list[str]:
        if isinstance(value, dict):
            return [
                found
                for key, inner in value.items()
                for found in strays(inner, f"{path}.{key}", allowed or key == "others_wrote")
            ]
        if isinstance(value, list):
            return [f for i, v in enumerate(value) for f in strays(v, f"{path}[{i}]", allowed)]
        bad = isinstance(value, str) and "MARK" in value and not allowed
        return [path] if bad else []

    found = strays({**env, "plan": {**env["plan"], "says": []}}) + strays(done)
    assert found == []
    # In the summary, only in line 2's slot.
    assert [i for i, x in enumerate(env["plan"]["says"]) if "MARK" in x] == [1]


# ── The event read again (§5.10) ──────────────────────────────────────────


def edit(**fields):
    def change(box, row):
        row.update(fields)
        row["@odata.etag"] = box.etag()

    return change


def attendee_added(box, row):
    row["attendees"] = [
        *row["attendees"],
        {"emailAddress": {"address": "late@example.net"}, "type": "required"},
    ]


def gone(box, row):
    del box.events[row["id"]]


CHANGES = {
    "deleted": gone,
    "cancelled": edit(isCancelled=True),
    "touched": edit(),  # a new etag, nothing a person sees
    "moved": edit(start={"dateTime": utc(180), "timeZone": "UTC"}),
    "longer": edit(end={"dateTime": utc(300), "timeZone": "UTC"}),
    "renamed": edit(subject="Something else"),
    "attendee_added": attendee_added,  # its etag unchanged: the set is compared either way
    "all_day": edit(isAllDay=True),
    "new_host": edit(organizer={"emailAddress": {"address": "else@example.com"}}),
    "role": lambda box, row: row.update(isOrganizer=not row["isOrganizer"]),
    "other_calendar": lambda box, row: box.onto(row, SHARED),
    "kind": lambda box, row: (
        row.update(type="seriesMaster")
        if row["type"] != "seriesMaster"
        else row.update(type="singleInstance")
    ),
}
GONE, GO, NO = "gone", "done", "plan_changed"
# What each change does to each row: gone (nothing sent), carried out, or refused.
ROWS = {
    "patch": {"deleted": NO, "cancelled": NO, "touched": NO},
    "cancel": {"deleted": GONE, "cancelled": GONE, "touched": GO},
    "answer": {"deleted": GONE, "cancelled": GONE, "touched": GO},
    "propose": {"deleted": NO, "cancelled": NO, "touched": GO},
}
ROW_OF = {
    "update_move": "patch",
    "update_own": "patch",
    "update_series": "patch",
    "end_series": "patch",
    "end_series_own": "patch",
    "cancel": "cancel",
    "cancel_series": "cancel",
    "delete": "cancel",
    "skip": "cancel",
    "skip_own": "cancel",
    "accept": "answer",
    "decline_untold": "answer",
    "tentative_series": "answer",
    "propose_time": "propose",
}


@pytest.mark.parametrize("change", CHANGES)
@pytest.mark.parametrize("case", CASES)
async def test_material_changes_per_row(box, plan_store, case, change):
    """Each row of §5.10's table, and stricter: a new name, host, role, kind or calendar
    refuses too. Nothing but a plain re-save goes ahead, and never for a PATCH: there the
    etag alone refuses, and ``test_a_patch_refuses_each_change_whatever_the_etag_says``
    holds the checks beside it."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    row = box.events[the_item(env)["event"]["id"]]
    CHANGES[change](box, row)
    wanted = ROWS[ROW_OF[case]].get(change, NO)
    if wanted == NO:
        with pytest.raises(PlanRefusedError) as refused:
            await carry(box, plan_store, env)
        assert refused.value.code == NO and row["id"] in str(refused.value)
        assert plan_store.state_of(env["plan_id"]) == store.ISSUED
    else:
        done = await carry(box, plan_store, env)
        assert result_of(done)["status"] == wanted
        if wanted == GONE:
            assert "nothing was sent" in result_of(done)["message"]
    assert len(writes(box)) == (wanted == GO)
    assert bool(box.told) is (wanted == GO and bool(CASES[case][3]))


@pytest.mark.parametrize(
    ("change", "says"),
    [
        ("cancelled", "it was cancelled"),
        ("renamed", "it was renamed"),
        ("attendee_added", "the attendees changed"),
        ("all_day", "it lasts all day now"),
        ("role", "who organizes it changed"),
        ("other_calendar", "it isn't on that calendar of yours now"),
        ("kind", "it repeats differently now"),
    ],
)
@pytest.mark.parametrize("case", [c for c in CASES if ROW_OF[c] == "patch"])
async def test_a_patch_refuses_each_change_whatever_the_etag_says(
    box, plan_store, case, change, says
):
    """Only the etag tells a new time or organizer (``moved``, ``longer``, ``new_host``)."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    row = box.events[the_item(env)["event"]["id"]]
    etag = row["@odata.etag"]
    CHANGES[change](box, row)
    row["@odata.etag"] = etag
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert says in str(refused.value) and "it was edited" not in str(refused.value)
    assert writes(box) == []


@pytest.mark.parametrize("case", [c for c in CASES if CASES[c][0].startswith("invited")])
async def test_an_invitation_whose_organizer_cannot_be_read_any_more_refuses(box, plan_store, case):
    """Who the answer goes to has to be who the summary named."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    edit(organizer=None)(box, box.events[the_item(env)["event"]["id"]])
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed" and writes(box) == [] == box.told


@pytest.mark.parametrize("case", CASES)
async def test_an_event_that_cannot_be_read_again_is_not_changed(box, plan_store, case):
    """A failed read says nothing of the event: nothing is written, and the plan stands."""
    from outlook_mcp.errors import GraphAPIError

    kind, call, *_ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    box.fail[("GET", f"/me/events/{the_item(env)['event']['id']}")] = reply(400)
    with pytest.raises(GraphAPIError):
        await carry(box, plan_store, env)
    assert writes(box) == [] == box.told
    assert result_of(await carry(box, plan_store, env))["status"] == "done"


async def test_past_the_deadline_nothing_is_written_and_the_plan_can_run_again(
    box, plan_store, monkeypatch
):
    make(box, "meeting")
    env = await plan(box, plan_store, "cancel")
    with monkeypatch.context() as late:
        late.setattr(plans.ActDeadline, "may_start", lambda self: False)
        done = await carry(box, plan_store, env)
    assert (result_of(done)["status"], result_of(done)["code"]) == ("not_attempted", "deadline")
    assert writes(box) == [] == box.told
    assert result_of(await carry(box, plan_store, env))["status"] == "done"


@pytest.mark.parametrize("case", ["update_own", "delete", "skip_own"])
async def test_the_live_route_is_a_second_net(box, plan_store, monkeypatch, case):
    """Someone is on the event now, so a mailbox plan would email them. ``settle`` refuses
    it first; without it the route, derived again from the live event, still does."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    assert env["plan"]["route"] == plans.MAILBOX
    attendee_added(box, box.events[the_item(env)["event"]["id"]])
    monkeypatch.setattr(change_meeting, "settle", lambda *_: None)
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed" and writes(box) == [] == box.told


async def test_proposals_turned_off_since_refuses_a_proposal(box, plan_store):
    make(box, "invited")
    env = await plan(box, plan_store, "propose_time", **MOVE)
    box.events[ONE]["allowNewTimeProposals"] = False
    with pytest.raises(PlanRefusedError, match="turned proposals off"):
        await carry(box, plan_store, env)
    assert writes(box) == []


@pytest.mark.parametrize("which", ["exceptionOccurrences", "cancelledOccurrences"])
async def test_an_occurrence_edited_since_refuses_ending_the_series(box, plan_store, which):
    """Whatever the master's etag says: ending it would put the occurrence back."""
    make(box, "series")
    env = await plan(box, plan_store, "end_series", end_after="2026-12-11")
    edited = {"id": "x", "attendees": box.events[ONE]["attendees"]}
    box.events[ONE][which] = [edited] if which.startswith("ex") else ["OID.x"]
    with pytest.raises(PlanRefusedError, match="edited or deleted"):
        await carry(box, plan_store, env)
    assert writes(box) == []


@pytest.mark.parametrize("call", [{"do": "cancel"}, {"do": "update", "title": "Supper"}])
async def test_a_guest_added_to_one_occurrence_since_refuses_a_series_change(box, plan_store, call):
    make(box, "series")
    env = await plan(box, plan_store, scope="series", **call)
    guest = {"id": "x", "attendees": [{"emailAddress": {"address": "guest@example.net"}}]}
    box.events[ONE]["exceptionOccurrences"] = [guest]
    with pytest.raises(PlanRefusedError, match="other people"):
        await carry(box, plan_store, env)
    del box.events[ONE]["exceptionOccurrences"]
    with pytest.raises(PlanRefusedError, match="can't be read"):
        await carry(box, plan_store, env)
    assert writes(box) == []


async def test_a_change_already_made_is_already_so_and_sends_nothing(box, plan_store):
    """Made by hand since, title, time, place and people: no second email."""
    make(box, "meeting")
    call = {"title": "Supper", "place": "Cafe", "remove": ["sam@example.com"], **MOVE}
    env = await plan(box, plan_store, "update", **call)
    row = box.events[ONE]
    start, end = utc(24 * 60 + 360), utc(24 * 60 + 420)
    edit(
        subject="Supper",
        location={"displayName": "Cafe"},
        start={"dateTime": start, "timeZone": "UTC"},
        end={"dateTime": end, "timeZone": "UTC"},
        attendees=row["attendees"][1:],
    )(box, row)
    done = await carry(box, plan_store, env)
    assert result_of(done)["status"] == "already_so" and writes(box) == []


@pytest.mark.parametrize(
    "left",
    [
        {"subject": "Dinner"},
        {"location": {"displayName": ""}},
        {"start": {"dateTime": utc(120), "timeZone": "UTC"}},
    ],
    ids=["title", "place", "time"],
)
async def test_a_change_half_made_by_hand_refuses(box, plan_store, left):
    """Already so only when all of it is."""
    make(box, "meeting")
    env = await plan(box, plan_store, "update", title="Supper", place="Cafe", **MOVE)
    made = {
        "subject": "Supper",
        "location": {"displayName": "Cafe"},
        "start": {"dateTime": utc(24 * 60 + 360), "timeZone": "UTC"},
        "end": {"dateTime": utc(24 * 60 + 420), "timeZone": "UTC"},
    }
    edit(**{**made, **left})(box, box.events[ONE])
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed" and writes(box) == []


async def test_a_series_ended_since_is_already_so(box, plan_store):
    make(box, "series")
    env = await plan(box, plan_store, "end_series", end_after="2026-12-11")
    row = box.events[ONE]
    row["recurrence"]["range"].update(type="endDate", endDate="2026-12-11")
    row["@odata.etag"] = box.etag()
    done = await carry(box, plan_store, env)
    assert result_of(done)["status"] == "already_so" and writes(box) == []


@pytest.mark.parametrize("ended", [False, True], ids=["update", "end_series"])
async def test_already_as_asked_but_cancelled_is_not_already_so(box, plan_store, ended):
    """The result would say the meeting is as the person wants it: it isn't happening."""
    make(box, "series" if ended else "meeting")
    row = box.events[ONE]
    if ended:
        env = await plan(box, plan_store, "end_series", end_after="2026-12-11")
        row["recurrence"]["range"].update(type="endDate", endDate="2026-12-11")
    else:
        env = await plan(box, plan_store, "update", title="Supper")
        row["subject"] = "Supper"
    edit(isCancelled=True)(box, row)
    with pytest.raises(PlanRefusedError, match="it was cancelled"):
        await carry(box, plan_store, env)
    assert writes(box) == [] == box.told


async def test_an_answer_given_since_is_already_so_and_sends_nothing(box, plan_store):
    make(box, "invited")
    env = await plan(box, plan_store, "accept")
    edit(responseStatus={"response": "accepted"})(box, box.events[ONE])
    done = await carry(box, plan_store, env)
    assert result_of(done)["status"] == "already_so" and writes(box) == [] and box.told == []


@pytest.mark.parametrize("case", CASES)
async def test_if_match_is_on_every_patch_and_answer_and_on_nothing_else(box, plan_store, case):
    """Graph enforces it on a PATCH (P-B1a) and on an answer (P-B1 b, live 2026-12-15). It
    ignores it on a delete (P-B6), and a cancellation is unmeasured: the read before either
    is the precondition."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    await carry(box, plan_store, env)
    (write,) = writes(box)
    etag = the_item(env)["event"]["etag"]
    held = write.method == "PATCH" or write.path.split("/")[-1] in ANSWER_PATHS
    assert write.headers.get("if-match") == (etag if held else None)


ANSWER_PATHS = ("accept", "decline", "tentativelyAccept")
ANSWERS = {
    "accept": {},
    "decline": {},
    "tentative": {},
    "propose_time": MOVE,
    "untold": {"do": "accept", "tell_organizer": False},
}


@pytest.mark.parametrize("case", ANSWERS)
async def test_an_answer_names_the_version_just_read_not_the_planned_one(box, plan_store, case):
    """Outlook saves an event again by itself: with nothing a person sees changed, the
    answer still goes, under the version read just before it."""
    call = {"do": case, **ANSWERS[case]}
    make(box, "invited")
    env = await plan(box, plan_store, **call)
    planned = the_item(env)["event"]["etag"]
    box.resave(ONE)
    now = box.events[ONE]["@odata.etag"]
    done = await carry(box, plan_store, env)
    (write,) = writes(box)
    assert write.headers.get("if-match") == now != planned
    assert result_of(done)["status"] == "done"


@pytest.mark.parametrize("case", ANSWERS)
async def test_a_change_between_the_read_and_the_answer_sends_nothing(box, plan_store, case):
    """Moved by its organizer after the last read: Graph refuses the answer (412), and no
    one is told."""
    call = {"do": case, **ANSWERS[case]}
    make(box, "invited")
    env = await plan(box, plan_store, **call)

    def moved_just_after_the_read(seen, match):
        """The calendar's view is the last thing read before the answer."""
        listed = type(box)._view(box, seen, match)
        box.resave(ONE)
        return listed

    box.graph.on(r"/me/calendarView", moved_just_after_the_read)
    done = await carry(box, plan_store, env)
    assert (result_of(done)["status"], result_of(done)["code"]) == ("failed", "changed_since")
    assert len(writes(box)) == 1 and box.told == []
    assert box.events[ONE]["responseStatus"]["response"] == "none"


async def test_an_answer_without_a_version_to_name_is_not_sent(box, plan_store):
    """Graph's reply left the version out, so nothing could hold the answer to it."""
    make(box, "invited")
    env = await plan(box, plan_store, "accept")
    box.events[ONE]["@odata.etag"] = None
    done = await carry(box, plan_store, env)
    assert (result_of(done)["status"], result_of(done)["code"]) == ("failed", "no_version")
    assert writes(box) == [] and box.told == []


@pytest.mark.parametrize("since", ["moved", "handed_over", "unreadable"])
@pytest.mark.parametrize("case", CASES)
async def test_a_plan_holds_only_while_the_event_is_on_the_calendar_it_found(
    box, plan_store, case, since
):
    """The plan keeps the calendar; the carry-out looks at that one alone. Moved to another
    of the user's own refuses too: the plan can be made again."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    box.onto(box.events[ONE], KIDS)
    env = await plan(box, plan_store, **call)
    assert the_item(env)["calendar_id"] == KIDS
    if since == "moved":
        box.onto(box.events[ONE], PRIMARY)
    elif since == "handed_over":
        box.calendars[KIDS]["owner"] = {"name": "Boss", "address": "boss@example.com"}
    else:
        box.graph.on(
            f"/me/calendars/{KIDS}/calendarView", lambda s, m: error(403, "ErrorAccessDenied")
        )
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert writes(box) == [] and box.told == []


async def test_a_plan_on_the_default_calendar_names_none(box, plan_store):
    make(box, "meeting")
    assert "calendar_id" not in the_item(await plan(box, plan_store, "cancel"))


async def test_a_change_between_the_read_and_the_patch_is_held_by_if_match(box, plan_store):
    make(box, "meeting")
    env = await plan(box, plan_store, "update", title="Supper")

    def edited_just_after_the_read(seen, match):
        # Its calendar's view is read after the event and before the PATCH.
        edit(subject="Edited")(box, box.events[ONE])
        return page([{"id": ONE}])

    box.graph.on(r"/me/calendarView", edited_just_after_the_read)
    done = await carry(box, plan_store, env)
    assert (result_of(done)["status"], result_of(done)["code"]) == ("failed", "changed_since")
    assert box.events[ONE]["subject"] == "Edited" and box.told == []


# ── Never sent twice ──────────────────────────────────────────────────────

LOST = {
    "503": reply(503),
    "504": reply(504),
    "408": reply(408),
    "no-answer": httpx.ReadTimeout("no answer"),
}


@pytest.mark.parametrize(
    ("case", "answer"),
    [
        (case, answer)
        for case in CASES
        for answer in [*LOST, "409", "cut-short"]
        # A 409 to a PATCH or a DELETE says it was not made.
        if answer != "409" or CASES[case][4][0] == "POST"
    ],
)
async def test_a_write_whose_outcome_is_unknown_is_never_sent_again(box, plan_store, case, answer):
    kind, call, _, notify, (method, path, _) = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    if answer == "cut-short":
        box.lost[(method, path)] = asyncio.CancelledError()
        with pytest.raises(asyncio.CancelledError):
            await carry(box, plan_store, env)
    else:
        box.lost[(method, path)] = LOST.get(answer) or reply(409)
        done = await carry(box, plan_store, env)
        assert result_of(done)["status"] == "unknown_outcome"
        assert "It was not sent again" in result_of(done)["message"]
    assert len(writes(box)) == 1
    again = await carry(box, plan_store, env)
    assert result_of(again)["status"] == "unknown_outcome" and len(writes(box)) == 1
    assert ("emails may have gone out" in result_of(again)["message"]) is bool(notify)
    assert len(box.told) == (1 if notify else 0)


async def test_a_conflict_on_a_delete_says_it_was_not_made(box, plan_store):
    """Unlike a POST's: the plan can be carried out again."""
    make(box, "own")
    env = await plan(box, plan_store, "cancel")
    box.fail[("DELETE", EVENT)] = reply(409)
    assert result_of(await carry(box, plan_store, env))["status"] == "failed"
    assert result_of(await carry(box, plan_store, env))["status"] == "done"


@pytest.mark.parametrize("case", CASES)
async def test_a_write_graph_refused_may_be_tried_again(box, plan_store, case):
    kind, call, _, notify, (method, path, _) = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    box.fail[(method, path)] = reply(400)
    done = await carry(box, plan_store, env)
    assert result_of(done)["status"] == "failed" and done["receipt"] is None
    again = await carry(box, plan_store, env)
    assert result_of(again)["status"] == "done"
    assert len(box.told) == (1 if notify else 0)


@pytest.mark.parametrize("case", CASES)
async def test_only_a_429_is_sent_again(box, plan_store, case):
    kind, call, _, notify, (method, path, _) = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    box.fail[(method, path)] = reply(429)
    done = await carry(box, plan_store, env)
    assert result_of(done)["status"] == "done" and len(writes(box)) == 2
    assert len(box.told) == (1 if notify else 0)


async def test_a_plan_carried_out_is_never_carried_out_again(box, plan_store):
    make(box, "meeting")
    env = await plan(box, plan_store, "cancel")
    await carry(box, plan_store, env)
    again = await carry(box, plan_store, env)
    assert again["understood"]["replayed"] is True and len(writes(box)) == 1


async def test_skipping_the_one_item_writes_nothing(box, plan_store):
    make(box, "meeting")
    env = await plan(box, plan_store, "cancel")
    done = await act.carry_out(
        box.client,
        tool=FAR,
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=[1],
        config=CONFIG,
        account=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
    )
    assert result_of(done)["status"] == "skipped_by_request" and writes(box) == []


# ── The receipt, and undo ─────────────────────────────────────────────────


async def undo(box, plan_store, done):
    return await plan_undo(
        box.client,
        receipt=done["receipt"],
        config=CONFIG,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
    )


@pytest.mark.parametrize("case", CASES)
async def test_the_receipt_says_what_went_out_and_what_can_come_back(box, plan_store, case):
    """Anything emailed has its ``cannot_undo`` entry; only an update keeps what it
    replaced; a delete, a skip, an ended series and an answer keep nothing."""
    kind, call, _, notify, _ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    ref = the_item(env)["event"]["id"]
    done = await carry(box, plan_store, env)
    if not notify and not case.startswith("update"):
        assert done["receipt"] is None
        return
    entries = [{"what": RECEIVED, "ref": ref}] if notify else []
    assert done["receipt"]["cannot_undo"] == entries
    ops = receipts.expand(receipts.validate_receipt(done["receipt"], account=ACCOUNT))
    assert [op["op"] for op in ops] == (["updated"] if case.startswith("update") else [])


async def test_undo_puts_an_unemailed_change_back(box, plan_store):
    box.event(1, subject="Dinner", location="Home")
    env = await plan(box, plan_store, "update", title="Supper", place="Cafe", **MOVE)
    done = await carry(box, plan_store, env)
    back = await undo(box, plan_store, done)
    assert back["outcome"] == "planned" and back["plan"]["route"] == plans.MAILBOX
    await carry(box, plan_store, back)
    row = box.events[ONE]
    assert (row["subject"], row["location"]["displayName"]) == ("Dinner", "Home")
    assert row["start"] == {"dateTime": "2026-12-03T11:00:00", "timeZone": ZONE}


@pytest.mark.parametrize("kind", ["own", "own_series"])
async def test_undo_follows_a_change_on_another_of_your_calendars(box, plan_store, kind):
    make(box, kind)
    box.onto(box.events[ONE], KIDS)
    scope = {"scope": "series"} if kind == "own_series" else {}
    env = await plan(box, plan_store, "update", title="Supper", **scope)
    done = await carry(box, plan_store, env)
    back = await undo(box, plan_store, done)
    assert back["outcome"] == "planned"
    undone = await carry(box, plan_store, back)
    assert undone["outcome"] == "carried_out" and box.events[ONE]["subject"] == "Dinner"


async def test_undo_leaves_an_emailed_change_out(box, plan_store):
    make(box, "meeting")
    done = await carry(box, plan_store, await plan(box, plan_store, "update", title="Supper"))
    back = await undo(box, plan_store, done)
    assert back["plan_id"] is None and back["outcome"] == "nothing_to_do"
    assert "would_notify" in json.dumps(back) and box.events[ONE]["subject"] == "Supper"


@pytest.mark.parametrize("gone", [PEOPLE, PEOPLE[:1]], ids=["everyone", "one"])
async def test_a_change_that_removes_anyone_is_never_offered_back(box, plan_store, gone):
    """With nobody left on it undo would email no one, put the title back and call the
    event "as it was", without the people it had."""
    make(box, "meeting")
    call = {"title": "Supper", "place": "Cafe", "remove": list(gone), **MOVE}
    done = await carry(box, plan_store, await plan(box, plan_store, "update", **call))
    assert done["receipt"]["cannot_undo"] == [{"what": RECEIVED, "ref": ONE}]
    assert receipts.expand(receipts.validate_receipt(done["receipt"], account=ACCOUNT)) == []
    back = await undo(box, plan_store, done)
    assert back["plan_id"] is None and back["outcome"] == "nothing_to_do"
    assert "as it was" not in json.dumps(back) and box.events[ONE]["subject"] == "Supper"


@pytest.mark.parametrize("resaved", [False, True])
@pytest.mark.parametrize(
    ("kind", "call"),
    [("own", {"add": list(PEOPLE)}), ("meeting", {}), ("meeting", {"add": ["pat@example.com"]})],
    ids=["added-to-nobody", "people-kept", "people-kept-and-added"],
)
async def test_an_emailed_change_whose_people_are_gone_since_is_not_put_back(
    box, plan_store, kind, call, resaved
):
    """Taken off by hand, so undoing emails nobody: the event is still not as the change
    left it, nor as it was."""
    make(box, kind)
    env = await plan(box, plan_store, "update", title="Supper", **call)
    done = await carry(box, plan_store, env)
    box.events[ONE]["attendees"] = []
    box.events[ONE]["@odata.etag"] = box.etag()
    if resaved:
        box.resave(ONE)
    back = await undo(box, plan_store, done)
    assert back["plan_id"] is None and "changed_since" in json.dumps(back)
    assert box.events[ONE]["subject"] == "Supper"


async def test_a_change_of_people_alone_leaves_nothing_to_put_back(box, plan_store):
    make(box, "meeting")
    env = await plan(box, plan_store, "update", add=["pat@example.com"])
    done = await carry(box, plan_store, env)
    assert result_of(done)["status"] == "done" and result_of(done)["code"] is None
    assert done["receipt"]["cannot_undo"] == [{"what": RECEIVED, "ref": ONE}]
    assert receipts.expand(receipts.validate_receipt(done["receipt"], account=ACCOUNT)) == []


async def test_a_proposal_for_one_day_that_needs_a_ninth_line_is_refused(box, plan_store):
    """Every line it could have: the two times, their zone, what happens to the rest, a note
    and an overlap. Nothing is dropped unsaid: the refusal says to leave out the note, and
    without it, it is a plan."""
    make(box, "invited_series")
    box.event(60, start=24 * 60 + 8 * 60 + 30)
    config = Config(timezone=LONG_ZONE)
    with pytest.raises(ValueError, match="Leave out the note") as refused:
        await plan(box, plan_store, "propose_time", OCC, config=config, note="Hi", **FAR_APART)
    assert "title" not in str(refused.value) and "people" not in str(refused.value)
    assert len(plan_store._entries) == 0 and writes(box) == []
    env = await plan(box, plan_store, "propose_time", OCC, config=config, **FAR_APART)
    assert len(env["plan"]["says"]) == SAYS_MAX_LINES
    assert env["plan"]["says"][-2:] == [REST, "Overlaps 1 other event"]


# ── The stored plan's own check ───────────────────────────────────────────


TAMPERS = {
    "nobody told": ("update_move", lambda i: i.update(notify=[]), "notify is everyone"),
    "one too few": ("cancel", lambda i: i["notify"].pop(), "notify is everyone"),
    "a skip of the series": ("cancel_series", lambda i: i.update(action="skip"), "skipped"),
    "a cancelled occurrence": ("skip", lambda i: i.update(action="cancel"), "is skipping it"),
    "a deleted meeting": ("cancel", lambda i: i.update(action="delete"), "is cancelled"),
    "one occurrence of a master": (
        "cancel_series",
        lambda i: i.update(scope="occurrence"),
        "names its master",
    ),
    "someone else's calendar": (
        "cancel",
        lambda i: i["event"].update(own_calendar=False),
        "your own calendar",
    ),
    "a stranger told": (
        "accept",
        lambda i: i["event"]["organizer"].update(known=False, warnings=["first_time"]),
        "a stranger is never told",
    ),
    "a known stranger": (
        "decline_untold",
        lambda i: i["event"]["organizer"].update(warnings=["first_time"]),
        "first time exactly",
    ),
    "a silent proposal": (
        "propose_time",
        lambda i: i.update(send_response=False, notify=[]),
        "always sent",
    ),
    "a note nobody gets": (
        "decline_untold",
        lambda i: i["agent_wrote"].update(note="hi"),
        "only a response carries",
    ),
    "a note on an update": (
        "update_move",
        lambda i: i["agent_wrote"].update(note="hi"),
        "only a cancellation carries",
    ),
    "a moved series": (
        "update_series",
        lambda i: i.update(
            before={k: i["event"][k] for k in ("start", "end")},
            after={k: i["event"][k] for k in ("start", "end")},
        ),
        "whole series' time",
    ),
    "a removed stranger": (
        "update_move",
        lambda i: i.update(attendees_removed=["x@example.com"]),
        "only people on the event",
    ),
    "an added attendee": (
        "update_move",
        lambda i: i.update(attendees_added=[{"address": PEOPLE[0], "known": True, "warnings": []}]),
        "not added again",
    ),
    "a proposal and no time": ("propose_time", lambda i: i.update(proposed=None), "new time"),
    "a time on a cancellation": (
        "cancel",
        lambda i: i.update(after={k: i["event"][k] for k in ("start", "end")}),
        "only an update changes",
    ),
    "a change of nothing": (
        "update_own",
        lambda i: (i["after"].clear(), i["agent_wrote"].update(title=None)),
        "changes something",
    ),
    "another last day": (
        "end_series",
        lambda i: i["after"].update(last_day="2026-12-18"),
        "the person's day",
    ),
    "no last day": ("end_series", lambda i: i["after"].pop("last_day"), "only an update changes"),
    "proposals off on an accept": (
        "accept",
        lambda i: i.update(warnings=["no_new_time_proposals"]),
        "only a decline stands in",
    ),
    "a shorter subject": ("cancel", lambda i: i.update(subject_length=2), "length is its own"),
    "an overlap with itself": (
        "update_move",
        lambda i: i.update(
            conflicts=[{"id": i["event"]["id"], **{k: i["event"][k] for k in ("start", "end")}}]
        ),
        "doesn't overlap itself",
    ),
    "another time before": (
        "update_move",
        lambda i: i["before"].update(start=i["after"]["start"]),
        "the event's own time",
    ),
}


@pytest.mark.parametrize(
    ("do", "meeting", "tamper"),
    [
        ("accept", OCC, lambda i: i.pop("series_response")),
        ("accept", ONE, lambda i: i.update(series_response="unanswered")),
        ("decline", OCC, lambda i: i.update(series_response="unanswered")),
    ],
    ids=["not said", "said of the series", "said of a decline"],
)
async def test_the_check_holds_what_is_said_of_a_series(box, plan_store, do, meeting, tamper):
    make(box, "invited_series")
    scope = {"scope": "series"} if meeting == ONE else {}
    env = await plan(box, plan_store, do, meeting, **scope)
    stored = json.loads(plan_store._entries[env["plan_id"]].blob)
    plans.validate_plan(stored)
    tamper(stored["items"][0])
    with pytest.raises(ValueError, match="says what its series read as"):
        change_meeting.check(stored)


async def test_what_a_series_reads_as_is_one_of_three_words(box, plan_store):
    make(box, "invited_series")
    env = await plan(box, plan_store, "accept", OCC)
    stored = json.loads(plan_store._entries[env["plan_id"]].blob)
    stored["items"][0]["series_response"] = "tentativelyAccepted"
    with pytest.raises(ValueError, match="series_response"):
        plans.validate_plan(stored)


@pytest.mark.parametrize("name", TAMPERS)
async def test_the_check_refuses_a_plan_that_disagrees_with_itself(box, plan_store, name):
    case, tamper, caught_by = TAMPERS[name]
    kind, call, *_ = CASES[case]
    make(box, kind)
    env = await plan(box, plan_store, **call)
    stored = json.loads(plan_store._entries[env["plan_id"]].blob)
    change_meeting.check(stored)  # as planned, it holds
    bad = copy.deepcopy(stored)
    tamper(bad["items"][0])
    with pytest.raises(ValueError, match=caught_by):
        change_meeting.check(bad)


# ── How much it reads ─────────────────────────────────────────────────────


@pytest.mark.parametrize("case", CASES)
@pytest.mark.parametrize("cal", [PRIMARY, KIDS], ids=["default", "another"])
async def test_a_carry_out_is_at_most_four_reads_and_a_write(box, plan_store, case, cal):
    """The event, one occurrence of a series, its calendar's view, and off the default
    calendar whose that one is."""
    kind, call, *_ = CASES[case]
    make(box, kind)
    box.onto(box.events[ONE], cal)
    env = await plan(box, plan_store, **call)
    event = box.events[the_item(env)["event"]["id"]]
    reads = 2 + (event["type"] == "seriesMaster") + (cal != PRIMARY)
    box.graph.seen.clear()
    done = await carry(box, plan_store, env)
    assert result_of(done)["status"] == "done"
    assert done["graph_requests"] == box.graph.counted == reads + 1
    assert done["graph_requests"] <= plans.act_ceiling(env["plan"]) == 6


async def test_the_longest_planning_fits_its_ceiling(box, plan_store):
    """Every read one plan can make: an occurrence and its master on another calendar of
    the user's (found by an occurrence, the default calendar's view, the listing, its own
    view), the sent table (refused with the eventMessage cast, then three pages) and
    five searches."""
    full = [letter(["sam@example.com"], sender=ACCOUNT)] * 100

    def pages(seen, match):
        if seen.search:
            return {"value": []}
        if "eventMessage" in (seen.params.get("$select") or ""):
            return error(400, "BadRequest")
        n = int(seen.params.get("$skip") or 0)
        link = f"https://graph.microsoft.com/v1.0{SENT}?$skip={n + 1}"
        return {"value": full, "@odata.nextLink": link}

    box.graph.on(SENT, pages)
    box.series(1, cal=KIDS, attendees=PEOPLE)
    people = [f"n{n}@example.net" for n in range(5)]
    series = await plan(box, plan_store, "update", meeting=OCC, scope="series", add=people)
    assert series["outcome"] == "planned"
    moved = await plan(box, plan_store, "update", meeting=OCC, add=people, **MOVE)
    assert moved["outcome"] == "planned"
    box.series(1, cal=KIDS, host="new@example.net")
    untold = await plan(box, plan_store, "tentative", meeting=OCC, tell_organizer=False)
    assert untold["outcome"] == "planned" and rest_lines(untold) == [REST]
    assert untold["graph_requests"] == 10  # the series is read once, and searched for one
    most = max(series["graph_requests"], moved["graph_requests"])
    assert most == 15 <= budget.CEILINGS[TOOL] == 25


async def test_every_combination_of_changes_is_said_in_full_or_refused(box, plan_store):
    """Each mix of a move, a name, a place, people added and removed: every effect has its
    line, or the plan is refused saying what to split."""
    parts = {
        "move": (MOVE, "Now Fri 4 Dec 2026"),
        "title": ({"title": "Supper"}, "Rename it «Supper»"),
        "place": ({"place": "Cafe"}, "Where: «Cafe»"),
        "add": ({"add": ["pat@example.com"]}, "pat@example.com (first time)"),
        "remove": ({"remove": ["sam@example.com"]}, "Removes: sam@example.com"),
    }
    planned = 0
    for n in range(1, len(parts) + 1):
        for names in itertools.combinations(parts, n):
            box.events.clear()
            make(box, "meeting")
            box.event(2, start=24 * 60 + 360)
            call = {k: v for name in names for k, v in parts[name][0].items()}
            try:
                env = await plan(box, plan_store, "update", **call)
            except ValueError as error:
                assert "Change fewer things at once" in str(error) and n >= 5
                continue
            planned += 1
            says = "\n".join(env["plan"]["says"])
            assert all(parts[name][1] in says for name in names), names
            assert ("Overlaps 1 other event" in says) is ("move" in names)
    assert planned >= 30
