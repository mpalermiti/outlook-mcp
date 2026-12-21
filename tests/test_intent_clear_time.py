"""``outlook_clear_time`` (contracts §5.4 clear_time, §12.11; 7b-2 step 4): a window freed
by declining, answering tentative, cancelling or moving what is in it, planned, and the
runner that does it.

One approval here can cancel 20 meetings and email everyone on them. What these hold:

- the summary counts every kind of effect and everyone it could email, names the meetings
  it cancels and gives each meeting it moves its new time, in at most 8 lines;
- each ``how`` does exactly its row of the table, and a stranger is never answered;
- a new time is free, inside working hours, and still free just before anything is written;
- each event is held to what was approved before its own write, sent once, and one that
  fails stops and hides none of the others.

``ManyBox.told`` is who each write would email, as the fake has it. What Outlook.com
really sends is for ``test_live_intent_many_events*.py``.
"""

from __future__ import annotations

import json
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo

import httpx
import pytest

from outlook_mcp import throttle
from outlook_mcp.config import Config
from outlook_mcp.errors import PermissionDeniedError, PlanRefusedError, ReadOnlyError
from outlook_mcp.intents import (
    act,
    budget,
    change_meeting,
    clear_time,
    envelope,
    ids,
    many_events,
    plans,
    private,
    receipts,
    shapes,
    store,
    transport,
)
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.many_events import left_lines
from outlook_mcp.intents.says import PROMPT_WIDTH, SAYS_MAX_LINES, display_width
from outlook_mcp.intents.undo import plan_undo
from outlook_mcp.permissions import CATEGORY_CALENDAR_WRITE, CATEGORY_MAIL_SEND
from tests.intent_fakes import error, letter
from tests.intent_schedule_fakes import HOST, KIDS, SHARED, WORKING_HOURS, ManyBox, utc
from tests.intent_tidy_fakes import ACCOUNT, NOW, ZONE

TOOL = "outlook_clear_time"
CARRY_OUT = "outlook_carry_out"
FAR = "outlook_carry_out_far_reaching"
LOADED = frozenset({TOOL, CARRY_OUT, FAR})
CONFIG = Config(timezone=ZONE)
NO_SEND = Config(timezone=ZONE, allow_categories=[CATEGORY_CALENDAR_WRITE])
SEND_ONLY = Config(timezone=ZONE, allow_categories=[CATEGORY_MAIL_SEND])
SAM, KIM, LEE = "sam@example.com", "kim@example.org", "lee@example.com"
STRANGER = "stranger@example.net"
DAY = 24 * 60
FRIDAY = "2026-12-04"  # tomorrow: NOW is Thursday 09:00 in the plan's zone
NEXT_WEEK = "2026-12-07/2026-12-12"  # Monday to Friday
HOURS = "/me/mailboxSettings/workingHours"
RECEIVED = receipts.CANNOT_UNDO["received"]


@pytest.fixture(autouse=True)
def no_wait(monkeypatch):
    async def at_once(seconds):
        return None

    for retry in (throttle.send_with_retry, throttle.retry_throttled_subrequests):
        monkeypatch.setitem(retry.__kwdefaults__, "sleep", at_once)


@pytest.fixture
def box(monkeypatch):
    mailbox = ManyBox()
    mailbox.sent = [letter([HOST, SAM, KIM, LEE], sender=ACCOUNT)]
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake
    mailbox.client = fake.graph_client()
    return mailbox


@pytest.fixture
def plan_store():
    return store.PlanStore(clock=lambda: NOW)


def eid(n: int) -> str:
    return f"AAMkEvent{n:03d}"


def friday(hour: float) -> float:
    """Minutes after NOW of ``hour`` on Friday, in the plan's zone."""
    return DAY + (hour - 9) * 60


def monday(hour: float) -> float:
    return friday(hour) + 3 * DAY


async def plan(box, plan_store, how="cancel", window=FRIDAY, config=CONFIG, **kwargs):
    if how == "move":
        kwargs.setdefault("move_to", NEXT_WEEK)
    return await clear_time.plan_clear(
        box.client,
        window=window,
        how=how,
        config=config,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )


async def carry(box, plan_store, env, *, tool=None, config=CONFIG, skip=None, deadline=None):
    return await act.carry_out(
        box.client,
        tool=tool or (FAR if env["plan"]["route"] == plans.FAR_REACHING else CARRY_OUT),
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=skip,
        config=config,
        account=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
        deadline=deadline,
    )


def writes(box) -> list[tuple[str, str]]:
    return [(w.method, w.path) for w in box.graph.operations if w.method != "GET"]


def bodies(box) -> list:
    return [w.body for w in box.graph.operations if w.method != "GET"]


def stored(plan_store, env) -> dict:
    return json.loads(plan_store._entries[env["plan_id"]].blob)


def items(plan_store, env) -> list[dict]:
    return stored(plan_store, env)["items"]


def rows(env, name="events") -> list[dict]:
    return next(s for s in env["sections"] if s["name"] == name)["items"]


def left_out(env) -> dict[str, str]:
    return {row["ref"]: row["reason"] for row in rows(env, "skipped")}


def statuses(done) -> list[tuple[str, str | None]]:
    return [(row["status"], row["code"]) for row in done["items"]]


def says(env) -> list[str]:
    return env["plan"]["says"]


def meeting(box, n, hour, *people, **kwargs) -> dict:
    """The user's own meeting on Friday."""
    return box.event(n, start=friday(hour), attendees=people or (SAM,), **kwargs)


def own(box, n, hour, **kwargs) -> dict:
    return box.event(n, start=friday(hour), **kwargs)


def invite(box, n, hour, host=HOST, **kwargs) -> dict:
    return box.invitation(n, start=friday(hour), host=host, **kwargs)


def a_friday(box) -> None:
    """One of each: an invitation, a meeting of the user's, an event of their own."""
    invite(box, 1, 10, subject="Review")
    meeting(box, 2, 11, SAM, KIM, subject="Standup")
    own(box, 3, 12, subject="Dentist")


# ── What each `how` does to each kind of event (§12.11's table) ───────────

EVENT = "/me/events/"
TABLE = {
    "decline": (
        {1: "decline"},
        {2: "yours", 3: "yours"},
        [("POST", f"{EVENT}{eid(1)}/decline")],
        [{HOST}],
    ),
    "tentative": (
        {1: "tentative"},
        {2: "yours", 3: "yours"},
        [("POST", f"{EVENT}{eid(1)}/tentativelyAccept")],
        [{HOST}],
    ),
    "cancel": (
        {1: "decline", 2: "cancel", 3: "delete"},
        {},
        [
            ("DELETE", f"{EVENT}{eid(3)}"),
            ("POST", f"{EVENT}{eid(1)}/decline"),
            ("POST", f"{EVENT}{eid(2)}/cancel"),
        ],
        [{HOST}, {SAM, KIM}],
    ),
    "move": (
        {2: "move", 3: "move"},
        {1: "not_yours"},
        [("PATCH", f"{EVENT}{eid(3)}"), ("PATCH", f"{EVENT}{eid(2)}")],
        [{SAM, KIM}],
    ),
}


@pytest.mark.parametrize("how", TABLE)
async def test_what_each_how_does_to_each_kind_of_event(box, plan_store, how):
    """What is planned, left out, written and emailed: own events first, then what emails."""
    planned, left, calls, told = TABLE[how]
    a_friday(box)
    env = await plan(box, plan_store, how)
    assert {i["event"]["id"]: i["action"] for i in items(plan_store, env)} == {
        eid(n): action for n, action in planned.items()
    }
    assert left_out(env) == {eid(n): reason for n, reason in left.items()}
    assert writes(box) == []
    done = await carry(box, plan_store, env)
    assert done["outcome"] == "carried_out"
    assert writes(box) == calls
    assert box.told == [frozenset(people) for people in told]


async def test_results_come_in_the_plan_s_order_whatever_went_first(box, plan_store):
    a_friday(box)
    env = await plan(box, plan_store)
    assert [row["n"] for row in rows(env)] == [1, 2, 3]
    done = await carry(box, plan_store, env, skip=[2])
    assert [row["ref"] for row in done["items"]] == [eid(1), eid(2), eid(3)]
    assert [s for s, _ in statuses(done)] == ["done", "skipped_by_request", "done"]
    assert eid(2) in box.events


async def test_one_item_for_each_occurrence_in_the_window(box, plan_store):
    """Never the series: cancelling Friday leaves the other weeks."""
    box.series(10, first=friday(10), attendees=(SAM,))
    env = await plan(box, plan_store)
    (item,) = items(plan_store, env)
    assert (item["event"]["id"], item["event"]["type"]) == (eid(11), "occurrence")
    await carry(box, plan_store, env)
    assert writes(box) == [("POST", f"{EVENT}{eid(11)}/cancel")]


REST = "Outlook marks the rest of the series tentative"


def asked(box, n: int, hour: float = 10, **kwargs) -> None:
    """A series someone invited the user to, with an occurrence on Friday."""
    box.series(n, host=HOST, first=friday(hour), minutes=30, **kwargs)


def rest_lines(env) -> list[str]:
    return [line for line in says(env) if line.startswith("Outlook ")]


def master_reads(box) -> list:
    """The reads of a series for its answer alone."""
    return [r for r in box.graph.operations if r.params.get("$select") == "responseStatus"]


async def test_tentative_on_one_day_of_a_series_says_what_outlook_does(box, plan_store):
    """The rest of it is outside the window, and reads as tentative after: said before."""
    asked(box, 10)
    env = await plan(box, plan_store, "tentative")
    assert says(env) == [
        "Can't be undone: say tentative to 1 invitation",
        "Each organizer is told",
        "Window: Fri 4 Dec 00:00 to Sat 5 Dec 2026 00:00",
        "Times in America/Los_Angeles",
        REST,
    ]
    (read,) = master_reads(box)
    assert read.in_batch  # with the first page of sent mail
    await carry(box, plan_store, env)
    left = {n: box.events[eid(n)]["responseStatus"]["response"] for n in (10, 12, 13)}
    assert set(left.values()) == {"tentativelyAccepted"}


async def test_two_days_of_a_series_are_each_answered(box, plan_store):
    """The first answer turns the second tentative, and tells the organizer of itself."""
    two_of_a_series(box, host=HOST)
    env = await plan(box, plan_store, "tentative")
    assert rest_lines(env) == [REST] and len(master_reads(box)) == 1
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None)] * 2
    assert box.told == [frozenset({HOST})] * 2


async def test_an_occurrence_whose_series_is_not_named_may_change_one(box, plan_store):
    asked(box, 10)
    box.events[eid(11)]["seriesMasterId"] = None
    env = await plan(box, plan_store, "tentative")
    assert rest_lines(env) == ["Outlook may mark the rest of the series tentative"]
    assert master_reads(box) == []


NO_REST = {
    "declined": ("decline", lambda box: asked(box, 10), 0),
    "declined to clear the time": ("cancel", lambda box: asked(box, 10), 0),
    "one event": ("tentative", lambda box: invite(box, 1, 10), 0),
    "answered": ("tentative", lambda box: asked(box, 10, response="accepted"), 1),
    "the rest was turned already": (
        "tentative",
        lambda box: (asked(box, 10, response="tentativelyAccepted"), invite(box, 1, 12)),
        0,
    ),
}


@pytest.mark.parametrize(("how", "make", "read"), NO_REST.values(), ids=NO_REST)
async def test_nothing_is_said_of_the_rest_when_nothing_happens_to_it(
    box, plan_store, how, make, read
):
    make(box)
    env = await plan(box, plan_store, how)
    assert env["outcome"] == "planned" and rest_lines(env) == []
    assert len(master_reads(box)) == read


async def test_a_series_it_cannot_read_may_change(box, plan_store):
    asked(box, 10)
    asked(box, 20, 12)
    read = type(box)._get_event
    box.graph.on(
        r"/me/events/([^/]+)",
        lambda seen, match: (
            error(503, "ServiceUnavailable")
            if match.group(1) == eid(20)
            else read(box, seen, match)
        ),
    )
    env = await plan(box, plan_store, "tentative")
    assert rest_lines(env) == ["Outlook marks the rest of 1 or 2 series tentative"]


# ── What is in the window, and what is left out ───────────────────────────


async def test_only_what_takes_time_in_the_window_is_taken(box, plan_store):
    """Free, declined and cancelled events take none, and one that only touches the
    window isn't in it; one that overlaps its edge is."""
    window = "2026-12-04T13:00:00/2026-12-04T18:00:00"
    own(box, 1, 14, show_as="free")
    invite(box, 2, 14, response="declined")
    own(box, 3, 14, cancelled=True)
    own(box, 4, 12)  # ends as it opens
    own(box, 5, 18)  # starts as it closes
    own(box, 6, 12.5)
    own(box, 7, 17.5)
    env = await plan(box, plan_store, window=window)
    assert [i["event"]["id"] for i in items(plan_store, env)] == [eid(6), eid(7)]
    assert left_out(env) == {}
    assert env["understood"]["already_free"] == 3
    assert env["understood"]["not_covered"] == ["secondary_calendars"]


@pytest.mark.parametrize("show_as", ["busy", "tentative", "oof", "workingElsewhere", "unknown"])
async def test_whatever_is_not_free_is_taken(box, plan_store, show_as):
    own(box, 1, 10, show_as=show_as)
    assert (await plan(box, plan_store))["outcome"] == "planned"


async def test_the_part_of_the_window_that_is_over_is_ignored(box, plan_store):
    """Today from midnight, at 09:00: what is over is left, what has begun is left out
    and counted, and the summary's window opens now."""
    box.event(1, start=-120)
    box.event(2, start=-30)
    box.event(3, start=60)
    env = await plan(box, plan_store, window="today")
    assert [i["event"]["id"] for i in items(plan_store, env)] == [eid(3)]
    assert left_out(env) == {eid(2): "begun"}
    assert "Left out: 1 already begun" in says(env)
    assert "Window: Thu 3 Dec 09:00 to Fri 4 Dec 2026 00:00" in says(env)


@pytest.mark.parametrize(
    ("window", "what"),
    [
        ("2026-12-02", "That window is over"),
        ("2h", "That window is over"),
        ("2026-12-04/2026-12-20", "more than 14 days"),
        ("soon", "Invalid window"),
    ],
)
async def test_a_window_it_can_t_clear_is_refused_before_any_request(box, plan_store, window, what):
    with pytest.raises(ValueError, match=what):
        await plan(box, plan_store, window=window)
    assert box.graph.seen == []


@pytest.mark.parametrize(
    ("how", "kwargs", "what"),
    [
        ("free", {}, "decline, tentative, cancel, move"),
        ("cancel", {"move_to": NEXT_WEEK}, "move_to goes with"),
        ("move", {"move_to": None}, "move_to goes with"),
        ("move", {"move_to": "2026-12-04T15:00:00/2026-12-07"}, "overlaps window"),
        ("move", {"move_to": "2026-12-01"}, "That window is over: move_to"),
        ("move", {"note": "Sorry"}, "can't carry a note"),
        ("move", {"tell_organizer": False}, "tell_organizer does nothing"),
        ("decline", {"tell_organizer": False, "note": "Hi"}, "note"),
        ("cancel", {"tell_organizer": "no"}, "tell_organizer"),
        ("cancel", {"note": "x" * 2001}, "2,000"),
    ],
)
async def test_arguments_that_disagree_are_refused_before_any_request(
    box, plan_store, how, kwargs, what
):
    with pytest.raises(ValueError, match=what):
        await plan(box, plan_store, how, **kwargs)
    assert box.graph.seen == []


@pytest.mark.parametrize("told", [True, False])
@pytest.mark.parametrize("how", ["decline", "tentative", "cancel"])
async def test_a_stranger_is_never_answered(box, plan_store, how, told):
    """Told or not, and though it was accepted before."""
    invite(box, 1, 10, host=STRANGER, response="accepted")
    invite(box, 2, 11)
    env = await plan(box, plan_store, how, tell_organizer=told)
    assert left_out(env) == {eid(1): "stranger_invite"}
    assert "Left out: 1 from strangers" in says(env)
    await carry(box, plan_store, env)
    assert all(eid(1) not in path for _, path in writes(box))


async def test_every_other_reason_one_is_left_out(box, plan_store):
    own(box, 1, 10).update(isAllDay=True)
    warned = invite(box, 2, 10)
    warned["organizer"]["emailAddress"]["name"] = "ceo@bank.example"
    invite(box, 3, 11, response="tentativelyAccepted")
    del invite(box, 4, 12)["@odata.etag"]
    del invite(box, 5, 13)["isOrganizer"]
    invite(box, 6, 14)
    env = await plan(box, plan_store, "tentative")
    found = left_out(env)
    assert found.pop(eid(2)) in envelope.BLOCKING_WARNINGS
    assert found == {
        eid(1): "yours",
        eid(3): "already_so",
        eid(4): "unreadable",
        eid(5): "unreadable",
    }
    env = await plan(box, plan_store, "cancel")
    assert left_out(env)[eid(1)] == "all_day"


async def test_the_cap_takes_the_20_earliest(box, plan_store):
    for n in range(1, 24):
        own(box, n, n / 2, minutes=20)
    env = await plan(box, plan_store)
    assert [i["event"]["id"] for i in items(plan_store, env)] == [eid(n) for n in range(1, 21)]
    assert left_out(env) == {eid(n): "over_cap" for n in (21, 22, 23)}
    assert "Left out: 3 past 20" in says(env)


async def test_a_window_of_more_than_200_events_is_refused(box, plan_store):
    """Neither its count nor what is left could be told."""
    for n in range(201):
        own(box, n, 9 + n / 60, minutes=1)
    with pytest.raises(ValueError, match="more than the 200 events"):
        await plan(box, plan_store)


async def test_nothing_to_do(box, plan_store):
    meeting(box, 1, 10)
    env = await plan(box, plan_store, "decline")
    assert (env["outcome"], env["plan"], env["plan_id"]) == ("nothing_to_do", None, None)
    assert left_out(env) == {eid(1): "yours"}


# ── Moving (§12.11, §15.2 C8) ─────────────────────────────────────────────


def new_times(env) -> dict[str, str]:
    """Each planned event's new start, as the summary would say it."""
    return {row["others_wrote"]["subject"]: row["move_to"]["start"] for row in rows(env)}


async def test_each_goes_to_the_nearest_free_slot_of_its_own_length(box, plan_store):
    """Monday 09:00 to 10:00 is busy, 10:30 to 11:00 tentative: an hour fits from 11:00,
    half an hour at 10:00 or 12:00 and the earlier wins, and each placed event blocks the
    next."""
    own(box, 1, 10, subject="Hour", minutes=60)
    own(box, 2, 11, subject="Half", minutes=30)
    own(box, 3, 12, subject="Another hour", minutes=60)
    box.event(8, start=monday(9), minutes=60)
    box.event(9, start=monday(10.5), minutes=30, show_as="tentative")
    env = await plan(box, plan_store, "move", move_to="2026-12-07")
    assert new_times(env) == {
        "Hour": "2026-12-07T19:00:00Z",  # 11:00 in Los Angeles
        "Half": "2026-12-07T18:00:00Z",  # 10:00
        "Another hour": "2026-12-07T20:00:00Z",  # 12:00
    }
    for item in items(plan_store, env):
        assert item["availability"] == "no_attendees"
    await carry(box, plan_store, env)
    assert bodies(box)[0] == {
        "start": {"dateTime": "2026-12-07T11:00:00", "timeZone": ZONE},
        "end": {"dateTime": "2026-12-07T12:00:00", "timeZone": ZONE},
    }


async def test_a_moved_event_keeps_its_time_of_day(box, plan_store):
    """The 7b-2 eval: a lunch moved to next week landed at 8 in the morning, the first
    free hour of the first day. It stays at noon, to the minute it had."""
    own(box, 1, 12, subject="Lunch")
    own(box, 2, 14 + 5 / 60, subject="Call", minutes=25)
    env = await plan(box, plan_store, "move")
    assert new_times(env) == {
        "Lunch": "2026-12-07T20:00:00Z",  # Monday 12:00 in Los Angeles
        "Call": "2026-12-07T22:05:00Z",
    }


async def test_the_same_time_another_day_beats_another_time_that_day(box, plan_store):
    own(box, 1, 12, subject="Lunch")
    box.event(9, start=monday(12), minutes=60)
    env = await plan(box, plan_store, "move")
    assert new_times(env) == {"Lunch": "2026-12-08T20:00:00Z"}


async def test_with_its_time_taken_it_goes_as_near_as_it_can(box, plan_store):
    """Monday alone, 11:00 to 13:20 busy: 10:00 is two hours before noon, 13:20 closer."""
    own(box, 1, 12, subject="Lunch")
    box.event(9, start=monday(11), minutes=140)
    env = await plan(box, plan_store, "move", move_to="2026-12-07")
    assert new_times(env) == {"Lunch": "2026-12-07T21:20:00Z"}


async def test_an_evening_event_takes_the_end_of_the_working_day(box, plan_store):
    own(box, 1, 19, subject="Dinner")
    env = await plan(box, plan_store, "move", window="2026-12-04")
    assert new_times(env) == {"Dinner": "2026-12-08T00:00:00Z"}  # Monday 16:00 to 17:00


def test_the_time_of_day_is_the_one_the_plan_shows():
    """Working hours kept in Phoenix, an hour ahead of Los Angeles in winter and level with
    it in summer: across the change in March, noon became 13:00 (review of #335)."""
    hours = {**WORKING_HOURS, "timeZone": {"name": "US Mountain Standard Time"}}
    tz, hour = ZoneInfo("America/Los_Angeles"), timedelta(hours=1)
    lunch = datetime(2027, 3, 12, 12, tzinfo=tz)
    phoenix = clear_time._hours_of(hours, "America/Los_Angeles")
    week = (datetime(2027, 3, 15, tzinfo=tz), datetime(2027, 3, 20, tzinfo=tz))
    slot = clear_time.nearest_slot(
        (lunch, lunch + hour), clear_time._working_time(week, phoenix), [], tz
    )
    assert slot is not None and slot[0].astimezone(tz) == datetime(2027, 3, 15, 12, tzinfo=tz)


def test_a_working_day_that_is_two_dates_here_is_judged_by_both():
    """Working hours kept across the world can start one day here and end the next: an
    event at 1 in the morning goes to 1 in the morning, on the second date."""
    tz, hour = ZoneInfo("America/Los_Angeles"), timedelta(hours=1)

    def at(day, hours, minute=0):
        return datetime(2026, 12, day, hours, minute, tzinfo=tz)

    slot = clear_time.nearest_slot((at(4, 1), at(4, 2)), [(at(7, 20), at(8, 4))], [], tz)
    assert slot == (at(8, 1), at(8, 1) + hour)


def test_the_time_of_day_is_the_clocks_across_a_time_change():
    """Friday 6 March to Monday 9 March 2026: noon is 20:00 UTC, then 19:00."""
    tz, hour = ZoneInfo("America/Los_Angeles"), timedelta(hours=1)

    def at(day, hours):
        return datetime(2026, 3, day, hours, tzinfo=timezone.utc)

    slot = clear_time.nearest_slot((at(6, 20), at(6, 21)), [(at(9, 16), at(10, 0))], [], tz)
    assert slot == (at(9, 19), at(9, 19) + hour)


@pytest.mark.parametrize("show_as", ["busy", "tentative", "oof", "workingElsewhere", "unknown"])
async def test_what_takes_time_there_blocks_its_slot(box, plan_store, show_as):
    own(box, 1, 10, subject="Hour")
    box.event(9, start=monday(9), minutes=60, show_as=show_as)
    env = await plan(box, plan_store, "move")
    assert new_times(env) == {"Hour": "2026-12-07T18:00:00Z"}


async def test_what_takes_no_time_there_blocks_nothing(box, plan_store):
    own(box, 1, 10, subject="Hour")
    box.event(7, start=monday(10), show_as="free")
    box.event(8, start=monday(10), cancelled=True)
    box.invitation(9, start=monday(10), response="declined")
    all_day = box.event(10, start=monday(0), minutes=DAY, show_as="workingElsewhere")
    all_day["isAllDay"] = True
    env = await plan(box, plan_store, "move")
    assert new_times(env) == {"Hour": "2026-12-07T18:00:00Z"}


async def test_a_day_away_is_not_moved_into(box, plan_store):
    own(box, 1, 10, subject="Hour")
    away = box.event(9, start=monday(0), minutes=DAY, show_as="oof")
    away["isAllDay"] = True
    away["start"] = {"dateTime": "2026-12-07T00:00:00.0000000", "timeZone": "UTC"}
    away["end"] = {"dateTime": "2026-12-08T00:00:00.0000000", "timeZone": "UTC"}
    env = await plan(box, plan_store, "move")
    assert new_times(env) == {"Hour": "2026-12-08T18:00:00Z"}


async def test_a_day_that_doesn_t_say_how_it_shows_is_not_moved_into(box, plan_store):
    own(box, 1, 10, subject="Hour")
    day = box.event(9, start=monday(0), minutes=DAY)
    del day["showAs"]
    day["isAllDay"] = True
    day["start"] = {"dateTime": "2026-12-07T00:00:00.0000000", "timeZone": "UTC"}
    day["end"] = {"dateTime": "2026-12-08T00:00:00.0000000", "timeZone": "UTC"}
    env = await plan(box, plan_store, "move")
    assert new_times(env) == {"Hour": "2026-12-08T18:00:00Z"}


async def test_no_free_slot_leaves_one_out_and_places_the_rest(box, plan_store):
    """Nothing is moved outside move_to or over something else, and one that doesn't fit
    blocks no one."""
    own(box, 1, 8, subject="Long", minutes=240)
    own(box, 2, 13, subject="Hour")
    box.event(9, start=monday(10), minutes=7 * 60)
    env = await plan(box, plan_store, "move", move_to="2026-12-07")
    assert left_out(env) == {eid(1): "no_free_slot"}
    assert new_times(env) == {"Hour": "2026-12-07T17:00:00Z"}
    assert "Left out: 1 with no free slot" in says(env)


async def test_a_move_into_whole_days_keeps_to_working_hours(box, plan_store):
    """Saturday 00:00 to Monday 23:59 lands on Monday 09:00, never at midnight or on a
    day the person doesn't work; and no slot runs past the day's end."""
    own(box, 1, 8, subject="Hour")
    own(box, 2, 11, subject="Long", minutes=8 * 60)
    env = await plan(box, plan_store, "move", move_to="2026-12-05/2026-12-08T23:59:00")
    assert new_times(env) == {
        "Hour": "2026-12-07T17:00:00Z",
        "Long": "2026-12-08T17:00:00Z",
    }
    assert env["understood"]["working_hours"] == "the mailbox's"
    assert "Within your working hours" in says(env)


async def test_the_mailbox_s_own_hours_days_and_zone_decide(box, plan_store):
    """Sunday and Monday, 08:30 to 12:00 in New York. 10:00 here is 13:00 there, so the
    nearest hour is the day's last."""
    box.working_hours = {
        "daysOfWeek": ["sunday", "monday"],
        "startTime": "08:30:00.0000000",
        "endTime": "12:00:00.0000000",
        "timeZone": {"name": "Eastern Standard Time"},
    }
    own(box, 1, 10, subject="Hour")
    env = await plan(box, plan_store, "move", move_to="2026-12-05/2026-12-12")
    assert new_times(env) == {"Hour": "2026-12-06T16:00:00Z"}


BAD_HOURS = {
    "the read fails": error(403, "ErrorAccessDenied"),
    "no days": {**WORKING_HOURS, "daysOfWeek": []},
    "a zone nobody knows": {**WORKING_HOURS, "timeZone": {"name": "Customized Time Zone"}},
    "overnight": {**WORKING_HOURS, "startTime": "22:00:00", "endTime": "06:00:00"},
    "no times": {"daysOfWeek": ["monday"]},
    "a day nobody knows": {**WORKING_HOURS, "daysOfWeek": ["someday"]},
}


@pytest.mark.parametrize("hours", BAD_HOURS.values(), ids=BAD_HOURS)
async def test_without_working_hours_it_is_weekdays_9_to_17(box, plan_store, hours):
    """And the summary says those hours, rather than calling them the person's."""
    box.working_hours = hours
    own(box, 1, 8, subject="Hour")
    env = await plan(box, plan_store, "move", move_to="2026-12-05/2026-12-12")
    assert new_times(env) == {"Hour": "2026-12-07T17:00:00Z"}
    assert "Within 09:00 to 17:00 on weekdays" in says(env)
    assert env["understood"]["working_hours"].startswith("not read")


async def test_a_move_to_with_no_working_time_moves_nothing(box, plan_store):
    meeting(box, 1, 10)
    env = await plan(box, plan_store, "move", move_to="2026-12-05/2026-12-07")  # a weekend
    assert env["outcome"] == "nothing_to_do"
    assert left_out(env) == {eid(1): "no_free_slot"}


async def test_a_new_time_is_still_ahead_when_the_plan_is_approved(box, plan_store):
    """Moved to today at 09:00, with 15 minutes to approve it: no slot before 09:15."""
    own(box, 1, 9, subject="Hour")
    env = await plan(box, plan_store, "move", move_to="today")
    assert new_times(env) == {"Hour": "2026-12-03T17:15:00Z"}


async def test_past_the_200_events_read_there_nothing_is_called_free(box, plan_store):
    """201 one-minute events from Monday 09:00: the view stops at the 200th, so the rest
    of the week is unknown and nothing goes there."""
    own(box, 1, 10, subject="Hour")
    for n in range(201):
        box.event(n + 100, start=monday(9) + n, minutes=1)
    env = await plan(box, plan_store, "move")
    assert left_out(env) == {eid(1): "no_free_slot"}


# ── The summary (§5.2, §12.11) ────────────────────────────────────────────


def fits(lines: list[str]) -> bool:
    return len(lines) <= SAYS_MAX_LINES and all(display_width(s) <= PROMPT_WIDTH for s in lines)


async def test_a_cancel_in_full(box, plan_store):
    """Every effect with its count, everyone emailed counted once, and the meetings it
    cancels by title."""
    a_friday(box)
    meeting(box, 4, 14, SAM, LEE, subject="1:1 Sam")
    env = await plan(box, plan_store, window="2026-12-04T09:00:00/2026-12-04T17:00:00", note="Ill")
    assert says(env) == [
        "Can't be undone: cancel 2 meetings, emailing 3 people",
        "Can't be undone: delete 1 event of your own",
        "Can't be undone: decline 1 invitation",
        "Each organizer is told",
        "Cancel «Standup»",
        "Cancel «1:1 Sam»",
        "Window: Fri 4 Dec 2026, 09:00 to 17:00 (America/Los_Angeles)",
        "Note: «Ill»",
    ]


async def test_cancelled_meetings_that_don_t_fit_are_counted(box, plan_store):
    for n in range(1, 11):
        meeting(box, n, 8 + n / 2, minutes=20, subject=f"Meeting {n}")
    env = await plan(box, plan_store, window="2026-12-04T08:00:00/2026-12-04T17:00:00")
    assert says(env) == [
        "Can't be undone: cancel 10 meetings, emailing 1 person",
        *[f"Cancel «Meeting {n}»" for n in range(1, 6)],
        "Cancel «Meeting 6» and 4 more, listed in the answer",
        "Window: Fri 4 Dec 2026, 08:00 to 17:00 (America/Los_Angeles)",
    ]


async def test_the_fullest_cancel_still_names_one_and_says_who_is_told(box, plan_store):
    """All four effects, a window across days with the zone on its own line, a note and
    things left out: who is told joins its effect, so no effect loses its line and at
    least one meeting is named."""
    a_friday(box)
    meeting(box, 4, 14, LEE, subject="X" * 80)
    invite(box, 5, 15, host=STRANGER)
    own(box, 6, 16).update(isAllDay=True)
    for told, words in ((True, "each organizer told"), (False, "organizers not told")):
        env = await plan(
            box,
            plan_store,
            window="2026-12-04T09:00:00/2026-12-08T17:00:00",
            note="N" * 400,
            tell_organizer=told,
        )
        lines = says(env)
        assert fits(lines) and len(lines) == SAYS_MAX_LINES
        assert lines[:4] == [
            "Can't be undone: cancel 2 meetings, emailing 3 people",
            "Can't be undone: delete 1 event of your own",
            f"Can't be undone: decline 1 invitation, {words}",
            "Cancel «Standup» and 1 more, listed in the answer",
        ]
        assert lines[4:6] == [
            "Window: Fri 4 Dec 09:00 to Tue 8 Dec 2026 17:00",
            "Times in America/Los_Angeles",
        ]
        assert lines[7] == "Left out: 1 all day, 1 from strangers"


async def test_a_title_is_cut_by_its_slot(box, plan_store):
    meeting(box, 1, 10, subject="Q" * 90)
    env = await plan(box, plan_store)
    (line,) = [s for s in says(env) if s.startswith("Cancel ")]
    assert line.endswith("…»") and display_width(line) <= PROMPT_WIDTH


async def test_a_move_in_full(box, plan_store):
    a_friday(box)
    env = await plan(box, plan_store, "move", window="2026-12-04T09:00:00/2026-12-04T17:00:00")
    assert says(env) == [
        "Can't be undone: move 1 meeting, emailing 2 people",
        "Move 1 event of your own",
        "Move «Standup» to Mon 7 Dec 2026 11:00",
        "Move «Dentist» to Mon 7 Dec 2026 12:00",
        "Window: Fri 4 Dec 2026, 09:00 to 17:00 (America/Los_Angeles)",
        "Within your working hours; others' time not known",
        "Left out: 1 not yours",
    ]


async def test_own_events_share_a_line_when_room_is_short(box, plan_store):
    """The meeting keeps its line; the user's own say how many and from when."""
    meeting(box, 1, 9, subject="Standup")
    for n in range(2, 8):
        own(box, n, 8 + n, subject=f"Own {n}")
    env = await plan(box, plan_store, "move", window="2026-12-04T09:00:00/2026-12-04T17:00:00")
    assert says(env) == [
        "Can't be undone: move 1 meeting, emailing 1 person",
        "Move 6 events of your own, from Mon 7 Dec 2026 10:00",
        "Move «Standup» to Mon 7 Dec 2026 09:00",
        "Window: Fri 4 Dec 2026, 09:00 to 17:00 (America/Los_Angeles)",
        "Within your working hours; others' time not known",
    ]


@pytest.mark.parametrize(("meetings", "planned"), [(5, True), (6, False)])
async def test_every_moved_meeting_has_its_line_or_the_plan_is_refused(
    box, plan_store, meetings, planned
):
    """Its people are emailed that time, so it is never "and 2 more"."""
    for n in range(1, meetings + 1):
        meeting(box, n, 8 + n, subject=f"Meeting {n}")
    window = "2026-12-04T09:00:00/2026-12-04T17:00:00"
    if not planned:
        with pytest.raises(ValueError, match="Move fewer meetings at once"):
            await plan(box, plan_store, "move", window=window)
        return
    env = await plan(box, plan_store, "move", window=window)
    assert sum(line.startswith("Move «Meeting") for line in says(env)) == meetings


async def test_own_events_take_no_line_a_meeting_needs(box, plan_store):
    """Four meetings and one event of the user's own, with four lines for them: the
    meetings have them, and the event's count says when it goes."""
    for n in range(1, 5):
        meeting(box, n, 8 + n, subject=f"Meeting {n}")
    own(box, 9, 14)
    env = await plan(box, plan_store, "move", window="2026-12-04T09:00:00/2026-12-04T17:00:00")
    lines = says(env)
    assert len(lines) == SAYS_MAX_LINES
    assert lines[1] == "Move 1 event of your own, from Mon 7 Dec 2026 14:00"
    assert [line.split("»")[0] for line in lines[2:6]] == [
        f"Move «Meeting {n}" for n in range(1, 5)
    ]


async def test_a_long_list_left_out_never_refuses_a_plan(box, plan_store):
    """Counted on one line when its words don't fit."""
    reasons = ("yours", "all_day", "stranger_invite", "already_so", "unreadable", "over_cap")
    counts = {reason: 11 for reason in reasons}
    words = clear_time.LEFT_WORDS
    assert left_lines(counts, words, "event", 1) == ["Left out: 66 events, listed in the answer"]
    assert len(left_lines(counts, words, "event", 2)) == 2


@pytest.mark.parametrize("how", TABLE)
async def test_the_line_budget_of_each_how(box, plan_store, how):
    """20 events of every kind, the longest titles, and everything left out: 8 lines."""
    for n in range(1, 25):
        kind = n % 4
        if kind == 1 and how != "move":
            invite(box, n, n / 3, subject="I" * 90)
        elif kind == 2 and (how != "move" or n < 8):
            meeting(box, n, n / 3, SAM, f"p{n}@example.com", subject="M" * 90)
        elif kind == 3:
            own(box, n, n / 3, subject="O" * 90)
        else:
            invite(box, n, n / 3, host=STRANGER)
    kwargs = {} if how == "move" else {"note": "N" * 400}
    env = await plan(box, plan_store, how, window="2026-12-04/2026-12-06", **kwargs)
    assert fits(says(env))


async def test_the_fullest_tentative_still_says_what_happens_to_the_rest(box, plan_store):
    """A window in a zone that needs its own line, several series, a note, and two lines of
    what was left out: 8 lines, and none is cut."""
    for n in range(3):
        asked(box, 10 * (n + 1), 10 + n)
    for n in range(90, 120):
        invite(box, n, 14, host=STRANGER)
    own(box, 120, 15)
    own(box, 121, 12).update(isAllDay=True)
    invite(box, 122, 16, response="tentativelyAccepted")
    unreadable = invite(box, 123, 17)
    unreadable["@odata.etag"] = None
    for n in range(130, 150):
        invite(box, n, 18)
    config = Config(timezone="America/Argentina/ComodRivadavia")
    window = "2026-12-04T10:00:00/2026-12-05T11:30:00"
    env = await plan(box, plan_store, "tentative", window=window, config=config, note="N" * 400)
    assert fits(says(env)) and len(says(env)) == SAYS_MAX_LINES
    assert rest_lines(env) == ["Outlook marks the rest of 3 series tentative"]


async def test_the_answer_lists_each_event_by_the_number_skip_takes(box, plan_store):
    a_friday(box)
    env = await plan(box, plan_store)
    assert rows(env) == [
        {
            "n": 1,
            "start": "2026-12-04T18:00:00Z",
            "end": "2026-12-04T19:00:00Z",
            "action": "decline",
            "emails": 1,
            "organizer": HOST,
            "others_wrote": {"subject": "Review"},
        },
        {
            "n": 2,
            "start": "2026-12-04T19:00:00Z",
            "end": "2026-12-04T20:00:00Z",
            "action": "cancel",
            "emails": 2,
            "others_wrote": {"subject": "Standup"},
        },
        {
            "n": 3,
            "start": "2026-12-04T20:00:00Z",
            "end": "2026-12-04T21:00:00Z",
            "action": "delete",
            "emails": 0,
            "others_wrote": {"subject": "Dentist"},
        },
    ]
    assert "items" not in env["plan"]


# ── Routes, gates and notes ───────────────────────────────────────────────


@pytest.mark.parametrize("how", ["cancel", "move"])
async def test_only_the_user_s_own_events_go_on_the_mailbox_route(box, plan_store, how):
    own(box, 1, 10)
    env = await plan(box, plan_store, how)
    assert env["plan"]["route"] == plans.MAILBOX
    assert env["next"][0]["tool"] == CARRY_OUT
    await carry(box, plan_store, env, config=NO_SEND)
    assert box.told == [] and len(writes(box)) == 1


@pytest.mark.parametrize("how", ["cancel", "move"])
async def test_it_says_how_many_it_emails_are_new_to_the_person(box, plan_store, how):
    """Each once, whoever else is on the meetings; someone an older letter went to isn't."""
    meeting(box, 1, 10, SAM, "new@example.net", "Newer@example.net")
    meeting(box, 2, 11, "new@example.net", "old@example.net")
    box.sent = [letter([SAM], sender=ACCOUNT) for _ in range(300)]
    box.sent.append(letter(["old@example.net"], sender=ACCOUNT, sent="2019-01-01T10:00:00Z"))
    env = await plan(box, plan_store, how)
    assert env["understood"]["new_to_you"] == 2
    meeting(box, 1, 10, SAM)
    del box.events[eid(2)]
    env = await plan(box, plan_store, how)
    assert env["understood"]["new_to_you"] == 0
    box.events[eid(1)]["attendees"] = []
    env = await plan(box, plan_store, how)
    assert "new_to_you" not in env["understood"]


async def test_anything_that_emails_goes_on_the_far_reaching_route(box, plan_store):
    a_friday(box)
    env = await plan(box, plan_store)
    assert env["plan"]["route"] == plans.FAR_REACHING
    with pytest.raises(PlanRefusedError):
        await carry(box, plan_store, env, tool=CARRY_OUT)
    assert writes(box) == []


async def test_mail_send_withheld_answers_untold(box, plan_store):
    """D5."""
    invite(box, 1, 10)
    env = await plan(box, plan_store, "decline", config=NO_SEND)
    assert (env["outcome"], env["plan"]["route"]) == ("planned", plans.MAILBOX)
    assert "The organizers are not told" in says(env)
    assert env["understood"]["told"] == "allow_categories withholds mail_send"
    await carry(box, plan_store, env, config=NO_SEND)
    assert bodies(box) == [{"sendResponse": False}] and box.told == []


@pytest.mark.parametrize(
    ("how", "kwargs"),
    [("cancel", {}), ("move", {}), ("decline", {"note": "Sorry"})],
)
async def test_mail_send_withheld_blocks_what_can_t_go_untold(box, plan_store, how, kwargs):
    invite(box, 1, 10)
    meeting(box, 2, 11)
    env = await plan(box, plan_store, how, config=NO_SEND, **kwargs)
    assert (env["outcome"], env["plan_id"]) == ("blocked", None)
    assert [m["category"] for m in env["plan"]["blocked"]["missing"]] == [CATEGORY_MAIL_SEND]


@pytest.mark.parametrize(
    ("config", "refusal"),
    [
        (NO_SEND, PermissionDeniedError),
        (SEND_ONLY, PermissionDeniedError),
        (Config(timezone=ZONE, read_only=True), ReadOnlyError),
    ],
)
async def test_a_gate_closed_since_refuses_before_any_request(box, plan_store, config, refusal):
    a_friday(box)
    env = await plan(box, plan_store)
    before = len(box.graph.seen)
    with pytest.raises(refusal):
        await carry(box, plan_store, env, config=config)
    assert len(box.graph.seen) == before


async def test_a_note_goes_with_every_cancellation_and_told_answer(box, plan_store):
    a_friday(box)
    env = await plan(box, plan_store, note="I'm ill")
    await carry(box, plan_store, env)
    assert bodies(box) == [
        None,
        {"sendResponse": True, "comment": "I'm ill"},
        {"comment": "I'm ill"},
    ]


async def test_an_untold_answer_carries_no_note(box, plan_store):
    """The cancellation's people read it; the organizer, told nothing, doesn't."""
    a_friday(box)
    env = await plan(box, plan_store, note="I'm ill", tell_organizer=False)
    await carry(box, plan_store, env)
    assert {"sendResponse": False} in bodies(box)
    assert bodies(box).count({"comment": "I'm ill"}) == 1


async def test_a_note_nobody_would_read_is_refused(box, plan_store):
    own(box, 1, 10)
    with pytest.raises(ValueError, match="nobody to read a note"):
        await plan(box, plan_store, note="Hi")


# ── Carrying it out: each checked again, each on its own ──────────────────


def moved(row):
    row["start"] = {"dateTime": utc(friday(15)), "timeZone": "UTC"}
    row["end"] = {"dateTime": utc(friday(16)), "timeZone": "UTC"}


MATERIAL = {
    "moved": moved,
    "another attendee": lambda row: row["attendees"].append(
        {"emailAddress": {"address": "new@example.com"}, "type": "required"}
    ),
    "renamed": lambda row: row.update(subject="Something else"),
    "not yours now": lambda row: row.update(isOrganizer=False),
    "all day now": lambda row: row.update(isAllDay=True),
}


@pytest.mark.parametrize("how", ["cancel", "move"])
@pytest.mark.parametrize("change", MATERIAL.values(), ids=MATERIAL)
async def test_one_changed_since_approval_refuses_the_whole_plan(box, plan_store, how, change):
    for n in (1, 2, 3):
        meeting(box, n, 9 + n)
    env = await plan(box, plan_store, how)
    change(box.events[eid(2)])
    box.events[eid(2)]["@odata.etag"] = box.etag()
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert writes(box) == []


@pytest.mark.parametrize("how", ["cancel", "move"])
@pytest.mark.parametrize("change", MATERIAL.values(), ids=MATERIAL)
async def test_one_changed_while_others_were_done_is_left_alone(box, plan_store, how, change):
    """The second changes after the first write: no write reaches it, and the third goes
    ahead."""
    for n in (1, 2, 3):
        meeting(box, n, 9 + n)
    env = await plan(box, plan_store, how)

    def meanwhile(before):
        if before == 0:
            change(box.events[eid(2)])
            box.events[eid(2)]["@odata.etag"] = box.etag()

    box.on_write = meanwhile
    done = await carry(box, plan_store, env)
    assert [path.split("/")[3] for _, path in writes(box)] == [eid(1), eid(3)]
    assert statuses(done) == [("done", None), ("failed", "changed_since"), ("done", None)]


async def test_a_window_cleared_in_two_runs_reports_what_the_first_did(box, plan_store):
    """Declined and cancelled events are off the calendar by the second run: they are
    ``already_done``, not "gone", and nothing is sent twice."""
    invite(box, 1, 10)
    meeting(box, 2, 11)
    invite(box, 3, 12)
    env = await plan(box, plan_store)

    class Two(plans.ActDeadline):
        def may_start(self) -> bool:
            return len(box.writes) < 2

    done = await carry(box, plan_store, env, deadline=Two())
    assert [s for s, _ in statuses(done)] == ["done", "done", "not_attempted"]
    assert set(box.events) == {eid(3)}
    again = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(again)] == ["already_done", "already_done", "done"]
    assert len(box.told) == len(box.writes) == 3


THURSDAY = "2026-12-03T09:00:00/2026-12-03T17:00:00"  # today, from NOW


def soon(box, how: str) -> None:
    """Two events ``how`` acts on: one that starts in five minutes, one in two hours."""
    for n, start in ((1, 5), (2, 120)):
        if how in ("decline", "tentative"):
            box.invitation(n, host=HOST, start=start, show_as="tentative")
        else:
            box.event(n, start=start, attendees=(SAM,) if how != "delete" else ())


@pytest.mark.parametrize("how", ["decline", "tentative", "cancel", "delete", "move"])
async def test_one_begun_since_is_left_alone(box, how):
    """Planned five minutes before it starts, approved nine minutes into it: the people
    in it hear nothing, and the next event still goes."""
    clock = [NOW]
    plan_store = store.PlanStore(clock=lambda: clock[0])
    soon(box, how)
    asked = "cancel" if how == "delete" else how
    env = await plan(box, plan_store, asked, window=THURSDAY)
    assert len(items(plan_store, env)) == 2
    clock[0] = NOW + timedelta(minutes=14)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("failed", "begun"), ("done", None)]
    assert [path.split("/")[3] for _, path in writes(box)] == [eid(2)]


async def test_one_about_to_begin_is_still_reached(box, plan_store):
    """Clearing the next hour must reach a meeting that starts in five minutes."""
    soon(box, "cancel")
    env = await plan(box, plan_store, window=THURSDAY)
    assert statuses(await carry(box, plan_store, env)) == [("done", None)] * 2


async def test_one_gone_since_says_what_it_may_have_been(box, plan_store):
    """An invitation may have been declined by hand; a meeting of the user's own can't be."""
    invite(box, 1, 10)
    meeting(box, 2, 11)
    invite(box, 3, 12)
    env = await plan(box, plan_store)
    del box.events[eid(1)], box.events[eid(2)]
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["gone", "gone", "done"]
    assert done["items"][0]["message"] == many_events.NOT_ON_CALENDAR
    assert done["items"][1]["message"] == change_meeting.GONE


@pytest.mark.parametrize("how", ["decline", "cancel"])
async def test_answers_name_the_version_just_read_and_cancellations_none(box, plan_store, how):
    """Graph holds an answer to it (P-B1 b); on ``/cancel`` it is unmeasured."""
    invite(box, 1, 10)
    invite(box, 2, 11)
    meeting(box, 3, 12)
    env = await plan(box, plan_store, how)
    box.resave(eid(1)), box.resave(eid(2))
    now = {eid(n): box.events[eid(n)]["@odata.etag"] for n in (1, 2)}
    done = await carry(box, plan_store, env)
    assert {s for s, _ in statuses(done)} == {"done"}
    sent = {w.path.split("/")[3]: w.headers.get("if-match") for w in box.writes}
    assert sent == ({**now, eid(3): None} if how == "cancel" else now)


async def test_an_event_of_your_own_someone_joined_is_never_deleted(box, plan_store):
    """Planned as a delete that emails no one: with a guest on it now it would be a
    cancellation, so the plan is refused."""
    own(box, 1, 10)
    env = await plan(box, plan_store)
    box.events[eid(1)]["attendees"] = [{"emailAddress": {"address": SAM}, "type": "required"}]
    with pytest.raises(PlanRefusedError):
        await carry(box, plan_store, env)
    assert writes(box) == []


async def test_two_occurrences_of_a_series_both_move(box, plan_store):
    """Moving the first gives the second a new version and nothing else: it still goes,
    under that version."""
    box.series(10, first=friday(10), attendees=(SAM,), subject="Standup")
    box.events[eid(12)].update(
        start={"dateTime": utc(friday(14)), "timeZone": "UTC"},
        end={"dateTime": utc(friday(15)), "timeZone": "UTC"},
    )
    box.siblings = True
    env = await plan(box, plan_store, "move")
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None), ("done", None)]


def after(n: int, box) -> plans.ActDeadline:
    """A deadline that passes once ``n`` writes were made."""

    class Deadline(plans.ActDeadline):
        def may_start(self) -> bool:
            return len(box.writes) < n

    return Deadline()


def two_of_a_series(box, host: str | None = None) -> None:
    """Two occurrences of one series on Friday; moving one gives the other a new version."""
    whose = {"host": host} if host else {"attendees": (SAM,)}
    box.series(10, first=friday(10), subject="Standup", **whose)
    box.events[eid(12)].update(
        start={"dateTime": utc(friday(14)), "timeZone": "UTC"},
        end={"dateTime": utc(friday(15)), "timeZone": "UTC"},
    )
    box.siblings = True


@pytest.mark.parametrize("first", ["done", "unknown_outcome"])
async def test_a_move_cut_short_is_finished_by_the_next_call(box, plan_store, first):
    """The first call moved one occurrence, or may have, and ran out of time. The other's
    new version is this plan's own doing: the next call moves it, and the first never
    twice."""
    two_of_a_series(box)
    env = await plan(box, plan_store, "move")
    if first != "done":
        box.lost["PATCH", f"{EVENT}{eid(11)}"] = error(503, "ServiceUnavailable")
    done = await carry(box, plan_store, env, deadline=after(1, box))
    assert statuses(done)[1] == ("not_attempted", "deadline")
    done = await carry(box, plan_store, env)
    ended = "already_done" if first == "done" else first
    assert [s for s, _ in statuses(done)] == [ended, "done"]
    assert writes(box) == [("PATCH", f"{EVENT}{eid(n)}") for n in (11, 12)]


@pytest.mark.parametrize("why", ["edited", "never read"])
async def test_a_move_cut_short_leaves_one_someone_else_changed(box, plan_store, why):
    """Between the two calls the other occurrence was edited; or the first call never read
    it, so nothing says its version alone moved. The next call refuses, and moves nothing."""
    two_of_a_series(box)
    env = await plan(box, plan_store, "move")
    read, broken = type(box)._get_event, [why == "never read"]

    def failing(seen, match):
        if broken[0] and match.group(1) == eid(12):
            return error(500, "InternalServerError")
        return read(box, seen, match)

    box.graph.on(r"/me/events/([^/]+)", failing)
    await carry(box, plan_store, env, deadline=after(1, box))
    broken[0] = False
    if why == "edited":
        box.events[eid(12)]["location"] = {"displayName": "Room 2"}
    with pytest.raises(PlanRefusedError, match="edited"):
        await carry(box, plan_store, env)
    assert writes(box) == [("PATCH", f"{EVENT}{eid(11)}")]


async def test_another_occurrence_changed_by_someone_is_still_left_alone(box, plan_store):
    """A sibling whose version and title both moved was changed by someone."""
    box.series(10, first=friday(10), attendees=(SAM,), subject="Standup")
    box.events[eid(12)].update(
        start={"dateTime": utc(friday(14)), "timeZone": "UTC"},
        end={"dateTime": utc(friday(15)), "timeZone": "UTC"},
    )
    box.siblings = True
    env = await plan(box, plan_store, "move")
    box.on_write = lambda before: box.events[eid(12)].update(location={"displayName": "Room 2"})
    done = await carry(box, plan_store, env)
    assert statuses(done)[1] == ("failed", "changed_since")
    assert len(writes(box)) == 1


async def test_an_unrelated_event_with_a_new_version_is_left_alone(box, plan_store):
    """Only a series this run changed explains a new version: any other event's means an
    edit the person didn't see, its note included."""
    meeting(box, 1, 10)
    meeting(box, 2, 11)
    env = await plan(box, plan_store, "move")

    def noted(before):
        if before == 0:
            box.events[eid(2)]["@odata.etag"] = box.etag()

    box.on_write = noted
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None), ("failed", "changed_since")]
    assert writes(box) == [("PATCH", f"{EVENT}{eid(1)}")]


async def test_an_unrelated_event_saved_between_two_calls_is_not_moved(box, plan_store):
    """Across calls too: the first moved another meeting, which explains nothing here."""
    meeting(box, 1, 10)
    meeting(box, 2, 11)
    env = await plan(box, plan_store, "move")
    done = await carry(box, plan_store, env, deadline=after(1, box))
    assert statuses(done) == [("done", None), ("not_attempted", "deadline")]
    box.events[eid(2)]["@odata.etag"] = box.etag()
    with pytest.raises(PlanRefusedError, match="edited"):
        await carry(box, plan_store, env)
    assert writes(box) == [("PATCH", f"{EVENT}{eid(1)}")]


async def test_a_slot_taken_since_leaves_that_one_where_it_is(box, plan_store):
    """Not moved there, nor anywhere the person didn't approve; the other still goes."""
    own(box, 1, 10, subject="First")
    meeting(box, 2, 11, subject="Second")
    env = await plan(box, plan_store, "move")
    box.event(9, start=monday(10.5), minutes=15)
    before = dict(box.events[eid(1)]["start"])
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("failed", "slot_taken"), ("done", None)]
    assert done["outcome"] == "partly_carried_out"
    assert box.events[eid(1)]["start"] == before
    assert [path for _, path in writes(box)] == [f"{EVENT}{eid(2)}"]


async def test_a_slot_past_what_is_read_now_is_not_moved_into(box, plan_store):
    """Since planned, the days before the second one's new time filled up past the 200
    events a view gives: it can't be called free, so it stays, and the first still goes."""
    own(box, 1, 10, subject="First")
    own(box, 2, 11, minutes=450, subject="Long")
    env = await plan(box, plan_store, "move")
    assert new_times(env) == {"First": "2026-12-07T18:00:00Z", "Long": "2026-12-08T17:30:00Z"}
    for n in range(201):
        box.event(n + 100, start=monday(18) + n / 10, minutes=0.1)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None), ("not_attempted", "slot_unconfirmed")]
    assert writes(box) == [("PATCH", f"{EVENT}{eid(1)}")]


async def test_a_rerun_after_a_slot_was_taken_moves_nothing_twice(box, plan_store):
    """The second call finds the first event at its own new time, which blocks nothing of
    its own, and does only what was left."""
    own(box, 1, 10, subject="First")
    own(box, 2, 11, subject="Second")
    env = await plan(box, plan_store, "move")
    block = box.event(9, start=monday(10.5), minutes=15)
    await carry(box, plan_store, env)
    del box.events[block["id"]]
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["done", "already_done"]
    assert [path for _, path in writes(box)] == [f"{EVENT}{eid(2)}", f"{EVENT}{eid(1)}"]


UNSURE = {
    "503": (503, {"error": {"code": "ServiceUnavailable", "message": "Busy"}}),
    "no answer": httpx.ReadTimeout("slow"),
}
CALLS = {
    "cancel": ("POST", f"{EVENT}{eid(2)}/cancel"),
    "move": ("PATCH", f"{EVENT}{eid(2)}"),
}


@pytest.mark.parametrize("made", [True, False], ids=["made", "not made"])
@pytest.mark.parametrize("answer", UNSURE.values(), ids=UNSURE)
@pytest.mark.parametrize("how", CALLS)
async def test_one_graph_never_answered_is_not_sent_again(box, plan_store, how, answer, made):
    """Sent once, whether or not it was made; the others go ahead, and the same plan
    again sends nothing more for it."""
    for n in (1, 2, 3):
        meeting(box, n, 9 + n)
    env = await plan(box, plan_store, how)
    (box.lost if made else box.fail)[CALLS[how]] = answer
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["done", "unknown_outcome", "done"]
    again = await carry(box, plan_store, env)
    assert len(writes(box)) == 3
    assert again["items"][1]["status"] == "unknown_outcome"


async def test_a_refused_cancellation_stops_none_of_the_others(box, plan_store):
    for n in (1, 2, 3):
        meeting(box, n, 9 + n)
    env = await plan(box, plan_store)
    box.fail[CALLS["cancel"]] = error(400, "ErrorInvalidRequest")
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["done", "failed", "done"]
    assert len(writes(box)) == 3 and len(box.told) == 2


async def undo_plan(box, plan_store, done) -> dict:
    return await plan_undo(
        box.client,
        receipt=done["receipt"],
        config=CONFIG,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
    )


@pytest.mark.parametrize("how", ["decline", "tentative", "cancel", "delete", "move"])
@pytest.mark.parametrize("when", ["before any", "after the first"])
async def test_one_on_someone_else_s_calendar_since_is_left_alone(box, plan_store, how, when):
    """Asked for its calendar, Outlook.com still names the user's own (p60)."""
    soon(box, how)
    env = await plan(box, plan_store, "cancel" if how == "delete" else how, window=THURSDAY)
    assert len(items(plan_store, env)) == 2
    if when == "before any":
        box.onto(box.events[eid(2)], SHARED)
        with pytest.raises(PlanRefusedError, match="calendar of yours"):
            await carry(box, plan_store, env)
        assert writes(box) == []
        return
    box.on_write = lambda before: box.onto(box.events[eid(2)], SHARED)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None), ("failed", "changed_since")]
    assert [path.split("/")[3] for _, path in writes(box)] == [eid(1)]


async def test_a_moved_event_on_someone_else_s_calendar_is_not_undone(box, plan_store):
    """Of two it moved, one is on a shared calendar by the time of the undo, and the other
    goes there once the undo is planned."""
    own(box, 1, 10, subject="Dentist")
    own(box, 2, 11, subject="Plumber")
    done = await carry(box, plan_store, await plan(box, plan_store, "move"))
    made = len(box.writes)
    box.onto(box.events[eid(1)], SHARED)
    undo = await undo_plan(box, plan_store, done)
    assert [i["id"] for i in items(plan_store, undo)] == [eid(2)]
    assert undo["understood"]["left_out"] == {"would_notify": 1}
    box.onto(box.events[eid(2)], SHARED)
    with pytest.raises(PlanRefusedError):
        await carry(box, plan_store, undo)
    assert len(box.writes) == made


@pytest.mark.parametrize(("confirmed", "planned", "made"), [(True, 42, 61), (False, 82, 101)])
async def test_undoing_20_moves_stays_under_its_ceilings(box, plan_store, confirmed, planned, made):
    """One of them is on another calendar of the user's own since, which is found too; and
    no reply in a batch need confirm its ids."""
    box.graph.batch_preference_applied = confirmed
    for n in range(1, 21):
        own(box, n, n / 2, minutes=15)
    done = await carry(box, plan_store, await plan(box, plan_store, "move"))
    box.onto(box.events[eid(1)], KIDS)
    undo = await undo_plan(box, plan_store, done)
    assert len(items(plan_store, undo)) == 20
    assert undo["graph_requests"] == planned <= 100
    most = plans.act_ceiling(stored(plan_store, undo))
    back = await carry(box, plan_store, undo)
    assert back["graph_requests"] == made <= most == 104


async def test_the_receipt_undoes_only_what_emailed_no_one(box, plan_store):
    """An event of the user's own goes back; a meeting moved emailed its people, so it is
    left to them."""
    own(box, 1, 10, subject="Dentist")
    meeting(box, 2, 11, subject="Standup")
    was = dict(box.events[eid(1)]["start"])
    env = await plan(box, plan_store, "move")
    done = await carry(box, plan_store, env)
    assert done["receipt"]["cannot_undo"] == [{"what": RECEIVED, "ref": eid(2)}]
    undo = await undo_plan(box, plan_store, done)
    assert [i["id"] for i in items(plan_store, undo)] == [eid(1)]
    await act.carry_out(
        box.client,
        tool=CARRY_OUT,
        summary=undo["plan"]["says"],
        plan_id=undo["plan_id"],
        skip=None,
        config=CONFIG,
        account=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
    )
    back = private.when_from_graph(box.events[eid(1)]["start"])
    assert back["utc"] == private.when_from_graph(was)["utc"]


async def test_a_cancellation_s_receipt_says_what_can_t_come_back(box, plan_store):
    a_friday(box)
    env = await plan(box, plan_store)
    done = await carry(box, plan_store, env)
    assert done["receipt"]["cannot_undo"] == [
        {"what": RECEIVED, "ref": eid(1)},
        {"what": RECEIVED, "ref": eid(2)},
    ]
    assert receipts.expand(receipts.validate_receipt(done["receipt"], account=ACCOUNT)) == []


async def test_requests_stay_under_the_ceilings(box, plan_store):
    """Planning a move of 20, and carrying it out."""
    for n in range(1, 21):
        own(box, n, n / 2, minutes=15)
    env = await plan(box, plan_store, "move")
    assert env["graph_requests"] == 3 <= budget.CEILINGS[TOOL]
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None)] * 20
    assert done["graph_requests"] <= plans.act_ceiling(stored(plan_store, env)) == 146


async def test_planning_invitations_stays_under_its_ceiling(box, plan_store):
    box.sent = [letter([HOST], sender=ACCOUNT) for _ in range(400)]
    for n in range(1, 10):
        invite(box, n, 8 + n, host=f"s{n}@example.net")
    invite(box, 10, 18)
    env = await plan(box, plan_store, "decline")
    assert env["graph_requests"] <= 13 <= budget.CEILINGS[TOOL]
    assert env["understood"]["strangers_not_searched"] == 4


@pytest.mark.parametrize(("how", "most"), [("cancel", 13), ("move", 11)])
async def test_the_most_planning_asks_for(box, plan_store, how, most):
    """Two pages of each view, and five searches for each kind of unknown person: the
    organizers, and the people on the user's own meetings. The sent table is one page
    here, and two more at most."""
    box.sent = [letter([HOST], sender=ACCOUNT) for _ in range(400)]
    for n in range(1, 7):
        invite(box, n, 8 + n, host=f"s{n}@example.net")
    meeting(box, 7, 15, *(f"p{n}@example.net" for n in range(6)))
    for n in range(101):  # the rest of each window, shown as free
        own(box, 100 + n, 16, minutes=5, show_as="free")
        box.event(300 + n, start=friday(16) + 3 * 24 * 60, minutes=5, show_as="free")
    env = await plan(box, plan_store, how)
    assert (env["outcome"], env["graph_requests"]) == ("planned", most)
    assert most + 2 <= budget.CEILINGS[TOOL]
    assert env["understood"]["new_to_you"] == 6


@pytest.mark.parametrize("cast", [True, False])
async def test_the_most_a_tentative_plan_asks_for(box, plan_store, cast):
    """20 series read with the first page of sent mail, and what must follow still fits:
    the sent table read again without its cast, its other pages, and five searches. Past
    that a series isn't read, and the line says it may change too."""
    full = [letter(["sam@example.com"], sender=ACCOUNT)] * 100

    def pages(seen, match):
        if seen.search:
            return {"value": [letter([seen.search], sender=ACCOUNT)] if HOST in seen.search else []}
        if not cast and "eventMessage" in (seen.params.get("$select") or ""):
            return error(400, "BadRequest")
        n = int(seen.params.get("$skip") or 0)
        link = f"https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages?$skip={n + 1}"
        return {"value": full, "@odata.nextLink": link}

    box.graph.on("/me/mailFolders/sentitems/messages", pages)
    box.sent = [letter([SAM], sender=ACCOUNT)]
    for n in range(21):
        box.series(
            100 + 10 * n,
            host=SAM if n < 20 else STRANGER,
            first=friday(8) + 30 * n,
            minutes=20,
            count=1,
        )
    for n in range(4):
        invite(box, n + 1, 19, host=f"s{n}@example.net")
    env = await plan(box, plan_store, "tentative")
    assert len(items(plan_store, env)) == 20
    assert env["graph_requests"] == 29 + (not cast) <= budget.CEILINGS[TOOL]
    assert rest_lines(env) == ["Outlook marks the rest of 20 series tentative"]


# ── The plan type's own check ─────────────────────────────────────────────

TAMPERED = {
    "cancel": {
        "another calendar": lambda p: p["items"][0]["event"].update(own_calendar=False),
        "someone never written to": lambda p: p["items"][0]["event"]["organizer"].update(
            known=False
        ),
        "not who is emailed": lambda p: p["items"][1].update(notify=[SAM]),
        "a delete of a meeting": lambda p: p["items"][1].update(action="delete", notify=[]),
        "a cancel called a decline plan": lambda p: p.update(how="decline"),
        "one told and one not": lambda p: p["items"][3].update(notify=[], send_response=False),
        "outside the window": lambda p: p.update(
            window={"start": "2026-12-05T08:00:00Z", "end": "2026-12-06T08:00:00Z"}
        ),
        "out of order": lambda p: p["items"].reverse(),
        "counted wrong": lambda p: p.update(left_out={"yours": 1}),
        "a move's window": lambda p: p.update(move_to=p["window"]),
    },
    "move": {
        "longer than it was": lambda p: p["items"][0]["move_to"].update(
            end=p["items"][1]["move_to"]["end"]
        ),
        "shorter than it was": lambda p: p["items"][0]["move_to"].update(
            end=shapes.when_at(
                shapes.check_utc(p["items"][0]["move_to"]["end"]["utc"]) - timedelta(minutes=30),
                ZONE,
            )
        ),
        "a time already past": lambda p: p.update(
            made="2026-12-07T19:00:00Z", expires="2026-12-07T19:15:00Z"
        ),
        "two at one time": lambda p: p["items"][1].update(move_to=p["items"][0]["move_to"]),
        "outside move_to": lambda p: p.update(
            move_to={"start": "2026-12-08T08:00:00Z", "end": "2026-12-09T08:00:00Z"}
        ),
        "nobody's hours": lambda p: p.update(working_hours="any"),
        "others' time called known": lambda p: p["items"][0].update(availability="no_attendees"),
        "a note": lambda p: p.update(agent_wrote={"note": "Hi"}),
    },
}


@pytest.mark.parametrize(
    ("how", "change"),
    [
        pytest.param(how, c, id=f"{how}: {name}")
        for how, d in TAMPERED.items()
        for name, c in d.items()
    ],
)
async def test_a_plan_that_breaks_a_rule_is_never_stored(box, plan_store, how, change):
    a_friday(box)
    invite(box, 4, 13, host=SAM)
    env = await plan(box, plan_store, how)
    good = stored(plan_store, env)
    plans.validate_plan(good)
    change(good)
    with pytest.raises((ValueError, TypeError, KeyError)):
        good["route"], good["needs"] = plans.route(good), plans.needs(good)
        plans.validate_plan({**good, "says": clear_time.summarize(good)})


@pytest.mark.parametrize(
    "change",
    [
        lambda p: p["items"][0].pop("series_response"),
        lambda p: [item.update(series_response="tentative") for item in p["items"][:2]],
        lambda p: p["items"][1].update(series_response="answered"),
        lambda p: p["items"][2].update(series_response="unanswered"),
        lambda p: (
            p.update(how="decline"),
            [item.update(action="decline") for item in p["items"]],
        ),
    ],
    ids=["not said", "not a word for it", "two answers", "of one event", "of a decline"],
)
async def test_what_a_plan_says_of_a_series_is_never_stored_wrong(box, plan_store, change):
    two_of_a_series(box, host=HOST)
    invite(box, 1, 16)
    good = stored(plan_store, await plan(box, plan_store, "tentative"))
    plans.validate_plan(good)
    change(good)
    with pytest.raises((ValueError, TypeError, KeyError)):
        plans.validate_plan({**good, "says": clear_time.summarize(good)})
