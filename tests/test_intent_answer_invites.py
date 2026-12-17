"""``outlook_answer_invites`` (contracts §5.4 answer_invites, §12.10; 7b-2 step 4): one
answer to up to 20 invitations, planned, and the runner that gives it.

One approval here can email 20 people, and no answer can be taken back. What these hold,
in the order that matters:

- the summary's counts and names are exactly what is written, in at most 8 lines of 62
  columns, and what doesn't fit is counted, never dropped;
- a stranger is never answered, told or not, whatever was answered before;
- each invitation is held to what was approved before its own write, and one that changed
  is never answered;
- each answer is its own write, sent once: one that fails, or whose outcome Graph never
  gave, neither stops nor repeats nor hides another;
- ``mail_send`` withheld, or ``read_only``, refuses before any request.

``ManyBox.told`` is who each write would email, as the fake has it: what Outlook.com
really sends is for ``test_live_intent_many_events*.py``.
"""

from __future__ import annotations

import asyncio
import json
from datetime import timedelta

import httpx
import pytest
from mcp.server.mcpserver.tools.base import Tool

from outlook_mcp import throttle
from outlook_mcp.config import Config
from outlook_mcp.errors import GraphAPIError, PermissionDeniedError, PlanRefusedError, ReadOnlyError
from outlook_mcp.intents import (
    act,
    answer_invites,
    budget,
    change_meeting,
    envelope,
    ids,
    many_events,
    plans,
    receipts,
    shapes,
    store,
    transport,
)
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.says import PROMPT_WIDTH, SAYS_MAX_LINES, display_width
from outlook_mcp.intents.undo import plan_undo
from outlook_mcp.permissions import CATEGORY_CALENDAR_WRITE, CATEGORY_MAIL_SEND
from tests.intent_fakes import error, letter
from tests.intent_schedule_fakes import HOST, KIDS, SHARED, ManyBox, utc
from tests.intent_tidy_fakes import ACCOUNT, NOW, ZONE

TOOL = "outlook_answer_invites"
CARRY_OUT = "outlook_carry_out"
FAR = "outlook_carry_out_far_reaching"
LOADED = frozenset({TOOL, CARRY_OUT, FAR})
CONFIG = Config(timezone=ZONE)
NO_SEND = Config(timezone=ZONE, allow_categories=[CATEGORY_CALENDAR_WRITE])
SEND_ONLY = Config(timezone=ZONE, allow_categories=[CATEGORY_MAIL_SEND])
SAM, KIM = "sam@example.com", "kim@example.org"
STRANGER = "stranger@example.net"
DAY = 24 * 60
VIEW = "/me/calendarView"
RECEIVED = receipts.CANNOT_UNDO["received"]


@pytest.fixture(autouse=True)
def no_wait(monkeypatch):
    async def at_once(seconds):
        return None

    # Its wait is a default argument, bound when the module loads.
    for retry in (throttle.send_with_retry, throttle.retry_throttled_subrequests):
        monkeypatch.setitem(retry.__kwdefaults__, "sleep", at_once)


@pytest.fixture
def box(monkeypatch):
    mailbox = ManyBox()
    mailbox.sent = [letter([HOST, SAM, KIM], sender=ACCOUNT)]
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake
    mailbox.client = fake.graph_client()
    return mailbox


@pytest.fixture
def plan_store():
    return store.PlanStore(clock=lambda: NOW)


def event_id(n: int) -> str:
    return f"AAMkEvent{n:03d}"


async def plan(box, plan_store, answer="accept", config=CONFIG, **kwargs):
    if not {"event_ids", "from_", "all_known"} & set(kwargs):
        kwargs["all_known"] = True
    return await answer_invites.plan_answers(
        box.client,
        answer=answer,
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


def writes(box) -> list[tuple[str, str, object]]:
    return [(w.method, w.path, w.body) for w in box.graph.operations if w.method != "GET"]


def answered(box) -> list[str]:
    """The events answered, in order."""
    return [path.split("/")[3] for _, path, _ in writes(box)]


def stored(plan_store, env) -> dict:
    return json.loads(plan_store._entries[env["plan_id"]].blob)


def items(plan_store, env) -> list[dict]:
    return stored(plan_store, env)["items"]


def rows(env, name="invites") -> list[dict]:
    return next(s for s in env["sections"] if s["name"] == name)["items"]


def left_out(env) -> dict[str, str]:
    return {row["ref"]: row["reason"] for row in rows(env, "skipped")}


def statuses(done) -> list[tuple[str, str | None]]:
    return [(row["status"], row["code"]) for row in done["items"]]


def invite(box, n: int, host: str = HOST, **kwargs) -> dict:
    """An invitation ``n`` days from now, at 11:00 in the plan's zone."""
    kwargs.setdefault("start", (n - 1) * DAY + 120)
    kwargs.setdefault("show_as", "tentative")
    return box.invitation(n, host=host, **kwargs)


# ── The three ways to choose ──────────────────────────────────────────────


async def test_all_known_takes_the_unanswered_ones_of_the_next_30_days(box, plan_store):
    invite(box, 1)
    invite(box, 2, host=SAM)
    invite(box, 3, response="accepted")  # answered
    invite(box, 4, response="notResponded")
    box.event(5, start=4 * DAY, attendees=(SAM,))  # theirs
    invite(box, 6, cancelled=True)
    invite(box, 7, start=-30)  # began already
    invite(box, 8, start=31 * DAY)  # past 30 days
    env = await plan(box, plan_store)
    assert env["outcome"] == "planned"
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(n) for n in (1, 2, 4)]
    (view,) = [r for r in box.graph.operations if r.path == VIEW]
    assert view.params["startDateTime"].startswith("2026-12-03T17:00")
    assert view.params["endDateTime"].startswith("2027-01-02T17:00")
    assert view.params["$top"] == "100"
    assert writes(box) == []


async def test_from_takes_one_organizer_s_whole_address_in_any_case(box, plan_store):
    invite(box, 1)
    invite(box, 2, host="Sam@Example.com")
    invite(box, 3, host="notsam@example.com")
    env = await plan(box, plan_store, from_="SAM@example.com")
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(2)]
    assert env["understood"]["from"] == SAM


async def test_event_ids_takes_exactly_those(box, plan_store):
    for n in (1, 2, 3):
        invite(box, n)
    env = await plan(box, plan_store, event_ids=[event_id(3), event_id(1), event_id(3)])
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(1), event_id(3)]
    # The view is read for the calendar each is on, never for what else is there.
    views = [r.params["$select"] for r in box.graph.operations if r.path == VIEW]
    assert views == ["id,seriesMasterId"] * 2


@pytest.mark.parametrize(
    "kwargs",
    [
        {"event_ids": None},
        {"all_known": False},
        {"event_ids": ["AAMkEvent001"], "all_known": True},
        {"event_ids": ["AAMkEvent001"], "from_": SAM},
        {"from_": SAM, "all_known": True},
    ],
)
async def test_it_is_one_way_at_a_time(box, plan_store, kwargs):
    with pytest.raises(ValueError, match="one way"):
        await plan(box, plan_store, **kwargs)
    assert box.graph.seen == []


@pytest.mark.parametrize("name", ["Sam", "Sam Smith", "Sam <sam@example.com>", "sam@exämple.com"])
async def test_a_name_is_refused_pointing_to_find(box, plan_store, name):
    with pytest.raises(ValueError, match=r'outlook_find\(kind="person"\)'):
        await plan(box, plan_store, from_=name)
    assert box.graph.seen == []


@pytest.mark.parametrize("bad", [[], ["x"] * 21, "AAMkEvent001", [1], ["a b"], [""]])
async def test_ids_that_are_not_1_to_20_ids_are_refused(box, plan_store, bad):
    with pytest.raises(ValueError, match="1 to 20 event ids"):
        await plan(box, plan_store, event_ids=bad)
    assert box.graph.seen == []


@pytest.mark.parametrize(
    ("kwargs", "what"),
    [
        ({"answer": "maybe"}, "accept, decline, tentative"),
        ({"tell_organizer": "no"}, "tell_organizer"),
        ({"unless_clash": 1}, "unless_clash"),
        ({"note": "Hi", "tell_organizer": False}, "note"),
        ({"note": "x" * 2001}, "2,000"),
        ({"answer": "decline", "unless_clash": True}, "declining takes no time"),
    ],
)
async def test_arguments_that_disagree_are_refused_before_any_request(
    box, plan_store, kwargs, what
):
    with pytest.raises(ValueError, match=what):
        await plan(box, plan_store, **kwargs)
    assert box.graph.seen == []


async def test_from_reaches_the_tool_by_its_own_name(monkeypatch):
    """``from`` is a Python keyword: the schema and the call both say ``from``."""
    from outlook_mcp import server

    seen = {}

    async def planned(client, **kwargs):
        seen.update(kwargs)
        return {"outcome": "nothing_to_do"}

    monkeypatch.setattr(server.intent_answer_invites, "plan_answers", planned)
    monkeypatch.setattr(server, "_get_graph_client", lambda ctx: None)
    monkeypatch.setattr(server, "_get_config", lambda ctx: CONFIG)
    # Built as the server builds it, whatever groups this run loaded.
    tool = Tool.from_function(server.outlook_answer_invites)
    assert "from" in tool.parameters["properties"]
    assert "from_" not in tool.parameters["properties"]
    await tool.run({"answer": "accept", "from": SAM}, context=None)
    assert seen["from_"] == SAM
    await tool.run({"answer": "accept", "from_": SAM}, context=None)
    assert seen["from_"] is None


# ── Strangers (§2.5), and the other reasons something is left out ─────────


@pytest.mark.parametrize("told", [True, False])
@pytest.mark.parametrize("response", ["none", "accepted", "tentativelyAccepted"])
async def test_a_stranger_is_never_answered(box, plan_store, told, response):
    """Told or not, and whatever was answered before: an answer tells a stranger this
    address reads its mail, and an earlier answer was never the person's word that they
    know them."""
    invite(box, 1, host=STRANGER, response=response)
    invite(box, 2)
    env = await plan(
        box,
        plan_store,
        "decline",
        event_ids=[event_id(1), event_id(2)],
        tell_organizer=told,
    )
    assert left_out(env) == {event_id(1): "stranger_invite"}
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(2)]
    assert "Left out: 1 from strangers" in env["plan"]["says"]
    await carry(box, plan_store, env)
    assert answered(box) == [event_id(2)]
    assert STRANGER not in {who for told in box.told for who in told}


async def test_all_known_answers_no_stranger(box, plan_store):
    invite(box, 1, host=STRANGER)
    env = await plan(box, plan_store)
    assert (env["outcome"], env["plan"]) == ("nothing_to_do", None)
    assert left_out(env) == {event_id(1): "stranger_invite"}


async def test_from_a_stranger_answers_nothing(box, plan_store):
    invite(box, 1, host=STRANGER)
    env = await plan(box, plan_store, from_=STRANGER)
    assert env["outcome"] == "nothing_to_do"
    assert left_out(env) == {event_id(1): "stranger_invite"}


async def test_the_organizer_decides_not_who_is_also_invited(box, plan_store):
    """A known attendee on a stranger's meeting doesn't make the stranger known."""
    invite(box, 1, host=STRANGER, attendees=(ACCOUNT, SAM))
    env = await plan(box, plan_store)
    assert left_out(env) == {event_id(1): "stranger_invite"}


async def test_the_answer_goes_to_the_organizer_not_to_the_known_sender(box, plan_store):
    """Someone known forwards a stranger's invitation: its organizer stays the stranger,
    and an answer would go there. One whose organizer is known goes to exactly them."""
    row = invite(box, 1, host=STRANGER)
    row["sender"] = {"emailAddress": {"address": HOST}}
    invite(box, 2, host=SAM)
    env = await plan(box, plan_store)
    assert [i["notify"] for i in items(plan_store, env)] == [[SAM]]
    assert (await carry(box, plan_store, env))["outcome"] == "carried_out"
    assert box.told == [frozenset({SAM})]


@pytest.mark.parametrize(
    "address", ["Host <host@example.com>", "host@example.com, x@example.net", None, ""]
)
async def test_an_organizer_that_is_not_one_address_is_a_stranger(box, plan_store, address):
    row = invite(box, 1)
    row["organizer"] = {"emailAddress": {"name": "The Host", "address": address}}
    env = await plan(box, plan_store)
    assert left_out(env) == {event_id(1): "stranger_invite"}


async def test_an_invitation_from_your_own_address_is_not_answered(box, plan_store):
    """A letter to yourself makes nobody known."""
    box.sent.append(letter([ACCOUNT], sender=ACCOUNT))
    invite(box, 1, host=ACCOUNT)
    env = await plan(box, plan_store)
    assert left_out(env) == {event_id(1): "stranger_invite"}


async def test_a_letter_older_than_the_sent_table_makes_an_organizer_known(box, plan_store):
    """The sent table holds recent letters; one older is found by a search (Q7)."""
    old = letter(["old@example.com"], sender=ACCOUNT, sent="2019-01-01T10:00:00Z")
    box.sent = [letter([HOST], sender=ACCOUNT) for _ in range(300)] + [old]
    invite(box, 1, host="old@example.com")
    env = await plan(box, plan_store)
    assert env["outcome"] == "planned"


async def test_an_organizer_past_the_five_searches_is_left_out(box, plan_store):
    """Five organizers are searched for, in sorted order. The sixth is a stranger, even
    with an old letter to them, and the answer says how many weren't searched for."""
    old = [letter([f"p{n}@example.com"], sender=ACCOUNT) for n in range(6)]
    box.sent = [letter([HOST], sender=ACCOUNT) for _ in range(300)] + old
    for n in range(6):
        invite(box, n + 1, host=f"p{n}@example.com")
    env = await plan(box, plan_store)
    assert [i["organizer"]["address"] for i in items(plan_store, env)] == [
        f"p{n}@example.com" for n in range(5)
    ]
    assert left_out(env) == {event_id(6): "stranger_invite"}
    assert env["understood"]["strangers_not_searched"] == 1


async def test_a_blocking_warning_leaves_one_out_under_its_code(box, plan_store):
    """Someone written to, whose name now shows another address."""
    row = invite(box, 1)
    row["organizer"]["emailAddress"]["name"] = "ceo@bank.example"
    invite(box, 2)
    env = await plan(box, plan_store)
    (reason,) = left_out(env).values()
    assert reason in envelope.BLOCKING_WARNINGS
    assert "Left out: 1 with a warning" in env["plan"]["says"]


@pytest.mark.parametrize(
    ("answer", "response"),
    [("accept", "accepted"), ("decline", "declined"), ("tentative", "tentativelyAccepted")],
)
async def test_one_already_answered_this_way_is_left_out(box, plan_store, answer, response):
    invite(box, 1, response=response)
    invite(box, 2, response="accepted" if answer != "accept" else "declined")
    env = await plan(box, plan_store, answer, event_ids=[event_id(1), event_id(2)])
    assert left_out(env) == {event_id(1): "already_so"}
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(2)]


async def test_every_other_reason_one_is_left_out(box, plan_store):
    box.event(1, start=120)
    invite(box, 2, cal=KIDS)
    invite(box, 3, cal=SHARED)
    invite(box, 4, cancelled=True)
    box.all_day(invite(box, 5)) if hasattr(box, "all_day") else invite(box, 5).update(isAllDay=True)
    del invite(box, 6)["@odata.etag"]
    invite(box, 7)
    invite(box, 8, start=-10)
    ids_ = [event_id(n) for n in range(1, 9)] + ["AAMkNone"]
    env = await plan(box, plan_store, event_ids=ids_)
    assert left_out(env) == {
        event_id(1): "yours",
        event_id(2): "not_your_calendar",
        event_id(3): "not_your_calendar",
        event_id(4): "gone",
        event_id(5): "all_day",
        event_id(6): "unreadable",
        event_id(8): "begun",
        "AAMkNone": "gone",
    }
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(7)]


@pytest.mark.parametrize("chosen", [{"all_known": True}, {"event_ids": [event_id(1)]}])
async def test_one_that_doesn_t_say_whose_it_is_is_not_answered(box, plan_store, chosen):
    del invite(box, 1)["isOrganizer"]
    env = await plan(box, plan_store, **chosen)
    assert (env["outcome"], env["plan_id"]) == ("nothing_to_do", None)
    assert left_out(env) == {event_id(1): "unreadable"}


@pytest.mark.parametrize("cal", [KIDS, SHARED])
async def test_no_invitation_on_another_calendar_is_answered_by_its_id(box, plan_store, cal):
    """Asked for its calendar, Outlook.com names the default one for every event (p60). Only
    the default calendar's own view says what is on it: not on it, not answered, a whole
    series and one of its occurrences too. Nothing is read of someone else's calendar."""
    invite(box, 1, cal=cal)
    box.onto(box.series(10, host=HOST), cal)
    box.onto(box.series(20, host=HOST), cal)
    invite(box, 2)
    ids_ = [event_id(n) for n in (1, 10, 22, 2)]
    env = await plan(box, plan_store, event_ids=ids_)
    assert left_out(env) == {event_id(n): "not_your_calendar" for n in (1, 10, 22)}
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(2)]
    # The default calendar's own view answers: no calendar is listed, and no other read.
    assert not [r.path for r in box.graph.operations if "/me/calendars" in r.path]


async def test_when_a_calendar_can_t_be_read_nothing_is_planned(box, plan_store):
    """Whose an invitation is is never guessed: the cause is reported."""
    invite(box, 1)
    box.fail["GET", VIEW] = error(500, "InternalServerError")
    with pytest.raises(GraphAPIError):
        await plan(box, plan_store, event_ids=[event_id(1)])
    assert not plan_store._entries


async def test_when_no_event_can_be_read_the_reason_is_graph_s(box, plan_store):
    invite(box, 1)
    box.graph.on(r"/me/events/[^/]+", lambda seen, match: error(503, "ServiceUnavailable"))
    with pytest.raises(GraphAPIError) as refused:
        await plan(box, plan_store, event_ids=[event_id(1)])
    assert refused.value.status_code == 503


async def test_the_cap_takes_the_20_earliest(box, plan_store):
    for n in range(1, 24):
        invite(box, n)
    env = await plan(box, plan_store)
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(n) for n in range(1, 21)]
    assert left_out(env) == {event_id(n): "over_cap" for n in (21, 22, 23)}
    assert "Left out: 3 past 20" in env["plan"]["says"]


async def test_60_strangers_never_refuse_the_plan(box, plan_store):
    """``skipped`` holds 50 of them and ``left_out`` counts all 60."""
    for n in range(60):
        box.invitation(n + 1, host=f"s{n}@example.net", start=120 + n * 60)
    invite(box, 29)
    env = await plan(box, plan_store)
    kept = stored(plan_store, env)
    assert (env["outcome"], len(kept["skipped"])) == ("planned", 50)
    assert kept["left_out"] == {"stranger_invite": 59}
    assert env["understood"]["left_out"] == {"stranger_invite": 59}
    assert "Left out: 59 from strangers" in env["plan"]["says"]


# ── Series ────────────────────────────────────────────────────────────────


async def test_a_series_is_answered_once_as_the_whole_series(box, plan_store):
    """Its four unanswered occurrences are one item, the master; the summary says every
    occurrence is answered, and that it goes on past the last date shown."""
    box.series(10, host=HOST, first=120)
    env = await plan(box, plan_store)
    (item,) = items(plan_store, env)
    assert (item["event"]["id"], item["event"]["type"]) == (event_id(10), "seriesMaster")
    assert env["plan"]["says"] == [
        "Can't be undone: accept 1 invitation",
        "Each organizer is told",
        "From: host@example.com",
        "On Thu 3 Dec 2026, and later (America/Los_Angeles)",
        "Includes 1 series: every occurrence is answered",
    ]
    assert rows(env)[0]["series"] is True
    await carry(box, plan_store, env)
    assert answered(box) == [event_id(10)]


async def test_an_answered_series_exception_is_answered_alone(box, plan_store):
    """The series was accepted; one occurrence moved since and asks again. Only it is
    answered, never the series."""
    box.series(10, host=HOST, response="accepted")
    moved = box.events[event_id(12)]
    moved.update(type="exception", responseStatus={"response": "notResponded"})
    env = await plan(box, plan_store)
    (item,) = items(plan_store, env)
    assert (item["event"]["id"], item["event"]["type"]) == (event_id(12), "exception")
    says = "\n".join(env["plan"]["says"])
    assert "series" not in says and "later" not in says
    await carry(box, plan_store, env)
    assert answered(box) == [event_id(12)]


async def test_a_series_is_read_once_however_many_occurrences(box, plan_store):
    box.series(10, host=HOST, count=4)
    await plan(box, plan_store)
    reads = [r for r in box.graph.operations if r.path.startswith("/me/events/")]
    assert [r.path for r in reads] == [f"/me/events/{event_id(10)}"]


async def test_an_exception_a_stranger_organizes_holds_back_its_series(box, plan_store):
    """Two occurrences of an answered series ask again, and the second now names a
    stranger as its organizer: neither is answered."""
    box.series(10, host=HOST, response="accepted")
    for n in (12, 13):
        box.events[event_id(n)].update(
            type="exception", responseStatus={"response": "notResponded"}
        )
    box.events[event_id(13)]["organizer"] = {"emailAddress": {"address": STRANGER}}
    env = await plan(box, plan_store)
    assert env["outcome"] == "nothing_to_do"
    assert left_out(env) == {event_id(10): "stranger_invite"}


async def test_the_series_itself_is_held_to_the_same_rules(box, plan_store):
    """What is answered is the master: one whose organizer reads as a stranger is left
    out, though its occurrences named someone known."""
    box.series(10, host=HOST)
    box.events[event_id(10)]["organizer"] = {"emailAddress": {"address": STRANGER}}
    env = await plan(box, plan_store)
    assert left_out(env) == {event_id(10): "stranger_invite"}


async def test_an_occurrence_s_id_answers_that_occurrence(box, plan_store):
    box.series(10, host=HOST)
    env = await plan(box, plan_store, event_ids=[event_id(12)])
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(12)]
    assert "later" not in "\n".join(env["plan"]["says"])


async def test_a_series_and_its_own_occurrence_are_not_answered_together(box, plan_store):
    box.series(10, host=HOST)
    with pytest.raises(ValueError, match="one of its occurrences"):
        await plan(box, plan_store, event_ids=[event_id(10), event_id(12)])


REST = "Outlook marks the rest of the series tentative"
MAYBE = "Outlook may mark the rest of the series tentative"


def rest_lines(env) -> list[str]:
    return [line for line in env["plan"]["says"] if line.startswith("Outlook ")]


def master_reads(box) -> list:
    """The reads of a series for its answer alone, which its own plan items never are."""
    return [r for r in box.graph.operations if r.params.get("$select") == "responseStatus"]


@pytest.mark.parametrize("answer", ["accept", "tentative"])
async def test_answering_one_of_an_unanswered_series_says_what_outlook_does(
    box, plan_store, answer
):
    """Once for the series, however many of its occurrences are named, and it is what
    happens: the one nobody answered reads as tentative after."""
    box.series(10, host=HOST, response="notResponded")
    env = await plan(box, plan_store, answer, event_ids=[event_id(11), event_id(12)])
    words = {"accept": "accept", "tentative": "say tentative to"}[answer]
    assert env["plan"]["says"] == [
        f"Can't be undone: {words} 2 invitations",
        "Each organizer is told",
        "From: host@example.com (2)",
        "Between Thu 3 Dec and Thu 10 Dec 2026 (America/Los_Angeles)",
        REST,
    ]
    assert len(master_reads(box)) == 1
    await carry(box, plan_store, env)
    left = {n: box.events[event_id(n)]["responseStatus"]["response"] for n in (10, 13, 14)}
    assert set(left.values()) == {"tentativelyAccepted"}
    assert box.told == [frozenset({HOST})] * 2


def asks_again(box) -> None:
    """One occurrence of an accepted series that moved and wants a new answer."""
    box.series(10, host=HOST, response="accepted")
    again = {"type": "exception", "responseStatus": {"response": "notResponded"}}
    box.events[event_id(12)].update(again)


NO_REST = {
    "declined": (lambda box: box.series(10, host=HOST), "decline", [11]),
    "the whole series": (lambda box: box.series(10, host=HOST), "accept", [10]),
    "one event": (lambda box: invite(box, 11), "accept", [11]),
    "answered": (lambda box: box.series(10, host=HOST, response="accepted"), "tentative", [11]),
    "found by the view": (asks_again, "tentative", None),
}


@pytest.mark.parametrize(("make", "answer", "chosen"), NO_REST.values(), ids=NO_REST)
async def test_nothing_is_said_of_the_rest_when_nothing_happens_to_it(
    box, plan_store, make, answer, chosen
):
    make(box)
    before = {ref: dict(row["responseStatus"]) for ref, row in box.events.items()}
    asked = {} if chosen is None else {"event_ids": [event_id(n) for n in chosen]}
    env = await plan(box, plan_store, answer, **asked)
    assert env["outcome"] == "planned" and rest_lines(env) == []
    # Only an occurrence named by its id needs its series read for this.
    assert len(master_reads(box)) == (answer == "tentative" and chosen is not None)
    (item,) = items(plan_store, env)
    await carry(box, plan_store, env)
    after = {ref: row["responseStatus"] for ref, row in box.events.items()}
    assert all(after[ref] == before[ref] for ref in after if ref != item["event"]["id"])


def unread(box, *masters: int) -> None:
    """Graph fails to give these series, and gives everything else."""
    read = type(box)._get_event

    def failing(seen, match):
        if match.group(1) in {event_id(n) for n in masters}:
            return error(503, "ServiceUnavailable")
        return read(box, seen, match)

    box.graph.on(r"/me/events/([^/]+)", failing)


@pytest.mark.parametrize(
    ("unanswered", "unreadable", "line"),
    [
        (1, 0, REST),
        (3, 0, "Outlook marks the rest of 3 series tentative"),
        (0, 1, MAYBE),
        (0, 3, "Outlook may mark the rest of 3 series tentative"),
        (1, 1, "Outlook marks the rest of 1 or 2 series tentative"),
        (2, 3, "Outlook marks the rest of 2 to 5 series tentative"),
    ],
)
async def test_the_line_counts_series_and_says_may_for_one_it_could_not_read(
    box, plan_store, unanswered, unreadable, line
):
    """Beside them, one already answered, which is in neither count."""
    numbers = range(1, unanswered + unreadable + 1)
    for n in numbers:
        box.series(n * 10, host=HOST, first=n * 60)
    box.series(90, host=HOST, first=900, response="accepted")
    unread(box, *(n * 10 for n in numbers if n > unanswered))
    wanted = [event_id(n * 10 + 1) for n in (*numbers, 9)]
    env = await plan(box, plan_store, "tentative", event_ids=wanted)
    assert rest_lines(env) == [line]
    assert len(items(plan_store, env)) == len(wanted)


async def test_a_batch_of_series_that_fails_whole_still_makes_the_plan(box, plan_store):
    """What the series read as is worth a word, not a plan."""
    for n in (1, 2):
        box.series(n * 10, host=HOST, first=n * 60)

    def down(seen, match):
        if seen.params["$select"] == "responseStatus":
            raise httpx.ConnectError("gone")
        return type(box)._get_event(box, seen, match)

    box.graph.on(r"/me/events/([^/]+)", down)
    env = await plan(box, plan_store, "accept", event_ids=[event_id(11), event_id(21)])
    assert rest_lines(env) == ["Outlook may mark the rest of 2 series tentative"]


@pytest.mark.parametrize("status", [429, 503])
@pytest.mark.parametrize("n", [1, 3])
async def test_a_busy_graph_never_holds_the_plan_up_for_that_line(
    box, plan_store, monkeypatch, n, status
):
    """How a series reads is asked for once, and not waited for: the line says "may". A read
    the plan needs is still waited for and made again."""
    for series in range(1, n + 1):
        box.series(series * 10, host=HOST, first=series * 60)
    waited, refused = [], []
    read = type(box)._get_event

    async def wait(seconds):
        waited.append(seconds)

    def busy(seen, match):
        if seen.params["$select"] == "responseStatus":
            return error(status, "Busy")
        if match.group(1) == event_id(11) and not refused:
            refused.append(seen)
            return error(status, "Busy")
        return read(box, seen, match)

    for retry in (throttle.send_with_retry, throttle.retry_throttled_subrequests):
        monkeypatch.setitem(retry.__kwdefaults__, "sleep", wait)
    box.graph.on(r"/me/events/([^/]+)", busy)
    wanted = [event_id(series * 10 + 1) for series in range(1, n + 1)]
    env = await plan(box, plan_store, "tentative", event_ids=wanted)
    rest = "the series" if n == 1 else f"{n} series"
    assert rest_lines(env) == [f"Outlook may mark the rest of {rest} tentative"]
    assert len(items(plan_store, env)) == n and len(master_reads(box)) == n
    assert len(waited) == 1  # for the event's own read, and for nothing since


async def test_an_occurrence_whose_series_is_not_named_may_change_one(box, plan_store):
    """Graph should always name it. When it doesn't, its series is one that wasn't read: the
    plan is still made, whichever way the occurrence was found."""
    box.series(10, host=HOST)
    box.events[event_id(12)]["seriesMasterId"] = None
    env = await plan(box, plan_store, "accept", all_known=True)
    assert rest_lines(env) == [MAYBE]
    read = {i["event"]["id"]: i.get("series_response") for i in items(plan_store, env)}
    assert read == {event_id(10): None, event_id(12): "unread"}
    env = await plan(box, plan_store, "accept", event_ids=[event_id(12)])
    assert rest_lines(env) == [MAYBE]


async def test_a_series_answered_by_hand_since_changes_nothing_approved(box, plan_store):
    """The line said more than will happen, which harms no one: no refusal."""
    box.series(10, host=HOST)
    env = await plan(box, plan_store, event_ids=[event_id(12)])
    assert rest_lines(env) == [REST]
    box.events[event_id(10)]["responseStatus"] = {"response": "accepted"}
    assert statuses(await carry(box, plan_store, env)) == [("done", None)]


def seldom(box, n: int) -> None:
    """A series that began two weeks ago and next takes place in seven weeks."""
    box.series(n, host=HOST, first=120 - 14 * DAY, count=12)
    for later in range(2, 9):
        del box.events[event_id(n + 1 + later)]


NEXT = {
    "weekly, for ten weeks": (120 - 70 * DAY, 14, "On Thu 3 Dec 2026"),
    # The one that began half an hour ago is not the next.
    "one under way": (-30, 3, "On Thu 10 Dec 2026"),
    "from seven weeks on": (120 + 50 * DAY, 150, "On Fri 22 Jan 2027"),
    "seldom": (None, None, "On Thu 21 Jan 2027"),
}


@pytest.mark.parametrize("backwards", [False, True])
@pytest.mark.parametrize(("first", "count", "shown"), NEXT.values(), ids=NEXT)
async def test_a_series_named_by_id_shows_its_next_occurrence(
    box, plan_store, first, count, shown, backwards
):
    """Not the day it first began. Nothing says Graph gives occurrences in order."""
    if first is None:
        seldom(box, 10)
    else:
        box.series(10, host=HOST, first=first, count=count)
    box.latest_first = backwards
    env = await plan(box, plan_store, event_ids=[event_id(10)])
    assert env["plan"]["says"][3] == f"{shown}, and later (America/Los_Angeles)"
    (item,) = items(plan_store, env)
    assert (item["event"]["id"], item["event"]["type"]) == (event_id(10), "seriesMaster")
    assert rows(env)[0]["start"] == item["next"]["utc"] > shapes.utc(NOW)


async def test_a_series_yet_to_begin_is_looked_for_from_its_first_date(box, plan_store):
    """One look, at its first month. From now on, it would take the month with nothing in
    it and then both pages of the 150."""
    box.series(10, host=HOST, first=120 + 50 * DAY, count=150)
    env = await plan(box, plan_store, event_ids=[event_id(10)])
    looks = [r.params for r in box.graph.operations if r.path.endswith("/instances")]
    assert [p["startDateTime"][:10] for p in looks if p["$top"] == "100"] == ["2027-01-22"]
    assert env["outcome"] == "planned"


def skipped_a_while(box) -> None:
    """Daily since last week, its next six weeks deleted, and 250 days of it after that."""
    master = box.series(10, host=HOST, first=120 - 7 * DAY, count=0)
    for n in range(7 + 250):
        day = n if n < 7 else n + 42
        row = box.invitation(100 + n, kind="occurrence", start=120 + (day - 7) * DAY, host=HOST)
        row["seriesMasterId"] = master["id"]


@pytest.mark.parametrize("backwards", [False, True])
async def test_the_next_occurrence_is_looked_for_on_every_page(box, plan_store, backwards):
    """250 to come, three pages of them, and the next one may be on the last."""
    skipped_a_while(box)
    box.latest_first = backwards
    env = await plan(box, plan_store, event_ids=[event_id(10)])
    assert env["plan"]["says"][3] == "On Thu 14 Jan 2027, and later (America/Los_Angeles)"
    # The series, one occurrence and the view that lists it, the sent table, the next
    # month, and three pages of what comes after it.
    assert env["graph_requests"] == 8


async def test_a_series_whose_later_page_can_t_be_read_shows_no_date(box, plan_store):
    """The earliest of the pages that were read could be the wrong day."""
    skipped_a_while(box)
    instances = type(box)._instances

    def second_page_fails(seen, match):
        if "$skiptoken" in seen.params:
            return error(500, "InternalServerError")
        return instances(box, seen, match)

    box.graph.on(r"/me/events/([^/]+)/instances", second_page_fails)
    env = await plan(box, plan_store, event_ids=[event_id(10)])
    assert (env["outcome"], left_out(env)) == ("nothing_to_do", {event_id(10): "unreadable"})


async def test_a_series_with_nothing_ahead_is_not_answered(box, plan_store):
    box.series(10, host=HOST, first=-60 * DAY, count=2)
    env = await plan(box, plan_store, event_ids=[event_id(10)])
    assert (env["outcome"], left_out(env)) == ("nothing_to_do", {event_id(10): "begun"})


async def test_a_series_whose_occurrences_can_t_be_read_is_left_out(box, plan_store):
    """The one that says which calendar it is on was read; when it next takes place wasn't."""
    box.series(10, host=HOST)

    def failing(seen, match):
        if seen.params["$top"] == "100":
            return error(500, "InternalServerError")
        return type(box)._instances(box, seen, match)

    box.graph.on(r"/me/events/([^/]+)/instances", failing)
    env = await plan(box, plan_store, event_ids=[event_id(10)])
    assert left_out(env) == {event_id(10): "unreadable"}


async def test_a_series_that_ends_by_the_last_date_shown_has_no_later(box, plan_store):
    """Its range, in the person's zone, is over by then; one kept in another zone can
    still fall a day later, so it says "and later"."""
    master = box.series(10, host=HOST, first=120, count=1)
    master["recurrence"]["range"].update(type="endDate", endDate="2026-12-03")
    env = await plan(box, plan_store)
    assert "later" not in "\n".join(env["plan"]["says"])
    master["recurrence"]["range"]["recurrenceTimeZone"] = "UTC"
    env = await plan(box, plan_store)
    assert "later" in "\n".join(env["plan"]["says"])


# ── unless_clash ──────────────────────────────────────────────────────────


@pytest.mark.parametrize("show_as", ["busy", "oof", "workingElsewhere", "tentative", "unknown"])
async def test_one_that_overlaps_something_is_left_out(box, plan_store, show_as):
    invite(box, 1)
    invite(box, 2)
    box.event(9, start=150, show_as=show_as)
    env = await plan(box, plan_store, unless_clash=True)
    assert left_out(env) == {event_id(1): "clash"}
    assert rows(env, "skipped")[0]["clashes_with"] == [event_id(9)]
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(2)]
    assert "Left out: 1 clashing" in env["plan"]["says"]


async def test_what_takes_no_time_is_no_clash(box, plan_store):
    """Free, declined and cancelled events, one that only touches it, and the block
    Outlook places for another invitation not answered yet: none of them is a clash."""
    invite(box, 1, minutes=60)
    box.event(5, start=130, show_as="free")
    invite(box, 6, start=130, response="declined", show_as="busy")
    box.event(7, start=130, cancelled=True)
    box.event(8, start=180)
    box.invitation(9, start=130, host=STRANGER, show_as="tentative")
    env = await plan(box, plan_store, unless_clash=True)
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(1)]


async def test_an_invitation_s_own_block_is_no_clash(box, plan_store):
    """Whatever it shows, an occurrence answered alone included."""
    invite(box, 1, show_as="busy")
    box.series(10, host=HOST, first=600, show_as="busy")
    chosen = [event_id(1), event_id(11)]
    env = await plan(box, plan_store, unless_clash=True, event_ids=chosen)
    assert [i["event"]["id"] for i in items(plan_store, env)] == chosen


async def test_of_two_planned_that_overlap_the_later_is_left_out(box, plan_store):
    invite(box, 1, start=120, minutes=60)
    invite(box, 2, start=150, minutes=60)
    env = await plan(box, plan_store, unless_clash=True)
    assert left_out(env) == {event_id(2): "clash"}
    assert rows(env, "skipped")[0]["clashes_with"] == [event_id(1)]


async def test_without_unless_clash_overlaps_are_answered(box, plan_store):
    invite(box, 1, start=120)
    invite(box, 2, start=150)
    box.event(9, start=150)
    env = await plan(box, plan_store)
    assert len(items(plan_store, env)) == 2


@pytest.mark.parametrize(
    "chosen", [{"all_known": True}, {"from_": HOST}, {"event_ids": [event_id(10), event_id(1)]}]
)
async def test_unless_clash_leaves_a_whole_series_out(box, plan_store, chosen):
    """Every occurrence read is free, the sixth week's, past what is read, is not. Answering
    the series would answer that one too."""
    box.series(10, host=HOST, count=8, first=200)
    invite(box, 1)
    box.event(30, start=200 + 35 * DAY)
    env = await plan(box, plan_store, unless_clash=True, **chosen)
    assert left_out(env) == {event_id(10): "series_unchecked"}
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(1)]
    assert env["plan"]["says"][-1] == "Left out: 1 series not fully checked"
    assert "past what was read" in env["understood"]["by_hand"]["series_unchecked"]


async def test_an_exception_answered_alone_is_still_checked(box, plan_store):
    """Two occurrences of an answered series ask again, and one overlaps something."""
    box.series(10, host=HOST, response="accepted")
    for n in (12, 13):
        box.events[event_id(n)].update(
            type="exception", responseStatus={"response": "notResponded"}
        )
    box.event(30, start=120 + 14 * DAY)  # on the second of them
    env = await plan(box, plan_store, unless_clash=True)
    assert left_out(env) == {event_id(13): "clash"}
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(12)]


async def test_unless_clash_with_ids_reads_the_calendar_they_span(box, plan_store):
    invite(box, 1)
    invite(box, 5)
    box.event(9, start=4 * DAY + 130)
    ids_ = [event_id(1), event_id(5)]
    env = await plan(box, plan_store, event_ids=ids_, unless_clash=True)
    assert left_out(env) == {event_id(5): "clash"}


async def test_unless_clash_with_ids_too_far_apart_is_refused(box, plan_store):
    invite(box, 1)
    invite(box, 40)
    ids_ = [event_id(1), event_id(40)]
    with pytest.raises(ValueError, match="31 days at once"):
        await plan(box, plan_store, event_ids=ids_, unless_clash=True)
    assert (await plan(box, plan_store, event_ids=ids_))["outcome"] == "planned"


async def test_one_past_the_200_events_read_is_not_called_free(box, plan_store):
    """The view stops at 200: a clash further on can't be seen, so it is left out rather
    than answered as if nothing were there."""
    invite(box, 1)
    for n in range(100, 300):
        box.event(n, start=600 + n, minutes=1, show_as="free")
    invite(box, 90, start=650, minutes=4000)
    box.events = dict(sorted(box.events.items()))
    env = await plan(box, plan_store, unless_clash=True)
    assert [i["event"]["id"] for i in items(plan_store, env)] == [event_id(1)]
    assert left_out(env) == {event_id(90): "unreadable"}
    assert "not_read" in env["understood"]


# ── The summary (§5.2, §12.10) ────────────────────────────────────────────


def fits(says: list[str]) -> bool:
    return len(says) <= SAYS_MAX_LINES and all(display_width(s) <= PROMPT_WIDTH for s in says)


async def test_the_summary_in_full(box, plan_store):
    for n, host in ((1, SAM), (2, KIM), (3, SAM), (12, HOST)):
        invite(box, n, host=host)
    invite(box, 4, host=STRANGER)
    env = await plan(box, plan_store, "decline", note="Away until January")
    assert env["plan"]["says"] == [
        "Can't be undone: decline 4 invitations",
        "Each organizer is told",
        "From: sam@example.com (2), host@example.com, kim@example.org",
        "Between Thu 3 Dec and Mon 14 Dec 2026 (America/Los_Angeles)",
        "Note: «Away until January»",
        "Left out: 1 from strangers",
    ]


@pytest.mark.parametrize(
    ("answer", "words"),
    [
        ("accept", "Can't be undone: accept 1 invitation"),
        ("decline", "Can't be undone: decline 1 invitation"),
        ("tentative", "Can't be undone: say tentative to 1 invitation"),
    ],
)
async def test_each_answer_has_its_words(box, plan_store, answer, words):
    invite(box, 1)
    env = await plan(box, plan_store, answer)
    assert env["plan"]["says"][0] == words
    (sent,) = await carried(box, plan_store, env)
    verb = {"tentative": "tentativelyAccept"}.get(answer, answer)
    assert sent == ("POST", f"/me/events/{event_id(1)}/{verb}", {"sendResponse": True})


async def carried(box, plan_store, env) -> list:
    done = await carry(box, plan_store, env)
    assert done["outcome"] == "carried_out"
    return writes(box)


async def test_the_fullest_plan_fits_8_lines_and_counts_every_organizer(box, plan_store):
    """20 organizers with long addresses, a series, a note and every reason to leave
    something out: 8 lines, the organizers two of them, every one counted."""
    hosts = [f"a.very.long.mailbox.name.{n:02d}@department.example.com" for n in range(19)]
    box.sent.append(letter(hosts, sender=ACCOUNT))
    for n, host in enumerate(hosts, 1):
        invite(box, n, host=host)
    box.series(40, host=SAM, first=20 * DAY)
    for n in range(60, 75):
        invite(box, n, start=25 * DAY + n * 60, host=HOST)
    invite(box, 80, host=STRANGER, start=200)
    env = await plan(box, plan_store, note="N" * 300)
    says = env["plan"]["says"]
    assert fits(says) and len(says) == SAYS_MAX_LINES
    named = sum(line.count("@") for line in says)
    assert says[3].endswith(f"and {20 - named} more organizers")
    assert says[-1] == "Left out: 1 from strangers, 15 past 20"


async def test_an_address_no_line_holds_is_counted_not_cut(box, plan_store):
    long = "x" * 60 + "@example.com"
    box.sent.append(letter([long], sender=ACCOUNT))
    invite(box, 1, host=long)
    invite(box, 2, host=SAM)
    env = await plan(box, plan_store)
    assert env["plan"]["says"][2:4] == ["From: sam@example.com", "And 1 more organizer"]
    assert rows(env)[0]["organizer"] == long


async def test_only_an_address_no_line_holds(box, plan_store):
    long = "x" * 60 + "@example.com"
    box.sent.append(letter([long], sender=ACCOUNT))
    invite(box, 1, host=long)
    env = await plan(box, plan_store)
    assert env["plan"]["says"][2] == "From 1 organizer, listed in the answer"


async def test_both_years_show_when_the_dates_span_two(box, plan_store):
    invite(box, 1)
    invite(box, 30)
    env = await plan(box, plan_store)
    assert "Between Thu 3 Dec 2026 and Fri 1 Jan 2027" in "\n".join(env["plan"]["says"])


async def test_a_long_list_left_out_never_takes_a_ninth_line(box, plan_store):
    """Every line in use and five reasons to say, which need two: they share one, as a
    count."""
    hosts = [f"a.very.long.mailbox.name.{n:02d}@department.example.com" for n in range(9)]
    box.sent.append(letter(hosts, sender=ACCOUNT))
    for n, host in enumerate(hosts, 1):
        invite(box, n, host=host)
    box.series(40, host=SAM, first=20 * DAY)
    invite(box, 60, start=200, host=STRANGER)
    invite(box, 61, start=300, cal=KIDS)
    invite(box, 62, start=400, response="accepted")
    invite(box, 63, start=600).update(isAllDay=True)
    box.event(64, start=700)
    wanted = [event_id(n) for n in (*range(1, 10), 40, *range(60, 65))]
    env = await plan(box, plan_store, event_ids=wanted, note="N" * 300)
    says = env["plan"]["says"]
    assert fits(says) and len(says) == SAYS_MAX_LINES
    assert says[-1] == "Left out: 5 invitations, listed in the answer"


async def test_the_line_about_the_rest_takes_one_of_the_organizers(box, plan_store):
    """The fullest plan, with a series and one day of another: the organizers share one
    line, still all counted, and nothing is refused."""
    hosts = [f"a.very.long.mailbox.name.{n:02d}@department.example.com" for n in range(9)]
    box.sent.append(letter(hosts, sender=ACCOUNT))
    for n, host in enumerate(hosts, 1):
        invite(box, n, host=host)
    box.series(40, host=SAM, first=20 * DAY)
    box.series(50, host=KIM, first=21 * DAY)
    invite(box, 60, start=200, host=STRANGER)
    invite(box, 61, start=300, cal=KIDS)
    wanted = [event_id(n) for n in (*range(1, 10), 40, 51, 60, 61)]
    env = await plan(box, plan_store, event_ids=wanted, note="N" * 300)
    says = env["plan"]["says"]
    assert fits(says) and len(says) == SAYS_MAX_LINES
    assert says[2] == "From: kim@example.org, sam@example.com, and 9 more organizers"
    assert says[4:6] == ["Includes 1 series: every occurrence is answered", REST]
    assert says[-1] == "Left out: 1 from strangers, 1 on other calendars"


def test_what_was_left_out_takes_a_second_line_only_with_room():
    """In its fixed words and order; when it doesn't fit, one line counts them all."""
    words = answer_invites.LEFT_WORDS
    warned = {"over_cap": 2, "lookalike_name": 3, "stranger_invite": 5, "idn_domain": 1}
    assert many_events.left_lines(warned, words, "invitation", 2) == [
        "Left out: 5 from strangers, 4 with a warning, 2 past 20"
    ]
    few = {"over_cap": 2, "stranger_invite": 1}
    assert many_events.left_lines(few, words, "invitation", 1) == [
        "Left out: 1 from strangers, 2 past 20"
    ]
    some = {k: 5 for k in ("stranger_invite", "already_so", "yours", "not_your_calendar", "clash")}
    assert len(many_events.left_lines(some, words, "invitation", 2)) == 2
    assert many_events.left_lines(some, words, "invitation", 1) == [
        "Left out: 25 invitations, listed in the answer"
    ]


async def test_a_note_is_shown_as_it_is_sent(box, plan_store):
    """The note in the summary is the one that goes out, whole."""
    invite(box, 1)
    env = await plan(box, plan_store, note="See you there")
    assert "Note: «See you there»" in env["plan"]["says"]
    ((_, _, body),) = await carried(box, plan_store, env)
    assert body == {"sendResponse": True, "comment": "See you there"}


async def test_the_answer_lists_each_once_by_the_number_skip_takes(box, plan_store):
    invite(box, 1, subject="Budget")
    invite(box, 2, host=SAM)
    env = await plan(box, plan_store)
    assert rows(env) == [
        {
            "n": 1,
            "start": "2026-12-03T19:00:00Z",
            "organizer": HOST,
            "others_wrote": {"subject": "Budget"},
        },
        {
            "n": 2,
            "start": "2026-12-04T19:00:00Z",
            "organizer": SAM,
            "others_wrote": {"subject": "Dentist"},
        },
    ]
    assert "items" not in env["plan"]
    done = await carry(box, plan_store, env, skip=[1])
    assert answered(box) == [event_id(2)]
    assert statuses(done) == [("skipped_by_request", None), ("done", None)]


# ── Who is told, the routes and the gates ─────────────────────────────────


async def test_untold_answers_tell_no_one_and_go_on_the_mailbox_route(box, plan_store):
    for n in (1, 2):
        invite(box, n)
    env = await plan(box, plan_store, tell_organizer=False)
    assert env["plan"]["route"] == plans.MAILBOX
    assert env["plan"]["says"][1] == "The organizers are not told"
    assert [i["notify"] for i in items(plan_store, env)] == [[], []]
    assert env["next"][0]["tool"] == CARRY_OUT
    await carry(box, plan_store, env)
    assert [body for _, _, body in writes(box)] == [{"sendResponse": False}] * 2
    assert box.told == []


async def test_told_answers_go_on_the_far_reaching_route(box, plan_store):
    invite(box, 1)
    env = await plan(box, plan_store)
    assert env["plan"]["route"] == plans.FAR_REACHING
    assert env["next"][0]["tool"] == FAR
    with pytest.raises(PlanRefusedError):
        await carry(box, plan_store, env, tool=CARRY_OUT)
    assert writes(box) == []


async def test_mail_send_withheld_plans_untold_and_says_so(box, plan_store):
    """D5."""
    invite(box, 1)
    env = await plan(box, plan_store, config=NO_SEND)
    assert (env["outcome"], env["plan"]["route"]) == ("planned", plans.MAILBOX)
    assert "The organizers are not told" in env["plan"]["says"]
    assert env["understood"]["told"] == "allow_categories withholds mail_send"
    await carry(box, plan_store, env, config=NO_SEND)
    assert box.told == []


async def test_mail_send_withheld_with_a_note_is_blocked(box, plan_store):
    """A note can't go untold, so it comes back blocked, never planned without it."""
    invite(box, 1)
    env = await plan(box, plan_store, config=NO_SEND, note="Hi")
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
    invite(box, 1)
    env = await plan(box, plan_store)
    before = len(box.graph.seen)
    with pytest.raises(refusal):
        await carry(box, plan_store, env, config=config)
    assert len(box.graph.seen) == before


# ── Carrying it out: each checked again, each on its own ──────────────────


async def test_untold_answers_need_calendar_write_too(box, plan_store):
    """They go through the other act tool, which holds its own gates."""
    invite(box, 1)
    env = await plan(box, plan_store, tell_organizer=False)
    before = len(box.graph.seen)
    with pytest.raises(PermissionDeniedError):
        await carry(box, plan_store, env, config=SEND_ONLY)
    assert len(box.graph.seen) == before


async def ten(box, plan_store, n: int = 3, **kwargs):
    for i in range(1, n + 1):
        invite(box, i)
    return await plan(box, plan_store, **kwargs)


async def test_each_is_one_write_in_start_order(box, plan_store):
    env = await ten(box, plan_store, 20)
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(n) for n in range(1, 21)]
    assert done["outcome"] == "carried_out"
    assert statuses(done) == [("done", None)] * 20
    assert box.told == [frozenset({HOST})] * 20
    assert [op["what"] for op in done["receipt"]["cannot_undo"]] == [RECEIVED] * 20


def moved(row):
    row["start"] = {"dateTime": utc(500), "timeZone": "UTC"}
    row["end"] = {"dateTime": utc(560), "timeZone": "UTC"}


def another_organizer(row):
    row["organizer"] = {"emailAddress": {"address": STRANGER}}


MATERIAL = {
    "moved": moved,
    "another organizer": another_organizer,
    "another calendar": lambda row: row.update(_calendar=KIDS),
    "someone else's calendar": lambda row: row.update(_calendar=SHARED),
    "renamed": lambda row: row.update(subject="Something else"),
    "now yours": lambda row: row.update(isOrganizer=True),
}


@pytest.mark.parametrize("change", MATERIAL.values(), ids=MATERIAL)
async def test_one_changed_since_approval_refuses_the_whole_plan(box, plan_store, change):
    env = await ten(box, plan_store)
    row = box.events[event_id(2)]
    change(row)
    row["@odata.etag"] = box.etag()
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert event_id(2) in str(refused.value.fields["changes"])
    assert writes(box) == []


@pytest.mark.parametrize("change", MATERIAL.values(), ids=MATERIAL)
async def test_one_changed_while_the_others_went_out_is_left_alone(box, plan_store, change):
    """The second changes after the first was answered: it is never answered, and the
    third still is."""
    env = await ten(box, plan_store)

    def meanwhile(before):
        if before == 0:
            change(box.events[event_id(2)])
            box.events[event_id(2)]["@odata.etag"] = box.etag()

    box.on_write = meanwhile
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(3)]
    assert statuses(done) == [("done", None), ("failed", "changed_since"), ("done", None)]
    assert done["outcome"] == "partly_carried_out"


@pytest.mark.parametrize("when", ["before any", "after the first"])
async def test_a_series_moved_to_someone_else_s_calendar_is_not_answered(box, plan_store, when):
    """A view never lists the series itself: an occurrence of it stands in, each time."""
    invite(box, 1, start=60)
    master = box.series(10, host=HOST)
    env = await plan(box, plan_store)
    assert len(items(plan_store, env)) == 2
    if when == "before any":
        box.onto(master, SHARED)
        with pytest.raises(PlanRefusedError, match="calendar of yours"):
            await carry(box, plan_store, env)
        assert writes(box) == []
        return
    box.on_write = lambda before: box.onto(master, SHARED)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None), ("failed", "changed_since")]
    assert answered(box) == [event_id(1)]


async def test_a_calendar_that_can_t_be_read_before_any_write_stops_the_plan(box, plan_store):
    """Nothing is sent, and the same call does it all once the calendar can be read."""
    env = await ten(box, plan_store)
    box.fail["GET", VIEW] = error(500, "InternalServerError")
    with pytest.raises(GraphAPIError):
        await carry(box, plan_store, env)
    assert writes(box) == []
    box.fail.clear()
    assert statuses(await carry(box, plan_store, env)) == [("done", None)] * 3


async def test_a_calendar_that_can_t_be_read_for_one_stops_no_other(box, plan_store):
    """Between the writes it is that one alone: left for the next call, and never sent on a
    guess."""
    env = await ten(box, plan_store)

    later: list = []

    def failing(seen, match):
        """The first view read after a write fails."""
        if box.writes and not later:
            later.append(seen)
            return error(500, "InternalServerError")
        return type(box)._view(box, seen, match)

    box.graph.on(VIEW, failing)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None), ("not_attempted", "not_read"), ("done", None)]
    assert answered(box) == [event_id(1), event_id(3)]
    await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(3), event_id(2)]


async def test_the_calendar_is_looked_at_once_for_all_and_again_for_each(box, plan_store):
    """All the views in one batch, then one before each later write. No calendar is listed
    and no other one read."""
    env = await ten(box, plan_store)
    made = len(box.graph.operations)
    await carry(box, plan_store, env)
    reads = box.graph.operations[made:]
    assert [r.in_batch for r in reads if r.path == VIEW] == [True] * 3 + [False] * 2
    assert not [r.path for r in reads if "/me/calendars" in r.path or r.path == "/me/calendar"]


async def test_each_answer_names_the_version_read_just_before_it(box, plan_store):
    """Outlook saved every invitation again after the first answer: the others go out
    under the versions they have then."""
    env = await ten(box, plan_store)
    sent_under = []

    def saved_again(before):
        row = box.events[event_id(before + 1)]
        sent_under.append(row["@odata.etag"])
        for n in range(before + 2, 4):
            box.resave(event_id(n))

    box.on_write = saved_again
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["done"] * 3
    assert [w.headers.get("if-match") for w in box.writes] == sent_under
    planned = [item["event"]["etag"] for item in items(plan_store, env)]
    assert sent_under[0] == planned[0] and not set(sent_under[1:]) & set(planned)


async def test_one_changed_between_its_last_read_and_its_answer_sends_nothing(box, plan_store):
    """Graph refuses that one (412); the others go ahead, and it can be tried again."""
    env = await ten(box, plan_store)
    box.on_write = lambda before: before == 1 and box.resave(event_id(2))
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None), ("failed", "changed_since"), ("done", None)]
    assert len(box.told) == 2
    box.on_write = None
    again = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(again)] == ["already_done", "done", "already_done"]
    assert len(box.told) == 3


async def test_a_declined_invitation_is_gone_and_a_rerun_still_says_it_was_done(box, plan_store):
    """Outlook takes it off the calendar, so a later look at it is a 404. What this plan
    declined is ``already_done`` on a rerun, never "cancelled", and is not sent again."""
    env = await ten(box, plan_store, answer="decline")
    done = await carry(box, plan_store, env, deadline=after(2, box))
    assert [s for s, _ in statuses(done)] == ["done", "done", "not_attempted"]
    assert set(box.events) == {event_id(3)}
    again = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(again)] == ["already_done", "already_done", "done"]
    assert len(box.told) == 3 and answered(box) == [event_id(n) for n in (1, 2, 3)]


async def test_one_the_person_declined_since_is_not_called_cancelled(box, plan_store):
    """A 404 can't say which: cancelled, deleted, or declined by hand."""
    env = await ten(box, plan_store, answer="decline")
    del box.events[event_id(2)]
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["done", "gone", "done"]
    assert done["items"][1]["message"] == many_events.NOT_ON_CALENDAR
    assert "declined" in many_events.NOT_ON_CALENDAR


async def test_declining_again_by_id_says_why_there_is_nothing_to_answer(box, plan_store):
    env = await ten(box, plan_store, answer="decline")
    await carry(box, plan_store, env)
    ids_ = [event_id(n) for n in (1, 2, 3)]
    again = await plan(box, plan_store, "decline", event_ids=ids_)
    assert (again["outcome"], again["plan_id"]) == ("nothing_to_do", None)
    assert again["understood"]["left_out"] == {"gone": 3}
    assert "declined" in again["understood"]["by_hand"]["gone"]


async def test_one_cancelled_or_answered_meanwhile_is_reported_and_left(box, plan_store):
    env = await ten(box, plan_store, 4)

    def meanwhile(before):
        if before == 0:
            del box.events[event_id(2)]
            box.events[event_id(3)]["responseStatus"] = {"response": "accepted"}

    box.on_write = meanwhile
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(4)]
    assert [s for s, _ in statuses(done)] == ["done", "gone", "already_so", "done"]


async def test_one_begun_since_is_left_alone(box):
    """Planned five minutes before it starts, approved nine minutes into it: it is never
    answered, and the next one is."""
    clock = [NOW]
    plan_store = store.PlanStore(clock=lambda: clock[0])
    invite(box, 1, start=5)
    invite(box, 2)
    env = await plan(box, plan_store)
    assert len(items(plan_store, env)) == 2
    clock[0] = NOW + timedelta(minutes=14)
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(2)]
    assert statuses(done) == [("failed", "begun"), ("done", None)]
    assert "Nothing was sent" in done["items"][0]["message"]


async def test_one_that_begins_while_the_others_go_out_is_left_alone(box):
    """The time is asked just before each write, not once for the run."""
    clock = [NOW]
    plan_store = store.PlanStore(clock=lambda: clock[0])
    for n, start in ((1, 10), (2, 12), (3, 300)):
        invite(box, n, start=start)
    env = await plan(box, plan_store)
    box.on_write = lambda before: clock.__setitem__(0, NOW + timedelta(minutes=12))
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(3)]
    assert statuses(done)[1] == ("failed", "begun")


async def test_a_series_whose_next_occurrence_began_since_is_left_alone(box):
    """The date the person approved is the next occurrence's: the series' own start is
    long past, and is never what counts."""
    clock = [NOW]
    plan_store = store.PlanStore(clock=lambda: clock[0])
    box.series(10, host=HOST, first=5 - 70 * DAY, count=14)
    env = await plan(box, plan_store, event_ids=[event_id(10)])
    clock[0] = NOW + timedelta(minutes=4)
    assert statuses(await carry(box, plan_store, env)) == [("done", None)]
    box.events[event_id(10)]["responseStatus"] = {"response": "none"}
    env = await plan(box, plan_store, "tentative", event_ids=[event_id(10)])
    clock[0] = NOW + timedelta(minutes=6)
    done = await carry(box, plan_store, env)
    assert (statuses(done), len(writes(box))) == ([("failed", "begun")], 1)
    assert "Plan it again" in done["items"][0]["message"]


async def test_one_that_can_t_be_read_again_is_left_for_later(box, plan_store):
    """Unread before its write, it is not answered, and stays to be done."""
    env = await ten(box, plan_store)
    broken = {"on": False}
    read = type(box)._get_event

    def failing(seen, match):
        if broken["on"] and match.group(1) == event_id(2):
            return error(503, "ServiceUnavailable")
        return read(box, seen, match)

    box.graph.on(r"/me/events/([^/]+)", failing)
    box.on_write = lambda before: broken.update(on=True)
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(3)]
    assert statuses(done)[1] == ("not_attempted", "not_read")
    assert done["outcome"] == "partly_carried_out"


def answer_path(n: int, verb: str = "accept") -> tuple[str, str]:
    return "POST", f"/me/events/{event_id(n)}/{verb}"


UNSURE = {
    "503": (503, {"error": {"code": "ServiceUnavailable", "message": "Busy"}}),
    "504": (504, {"error": {"code": "GatewayTimeout", "message": "Slow"}}),
    "no answer": httpx.ReadTimeout("slow"),
    "connection lost": httpx.ConnectError("gone"),
}


async def test_one_unread_at_first_is_not_answered(box, plan_store):
    """The first read of the first one fails: it is left for later, whatever a later read
    of it would say, and the others go ahead."""
    env = await ten(box, plan_store)
    read, failed = type(box)._get_event, []

    def once(seen, match):
        if match.group(1) == event_id(1) and not failed:
            failed.append(seen)
            return error(500, "InternalServerError")
        return read(box, seen, match)

    box.graph.on(r"/me/events/([^/]+)", once)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("not_attempted", "not_read"), ("done", None), ("done", None)]
    assert answered(box) == [event_id(2), event_id(3)]


async def test_a_refused_answer_stops_nothing_and_is_not_repeated(box, plan_store):
    env = await ten(box, plan_store)
    box.fail[answer_path(2)] = error(400, "ErrorInvalidRequest")
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(2), event_id(3)]
    assert [s for s, _ in statuses(done)] == ["done", "failed", "done"]
    assert done["outcome"] == "partly_carried_out"
    assert len(box.told) == 2


@pytest.mark.parametrize("made", [True, False], ids=["made", "not made"])
@pytest.mark.parametrize("answer", UNSURE.values(), ids=UNSURE)
async def test_one_graph_never_answered_is_not_sent_again_and_hides_no_other(
    box, plan_store, answer, made
):
    """Whether or not it was made: sent once, reported as unknown, the others go ahead,
    and calling again with the same plan sends nothing for it."""
    env = await ten(box, plan_store)
    (box.lost if made else box.fail)[answer_path(2)] = answer
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(2), event_id(3)]
    assert [s for s, _ in statuses(done)] == ["done", "unknown_outcome", "done"]
    assert "may have gone out" in done["items"][1]["message"]
    again = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(2), event_id(3)]
    assert (again["understood"]["replayed"], again["items"]) == (True, done["items"])


async def test_a_429_is_waited_out_and_sent_once(box, plan_store):
    env = await ten(box, plan_store)
    box.fail[answer_path(2)] = error(429, "TooManyRequests")
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(2), event_id(2), event_id(3)]
    assert len(box.told) == 3  # Graph answers a 429 before doing anything
    assert done["outcome"] == "carried_out"


async def test_a_call_cut_short_mid_write_never_sends_that_one_again(box, plan_store):
    """The process was stopped during the second answer: it may have gone out. The next
    call leaves it alone, says so, and does the third."""
    env = await ten(box, plan_store)

    def stop(before):
        if before == 1:
            raise asyncio.CancelledError

    box.on_write = stop
    with pytest.raises(asyncio.CancelledError):
        await carry(box, plan_store, env)
    box.on_write = None
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(2), event_id(3)]  # the second once, cut short
    assert [s for s, _ in statuses(done)] == ["already_done", "unknown_outcome", "done"]
    assert "may have gone out" in done["items"][1]["message"]


async def test_what_was_not_attempted_is_done_by_the_next_call_once(box, plan_store):
    env = await ten(box, plan_store, 4)
    done = await carry(box, plan_store, env, deadline=after(2, box))
    assert [s for s, _ in statuses(done)] == ["done", "done", "not_attempted", "not_attempted"]
    assert statuses(done)[2] == ("not_attempted", "deadline")
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(n) for n in (1, 2, 3, 4)]
    assert [s for s, _ in statuses(done)] == ["already_done", "already_done", "done", "done"]


def after(n: int, box) -> plans.ActDeadline:
    """A deadline that passes once ``n`` writes were made."""

    class Deadline(plans.ActDeadline):
        def may_start(self) -> bool:
            return len(box.writes) < n

    return Deadline()


async def four_days(box, plan_store, answer="tentative", **kwargs) -> dict:
    """The four occurrences of a series nobody has answered, each named by its id."""
    box.series(10, host=HOST, response="notResponded")
    return await plan(
        box, plan_store, answer, event_ids=[event_id(n) for n in range(11, 15)], **kwargs
    )


@pytest.mark.parametrize("told", [True, False])
@pytest.mark.parametrize("answer", ["accept", "tentative", "decline"])
async def test_each_day_of_an_unanswered_series_gets_its_own_answer(box, plan_store, answer, told):
    """The first answer turns the rest tentative, and tells the organizer of itself alone.
    "Tentative" is still given to each: what it reads as is this plan's own doing."""
    env = await four_days(box, plan_store, answer, tell_organizer=told)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None)] * 4
    assert answered(box) == [event_id(n) for n in range(11, 15)]
    assert box.told == [frozenset({HOST})] * 4 * told


async def test_accepting_one_day_leaves_tentative_to_the_next_plan(box, plan_store):
    """A plan of its own, after another one's answer: that one is not this plan's doing,
    so what reads as tentative is answered already."""
    env = await four_days(box, plan_store, "accept")
    await carry(box, plan_store, env, skip=[2, 3, 4])
    env = await plan(box, plan_store, "tentative", event_ids=[event_id(12)])
    assert left_out(env) == {event_id(12): "already_so"}


@pytest.mark.parametrize("first", ["done", "unknown_outcome", "cut short mid-write"])
async def test_the_next_call_answers_the_days_the_first_never_reached(box, plan_store, first):
    """The first call answered one day, or may have, and stopped. What the others read as
    since is this plan's doing: each gets its own answer, and the first never a second."""
    env = await four_days(box, plan_store)
    if first == "cut short mid-write":

        def stop(before):
            box._spread(box.events[event_id(11)])  # made, and no one heard
            raise asyncio.CancelledError

        box.on_write = stop
        with pytest.raises(asyncio.CancelledError):
            await carry(box, plan_store, env)
        box.on_write = None
    else:
        if first == "unknown_outcome":
            box.lost[answer_path(11, "tentativelyAccept")] = error(503, "ServiceUnavailable")
        done = await carry(box, plan_store, env, deadline=after(1, box))
        assert [s for s, _ in statuses(done)] == [first] + ["not_attempted"] * 3
    assert box.events[event_id(12)]["responseStatus"]["response"] == "tentativelyAccepted"
    done = await carry(box, plan_store, env)
    ended = "already_done" if first == "done" else "unknown_outcome"
    assert [s for s, _ in statuses(done)] == [ended] + ["done"] * 3
    assert answered(box) == [event_id(n) for n in range(11, 15)]


async def test_an_answer_nobody_heard_back_about_may_have_turned_the_rest(box, plan_store):
    """In the same call: the first may have been made, so what the others read as may be its
    doing, and each still gets its own answer."""
    env = await four_days(box, plan_store)
    box.lost[answer_path(11, "tentativelyAccept")] = error(503, "ServiceUnavailable")
    done = await carry(box, plan_store, env)
    assert box.events[event_id(10)]["responseStatus"]["response"] == "tentativelyAccepted"
    assert [s for s, _ in statuses(done)] == ["unknown_outcome"] + ["done"] * 3
    assert answered(box) == [event_id(n) for n in range(11, 15)]


async def test_a_day_the_first_call_could_not_read_is_answered_by_the_next(box, plan_store):
    """Planned as unanswered, not read before the others went out, and tentative since."""
    env = await four_days(box, plan_store)
    read, failed = type(box)._get_event, []

    def once(seen, match):
        if match.group(1) == event_id(12) and not failed:
            failed.append(seen)
            return error(500, "InternalServerError")
        return read(box, seen, match)

    box.graph.on(r"/me/events/([^/]+)", once)
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["done", "not_attempted", "done", "done"]
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == [
        "already_done",
        "done",
        "already_done",
        "already_done",
    ]
    assert box.told == [frozenset({HOST})] * 4


async def test_a_day_answered_by_hand_before_the_first_write_is_left_so(box, plan_store):
    """It read as answered before this plan touched the series, so the person did it: no
    answer from this call, nor from the one that finishes the rest."""
    env = await four_days(box, plan_store)
    box.events[event_id(12)]["responseStatus"] = {"response": "tentativelyAccepted"}
    done = await carry(box, plan_store, env, deadline=after(1, box))
    late = ["not_attempted"] * 2
    assert [s for s, _ in statuses(done)] == ["done", "already_so", *late]
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["already_done", "already_so", "done", "done"]
    assert answered(box) == [event_id(n) for n in (11, 13, 14)]


async def test_a_day_accepted_by_hand_meanwhile_is_left_so(box, plan_store):
    """An answer here never makes another day read as accepted: the person did."""
    env = await four_days(box, plan_store, "accept")
    box.on_write = lambda before: (
        before == 1 and box.events[event_id(13)].update(responseStatus={"response": "accepted"})
    )
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["done", "done", "already_so", "done"]
    assert answered(box) == [event_id(n) for n in (11, 12, 14)]


@pytest.mark.parametrize("why", ["another series", "a refused answer"])
async def test_what_this_plan_did_not_touch_is_already_so(box, plan_store, why):
    """Marked tentative by hand while the first answer went out: to another series, or to
    this one and Graph refused it, so nothing here explains what the other day reads as."""
    box.series(10, host=HOST)
    box.series(20, host=HOST, first=300)
    other = event_id(21) if why == "another series" else event_id(12)
    if why == "a refused answer":
        box.fail[answer_path(11, "tentativelyAccept")] = error(400, "ErrorInvalidRequest")
    env = await plan(box, plan_store, "tentative", event_ids=[event_id(11), other])
    box.on_write = lambda before: box.events[other].update(
        responseStatus={"response": "tentativelyAccepted"}
    )
    done = await carry(box, plan_store, env)
    first = "done" if why == "another series" else "failed"
    assert [s for s, _ in statuses(done)] == [first, "already_so"]
    assert answered(box) == [event_id(11)]


SINCE = {
    **MATERIAL,
    "another attendee": lambda row: row["attendees"].append(
        {"emailAddress": {"address": "new@example.com"}, "type": "required"}
    ),
}


@pytest.mark.parametrize("when", ["during the run", "between two calls"])
@pytest.mark.parametrize("change", SINCE.values(), ids=SINCE)
async def test_a_day_turned_tentative_is_still_held_to_what_was_approved(
    box, plan_store, change, when
):
    """Reading as answered never hides what else changed in it."""
    env = await four_days(box, plan_store)

    def meanwhile(before=0):
        if before == 0:
            change(box.events[event_id(12)])
            box.events[event_id(12)]["@odata.etag"] = box.etag()

    if when == "during the run":
        box.on_write = meanwhile
        done = await carry(box, plan_store, env)
        assert statuses(done)[1] == ("failed", "changed_since")
        assert answered(box) == [event_id(n) for n in (11, 13, 14)]
        return
    await carry(box, plan_store, env, deadline=after(1, box))
    meanwhile()
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert answered(box) == [event_id(11)]


async def test_a_day_turned_tentative_that_has_begun_is_left_alone(box):
    clock = [NOW]
    plan_store = store.PlanStore(clock=lambda: clock[0])
    box.series(10, host=HOST, first=10)
    second = box.events[event_id(12)]
    second["start"], second["end"] = ({"dateTime": utc(at), "timeZone": "UTC"} for at in (12, 40))
    env = await plan(box, plan_store, "tentative", event_ids=[event_id(11), event_id(12)])
    box.on_write = lambda before: clock.__setitem__(0, NOW + timedelta(minutes=12))
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None), ("failed", "begun")]
    assert answered(box) == [event_id(11)]


async def test_a_day_turned_tentative_is_never_sent_twice(box, plan_store):
    """The second day's answer is lost on the way: unknown, and no later call repeats it."""
    env = await four_days(box, plan_store)
    box.lost[answer_path(12, "tentativelyAccept")] = httpx.ReadTimeout("slow")
    box.fail[answer_path(13, "tentativelyAccept")] = error(400, "ErrorInvalidRequest")
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == ["done", "unknown_outcome", "failed", "done"]
    done = await carry(box, plan_store, env)
    assert [s for s, _ in statuses(done)] == [
        "already_done",
        "unknown_outcome",
        "done",
        "already_done",
    ]
    assert answered(box) == [event_id(n) for n in (11, 12, 13, 14, 13)]


async def test_every_write_is_marked_in_flight_before_it_goes_out(box, plan_store):
    env = await ten(box, plan_store, 2)
    units = []
    box.on_write = lambda before: units.append(list(plan_store._entries[env["plan_id"]].units))
    await carry(box, plan_store, env)
    assert units == [[store.IN_FLIGHT, store.PENDING], [store.DONE, store.IN_FLIGHT]]


async def test_reading_first_then_once_more_before_each_later_write(box, plan_store):
    """One batch for all, then each alone but the first."""
    env = await ten(box, plan_store, 20)
    made = len(box.graph.operations)
    done = await carry(box, plan_store, env)
    calls = [(r.method, r.path) for r in box.graph.operations[made:]]
    reads = [path for method, path in calls if method == "GET" and "/events/" in path]
    assert reads[:20] == [f"/me/events/{event_id(n)}" for n in range(1, 21)]
    assert reads[20:] == [f"/me/events/{event_id(n)}" for n in range(2, 21)]
    assert done["outcome"] == "carried_out"


@pytest.mark.parametrize(
    ("series", "confirmed", "made"),
    [(False, True, 98), (False, False, 138), (True, True, 137), (True, False, 197)],
)
async def test_carrying_out_20_stays_under_its_ceiling(box, plan_store, series, confirmed, made):
    """Also when no reply in a batch confirms its ids, and each is read again alone."""
    box.graph.batch_preference_applied = confirmed
    for n in range(20):
        if series:
            box.series(100 + 10 * n, host=HOST, first=120 + 30 * n, minutes=20, count=3)
        else:
            invite(box, n + 1, start=120 * (n + 1))
    env = await plan(box, plan_store)
    done = await carry(box, plan_store, env)
    assert statuses(done) == [("done", None)] * 20
    most = plans.act_ceiling(stored(plan_store, env))
    assert done["graph_requests"] == made <= most == (204 if series else 144)


async def test_planning_stays_under_its_ceiling(box, plan_store):
    """20 ids and the view that lists each, the sent table's three pages, five searches,
    and the view for clashes."""
    box.sent = [letter([HOST], sender=ACCOUNT) for _ in range(400)]
    for n in range(1, 16):
        invite(box, n)
    for n in range(16, 21):
        invite(box, n, host=f"s{n}@example.net")
    ids_ = [event_id(n) for n in range(1, 21)]
    env = await plan(box, plan_store, event_ids=ids_, unless_clash=True)
    assert env["graph_requests"] <= 50 <= budget.CEILINGS[TOOL]


@pytest.mark.parametrize(("confirmed", "made"), [(True, 73), (False, 110)])
async def test_one_day_of_20_series_stays_under_its_ceiling(box, plan_store, confirmed, made):
    """Each series is read once for its answer, last, with what requests are left. When no
    reply in a batch confirms its ids that is 16 of them, and the plan is still made: the
    line says the others may change too."""
    box.graph.batch_preference_applied = confirmed
    box.sent = [letter([HOST], sender=ACCOUNT) for _ in range(400)]
    box.sent += [letter([f"p{n}@example.com"], sender=ACCOUNT) for n in range(5)]
    for n in range(20):
        host = HOST if n < 15 else f"p{n - 15}@example.com"
        box.series(100 + 10 * n, host=host, first=120 + 30 * n, minutes=20, count=2)
    for n in range(101):  # two pages of the view for clashes, shown as free
        box.event(700 + n, start=120 + 5 * n, minutes=5, show_as="free")
    ids_ = [event_id(101 + 10 * n) for n in range(20)]
    env = await plan(box, plan_store, event_ids=ids_, unless_clash=True)
    assert len(items(plan_store, env)) == 20
    assert env["graph_requests"] == made <= budget.CEILINGS[TOOL]
    rest = "20" if confirmed else "16 to 20"
    assert rest_lines(env) == [f"Outlook marks the rest of {rest} series tentative"]


async def test_planning_20_series_by_id_stays_under_its_ceiling(box, plan_store):
    """Each is looked for on the calendar by one of its occurrences, and then twice for its
    next one, which is more than a month away."""
    box.sent = [letter([HOST], sender=ACCOUNT) for _ in range(400)]
    for n in range(20):
        seldom(box, 100 + 20 * n)
    ids_ = [event_id(100 + 20 * n) for n in range(20)]
    env = await plan(box, plan_store, event_ids=ids_)
    assert len(items(plan_store, env)) == 20
    # And at most two more pages of the sent table, and five searches.
    assert env["graph_requests"] == 101 <= budget.CEILINGS[TOOL] - 7


async def test_how_many_calendars_there_are_costs_nothing(box, plan_store):
    """20 invitations on others of the user's own: a read and a view each, and no more."""
    for n in range(9):
        box.calendars[f"AAMkCalMore{n}"] = {**box.calendars[KIDS], "id": f"AAMkCalMore{n}"}
    for n in range(1, 21):
        invite(box, n, cal=KIDS)
    env = await plan(box, plan_store, event_ids=[event_id(n) for n in range(1, 21)])
    assert set(left_out(env).values()) == {"not_your_calendar"}
    assert env["graph_requests"] == 41
    views = [r.in_batch for r in box.graph.operations if r.path == VIEW]
    assert views == [True] * 20


async def test_past_the_ceiling_nothing_is_planned_and_it_says_to_name_fewer(box, plan_store):
    """20 series, and no reply in a batch confirms its ids: each read is made twice."""
    box.graph.batch_preference_applied = False
    for n in range(20):
        seldom(box, 100 + 20 * n)
    with pytest.raises(ValueError, match="Name fewer at once"):
        await plan(box, plan_store, event_ids=[event_id(100 + 20 * n) for n in range(20)])
    assert not plan_store._entries


async def test_an_untold_plan_whose_invitation_is_now_yours_never_writes(box, plan_store):
    """The route is judged again on what is read before each write too."""
    env = await ten(box, plan_store, 2, tell_organizer=False)
    box.events[event_id(2)]["isOrganizer"] = True
    with pytest.raises(PlanRefusedError):
        await carry(box, plan_store, env)
    assert writes(box) == []


async def test_the_route_stands_by_itself_before_the_first_write(box, plan_store, monkeypatch):
    """With §5.10's table out of the way, what would now email someone still refuses."""
    env = await ten(box, plan_store, 2, tell_organizer=False)
    monkeypatch.setattr(change_meeting, "settle", lambda *args: None)
    box.events[event_id(2)]["isOrganizer"] = True
    with pytest.raises(PlanRefusedError):
        await carry(box, plan_store, env)
    assert writes(box) == []


async def test_the_route_stands_by_itself_before_each_later_write(box, plan_store, monkeypatch):
    env = await ten(box, plan_store, 3, tell_organizer=False)
    monkeypatch.setattr(change_meeting, "settle", lambda *args: None)
    box.on_write = lambda before: box.events[event_id(2)].update(isOrganizer=True)
    done = await carry(box, plan_store, env)
    assert answered(box) == [event_id(1), event_id(3)]
    assert statuses(done)[1] == ("failed", "changed_since")


async def test_skipping_one_on_the_mailbox_route_does_the_others(box, plan_store):
    env = await ten(box, plan_store, 3, tell_organizer=False)
    done = await carry(box, plan_store, env, skip=[2])
    assert answered(box) == [event_id(1), event_id(3)]
    assert [s for s, _ in statuses(done)] == ["done", "skipped_by_request", "done"]


async def test_no_answer_is_offered_to_undo(box, plan_store):
    """What was emailed can't be taken back: the receipt says so and holds nothing to undo."""
    env = await ten(box, plan_store, 2)
    done = await carry(box, plan_store, env)
    assert receipts.expand(receipts.validate_receipt(done["receipt"], account=ACCOUNT)) == []
    undo = await plan_undo(
        box.client,
        receipt=done["receipt"],
        config=CONFIG,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
    )
    assert (undo["outcome"], undo["plan_id"]) == ("nothing_to_do", None)


# ── The plan type's own check ─────────────────────────────────────────────

TAMPERED = {
    "someone never written to": lambda p: p["items"][0]["organizer"].update(known=False),
    "someone never written to, said twice": lambda p: [
        who.update(known=False)
        for who in (p["items"][0]["organizer"], p["items"][0]["event"]["organizer"])
    ],
    "another organizer": lambda p: p["items"][0]["organizer"].update(address=STRANGER),
    "another answer for one": lambda p: p["items"][0].update(answer="decline"),
    "told while the plan says not": lambda p: p.update(send_response=False),
    "not who is emailed": lambda p: p["items"][0].update(notify=[STRANGER]),
    "another calendar": lambda p: p["items"][0]["event"].update(own_calendar=False),
    "out of order": lambda p: p["items"].reverse(),
    "counted wrong": lambda p: p.update(left_out={"stranger_invite": 2}),
    "a clash kept": lambda p: p["items"][0].update(clashes_with=["AAMkEvent009"]),
    "planned twice": lambda p: p["items"].__setitem__(1, json.loads(json.dumps(p["items"][0]))),
    "left out and planned": lambda p: p["skipped"][0].update(ref=p["items"][0]["event"]["id"]),
    "someone else's note": lambda p: p["agent_wrote"].update(title="Hi"),
    "a series field on one event": lambda p: p["items"][0].update(last_day=None),
}


async def test_a_series_is_never_stored_as_checked_for_clashes(box, plan_store):
    box.series(10, host=HOST)
    good = stored(plan_store, await plan(box, plan_store))
    plans.validate_plan(good)
    with pytest.raises(ValueError, match="clash"):
        plans.validate_plan({**good, "unless_clash": True})


REST_TAMPERED = {
    "not said": lambda p: p["items"][0].pop("series_response"),
    "not a word for it": lambda p: [
        item.update(series_response="tentative") for item in p["items"][:2]
    ],
    "said of one event": lambda p: p["items"][2].update(series_response="unanswered"),
    "one series, two answers": lambda p: p["items"][1].update(series_response="answered"),
    "said of a decline": lambda p: [
        p.update(answer="decline"),
        *(item.update(answer="decline") for item in p["items"]),
    ],
}


@pytest.mark.parametrize("change", REST_TAMPERED.values(), ids=REST_TAMPERED)
async def test_what_a_plan_says_of_a_series_is_never_stored_wrong(box, plan_store, change):
    box.series(10, host=HOST)
    invite(box, 20, host=SAM)
    ids_ = [event_id(n) for n in (11, 12, 20)]
    good = stored(plan_store, await plan(box, plan_store, "accept", event_ids=ids_))
    plans.validate_plan(good)
    change(good)
    with pytest.raises((ValueError, TypeError, KeyError)):
        plans.validate_plan({**good, "says": answer_invites.summarize(good)})


@pytest.mark.parametrize("change", TAMPERED.values(), ids=TAMPERED)
async def test_a_plan_that_breaks_a_rule_is_never_stored(box, plan_store, change):
    invite(box, 1)
    invite(box, 2, host=SAM)
    invite(box, 3, host=STRANGER)
    env = await plan(box, plan_store)
    good = stored(plan_store, env)
    plans.validate_plan(good)
    change(good)
    with pytest.raises((ValueError, TypeError)):
        plans.validate_plan({**good, "says": answer_invites.summarize(good)})
