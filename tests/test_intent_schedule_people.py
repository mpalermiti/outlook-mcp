"""``outlook_schedule`` with people, and on someone else's calendar (contracts §12.12, 7b-2
step 3a): planned for ``outlook_carry_out_far_reaching``, which sends real invitations.

What these hold, in the order that matters:

- every new invitee is named in full in the summary, with its mark, or the plan is
  refused before anything is stored: never "and N more", and never past 8 lines;
- the carry-out reads the event, its attendees and the calendar again before its write;
- one POST or PATCH, never sent twice when its outcome is unknown: a create is looked
  for by its marker instead;
- ``mail_send`` withheld, or ``read_only``, refuses before any request.
"""

from __future__ import annotations

import asyncio
import itertools
import json

import httpx
import pytest

from outlook_mcp import throttle
from outlook_mcp.config import Config
from outlook_mcp.errors import PermissionDeniedError, PlanRefusedError, ReadOnlyError
from outlook_mcp.intents import (
    act,
    budget,
    ids,
    invitees,
    plans,
    receipts,
    schedule,
    store,
    transport,
)
from outlook_mcp.intents import draft_summary as drafts
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.people import build_sent_table
from outlook_mcp.intents.says import PROMPT_WIDTH, SAYS_MAX_LINES, check_says, display_width
from outlook_mcp.intents.undo import plan_undo
from outlook_mcp.permissions import CATEGORY_CALENDAR_WRITE, CATEGORY_MAIL_SEND
from tests.intent_fakes import error, letter, page
from tests.intent_schedule_fakes import KIDS, PRIMARY, SHARED, OwnBox, utc
from tests.intent_tidy_fakes import ACCOUNT, NOW, ZONE

CARRY_OUT = "outlook_carry_out"
FAR = "outlook_carry_out_far_reaching"
LOADED = frozenset({"outlook_schedule", CARRY_OUT, FAR})
CONFIG = Config(timezone=ZONE)
LONG_ZONE = "America/Argentina/ComodRivadavia"
WHEN = "On Fri 4 Dec 2026, 15:00 to 16:00 (America/Los_Angeles)"
SLOT = 24 * 60 + 6 * 60  # 2026-12-04T23:00Z, the plan's default 15:00 to 16:00 local
PLAN_PROP = "String {51f1f359-76ee-427e-ac52-22691bf5b2f8} Name IntentPlan"
SENT = "/me/mailFolders/sentitems/messages"
RECEIVED = receipts.CANNOT_UNDO["received"]
THEIRS = receipts.CANNOT_UNDO["others_calendar"]


@pytest.fixture
def box(monkeypatch):
    mailbox = OwnBox()
    mailbox.sent = [letter(["sam@example.com", "kim@example.org"], sender=ACCOUNT)]
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake
    return mailbox


@pytest.fixture
def plan_store():
    return store.PlanStore(clock=lambda: NOW)


async def plan(box, plan_store, config=CONFIG, **kwargs):
    kwargs.setdefault("title", "Lunch")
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


async def carry(box, plan_store, env, *, tool=FAR, config=CONFIG):
    return await act.carry_out(
        box.graph.graph_client(),
        tool=tool,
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


def patches(box) -> list:
    return [w for w in box.writes if w.method == "PATCH"]


def addresses(rows) -> list[str]:
    return [r["emailAddress"]["address"] for r in rows]


def reply(status: int) -> tuple[int, dict]:
    return status, {"error": {"code": f"E{status}", "message": "lost"}}


# ── Planning an invitation ────────────────────────────────────────────────


async def test_people_are_planned_for_the_far_reaching_tool_and_stored(box, plan_store):
    env = await plan(box, plan_store, people=["sam@example.com", "New@Example.net"], place="Cafe")
    assert env["outcome"] == "planned" and writes(box) == []
    stored = env["plan"]
    assert stored["route"] == plans.FAR_REACHING and "blocked" not in stored
    assert stored["says"] == [
        "Can't be undone: invite 2 people to «Lunch»",
        WHEN,
        "Where: «Cafe»",
        "Invites: sam@example.com, new@example.net (first time)",
    ]
    assert stored["needs"] == [
        {"category": CATEGORY_CALENDAR_WRITE, "doing": None, "emails": False},
        {"category": CATEGORY_MAIL_SEND, "doing": "invite attendees", "emails": True},
    ]
    (item,) = stored["items"]
    assert item["attendees"] == [
        {"address": "sam@example.com", "known": True, "warnings": []},
        {"address": "new@example.net", "known": False, "warnings": ["first_time"]},
    ]
    assert item["notify"] == ["sam@example.com", "new@example.net"]
    assert plan_store.state_of(env["plan_id"]) == store.ISSUED
    (offer,) = env["next"]
    assert offer["tool"] == FAR and offer["args"] == {"plan_id": env["plan_id"]}


async def test_a_plan_without_people_reads_no_sent_mail_and_keeps_its_tool(box, plan_store):
    env = await plan(box, plan_store)
    assert env["next"][0]["tool"] == CARRY_OUT and env["plan"]["route"] == plans.MAILBOX
    assert env["plan"]["says"][0] == "Add «Lunch» to your calendar"
    assert not [s for s in box.graph.operations if s.path == SENT]


async def test_an_older_letter_found_by_search_takes_the_mark_off(box, plan_store, monkeypatch):
    """Q7: an address the sent table doesn't hold is searched for once."""
    table = build_sent_table([], signed_in=ACCOUNT)

    async def no_table(self, pages=3):
        return table

    monkeypatch.setattr("outlook_mcp.intents.resolver.Lookup.sent_table", no_table)
    env = await plan(box, plan_store, people=["sam@example.com", "new@example.net"])
    assert env["plan"]["says"][-1] == "Invites: sam@example.com, new@example.net (first time)"
    searched = [s.search for s in box.graph.operations if s.path == SENT]
    assert searched == ['"recipients:new@example.net"', '"recipients:sam@example.com"']


async def test_five_unknown_invitees_are_searched_for_and_the_rest_count_as_first_time(
    box, plan_store
):
    people = [f"p{n}@example.net" for n in (3, 1, 6, 2, 5, 4)]
    env = await plan(box, plan_store, people=people)
    searched = [s.search for s in box.graph.operations if s.path == SENT and s.search]
    assert searched == [f'"recipients:p{n}@example.net"' for n in (1, 2, 3, 4, 5)]
    assert env["understood"]["first_time_unconfirmed"] == ["p6@example.net"]
    shown = " ".join(env["plan"]["says"])
    assert all(f"{p} (first time)" in shown for p in people)
    assert env["graph_requests"] <= budget.CEILINGS["outlook_schedule"] == 18


@pytest.mark.parametrize(
    ("address", "second", "like"),
    [
        (
            "sam@examp1e.com",
            "Its domain looks like example.com, which you write to",
            [{"address": "sam@examp1e.com", "like": "example.com"}],
        ),
        (
            "sams@example.com",
            "It looks like sam@example.com, which you write to",
            [{"address": "sams@example.com", "like": "sam@example.com"}],
        ),
        (
            "sam@xn--exmple-cua.com",
            "Its domain is in punycode (xn--): check the spelling",
            None,
        ),
    ],
    ids=["domain", "address", "punycode"],
)
async def test_a_lookalike_invitee_is_named_with_what_it_looks_like(
    box, plan_store, address, second, like
):
    env = await plan(box, plan_store, people=["kim@example.org", address])
    assert env["outcome"] == "planned"
    assert env["plan"]["says"][-3:] == [
        f"Invites: kim@example.org, {address} (lookalike)",
        f"Lookalike: {address}",
        second,
    ]
    assert env["plan"]["items"][0].get("looks_like") == like


@pytest.mark.parametrize(
    "people",
    [
        ["sam@example.com", "sam@examp1e.com", "sams@example.com"],
        ["kim@example.org", "new@example.net", "sam@xn--exmple-cua.com"],
    ],
)
async def test_the_marks_are_the_ones_send_shows(box, plan_store, people):
    """One rule for both tools: the stored plan's marks are ``draft_summary.marks``'."""
    table = build_sent_table(box.sent, signed_in=ACCOUNT)
    env = await plan(box, plan_store, people=people)
    (item,) = env["plan"]["items"]
    stored = invitees.marks_of(item["attendees"], item.get("looks_like", []))
    assert stored == drafts.marks(people, table, set())


@pytest.mark.parametrize("n", [1, 2, 5, 6, 7, 12, 20, 50])
async def test_every_invitee_is_named_in_full_or_the_plan_is_refused(box, plan_store, n):
    people = [f"guest{i:02d}@example.net" for i in range(n)]
    try:
        env = await plan(box, plan_store, people=people)
    except ValueError as refused:
        assert "Invite fewer people here, or add them in Outlook" in str(refused)
        assert len(plan_store) == 0 and n > 6  # one first-time address a line, six lines
        return
    assert n <= 6
    lines = env["plan"]["says"]
    assert len(lines) <= SAYS_MAX_LINES
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines)
    named = [
        entry
        for line in lines
        if line.startswith(("Invites: ", "Also invites: "))
        for entry in line.split(": ", 1)[1].split(", ")
    ]
    assert named == [f"{p} (first time)" for p in people]
    assert not any(" more" in line for line in lines)
    assert f"invite {n} {'person' if n == 1 else 'people'} to" in lines[0]


def _invite_lines(env) -> list[str]:
    lines = env["plan"]["says"]
    return lines[next(i for i, line in enumerate(lines) if line.startswith("Invites")) :]


@pytest.mark.parametrize("start", ["a", "4", "_"])
async def test_a_long_address_goes_on_the_line_under_its_mark(box, plan_store, start):
    """One marked "(first time)" was refused past about 40 characters. It is still shown
    whole, up to 53, and every line still starts with a letter whatever the address does."""
    long = start + "a" * 40 + "@example.net"
    assert len(long) == 53
    env = await plan(box, plan_store, people=[long])
    assert _invite_lines(env) == ["Invites (first time):", f"Address: {long}"]
    assert env["plan"]["items"][0]["notify"] == [long]
    assert check_says(env["plan"]["says"]) == env["plan"]["says"]


async def test_a_long_address_among_others_keeps_everyone_named(box, plan_store):
    long = "b" * 38 + "@example.net"
    env = await plan(box, plan_store, people=["ann@example.net", long, "cy@example.net"])
    assert _invite_lines(env) == [
        "Invites: ann@example.net (first time)",
        "Also invites (first time):",
        f"Address: {long}",
        "Also invites: cy@example.net (first time)",
    ]


async def test_a_long_known_address_has_no_mark(box, plan_store):
    long = "k" * 41 + "@example.net"
    box.sent = [letter([long], sender=ACCOUNT)]
    env = await plan(box, plan_store, people=["ann@example.net", long])
    assert _invite_lines(env) == [
        "Invites: ann@example.net (first time)",
        "Also invites:",
        f"Address: {long}",
    ]


async def test_an_address_wider_than_a_line_is_refused(box, plan_store):
    long = "a" * 42 + "@example.net"
    with pytest.raises(ValueError, match="Invite them in Outlook"):
        await plan(box, plan_store, people=[long])
    assert len(plan_store) == 0


async def test_a_title_cut_on_line_1_gets_a_line_of_its_own(box, plan_store):
    """The title goes to every invitee, so it is never cut without saying so (7a nit 8)."""
    title = "Quarterly planning review with the whole garden committee and guests, part 2"
    env = await plan(box, plan_store, title=title, people=["sam@example.com"])
    assert env["plan"]["says"][0] == "Can't be undone: invite 1 person"
    assert env["plan"]["says"][1].startswith(f"Title ({len(title)} characters): «Quarterly")
    short = "Quarterly planning with the committee"
    env = await plan(box, plan_store, title=short, people=["sam@example.com"])
    assert env["plan"]["says"][:2] == ["Can't be undone: invite 1 person", f"Title: «{short}»"]


async def test_names_and_bad_addresses_are_refused_before_any_request(box, plan_store):
    for bad in (["Sam"], [3], ["sam@example.com, kim@example.org"], ["sаm@example.com"], "x@y.zz"):
        with pytest.raises(ValueError, match="people takes"):
            await plan(box, plan_store, people=bad)
    with pytest.raises(ValueError, match="at most 50"):
        await plan(box, plan_store, people=[f"g{n}@example.net" for n in range(51)])
    assert box.graph.seen == []


async def test_your_own_address_is_not_invited_to_your_own_event(box, plan_store):
    env = await plan(box, plan_store, people=[ACCOUNT.upper(), "sam@example.com"])
    assert env["plan"]["items"][0]["notify"] == ["sam@example.com"]
    assert env["understood"]["not_invited"] == [{"address": ACCOUNT, "why": "your_own_address"}]
    alone = await plan(box, plan_store, people=[ACCOUNT])
    assert alone["plan"]["route"] == plans.MAILBOX
    assert alone["plan"]["items"][0]["attendees"] == []


# ── The line budget, recounted at 8 ───────────────────────────────────────

FULL = {
    "place": "Dental surgery, 4th floor, 1200 Main Street",
    "body": "Bring the insurance card and the referral letter",
    "show_as": "workingElsewhere",
}


async def test_a_create_shows_every_effect_and_gives_people_what_is_left(box, plan_store):
    """Effect, time, place, note and free/busy with the overlaps: five, so three lines
    of people."""
    box.event(1, subject="Gym", start=SLOT + 15, minutes=30)
    people = [f"guest{i:02d}@example.net" for i in range(3)]
    env = await plan(box, plan_store, people=people, **{**FULL, "show_as": "free"})
    lines = env["plan"]["says"]
    assert len(lines) == SAYS_MAX_LINES
    assert lines[4] == "Show as free; overlaps 1 other event"
    assert [line.split(":")[0] for line in lines[5:]] == ["Invites", "Also invites", "Also invites"]
    with pytest.raises(ValueError, match="Invite fewer people here, or add them in Outlook"):
        await plan(box, plan_store, people=[*people, "one@example.net"], **FULL)
    assert len(plan_store) == 1


async def test_what_the_create_refusal_says_to_leave_out_always_fits_an_invitee(box, plan_store):
    """The longest create: someone else's calendar, a long title and zone, across days,
    with a place, a note, a free/busy and ten overlaps. Ten lines before anyone is named."""
    for n in range(10):
        box.event(n + 1, start=SLOT - 60, minutes=600, cal=SHARED)
    longest = {
        "config": Config(timezone=LONG_ZONE),
        "title": "Quarterly planning review with the whole garden committee",
        "end": "2026-12-05T18:00",
        "calendar": "Team",
        "people": ["sam@example.com"],
    }
    with pytest.raises(ValueError) as refused:
        await plan(box, plan_store, **longest, **FULL)
    assert str(refused.value) == schedule.INVITE_FEWER
    assert "leave out the place, the note or show_as" in schedule.INVITE_FEWER
    assert len(plan_store) == 0
    env = await plan(box, plan_store, **longest)
    assert len(env["plan"]["says"]) == SAYS_MAX_LINES
    assert env["plan"]["says"][-1] == "Invites: sam@example.com"


async def test_an_update_too_long_with_people_is_told_to_make_two_plans(box, plan_store):
    """The change and the people as two plans: each fits, the second naming the people."""
    box.event(1, subject="Old", start=24 * 60, key="bk:9", attendees=("kim@example.org",))
    change = {"key": "bk:9", "place": "Cafe", "body": "Bring a chart", "show_as": "free"}
    people = ["sam@example.com", "new@example.net"]
    with pytest.raises(ValueError) as refused:
        await plan(box, plan_store, people=people, **change)
    assert str(refused.value) == schedule.CHANGE_THEN_INVITE
    assert "Make the change and add the people as two plans" in str(refused.value)
    assert len(plan_store) == 0
    env = await plan(box, plan_store, **change)
    assert len(env["plan"]["says"]) == SAYS_MAX_LINES
    assert (await carry(box, plan_store, env))["outcome"] == "carried_out"
    env = await plan(box, plan_store, key="bk:9", people=people)
    assert env["plan"]["says"] == [
        "Can't be undone: email this change to 3 people",
        "Change the event «Lunch»",
        WHEN,
        "Show as free",
        "Invites: sam@example.com, new@example.net (first time)",
    ]


async def test_an_update_too_long_without_people_is_told_to_change_less(box, plan_store):
    box.event(
        1, subject="Old", start=24 * 60, key="bk:9", cal=SHARED, attendees=("kim@example.org",)
    )
    with pytest.raises(ValueError) as refused:
        await plan(box, plan_store, key="bk:9", calendar="Team", **FULL)
    assert str(refused.value) == schedule.CHANGE_LESS
    assert "Change fewer things at once" in schedule.CHANGE_LESS
    assert len(plan_store) == 0
    # At its longest, without those, the title and the time still fit as two plans.
    for n in range(10):
        box.event(n + 10, start=SLOT - 60, minutes=600, cal=SHARED)
    later = {"start": "2026-12-04T15:00", "end": "2026-12-05T18:00"}
    as_it_was = {"start": "2026-12-04T14:00", "length": "1h"}  # 17:00Z in the long zone
    common = {"config": Config(timezone=LONG_ZONE), "key": "bk:9", "calendar": "Team"}
    with pytest.raises(ValueError) as refused:
        await plan(box, plan_store, title="New", **later, **common)
    assert str(refused.value) == schedule.CHANGE_LESS
    for change in ({"title": "Old", **later}, {"title": "New", **as_it_was}):
        env = await plan(box, plan_store, **change, **common)
        assert env["outcome"] == "planned" and len(env["plan"]["says"]) <= SAYS_MAX_LINES


CALENDARS = [None, "Kids", "Team"]
TITLES = ["Lunch", "Quarterly planning review with the whole garden committee " + "x" * 40]
EXTRAS = [{}, {"place": FULL["place"]}, {"place": "Cafe", "body": "Bring it", "show_as": "oof"}]
GUESTS = [
    ["sam@example.com"],
    ["sam@example.com", "kim@example.org", "new@example.net"],
    ["sam@examp1e.com"],
    ["new@example.net", "sam@xn--exmple-cua.com"],
    [f"first.last{n}@department.example.net" for n in range(4)],
]


@pytest.mark.parametrize("guests", range(len(GUESTS)))
@pytest.mark.parametrize("update", [False, True], ids=["create", "update"])
async def test_every_plan_with_people_names_them_all_in_eight_lines_or_says_what_to_do(
    box, plan_store, update, guests
):
    """Every mix of calendar, title, zone, place, note, free/busy, overlaps and people:
    the whole plan in 8 lines of 62 columns, every invitee in full with its mark, or a
    refusal saying what to do, with nothing stored."""
    people = GUESTS[guests]
    refusals = {schedule.INVITE_FEWER, schedule.CHANGE_THEN_INVITE}
    planned = 0
    for cal in (None, KIDS, SHARED):
        where = {"cal": cal} if cal else {}
        box.event(1 + len(box.events), start=SLOT - 60, minutes=600, **where)
        if update:
            row = box.event(1 + len(box.events), subject="Lunch", start=SLOT, key="bk:9", **where)
            row["attendees"] = [{"emailAddress": {"address": "there@example.org"}}]
    for calendar, title, extra, zone in itertools.product(
        CALENDARS, TITLES, EXTRAS, (ZONE, LONG_ZONE)
    ):
        before = len(plan_store)
        try:
            env = await plan(
                box,
                plan_store,
                config=Config(timezone=zone),
                calendar=calendar,
                title=title,
                people=people,
                key="bk:9" if update else None,
                **extra,
            )
        except ValueError as refused:
            assert str(refused) in refusals and len(plan_store) == before
            continue
        planned += 1
        lines = env["plan"]["says"]
        assert len(lines) <= SAYS_MAX_LINES
        assert all(display_width(line) <= PROMPT_WIDTH for line in lines), lines
        assert lines[0].startswith("Can't be undone: ")
        named = [
            entry.split(" (")[0]
            for line in lines
            if line.startswith(("Invites: ", "Also invites: "))
            for entry in line.split(": ", 1)[1].split(", ")
        ]
        assert named == people
        assert sum(line.startswith("Lookalike: ") for line in lines) == sum(
            "(lookalike)" in entry for line in lines for entry in line.split(", ")
        )
    assert planned


# ── Changing an event people are on ───────────────────────────────────────


async def test_a_change_to_a_meeting_counts_its_people_and_names_none(box, plan_store):
    box.event(
        1,
        subject="Dinner",
        start=24 * 60,
        key="bk:9",
        attendees=("sam@example.com", "old@example.net", ACCOUNT.title()),
    )
    env = await plan(box, plan_store, title="Dinner", key="bk:9")
    assert env["outcome"] == "planned"
    assert env["plan"]["says"] == [
        "Can't be undone: email this change to 2 people",
        "Change the event «Dinner»",
        WHEN,
        "Was on Fri 4 Dec 2026, 09:00 to 10:00",
    ]
    assert env["plan"]["items"][0]["notify"] == ["sam@example.com", "old@example.net"]
    assert env["understood"]["new_to_you"] == 1
    assert env["plan"]["needs"][1] == {
        "category": CATEGORY_MAIL_SEND,
        "doing": "change a meeting, which emails its attendees",
        "emails": True,
    }
    assert env["next"][0]["tool"] == FAR


async def test_a_meeting_with_only_you_on_it_still_says_it_may_email(box, plan_store):
    """Graph may mail whoever is on the event, so a plan that may email never says nobody."""
    box.event(1, subject="Lunch", start=24 * 60, key="bk:9", attendees=(ACCOUNT,))
    env = await plan(box, plan_store, key="bk:9")
    assert env["plan"]["says"][0] == "Can't be undone: email this change to 1 person"
    assert env["plan"]["items"][0]["notify"] == [ACCOUNT]
    result = await carry(box, plan_store, env)
    assert result["receipt"]["cannot_undo"] == [{"what": RECEIVED, "ref": "AAMkEvent001"}]


async def test_people_already_on_the_event_are_not_invited_again(box, plan_store):
    box.event(1, subject="Lunch", start=SLOT, key="bk:9", attendees=("Sam@Example.com",))
    env = await plan(box, plan_store, key="bk:9", people=["sam@example.com", "kim@example.org"])
    item = env["plan"]["items"][0]
    assert [a["address"] for a in item["attendees"]] == ["kim@example.org"]
    assert item["notify"] == ["kim@example.org", "Sam@Example.com"]
    assert env["understood"]["not_invited"] == [
        {"address": "sam@example.com", "why": "already_on_the_event"}
    ]
    again = await plan(box, plan_store, key="bk:9", people=["sam@example.com"])
    assert again["outcome"] == "nothing_to_do" and again["plan_id"] is None


async def test_searches_go_to_the_people_added_first(box, plan_store):
    """Five searches a call: the new invitees first, then the people already on it."""
    there = tuple(f"a{n}@example.net" for n in range(4))
    box.event(1, subject="Lunch", start=SLOT, key="bk:9", attendees=there)
    people = ["z1@example.net", "z2@example.net", "z3@example.net"]
    env = await plan(box, plan_store, key="bk:9", people=people)
    searched = [s.search for s in box.graph.operations if s.path == SENT and s.search]
    assert searched == [f'"recipients:{a}"' for a in (*people, there[0], there[1])]
    assert env["understood"]["new_to_you"] == 4


# ── Someone else's calendar ───────────────────────────────────────────────


async def test_someone_elses_calendar_says_its_owner_sees_it(box, plan_store):
    env = await plan(box, plan_store, calendar="Team")
    assert env["outcome"] == "planned" and env["plan"]["route"] == plans.FAR_REACHING
    assert env["plan"]["says"] == [
        "Can't be undone: add the event «Lunch»",
        "Someone else's calendar: «Team»",
        "On someone else's calendar: its owner sees it",
        WHEN,
    ]
    assert env["plan"]["needs"][1:] == [
        {
            "category": CATEGORY_MAIL_SEND,
            "doing": "write to someone else's calendar",
            "emails": False,
        }
    ]
    assert env["next"][0]["tool"] == FAR
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert box.posted[0].path == f"/me/calendars/{SHARED}/events"
    assert "attendees" not in box.posted[0].body
    (event,) = box.events.values()
    # Line 1 said it can't be undone, so the receipt says so too.
    assert result["receipt"]["cannot_undo"] == [{"what": THEIRS, "ref": event["id"]}]


async def test_inviting_people_from_someone_elses_calendar_says_both(box, plan_store):
    env = await plan(box, plan_store, calendar="Team", people=["sam@example.com"])
    assert env["plan"]["says"][0] == "Can't be undone: invite 1 person to «Lunch»"
    result = await carry(box, plan_store, env)
    assert [e["what"] for e in result["receipt"]["cannot_undo"]] == [RECEIVED, THEIRS]


async def test_an_event_of_your_own_with_nobody_on_it_has_nothing_to_say(box, plan_store):
    env = await plan(box, plan_store, calendar="Kids")
    result = await carry(box, plan_store, env, tool=CARRY_OUT)
    assert result["outcome"] == "carried_out" and result["receipt"]["cannot_undo"] == []


async def test_changing_an_event_on_someone_elses_calendar(box, plan_store):
    box.event(1, subject="Old", start=24 * 60, key="bk:9", cal=SHARED)
    env = await plan(box, plan_store, key="bk:9", calendar="Team")
    assert env["plan"]["says"][:2] == [
        "Can't be undone: change the event «Old»",
        "Rename it «Lunch»",
    ]
    assert "On someone else's calendar: its owner sees it" in env["plan"]["says"]
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out" and len(patches(box)) == 1
    assert result["receipt"]["cannot_undo"] == [{"what": THEIRS, "ref": "AAMkEvent001"}]


# ── The gates ─────────────────────────────────────────────────────────────

NO_SEND = Config(timezone=ZONE, allow_categories=[CATEGORY_CALENDAR_WRITE])


@pytest.mark.parametrize("calendar", [None, "Team"])
async def test_without_mail_send_the_plan_is_for_review_only(box, plan_store, calendar):
    people = None if calendar else ["sam@example.com"]
    env = await plan(box, plan_store, config=NO_SEND, calendar=calendar, people=people)
    assert env["outcome"] == "blocked" and env["plan_id"] is None and env["next"] == []
    assert env["plan"]["blocked"]["missing"] == env["plan"]["needs"][1:]
    assert env["plan"]["blocked"]["later_version"] is False
    assert len(plan_store) == 0


@pytest.mark.parametrize("calendar", [None, "Team"])
@pytest.mark.parametrize(
    ("config", "refusal"),
    [
        (NO_SEND, PermissionDeniedError),
        (Config(timezone=ZONE, allow_categories=[CATEGORY_MAIL_SEND]), PermissionDeniedError),
        (Config(timezone=ZONE, read_only=True), ReadOnlyError),
    ],
    ids=["no-mail_send", "no-calendar_write", "read_only"],
)
async def test_the_gates_refuse_before_any_request(box, plan_store, calendar, config, refusal):
    people = None if calendar else ["sam@example.com"]
    env = await plan(box, plan_store, calendar=calendar, people=people)
    box.graph.seen.clear()
    with pytest.raises(refusal) as refused:
        await carry(box, plan_store, env, config=config)
    assert box.graph.seen == [] and box.posted == []
    if config is NO_SEND:
        doing = "write to someone else's calendar" if calendar else "invite attendees"
        assert doing in str(refused.value)
    assert plan_store.state_of(env["plan_id"]) == store.ISSUED


def test_a_meeting_with_attendees_needs_mail_send_even_if_notify_says_nobody():
    """Fail closed: the gate never rests on ``notify`` alone."""
    item = {
        "op": "update_by_key",
        "own_calendar": True,
        "attendees": [],
        "notify": [],
        "existing": {"attendees": ["sam@example.com"]},
    }
    found = plans.needs({"type": "schedule", "items": [item]})
    assert [n["emails"] for n in found if n["category"] == CATEGORY_MAIL_SEND] == [True]
    for unreadable in (None, "sam@example.com"):
        item["existing"] = {"attendees": unreadable}
        assert len(plans.needs({"type": "schedule", "items": [item]})) == 2


async def test_the_mailbox_tool_never_sends_an_invitation(box, plan_store):
    env = await plan(box, plan_store, people=["sam@example.com"])
    box.graph.seen.clear()
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env, tool=CARRY_OUT)
    assert refused.value.code == "plan_wrong_tool" and box.graph.seen == []


# ── Carrying an invitation out ────────────────────────────────────────────


async def test_an_invitation_is_one_post_with_its_people_and_marker(box, plan_store):
    env = await plan(box, plan_store, people=["Sam@example.com", "new@example.net"], place="Cafe")
    box.graph.seen.clear()
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    (post,) = box.posted
    assert post.body["attendees"] == [
        {"emailAddress": {"address": "sam@example.com"}, "type": "required"},
        {"emailAddress": {"address": "new@example.net"}, "type": "required"},
    ]
    assert post.body["transactionId"] == plans.transaction_id(env["plan_id"], 0)
    props = {p["id"]: p["value"] for p in post.body["singleValueExtendedProperties"]}
    assert props[PLAN_PROP] == plans.plan_marker(env["plan_id"], 0)
    assert result["graph_requests"] <= plans.act_ceiling(env["plan"]) == 6
    (event,) = box.events.values()
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert op["op"] == "created" and op["id"] == event["id"]
    assert result["receipt"]["cannot_undo"] == [{"what": RECEIVED, "ref": event["id"]}]
    again = await carry(box, plan_store, env)
    assert again["understood"]["replayed"] is True and len(box.posted) == 1


async def test_undo_leaves_an_invitation_out(box, plan_store):
    env = await plan(box, plan_store, people=["sam@example.com"])
    result = await carry(box, plan_store, env)
    undone = await plan_undo(
        box.graph.graph_client(),
        receipt=result["receipt"],
        config=CONFIG,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
    )
    assert undone["plan_id"] is None and undone["outcome"] == "nothing_to_do"
    assert "would_notify" in json.dumps(undone) and len(box.events) == 1


@pytest.mark.parametrize("there", [(), ("kim@example.org",)], ids=["nobody-before", "a-meeting"])
async def test_undo_never_puts_back_a_meeting_whose_people_are_gone(box, plan_store, there):
    """Taken off by hand, so undoing the change emails nobody: the event is still not as
    the change left it, and "as it was" would leave its people out."""
    box.event(1, subject="Old", start=24 * 60, key="bk:9", attendees=there)
    env = await plan(box, plan_store, key="bk:9", people=["sam@example.com"])
    result = await carry(box, plan_store, env)
    assert [op["op"] for op in result["receipt"]["ops"]] == ["updated"]
    row = box.events["AAMkEvent001"]
    row["attendees"], row["@odata.etag"] = [], box.etag()
    undone = await plan_undo(
        box.graph.graph_client(),
        receipt=result["receipt"],
        config=CONFIG,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
    )
    assert undone["plan_id"] is None and "changed_since" in json.dumps(undone)
    assert "as it was" not in json.dumps(undone["plan"]) and row["subject"] == "Lunch"


async def test_a_change_of_owner_refuses_before_the_write(box, plan_store):
    """Any change counts, a quieter one too: the summary says whose calendar it is."""
    env = await plan(box, plan_store, calendar="Kids", people=["sam@example.com"])
    box.calendars[KIDS]["owner"] = {"name": "Boss", "address": "boss@example.com"}
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed" and "someone else's" in str(refused.value)
    env = await plan(box, plan_store, calendar="Team")
    box.calendars[SHARED]["owner"] = {"name": "Me", "address": ACCOUNT}
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed" and "your own" in str(refused.value)
    assert box.posted == []


# ── Carrying a change out ─────────────────────────────────────────────────


async def test_only_the_people_go_in_the_patch_when_only_they_change(box, plan_store):
    """Microsoft documents that a PATCH of ``attendees`` alone mails only the people it
    adds (§13, B1)."""
    row = box.event(1, subject="Lunch", start=SLOT, key="bk:9", attendees=("sam@example.com",))
    row["attendees"][0].update(type="optional", status={"response": "accepted"})
    row["attendees"][0]["emailAddress"]["name"] = "Sam Lee"
    env = await plan(box, plan_store, key="bk:9", people=["kim@example.org"])
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    (patch,) = patches(box)
    assert patch.headers["if-match"] == env["plan"]["items"][0]["existing"]["etag"]
    assert patch.body == {
        "attendees": [
            {
                "emailAddress": {"address": "sam@example.com", "name": "Sam Lee"},
                "type": "optional",
            },
            {"emailAddress": {"address": "kim@example.org"}, "type": "required"},
        ]
    }
    assert result["graph_requests"] <= 6
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert op["op"] == "updated" and op["id"] == row["id"]
    assert result["receipt"]["cannot_undo"] == [{"what": RECEIVED, "ref": row["id"]}]


async def test_a_moved_meeting_patches_what_changes_and_leaves_its_people(box, plan_store):
    box.event(1, subject="Lunch", start=24 * 60, key="bk:9", attendees=("sam@example.com",))
    env = await plan(box, plan_store, key="bk:9")
    result = await carry(box, plan_store, env)
    (patch,) = patches(box)
    assert set(patch.body) == {"start", "end"}
    assert addresses(next(iter(box.events.values()))["attendees"]) == ["sam@example.com"]
    assert result["receipt"]["cannot_undo"][0]["what"] == RECEIVED


async def test_a_move_that_adds_people_is_one_patch(box, plan_store):
    box.event(1, subject="Lunch", start=24 * 60, key="bk:9", attendees=("sam@example.com",))
    env = await plan(box, plan_store, key="bk:9", people=["kim@example.org"])
    assert env["plan"]["says"][0] == "Can't be undone: email this change to 2 people"
    await carry(box, plan_store, env)
    (patch,) = patches(box)
    assert set(patch.body) == {"start", "end", "attendees"}
    assert addresses(patch.body["attendees"]) == ["sam@example.com", "kim@example.org"]


async def test_a_place_that_stays_the_same_is_left_out_of_a_meetings_patch(box, plan_store):
    box.event(
        1,
        subject="Lunch",
        start=24 * 60,
        key="bk:9",
        attendees=("sam@example.com",),
        location="Cafe",
    )
    await carry(box, plan_store, await plan(box, plan_store, key="bk:9", place="Cafe"))
    (patch,) = patches(box)
    assert set(patch.body) == {"start", "end"}
    moved = await plan(box, plan_store, key="bk:9", place="Hall")
    await carry(box, plan_store, moved)
    assert patches(box)[-1].body == {"location": {"displayName": "Hall"}}


@pytest.mark.parametrize(
    "change",
    [
        "edited",
        "added",
        "removed",
        "deleted",
        "not_yours",
        "cancelled",
        "unreadable",
        "owner",
        "moved",
    ],
)
async def test_a_meeting_changed_since_the_plan_is_never_patched(box, plan_store, change):
    row = box.event(1, start=24 * 60, key="bk:9", attendees=("sam@example.com",), cal=KIDS)
    env = await plan(box, plan_store, key="bk:9", calendar="Kids", people=["kim@example.org"])
    if change == "edited":
        row["@odata.etag"] = box.etag()
    elif change == "added":
        row["attendees"].append({"emailAddress": {"address": "eve@example.net"}})
    elif change == "removed":
        row["attendees"] = []
    elif change == "deleted":
        del box.events[row["id"]]
    elif change == "not_yours":
        row["isOrganizer"] = False
    elif change == "cancelled":
        row["isCancelled"] = True
    elif change == "unreadable":
        row["attendees"] = None
    elif change == "moved":
        box.onto(row, PRIMARY)
    else:
        box.calendars[KIDS]["owner"] = {"name": "Boss", "address": "boss@example.com"}
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert patches(box) == [] and plan_store.state_of(env["plan_id"]) == store.ISSUED


async def test_people_added_by_hand_since_the_plan_are_already_so(box, plan_store):
    row = box.event(1, subject="Lunch", start=SLOT, key="bk:9", attendees=("sam@example.com",))
    env = await plan(box, plan_store, key="bk:9", people=["kim@example.org"])
    row["attendees"].append({"emailAddress": {"address": "Kim@example.org"}})
    row["@odata.etag"] = box.etag()
    result = await carry(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["already_so"]
    assert patches(box) == [] and result["receipt"] is None


async def test_a_change_made_between_the_read_and_the_write_is_held_by_if_match(box, plan_store):
    """Someone edits the event after the carry-out read it: Graph's own check of the
    ``If-Match`` refuses the PATCH, and nothing is written or emailed."""
    row = box.event(1, start=24 * 60, key="bk:9", attendees=("sam@example.com",))
    env = await plan(box, plan_store, key="bk:9")

    def edited_just_after_the_read(seen, match):
        # Its calendar's view is read after the event and before the PATCH.
        row["subject"], row["@odata.etag"] = "Edited", box.etag()
        return page([{"id": row["id"]}])

    box.graph.on(r"/me/calendarView", edited_just_after_the_read)
    result = await carry(box, plan_store, env)
    assert result["items"][0]["status"] == "failed"
    assert result["items"][0]["code"] == "changed_since"
    (patch,) = patches(box)
    assert patch.headers["if-match"] != row["@odata.etag"]
    assert row["subject"] == "Edited" and row["start"]["dateTime"] == utc(24 * 60)


# ── Never sent twice ──────────────────────────────────────────────────────

LOST = [reply(503), reply(504), reply(408), reply(409), httpx.ReadTimeout("no answer")]
LOST_IDS = ["503", "504", "408", "409", "no-answer"]


@pytest.mark.parametrize("people", [["sam@example.com"], None], ids=["invites", "own-event"])
@pytest.mark.parametrize("answer", LOST, ids=LOST_IDS)
async def test_a_create_whose_answer_is_lost_is_found_by_its_marker(
    box, plan_store, answer, people
):
    env = await plan(box, plan_store, people=people)
    box.lost[("POST", "/me/events")] = answer
    result = await carry(box, plan_store, env, tool=FAR if people else CARRY_OUT)
    assert result["outcome"] == "carried_out"
    assert result["items"][0]["status"] == "done"
    assert result["items"][0]["code"] == "found_after_unknown_outcome"
    (event,) = box.events.values()
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert op["id"] == event["id"]
    entries = [{"what": RECEIVED, "ref": event["id"]}] if people else []
    assert result["receipt"]["cannot_undo"] == entries
    assert len(box.posted) == 1 and result["graph_requests"] <= 6


@pytest.mark.parametrize(("calendar", "cal"), [("Kids", KIDS), ("Team", SHARED)])
async def test_a_lost_create_is_looked_for_on_the_calendar_it_went_to(
    box, plan_store, calendar, cal
):
    env = await plan(box, plan_store, calendar=calendar, people=["sam@example.com"])
    box.lost[("POST", f"/me/calendars/{cal}/events")] = reply(503)
    result = await carry(box, plan_store, env)
    item = result["items"][0]
    assert (item["status"], item["code"]) == ("done", "found_after_unknown_outcome")
    assert result["receipt"]["cannot_undo"][0]["what"] == RECEIVED
    assert len(box.posted) == 1


async def test_an_invitation_found_before_the_post_is_recorded_as_received(box, plan_store):
    """The plan's event is there already: not posted again, and its receipt still says
    that people got the invitation."""
    env = await plan(box, plan_store, people=["sam@example.com"])
    marker = plans.plan_marker(env["plan_id"], 0)
    row = box.event(1, subject="Lunch", marker=marker, attendees=("sam@example.com",))
    result = await carry(box, plan_store, env)
    assert result["items"][0]["status"] == "already_done" and box.posted == []
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert op["op"] == "created" and op["id"] == row["id"]
    assert result["receipt"]["cannot_undo"] == [{"what": RECEIVED, "ref": row["id"]}]


@pytest.mark.parametrize("answer", LOST, ids=LOST_IDS)
async def test_an_invitation_not_found_after_a_lost_answer_is_never_sent_again(
    box, plan_store, answer
):
    env = await plan(box, plan_store, people=["sam@example.com"])
    box.fail[("POST", "/me/events")] = answer
    result = await carry(box, plan_store, env)
    assert result["items"][0]["status"] == "unknown_outcome"
    assert "invitations may have gone out" in result["items"][0]["message"]
    assert "not sent again" in result["items"][0]["message"]
    again = await carry(box, plan_store, env)
    assert again["items"][0]["status"] == "unknown_outcome" and len(box.posted) == 1


@pytest.mark.parametrize("made", [True, False], ids=["made", "not-made"])
async def test_a_call_cut_short_while_inviting_looks_and_never_sends_again(box, plan_store, made):
    env = await plan(box, plan_store, people=["sam@example.com"])
    (box.lost if made else box.fail)[("POST", "/me/events")] = asyncio.CancelledError()
    with pytest.raises(asyncio.CancelledError):
        await carry(box, plan_store, env)
    again = await carry(box, plan_store, env)
    item = again["items"][0]
    assert len(box.posted) == 1
    if made:
        assert (item["status"], item["code"]) == ("done", "found_after_unknown_outcome")
        assert again["receipt"]["cannot_undo"][0]["what"] == RECEIVED
    else:
        assert item["status"] == "unknown_outcome"


async def test_a_look_that_fails_after_the_post_never_fails_the_call(box, plan_store):
    env = await plan(box, plan_store, people=["sam@example.com"])
    real = schedule._marker_event
    looks = []

    async def second_look_fails(graph, item):
        looks.append(item)
        if len(looks) == 2:
            raise httpx.ConnectError("down")
        return await real(graph, item)

    with pytest.MonkeyPatch.context() as patched:
        patched.setattr(schedule, "_marker_event", second_look_fails)
        box.lost[("POST", "/me/events")] = reply(503)
        result = await carry(box, plan_store, env)
    assert result["items"][0]["status"] == "unknown_outcome" and len(box.posted) == 1


@pytest.mark.parametrize(
    "answer", [reply(503), reply(408), httpx.ReadTimeout("x")], ids=["503", "408", "no-answer"]
)
async def test_a_change_whose_answer_is_lost_is_never_sent_again(box, plan_store, answer):
    box.event(1, start=24 * 60, key="bk:9", attendees=("sam@example.com",))
    env = await plan(box, plan_store, key="bk:9")
    box.lost[("PATCH", "/me/events/AAMkEvent001")] = answer
    result = await carry(box, plan_store, env)
    assert result["items"][0]["status"] == "unknown_outcome"
    assert "may have gone out" in result["items"][0]["message"]
    again = await carry(box, plan_store, env)
    assert again["items"][0]["status"] == "unknown_outcome" and len(patches(box)) == 1


async def test_a_change_graph_refuses_outright_may_be_tried_again(box, plan_store):
    box.event(1, start=24 * 60, key="bk:9", attendees=("sam@example.com",))
    env = await plan(box, plan_store, key="bk:9")
    box.fail[("PATCH", "/me/events/AAMkEvent001")] = reply(409)
    result = await carry(box, plan_store, env)
    assert result["items"][0]["status"] == "failed"
    assert (await carry(box, plan_store, env))["outcome"] == "carried_out"


async def test_a_change_cut_short_is_reported_and_never_sent_again(box, plan_store):
    box.event(1, start=24 * 60, key="bk:9", attendees=("sam@example.com",))
    env = await plan(box, plan_store, key="bk:9")
    box.lost[("PATCH", "/me/events/AAMkEvent001")] = asyncio.CancelledError()
    with pytest.raises(asyncio.CancelledError):
        await carry(box, plan_store, env)
    again = await carry(box, plan_store, env)
    assert again["items"][0]["status"] == "unknown_outcome"
    assert "may have gone out" in again["items"][0]["message"] and len(patches(box)) == 1


async def test_a_throttled_invitation_is_sent_again_only_after_the_429(
    box, plan_store, monkeypatch
):
    waited = []

    async def no_wait(seconds):
        waited.append(seconds)

    # Its wait is a default argument, bound when the module loads.
    monkeypatch.setitem(throttle.send_with_retry.__kwdefaults__, "sleep", no_wait)
    env = await plan(box, plan_store, people=["sam@example.com"])
    box.fail[("POST", "/me/events")] = reply(429)
    result = await carry(box, plan_store, env)
    assert len(waited) == 1  # this wait, not the real one
    assert result["outcome"] == "carried_out" and len(box.posted) == 2
    assert len(box.events) == 1


async def test_a_refused_invitation_may_be_tried_again(box, plan_store):
    """A 400 says Graph took nothing: the plan can run again, marker first."""
    env = await plan(box, plan_store, people=["sam@example.com"])
    box.fail[("POST", "/me/events")] = reply(400)
    result = await carry(box, plan_store, env)
    assert result["items"][0]["status"] == "failed"
    again = await carry(box, plan_store, env)
    assert again["outcome"] == "carried_out" and len(box.events) == 1


# ── The stored plan's own check ───────────────────────────────────────────


async def test_the_check_refuses_a_plan_whose_people_disagree(box, plan_store):
    people = ["sam@example.com", "sam@examp1e.com"]
    env = await plan(box, plan_store, people=people)
    stored = json.loads(plan_store._entries[env["plan_id"]].blob)
    plans.validate_plan(stored)

    def item(p):
        return p["items"][0]

    # Each break, and the one check that must catch it.
    likeness = "each lookalike says what it looks like"
    address = "one address, in lower case, once"
    first_time = "first time exactly when not known"
    tampers = {
        "a lookalike unsaid": (lambda i: i.pop("looks_like"), likeness),
        "another likeness": (
            lambda i: i["looks_like"][0].update(address="sam@example.com"),
            likeness,
        ),
        "an address as a domain": (
            lambda i: i["looks_like"][0].update(like="a@example.com"),
            "looks like a known address or domain",
        ),
        "known and first time": (lambda i: i["attendees"][1].update(known=True), first_time),
        "unknown and unsaid": (lambda i: i["attendees"][0].update(known=False), first_time),
        "twice": (lambda i: i["attendees"].append(i["attendees"][0]), address),
        "upper case": (lambda i: i["attendees"][0].update(address="Sam@example.com"), address),
        "yourself": (lambda i: i["attendees"][0].update(address=ACCOUNT), "you are not invited"),
        "someone it doesn't say": (lambda i: i.update(notify=people[:1]), "notify is everyone"),
    }
    for name, (tamper, caught_by) in tampers.items():
        bad = json.loads(json.dumps(stored))
        tamper(item(bad))
        if name != "someone it doesn't say":
            # `notify` agrees with the tampered people, so only the check named can refuse.
            item(bad)["notify"] = schedule.notify_of(item(bad), ACCOUNT)
        with pytest.raises(ValueError, match=caught_by):
            schedule.check(bad)
            pytest.fail(name)


async def test_the_check_refuses_inviting_someone_already_there(box, plan_store):
    box.event(1, start=24 * 60, key="bk:9", attendees=("sam@example.com",))
    env = await plan(box, plan_store, key="bk:9", people=["kim@example.org"])
    bad = json.loads(plan_store._entries[env["plan_id"]].blob)
    bad["items"][0]["attendees"][0]["address"] = "sam@example.com"
    bad["items"][0]["notify"] = ["sam@example.com"]
    with pytest.raises(ValueError, match="already"):
        schedule.check(bad)


async def test_the_longest_planning_fits_its_ceiling(box, plan_store):
    """Every read one plan can make: the calendars (one page), the key, the view, the key
    read as an event's id, the sent table (refused with the eventMessage cast, then three
    pages) and five searches."""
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
    people = [f"new{n}@example.net" for n in range(5)]
    # A key no event carries, which could be an event's id.
    env = await plan(box, plan_store, key="AAMkNoSuchEvent0000", calendar="Kids", people=people)
    assert env["outcome"] == "planned" and env["plan"]["items"][0]["op"] == "create"
    assert env["graph_requests"] == 13 <= budget.CEILINGS["outlook_schedule"] == 18


def test_the_times_used_here_are_the_boxs():
    assert utc(SLOT) == "2026-12-04T23:00:00.0000000"
