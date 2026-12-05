"""``outlook_schedule`` (contracts §5.4 schedule, §5.2, §5.10–§5.12, §12.6), and carrying
its plan out with ``outlook_carry_out``.

The plan tool writes nothing: it reads the calendar listing, an event by key and the
calendar view, and stores a plan. 7a carries out only an event of your own with no
attendees on a calendar you own; anything that would email someone or write to
someone else's calendar is built for review and comes back ``blocked``, "needs a later
version", never stored. Carrying a plan out POSTs once with the plan's marker and a
``transactionId``, or PATCHes the keyed event with ``If-Match``, after reading live
state, and records what undo needs.
"""

from __future__ import annotations

import json

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import AuthRequiredError, GraphAPIError, PlanRefusedError
from outlook_mcp.intents import act, ids, plans, receipts, schedule, store, transport
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.says import PROMPT_WIDTH, display_width
from outlook_mcp.permissions import CATEGORY_CALENDAR_WRITE, CATEGORY_MAIL_SEND
from tests.intent_schedule_fakes import KIDS, SHARED, OwnBox, utc
from tests.intent_tidy_fakes import ACCOUNT, NOW, ZONE

CARRY_OUT = "outlook_carry_out"
LOADED = frozenset({"outlook_schedule", CARRY_OUT})
CONFIG = Config(timezone=ZONE)
KEY_PROP = "String {51f1f359-76ee-427e-ac52-22691bf5b2f8} Name EventKey"
PLAN_PROP = "String {51f1f359-76ee-427e-ac52-22691bf5b2f8} Name IntentPlan"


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


async def plan(box, plan_store, config=CONFIG, **kwargs):
    kwargs.setdefault("title", "Dentist")
    kwargs.setdefault("start", "2026-12-04T15:00")
    if "end" not in kwargs:
        kwargs.setdefault("length", "1h")
    env = await schedule.plan_schedule(
        box.graph.graph_client(),
        config=config,
        signed_in=ACCOUNT,
        loaded_tools=LOADED,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )
    return env


async def carry(box, plan_store, env, *, summary=None, config=CONFIG, skip=None):
    return await act.carry_out(
        box.graph.graph_client(),
        tool=CARRY_OUT,
        summary=env["plan"]["says"] if summary is None else summary,
        plan_id=env["plan_id"],
        skip=skip,
        config=config,
        account=ACCOUNT,
        now=NOW,
        plan_store=plan_store,
    )


def writes(box) -> list:
    return [s for s in box.graph.operations if s.method != "GET"]


# ── Planning a new event ──────────────────────────────────────────────────


async def test_a_create_is_planned_stored_and_writes_nothing(box, plan_store):
    env = await plan(box, plan_store, place="Main St 4")
    assert env["outcome"] == "planned" and env["tool"] == "outlook_schedule"
    assert writes(box) == []
    stored = env["plan"]
    assert stored["type"] == "schedule" and stored["route"] == plans.MAILBOX
    assert stored["needs"] == [
        {"category": CATEGORY_CALENDAR_WRITE, "doing": None, "emails": False}
    ]
    assert stored["says"] == [
        "Add «Dentist» to your calendar",
        "On Fri 4 Dec 2026, 15:00 to 16:00 (America/Los_Angeles)",
        "Where: «Main St 4»",
    ]
    (item,) = stored["items"]
    assert item["op"] == "create" and item["calendar_id"] is None and item["own_calendar"]
    assert item["attendees"] == [] and item["notify"] == []
    assert item["marker"] == plans.plan_marker(env["plan_id"], 0)
    assert item["fields"]["start"] == {
        "utc": "2026-12-04T23:00:00Z",
        "local": "2026-12-04T15:00:00",
        "zone": ZONE,
    }
    assert item["fields"]["end"]["utc"] == "2026-12-05T00:00:00Z"
    assert item["fields"]["agent_wrote"] == {
        "subject": "Dentist",
        "location": "Main St 4",
        "body": None,
    }
    assert plan_store.state_of(env["plan_id"]) == store.ISSUED
    assert env["next"][0]["tool"] == CARRY_OUT


async def test_end_or_length_and_typed_times_only(box, plan_store):
    env = await plan(box, plan_store, end="2026-12-04T16:30")
    assert env["plan"]["items"][0]["fields"]["end"]["local"] == "2026-12-04T16:30:00"
    for bad in (
        {"end": "2026-12-04T16:00", "length": "1h"},  # both
        {"end": None, "length": None},  # neither
        {"length": "3m"},  # under 5 minutes
        {"length": "25h"},  # over a day
        {"length": "an hour"},
        {"end": "2026-12-04T14:00"},  # before the start
        {"end": "2026-12-20T14:00"},  # more than 14 days
        {"start": "2026-12-04"},  # a date alone: all-day is not built
        {"start": "tomorrow at 3"},
        {"start": "2026-12-01T09:00"},  # before today
        {"title": "   "},
        {"title": "two\nlines"},
        {"people": ["Sam"]},  # a name, not an address
        {"key": "has spaces"},
    ):
        args = {"start": "2026-12-04T15:00", "length": "1h", **bad}
        with pytest.raises(ValueError):
            await schedule.plan_schedule(
                box.graph.graph_client(),
                title=args.pop("title", "Dentist"),
                config=CONFIG,
                signed_in=ACCOUNT,
                now=NOW,
                plan_store=plan_store,
                **args,
            )
    assert box.graph.seen == [] or all(s.method == "GET" for s in box.graph.seen)


async def test_every_argument_is_checked_before_any_request(box, plan_store):
    with pytest.raises(ValueError):
        await plan(box, plan_store, start="2026-12-04")
    with pytest.raises(AuthRequiredError):
        await schedule.plan_schedule(
            box.graph.graph_client(),
            title="Dentist",
            start="2026-12-04T15:00",
            length="1h",
            config=CONFIG,
            signed_in=None,
            now=NOW,
            plan_store=plan_store,
        )
    assert box.graph.seen == []


async def test_lines_hold_to_the_prompt_width_with_a_long_or_right_to_left_title(box, plan_store):
    env = await plan(box, plan_store, title="פגישה עם דנה 2" * 6, place="ת" * 90, body="x" * 900)
    lines = env["plan"]["says"]
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines)
    # Cut to fit, so each gives its length (review of #299, nit 9; round 2, N5).
    assert lines[0].startswith("Add (84 characters) «")
    assert lines[0].endswith("» to your calendar")
    assert lines[2].startswith("Where (90 characters): «")
    assert lines[3].startswith("Note (900 characters): «")
    assert len(lines) <= 9


async def test_a_long_zone_gets_its_own_line(box, plan_store):
    zone = "America/Argentina/ComodRivadavia"
    env = await plan(box, plan_store, config=Config(timezone=zone), end="2026-12-05T10:00")
    assert env["plan"]["says"][1:3] == [
        "From Fri 4 Dec 2026 15:00 to Sat 5 Dec 2026 10:00",
        f"Times in {zone}",
    ]


async def test_overlapping_busy_events_are_counted(box, plan_store):
    start = (24 * 60 + 6 * 60) + 15  # 2026-12-04T23:15Z: inside 15:00-16:00 local
    box.event(1, subject="Gym", start=start, minutes=30)
    box.event(2, subject="Free block", start=start, minutes=30, show_as="free")
    box.event(3, subject="Cancelled", start=start, minutes=30, cancelled=True)
    env = await plan(box, plan_store, show_as="free")
    item = env["plan"]["items"][0]
    assert [c["id"] for c in item["conflicts"]] == ["AAMkEvent001"]
    assert env["plan"]["says"][-1] == "Show as free; overlaps 1 other event"
    (section,) = [s for s in env["sections"] if s["name"] == "conflicts"]
    assert section["items"][0]["others_wrote"]["subject"] == "Gym"


async def test_another_calendar_of_yours_is_named_in_its_own_slot(box, plan_store):
    env = await plan(box, plan_store, calendar="Kids")
    item = env["plan"]["items"][0]
    assert item["calendar_id"] == KIDS and item["own_calendar"] is True
    assert env["plan"]["says"][:2] == [
        "Add «Dentist» to another of your calendars",
        "Calendar: «Kids»",
    ]
    assert env["outcome"] == "planned"


# ── What 7a can't carry out: built for review, never stored ───────────────


async def test_people_make_the_plan_far_reaching_and_review_only(box, plan_store):
    env = await plan(box, plan_store, people=["sam@example.com", "kim@example.com"])
    assert env["outcome"] == "blocked" and env["plan_id"] is None
    assert env["plan"]["route"] == plans.FAR_REACHING
    assert env["plan"]["blocked"]["later_version"] is True
    assert env["plan"]["says"][0].endswith("needs a later version")
    assert "Emails 2 people: sam@example.com, kim@example.com" in env["plan"]["says"]
    assert {"category": CATEGORY_MAIL_SEND, "doing": "invite attendees", "emails": True} in env[
        "plan"
    ]["needs"]
    assert len(plan_store) == 0 and env["next"] == []


async def test_someone_elses_calendar_is_review_only(box, plan_store):
    env = await plan(box, plan_store, calendar="Team")
    assert env["outcome"] == "blocked" and env["plan"]["items"][0]["calendar_id"] == SHARED
    assert env["plan"]["items"][0]["own_calendar"] is False
    assert "Someone else's calendar: «Team»" in env["plan"]["says"]
    assert len(plan_store) == 0


async def test_read_only_and_a_withheld_category_are_review_only(box, plan_store):
    env = await plan(box, plan_store, config=Config(timezone=ZONE, read_only=True))
    assert env["outcome"] == "blocked" and env["plan"]["says"][0].endswith("read-only mode")
    env = await plan(
        box, plan_store, config=Config(timezone=ZONE, allow_categories=["mail_triage"])
    )
    assert env["outcome"] == "blocked" and env["plan"]["says"][0].endswith("needs calendar_write")
    assert len(plan_store) == 0


# ── A booking key ─────────────────────────────────────────────────────────


async def test_a_key_with_no_event_plans_a_create_carrying_the_key(box, plan_store):
    env = await plan(box, plan_store, key="booking:ABC123")
    item = env["plan"]["items"][0]
    assert item["op"] == "create" and item["fields"]["key"] == "booking:ABC123"
    (lookup,) = [s for s in box.graph.operations if s.filter and "EventKey" in s.filter]
    assert "ep/value eq 'booking:ABC123'" in lookup.filter


async def test_a_key_that_finds_your_event_plans_changing_it(box, plan_store):
    old = box.event(1, subject="Dentist (old)", start=24 * 60, key="booking:ABC123")
    env = await plan(box, plan_store, key="booking:ABC123", place="Suite 2")
    assert env["outcome"] == "planned"
    item = env["plan"]["items"][0]
    assert item["op"] == "update_by_key"
    assert item["existing"]["id"] == old["id"] and item["existing"]["etag"] == old["@odata.etag"]
    assert item["existing"]["others_wrote"] == {"subject": "Dentist (old)"}
    assert env["plan"]["says"] == [
        "Change the event «Dentist (old)»",
        "Rename it «Dentist»",
        "On Fri 4 Dec 2026, 15:00 to 16:00 (America/Los_Angeles)",
        "Was on Fri 4 Dec 2026, 09:00 to 10:00",
        "Where: «Suite 2»",
    ]
    assert env["plan"]["route"] == plans.MAILBOX


async def test_a_keyed_event_with_attendees_is_review_only(box, plan_store):
    box.event(1, key="booking:ABC123", attendees=("sam@example.com",))
    env = await plan(box, plan_store, key="booking:ABC123")
    assert env["outcome"] == "blocked"
    assert env["plan"]["items"][0]["notify"] == ["sam@example.com"]
    assert "Emails 1 person: sam@example.com" in env["plan"]["says"]


async def test_a_key_on_two_events_or_a_series_is_refused(box, plan_store):
    box.event(1, key="booking:TWO")
    box.event(2, key="booking:TWO")
    with pytest.raises(ValueError, match="2 events"):
        await plan(box, plan_store, key="booking:TWO")
    box.event(3, key="booking:SERIES", kind="seriesMaster")
    with pytest.raises(ValueError, match="repeat"):
        await plan(box, plan_store, key="booking:SERIES")
    box.event(4, key="booking:THEIRS", organizer=False)
    with pytest.raises(ValueError, match="organize"):
        await plan(box, plan_store, key="booking:THEIRS")
    assert len(plan_store) == 0


SLOT = 24 * 60 + 6 * 60  # 2026-12-04T23:00Z, the plan's default 15:00 to 16:00 local


@pytest.mark.parametrize("start", [SLOT + 15, SLOT - 60], ids=["overlapping", "ends_at_start"])
async def test_a_key_that_is_the_id_of_an_event_the_view_gave_is_refused(box, plan_store, start):
    """7a eval, B032: the agent found the dentist with outlook_find, then passed its id as
    key to move it. No event carries that key, so the plan added a second dentist. The id
    of an event the calendar view already gave needs no further read."""
    old = box.event(1, subject="Dentist", start=start, minutes=60)
    with pytest.raises(ValueError, match="not an event id") as refused:
        await plan(box, plan_store, key=old["id"])
    assert "move it in Outlook" in str(refused.value)
    assert len(plan_store) == 0 and writes(box) == []
    assert not [s for s in box.graph.operations if s.path == f"/me/events/{old['id']}"]


async def test_a_key_that_is_the_id_of_an_event_elsewhere_is_read_once_and_refused(box, plan_store):
    old = box.event(1, subject="Dentist", start=24 * 60, minutes=60)  # that morning
    env = None
    with pytest.raises(ValueError, match="not an event id"):
        env = await plan(box, plan_store, key=old["id"])
    assert env is None and len(plan_store) == 0
    (read,) = [s for s in box.graph.operations if s.path == f"/me/events/{old['id']}"]
    assert read.method == "GET" and read.params == {"$select": "id"}


@pytest.mark.parametrize("status", [404, 400])
async def test_a_new_key_that_could_be_an_id_is_read_once_then_booked(box, plan_store, status):
    """A key a person chose resolves as an event only if it is one: Graph's 404 (no such
    event) or 400 (not an id at all) leaves the plan a create carrying the key."""
    box.fail[("GET", "/me/events/QX7R4M")] = (
        (400, {"error": {"code": "ErrorInvalidIdMalformed", "message": "Id is malformed."}})
        if status == 400
        else (404, {"error": {"code": "ErrorItemNotFound", "message": "Not found."}})
    )
    env = await plan(box, plan_store, key="QX7R4M")
    assert env["outcome"] == "planned"
    item = env["plan"]["items"][0]
    assert item["op"] == "create" and item["fields"]["key"] == "QX7R4M"
    assert [s.path for s in box.graph.operations if s.path.startswith("/me/events/")] == [
        "/me/events/QX7R4M"
    ]
    assert env["graph_requests"] == 3  # the key's events, the view, the key as an id


async def test_a_key_that_cant_be_an_id_is_never_read_as_one(box, plan_store):
    env = await plan(box, plan_store, key="booking:ABC123")
    assert env["plan"]["items"][0]["op"] == "create"
    assert not [s for s in box.graph.operations if s.path.startswith("/me/events/")]
    assert env["graph_requests"] == 2


async def test_any_other_failure_reading_the_key_as_an_id_fails_the_plan(box, plan_store):
    box.fail[("GET", "/me/events/QX7R4M")] = (403, {"error": {"code": "x", "message": "y"}})
    with pytest.raises(GraphAPIError):
        await plan(box, plan_store, key="QX7R4M")
    assert len(plan_store) == 0


async def test_a_long_event_id_as_key_gets_the_not_an_id_refusal_unread(box, plan_store):
    """An event id longer than a key can be (many Outlook.com ids are) fails the key's
    format check. "Invalid event key" alone invites dropping the key and booking again,
    which adds the duplicate B032 found, so it gets the same plain refusal, with no read."""
    long_id = "AAMkAGI2" + "x" * 140 + "=="
    with pytest.raises(ValueError, match="not an event id") as refused:
        await plan(box, plan_store, key=long_id)
    assert "move it in Outlook" in str(refused.value)
    assert len(plan_store) == 0 and box.graph.operations == []


@pytest.mark.parametrize("key", ["AAMkAGI2ZTk1=", "AAMk+AGI2", "AAMk/AGI2"])
async def test_a_short_id_shaped_key_a_key_cant_hold_gets_the_refusal(box, plan_store, key):
    """Review of #302, S1: an event id of 128 characters or fewer with ``=``, ``+`` or
    ``/`` fails as a key too, and gets the same plain refusal, with no read."""
    with pytest.raises(ValueError, match="not an event id"):
        await plan(box, plan_store, key=key)
    assert len(plan_store) == 0 and box.graph.operations == []


@pytest.mark.parametrize("key", ["has space", "booking#ABC"])
async def test_a_malformed_key_that_cant_be_an_id_keeps_the_format_message(box, plan_store, key):
    with pytest.raises(ValueError, match="Invalid event key"):
        await plan(box, plan_store, key=key)


async def test_a_400_that_is_not_a_malformed_id_fails_the_plan(box, plan_store):
    """Review of #302, S2: only Graph's malformed-id 400 says "not an id"; any other 400
    is a real failure, never a create."""
    box.fail[("GET", "/me/events/QX7R4M")] = (
        400,
        {"error": {"code": "ErrorInvalidRequest", "message": "Bad request."}},
    )
    with pytest.raises(GraphAPIError):
        await plan(box, plan_store, key="QX7R4M")
    assert len(plan_store) == 0


async def test_a_key_naming_a_route_not_an_event_is_booked(box, plan_store):
    """Review of #302: a key such as ``delta`` reads a route, whose answer is a list, not
    an event: that is no event's id, so the key books as usual."""
    box.fail[("GET", "/me/events/delta")] = (200, {"value": [{"id": "x"}]})
    env = await plan(box, plan_store, key="delta")
    assert env["outcome"] == "planned"
    assert env["plan"]["items"][0]["op"] == "create"


async def test_back_to_back_events_are_not_conflicts(box, plan_store):
    """7a eval, B032: Graph's view gave an event that ended as the new one started, and
    the plan said "Overlaps 1 other event"; the two only touch."""
    box.event(1, subject="Before", start=SLOT - 60, minutes=60)  # ends at the new start
    box.event(2, subject="After", start=SLOT + 60, minutes=30)  # starts at the new end
    env = await plan(box, plan_store)
    assert env["plan"]["items"][0]["conflicts"] == []
    assert not [line for line in env["plan"]["says"] if "verlaps" in line]
    (section,) = [s for s in env["sections"] if s["name"] == "conflicts"]
    assert section["items"] == []
    box.event(3, subject="Gym", start=SLOT + 59, minutes=30)  # the new one's last minute
    env = await plan(box, plan_store)
    assert [c["id"] for c in env["plan"]["items"][0]["conflicts"]] == ["AAMkEvent003"]
    assert env["plan"]["says"][-1] == "Overlaps 1 other event"


async def test_a_keyed_event_already_as_planned_is_nothing_to_do(box, plan_store):
    start = 24 * 60 + 6 * 60  # 2026-12-04T23:00Z
    box.event(1, subject="Dentist", start=start, minutes=60, key="booking:SAME")
    env = await plan(box, plan_store, key="booking:SAME")
    assert env["outcome"] == "nothing_to_do" and env["plan_id"] is None
    assert len(plan_store) == 0


# ── Carrying a plan out ───────────────────────────────────────────────────


async def test_a_create_posts_once_with_its_marker_and_no_attendees(box, plan_store):
    env = await plan(box, plan_store, place="Main St 4", body="Bring the card", key="bk:1")
    box.graph.seen.clear()
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert [i["status"] for i in result["items"]] == ["done"]
    (post,) = box.posted
    body = post.body
    assert post.path == "/me/events"
    assert "attendees" not in body
    assert body["subject"] == "Dentist"
    assert body["start"] == {"dateTime": "2026-12-04T15:00:00", "timeZone": ZONE}
    assert body["location"] == {"displayName": "Main St 4"}
    assert body["body"] == {"contentType": "text", "content": "Bring the card"}
    assert body["transactionId"] == plans.transaction_id(env["plan_id"], 0)
    props = {p["id"]: p["value"] for p in body["singleValueExtendedProperties"]}
    assert props == {PLAN_PROP: plans.plan_marker(env["plan_id"], 0), KEY_PROP: "bk:1"}
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    created = next(e for e in box.events.values() if e["subject"] == "Dentist")
    assert op == {
        "op": "created",
        "kind": "event",
        "id": created["id"],
        "parent": None,
        "etag_after": created["@odata.etag"],
    }
    assert result["graph_requests"] <= plans.act_ceiling(env["plan"])
    # A replay with the same summary acts on nothing and returns the same receipt.
    again = await carry(box, plan_store, env)
    assert again["understood"]["replayed"] is True and len(box.posted) == 1


async def test_a_create_whose_marker_is_found_is_not_posted_again(box, plan_store):
    env = await plan(box, plan_store)
    marker = plans.plan_marker(env["plan_id"], 0)
    made = box.event(7, marker=marker)
    result = await carry(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["already_done"]
    assert box.posted == []
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert op["id"] == made["id"]


async def test_a_create_with_no_answer_is_never_posted_again(box, plan_store):
    env = await plan(box, plan_store)
    box.fail[("POST", "/me/events")] = (503, {"error": {"code": "x", "message": "y"}})
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "partly_carried_out"
    assert result["items"][0]["status"] == "unknown_outcome"
    again = await carry(box, plan_store, env)
    assert again["items"][0]["status"] == "unknown_outcome"
    assert len(box.posted) == 1


async def test_a_create_on_another_calendar_of_yours_posts_there(box, plan_store):
    env = await plan(box, plan_store, calendar="Kids")
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    assert box.posted[0].path == f"/me/calendars/{KIDS}/events"
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert op["parent"] == KIDS


async def test_a_calendar_no_longer_yours_refuses_before_writing(box, plan_store):
    env = await plan(box, plan_store, calendar="Kids")
    box.calendars[KIDS]["owner"] = {"name": "Boss", "address": "boss@example.com"}
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert box.posted == [] and plan_store.state_of(env["plan_id"]) == store.ISSUED


async def test_an_update_patches_with_if_match_and_keeps_the_old_values(box, plan_store):
    old = box.event(1, subject="Dentist (old)", start=24 * 60, key="bk:9", location="Old St")
    env = await plan(box, plan_store, key="bk:9", place="Suite 2")
    result = await carry(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    (patch,) = [w for w in box.writes if w.method == "PATCH"]
    assert patch.headers["if-match"] == env["plan"]["items"][0]["existing"]["etag"]
    assert "attendees" not in patch.body
    assert patch.body["subject"] == "Dentist"
    assert patch.body["location"] == {"displayName": "Suite 2"}
    (op,) = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert op["op"] == "updated" and op["kind"] == "event" and op["id"] == old["id"]
    assert op["etag_after"] == box.events[old["id"]]["@odata.etag"]
    assert op["was"]["others_wrote"] == {"subject": "Dentist (old)", "location": "Old St"}
    assert op["was"]["start"]["utc"] == "2026-12-04T17:00:00Z"
    # Kept in the event's own zone, so undo puts it back there.
    assert op["was"]["start"]["zone"] == ZONE
    assert op["was"]["showAs"] == "busy"


@pytest.mark.parametrize(
    "change",
    ["edited", "attendees", "deleted"],
)
async def test_an_update_refuses_an_event_changed_since_the_plan(box, plan_store, change):
    old = box.event(1, subject="Old", start=24 * 60, key="bk:9")
    env = await plan(box, plan_store, key="bk:9")
    if change == "edited":
        box.events[old["id"]]["subject"] = "Renamed by hand"
        box.events[old["id"]]["@odata.etag"] = box.etag()
    elif change == "attendees":
        box.events[old["id"]]["attendees"] = [{"emailAddress": {"address": "sam@example.com"}}]
    else:
        del box.events[old["id"]]
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert [w for w in box.writes if w.method == "PATCH"] == []
    assert plan_store.state_of(env["plan_id"]) == store.ISSUED


async def test_an_update_already_made_by_hand_is_already_so(box, plan_store):
    old = box.event(1, subject="Old", start=24 * 60, key="bk:9")
    env = await plan(box, plan_store, key="bk:9")
    row = box.events[old["id"]]
    row["subject"] = "Dentist"
    row["start"] = {"dateTime": utc(24 * 60 + 6 * 60), "timeZone": "UTC"}
    row["end"] = {"dateTime": utc(24 * 60 + 7 * 60), "timeZone": "UTC"}
    row["@odata.etag"] = box.etag()
    result = await carry(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["already_so"]
    assert result["receipt"] is None
    assert [w for w in box.writes if w.method == "PATCH"] == []


async def test_a_summary_that_differs_is_refused(box, plan_store):
    env = await plan(box, plan_store)
    with pytest.raises(PlanRefusedError) as refused:
        await carry(box, plan_store, env, summary=[*env["plan"]["says"][:-1], "On another day"])
    assert refused.value.code == "plan_summary_mismatch"
    assert box.posted == []


def test_the_plan_type_is_registered_with_its_own_check():
    kind = plans.KINDS["schedule"]
    assert kind.check is schedule.check and kind.summarize is schedule.summarize
    assert act.RUNNERS["schedule"] is schedule.run_schedule


async def test_a_stored_plan_round_trips_and_its_check_refuses_a_disagreement(box, plan_store):
    env = await plan(box, plan_store)
    stored = json.loads(plan_store._entries[env["plan_id"]].blob)
    plans.validate_plan(stored)
    for tamper in (
        lambda p: p["items"][0].__setitem__("notify", ["sam@example.com"]),
        lambda p: p["items"][0]["fields"].__setitem__("online", True),
        lambda p: p["items"][0].__setitem__("marker", plans.plan_marker(plans.new_plan_id(), 0)),
        lambda p: p["items"][0]["fields"]["end"].update(p["items"][0]["fields"]["start"]),
    ):
        bad = json.loads(json.dumps(stored))
        tamper(bad)
        with pytest.raises((ValueError, KeyError)):
            schedule.check(bad)
