"""Which of the user's calendars an event is on (``calendar_resolver.event_calendars``).

Outlook.com answers `/me/events/{id}/calendar` with the default calendar for every event, so
only a calendar's own view says what is on it. Each case runs over both readers: the SDK's,
for the classic tools, and ``IntentGraph``, for the intent tools. The fake is
``MeetingBox``; what Outlook.com does is ``test_live_query_shape``'s and
``test_live_intent_change_meeting_own``'s to show.
"""

from __future__ import annotations

import re
from datetime import datetime, timedelta

import pytest

from outlook_mcp.calendar_resolver import (
    EVENT_PLACE_SELECT,
    _SdkReads,
    event_calendar_belongs_to_someone_else,
    event_calendars,
    still_on,
)
from outlook_mcp.intents import ids, transport
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.ids import IdFamily
from tests.intent_fakes import GRAPH, error, page
from tests.intent_schedule_fakes import KIDS, PRIMARY, SHARED, MeetingBox, calendar, utc

ONE = "AAMkEvent001"
WORK = "AAMkCalWork"
NOT_YOURS = (False, None)
VIEW = "/me/calendarView"
KIDS_VIEW = f"/me/calendars/{KIDS}/calendarView"


@pytest.fixture
def box(monkeypatch):
    mailbox = MeetingBox()
    mailbox.graph = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", mailbox.graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    # Other things at the same time, on the default calendar and another: never a match.
    mailbox.event(501, subject="Elsewhere")
    mailbox.event(502, subject="Elsewhere too", cal=KIDS)
    return mailbox


@pytest.fixture(params=["sdk", "intent"])
async def reads(request, box):
    client = box.graph.graph_client()
    if request.param == "sdk":
        yield _SdkReads(client.sdk_client)
        return
    async with transport.IntentGraph(client.credential, RequestBudget(250)) as graph:
        yield graph


def fail(box, path, status):
    box.graph.on(re.escape(path), lambda seen, match: error(status, "ErrorFake"))


def paths(box):
    return [s.path for s in box.graph.operations]


async def where(box, reads, *events):
    """Where ``events`` are (``ONE`` alone when none is named), as just read; what the box
    saw is then the lookup's own reads."""
    read = await reads.get_many([(f"/me/events/{e}", {}) for e in events or (ONE,)])
    box.graph.seen.clear()
    found = await event_calendars(reads, read)
    return found if events else found[0]


# ── Whose it is ───────────────────────────────────────────────────────────


async def test_the_default_calendar_takes_one_read(box, reads):
    box.event(1)
    assert await where(box, reads) == (True, None)
    assert paths(box) == [VIEW]


async def test_another_calendar_of_the_users_is_found_by_its_own_view(box, reads):
    box.event(1, cal=KIDS)
    assert await where(box, reads) == (True, KIDS)
    assert paths(box) == [VIEW, "/me/calendars", KIDS_VIEW]


async def test_someone_elses_calendar_is_never_the_users(box, reads):
    """And never read: only the user's own calendars are looked in."""
    box.event(1, cal=SHARED)
    assert await where(box, reads) == NOT_YOURS
    assert paths(box) == [VIEW, "/me/calendars", KIDS_VIEW]


async def test_an_event_no_calendar_lists_is_someone_elses(box, reads):
    box.event(1)
    (event,) = await reads.get_many([(f"/me/events/{ONE}", {})])
    del box.events[ONE]
    assert await event_calendars(reads, [event]) == [NOT_YOURS]


async def test_a_copy_with_the_same_ical_uid_is_not_the_event(box, reads):
    """Someone else's copy of a meeting has the same one as the user's."""
    box.event(1, cal=SHARED)["iCalUId"] = "040000008200E00074C5B7101A82E008"
    box.event(2)["iCalUId"] = "040000008200E00074C5B7101A82E008"
    assert await where(box, reads) == NOT_YOURS


async def test_ids_are_compared_exactly(box, reads):
    """The other id family, or another case: not the same event."""
    box.event(1, cal=SHARED)
    box.event(2)["id"] = ONE.lower()
    assert await where(box, reads) == NOT_YOURS


@pytest.mark.parametrize(
    ("cal", "owner"),
    [(KIDS, None), (KIDS, {"name": "Me"}), (PRIMARY, None), (PRIMARY, {"address": ""})],
)
async def test_an_owner_that_cannot_be_compared_is_someone_else(box, reads, cal, owner):
    box.event(1, cal=KIDS)
    box.calendars[cal]["owner"] = owner
    assert await where(box, reads) == NOT_YOURS


async def test_two_owners_nobody_names_are_not_the_same_one(box, reads):
    box.event(1, cal=KIDS)
    for cal in (PRIMARY, KIDS):
        box.calendars[cal]["owner"] = {"name": "Me"}
    assert await where(box, reads) == NOT_YOURS


async def test_two_default_calendars_leave_no_other_one_the_users(box, reads):
    """Not seen from Outlook.com. If someone else's default calendar were listed ahead of the
    user's, their other calendars must not become the user's."""
    boss = {"name": "Boss", "address": "boss@example.com"}
    box.calendars[SHARED].update(isDefaultCalendar=True, owner=boss)
    box.calendars[KIDS]["owner"] = boss
    mine = box.calendars.pop(PRIMARY)
    box.calendars[PRIMARY] = mine  # listed last
    box.event(1, cal=KIDS)
    assert await where(box, reads) == NOT_YOURS


async def test_several_events_are_told_apart_with_one_listing(box, reads):
    box.calendars[WORK] = calendar(WORK, "Work")
    places = [SHARED, WORK, PRIMARY, KIDS]
    for n, cal in enumerate(places, start=1):
        box.event(n, cal=cal, start=n * 5_000)
    found = await where(box, reads, *(f"AAMkEvent{n:03d}" for n in range(1, 5)))
    assert found == [NOT_YOURS, (True, WORK), (True, None), (True, KIDS)]
    assert paths(box).count("/me/calendars") == 1
    assert len(paths(box)) == 4 + 1 + 3 * 2  # the default's views, then 3 events on 2 calendars


# ── What can't be read ────────────────────────────────────────────────────


@pytest.mark.parametrize("status", [403, 404])
@pytest.mark.parametrize("path", [VIEW, "/me/calendars", KIDS_VIEW])
async def test_what_graph_will_not_say_is_someone_elses(box, reads, path, status):
    box.event(1, cal=PRIMARY if path == VIEW else KIDS)
    fail(box, path, status)
    assert await where(box, reads) == NOT_YOURS


@pytest.mark.parametrize("status", [400, 401])
@pytest.mark.parametrize("path", [VIEW, "/me/calendars", KIDS_VIEW])
async def test_any_other_failure_is_raised(box, reads, path, status):
    box.event(1, cal=SHARED)
    fail(box, path, status)
    with pytest.raises(Exception, match="refused") as raised:
        await where(box, reads)
    told = raised.value
    assert status in (
        getattr(told, "status_code", None),
        getattr(told, "response_status_code", None),
    )


async def test_the_calendar_that_lists_it_outweighs_one_that_failed(box, reads):
    box.calendars = {WORK: calendar(WORK, "Work"), **box.calendars}
    box.event(1, cal=KIDS)
    fail(box, f"/me/calendars/{WORK}/calendarView", 400)
    assert await where(box, reads) == (True, KIDS)
    box.onto(box.events[ONE], SHARED)
    with pytest.raises(Exception, match="refused"):
        await where(box, reads)


@pytest.mark.parametrize("start", [None, {}, {"dateTime": None}, {"dateTime": "soon"}])
async def test_an_event_without_a_start_is_not_looked_for(box, reads, start):
    assert await event_calendars(reads, [{"id": ONE, "start": start}]) == [NOT_YOURS]
    assert await event_calendars(reads, [{"start": {"dateTime": utc(120)}}]) == [NOT_YOURS]
    assert paths(box) == []


# ── When it is ────────────────────────────────────────────────────────────


@pytest.mark.parametrize("midnight", [-14, 0, 8, 12])
@pytest.mark.parametrize("cal", [PRIMARY, KIDS])
async def test_an_all_day_event_is_found_wherever_its_day_starts(box, reads, cal, midnight):
    row = box.event(1, cal=cal)
    row["isAllDay"] = True
    row["start"]["dateTime"] = "2026-12-05T00:00:00.0000000"
    row["end"]["dateTime"] = "2026-12-06T00:00:00.0000000"
    box.midnight = midnight
    assert await where(box, reads) == (True, None if cal == PRIMARY else cal)


@pytest.mark.parametrize("minutes", [60, 7 * 24 * 60], ids=["an-hour", "a-week"])
async def test_an_event_past_midnight_is_found(box, reads, minutes):
    row = box.event(1, cal=KIDS, minutes=minutes)
    row["start"]["dateTime"] = "2026-12-04T23:59:59.9999999"
    row["end"]["dateTime"] = "2026-12-05T00:30:00.0000000"
    assert await where(box, reads) == (True, KIDS)


# ── More than a page ──────────────────────────────────────────────────────


@pytest.mark.parametrize("cal", [PRIMARY, KIDS])
async def test_an_event_on_the_next_page_is_found(box, reads, cal):
    for n in range(10, 160):
        box.event(n, cal=cal)
    box.event(1, cal=cal, start=121)
    assert await where(box, reads) == (True, None if cal == PRIMARY else cal)
    assert sum("$skip" in s.params for s in box.graph.operations) == 1


@pytest.mark.parametrize(("status", "told"), [(403, True), (400, False)])
async def test_a_next_page_that_fails_leaves_it_unsure(box, reads, status, told):
    box.event(1, cal=SHARED)
    link = f"{GRAPH}{VIEW}?$skip=100"
    box.graph.on(
        VIEW,
        lambda s, m: error(status, "ErrorFake") if "$skip" in s.params else page([], link),
    )
    if told:
        assert await where(box, reads) == NOT_YOURS
    else:
        with pytest.raises(Exception, match="refused"):
            await where(box, reads)


async def test_a_calendar_on_the_listings_next_page_is_looked_in(box, reads):
    box.event(1, cal=KIDS)
    first, rest = [box.calendars[PRIMARY]], [box.calendars[KIDS]]
    link = f"{GRAPH}/me/calendars?$skip=1"
    box.graph.on(
        "/me/calendars", lambda s, m: page(rest) if "$skip" in s.params else page(first, link)
    )
    assert await where(box, reads) == (True, KIDS)


# ── A series ──────────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("cal", "found"), [(PRIMARY, (True, None)), (KIDS, (True, KIDS)), (SHARED, NOT_YOURS)]
)
async def test_a_series_and_its_occurrences_are_on_one_calendar(box, reads, cal, found):
    """A view never lists the series itself, only its occurrences."""
    box.series(1, cal=cal)
    occurrence, later = "AAMkEvent002", "AAMkEvent004"
    assert await where(box, reads, ONE, occurrence, later) == [found] * 3


async def test_a_series_is_found_once_its_first_occurrence_is_deleted(box, reads):
    box.series(1, cal=KIDS)
    del box.events["AAMkEvent002"]
    assert await where(box, reads) == (True, KIDS)


async def test_a_series_occurrence_is_asked_for_within_graphs_limit(box, reads):
    """Graph refuses a window of more than 1,825 days."""
    box.series(1)
    await where(box, reads)
    (asked,) = [s.params for s in box.graph.operations if s.path.endswith("/instances")]
    # Python 3.10's fromisoformat doesn't take a "Z".
    start, end = (
        datetime.fromisoformat(asked[k].removesuffix("Z")) for k in ("startDateTime", "endDateTime")
    )
    assert timedelta(days=1_700) < end - start <= timedelta(days=1_825)
    assert asked["$top"] == "1"


async def test_a_series_is_found_by_its_masters_id_too(box, reads):
    """Whether `/instances` and a view give an occurrence the same id isn't measured."""
    box.series(1, cal=KIDS)
    first = dict(box.events["AAMkEvent002"], id="AAMkAnotherIdForIt")
    box.graph.on(r"/me/events/([^/]+)/instances", lambda s, m: page([first]))
    assert await where(box, reads) == (True, KIDS)


@pytest.mark.parametrize(
    "answer",
    [page([]), page([{"id": "AAMkEvent002"}]), page([{"start": {"dateTime": utc(120)}}])]
    + [error(status, "ErrorFake") for status in (403, 404)],
    ids=["none-left", "no-start", "no-id", "403", "404"],
)
async def test_a_series_without_an_occurrence_to_look_for_is_someone_elses(box, reads, answer):
    box.series(1)
    box.graph.on(r"/me/events/([^/]+)/instances", lambda s, m: answer)
    assert await where(box, reads) == NOT_YOURS


async def test_a_series_whose_occurrences_fail_to_read_is_raised(box, reads):
    box.series(1)
    fail(box, f"/me/events/{ONE}/instances", 400)
    with pytest.raises(Exception, match="refused"):
        await where(box, reads)


# ── Still there, at carry-out ─────────────────────────────────────────────


@pytest.mark.parametrize("series", [False, True], ids=["event", "series"])
@pytest.mark.parametrize("cal", [PRIMARY, KIDS])
async def test_still_on_looks_only_where_the_plan_found_it(box, reads, cal, series):
    row = box.series(1, cal=cal) if series else box.event(1, cal=cal)
    placed = (box._shown(row), None if cal == PRIMARY else cal)
    assert await still_on(reads, [placed]) == [True]
    views = [VIEW] if cal == PRIMARY else ["/me/calendars", KIDS_VIEW]
    assert paths(box) == [f"/me/events/{ONE}/instances"] * series + views
    box.onto(row, KIDS if cal == PRIMARY else PRIMARY)  # still the user's, but moved
    assert await still_on(reads, [placed]) == [False]


async def test_still_on_is_no_once_the_calendar_changed_hands(box, reads):
    row = box.event(1, cal=KIDS)
    box.calendars[KIDS]["owner"] = {"name": "Boss", "address": "boss@example.com"}
    assert await still_on(reads, [(box._shown(row), KIDS)]) == [False]


async def test_still_on_never_reads_someone_elses_calendar(box, reads):
    """The answer is no whatever its view says, so a failure there can't get in the way."""
    row = box._shown(box.event(1, cal=SHARED))
    fail(box, f"/me/calendars/{SHARED}/calendarView", 400)
    assert await still_on(reads, [(row, SHARED)]) == [False]
    assert paths(box) == ["/me/calendars"]


@pytest.mark.parametrize("path", [KIDS_VIEW, "/me/calendars"])
async def test_still_on_is_no_when_graph_will_not_say(box, reads, path):
    row = box._shown(box.event(1, cal=KIDS))
    fail(box, path, 403)
    assert await still_on(reads, [(row, KIDS)]) == [False]
    fail(box, path, 400)
    with pytest.raises(Exception, match="refused"):
        await still_on(reads, [(row, KIDS)])


async def test_still_on_answers_each_event_in_order(box, reads):
    rows = [box._shown(box.event(n, cal=c)) for n, c in ((1, KIDS), (2, PRIMARY), (3, SHARED))]
    placed = list(zip(rows, [KIDS, None, SHARED], strict=True))
    assert await still_on(reads, placed) == [True, True, False]
    assert await still_on(reads, []) == []


# ── The classic tools' question ───────────────────────────────────────────


@pytest.mark.parametrize(("cal", "theirs"), [(PRIMARY, False), (KIDS, False), (SHARED, True)])
async def test_the_classic_lookup_reads_the_event_then_looks_for_it(box, cal, theirs):
    box.event(1, cal=cal)
    client = box.graph.graph_client().sdk_client
    assert await event_calendar_belongs_to_someone_else(client, ONE) is theirs
    event, view = box.graph.operations[:2]
    assert (event.path, event.params) == (f"/me/events/{ONE}", {"$select": EVENT_PLACE_SELECT})
    assert (view.path, view.params["$top"]) == (VIEW, "100")


async def test_ids_are_escaped_on_the_way(box):
    """An id can hold a slash."""
    odd, odd_calendar, raw, handle = "AAMk/event==", "AAMk/cal==", [], box.graph.handle

    async def noting(request):
        raw.append(request.url.raw_path.decode().partition("?")[0])
        return await handle(request)

    box.graph.handle = noting
    box.calendars = {
        PRIMARY: box.calendars[PRIMARY],
        odd_calendar: calendar(odd_calendar, "Odd"),
    }
    box.graph.on(f"/me/events/{odd}", lambda s, m: {"id": odd, "start": {"dateTime": utc(0)}})
    box.graph.on(f"/me/calendars/{odd_calendar}/calendarView", lambda s, m: page([{"id": odd}]))
    client = box.graph.graph_client().sdk_client
    assert await event_calendar_belongs_to_someone_else(client, odd) is False
    assert raw[0] == "/v1.0/me/events/AAMk%2Fevent%3D%3D"
    assert raw[-1] == "/v1.0/me/calendars/AAMk%2Fcal%3D%3D/calendarView"
