"""Write-tier live guards for recurring events (#41).

Why this tier exists: the mock suite asserts what we *build*. It cannot see
Graph reject what we built. A `PatternedRecurrence` that is perfectly
well-formed to the SDK still returns ErrorInvalidRecurrenceRange if the range
disagrees with the series master's start — exactly the failure mode this fix
had to get right — and 609 green mock tests would not notice.

Read `tests/conftest.py` before adding anything here: no attendees, no
unbounded ranges, calendar only, and everything created is deleted in a
`finally`.

    scripts/live-tests.sh live_write   (RELEASING.md 1d)
"""

from __future__ import annotations

import uuid
from contextlib import asynccontextmanager
from datetime import date, datetime, timedelta
from datetime import time as dt_time
from datetime import timezone as dt_timezone
from pathlib import Path
from zoneinfo import ZoneInfo

import pytest

from outlook_mcp.tools._recurrence import maybe_zone
from outlook_mcp.tools.calendar_attachments import attach_to_event, remove_event_attachment
from outlook_mcp.tools.calendar_read import find_events_by_key, get_event, list_events
from outlook_mcp.tools.calendar_write import create_event, delete_event, update_event
from tests.conftest import LIVE_WRITE_SUBJECT

pytestmark = [pytest.mark.live_write, pytest.mark.asyncio]


def _anchor_monday() -> date:
    """A Monday about a month out — far enough not to clutter the working week."""
    d = date.today() + timedelta(days=30)
    return d + timedelta(days=(0 - d.weekday()) % 7)


@asynccontextmanager
async def _temporary_event(
    client, config, subject_suffix: str = "", with_result: bool = False, **kwargs
):
    """Create an event, hand back its id, and always delete it.

    ``subject_suffix`` narrows the marker for a test that has to find its own
    event again in a calendar listing; the shared prefix still makes anything a
    crash leaks greppable in the UI. ``with_result`` hands back
    ``(id, create_event's result)`` for a test that reads what create reported.

    ``create_event`` can fail after its POST succeeded: a refused corrective
    PATCH raises with the event already on the calendar (#264 review). So the id
    of each event a write inside it answers with is recorded as it arrives, and
    those are deleted before the failure is passed on.
    """
    from outlook_mcp.tools import calendar_write

    posted: list[str] = []
    write = calendar_write.call_without_replay

    async def recording(call, **kwargs):
        response = await write(call, **kwargs)
        if isinstance(getattr(response, "id", None), str):
            posted.append(response.id)
        return response

    with pytest.MonkeyPatch.context() as patch:
        patch.setattr(calendar_write, "call_without_replay", recording)
        try:
            created = await create_event(
                client.sdk_client,
                subject=LIVE_WRITE_SUBJECT + subject_suffix,
                config=config,
                **kwargs,
            )
        except BaseException:
            for leaked in dict.fromkeys(posted):
                await delete_event(client.sdk_client, leaked, config=config)
            raise
    event_id = created["event_id"]
    try:
        yield (event_id, created) if with_result else event_id
    finally:
        await delete_event(client.sdk_client, event_id, config=config)


class TestRecurringSeriesAreAccepted:
    async def test_dict_recurrence_creates_a_series_master(
        self, real_graph_client, live_write_config
    ):
        """#41's payload shape, bounded: Graph stores a real series, not an occurrence."""
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T09:00:00Z",
            end=f"{monday.isoformat()}T09:30:00Z",
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 2},
            },
        ) as event_id:
            detail = await get_event(real_graph_client.sdk_client, event_id)
            # The bug: this came back "singleInstance" with recurrence None.
            assert detail["type"] == "seriesMaster"
            assert detail["recurrence"] is not None
            assert detail["recurrence"]["pattern"]["type"] == "weekly"
            assert detail["recurrence"]["pattern"]["daysOfWeek"] == ["monday"]
            assert detail["recurrence"]["range"]["type"] == "numbered"
            assert detail["recurrence"]["range"]["numberOfOccurrences"] == 2

    async def test_start_date_is_defaulted_to_something_graph_accepts(
        self, real_graph_client, live_write_config
    ):
        """We omit range.startDate and fill it in ourselves; prove Graph agrees."""
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T11:00:00Z",
            end=f"{monday.isoformat()}T11:30:00Z",
            recurrence={
                "pattern": {"type": "daily", "interval": 1},
                "range": {"type": "numbered", "numberOfOccurrences": 2},
            },
        ) as event_id:
            detail = await get_event(real_graph_client.sdk_client, event_id)
            assert detail["type"] == "seriesMaster"
            assert detail["recurrence"]["range"]["startDate"] == monday.isoformat()

    async def test_shorthand_creates_a_series(self, real_graph_client, live_write_config):
        """The documented "weekly" shorthand — silently a no-op before this fix.

        Shorthands expand to an open-ended range, which this tier bans, so the
        pattern is checked here and the range is deliberately overridden to a
        bounded one by passing the expanded object instead. This asserts the
        expansion Graph accepts, not the noEnd range.
        """
        monday = _anchor_monday()
        from outlook_mcp.tools._recurrence import build_event_recurrence, serialize_recurrence

        expanded = serialize_recurrence(
            build_event_recurrence("weekly", start=f"{monday.isoformat()}T13:00:00Z")
        )
        expanded["range"] = {"type": "numbered", "numberOfOccurrences": 2}

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T13:00:00Z",
            end=f"{monday.isoformat()}T13:30:00Z",
            recurrence=expanded,
        ) as event_id:
            detail = await get_event(real_graph_client.sdk_client, event_id)
            assert detail["type"] == "seriesMaster"
            assert detail["recurrence"]["pattern"]["daysOfWeek"] == ["monday"]


class TestNonRecurringIsUnchanged:
    async def test_plain_event_is_a_single_instance(self, real_graph_client, live_write_config):
        """Control: `type` discriminates, so the assertions above mean something."""
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T15:00:00Z",
            end=f"{monday.isoformat()}T15:30:00Z",
        ) as event_id:
            detail = await get_event(real_graph_client.sdk_client, event_id)
            assert detail["type"] == "singleInstance"
            assert detail["recurrence"] is None


class TestGraphRejectsAMismatchedRange:
    async def test_conflicting_start_date_never_reaches_graph(
        self, real_graph_client, live_write_config
    ):
        """We reject this locally; the point is that the local rule matches Graph's."""
        monday = _anchor_monday()

        with pytest.raises(ValueError, match="startDate"):
            await create_event(
                real_graph_client.sdk_client,
                subject=LIVE_WRITE_SUBJECT,
                start=f"{monday.isoformat()}T17:00:00Z",
                end=f"{monday.isoformat()}T17:30:00Z",
                recurrence={
                    "pattern": {"type": "daily", "interval": 1},
                    "range": {
                        "type": "numbered",
                        "numberOfOccurrences": 2,
                        "startDate": (monday + timedelta(days=3)).isoformat(),
                    },
                },
                config=live_write_config,
            )


class TestUpdatingIntoASeries:
    async def test_update_converts_a_single_event_into_a_series(
        self, real_graph_client, live_write_config
    ):
        """The #41 follow-on: there was no path to add recurrence to an existing event."""
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T19:00:00Z",
            end=f"{monday.isoformat()}T19:30:00Z",
        ) as event_id:
            before = await get_event(real_graph_client.sdk_client, event_id)
            assert before["type"] == "singleInstance"

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                recurrence={
                    "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                    "range": {"type": "numbered", "numberOfOccurrences": 2},
                },
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["type"] == "seriesMaster"
            assert after["recurrence"]["pattern"]["daysOfWeek"] == ["monday"]
            # The anchor was read off the event itself — no `start` was passed.
            assert after["recurrence"]["range"]["startDate"] == monday.isoformat()


class TestPatchingEventFlags:
    """`attendees` is deliberately NOT exercised here.

    Patching it makes Outlook email invitations to everyone on the list and
    cancellations to anyone dropped. The no-attendees rule for this tier
    (see tests/conftest.py) exists precisely for that, and it outranks the
    coverage. The attendee path is unit-tested against the built payload; its
    Graph behavior is documented in the tool docstring, not asserted here.

    `is_online` is honoured on some personal accounts and ignored on others
    (#70), so its tests assert that what Graph reports agrees with itself rather
    than which way it went — see `TestOnlineMeetingsArePerAccount`.
    """

    async def test_update_can_make_a_midnight_event_all_day(
        self, real_graph_client, live_write_config
    ):
        """Graph needs the bounds resent with isAllDay; this proves the rule we enforce.

        The day and anchor assertions were added when anchoring arrived. This
        test ran green throughout, including while a `00:00Z` bound was being
        labelled with a non-UTC zone — 17:00 the previous day — because
        asserting only the flag cannot see where the event landed. Graph
        coerces an all-day event to a UTC anchor whatever it is sent, so the
        flag survived a payload that was wrong about the date.
        """
        monday = _anchor_monday()
        tuesday = monday + timedelta(days=1)

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T00:00:00Z",
            end=f"{tuesday.isoformat()}T00:00:00Z",
        ) as event_id:
            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{monday.isoformat()}T00:00:00Z",
                end=f"{tuesday.isoformat()}T00:00:00Z",
                is_all_day=True,
                config=live_write_config,
            )

            detail = await get_event(real_graph_client.sdk_client, event_id)
            assert detail["is_all_day"] is True
            assert detail["original_start_time_zone"] == "UTC"
            assert detail["start"].startswith(f"{monday.isoformat()}T00:00:00"), (
                "the all-day bound moved off midnight on the day that was asked for"
            )

    async def test_subject_edit_leaves_other_fields_alone(
        self, real_graph_client, live_write_config
    ):
        """A partial patch must not blank what it didn't mention."""
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T22:00:00Z",
            end=f"{monday.isoformat()}T22:30:00Z",
            location="Room 101",
        ) as event_id:
            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                subject=f"{LIVE_WRITE_SUBJECT} (renamed)",
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["location"] == "Room 101"
            assert after["is_all_day"] is False


def _online_state(detail: dict, how: str) -> tuple[bool, bool]:
    """``(is_online, has a join link)`` off ``outlook_get_event``, printed.

    The print is the record of which way this account went, so run with
    ``-rP`` to see it. Booleans only: a join link is a live meeting.
    """
    state = (detail["is_online"], bool(detail["online_meeting_url"]))
    print(f"#70 {how}: is_online={state[0]}, join link present={state[1]}")
    return state


class TestOnlineMeetingsArePerAccount:
    """`isOnlineMeeting` is honoured on some personal mailboxes and ignored on
    others (#70): two contributors' mailboxes mint a real meeting, the
    maintainer's has read back `False` since 1.16.0. A staged rollout is the
    likeliest explanation, so no test here may assert a direction.

    They assert **agreement** instead: the flag and the join link describe one
    meeting or none, and the tool's own result says what the read-back says.
    Agreement cannot tell "Graph ignored it" from "the formatter reads
    nothing" — that is pinned offline by
    `test_get_event_reads_an_online_meeting_flag_and_link_together` — which is
    why each test also prints which way it went.

    ``consumer_mailbox_only`` is load-bearing: these are claims about personal
    accounts. Before it existed the predecessor of these tests failed on two
    contributor PRs run against work accounts, where Graph always honours it.
    """

    async def test_online_meeting_flag_and_join_url_agree_on_personal_accounts(
        self, real_graph_client, live_write_config, consumer_mailbox_only
    ):
        """Replaces the test that asserted Graph *ignores* `is_online` — it
        failed, correctly, when Microsoft started honouring it on some accounts.
        If this one fails, Graph reported an online meeting without a link, a
        link without the flag, or a create result the event does not match."""
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            with_result=True,
            start=f"{monday.isoformat()}T23:00:00Z",
            end=f"{monday.isoformat()}T23:30:00Z",
            is_online=True,
        ) as (event_id, created):
            detail = await get_event(real_graph_client.sdk_client, event_id)
            is_online, has_link = _online_state(detail, "create")

            assert is_online is has_link, "the flag and the join link disagree"
            if "is_online" in created:
                assert created["is_online"] is is_online, (
                    "create reported a different is_online from the event it made"
                )
            else:
                print("#70 create: Graph's reply carried no isOnlineMeeting")

    async def test_update_can_add_an_online_meeting_and_says_whether_it_did(
        self, real_graph_client, live_write_config, consumer_mailbox_only
    ):
        """Turning one on later; the same agreement, through PATCH (#70)."""
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T22:00:00Z",
            end=f"{monday.isoformat()}T22:30:00Z",
        ) as event_id:
            updated = await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                is_online=True,
                config=live_write_config,
            )
            detail = await get_event(real_graph_client.sdk_client, event_id)
            is_online, has_link = _online_state(detail, "update")

            assert is_online is has_link, "the flag and the join link disagree"
            if "is_online" in updated:
                assert updated["is_online"] is is_online, (
                    "update reported a different is_online from the event it left"
                )
            else:
                print("#70 update: Graph's reply carried no isOnlineMeeting")

    async def test_patching_online_off_keeps_the_meeting(
        self, real_graph_client, live_write_config, consumer_mailbox_only
    ):
        """The premise behind `update_event` refusing `is_online=False`.

        Graph accepts `isOnlineMeeting: false` on a PATCH and keeps the meeting
        (probed 2026-11-09, still there 90 seconds later). The tool refuses the
        argument, so this sends it through the SDK directly. **If this fails,
        Graph has started removing online meetings on PATCH, and the refusal is
        now refusing something that works — lift it.**
        """
        from msgraph.generated.models.event import Event

        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T21:00:00Z",
            end=f"{monday.isoformat()}T21:30:00Z",
            is_online=True,
        ) as event_id:
            before = await get_event(real_graph_client.sdk_client, event_id)
            if _online_state(before, "before PATCH false") != (True, True):
                pytest.skip(
                    "this mailbox did not create an online meeting, so there is "
                    "nothing for PATCH false to remove (#70: per account)"
                )

            patch = Event()
            patch.is_online_meeting = False
            builder = real_graph_client.sdk_client.me.events.by_event_id(event_id)
            await builder.patch(patch)

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert _online_state(after, "after PATCH false") == (True, True), (
                "Graph removed the online meeting: update_event's refusal of "
                "is_online=False can be lifted (#70)"
            )


class TestRemovingRecurrence:
    async def test_remove_recurrence_turns_a_series_back_into_one_event(
        self, real_graph_client, live_write_config
    ):
        """Ending a series without deleting it — previously impossible through this server.

        This is the assertion mocks cannot make: the SDK omits a field set to
        None, so the payload that actually reaches Graph is the whole question.
        """
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T16:00:00Z",
            end=f"{monday.isoformat()}T16:30:00Z",
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 3},
            },
        ) as event_id:
            assert (await get_event(real_graph_client.sdk_client, event_id))[
                "type"
            ] == "seriesMaster"

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                remove_recurrence=True,
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["type"] == "singleInstance"
            assert after["recurrence"] is None
            # The first occurrence's time survives the conversion.
            assert "16:00:00" in after["start"]


# ── Time zone anchoring ──────────────────────────────────────────────────
#
# A zone name is server-side behaviour end to end: Graph decides what a series
# means, and the mock suite can only assert the string we put in `timeZone`.
# It was the literal "UTC" for every event this tool ever created, which is
# self-consistent, well-formed, accepted, and wrong — the series drifts an hour
# the week daylight saving ends and reports `status: created` throughout.

_DST_ZONE = "America/Los_Angeles"
# A second real zone, three hours from the first, for the split-anchor case.
_EAST = "America/New_York"


def _next_dst_transition(zone_name: str) -> date | None:
    """The next date ``zone_name``'s UTC offset changes, searched from a week out.

    Computed rather than hardcoded: a fixed 2026-11-01 would quietly stop
    testing anything the moment it fell into the past, which is the shape of
    live test that reads as covered and proves nothing.
    """
    zone = ZoneInfo(zone_name)

    def offset_on(day: date):
        return datetime.combine(day, dt_time(12, 0), tzinfo=zone).utcoffset()

    cursor = date.today() + timedelta(days=7)
    previous = offset_on(cursor)
    for _ in range(400):
        cursor += timedelta(days=1)
        current = offset_on(cursor)
        if current != previous:
            return cursor
        previous = current
    return None


def _utc_date_time(summary_time: str) -> str:
    """The ``YYYY-MM-DDTHH:MM:SS`` of a start or end, which Graph returns in UTC.

    The date as well as the time, unlike ``_utc_instant``: a move of a whole
    day keeps the time of day.
    """
    date_time, _, zone = summary_time.partition(" (")
    assert zone.rstrip(")") == "UTC", f"stopped returning UTC: {summary_time}"
    return date_time[:19]


def _spy_on_read_backs(monkeypatch) -> list[list]:
    """Record what the check reads back from Graph, one list per GET (#262 review, S2).

    The check fails open: a read that fails or cannot be parsed means no
    correction and no `note`, so `"note" not in result` also passes when the
    check never ran. It shipped that way once: it read the write's reply, which
    Graph gives in the event's own zone whatever `Prefer` asks (live,
    2026-11-25), and never parsed a time. Each GET of the event's times adds a
    list of `(end, the UTC moment parsed)`; `None` there means the GET failed or
    its answer was not understood.
    """
    from outlook_mcp.tools import calendar_write

    reads: list[list] = []
    get, parse = calendar_write._times_in_utc, calendar_write._read_back_instant

    async def spied_get(target):
        reads.append([])
        return await get(target)

    def spied_parse(event, which):
        got = parse(event, which)
        reads[-1].append((which, got))
        return got

    monkeypatch.setattr(calendar_write, "_times_in_utc", spied_get)
    monkeypatch.setattr(calendar_write, "_read_back_instant", spied_parse)
    return reads


def _utc(day: date, hour: int, minute: int = 0) -> datetime:
    return datetime.combine(day, dt_time(hour, minute), tzinfo=dt_timezone.utc)


def _utc_instant(summary_start: str) -> str:
    """The ``HH:MM:SS`` of a listing's start, which Graph returns in UTC.

    The UTC instant is the only thing that pins this. Comparing local wall
    clocks cannot: PEP 495 has intra-zone comparison ignore ``fold``, so two
    moments an hour apart in UTC can compare equal in their own zone.
    """
    date_time, _, zone = summary_start.partition(" (")
    assert zone.rstrip(")") == "UTC", f"listing stopped returning UTC: {summary_start}"
    return date_time[11:19]


class TestTimeZoneAnchoring:
    async def test_the_transition_dates_really_do_straddle_a_dst_change(self):
        """Guard the premise, so the real assertion cannot quietly stop proving it.

        If tzdata ever drops daylight saving for this zone — a live proposal in
        more than one jurisdiction — the occurrences below stay an hour apart
        in UTC for a reason that has nothing to do with our anchoring, and the
        test passes while testing nothing.
        """
        transition = _next_dst_transition(_DST_ZONE)
        if transition is None:
            pytest.skip(
                f"{_DST_ZONE} has no UTC offset change in the next 400 days — this "
                f"zone no longer observes daylight saving, so nothing here can "
                f"distinguish a zone anchor from a UTC one"
            )

        zone = ZoneInfo(_DST_ZONE)
        before = datetime.combine(transition - timedelta(days=3), dt_time(9, 0), tzinfo=zone)
        after = datetime.combine(transition + timedelta(days=4), dt_time(9, 0), tzinfo=zone)
        assert before.utcoffset() != after.utcoffset()

    async def test_a_series_holds_its_local_hour_across_a_dst_change(
        self, real_graph_client, live_write_config
    ):
        """The bug, stated as an assertion: 09:00 stays 09:00 in the named zone.

        Anchored in UTC — what this tool sent unconditionally before the fix —
        both occurrences land on the *same* UTC instant, which means the second
        one moved an hour in the only terms the user cares about. Anchored in
        the zone, the UTC instants differ by exactly the offset change and the
        local hour holds.

        Note what is asserted: UTC instants, not local wall clocks. Comparing
        the latter would pass either way.
        """
        transition = _next_dst_transition(_DST_ZONE)
        if transition is None:
            pytest.skip(f"{_DST_ZONE} no longer changes its UTC offset; nothing to straddle")

        first = transition - timedelta(days=3)
        second = first + timedelta(days=7)
        assert second > transition, "the second occurrence must land after the change"

        suffix = " tz-anchor"
        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=suffix,
            # Deliberately zone-less: the zone argument is what gives it meaning.
            start=f"{first.isoformat()}T09:00:00",
            end=f"{first.isoformat()}T09:30:00",
            timezone=_DST_ZONE,
            recurrence={
                "pattern": {"type": "daily", "interval": 7},
                "range": {"type": "numbered", "numberOfOccurrences": 2},
            },
        ):
            listing = await list_events(
                real_graph_client.sdk_client,
                after=f"{(first - timedelta(days=1)).isoformat()}T00:00:00Z",
                before=f"{(second + timedelta(days=1)).isoformat()}T00:00:00Z",
                count=100,
                timezone="UTC",
            )

        ours = [e for e in listing["events"] if e["subject"] == LIVE_WRITE_SUBJECT + suffix]
        assert len(ours) == 2, (
            f"expected 2 expanded occurrences, found {len(ours)} in a window of "
            f"{listing['count']} events — cannot tell a held anchor from a drifted "
            f"one without both"
        )

        zone = ZoneInfo(_DST_ZONE)
        shift = (
            datetime.combine(second, dt_time(9, 0), tzinfo=zone).utcoffset()
            - datetime.combine(first, dt_time(9, 0), tzinfo=zone).utcoffset()
        )

        starts = [_utc_instant(e["start"]) for e in ours]
        assert starts[0] != starts[1], (
            "both occurrences are at the same UTC instant, so the series is "
            "anchored in UTC and the second one has moved an hour locally — "
            "this is the bug"
        )
        instants = [
            datetime.strptime(f"{day.isoformat()} {clock}", "%Y-%m-%d %H:%M:%S")
            for day, clock in zip((first, second), starts)
        ]
        assert (instants[1] - instants[0]) - timedelta(days=7) == -shift

    async def test_the_anchor_zone_survives_the_round_trip(
        self, real_graph_client, live_write_config
    ):
        """What the user sees: create it in a zone, read it back, it says so."""
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-roundtrip",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_DST_ZONE,
        ) as event_id:
            detail = await get_event(real_graph_client.sdk_client, event_id)

            assert detail["original_start_time_zone"] == _DST_ZONE
            assert detail["original_end_time_zone"] == _DST_ZONE
            # 09:00 in that zone is never 09:00 UTC, so this also proves Graph
            # read the zone-less datetime as wall-clock time in the named zone
            # rather than as UTC.
            assert "T09:00:00" not in detail["start"]

    async def test_a_z_start_keeps_the_zone_of_a_single_event(
        self, real_graph_client, live_write_config, monkeypatch
    ):
        """#236: Graph files a single event sent a `Z` start in UTC, whatever `timeZone` says.

        `create_event` now sends that moment as wall-clock time in the zone, and
        only Graph can say whether it kept the zone. 02:00Z is the previous day
        in Los Angeles, so the full UTC date-time of both ends is asserted: a
        conversion that kept the zone but moved the event a day fails too.
        """
        monday = _anchor_monday()
        reads = _spy_on_read_backs(monkeypatch)

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-z-start",
            with_result=True,
            start=f"{monday.isoformat()}T02:00:00Z",
            end=f"{monday.isoformat()}T03:00:00Z",
            timezone=_DST_ZONE,
        ) as (event_id, created):
            # One GET read both ends back in UTC, at the typed moments (#262
            # review, S2) ...
            assert reads == [[("start", _utc(monday, 2)), ("end", _utc(monday, 3))]], reads
            # ... so no `note` means it agreed, not that it never ran.
            assert "note" not in created, created
            detail = await get_event(real_graph_client.sdk_client, event_id)

            assert detail["original_start_time_zone"] == _DST_ZONE
            assert detail["original_end_time_zone"] == _DST_ZONE
            assert _utc_date_time(detail["start"]) == f"{monday.isoformat()}T02:00:00"
            assert _utc_date_time(detail["end"]) == f"{monday.isoformat()}T03:00:00"

    async def test_moving_a_start_with_a_z_time_keeps_the_zone(
        self, real_graph_client, live_write_config, monkeypatch
    ):
        """#236 on update: a `Z` start patched into a Los Angeles event stays in Los Angeles.

        The new start is an hour before the stored end, which falls on the next
        UTC day, so the patch crosses midnight in UTC but not locally.
        """
        monday = _anchor_monday()
        zone = ZoneInfo(_DST_ZONE)
        local_end = datetime.combine(monday, dt_time(19, 0), tzinfo=zone)
        end_utc = local_end.astimezone(dt_timezone.utc).replace(tzinfo=None)
        new_start = end_utc - timedelta(hours=1)

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-z-move",
            start=f"{monday.isoformat()}T17:00:00",
            end=f"{monday.isoformat()}T19:00:00",
            timezone=_DST_ZONE,
        ) as event_id:
            reads = _spy_on_read_backs(monkeypatch)
            result = await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{new_start.isoformat()}Z",
                config=live_write_config,
            )
            # One GET read the start back in UTC, at the typed moment (#262 review, S2).
            assert reads == [[("start", new_start.replace(tzinfo=dt_timezone.utc))]], reads
            assert "note" not in result, result  # no corrective patch (#262)

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["original_start_time_zone"] == _DST_ZONE
            assert after["original_end_time_zone"] == _DST_ZONE
            assert _utc_date_time(after["start"]) == new_start.isoformat()
            assert _utc_date_time(after["end"]) == end_utc.isoformat()

    async def test_moving_a_windows_zoned_start_with_a_z_time_keeps_the_zone(
        self, real_graph_client, live_write_config, monkeypatch
    ):
        """#236 for an Outlook-style event: Graph names its zone "Pacific Standard Time".

        The `Z` start is converted through the Windows-name table and sent as
        local time beside the zone name Graph gave. Created through raw Graph
        with a Windows name, as in
        `test_a_windows_anchored_evening_series_uses_its_local_day`. The new
        start, 17:00 Pacific, is the next day in UTC.
        """
        import httpx

        day = _anchor_monday() + timedelta(days=2)
        zone = ZoneInfo(_DST_ZONE)
        new_start = (
            datetime.combine(day, dt_time(17, 0), tzinfo=zone)
            .astimezone(dt_timezone.utc)
            .replace(tzinfo=None)
        )
        end_utc = (
            datetime.combine(day, dt_time(19, 0), tzinfo=zone)
            .astimezone(dt_timezone.utc)
            .replace(tzinfo=None)
        )
        token = real_graph_client.credential.get_token("https://graph.microsoft.com/.default").token
        created = httpx.post(
            "https://graph.microsoft.com/v1.0/me/events",
            headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
            json={
                "subject": LIVE_WRITE_SUBJECT + " tz-z-windows",
                "start": {
                    "dateTime": f"{day.isoformat()}T18:00:00",
                    "timeZone": "Pacific Standard Time",
                },
                "end": {
                    "dateTime": f"{day.isoformat()}T19:00:00",
                    "timeZone": "Pacific Standard Time",
                },
            },
            timeout=30,
        )
        created.raise_for_status()
        event_id = created.json()["id"]
        sdk = real_graph_client.sdk_client

        try:
            before = await get_event(sdk, event_id)
            stored = before["original_start_time_zone"]
            if maybe_zone(stored) is not None:
                pytest.skip(
                    f"this mailbox returned an IANA anchor ({stored}), so there is no "
                    "Windows-named event here to convert into"
                )

            reads = _spy_on_read_backs(monkeypatch)
            result = await update_event(
                sdk,
                event_id=event_id,
                start=f"{new_start.isoformat()}Z",
                config=live_write_config,
            )
            # One GET read the start back in UTC, at the typed moment, so no
            # `note` means Graph agreed with the conversion through the Windows
            # table (#262).
            assert reads == [[("start", new_start.replace(tzinfo=dt_timezone.utc))]], reads
            assert "note" not in result, result

            after = await get_event(sdk, event_id)
            assert after["original_start_time_zone"] == stored, (
                "the Z start re-anchored the event out of its Windows-named zone"
            )
            assert _utc_date_time(after["start"]) == new_start.isoformat()
            assert _utc_date_time(after["end"]) == end_utc.isoformat()
        finally:
            await delete_event(sdk, event_id, config=live_write_config)

    async def test_patching_a_time_keeps_the_zone_the_event_is_anchored_in(
        self, real_graph_client, live_write_config
    ):
        """`update_event` without `timezone` must not relocate the event.

        This is the case every other test here missed. The three around it pass
        `timezone` explicitly, so they exercise the path where the stored zone
        is only *compared*, never *used* — and the code read the anchor off
        `start.time_zone`, which a plain GET reports as "UTC" for every event
        Graph holds. Preservation therefore resolved to UTC every time, and
        nothing offline or live could see it: the unit mock had been built with
        the anchor in `start.time_zone`, a shape the wire never produces.

        The assertion is on the anchor and on the UTC instant, because both
        move together when this breaks: relabelled UTC, 11:00 New York becomes
        11:00Z instead of 15:00Z or 16:00Z.
        """
        monday = _anchor_monday()
        zone = "America/New_York"

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-preserve",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=zone,
        ) as event_id:
            assert (await get_event(real_graph_client.sdk_client, event_id))[
                "original_start_time_zone"
            ] == zone

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{monday.isoformat()}T11:00:00",
                end=f"{monday.isoformat()}T11:30:00",
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["original_start_time_zone"] == zone, (
                "the patch relocated the event to another zone"
            )
            assert _utc_instant(after["start"]) != "11:00:00", (
                "11:00 New York came back as 11:00Z, so the new time was labelled UTC"
            )

    async def test_a_late_evening_series_is_not_scheduled_a_day_late(
        self, real_graph_client, live_write_config, monkeypatch
    ):
        """An instant whose UTC date is not its date in the anchor zone.

        A 18:00 Pacific event is next-day in UTC, so `Z` input and a real
        anchor disagree about which day the series starts on. Graph does not
        refuse the inconsistency — it accepts the master and schedules the
        whole series on the wrong weekday, a full day late, answering
        `status: created`. That is the silent class, and only a live call sees
        it: the payload we build is well-formed either way.
        """
        zone = _DST_ZONE
        # Pick a Wednesday far enough out to be uncluttered, then name the
        # instant in UTC — 01:00Z Thursday is 18:00 Wednesday there.
        wednesday = _anchor_monday() + timedelta(days=2)
        thursday = wednesday + timedelta(days=1)
        offset = datetime.combine(wednesday, dt_time(18, 0), tzinfo=ZoneInfo(zone)).utcoffset()
        assert offset is not None
        utc_hour = 18 - int(offset.total_seconds() // 3600)
        assert utc_hour >= 24, (
            f"18:00 in {zone} must fall on the next UTC day for this test to mean "
            f"anything; it is {utc_hour:02d}:00Z the same day"
        )

        subject = LIVE_WRITE_SUBJECT + " tz-dateline"
        reads = _spy_on_read_backs(monkeypatch)
        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-dateline",
            with_result=True,
            start=f"{thursday.isoformat()}T{utc_hour - 24:02d}:00:00Z",
            end=f"{thursday.isoformat()}T{utc_hour - 23:02d}:00:00Z",
            timezone=zone,
            # Not the "weekly" shorthand: it expands to `noEnd`, and this tier
            # bans unbounded ranges because a crash before the `finally` would
            # leave an open-ended series on a real account. The pattern is what
            # is under test, so it is spelled out with a bounded range.
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["wednesday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 2},
            },
        ) as (event_id, created):
            # A series is not read back (#262 review, S1): its start may read
            # as the first occurrence, not the start sent.
            assert reads == [], reads
            assert "note" not in created, created
            detail = await get_event(real_graph_client.sdk_client, event_id)
            assert detail["recurrence"]["range"]["startDate"] == wednesday.isoformat(), (
                "the range begins on the UTC date, not the event's date in its own zone"
            )
            assert detail["recurrence"]["pattern"]["daysOfWeek"] == ["wednesday"], (
                "the shorthand expanded against the UTC weekday"
            )

            listing = await list_events(
                real_graph_client.sdk_client,
                after=f"{wednesday.isoformat()}T00:00:00Z",
                before=f"{(wednesday + timedelta(days=9)).isoformat()}T00:00:00Z",
                count=100,
                timezone="UTC",
            )
            ours = [e for e in listing["events"] if e["subject"] == subject]
            assert len(ours) == 2, (
                f"expected 2 occurrences, found {len(ours)} in a window of "
                f"{listing['count']} events — cannot tell a correct series from a late one"
            )

    async def test_an_event_whose_ends_are_in_different_zones_stays_that_way(
        self, real_graph_client, live_write_config
    ):
        """A flight leaves New York and lands in Los Angeles.

        Graph stores the two anchors independently, which a single-zone mental
        model does not predict: sent as 08:00 New York to 11:00 Los Angeles,
        this comes back 13:00Z to 19:00Z — a six-hour block, not three. An
        update that derived one zone from the start and stamped it on both ends
        would relabel the landing time and move it three hours, in a patch that
        only meant to shift the departure.

        `create_event` takes one `timezone`, so the split event is built here
        through raw Graph; what is under test is that `update_event` preserves
        a split it did not create — which is the realistic case, since these
        come from Outlook and from airline invitations.
        """
        import httpx

        monday = _anchor_monday()
        token = real_graph_client.credential.get_token("https://graph.microsoft.com/.default").token
        auth = {"Authorization": f"Bearer {token}"}
        subject = LIVE_WRITE_SUBJECT + " tz-split"

        created = httpx.post(
            "https://graph.microsoft.com/v1.0/me/events",
            headers={**auth, "Content-Type": "application/json"},
            json={
                "subject": subject,
                "start": {"dateTime": f"{monday.isoformat()}T08:00:00", "timeZone": _EAST},
                "end": {"dateTime": f"{monday.isoformat()}T11:00:00", "timeZone": _DST_ZONE},
            },
            timeout=30,
        )
        created.raise_for_status()
        event_id = created.json()["id"]

        try:
            before = await get_event(real_graph_client.sdk_client, event_id)
            if before["original_end_time_zone"] == before["original_start_time_zone"]:
                pytest.skip(
                    "this mailbox collapsed the two anchors onto one zone "
                    f"({before['original_start_time_zone']}), so there is no split to preserve"
                )

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{monday.isoformat()}T09:00:00",
                end=f"{monday.isoformat()}T12:00:00",
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["original_start_time_zone"] == _EAST
            assert after["original_end_time_zone"] == _DST_ZONE, (
                "the end was relabelled with the start's zone, moving the landing time"
            )
            # 09:00 Eastern to 12:00 Pacific is six hours, not three.
            start_hour = int(_utc_instant(after["start"])[:2])
            end_hour = int(_utc_instant(after["end"])[:2])
            assert end_hour - start_hour == 6
        finally:
            await delete_event(real_graph_client.sdk_client, event_id, config=live_write_config)


class TestAMovedEventIsPutBack:
    """The corrective PATCH against real Graph (#262 review, S2).

    Graph and this host agree on every zone this tier can name, so the mismatch
    is forced: the conversion is shifted an hour late, Graph stores the event an
    hour late, and the check has to read that back and send the time again as
    typed. Its own read after the correction must find the typed moments, and
    so must a fresh read here, with the zone the `note` says it is filed in. If
    Graph turns out to keep the event's own zone there, the event is right and
    the `note`'s wording is what needs changing.
    """

    @staticmethod
    def _convert_an_hour_late(monkeypatch) -> None:
        from outlook_mcp.tools import calendar_write

        original = calendar_write._typed_in_zone

        def late(value, zone):
            local = original(value, zone)
            if local is None or local == value:
                return local
            return (datetime.fromisoformat(local) + timedelta(hours=1)).isoformat()

        monkeypatch.setattr(calendar_write, "_typed_in_zone", late)

    async def test_create_puts_it_back_and_says_so(
        self, real_graph_client, live_write_config, monkeypatch
    ):
        monday = _anchor_monday()
        self._convert_an_hour_late(monkeypatch)
        reads = _spy_on_read_backs(monkeypatch)

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-forced-move",
            with_result=True,
            # 18:00 and 19:00 the Sunday before in Los Angeles: no clock change
            # falls between the time sent and the hour it was shifted by.
            start=f"{monday.isoformat()}T02:00:00Z",
            end=f"{monday.isoformat()}T03:00:00Z",
            timezone=_DST_ZONE,
        ) as (event_id, created):
            # The first GET found both ends an hour late; the GET after the
            # corrective PATCH found them at the typed moments.
            assert reads == [
                [("start", _utc(monday, 3)), ("end", _utc(monday, 4))],
                [("start", _utc(monday, 2)), ("end", _utc(monday, 3))],
            ], reads
            assert "so the time is right" in created.get("note", ""), created

            detail = await get_event(real_graph_client.sdk_client, event_id)
            assert _utc_date_time(detail["start"]) == f"{monday.isoformat()}T02:00:00"
            assert _utc_date_time(detail["end"]) == f"{monday.isoformat()}T03:00:00"
            assert detail["original_start_time_zone"] == "UTC", detail
            assert detail["original_end_time_zone"] == "UTC", detail

    async def test_update_puts_it_back_and_says_so(
        self, real_graph_client, live_write_config, monkeypatch
    ):
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-forced-move-update",
            # Zone-less, so the create converts nothing and is not checked.
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T10:00:00",
            timezone=_DST_ZONE,
        ) as event_id:
            self._convert_an_hour_late(monkeypatch)
            reads = _spy_on_read_backs(monkeypatch)
            sdk = real_graph_client.sdk_client

            # Midday Monday in Los Angeles, well clear of any clock change.
            result = await update_event(
                sdk,
                event_id=event_id,
                start=f"{monday.isoformat()}T20:00:00Z",
                end=f"{monday.isoformat()}T21:00:00Z",
                config=live_write_config,
            )

            assert reads == [
                [("start", _utc(monday, 21)), ("end", _utc(monday, 22))],
                [("start", _utc(monday, 20)), ("end", _utc(monday, 21))],
            ], reads
            assert "so the time is right" in result.get("note", ""), result

            after = await get_event(sdk, event_id)
            assert _utc_date_time(after["start"]) == f"{monday.isoformat()}T20:00:00"
            assert _utc_date_time(after["end"]) == f"{monday.isoformat()}T21:00:00"
            assert after["original_start_time_zone"] == "UTC", after
            assert after["original_end_time_zone"] == "UTC", after


class TestShowAsIsHonoured:
    """Graph stores every `showAs` value we accept — the claim behind the tool.

    This is the assertion the mock tier structurally cannot make. A mock sees
    the enum on the model and the camelCase key on the wire; neither can tell a
    field Graph *stores* from one it accepts with a 201 and drops. That is not
    hypothetical here — it is what `isOnlineMeeting` does on some consumer
    mailboxes (#70), and what `isOnlineMeeting: false` on a PATCH does on all of
    them seen so far.

    No `consumer_mailbox_only` gate, deliberately. That fixture is for claims
    that something does *not* work on a personal account, where a work account
    would fail the test correctly and tell us nothing. "Graph honours showAs"
    should hold on both, so gating it would hide the half that runs everywhere.
    """

    async def test_create_stores_the_show_as_it_was_given(
        self, real_graph_client, live_write_config
    ):
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T19:00:00Z",
            end=f"{monday.isoformat()}T19:30:00Z",
            show_as="tentative",
        ) as event_id:
            read_back = await get_event(real_graph_client.sdk_client, event_id)

            assert read_back["show_as"] == "tentative", (
                "Graph accepted the POST and did not store showAs — the same "
                "shape as isOnlineMeeting on some consumer mailboxes."
            )

    @pytest.mark.parametrize(
        "value", ["free", "tentative", "busy", "oof", "workingElsewhere", "unknown"]
    )
    async def test_patch_stores_every_value_the_tool_accepts(
        self, real_graph_client, live_write_config, value
    ):
        """Every accepted value, not just the interesting ones.

        A tool that advertises six and stores four would look correct in every
        hand-check that reached for `tentative` — and `unknown` is here because
        the tool accepts it on the strength of this exact round trip, not on
        the strength of the documentation.

        Every case has to be a real *transition*. Creating the event without a
        `show_as` lets Graph apply its default of `busy`, and the `busy`
        parameter would then assert `busy == busy` with the PATCH doing
        nothing — passing just as happily if Graph started dropping `showAs`
        the way some accounts drop `isOnlineMeeting`. So the event is created at a
        value the case under test never uses.

        The starting value must also never be `busy`, for the same reason one
        level down: `busy` is what Graph applies on its own, so a premise guard
        asserting the event started there holds whether or not *create* stored
        anything. The `free` case used to start from `busy` and was the one
        case still proving nothing.
        """
        monday = _anchor_monday()
        initial = "free" if value != "free" else "tentative"

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T20:00:00Z",
            end=f"{monday.isoformat()}T20:30:00Z",
            show_as=initial,
        ) as event_id:
            # Guard the premise: the transition below only means anything if
            # the event really started somewhere else. Without this, a Graph
            # regression on *create* would leave the event at `busy` and quietly
            # turn four of these six cases back into the vacuous assertion the
            # `initial` value exists to prevent.
            before = await get_event(real_graph_client.sdk_client, event_id)
            assert before["show_as"] == initial, (
                f"event was created with show_as={initial!r} but reads back as "
                f"{before['show_as']!r} — the premise of this test is gone, so a "
                f"passing assertion below would prove nothing"
            )

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                show_as=value,
                config=live_write_config,
            )

            read_back = await get_event(real_graph_client.sdk_client, event_id)
            assert read_back["show_as"] == value

    async def test_patching_show_as_alone_leaves_the_rest_of_the_event(
        self, real_graph_client, live_write_config
    ):
        """Unlike isAllDay, showAs needs nothing resent — and must clear nothing.

        The wire guard proves we *send* only showAs. This proves Graph does not
        treat the absent fields as cleared, which is the half that lives on the
        server.
        """
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T21:00:00Z",
            end=f"{monday.isoformat()}T21:30:00Z",
            location="Room 101",
        ) as event_id:
            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                show_as="free",
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["show_as"] == "free"
            assert after["location"] == "Room 101"
            assert "21:00:00" in after["start"]


class TestReAnchoringAnExistingEvent:
    """The capability #76 deferred: moving an event into a different zone.

    Two Graph rules make this more than an argument passthrough, and neither is
    documented. A `start` patch carrying no `timeZone` is refused outright, so
    the zone travels with the times. And a patch that would change a *series
    master's* zone is refused with `400 ErrorPropertyValidationFailure` —
    naming neither the zone nor the property — unless the recurrence is re-sent
    alongside it. Only a live call sees either: the payloads are well-formed to
    the SDK in every case.
    """

    async def test_a_single_event_moves_to_another_zone(self, real_graph_client, live_write_config):
        """The simple half, and the control for the series case below."""
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-reanchor-single",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_EAST,
        ) as event_id:
            assert (await get_event(real_graph_client.sdk_client, event_id))[
                "original_start_time_zone"
            ] == _EAST

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{monday.isoformat()}T09:00:00",
                end=f"{monday.isoformat()}T09:30:00",
                timezone=_DST_ZONE,
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["original_start_time_zone"] != _EAST
            # 09:00 Pacific is three hours later in UTC than 09:00 Eastern, so
            # the instant moved with the anchor rather than being preserved.
            assert _utc_instant(after["start"]) != "13:00:00"

    async def test_a_utc_series_can_be_re_anchored_into_a_zone(
        self, real_graph_client, live_write_config
    ):
        """Every series created before events carried a zone is stored in UTC.

        This is the repair path, and the reason the recurrence has to be
        re-sent: without it this exact call is the opaque 400.
        """
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-reanchor-series",
            start=f"{monday.isoformat()}T16:00:00Z",
            end=f"{monday.isoformat()}T16:30:00Z",
            timezone="UTC",
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 2},
            },
        ) as event_id:
            before = await get_event(real_graph_client.sdk_client, event_id)
            assert before["type"] == "seriesMaster"
            assert before["original_start_time_zone"] == "UTC"

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{monday.isoformat()}T09:00:00",
                end=f"{monday.isoformat()}T09:30:00",
                timezone=_DST_ZONE,
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["type"] == "seriesMaster", "the re-sent recurrence kept it a series"
            assert after["original_start_time_zone"] != "UTC"
            assert after["recurrence"]["range"]["numberOfOccurrences"] == 2

    async def test_graph_refuses_a_start_patch_that_carries_no_zone(
        self, real_graph_client, live_write_config
    ):
        """The rule the `timezone` argument's whole shape rests on, pinned live.

        `update_event` refuses a lone `timezone` locally, and the reason given in
        four docstrings is that Graph rejects a `start` patch carrying no
        `timeZone` — so the zone can never be an independent edit. That claim is
        about someone else's service and nothing verified it: the offline test
        asserts our refusal, which would keep passing if Graph relaxed the rule
        and the argument's shape became unnecessary.

        Probed through raw Graph rather than the tool, because the tool cannot
        construct the payload under test. Both shapes answer the same way, so
        the omitted key is not a special case:

            {"start": {"dateTime": ...}}                 -> 400 …not supported: ''
            {"start": {"dateTime": ..., "timeZone": ""}} -> 400 …not supported: ''
        """
        import httpx

        monday = _anchor_monday()
        token = real_graph_client.credential.get_token("https://graph.microsoft.com/.default").token
        headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-zoneless-start",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_EAST,
        ) as event_id:
            for payload in (
                {"dateTime": f"{monday.isoformat()}T11:00:00"},
                {"dateTime": f"{monday.isoformat()}T11:00:00", "timeZone": ""},
            ):
                refused = httpx.patch(
                    f"https://graph.microsoft.com/v1.0/me/events/{event_id}",
                    headers=headers,
                    json={"start": payload},
                    timeout=30,
                )
                assert refused.status_code == 400, (
                    f"Graph accepted a start patch with no usable timeZone "
                    f"({payload}) — it answered {refused.status_code}. The local "
                    "refusal in `update_event` may no longer be needed; re-probe "
                    "before relaxing it."
                )
                assert refused.json()["error"]["code"] == "TimeZoneNotSupportedException"

            # And the local refusal still matches, so the tool never builds it.
            with pytest.raises(ValueError, match="requires start and end"):
                await update_event(
                    real_graph_client.sdk_client,
                    event_id=event_id,
                    timezone=_DST_ZONE,
                    config=live_write_config,
                )

    async def test_a_resent_recurrence_is_pinned_to_the_version_it_read(
        self, real_graph_client, live_write_config
    ):
        """`If-Match` is honoured on a consumer event, so the re-send cannot clobber.

        The re-anchor path reads a series master's recurrence and sends it back,
        which is the one thing in this tool that can revert an edit nobody asked
        to overwrite. It pins the patch to the change key it read; this is the
        live proof that Graph enforces the pin rather than ignoring the header —
        a header Graph ignored would make the offline guards describe protection
        that does not exist.
        """
        import httpx

        monday = _anchor_monday()
        token = real_graph_client.credential.get_token("https://graph.microsoft.com/.default").token
        headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-if-match",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_EAST,
        ) as event_id:
            url = f"https://graph.microsoft.com/v1.0/me/events/{event_id}"
            current = httpx.get(url, headers=headers, timeout=30).json()
            etag = current.get("@odata.etag")
            assert etag, (
                "Graph stopped returning @odata.etag on an event, so the re-send "
                "has nothing to pin its patch to"
            )

            # The join between the offline guards and this one. Those mock an
            # event whose change key sits in `additional_data["@odata.etag"]`,
            # which is where the production branch reads it — a mock cannot tell
            # us the SDK still puts it there. If msgraph relocates or drops the
            # annotation, `if_match` silently becomes None, the patch goes
            # unpinned, and every offline test still passes. This is the
            # assertion that reddens instead.
            via_sdk = await real_graph_client.sdk_client.me.events.by_event_id(event_id).get()
            sdk_extras = getattr(via_sdk, "additional_data", None) or {}
            assert sdk_extras.get("@odata.etag"), (
                "the SDK no longer exposes the change key at "
                'additional_data["@odata.etag"], so the recurrence re-send is '
                "sending an unpinned patch and the offline guards cannot see it. "
                f"additional_data keys: {sorted(sdk_extras)}"
            )

            stale = httpx.patch(
                url,
                headers={**headers, "If-Match": 'W/"AAAAAAAAAAAAAAAAAAAAAAAAAAAA"'},
                json={"subject": current["subject"]},
                timeout=30,
            )
            assert stale.status_code == 412, (
                f"Graph ignored a stale If-Match (answered {stale.status_code}), so "
                "pinning the recurrence re-send protects nothing — a concurrent "
                "re-patterning would be silently reverted."
            )
            assert stale.json()["error"]["code"] == "ErrorIrresolvableConflict"

            # The control: the same patch with the current change key is accepted,
            # so the pin refuses conflicts rather than refusing everything.
            fresh = httpx.patch(
                url,
                headers={**headers, "If-Match": etag},
                json={"subject": current["subject"]},
                timeout=30,
            )
            assert fresh.status_code == 200, fresh.text

    async def test_a_windows_anchored_evening_series_uses_its_local_day(
        self, real_graph_client, live_write_config
    ):
        """#77 item 2, against real Graph rather than a mock that models the header.

        An 18:00 Pacific event is next-day in UTC. Graph returns the stored
        start projected into UTC and names the zone in Windows terms for
        anything it was not handed an IANA name for, so the local day is
        underivable here — and a series built from the UTC text lands a day
        late, which Graph accepts silently.

        The event is created through raw Graph with a Windows zone name, because
        that is the shape the fallback exists for: events this server creates
        carry IANA names and convert locally without a second read.
        """
        import httpx

        # A Wednesday, 18:00 Pacific — next-day in UTC either side of the
        # transition, so the test does not depend on which offset applies.
        wednesday = _anchor_monday() + timedelta(days=2)
        token = real_graph_client.credential.get_token("https://graph.microsoft.com/.default").token
        auth = {"Authorization": f"Bearer {token}"}
        subject = LIVE_WRITE_SUBJECT + " tz-windows-anchor"

        created = httpx.post(
            "https://graph.microsoft.com/v1.0/me/events",
            headers={**auth, "Content-Type": "application/json"},
            json={
                "subject": subject,
                "start": {
                    "dateTime": f"{wednesday.isoformat()}T18:00:00",
                    "timeZone": "Pacific Standard Time",
                },
                "end": {
                    "dateTime": f"{wednesday.isoformat()}T19:00:00",
                    "timeZone": "Pacific Standard Time",
                },
            },
            timeout=30,
        )
        created.raise_for_status()
        event_id = created.json()["id"]

        try:
            before = await get_event(real_graph_client.sdk_client, event_id)
            if maybe_zone(before["original_start_time_zone"]) is not None:
                pytest.skip(
                    "this mailbox returned an IANA anchor "
                    f"({before['original_start_time_zone']}), which converts locally — "
                    "there is no unmappable name here for the fallback to handle"
                )
            assert _utc_instant(before["start"]) != "18:00:00", (
                "the stored start is not UTC-projected, so this test proves nothing"
            )

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                recurrence={
                    "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["wednesday"]},
                    "range": {"type": "numbered", "numberOfOccurrences": 2},
                },
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["recurrence"]["range"]["startDate"] == wednesday.isoformat(), (
                "the range began on the UTC date rather than the event's own"
            )
        finally:
            await delete_event(real_graph_client.sdk_client, event_id, config=live_write_config)

    async def test_an_echoed_recurrence_and_a_new_zone_are_accepted_together(
        self, real_graph_client, live_write_config
    ):
        """The round trip this tool invites, plus the argument it just gained.

        `outlook_get_event` returns `recurrence` carrying
        `range.recurrenceTimeZone`; handing that straight back with a new
        `timezone` sends the old zone beside the new anchor. Graph refuses that
        pair, so only a live call shows whether the combination works — the
        payload is well-formed to the SDK either way.
        """
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-echoed-recurrence",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_DST_ZONE,
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 2},
            },
        ) as event_id:
            before = await get_event(real_graph_client.sdk_client, event_id)
            echoed = before["recurrence"]
            assert echoed["range"].get("recurrenceTimeZone"), (
                "Graph stopped returning recurrenceTimeZone, so this test no longer "
                "exercises the collision it exists for"
            )

            # Hand the recurrence straight back, as the docstring invites, while
            # asking for a different zone.
            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{monday.isoformat()}T09:00:00",
                end=f"{monday.isoformat()}T09:30:00",
                recurrence=echoed,
                timezone=_EAST,
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["type"] == "seriesMaster"
            assert after["original_start_time_zone"] != _DST_ZONE
            assert after["recurrence"]["range"]["numberOfOccurrences"] == 2


async def _instances(sdk, event_id: str, first: date, zone: str) -> list:
    """A series' occurrences over the next six weeks, projected into ``zone``.

    The projection is the point: "which weekday does this land on" only has an
    answer in a zone, and the one that matters is the event's own.
    """
    from kiota_abstractions.base_request_configuration import RequestConfiguration
    from msgraph.generated.users.item.events.item.instances.instances_request_builder import (
        InstancesRequestBuilder,
    )

    query = InstancesRequestBuilder.InstancesRequestBuilderGetQueryParameters(
        start_date_time=f"{(first - timedelta(days=2)).isoformat()}T00:00:00Z",
        end_date_time=f"{(first + timedelta(days=42)).isoformat()}T00:00:00Z",
    )
    config = RequestConfiguration(query_parameters=query)
    config.headers.add("Prefer", f'outlook.timezone="{zone}"')
    response = await sdk.me.events.by_event_id(event_id).instances.get(request_configuration=config)
    return sorted(response.value or [], key=lambda i: i.start.date_time)


class TestMovingASeriesKeepsItsDays:
    """A series' pattern names days, and those days belong to its start date.

    The repair case for re-anchoring is a US evening series stored in UTC:
    Thursday 02:00Z is Wednesday 18:00 in Los Angeles. Re-deriving only the
    range's `startDate` sent a Wednesday start beside `daysOfWeek: ["thursday"]`,
    and Graph put every occurrence on Thursday — `updated`, a day late. The
    earlier repair test (16:00Z to 09:00 Pacific) never crosses midnight, so it
    could not see this.
    """

    async def test_a_utc_evening_series_re_anchored_lands_on_the_local_weekday(
        self, real_graph_client, live_write_config
    ):
        thursday = _anchor_monday() + timedelta(days=3)
        wednesday = thursday - timedelta(days=1)

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-midnight-resend",
            start=f"{thursday.isoformat()}T02:00:00Z",
            end=f"{thursday.isoformat()}T02:30:00Z",
            timezone="UTC",
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["thursday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 3},
            },
        ) as event_id:
            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{wednesday.isoformat()}T18:00:00",
                end=f"{wednesday.isoformat()}T18:30:00",
                timezone=_DST_ZONE,
                config=live_write_config,
            )

            occurrences = await _instances(
                real_graph_client.sdk_client, event_id, wednesday, _DST_ZONE
            )
            assert len(occurrences) == 3
            weekdays = {date.fromisoformat(o.start.date_time[:10]).weekday() for o in occurrences}
            assert weekdays == {2}, (
                "a Wednesday-evening series re-anchored from UTC should land on "
                f"Wednesdays in its own zone; got {[o.start.date_time for o in occurrences]}"
            )

    async def test_an_echoed_recurrence_crosses_midnight_with_a_new_zone(
        self, real_graph_client, live_write_config
    ):
        """`outlook_get_event`'s recurrence handed back across the same boundary.

        It carries the stored `startDate`, which used to be refused as a
        mismatch — so the documented round trip failed for exactly the events
        re-anchoring exists to repair.
        """
        thursday = _anchor_monday() + timedelta(days=3)
        wednesday = thursday - timedelta(days=1)

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-midnight-echo",
            start=f"{thursday.isoformat()}T02:00:00Z",
            end=f"{thursday.isoformat()}T02:30:00Z",
            timezone="UTC",
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["thursday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 2},
            },
        ) as event_id:
            echoed = (await get_event(real_graph_client.sdk_client, event_id))["recurrence"]
            assert echoed["range"]["startDate"] == thursday.isoformat()

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{wednesday.isoformat()}T18:00:00",
                end=f"{wednesday.isoformat()}T18:30:00",
                recurrence=echoed,
                timezone=_DST_ZONE,
                config=live_write_config,
            )

            after = await get_event(real_graph_client.sdk_client, event_id)
            assert after["recurrence"]["pattern"]["daysOfWeek"] == ["wednesday"]
            assert after["recurrence"]["range"]["startDate"] == wednesday.isoformat()

    async def test_a_fortnightly_block_without_a_week_boundary_stays_one_block(
        self, real_graph_client, live_write_config
    ):
        """A hand-written fortnightly Sunday-and-Monday pattern, moved back a day.

        It omits `firstDayOfWeek`, so Graph reads the boundary as Sunday. Moving
        the days to Saturday-and-Sunday without moving the boundary splits them
        across it, and every Sunday lands a week after its Saturday.
        """
        sunday = _anchor_monday() + timedelta(days=6)
        saturday = sunday - timedelta(days=1)
        recurrence = {
            "pattern": {"type": "weekly", "interval": 2, "daysOfWeek": ["sunday", "monday"]},
            "range": {"type": "numbered", "numberOfOccurrences": 4},
        }

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-fortnight-boundary",
            start=f"{sunday.isoformat()}T02:00:00Z",
            end=f"{sunday.isoformat()}T02:30:00Z",
            timezone="UTC",
            recurrence=recurrence,
        ) as event_id:
            # The premise: Graph fills the omitted boundary in, and with Sunday.
            stored = (await get_event(real_graph_client.sdk_client, event_id))["recurrence"]
            assert stored["pattern"].get("firstDayOfWeek") == "sunday"

            await update_event(
                real_graph_client.sdk_client,
                event_id=event_id,
                start=f"{saturday.isoformat()}T18:00:00",
                end=f"{saturday.isoformat()}T18:30:00",
                recurrence=recurrence,
                timezone=_DST_ZONE,
                config=live_write_config,
            )

            occurrences = await _instances(
                real_graph_client.sdk_client, event_id, saturday, _DST_ZONE
            )
            days = [date.fromisoformat(o.start.date_time[:10]) for o in occurrences]
            expected = [saturday + timedelta(days=n) for n in (0, 1, 14, 15)]
            assert days == expected, (
                "a fortnightly Saturday-and-Sunday block should keep each pair in one "
                f"week; got {[d.isoformat() for d in days]}"
            )


class TestOccurrenceChangesAreNotDiscardedSilently:
    """Reshaping a series makes Graph restore every changed occurrence.

    Measured on a consumer mailbox with one edited and one deleted occurrence:
    moving the start an hour in the same zone, moving only the end,
    re-anchoring into another zone, extending the range and adding a weekday all
    brought both back, reported as success. A subject patch and a recurrence
    re-sent unchanged kept them. So the loss is Graph's and follows the change
    to the series' times or pattern; `update_event` refuses instead.
    """

    @asynccontextmanager
    async def _series_with_changed_occurrences(self, client, config, suffix: str):
        """Weekly, four Mondays 09:00 New York; the 2nd edited and moved +1h, the 3rd deleted."""
        from msgraph.generated.models.date_time_time_zone import DateTimeTimeZone
        from msgraph.generated.models.event import Event

        monday = _anchor_monday()
        async with _temporary_event(
            client,
            config,
            subject_suffix=suffix,
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_EAST,
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 4},
            },
        ) as event_id:
            sdk = client.sdk_client
            second, third = (await _instances(sdk, event_id, monday, _EAST))[1:3]
            day = second.start.date_time[:10]
            edit = Event()
            edit.subject = LIVE_WRITE_SUBJECT + " EDITED"
            edit.start = DateTimeTimeZone(date_time=f"{day}T10:00:00", time_zone=_EAST)
            edit.end = DateTimeTimeZone(date_time=f"{day}T10:30:00", time_zone=_EAST)
            await sdk.me.events.by_event_id(second.id).patch(edit)
            await sdk.me.events.by_event_id(third.id).delete()
            yield event_id, monday, day, third.start.date_time[:10]

    @staticmethod
    def _assert_changes_survive(occurrences, edited_day: str, deleted_day: str):
        edited = [o for o in occurrences if (o.subject or "").endswith(" EDITED")]
        assert len(occurrences) == 3, [o.start.date_time for o in occurrences]
        assert len(edited) == 1 and edited[0].start.date_time.startswith(f"{edited_day}T10:00")
        assert not [o for o in occurrences if o.start.date_time.startswith(deleted_day)]

    async def test_a_re_anchor_is_refused_rather_than_discarding_them(
        self, real_graph_client, live_write_config
    ):
        sdk = real_graph_client.sdk_client
        async with self._series_with_changed_occurrences(
            real_graph_client, live_write_config, " tz-exceptions-refused"
        ) as (event_id, monday, edited_day, deleted_day):
            # Control: a patch that leaves the times alone keeps both changes,
            # which proves the assertions below can see them.
            await update_event(
                sdk,
                event_id=event_id,
                subject=LIVE_WRITE_SUBJECT + " renamed",
                config=live_write_config,
            )
            self._assert_changes_survive(
                await _instances(sdk, event_id, monday, _EAST), edited_day, deleted_day
            )

            with pytest.raises(ValueError) as excinfo:
                await update_event(
                    sdk,
                    event_id=event_id,
                    start=f"{monday.isoformat()}T06:00:00",
                    end=f"{monday.isoformat()}T06:30:00",
                    timezone=_DST_ZONE,
                    config=live_write_config,
                )
            assert "EDITED" in str(excinfo.value)
            assert f"deleted {deleted_day}" in str(excinfo.value)

            # A pattern change reaches the same loss by another route.
            with pytest.raises(ValueError, match="would discard 2"):
                await update_event(
                    sdk,
                    event_id=event_id,
                    recurrence={
                        "pattern": {"type": "weekly", "daysOfWeek": ["monday", "tuesday"]},
                        "range": {"type": "numbered", "numberOfOccurrences": 4},
                    },
                    config=live_write_config,
                )

            self._assert_changes_survive(
                await _instances(sdk, event_id, monday, _EAST), edited_day, deleted_day
            )

    async def test_keying_a_series_keeps_them(self, real_graph_client, live_write_config):
        """A key is not a reshape, so `update_event` patches it unguarded.

        That is only safe if Graph agrees: a master patched with an extended
        property must keep its edited and deleted occurrences, as a subject
        patch does. Also checks the key comes back on the master, and that the
        lookup finds the master rather than an occurrence.
        """
        sdk = real_graph_client.sdk_client
        key = f"outlook-mcp:live-write:{uuid.uuid4().hex}"
        async with self._series_with_changed_occurrences(
            real_graph_client, live_write_config, " key-exceptions"
        ) as (event_id, monday, edited_day, deleted_day):
            await update_event(sdk, event_id=event_id, key=key, config=live_write_config)

            self._assert_changes_survive(
                await _instances(sdk, event_id, monday, _EAST), edited_day, deleted_day
            )
            assert (await get_event(sdk, event_id))["key"] == key
            found = await find_events_by_key(sdk, key)
            assert [(e["id"], e["type"]) for e in found["events"]] == [(event_id, "seriesMaster")]

    async def test_attaching_to_a_series_keeps_them(self, real_graph_client, live_write_config):
        """An attachment is not a reshape, so nothing guards it; Graph has to agree.

        A master with one edited and one deleted occurrence gets a file. Both
        changes must survive, as they do a subject patch, and the file must be
        listed on the master.
        """
        sdk = real_graph_client.sdk_client
        folder = Path(live_write_config.attachments_dir)
        folder.mkdir(parents=True, exist_ok=True)
        (folder / "series-note.txt").write_bytes(b"synthetic attachment for a live-write guard")

        async with self._series_with_changed_occurrences(
            real_graph_client, live_write_config, " attach-exceptions"
        ) as (event_id, monday, edited_day, deleted_day):
            await attach_to_event(sdk, event_id, ["series-note.txt"], config=live_write_config)

            self._assert_changes_survive(
                await _instances(sdk, event_id, monday, _EAST), edited_day, deleted_day
            )
            names = [a["name"] for a in (await get_event(sdk, event_id))["attachments"]]
            assert names == ["series-note.txt"]

    async def test_changing_an_occurrence_moves_the_masters_change_key(
        self, real_graph_client, live_write_config
    ):
        """Why pinning the reshape to the master's change key closes the race.

        `update_event` checks for changed occurrences and then patches the
        master with `If-Match`. That only protects an occurrence edited *between*
        the two if editing it moves the master's key; if Graph ever stopped
        doing that, the pin would still be sent and would protect nothing.
        """
        from msgraph.generated.models.event import Event

        sdk = real_graph_client.sdk_client
        monday = _anchor_monday()

        async def key(event_id):
            master = await sdk.me.events.by_event_id(event_id).get()
            return (master.additional_data or {}).get("@odata.etag")

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" tz-occurrence-etag",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_EAST,
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 3},
            },
        ) as event_id:
            fresh = await key(event_id)
            second, third = (await _instances(sdk, event_id, monday, _EAST))[1:3]
            edit = Event()
            edit.subject = LIVE_WRITE_SUBJECT + " EDITED"
            await sdk.me.events.by_event_id(second.id).patch(edit)
            edited = await key(event_id)
            await sdk.me.events.by_event_id(third.id).delete()
            deleted = await key(event_id)

            assert fresh and edited != fresh, "editing an occurrence left the master's key alone"
            assert deleted != edited, "deleting an occurrence left the master's key alone"

    @pytest.mark.parametrize("change", ["time", "range"])
    async def test_graph_still_discards_them_when_a_series_is_reshaped(
        self, real_graph_client, live_write_config, change
    ):
        """The claim the refusal rests on, pinned against Graph itself.

        Probed through the SDK rather than the tool, because the tool now
        refuses the patch under test. If this starts failing, Graph has begun
        keeping occurrence changes across that kind of change, and the refusal
        in `update_event` is blocking edits for nothing — re-probe and relax it.
        """
        from msgraph.generated.models.date_time_time_zone import DateTimeTimeZone
        from msgraph.generated.models.event import Event

        from outlook_mcp.tools._recurrence import build_event_recurrence

        sdk = real_graph_client.sdk_client
        async with self._series_with_changed_occurrences(
            real_graph_client, live_write_config, f" tz-exceptions-graph-{change}"
        ) as (event_id, monday, _edited_day, _deleted_day):
            patch = Event()
            if change == "time":
                patch.start = DateTimeTimeZone(
                    date_time=f"{monday.isoformat()}T10:00:00", time_zone=_EAST
                )
                patch.end = DateTimeTimeZone(
                    date_time=f"{monday.isoformat()}T10:30:00", time_zone=_EAST
                )
            else:
                patch.recurrence = build_event_recurrence(
                    {
                        "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                        "range": {"type": "numbered", "numberOfOccurrences": 5},
                    },
                    start=f"{monday.isoformat()}T09:00:00",
                    zone=_EAST,
                )
            await sdk.me.events.by_event_id(event_id).patch(patch)

            occurrences = await _instances(sdk, event_id, monday, _EAST)
            assert not [o for o in occurrences if (o.subject or "").endswith(" EDITED")], (
                f"Graph kept a series' changed occurrences across a {change} change, "
                "so update_event's refusal is no longer protecting anything"
            )
            assert len(occurrences) == (4 if change == "time" else 5), (
                "the deleted occurrence did not come back"
            )


class TestMovingAMastersDateMovesItsOccurrences:
    """#98: a same-zone date move of a series master, with no `recurrence`.

    Before the fix `update_event` sent the new start alone, Graph answered
    `updated`, and it snapped the master back onto its pattern: every occurrence
    stayed on the old weekday (XFAIL here, run live 2026-11-02). The mocks saw
    the new start in the patch and passed. It now re-sends the series' own
    recurrence with its days and `startDate` moved, and this is the guard that
    the occurrences, not just the master, land on the new day.
    """

    @staticmethod
    def _assert_moved(occurrences, monday: date, *, time_of_day: str) -> None:
        """Three occurrences on consecutive Tuesdays, at the original time of day."""
        starts = [o.start.date_time for o in occurrences]
        days = [date.fromisoformat(s[:10]) for s in starts]
        same_time = all(s[11:19] == time_of_day for s in starts)
        assert not (days == [monday + timedelta(weeks=n) for n in range(3)] and same_time), (
            f"#98 is back: moved to Tuesday, answered `updated`, still on Mondays: {starts}"
        )
        tuesday = monday + timedelta(days=1)
        assert days == [tuesday + timedelta(weeks=n) for n in range(3)], (
            f"expected three Tuesdays from {tuesday.isoformat()}; got {starts}"
        )
        assert all(s[11:19] == time_of_day for s in starts), (
            f"the move changed the time of day; got {starts}"
        )

    async def test_a_timed_weekly_series_moved_a_day_lands_on_the_new_day(
        self, real_graph_client, live_write_config
    ):
        """The issue's own case: weekly Monday 09:00 New York, three, moved to Tuesday."""
        sdk = real_graph_client.sdk_client
        monday = _anchor_monday()
        tuesday = monday + timedelta(days=1)

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" issue98-timed",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_EAST,
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 3},
            },
        ) as event_id:
            before = await _instances(sdk, event_id, monday, _EAST)
            assert [o.start.date_time[:10] for o in before] == [
                (monday + timedelta(weeks=n)).isoformat() for n in range(3)
            ], "premise: the series should start as three Mondays"

            # No `timezone`, no `recurrence`: the call the issue makes. The
            # zone is unchanged, so only the date move can send the recurrence.
            result = await update_event(
                sdk,
                event_id=event_id,
                start=f"{tuesday.isoformat()}T09:00:00",
                end=f"{tuesday.isoformat()}T09:30:00",
                config=live_write_config,
            )
            assert result["status"] == "updated"

            self._assert_moved(
                await _instances(sdk, event_id, monday, _EAST), monday, time_of_day="09:00:00"
            )

    async def test_an_all_day_weekly_series_moved_a_day_lands_on_the_new_day(
        self, real_graph_client, live_write_config
    ):
        """The issue's all-day variant, `numbered` only: this tier never writes `noEnd`.

        Graph anchors an all-day series in UTC whatever it is sent, so the
        occurrences are read in UTC and the move compares UTC with UTC: no zone
        change, so as in the timed case only the date move re-sends.
        """
        sdk = real_graph_client.sdk_client
        monday = _anchor_monday()
        tuesday = monday + timedelta(days=1)
        day = timedelta(days=1)

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" issue98-all-day",
            start=f"{monday.isoformat()}T00:00:00",
            end=f"{(monday + day).isoformat()}T00:00:00",
            is_all_day=True,
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 3},
            },
        ) as event_id:
            before = await _instances(sdk, event_id, monday, "UTC")
            assert [o.start.date_time[:10] for o in before] == [
                (monday + timedelta(weeks=n)).isoformat() for n in range(3)
            ], "premise: the series should start as three Mondays"

            result = await update_event(
                sdk,
                event_id=event_id,
                start=f"{tuesday.isoformat()}T00:00:00",
                end=f"{(tuesday + day).isoformat()}T00:00:00",
                config=live_write_config,
            )
            assert result["status"] == "updated"

            self._assert_moved(
                await _instances(sdk, event_id, monday, "UTC"), monday, time_of_day="00:00:00"
            )

    async def test_weekdays_started_on_a_wednesday_stay_weekdays(
        self, real_graph_client, live_write_config
    ):
        """The #98 review's case: five weekdays from Monday, started on Wednesday instead.

        The days are kept and only the range moves, so the five occurrences are
        Wednesday to Friday and then Monday and Tuesday of the next week, at
        09:00. Shifting every day by two put them on Wednesday to Sunday.
        """
        sdk = real_graph_client.sdk_client
        monday = _anchor_monday()
        wednesday = monday + timedelta(days=2)
        weekdays = ["monday", "tuesday", "wednesday", "thursday", "friday"]

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" issue98-weekdays",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_EAST,
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": weekdays},
                "range": {"type": "numbered", "numberOfOccurrences": 5},
            },
        ) as event_id:
            before = await _instances(sdk, event_id, monday, _EAST)
            assert [o.start.date_time[:10] for o in before] == [
                (monday + timedelta(days=n)).isoformat() for n in range(5)
            ], "premise: the series should start as Monday to Friday"

            result = await update_event(
                sdk,
                event_id=event_id,
                start=f"{wednesday.isoformat()}T09:00:00",
                end=f"{wednesday.isoformat()}T09:30:00",
                config=live_write_config,
            )
            assert result["status"] == "updated"
            assert "Monday, Tuesday, Wednesday, Thursday, Friday" in result["note"]

            starts = [o.start.date_time for o in await _instances(sdk, event_id, monday, _EAST)]
            expected = [monday + timedelta(days=n) for n in (2, 3, 4, 7, 8)]
            assert [date.fromisoformat(s[:10]) for s in starts] == expected, (
                f"expected Wednesday to Friday, then Monday and Tuesday; got {starts}"
            )
            assert all(s[11:19] == "09:00:00" for s in starts), starts


def _utc_of(day: date, hh_mm: str, zone: str) -> str:
    """``hh_mm`` on ``day`` in ``zone``, as the UTC ``YYYY-MM-DDTHH:MM:SS`` Graph lists."""
    local = datetime.combine(day, dt_time.fromisoformat(hh_mm), tzinfo=ZoneInfo(zone))
    return f"{local.astimezone(dt_timezone.utc):%Y-%m-%dT%H:%M:%S}"


class TestAZoneChangeBesideOtherSeriesEdits:
    """#97: two `timezone` combinations whose Graph behaviour was unverified.

    Neither takes the re-send a series master's zone change needs: a collapse
    (`remove_recurrence=True`) skips it on purpose, and an occurrence is not a
    master. So the patch is the new times and zone alone, plus `"recurrence":
    null` for the collapse. Graph could have refused either with the opaque 400
    a master's zone change without its recurrence gets, or filed one occurrence
    in a zone the rest of its series is not in. Measured 2026-11-25 on a
    consumer mailbox: it does neither. The collapse with new times used to be
    refused for a series with a changed occurrence, which it discards by
    request; it no longer is.
    """

    async def test_a_series_with_an_edited_occurrence_collapses_into_one_event_in_a_new_zone(
        self, real_graph_client, live_write_config
    ):
        """One patch both ends the series and moves it: one event, 09:00 Los Angeles.

        An occurrence is edited first, so this is a series whose times no other
        change may touch. Ending it discards the edit by request, so the
        collapse is not refused, and the edit goes with the series.
        """
        from outlook_mcp.tools.calendar_write import _refuse_to_discard_occurrences

        sdk = real_graph_client.sdk_client
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" issue97-collapse",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_EAST,
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 3},
            },
        ) as event_id:
            second = (await _instances(sdk, event_id, monday, _EAST))[1]
            day = second.start.date_time[:10]
            await update_event(
                sdk,
                event_id=second.id,
                subject=LIVE_WRITE_SUBJECT + " issue97-collapse EDITED",
                start=f"{day}T10:00:00",
                end=f"{day}T10:30:00",
                config=live_write_config,
            )
            # Premise, read only: the occurrence check would refuse this series.
            with pytest.raises(ValueError, match="would discard 1"):
                await _refuse_to_discard_occurrences(sdk, event_id)

            result = await update_event(
                sdk,
                event_id=event_id,
                start=f"{monday.isoformat()}T09:00:00",
                end=f"{monday.isoformat()}T09:30:00",
                timezone=_DST_ZONE,
                remove_recurrence=True,
                config=live_write_config,
            )
            assert result["status"] == "updated"

            after = await get_event(sdk, event_id)
            assert after["type"] == "singleInstance"
            assert after["recurrence"] is None
            assert after["original_start_time_zone"] == _DST_ZONE
            assert after["original_end_time_zone"] == _DST_ZONE
            # The wall clock asked for, read in the new zone: not 09:00 New York.
            assert _utc_date_time(after["start"]) == _utc_of(monday, "09:00", _DST_ZONE)
            assert _utc_date_time(after["end"]) == _utc_of(monday, "09:30", _DST_ZONE)

            # The later Mondays, the edited one included, went with the series.
            listed = await list_events(
                sdk,
                after=f"{monday.isoformat()}T00:00:00Z",
                before=f"{(monday + timedelta(days=15)).isoformat()}T00:00:00Z",
                count=100,
            )
            assert not listed["has_more"], "too busy a fortnight to see every event in it"
            ours = [e for e in listed["events"] if "issue97-collapse" in e["subject"]]
            # Anything of ours still listed besides the event is deleted before the
            # assertion, so a failure here leaves nothing on the calendar.
            strays = [e for e in ours if e["id"] != event_id]
            for stray in strays:
                await delete_event(sdk, stray["id"], config=live_write_config)
            assert not strays, [(e["start"], e["subject"]) for e in strays]
            assert [e["id"] for e in ours] == [event_id]

    async def test_a_zone_on_one_occurrence_moves_its_time_and_keeps_the_series_zone(
        self, real_graph_client, live_write_config
    ):
        """09:00 Los Angeles on one occurrence of a New York series.

        Graph stores the moment asked for, 12:00 New York, as an exception in
        the series' own zone. The occurrence is not filed under Los Angeles, and
        the master and the other occurrences are left where they were.
        """
        sdk = real_graph_client.sdk_client
        monday = _anchor_monday()

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" issue97-occurrence",
            start=f"{monday.isoformat()}T09:00:00",
            end=f"{monday.isoformat()}T09:30:00",
            timezone=_EAST,
            recurrence={
                "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                "range": {"type": "numbered", "numberOfOccurrences": 3},
            },
        ) as event_id:
            second = (await _instances(sdk, event_id, monday, _EAST))[1]
            day = date.fromisoformat(second.start.date_time[:10])
            assert (await get_event(sdk, second.id))["type"] == "occurrence", "premise"

            result = await update_event(
                sdk,
                event_id=second.id,
                start=f"{day.isoformat()}T09:00:00",
                end=f"{day.isoformat()}T09:30:00",
                timezone=_DST_ZONE,
                config=live_write_config,
            )
            assert result["status"] == "updated"

            edited = await get_event(sdk, second.id)
            assert edited["type"] == "exception"
            assert _utc_date_time(edited["start"]) == _utc_of(day, "09:00", _DST_ZONE)
            assert _utc_date_time(edited["end"]) == _utc_of(day, "09:30", _DST_ZONE)
            # Filed in the series' zone, not the one passed for this occurrence.
            assert edited["original_start_time_zone"] == _EAST
            assert edited["original_end_time_zone"] == _EAST

            master = await get_event(sdk, event_id)
            assert master["original_start_time_zone"] == _EAST
            assert master["recurrence"]["range"]["numberOfOccurrences"] == 3

            occurrences = await _instances(sdk, event_id, monday, _EAST)
            starts = [o.start.date_time[:19] for o in occurrences]
            assert starts == [
                f"{monday.isoformat()}T09:00:00",
                f"{day.isoformat()}T12:00:00",
                f"{(monday + timedelta(weeks=2)).isoformat()}T09:00:00",
            ], starts


class TestCreatingInAnotherCalendar:
    """`calendar` on create, and the claim that lets every other tool ignore it.

    The tools that take an event ID go through `/me/events/{id}` whatever
    calendar the event is on. That was checked read-only against events already
    on four calendars of one mailbox; this proves it for an event the tool
    created, on a calendar the test makes for itself and removes. A mailbox
    with no writable second calendar is the common case, which is why the test
    does not look for one.
    """

    @asynccontextmanager
    async def _temporary_calendar(self, client):
        from msgraph.generated.models.calendar import Calendar

        created = await client.sdk_client.me.calendars.post(
            Calendar(name=LIVE_WRITE_SUBJECT + " calendar")
        )
        try:
            yield created
        finally:
            await client.sdk_client.me.calendars.by_calendar_id(created.id).delete()

    async def test_an_event_created_there_is_reached_by_its_id_alone(
        self, real_graph_client, live_write_config
    ):
        monday = _anchor_monday()
        window = {
            "after": f"{monday.isoformat()}T00:00:00Z",
            "before": f"{monday.isoformat()}T23:59:00Z",
        }
        async with self._temporary_calendar(real_graph_client) as calendar:
            created = await create_event(
                real_graph_client.sdk_client,
                subject=LIVE_WRITE_SUBJECT,
                start=f"{monday.isoformat()}T09:00:00Z",
                end=f"{monday.isoformat()}T09:30:00Z",
                calendar=calendar.name,
                config=live_write_config,
            )
            event_id = created["event_id"]
            deleted = False
            try:
                there = await list_events(
                    real_graph_client.sdk_client, calendar=calendar.id, **window
                )
                default = await list_events(real_graph_client.sdk_client, **window)
                assert event_id in [e["id"] for e in there["events"]]
                assert event_id not in [e["id"] for e in default["events"]]

                # Every ID-based tool, with no calendar named.
                assert (await get_event(real_graph_client.sdk_client, event_id))["id"] == event_id
                await update_event(
                    real_graph_client.sdk_client,
                    event_id,
                    subject=LIVE_WRITE_SUBJECT + " renamed",
                    config=live_write_config,
                )
                detail = await get_event(real_graph_client.sdk_client, event_id)
                assert detail["subject"].endswith(" renamed")
                await delete_event(real_graph_client.sdk_client, event_id, config=live_write_config)
                deleted = True
                there = await list_events(
                    real_graph_client.sdk_client, calendar=calendar.id, **window
                )
                assert event_id not in [e["id"] for e in there["events"]]
            finally:
                if not deleted:
                    await delete_event(
                        real_graph_client.sdk_client, event_id, config=live_write_config
                    )


class TestEventKeys:
    """A key written by the tools is found by the tools, and only that key.

    The offline suite pins what is sent; only Graph can say the `$filter` matches
    what the POST stored. Each run uses a key no other event can have.
    """

    async def test_a_key_is_stored_found_and_replaced(self, real_graph_client, live_write_config):
        sdk = real_graph_client.sdk_client
        monday = _anchor_monday()
        first = f"outlook-mcp:live-write:{uuid.uuid4().hex}"
        second = f"outlook-mcp:live-write:{uuid.uuid4().hex}"

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" key",
            start=f"{monday.isoformat()}T15:00:00Z",
            end=f"{monday.isoformat()}T15:30:00Z",
            key=first,
        ) as event_id:
            assert (await get_event(sdk, event_id))["key"] == first
            found = await find_events_by_key(sdk, first)
            assert [(e["id"], e["key"], e["type"]) for e in found["events"]] == [
                (event_id, first, "singleInstance")
            ]
            listed = await list_events(
                sdk,
                after=f"{monday.isoformat()}T00:00:00Z",
                before=f"{monday.isoformat()}T23:59:00Z",
            )
            assert [e.get("key") for e in listed["events"] if e["id"] == event_id] == [first]

            await update_event(sdk, event_id=event_id, key=second, config=live_write_config)

            assert (await get_event(sdk, event_id))["key"] == second
            assert [e["id"] for e in (await find_events_by_key(sdk, second))["events"]] == [
                event_id
            ]
            # Replaced, not added beside: the old key finds nothing.
            assert (await find_events_by_key(sdk, first))["events"] == []

    async def test_a_prefix_of_a_key_is_not_a_match(self, real_graph_client, live_write_config):
        """`eq`, not `startswith`: "booking:12" must not find "booking:123"."""
        sdk = real_graph_client.sdk_client
        monday = _anchor_monday()
        key = f"outlook-mcp:live-write:{uuid.uuid4().hex}"

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" key-prefix",
            start=f"{monday.isoformat()}T16:00:00Z",
            end=f"{monday.isoformat()}T16:30:00Z",
            key=key,
        ):
            assert (await find_events_by_key(sdk, key[:-1]))["events"] == []


class TestEventAttachments:
    """Attach, list and remove, against Graph, for both upload paths.

    A file over 3 MB goes through the upload session and `_upload_large_file`,
    which checks each chunk's reply (#125) but returns no attachment ID, so the
    listing afterwards is what says the upload landed.
    """

    async def test_files_are_attached_listed_and_removed(
        self, real_graph_client, live_write_config
    ):
        sdk = real_graph_client.sdk_client
        monday = _anchor_monday()
        folder = Path(live_write_config.attachments_dir)
        folder.mkdir(parents=True, exist_ok=True)
        (folder / "itinerary.txt").write_bytes(b"synthetic itinerary for a live-write guard")
        large_size = 3 * 1024 * 1024 + 4096
        (folder / "large.bin").write_bytes(b"\x00" * large_size)

        async with _temporary_event(
            real_graph_client,
            live_write_config,
            subject_suffix=" attachments",
            start=f"{monday.isoformat()}T17:00:00Z",
            end=f"{monday.isoformat()}T17:30:00Z",
        ) as event_id:
            assert (await get_event(sdk, event_id))["attachments"] == []

            small = await attach_to_event(
                sdk, event_id, ["itinerary.txt"], config=live_write_config
            )
            await attach_to_event(sdk, event_id, ["large.bin"], config=live_write_config)

            listed = {a["name"]: a for a in (await get_event(sdk, event_id))["attachments"]}
            assert set(listed) == {"itinerary.txt", "large.bin"}
            assert listed["itinerary.txt"]["id"] == small["attachment_ids"][0]
            assert listed["large.bin"]["size"] >= large_size
            assert not any(a["is_inline"] for a in listed.values())

            for attachment in listed.values():
                await remove_event_attachment(
                    sdk, event_id, attachment["id"], config=live_write_config
                )
            assert (await get_event(sdk, event_id))["attachments"] == []


def _stored_instant(summary: str) -> datetime:
    """A ``get_event`` start or end as the UTC instant Graph stored."""
    date_time, _, zone = summary.partition(" (")
    assert zone.rstrip(")") == "UTC", f"get_event stopped returning UTC: {summary}"
    return datetime.fromisoformat(date_time[:19]).replace(tzinfo=dt_timezone.utc)


class TestRelativeTimesKeepTheEventsZone:
    """`start="+2h"` is stored as the moment it names, in the zone asked for (#74).

    Before, both tools sent the text "+720h" and Graph answered 400. Sent as a
    `Z` instant instead, Graph stores the moment but anchors a single event in
    UTC (#236), so the zone is asserted as well as the time. The zone is named
    explicitly: under a UTC config a `Z` and a wall-clock time would both keep
    "UTC", and the zone assertion would prove nothing.

    Times are a month out, like the rest of this tier. The window allows for
    the seconds between reading the clock here and the tool reading its own.
    """

    _SLACK = timedelta(minutes=2)
    _ZONE = "America/New_York"

    async def test_create_and_update_store_the_moment_in_the_zone_asked_for(
        self, real_graph_client, live_write_config
    ):
        sdk = real_graph_client.sdk_client
        asked = datetime.now(dt_timezone.utc)
        async with _temporary_event(
            real_graph_client, live_write_config, start="+720h", end="+721h", timezone=self._ZONE
        ) as event_id:
            created = await get_event(sdk, event_id)
            start = _stored_instant(created["start"])
            assert abs(start - (asked + timedelta(hours=720))) < self._SLACK, created["start"]
            assert _stored_instant(created["end"]) - start == timedelta(hours=1)
            assert created["original_start_time_zone"] == self._ZONE

            asked = datetime.now(dt_timezone.utc)
            result = await update_event(
                sdk, event_id=event_id, start="+744h", end="+746h", config=live_write_config
            )
            updated = await get_event(sdk, event_id)
            start = _stored_instant(updated["start"])
            assert abs(start - (asked + timedelta(hours=744))) < self._SLACK, updated["start"]
            # What the result reports is the moment Graph stored, in the zone it kept.
            local, _, zone = result["start"].partition(" (")
            assert zone == f"{self._ZONE})"
            reported = datetime.fromisoformat(local).replace(tzinfo=maybe_zone(self._ZONE))
            assert reported.astimezone(dt_timezone.utc) == start
            assert _stored_instant(updated["end"]) - start == timedelta(hours=2)
            assert updated["original_start_time_zone"] == self._ZONE

    async def test_a_windows_zoned_event_refuses_a_relative_time_and_is_left_alone(
        self, real_graph_client, live_write_config
    ):
        """The refusal is real against Graph: nothing is patched, nothing moves.

        Created through raw Graph with a Windows zone name, as in
        `test_a_windows_anchored_evening_series_uses_its_local_day`; events this
        server creates as single instances carry IANA names.
        """
        import httpx

        day = _anchor_monday() + timedelta(days=2)
        token = real_graph_client.credential.get_token("https://graph.microsoft.com/.default").token
        created = httpx.post(
            "https://graph.microsoft.com/v1.0/me/events",
            headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
            json={
                "subject": LIVE_WRITE_SUBJECT + " relative-windows",
                "start": {
                    "dateTime": f"{day.isoformat()}T18:00:00",
                    "timeZone": "Pacific Standard Time",
                },
                "end": {
                    "dateTime": f"{day.isoformat()}T19:00:00",
                    "timeZone": "Pacific Standard Time",
                },
            },
            timeout=30,
        )
        created.raise_for_status()
        event_id = created.json()["id"]
        sdk = real_graph_client.sdk_client

        try:
            before = await get_event(sdk, event_id)
            zone = before["original_start_time_zone"]
            if maybe_zone(zone) is not None:
                pytest.skip(
                    f"this mailbox returned an IANA anchor ({zone}), so there is no "
                    "Windows-named event here to refuse a relative time on"
                )

            with pytest.raises(ValueError, match="is not an IANA zone name"):
                await update_event(
                    sdk, event_id=event_id, start="+745h", end="+746h", config=live_write_config
                )

            after = await get_event(sdk, event_id)
            assert (after["start"], after["end"]) == (before["start"], before["end"])
            assert after["original_start_time_zone"] == zone
        finally:
            await delete_event(sdk, event_id, config=live_write_config)


class TestAPolicyWithoutMailSend:
    """The checks a policy without ``mail_send`` adds, on events nobody else is on (#279).

    An update is sent with the version just read (``If-Match``). Graph must take it for a
    single event, a series and one day of it, or the policy would refuse the user's own
    events. What it refuses is in ``tests/test_live_calendar_mail_gate.py``.
    """

    async def test_the_users_own_events_can_be_changed_and_deleted(
        self, real_graph_client, live_write_config
    ):
        client = real_graph_client.sdk_client
        limited = live_write_config.model_copy(update={"allow_categories": ["calendar_write"]})
        monday = _anchor_monday()
        async with _temporary_event(
            real_graph_client,
            live_write_config,
            start=f"{monday.isoformat()}T17:00:00Z",
            end=f"{monday.isoformat()}T17:30:00Z",
            recurrence={
                "pattern": {"type": "daily", "interval": 1},
                "range": {"type": "numbered", "numberOfOccurrences": 3},
            },
        ) as series_id:
            renamed = LIVE_WRITE_SUBJECT + " renamed"
            await update_event(client, series_id, subject=renamed, config=limited)
            assert (await get_event(client, series_id))["subject"] == renamed

            days = [d.id for d in await _instances(client, series_id, monday, "UTC")]
            await update_event(client, days[0], location="Room 1", config=limited)
            assert (await get_event(client, days[0]))["location"] == "Room 1"
            await delete_event(client, days[1], config=limited)
            assert len(await _instances(client, series_id, monday, "UTC")) == 2

            await update_event(client, series_id, remove_recurrence=True, config=limited)
            assert (await get_event(client, series_id))["type"] == "singleInstance"
            await update_event(
                client,
                series_id,
                start=f"{monday.isoformat()}T18:00:00Z",
                end=f"{monday.isoformat()}T18:30:00Z",
                config=limited,
            )
            assert "18:00" in (await get_event(client, series_id))["start"]
