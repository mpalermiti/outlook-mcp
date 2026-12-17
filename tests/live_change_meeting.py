"""What the live tests of ``outlook_change_meeting`` share: plan a change and carry it
out as a person would, and read the result back. Not a test file.

Nothing here prints an address: a refusal is reported by its code alone.
"""

from __future__ import annotations

import asyncio
import os
import uuid
import warnings
from datetime import datetime, timedelta, timezone

import pytest
from kiota_abstractions.api_error import APIError

from outlook_mcp.calendar_resolver import event_calendars, still_on
from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import act, change_meeting, many_events, resolver
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.tools.calendar_write import create_event, delete_event
from tests.live_guard import settings_from

TOOLS = frozenset({"outlook_change_meeting", "outlook_carry_out", "outlook_carry_out_far_reaching"})
BODY = "Made by outlook-mcp's live tests. Safe to delete."
EVENT_SELECT = "id,subject,start,attendees,isOrganizer,isCancelled,responseStatus,organizer"
# Seconds to wait for mail to reach the other mailbox.
DELIVERY_WAIT = "240"
DELIVERED = ("--folder", "inbox", "--folder", "junkemail")
# Deleted Items too: Outlook files a meeting message there once a newer one replaces it.
RECEIVED = (*DELIVERED, "--folder", "deleteditems")
EVERYWHERE = (*RECEIVED, "--folder", "sentitems")
# How often a change is planned: Outlook.com can save an event again by itself shortly
# after a write (found live, 7a step 4), and a moved etag refuses the change.
CARRY_TRIES = 3
# How often an event just made is looked for on its calendar, 5 seconds apart.
PLACE_TRIES = 12


def observe(what: str) -> None:
    """Record what a live run showed, without passing or failing on it."""
    warnings.warn(f"live observation: {what}", stacklevel=3)


def pair_address() -> str:
    return settings_from(os.environ).pair


def marker_for(subject: str, what: str) -> str:
    return f"{subject} {what} {uuid.uuid4().hex[:8]}"


def slot(hour: int, days: int = 21) -> datetime:
    """``hour``:00 UTC, three weeks out."""
    day = datetime.now(timezone.utc) + timedelta(days=days)
    return day.replace(hour=hour, minute=0, second=0, microsecond=0)


def typed(moment: datetime) -> str:
    return moment.strftime("%Y-%m-%dT%H:%M")


async def plan(client, config, me, plan_store, event_id: str, do: str, **asked) -> dict:
    return await change_meeting.plan_change(
        client,
        meeting=event_id,
        do=do,
        config=config,
        signed_in=me,
        loaded_tools=TOOLS,
        plan_store=plan_store,
        **asked,
    )


async def carry(client, config, me, plan_store, env: dict) -> dict:
    far = env["plan"]["route"] == "far_reaching"
    return await act.carry_out(
        client,
        tool=act.CARRY_OUT_FAR_REACHING if far else act.CARRY_OUT,
        summary=env["plan"]["says"],
        plan_id=env["plan_id"],
        skip=None,
        config=config,
        account=me,
        plan_store=plan_store,
    )


async def carried(
    client, config, me, plan_store, event_id: str, do: str, *, sends=None, **asked
) -> tuple[dict, dict]:
    """Plan a change and carry it out: (the plan's answer, the run's). A change refused
    because the event was saved since is planned again, as a person would; a refusal
    that sent something fails."""
    before = sends.reserved if sends is not None else None
    for attempt in range(CARRY_TRIES):
        env = await plan(client, config, me, plan_store, event_id, do, **asked)
        assert env["outcome"] == "planned", env["outcome"]
        assert sends is None or sends.reserved == before, "planning sent something"
        try:
            result = await carry(client, config, me, plan_store, env)
        except PlanRefusedError as refused:
            assert sends is None or sends.reserved == before, "a refused change sent something"
            assert refused.code == "plan_changed", refused.code
            observe(f"{do}, try {attempt + 1}: refused ({refused.code})")
            await asyncio.sleep(5)
            continue
        done = result["items"][0]["status"]
        assert done == "done", f"{do}: {done}"
        return env, result
    pytest.fail(f"{do} was refused every time")


async def event(client, event_id: str) -> dict:
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        return await graph.get(f"/me/events/{event_id}", {"$select": EVENT_SELECT})


async def events_titled(client, title: str, day: datetime, days: int = 1) -> list[dict]:
    """The events titled ``title`` from ``day``'s midnight on, oldest first."""
    start = day.replace(hour=0)
    window = {
        "startDateTime": f"{typed(start)}:00Z",
        "endDateTime": f"{typed(start + timedelta(days=days))}:00Z",
        "$select": EVENT_SELECT,
        "$orderby": "start/dateTime",
        "$top": 100,
    }
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        body = await graph.get("/me/calendarView", window)
    return [row for row in body.get("value") or [] if row.get("subject") == title]


async def responses_sent(client, marker: str) -> list[dict]:
    """The account's Sent Items rows for its answers to ``marker``'s meetings, read with
    the sent table's own query."""
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        body = await graph.get(resolver.SENT_PATH, {**resolver._SENT_QUERY, "$top": 25})
    rows = [r for r in body.get("value") or [] if marker in (r.get("subject") or "")]
    return [r for r in rows if r["subject"] != f"{marker} letter"]


async def purge_deleted(client, event_id: str) -> None:
    """Remove a deleted or cancelled event for good. Outlook.com moves one to Deleted
    Items, where ``/me/events`` no longer reaches it (found live, 7a step 4)."""
    messages = client.sdk_client.me.messages
    try:
        await messages.by_message_id(event_id).permanent_delete.post()
    except APIError as error:
        if error.response_status_code != 404:
            raise


async def calendar_is_told(client, config, marker: str, *, daily: bool = False) -> None:
    """Fail here, before anything is sent, if an event named by its id isn't found on the
    default calendar: no plan by id, and no carry-out, would go ahead. One marked event
    nobody else is on, made, read as the tools read it, and removed. With ``daily`` it is a
    series of two days, and each day is named by its own id too."""
    start, title, days = slot(6), f"{marker} placed", 2 if daily else 0
    series = {
        "pattern": {"type": "daily", "interval": 1},
        "range": {
            "type": "numbered",
            "startDate": start.date().isoformat(),
            "numberOfOccurrences": days,
        },
    }
    made = await create_event(
        client.sdk_client,
        subject=title,
        start=f"{typed(start)}:00",
        end=f"{typed(start + timedelta(minutes=30))}:00",
        timezone="UTC",
        body=BODY,
        recurrence=series if daily else None,
        config=config,
    )
    try:
        for _ in range(PLACE_TRIES):
            named = [made["event_id"]]
            if daily:
                named += [row["id"] for row in await events_titled(client, title, start, days)]
            async with IntentGraph(client.credential, RequestBudget(40)) as graph:
                rows = [await graph.get(*many_events.event_read(ref)) for ref in named]
                planning = await event_calendars(graph, rows)
                carrying = await still_on(graph, [(row, None) for row in rows])
            found = planning == [(True, None)] * len(rows) and all(carrying)
            if found and len(named) == 1 + days:
                return
            await asyncio.sleep(5)
        pytest.fail("an event of the account's own was not found on its default calendar")
    finally:
        await delete_event(client.sdk_client, made["event_id"], config=config)
        await purge_deleted(client, made["event_id"])


def only(row: dict, address: str) -> bool:
    """Whether ``address`` is the event's one attendee."""
    there = [(a.get("emailAddress") or {}).get("address") for a in row.get("attendees") or []]
    return [(a or "").casefold() for a in there] == [address.casefold()]


def starts(row: dict, moment: datetime) -> bool:
    return row["start"]["dateTime"].startswith(typed(moment))


def received(
    mailbox, marker: str, kind: str, *, at_least: int = 1, comment: str = ""
) -> list[dict]:
    """The pair's marked messages of one ``meetingMessageType``, waited for, each saying
    whether it holds ``comment``."""
    asked = ("--kind", kind, "--min", str(at_least), "--wait", DELIVERY_WAIT, "--comment", comment)
    return mailbox.run("pair", "find", "--marker", marker, *RECEIVED, *asked)["messages"]
