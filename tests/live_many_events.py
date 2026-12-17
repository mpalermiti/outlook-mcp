"""What the live tests of the plans over many events share (7b-2 step 4):
``outlook_answer_invites`` and ``outlook_clear_time``. Not a test file.

Nothing here prints an address.
"""

from __future__ import annotations

import asyncio
from collections.abc import Awaitable, Callable
from datetime import datetime, timezone

import pytest

from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import resolver
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.transport import IntentGraph
from tests import live_change_meeting as live

TOOLS = live.TOOLS | {"outlook_answer_invites", "outlook_clear_time"}
NO_RESPONSE_WAIT = live.DELIVERY_WAIT  # as long as a sent one is given to arrive
LETTER_TRIES = 12  # 5 seconds apart
# PR_MESSAGE_FLAGS without "unsent": an item made in a folder that is no draft.
NOT_A_DRAFT = [{"id": "Integer 0x0E07", "value": "1"}]


async def knows(client, me: str, address: str) -> bool:
    """Whether the sent table holds a letter to ``address``, as the tools read it."""
    async with resolver.open_lookup(
        client, RequestBudget(10), now=datetime.now(timezone.utc), zone="UTC", signed_in=me
    ) as lookup:
        return (await lookup.sent_table()).get(address.casefold()) is not None


async def make_known(client, me: str, marker: str, address: str) -> None:
    """Put a letter to ``address`` in Sent Items without sending one, unless one is there:
    only someone written to is answered in bulk (§2.5). The attendee's file shows a letter
    really sent makes them known. Run before any send, so a failure here costs none."""
    if await knows(client, me, address):
        live.observe("a letter to the pair was in Sent Items already")
        return
    letter = {
        "subject": f"{marker} letter",
        "body": {"contentType": "Text", "content": live.BODY},
        "toRecipients": [{"emailAddress": {"address": address}}],
        "singleValueExtendedProperties": NOT_A_DRAFT,
    }
    async with IntentGraph(client.credential, RequestBudget(5)) as graph:
        await graph.write("POST", "/me/mailFolders/sentitems/messages", letter)
    for _ in range(LETTER_TRIES):
        if await knows(client, me, address):
            return
        await asyncio.sleep(5)
    pytest.fail("a letter put in Sent Items never made the pair someone written to")


def invite(mailbox, sends, account: str, marker: str, hour: int, daily: int = 1) -> None:
    """One invitation from the pair to the main account, counted first: to one meeting, or
    to a series of ``daily`` days."""
    sends.authorize("the pair's invitation", [account], to=account)
    asked = ("--marker", marker, "--hour", str(hour), "--daily", str(daily), "--allow-send")
    mailbox.run("pair", "invite", *asked)


def call_off(mailbox, sends, account: str, marker: str) -> None:
    """The pair cancels one of its marked meetings, counted first."""
    sends.authorize("the pair's cancellation", [account], to=account)
    mailbox.run("pair", "cancel-invite", "--marker", marker, "--allow-send")


async def invitations(client, markers: list[str]) -> list[dict]:
    """The pair's invitations on the main account's calendar, in ``markers``' order, once
    every one is there."""
    for _ in range(int(live.DELIVERY_WAIT) // 10):
        found = [await live.events_titled(client, m, live.slot(0)) for m in markers]
        if all(found):
            single = all(len(rows) == 1 and rows[0]["isOrganizer"] is False for rows in found)
            assert single, "that isn't one invitation each"
            return [rows[0] for rows in found]
        await asyncio.sleep(10)
    missing = sum(1 for rows in found if not rows)
    pytest.fail(
        f"{missing} of the pair's {len(markers)} invitations made no event on the account's "
        "calendar: Outlook.com files a new sender's invitation in Junk Email without one. Mark "
        "the pair's mail as not junk in the account's mailbox, then run again."
    )


def pair_holds(mailbox, marker: str, *wait: str) -> tuple[int, list[str], dict[str, str]]:
    """What the pair holds that a response would change: how many messages, marked or not;
    the kinds of the marked ones; and the main account's answer on each marked meeting."""
    found = mailbox.run("pair", "find", "--marker", marker, *live.RECEIVED, *wait)["messages"]
    meetings = mailbox.run("pair", "events", "--marker", marker)["events"]
    answers = {}
    for meeting in meetings:
        if meeting["is_organizer"]:
            got = next(a["response"] for a in meeting["attendees"] if a["who"] == "account")
            answers[meeting["subject"]] = "none" if got in (None, "notResponded") else got
    return (
        mailbox.run("pair", "count", *live.RECEIVED)["count"],
        sorted(m["meeting_message_type"] or "letter" for m in found),
        answers,
    )


def nothing_came(mailbox, marker: str, before: tuple[int, list[str], dict[str, str]]) -> None:
    """After as long as a sent response is given to arrive, the pair holds what it did."""
    one_more = ("--min", str(len(before[1]) + 1), "--wait", NO_RESPONSE_WAIT)
    count, kinds, answers = pair_holds(mailbox, marker, *one_more)
    assert kinds == before[1], f"a response reached the pair: {kinds}, was {before[1]}"
    assert count == before[0], "a message reached the pair"
    assert answers == before[2], f"the pair's meetings show {sorted(answers.values())}"


async def carried(
    run: tuple,
    planned: Callable[[], Awaitable[dict]],
    approve: Callable[[dict], None],
    sends,
) -> tuple[dict, dict]:
    """Plan, look the plan over as a person would (``approve``), and carry it out: (the
    plan's answer, the run's). One refused because an event was saved since is planned
    again; a refusal that sent something fails."""
    before = sends.reserved
    for attempt in range(live.CARRY_TRIES):
        env = await planned()
        assert env["outcome"] == "planned", env["outcome"]
        assert sends.reserved == before, "planning sent something"
        approve(env)
        try:
            result = await live.carry(*run, env)
        except PlanRefusedError as refused:
            assert sends.reserved == before, "a refused plan sent something"
            assert refused.code == "plan_changed", refused.code
            live.observe(f"try {attempt + 1}: refused ({refused.code})")
            await asyncio.sleep(5)
            continue
        # Why, for one that isn't done: its code and the start of its message.
        why = [
            (number, item["status"], item.get("code"), str(item.get("message"))[:200])
            for number, item in enumerate(result["items"], 1)
            if item["status"] != "done"
        ]
        assert not why, f"{len(why)} of {len(result['items'])} not done: {why}"
        return env, result
    pytest.fail("the plan was refused every time")


def planned_events(env: dict, section: str) -> list[str]:
    """The titles a plan's answer lists, in the order ``skip`` numbers them."""
    (listed,) = [s for s in env["sections"] if s["name"] == section]
    return [item["others_wrote"]["subject"] for item in listed["items"]]


async def occurrences(client, title: str, count: int) -> list[dict]:
    """The days of the pair's series, oldest first, once every one is on the calendar."""
    found: list[dict] = []
    for _ in range(int(live.DELIVERY_WAIT) // 10):
        found = await live.events_titled(client, title, live.slot(0), days=count)
        if len(found) == count:
            assert all(row["isOrganizer"] is False for row in found), "not the pair's"
            return found
        await asyncio.sleep(10)
    pytest.fail(
        f"{len(found)} of the series' {count} days are on the account's calendar. If none is, "
        "the invitation went to Junk Email: mark the pair's mail as not junk, then run again."
    )
