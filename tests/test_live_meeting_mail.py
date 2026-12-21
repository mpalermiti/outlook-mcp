"""What Graph says about a message that is a meeting invitation. Read-only.

Run with: scripts/live-tests.sh live (RELEASING.md 1b), against the project's
test accounts. Deselected by default, so the offline suite and CI never run them.

A message can be an invitation, an answer or a cancellation, to one meeting or to a
series. Graph keeps both facts on the ``eventMessage`` type, which a ``$select`` on
``/me/messages`` reaches only through a cast. These check that the cast is taken by a
listing and by ``$search``, and that it marks meeting messages and nothing else.
"""

from __future__ import annotations

import re
from datetime import datetime, timezone

import pytest

from outlook_mcp.intents import resolver
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.resolver import open_lookup
from outlook_mcp.meeting_mail import MEETING_SELECT, meeting_of_row
from outlook_mcp.tools.mail_read import read_message, read_messages

pytestmark = [pytest.mark.live, pytest.mark.asyncio]

SELECT = resolver.MESSAGE_SELECT
assert MEETING_SELECT in SELECT
_WORD = re.compile(r"[A-Za-z]{5,}")


@pytest.fixture
async def lookup(real_graph_client):
    async with open_lookup(
        real_graph_client,
        RequestBudget(50),
        now=datetime.now(timezone.utc),
        zone="UTC",
        signed_in=None,
    ) as found:
        yield found


def _is_meeting(row: dict) -> bool:
    return "eventmessage" in str(row.get("@odata.type") or "").lower()


def _says(row: dict) -> tuple:
    """What a row says of its meeting, with nothing of the message itself."""
    return row.get("@odata.type"), row.get("meetingMessageType"), row.get("type")


async def _listed(lookup) -> list[dict]:
    query = {"$select": SELECT, "$orderby": "receivedDateTime desc", "$top": 100}
    return (await lookup.graph.get("/me/messages", query))["value"]


async def test_a_listing_says_which_messages_are_meetings_and_which_are_series(lookup):
    rows = await _listed(lookup)
    meetings = [row for row in rows if _is_meeting(row)]
    print("live observation: listing", len(rows), sorted({str(_says(r)) for r in meetings}))
    if not meetings:
        pytest.skip("no meeting message in the newest 100")

    assert all(row.get("meetingMessageType") for row in meetings)
    assert not [row for row in rows if not _is_meeting(row) and row.get("meetingMessageType")]
    assert not [row for row in rows if not _is_meeting(row) and row.get("type")]


async def test_a_search_says_so_too(lookup):
    """``$search`` ranks and answers by its own rules, so the cast is checked there."""
    invited = [r for r in await _listed(lookup) if r.get("meetingMessageType") == "meetingRequest"]
    checked = 0
    for wanted in invited[:3]:
        word = _WORD.search(wanted.get("subject") or "")
        if word is None:
            continue
        query = {"$search": f'"{word.group()}"', "$select": SELECT, "$top": 25}
        rows = (await lookup.graph.get("/me/messages", query))["value"]
        # A search answers with ids of its own, so the row is known by when it came.
        same = [r for r in rows if r.get("receivedDateTime") == wanted["receivedDateTime"]]
        print("live observation: search", len(rows), [str(_says(r)) for r in same])
        if same:
            assert {_says(r) for r in same} == {_says(wanted)}
            checked += 1
    if not checked:
        pytest.skip("no invitation that a search finds")


async def test_an_opened_message_says_so_whichever_way_it_is_read(lookup, real_graph_client):
    """``outlook_read_message`` alone, with the sender check (which sends a ``$select``, so
    the cast), and in a batch: an invitation says what it is, and a letter says nothing.
    The cast must also be taken by a read of a message that is no meeting."""
    rows = await _listed(lookup)
    invitation = next((r for r in rows if r.get("meetingMessageType") == "meetingRequest"), None)
    letter = next((r for r in rows if not _is_meeting(r)), None)
    if invitation is None or letter is None:
        pytest.skip("needs an invitation and a letter in the newest 100")

    for row, says in ((invitation, meeting_of_row(invitation)), (letter, None)):
        for check in (False, True):
            one = await read_message(
                real_graph_client.sdk_client, row["id"], concise=True, include_sender_auth=check
            )
            many = await read_messages(
                real_graph_client, [row["id"]], concise=True, include_sender_auth=check
            )
            assert many["failed"] == 0, many["failures"]
            print("live observation: opened, sender check", check, one.get("meeting"))
            assert one.get("meeting") == many["messages"][0].get("meeting") == says
