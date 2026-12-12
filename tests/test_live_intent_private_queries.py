"""Live query-shape guards for the private intent tools' reads. Read-only.

    scripts/live-tests.sh live -- tests/test_live_intent_private_queries.py

The offline tests (``test_intent_follow_up_marker.py``, ``test_intent_save_contact.py``)
assert what each tool sends. These assert what Graph does with it, for every
``$filter`` and ``$orderby`` they build (review of #298, S6): a loud 400 fails the
call, and the quiet failure, a 200 with the wrong rows, fails an assertion on the
rows. Each query is built from the helper or constant the tool uses, so the two
cannot drift apart.

They read whatever mailbox is signed in and skip when it lacks the data an assertion
needs. Every request is a read: the live guard refuses anything else before it
leaves (``tests/live_guard.py``).
"""

from __future__ import annotations

from datetime import datetime, timezone

import pytest

from outlook_mcp.intents import draft_summary, flags, follow_up, save_contact
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.people import parse_time, recipients
from outlook_mcp.intents.resolver import open_lookup

pytestmark = [pytest.mark.live, pytest.mark.asyncio]


@pytest.fixture
async def lookup(real_graph_client):
    async with open_lookup(
        real_graph_client,
        RequestBudget(40),
        now=datetime.now(timezone.utc),
        zone="UTC",
        signed_in=None,
    ) as found:
        yield found


async def _a_conversation(lookup) -> str:
    body = await lookup.graph.get(
        "/me/mailFolders/inbox/messages", {"$top": 10, "$select": "id,conversationId"}
    )
    for row in body.get("value") or []:
        if isinstance(row.get("conversationId"), str):
            return row["conversationId"]
    pytest.skip("The Inbox has no message to read a conversation from")


async def test_follow_up_reads_a_conversations_newest_mail(lookup):
    """The thread form's latest-message read: the floor first, then the conversation,
    newest first, with follow_up's `$select`."""
    conversation = await _a_conversation(lookup)
    body = await lookup.graph.get(
        "/me/messages",
        {
            "$filter": follow_up._conversation(conversation, open_only=False),
            "$orderby": "receivedDateTime desc",
            "$top": follow_up.THREAD_TOP,
            "$select": follow_up.MESSAGE_SELECT,
        },
    )
    rows = body.get("value") or []
    assert rows, "the conversation the Inbox message is in came back empty"
    assert all(r.get("conversationId") == conversation for r in rows)
    times = [parse_time(r.get("receivedDateTime")) for r in rows]
    assert times == sorted(times, reverse=True)
    assert all("flag" in r and "parentFolderId" in r for r in rows)


async def test_follow_up_reads_a_conversations_open_flags(lookup):
    """The thread form's open-flag read: the conversation clause and F1's flag clause
    together, with the order-by. Every row it returns must be an open flag of that
    conversation; one flagged message, if the mailbox has any, must be found."""
    body = await lookup.graph.get(
        "/me/messages",
        {
            "$filter": flags.F1_FILTER,
            "$orderby": "receivedDateTime desc",
            "$top": 1,
            "$select": "id,conversationId",
        },
    )
    flagged = [r for r in body.get("value") or [] if isinstance(r.get("conversationId"), str)]
    conversation = flagged[0]["conversationId"] if flagged else await _a_conversation(lookup)
    rows = await follow_up._thread_rows(
        lookup, conversation, open_only=True, top=follow_up.OPEN_FLAGS_MAX + 1
    )
    assert all(r.get("conversationId") == conversation for r in rows)
    assert all((r.get("flag") or {}).get("flagStatus") == "flagged" for r in rows)
    if flagged:
        assert flagged[0]["id"] in {r["id"] for r in rows}


async def test_follow_up_tells_junk_and_deleted_items_apart(lookup):
    found = await flags.not_reply_folders(lookup)
    assert found is not None and len(found) == 2


async def test_save_contact_looks_up_an_address_with_its_select(lookup):
    """Q3 (§2.6) with save_contact's `$select`: every field an update compares and keeps."""
    body = await lookup.graph.get("/me/contacts", {"$top": 25, "$select": "emailAddresses"})
    address = next(
        (
            a
            for c in body.get("value") or []
            for a, _ in recipients(
                {"toRecipients": [{"emailAddress": e} for e in c.get("emailAddresses") or []]}
            )
        ),
        None,
    )
    if address is None:
        pytest.skip("No saved contact has an address to look up")
    found = await lookup.graph.get(
        "/me/contacts",
        {
            "$filter": save_contact.address_filter(address),
            "$select": save_contact.CONTACT_SELECT,
            "$top": save_contact.CANDIDATES,
        },
    )
    rows = found.get("value") or []
    assert rows, "a saved contact's own address found nothing"
    assert all(
        address in {str(e.get("address", "")).lower() for e in r.get("emailAddresses") or []}
        for r in rows
    )
    assert all("@odata.etag" in r for r in rows), "an update needs the etag it read"


# ── compose's read-back and outlook_send's reads (7b step 1, §9.3 step 3) ─


async def _a_message(lookup) -> str:
    """A message to read the draft-shaped query on: one in Drafts, else in the Inbox.
    The query reads any message the same way; nothing is written."""
    for folder in ("drafts", "inbox"):
        body = await lookup.graph.get(
            f"/me/mailFolders/{folder}/messages", {"$top": 1, "$select": "id"}
        )
        for row in body.get("value") or []:
            return row["id"]
    pytest.skip("Neither Drafts nor the Inbox has a message to read")


async def test_the_draft_read_and_its_expand_filter_are_accepted(lookup):
    """The `$expand` of three hidden properties joined by `or`, with send's `$select` and
    the body as HTML: Graph must take the filter (a 400 would refuse every send) and
    answer the fields the summary reads, the body as HTML."""
    message_id = await _a_message(lookup)
    (path, params), (files_path, files_params) = draft_summary.draft_reads(message_id)
    row, files, drafts_folder = await lookup.graph.get_many(
        [(path, params), (files_path, files_params), draft_summary.DRAFTS_READ],
        ids=False,
        prefer=draft_summary.HTML,
    )
    for answer in (row, files, drafts_folder):
        assert isinstance(answer, dict), answer
    for field in ("isDraft", "parentFolderId", "subject", "toRecipients", "body", "bodyPreview"):
        assert field in row, field
    assert row["body"]["contentType"].lower() == "html"
    # A property the message doesn't hold is left out, never an error.
    for prop in row.get("singleValueExtendedProperties") or []:
        assert prop["id"].casefold() in {
            draft_summary.SEND_PROPERTY_ID.casefold(),
            draft_summary.COMPOSE_PROPERTY_ID.casefold(),
            draft_summary.SEND_TIME_PROPERTY_ID.casefold(),
        }
    assert isinstance(files.get("value"), list)
    for attachment in files["value"]:
        for field in ("@odata.type", "id", "name", "size", "contentType", "isInline"):
            assert field in attachment, field
    assert drafts_folder.get("id")


async def test_the_body_and_its_preview_read_the_same_twice(lookup):
    """The text check hashes the body as Graph gives it: two reads of one message must
    give the same body and preview, or every send would refuse (§12.7, live)."""
    message_id = await _a_message(lookup)
    (path, params), _ = draft_summary.draft_reads(message_id)
    first = await lookup.graph.get(path, params, ids=False, prefer=draft_summary.HTML)
    second = await lookup.graph.get(path, params, ids=False, prefer=draft_summary.HTML)
    # Compared by their checks and lengths, so a failure never prints a real message's
    # text (review of #311, N9).
    checks = [draft_summary.text_check(r["body"]["content"]) for r in (first, second)]
    assert checks[0] == checks[1], "the body read differently twice"
    previews = [len(r["bodyPreview"]) for r in (first, second)]
    same = first["bodyPreview"] == second["bodyPreview"]
    assert same, f"the preview read differently twice ({previews[0]} and {previews[1]} chars)"
    assert first["body"]["contentType"] == second["body"]["contentType"]
