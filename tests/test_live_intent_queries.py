"""Live query-shape guards for the intent resolver behind outlook_find. Read-only.

Run with: scripts/live-tests.sh live (RELEASING.md 1b), against the project's
test accounts. Deselected by default, so the offline suite and CI never run them.

The offline tests (``test_intent_resolver.py``, ``test_intent_find.py``) assert
what the resolver *sends*. These assert what Graph *does* with it, for every new
``$filter``, ``$orderby`` and ``$search`` shape the resolver builds (contracts
§2.8, §4.5): a loud 400 fails the call, and the quiet failure, a 200 with the
wrong rows, fails an assertion on the rows. Each query is built by the same
helper or constant the resolver uses, so the two cannot drift apart.

They harvest their own fixtures from whatever mailbox is signed in and skip when
it lacks the data an assertion needs. Every request is a read: the live guard
refuses anything else before it leaves (``tests/live_guard.py``).
"""

from __future__ import annotations

import re
from datetime import datetime, timedelta, timezone
from urllib.parse import quote

import pytest

from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import resolver
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.find import find_items
from outlook_mcp.intents.people import parse_time, recipients, sender_of
from outlook_mcp.intents.resolver import open_lookup
from outlook_mcp.intents.selection import MailSelection, search_kql
from outlook_mcp.tools.todo import fetch_all_task_lists

pytestmark = [pytest.mark.live, pytest.mark.asyncio]

NOMATCH_ADDRESS = "zzqqxx-nomatch@example.invalid"
_WORD = re.compile(r"^[A-Za-z]{4,}$")


@pytest.fixture
async def lookup(real_graph_client):
    """A counted lookup over the signed-in mailbox, with room for harvesting."""
    async with open_lookup(
        real_graph_client,
        RequestBudget(200),
        now=datetime.now(timezone.utc),
        zone="UTC",
        signed_in=None,
    ) as found:
        yield found


async def _received(lookup, top: int = 50) -> list[dict]:
    body = await lookup.graph.get(
        "/me/messages",
        {
            "$select": "id,subject,from,receivedDateTime,conversationId,hasAttachments,"
            "internetMessageHeaders",
            "$top": top,
        },
    )
    return [r for r in body.get("value") or [] if sender_of(r)[0]]


def _word_of(text: str | None) -> str | None:
    return next((w for w in (text or "").split() if _WORD.fullmatch(w)), None)


# ── Q1: the sent table ────────────────────────────────────────────────────


async def _q1(lookup, select: str) -> list[dict]:
    body = await lookup.graph.get(
        resolver.SENT_PATH, {"$select": select, "$orderby": "sentDateTime desc", "$top": 100}
    )
    return body.get("value") or []


async def test_q1_sent_items_come_newest_first(lookup):
    """The sent table's query, with the eventMessage cast if Graph takes it (P-SI1),
    and without it if not, exactly as the resolver falls back."""
    try:
        rows = await _q1(lookup, resolver.SENT_SELECT)
    except GraphAPIError as error:
        if error.status_code != 400:
            raise
        rows = await _q1(lookup, resolver.SENT_SELECT_PLAIN)
    if not rows:
        pytest.skip("Sent Items is empty")
    sent = [r.get("sentDateTime") for r in rows if r.get("sentDateTime")]
    assert sent == sorted(sent, reverse=True), "the sent table must read the newest letters"
    assert all("toRecipients" in r for r in rows), "the $select must reach every row"
    folders = {r.get("parentFolderId") for r in rows}
    assert len(folders) == 1 and None not in folders, "every row names the Sent Items folder"
    table = await lookup.sent_table()
    assert table.scanned >= len(rows)
    assert table.sent_folder == folders.pop()


async def test_p_si1_a_meeting_message_type_comes_only_on_meeting_messages(lookup):
    """Where Graph takes the cast, `meetingMessageType` must mark meeting messages and
    nothing else; where it refuses it, the resolver reads without it (skipped here)."""
    try:
        rows = await _q1(lookup, resolver.SENT_SELECT)
    except GraphAPIError as error:
        if error.status_code == 400:
            pytest.skip(
                "P-SI1: Graph refuses the eventMessage cast here; the type and subject decide"
            )
        raise
    typed = [r for r in rows if r.get("meetingMessageType") is not None]
    for row in typed:
        assert "eventmessage" in str(row.get("@odata.type") or "").lower(), row.get("@odata.type")


# ── Q2, Q3: contacts ──────────────────────────────────────────────────────


async def _contacts(lookup) -> list[dict]:
    body = await lookup.graph.get(
        "/me/contacts", {"$select": "id,displayName,emailAddresses", "$top": 50}
    )
    return body.get("value") or []


async def test_q2_contact_search_finds_a_contact_by_name(lookup):
    harvested = [(c, _word_of(c.get("displayName"))) for c in await _contacts(lookup)]
    harvested = [(c, w) for c, w in harvested if w]
    if not harvested:
        pytest.skip("no contact with a plain word in its name")
    contact, word = harvested[0]
    body = await lookup.graph.get(
        "/me/contacts",
        {
            "$search": f'"{word}"',
            "$select": resolver.CONTACT_SEARCH_SELECT,
            "$top": resolver.SEARCH_TOP,
        },
    )
    # Contacts from a search come back with regular ids too; translated, they must be
    # the list's (this is also the unprobed half of P-SR1).
    translated = await resolver._immutable(lookup, body.get("value") or [])
    assert contact["id"] in {c.get("id") for c in translated}


async def test_q3_contact_filter_matches_only_the_exact_address(lookup):
    harvested = [
        (c, (c.get("emailAddresses") or [{}])[0].get("address"))
        for c in await _contacts(lookup)
        if c.get("emailAddresses")
    ]
    harvested = [(c, a) for c, a in harvested if a]
    if not harvested:
        pytest.skip("no contact with an address")
    contact, address = harvested[0]

    async def by_address(value: str) -> set[str]:
        body = await lookup.graph.get(
            "/me/contacts",
            {
                "$filter": f"emailAddresses/any(a:a/address eq '{resolver._literal(value)}')",
                "$select": resolver.CONTACT_EXACT_SELECT,
                "$top": 5,
            },
        )
        return {c.get("id") for c in body.get("value") or []}

    assert contact["id"] in await by_address(address)
    assert await by_address(NOMATCH_ADDRESS) == set()


# ── Q4: people who wrote to the owner ─────────────────────────────────────


async def test_q4_from_search_finds_the_sender(lookup):
    for row in await _received(lookup):
        address, name = sender_of(row)
        word = _word_of(name)
        if word:
            break
    else:
        pytest.skip("no received message whose sender has a plain-word name")
    body = await lookup.graph.get(
        "/me/messages",
        {
            "$search": resolver._q(word, "from:"),
            "$select": "from,receivedDateTime",
            "$top": resolver.SEARCH_TOP,
        },
    )
    hits = body.get("value") or []
    assert hits, f"from:{word} found nothing, though a message from that sender exists"
    assert any(word.casefold() in " ".join(filter(None, sender_of(r))).casefold() for r in hits)


# ── Q5, Q6: first and latest message from an address ──────────────────────


async def test_q5_and_q6_filter_on_the_sender_and_order_both_ways(lookup):
    rows = await _received(lookup)
    if not rows:
        pytest.skip("no received mail")
    # A notice Microsoft puts in the mailbox itself has no headers to read (2026-12-21).
    row = next((r for r in rows if r.get("internetMessageHeaders")), rows[0])
    address = sender_of(row)[0]

    async def one(order: str, select: str) -> dict:
        body = await lookup.graph.get(
            "/me/messages",
            {
                "$filter": resolver._from_filter(address),
                "$orderby": f"receivedDateTime {order}",
                "$top": 1,
                "$select": select,
            },
        )
        found = body.get("value") or []
        assert found, f"the {order} lookup found no message from a sender that has one"
        return found[0]

    first = await one("asc", "id,receivedDateTime")
    latest = await one("desc", resolver.HEADER_SELECT)
    assert sender_of(latest)[0] == address
    # The earliest is no later than any message from them, the harvested one included.
    assert parse_time(first["receivedDateTime"]) <= parse_time(row["receivedDateTime"])
    if "internetMessageHeaders" not in latest:
        # P-F5: a list left the headers out, so the resolver reads the message itself.
        read = await lookup.graph.get(
            f"/me/messages/{latest['id']}", {"$select": resolver.HEADER_SELECT}
        )
        assert "internetMessageHeaders" in read, "the single-message fallback must return headers"


# ── Q7, Q8: older sent mail ───────────────────────────────────────────────


async def test_q7_recipients_search_finds_letters_that_list_the_address(lookup):
    table = await lookup.sent_table()
    if not table.entries:
        pytest.skip("no letters in Sent Items")
    address = max(table.entries.values(), key=lambda e: e.count).address

    async def exact_hits(value: str) -> int:
        body = await lookup.graph.get(
            resolver.SENT_PATH,
            {
                "$search": f'"recipients:{value}"',
                "$select": resolver.RECIPIENTS_SELECT,
                "$top": resolver.SEARCH_TOP,
            },
        )
        return sum(1 for r in body.get("value") or [] if any(a == value for a, _ in recipients(r)))

    assert await exact_hits(address) >= 1
    assert await exact_hits(NOMATCH_ADDRESS) == 0


async def test_q8_to_search_finds_a_recipient_by_name(lookup):
    table = await lookup.sent_table()
    named = [(e, _word_of(e.name)) for e in table.entries.values()]
    named = [(e, w) for e, w in named if w]
    if not named:
        pytest.skip("no recipient with a plain-word name")
    entry, word = named[0]
    body = await lookup.graph.get(
        resolver.SENT_PATH,
        {
            "$search": resolver._q(word, "to:"),
            "$select": resolver.RECIPIENTS_SELECT,
            "$top": resolver.SEARCH_TOP,
        },
    )
    hits = body.get("value") or []
    assert hits, f"to:{word} found no letter, though one was sent to that name"
    assert any(
        word.casefold() in f"{a} {n or ''}".casefold()
        for r in hits
        for a, n in recipients(r, ("toRecipients",))
    )


# ── Message search: the KQL a selection sends (§4.2) ──────────────────────


async def _search(lookup, selection: MailSelection) -> list[dict]:
    """A selection's search, its hits translated to immutable ids as the resolver does:
    live, a `$search` hands back regular ids while lists hand back immutable ones."""
    body = await lookup.graph.get(
        "/me/messages",
        {
            "$search": search_kql(selection),
            "$select": resolver.MESSAGE_SELECT,
            "$top": resolver.SEARCH_TOP,
        },
    )
    return await resolver._immutable(lookup, body.get("value") or [])


async def test_search_ids_are_regular_until_translated_to_the_list_ids(lookup):
    """Live round 1: a `$search` hit's id differs from the same message's list id even
    with the immutable-id preference, and translateExchangeIds maps one to the other.
    If Graph ever returns immutable ids on `$search`, the first assertion says so."""
    for row in await _received(lookup):
        word = _word_of(row.get("subject"))
        if word:
            break
    else:
        pytest.skip("no received message with a plain word in its subject")
    body = await lookup.graph.get(
        "/me/messages",
        {"$search": f'"{word}"', "$select": "id,internetMessageId", "$top": resolver.SEARCH_TOP},
    )
    hits = body.get("value") or []
    assert hits, f"{word!r} found nothing, though a message with it exists"
    assert row["id"] not in {h["id"] for h in hits}, "search ids now match list ids"
    translated = await resolver._immutable(lookup, hits)
    assert row["id"] in {h["id"] for h in translated}
    assert lookup.graph.id_family.family == "immutable"


async def test_a_mailbox_wide_search_skips_deleted_mail_and_the_folder_finds_it(lookup):
    """What find's coverage line says (probe p51, 12-14): `$search` over all mail leaves
    Deleted Items and Junk Email out, and the folder's own search reads them. If Graph ever
    includes them, the last assertion says so and the line should stop excluding them."""
    folder = await lookup.graph.get("/me/mailFolders/deleteditems", {"$select": "id"}, ids=False)
    path = "/me/mailFolders/deleteditems/messages"
    recent = await lookup.graph.get(path, {"$select": "id,subject", "$top": 50})
    words = dict.fromkeys(_word_of(r.get("subject")) for r in recent.get("value") or [])
    query = {"$select": "id,parentFolderId", "$top": resolver.SEARCH_TOP}
    for word in [w for w in words if w][:5]:
        if (await lookup.graph.get(path, {"$search": f'"{word}"', **query})).get("value"):
            break
    else:
        pytest.skip("no deleted message that a search of Deleted Items finds")
    everywhere = await lookup.graph.get("/me/messages", {"$search": f'"{word}"', **query})
    assert folder["id"] not in {r.get("parentFolderId") for r in everywhere.get("value") or []}


async def test_a_search_with_a_sender_returns_only_their_mail(lookup):
    for row in await _received(lookup):
        word = _word_of(row.get("subject"))
        if word:
            break
    else:
        pytest.skip("no received message with a plain word in its subject")
    address = sender_of(row)[0]
    hits = await _search(lookup, MailSelection(words=word, from_=[address]))
    assert row["id"] in {h["id"] for h in hits}, "the harvested message must match itself"
    assert all(sender_of(h)[0] == address for h in hits)


async def test_several_senders_are_one_or_group(lookup):
    rows = await _received(lookup)
    senders = list(dict.fromkeys(sender_of(r)[0] for r in rows))[:2]
    word = next((w for w in (_word_of(r.get("subject")) for r in rows) if w), None)
    if len(senders) < 2 or not word:
        pytest.skip("fewer than two senders, or no plain subject word")
    hits = await _search(lookup, MailSelection(words=word, from_=senders))
    assert all(sender_of(h)[0] in senders for h in hits)


async def test_received_dates_narrow_a_search_to_the_day(lookup):
    for row in await _received(lookup):
        word = _word_of(row.get("subject"))
        when = parse_time(row.get("receivedDateTime"))
        if word and when:
            break
    else:
        pytest.skip("no received message with a subject word and a time")
    hits = await _search(
        lookup, MailSelection(words=word, newer_than=when, older_than=when + timedelta(seconds=1))
    )
    assert row["id"] in {h["id"] for h in hits}, "a message must fall inside its own day"
    for hit in hits:
        received = parse_time(hit.get("receivedDateTime"))
        # The KQL bound is a whole day, widened by one on each side.
        assert received is not None
        assert when - timedelta(days=2) <= received <= when + timedelta(days=2)


async def test_has_attachments_narrows_a_search(lookup):
    for row in await _received(lookup):
        word = _word_of(row.get("subject"))
        if row.get("hasAttachments") and word:
            break
    else:
        pytest.skip("no received message with attachments and a plain subject word")
    hits = await _search(lookup, MailSelection(words=word, has_attachments=True))
    assert row["id"] in {h["id"] for h in hits}
    assert all(h.get("hasAttachments") is True for h in hits)


async def test_p_at1_the_words_search_finds_a_file_by_the_start_of_its_name(lookup):
    """P-AT1, settled live: KQL `attachment:` matches only the start of a file's name,
    and plain words find that too, so find sends the words search alone. This holds
    the part find relies on: a file's first word finds its message."""
    for row in await _received(lookup):
        if not row.get("hasAttachments"):
            continue
        body = await lookup.graph.get(
            f"/me/messages/{quote(row['id'], safe='')}/attachments",
            {"$select": resolver.ATTACHMENT_SELECT},
        )
        names = [a.get("name") for a in body.get("value") or [] if a.get("isInline") is False]
        word = next(
            (
                first
                for n in names
                if (first := (re.split(r"[^A-Za-z]+", n or "") or [""])[0])
                and _WORD.fullmatch(first)
            ),
            None,
        )
        if word:
            break
    else:
        pytest.skip("no received message with a file whose name starts with a plain word")
    hits = await _search(lookup, MailSelection(words=word, has_attachments=True))
    assert row["id"] in {h["id"] for h in hits}, f"{word!r} did not find the file's message"
    assert all(h.get("hasAttachments") is True for h in hits)


# ── A conversation, newest first ──────────────────────────────────────────


async def test_a_conversation_reads_newest_first(lookup):
    rows = await _received(lookup)
    conversation = next((r.get("conversationId") for r in rows if r.get("conversationId")), None)
    if not conversation:
        pytest.skip("no message with a conversation id")
    body = await lookup.graph.get(
        "/me/messages",
        {
            "$filter": resolver._conversation_filter(conversation),
            "$orderby": "receivedDateTime desc",
            "$top": 10,
            "$select": resolver.MESSAGE_SELECT,
        },
    )
    found = body.get("value") or []
    assert found, "the harvested message must be in its own conversation"
    assert all(r.get("conversationId") == conversation for r in found)
    received = [r["receivedDateTime"] for r in found if r.get("receivedDateTime")]
    assert received == sorted(received, reverse=True)


# ── To Do: open tasks (P-H1a) ─────────────────────────────────────────────


async def test_the_open_task_filter_returns_no_completed_task(lookup):
    lists = [
        t
        for t in await fetch_all_task_lists(lookup.sdk)
        if resolver._list_name(t) != "flaggedEmails"
    ]
    if not lists:
        pytest.skip("no task list")
    try:
        body = await lookup.graph.get(
            f"/me/todo/lists/{quote(lists[0].id, safe='')}/tasks",
            {"$filter": "status ne 'completed'", "$top": resolver.TASK_TOP},
            ids=False,
        )
    except GraphAPIError as error:
        if error.status_code == 400:
            pytest.skip("P-H1a: Graph refuses this filter here; the resolver filters locally")
        raise
    assert all(t.get("status") != "completed" for t in body.get("value") or [])


# ── find's listing: no words (1.36.1, §4.3 filter mode) ───────────────────


async def _listed(lookup, selection: MailSelection, limit: int = 25) -> dict:
    """The listing exactly as the resolver sends it (``resolver.listing_query``)."""
    path = "/me/messages"
    if selection.folder:
        path = f"/me/mailFolders/{quote(selection.folder, safe='')}/messages"
    return await lookup.graph.get(path, resolver.listing_query(selection, limit))


def _newest_first(rows: list[dict]) -> bool:
    times = [parse_time(r.get("receivedDateTime")) for r in rows]
    return None not in times and times == sorted(times, reverse=True)


@pytest.mark.parametrize("folder", ["inbox", "junkemail", None])
async def test_a_listing_is_counted_newest_first_and_holds_no_draft(lookup, folder):
    """The floor first (InefficientFilter), `isDraft eq false`, `$orderby` desc and
    `$count` together: Graph takes them, orders the rows and counts them (P-F1). Junk
    is H029's own call; an empty folder still proves the shape and the count."""
    body = await _listed(lookup, MailSelection(folder=folder))
    rows = body.get("value") or []
    count = body.get("@odata.count")
    assert isinstance(count, int) and count >= len(rows), "P-F1: `$count` must count the rows"
    if not rows:
        pytest.skip(f"nothing listed in {folder or 'all mail'} (the query was taken)")
    assert len(rows) <= 26, "$top is the limit and one more"
    assert _newest_first(rows), "a listing must come newest first"
    assert all(r.get("isDraft") is False for r in rows), "drafts are left out by the filter"
    # A notice Microsoft puts in the mailbox itself has none (2026-12-21), so one in ten may.
    bare = [r for r in rows if "internetMessageHeaders" not in r]
    assert len(bare) * 10 <= len(rows), "P-F5: the sender check reads these"


async def test_every_clause_at_once_is_taken_and_keeps_its_message(lookup):
    """InefficientFilter is about the combination (review of #310, S4): both dates, a
    sender, `hasAttachments` and `inferenceClassification` in one filter, built around
    one Inbox message, which must come back, with only rows that meet every clause."""
    rows = (await _listed(lookup, MailSelection(folder="inbox"))).get("value") or []
    rows = [r for r in rows if sender_of(r)[0] and r.get("inferenceClassification")]
    if not rows:
        pytest.skip("no Inbox message with a sender and a tab")
    row = rows[0]
    address = sender_of(row)[0].lower()
    at = parse_time(row["receivedDateTime"])
    selection = MailSelection(
        folder="inbox",
        from_=[address],
        newer_than=at - timedelta(days=1),
        older_than=at + timedelta(seconds=1),
        has_attachments=bool(row.get("hasAttachments")),
        focused=row["inferenceClassification"],
    )
    listed = (await _listed(lookup, selection)).get("value") or []
    assert row["id"] in {r["id"] for r in listed}, "the message the filter was built on"
    for r in listed:
        assert (sender_of(r)[0] or "").lower() == address
        assert selection.newer_than <= parse_time(r["receivedDateTime"]) < selection.older_than
        assert bool(r.get("hasAttachments")) is selection.has_attachments
        assert r.get("inferenceClassification") == selection.focused


async def _search_hits_in_other(lookup, select: str) -> list[dict]:
    """What a `$search` of the Inbox gives for messages a listing has in Other, or skip."""
    other = MailSelection(folder="inbox", focused="other")
    rows = (await _listed(lookup, other, 10)).get("value") or []
    word = next((w for w in (_word_of(r.get("subject")) for r in rows) if w), None)
    if word is None:
        pytest.skip("no mail in Other with a plain word in its subject")
    body = await lookup.graph.get(
        "/me/mailFolders/inbox/messages",
        {
            "$search": search_kql(MailSelection(words=word)),
            "$select": select,
            "$top": resolver.SEARCH_TOP,
        },
    )
    listed = {r["id"] for r in rows}
    hits = await resolver._immutable(lookup, body.get("value") or [])
    hits = [r for r in hits if r["id"] in listed]
    if not hits:
        pytest.skip("the search found none of the messages listed in Other")
    return hits


async def test_a_search_still_says_focused_of_mail_in_other(lookup):
    """Why `words` with `tab` reads each hit by id: a `$search` says "focused" of every
    message, those a listing has in Other too (measured 2026-12-31). A failure here is
    good news, not a fault of ours."""
    hits = await _search_hits_in_other(
        lookup, f"{resolver.SEARCH_MESSAGE_SELECT},{resolver.TAB_SELECT}"
    )
    said = {r.get(resolver.TAB_SELECT) for r in hits}
    assert said == {"focused"}, (
        f"a $search now says {said} of mail in Other. If that is only 'other', Graph gives the "
        "right tab on a search and the workaround can go: the reads by id (resolver._in_tab), "
        "and search rows without `classification` in outlook_search_mail"
    )


async def test_a_search_hits_tab_is_read_by_id(lookup):
    """A `$search` says "focused" of every message, those in Other too (measured
    2026-12-31), so `words` with `tab` reads each hit by id (`resolver._in_tab`). That
    read must agree with a listing of the tab: the message the word came from, listed in
    Other, is found there and not in Focused."""
    hits = await _search_hits_in_other(lookup, resolver.SEARCH_MESSAGE_SELECT)
    kept, unread = await resolver._in_tab(lookup, hits, "other")
    assert unread == 0, "a search hit could not be read by id"
    assert [r["id"] for r in kept] == [r["id"] for r in hits]
    assert await resolver._in_tab(lookup, hits, "focused") == ([], 0)


async def test_a_listings_dates_bound_it_both_ways(lookup):
    rows = (await _listed(lookup, MailSelection(folder="inbox"), 10)).get("value") or []
    times = sorted({parse_time(r["receivedDateTime"]) for r in rows})
    if len(times) < 3:
        pytest.skip("the Inbox has fewer than three distinct receive times")
    low, high = times[0], times[-1]
    body = await _listed(lookup, MailSelection(folder="inbox", newer_than=low, older_than=high))
    listed = [parse_time(r["receivedDateTime"]) for r in body.get("value") or []]
    assert listed, "mail between two Inbox messages' times was not listed"
    assert all(low <= t < high for t in listed), "after is inclusive, before exclusive"
    assert high not in listed


@pytest.mark.parametrize("tab", ["focused", "other"])
async def test_the_tab_clause_keeps_only_that_tab(lookup, tab):
    body = await _listed(lookup, MailSelection(folder="inbox", focused=tab))
    rows = body.get("value") or []
    if not rows:
        pytest.skip(f"no {tab} mail in the Inbox")
    assert all(r.get("inferenceClassification") == tab for r in rows)
    assert _newest_first(rows)


async def test_sender_and_attachment_clauses_narrow_a_listing(lookup):
    rows = (await _listed(lookup, MailSelection(folder="inbox"))).get("value") or []
    senders = [a for a in (sender_of(r)[0] for r in rows) if a]
    if not senders:
        pytest.skip("no Inbox message has a sender address")
    address = senders[0].lower()
    body = await _listed(lookup, MailSelection(folder="inbox", from_=[address]))
    listed = body.get("value") or []
    assert listed, "the sender of an Inbox message listed nothing"
    assert all((sender_of(r)[0] or "").lower() == address for r in listed)
    for flag in (True, False):
        body = await _listed(lookup, MailSelection(folder="inbox", has_attachments=flag))
        assert all(r.get("hasAttachments") is flag for r in body.get("value") or [])


async def test_find_lists_a_folder_and_its_next_page_skips_nothing(real_graph_client):
    """End to end, through the batch with the sent table: the answer, its count from a
    batched `$count`, and the `before` it names for the rest."""
    first = await find_items(
        real_graph_client,
        kind="message",
        folder="inbox",
        limit=3,
        zone="UTC",
        signed_in=None,
        loaded_tools=frozenset(),
    )
    assert first["outcome"] == "answered" and first["graph_requests"] <= 30
    matches = first["sections"][0]
    if not matches["items"]:
        pytest.skip("the Inbox is empty")
    assert matches["total_exact"] is True, "P-F1: a batched `$count` came back"
    before = first["understood"].get("next_before")
    if before is None:
        pytest.skip("the Inbox holds 3 messages or fewer")
    rest = await find_items(
        real_graph_client,
        kind="message",
        folder="inbox",
        before=before,
        limit=3,
        zone="UTC",
        signed_in=None,
        loaded_tools=frozenset(),
    )
    oldest_shown = min(parse_time(i["received"]) for i in matches["items"])
    newest_rest = max(parse_time(i["received"]) for i in rest["sections"][0]["items"])
    assert newest_rest <= oldest_shown, "the next page must start where the first ended"
    shown = {i["id"] for i in matches["items"]}
    repeated = [i for i in rest["sections"][0]["items"] if i["id"] in shown]
    # Only messages from the boundary's own second may show twice.
    assert all(parse_time(i["received"]) == oldest_shown for i in repeated)
    # Skips nothing (review S4): one listing of six holds nothing, newer than the second
    # page's oldest second, that the two pages of three left out.
    if "crowded_second" in first["understood"] or "crowded_second" in rest["understood"]:
        pytest.skip("a second holds more than a page here; the line names it instead")
    six = await find_items(
        real_graph_client,
        kind="message",
        folder="inbox",
        limit=6,
        zone="UTC",
        signed_in=None,
        loaded_tools=frozenset(),
    )
    paged = shown | {i["id"] for i in rest["sections"][0]["items"]}
    floor = min(parse_time(i["received"]) for i in rest["sections"][0]["items"])
    missed = [
        i["id"]
        for i in six["sections"][0]["items"]
        if parse_time(i["received"]) > floor and i["id"] not in paged
    ]
    assert missed == [], "paging by `before` skipped a message"


@pytest.mark.parametrize(
    "args",
    [
        {"kind": "message", "tab": "other", "after": "30d", "limit": 25},
        {"kind": "message", "before": "90d", "limit": 25},
        {"kind": "message", "folder": "junkemail", "limit": 25},
        {"kind": "message", "words": "the", "tab": "other"},
        {"kind": "rule"},
    ],
)
async def test_find_lists_within_its_ceiling(real_graph_client, args):
    env = await find_items(
        real_graph_client, zone="UTC", signed_in=None, loaded_tools=frozenset(), **args
    )
    if "words" in args:  # a search with a tab: checked on what the search returned
        assert env["outcome"] in ("single", "candidates", "nothing_found", "incomplete")
    else:
        assert env["outcome"] in ("answered", "incomplete")
    assert env["graph_requests"] <= 30
    for failure in env["failed_sections"]:
        # Only a mailbox that refuses inbox rules may leave the section unanswered.
        assert args["kind"] == "rule" and failure["reason"] == "not_supported", failure


async def test_an_inbox_listing_marks_mailing_list_mail_and_only_that(real_graph_client):
    """1.37.1 (the 12-12 eval's B023): a listing with no words marks mail that came
    through a mailing list `bulk_sender`, read off the listed rows' own headers (P-F5),
    and leaves the mark off the rest. The test account's Inbox holds the seeded
    newsletters, which carry `List-Unsubscribe`, and mail that doesn't. Up to four
    pages of 25, until both are seen. Counts only: nothing of a message is printed."""
    marked = plain = 0
    before = None
    for _ in range(4):
        env = await find_items(
            real_graph_client,
            kind="message",
            folder="inbox",
            before=before,
            limit=25,
            zone="UTC",
            signed_in=None,
            loaded_tools=frozenset(),
        )
        assert env["outcome"] == "answered" and env["graph_requests"] <= 30
        for item in env["sections"][0]["items"]:
            if "bulk_sender" in {w["code"] for w in item["warnings"]}:
                marked += 1
                # A mark comes only from headers that were read, never guessed.
                assert item["from"]["sender_auth"]["result"] != "not_checked"
            else:
                plain += 1
        before = env["understood"].get("next_before")
        if (marked and plain) or before is None:
            break
    if not marked + plain:
        pytest.skip("the Inbox is empty")
    assert marked, f"no listed Inbox message was marked bulk_sender ({plain} listed)"
    assert plain, f"every listed Inbox message was marked bulk_sender ({marked} listed)"


# ── find, end to end, every kind ──────────────────────────────────────────


@pytest.mark.parametrize(
    "kind", ["person", "message", "thread", "file", "event", "task", "draft", "rule", "folder"]
)
async def test_find_answers_every_kind_within_its_ceiling(real_graph_client, kind):
    words = {"folder": "inbox"}.get(kind, "the")
    env = await find_items(
        real_graph_client,
        kind=kind,
        words=words,
        zone="UTC",
        signed_in=None,
        loaded_tools=frozenset(),
    )
    assert env["tool"] == "outlook_find"
    assert env["outcome"] in ("exact", "single", "candidates", "nothing_found", "incomplete")
    assert env["graph_requests"] <= 30
    for failure in env["failed_sections"]:
        # Only a mailbox that refuses inbox rules may leave the section unanswered.
        assert kind == "rule" and failure["reason"] == "not_supported", failure
