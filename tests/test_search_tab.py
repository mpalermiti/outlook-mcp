"""Focused or Other, and a ``$search``.

Measured on 2026-12-31: a message ``$search`` answers ``inferenceClassification:
"focused"`` for every message, those in Other too. A listing and a read by id say what is
so. So nothing may report the field, or decide on it, as a search row gives it:

- ``outlook_search_mail`` leaves ``classification`` out of its rows;
- ``outlook_find`` with words and a ``tab`` reads it by id, for the rows left after every
  other check.

The fakes do as Graph does: a search says "focused" whatever the message, and a read by id
tells the truth.
"""

from __future__ import annotations

import json

import pytest

from outlook_mcp.intents import budget, ids, transport
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.tools.mail_read import list_inbox, search_mail
from tests.intent_fakes import FakeGraph, error, letter, received
from tests.test_intent_brief import run as brief
from tests.test_intent_find import ids_of, mailbox
from tests.test_intent_find import run as find
from tests.test_intent_open_loops import run as open_loops
from tests.test_search_cursor_reaches_the_wire import _graph, _query

READ = {"$select": "inferenceClassification"}


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    return graph


# ── outlook_search_mail ───────────────────────────────────────────────────


def _rows() -> dict:
    """What Graph answers a search with: "focused", always."""
    row = {"subject": "s", "receivedDateTime": "2026-01-01T00:00:00Z"}
    return {"value": [{"id": f"m{n}", **row, "inferenceClassification": "focused"} for n in (1, 2)]}


@pytest.mark.parametrize("concise", [False, True])
async def test_search_mail_reports_no_classification(concise):
    """Left out rather than empty, and not asked for: no more requests than before."""
    client, sent = _graph([_rows()])
    found = await search_mail(client, query="budget", concise=concise)
    assert [m["id"] for m in found["messages"]] == ["m1", "m2"]
    assert not [m for m in found["messages"] if "classification" in m]
    assert len(sent) == 1
    assert "inferenceClassification" not in _query(sent[0])["$select"][0].split(",")


async def test_a_search_row_is_otherwise_a_listing_row():
    client, _ = _graph([_rows(), _rows()])
    (searched, _), (listed, _) = (
        (await search_mail(client, query="budget"))["messages"],
        (await list_inbox(client))["messages"],
    )
    assert listed["classification"] == "focused"  # a listing tells the truth
    assert list(searched) == [key for key in listed if key != "classification"]


# ── outlook_find: words and a tab ─────────────────────────────────────────


def _in_other(box, *message_ids: str):
    for row in box.received:
        if row["id"] in message_ids:
            row["inferenceClassification"] = "other"
    return box


def _tab_reads(fake) -> list[str]:
    """The messages whose tab was read by id, in order."""
    return [s.path.rsplit("/", 1)[1] for s in fake.operations if s.params == READ]


async def test_words_and_other_find_what_is_in_other(fake):
    env = await find(fake, _in_other(mailbox(), "m2"), kind="message", words="budget", tab="other")
    assert ids_of(env) == ["m2"]
    assert "not_searched" not in env["understood"] and env["partial"] is False


async def test_words_and_focused_leave_out_what_is_in_other(fake):
    env = await find(
        fake, _in_other(mailbox(), "m2"), kind="message", words="budget", tab="focused"
    )
    assert ids_of(env) == ["m1"] and env["sections"][0]["total"] == 1


async def test_only_what_is_left_after_every_other_check_is_read(fake):
    """By id, in the ids the answer hands out, and one counted request for each."""
    box = _in_other(mailbox(), "m2")
    box.received.append(received("m9", "sam.jones@example.com", "Budget old", when="2025-01-05"))
    args = {"kind": "message", "words": "budget", "folder": "inbox", "after": "2026-11-01"}
    plain = await find(fake, box, **args)
    assert _tab_reads(fake) == []
    fake.routes.clear()
    fake.seen.clear()
    env = await find(fake, box, **args, tab="other")
    assert sorted(_tab_reads(fake)) == ["m1", "m2"]  # not the old one, nor the draft
    assert env["graph_requests"] == plain["graph_requests"] + 2
    fake.routes.clear()
    fake.seen.clear()
    await find(fake, box, **args, tab="other", sender="stranger@unknown.example")
    assert _tab_reads(fake) == ["m2"]


async def test_a_listing_reads_nothing_by_id(fake):
    env = await find(fake, _in_other(mailbox(), "m2"), kind="message", words=None, tab="other")
    assert ids_of(env) == ["m2"] and _tab_reads(fake) == []


@pytest.mark.parametrize(
    "answer",
    [
        error(404, "ErrorItemNotFound"),
        error(403, "ErrorAccessDenied"),
        {"id": "m2"},
        {"id": "m2", "inferenceClassification": "junk"},
    ],
    ids=["gone", "failed", "no-field", "unknown"],
)
@pytest.mark.parametrize("tab", ["focused", "other"])
async def test_a_tab_that_cant_be_read_is_never_guessed(fake, answer, tab):
    """The message is in neither tab, and the answer says that it is not whole."""
    box = mailbox()
    box.install(fake)
    truth = box._message

    def message(seen, match):
        return answer if seen.params == READ and "m2" in seen.path else truth(seen, match)

    box._message = message
    env = await find(fake, box, kind="message", words="budget", tab=tab)
    assert ids_of(env) == (["m1"] if tab == "focused" else [])
    assert env["outcome"] == ("candidates" if tab == "focused" else "incomplete")
    (left,) = env["understood"]["not_searched"]
    assert left == "1 matching message whose tab (Focused or Other) wasn't read"
    assert env["sections"][0]["total_exact"] is False
    assert "Complete" not in env["coverage"]


async def test_the_reads_stay_within_what_the_call_may_make(fake, monkeypatch):
    """The best matches are read first; the rest are counted as not read."""
    box = mailbox()
    box.received += [
        received(
            f"b{n:02}", "sam.jones@example.com", "Budget", when=f"2026-11-{n + 1:02}T08:00:00Z"
        )
        for n in range(20)
    ]
    args = {"kind": "message", "words": "budget", "tab": "focused"}
    whole = await find(fake, box, **args)
    assert whole["graph_requests"] <= budget.CEILINGS["outlook_find"]
    assert "not_searched" not in whole["understood"] and len(_tab_reads(fake)) == 22
    fake.routes.clear()
    fake.seen.clear()
    monkeypatch.setitem(budget.CEILINGS, "outlook_find", whole["graph_requests"] - 15)
    env = await find(fake, box, **args)
    # Every one names the search whole and is from someone written to, but for m2: newest first.
    assert _tab_reads(fake) == ["m1", "b19", "b18", "b17", "b16", "b15", "b14"]
    assert env["graph_requests"] == whole["graph_requests"] - 15
    assert env["understood"]["not_searched"] == [
        "15 matching messages whose tab (Focused or Other) wasn't read"
    ]
    assert env["sections"][0]["total"] == 7 and env["sections"][0]["total_exact"] is False


@pytest.mark.parametrize("confirmed, read", [("by no reply", 24), ("but not in a batch", 23)])
async def test_a_read_by_id_is_one_request_where_ids_are_not_confirmed(fake, confirmed, read):
    """A batched read whose reply doesn't confirm immutable ids is made again alone when
    its ids are handed out. Neither the tab's nor the headers' are, so neither is: made
    twice, they would pass what the call may make, and lose every match. Where only a
    batch doesn't confirm them, the sent table's first page is read twice and the search's
    ids are translated, which leaves room for one tab fewer: the answer says so."""
    if confirmed == "by no reply":
        fake.preference_applied = None
    else:
        fake.batch_preference_applied = False
    box = mailbox()
    box.sent = [letter(["sam.jones@example.com"], sent="2026-11-20T10:00:00Z")] * 250  # three pages
    box.received = [
        received(
            f"b{n:02}", "sam.jones@example.com", "Budget", when=f"2026-11-{n + 1:02}T08:00:00Z"
        )
        for n in range(24)
    ]
    del box.received[-1]["internetMessageHeaders"]  # the newest: shown first
    env = await find(fake, box, kind="message", words="budget", tab="focused")
    assert env["sections"][0]["status"] == "ok" and env["outcome"] == "candidates"
    assert env["sections"][0]["total"] == len(_tab_reads(fake)) == read
    unread = ["1 matching message whose tab (Focused or Other) wasn't read"]
    assert env["understood"].get("not_searched") == (None if read == 24 else unread)
    assert env["graph_requests"] == budget.CEILINGS["outlook_find"]


async def test_the_header_reads_keep_their_share(fake, monkeypatch):
    """Rows that came without their headers need a read for the sender check as well."""
    box = mailbox()
    box.headers_on_lists = False
    whole = await find(fake, box, kind="message", words="budget", tab="focused")
    checked = [s for s in fake.operations if "internetMessageHeaders" in json.dumps(s.params)]
    assert [s for s in checked if not s.search and s.path.startswith("/me/messages/")]
    fake.routes.clear()
    fake.seen.clear()
    monkeypatch.setitem(budget.CEILINGS, "outlook_find", whole["graph_requests"] - 1)
    env = await find(fake, box, kind="message", words="budget", tab="focused")
    assert env["sections"][0]["status"] == "ok" and env["understood"]["not_searched"]


# ── No search asks for the field ──────────────────────────────────────────


async def test_no_intent_search_asks_for_the_field(fake):
    """A value that is wrong is not fetched, so nothing can come to trust it."""
    calls = [
        *(lambda k=k: find(fake, kind=k, words="budget") for k in ("message", "thread", "file")),
        lambda: find(fake, kind="draft", words="budget"),
        lambda: find(fake, kind="person", words="jones"),
        lambda: brief(fake, person="sam"),
        lambda: brief(fake, meeting="budget sync"),
        lambda: brief(fake, topic="budget"),
        lambda: open_loops(fake, words="budget"),
    ]
    searches = 0
    for call in calls:
        fake.routes.clear()
        fake.seen.clear()
        await call()
        for sent in (s for s in fake.operations if s.search):
            searches += 1
            assert "inferenceClassification" not in (sent.params.get("$select") or "").split(",")
    assert searches >= len(calls)
