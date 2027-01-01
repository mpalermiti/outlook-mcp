"""Focused or Other on what a ``$search`` returns.

Measured on 2026-12-31: with only the fields of a mail summary in its ``$select``, a
message ``$search`` says ``inferenceClassification: "focused"`` of every message, those in
Other too. With one of ``tests.intent_fakes.MAKES_THE_TAB_RIGHT``, or no ``$select``, every
row is right. ``outlook_search_mail`` asked for the summary alone since 1.23.0, so it
called mail in Other "focused"; the intent tools' searches ask for the recipients, and
were right.

So a search that asks for the field also asks for one that makes it true. The fakes
answer as Graph does.
"""

from __future__ import annotations

import pytest

from outlook_mcp.intents import brief as intent_brief
from outlook_mcp.intents import ids, resolver, transport
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.tools import mail_read
from outlook_mcp.tools.mail_read import list_inbox, search_mail
from tests.intent_fakes import REST, FakeGraph, tells_the_tab
from tests.test_intent_brief import run as brief
from tests.test_intent_find import ids_of, mailbox
from tests.test_intent_find import run as find
from tests.test_intent_open_loops import run as open_loops

TAB = "inferenceClassification"


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    return graph


@pytest.fixture
def box(fake):
    """ "Budget review" (m1) is in Focused, "Budget offer" (m2) in Other."""
    box = mailbox()
    box.received[1][TAB] = "other"
    box.install(fake)
    return box


# ── outlook_search_mail ───────────────────────────────────────────────────


@pytest.mark.parametrize("concise", [False, True])
@pytest.mark.parametrize("folder", [None, "inbox"])
async def test_search_mail_says_which_tab_a_message_is_in(fake, box, folder, concise):
    client = fake.graph_client().sdk_client
    found = await search_mail(client, query="budget", folder=folder, concise=concise)
    tabs = {m["id"].removeprefix(REST): m["classification"] for m in found["messages"]}
    assert (tabs["m1"], tabs["m2"]) == ("focused", "other")
    assert len(fake.searches()) == 1 and fake.counted == 1  # no request beyond the search


async def test_a_search_row_has_a_listing_rows_keys(fake, box):
    """What is asked for to make the tab right is not returned."""
    client = fake.graph_client().sdk_client
    searched = (await search_mail(client, query="budget"))["messages"][0]
    listed = (await list_inbox(client))["messages"][0]
    assert list(searched) == list(listed) and "classification" in searched


def test_search_mail_asks_for_one_field_more_than_its_rows_show():
    """`ccRecipients` alone: the cheapest that makes the tab right. Nothing reads it, so
    it looks like one to trim."""
    assert mail_read.SEARCH_SELECT == mail_read.SUMMARY_SELECT + ",ccRecipients"
    assert tells_the_tab(mail_read.SEARCH_SELECT)
    assert not tells_the_tab(mail_read.SUMMARY_SELECT)


# ── The intent tools ──────────────────────────────────────────────────────


@pytest.mark.parametrize(("tab", "found"), [("focused", ["m1"]), ("other", ["m2"])])
async def test_find_with_words_goes_by_the_tab_the_search_gives(fake, box, tab, found):
    env = await find(fake, box, kind="message", words="budget", tab=tab)
    assert ids_of(env) == found
    (search,) = [s for s in fake.operations if s.search]
    assert TAB in search.params["$select"].split(",") and tells_the_tab(search.params["$select"])


@pytest.mark.parametrize(
    "select",
    [resolver.MESSAGE_SELECT, intent_brief.MESSAGE_SELECT, intent_brief.LETTER_SELECT],
    ids=["find", "brief", "brief-letters"],
)
def test_the_intent_selects_that_ask_for_the_tab_make_it_right(select):
    assert TAB in select.split(",") and tells_the_tab(select)


async def test_no_search_asks_for_the_tab_in_a_way_that_gets_it_wrong(fake, box):
    """Every message search the tools make, and how many of them ask for the tab at all:
    a new one, or a shorter `$select`, is held to the same."""
    client = fake.graph_client().sdk_client
    calls = {
        "search_mail": (lambda: search_mail(client, query="budget"), 1),
        "find message": (lambda: find(fake, box, kind="message", words="budget"), 1),
        "find thread": (lambda: find(fake, box, kind="thread", words="budget"), 1),
        "find file": (lambda: find(fake, box, kind="file", words="budget"), 1),
        "find draft": (lambda: find(fake, box, kind="draft", words="budget"), 1),
        "find person": (lambda: find(fake, box, kind="person", words="jones"), 0),
        "brief person": (lambda: brief(fake, person="sam"), 1),
        "brief meeting": (lambda: brief(fake, meeting="budget sync"), 1),
        "brief topic": (lambda: brief(fake, topic="budget"), 1),
        "open_loops": (lambda: open_loops(fake, words="budget"), 0),
    }
    for name, (call, asking) in calls.items():
        fake.routes.clear()
        box.install(fake)
        fake.seen.clear()
        await call()
        searches = [s for s in fake.operations if s.search and "/contacts" not in s.path]
        assert searches, name
        selects = [s.params.get("$select") for s in searches]
        wanted = [s for s in selects if not s or TAB in s.split(",")]
        assert len(wanted) == asking, name
        assert all(tells_the_tab(s) for s in wanted), name
