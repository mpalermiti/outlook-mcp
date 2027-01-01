"""Structured mail selection, search mode (contracts §4): the KQL ``find`` sends.

``find`` always has words, so it always searches. Search mode sends ``$search``
alone: whether Graph accepts it next to ``$filter`` or ``$orderby`` on messages is
unsettled (probes P-F2a/b), so every field is written as KQL, and anything KQL
says only roughly (dates, to the day) is checked again on what comes back. The
agent's words can only narrow the search: quotes, parentheses and the KQL
operators are taken out, so nothing in them can widen it past the sender or the
dates.
"""

from datetime import datetime, timezone

import pytest

from outlook_mcp.intents.selection import (
    MailSelection,
    filter_query,
    kql_words,
    matches_locally,
    search_kql,
)

UTC = timezone.utc


def test_words_alone():
    assert search_kql(MailSelection(words="budget report")) == '"budget report"'


def test_every_field_in_order():
    selection = MailSelection(
        words="budget",
        from_=["sam@example.com"],
        newer_than=datetime(2026, 11, 10, 8, tzinfo=UTC),
        older_than=datetime(2026, 11, 20, 23, tzinfo=UTC),
        has_attachments=True,
    )
    assert search_kql(selection) == (
        '"budget from:sam@example.com received>=2026-11-09 AND received<=2026-11-21 '
        'hasAttachments:true"'
    )


def test_two_date_bounds_are_joined_with_and():
    """Live session 2: KQL ORs two restrictions on one property joined by a space, so
    `received>=X received<=Y` bounds nothing. An explicit AND makes both hold; one bound
    needs no join."""
    both = MailSelection(
        words="x",
        newer_than=datetime(2026, 11, 17, tzinfo=UTC),
        older_than=datetime(2026, 11, 17, 12, tzinfo=UTC),
    )
    assert search_kql(both) == '"x received>=2026-11-16 AND received<=2026-11-18"'
    after = MailSelection(words="x", newer_than=datetime(2026, 11, 17, tzinfo=UTC))
    assert search_kql(after) == '"x received>=2026-11-16"'
    before = MailSelection(words="x", older_than=datetime(2026, 11, 17, tzinfo=UTC))
    assert search_kql(before) == '"x received<=2026-11-18"'


def test_several_senders_are_one_or_group():
    selection = MailSelection(words="plan", from_=["a@example.com", "b@example.org"])
    assert search_kql(selection) == '"plan (from:a@example.com OR from:b@example.org)"'


def test_dates_are_widened_a_day_each_side():
    # KQL dates are whole days in a zone Graph does not state, so the query asks for
    # a day more on each side and the exact bound is applied to what comes back.
    selection = MailSelection(words="x", newer_than=datetime(2026, 1, 1, 0, 0, tzinfo=UTC))
    assert search_kql(selection) == '"x received>=2025-12-31"'


def test_has_attachments_false_is_checked_locally_only():
    assert search_kql(MailSelection(words="x", has_attachments=False)) == '"x"'


@pytest.mark.parametrize(
    ("words", "kept"),
    [
        ('budget" OR from:evil@example.com', "budget from:evil@example.com"),
        ("x) OR (y", "x y"),
        ("a AND b NOT c NEAR d", "a b c d"),
        ("cats and dogs or birds", "cats and dogs or birds"),
        ("subject:budget", "subject:budget"),
        ("pay*ment & co | x !", "payment co x"),
    ],
)
def test_the_words_cannot_widen_the_search(words, kept):
    assert kql_words(words) == kept


def test_words_that_leave_nothing_are_refused():
    with pytest.raises(ValueError, match="nothing to search"):
        search_kql(MailSelection(words='" OR ( )'))


def test_a_selection_without_words_is_not_a_search():
    with pytest.raises(ValueError):
        search_kql(MailSelection(words=None))


def test_a_sender_must_be_an_address():
    with pytest.raises(ValueError):
        search_kql(MailSelection(words="x", from_=["sam jones"]))


def _row(received="2026-11-15T10:00:00Z", sender="sam@example.com", attachments=True):
    return {
        "id": "m1",
        "receivedDateTime": received,
        "from": {"emailAddress": {"address": sender, "name": "Sam"}},
        "hasAttachments": attachments,
    }


def test_the_local_check_applies_the_exact_bounds():
    selection = MailSelection(
        words="x",
        newer_than=datetime(2026, 11, 15, 10, tzinfo=UTC),
        older_than=datetime(2026, 11, 15, 11, tzinfo=UTC),
    )
    assert matches_locally(_row("2026-11-15T10:00:00Z"), selection)
    assert not matches_locally(_row("2026-11-15T09:59:59Z"), selection)
    assert not matches_locally(_row("2026-11-15T11:00:00Z"), selection)
    assert not matches_locally(_row(received=None), selection)


def test_the_local_check_applies_the_sender_and_attachments():
    selection = MailSelection(words="x", from_=["SAM@example.com"], has_attachments=True)
    assert matches_locally(_row(), selection)
    assert not matches_locally(_row(sender="pam@example.com"), selection)
    assert not matches_locally(_row(attachments=False), selection)
    assert matches_locally(_row(attachments=False), MailSelection(words="x", has_attachments=False))


def test_the_echo_names_the_mode_and_the_query():
    selection = MailSelection(words="budget", from_=["sam@example.com"], folder="inbox")
    echo = selection.echo()
    assert echo == {
        "mode": "search",
        "words": "budget",
        "folder": "inbox",
        "from": ["sam@example.com"],
        "newer_than": None,
        "older_than": None,
        "has_attachments": None,
        "focused": None,
        "query": '"budget from:sam@example.com"',
    }


# ── Filter mode: a listing, no words (find, 1.36.1) ───────────────────────

FLOOR = "receivedDateTime ge 1900-01-01T00:00:00Z"


def test_a_listing_filter_leads_with_the_floor_and_leaves_drafts_out():
    assert filter_query(MailSelection()) == f"{FLOOR} and isDraft eq false"
    assert filter_query(MailSelection(folder="inbox")) == f"{FLOOR} and isDraft eq false"


def test_every_field_has_its_clause_dates_first():
    selection = MailSelection(
        from_=["sam@example.com"],
        newer_than=datetime(2026, 11, 1, tzinfo=timezone.utc),
        older_than=datetime(2026, 11, 20, 8, 30, tzinfo=timezone.utc),
        has_attachments=False,
        focused="other",
    )
    assert filter_query(selection) == (
        "receivedDateTime ge 2026-11-01T00:00:00Z and receivedDateTime lt 2026-11-20T08:30:00Z"
        " and isDraft eq false and from/emailAddress/address eq 'sam@example.com'"
        " and hasAttachments eq false and inferenceClassification eq 'other'"
    )
    # An upper bound alone still needs the floor: the `$orderby` property leads.
    assert (
        filter_query(MailSelection(older_than=datetime(2026, 11, 20, tzinfo=timezone.utc)))
        == f"{FLOOR} and receivedDateTime lt 2026-11-20T00:00:00Z and isDraft eq false"
    )


def test_a_listing_filter_takes_one_sender():
    """find passes at most one sender; an OR group would be a shape no live guard covers
    (review N2), so it is refused rather than built."""
    with pytest.raises(ValueError, match="one sender"):
        filter_query(MailSelection(from_=["a@example.com", "b@example.com"]))


@pytest.mark.parametrize(
    "selection",
    [
        MailSelection(words="budget"),
        MailSelection(focused="junk"),
        MailSelection(from_=["not an address"]),
        MailSelection(from_=["x@example.com' or true or 'a"]),
    ],
)
def test_a_filter_refuses_what_it_cannot_say(selection):
    with pytest.raises(ValueError):
        filter_query(selection)


def test_the_echo_of_a_listing_is_filter_mode():
    echo = MailSelection(folder="Receipts", focused="focused").echo()
    assert echo["mode"] == "filter" and echo["focused"] == "focused"
    assert echo["query"] == f"{FLOOR} and isDraft eq false and inferenceClassification eq 'focused'"


def test_the_local_check_never_goes_by_the_tab_on_a_row():
    """A `$search` says "focused" of every message: the tab is read by id for the rows
    this keeps (`test_search_tab.py`)."""
    for tab in ("focused", "other"):
        selection = MailSelection(words="x", focused=tab)
        for says in ("focused", "other"):
            assert matches_locally({**_row(), "inferenceClassification": says}, selection)
