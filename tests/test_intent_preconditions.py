"""Live state before a write (contracts §5.10 step 4, §5.11, §5.12): each row of the table.

An act tool reads every item live before it writes, and classifies it: ``gone``
(dropped and reported), ``already_done``/``already_so`` (dropped), ``changed``
(refuses the whole plan), or ``proceed``. The attendee set is compared on every
event item, even when nobody is notified: an event planned with no attendees must
still have none.
"""

import pytest

from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import preconditions
from outlook_mcp.intents.preconditions import classify_event, classify_membership
from tests.intent_plan_fakes import ACCOUNT, event_ref, when

PLANNED = event_ref(attendees=("sam@example.com",))


def live(**overrides):
    base = {
        "etag": PLANNED["etag"],
        "start": PLANNED["start"],
        "end": PLANNED["end"],
        "organizer": ACCOUNT,
        "attendees": ["Sam@Example.com"],
        "is_cancelled": False,
        "response": "notResponded",
        "own_calendar": True,
    }
    return {**base, **overrides}


STALE = 'W/"CQAAABYAAAA9"'
AFTER = {"start": when(300), "end": when(330)}


def _status(*args, **kwargs):
    return classify_event(*args, **kwargs).status


# ── cancel, delete, skip ──────────────────────────────────────────────────


@pytest.mark.parametrize("row", ["cancel", "delete", "skip"])
def test_cancel_rows(row):
    assert _status(row, PLANNED, live()) == "proceed"
    assert _status(row, PLANNED, None) == "gone"
    assert _status(row, PLANNED, live(is_cancelled=True)) == "gone"
    # A new etag alone (someone edited the notes) is not material.
    assert _status(row, PLANNED, live(etag=STALE)) == "proceed"
    assert _status(row, PLANNED, live(etag=STALE, start=when(500))) == "changed"
    assert _status(row, PLANNED, live(etag=STALE, organizer="boss@example.com")) == "changed"
    assert _status(row, PLANNED, live(attendees=["sam@example.com", "new@example.com"])) == (
        "changed"
    )


# ── update, end_series, schedule update_by_key ────────────────────────────


@pytest.mark.parametrize("row", ["update", "end_series", "schedule_update"])
def test_update_rows(row):
    assert _status(row, PLANNED, live(), after=AFTER) == "proceed"
    assert _status(row, PLANNED, None, after=AFTER) == "changed"
    assert _status(row, PLANNED, live(etag=STALE, **AFTER), after=AFTER) == "already_so"
    assert _status(row, PLANNED, live(etag=STALE, start=when(10)), after=AFTER) == "changed"
    assert _status(row, PLANNED, live(attendees=[]), after=AFTER) == "changed"


# ── propose_time ──────────────────────────────────────────────────────────


def test_propose_time_row():
    assert _status("propose_time", PLANNED, live()) == "proceed"
    assert _status("propose_time", PLANNED, None) == "changed"
    assert _status("propose_time", PLANNED, live(end=when(999))) == "changed"
    # Only the store says a proposal was made; live state never does.
    assert _status("propose_time", PLANNED, live(response="tentativelyAccepted")) == "proceed"
    assert _status("propose_time", PLANNED, live(), done_earlier=True) == "already_done"


# ── accept, decline, tentative ────────────────────────────────────────────


def test_respond_row():
    assert _status("respond", PLANNED, live(), response="accepted") == "proceed"
    assert _status("respond", PLANNED, None, response="accepted") == "gone"
    assert _status("respond", PLANNED, live(is_cancelled=True), response="accepted") == "gone"
    assert _status("respond", PLANNED, live(response="accepted"), response="accepted") == (
        "already_so"
    )
    # Already so, but this plan's earlier run did it: not "already so" by someone else.
    assert (
        _status(
            "respond", PLANNED, live(response="accepted"), response="accepted", done_earlier=True
        )
        == "already_done"
    )
    assert _status("respond", PLANNED, live(etag=STALE), response="accepted") == "proceed"
    assert (
        _status("respond", PLANNED, live(etag=STALE, start=when(77)), response="accepted")
        == "changed"
    )


# ── schedule create ───────────────────────────────────────────────────────


def test_schedule_create_row():
    assert _status("schedule_create", None, None) == "proceed"
    assert _status("schedule_create", None, None, marker_found=True) == "already_done"


def test_an_unknown_row_is_a_bug():
    with pytest.raises(ValueError):
        classify_event("forward", PLANNED, live())


def test_what_changed_is_said_in_server_words():
    verdict = classify_event(
        "cancel", PLANNED, live(etag=STALE, start=when(500), attendees=["x@example.com"])
    )
    assert verdict.status == "changed"
    assert set(verdict.what) == {"the attendees changed", "the time changed"}


def test_changes_refuse_the_whole_plan_naming_up_to_ten():
    changed = classify_event("cancel", PLANNED, live(attendees=[]))
    verdicts = {f"AAMkEvent{n}": changed for n in range(12)}
    verdicts["AAMkFine"] = classify_event("cancel", PLANNED, live())
    with pytest.raises(PlanRefusedError) as refused:
        preconditions.refuse_changes(verdicts)
    assert refused.value.code == "plan_changed"
    text = str(refused.value)
    assert "AAMkEvent9" in text and "AAMkEvent10" not in text and "AAMkFine" not in text
    preconditions.refuse_changes({"AAMkFine": verdicts["AAMkFine"]})


# ── tidy: the membership listing (§5.11) ──────────────────────────────────


def test_membership_listing_replaces_per_message_reads():
    planned = ["AAMk1", "AAMk2", "AAMk3", "AAMk4"]
    listed = ["AAMk1", "AAMk4", "AAMkOther"]
    assert classify_membership(planned, listed, done={1}) == {
        0: "proceed",
        1: "already_done",
        2: "gone",
        3: "proceed",
    }


def test_the_listing_is_bounded():
    assert preconditions.MEMBERSHIP_TOP == 1000
    assert preconditions.MEMBERSHIP_PAGES == 2


# ── Preconditions sent with a write ───────────────────────────────────────


def test_if_match_carries_the_etag_as_read():
    assert preconditions.if_match(PLANNED["etag"]) == {"If-Match": PLANNED["etag"]}
    with pytest.raises(ValueError):
        preconditions.if_match('W/"x"\r\nX-Injected: 1')
