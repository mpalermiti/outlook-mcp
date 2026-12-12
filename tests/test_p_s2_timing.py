"""P-S2 (b)'s timing, offline: the live test watches long enough and purges late enough.

``tests/test_live_intent_send.py::test_p_s2_b_two_sends_of_one_deferred_draft`` defers a
draft ten minutes and sends it twice at once. A deferred message waits in Drafts until
Exchange sends it, and live run 3 (2026-12-11) watched the pair for 900 s from the sends,
about 5 minutes past the send time, then purged Drafts in its clean-up before the copy had
gone: inconclusive. Here the live test runs on a fake clock, with its Graph and mailbox
steps replaced, so nothing signs in and nothing is sent: the find waits until 12 minutes
past the send time with a timeout longer than its wait, and the clean-up that purges
Drafts never runs before then, whatever ends the test.
"""

from __future__ import annotations

import asyncio
import warnings
from datetime import datetime, timedelta, timezone

import pytest

import tests.test_live_intent_send as live

START = datetime(2026, 12, 11, 23, 0, tzinfo=timezone.utc)


class _Sends:
    def reserve(self, count: int) -> None:
        return None


@pytest.fixture
def clock(monkeypatch):
    """A fake clock the live module reads, and a record of each step it took."""
    state = {"now": START, "events": []}

    class FakeDatetime(datetime):
        @classmethod
        def now(cls, tz=None):
            return state["now"]

    def advance(seconds: float) -> None:
        state["now"] += timedelta(seconds=seconds)

    async def ready(client, config, me, marker, **extra):
        state["events"].append(("ready", extra["send_at"]))
        advance(20)
        return {"draft_id": "d1", "summary": [], "handle": "h"}

    async def until(moment):
        state["events"].append(("until", moment))
        state["now"] = max(state["now"], moment)

    def clean_up(mailbox, marker):
        state["events"].append(("clean", state["now"]))

    monkeypatch.setattr(live, "datetime", FakeDatetime)
    monkeypatch.setattr(live, "_ready", ready)
    monkeypatch.setattr(live, "_until", until)
    monkeypatch.setattr(live, "_clean_up", clean_up)
    state["advance"] = advance
    return state


def _run(clock) -> None:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        asyncio.run(
            live.test_p_s2_b_two_sends_of_one_deferred_draft(None, None, "me", _Sends(), None)
        )


def _send_time(clock) -> datetime:
    (send_at,) = [e[1] for e in clock["events"] if e[0] == "ready"]
    return datetime.fromisoformat(send_at.replace("Z", "+00:00"))


def test_the_find_waits_until_twelve_minutes_past_the_send_time(clock, monkeypatch):
    async def two_sends(client, config, draft_id):
        clock["advance"](5)
        return ["sent", "GraphAPIError 403 ErrorAccessDenied"]

    def arrived(mailbox, marker, *, at_least, wait, timeout=420):
        clock["events"].append(("find", clock["now"], int(wait), timeout))
        clock["advance"](int(wait))
        return [{"folder": "inbox"}]

    monkeypatch.setattr(live, "_two_sends_at_once", two_sends)
    monkeypatch.setattr(live, "_arrived", arrived)
    _run(clock)
    at = _send_time(clock)
    assert at - START == timedelta(minutes=10)
    ((_, started, wait, timeout),) = [e for e in clock["events"] if e[0] == "find"]
    assert started + timedelta(seconds=wait) >= at + timedelta(minutes=12)
    assert timeout > wait
    (cleaned,) = [e[1] for e in clock["events"] if e[0] == "clean"]
    assert cleaned >= at + timedelta(minutes=12)


def test_drafts_is_not_purged_before_the_deadline_when_the_find_fails(clock, monkeypatch):
    """A find that stops early (an error, a timeout) still leaves Drafts alone until 12
    minutes past the send time: a purge then would take a copy that hadn't gone."""

    async def two_sends(client, config, draft_id):
        return ["sent", "GraphAPIError 403 ErrorAccessDenied"]

    def arrived(mailbox, marker, *, at_least, wait, timeout=420):
        raise TimeoutError("the find's process ran past its timeout")

    monkeypatch.setattr(live, "_two_sends_at_once", two_sends)
    monkeypatch.setattr(live, "_arrived", arrived)
    with pytest.raises(TimeoutError):
        _run(clock)
    (cleaned,) = [e[1] for e in clock["events"] if e[0] == "clean"]
    assert cleaned >= _send_time(clock) + timedelta(minutes=12)


def test_nothing_waits_when_no_send_left(clock, monkeypatch):
    """The guard stopped both sends: nothing can arrive, so the clean-up runs at once."""

    async def two_sends(client, config, draft_id):
        pytest.fail("P-S2: the guard stopped both sends before they left")

    monkeypatch.setattr(live, "_two_sends_at_once", two_sends)
    with pytest.raises(pytest.fail.Exception):
        _run(clock)
    assert not [e for e in clock["events"] if e[0] == "until"]
    (cleaned,) = [e[1] for e in clock["events"] if e[0] == "clean"]
    assert cleaned < _send_time(clock)
