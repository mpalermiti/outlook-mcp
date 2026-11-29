"""The ``coverage`` line every intent answer carries (``intents/coverage.py``).

The step-6 eval found agents re-reading with classic tools after an intent answer
that already held what they fetched: the calendars after ``outlook_agenda`` listed
them, Sent Items after ``outlook_catch_up`` had checked it, the task lists for the
names a task did not carry, a classic search after ``nothing_found``. Pinned here:
the line comes right after ``outcome``; it says what was read and whether that is
complete, never "complete" for an incomplete, failed or trimmed answer; it names
only loaded tools for what it did not cover; and it carries no text from Graph.
"""

from __future__ import annotations

import pytest

from outlook_mcp.intents import budget, coverage
from tests import test_intent_agenda as agenda_t
from tests import test_intent_brief as brief_t
from tests import test_intent_catch_up as catch_up_t
from tests import test_intent_find as find_t
from tests import test_intent_open_loops as open_loops_t
from tests.intent_fakes import error

MARK = "ZQXMARK"
fake = agenda_t.fake  # the same FakeGraph fixture every intent test uses


def _line(env: dict) -> str:
    keys = list(env)
    assert keys[keys.index("outcome") + 1] == "coverage", keys
    line = env["coverage"]
    assert isinstance(line, str) and 0 < len(line) <= coverage.COVERAGE_MAX
    return line


def _named(line: str) -> set[str]:
    import re

    return set(re.findall(r"outlook_[a-z_]+", line))


# ── outlook_agenda ────────────────────────────────────────────────────────


async def test_agenda_says_what_it_read_and_that_nothing_else_is_needed(fake):
    env = await agenda_t.run(fake)
    line = _line(env)
    assert line.startswith(
        "Read all 2 of your calendars, 2026-11-26T00:00:00Z to 2026-11-27T00:00:00Z"
    )
    assert "open tasks in 1 To Do list" in line and "undated tasks are not listed" in line
    assert line.endswith("Complete: no other tool needs to check this.")


async def test_agenda_tasks_name_their_list(fake):
    """B060: the agent listed every task list only to name the list a task is on."""
    env = await agenda_t.run(fake)
    items = agenda_t.section(env, "tasks_due")["items"]
    assert {i["others_wrote"]["task_list"] for i in items} == {"Tasks"}


async def test_agenda_says_when_the_call_chose_its_calendars(fake):
    line = _line(await agenda_t.run(fake, calendars=["shared"]))
    assert line.startswith("Read the 1 calendar named, ")


async def test_agenda_names_calendars_it_left_unread(fake):
    box = agenda_t.mailbox()
    box.calendars += [
        {"id": f"cal-{n}", "name": f"Extra {n}", "isDefaultCalendar": False} for n in range(3, 8)
    ]
    line = _line(await agenda_t.run(fake, box))
    assert line.startswith("Read the first 5 of your 7 calendars")


async def test_a_failed_agenda_is_never_called_complete(fake):
    box = agenda_t.mailbox()
    box.install(fake)
    fake.on("/me/calendars/cal-2/calendarView", lambda s, m: error(500, "InternalServerError"))
    env = await agenda_t.read_agenda(
        fake.graph_client(), config_zone="UTC", now=agenda_t.NOW, loaded_tools=frozenset()
    )
    line = _line(env)
    assert "Complete" not in line
    assert "Incomplete (days, overlaps, invites did not finish)" in line


async def test_a_trimmed_agenda_says_so_and_how_to_see_the_rest(fake):
    box = agenda_t.mailbox()
    box.events["cal-1"] += [
        agenda_t.ev(f"x{n}", f"2026-11-{d:02d}T10:00:00", f"2026-11-{d:02d}T11:00:00", m="x" * 60)
        for d in range(1, 31)
        for n in range(d * 10, d * 10 + 6)
    ]
    env = await agenda_t.run(fake, box, window="2026-11-01/2026-11-30")
    assert env["trimmed"] is True
    line = _line(env)
    assert "Complete" not in line and "Trimmed to fit" in line and "shorter window" in line


# ── outlook_catch_up ──────────────────────────────────────────────────────


async def test_catch_up_says_sent_items_were_checked_and_what_it_did_not_read(fake):
    env = await catch_up_t.run(fake)
    line = _line(env)
    assert env["outcome"] == "answered"
    assert "checked against Sent Items (needs_reply leaves out threads you answered)" in line
    assert "your default calendar" in line and "To Do list" in line
    assert "Not read: other mail folders, Junk, other calendars." in line
    assert "Complete" in line


async def test_catch_up_tasks_name_their_list(fake):
    env = await catch_up_t.run(fake)
    tasks = next(s for s in env["sections"] if s["name"] == "tasks_due")["items"]
    assert tasks and all(i["others_wrote"].get("task_list") for i in tasks)


async def test_catch_up_left_unfinished_says_call_again_with_the_cursor(fake):
    env = await catch_up_t.run(fake, catch_up_t.worst_case())
    assert env["outcome"] == "incomplete"
    line = _line(env)
    assert "Complete" not in line
    assert "call again with the returned cursor" in line


async def test_catch_up_names_the_listing_for_mail_past_the_cap_only_when_loaded(fake):
    parts = catch_up_t.mailbox()
    parts[0].received += [
        catch_up_t.received(
            f"d{n}", f"p{n}@example.com", "Hi", conversation=f"cd{n}", when="2026-11-26T08:30:00Z"
        )
        for n in range(14)
    ]
    for tools, named in (
        (frozenset({"outlook_list_inbox", "outlook_read_messages"}), True),
        (frozenset(), False),
    ):
        fake.routes.clear()
        env = await catch_up_t.run(fake, parts, tools=tools)
        line = _line(env)
        assert "needs_reply lists 10 of" in line
        assert ("outlook_list_inbox(after=2026-11-25) lists every arrival" in line) is named
        assert _named(line) <= tools


async def test_a_spent_catch_up_is_never_called_complete(fake, monkeypatch):
    monkeypatch.setitem(budget.CEILINGS, "outlook_catch_up", 3)
    line = _line(await catch_up_t.run(fake))
    assert line.count("Incomplete") == 1 and "Complete" not in line.replace("Incomplete", "")


# ── outlook_open_loops ────────────────────────────────────────────────────


async def test_open_loops_says_a_wait_on_you_means_you_have_not_replied(fake):
    env = await open_loops_t.run(fake)
    line = _line(env)
    assert line.startswith("Read Inbox, Archive and Sent Items")
    assert "the latest message is theirs and you have not replied" in line
    assert "Not read: folders your rules file mail into, Junk" in line


# ── outlook_brief ─────────────────────────────────────────────────────────


async def test_brief_says_what_it_read_for_a_person(fake):
    env = await brief_t.run(fake, person=brief_t.SAM)
    line = _line(env)
    assert line.startswith("Read mail to and from them since 2026-10-27")
    assert "Complete" in line


async def test_ambiguous_brief_is_never_called_complete(fake):
    box = brief_t.mailbox()
    box.sent.append(
        brief_t.sent_row(
            "s9", ("sam.other@example.net", "Sam Other"), "2026-11-01T10:00:00Z", conversation="z"
        )
    )
    line = _line(await brief_t.run(fake, box, person="sam"))
    assert "Complete" not in line and "ask the user" in line


# ── outlook_find ──────────────────────────────────────────────────────────


async def test_find_says_completed_tasks_were_not_searched(fake):
    """B061: nothing_found on open tasks, and the agent read every list for completed ones."""
    for tools, named in ((frozenset({"outlook_list_tasks"}), True), (frozenset(), False)):
        fake.routes.clear()
        env = await find_t.run(fake, kind="task", words="nothing like this", tools=tools)
        assert env["outcome"] == "nothing_found"
        line = _line(env)
        assert line.startswith("Searched open tasks in ")
        assert "Completed tasks were not searched" in line
        assert ("outlook_list_tasks has them" in line) is named
        assert line.endswith("Complete: no open task matched.")
        assert "classic search would read the same" not in line


async def test_find_nothing_found_on_events_says_a_classic_search_reads_the_same(fake):
    """B047: nothing_found, then a classic re-search that found nothing either."""
    env = await find_t.run(fake, kind="event", words="nothing like this")
    line = _line(env)
    assert line.startswith("Searched the subjects and attendees on your calendars, ")
    assert line.endswith("Complete: nothing matched, and a classic search would read the same.")


async def test_find_task_matches_name_their_list(fake):
    env = await find_t.run(fake, kind="task", words="budget")
    items = env["sections"][0]["items"]
    assert items and all(i["others_wrote"].get("task_list") for i in items)


# ── Every tool: no Graph text ─────────────────────────────────────────────


@pytest.mark.parametrize(
    "call",
    [
        lambda f: agenda_t.run(f, agenda_t.mailbox(f" {MARK} "), window="this_week"),
        lambda f: catch_up_t.run(f, catch_up_t.mailbox(f" {MARK} ")),
        lambda f: open_loops_t.run(f, open_loops_t.mailbox(f" {MARK} ")),
        lambda f: brief_t.run(f, brief_t.mailbox(f" {MARK} "), person=brief_t.SAM),
        lambda f: find_t.run(f, find_t.mailbox(f" {MARK} "), kind="task", words="budget"),
        lambda f: find_t.run(f, find_t.mailbox(f" {MARK} "), kind="message", words="budget"),
    ],
    ids=["agenda", "catch_up", "open_loops", "brief", "find_task", "find_message"],
)
async def test_coverage_carries_no_text_from_graph(fake, call):
    env = await call(fake)
    assert MARK not in _line(env)


async def test_find_person_carries_a_saved_contacts_phones(fake):
    """B048: "What's Sam's number?" took a find, then a contact read per candidate."""
    box = find_t.mailbox(" ZQXMARK ")
    box.contacts[0]["mobilePhone"] = "(619) 555-0156 ZQXMARK"
    box.contacts[0]["businessPhones"] = ["(619) 555-0100"]
    env = await find_t.run(fake, box, kind="person", words="sammy")
    (sammy,) = [i for i in env["sections"][0]["items"] if i["address"] == "sammy@example.net"]
    assert sammy["others_wrote"]["phones"].startswith("(619) 555-0100, (619) 555-0156")
    asked = [s for s in fake.operations if s.path == "/me/contacts"]
    assert asked and all("mobilePhone" in s.params["$select"] for s in asked)


async def test_an_answer_partial_for_any_reason_is_never_called_complete(fake):
    """More than five calendars: the answer is `answered` but `partial`."""
    box = agenda_t.mailbox()
    box.calendars += [
        {"id": f"cal-{n}", "name": f"Extra {n}", "isDefaultCalendar": False} for n in range(3, 8)
    ]
    env = await agenda_t.run(fake, box)
    assert env["outcome"] == "answered" and env["partial"] is True
    line = _line(env)
    assert "Complete" not in line and "Partial: some sources were read only in part" in line


def test_the_status_clause_follows_the_envelope():
    def env(**kw):
        base = {"outcome": "answered", "sections": [], "partial": False, "trimmed": False}
        return {**base, **kw}

    ok = {"name": "matches", "status": "ok", "items": [1], "total": 1, "total_display": "1"}
    short = {**ok, "items": [1], "total": 4, "total_display": "4", "cap": 1}
    assert coverage.status(env(sections=[{**ok, "cap": 5}])).startswith("Complete:")
    assert coverage.status(env(sections=[short]), rest={"matches": "x"}) == (
        "Complete, but matches lists 1 of 4 (x)."
    )
    assert coverage.status(env(sections=[short], partial=True)).startswith("Partial:")
    assert coverage.status(env(trimmed=True, partial=True)).startswith("Trimmed to fit")
    assert coverage.status(env(outcome="incomplete")).startswith("Incomplete:")
    failed = {**ok, "status": "skipped_time", "cap": 5}
    assert coverage.status(env(sections=[failed])).startswith("Incomplete (matches did not")
    for e in (env(outcome="incomplete"), env(partial=True), env(trimmed=True, partial=True)):
        assert "Complete" not in coverage.status(e)
