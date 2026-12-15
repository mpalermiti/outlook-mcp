"""The ``coverage`` line every intent answer carries (``intents/coverage.py``).

The step-6 eval found agents re-reading with classic tools after an intent answer
that already held what they fetched: the calendars after ``outlook_agenda`` listed
them, Sent Items after ``outlook_catch_up`` had checked it, the task lists for the
names a task did not carry, a classic search after ``nothing_found``. Pinned here:

- the line comes right after ``outcome`` and names only loaded tools (checked on
  every line below);
- "Read" speaks only for sections that finished;
- the status is the envelope's: "Complete" never for an answer that is incomplete,
  failed, trimmed, partial for any reason, or shown in part; and each other state
  names its own step (call again, narrow, the tool for the rest, or no route);
- it carries no text from Graph.

The PR 288 review's scenarios each have a test here (M1, S1-S3, S5, N1-N4).
"""

from __future__ import annotations

import re

import pytest

from outlook_mcp import server, toolsets
from outlook_mcp.intents import budget, coverage
from tests import test_intent_agenda as agenda_t
from tests import test_intent_brief as brief_t
from tests import test_intent_catch_up as catch_up_t
from tests import test_intent_find as find_t
from tests import test_intent_open_loops as open_loops_t
from tests.intent_fakes import error

MARK = "ZQXMARK"
fake = agenda_t.fake  # the same FakeGraph fixture every intent test uses
# What `intents` alone loads: the intent tools, their follow-up core, the account tools.
INTENTS_ALONE = toolsets.loaded_tools({"intents"})
NONE = frozenset()
AGENDA_TOOLS = frozenset({"outlook_brief"})  # what agenda_t.run loads by default


def _line(env: dict, loaded: frozenset[str]) -> str:
    keys = list(env)
    assert keys[keys.index("outcome") + 1] == "coverage", keys
    line = env["coverage"]
    assert isinstance(line, str) and 0 < len(line) <= coverage.COVERAGE_MAX
    named = set(re.findall(r"outlook_[a-z_]+", line))
    assert named <= loaded, f"names tools not loaded: {sorted(named - loaded)}"
    # The field and the line agree (PR 288 review's nit): `partial` exactly when the
    # status says Incomplete, Trimmed or Partial; never for a section shown to its cap.
    assert env["partial"] is bool(_GAP_WORDS.search(line)), (env["partial"], line)
    return line


_GAP_WORDS = re.compile(r"(?:^|\. |… )(?:Incomplete|Trimmed to fit|Partial:)")


def _marker_paths(node, path=()):
    if isinstance(node, dict):
        for key, value in node.items():
            yield from _marker_paths(value, (*path, key))
    elif isinstance(node, list):
        for value in node:
            yield from _marker_paths(value, path)
    elif isinstance(node, str) and MARK in node:
        yield path


def _never_whole(line: str) -> None:
    assert "Complete" not in line, line


def _wrap_messages(fake, refuse):
    """Answer `/me/messages` with a 500 when ``refuse(seen)``, else as the mailbox does."""
    prior = next(
        r.handler
        for r in fake.routes
        if r.method == "GET" and r.pattern.pattern == "^/me/messages$"
    )
    fake.on(
        "/me/messages", lambda s, m: error(500, "InternalServerError") if refuse(s) else prior(s, m)
    )


# ── outlook_agenda ────────────────────────────────────────────────────────


async def test_agenda_says_what_it_read_and_that_nothing_else_is_needed(fake):
    line = _line(await agenda_t.run(fake, tools=INTENTS_ALONE), INTENTS_ALONE)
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
    line = _line(await agenda_t.run(fake, calendars=["shared"]), AGENDA_TOOLS)
    assert line.startswith("Read the 1 calendar named, ")


async def test_agenda_with_more_than_five_calendars_is_partial_and_says_why(fake):
    box = agenda_t.mailbox()
    box.calendars += [
        {"id": f"cal-{n}", "name": f"Extra {n}", "isDefaultCalendar": False} for n in range(3, 8)
    ]
    env = await agenda_t.run(fake, box)
    assert env["outcome"] == "answered" and env["partial"] is True
    line = _line(env, AGENDA_TOOLS)
    assert line.startswith("Read the first 5 of your 7 calendars")
    assert "Partial: only the first 5 calendars were read (pass calendars to choose)." in line
    _never_whole(line)


async def test_a_failed_calendar_read_claims_no_calendar_and_says_call_again(fake):
    """S1, S2: the calendars clause only for a read that finished, and a retry step."""
    agenda_t.mailbox().install(fake)
    fake.on("/me/calendars/cal-2/calendarView", lambda s, m: error(500, "InternalServerError"))
    env = await agenda_t.read_agenda(
        fake.graph_client(), config_zone="UTC", now=agenda_t.NOW, loaded_tools=NONE
    )
    line = _line(env, NONE)
    assert "calendars" not in line.split("Incomplete")[0]
    assert "Incomplete (days, overlaps, invites did not finish): call again." in line
    assert "events_read_until" not in line
    _never_whole(line)


async def test_failed_tasks_say_call_again_not_a_shorter_window(fake):
    """S1: agenda's tasks_due failing named events_read_until and a shorter window."""
    agenda_t.mailbox().install(fake)
    fake.on("/me/todo/lists/list-1/tasks", lambda s, m: error(500, "InternalServerError"))
    env = await agenda_t.read_agenda(
        fake.graph_client(), config_zone="UTC", now=agenda_t.NOW, loaded_tools=NONE
    )
    line = _line(env, NONE)
    assert line.startswith("Read all 2 of your calendars")
    assert "To Do" not in line
    assert "Incomplete (tasks_due did not finish): call again." in line
    assert "events_read_until" not in line and "shorter window" not in line


async def test_a_trimmed_agenda_says_so_and_how_to_see_the_rest(fake):
    box = agenda_t.mailbox()
    box.events["cal-1"] += [
        agenda_t.ev(f"x{n}", f"2026-11-{d:02d}T10:00:00", f"2026-11-{d:02d}T11:00:00", m="x" * 60)
        for d in range(1, 31)
        for n in range(d * 10, d * 10 + 6)
    ]
    env = await agenda_t.run(fake, box, window="2026-11-01/2026-11-30")
    assert env["trimmed"] is True
    line = _line(env, AGENDA_TOOLS)
    assert "Trimmed to fit" in line and "shorter window" in line
    _never_whole(line)


# ── outlook_catch_up ──────────────────────────────────────────────────────


async def test_catch_up_says_sent_items_were_checked_and_what_it_did_not_read(fake):
    """The standard day counts four "other" arrivals and one forged "from me" without
    listing them (PR 288 review M4): never whole, and the route that lists them."""
    loaded = INTENTS_ALONE | {"outlook_list_inbox"}
    env = await catch_up_t.run(fake, tools=loaded)
    line = _line(env, loaded)
    assert env["outcome"] == "answered"
    assert "checked against Sent Items (needs_reply leaves out threads you answered)" in line
    assert "your default calendar" in line and "To Do list" in line
    assert "Not read: other mail folders, Junk, other calendars." in line
    other = env["understood"]["other_mail_total"]
    assert (
        f"Counted, not listed: other_mail: {other} counted, not listed "
        "(outlook_list_inbox(after=2026-11-25T12:00:00Z) lists every arrival)" in line
    )
    assert "arrivals that claim your address are counted, not listed" in line
    _never_whole(line)


async def test_a_catch_up_that_read_everything_and_lists_it_is_complete(fake):
    """The safe default is not "never whole": a day whose every arrival is listed and
    checked, with nothing counted aside, says Complete."""
    parts = catch_up_t.mailbox()
    parts[0].received[:] = [
        r for r in parts[0].received if r["id"] not in {"a3", "a4", "a5", "a6", "a7"}
    ]
    env = await catch_up_t.run(fake, parts, tools=INTENTS_ALONE)
    assert env["understood"]["other_mail_total"] == 0
    line = _line(env, INTENTS_ALONE)
    assert "Complete: no other tool needs to check this." in line, line


async def test_catch_up_tasks_name_their_list(fake):
    env = await catch_up_t.run(fake)
    tasks = next(s for s in env["sections"] if s["name"] == "tasks_due")["items"]
    assert tasks and all(i["others_wrote"].get("task_list") for i in tasks)


async def test_failed_reply_checks_make_catch_up_partial(fake):
    """M1, scenario A: the F2 reply checks fail, and the answer still said Complete."""
    parts = catch_up_t.mailbox()
    catch_up_t.install(fake, parts)
    _wrap_messages(fake, lambda s: "conversationId eq" in (s.filter or ""))
    env = await catch_up_t.run(fake, install_it=False, tools=INTENTS_ALONE)
    assert env["partial"] is True
    assert env["understood"]["reply_checks_failed"]
    line = _line(env, INTENTS_ALONE)
    assert "Partial:" in line and "reply checks failed" in line
    _never_whole(line)


async def test_flags_past_the_checks_make_catch_up_partial(fake):
    """M1, scenario B: more due flags than FLAG_CHECKS, and the answer said Complete."""
    parts = catch_up_t.mailbox()
    parts[0].received += [
        {
            **catch_up_t.received(
                f"g{n}", catch_up_t.BILL, "Due", conversation=f"cg{n}", when="2026-11-01T09:00:00Z"
            ),
            "flag": catch_up_t.flagged("2026-11-25"),
        }
        for n in range(6)
    ]
    env = await catch_up_t.run(fake, parts, tools=INTENTS_ALONE)
    assert env["understood"]["flags_not_checked"] > 0
    assert env["partial"] is True
    line = _line(env, INTENTS_ALONE)
    n = env["understood"]["flags_not_checked"]
    assert f"Partial: {n} due flags were not checked for replies" in line
    _never_whole(line)


async def test_catch_up_left_unfinished_says_call_again_with_the_cursor(fake):
    env = await catch_up_t.run(fake, catch_up_t.worst_case())
    assert env["outcome"] == "incomplete"
    line = _line(env, NONE)
    assert "more mail arrived than one call reads; call again with the returned cursor" in line
    _never_whole(line)


async def test_a_failed_mail_read_says_call_again_and_claims_no_mail(fake):
    """S1: a mail failure said "part of it is past what one call reads (see not_covered)"."""
    catch_up_t.install(fake, catch_up_t.mailbox())
    fake.on("/me/mailFolders/inbox/messages/delta", lambda s, m: error(500, "InternalServerError"))
    env = await catch_up_t.run(fake, install_it=False)
    line = _line(env, NONE)
    assert "Inbox mail" not in line and "Sent Items" not in line
    assert "did not finish): call again with the returned cursor." in line
    assert "past what one call reads" not in line
    _never_whole(line)


@pytest.fixture
def busy_inbox():
    parts = catch_up_t.mailbox()
    parts[0].received += [
        catch_up_t.received(
            f"d{n}", f"p{n}@example.com", "Hi", conversation=f"cd{n}", when="2026-11-26T08:30:00Z"
        )
        for n in range(14)
    ]
    return parts


@pytest.mark.parametrize(
    ("loaded", "route"),
    [
        (
            frozenset({"outlook_list_inbox", "outlook_open_loops"}),
            "outlook_list_inbox(after=2026-11-25T12:00:00Z) lists every arrival",
        ),
        (INTENTS_ALONE, "outlook_open_loops(direction=on_me) lists up to 25"),
        (NONE, "no loaded tool reaches it"),
    ],
    ids=["classic", "intents_alone", "nothing"],
)
async def test_a_capped_section_is_shown_in_part_with_its_route(fake, busy_inbox, loaded, route):
    """S3: "Complete, but needs_reply lists 10 of 24" with no tool to reach the rest."""
    env = await catch_up_t.run(fake, busy_inbox, tools=loaded)
    line = _line(env, loaded)
    assert "Shown in part: needs_reply lists 10 of" in line
    assert route in line
    _never_whole(line)


async def test_a_spent_catch_up_says_call_again(fake, monkeypatch):
    monkeypatch.setitem(budget.CEILINGS, "outlook_catch_up", 3)
    line = _line(await catch_up_t.run(fake), NONE)
    assert "did not finish): call again" in line
    _never_whole(line)


# ── outlook_open_loops ────────────────────────────────────────────────────


async def test_open_loops_says_a_wait_on_you_means_you_have_not_replied(fake):
    env = await open_loops_t.run(fake, tools=INTENTS_ALONE)
    line = _line(env, INTENTS_ALONE)
    assert line.startswith("Read Inbox, Archive and Sent Items")
    assert "the latest message is theirs and you have not replied" in line
    assert "Not read: folders your rules file mail into, Junk" in line


async def test_a_cut_open_loops_read_says_narrow_not_call_again(fake):
    """S1, S2: the worst case cuts the window; the same call would be cut the same way."""
    env = await open_loops_t.run(
        fake, open_loops_t.worst_case(), person=open_loops_t.P, words="word"
    )
    judged = env["understood"]["judged_since"]
    assert env["outcome"] == "incomplete"
    line = _line(env, NONE)
    assert judged and len(line) <= coverage.COVERAGE_MAX
    assert "Incomplete: the read stopped at judged_since; a shorter window" in line
    assert "call again for the rest" not in line
    assert f"{env['understood']['conversations_not_judged']} conversations were not judged" in line
    _never_whole(line)


async def test_a_spent_open_loops_claims_no_read(fake, monkeypatch):
    monkeypatch.setitem(budget.CEILINGS, "outlook_open_loops", 3)
    line = _line(await open_loops_t.run(fake), NONE)
    assert not line.startswith("Read") and "did not finish): call again." in line


# ── outlook_brief ─────────────────────────────────────────────────────────


async def test_brief_says_what_it_read_for_a_person(fake):
    env = await brief_t.run(fake, person=brief_t.SAM, tools=INTENTS_ALONE)
    line = _line(env, INTENTS_ALONE)
    assert line.startswith("Read who they are; mail both ways since 2026-10-27; waits either way")
    # A person brief checks the sender of at most two messages: the rest are said.
    n = env["understood"]["senders_not_checked"]
    assert f"the sender was not checked on {n} shown messages" in line
    _never_whole(line)


async def test_a_brief_with_nothing_left_unread_or_unchecked_is_complete(fake):
    env = await brief_t.run(fake, topic="zebra", tools=INTENTS_ALONE)
    line = _line(env, INTENTS_ALONE)
    assert line.endswith("Complete: no other tool needs to check this."), line


async def test_brief_for_a_meeting_and_a_topic(fake):
    env = await brief_t.run(fake, meeting="budget sync", tools=INTENTS_ALONE)
    line = _line(env, INTENTS_ALONE)
    assert line.startswith("Read the meeting; its attendees' answers; related mail since ")
    fake.routes.clear()
    env = await brief_t.run(fake, topic="budget", tools=INTENTS_ALONE)
    line = _line(env, INTENTS_ALONE)
    assert line.startswith("Read matching mail since 2026-10-27; events; files; matching tasks.")


async def test_an_unfinished_brief_claims_no_read(fake, monkeypatch):
    """S2: brief's `_unfinished` said "Read mail to and from them since , …"."""
    monkeypatch.setitem(budget.CEILINGS, "outlook_brief", 1)
    env = await brief_t.run(fake, person="sam")
    assert env["outcome"] == "incomplete" and "window" not in env["understood"]
    line = _line(env, NONE)
    assert not line.startswith("Read") and "since ," not in line
    assert "did not finish): call again." in line


async def test_ambiguous_brief_is_never_called_complete(fake):
    box = brief_t.mailbox()
    box.sent.append(
        brief_t.sent_row(
            "s9", ("sam.other@example.net", "Sam Other"), "2026-11-01T10:00:00Z", conversation="z"
        )
    )
    line = _line(await brief_t.run(fake, box, person="sam"), NONE)
    assert "ask the user" in line
    _never_whole(line)


# ── outlook_find ──────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("loaded", "named"), [(frozenset({"outlook_list_tasks"}), True), (NONE, False)]
)
async def test_find_says_completed_tasks_were_not_searched(fake, loaded, named):
    """B061: nothing_found on open tasks, and the agent read every list for completed ones."""
    env = await find_t.run(fake, kind="task", words="nothing like this", tools=loaded)
    assert env["outcome"] == "nothing_found"
    line = _line(env, loaded)
    assert line.startswith("Searched open tasks in ")
    assert "Complete: no open task matched." in line
    assert "Completed tasks were not searched" in line
    assert ("outlook_list_tasks has them" in line) is named
    assert "classic search would read the same" not in line


async def test_find_by_an_exact_task_id_does_not_say_completed_were_skipped(fake):
    """N2: an exact id can name a completed task."""
    box = find_t.mailbox()
    box.tasks["list-1"].append({"id": find_t.LONG_ID, "title": "Done", "status": "completed"})
    env = await find_t.run(fake, box, kind="task", words=find_t.LONG_ID)
    assert env["outcome"] == "exact"
    assert "Completed tasks were not searched" not in _line(env, find_t.ALL_TOOLS)


async def test_find_nothing_found_on_events_says_a_classic_search_reads_the_same(fake):
    """B047: nothing_found, then a classic re-search that found nothing either."""
    env = await find_t.run(fake, kind="event", words="nothing like this")
    line = _line(env, find_t.ALL_TOOLS)
    assert line.startswith("Searched the subjects and attendees on your calendars, ")
    assert line.endswith("Complete: nothing matched, and a classic search would read the same.")


async def test_find_task_matches_name_their_list(fake):
    env = await find_t.run(fake, kind="task", words="budget")
    items = env["sections"][0]["items"]
    assert items and all(i["others_wrote"].get("task_list") for i in items)


async def test_find_person_names_only_the_sources_it_searched(fake):
    """S2: "received mail" was claimed when Q4 never ran (the limit was met first)."""
    env = await find_t.run(fake, kind="person", words="sam", limit=1)
    assert not [q for q in env["understood"]["queries"] if "from:" in q]
    line = _line(env, find_t.ALL_TOOLS)
    assert line.startswith("Searched sent mail, contacts.")
    assert "received mail" not in line.split("Partial")[0]
    assert "Partial: people who only wrote to you were not looked for" in line
    _never_whole(line)


async def test_an_unfinished_find_names_a_step(fake, monkeypatch):
    """S1: an incomplete find named no call, while the description said don't re-search."""
    monkeypatch.setitem(budget.CEILINGS, "outlook_find", 2)
    env = await find_t.run(fake, kind="message", words="budget")
    assert env["outcome"] == "incomplete"
    line = _line(env, find_t.ALL_TOOLS)
    assert (
        "Incomplete (matches did not finish): call again, or add words, sender, after, before "
        "or folder." in line
    )


async def test_find_person_carries_a_saved_contacts_phones(fake):
    """B048: "What's Sam's number?" took a find, then a contact read per candidate."""
    box = find_t.mailbox(f" {MARK} ")
    box.contacts[0]["mobilePhone"] = f"(619) 555-0156 {MARK}"
    box.contacts[0]["businessPhones"] = ["(619) 555-0100"]
    env = await find_t.run(fake, box, kind="person", words="sammy")
    (sammy,) = [i for i in env["sections"][0]["items"] if i["address"] == "sammy@example.net"]
    assert sammy["others_wrote"]["phones"].startswith("(619) 555-0100, (619) 555-0156")
    found = list(_marker_paths(env))
    assert found
    for path in found:
        assert "others_wrote" in path, f"Graph text outside others_wrote at {path}"
    asked = [s for s in fake.operations if s.path == "/me/contacts"]
    assert asked and all("mobilePhone" in s.params["$select"] for s in asked)


async def test_phones_are_kept_whole_under_the_cap(fake):
    """N3: several numbers joined were cut mid-number at 120 characters."""
    box = find_t.mailbox()
    box.contacts[0]["businessPhones"] = [f"+1 (619) 555-01{n:02d} ext. 4{n:03d}" for n in range(8)]
    env = await find_t.run(fake, box, kind="person", words="sammy")
    (sammy,) = [i for i in env["sections"][0]["items"] if i["address"] == "sammy@example.net"]
    phones = sammy["others_wrote"]["phones"]
    assert len(phones) <= 120 and not phones.endswith("…")
    assert all(p.endswith(tuple(f"ext. 4{n:03d}" for n in range(8))) for p in phones.split(", "))


# ── The status, from the envelope ─────────────────────────────────────────


def _env(**kw):
    base = {"outcome": "answered", "sections": [], "partial": False, "trimmed": False}
    return {**base, "understood": {}, **kw}


OK = {
    "name": "matches",
    "status": "ok",
    "items": [{"kind": "x"}],
    "total": 1,
    "total_display": "1",
    "cap": 5,
}
SHORT = {**OK, "total": 4, "total_display": "4", "cap": 1}


def test_complete_only_when_nothing_says_otherwise():
    facts = coverage.Facts(rest={"matches": "x"}, proven=True)
    assert coverage.status(_env(sections=[OK]), facts).startswith("Complete:")
    cases = [
        _env(sections=[SHORT]),
        _env(sections=[OK], partial=True),
        _env(trimmed=True, partial=True),
        _env(outcome="incomplete"),
        _env(sections=[{**OK, "status": "skipped_time"}]),
        _env(sections=[OK], understood={"replies_unconfirmed": ["m1"]}),
    ]
    for env in cases:
        assert "Complete" not in coverage.status(env, facts), env
    assert (
        coverage.status(_env(sections=[SHORT]), facts) == "Shown in part: matches lists 1 of 4 (x)."
    )


def test_partial_names_its_cause_not_not_covered():
    """N1: a partial from replies_unconfirmed said "(see not_covered)"."""
    env = _env(sections=[OK], partial=True, understood={"replies_unconfirmed": ["m1", "m2"]})
    assert coverage.status(env, coverage.Facts()) == (
        "Partial: 2 replies could not be confirmed (no loaded tool reaches it)."
    )


def test_partial_is_true_exactly_when_the_line_says_a_part_is_missing():
    """The PR 288 review's nit: the line said "Partial" for shown messages whose sender
    was not checked while the `partial` field stayed false. The rule now: `partial` is
    true exactly when the status says Incomplete, Trimmed or Partial."""
    facts = coverage.Facts(rest={"matches": "x"}, proven=True)
    unchecked = _env(sections=[OK], understood={"senders_not_checked": 2})
    line = coverage._compose(unchecked, facts)
    assert "Partial: the sender was not checked on 2 shown messages" in line
    assert unchecked["partial"] is True
    bound = _env(sections=[OK])
    coverage._compose(bound, coverage.Facts(bounds=["mail older than a year"], proven=True))
    assert bound["partial"] is True
    cut = _env(sections=[OK])
    coverage._compose(cut, coverage.Facts(cut="the read stopped early", proven=True))
    assert cut["partial"] is True
    # A section listed only to its cap was read whole: shown in part, not partial.
    shown = _env(sections=[SHORT])
    assert coverage._compose(shown, facts) == "Shown in part: matches lists 1 of 4 (x)."
    assert shown["partial"] is False
    whole = _env(sections=[OK])
    assert coverage._compose(whole, facts).startswith("Complete:")
    assert whole["partial"] is False
    # The other way round: a partial with no words still says Partial, beside other gaps.
    unnamed = _env(sections=[SHORT], partial=True)
    line = coverage._compose(unnamed, facts)
    assert "Partial: part of it was not read (see understood)." in line
    assert "Shown in part" in line


def test_a_tool_that_does_not_vouch_for_its_reads_is_never_whole():
    """The safe default: without `proven`, nothing reads as whole."""
    line = coverage.status(_env(sections=[OK]), coverage.Facts())
    assert line == coverage.NOT_WHOLE and "Complete" not in line


def test_a_long_line_shortens_the_read_clause_never_the_status():
    """N4: COVERAGE_MAX cut from the end, so the status could be lost."""
    env = _env(sections=[{**OK, "status": "failed"}], outcome="incomplete")
    facts = coverage.Facts(reads=[("x" * 900, ())], retry="call again")
    line = coverage._compose(env, facts)
    assert len(line) <= coverage.COVERAGE_MAX
    assert line.endswith("Incomplete (matches did not finish): call again.")


# ── Every tool: no Graph text; descriptions say no more than is true ──────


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
    assert MARK not in env["coverage"]


def test_descriptions_claim_no_more_than_the_answer_holds():
    """S4: "It answers in full" with no condition, and agenda's "all your calendars"
    while it reads at most five."""
    # The read tools: the private tools write, and answer with a receipt, not coverage;
    # the plan tools (read-only too) answer with a plan, and the act tool with its items.
    plan_tools = {
        "outlook_tidy",
        "outlook_schedule",
        "outlook_change_meeting",
        "outlook_answer_invites",
        "outlook_clear_time",
        "outlook_undo",
    }
    intent = [
        n
        for n, g in toolsets.TOOL_GROUPS.items()
        if g == toolsets.INTENTS and n in toolsets.READ_ONLY and n not in plan_tools
    ]
    assert len(intent) == 5
    for name in intent:
        doc = getattr(server, name).__doc__ or ""
        flat = " ".join(doc.split())
        assert "`coverage`" in flat, name
        assert "answers in full" not in flat, name
        assert "follow up only where it says" in flat, name
    agenda_doc = " ".join((server.outlook_agenda.__doc__ or "").split())
    assert "all your calendars" not in agenda_doc
