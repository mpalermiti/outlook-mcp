"""Coverage, third round (PR 288 re-review at 6f54379). Each failed on that head:

- a brief said Complete over shown mail whose sender was never checked (R1);
- catch_up was partial on any mailbox with more than 200 letters ever sent, though
  every letter that could answer an arrival was read (R2);
- "no loaded tool reaches it" while outlook_list_tasks did (R3);
- person find's step for older letters ("add words") did not reach them (R4).
"""

from __future__ import annotations

from outlook_mcp import toolsets
from tests import test_intent_agenda as agenda_t
from tests import test_intent_brief as brief_t
from tests import test_intent_catch_up as catch_up_t
from tests import test_intent_find as find_t
from tests.intent_fakes import letter

fake = agenda_t.fake
INTENTS_ALONE = toolsets.loaded_tools({"intents"})


# ── R1: brief says Complete over shown mail whose sender was never checked ──


async def test_brief_with_unchecked_senders_shown_is_not_called_complete(fake):
    """catch_up and open_loops now count `senders_not_checked`; brief does not. A topic
    brief checks no sender at all, a person brief at most two."""
    env = await brief_t.run(fake, topic="budget", tools=INTENTS_ALONE)
    unchecked = [
        i["id"]
        for i in brief_t.section(env, "mail")["items"]
        if i["from"]["sender_auth"]["result"] == "not_checked"
    ]
    assert unchecked
    assert "Complete" not in env["coverage"], env["coverage"]


# ── R2: catch_up is never whole on a mailbox with more than 200 sent letters ──


async def test_catch_up_is_not_partial_only_because_old_letters_exist(fake):
    """The sent table has no date filter, so any mailbox with more than 200 letters ever
    sent leaves a nextLink, and `sent_beyond_200` makes every answer partial. Here all
    260 extra letters are months older than the 24-hour window: every letter that could
    answer an arrival was read."""
    parts = catch_up_t.mailbox()
    parts[0].sent += [
        catch_up_t.sent(
            f"old{n}",
            [f"x{n}@example.com"],
            f"2026-0{1 + n % 9}-{1 + n % 27:02}T10:00:00Z",
            conversation=f"co{n}",
        )
        for n in range(260)
    ]
    env = await catch_up_t.run(fake, parts, tools=INTENTS_ALONE)
    assert "sent_beyond_200" not in env["understood"]["not_covered"], env["coverage"]


# ── R3: "no loaded tool reaches it" while a loaded tool does ──


async def test_no_route_is_not_claimed_while_a_loaded_tool_reaches_it(fake):
    """Nine task lists: agenda reads eight. outlook_list_tasks is loaded and reads the
    ninth, yet the line says "no loaded tool reaches it"."""
    box = agenda_t.mailbox()
    box.task_lists += [
        {"id": f"list-x{n}", "displayName": f"Extra {n}", "wellknownListName": "none"}
        for n in range(9)
    ]
    loaded = frozenset({"outlook_list_tasks"})
    env = await agenda_t.run(fake, box, tools=loaded)
    line = env["coverage"]
    assert "only the first 8 task lists were read" in line, line
    assert "no loaded tool reaches it" not in line, line


# ── R4: find person's step for unscanned letters does not reach them ──


async def test_find_person_route_for_older_letters_reaches_them(fake):
    """More than 300 letters sent and a match among the newest: older letters are not
    searched (Q8 runs only when nothing matched). The step named is "add words", which
    does not search them either."""
    box = find_t.mailbox()
    box.sent += [
        letter([f"x{n}@example.com"], sent=f"2026-0{1 + n % 9}-{1 + n % 27:02}T10:00:00Z")
        for n in range(320)
    ]
    env = await find_t.run(fake, box, kind="person", words="sam jones")
    line = env["coverage"]
    assert "only your newest 300 letters were scanned" in line, line
    assert "(add words)" not in line, line


# ── Nits fixed with them ──────────────────────────────────────────────────


def test_a_day_past_its_cap_is_said_once():
    """N3: "Partial: a day lists at most 30 events" and "Shown in part: 1 day list…"."""
    from outlook_mcp.intents import coverage

    day = {"kind": "day", "events": [{}] * 30, "events_total": 35}
    env = {
        "outcome": "answered",
        "partial": True,
        "trimmed": False,
        "understood": {"calendars": [{"id": "c"}], "not_covered": ["day_events_beyond_30"]},
        "sections": [{"name": "days", "status": "ok", "items": [day], "total": 1, "cap": 31}],
    }
    line = coverage.agenda(env, frozenset(), task_lists=None)
    assert line.count("30 events") == 1 and "list fewer events" not in line


def test_brief_routes_for_older_mail_reach_it():
    """R4 (brief): `outlook_find(kind=message, sender=…)` needs words and reads further
    back only with before; a search by the address alone reads it all."""
    from outlook_mcp.intents import coverage

    env = {
        "outcome": "answered",
        "partial": True,
        "trimmed": False,
        "understood": {
            "person": "sam@example.com",
            "window": {"start": "2026-10-27T12:00:00Z", "end": "x"},
            "not_covered": ["mail_from_them_beyond_10", "letters_to_them_beyond_10"],
        },
        "sections": [{"name": "recent", "status": "ok", "items": [], "total": 0, "cap": 10}],
    }
    line = coverage.brief(env, frozenset({"outlook_search_mail", "outlook_find"}))
    assert 'outlook_search_mail(query="from:sam@example.com") reads it all' in line
    assert 'outlook_search_mail(query="to:sam@example.com", folder="sentitems")' in line
    alone = coverage.brief(env, INTENTS_ALONE)
    assert "only the newest 10 messages from them were read (no loaded tool reaches it)" in alone


async def test_a_meeting_with_no_subject_words_does_not_claim_related_mail(fake):
    """N1: no subject words means no mail search, yet the line said "related mail"."""
    long_id = "AAMkAD" + "e" * 40
    box = brief_t.mailbox()
    box.events["cal-1"][0]["id"] = long_id
    box.events["cal-1"][0]["subject"] = "!!"
    box.attachments[long_id] = box.attachments.pop("ev-1")
    env = await brief_t.run(fake, box, meeting=long_id, tools=INTENTS_ALONE)
    assert env["outcome"] == "answered"
    assert "related_mail_not_searched" in env["understood"]["not_covered"]
    assert "the meeting's subject has no words to search by" in env["coverage"]
    assert "Complete" not in env["coverage"]
