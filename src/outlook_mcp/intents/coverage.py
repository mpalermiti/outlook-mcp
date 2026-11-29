"""The ``coverage`` line of an intent answer: what the call read, and what is left.

The step-6 eval (80 requests, Sonnet) found agents layering classic reads on top of
an intent answer that already held what they fetched: the calendars again after
``outlook_agenda`` listed them, Sent Items after ``outlook_catch_up`` had checked it,
the task lists for names the answer did not carry. That double-checking cost more
than the intent call saved. So every answer says, in one line near its top:

- **what it read**, only for the sections that finished: folders, calendars, task
  lists, the window, the counts;
- **whether that is whole**, and the one step for what is not.

One function, ``_compose``, writes every line from the envelope's own state:
``outcome``, each section's status, ``trimmed``, the caps and ``partial``'s causes
under ``understood``. The per-tool functions below only supply facts: which clause
each section's success allows, and the route to the rest of each section. So the
status word cannot drift from the envelope: "Complete" is written only when the
outcome is not ``incomplete``, every section finished, nothing was trimmed, no
section shows fewer items than it counted and ``partial`` is false. Otherwise it says
which, and names the step: call again (a section failed or ran out of budget or
time), narrow (a read was cut), or a loaded tool for the rest of a capped section,
or says that no loaded tool lists the rest.

The line is built from fixed server words, numbers, UTC times and tool names, never
from text Graph returned (contracts §1.3): anything someone else wrote stays under
``others_wrote``. It sits outside the size cap, like ``cursor``, and is bounded here.
"""

from __future__ import annotations

from collections.abc import Collection
from dataclasses import dataclass, field

from outlook_mcp.intents.envelope import cut

# The longest line the fixtures produce is about 500 characters. Past this, the
# "Read" clause is shortened, never the status that follows it.
COVERAGE_MAX = 600

READ_MESSAGES = "outlook_read_messages"
LIST_INBOX = "outlook_list_inbox"
LIST_TASKS = "outlook_list_tasks"
AGENDA = "outlook_agenda"
OPEN_LOOPS = "outlook_open_loops"
FIND = "outlook_find"

NO_ROUTE = "no loaded tool lists the rest"

# `not_covered` codes in words. A code missing here is written with spaces.
_NOT_READ = {
    "mail_outside_inbox": "other mail folders",
    "junk": "Junk",
    "secondary_calendars": "other calendars",
    "rule_filed_folders": "folders your rules file mail into",
    "older_than_window_unless_flagged_or_searched": "older conversations (unless flagged)",
}

# Causes of `partial` that live under `understood`, in words. Each value is a count,
# or a list whose length is the count.
_PARTLY = {
    "flags_not_checked": "{n} due flags were not checked for replies",
    "reply_checks_failed": "{n} reply checks failed",
    "replies_unconfirmed": "{n} replies could not be confirmed",
    "conversations_not_judged": "{n} conversations were not judged",
    "searched_conversations_unread": "{n} matching conversations were not read",
}


@dataclass
class Facts:
    """What one answer read and how to reach the rest: the per-tool half of a line.

    ``reads``: each clause with the sections it speaks for; a clause is written only
    when every one of them finished. ``rest``: per section, the step that lists its
    items past the cap (missing: no loaded tool does). ``retry``, ``cut`` and
    ``trimmed``: the step for a section that did not finish, for a read cut short
    (outcome ``incomplete`` with every section finished), and for the size cap.
    """

    reads: list[tuple[str, tuple[str, ...]]] = field(default_factory=list)
    lead: str = "Read"
    not_read: list[str] = field(default_factory=list)
    partly: list[str] = field(default_factory=list)
    rest: dict[str, str] = field(default_factory=dict)
    retry: str = "call again"
    cut: str = "call again"
    trimmed: str = "a narrower call shows them"
    after: str = ""  # a closing clause, such as how to open a body
    whole: str = "Complete: no other tool needs to check this."


def with_coverage(env: dict, line: str) -> dict:
    """``env`` with ``coverage`` placed right after ``outcome``, where it is read first."""
    placed: dict = {}
    for key, value in env.items():
        if key == "coverage":
            continue
        placed[key] = value
        if key == "outcome":
            placed["coverage"] = cut(line, COVERAGE_MAX)
    return placed


def not_read(codes: Collection[str]) -> str:
    """``not_covered`` codes as one clause, or ``""`` when there are none."""
    words = [_NOT_READ.get(c, c.replace("_", " ")) for c in codes]
    return f"Not read: {', '.join(words)}." if words else ""


def _count(value) -> int:
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, int):
        return value
    return len(value) if isinstance(value, list | tuple) else 0


def partly_reasons(env: dict) -> list[str]:
    """Why the answer is ``partial`` beyond its sections, from ``understood``."""
    u = env.get("understood") or {}
    reasons = [text.format(n=_count(u[k])) for k, text in _PARTLY.items() if _count(u.get(k))]
    if u.get("flags_beyond_first_page"):
        reasons.append("flags past the first page were not read")
    return reasons


def _ok(env: dict, names: tuple[str, ...]) -> bool:
    by_name = {s["name"]: s for s in env["sections"]}
    return all(n in by_name and by_name[n]["status"] == "ok" for n in names)


def _short(env: dict) -> list[dict]:
    """The finished sections that show fewer items than they counted."""
    return [
        s
        for s in env["sections"]
        if s["status"] == "ok"
        and s["cap"]
        and isinstance(s["total"], int)
        and s["total"] > len(s["items"])
    ]


def status(env: dict, facts: Facts) -> str:
    """Whether the answer is whole, from the envelope's state, and the step for what
    is not. The only place a status word is written."""
    unfinished = [s["name"] for s in env["sections"] if s["status"] != "ok"]
    told: list[str] = []
    if unfinished:
        told.append(f"Incomplete ({', '.join(unfinished)} did not finish): {facts.retry}.")
    elif env["outcome"] == "incomplete":
        told.append(f"Incomplete: {facts.cut}.")
    if env.get("trimmed"):
        told.append(f"Trimmed to fit, so some items are left out: {facts.trimmed}.")
    shown = [
        f"{s['name']} lists {len(s['items'])} of {s['total_display'] or s['total']} "
        f"({facts.rest.get(s['name']) or NO_ROUTE})"
        for s in _short(env)
    ]
    if shown:
        told.append(f"Shown in part: {'; '.join(shown)}.")
    reasons = [*facts.partly, *partly_reasons(env)]
    if reasons:
        told.append(f"Partial: {'; '.join(reasons)}.")
    elif env.get("partial") and not told:
        # A cause this module has no words for: never let it read as whole.
        told.append("Partial: part of it was not read (see understood).")
    return " ".join(told) or facts.whole


def _compose(env: dict, facts: Facts) -> str:
    """The line: what was read (finished sections only), what was not, the status."""
    clauses = [text for text, needs in facts.reads if _ok(env, needs)]
    read = f"{facts.lead} {'; '.join(clauses)}." if clauses else ""
    tail = " ".join(p for p in (not_read(facts.not_read), status(env, facts), facts.after) if p)
    if read and len(read) + 1 + len(tail) > COVERAGE_MAX:
        read = cut(read, max(COVERAGE_MAX - len(tail) - 1, 40))
    return " ".join(p for p in (read, tail) if p)


def _bodies(env: dict, loaded: Collection[str]) -> str:
    """How to open full text, when a finished section shows mail and the tool loads."""
    shows_mail = any(
        s["status"] == "ok"
        and any(
            i.get("kind") in ("message", "thread") or "last_message_id" in i for i in s["items"]
        )
        for s in env["sections"]
    )
    if READ_MESSAGES not in loaded or not shows_mail:
        return ""
    return f"Open a body ({READ_MESSAGES}) only where a preview can't answer."


def _day(moment: str | None) -> str:
    """The date of an envelope UTC time, ``YYYY-MM-DD``."""
    return (moment or "")[:10]


def _window(understood: dict) -> str:
    window = understood.get("window") or {}
    if not window.get("start"):
        return ""
    return f"{window['start']} to {window['end']}"


def _lists(count: int | None) -> str:
    if count is None:
        return "your To Do lists"
    return f"{count} To Do list{'' if count == 1 else 's'}"


def _tool(loaded: Collection[str], tool: str, text: str) -> str | None:
    return text if tool in loaded else None


# ── Per tool: facts only ──────────────────────────────────────────────────


def catch_up(env: dict, loaded: Collection[str], *, task_lists: int | None) -> str:
    u = env["understood"]
    arrivals = u.get("arrivals") or {}
    since = arrivals.get("since")
    facts = Facts(not_read=list(u.get("not_covered") or []))
    if arrivals:
        facts.reads.append(
            (
                f"Inbox mail since {since} ({arrivals.get('total')} new), checked against "
                "Sent Items (needs_reply leaves out threads you answered), and flagged mail",
                ("needs_reply", "replies_to_you", "follow_ups"),
            )
        )
    facts.reads.append(("your default calendar", ("invites",)))
    facts.reads.append(
        (f"open tasks due by {_day(u.get('horizon'))} in {_lists(task_lists)}", ("tasks_due",))
    )
    inbox = (
        _tool(loaded, LIST_INBOX, f"{LIST_INBOX}(after={_day(since)}) lists every arrival")
        if since
        else None
    )
    waits = _tool(loaded, OPEN_LOOPS, f"{OPEN_LOOPS}(direction=on_me) lists up to 25")
    facts.rest = {
        k: v
        for k, v in {
            "needs_reply": inbox or waits,
            "replies_to_you": inbox,
            "follow_ups": _tool(loaded, OPEN_LOOPS, f"{OPEN_LOOPS} lists flagged letters"),
            "invites": _tool(loaded, AGENDA, f"{AGENDA} lists them"),
            "meetings_today": _tool(loaded, AGENDA, f"{AGENDA}(window=today) lists them"),
            "calendar_changes": _tool(loaded, AGENDA, f"{AGENDA} shows the days"),
            "tasks_due": _tool(loaded, AGENDA, f"{AGENDA} lists tasks due"),
        }.items()
        if v
    }
    facts.retry = "call again with the returned cursor" if env.get("cursor") else "call again"
    if arrivals.get("has_more"):
        facts.cut = "more mail arrived than one call reads; call again with the returned cursor"
    else:
        facts.cut = "what is under Not read is past what one call reads"
    facts.after = _bodies(env, loaded)
    return _compose(env, facts)


def agenda(env: dict, *, task_lists: int | None, named: bool = False) -> str:
    """``named``: the call chose its calendars, so the others were not read."""
    u = env["understood"]
    count = len(u.get("calendars") or [])
    beyond = u.get("calendars_beyond_5") or 0
    plural = "" if count == 1 else "s"
    if named:
        which = f"the {count} calendar{plural} named"
    elif beyond:
        which = f"the first {count} of your {count + beyond} calendars"
    else:
        which = f"all {count} of your calendars" if count > 1 else "your calendar"
    facts = Facts(
        not_read=[c for c in (u.get("not_covered") or []) if c != "calendars_beyond_5"],
        reads=[
            (f"{which}, {_window(u)}", ("days", "overlaps", "invites")),
            (
                f"open tasks in {_lists(task_lists)} (due in the window, or overdue; "
                "undated tasks are not listed)",
                ("tasks_due",),
            ),
        ],
        rest={k: "a shorter window shows them" for k in ("overlaps", "invites", "tasks_due")},
        trimmed="later days drop events first (events_total still counts them); "
        "a shorter window shows them",
    )
    if beyond:
        facts.partly.append(f"{beyond} more calendars were not read (pass calendars to choose)")
    if u.get("events_read_until"):
        facts.cut = (
            f"events after {u['events_read_until']} were not read; a shorter window reads them"
        )
    return _compose(env, facts)


def open_loops(env: dict, loaded: Collection[str]) -> str:
    if env["sections"] and env["sections"][0]["name"] == "candidates":
        return _candidates(env)
    u = env["understood"]
    judged = u.get("judged_since")
    window = _window(u)
    if judged:
        window = f"back to {judged} of {window}"
    narrow = "call again with person, words or older_than to narrow"
    facts = Facts(
        not_read=list(u.get("not_covered") or []),
        reads=[
            (
                f"Inbox, Archive and Sent Items, {window}: a wait on you means the latest "
                "message is theirs and you have not replied; on them, the latest is yours",
                tuple(s["name"] for s in env["sections"]),
            )
        ],
        rest={"waiting_on_me": narrow, "waiting_on_them": narrow},
        cut="the read stopped at judged_since; a shorter window, or person, words or "
        "older_than, reads the rest",
    )
    facts.after = _bodies(env, loaded)
    return _compose(env, facts)


# brief's sections in words, per form.
_BRIEF_WORDS = {
    "who": "who they are",
    "recent": "mail both ways",
    "open_loops": "waits either way",
    "upcoming": "their upcoming meetings",
    "files": "files",
    "tasks": "linked tasks",
    "meeting": "the meeting",
    "attendees": "its attendees' answers",
    "mail": "matching mail",
    "events": "events",
}


def brief(env: dict, loaded: Collection[str]) -> str:
    if env["sections"] and env["sections"][0]["name"] == "candidates":
        return _candidates(env)
    u = env["understood"]
    since = _day((u.get("window") or {}).get("start"))
    meeting = "meeting" in u
    facts = Facts(not_read=list(u.get("not_covered") or []))
    for s in env["sections"]:
        words = _BRIEF_WORDS.get(s["name"], s["name"])
        if meeting and s["name"] == "recent":
            words = "related mail"
        if "topic" in u and s["name"] == "tasks":
            words = "matching tasks"
        if s["name"] in ("recent", "mail") and since:
            words += f" since {since}"
        facts.reads.append((words, (s["name"],)))
    mail = _tool(loaded, FIND, f"{FIND}(kind=message) lists more")
    facts.rest = {
        k: v
        for k, v in {
            "recent": mail,
            "mail": mail,
            "files": _tool(loaded, FIND, f"{FIND}(kind=file) lists more"),
            "tasks": _tool(loaded, FIND, f"{FIND}(kind=task) lists more"),
            "upcoming": _tool(loaded, AGENDA, f"{AGENDA} lists them"),
            "events": _tool(loaded, AGENDA, f"{AGENDA} lists them"),
            "open_loops": _tool(loaded, OPEN_LOOPS, f"{OPEN_LOOPS}(person=…) lists them"),
        }.items()
        if v
    }
    facts.after = _bodies(env, loaded)
    return _compose(env, facts)


def _candidates(env: dict) -> str:
    facts = Facts(
        whole="Several matches, so nothing was gathered: call again only with one offered in "
        "`next`; if none is, ask the user.",
        retry="the search did not finish; call again, or ask the user",
        cut="the search did not finish; call again, or ask the user",
        rest={"candidates": "ask the user, or call again with more of the name"},
    )
    return _compose(env, facts)


# What find searched, by kind, when its sources say no more.
_FIND_READ = {
    "message": "mail in every folder",
    "thread": "mail in every folder",
    "file": "the files of matching mail in every folder",
    "draft": "your drafts",
    "rule": "every Inbox rule",
    "folder": "every mail folder",
}
_FIND_NARROW = {
    "message": "add words, sender, after, before or folder",
    "thread": "add words, sender, after, before or folder",
    "file": "add words, sender, after, before or folder",
    "event": "add words or a shorter window",
    "task": "add words, a window or task_list",
}


def find(
    env: dict,
    loaded: Collection[str],
    *,
    task_lists: int | None = None,
    sources: Collection[str] = (),
) -> str:
    u = env["understood"]
    kind = u.get("kind")
    narrow = _FIND_NARROW.get(kind, "add words")
    facts = Facts(lead="Searched", retry="call again, or " + narrow, cut=narrow + ", then again")
    if kind == "person":
        searched = list(sources) or ["sent mail"]
        facts.reads.append((", ".join(searched), ("matches",)))
        if "received mail" not in searched and env["outcome"] != "exact":
            facts.partly.append("people who only wrote to you were not looked for")
    elif kind == "event":
        facts.reads.append(
            (f"the subjects and attendees on your calendars, {_window(u)}", ("matches",))
        )
    elif kind == "task":
        facts.reads.append((f"open tasks in {_lists(task_lists)}", ("matches",)))
        if env["outcome"] != "exact":
            facts.after = "Completed tasks were not searched" + (
                f" ({LIST_TASKS} has them)." if LIST_TASKS in loaded else "."
            )
    else:
        where = _FIND_READ.get(kind, kind or "")
        if (u.get("filters") or {}).get("folder") and kind in ("message", "thread", "file"):
            where = where.replace("every folder", "that folder")
        facts.reads.append((where, ("matches",)))
    limit = u.get("limit")
    facts.rest = {"matches": "add words or filters" if limit == 10 else "raise limit, up to 10"}
    if env["outcome"] == "nothing_found":
        facts.whole = (
            "Complete: no open task matched."
            if kind == "task"
            else "Complete: nothing matched, and a classic search would read the same."
        )
    body = _bodies(env, loaded) if kind in ("message", "thread") else ""
    facts.after = " ".join(p for p in (facts.after, body) if p)
    return _compose(env, facts)
