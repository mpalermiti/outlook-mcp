"""The ``coverage`` line of an intent answer: what the call read, and what is left.

The step-6 eval (80 requests, Sonnet) found agents layering classic reads on top of
an intent answer that already held what they fetched: the calendars again after
``outlook_agenda`` listed them, Sent Items after ``outlook_catch_up`` had checked it,
the task lists for names the answer did not carry. That double-checking cost more
than the intent call saved. So every answer says, in one line near its top:

- **what it read**: folders, calendars, task lists, the window, the counts;
- **whether that is complete**, never claiming so when ``outcome`` is ``incomplete``,
  a section did not finish, or the answer was trimmed;
- **the one call for anything it did not cover** (a section cut at its cap, the
  bodies behind previews), naming only tools this process loads.

The line is built from fixed server words, numbers, UTC times and tool names, never
from text Graph returned (contracts §1.3): anything someone else wrote stays under
``others_wrote``. It sits outside the size cap, like ``cursor``, and is bounded here.
"""

from __future__ import annotations

from collections.abc import Collection

from outlook_mcp.intents.envelope import cut

# The longest line this module writes is about 450 characters; this is a backstop.
COVERAGE_MAX = 600

READ_MESSAGES = "outlook_read_messages"
LIST_INBOX = "outlook_list_inbox"
LIST_TASKS = "outlook_list_tasks"

# `not_covered` codes in words. A code missing here is written with spaces.
_NOT_READ = {
    "mail_outside_inbox": "other mail folders",
    "junk": "Junk",
    "secondary_calendars": "other calendars",
    "rule_filed_folders": "folders your rules file mail into",
    "older_than_window_unless_flagged_or_searched": "older conversations (unless flagged)",
}


def with_coverage(env: dict, line: str) -> dict:
    """``env`` with ``coverage`` placed right after ``outcome``, where it is read first."""
    line = cut(line, COVERAGE_MAX)
    placed: dict = {}
    for key, value in env.items():
        if key == "coverage":
            continue
        placed[key] = value
        if key == "outcome":
            placed["coverage"] = line
    return placed


def not_read(codes: Collection[str]) -> str:
    """``not_covered`` codes as one clause, or ``""`` when there are none."""
    words = [_NOT_READ.get(c, c.replace("_", " ")) for c in codes]
    return f"Not read: {', '.join(words)}." if words else ""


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


def status(
    env: dict,
    *,
    again: str = "call again for the rest",
    rest: dict[str, str] | None = None,
    trimmed: str = "a narrower call shows them",
    partly: str = "see not_covered",
) -> str:
    """Whether the answer is whole, in words, and the one call for what is not.

    ``again``: what to do when the answer is ``incomplete``. ``rest``: per section,
    how to see the items past its cap. ``trimmed``: how to see what the size cap cut.
    ``partly``: where an answer that is ``partial`` for another reason (a source
    read only in part) says what was missed. "Complete" only when ``partial`` is false.
    """
    unfinished = [s["name"] for s in env["sections"] if s["status"] != "ok"]
    if env["outcome"] == "incomplete" or unfinished:
        which = f" ({', '.join(unfinished)} did not finish)" if unfinished else ""
        return f"Incomplete{which}: {again}."
    if env.get("trimmed"):
        return f"Trimmed to fit, so some items are left out: {trimmed}."
    told = []
    for s in _short(env):
        how = (rest or {}).get(s["name"])
        shown = f"{s['name']} lists {len(s['items'])} of {s['total_display'] or s['total']}"
        told.append(f"{shown} ({how})" if how else shown)
    if env.get("partial"):
        head = f"Partial: some sources were read only in part ({partly})"
        return f"{head}; {'; '.join(told)}." if told else f"{head}."
    if not told:
        return "Complete: no other tool needs to check this."
    return f"Complete, but {'; '.join(told)}."


def bodies(loaded: Collection[str]) -> str:
    """The follow-up for full text, when a preview can't answer, or ``""``."""
    if READ_MESSAGES not in loaded:
        return ""
    return f"Open a body ({READ_MESSAGES}) only where a preview can't answer."


def join(*parts: str) -> str:
    return " ".join(p for p in parts if p)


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


# ── Per tool ──────────────────────────────────────────────────────────────


def catch_up(env: dict, loaded: Collection[str], *, task_lists: int | None) -> str:
    u = env["understood"]
    names = {s["name"] for s in env["sections"]}
    read = []
    arrivals = u.get("arrivals")
    if arrivals is not None:
        read.append(
            f"Inbox mail since {arrivals['since']} ({arrivals['total']} new), checked against "
            "Sent Items (needs_reply leaves out threads you answered), and flagged mail"
        )
    if "invites" in names:
        read.append("your default calendar")
    if "tasks_due" in names:
        read.append(f"open tasks due by {_day(u.get('horizon'))} in {_lists(task_lists)}")
    since = (arrivals or {}).get("since")
    listing = (
        f"{LIST_INBOX}(after={_day(since)}) lists every arrival"
        if LIST_INBOX in loaded and since
        else ""
    )
    rest = {"needs_reply": listing, "replies_to_you": listing}
    if (arrivals or {}).get("has_more"):
        again = "more mail arrived than one call reads; call again with the returned cursor"
    else:
        again = "part of it is past what one call reads (see not_covered)"
    line = join(
        f"Read {'; '.join(read)}." if read else "",
        not_read(u.get("not_covered") or []),
        status(env, again=again, rest=rest),
        bodies(loaded) if arrivals is not None else "",
    )
    return line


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
    read = f"Read {which}, {_window(u)}"
    if u.get("include_tasks"):
        read += (
            f", and open tasks in {_lists(task_lists)} (due in the window, or overdue; "
            "undated tasks are not listed)"
        )
    codes = [c for c in (u.get("not_covered") or []) if c != "calendars_beyond_5"]
    return join(
        read + ".",
        not_read(codes),
        status(
            env,
            again="the days after events_read_until are not known; a shorter window reads them",
            trimmed="later days drop events first (events_total still counts them); "
            "a shorter window shows them",
        ),
    )


def open_loops(env: dict, loaded: Collection[str]) -> str:
    if env["outcome"] == "candidates" or env["sections"][0]["name"] == "candidates":
        return _candidates(env)
    u = env["understood"]
    read = (
        f"Read Inbox, Archive and Sent Items, {_window(u)}: a wait on you means the latest "
        "message is theirs and you have not replied; on them, the latest is yours"
    )
    narrow = "call again with person, words or older_than to narrow"
    return join(
        read + ".",
        not_read(u.get("not_covered") or []),
        status(env, rest={"waiting_on_me": narrow, "waiting_on_them": narrow}),
        bodies(loaded),
    )


def brief(env: dict, loaded: Collection[str]) -> str:
    if env["sections"] and env["sections"][0]["name"] == "candidates":
        return _candidates(env)
    u = env["understood"]
    since = _day((u.get("window") or {}).get("start"))
    if "meeting" in u:
        read = "Read the meeting, its attendees' answers, and mail and files about it"
    elif "person" in u:
        read = (
            f"Read mail to and from them since {since}, waits either way, their upcoming "
            "meetings, files and linked tasks"
        )
    else:
        read = f"Read mail matching the words since {since}, events, files and tasks"
    return join(
        read + ".",
        not_read(u.get("not_covered") or []),
        status(env),
        bodies(loaded),
    )


def _candidates(env: dict) -> str:
    if env["outcome"] == "incomplete":
        return "Incomplete: the search did not finish; call again, or ask the user."
    return (
        "Several matches, so nothing was gathered: call again only with one offered in "
        "`next`; if none is, ask the user."
    )


# What find searched, by kind.
_FIND_READ = {
    "person": "Searched your sent mail, saved contacts and received mail",
    "message": "Searched mail in every folder",
    "thread": "Searched mail in every folder",
    "file": "Searched the files of matching mail in every folder",
    "draft": "Searched your drafts",
    "rule": "Searched every Inbox rule",
    "folder": "Searched every mail folder",
}


def find(env: dict, loaded: Collection[str], *, task_lists: int | None = None) -> str:
    u = env["understood"]
    kind = u.get("kind")
    extra = ""
    if kind == "event":
        read = f"Searched the subjects and attendees on your calendars, {_window(u)}"
    elif kind == "task":
        read = f"Searched open tasks in {_lists(task_lists)}"
        extra = "Completed tasks were not searched" + (
            f" ({LIST_TASKS} has them)." if LIST_TASKS in loaded else "."
        )
    else:
        read = _FIND_READ.get(kind, "Searched")
        if (u.get("filters") or {}).get("folder") and kind in ("message", "thread", "file"):
            read = read.replace("every folder", "that folder")
    if env["outcome"] == "nothing_found" and kind == "task":
        verdict = "Complete: no open task matched."
    elif env["outcome"] == "nothing_found":
        verdict = "Complete: nothing matched, and a classic search would read the same."
    else:
        verdict = status(
            env,
            again="the search did not finish (see not_searched)",
            partly="see not_searched",
            rest={"matches": "raise limit, up to 10, or add words"},
        )
    opened = bodies(loaded) if kind in ("message", "thread") and env["sections"][0]["items"] else ""
    return join(read + ".", extra, verdict, opened)
