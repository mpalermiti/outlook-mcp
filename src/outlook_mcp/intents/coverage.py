"""The ``coverage`` line of an intent answer: what the call read, and what is left.

The step-6 eval (80 requests, Sonnet) found agents layering classic reads on top of
an intent answer that already held what they fetched: the calendars again after
``outlook_agenda`` listed them, Sent Items after ``outlook_catch_up`` had checked it,
the task lists for names the answer did not carry. That double-checking cost more
than the intent call saved. So every answer says, in one line near its top, what it
read and whether that is whole, and the one step for what is not.

**The rule (PR 288 reviews).** "Complete" is said only when every read behind the
answer provably reached its end and the answer lists everything it read. The safe
state is the default: ``status`` starts from "not shown whole" and says "Complete"
only when all of these hold, so a new path cannot claim it by accident:

- the tool vouches for its reads (``Facts.proven``): it records every bounded read
  that may have stopped early (a ``$top`` that came back full or with a nextLink, a
  page budget, a skip, a failure) as a ``not_covered`` code or under ``understood``;
- ``outcome`` is not ``incomplete``, every section finished, nothing was trimmed;
- no section shows fewer items than it counted, counts without listing (``cap`` 0),
  or holds a day that lists fewer events than it counted;
- ``partial`` is false and nothing under ``understood`` says a check failed, a part
  went unread, a cursor was dropped or a gap was skipped;
- the tool states no by-design bound (``Facts.bounds``) for this call.

``partial`` follows the line (``settle_partial``): it is true exactly when the status
says Incomplete, Trimmed or Partial, and false when the line is whole or a section is
only shown to its cap.

Anything else is said plainly ("only the newest 10 messages from them were read",
"4 arrivals counted, not listed") with the one call that reaches the rest, or "no
loaded tool reaches it". ``_compose`` is the only place a line is written; the
per-tool functions below only supply facts.

The line is built from fixed server words, numbers, UTC times, resolved addresses and
tool names, never from text Graph returned (contracts §1.3): anything someone else
wrote stays under ``others_wrote``. It sits outside the size cap, like ``cursor``, and
is bounded here without ever losing its status.
"""

from __future__ import annotations

import re
from collections.abc import Collection
from dataclasses import dataclass, field

from outlook_mcp.intents.envelope import LIST_MAX, cut, has_blocking_warning
from outlook_mcp.meeting_mail import INVITATION, SERIES

COVERAGE_MAX = 600

LIST_RULES = "outlook_list_rules"
READ_MESSAGES = "outlook_read_messages"
READ_MESSAGE = "outlook_read_message"
LIST_INBOX = "outlook_list_inbox"
LIST_TASKS = "outlook_list_tasks"
LIST_EVENTS = "outlook_list_events"
LIST_THREAD = "outlook_list_thread"
SEARCH_MAIL = "outlook_search_mail"
AGENDA = "outlook_agenda"
OPEN_LOOPS = "outlook_open_loops"
FIND = "outlook_find"

NO_ROUTE = "no loaded tool reaches it"
NOT_WHOLE = "Not shown to be whole: a read here may have stopped before its end."

# The scope codes each tool declares on every call: what it never reads. They are
# named under "Not read" and do not stop an answer being whole for what it covers.
_SCOPE_WORDS = {
    "mail_outside_inbox": "other mail folders",
    "junk": "Junk",
    "secondary_calendars": "other calendars",
    "rule_filed_folders": "folders your rules file mail into",
    "older_than_window_unless_flagged_or_searched": "older conversations (unless flagged)",
    "archive": "Archive (there is none)",
}

# Every other code means a read stopped before its end. Its words; `{n}` is the number
# in the code. A code missing here is still reported, with its own words.
_CUT_WORDS = [
    (r"mail_from_them_beyond_(\d+)", "only the newest {n} messages from them were read"),
    (r"letters_to_them_beyond_(\d+)", "only your newest {n} letters to them were read"),
    (r"search_hits_beyond_(\d+)", "only the first {n} search hits were read"),
    (r"files_beyond_(\d+)_messages", "files from only the first {n} messages with files"),
    (r"day_events_beyond_(\d+)", "a day lists at most {n} events (events_total counts all)"),
    (r"events_beyond_(\d+)", "only the first {n} events on a calendar were read"),
    (r"calendars_beyond_(\d+)", "only the first {n} calendars were read"),
    (r"task_lists_beyond_(\d+)", "only the first {n} task lists were read"),
    (r"tasks_beyond_(\d+)", "only the first {n} tasks in a list were read"),
    (r"contacts_beyond_(\d+)", "only the first {n} matching contacts were read"),
    (r"received_mail_beyond_(\d+)", "only the first {n} matching received messages were read"),
    (r"sent_mail_beyond_(\d+)", "only your newest {n} letters were scanned"),
    (r"sent_beyond_(\d+)", "only your newest {n} letters were read"),
    (r"inbox_beyond_(\d+)", "only the newest {n} Inbox messages were read"),
    (r"archive_beyond_(\d+)", "only the newest {n} Archive messages were read"),
    (r"flagged_letters_beyond_(\d+)", "only {n} older flagged messages were checked for a reply"),
    (r"flagged_mail_unread", "flagged mail could not be read"),
    (r"searched_conversations_beyond_(\d+)", "only {n} older matching conversations were read"),
    (r"attachments_unread", "some messages' files could not be read"),
    (r"junk_not_told_apart", "Junk could not be told apart"),
    (r"flags_fallback_scan", "flags were found by a scan, not a filter"),
    (r"flags_older_than_scan", "flags older than the scan were not read"),
    (r"flags_beyond_first_page", "flags past the first page were not read"),
    (r"deletions_at_roll", "deletions while the calendar rolled forward are not known"),
    (r"searched_conversations_unread", "some matching conversations were not read"),
    (r"related_mail_not_searched", "the meeting's subject has no words to search by"),
]

# `understood` keys that say part of an answer is unproven, in words. A count, or a
# list whose length is the count, or true.
_UNDERSTOOD_WORDS = {
    "flags_not_checked": "{n} due flags were not checked for replies",
    "reply_checks_failed": "{n} reply checks failed",
    "replies_unconfirmed": "{n} replies could not be confirmed",
    "conversations_not_judged": "{n} conversations were not judged",
    "calendar_round_unfinished": "more calendar changes are owed",
    "flags_beyond_first_page": "flags past the first page were not read",
    "senders_not_checked": "the sender was not checked on {n} shown messages",
}
# find's message items carry `bulk_sender` from the same header read as the sender check
# (1.37.1), so a row left unread has neither: said, or an agent sorting out newsletters
# takes an unmarked row for personal mail (review of 1.37.1, S2).
_FIND_WORDS = {
    "senders_not_checked": "{n} shown messages had no sender or bulk_sender check",
}


@dataclass
class Facts:
    """What one answer read and how to reach the rest: the per-tool half of a line.

    - ``reads``: each clause with the sections it speaks for; written only when every
      one of them finished.
    - ``scope``: the codes the tool never reads by design ("Not read").
    - ``cuts``: route per cut code prefix (``search_hits``) or ``understood`` key.
    - ``rest``: per section, the step that lists its items past the cap.
    - ``bounds``: by-design limits of this call, said every time; never whole.
    - ``retry``: the step when a section failed or ran out of budget or time.
    - ``cut``: the step when the read was cut short (set only when it was).
    - ``proven``: the tool records every read that may have stopped early. Without
      it the line never says "Complete".
    - ``words``: this tool's own words for an ``understood`` key, over
      ``_UNDERSTOOD_WORDS``.
    """

    reads: list[tuple[str, tuple[str, ...]]] = field(default_factory=list)
    lead: str = "Read"
    scope: list[str] = field(default_factory=list)
    codes: list[str] = field(default_factory=list)
    cuts: dict[str, str] = field(default_factory=dict)
    rest: dict[str, str] = field(default_factory=dict)
    bounds: list[str] = field(default_factory=list)
    retry: str = "call again"
    cut: str | None = None
    trimmed: str = "a narrower call shows them"
    after: str = ""
    proven: bool = False
    whole: str = "Complete: no other tool needs to check this."
    words: dict[str, str] = field(default_factory=dict)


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


def _count(value) -> int:
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, int):
        return value
    return len(value) if isinstance(value, list | tuple) else 0


def _cut_words(code: str) -> str:
    for pattern, words in _CUT_WORDS:
        match = re.fullmatch(pattern, code)
        if match:
            return words.format(n=match.group(1) if match.groups() else "")
    return code.replace("_", " ")


def _route(facts: Facts, key: str) -> str:
    for prefix, route in facts.cuts.items():
        if key.startswith(prefix):
            return route or NO_ROUTE
    return NO_ROUTE


def _common_cuts(loaded: Collection[str]) -> dict[str, str | None]:
    """The step for each code any read tool may give, from the tools this process loads;
    ``None`` when none of them reaches it (re-review R3: never "no loaded tool" while one
    does). A tool's own ``cuts`` take precedence."""
    tasks = _tool(loaded, LIST_TASKS, f"{LIST_TASKS} with a list_id reads the rest")
    return {
        "task_lists_beyond": tasks,
        "tasks_beyond": tasks,
        "events_beyond": _tool(loaded, AGENDA, f"{AGENDA} with a shorter window reads them"),
        "calendars_beyond": _tool(loaded, AGENDA, f"{AGENDA}(calendars=…) reads the others"),
        "day_events": _tool(loaded, LIST_EVENTS, f"{LIST_EVENTS} for that day lists them"),
        "flags_not_checked": _tool(
            loaded, LIST_THREAD, f"{LIST_THREAD} on a flag's conversation shows any reply"
        ),
        "sent_beyond": _tool(
            loaded, LIST_THREAD, f"{LIST_THREAD} on a conversation shows whether you answered"
        ),
        "senders_not_checked": _tool(
            loaded, READ_MESSAGE, f"{READ_MESSAGE}(include_sender_auth=True) checks one"
        ),
        "files_beyond": _tool(loaded, FIND, f"{FIND}(kind=file) lists more"),
        "related_mail_not_searched": _tool(
            loaded, FIND, f"{FIND}(kind=message) with words from the meeting finds it"
        ),
        "attachments_unread": "call again",
    }


def _ok(env: dict, names: tuple[str, ...]) -> bool:
    by_name = {s["name"]: s for s in env["sections"]}
    return all(n in by_name and by_name[n]["status"] == "ok" for n in names)


def _gaps(env: dict, facts: Facts) -> dict[str, list[str]]:
    """Everything that keeps this answer from being whole, by kind, in words."""
    u = env.get("understood") or {}
    unfinished = [s["name"] for s in env["sections"] if s["status"] != "ok"]
    gaps: dict[str, list[str]] = {"head": [], "partial": [], "counted": [], "shown": []}
    if unfinished:
        gaps["head"].append(f"Incomplete ({', '.join(unfinished)} did not finish): {facts.retry}.")
    if facts.cut:
        gaps["head"].append(f"Incomplete: {facts.cut}.")
    elif env["outcome"] == "incomplete" and not unfinished:
        gaps["head"].append("Incomplete: call again.")
    if env.get("trimmed"):
        gaps["head"].append(f"Trimmed to fit, so some items are left out: {facts.trimmed}.")
    for code in facts.codes:
        gaps["partial"].append(f"{_cut_words(code)} ({_route(facts, code)})")
    for key, words in _UNDERSTOOD_WORDS.items():
        n = _count(u.get(key))
        if n:
            words = facts.words.get(key, words)
            gaps["partial"].append(f"{words.format(n=n)} ({_route(facts, key)})")
    gaps["partial"] += facts.bounds
    for s in env["sections"]:
        if s["status"] != "ok" or not isinstance(s.get("total"), int):
            continue
        shown = len(s["items"])
        if not s["cap"] and s["total"] > 0:
            gaps["counted"].append(
                f"{s['name']}: {s['total']} counted, not listed "
                f"({facts.rest.get(s['name']) or NO_ROUTE})"
            )
        elif s["cap"] and s["total"] > shown:
            gaps["shown"].append(
                f"{s['name']} lists {shown} of {s['total_display'] or s['total']} "
                f"({facts.rest.get(s['name']) or NO_ROUTE})"
            )
        days = [
            i
            for i in s["items"]
            if isinstance(i.get("events_total"), int)
            and i["events_total"] > len(i.get("events") or [])
        ]
        capped_days = any(c.startswith("day_events_beyond") for c in facts.codes)
        if days and not env.get("trimmed") and not capped_days:
            gaps["shown"].append(
                f"{len(days)} day{'s' if len(days) > 1 else ''} list fewer events than "
                f"events_total ({facts.rest.get('day_events') or NO_ROUTE})"
            )
    return gaps


def _bare(entries: list[str]) -> list[str]:
    """Entries without their closing route (which may hold parentheses of its own),
    for a line that runs long."""
    bare = []
    for entry in entries:
        depth, start = 0, None
        if entry.endswith(")"):
            for at in range(len(entry) - 1, -1, -1):
                depth += {")": 1, "(": -1}.get(entry[at], 0)
                if depth == 0:
                    start = at
                    break
        bare.append(entry[:start].rstrip() if start else entry)
    return bare


def status(env: dict, facts: Facts, *, level: int = 0) -> str:
    """The status from the envelope's state: the only place one is written. "Complete"
    needs ``facts.proven`` and no gap of any kind; otherwise the gaps, each with its step.

    ``level`` shortens a long status, never dropping a gap: 1 drops the routes of
    capped sections, 2 every route but the head's."""
    gaps = _gaps(env, facts)
    told = list(gaps["head"])
    partial = gaps["partial"] if level < 2 else _bare(gaps["partial"])
    counted = gaps["counted"] if level < 2 else _bare(gaps["counted"])
    shown = gaps["shown"] if level < 1 else _bare(gaps["shown"])
    if partial:
        told.append(f"Partial: {'; '.join(partial)}.")
    if counted:
        told.append(f"Counted, not listed: {'; '.join(counted)}.")
    if shown:
        told.append(f"Shown in part: {'; '.join(shown)}.")
    if env.get("partial") and not gaps["head"] and not partial:
        # A cause this module has no words for: never let it read as whole, and never
        # let the field say Partial while the line does not.
        told.append("Partial: part of it was not read (see understood).")
    if told:
        return " ".join(told)
    return facts.whole if facts.proven else NOT_WHOLE


def not_read(codes: Collection[str]) -> str:
    words = [_SCOPE_WORDS.get(c, c.replace("_", " ")) for c in codes]
    return f"Not read: {', '.join(words)}." if words else ""


def settle_partial(env: dict, facts: Facts) -> None:
    """``partial`` from the same gaps the line names (the PR 288 review's nit: the field
    stayed false while the line said "Partial" for unchecked senders).

    The rule: ``partial`` is true exactly when the status says Incomplete, Trimmed or
    Partial. A section listed only to its cap ("Shown in part", "Counted, not listed")
    was read whole, so that alone leaves it false. Already-true stays true."""
    gaps = _gaps(env, facts)
    if gaps["head"] or gaps["partial"]:
        env["partial"] = True


def _compose(env: dict, facts: Facts) -> str:
    """The line. When it runs long it gives up, in order: the Read clause, the closing
    clause, how to answer an invitation, the Not read clause, and the routes of capped
    sections. The status stays.

    Anyone can send an invitation, so the advice about one never costs the line what says
    something is missing or where the rest is (security review of 1.39.0): with one shown,
    the line has the status and the Not read clause it would have had without.

    It also settles ``partial`` (``settle_partial``), so the field and the line are
    written from the same facts in one place."""
    settle_partial(env, facts)
    clauses = [text for text, needs in facts.reads if _ok(env, needs)]
    read = f"{facts.lead} {'; '.join(clauses)}." if clauses else ""
    scope = not_read(facts.scope)
    invited = _invitations(env)
    for level in (0, 1, 2):
        state = status(env, facts, level=level)
        advised = [
            (read, scope, state, invited, facts.after),
            (None, scope, state, invited, facts.after),
            (None, scope, state, invited, ""),
        ]
        for parts in (
            *(advised if invited else ()),
            (read, scope, state, "", facts.after),
            (None, scope, state, "", facts.after),
            (None, scope, state, "", ""),
            (None, "", state, "", ""),
        ):
            if parts[0] is None:
                room = COVERAGE_MAX - len(" ".join(p for p in parts[1:] if p)) - 1
                parts = (cut(read, room) if read and room >= 40 else "", *parts[1:])
            line = " ".join(p for p in parts if p)
            if len(line) <= COVERAGE_MAX:
                return line
    return cut(status(env, facts, level=2), COVERAGE_MAX)


def _invitations(env: dict) -> str:
    """How an invitation shown as mail is answered. The 7b-2 eval (S736): told "I can't
    make trivia", agents wrote a reply to a weekly series' invitation and never asked
    which nights. Said only where one is shown, so other answers cost nothing more; never
    for one the owner sent, or one whose sender is known to have failed a check. A sender
    nobody checked (catch_up's flagged mail, a row past the header reads) still brings it:
    all it can do is send the agent to the calendar and to the user."""
    invited = [
        i["meeting"]
        for s in env["sections"]
        if s["status"] == "ok"
        for i in s["items"]
        if isinstance(i.get("meeting"), dict)
        and i["meeting"].get("what") == INVITATION
        and not i["meeting"].get("yours")
        and not has_blocking_warning(i)
    ]
    if not invited:
        return ""
    line = "Answer an invitation on the calendar, not by email."
    if any(m.get("of") == SERIES for m in invited):
        line += " One here is to a whole series: ask whether they mean one day or all."
    return line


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


def _split(codes: Collection[str], scope: Collection[str]) -> tuple[list[str], list[str]]:
    codes = list(codes)
    return [c for c in codes if c in scope], [c for c in codes if c not in scope]


# ── Per tool: facts only ──────────────────────────────────────────────────


CATCH_UP_SCOPE = ("mail_outside_inbox", "junk", "secondary_calendars")


def catch_up(env: dict, loaded: Collection[str], *, task_lists: int | None) -> str:
    u = env["understood"]
    arrivals = u.get("arrivals") or {}
    since = arrivals.get("since")
    scope, codes = _split(u.get("not_covered") or [], CATCH_UP_SCOPE)
    names = {s["name"] for s in env["sections"]}
    facts = Facts(scope=scope, codes=codes, proven=True)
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
    # Every arrival, from `since` exactly: a full UTC time, never a local date.
    inbox = (
        _tool(loaded, LIST_INBOX, f"{LIST_INBOX}(after={since}) lists every arrival")
        if since
        else None
    )
    again = "call again with the returned cursor" if env.get("cursor") else "call again"
    facts.rest = {
        k: v
        for k, v in {
            "needs_reply": inbox
            or _tool(loaded, OPEN_LOOPS, f"{OPEN_LOOPS}(direction=on_me) lists up to 25"),
            "replies_to_you": inbox,
            "other_mail": inbox,
            "invites": _tool(loaded, AGENDA, f"{AGENDA}(window=+30d) lists them"),
            "meetings_today": _tool(loaded, AGENDA, f"{AGENDA}(window=today) lists them"),
            "tasks_due": _tool(loaded, AGENDA, f"{AGENDA} lists tasks due"),
        }.items()
        if v
    }
    facts.cuts = {
        **_common_cuts(loaded),
        "calendar_round_unfinished": again,
        "reply_checks_failed": again,
    }
    facts.retry = again
    if arrivals.get("has_more"):
        facts.cut = "more mail arrived than one call reads; call again with the returned cursor"
    elif env["outcome"] == "incomplete" and not any(s["status"] != "ok" for s in env["sections"]):
        facts.cut = "part of it is past what one call reads (named under Partial)"
    if u.get("gap"):
        facts.bounds.append(
            f"mail from {u['gap'].get('from')} to {u['gap'].get('to')} was not read "
            "(more than 31 days since the last call)"
        )
    if str(u.get("cursor") or "").startswith("reset"):
        facts.bounds.append(
            f"the cursor could not be used, so this read starts at {since or 'the window'}; "
            "anything between the last call and then was not read"
        )
    if arrivals.get("from_your_address"):
        facts.bounds.append(
            f"{arrivals['from_your_address']} arrivals that claim your address are counted, not "
            f"listed ({inbox or NO_ROUTE})"
        )
    if arrivals and "invites" not in names:
        facts.bounds.append("meeting requests are reported only with focus all or calendar")
    facts.after = _bodies(env, loaded)
    return _compose(env, facts)


def agenda(
    env: dict,
    loaded: Collection[str],
    *,
    task_lists: int | None,
    named: bool = False,
    today: bool = True,
) -> str:
    """``named``: the call chose its calendars. ``today``: the window holds today, so
    overdue tasks are listed too."""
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
    due = "due in the window, or overdue" if today else "due in the window"
    facts = Facts(
        codes=list(u.get("not_covered") or []),
        reads=[
            (f"{which}, {_window(u)}", ("days", "overlaps", "invites")),
            (
                f"open tasks in {_lists(task_lists)} ({due}; undated tasks are not listed)",
                ("tasks_due",),
            ),
        ],
        rest={"overlaps": "a shorter window shows them", "invites": "a shorter window shows them"},
        trimmed="later days drop events first (events_total still counts them); "
        "a shorter window shows them",
        proven=True,
    )
    events = "a shorter window reads them"
    facts.cuts = {
        **_common_cuts(loaded),
        "calendars_beyond": "pass calendars to choose",
        "events_beyond": events,
    }
    # A day's events past its cap: no shorter window shows them, a listing does.
    day = _tool(loaded, LIST_EVENTS, f"{LIST_EVENTS} for that day lists them") or NO_ROUTE
    facts.rest["day_events"] = facts.cuts["day_events"] = day
    # With today in the window every overdue task is listed, so only a list reaches more.
    facts.rest["tasks_due"] = (
        "a shorter window shows them"
        if not today
        else _tool(loaded, LIST_TASKS, f"{LIST_TASKS} lists them") or NO_ROUTE
    )
    if u.get("events_read_until"):
        facts.cut = f"events after {u['events_read_until']} were not read; {events}"
    return _compose(env, facts)


OPEN_LOOPS_SCOPE = ("rule_filed_folders", "junk", "older_than_window_unless_flagged_or_searched")


def open_loops(env: dict, loaded: Collection[str]) -> str:
    if env["sections"] and env["sections"][0]["name"] == "candidates":
        return _candidates(env)
    u = env["understood"]
    scope, codes = _split(u.get("not_covered") or [], (*OPEN_LOOPS_SCOPE, "archive"))
    judged = u.get("judged_since")
    window = _window(u)
    if judged:
        window = f"back to {judged} of {window}"
    folders = "Inbox and Sent Items" if "archive" in scope else "Inbox, Archive and Sent Items"
    narrow = "a shorter window, or person, words or older_than"
    facts = Facts(
        scope=scope,
        codes=codes,
        reads=[
            (
                f"{folders}, {window}: a wait on you means the latest message is theirs and "
                "you have not replied; on them, the latest is yours",
                tuple(s["name"] for s in env["sections"]),
            )
        ],
        rest={"waiting_on_me": narrow, "waiting_on_them": narrow},
        cuts={
            **_common_cuts(loaded),
            "search_hits": "fewer, more exact words or a shorter window",
            "flagged_mail_unread": "call again",
            "conversations_not_judged": narrow,
            "searched_conversations": narrow,
        },
        proven=True,
    )
    if judged:
        facts.cut = f"the read stopped at judged_since; {narrow} reads the rest"
    if u.get("filed_as_other"):
        facts.bounds.append(
            f"{u['filed_as_other']} conversations Outlook filed as Other are counted, not "
            f"listed ({_tool(loaded, LIST_INBOX, LIST_INBOX + ' lists them') or NO_ROUTE})"
        )
    facts.after = _bodies(env, loaded)
    return _compose(env, facts)


# brief's sections in words.
_BRIEF_WORDS = {
    "who": "who they are",
    "recent": "mail both ways",
    "open_loops": "waits either way",
    "upcoming": "their upcoming meetings on your default calendar",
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
    person = u.get("person") if isinstance(u.get("person"), str) else None
    facts = Facts(codes=list(u.get("not_covered") or []), proven=True)
    for s in env["sections"]:
        words = _BRIEF_WORDS.get(s["name"], s["name"])
        if "meeting" in u and s["name"] == "recent":
            words = "related mail"
        if "topic" in u and s["name"] == "tasks":
            words = "matching tasks"
        if s["name"] in ("recent", "mail") and since:
            words += f" since {since}"
        facts.reads.append((words, (s["name"],)))
    search = _tool(
        loaded, FIND, f"{FIND}(kind=message) with the same words and after or before reads more"
    )
    # Mail from them past the newest few: a search that takes the address alone reads
    # it all (re-review R4: find needs words, and reads further back only with before).
    them = to_them = None
    if person:
        them = _tool(
            loaded, SEARCH_MAIL, f'{SEARCH_MAIL}(query="from:{person}") reads it all'
        ) or _tool(loaded, LIST_INBOX, f"{LIST_INBOX}(from_address={person}) lists the Inbox's")
        to_them = _tool(
            loaded,
            SEARCH_MAIL,
            f'{SEARCH_MAIL}(query="to:{person}", folder="sentitems") reads them',
        )
    facts.cuts = {
        **_common_cuts(loaded),
        "mail_from_them": them,
        "letters_to_them": to_them,
        "search_hits": search,
    }
    facts.rest = {
        k: v
        for k, v in {
            "recent": search,
            "mail": search,
            "files": _tool(loaded, FIND, f"{FIND}(kind=file) lists more"),
            "tasks": _tool(loaded, FIND, f"{FIND}(kind=task) lists more"),
            "upcoming": _tool(loaded, AGENDA, f"{AGENDA} lists them"),
            "events": _tool(loaded, AGENDA, f"{AGENDA} lists them"),
            "open_loops": _tool(loaded, OPEN_LOOPS, f"{OPEN_LOOPS}(person=…) lists them"),
        }.items()
        if v
    }
    if person:
        facts.scope.append("secondary_calendars")
    facts.after = _bodies(env, loaded)
    return _compose(env, facts)


def _candidates(env: dict) -> str:
    facts = Facts(
        whole="Several matches, so nothing was gathered: call again only with one offered in "
        "`next`; if none is, ask the user.",
        retry="the search did not finish; call again, or ask the user",
        rest={"candidates": "ask the user, or call again with more of the name"},
        proven=True,
    )
    return _compose(env, facts)


# What find searched, by kind.
_FIND_READ = {
    "message": "mail in every folder",
    "thread": "mail in every folder",
    "file": "the files of matching mail in every folder",
    "draft": "your drafts",
    "rule": "every Inbox rule",
    "folder": "every mail folder",
}
# A `$search` over all mail leaves these two out (probe p51, 12-14); a listing, an exact
# lookup (both `$filter`) and a folder's own search don't.
_SEARCH_READS = "every folder but Junk Email and Deleted Items (pass either as folder)"
_FIND_NARROW = {
    "message": "add words, sender, after, before or folder",
    "thread": "add words, sender, after, before or folder",
    "file": "add words, sender, after, before or folder",
    "event": "add words or a shorter window",
    "task": "add words, a window or task_list",
}
_MAIL_KINDS = ("message", "thread", "file")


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
    facts = Facts(
        lead="Searched", retry="call again, or " + narrow, proven=True, words=dict(_FIND_WORDS)
    )
    filters = u.get("filters") or {}
    sender_unresolved = (
        kind in _MAIL_KINDS
        and filters.get("sender")
        and (u.get("matched_kind") == "person" or u.get("sender_resolved", "") is None)
    )
    if sender_unresolved:
        facts.reads.append(("sent mail and contacts for the sender", ("matches",)))
        who = (
            "matched several people"
            if u.get("matched_kind") == "person"
            else "matched no one you have written to or saved"
        )
        facts.bounds.append(
            f"the sender {who}, so no mail was searched (pass the sender's address, or one "
            "offered in `next`)"
        )
    elif u.get("listed"):
        return _find_listing(env, loaded, facts)
    elif kind == "person":
        facts.reads.append((", ".join(list(sources) or ["sent mail"]), ("matches",)))
        if "received mail" not in sources and env["outcome"] != "exact":
            facts.bounds.append(
                "people who only wrote to you were not looked for (a higher limit looks)"
            )
        facts.codes = list(u.get("person_reads_capped") or [])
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
        if filters.get("folder") and kind in _MAIL_KINDS:
            where = where.replace("every folder", "that folder")
        elif "selection" in u and kind in _MAIL_KINDS:  # echoed by a search alone
            where = where.replace("every folder", _SEARCH_READS)
        facts.reads.append((where, ("matches",)))
    if u.get("not_searched") and env["sections"][0]["status"] == "ok":
        n = len(u["not_searched"])
        facts.bounds.append(
            f"{n} part{'s' if n > 1 else ''} of the search stopped early ({narrow})"
        )
        if env["outcome"] == "incomplete":
            facts.cut = f"the search stopped early; {narrow}, then call again"
    # Older letters are searched only when nothing matched, so more words never reach
    # them: a search of Sent Items does (re-review R4).
    older = _tool(
        loaded, SEARCH_MAIL, f'{SEARCH_MAIL}(query="to:…", folder="sentitems") searches them'
    ) or _tool(loaded, FIND, f"{FIND}(kind=message, folder=sentitems) with the name searches them")
    facts.cuts = {
        **_common_cuts(loaded),
        "contacts": narrow,
        "received_mail": narrow,
        "sent_mail": older,
    }
    limit = u.get("limit")
    facts.rest = {"matches": narrow if limit == 10 else "raise limit, up to 10"}
    if env["outcome"] == "nothing_found" and not sender_unresolved:
        facts.whole = (
            "Complete: no open task matched."
            if kind == "task"
            else "Complete: nothing matched, and a classic search would read the same."
        )
    body = _bodies(env, loaded) if kind in ("message", "thread") else ""
    facts.after = " ".join(p for p in (facts.after, body) if p)
    return _compose(env, facts)


# What a listing (no words, 1.36.1) narrows by: any of these makes an empty one
# "nothing that fits" rather than "nothing there".
_NARROWED = ("sender", "after", "before", "has_file", "tab")


def _find_listing(env: dict, loaded: Collection[str], facts: Facts) -> str:
    """A listing's line: what it listed, in what order, and the `before` (or the higher
    limit) that lists the rest. The `before` is the server's own UTC time."""
    u = env["understood"]
    filters = u.get("filters") or {}
    facts.lead = "Listed"
    facts.retry = "call again"
    facts.cuts = {**_common_cuts(loaded), **facts.cuts}
    limit = u.get("limit")
    raise_limit = f"raise limit, up to {LIST_MAX}"
    if u.get("kind") == "rule":
        facts.reads.append(("every Inbox rule", ("matches",)))
        # A rule item is its name, state and place, and whether it sends mail out: not what
        # else the rule does (review N4).
        does = _tool(loaded, LIST_RULES, f" ({LIST_RULES} shows what each does)") or ""
        facts.whole = (
            "Complete: there are no Inbox rules."
            if _none(env)
            else "Complete: every Inbox rule is listed, by name, with sends_mail_out on any "
            f"that forwards or redirects mail{does}."
        )
        more = _tool(loaded, LIST_RULES, f"{LIST_RULES} lists them all") or NO_ROUTE
    else:
        if filters.get("tab"):
            where = f"the Inbox's {'Other' if filters['tab'] == 'other' else 'Focused'} mail"
        else:
            where = "mail in that folder" if filters.get("folder") else "mail in every folder"
        facts.reads.append((f"{where}, newest first", ("matches",)))
        if _none(env):
            narrowed = any(filters.get(k) is not None for k in _NARROWED)
            facts.whole = f"Complete: nothing is there{' that fits' if narrowed else ''}."
        before = u.get("next_before")
        more = f"call again with before={before}" if before else NO_ROUTE
        facts.trimmed = more
        facts.after = _bodies(env, loaded)
        crowded = u.get("crowded_second")
        if crowded:
            # Review S1: no `before` lists the rest of one second; the next call goes
            # on past it, so say what that leaves out and what reaches it.
            ways = "narrow by sender, has_file or tab"
            if limit != LIST_MAX and not env.get("trimmed"):
                ways = f"{raise_limit}, or {ways}"
            facts.bounds.append(
                f"more messages share the second {crowded} than this answer lists, so some "
                f"of them are not listed ({ways})"
            )
    if u.get("not_searched") and env["sections"][0]["status"] == "ok":
        facts.bounds.append("only the first page of rules was read")
    facts.rest = {"matches": more if limit == LIST_MAX else f"{raise_limit}, or {more}"}
    if more == NO_ROUTE and limit != LIST_MAX:
        facts.rest = {"matches": raise_limit}
    return _compose(env, facts)


def _none(env: dict) -> bool:
    """A finished listing that holds nothing."""
    first = env["sections"][0]
    return first["status"] == "ok" and first.get("total") == 0
