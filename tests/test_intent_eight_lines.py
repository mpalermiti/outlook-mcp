"""Eight lines: P-UI1 on Claude Code 2.1.346 (contracts §5.1, §9.2).

Claude Code 2.1.346 draws two more rows on every act tool's approval prompt than 2.1.340
did: "This tool: outlook — …" under the description, and "2. Yes, and don't ask again for
this tool in this project". So at 80x24 the rows beside the summary went from 13 to 15,
and a summary of more than 8 lines lost its first lines off the top of the screen
(evals ``probes/p-ui1/far-reaching-1211.results.md``: the shipped ``outlook_carry_out``
hid lines 1 and 2 of a 10-line summary). Every act summary is now at most 8 lines
(``says.SAYS_MAX_LINES``), and ``outlook_carry_out``'s description takes one row, not two,
which leaves one row spare for the next client change.

What each summarizer does with a plan that needed 9 or 10 lines:

- **tidy** aggregates (§5.1, "bulk plans aggregate"): a plan without ``from_now_on`` has
  at most 8 already. A plan with it (7b step 2, carried out by
  ``outlook_carry_out_far_reaching``) has no "From …" count lines: its rule's or
  override's own lines name every sender, and they are what it keeps doing, so they are
  never folded. A rule whose senders don't fit those lines is refused.
- **schedule** is one event, nothing to aggregate: refused, never cut, and told what to
  leave out (``schedule.TOO_LONG``; one that reaches people has refusals of its own,
  held by ``test_intent_schedule_people.py``).
- **undo** shows every effect and every reason something was left out (7a step 4): refused,
  never cut (``undo.TOO_MANY_KINDS``).

Line 1, what keeps acting or can't be undone, is never the line that goes.
"""

from __future__ import annotations

import json
from datetime import datetime, timedelta, timezone

import pytest

from outlook_mcp.intents import plans, schedule, shapes, tidy, undo
from outlook_mcp.intents.says import (
    FROM_NOW_ON,
    PROMPT_WIDTH,
    SAYS_MAX_LINES,
    check_says,
    display_width,
    slot_line,
)

NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)
ACCOUNT = "owner@example.com"
ZONE = "America/Los_Angeles"
LONG_ZONE = "America/Argentina/ComodRivadavia"


def _fits(lines: list[str]) -> None:
    assert 1 <= len(lines) <= SAYS_MAX_LINES, lines
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines), lines


# ── The cap ───────────────────────────────────────────────────────────────


def test_eight_lines_is_the_most_an_act_summary_has():
    assert SAYS_MAX_LINES == 8
    eight = [f"Line {n:02d} " + "x" * 54 for n in range(8)]
    assert check_says(eight) == eight
    with pytest.raises(ValueError, match="1 to 8 lines"):
        check_says([*eight, "Line 09"])


def test_a_review_only_preview_keeps_one_line_more_than_a_summary():
    """A blocked plan's preview adds "Review only: …" ahead of the type's lines. It is
    never carried out, so it never reaches an approval prompt."""
    plan = {"says": [f"Line {n}" for n in range(SAYS_MAX_LINES)]}
    blocked = {"later_version": True, "read_only": False, "missing": [], "needs_setting": []}
    shown = plans.review_only(plan, blocked)["says"]
    assert len(shown) == SAYS_MAX_LINES + 1
    assert shown[0].startswith(plans.REVIEW_ONLY)


# ── tidy: a plan with `from_now_on` names its senders in its own lines ─────

_SOURCE = {
    "folder_id": "AAMkInboxSub",
    "folder_path": "Inbox/Newsletters and announcements/2026/Vendors and partners",
}
_ARCHIVE_TARGET = {
    "folder_id": "AAMkVendorUpdates",
    "folder_path": "Archive by year/2026/Vendors and partners/Client updates",
    "well_known": None,
    "within": None,
}
# A plan that keeps acting shows the folder it files into whole, or is refused (review of
# a6a57fc, finding 2): its rule tests use a path that fits its lines.
_RULE_TARGET = {
    "folder_id": "AAMkClientUpdates",
    "folder_path": "Archive by year/2026/Client updates",
    "well_known": None,
    "within": None,
}
_DELETED = {
    "folder_id": "AAMkDeleted",
    "folder_path": "Deleted Items",
    "well_known": "deleteditems",
    "within": None,
}
# Five senders whose addresses fill both of the rule's sender lines to 62 columns.
_FIVE = [
    ("news@example.com", 19),
    ("hr@example.org", 15),
    ("it@example.net", 11),
    ("newsletter@example.com", 31),
    ("billing@example.org", 24),
]


def _rows(counts: list[tuple[str, int]]) -> list[dict]:
    rows, i = [], 0
    for address, n in counts:
        for _ in range(n):
            rows.append(
                {
                    "id": f"AAMkInvented{i:03d}",
                    "from": {"emailAddress": {"address": address}},
                    "receivedDateTime": f"2026-{1 + i // 31 % 4:02d}-{1 + i % 28:02d}T17:00:00Z",
                    "subject": f"Invented {i}",
                }
            )
            i += 1
    return rows


# A plan that keeps acting shows the folder it tidies whole too (round 4 follow-up): at
# "the oldest 100 of 1,284" its line leaves 26 columns.
_RULE_SOURCE = {"folder_id": "AAMkInboxSub", "folder_path": "Inbox/Vendors and partners"}


def _tidy(counts, *, action="move", target=_ARCHIVE_TARGET, read_receipts=0, **kwargs) -> dict:
    if kwargs.get("from_now_on") is not None:
        kwargs.setdefault("source", _RULE_SOURCE)
    return tidy.build_plan(
        plan_id=plans.new_plan_id(),
        account=ACCOUNT,
        zone=ZONE,
        made=NOW,
        action=action,
        selection={
            "from": [address for address, _ in counts],
            "from_domain": [],
            "older_than": None,
            "newer_than": None,
            "unread": None,
        },
        source=kwargs.pop("source", _SOURCE),
        target=target,
        rows=_rows(counts),
        total=1284,
        exact=True,
        read_receipts=read_receipts,
        **kwargs,
    )


def test_tidys_longest_rule_plan_names_its_senders_in_the_rules_own_lines():
    """10 lines in 1.36.1: the rule's 4, the action, which, received and 3 sender lines.
    From 7b step 2, 7: the rule's lines stay whole, line 1 first, and they name every
    sender, so there is no count of this run's senders (no 1.36.2 fold line either)."""
    says_lines = _tidy(_FIVE, target=_RULE_TARGET, from_now_on="rule")["says"]
    assert says_lines == [
        "From now on, without asking: move new mail from 5 senders",
        "The rule moves it to «Archive by year/2026/Client updates»",
        "Rule senders: news@example.com, hr@example.org, it@example.net",
        "More rule senders: newsletter@example.com, billing@example.org",
        "Move 100 messages to «Archive by year/2026/Client updates»",
        "Which: the oldest 100 of 1,284 in «Inbox/Vendors and partners»",
        "Received 1 Jan 2026 to 16 Apr 2026",
    ]
    _fits(says_lines)


def test_a_rule_plan_has_no_count_of_this_runs_senders():
    counts = [("newsletter@example.com", 60), ("billing@example.org", 40)]
    says_lines = _tidy(counts, target=_RULE_TARGET, from_now_on="rule")["says"]
    assert says_lines[0].startswith(FROM_NOW_ON)
    assert "Rule senders: newsletter@example.com, billing@example.org" in says_lines
    assert not [line for line in says_lines[1:] if line.startswith(("From ", "And "))]
    _fits(says_lines)


def test_a_rule_sender_too_long_for_one_line_takes_the_next_never_a_cut():
    """As the two-line packing does (review S2): a sender that doesn't fit beside the
    others opens the next line whole, and the others follow it."""
    long = "weekly.digest@announcements.example.com"  # fits a rule line alone
    counts = [(long, 50), ("hr@example.org", 30), ("it@example.net", 20)]
    plan = _tidy(counts, target=_RULE_TARGET, from_now_on="rule")
    assert plan["says"][2:4] == [
        f"Rule senders: {long}",
        "More rule senders: hr@example.org, it@example.net",
    ]
    assert len(plan["says"]) == 7
    _fits(plan["says"])


def test_an_override_plan_at_its_longest_is_eight_lines():
    """The override's longest: its 2 lines and the line for a sender pinned to Focused,
    a move into a folder inside Deleted Items and its fixed line, one left out for a
    read receipt, which, received: 8, with no count of senders (its line names the one)."""
    sender = "quarterly.newsletters@members-updates.example.com"
    plan = _tidy(
        [(sender, 99)],
        target={
            "folder_id": "AAMkOldNews",
            "folder_path": "Deleted Items/Old newsletters/2025",
            "well_known": None,
            "within": "deleteditems",
        },
        read_receipts=1,
        from_now_on="other",
        override_was="focused",
    )
    assert len(plan["says"]) == SAYS_MAX_LINES
    assert plan["says"][0].startswith(FROM_NOW_ON)
    assert plan["says"][1] == f"That sender: {sender}"
    assert plan["says"][2] == tidy.OVERRIDE_WAS_FOCUSED
    _fits(plan["says"])


def test_a_deleting_rule_with_two_sender_lines_and_a_read_receipt_line_fits_eight():
    """1.36.2 refused this plan: its 8 lines left none for the fold line. With no count
    of senders it is 8: the rule's 4, the action, read receipts, which, received. It
    stays review-only (a deleting rule needs a later version), so it never reaches a
    prompt, but it is held to the same cap and widths."""
    counts = [(address, n - 1 if address == "it@example.net" else n) for address, n in _FIVE]
    plan = _tidy(counts, action="delete", target=_DELETED, read_receipts=1, from_now_on="rule")
    assert plan["says"][0] == "From now on, without asking, DELETE new mail from 5 senders"
    assert len(plan["says"]) == SAYS_MAX_LINES
    _fits(plan["says"])


# ── schedule: one event, nothing to aggregate: refused, never cut ───────


def _when(minutes: int) -> dict:
    return shapes.when_at(NOW + timedelta(minutes=minutes), LONG_ZONE)


def _schedule(*, place: bool = True, note: bool = True, show_as: str = "workingElsewhere"):
    """Schedule's longest plan that 1.36.1 carried out (P-UI1's K1): an update by key on
    a named calendar, renamed and moved, in a long zone, with a place, a note, a changed
    free/busy and 10 overlaps; right-to-left old and new titles."""
    plan_id = plans.new_plan_id()
    item = {
        "op": "update_by_key",
        "calendar_id": "AAMkCalKids",
        "calendar_name": "Kids and school pickups, every term",
        "own_calendar": True,
        "fields": {
            "agent_wrote": {
                "subject": "اجتماع مع سارة 3",
                "location": "Dental surgery, 4th floor, 1200 Main Street" if place else None,
                "body": "Bring the insurance card and the referral letter" if note else None,
            },
            "start": _when(60 * 26),
            "end": _when(60 * 50),
            "online": False,
            "recurrence": None,
            "show_as": show_as,
            "key": "booking:ABC123",
        },
        "attendees": [],
        "marker": plans.plan_marker(plan_id, 0),
        "from_message_id": None,
        "availability": "no_attendees",
        "conflicts": [
            {"id": f"AAMkConflict{n}", "start": _when(60 * 26), "end": _when(60 * 27)}
            for n in range(schedule.CONFLICTS_MAX)
        ],
        "notify": [],
        "existing": shapes.event_ref(
            id="AAMkEventOld",
            etag='W/"CQAAABYAAA0001"',
            series_master_id=None,
            type="singleInstance",
            is_organizer=True,
            own_calendar=True,
            start=_when(60 * 2),
            end=_when(60 * 3),
            organizer=shapes.who(ACCOUNT, known=True),
            attendees=[],
            subject="פגישה עם דנה 2",
        ),
        "existing_show_as": "free",
    }
    return plans.make_plan(
        "schedule", plan_id=plan_id, account=ACCOUNT, zone=LONG_ZONE, made=NOW, items=[item]
    )


@pytest.mark.parametrize(
    ("place", "note"),
    [(True, True), (True, False), (False, True)],
    ids=["10-lines", "9-without-the-note", "9-without-the-place"],
)
def test_a_schedule_plan_past_eight_lines_is_refused_never_cut(place, note):
    with pytest.raises(ValueError, match="never hides") as refused:
        _schedule(place=place, note=note)
    assert str(refused.value) == schedule.TOO_LONG
    assert "leave out the place, the note or show_as" in schedule.TOO_LONG


def test_schedules_longest_plan_that_fits_is_eight_lines():
    """Without the place and the note, the same change fits: line 1 is the event."""
    says_lines = _schedule(place=False, note=False)["says"]
    assert len(says_lines) == SAYS_MAX_LINES
    assert says_lines[0] == "Change the event «פגישה עם דנה 2»"
    assert says_lines[-2:] == [
        "Show as working elsewhere (was free)",
        "Overlaps 10 or more other events",
    ]
    _fits(says_lines)


def test_what_schedule_says_to_leave_out_always_brings_a_plan_within_eight():
    """The lines nothing can leave out: the change, the rename, the calendar, the time on
    two lines, what it was and the overlaps: 7, with the free/busy left as it is."""
    says_lines = _schedule(place=False, note=False, show_as="free")["says"]
    assert len(says_lines) == 7
    _fits(says_lines)


# ── undo: every effect has its line: refused, never cut ──────────────────

_ETAG = {"etag": 'W/"CQAAABYAAA0009"'}


def _rev(op: str, kind: str, n: int, **extra) -> dict:
    base = {
        "op": op,
        "kind": kind,
        "id": f"AAMk{kind}{n:03d}",
        "parent": "AAMkList" if kind == "task" else None,
        "set": {},
        "expect": {},
        "live": {},
    }
    return {**base, **extra}


_UNREAD = _rev("restore_read_state", "message", 1, set={"isRead": False}, expect={"isRead": True})
_READ = _rev("restore_read_state", "message", 2, set={"isRead": True}, expect={"isRead": False})
_CATEGORIES = _rev(
    "restore_categories", "message", 3, set={"categories": []}, expect={"categories": ["A"]}
)
_FLAG = _rev(
    "restore_flag",
    "message",
    4,
    set={"flag": None},
    expect={"flag": {"status": "flagged", "start": None, "due": None}},
)
_DRAFT = _rev(
    "draft_to_deleted_items",
    "draft",
    5,
    expect={"is_draft": True, **_ETAG},
    others_wrote={"subject": "Re: the long thread about next quarter's plans"},
)
_EVENT = _rev(
    "delete_event",
    "event",
    6,
    expect={**_ETAG, "attendees": []},
    live={
        "etag": _ETAG["etag"],
        "is_organizer": True,
        "calendar_owner_is_user": True,
        "attendees": [],
    },
    others_wrote={"subject": "Dinner"},
)
_CONTACT = _rev("delete_contact", "contact", 7, expect=_ETAG, others_wrote={"name": "Sam Lee"})
_TASK = _rev(
    "delete_task",
    "task",
    8,
    expect=_ETAG,
    others_wrote={"title": "Send the invoice to accounts before Friday"},
)
# Two lines of what was left out.
_LEFT = {"changed_since": 12, "no_version": 1, "would_notify": 2, "gone": 3, "already_so": 4}


def _undo(items: list[dict]) -> dict:
    return plans.make_plan(
        "undo",
        plan_id=plans.new_plan_id(),
        account=ACCOUNT,
        zone="UTC",
        made=NOW,
        items=items,
        receipt={"run": None, "from_tool": "outlook_compose", "made": "2026-12-03T16:00:00Z"},
        not_undone=_LEFT,
    )


def test_undos_longest_plan_is_eight_lines_with_what_cant_be_undone_first():
    says_lines = _undo([_UNREAD, _CATEGORIES, _FLAG, _DRAFT, _CONTACT, _TASK])["says"]
    assert len(says_lines) == SAYS_MAX_LINES
    assert says_lines[0] == "Can't be undone: delete the contact «Sam Lee»"
    assert says_lines[-2].startswith("Left out: ")
    assert says_lines[-1].startswith("Also left out: ")
    _fits(says_lines)


def test_an_undo_plan_past_eight_lines_is_refused_never_cut():
    """One effect more, "Mark 1 message read again": 9 lines, and every one is something
    it does or something it leaves out."""
    with pytest.raises(ValueError, match="never hides") as refused:
        _undo([_UNREAD, _READ, _CATEGORIES, _FLAG, _DRAFT, _CONTACT, _TASK])
    assert str(refused.value) == undo.TOO_MANY_KINDS


# ── Drawn as JSON: `"` and `\` take two columns (review of #317, S2) ───────
#
# Claude Code draws each summary line as a JSON string, so a `"` is drawn `\"` and a `\`
# is drawn `\\`. A line measured at 62 but full of them was drawn up to 88 columns, two
# rows, and two such lines hid line 1 at 8 lines. The measure counts each as 2, so every
# line holds to 62 columns as drawn, whoever wrote the text in its slot.


def _drawn(line: str) -> int:
    """Columns ``line`` takes as the prompt draws it: the body of its JSON string, where
    each character of an escape (``\\"``, ``\\\\``) is drawn as one column."""
    body = json.dumps(line, ensure_ascii=False)[1:-1]
    return display_width(body.translate({ord('"'): "x", ord("\\"): "x"}))


def test_a_quote_or_a_backslash_counts_as_drawn():
    assert display_width('"') == 2
    assert display_width("\\") == 2
    assert display_width('say "hi" \\ now') == _drawn('say "hi" \\ now')


@pytest.mark.parametrize(
    "text",
    [
        '"Q"' * 25,
        "\\" * 80,
        'Dinner at "Luigi\'s" \\ ' * 3,
        '\\"' * 40,
        'a"' * 50,
        "«x»" + '"' * 70,
    ],
    ids=["quoted-q", "backslashes", "restaurant", "escaped-quotes", "a-quote", "guillemets"],
)
def test_a_slot_line_holds_to_62_columns_as_drawn(text):
    for before, after in (("Rename it ", ""), ("Change the event ", ""), ("Move ", " back")):
        line = slot_line(before, text, after, width=PROMPT_WIDTH)
        assert _drawn(line) <= PROMPT_WIDTH, (line, _drawn(line))


def test_schedules_longest_plan_with_quotes_is_drawn_within_62_columns():
    """K8 with a title of quotes and a calendar name of backslashes: the agent's words and
    the person's own, both in slots. Each line is one row as drawn."""
    plan = _schedule(place=False, note=False)
    item = plan["items"][0]
    plan_id = plans.new_plan_id()
    item["fields"]["agent_wrote"]["subject"] = '"Q"' * 25
    item["calendar_name"] = "Kids\\School\\Pickups\\" * 4
    item["marker"] = plans.plan_marker(plan_id, 0)
    says_lines = plans.make_plan(
        "schedule", plan_id=plan_id, account=ACCOUNT, zone=LONG_ZONE, made=NOW, items=[item]
    )["says"]
    assert len(says_lines) == SAYS_MAX_LINES
    assert all(_drawn(line) <= PROMPT_WIDTH for line in says_lines), says_lines


def test_undo_lines_with_other_peoples_quotes_are_drawn_within_62_columns():
    event = {**_EVENT, "others_wrote": {"subject": 'Dinner at "Luigi\'s" \\ ' * 3}}
    contact = {**_CONTACT, "others_wrote": {"name": '"Sam" \\ "Lee"' * 4}}
    task = {**_TASK, "others_wrote": {"title": '\\"' * 25}}
    says_lines = _undo([_DRAFT, _UNREAD, _FLAG, event, contact, task])["says"]
    assert len(says_lines) == SAYS_MAX_LINES
    assert all(_drawn(line) <= PROMPT_WIDTH for line in says_lines), says_lines


def test_tidys_slots_and_senders_hold_to_62_columns_as_drawn():
    target = {**_ARCHIVE_TARGET, "folder_path": 'Archive\\"2026"\\' * 8}
    says_lines = _tidy(
        [("newsletter@example.com", 60), ("billing@example.org", 40)], target=target
    )["says"]
    assert all(_drawn(line) <= PROMPT_WIDTH for line in says_lines), says_lines
    with pytest.raises(ValueError, match="at most 35"):
        tidy.check_category('"' * 20)


# ── `skip` stays on one row (review of #317, S1) ──────────────────────────
#
# `skip` is the agent's argument and is drawn on the prompt. P-UI1 on Claude Code 2.1.346:
# "skip: [10, …, 25]" (16 numbers, 64 columns) was one row; at 72 columns the list moved
# under "skip:" onto three rows, and 30 numbers took a row each. Either hid line 1 of an
# 8-line summary. The act tools refuse a skip drawn wider than 64 columns, before any
# request: whatever the prompt showed, a call that could hide line 1 does nothing.


def _skip_drawn(numbers: list[int]) -> int:
    return len("[" + ", ".join(str(n) for n in numbers) + "]")


def test_a_skip_drawn_on_one_row_is_taken():
    sixteen = list(range(10, 26))
    assert _skip_drawn(sixteen) == plans.SKIP_DRAWN_MAX == 64
    assert plans.parse_skip(sixteen, 100) == frozenset(n - 1 for n in sixteen)
    assert plans.parse_skip([100, 1, 50], 100) == frozenset({99, 0, 49})


@pytest.mark.parametrize(
    "numbers",
    [list(range(10, 27)), list(range(10, 28)), list(range(1, 22)), list(range(10, 40))],
    ids=["17-two-digit", "18-two-digit-measured", "21-from-1", "30-measured"],
)
def test_a_skip_too_long_for_one_row_is_refused(numbers):
    assert _skip_drawn(numbers) > plans.SKIP_DRAWN_MAX
    with pytest.raises(ValueError, match="one row") as refused:
        plans.parse_skip(numbers, 100)
    assert "fewer" in str(refused.value)
