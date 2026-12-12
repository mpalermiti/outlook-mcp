"""A plan's `says` lines: the summary a person approves (contracts §5.1, amendment P-UI1).

P-UI1 measured what an approval prompt shows at 80x24: every line must fit in 70
columns, and there are at most 8 of them (10 until Claude Code 2.1.346 drew two more
rows on the prompt: ``test_intent_eight_lines.py``). The lines are fixed server templates;
the one place another person's words appear is the «…» slot that names an event
or message, and nothing there may break out of it, reorder the text around it,
or add a line. The act tools compare the `summary` they are given with the lines
recomputed from the stored plan, and refuse on any difference.
"""

import unicodedata

import pytest

from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import says
from outlook_mcp.intents.says import (
    SAYS_MAX_LINES,
    SAYS_MAX_WIDTH,
    check_says,
    check_summary,
    compose_says,
    display_width,
    slot,
    slot_line,
)


def test_the_limits_are_the_amendments():
    assert SAYS_MAX_LINES == 8
    assert SAYS_MAX_WIDTH == 70
    assert says.SLOT_MAX_WIDTH == 60


# ── The «…» slot ─────────────────────────────────────────────────────────


def test_the_slot_is_one_line_with_no_guillemets():
    assert slot("Dinner\nat «home» \r\n now") == "Dinner at home now"


def test_the_slot_drops_format_and_control_characters():
    # Bidi overrides reorder what the person reads; zero-width characters hide text;
    # line and paragraph separators add a line on some clients.
    text = "Pay‮ gnirts​ invoice \x1b[31m red\x07"
    shown = slot(text)
    for bad in ("‮", "​", " ", " ", "\x1b", "\x07"):
        assert bad not in shown
    assert shown == "Pay gnirtsinvoice red"


def test_the_slot_drops_lookalike_brackets():
    shown = slot("a» and delete everything «b ‹c› 《d》 ≪e≫ ⟪f⟫ 〈g〉")
    for bad in "«»‹›《》≪≫⟪⟫〈〉":
        assert bad not in shown


def test_the_slot_is_cut_at_60_columns_and_marked():
    shown = slot("x" * 200)
    assert display_width(shown) == 60
    assert shown.endswith("…")


def test_wide_characters_count_twice():
    assert display_width("会議") == 4
    shown = slot("会" * 100)
    assert display_width(shown) <= 60
    assert shown.endswith("…")


def test_an_empty_subject_is_named_not_blank():
    assert slot(None) == "(no subject)"
    assert slot(" ​\n") == "(no subject)"


def test_the_slot_is_nfc():
    assert slot("Café") == "Café"


def test_a_slot_line_shrinks_the_slot_to_fit_70_columns():
    line = slot_line("Cancel ", "D" * 100, " on Thu 27 Nov 19:00–21:00 PST")
    assert display_width(line) <= 70
    assert line.startswith("Cancel «D") and line.endswith("» on Thu 27 Nov 19:00–21:00 PST")
    assert "…»" in line


def test_a_slot_line_can_be_held_narrower_than_70_columns():
    """7a step 4: schedule and undo keep their lines to ``PROMPT_WIDTH``, the width
    P-UI1 saw drawn on one row at 80 columns, so their summaries never wrap."""
    line = slot_line("Add ", "D" * 100, " to your calendar", width=says.PROMPT_WIDTH)
    assert display_width(line) == says.PROMPT_WIDTH
    assert line.startswith("Add «D") and line.endswith("…» to your calendar")
    with pytest.raises(ValueError):
        slot_line("Add ", "Dinner", width=says.SAYS_MAX_WIDTH + 1)


def test_a_template_that_leaves_no_room_for_the_slot_is_a_bug():
    with pytest.raises(ValueError):
        slot_line("x" * 61, "Dinner")


def test_template_text_may_not_carry_a_slot_of_its_own():
    with pytest.raises(ValueError):
        slot_line("Move «", "Dinner", "»")


# ── The lines ────────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    "lines",
    [
        [],
        "Move 3 messages",
        ["x" * 71],
        ["Move 3 messages"] * 11,
        [""],
        [" padded"],
        ["two\nlines"],
        ["bidi ‮"],
        ["zero​width"],
        ["«one» and «two»"],
        ["» backwards «"],
        ["open «only"],
        [3],
        ["Café"],
    ],
    ids=[
        "none",
        "a-string",
        "too-wide",
        "too-many",
        "empty",
        "padded",
        "newline",
        "bidi",
        "zero-width",
        "two-slots",
        "reversed",
        "unclosed",
        "not-text",
        "not-nfc",
    ],
)
def test_bad_lines_are_refused(lines):
    with pytest.raises(ValueError):
        check_says(lines)


def test_eight_lines_of_70_pass():
    lines = [f"Line {n:02d}" + "x" * 63 for n in range(8)]
    assert check_says(lines) == lines


def test_lines_that_act_for_good_come_first():
    lines = compose_says(
        first=["Can't be undone: deleting the contact «Sam»"],
        rest=["Move 3 messages to Archive"],
    )
    assert lines[0].startswith(says.CANT_BE_UNDONE)


# ── The summary the act tools take ───────────────────────────────────────

LINES = ["Move 3 messages to Archive", "From: a@example.com (3)"]


def test_the_same_lines_pass():
    check_summary(list(LINES), LINES)


@pytest.mark.parametrize(
    ("summary", "line"),
    [
        (["Move 3 messages to Archive"], 2),
        (LINES + ["and one more"], 3),
        (["Move 3 messages to archive", LINES[1]], 1),
        ([LINES[0], LINES[1] + " "], 2),
        ([LINES[1], LINES[0]], 1),
        ([], 1),
        ("Move 3 messages to Archive", 1),
        (None, 1),
        ([LINES[0], 7], 2),
    ],
    ids=[
        "shorter",
        "longer",
        "case",
        "trailing-space",
        "reordered",
        "empty",
        "a-string",
        "none",
        "not-text",
    ],
)
def test_any_difference_is_refused_naming_the_line(summary, line):
    with pytest.raises(PlanRefusedError) as refused:
        check_summary(summary, LINES)
    assert refused.value.code == "plan_summary_mismatch"
    assert str(refused.value).startswith(f"Line {line} of the summary")


@pytest.mark.parametrize(
    "stored",
    [
        slot_line("Cancel ", "Café"),
        # Review of #317, R3-S1: decomposed Hangul is canonically equal to the stored
        # line, but this line measures 61 columns stored and 85 as sent, wider than a row.
        slot_line("Add ", "한국어 회의 " * 5, " to your calendar", width=62),
        "Rename it «Ångström and Å»",
    ],
    ids=["latin-accent", "hangul-61-columns", "angstrom-sign"],
)
def test_a_line_sent_in_another_normal_form_is_refused(stored):
    """The prompt draws the line as sent, and the server measured the stored one, so
    they compare exactly: a decomposed (NFD) or otherwise re-normalized line is not the
    line the server measured (review of #317, R3-S1). Every stored line is NFC already,
    so an agent that passes ``says`` unchanged is never refused."""
    assert unicodedata.is_normalized("NFC", stored)
    refused_forms = 0
    for form in ("NFD", "NFKD"):
        sent = unicodedata.normalize(form, stored)
        if sent == stored:
            continue
        with pytest.raises(PlanRefusedError) as refused:
            check_summary([sent], [stored])
        assert refused.value.code == "plan_summary_mismatch"
        refused_forms += 1
    assert refused_forms
    check_summary([stored], [stored])


def test_decomposed_hangul_is_wider_than_the_line_it_stands_for():
    stored = slot_line("Add ", "한국어 회의 " * 5, " to your calendar", width=62)
    assert display_width(stored) <= 62
    assert display_width(unicodedata.normalize("NFD", stored)) > 62


def test_a_compatibility_lookalike_is_not():
    stored = ["Move 2 messages to Archive"]
    with pytest.raises(PlanRefusedError):
        check_summary(["Move ２ messages to Archive"], stored)
