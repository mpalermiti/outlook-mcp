"""A summary line is counted as wide as the approval prompt draws it (P-UI1, 2026-12-31).

``says.display_width`` is what every summary line is held to: 62 columns for a plan that
can be carried out and for a send, 70 for any line. ``tests/approval_prompt_model.py``
is how Claude Code's prompt draws a line, as measured on 2.1.355 and 2.1.358. These hold
the first to the second:

- no character and no emoji sequence is counted narrower than it is drawn;
- whatever text a slot is given, the line it makes is drawn within its width, and a line
  ``check_says`` passes is drawn within 70 columns;
- emoji and scripts other than Latin are still shown whole, and a script's own marks
  cost nothing.
"""

from __future__ import annotations

import random
import unicodedata

import pytest

from outlook_mcp.intents import says
from outlook_mcp.intents.says import PROMPT_WIDTH, SAYS_MAX_WIDTH, display_width
from tests.approval_prompt_model import MEASURED_UNICODE, ROW, WRITTEN_OUT_MARKS, drawn_width

ZWJ, VS15, VS16, KEYCAP = "\u200d", "\ufe0e", "\ufe0f", "\u20e3"
GRIN, MAN, WOMAN, GIRL, TONE = "\U0001f600", "\U0001f468", "\U0001f469", "\U0001f467", "\U0001f3fd"
FAMILY = ZWJ.join([MAN, WOMAN, GIRL])


def test_a_line_at_its_width_takes_one_row_of_the_prompt():
    assert PROMPT_WIDTH <= ROW


def test_the_prompt_was_measured_with_this_unicode_table():
    """A character a newer table adds is one nobody has drawn on the prompt yet: measure
    the additions (the contracts, §5.1 "Counted as drawn") before raising this."""
    table = tuple(int(part) for part in unicodedata.unidata_version.split("."))
    assert table <= MEASURED_UNICODE, (
        f"Unicode {unicodedata.unidata_version} is newer than the table measured on the prompt: "
        "measure its additions first (contracts §5.1, 'Counted as drawn')"
    )


def test_no_character_a_line_may_hold_is_counted_narrower_than_it_is_drawn():
    narrower, held = [], 0
    for code in range(0x80, 0x110000):
        if unicodedata.category(chr(code)) in ("Cn", "Cs", "Co", "Cc", "Cf", "Zl", "Zp"):
            continue
        line = unicodedata.normalize("NFC", f"Add «a{chr(code)}»")
        try:
            says.check_says([line])
        except ValueError:
            continue
        held += 1
        if display_width(line) < drawn_width(line):
            narrower.append(f"U+{code:04X}")
    assert narrower == []
    assert held > 100_000


@pytest.mark.parametrize(
    "text",
    [
        "✈" + VS16,
        "❤" + VS15,
        "★" + VS16,
        GRIN + VS16,
        "1" + VS16 + KEYCAP,
        "1" + KEYCAP,
        "#" + KEYCAP,
        FAMILY,
        ZWJ.join([GRIN] * 4),
        ZWJ.join([MAN + TONE, WOMAN + TONE, GIRL + TONE]),
        "\U0001f3f3" + VS16 + ZWJ + "\U0001f308",
        "\U0001f3f3" + ZWJ + "\U0001f308",
        WOMAN + TONE + ZWJ + "\U0001f680",
        "\U0001f44b" + TONE,
        "☝" + TONE,
        "\U0001f1fa\U0001f1f8",
        "\U0001f1fa",
        "<U+0041>",
        "x<U+1F600>y",
        "<u+00e9>",
        "가\u11c3",
        "\u1100\u1176",
        "\ua960\ud7b0",
        "가\u302e",
        "a\U0001d165",
        "a\u1734",
        "☰䷀\U0001d300\U0001d360",
        "\u2e3a\u2e3b\u17d8",
    ],
)
def test_no_sequence_is_counted_narrower_than_it_is_drawn(text):
    assert display_width(text) >= drawn_width(text)


# What other people's text may be made of: emoji and their parts, marks, letters of
# several scripts, and characters a slot takes out.
PARTS = [
    *(ZWJ, VS15, VS16, KEYCAP, "\u0301", "\u302e", "\U0001d165", "\u1734", "\U0001171e"),
    *("\U0001107f", "\U00016fe4", "\U000e0100", "\u2800", "\u200b", "\u202e", "\u3164"),
    *(GRIN, MAN, TONE, "\U0001f1fa", "✈", "❤", "★", "☰", "☝", "䷀", "\U0001d300"),
    *("\u2e3a", "\u17d8", "㉈", "\U0001f93b", "\u1ad0", "\U00011b60", "\u0980", "\u0d3a"),
    *("가", "\u1100", "\u1161", "\u11a8", "\ud7b0", "\ua960", "日", "ｱ", "ก", "ั", "ش", "ש"),
    *('<U+0041>«»"\\1#a '),
]


def test_no_text_makes_a_slot_line_drawn_wider_than_its_width():
    rng = random.Random(1231)
    for _ in range(4_000):
        text = "".join(rng.choice(PARTS) for _ in range(rng.randint(0, 90)))
        shown = says.cleaned(text)
        assert says.cleaned(shown) == shown
        for width in (PROMPT_WIDTH, SAYS_MAX_WIDTH, rng.randint(23 + says.SLOT_MIN_WIDTH, 61)):
            line = says.slot_line("Add ", text, " to your calendar", width=width)
            assert says.check_says([line]) == [line]
            assert drawn_width(line) <= display_width(line) <= width, line


def test_a_slot_of_any_width_shows_how_the_text_starts_and_is_drawn_within_it():
    rng = random.Random(9)
    for _ in range(8_000):
        text = "".join(rng.choice(PARTS) for _ in range(rng.randint(1, 60)))
        width = rng.randint(says.SLOT_MIN_WIDTH, says.SLOT_MAX_WIDTH)
        shown = says.slot(text, width)
        assert says.cleaned(shown) == shown
        assert drawn_width(shown) <= display_width(shown) <= width, (text, width)
        if written := says.cleaned(text):
            start = shown.removesuffix("…")
            assert start and written.startswith(start), (text, width, shown)


def test_no_line_that_passes_is_drawn_wider_than_70_columns():
    rng = random.Random(62)
    passed = 0
    for _ in range(20_000):
        inside = "".join(rng.choice(PARTS) for _ in range(rng.randint(1, 40)))
        line = unicodedata.normalize("NFC", f"Add «{inside.strip()}» to your calendar")
        try:
            says.check_says([line])
        except ValueError:
            continue
        passed += 1
        assert drawn_width(line) <= SAYS_MAX_WIDTH, line
    assert passed >= 500


# Two titles made of emoji parts, as the summarizers place them.
@pytest.mark.parametrize(
    ("before", "text", "line"),
    [
        (
            "Subject: ",
            ("❤" + VS15) * 100,
            "Subject: «" + ("❤" + VS15) * 5 + "…»",
        ),
        (
            "Meeting (200 characters) ",
            (ZWJ.join([GRIN] * 4)) * 50,
            "Meeting (200 characters) «" + ZWJ.join([GRIN] * 4) + "…»",
        ),
    ],
    ids=["text-style hearts", "joined faces"],
)
def test_a_title_of_emoji_parts_is_cut_to_what_one_row_draws(before, text, line):
    assert says.slot_line(before, text, width=PROMPT_WIDTH) == line
    assert drawn_width(line) <= PROMPT_WIDTH


@pytest.mark.parametrize(
    ("text", "columns"),
    [
        ("✈" + VS16 + " Flight to SFO", 23),
        ("Anniversary ❤" + VS16, 21),
        ("1" + VS16 + KEYCAP + " on 1", 15),
        (FAMILY + " Family dinner", 36),
        ("\U0001f3f3" + VS16 + ZWJ + "\U0001f308 Pride brunch", 32),
        (WOMAN + TONE + ZWJ + "\U0001f4bb Code review", 26),
        ("\U0001f1fa\U0001f1f8 Independence Day", 21),
        ("\U0001f44b" + TONE + " Welcome lunch", 18),
        ("\U0001f389 Launch party \U0001f680", 18),
    ],
)
def test_an_emoji_in_a_title_is_still_shown_whole(text, columns):
    assert says.cleaned(text) == text
    assert display_width(text) == columns
    line = says.slot_line("Add ", text, " to your calendar", width=PROMPT_WIDTH)
    assert line == f"Add «{text}» to your calendar"
    assert drawn_width(line) <= PROMPT_WIDTH


@pytest.mark.parametrize(
    ("text", "columns"),
    [
        ("東京出張の打ち合わせ", 20),
        ("회의 일정 확인", 14),
        ("Встреча в понедельник", 21),
        ("Συνάντηση ομάδας", 16),
        ("اجتماع الفريق غدًا", 17),
        ("פְּגִישַׁת צֶוֶת", 9),
        ("ประชุมทีมที่นี่", 9),
        ("हिन्दी में बैठक", 11),
        ("Họp nhóm lúc 9 giờ", 18),
        ("Rendez-vous à l'école", 21),
    ],
)
def test_a_script_other_than_latin_is_shown_whole_and_its_marks_cost_nothing(text, columns):
    assert says.cleaned(text) == text
    assert display_width(text) == drawn_width(text) == columns
    assert says.slot_line("Add ", text, width=PROMPT_WIDTH) == f"Add «{text}»"


@pytest.mark.parametrize(
    ("text", "columns"),
    [
        ("<U+0041>", 15),  # "<" as the prompt draws it there, then the other seven
        ("<b>", 3),
        ("1 < 2 > 0", 9),
        ("1" + KEYCAP, 2),
        ("가\u302e", 4),  # a tone mark of two columns
        ("a\u0301\u0302", 1),
        ("가\u11c3", 10),  # a final letter NFC leaves apart
        ("\u0d3a", 8),
        ("☰", 2),
        ("\u2e3a", 2),
    ],
)
def test_what_the_prompt_draws_wider_is_counted_so(text, columns):
    assert display_width(text) == columns >= drawn_width(text)


@pytest.mark.parametrize(
    "char", [chr(c) for first, last in WRITTEN_OUT_MARKS for c in (first, last)]
)
def test_a_mark_the_prompt_draws_as_a_code_point_is_not_kept(char):
    assert says.cleaned(f"Lunch{char} at 1") == "Lunch at 1"
    (named,) = says.unshowable(f"Lunch{char}")
    assert named.startswith(f"U+{ord(char):04X}")
    assert drawn_width(char) >= 8
    with pytest.raises(ValueError):
        says.check_says([f"Add «Lunch{char}»"])


def test_a_cut_measures_what_it_keeps_together():
    """A character's width can depend on the next ones, so a cut is measured joined."""
    for width in range(says.SLOT_MIN_WIDTH, says.SLOT_MAX_WIDTH + 1):
        shown = says.slot("<U+0041>" * 12, width)
        assert display_width(shown) <= width
        assert drawn_width(shown) <= width
