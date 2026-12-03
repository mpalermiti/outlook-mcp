"""A plan's ``says`` lines: what the person approves (contracts §5.1, amendment P-UI1).

``says`` is computed from a plan's items by its type's pure summarizer, from fixed
server templates filled with times, addresses, counts and folder paths. An act tool
takes the same lines back as its ``summary`` argument, recomputes them from the
stored plan, and refuses on any difference (``check_summary``), so what the person
read on the approval prompt is exactly what will be done.

P-UI1 measured that prompt: at 80x24 a client shows the arguments whole and pushes
the top off-screen, so

- every line fits in **70 columns** (``SAYS_MAX_WIDTH``), measured as a terminal
  draws it: wide East Asian characters take two, combining marks none;
- there are at most **10 lines** (``SAYS_MAX_LINES``); bulk plans aggregate.

**Other people's words.** The one place they appear is the «…» slot that names an
event or message (``slot``). It holds the subject after ``sanitize_output``, with
every control, format, separator, private-use and invisible character removed (bidi
overrides would reorder what the person reads, zero-width and blank characters would
hide text, line separators would add a line), guillemets and their look-alikes
removed so nothing can seem to close the slot early, at most 3 combining marks on a
character (a stack of them is drawn over the lines around it) and none to start,
whitespace collapsed, NFC to a fixed point, and cut to fit. Nothing parses the slot:
it only lets the person see *which* dinner.

**Right-to-left subjects.** A Hebrew or Arabic subject needs no format character to
reorder a line: under the bidi algorithm, digits and punctuation right after it join
its run and are drawn on the other side. So every line starts with a Latin letter
(the line reads left to right), and the server text after a slot, if any, starts
with a Latin letter after its spaces ("… on Thu 27 Nov 19:00", never "… 19:00"),
which anchors what follows. ``check_says`` holds both for every line, and the same
rule for the server's own text outside the slot: a folder path or category name the
user made can be right-to-left too, so right-to-left text there must meet a Latin
letter before any digit or the slot (review R2-2). A plan type that writes such a
name puts it in the slot, or where nothing but letters or the line's end follows.
"""

from __future__ import annotations

import re
import unicodedata
from collections.abc import Iterable
from itertools import zip_longest

from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.validation import sanitize_output

SAYS_MAX_LINES = 10
SAYS_MAX_WIDTH = 70
# P-UI1 at 80 columns: Claude Code draws a summary line 8 columns in, quoted and followed
# by a comma, and wraps one of 70 onto a second row, so 10 lines of 70 don't fit 80x24.
# A line of 62 was drawn on one row (7a step 3's tidy summary). The plan types built
# after that run (schedule, undo) hold their lines to it: no wrap, so every line is a row.
PROMPT_WIDTH = 62
SLOT_MAX_WIDTH = 60
# Narrower than this, a subject can't tell one event from another: the template is wrong.
SLOT_MIN_WIDTH = 8

# Fixed openings (§5.1, §5.4). Anything that deletes, keeps acting or can't be
# undone goes first (`compose_says(first=…)`).
CANT_BE_UNDONE = "Can't be undone: "
FROM_NOW_ON = "From now on, without asking: "

OPEN, CLOSE = "«", "»"
# Characters a slot never keeps: control, format (bidi overrides, zero-width), surrogate,
# private use, unassigned, line and paragraph separators.
_DROPPED_CATEGORIES = frozenset({"Cc", "Cf", "Cs", "Co", "Cn", "Zl", "Zp"})
# Invisible characters that aren't "format": the combining grapheme joiner, Hangul and
# Khmer fillers, Mongolian selectors, the braille blank and the variation selectors.
_INVISIBLE = frozenset(
    "\u034f\u115f\u1160\u17b4\u17b5\u180b\u180c\u180d\u180f\u2800\u3164\uffa0"
    + "".join(chr(c) for c in range(0xFE00, 0xFE10))
    + "".join(chr(c) for c in range(0xE0100, 0xE01F0))
)
# The guillemets, and brackets that look like them, so a subject can't seem to close
# the slot and start server text of its own.
_SLOT_LOOKALIKES = frozenset("«»‹›《》≪≫⟪⟫〈〉〈〉⟨⟩❮❯❰❱＜＞ᐸᐳ˂˃⦓⦔⦕⦖⧼⧽")
# Runs of ASCII angle brackets ("Lunch>> and…") shrink to one.
_ANGLE_RUNS = re.compile(r"([<>])[<>]+")
# Combining marks a character may carry: enough for any script's stacks, not a tower.
MAX_MARKS = 3
_NO_SUBJECT = "(no subject)"


def _is_mark(char: str) -> bool:
    return unicodedata.category(char) in ("Mn", "Me")


def _is_latin_letter(char: str) -> bool:
    return char.isascii() and char.isalpha()


def display_width(text: str) -> int:
    """Columns ``text`` takes in a terminal: 2 for wide and fullwidth, 0 for combining."""
    width = 0
    for char in text:
        if unicodedata.combining(char) or _is_mark(char):
            continue
        width += 2 if unicodedata.east_asian_width(char) in ("W", "F") else 1
    return width


def _cut(text: str, width: int) -> str:
    """``text`` cut to ``width`` columns, ending in ``…`` when anything was cut."""
    if display_width(text) <= width:
        return text
    kept, used = [], 0
    for char in text:
        step = display_width(char)
        if used + step > width - 1:
            break
        kept.append(char)
        used += step
    return "".join(kept) + "…"


def _clean(text: str) -> str:
    """One pass of the slot's rules (see the module docstring)."""
    kept: list[str] = []
    marks = 0
    for char in unicodedata.normalize("NFC", text):
        category = unicodedata.category(char)
        if category in _DROPPED_CATEGORIES or char in _SLOT_LOOKALIKES or char in _INVISIBLE:
            continue
        if _is_mark(char):
            # None to start, none on a space, and at most MAX_MARKS on a character.
            if not kept or kept[-1] == " " or marks >= MAX_MARKS:
                continue
            marks += 1
        else:
            marks = 0
        kept.append(" " if category == "Zs" else char)
    return _ANGLE_RUNS.sub(r"\1", " ".join("".join(kept).split()))


def cleaned(text: str | None) -> str:
    """What the «…» slot keeps of ``text`` before cutting it to fit: control, format,
    private-use and invisible characters taken out, look-alike brackets dropped, runs of
    spaces and of angle brackets shrunk. Empty when nothing is left.

    Cleaned to a fixed point: taking a character out can leave a base next to a mark
    that NFC then composes, so the rules run again until nothing changes (review S6).
    """
    shown = sanitize_output(text or "")
    for _ in range(8):
        again = _clean(shown)
        if again == shown:
            return shown
        shown = again
    return ""


def slot(text: str | None, width: int = SLOT_MAX_WIDTH) -> str:
    """The «…» slot's content for another person's ``text`` (a subject), without the marks:
    ``cleaned``, then cut to ``width`` columns."""
    shown = cleaned(text)
    return unicodedata.normalize("NFC", _cut(shown or _NO_SUBJECT, min(width, SLOT_MAX_WIDTH)))


def _check_template(text: str) -> None:
    if OPEN in text or CLOSE in text:
        raise ValueError("server text may not carry a slot of its own")
    if any(unicodedata.category(c) in _DROPPED_CATEGORIES for c in text):
        raise ValueError("server text may not carry control or format characters")


def _anchored_after(after: str) -> bool:
    """Server text after a slot is empty, or starts with a Latin letter after its spaces."""
    rest = after.lstrip(" ")
    return not after or (bool(rest) and _is_latin_letter(rest[0]))


def slot_line(
    before: str, subject: str | None, after: str = "", *, width: int = SAYS_MAX_WIDTH
) -> str:
    """``before«subject»after``, the slot shrunk so the line fits ``width`` columns (at
    most ``SAYS_MAX_WIDTH``; ``PROMPT_WIDTH`` for a type that keeps to one row a line).

    ``before`` and ``after`` are server template text; ``subject`` is another person's.
    ``before`` starts with a Latin letter, and ``after`` is empty or starts with one
    after its spaces, so a right-to-left subject can't carry the server's text with it.
    """
    if isinstance(width, bool) or not isinstance(width, int) or not 0 < width <= SAYS_MAX_WIDTH:
        raise ValueError(f"a summary line is at most {SAYS_MAX_WIDTH} columns")
    _check_template(before)
    _check_template(after)
    if not before or not _is_latin_letter(before[0]):
        raise ValueError("a summary line starts with a Latin letter")
    if not _anchored_after(after):
        raise ValueError("server text after a slot starts with a Latin letter")
    if _unanchored_right_to_left(before + OPEN):
        raise ValueError("right-to-left text before a slot must meet a Latin letter first")
    room = min(SLOT_MAX_WIDTH, width - display_width(before + after) - 2)
    if room < SLOT_MIN_WIDTH:
        raise ValueError("the template leaves no room for the «…» slot")
    return f"{before}{OPEN}{slot(subject, room)}{CLOSE}{after}"


_RIGHT_TO_LEFT = frozenset({"R", "AL"})
_NUMBERS = frozenset({"EN", "AN"})


def _unanchored_right_to_left(line: str) -> bool:
    """Whether right-to-left text outside the «…» slot runs into a digit, or into the
    slot, before it meets a Latin letter (review R2-2).

    The slot's own rule covers what follows a slot. This covers the server's text: a
    folder path or category name the user made can be Hebrew or Arabic, and its run
    would carry the digits after it to its other side ("Move 12 to תיקייה 3, …").
    What a slot holds is skipped: a subject may reorder only itself.
    """
    pending = False
    inside = False
    for char in line:
        if char == OPEN:
            if pending:
                return True
            inside = True
            continue
        if char == CLOSE:
            inside = False
            continue
        if inside:
            continue
        kind = unicodedata.bidirectional(char)
        if kind in _RIGHT_TO_LEFT:
            pending = True
        elif kind == "L":
            pending = False
        elif kind in _NUMBERS and pending:
            return True
    return False


def _check_line(line: object, number: int) -> str:
    if not isinstance(line, str) or not line:
        raise ValueError(f"says line {number} must be non-empty text")
    if line != line.strip():
        raise ValueError(f"says line {number} has surrounding spaces")
    if unicodedata.normalize("NFC", line) != line:
        raise ValueError(f"says line {number} is not NFC")
    if any(unicodedata.category(c) in _DROPPED_CATEGORIES or c in _INVISIBLE for c in line):
        raise ValueError(f"says line {number} carries a control, format or invisible character")
    if display_width(line) > SAYS_MAX_WIDTH:
        raise ValueError(f"says line {number} is wider than {SAYS_MAX_WIDTH} columns")
    if not _is_latin_letter(line[0]):
        raise ValueError(f"says line {number} must start with a Latin letter")
    marks = 0
    for char in line:
        marks = marks + 1 if _is_mark(char) else 0
        if marks > MAX_MARKS:
            raise ValueError(f"says line {number} stacks more than {MAX_MARKS} marks")
    opens, closes = line.count(OPEN), line.count(CLOSE)
    if opens != closes or opens > 1 or (opens and line.index(OPEN) > line.index(CLOSE)):
        raise ValueError(f"says line {number} must hold at most one «…» slot")
    if opens:
        inside = line[line.index(OPEN) + 1 :]
        if inside and _is_mark(inside[0]):
            raise ValueError(f"says line {number} puts a mark on the slot's opening")
        if not _anchored_after(line[line.index(CLOSE) + 1 :]):
            raise ValueError(f"says line {number}: text after the slot must start with a letter")
    if _unanchored_right_to_left(line):
        raise ValueError(
            f"says line {number}: right-to-left text outside the slot must meet a Latin "
            "letter before any digit or the slot"
        )
    return line


def check_says(lines: object, *, max_lines: int = SAYS_MAX_LINES) -> list[str]:
    """``lines`` if they are valid ``says`` lines (P-UI1); otherwise ``ValueError``."""
    if not isinstance(lines, list) or not 1 <= len(lines) <= max_lines:
        raise ValueError(f"says must be a list of 1 to {max_lines} lines")
    return [_check_line(line, n) for n, line in enumerate(lines, 1)]


def compose_says(*, first: Iterable[str] = (), rest: Iterable[str] = ()) -> list[str]:
    """The lines in order: what deletes, keeps acting or can't be undone first (§5.1)."""
    return check_says([*first, *rest])


def check_summary(summary: object, lines: list[str]) -> None:
    """Refuse unless ``summary`` is ``lines``, line for line (§5.10 step 2).

    The lines compare after NFC only: canonically equal text is drawn the same, so
    the person saw the same line. Nothing else is forgiven, not case, not a space.
    """
    given = summary if isinstance(summary, list) else [summary]
    for number, (got, want) in enumerate(zip_longest(given, lines), 1):
        same = isinstance(got, str) and unicodedata.normalize("NFC", got) == want
        if not same or not isinstance(summary, list):
            expected = (
                f"«{want}»" if want is not None else f"no line {number} (the plan has {len(lines)})"
            )
            raise PlanRefusedError("plan_summary_mismatch", line=number, expected=expected)
