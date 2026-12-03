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
event or message (``slot``). It holds the subject after ``sanitize_output``, NFC,
with every control, format, separator and private-use character removed (bidi
overrides would reorder what the person reads, zero-width characters would hide
text, line separators would add a line), guillemets and their lookalikes removed so
nothing can close the slot early, whitespace collapsed, and cut to fit. Nothing
parses the slot: it only lets the person see *which* dinner.
"""

from __future__ import annotations

import unicodedata
from collections.abc import Iterable
from itertools import zip_longest

from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.validation import sanitize_output

SAYS_MAX_LINES = 10
SAYS_MAX_WIDTH = 70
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
# The guillemets, and brackets that look like them, so a subject can't seem to close
# the slot and start server text of its own.
_SLOT_LOOKALIKES = frozenset("«»‹›《》≪≫⟪⟫〈〉〈〉")
_NO_SUBJECT = "(no subject)"


def display_width(text: str) -> int:
    """Columns ``text`` takes in a terminal: 2 for wide and fullwidth, 0 for combining."""
    width = 0
    for char in text:
        if unicodedata.combining(char):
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


def slot(text: str | None, width: int = SLOT_MAX_WIDTH) -> str:
    """The «…» slot's content for another person's ``text`` (a subject), without the marks."""
    cleaned = unicodedata.normalize("NFC", sanitize_output(text or ""))
    kept = []
    for char in cleaned:
        category = unicodedata.category(char)
        if category in _DROPPED_CATEGORIES or char in _SLOT_LOOKALIKES:
            continue
        kept.append(" " if category == "Zs" else char)
    shown = " ".join("".join(kept).split())
    return _cut(shown or _NO_SUBJECT, min(width, SLOT_MAX_WIDTH))


def _check_template(text: str) -> None:
    if OPEN in text or CLOSE in text:
        raise ValueError("server text may not carry a slot of its own")
    if any(unicodedata.category(c) in _DROPPED_CATEGORIES for c in text):
        raise ValueError("server text may not carry control or format characters")


def slot_line(before: str, subject: str | None, after: str = "") -> str:
    """``before«subject»after``, the slot shrunk so the line fits ``SAYS_MAX_WIDTH``.

    ``before`` and ``after`` are server template text; ``subject`` is another person's.
    """
    _check_template(before)
    _check_template(after)
    room = min(SLOT_MAX_WIDTH, SAYS_MAX_WIDTH - display_width(before + after) - 2)
    if room < SLOT_MIN_WIDTH:
        raise ValueError("the template leaves no room for the «…» slot")
    return f"{before}{OPEN}{slot(subject, room)}{CLOSE}{after}"


def _check_line(line: object, number: int) -> str:
    if not isinstance(line, str) or not line:
        raise ValueError(f"says line {number} must be non-empty text")
    if line != line.strip():
        raise ValueError(f"says line {number} has surrounding spaces")
    if unicodedata.normalize("NFC", line) != line:
        raise ValueError(f"says line {number} is not NFC")
    if any(unicodedata.category(c) in _DROPPED_CATEGORIES for c in line):
        raise ValueError(f"says line {number} carries a control or format character")
    if display_width(line) > SAYS_MAX_WIDTH:
        raise ValueError(f"says line {number} is wider than {SAYS_MAX_WIDTH} columns")
    opens, closes = line.count(OPEN), line.count(CLOSE)
    if opens != closes or opens > 1 or (opens and line.index(OPEN) > line.index(CLOSE)):
        raise ValueError(f"says line {number} must hold at most one «…» slot")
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
