"""How Claude Code's approval prompt draws a summary line: a model, from measurements.

P-UI1 on Claude Code 2.1.355 and 2.1.358 (2026-12-31), at 80 columns, with a stub behind
the real act tool's definition and made-up text: every character a summary line may hold
was drawn on the prompt and its columns read from where the row broke. The two versions
drew every measured line alike.

The prompt draws each line as a JSON string, 8 columns in, and keeps it on one row while
it counts at most ``ROW`` columns. It counts:

- ``"`` and ``\\`` as 2 (escaped);
- a wide or fullwidth character as 2, by Unicode 16's table, and ``DRAWN_WIDE`` as 2;
- a mark drawn on its letter (Mn, Me) as 0, a keycap's mark as 1, a spacing mark as any
  other character;
- an emoji it knows (a family, a flag, a skin-toned hand, a keycap) as 2 in all. A
  variation selector or a zero-width joiner outside one is drawn as its code point,
  ``<U+200D>``: 8 columns. Which emoji it knows is its own table, so the model draws
  every selector and joiner written out, and every part of an emoji alone: the widest;
- a Hangul vowel or final letter that NFC leaves apart from its syllable as its code
  point, 8 columns, and three letters (U+0980, U+0C80, U+0D3A; ``AS_CODE_POINT``); and
  so two marks that draw nothing (U+1107F, U+16FE4) and the marks Unicode 17 added, at
  8 or 9 columns (``WRITTEN_OUT_MARKS``);
- ``<`` as ``<U+003C>``, 8 columns, where ``U+``, four to six hex digits and ``>`` follow.

Anything else a line may hold is 1 column. What no line may hold (control and format
characters, the fillers) is not modelled: ``says.check_says`` refuses it. The newest
Unicode table measured is 17.0 (``MEASURED_UNICODE``).
"""

from __future__ import annotations

import re
import unicodedata

# The widest line the prompt keeps on one row at 80 columns: 8 columns in, the closing
# quote and comma after it, in the 75 columns the prompt wraps at.
ROW = 65
WRITTEN_OUT = 8
SELECTORS = ("\ufe0e", "\ufe0f")
ZWJ = "\u200d"
KEYCAP = "\u20e3"
MEASURED_UNICODE = (17, 0, 0)
# Two columns on the prompt and one in some Python's Unicode table: the ranges Unicode 16
# made wide, two Khmer signs, the two-em and three-em dashes, eight circled numbers, the
# emoji that take a skin tone and are narrow in Unicode's table, and two symbols.
DRAWN_WIDE = (
    (0x17A4, 0x17A4), (0x17D8, 0x17D8), (0x261D, 0x261D), (0x26F9, 0x26F9),
    (0x270C, 0x270D), (0x2630, 0x2637), (0x268A, 0x268F), (0x2E3A, 0x2E3B),
    (0x3248, 0x324F), (0x4DC0, 0x4DFF), (0x1D300, 0x1D356), (0x1D360, 0x1D376),
    (0x1F3CB, 0x1F3CC), (0x1F574, 0x1F575), (0x1F590, 0x1F590), (0x1F93B, 0x1F93B),
    (0x1F946, 0x1F946),
)  # fmt: skip
# Marks the prompt draws as their code points.
WRITTEN_OUT_MARKS = (
    (0x1ACF, 0x1ADD), (0x1AE0, 0x1AEB), (0x10EFA, 0x10EFB), (0x1107F, 0x1107F),
    (0x11B60, 0x11B60), (0x11B62, 0x11B64), (0x11B66, 0x11B66), (0x16FE4, 0x16FE4),
    (0x1E6E3, 0x1E6E3), (0x1E6E6, 0x1E6E6), (0x1E6EE, 0x1E6EF), (0x1E6F5, 0x1E6F5),
)  # fmt: skip
# Marks that newer Unicode tables than some Pythons have give a column of their own.
SPACING_NOW = ("\u1734", "\U0001171e")
AS_CODE_POINT = (
    (0x0980, 0x0980), (0x0C80, 0x0C80), (0x0D3A, 0x0D3A), (0x1160, 0x11FF), (0xD7B0, 0xD7FF),
)  # fmt: skip
REGIONAL_INDICATORS = range(0x1F1E6, 0x1F200)
_READS_AS_CODE_POINT = re.compile(r"[Uu]\+[0-9A-Fa-f]{4,6}>")


def _among(char: str, ranges: tuple[tuple[int, int], ...]) -> bool:
    return any(first <= ord(char) <= last for first, last in ranges)


def _wide(char: str) -> bool:
    return unicodedata.east_asian_width(char) in ("W", "F") or _among(char, DRAWN_WIDE)


def drawn_width(line: str) -> int:
    """The most columns the prompt draws ``line`` in."""
    width = 0
    for n, char in enumerate(line):
        code = ord(char)
        if char in '"\\':
            width += 2
        elif char in SELECTORS or char == ZWJ or _among(char, AS_CODE_POINT):
            width += WRITTEN_OUT
        elif char == "<" and _READS_AS_CODE_POINT.match(line, n + 1):
            width += WRITTEN_OUT
        elif _among(char, WRITTEN_OUT_MARKS):
            width += len(f"<U+{code:04X}>")
        elif char == KEYCAP or char in SPACING_NOW:
            width += 1
        elif unicodedata.category(char) in ("Mn", "Me"):
            continue
        elif code in REGIONAL_INDICATORS:
            width += 2
        else:
            width += 2 if _wide(char) else 1
    return width
