"""A plan's ``says`` lines: what the person approves (contracts §5.1, amendment P-UI1).

``says`` is computed from a plan's items by its type's pure summarizer, from fixed
server templates filled with times, addresses, counts and folder paths. An act tool
takes the same lines back as its ``summary`` argument, recomputes them from the
stored plan, and refuses on any difference (``check_summary``), so what the person
read on the approval prompt is exactly what will be done.

P-UI1 measured that prompt: at 80x24 a client shows the arguments whole and pushes
the top off-screen, so

- every line fits in **70 columns** (``SAYS_MAX_WIDTH``), measured as the prompt
  draws it (``display_width``): wide East Asian characters take two, combining marks
  none, ``"`` and ``\\`` two, since the prompt draws each line as a JSON string
  (``\\"``, ``\\\\``), and eight what it can draw as a code point (``<U+200D>``);
- there are at most **8 lines** (``SAYS_MAX_LINES``); bulk plans aggregate, and a plan
  that can't show what it does in 8 is refused, never cut. It was 10 until Claude Code
  2.1.346, which draws two more rows on an act tool's approval prompt ("This tool: …"
  and "Yes, and don't ask again for this tool in this project"): at 80x24 a 10-line
  summary then lost lines 1 and 2 off the top of the screen.

**Other people's words.** The one place they appear is the «…» slot that names an
event or message (``slot``). It holds the subject after ``sanitize_output``, with
every control, format, separator, private-use and invisible character removed (bidi
overrides would reorder what the person reads, zero-width and blank characters would
hide text, line separators would add a line), guillemets and their look-alikes
removed so nothing can seem to close the slot early, at most 3 combining marks on a
character (a stack of them is drawn over the lines around it) and none to start,
whitespace collapsed, NFC to a fixed point, and cut to fit. Nothing parses the slot:
it only lets the person see *which* dinner.

**Emoji** (review of #299, rounds 2 and 3). Some characters mean nothing alone but are
part of what a person sees inside an emoji, so the slot keeps them there and nowhere
else (``joins_emoji``): a variation selector or a skin tone right after an emoji (an
airplane and U+FE0F), a keycap (1, U+FE0F, U+20E3), and a zero-width joiner between two
emoji (man, U+200D, woman, U+200D, girl: a family), at most three in one emoji, the most
any has. An emoji is one of Unicode's (``_EMOJI_RANGES``), not any symbol, so a circled
letter joins nothing. So bounded, one emoji is at most 64 columns wide as counted. A
cut falls between whole emoji, or, when even the first piece is wider than the slot,
inside it, so the slot always shows how the text starts. Each part is measured as wide
as the prompt may draw it (a selector or a joiner as the eight columns of its code
point, a regional indicator as two): which emoji a client joins is its own table, so
the line fits whether it joins them or not. A plain emoji, a flag or a skin tone costs
what it did; a title of many selectors or joiners is cut sooner.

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
from bisect import bisect_right
from collections.abc import Iterable
from itertools import zip_longest

from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.validation import sanitize_output

# P-UI1 on Claude Code 2.1.346 at 80x24 (2026-12-11; evals far-reaching-1211): the
# approval prompt gives 23 rows from a summary's line 1 to its footer, and with a two-row
# tool description 15 of them are Claude Code's own (13 on 2.1.340), so 8 lines is the
# most it shows. outlook_carry_out's description takes one row, which leaves its 8 lines
# one row to spare for the next client change.
SAYS_MAX_LINES = 8
SAYS_MAX_WIDTH = 70
# P-UI1 at 80 columns: Claude Code draws a summary line 8 columns in, quoted and followed
# by a comma, and wraps one of 70 onto a second row, so 10 lines of 70 don't fit 80x24.
# A line of 62 was drawn on one row (7a step 3's tidy summary). The plan types built
# after that run (schedule, undo) hold their lines to it: no wrap, so every line is a row.
PROMPT_WIDTH = 62
SLOT_MAX_WIDTH = 60
# Narrower than this, a subject can't tell one event from another: the template is wrong.
# The least a slot is given: the widest one character counts (``display_width``) and "…".
SLOT_MIN_WIDTH = 9

# Fixed openings (§5.1, §5.4). Anything that deletes, keeps acting or can't be
# undone goes first (`compose_says(first=…)`).
CANT_BE_UNDONE = "Can't be undone: "
FROM_NOW_ON = "From now on, without asking: "

OPEN, CLOSE = "«", "»"
# Characters a slot never keeps: control, format (bidi overrides, zero-width), surrogate,
# private use, unassigned, line and paragraph separators.
_DROPPED_CATEGORIES = frozenset({"Cc", "Cf", "Cs", "Co", "Cn", "Zl", "Zp"})
# Invisible characters that aren't "format": the combining grapheme joiner, Hangul and
# Khmer fillers, Mongolian selectors, the braille blank, the variation selectors, and the
# Brahmi number joiner and the Khitan filler, two marks that draw nothing. With them, the
# marks Unicode 17 added (``_NEWER_MARKS``): the approval prompt measured in P-UI1 draws
# none of them on its letter, and a Python before 3.15 has them as unassigned.
_NEWER_MARKS = (
    (0x1ACF, 0x1ADD), (0x1AE0, 0x1AEB), (0x10EFA, 0x10EFB), (0x11B60, 0x11B60),
    (0x11B62, 0x11B64), (0x11B66, 0x11B66), (0x1E6E3, 0x1E6E3), (0x1E6E6, 0x1E6E6),
    (0x1E6EE, 0x1E6EF), (0x1E6F5, 0x1E6F5),
)  # fmt: skip
_INVISIBLE = frozenset(
    "\u034f\u115f\u1160\u17b4\u17b5\u180b\u180c\u180d\u180f\u2800\u3164\uffa0"
    "\U0001107f\U00016fe4"
    + "".join(chr(c) for c in range(0xFE00, 0xFE10))
    + "".join(chr(c) for c in range(0xE0100, 0xE01F0))
    + "".join(chr(c) for first, last in _NEWER_MARKS for c in range(first, last + 1))
)
# The guillemets, and brackets that look like them, so a subject can't seem to close
# the slot and start server text of its own.
_SLOT_LOOKALIKES = frozenset("«»‹›《》≪≫⟪⟫〈〉〈〉⟨⟩❮❯❰❱＜＞ᐸᐳ˂˃⦓⦔⦕⦖⧼⧽")
# Runs of ASCII angle brackets ("Lunch>> and…") shrink to one.
_ANGLE_RUNS = re.compile(r"([<>])[<>]+")
# Combining marks a character may carry: enough for any script's stacks, not a tower.
MAX_MARKS = 3
_NO_SUBJECT = "(no subject)"

# The parts of an emoji sequence that are invisible on their own (N2).
ZWJ = "\u200d"
_SELECTORS = ("\ufe0e", "\ufe0f")  # text style, emoji style
_EMOJI_STYLE = "\ufe0f"
_KEYCAP = "\u20e3"
_KEYCAP_BASES = frozenset("0123456789#*")
_SKIN_TONES = frozenset(chr(c) for c in range(0x1F3FB, 0x1F400))
_REGIONAL_INDICATORS = range(0x1F1E6, 0x1F200)
# What the slot keeps only inside an emoji (``joins_emoji``).
_EMOJI_PARTS = frozenset({ZWJ, *_SELECTORS, _KEYCAP, *_SKIN_TONES})
# The joiners one emoji may hold: the family of four and the kiss have three (round 3, F1).
MAX_JOINERS = 3
# How much of the text before a character ``joins_emoji`` needs: back to the third
# joiner of an emoji, each part at most an emoji and its selector or skin tone.
_CONTEXT = 10
# The emoji a selector, skin tone or joiner may attach to (round 3, F2): Unicode's
# emoji (emoji-data.txt, Emoji=Yes), by whole block where nearly all are and one by one
# elsewhere, so a circled or squared letter is never one, Ⓜ apart, which Unicode lists.
# The keycap bases (0-9 # *), the regional indicators and the skin tones are emoji too,
# but only in their own sequences. A code point this Python's Unicode table doesn't
# know is none (F3): what it draws can't be told.
_EMOJI_RANGES = (
    (0x00A9, 0x00A9), (0x00AE, 0x00AE), (0x203C, 0x203C), (0x2049, 0x2049),  # © ® ‼ ⁉
    (0x2122, 0x2122), (0x2139, 0x2139), (0x2194, 0x2199), (0x21A9, 0x21AA),  # ™ ℹ ↔ ↩
    (0x231A, 0x231B), (0x2328, 0x2328), (0x23CF, 0x23CF), (0x23E9, 0x23F3),  # ⌚ ⌨ ⏏ ⏩
    (0x23F8, 0x23FA), (0x24C2, 0x24C2), (0x25AA, 0x25AB), (0x25B6, 0x25B6),  # ⏸ Ⓜ ▪ ▶
    (0x25C0, 0x25C0), (0x25FB, 0x25FE),  # ◀ ◻
    (0x2600, 0x27BF),  # Miscellaneous Symbols and Dingbats, whole: ☀ ☎ ✈ ❤
    (0x2934, 0x2935), (0x2B05, 0x2B07), (0x2B1B, 0x2B1C), (0x2B50, 0x2B50),  # ⤴ ⬅ ⬛ ⭐
    (0x2B55, 0x2B55), (0x3030, 0x3030), (0x303D, 0x303D), (0x3297, 0x3297),  # ⭕ 〰 〽 ㊗
    (0x3299, 0x3299), (0x1F004, 0x1F004), (0x1F0CF, 0x1F0CF),  # ㊙, a mahjong tile, a joker
    (0x1F170, 0x1F171), (0x1F17E, 0x1F17F), (0x1F18E, 0x1F18E),  # the A, B, O, P, AB buttons
    (0x1F191, 0x1F19A), (0x1F201, 0x1F202), (0x1F21A, 0x1F21A), (0x1F22F, 0x1F22F),  # CL to VS,
    (0x1F232, 0x1F23A), (0x1F250, 0x1F251),  # and the squared ideographs that are emoji
    (0x1F300, 0x1F3FA), (0x1F400, 0x1F64F),  # pictographs and faces, the skin tones apart
    (0x1F680, 0x1F6FF), (0x1F7E0, 0x1F7FF),  # transport and map; coloured circles, squares
    (0x1F900, 0x1F9FF), (0x1FA70, 0x1FAFF),  # supplemental pictographs, and extended-A
)  # fmt: skip
_EMOJI_STARTS = tuple(first for first, _ in _EMOJI_RANGES)
# An approval prompt draws each summary line as a JSON string, so these two are drawn
# escaped, two columns each (review of #317, S2). A line measured at 62 but full of them
# was drawn up to 88, on two rows. Nothing else a line may hold is escaped: control,
# separator and surrogate characters never reach one (``_check_line``).
_DRAWN_ESCAPED = frozenset('"\\')
# P-UI1 on Claude Code 2.1.355 and 2.1.358 (2026-12-31): the prompt draws some of what a
# line may hold as its code point, "<U+200D>", eight columns for any of these. A selector
# and a joiner are drawn so outside the emoji the client's own table knows, so each is
# counted as written out wherever it stands. ``_AS_CODE_POINT`` is always drawn so: a
# Hangul vowel or final letter that stands apart from its syllable (NFC leaves no other
# kind), and three letters (the Bengali anji, the Kannada spacing candrabindu, Malayalam
# ttta). It draws "<" that way too where the text already reads like a code point
# ("<U+0041>").
_WRITTEN_OUT = 8
_AS_CODE_POINT = (
    (0x0980, 0x0980), (0x0C80, 0x0C80), (0x0D3A, 0x0D3A), (0x1160, 0x11FF), (0xD7B0, 0xD7FF),
)  # fmt: skip
_READS_AS_CODE_POINT = ("U+", "u+")
# Two columns on the prompt, whatever this Python's Unicode table says: wide since
# Unicode 16 (the Yijing symbols, Tai Xuan Jing and the counting rods), the emoji that
# take a skin tone and are narrow in Unicode's table (☝ ⛹ ✌ ✍ and five more), and what
# the prompt draws wide on its own (two Khmer signs, the two-em and three-em dashes,
# eight circled numbers, two symbols beside the sports emoji).
_DRAWN_WIDE = (
    (0x17A4, 0x17A4), (0x17D8, 0x17D8), (0x261D, 0x261D), (0x2630, 0x2637),
    (0x268A, 0x268F), (0x26F9, 0x26F9), (0x270C, 0x270D), (0x2E3A, 0x2E3B),
    (0x3248, 0x324F), (0x4DC0, 0x4DFF), (0x1D300, 0x1D356), (0x1D360, 0x1D376),
    (0x1F3CB, 0x1F3CC), (0x1F574, 0x1F575), (0x1F590, 0x1F590), (0x1F93B, 0x1F93B),
    (0x1F946, 0x1F946),
)  # fmt: skip
# Marks that take a column of their own in newer Unicode tables than some Pythons have.
_SPACING_NOW = frozenset("\u1734\U0001171e")


def _is_mark(char: str) -> bool:
    return unicodedata.category(char) in ("Mn", "Me")


def _is_latin_letter(char: str) -> bool:
    return char.isascii() and char.isalpha()


def _is_emoji(char: str) -> bool:
    """Whether ``char`` is an emoji a selector, skin tone or joiner may attach to: in
    ``_EMOJI_RANGES``, known to this Python's Unicode table, and neither invisible nor
    a bracket the slot takes out."""
    if len(char) != 1 or char in _INVISIBLE or char in _SLOT_LOOKALIKES:
        return False
    if unicodedata.category(char) == "Cn":
        return False
    found = bisect_right(_EMOJI_STARTS, ord(char)) - 1
    return found >= 0 and ord(char) <= _EMOJI_RANGES[found][1]


def _joiners_before(before: str) -> int:
    """How many joiners the emoji that ``before`` ends with holds, counted up to
    ``MAX_JOINERS``: walking back over emoji, each with its selector or skin tone, and
    the joiners between them."""
    count, end = 0, len(before)
    while count < MAX_JOINERS:
        if end and (before[end - 1] in _SELECTORS or before[end - 1] in _SKIN_TONES):
            end -= 1
        if not end or not _is_emoji(before[end - 1]):
            break
        end -= 1
        if not end or before[end - 1] != ZWJ:
            break
        count, end = count + 1, end - 1
    return count


def joins_emoji(before: str, char: str, after: str) -> bool:
    """Whether ``char`` is part of an emoji, given the text ``before`` it (its last
    ``_CONTEXT`` characters are enough) and ``after`` it (the next one):

    - a variation selector, U+FE0E or U+FE0F, right after an emoji: one only;
    - a skin tone right after an emoji: one only;
    - a keycap: U+FE0F between a keycap base (0-9, # or *) and the keycap mark U+20E3,
      and U+20E3 right after the base or that U+FE0F;
    - a zero-width joiner, U+200D, between two emoji: after an emoji, or an emoji's
      U+FE0F or skin tone, and before an emoji; at most ``MAX_JOINERS`` in one emoji.

    Anything else, a joiner between letters or a skin tone after one included, is not
    (review of #299, rounds 2 and 3)."""
    last = before[-1:]
    if char in _SELECTORS:
        if _is_emoji(last):
            return True
        return char == _EMOJI_STYLE and last in _KEYCAP_BASES and after[:1] == _KEYCAP
    if char in _SKIN_TONES:
        return _is_emoji(last)
    if char == _KEYCAP:
        return last in _KEYCAP_BASES or (last == _EMOJI_STYLE and before[-2:-1] in _KEYCAP_BASES)
    if char == ZWJ:
        if not _is_emoji(after[:1]) or _joiners_before(before) >= MAX_JOINERS:
            return False
        if _is_emoji(last):
            return True
        return (last == _EMOJI_STYLE or last in _SKIN_TONES) and _is_emoji(before[-2:-1])
    return False


def _among(code: int, ranges: tuple[tuple[int, int], ...]) -> bool:
    """Whether ``code`` is in one of ``ranges``, which are sorted."""
    found = bisect_right(ranges, (code, 0x10FFFF)) - 1
    return found >= 0 and code <= ranges[found][1]


def _drawn_wide(char: str) -> bool:
    return unicodedata.east_asian_width(char) in ("W", "F") or _among(ord(char), _DRAWN_WIDE)


def display_width(text: str) -> int:
    """Columns ``text`` takes on an approval prompt, measured so it is never less than
    drawn (P-UI1; the table is in the contracts, §5.1):

    - 2 for wide and fullwidth (``_drawn_wide``), and for ``"`` and ``\\``, which the
      prompt draws escaped (``_DRAWN_ESCAPED``);
    - 0 for a mark drawn on its letter, 1 for a keycap's, and a spacing mark as any
      other character;
    - an emoji sequence part by part, each as wide as the prompt may draw it: a
      variation selector and a zero-width joiner ``_WRITTEN_OUT``, a skin tone 2, and a
      regional indicator 2 (half a flag, or a letter alone);
    - ``_WRITTEN_OUT`` for what is in ``_AS_CODE_POINT``, and for ``<`` before ``U+``.
    """
    width = 0
    for n, char in enumerate(text):
        code = ord(char)
        if char in _DRAWN_ESCAPED:
            width += 2
        elif char in _SELECTORS or char == ZWJ or _among(code, _AS_CODE_POINT):
            width += _WRITTEN_OUT
        elif char == "<" and text[n + 1 : n + 3] in _READS_AS_CODE_POINT:
            width += _WRITTEN_OUT
        elif char == _KEYCAP or char in _SPACING_NOW:
            width += 1
        elif _is_mark(char):
            continue
        elif code in _REGIONAL_INDICATORS:
            width += 2
        else:
            width += 2 if _drawn_wide(char) else 1
    return width


def _clusters(text: str) -> list[str]:
    """``text`` in pieces a cut never splits: a character with the marks and selectors
    on it, a skin tone with its emoji, emoji a zero-width joiner joins, and the two
    regional indicators of a flag. Cleaned text bounds each (round 3, F1)."""
    pieces: list[str] = []
    for char in text:
        last = pieces[-1] if pieces else ""
        attached = _is_mark(char) or char == ZWJ or char in _SKIN_TONES
        flag = len(last) == 1 and ord(last) in _REGIONAL_INDICATORS
        flag = flag and ord(char) in _REGIONAL_INDICATORS
        if pieces and (attached or flag or last.endswith(ZWJ)):
            pieces[-1] += char
        else:
            pieces.append(char)
    return pieces


def _fitting(pieces: Iterable[str], room: int) -> list[str]:
    """The first of ``pieces`` that fit ``room`` columns together, measured joined: a
    character's width can depend on what follows it (``display_width``)."""
    kept: list[str] = []
    shown = ""
    for piece in pieces:
        if display_width(shown + piece) > room:
            break
        kept.append(piece)
        shown += piece
    return kept


def _cut(text: str, width: int) -> str:
    """``text`` cut to ``width`` columns, ending in ``…`` when anything was cut.

    It cuts between whole pieces (``_clusters``), so an emoji is kept or left out
    whole. When even the first piece is wider than that, it cuts inside it, a character
    at a time, as it did before emoji were kept (round 3, F1): the slot always shows
    how the text starts, never "«…»" alone. A joiner or keycap selector left at the end,
    which would join or cap nothing, is dropped."""
    if display_width(text) <= width:
        return text
    kept = _fitting(_clusters(text), width - 1)
    if not kept:
        kept = _fitting(text, width - 1)
        while kept and kept[-1] in _EMOJI_PARTS:
            if joins_emoji("".join(kept[-_CONTEXT - 1 : -1]), kept[-1], "…"):
                break
            kept.pop()
    return "".join(kept) + "…"


def _clean(text: str, dropped: list[str] | None = None) -> str:
    """One pass of the slot's rules (see the module docstring). Each character taken
    out is added to ``dropped`` when given, so a refusal can name it."""
    kept: list[str] = []
    marks = 0
    chars = unicodedata.normalize("NFC", text)
    for n, char in enumerate(chars):
        category = unicodedata.category(char)
        hidden = category in _DROPPED_CATEGORIES or char in _SLOT_LOOKALIKES or char in _INVISIBLE
        if hidden or char in _EMOJI_PARTS:
            if not joins_emoji("".join(kept[-_CONTEXT:]), char, chars[n + 1 : n + 2]):
                if dropped is not None:
                    dropped.append(char)
                continue
        if _is_mark(char):
            # None to start, none on a space, and at most MAX_MARKS on a character.
            if not kept or kept[-1] == " " or marks >= MAX_MARKS:
                if dropped is not None:
                    dropped.append(char)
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


def unshowable(text: str) -> list[str]:
    """What ``cleaned`` would take out of or change in ``text``, for a refusal to name
    (N2): each character, once, as ``U+202E RIGHT-TO-LEFT OVERRIDE``, and a run of
    angle brackets. Empty when nothing is."""
    dropped: list[str] = [c for c in text if c not in sanitize_output(c)]
    shown = sanitize_output(text)
    for _ in range(8):
        again = _clean(shown, dropped)
        if again == shown:
            break
        shown = again
    named = []
    for char in dict.fromkeys(dropped):
        name = unicodedata.name(char, "")
        named.append(f"U+{ord(char):04X} {name}".strip())
    if _ANGLE_RUNS.search(text):
        named.append("a run of < or >")
    return named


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
    for n, char in enumerate(line):
        hidden = unicodedata.category(char) in _DROPPED_CATEGORIES or char in _INVISIBLE
        before = line[max(0, n - _CONTEXT) : n]
        if (hidden or char in _EMOJI_PARTS) and not joins_emoji(before, char, line[n + 1 : n + 2]):
            raise ValueError(
                f"says line {number} carries a control, format or invisible character, or "
                "part of an emoji outside one"
            )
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

    The lines compare exactly as sent: nothing is forgiven, not case, not a space, not
    a normal form. The prompt draws the line the agent sent, and the server measured
    the stored one, so canonically equal text is not enough: decomposed Hangul, say, is
    the same text and is drawn wider (review of #317, R3-S1). Every stored line is NFC
    (``_check_line``), so passing ``says`` unchanged always matches.
    """
    given = summary if isinstance(summary, list) else [summary]
    for number, (got, want) in enumerate(zip_longest(given, lines), 1):
        same = isinstance(got, str) and got == want
        if not same or not isinstance(summary, list):
            expected = (
                f"«{want}»" if want is not None else f"no line {number} (the plan has {len(lines)})"
            )
            raise PlanRefusedError("plan_summary_mismatch", line=number, expected=expected)
