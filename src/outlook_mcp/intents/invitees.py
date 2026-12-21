"""The people a calendar plan invites: for ``outlook_schedule`` and
``outlook_change_meeting`` (contracts, "What every 7b page holds to", §9.3, §12.9,
§12.12).

- **Each new invitee is named in full** by address, with the mark ``outlook_send``
  gives it: "(first time)", or "(lookalike)" and its two lines (``draft_summary``). One
  too long for a line with its mark goes on the next ("Address: …"), and one that doesn't
  fit that either refuses the plan (``Unshowable``): never "and N more".
- **People already on an event are counted, never named**: they know the person. How
  many the person hasn't written to is ``new_to_you``.
- **Up to five unknown addresses are searched for** in older sent mail (Q7), the new
  invitees first. Past five, an address the sent table doesn't hold counts as first
  time: the mark over-reports, never under-reports.

What a plan stores is what its lines are made from: each invitee's ``Who``, and for a
lookalike, the address or domain it looks like (``LOOKS_LIKE``).
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from typing import Any

from outlook_mcp.intents import plans, shapes
from outlook_mcp.intents.draft_summary import (
    FIRST_TIME,
    LETTERS_CHECKED,
    LOOKALIKE,
    LOOKALIKE_CODES,
    Mark,
    letters_to,
    lookalike_lines,
    marks,
    packed,
    unknown_recipients,
)
from outlook_mcp.intents.envelope import is_domain
from outlook_mcp.intents.people import is_valid_address, plain_address
from outlook_mcp.intents.resolver import Lookup
from outlook_mcp.intents.shapes import Field

ADDED_MAX = plans.ATTENDEES_MAX_ADDED
# The lookalike codes whose line names what the address looks like.
_NAMED = ("lookalike_address", "lookalike_domain")


def parse(people: object, what: str) -> list[str]:
    """Addresses in lower case, each once: what is shown is what is written."""
    if people is None:
        return []
    if not isinstance(people, list):
        raise ValueError(f"{what} takes a list of addresses.")
    if len(people) > ADDED_MAX:
        raise ValueError(f"{what} takes at most {ADDED_MAX} addresses.")
    found = [plain_address(entry) for entry in people]
    if None in found:
        raise ValueError(
            f"{what} takes addresses, like sam@example.com, not names: "
            'outlook_find(kind="person") finds one.'
        )
    return list(dict.fromkeys(found))


# ── Who the person has written to (§2.5, §2.6) ────────────────────────────


@dataclass(frozen=True)
class Checked:
    """What Sent Items says of a plan's people."""

    whos: list[dict]
    # For each lookalike, the known address or domain its line names.
    looks_like: list[dict]
    # New invitees past the five searched for: first time by the sent table alone.
    unconfirmed: list[str]
    # How many people already on the event the person hasn't written to.
    new_to_you: int


async def look_up(lookup: Lookup, invited: list[str], present: Iterable[str]) -> Checked:
    """Check ``invited`` (new) and ``present`` (already on the event) against the sent
    table (3 pages at most) and one search for each of the first five unknown ones."""
    table = await lookup.sent_table()
    unknown = [a for a in unknown_recipients(invited, table) if a not in table.me]
    there = unknown_recipients({a.lower() for a in present} - set(invited), table)
    there = [a for a in there if a not in table.me]
    letters = await letters_to(lookup.graph, [*unknown, *there][:LETTERS_CHECKED])
    found = marks(invited, table, letters)
    return Checked(
        whos=[
            shapes.who(a, known="first_time" not in m.warnings, warnings=m.warnings)
            for a, m in found.items()
        ],
        looks_like=[{"address": a, "like": m.like} for a, m in found.items() if m.code in _NAMED],
        unconfirmed=unknown[LETTERS_CHECKED:],
        new_to_you=sum(a not in letters for a in there),
    )


# ── The stored plan: its lines and its check ──────────────────────────────


def _like(value: object, where: str) -> None:
    if not isinstance(value, str) or not (is_valid_address(value) or is_domain(value)):
        raise ValueError(f"{where}: must be an address or a domain")


def _looks_like(value: object, where: str) -> None:
    if not isinstance(value, list) or not 0 < len(value) <= ADDED_MAX:
        raise ValueError(f"{where}: must list one to {ADDED_MAX} lookalikes")
    if any(not isinstance(e, Mapping) or set(e) != {"address", "like"} for e in value):
        raise ValueError(f"{where}: each is {{address, like}}")


# The item field a plan with a lookalike invitee holds; absent otherwise.
LOOKS_LIKE = Field(_looks_like, {"address": Field(shapes.check_address), "like": Field(_like)})


def _code_of(who: Mapping[str, Any]) -> str | None:
    """A lookalike's highest warning (§9.3's order), or None."""
    return next((code for code in LOOKALIKE_CODES if code in who["warnings"]), None)


def marks_of(whos: Iterable[Mapping[str, Any]], looks_like: Iterable[Mapping]) -> dict[str, Mark]:
    """Each stored invitee's mark: ``draft_summary.marks`` again, from the plan alone."""
    like = {entry["address"]: entry["like"] for entry in looks_like}
    found = {}
    for who in whos:
        code = _code_of(who)
        suffix = LOOKALIKE if code else "" if who["known"] else FIRST_TIME
        found[who["address"]] = Mark(suffix, code, like.get(who["address"]), tuple(who["warnings"]))
    return found


def lines(
    whos: Iterable[Mapping[str, Any]], looks_like: Iterable[Mapping], first: str, more: str
) -> list[str]:
    """Every invitee in full after ``first``, then on ``more`` lines, then each
    lookalike's two lines. ``Unshowable`` when one can't be shown whole."""
    found = marks_of(whos, looks_like)
    shown = packed(first, more, [address + mark.suffix for address, mark in found.items()])
    for address, mark in found.items():
        if mark.code is not None:
            shown += lookalike_lines(address, mark)
    return shown


def check(whos: list[Mapping[str, Any]], looks_like: list[Mapping[str, Any]]) -> None:
    """The stored invitees agree with themselves: each address as it is written, once;
    "first time" exactly when unknown; and what each lookalike looks like."""
    addresses = [who["address"] for who in whos]
    if any(plain_address(a) != a for a in addresses) or len(set(addresses)) != len(addresses):
        raise ValueError("each invitee is one address, in lower case, once")
    for who in whos:
        if who["known"] is ("first_time" in who["warnings"]):
            raise ValueError("an invitee is first time exactly when not known")
    codes = {who["address"]: _code_of(who) for who in whos}
    if [e["address"] for e in looks_like] != [a for a, c in codes.items() if c in _NAMED]:
        raise ValueError("each lookalike says what it looks like, and no one else does")
    for entry in looks_like:
        wanted = is_valid_address if codes[entry["address"]] == "lookalike_address" else is_domain
        if not wanted(entry["like"]) or entry["like"] == entry["address"]:
            raise ValueError("a lookalike looks like a known address or domain")


# ── Who is emailed, and what is written ───────────────────────────────────


def told(whos: Iterable[Mapping[str, Any]], present: Iterable[str], account: str) -> list[str]:
    """Everyone a plan emails (``notify``): the new invitees, then everyone already on
    the event but the person, each once, compared without case. An event whose only
    attendee is the person keeps them: a plan that may email never says nobody."""
    added = [who["address"] for who in whos]
    there = list(present)
    others = [a for a in there if a.casefold() != account.strip().casefold()]
    found: dict[str, str] = {}
    for address in [*added, *(others if added or others else there)]:
        found.setdefault(address.casefold(), address)
    return list(found.values())


def attendees(added: Iterable[str], live: Iterable[Mapping[str, Any]] = ()) -> list[dict]:
    """The attendee list a write carries (a PATCH replaces the whole list): everyone on
    the event as read now, with their name and type (a room stays a room), then the
    people added, as required attendees. No response is sent back: Outlook keeps each
    one (live, 2026-12-15)."""
    kept = []
    for row in live:
        email = {k: v for k, v in row["emailAddress"].items() if k in ("address", "name") and v}
        kept.append({"emailAddress": email, "type": row.get("type") or "required"})
    return kept + [{"emailAddress": {"address": a}, "type": "required"} for a in added]
