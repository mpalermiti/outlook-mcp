"""``outlook_tidy``: plan a cleanup of one folder (contracts §5.4 tidy, §4, §5.9, §12.6,
§12.12).

A plan tool. It reads, builds a plan, stores it (``store.STORE``) and writes nothing
to the mailbox. The person approves the plan's ``says`` lines, and the act tool its
route names (``act.py``) carries out exactly the stored plan: ``outlook_carry_out``,
or ``outlook_carry_out_far_reaching`` for a plan that keeps acting.

**What a plan covers.** The **oldest 100** messages of one folder that match a
selection, received ascending (§4.3, §5.9), each one:

- moved to a folder, archived, or deleted (to Deleted Items: never a hard delete);
- marked read or unread, given a category, flagged or unflagged.

**The selection** (§4; the part built so far): the source ``folder``; ``sender``,
addresses and domains, OR'd; ``older_than`` and ``newer_than``; ``unread``. Two modes:

- **filter:** every field goes out as ``$filter``, oldest first, with ``$count`` for
  the total (P-F1). Without a count the total is "at least".
- **scan:** a domain can't be a ``$filter``, so pages of 100 are read oldest first, at
  most 10, and the senders are matched here. The total is exact only if the scan
  reached the end; otherwise it reads "N+".

Only mail received before the plan was made is selected (``as_of``). ``mark_read``
selects unread mail and ``mark_unread`` read mail unless told otherwise, and
``unflag`` flagged mail, so the count is what will change.

**From now on** (7b step 2, §12.12). A rule, or a Focused Inbox override
(``from_now_on="other"``), keeps acting after the call, so such a plan routes
``far_reaching`` (§5.2) and ``outlook_carry_out_far_reaching`` carries it out: the
messages first, then the rule or override. Its first line is "From now on, without
asking: …". A rule names addresses or domains, never both: Outlook runs a rule only on
mail that meets every condition, so the two in one rule would match nothing. A rule
that marks mail read or deletes it is still planned in full but comes back for review
only (``blocked``, "needs a later version", ``plans.RULE_ACTIONS_NOT_BUILT``): it could
answer read receipts from then on, and the live check that would clear it needs the
owner's Outlook.com setting.

**What the person reads** (``summarize``): at most 8 lines (``says.SAYS_MAX_LINES``),
from fixed templates. Every line holds to 62 columns (``says.PROMPT_WIDTH``, as schedule
and undo), a rule's and an override's too, since ``outlook_carry_out_far_reaching``
carries those out (7b step 2), and a last check refuses a plan that doesn't, naming what
to leave out. P-UI1 on Claude Code 2.1.340 (2026-12-09): a line of 66 to 70 columns
wraps onto a second row of an 80-column approval prompt, and tidy's longest summary at
70 hid its first line on 80×24. On 2.1.346 (2026-12-11) the prompt has two rows more,
so 8 lines, not 10: a plan without ``from_now_on`` has at most 8 already, and one with
it has no "From …" count lines, since its rule's or override's lines name every sender
(``FAR_REACHING_MAX_LINES``). Those sender lines are what the rule keeps doing, so they
never fold: a rule whose senders don't fit its two lines is refused.
Folder paths and category names are the user's own words and may be
right-to-left, so each sits in its line's «…» slot (``says.py``, review R2-2).
Senders are addresses, which are ASCII. Nothing here is other people's text but the
subjects in the ``messages`` section, under ``others_wrote``.
"""

from __future__ import annotations

import re
import unicodedata
from collections import Counter
from collections.abc import Mapping
from datetime import datetime, timedelta, timezone
from typing import TYPE_CHECKING, Any
from urllib.parse import quote
from zoneinfo import ZoneInfo

from outlook_mcp.errors import RULE_LIST_DENIED, AuthRequiredError, GraphAPIError
from outlook_mcp.folder_resolver import (
    _looks_like_graph_id,
    folder_path_part,
    resolve_folder_id,
)
from outlook_mcp.intents import budget, inbox_rules, plans, shapes
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.envelope import (
    build_envelope,
    build_next,
    is_domain,
    others_wrote,
    section,
    suggestion,
    utc,
)
from outlook_mcp.intents.people import parse_time, plain_address, row_address, sender_of
from outlook_mcp.intents.says import (
    FROM_NOW_ON,
    PROMPT_WIDTH,
    SAYS_MAX_LINES,
    SLOT_MAX_WIDTH,
    cleaned,
    display_width,
    slot,
    slot_line,
)
from outlook_mcp.intents.shapes import Field
from outlook_mcp.intents.transport import IntentGraph, counted
from outlook_mcp.tools.mail_read import RECEIVED_FLOOR
from outlook_mcp.validation import (
    CONFIG_REMEDY_TEXT,
    WELL_KNOWN_FOLDERS,
    resolve_timezone,
    validate_datetime,
    validate_email,
)

if TYPE_CHECKING:
    from outlook_mcp.config import Config
    from outlook_mcp.intents.store import PlanStore

TOOL = "outlook_tidy"
ACTIONS = shapes.TIDY_ACTIONS
# Actions checked against the source folder's membership at carry-out (§5.11).
MOVES = frozenset({"archive", "move", "delete"})
FROM_NOW_ON_CHOICES = ("rule", "other")
SENDER_ADDRESSES_MAX = 10
SENDER_DOMAINS_MAX = 5
SCAN_TOP = 100
SCAN_PAGES = 10
BY_SENDER_MAX = 10
# Parents read above a folder before the walk must have reached the top. A folder
# deeper than this is refused, never guessed to be outside a bin (review R2-1).
FOLDER_DEPTH_MAX = 10
LIST_SELECT = "id,from,receivedDateTime,subject,isRead,isReadReceiptRequested,flag,parentFolderId"
CATEGORY_MAX = 255
# Where an archive and a delete go: Graph's well-known names (§5.4: delete moves mail
# to Deleted Items; it never hard-deletes).
_WELL_KNOWN_TARGET = {"archive": "archive", "delete": "deleteditems"}
# The well-known folders tidy reads by id, to say where a folder is (review M2): a target
# is one of them (`well_known`), or sits below Deleted Items or Junk Email (`within`).
WELL_KNOWN_READ = ("msgfolderroot", "deleteditems", "junkemail", "outbox", "archive")
WELL_KNOWN_TARGETS = frozenset({"deleteditems", "junkemail", "archive"})
BINS = ("deleteditems", "junkemail")
# Actions that could tell a sender something on unread mail that asks for a read
# receipt: marking it read, or deleting it unread, which a move into a bin is too
# (review S5, R2-4; unproven either way).
READ_RECEIPT_ACTIONS = frozenset({"mark_read", "delete"})
# Well-known folders every mailbox has: a failed read of one refuses the plan, since
# without its id no folder could be seen inside it (review R2-2). The others may be
# missing, and only a 404 says so.
REQUIRED_WELL_KNOWN = frozenset({"msgfolderroot", "deleteditems", "junkemail"})


def into_a_bin(target: object) -> bool:
    """Whether a folder target is Junk Email, or sits below Deleted Items or Junk Email."""
    return isinstance(target, Mapping) and (
        target.get("within") is not None or target.get("well_known") == "junkemail"
    )


def withholds_read_receipts(action: str, target: object) -> bool:
    """Whether this plan leaves out unread mail that asks for a read receipt."""
    return action in READ_RECEIPT_ACTIONS or (action == "move" and into_a_bin(target))


# A rule can keep doing these; the others have no rule action (§5.4).
_RULE_VERBS = {
    "archive": "archive",
    "move": "move",
    "mark_read": "mark as read",
    "categorize": "categorize",
}


# ── The plan type's fields and strict check (§5.4) ────────────────────────


def _object_with(keys: frozenset[str]):
    def check(value: object, where: str) -> None:
        if not isinstance(value, Mapping) or set(value) != keys:
            raise ValueError(f"{where}: must be {{{', '.join(sorted(keys))}}}")

    return check


def _list_of(limit: int, item):
    def check(value: object, where: str) -> None:
        if not isinstance(value, list) or len(value) > limit:
            raise ValueError(f"{where}: must be a list of at most {limit}")
        for n, entry in enumerate(value):
            item(entry, f"{where}[{n}]")

    return check


def _domain(value: object, where: str) -> None:
    if not isinstance(value, str) or not is_domain(value):
        raise ValueError(f"{where}: must be a domain")


def _utc_or_none(value: object, where: str) -> None:
    if value is not None:
        shapes.check_utc(value, where)


def _bool_or_none(value: object, where: str) -> None:
    if value is not None:
        shapes.check_bool(value, where)


def _count(value: object, where: str) -> None:
    if isinstance(value, bool) or not isinstance(value, int) or not 0 <= value <= 10**9:
        raise ValueError(f"{where}: must be a count")


def _count_or_none(value: object, where: str) -> None:
    if value is not None:
        _count(value, where)


def _mode(value: object, where: str) -> None:
    if value not in ("filter", "scan"):
        raise ValueError(f"{where}: must be filter or scan")


_TARGET_FOLDER_KEYS = frozenset({"folder_id", "folder_path", "well_known", "within"})


def _target(value: object, where: str) -> None:
    if value is None:
        return
    if not isinstance(value, Mapping) or set(value) not in (_TARGET_FOLDER_KEYS, {"category"}):
        raise ValueError(
            f"{where}: must be {{folder_id, folder_path, well_known, within}}, {{category}} or null"
        )


def _well_known(value: object, where: str) -> None:
    if value is not None and value not in WELL_KNOWN_TARGETS:
        raise ValueError(f"{where}: is not a folder tidy knows by name")


def _within(value: object, where: str) -> None:
    if value is not None and value not in BINS:
        raise ValueError(f"{where}: must be deleteditems, junkemail or null")


_SELECTION_KEYS = frozenset({"from", "from_domain", "older_than", "newer_than", "unread"})
_FOLDER_FIELDS = {
    "folder_id": Field(shapes.check_id),
    "folder_path": Field(shapes.plain_text(1_024)),
}
# What tidy adds to the shared schema (`PlanKind.fields`); the shared fields it uses
# (`action`, `source_folder_id`, `as_of`, `ids`, `from_now_on`) keep their shared checks.
TIDY_FIELDS: dict[str, Field] = {
    "selection": Field(
        _object_with(_SELECTION_KEYS),
        {
            "from": Field(_list_of(SENDER_ADDRESSES_MAX, shapes.check_address)),
            "from_domain": Field(_list_of(SENDER_DOMAINS_MAX, _domain)),
            "older_than": Field(_utc_or_none),
            "newer_than": Field(_utc_or_none),
            "unread": Field(_bool_or_none),
        },
    ),
    "resolved": Field(
        _object_with(frozenset({"folder_id", "folder_path", "mode"})),
        {**_FOLDER_FIELDS, "mode": Field(_mode)},
    ),
    "target": Field(
        _target,
        {
            **_FOLDER_FIELDS,
            "well_known": Field(_well_known),
            "within": Field(_within),
            "category": Field(shapes.plain_text(CATEGORY_MAX)),
        },
    ),
    # Unread mail left out because it asks for a read receipt (review S5).
    "read_receipts": Field(_count),
    "count": Field(
        _object_with(frozenset({"total", "total_display", "exact", "covered", "remaining"})),
        {
            "total": Field(_count_or_none),
            "total_display": Field(shapes.plain_text(40)),
            "exact": Field(shapes.check_bool),
            "covered": Field(_count),
            "remaining": Field(_count_or_none),
        },
    ),
    "by_sender": Field(
        _list_of(BY_SENDER_MAX, _object_with(frozenset({"address", "count"}))),
        {"address": Field(shapes.check_address), "count": Field(_count)},
    ),
    "oldest": Field(_object_with(frozenset({"received"})), {"received": Field(shapes.check_utc)}),
    "newest": Field(_object_with(frozenset({"received"})), {"received": Field(shapes.check_utc)}),
}
_REQUIRED = frozenset({"action", "source_folder_id", "as_of", "ids", "from_now_on"}) | set(
    TIDY_FIELDS
)


def mode_of(selection: Mapping[str, Any]) -> str:
    """``scan`` when a domain is named (no ``$filter`` can say it); else ``filter``."""
    return "scan" if selection.get("from_domain") else "filter"


def rule_name(plan: Mapping[str, Any]) -> str:
    """The server's name for a tidy rule (§5.4): never anyone's words."""
    made = shapes.check_utc(plan["made"], "made").astimezone(ZoneInfo(plan["zone"]))
    return f"outlook-mcp tidy {made:%Y-%m-%d} {plan['plan_id'][:6]}"


# Outlook runs a rule only on mail that meets every one of its conditions, so a rule
# with both addresses and domains would match nothing (decided in 7b step 2).
MIXED_RULE = (
    "A rule takes addresses or domains, not both: Outlook runs a rule only on mail that "
    "meets every condition, so one rule with both would match nothing. Make one plan for "
    "the addresses and one for the domains."
)


def rule_for(plan: Mapping[str, Any]) -> dict:
    """The rule a ``from_now_on="rule"`` plan would create: its senders, and the action
    it keeps doing to their new mail (§5.4). Refuses an action no rule can take, and
    addresses and domains in one rule."""
    selection, action, target = plan["selection"], plan["action"], plan["target"]
    conditions: dict[str, Any] = {}
    if selection["from"]:
        conditions["from_addresses"] = list(selection["from"])
    if selection["from_domain"]:
        conditions["sender_contains"] = list(selection["from_domain"])
    if not conditions:
        raise ValueError("from_now_on needs sender: a rule acts on mail from named senders.")
    if len(conditions) > 1:
        raise ValueError(MIXED_RULE)
    if action in ("archive", "move"):
        actions: dict[str, Any] = {"move_to_folder": target["folder_id"]}
    elif action == "delete":
        actions = {"delete": True}
    elif action == "mark_read":
        actions = {"mark_as_read": True}
    elif action == "categorize":
        actions = {"assign_categories": [target["category"]]}
    else:
        raise ValueError(f"A rule can't keep doing {action}. Leave from_now_on out.")
    return {
        "name": rule_name(plan),
        "conditions": conditions,
        "actions": actions,
        "deletes": action == "delete",
    }


def override_for(selection: Mapping[str, Any], was: str | None) -> dict:
    """The Focused Inbox override a ``from_now_on="other"`` plan would set: one sender."""
    if len(selection["from"]) != 1 or selection["from_domain"]:
        raise ValueError(
            'from_now_on="other" takes exactly one sender address: Focused Inbox sorts by address.'
        )
    return {"address": selection["from"][0], "classify_as": "other", "was": was}


def _sorted_senders(entries: list[Mapping[str, Any]]) -> list[dict]:
    return sorted(
        ({"address": e["address"], "count": e["count"]} for e in entries),
        key=lambda e: (-e["count"], e["address"]),
    )


def check(plan: Mapping[str, Any]) -> None:
    """tidy's own check, after the shared ones: every field agrees with every other."""
    missing = sorted(_REQUIRED - set(plan))
    if missing:
        raise ValueError(f"a tidy plan is missing {', '.join(missing)}")
    action = plan["action"]
    if action not in ACTIONS:
        raise ValueError("action is not a tidy action")
    selection, resolved, target, count = (
        plan["selection"],
        plan["resolved"],
        plan["target"],
        plan["count"],
    )
    if resolved["folder_id"] != plan["source_folder_id"]:
        raise ValueError("resolved.folder_id is not the source folder")
    if resolved["mode"] != mode_of(selection):
        raise ValueError("resolved.mode is not the selection's mode")
    for key in ("from", "from_domain"):
        if len(set(selection[key])) != len(selection[key]):
            raise ValueError(f"selection.{key} names one twice")
    if selection["from"] != [a.lower() for a in selection["from"]]:
        raise ValueError("selection.from is not lowercased")
    newer, older = selection["newer_than"], selection["older_than"]
    if newer is not None and older is not None and newer >= older:
        raise ValueError("selection.newer_than is not before older_than")
    # The target each action takes: delete's is Deleted Items and archive's is Archive,
    # by construction (review N8); a move never goes to either bin's top or to Outbox.
    if action in ("archive", "move", "delete"):
        if not isinstance(target, Mapping) or "folder_id" not in target:
            raise ValueError(f"{action} needs a target folder")
        if target["folder_id"] == plan["source_folder_id"]:
            raise ValueError("the target folder is the source folder")
        wanted = {"delete": "deleteditems", "archive": "archive"}.get(action)
        if action != "move" and target["well_known"] != wanted:
            raise ValueError(f"{action}'s target is not the {wanted} folder")
        if action == "move" and target["well_known"] in ("deleteditems", "archive"):
            raise ValueError("a move to Deleted Items or Archive is a delete or an archive")
        if target["well_known"] is not None and target["within"] is not None:
            raise ValueError("a well-known folder is not inside a bin")
        if action != "move" and target["within"] is not None:
            raise ValueError(f"{action}'s target is not inside a bin")
    elif action == "categorize":
        if not isinstance(target, Mapping) or "category" not in target:
            raise ValueError("categorize needs a category")
        if not target["category"].strip() or target["category"] != target["category"].strip():
            raise ValueError("the category must be a trimmed name")
        check_category(target["category"])
    elif target is not None:
        raise ValueError(f"{action} takes no target")
    # The messages and their counts.
    ids = plan["ids"]
    if len(set(ids)) != len(ids):
        raise ValueError("ids names a message twice")
    covered = count["covered"]
    if covered != len(ids) or not 1 <= covered <= plans.TIDY_MAX_MESSAGES:
        raise ValueError("count.covered is not the number of ids")
    withheld = plan["read_receipts"]
    if withheld and not withholds_read_receipts(action, target):
        raise ValueError("only mark_read, delete and a move into a bin leave out receipts")
    if covered + withheld > plans.TIDY_MAX_MESSAGES:
        raise ValueError("the plan read more than 100 messages")
    total, remaining = count["total"], count["remaining"]
    if count["exact"]:
        if total is None or total < covered + withheld or remaining != total - covered - withheld:
            raise ValueError("an exact count's total and remaining disagree")
        if count["total_display"] != f"{total:,}":
            raise ValueError("count.total_display is not the total")
    else:
        if remaining is not None or (total is not None and total < covered):
            raise ValueError("a count that isn't exact has no remaining")
        if not count["total_display"].endswith(("+", ")")):
            raise ValueError("a count that isn't exact reads as at least")
    senders = plan["by_sender"]
    if senders != _sorted_senders(senders) or len({s["address"] for s in senders}) != len(senders):
        raise ValueError("by_sender is not sorted, or names a sender twice")
    if (selection["from"] or selection["from_domain"]) and not all(
        matches_sender({"from": {"emailAddress": {"address": s["address"]}}}, selection)
        for s in senders
    ):
        # Every message was held to the selection when planned (review of a6a57fc, 1).
        raise ValueError("by_sender names a sender the selection doesn't")
    if any(s["count"] < 1 for s in senders) or sum(s["count"] for s in senders) > covered:
        raise ValueError("by_sender counts more messages than the plan holds")
    oldest = shapes.check_utc(plan["oldest"]["received"], "oldest")
    newest = shapes.check_utc(plan["newest"]["received"], "newest")
    as_of = shapes.check_utc(plan["as_of"], "as_of")
    if plan["as_of"] != plan["made"] or not oldest <= newest <= as_of:
        raise ValueError("oldest, newest and as_of are out of order")
    # From now on: exactly what the selection and action give.
    later = plan["from_now_on"]
    if later is not None:
        if "rule" in later:
            if isinstance(target, Mapping) and (
                target.get("within") is not None or target.get("well_known") == "junkemail"
            ):
                raise ValueError("a rule never moves new mail into a bin")
            if later["rule"] != rule_for(plan):
                raise ValueError("the rule is not the one the selection and action give")
        elif later["override"] != override_for(selection, later["override"].get("was")):
            raise ValueError("the override is not the one the selection gives")


# ── What the person reads (§5.1, P-UI1) ───────────────────────────────────

# Nothing after the slot, so a category keeps the 35 columns it had at 70 (review of
# #312, S2): "Categorize 100 messages: «…»" is 62 at 35.
_CATEGORY_BEFORE, _CATEGORY_AFTER = "Categorize 100 messages: ", ""
_PATH_PART = re.compile(r"(?<!/)/(?!/)")
# The widest a path's top folder is shown before the rest is cut.
_TOP_SHOWN = 24
# The least of a folder's own name worth showing beside its top folder (review of #312).
_END_SHOWN = 8
_WHERE = {
    ("within", "deleteditems"): "That folder is inside Deleted Items",
    ("within", "junkemail"): "That folder is inside Junk Email",
    ("well_known", "junkemail"): "That folder is Junk Email",
}
_READ_RECEIPTS = "Left out: {n} asking for a read receipt the sender could get"


def _room(before: str, after: str = "", width: int = PROMPT_WIDTH) -> int:
    """Columns the «…» slot has in a line, as ``says.slot_line`` reckons them."""
    return min(SLOT_MAX_WIDTH, width - display_width(before + after) - 2)


def category_room() -> int:
    """The widest category the action line shows whole, for 100 messages."""
    return _room(_CATEGORY_BEFORE, _CATEGORY_AFTER)


def check_category(name: str) -> str:
    """A category is written as the person reads it: refused unless the «…» slot shows
    it whole and unchanged (no mark it drops, nothing cut). It comes from the agent, so
    nothing it holds may be hidden from the line the person approves."""
    if display_width(name) > category_room() or slot(name, category_room()) != name:
        raise ValueError(
            f"The category {name[:40]!r} can't be shown whole and as written in the "
            f"summary: use a name of at most {category_room()} plain characters."
        )
    return name


def _from_left(text: str, room: int) -> str:
    """``text`` cut to ``room`` columns, keeping its end, with "…" in front."""
    while text and display_width("…" + text) > room:
        text = text[1:]
    return "…" + text


def fit_path(path: str, before: str, after: str = "", *, width: int = PROMPT_WIDTH) -> str:
    """``_path`` for a line of ``width`` columns (undo's too)."""
    return _path(path, before, after, width=width)


def _path(path: str, before: str, after: str = "", *, width: int = PROMPT_WIDTH) -> str:
    """A folder path that fits its line's slot.

    It keeps its **top** folder, which says where the folder lives (Deleted Items, Junk
    Email, the Inbox: review M2), and as much of its **end** as fits, the folder itself
    first, so two folders that differ only at the end never read the same
    ("Inbox/…/Reviews/Q1", "Inbox/…/Reviews/Q2"). When the folder itself can't show whole
    beside the top, its own name wins ("…/2026/Quarter four"; review of #312, S1): at 62
    columns a long top folder could otherwise fill the slot. A name too long to show whole
    even alone keeps the top while the top leaves it ``_END_SHOWN`` columns. The plan
    keeps the whole path.
    """
    room = _room(before, after, width)
    if display_width(path) <= room:
        return path
    parts = _PATH_PART.split(path)
    if len(parts) == 1:
        return _from_left(path, room)
    top = parts[0]
    if display_width(top) > _TOP_SHOWN:
        top = top[: _TOP_SHOWN - 1] + "…"
    for start in range(2, len(parts)):
        shown = f"{top}/…/" + "/".join(parts[start:])
        if display_width(shown) <= room:
            return shown
    for start in range(1, len(parts)):
        shown = "…/" + "/".join(parts[start:])
        if display_width(shown) <= room:
            return shown
    if display_width("…" + parts[-1]) <= room:
        return "…" + parts[-1]
    # Not even the folder's own name shows whole: the top stays while it leaves the end
    # some room, as before; a top that would fill the slot gives way to the end.
    lead = f"{top}/"
    if room - display_width(lead) >= _END_SHOWN:
        return lead + _from_left(parts[-1], room - display_width(lead))
    return _from_left(parts[-1], room)


# A plan that keeps acting shows the folder it files mail into whole (review of a6a57fc,
# finding 2), and the folder it tidies too: `_path` cuts the middle, and
# "«Clients/…/Reviews»" can stand for two folders. Refused, as an unshowable sender is,
# never cut, in whatever room its line leaves at 62; a one-time tidy keeps the cut.
FOLDER_CUT = (
    "The folder {what} can't be shown whole on its line of the approval (a path of at most "
    "{most} columns there, a quote or backslash counting 2), so nothing was planned: a plan "
    "that keeps acting never shows a folder cut, since two folders that differ in the "
    "middle would read the same. Pick a folder with a shorter path (nearer the top, or "
    "renamed), or leave from_now_on out."
)


def _whole_folder(path: str, before: str, *, what: str) -> str:
    room = _room(before)
    if display_width(path) > room or slot(path, room) != path:
        raise ValueError(FOLDER_CUT.format(what=what, most=room))
    return path


def _folder_shown(plan: Mapping[str, Any], path: str, before: str, *, what: str) -> str:
    """A folder in a line's slot: whole for a plan that keeps acting, the folder it tidies
    and the one it files into alike, else as ``_path`` fits it (the plan holds the whole
    path)."""
    if plan["from_now_on"] is not None:
        return _whole_folder(path, before, what=what)
    return _path(path, before)


def _target_shown(plan: Mapping[str, Any], before: str, *, what: str) -> str:
    return _folder_shown(plan, plan["target"]["folder_path"], before, what=what)


def _messages(n: int) -> str:
    return f"{n:,} message" + ("" if n == 1 else "s")


def _day(moment: str, zone: str) -> str:
    local = shapes.check_utc(moment, "received").astimezone(ZoneInfo(zone))
    return f"{local.day} {local:%b %Y}"


def _action_line(plan: Mapping[str, Any]) -> str:
    action, target, n = plan["action"], plan["target"], plan["count"]["covered"]
    messages = _messages(n)
    if action in ("archive", "move"):
        before = f"{action.capitalize()} {messages} to "
        shown = _target_shown(plan, before, what="this plan moves mail to")
        return slot_line(before, shown, width=PROMPT_WIDTH)
    if action == "categorize":
        return slot_line(f"Categorize {messages}: ", target["category"], width=PROMPT_WIDTH)
    return {
        "delete": f"Delete {messages}: they go to Deleted Items",
        "mark_read": f"Mark {messages} as read",
        "mark_unread": f"Mark {messages} as unread",
        "flag": f"Flag {messages} for follow-up",
        "unflag": f"Clear the flag on {messages}",
    }[action]


def _where_lines(plan: Mapping[str, Any]) -> list[str]:
    """A fixed line when a move's target is Junk Email or sits in a bin (review M2),
    decided from the folder ids the plan tool walked, never from a display name."""
    target = plan["target"]
    if plan["action"] != "move" or not isinstance(target, Mapping):
        return []
    for key in ("within", "well_known"):
        line = _WHERE.get((key, target.get(key)))
        if line:
            return [line]
    return []


def _which_line(plan: Mapping[str, Any]) -> str:
    count, path = plan["count"], plan["resolved"]["folder_path"]
    read = count["covered"] + plan["read_receipts"]
    if count["exact"] and count["total"] == read:
        before = f"Which: all {read:,} in "
    else:
        shown = count["total_display"] if count["exact"] else f"{count['total'] or read:,}+"
        before = f"Which: the oldest {read:,} of {shown} in "
    shown_path = _folder_shown(plan, path, before, what="this plan tidies")
    return slot_line(before, shown_path, width=PROMPT_WIDTH)


def _received_line(plan: Mapping[str, Any]) -> str:
    first = _day(plan["oldest"]["received"], plan["zone"])
    last = _day(plan["newest"]["received"], plan["zone"])
    return f"Received {first}" if first == last else f"Received {first} to {last}"


def _packed(openings: tuple[str, ...], parts: list[str]) -> tuple[list[str], list[str]]:
    """``parts`` joined by ", " into lines opened by each of ``openings`` in turn,
    within 62 columns. A part that doesn't fit is passed over, not a stop (review S2):
    returns the lines and the parts that fit nowhere."""
    lines: list[str] = []
    rest = list(parts)
    for opening in openings:
        line, left = "", []
        for part in rest:
            trial = f"{line}, {part}" if line else f"{opening}{part}"
            if display_width(trial) <= PROMPT_WIDTH:
                line = trial
            else:
                left.append(part)
        rest = left
        if not line:
            break
        lines.append(line)
    return lines, rest


def _sender_lines(plan: Mapping[str, Any], room: int) -> list[str]:
    """The top senders in at most ``room`` lines (2 or 3): one "From" line, one "Also
    from" line when there is room, then the messages from senders not shown. A plan with
    ``from_now_on`` has none: its rule's or override's lines name every sender."""
    senders = plan["by_sender"]
    covered = plan["count"]["covered"]
    if not senders:
        return ["From senders with no address Outlook can show"]
    parts = [f"{s['address']} ({s['count']:,})" for s in senders]
    openings = ("From ", "Also from ")[: room - 1]
    lines, rest = _packed(openings, parts)
    if not lines:
        n = len(senders)
        return [f"From {n} sender{'' if n == 1 else 's'} with an address too long to show here"]
    shown = sum(s["count"] for s, part in zip(senders, parts, strict=True) if part not in rest)
    if covered - shown:
        lines.append(f"And {_messages(covered - shown)} from other senders")
    return lines


# What a rule keeps doing, after "From now on, without asking: " (7b step 2, §12.12):
# each within 62 columns at "10 senders", the most a rule names (a category's "new" and
# mark-read's word order are what make them fit). A delete opens its own line.
_RULE_FIRST = {
    "archive": "archive new mail from {who}",
    "move": "move new mail from {who}",
    "categorize": "categorize mail from {who}",
    "mark_read": "mark mail from {who} as read",
}
# §12.12: the override's first line, reworded to fit 62 (60 columns).
OVERRIDE_FIRST = f"{FROM_NOW_ON}one sender's mail goes to Other"
OVERRIDE_WAS_FOCUSED = "That sender is set to always go to Focused now"
# A plan that keeps acting shows at most 8 lines (P-UI1 on Claude Code 2.1.346, 80×24,
# 2026-12-11: the approval prompt gained two rows, and a 9th or 10th line pushed line 1,
# "From now on, without asking: …", off the screen). Such a plan has no "From …" count
# lines: its rule or override lines already name every sender. The summary checks the
# cap itself, so it holds whatever `says.SAYS_MAX_LINES` is.
FAR_REACHING_MAX_LINES = 8
# A domain rule's sender lines say what Outlook matches: `senderContains` is a
# substring, so "@t.co" also matches "@t.com" and "@t.co.evil.net" (review of 9c575ca,
# S1). Said on the lines the person approves, at no extra line.
_ADDRESS_OPENINGS = ("Rule senders: ", "More rule senders: ")
_DOMAIN_OPENINGS = ("Senders containing: ", "Also containing: ")
DOMAIN_RULE_NOTE = (
    "A domain rule matches any sender whose address contains @ and the domain, such as "
    "{example}: Outlook has no 'ends with' condition, so the rule is wider than the mail "
    "this plan moves now. The summary says so ('Senders containing')."
)
# The senders a plan that keeps acting names on its own lines are what it keeps acting
# on, so each is shown whole within 62 columns, or the plan is refused before any
# request, saying what to leave out; nothing is cut (review of #317, N3: these plans
# are carried out from 7b step 2, and an 8-line summary has one row to spare).
_OVERRIDE_SENDER = "That sender: "
OVERRIDE_SENDER_TOO_LONG = (
    "That sender's address is longer than the {most} characters its line of the approval "
    "shows whole, so nothing was planned. Leave from_now_on out: the messages can still be "
    "tidied, and the sender's Focused Inbox setting changed in Outlook."
)
RULE_SENDER_TOO_LONG = (
    "{n} of the rule's senders {be} longer than one line of the approval shows whole (an "
    "address of at most {addresses} characters, a domain of at most {domains}), so nothing "
    "was planned. Leave {them} out of sender, or leave from_now_on out."
)
RULE_SENDERS_TOO_MANY = (
    "The rule's senders don't fit its two lines of the approval, so nothing was planned. "
    "Name fewer senders, or shorter ones, and make another plan for the rest."
)


def _room_after(opening: str) -> int:
    return PROMPT_WIDTH - display_width(opening)


def _override_line(address: str) -> str:
    line = _OVERRIDE_SENDER + address
    if display_width(line) > PROMPT_WIDTH:
        raise ValueError(OVERRIDE_SENDER_TOO_LONG.format(most=_room_after(_OVERRIDE_SENDER)))
    return line


def _rule_sender_lines(senders: list[str], domains: bool) -> list[str]:
    """A rule's senders in its two lines, each whole, or a refusal naming what to leave
    out: senders too long for any line, or too many for two."""
    openings = _DOMAIN_OPENINGS if domains else _ADDRESS_OPENINGS
    packed, rest = _packed(openings, senders)
    if not rest:
        return packed
    too_long = [s for s in rest if display_width(openings[0] + s) > PROMPT_WIDTH]
    if too_long:
        raise ValueError(
            RULE_SENDER_TOO_LONG.format(
                n=len(too_long),
                be="is" if len(too_long) == 1 else "are",
                them="it" if len(too_long) == 1 else "them",
                addresses=_room_after(_ADDRESS_OPENINGS[0]),
                domains=_room_after(_DOMAIN_OPENINGS[0] + "@"),
            )
        )
    raise ValueError(RULE_SENDERS_TOO_MANY)


def check_lasting_senders(selection: Mapping[str, Any], from_now_on: str | None) -> None:
    """Before any request: refuses a plan that keeps acting whose own lines couldn't show
    every sender it names whole (the same lines ``summarize`` writes)."""
    if from_now_on == "other":
        _override_line(selection["from"][0])
    elif from_now_on == "rule":
        domains = ["@" + d for d in selection["from_domain"]]
        _rule_sender_lines(domains or list(selection["from"]), bool(domains))


def _from_now_on_lines(plan: Mapping[str, Any]) -> list[str]:
    later = plan["from_now_on"]
    if later is None:
        return []
    if "override" in later:
        lines = [OVERRIDE_FIRST, _override_line(later["override"]["address"])]
        if later["override"]["was"] == "focused":
            # The person once pinned this sender to Focused; this undoes that (review
            # of 9c575ca, N2). An override's worst case is 8 lines with this one.
            lines.append(OVERRIDE_WAS_FOCUSED)
        return lines
    rule, action, target = later["rule"], plan["action"], plan["target"]
    domains = ["@" + d for d in rule["conditions"].get("sender_contains", [])]
    # A rule names addresses or domains, never both (`rule_for`). A domain is shown as
    # the rule writes it, `@` + the domain, on lines that say it is contained (S1).
    senders = domains or [*rule["conditions"].get("from_addresses", [])]
    noun = "domain" if domains else "sender"
    who = f"1 {noun}" if len(senders) == 1 else f"{len(senders)} {noun}s"
    if action == "delete":
        lines = [f"From now on, without asking, DELETE new mail from {who}"]
        lines.append("The rule moves it to Deleted Items")
    else:
        lines = [FROM_NOW_ON + _RULE_FIRST[action].format(who=who)]
        if action in ("archive", "move"):
            before = "The rule moves it to "
            shown = _target_shown(plan, before, what="this rule files new mail into")
            lines.append(slot_line(before, shown, width=PROMPT_WIDTH))
        elif action == "categorize":
            # 21 columns before the slot leave room for the 35 a category may have.
            lines.append(slot_line("The rule's category: ", target["category"], width=PROMPT_WIDTH))
        else:
            lines.append("The rule marks it read")
    return lines + _rule_sender_lines(senders, bool(domains))


def summarize(plan: Mapping[str, Any]) -> list[str]:
    """``says`` for a tidy plan: what keeps acting first, then what this run does, where
    a moved message lands when that is a bin, what was left out, and from whom.

    A plan that keeps acting holds to ``FAR_REACHING_MAX_LINES`` (8) and has no "From …"
    count lines: its rule's or override's lines name the senders. Its worst case is 7
    (the rule's 4, the action, which, received), 8 for a blocked rule with a read-receipt
    line; an override's is 8 (its 2, a sender pinned to Focused, the action, a bin's line,
    read receipts, which, received). A plan that would pass 8 is refused, never cut, so
    line 1 is never the one an approval prompt hides."""
    head = [*_from_now_on_lines(plan), _action_line(plan), *_where_lines(plan)]
    if plan["read_receipts"]:
        head.append(_READ_RECEIPTS.format(n=plan["read_receipts"]))
    head += [_which_line(plan), _received_line(plan)]
    if plan["from_now_on"] is not None:
        if len(head) > FAR_REACHING_MAX_LINES:
            raise ValueError(
                f"This plan's summary would pass the {FAR_REACHING_MAX_LINES} lines an "
                "approval of a standing rule shows whole, so nothing was planned."
            )
        lines = head
    else:
        # At most 5 lines come before the senders here (the action, a bin's line, read
        # receipts, which and received), so 3 remain for them.
        room = min(3, SAYS_MAX_LINES - len(head))
        if room < 2:
            raise ValueError(f"this plan's summary would pass {SAYS_MAX_LINES} lines")
        lines = [*head, *_sender_lines(plan, room)]
    # The last check (review of #312, N4; a rule's and an override's lines too from 7b
    # step 2): a plan never shows a line its approval prompt would wrap. A line that
    # grows past 62 (an override's sender too long for its line, say) refuses the plan
    # rather than push line 1 off an 80x24 screen.
    if any(display_width(x) > PROMPT_WIDTH for x in lines):
        raise ValueError(
            f"A line of this plan's summary is wider than the {PROMPT_WIDTH} columns an "
            "approval shows, so nothing was planned."
        )
    return lines


plans.register("tidy", plans.PlanKind(summarize=summarize, check=check, fields=TIDY_FIELDS))


# ── Building a plan from what was read (pure) ─────────────────────────────


def by_sender(rows: list[Mapping[str, Any]]) -> list[dict]:
    """The top senders of the planned messages, by count, then address."""
    counts: Counter[str] = Counter()
    for row in rows:
        # ASCII and one valid address, as the selection is matched (review of 07e17c3).
        address = row_address(dict(row))
        if address is not None:
            counts[address] += 1
    entries = [{"address": a, "count": c} for a, c in counts.items()]
    return _sorted_senders(entries)[:BY_SENDER_MAX]


def _received(row: Mapping[str, Any]) -> datetime:
    moment = parse_time(row.get("receivedDateTime"))
    if moment is None:
        raise ValueError("a listed message has no received time")
    return moment


def build_plan(
    *,
    plan_id: str,
    account: str,
    zone: str,
    made: datetime,
    action: str,
    selection: Mapping[str, Any],
    source: Mapping[str, str],
    target: Mapping[str, str] | None,
    rows: list[Mapping[str, Any]],
    total: int | None,
    exact: bool,
    scanned: int | None = None,
    from_now_on: str | None = None,
    override_was: str | None = None,
    read_receipts: int = 0,
) -> dict:
    """A tidy plan for ``rows``, the matching messages read oldest first (at most 100),
    less ``read_receipts`` left out of them (review S5)."""
    rows = sorted(rows, key=_received)[: plans.TIDY_MAX_MESSAGES - read_receipts]
    covered = len(rows)
    if exact:
        total_display = f"{total:,}"
        remaining = (total or 0) - covered - read_receipts
    else:
        total_display = f"{total or covered:,}+" + (f" (scanned {scanned:,})" if scanned else "")
        remaining = None
    fields: dict[str, Any] = {
        "action": action,
        "source_folder_id": source["folder_id"],
        "as_of": utc(made),
        "ids": [shapes.check_id(r.get("id"), "id") for r in rows],
        "from_now_on": None,
        "selection": dict(selection),
        "resolved": {
            "folder_id": source["folder_id"],
            "folder_path": source["folder_path"],
            "mode": mode_of(selection),
        },
        "target": dict(target) if target is not None else None,
        "count": {
            "total": total,
            "total_display": total_display,
            "exact": exact,
            "covered": covered,
            "remaining": remaining,
        },
        "by_sender": by_sender(rows),
        "read_receipts": read_receipts,
        "oldest": {"received": utc(_received(rows[0]))},
        "newest": {"received": utc(_received(rows[-1]))},
    }
    if from_now_on is not None:
        draft = {**fields, "plan_id": plan_id, "made": utc(made), "zone": zone}
        if from_now_on == "rule":
            fields["from_now_on"] = {"rule": rule_for(draft)}
        else:
            fields["from_now_on"] = {"override": override_for(selection, override_was)}
    return plans.make_plan("tidy", plan_id=plan_id, account=account, zone=zone, made=made, **fields)


# ── The queries (§4.2) ────────────────────────────────────────────────────


def _quoted(value: str) -> str:
    return "'" + value.replace("'", "''") + "'"


def clauses(selection: Mapping[str, Any], action: str, *, membership: bool = False) -> list[str]:
    """The selection's ``$filter`` clauses after the dates: the same at plan time and at
    carry-out, so the membership listing asks for what the plan selected.

    Addresses go out OR'd only without a domain: a domain can't be a ``$filter``, and
    the two are OR'd, so a scan matches both here instead. For the membership listing
    the clause that is the action's own effect is left out (read state for mark_read and
    mark_unread, the flag for unflag): a message that already changed is still in the
    folder, and is `already_so`, not `gone` (review N1).
    """
    own_effect = membership and action in ("mark_read", "mark_unread", "unflag")
    found = []
    addresses = [validate_email(a) for a in selection["from"]]
    if addresses and not selection["from_domain"]:
        terms = [f"from/emailAddress/address eq {_quoted(a)}" for a in addresses]
        found.append(terms[0] if len(terms) == 1 else "(" + " or ".join(terms) + ")")
    if selection["unread"] is not None and not (own_effect and action != "unflag"):
        found.append(f"isRead eq {'false' if selection['unread'] else 'true'}")
    if action == "unflag" and not own_effect:
        found.append("flag/flagStatus eq 'flagged'")
    return found


def plan_filter(selection: Mapping[str, Any], action: str, as_of: str) -> str:
    """The plan-time ``$filter``: date clauses first (InefficientFilter), the floor when
    nothing else bounds the start, and only mail received by ``as_of``."""
    dates = [f"receivedDateTime ge {selection['newer_than'] or RECEIVED_FLOOR}"]
    older = selection["older_than"]
    if older is not None and older <= as_of:
        dates.append(f"receivedDateTime lt {older}")
    else:
        dates.append(f"receivedDateTime le {as_of}")
    return " and ".join(dates + clauses(selection, action))


def membership_filter(plan: Mapping[str, Any]) -> str:
    """The carry-out listing's ``$filter`` (§5.11): the plan's own received window, then
    its clauses. Bounded by the planned messages, so the listing stays small."""
    # The upper bound is a second past the newest: a stored time is cut to the second.
    newest = shapes.check_utc(plan["newest"]["received"], "newest") + timedelta(seconds=1)
    window = [
        f"receivedDateTime ge {plan['oldest']['received']}",
        f"receivedDateTime lt {utc(newest)}",
    ]
    return " and ".join(window + clauses(plan["selection"], plan["action"], membership=True))


def matches_sender(row: Mapping[str, Any], selection: Mapping[str, Any]) -> bool:
    """The local sender test (§4.2): an address named, or one whose domain, after its
    one "@", is a domain named, exactly. ASCII only (``people.plain_address``): a
    non-ASCII or malformed address matches nothing (review of 07e17c3)."""
    address = row_address(dict(row))
    if address is None:
        return False
    if address in selection["from"]:
        return True
    return address.rpartition("@")[2] in selection["from_domain"]


def in_selection(
    row: Mapping[str, Any],
    selection: Mapping[str, Any],
    action: str,
    as_of: str,
    folder_id: str,
    *,
    membership: bool = False,
) -> bool | None:
    """Whether a listed row is one the selection means, checked here on what the row
    carries, never on Graph's ``$filter`` alone (review of a6a57fc, finding 1): a plan
    with ``from_now_on`` names its senders only in its rule's or override's lines, so
    every message it acts on must provably be from them. The same clauses as
    ``clauses`` and ``plan_filter`` (the membership listing leaves out the action's own
    effect, as its filter does): a sender named (an address exactly, or one at a domain
    named, as ``matches_sender``), received in the window up to ``as_of``, the read state
    and, for unflag, the flag. ``None`` when the row lacks what a clause needs: the
    stricter reading, never acted on. The row's folder is held too: its
    ``parentFolderId`` must be ``folder_id``, the folder the plan tidies (review of
    07e17c3, nit 4)."""
    parent = row.get("parentFolderId")
    if not isinstance(parent, str):
        return None
    if parent != folder_id:
        return False
    if selection["from"] or selection["from_domain"]:
        if row_address(dict(row)) is None:
            return None
        if not matches_sender(row, selection):
            return False
    received = parse_time(row.get("receivedDateTime"))
    if received is None:
        return None
    if received < parse_time(selection["newer_than"] or RECEIVED_FLOOR):
        return False
    older = selection["older_than"]
    if older is not None and older <= as_of:
        if received >= parse_time(older):
            return False
    elif received > parse_time(as_of):
        return False
    own_effect = membership and action in ("mark_read", "mark_unread", "unflag")
    if selection["unread"] is not None and not (own_effect and action != "unflag"):
        if not isinstance(row.get("isRead"), bool):
            return None
        if row["isRead"] is selection["unread"]:
            return False
    if action == "unflag" and not own_effect:
        flag = row.get("flag")
        status = flag.get("flagStatus") if isinstance(flag, Mapping) else None
        if not isinstance(status, str):
            return None
        if status != "flagged":
            return False
    return True


# What the answer says when a listing held rows the selection doesn't mean (finding 1).
OUTSIDE_SELECTION = (
    "Graph listed {n} message{s} that this selection doesn't match, or that couldn't be "
    "checked against it (sender, received time, read state); left out of the plan and "
    "never acted on. The count of matching mail is shown as at least what was kept."
)


# ── Arguments ─────────────────────────────────────────────────────────────


def parse_senders(sender: list[str] | None) -> tuple[list[str], list[str]]:
    """``sender`` as addresses and domains, each lowercased and named once."""
    if sender is None:
        return [], []
    if not isinstance(sender, list):
        raise ValueError("sender takes a list of addresses or domains.")
    addresses: list[str] = []
    domains: list[str] = []
    for entry in sender:
        if not isinstance(entry, str) or not entry.strip():
            raise ValueError("sender takes addresses (a@b.com) or domains (b.com).")
        text = entry.strip()
        # Checked as written, then lowercased (review of eccb77c, finding 1): a KELVIN
        # SIGN lowercases to "k", so a look-alike sender would plan for the real one.
        if not text.isascii():
            raise ValueError(
                f"sender: {text[:60]!r} has a character outside ASCII; an address or domain "
                "here is ASCII only, so a look-alike never stands for the sender it imitates."
            )
        if "@" in text:
            value = plain_address(text)
            if value is None:
                raise ValueError(f"sender: {text[:60]!r} is not an address (ASCII, with one @).")
            if value not in addresses:
                addresses.append(value)
        else:
            value = text.lower()
            if not is_domain(value):
                raise ValueError(f"sender: {text[:60]!r} is not an address or a domain.")
            if value not in domains:
                domains.append(value)
    if len(addresses) > SENDER_ADDRESSES_MAX or len(domains) > SENDER_DOMAINS_MAX:
        raise ValueError(
            f"sender takes at most {SENDER_ADDRESSES_MAX} addresses and "
            f"{SENDER_DOMAINS_MAX} domains."
        )
    return addresses, domains


def _instant(value: str | None, name: str, zone: str, now: datetime) -> str | None:
    if value is None:
        return None
    try:
        return validate_datetime(value, zone, now=now)
    except ValueError as exc:
        raise ValueError(f"{name}: {exc}") from None


def selection_from(
    *,
    action: str,
    sender: list[str] | None,
    older_than: str | None,
    newer_than: str | None,
    unread: bool | None,
    zone: str,
    now: datetime,
) -> dict:
    """The stored selection, from the arguments, checked before any request."""
    addresses, domains = parse_senders(sender)
    older = _instant(older_than, "older_than", zone, now)
    newer = _instant(newer_than, "newer_than", zone, now)
    if older is not None and newer is not None and newer >= older:
        raise ValueError("newer_than must be earlier than older_than.")
    if older is not None and older > utc(now):
        # "+30d" for "30d" would select everything received so far (review N7).
        raise ValueError(
            f"older_than {older_than!r} is in the future. For mail older than 30 days, "
            "pass 30d (no +)."
        )
    if unread is None and action in ("mark_read", "mark_unread"):
        # Only mail that would change is selected, so the count is what will change.
        unread = action == "mark_read"
    return {
        "from": addresses,
        "from_domain": domains,
        "older_than": older,
        "newer_than": newer,
        "unread": unread,
    }


# ── Reading (§4.3, §5.4) ──────────────────────────────────────────────────


def _plain_name(name: object) -> str:
    text = "".join(c for c in str(name or "") if unicodedata.category(c) not in shapes.NOT_PLAIN)
    return " ".join(text.split()) or "(no name)"


def _shown_name(name: object) -> str:
    """A folder's display name as one plain line: control, format and separator
    characters taken out. The «…» slot cleans it again for ``says``."""
    return folder_path_part(_plain_name(name))


def _name_shown_as_is(name: object) -> bool:
    """Whether a folder's name reads in a summary exactly as it is: nothing taken out
    or run together, and not empty. Two folders whose names differ only in what
    ``_plain_name`` drops read the same (review of 07e17c3, finding 1). A "/" written
    "//" in a path is notation, not a change, unless it opens or ends the name: then
    "A/" › "B" and "A" › "/B" both read "A///B" (review of eccb77c, nit 2). What the
    «…» slot itself would change (``says.cleaned``, NFC) counts too, so such a name
    gets this reason rather than a length one (nit 3)."""
    return (
        isinstance(name, str)
        and bool(name)
        and _plain_name(name) == name
        and not name.startswith("/")
        and not name.endswith("/")
        and cleaned(name) == name
        and unicodedata.normalize("NFC", name) == name
    )


# A plan that keeps acting refuses a folder whose name the summary can't show as it is.
FOLDER_NAME_HIDDEN = (
    "The folder {what} has a name the summary can't show as it is (invisible or control "
    "characters, or spaces run together or at its ends, or no name), so two folders could "
    "read the same; nothing was planned. Rename the folder in Outlook, or leave "
    "from_now_on out."
)


async def well_known_ids(graph: IntentGraph) -> dict[str, str]:
    """The ids of the folders tidy knows by name (``WELL_KNOWN_READ``), in one ``$batch``:
    a folder is recognised by its id, never by its display name (review M2).

    The top, Deleted Items and Junk Email must answer: without their ids no folder could
    be seen inside a bin, so a failed read refuses (review R2-2). Archive and Outbox
    may be missing from a mailbox, and only a 404 says so; any other failure refuses.
    """
    urls = [f"/me/mailFolders/{name}?$select=id" for name in WELL_KNOWN_READ]
    found: dict[str, str] = {}
    for name, reply in zip(WELL_KNOWN_READ, await graph.batch(urls, ids=False), strict=True):
        body = reply.get("body") if isinstance(reply.get("body"), Mapping) else {}
        status = reply.get("status")
        if status == 200 and isinstance(body.get("id"), str):
            found[name] = shapes.check_id(body["id"], f"{name} id")
        elif name in REQUIRED_WELL_KNOWN or status != 404:
            raise GraphAPIError(
                status if isinstance(status, int) else 0,
                "WellKnownFolderUnread",
                "The server couldn't read where the Inbox's top, Deleted Items, Junk Email, "
                "Archive and Outbox are, so it can't tell whether a folder is inside Deleted "
                "Items or Junk Email. Nothing was planned or done; try again.",
            )
    return found


_CANT_TELL = (
    "The server can't tell where the folder {path} sits: it is more than {depth} folders "
    "deep, or a folder above it couldn't be read. So it can't say whether that folder is "
    "inside Deleted Items or Junk Email, and nothing was planned. Use a folder nearer the "
    "top."
)


async def read_folder(graph: IntentGraph, ref: str, known: Mapping[str, str]) -> dict:
    """A folder as a plan names it: its id; its path from the top (``Inbox/Travel``, "/"
    in a name as "//"); ``well_known``, the name of the well-known folder it is, if any;
    and ``within``, the bin it sits below (``deleteditems`` or ``junkemail``), if any.
    The last two come from the folder ids walked, never from a display name."""
    return (await read_folder_as_named(graph, ref, known))[0]


async def read_folder_as_named(
    graph: IntentGraph, ref: str, known: Mapping[str, str]
) -> tuple[dict, bool]:
    """``read_folder``, and whether every name on its path is shown as it is
    (``_name_shown_as_is``): what a plan that keeps acting needs (review of 07e17c3)."""
    select = {"$select": "id,displayName,parentFolderId"}
    row = await graph.get(f"/me/mailFolders/{quote(ref, safe='')}", select, ids=False)
    folder_id = shapes.check_id(row.get("id"), "folder id")
    names = [_shown_name(row.get("displayName"))]
    as_is = _name_shown_as_is(row.get("displayName"))
    above_ids: list[str] = []
    parent = row.get("parentFolderId")
    root = known["msgfolderroot"]
    if folder_id == root:
        raise ValueError("The top of the mailbox is not a folder to tidy; name a folder in it.")
    # Walk up to the top, collecting every folder above. A walk that can't reach the top,
    # too deep or with a parent missing, refuses: never "not in a bin" (review R2-1).
    reached = False
    for _ in range(FOLDER_DEPTH_MAX + 1):
        if parent == root:
            reached = True
            break
        if not isinstance(parent, str) or len(above_ids) == FOLDER_DEPTH_MAX:
            break
        parent = shapes.check_id(parent, "parent folder id")
        above_ids.append(parent)
        above = await graph.get(f"/me/mailFolders/{quote(parent, safe='')}", select, ids=False)
        names.insert(0, _shown_name(above.get("displayName")))
        as_is = as_is and _name_shown_as_is(above.get("displayName"))
        parent = above.get("parentFolderId")
    if not reached:
        shown = "/".join(names)[-80:]
        raise ValueError(_CANT_TELL.format(path=shown, depth=FOLDER_DEPTH_MAX))
    path = shapes.check_plain("/".join(names)[:1_024], "folder path")
    well_known = next(
        (n for n, i in known.items() if i == folder_id and n != "msgfolderroot"), None
    )
    within = next((b for b in BINS if known.get(b) in above_ids), None)
    folder = {
        "folder_id": folder_id,
        "folder_path": path,
        "well_known": well_known,
        "within": within,
    }
    return folder, as_is


async def _listing(
    graph: IntentGraph, folder_id: str, selection: Mapping[str, Any], action: str, as_of: str
) -> tuple[list[dict], int | None, bool, int | None, int]:
    """The matching rows, oldest first, with the total, whether it is exact, how many a
    scan read, and how many listed rows were left out as outside the selection.

    Every row is held to the selection here (``in_selection``), not on Graph's word:
    one Graph lists that the selection doesn't mean is left out and counted, and the
    count Graph gave for that listing is then shown as at least what was kept. A scan
    matches senders itself, so another sender's mail there is not counted."""
    params: dict[str, Any] = {
        "$filter": plan_filter(selection, action, as_of),
        "$orderby": "receivedDateTime asc",
        "$select": LIST_SELECT,
    }
    path = f"/me/mailFolders/{folder_id}/messages"
    if mode_of(selection) == "filter":
        params["$top"] = plans.TIDY_MAX_MESSAGES
        params["$count"] = "true"
        body = await graph.get(path, params)
        listed = [r for r in body.get("value") or [] if isinstance(r, dict)]
        rows = [r for r in listed if in_selection(r, selection, action, as_of, folder_id) is True]
        outside = len(listed) - len(rows)
        if outside:
            return rows, len(rows), False, None, outside
        counted = body.get("@odata.count")
        if isinstance(counted, int) and not isinstance(counted, bool) and counted >= len(rows):
            return rows, counted, True, None, 0
        if not body.get("@odata.nextLink"):
            return rows, len(rows), True, None, 0
        return rows, len(rows), False, None, 0
    params["$top"] = SCAN_TOP
    body = await graph.get(path, params)
    matched: list[dict] = []
    scanned = 0
    outside = 0
    for page_number in range(SCAN_PAGES):
        page = [r for r in body.get("value") or [] if isinstance(r, dict)]
        scanned += len(page)
        for row in page:
            if not matches_sender(row, selection):
                continue
            if in_selection(row, selection, action, as_of, folder_id) is True:
                matched.append(row)
            else:
                outside += 1
        link = body.get("@odata.nextLink")
        if not link:
            return matched, len(matched), not outside, scanned, outside
        if page_number + 1 < SCAN_PAGES:
            body = await graph.follow(link)
    return matched, len(matched), False, scanned, outside


async def _override_was(graph: IntentGraph, address: str) -> str | None:
    """The sender's Focused Inbox override as it is now, or ``None``: at most 5 pages,
    read as the carry-out reads it (``inbox_rules.read_override``; review N4). Not found
    in a listing that didn't end refuses: what it is now can't be told."""
    row, whole = await inbox_rules.read_override(graph, address)
    if row is None and not whole:
        raise ValueError(
            "Focused Inbox holds more sender settings than this server reads (5 pages), so "
            "this sender's can't be told. Change it in Outlook's settings."
        )
    return inbox_rules.classify_as(row)


async def _rules_listable(graph: IntentGraph) -> None:
    """A rule plan reads the inbox rules' first page before it is stored: some personal
    mailboxes refuse every rules listing, and the plan could never be carried out there
    (review of 9c575ca, B1). A 403 says why in ``RULE_LIST_DENIED``'s words. Read
    strictly (``inbox_rules.read_first_page``): a page that isn't a listing raises
    ``RulesListingUnreadable`` and nothing is stored (review of 3eedbc1, N5)."""
    try:
        await inbox_rules.read_first_page(graph)
    except GraphAPIError as error:
        if error.status_code == 403:
            error.action = RULE_LIST_DENIED
        raise


_OUTBOX = (
    "Tidy leaves Outbox alone: moving mail into it can send it, and out of it can stop a "
    "send. Use the draft tools for mail waiting there."
)
_BIN_NAMES = {"deleteditems": "Deleted Items", "junkemail": "Junk Email"}


def _bare(ref: object) -> bool:
    """A folder named only by its own name: not a path, a well-known name or an id."""
    text = str(ref or "").strip()
    return (
        "/" not in text
        and text.lower().replace(" ", "") not in WELL_KNOWN_FOLDERS
        and not _looks_like_graph_id(text)
    )


def check_target(
    action: str,
    to: object,
    target: Mapping[str, Any],
    source: Mapping[str, Any],
    from_now_on: str | None,
) -> None:
    """Refuse a target the summary could not make plain (review M2, N6, N8).

    Deleted Items itself is a delete, Archive an archive; Outbox is never a target; a
    folder below Deleted Items or Junk Email is taken only when named by its whole path
    (a bare name finds it when no live folder has that name), and never for a rule.
    """
    if target["folder_id"] == source["folder_id"]:
        raise ValueError("The messages are already in that folder.")
    if target["well_known"] == "outbox":
        raise ValueError(_OUTBOX)
    if action == "move" and target["well_known"] == "deleteditems":
        raise ValueError('Moving mail to Deleted Items is a delete: use action="delete".')
    if action == "move" and target["well_known"] == "archive":
        raise ValueError('Moving mail to Archive is an archive: use action="archive".')
    bin_ = target["within"]
    if bin_ is not None and _bare(to):
        raise ValueError(
            f"{str(to).strip()[:60]!r} is a folder inside {_BIN_NAMES[bin_]}. If that is the "
            f"folder meant, name its whole path: {target['folder_path'][:200]}."
        )
    if from_now_on == "rule" and (bin_ is not None or target["well_known"] == "junkemail"):
        raise ValueError(
            "A rule never moves new mail into Deleted Items or Junk Email. Leave from_now_on "
            'out, or use action="delete" for a rule that deletes.'
        )


def asks_for_read_receipt(row: Mapping[str, Any]) -> bool:
    """Unread mail that may ask for a read receipt. Fail safe (review R2-3): only an
    explicit ``isReadReceiptRequested: false``, or an explicit ``isRead: true``, says no."""
    return row.get("isReadReceiptRequested") is not False and row.get("isRead") is not True


def left_out(rows: list[Mapping[str, Any]], action: str, target: object) -> tuple[list[dict], int]:
    """The oldest 100 rows, less the unread ones that may ask for a read receipt when the
    plan could answer one (mark_read, a delete, a move into a bin), and how many those were.

    Unproven either way: whether Graph's mark-read or move sends a read receipt, or a
    "deleted without being read" notice, on a personal mailbox. Until a two-account live
    probe settles it, such mail is left out and the summary says so (review S5, R2-3, R2-4).
    """
    first = sorted(rows, key=_received)[: plans.TIDY_MAX_MESSAGES]
    if not withholds_read_receipts(action, target):
        return [dict(r) for r in first], 0
    kept = [dict(r) for r in first if not asks_for_read_receipt(r)]
    return kept, len(first) - len(kept)


# ── The tool ──────────────────────────────────────────────────────────────


def _preview(plan: Mapping[str, Any]) -> dict:
    """The plan as the envelope shows it: everything but the ids, which ``messages``
    lists by number (§5.9 ``ids_preview``)."""
    return {k: v for k, v in plan.items() if k != "ids"}


def _message_items(rows: list[Mapping[str, Any]]) -> list[dict]:
    """The planned messages by number, the number ``skip`` takes. A sender's address is
    shown as ``from`` only when it is an address; anything else is someone else's text,
    under ``others_wrote.address_text`` (§1.3, review M1)."""
    items = []
    for n, row in enumerate(sorted(rows, key=_received)[: plans.TIDY_MAX_MESSAGES], 1):
        address, _ = sender_of(dict(row))
        shown, raw = None, None
        if address:
            try:
                shown = validate_email(address)
            except ValueError:
                raw = address
        items.append(
            {
                "n": n,
                "from": shown,
                "received": utc(_received(row)),
                "others_wrote": others_wrote(subject=row.get("subject"), address_text=raw),
            }
        )
    return items


async def plan_tidy(
    graph_client: Any,
    *,
    action: str,
    folder: str = "inbox",
    sender: list[str] | None = None,
    older_than: str | None = None,
    newer_than: str | None = None,
    unread: bool | None = None,
    to: str | None = None,
    from_now_on: str | None = None,
    config: Config,
    zone: str = "UTC",
    signed_in: str | None = None,
    loaded_tools: frozenset[str] = frozenset(),
    now: datetime | None = None,
    plan_store: PlanStore | None = None,
) -> dict:
    """Plan a tidy (§5.4) and answer in the envelope with the plan and its ``plan_id``.

    Every argument is checked before any request. Nothing is written to the mailbox:
    the plan is stored, unless it is blocked (§5.8), or nothing matched.
    """
    from outlook_mcp.intents.store import STORE

    plan_store = plan_store if plan_store is not None else STORE
    moment = (now or datetime.now(timezone.utc)).replace(microsecond=0)
    if action not in ACTIONS:
        raise ValueError(f"action must be one of: {', '.join(ACTIONS)}.")
    if from_now_on is not None and from_now_on not in FROM_NOW_ON_CHOICES:
        raise ValueError('from_now_on is "rule", "other" or left out.')
    if not isinstance(folder, str) or not folder.strip():
        raise ValueError("folder names the folder to tidy, such as inbox.")
    resolve_timezone(zone, remedy=CONFIG_REMEDY_TEXT)
    if action in ("move", "categorize"):
        if not isinstance(to, str) or not to.strip():
            what = "the folder to move to" if action == "move" else "the category to add"
            raise ValueError(f"{action} needs `to`: {what}.")
    elif to is not None:
        raise ValueError(f"{action} takes no `to`. Leave it out.")
    category = None
    if action == "categorize":
        category = shapes.check_plain(" ".join(str(to).split()), "to", CATEGORY_MAX)
        check_category(category)
    selection = selection_from(
        action=action,
        sender=sender,
        older_than=older_than,
        newer_than=newer_than,
        unread=unread,
        zone=zone,
        now=moment,
    )
    if from_now_on == "rule" and not (selection["from"] or selection["from_domain"]):
        raise ValueError('from_now_on="rule" needs sender: a rule acts on named senders.')
    if from_now_on == "rule" and selection["from"] and selection["from_domain"]:
        raise ValueError(MIXED_RULE)
    if from_now_on == "rule" and action not in (*_RULE_VERBS, "delete"):
        raise ValueError(f"A rule can't keep doing {action}. Leave from_now_on out.")
    if from_now_on == "other":
        override_for(selection, None)
    check_lasting_senders(selection, from_now_on)
    if not signed_in:
        raise AuthRequiredError()
    as_of = utc(moment)

    spent = RequestBudget(budget.CEILINGS[TOOL])
    async with IntentGraph(graph_client.credential, spent) as graph:
        sdk = counted(graph_client.sdk_client, spent, graph.limiter)
        try:
            known = await well_known_ids(graph)
            source, source_as_is = await read_folder_as_named(
                graph, await resolve_folder_id(sdk, folder), known
            )
            if from_now_on is not None and not source_as_is:
                raise ValueError(FOLDER_NAME_HIDDEN.format(what="this plan tidies"))
            if source["well_known"] == "outbox":
                raise ValueError(_OUTBOX)
            target: dict | None = None
            if action in MOVES:
                ref = _WELL_KNOWN_TARGET.get(action) or await resolve_folder_id(sdk, str(to))
                target, target_as_is = await read_folder_as_named(graph, ref, known)
                if from_now_on is not None and not target_as_is:
                    what = "a rule files new mail into" if from_now_on == "rule" else "it moves to"
                    raise ValueError(FOLDER_NAME_HIDDEN.format(what=what))
                check_target(action, to, target, source, from_now_on)
            elif category is not None:
                target = {"category": category}
            rows, total, exact, scanned, outside = await _listing(
                graph, source["folder_id"], selection, action, as_of
            )
            rows, withheld = left_out(rows, action, target)
            was = None
            if from_now_on == "other" and rows:
                was = await _override_was(graph, selection["from"][0])
            if from_now_on == "rule" and rows:
                await _rules_listable(graph)
        except BudgetExhausted:
            raise ValueError(
                f"Planning used up this call's {spent.limit} requests, most likely finding "
                "the folders. Name them by a shorter path, or by id."
            ) from None
        queries = list(graph.queries)

    understood = {
        "action": action,
        "folder": source["folder_path"],
        "to": (target or {}).get("folder_path") or (target or {}).get("category"),
        "selection": {**selection, "mode": mode_of(selection)},
        "queries": queries,
        "from_now_on": from_now_on,
        "zone": zone,
    }
    if withheld:
        understood["read_receipts_left_out"] = withheld
    if outside:
        understood["outside_selection_left_out"] = outside
        understood["outside_selection"] = OUTSIDE_SELECTION.format(
            n=outside, s="" if outside == 1 else "s"
        )
    if from_now_on == "rule" and selection["from_domain"]:
        example = f"@{selection['from_domain'][0]}.example.net"
        understood["rule_matches"] = DOMAIN_RULE_NOTE.format(example=example)
    items = _message_items(rows)
    if not rows:
        env = build_envelope(
            tool=TOOL,
            outcome="nothing_to_do",
            as_of=moment,
            understood=understood,
            sections=[section("messages", [], cap=plans.TIDY_MAX_MESSAGES)],
            failed_sections=[],
            graph_requests=spent.spent,
            next=[],
        )
        return {**env, "plan": None, "plan_id": None}

    plan = build_plan(
        plan_id=plans.new_plan_id(),
        account=signed_in,
        zone=zone,
        made=moment,
        action=action,
        selection=selection,
        source=source,
        target=target,
        rows=rows,
        total=total,
        exact=exact,
        scanned=scanned,
        from_now_on=from_now_on,
        override_was=was,
        read_receipts=withheld,
    )
    blocked = plans.blocked_for(config, plan)
    messages = section(
        "messages",
        items,
        cap=plans.TIDY_MAX_MESSAGES,
        total=plan["count"]["total"],
        total_exact=plan["count"]["exact"],
        total_display=plan["count"]["total_display"],
    )
    if blocked is not None:
        preview = _preview(plans.review_only(plan, blocked))
        plan_id, outcome, offers = None, "blocked", []
    else:
        preview = _preview(plan_store.issue(plan))
        plan_id, outcome = plan["plan_id"], "planned"
        # The act tool the plan's route names (§1.7): the far-reaching one for a rule or
        # an override (7b step 2). Each named as written, so the hint scan reads it.
        if plan["route"] == plans.FAR_REACHING:
            offer = suggestion("carry_out", "outlook_carry_out_far_reaching", {"plan_id": plan_id})
        else:
            offer = suggestion("carry_out", "outlook_carry_out", {"plan_id": plan_id})
        offers = [offer]
    env = build_envelope(
        tool=TOOL,
        outcome=outcome,
        as_of=moment,
        understood=understood,
        sections=[messages],
        failed_sections=[],
        graph_requests=spent.spent,
        next=build_next(offers, loaded_tools),
    )
    return {**env, "plan": preview, "plan_id": plan_id}
