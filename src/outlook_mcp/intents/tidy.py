"""``outlook_tidy``: plan a cleanup of one folder (contracts §5.4 tidy, §4, §5.9, §12.6).

A plan tool. It reads, builds a plan, stores it (``store.STORE``) and writes nothing
to the mailbox. The person approves the plan's ``says`` lines, and
``outlook_carry_out`` (``act.py``) carries out exactly the stored plan.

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

**From now on.** A rule, or a Focused Inbox override (``from_now_on="other"``), keeps
acting after the call, so such a plan routes ``far_reaching`` (§5.2), whose act tool a
later version adds: the plan comes back for review only (``blocked``, "needs a later
version") and is not stored.

**What the person reads** (``summarize``): at most 10 lines of 70 columns, from fixed
templates. Folder paths and category names are the user's own words and may be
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
from zoneinfo import ZoneInfo

from outlook_mcp.errors import AuthRequiredError
from outlook_mcp.folder_resolver import folder_path_part, resolve_folder_id
from outlook_mcp.intents import budget, plans, shapes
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
from outlook_mcp.intents.people import parse_time, sender_of
from outlook_mcp.intents.says import (
    FROM_NOW_ON,
    SAYS_MAX_WIDTH,
    SLOT_MAX_WIDTH,
    display_width,
    slot,
    slot_line,
)
from outlook_mcp.intents.shapes import Field
from outlook_mcp.intents.transport import IntentGraph, counted
from outlook_mcp.tools.mail_read import RECEIVED_FLOOR
from outlook_mcp.validation import (
    CONFIG_REMEDY_TEXT,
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
FOLDER_DEPTH_MAX = 6
LIST_SELECT = "id,from,receivedDateTime,subject"
CATEGORY_MAX = 255
_ROOT = "msgfolderroot"
# Where an archive and a delete go: Graph's well-known names (§5.4: delete moves mail
# to Deleted Items; it never hard-deletes).
_WELL_KNOWN_TARGET = {"archive": "archive", "delete": "deleteditems"}
# A rule can keep doing these; the others have no rule action (§5.4).
_RULE_VERBS = {
    "archive": "archive",
    "move": "move",
    "mark_read": "mark as read",
    "categorize": "categorize",
}
_OVERRIDES = "/me/inferenceClassification/overrides"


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


def _target(value: object, where: str) -> None:
    if value is None:
        return
    if not isinstance(value, Mapping) or set(value) not in (
        {"folder_id", "folder_path"},
        {"category"},
    ):
        raise ValueError(f"{where}: must be {{folder_id, folder_path}}, {{category}} or null")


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
        _target, {**_FOLDER_FIELDS, "category": Field(shapes.plain_text(CATEGORY_MAX))}
    ),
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


def rule_for(plan: Mapping[str, Any]) -> dict:
    """The rule a ``from_now_on="rule"`` plan would create: its senders, and the action
    it keeps doing to their new mail (§5.4). Refuses an action no rule can take."""
    selection, action, target = plan["selection"], plan["action"], plan["target"]
    conditions: dict[str, Any] = {}
    if selection["from"]:
        conditions["from_addresses"] = list(selection["from"])
    if selection["from_domain"]:
        conditions["sender_contains"] = list(selection["from_domain"])
    if not conditions:
        raise ValueError("from_now_on needs sender: a rule acts on mail from named senders.")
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
    # The target each action takes.
    if action in ("archive", "move", "delete"):
        if not isinstance(target, Mapping) or "folder_id" not in target:
            raise ValueError(f"{action} needs a target folder")
        if target["folder_id"] == plan["source_folder_id"]:
            raise ValueError("the target folder is the source folder")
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
    total, remaining = count["total"], count["remaining"]
    if count["exact"]:
        if total is None or total < covered or remaining != total - covered:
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
            if later["rule"] != rule_for(plan):
                raise ValueError("the rule is not the one the selection and action give")
        elif later["override"] != override_for(selection, later["override"].get("was")):
            raise ValueError("the override is not the one the selection gives")


# ── What the person reads (§5.1, P-UI1) ───────────────────────────────────

_CATEGORY_BEFORE, _CATEGORY_AFTER = "Add the category ", " to 100 messages"
_PATH_PART = re.compile(r"(?<!/)/(?!/)")


def _room(before: str, after: str = "") -> int:
    """Columns the «…» slot has in a line, as ``says.slot_line`` reckons them."""
    return min(SLOT_MAX_WIDTH, SAYS_MAX_WIDTH - display_width(before + after) - 2)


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


def _path(path: str, before: str, after: str = "") -> str:
    """A folder path that fits its line's slot, keeping its **end**: the folder itself
    and the parents nearest it, so two folders that differ only at the end never read
    the same ("…/Reviews/Q1", "…/Reviews/Q2"). The plan keeps the whole path."""
    room = _room(before, after)
    if display_width(path) <= room:
        return path
    parts = _PATH_PART.split(path)
    for start in range(1, len(parts)):
        tail = "…/" + "/".join(parts[start:])
        if display_width(tail) <= room:
            return tail
    leaf = parts[-1]
    while leaf and display_width("…" + leaf) > room:
        leaf = leaf[1:]
    return "…" + leaf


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
        return slot_line(before, _path(target["folder_path"], before))
    if action == "categorize":
        return slot_line("Add the category ", target["category"], f" to {messages}")
    return {
        "delete": f"Delete {messages}: they go to Deleted Items",
        "mark_read": f"Mark {messages} as read",
        "mark_unread": f"Mark {messages} as unread",
        "flag": f"Flag {messages} for follow-up",
        "unflag": f"Clear the flag on {messages}",
    }[action]


def _which_line(plan: Mapping[str, Any]) -> str:
    count, path = plan["count"], plan["resolved"]["folder_path"]
    covered = count["covered"]
    if count["exact"] and count["total"] == covered:
        before = f"Which: all {covered:,} matching in "
    else:
        shown = count["total_display"] if count["exact"] else f"{count['total'] or covered:,}+"
        before = f"Which: the oldest {covered:,} of {shown} matching in "
    return slot_line(before, _path(path, before))


def _received_line(plan: Mapping[str, Any]) -> str:
    first = _day(plan["oldest"]["received"], plan["zone"])
    last = _day(plan["newest"]["received"], plan["zone"])
    return f"Received {first}" if first == last else f"Received {first} to {last}"


def _packed(openings: tuple[str, ...], parts: list[str]) -> tuple[list[str], list[str]]:
    """``parts`` joined by ", " into lines opened by each of ``openings`` in turn,
    within 70 columns; returns the lines and the parts that did not fit."""
    lines: list[str] = []
    rest = list(parts)
    for opening in openings:
        line = ""
        while rest:
            trial = f"{line}, {rest[0]}" if line else f"{opening}{rest[0]}"
            if len(trial) > 70:
                break
            line = trial
            rest.pop(0)
        if not line:
            break
        lines.append(line)
    return lines, rest


def _sender_lines(plan: Mapping[str, Any]) -> list[str]:
    senders = plan["by_sender"]
    parts = [f"{s['address']} ({s['count']:,})" for s in senders]
    lines, rest = _packed(("From ", "Also from "), parts)
    shown = len(senders) - len(rest)
    others = plan["count"]["covered"] - sum(s["count"] for s in senders[:shown])
    if others and shown:
        lines.append(f"And {_messages(others)} from other senders")
    elif others:
        lines.append("From senders with no address Outlook can show")
    return lines


def _from_now_on_lines(plan: Mapping[str, Any]) -> list[str]:
    later = plan["from_now_on"]
    if later is None:
        return []
    if "override" in later:
        return [
            f"{FROM_NOW_ON}new mail from one sender goes to Other",
            f"That sender: {later['override']['address']}",
        ]
    rule, action, target = later["rule"], plan["action"], plan["target"]
    senders = [*rule["conditions"].get("from_addresses", [])]
    senders += rule["conditions"].get("sender_contains", [])
    who = "1 sender" if len(senders) == 1 else f"{len(senders)} senders"
    if action == "delete":
        lines = [f"From now on, without asking, DELETE new mail from {who}"]
        lines.append("The rule moves it to Deleted Items")
    else:
        lines = [f"{FROM_NOW_ON}{_RULE_VERBS[action]} new mail from {who}"]
        if action in ("archive", "move"):
            before = "The rule moves it to "
            lines.append(slot_line(before, _path(target["folder_path"], before)))
        elif action == "categorize":
            lines.append(slot_line("The rule adds the category ", target["category"]))
        else:
            lines.append("The rule marks it read")
    packed, rest = _packed(("Rule senders: ", "More rule senders: "), senders)
    if rest:
        raise ValueError(
            "These senders don't fit in one rule's summary. Make one plan per few senders."
        )
    return lines + packed


def summarize(plan: Mapping[str, Any]) -> list[str]:
    """``says`` for a tidy plan: what keeps acting first, then what this run does."""
    return [
        *_from_now_on_lines(plan),
        _action_line(plan),
        _which_line(plan),
        _received_line(plan),
        *_sender_lines(plan),
    ]


plans.register("tidy", plans.PlanKind(summarize=summarize, check=check, fields=TIDY_FIELDS))


# ── Building a plan from what was read (pure) ─────────────────────────────


def by_sender(rows: list[Mapping[str, Any]]) -> list[dict]:
    """The top senders of the planned messages, by count, then address."""
    counts: Counter[str] = Counter()
    for row in rows:
        address, _ = sender_of(dict(row))
        if address is None:
            continue
        try:
            counts[validate_email(address.lower())] += 1
        except ValueError:
            continue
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
) -> dict:
    """A tidy plan for ``rows``, the matching messages read oldest first (at most 100)."""
    rows = sorted(rows, key=_received)[: plans.TIDY_MAX_MESSAGES]
    covered = len(rows)
    if exact:
        total_display = f"{total:,}"
        remaining = (total or 0) - covered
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


def clauses(selection: Mapping[str, Any], action: str) -> list[str]:
    """The selection's ``$filter`` clauses after the dates: the same at plan time and at
    carry-out, so the membership listing asks for what the plan selected.

    Addresses go out OR'd only without a domain: a domain can't be a ``$filter``, and
    the two are OR'd, so a scan matches both here instead.
    """
    found = []
    addresses = [validate_email(a) for a in selection["from"]]
    if addresses and not selection["from_domain"]:
        terms = [f"from/emailAddress/address eq {_quoted(a)}" for a in addresses]
        found.append(terms[0] if len(terms) == 1 else "(" + " or ".join(terms) + ")")
    if selection["unread"] is not None:
        found.append(f"isRead eq {'false' if selection['unread'] else 'true'}")
    if action == "unflag":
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
    return " and ".join(window + clauses(plan["selection"], plan["action"]))


def matches_sender(row: Mapping[str, Any], selection: Mapping[str, Any]) -> bool:
    """A scan's local sender test: an address named, or one at a domain named (§4.2)."""
    address, _ = sender_of(dict(row))
    if address is None:
        return False
    address = address.lower()
    if address in selection["from"]:
        return True
    return any(address.endswith("@" + domain) for domain in selection["from_domain"])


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
        value = entry.strip().lower()
        if "@" in value:
            try:
                validate_email(value)
            except ValueError:
                raise ValueError(f"sender: {value[:60]!r} is not an address.") from None
            if value not in addresses:
                addresses.append(value)
        else:
            if not is_domain(value):
                raise ValueError(f"sender: {value[:60]!r} is not an address or a domain.")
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


def _shown_name(name: object) -> str:
    """A folder's display name as one plain line: control, format and separator
    characters taken out. The «…» slot cleans it again for ``says``."""
    text = "".join(c for c in str(name or "") if unicodedata.category(c) not in shapes.NOT_PLAIN)
    return folder_path_part(" ".join(text.split()) or "(no name)")


async def _folder(graph: IntentGraph, ref: str, root_id: str) -> dict:
    """A folder's id and its path from the top, ``Inbox/Travel`` ("/" in a name as "//")."""
    select = {"$select": "id,displayName,parentFolderId"}
    row = await graph.get(f"/me/mailFolders/{ref}", select, ids=False)
    folder_id = shapes.check_id(row.get("id"), "folder id")
    names = [_shown_name(row.get("displayName"))]
    parent = row.get("parentFolderId")
    for _ in range(FOLDER_DEPTH_MAX):
        if not isinstance(parent, str) or parent == root_id:
            break
        above = await graph.get(f"/me/mailFolders/{shapes.check_id(parent)}", select, ids=False)
        names.insert(0, _shown_name(above.get("displayName")))
        parent = above.get("parentFolderId")
    else:
        names.insert(0, "…")
    path = shapes.check_plain("/".join(names)[:1_024], "folder path")
    return {"folder_id": folder_id, "folder_path": path}


async def _listing(
    graph: IntentGraph, folder_id: str, selection: Mapping[str, Any], action: str, as_of: str
) -> tuple[list[dict], int | None, bool, int | None]:
    """The matching rows, oldest first, with the total, whether it is exact, and how many
    a scan read."""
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
        rows = [r for r in body.get("value") or [] if isinstance(r, dict)]
        counted = body.get("@odata.count")
        if isinstance(counted, int) and not isinstance(counted, bool) and counted >= len(rows):
            return rows, counted, True, None
        if not body.get("@odata.nextLink"):
            return rows, len(rows), True, None
        return rows, len(rows), False, None
    params["$top"] = SCAN_TOP
    body = await graph.get(path, params)
    matched: list[dict] = []
    scanned = 0
    for page_number in range(SCAN_PAGES):
        page = [r for r in body.get("value") or [] if isinstance(r, dict)]
        scanned += len(page)
        matched += [r for r in page if matches_sender(r, selection)]
        link = body.get("@odata.nextLink")
        if not link:
            return matched, len(matched), True, scanned
        if page_number + 1 < SCAN_PAGES:
            body = await graph.follow(link)
    return matched, len(matched), False, scanned


async def _override_was(graph: IntentGraph, address: str) -> str | None:
    """The sender's Focused Inbox override as it is now, or ``None``: at most 5 pages."""
    body = await graph.get(_OVERRIDES, ids=False)
    for page_number in range(5):
        for row in body.get("value") or []:
            sender = row.get("senderEmailAddress") if isinstance(row, dict) else None
            if isinstance(sender, dict) and str(sender.get("address") or "").lower() == address:
                value = row.get("classifyAs")
                return value if value in ("focused", "other") else None
        link = body.get("@odata.nextLink")
        if not link or page_number == 4:
            return None
        body = await graph.follow(link, ids=False)
    return None


# ── The tool ──────────────────────────────────────────────────────────────


def _preview(plan: Mapping[str, Any]) -> dict:
    """The plan as the envelope shows it: everything but the ids, which ``messages``
    lists by number (§5.9 ``ids_preview``)."""
    return {k: v for k, v in plan.items() if k != "ids"}


def _message_items(rows: list[Mapping[str, Any]]) -> list[dict]:
    items = []
    for n, row in enumerate(sorted(rows, key=_received)[: plans.TIDY_MAX_MESSAGES], 1):
        address, _ = sender_of(dict(row))
        items.append(
            {
                "n": n,
                "from": address.lower() if address else None,
                "received": utc(_received(row)),
                "others_wrote": others_wrote(subject=row.get("subject")),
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
    if from_now_on == "rule" and action not in (*_RULE_VERBS, "delete"):
        raise ValueError(f"A rule can't keep doing {action}. Leave from_now_on out.")
    if from_now_on == "other":
        override_for(selection, None)
    if not signed_in:
        raise AuthRequiredError()
    as_of = utc(moment)

    spent = RequestBudget(budget.CEILINGS[TOOL])
    async with IntentGraph(graph_client.credential, spent) as graph:
        sdk = counted(graph_client.sdk_client, spent, graph.limiter)
        try:
            root = await graph.get(f"/me/mailFolders/{_ROOT}", {"$select": "id"}, ids=False)
            root_id = shapes.check_id(root.get("id"), "root folder id")
            source = await _folder(graph, await resolve_folder_id(sdk, folder), root_id)
            target: dict | None = None
            if action in MOVES:
                ref = _WELL_KNOWN_TARGET.get(action) or await resolve_folder_id(sdk, str(to))
                target = await _folder(graph, ref, root_id)
                if target["folder_id"] == source["folder_id"]:
                    raise ValueError("The messages are already in that folder.")
            elif category is not None:
                target = {"category": category}
            rows, total, exact, scanned = await _listing(
                graph, source["folder_id"], selection, action, as_of
            )
            was = None
            if from_now_on == "other" and rows:
                was = await _override_was(graph, selection["from"][0])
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
        # A stored plan routes `mailbox` in this version: a far-reaching one is blocked.
        offers = [suggestion("carry_out", "outlook_carry_out", {"plan_id": plan_id})]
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
