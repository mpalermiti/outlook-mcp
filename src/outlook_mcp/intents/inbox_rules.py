"""Inbox rules and Focused Inbox overrides as tidy's "from now on" writes them, and as
undo reads a rule back (contracts §12.12, §5.11, §6.2).

A tidy rule is stored in the plan's own terms (``tidy.rule_for``: ``conditions`` with
``from_addresses`` or ``sender_contains``, ``actions`` with one action). This module is
the one place that turns that into Graph's ``messageRule`` and back:

- ``wire``: the rule as one POST writes it. Addresses go in ``fromAddresses``; a domain
  goes in ``senderContains`` as ``@`` + the domain, so ``example.com`` never matches
  ``notexample.com`` (§12.12; ``@example.com.au`` still does, §18). It is enabled, after
  every existing rule (``next_sequence``), and never stops processing, forwards,
  redirects or deletes for good, so it can never be, or mask, a forwarding rule.
- ``view``: a rule Graph holds, in the plan's terms, or ``None`` when it holds anything
  a tidy rule never does (an exception, another condition or action, a value that
  can't be read). Lists compare as sets (order is not meaning), addresses and domains
  casefolded. What only the server sets (``id``, ``sequence``, ``hasError``,
  ``isReadOnly``, ``@odata`` annotations) is never compared: a rule moved in the order
  is still the rule tidy made (§12.12).
- ``same_rule``: an enabled rule with the same conditions and actions, whatever its
  name, which makes writing another ``already_done``.
- ``matches_snapshot``: undo's check that the live rule is still exactly what the
  receipt's ``snapshot`` recorded, switched on, name included.

Overrides are one sender each (``read_override``); Graph refuses a second POST for a
sender who already has one (``inference_overrides.set_inbox_override``), so an existing
override is changed in place and only a new one is posted.
"""

from __future__ import annotations

from collections.abc import Mapping
from typing import TYPE_CHECKING, Any
from urllib.parse import quote

from outlook_mcp.intents import shapes
from outlook_mcp.intents.envelope import is_domain
from outlook_mcp.validation import validate_email

if TYPE_CHECKING:
    from outlook_mcp.intents.transport import IntentGraph

RULES = "/me/mailFolders/inbox/messageRules"
OVERRIDES = "/me/inferenceClassification/overrides"
# §12.8: a rule's carry-out reads at most 10 pages of rules; an override's, 5 of overrides.
RULE_PAGES = 10
OVERRIDE_PAGES = 5

# Graph's names for what a tidy rule may hold, and the plan's (§5.4).
_CONDITIONS = {"fromAddresses": "from_addresses", "senderContains": "sender_contains"}
_ACTIONS = {
    "moveToFolder": "move_to_folder",
    "assignCategories": "assign_categories",
    "markAsRead": "mark_as_read",
    "delete": "delete",
}
# What only the server sets on a rule: never compared, never a person's change.
_SERVER_KEYS = frozenset({"id", "sequence", "hasError", "isReadOnly"})
_COMPARED_KEYS = frozenset({"displayName", "isEnabled", "conditions", "actions", "exceptions"})
# Actions that keep a later rule from seeing a message (`mail_rules._stops_processing`).
_STOPS = ("stopProcessingRules", "permanentDelete")


def _empty(value: object) -> bool:
    """How Graph writes a field nobody set: null, false, an empty list, object or text."""
    return value is None or value is False or value == [] or value == {} or value == ""


def _unannotated(block: Mapping[str, Any]) -> dict:
    return {k: v for k, v in block.items() if not str(k).startswith("@odata.")}


# ── The plan's rule as Graph takes it ─────────────────────────────────────


def wire(rule: Mapping[str, Any], *, sequence: int) -> dict:
    """The POST body that writes ``rule`` (a plan's ``from_now_on.rule``) as the rule
    at ``sequence``. Refuses (``ValueError``) a condition or action tidy never writes,
    and the actions this version leaves unbuilt (``plans.RULE_ACTIONS_NOT_BUILT``):
    the writer checks too, not only the act tool."""
    from outlook_mcp.intents import plans

    found = rule.get("conditions") or {}
    actions_in = rule.get("actions") or {}
    if set(found) - set(_CONDITIONS.values()):
        raise ValueError("a tidy rule matches by sender address or domain only")
    if set(actions_in) & plans.RULE_ACTIONS_NOT_BUILT or set(actions_in) - {
        "move_to_folder",
        "assign_categories",
    }:
        raise ValueError("this version writes rules that move or categorize mail only")
    conditions: dict[str, Any] = {}
    if found.get("from_addresses"):
        conditions["fromAddresses"] = [
            {"emailAddress": {"address": validate_email(a)}} for a in found["from_addresses"]
        ]
    if found.get("sender_contains"):
        conditions["senderContains"] = ["@" + d for d in found["sender_contains"]]
    if len(conditions) != 1:
        # Outlook runs a rule only on mail that meets every condition (§12.12).
        raise ValueError("a tidy rule names addresses or domains, not both and not neither")
    actions: dict[str, Any] = {}
    if "move_to_folder" in actions_in:
        actions["moveToFolder"] = shapes.check_id(actions_in["move_to_folder"])
    if "assign_categories" in actions_in:
        actions["assignCategories"] = list(actions_in["assign_categories"])
    if len(actions) != 1:
        raise ValueError("a tidy rule does one thing")
    actions["stopProcessingRules"] = False
    if isinstance(sequence, bool) or not isinstance(sequence, int) or sequence < 1:
        raise ValueError("a rule's place in the order is a positive number")
    return {
        "displayName": rule["name"],
        "sequence": sequence,
        "isEnabled": True,
        "conditions": conditions,
        "actions": actions,
    }


def next_sequence(rows: list[Mapping[str, Any]]) -> int:
    """After every existing rule: the highest ``sequence`` + 1 (§12.12)."""
    numbers = [
        r["sequence"]
        for r in rows
        if isinstance(r.get("sequence"), int) and not isinstance(r.get("sequence"), bool)
    ]
    return max(numbers, default=0) + 1


# ── A rule Graph holds, in the plan's terms ───────────────────────────────


def _addresses(value: object) -> list[str] | None:
    if not isinstance(value, list):
        return None
    found = []
    for entry in value:
        email = entry.get("emailAddress") if isinstance(entry, Mapping) else None
        address = email.get("address") if isinstance(email, Mapping) else None
        if not isinstance(address, str):
            return None
        try:
            found.append(validate_email(address.strip().lower()))
        except ValueError:
            return None
    return sorted(set(found))


def _domains(value: object) -> list[str] | None:
    """``senderContains`` as tidy writes it: each ``@`` + a domain."""
    if not isinstance(value, list):
        return None
    found = []
    for entry in value:
        if not isinstance(entry, str) or not entry.startswith("@"):
            return None
        domain = entry[1:].strip().lower()
        if not is_domain(domain):
            return None
        found.append(domain)
    return sorted(set(found))


def _conditions(block: object) -> dict | None:
    if block is None:
        return {}
    if not isinstance(block, Mapping):
        return None
    out: dict[str, Any] = {}
    for key, value in _unannotated(block).items():
        if _empty(value):
            continue
        if key == "fromAddresses":
            parsed = _addresses(value)
        elif key == "senderContains":
            parsed = _domains(value)
        else:
            return None
        if parsed is None:
            return None
        if parsed:
            out[_CONDITIONS[key]] = parsed
    return out


def _actions(block: object) -> dict | None:
    if block is None:
        return {}
    if not isinstance(block, Mapping):
        return None
    out: dict[str, Any] = {}
    for key, value in _unannotated(block).items():
        if _empty(value):
            continue
        if key == "moveToFolder" and isinstance(value, str):
            try:
                out["move_to_folder"] = shapes.check_id(value)
            except ValueError:
                return None
        elif key == "assignCategories" and isinstance(value, list):
            if not all(isinstance(c, str) for c in value):
                return None
            out["assign_categories"] = sorted(set(value), key=str.casefold)
        elif key in ("markAsRead", "delete") and value is True:
            out[_ACTIONS[key]] = True
        else:
            # stopProcessingRules, permanentDelete, a forward or a redirect, or anything
            # newer: never something a tidy rule does.
            return None
    return out


def view(row: object) -> dict | None:
    """A rule as Graph holds it, in the plan's terms: ``{name, enabled, conditions,
    actions}``; ``None`` when it holds anything a tidy rule never does."""
    if not isinstance(row, Mapping):
        return None
    for key, value in row.items():
        key = str(key)
        if key.startswith("@odata.") or key in _SERVER_KEYS or key in _COMPARED_KEYS:
            continue
        if not _empty(value):
            return None
    exceptions = row.get("exceptions")
    if exceptions is not None and (
        not isinstance(exceptions, Mapping)
        or any(not _empty(v) for v in _unannotated(exceptions).values())
    ):
        return None
    conditions = _conditions(row.get("conditions"))
    actions = _actions(row.get("actions"))
    if conditions is None or actions is None:
        return None
    name = row.get("displayName")
    return {
        "name": name if isinstance(name, str) else None,
        "enabled": row.get("isEnabled") is not False,
        "conditions": conditions,
        "actions": actions,
    }


def planned(rule: Mapping[str, Any]) -> dict:
    """A plan's rule, or a receipt's snapshot, in the same terms ``view`` gives."""
    conditions = rule.get("conditions") or {}
    actions = dict(rule.get("actions") or {})
    if "assign_categories" in actions:
        actions["assign_categories"] = sorted(set(actions["assign_categories"]), key=str.casefold)
    return {
        "name": rule.get("name"),
        "conditions": {
            key: sorted({v.lower() for v in values}) for key, values in conditions.items() if values
        },
        "actions": {k: v for k, v in actions.items() if not _empty(v)},
    }


def same_rule(row: object, rule: Mapping[str, Any]) -> bool:
    """An enabled rule that does what ``rule`` would, whatever its name (§12.12)."""
    seen = view(row)
    want = planned(rule)
    return (
        seen is not None
        and seen["enabled"]
        and seen["conditions"] == want["conditions"]
        and seen["actions"] == want["actions"]
    )


def snapshot_of(reply: object) -> dict | None:
    """Graph's reply to the POST as a receipt's ``snapshot`` (§12.12): the rule as Graph
    stored it, in the plan's terms. ``None`` when it can't be read that way, or isn't
    named as tidy names its rules."""
    seen = view(reply)
    if seen is None or not shapes.RULE_NAME_RE.fullmatch(seen["name"] or ""):
        return None
    return {"name": seen["name"], "conditions": seen["conditions"], "actions": seen["actions"]}


def matches_snapshot(row: object, snapshot: Mapping[str, Any]) -> bool:
    """Undo's precondition for deleting a rule (§12.12): switched on, and everything but
    its place in the order as the receipt's snapshot recorded it."""
    seen = view(row)
    want = planned(snapshot)
    return (
        seen is not None
        and seen["enabled"]
        and seen["name"] == want["name"]
        and seen["conditions"] == want["conditions"]
        and seen["actions"] == want["actions"]
    )


def _in_order(rows: list[Mapping[str, Any]]) -> list[Mapping[str, Any]]:
    """Rules by ``sequence``, as Outlook runs them; one with none last, as the classic
    listing puts it."""

    def place(row: Mapping[str, Any]) -> int:
        value = row.get("sequence")
        return value if isinstance(value, int) and not isinstance(value, bool) else 10**9

    return sorted(rows, key=place)


def stoppers(rows: list[Mapping[str, Any]]) -> list[int]:
    """The numbers, in run order from 1, of enabled rules that keep the rules after them
    from seeing a message (``stopProcessingRules`` or ``permanentDelete``)."""
    found = []
    for number, row in enumerate(_in_order(rows), 1):
        actions = row.get("actions") if isinstance(row.get("actions"), Mapping) else {}
        if row.get("isEnabled") is not False and any(actions.get(k) for k in _STOPS):
            found.append(number)
    return found


def may_not_run(numbers: list[int]) -> str:
    """``understood.rule_may_not_run`` (§12.12): which earlier rules stop the rest."""
    named = ", ".join(f"Rule {n}" for n in numbers)
    verb, them = ("stops", "it") if len(numbers) == 1 else ("stop", "them")
    return (
        f"{named} in the inbox rules list (in the order they run) {verb} the rules after "
        f"{them}, so the new rule, which runs last, may not see all the mail it matches."
    )


async def list_rules(graph: IntentGraph) -> tuple[list[dict], bool]:
    """The inbox rules, at most ``RULE_PAGES`` pages, and whether the listing reached its
    end. Rule ids are not Outlook item ids, so no reply speaks for the id family."""
    body = await graph.get(RULES, ids=False)
    rows: list[dict] = []
    for page_number in range(RULE_PAGES):
        rows += [r for r in body.get("value") or [] if isinstance(r, dict)]
        link = body.get("@odata.nextLink")
        if not link:
            return rows, True
        if page_number + 1 < RULE_PAGES:
            body = await graph.follow(link, ids=False)
    return rows, False


def rule_path(rule_id: str) -> str:
    return f"{RULES}/{quote(shapes.check_id(rule_id), safe='')}"


# ── Focused Inbox overrides ───────────────────────────────────────────────


def classify_as(row: object) -> str | None:
    """An override's ``classifyAs``, or ``None`` for no override (or one unreadable)."""
    value = row.get("classifyAs") if isinstance(row, Mapping) else None
    return value if value in ("focused", "other") else None


async def read_override(graph: IntentGraph, address: str) -> tuple[dict | None, bool]:
    """The sender's override as it is now (``None`` for none), from at most
    ``OVERRIDE_PAGES`` pages, and whether the listing reached its end."""
    wanted = address.casefold()
    body = await graph.get(OVERRIDES, ids=False)
    for page_number in range(OVERRIDE_PAGES):
        for row in body.get("value") or []:
            sender = row.get("senderEmailAddress") if isinstance(row, dict) else None
            if isinstance(sender, dict) and str(sender.get("address") or "").casefold() == wanted:
                return row, True
        link = body.get("@odata.nextLink")
        if not link:
            return None, True
        if page_number + 1 < OVERRIDE_PAGES:
            body = await graph.follow(link, ids=False)
    return None, False


def override_path(override_id: str) -> str:
    return f"{OVERRIDES}/{quote(shapes.check_id(override_id), safe='')}"
