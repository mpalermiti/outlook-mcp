"""Inbox rules and Focused Inbox overrides as tidy's "from now on" writes them, and as
undo reads a rule back (contracts §12.12, §5.11, §6.2).

A tidy rule is stored in the plan's own terms (``tidy.rule_for``: ``conditions`` with
``from_addresses`` or ``sender_contains``, ``actions`` with one action). This module is
the one place that turns that into Graph's ``messageRule`` and back:

- ``wire``: the rule as one POST writes it. Addresses go in ``fromAddresses``; a domain
  goes in ``senderContains`` as ``@`` + the domain, so ``example.com`` never matches
  ``notexample.com``; but ``senderContains`` is a substring match, so ``@t.co`` also
  matches ``@t.com`` and ``@t.co.evil.net`` (§18; Graph has no "ends with"), and the
  summary says "Senders containing …" (review of 9c575ca, S1). It is enabled, asked to
  go after every existing rule (``next_sequence``; Graph's reply says where it went,
  ``differences``), and never stops processing, forwards, redirects or deletes for good,
  so it can never be, or mask, a forwarding rule.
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

from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import shapes
from outlook_mcp.intents.envelope import is_domain
from outlook_mcp.intents.people import plain_address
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
# Actions known not to stop the rules after them. Any other action with a value counts
# as stopping, as the classic gate counts an action it can't name (review N3).
_NOT_STOPPING = frozenset(
    {
        "moveToFolder",
        "copyToFolder",
        "assignCategories",
        "markAsRead",
        "markImportance",
        "delete",
        "forwardTo",
        "forwardAsAttachmentTo",
        "redirectTo",
    }
)


# Actions that send matching mail to someone else (`mail_rules._FORWARDING_ACTIONS`).
_SENDS_OUT = frozenset({"forwardTo", "forwardAsAttachmentTo", "redirectTo"})


def _empty(value: object) -> bool:
    """How Graph writes a field nobody set: null, false, an empty list, object or text."""
    return value is None or value is False or value == [] or value == {} or value == ""


def _unannotated(block: Mapping[str, Any]) -> dict:
    return {k: v for k, v in block.items() if not str(k).startswith("@odata.")}


def sends_mail_out(rule: Mapping[str, Any]) -> bool:
    """Whether a rule Graph listed may send mail to someone: it forwards or redirects, or
    has an action this version can't name or read, which the classic gate counts as
    sending too (``mail_rules._forwards_offsite``)."""
    actions = rule.get("actions")
    if actions is None:
        return False
    if not isinstance(actions, Mapping):
        return True
    does = {key for key, value in _unannotated(actions).items() if not _empty(value)}
    return bool(does & _SENDS_OUT or does - _NOT_STOPPING - set(_STOPS))


# ── The plan's rule as Graph takes it ─────────────────────────────────────


def wire(rule: Mapping[str, Any], *, sequence: int) -> dict:
    """The POST body that writes ``rule`` (a plan's ``from_now_on.rule``) as the rule
    at ``sequence``. Refuses (``ValueError``) a name the server didn't make, a domain
    that isn't one, an empty category list, a condition or action tidy never writes,
    and the actions this version leaves unbuilt (``plans.RULE_ACTIONS_NOT_BUILT``):
    the writer checks too, not only the act tool (review of 9c575ca, N1)."""
    from outlook_mcp.intents import plans

    if not isinstance(rule.get("name"), str) or not shapes.RULE_NAME_RE.fullmatch(rule["name"]):
        raise ValueError("a tidy rule carries the server's own name")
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
        if not all(isinstance(d, str) and is_domain(d) for d in found["sender_contains"]):
            raise ValueError("a tidy rule's sender_contains holds domains only")
        conditions["senderContains"] = ["@" + d for d in found["sender_contains"]]
    if len(conditions) != 1:
        # Outlook runs a rule only on mail that meets every condition (§12.12).
        raise ValueError("a tidy rule names addresses or domains, not both and not neither")
    actions: dict[str, Any] = {}
    if "move_to_folder" in actions_in:
        actions["moveToFolder"] = shapes.check_id(actions_in["move_to_folder"])
    if "assign_categories" in actions_in:
        names = list(actions_in["assign_categories"] or [])
        if not names or not all(isinstance(c, str) and c.strip() for c in names):
            raise ValueError("a categorize rule names its category")
        actions["assignCategories"] = names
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
        # ASCII and one valid address before lowercasing (review of 07e17c3): a Kelvin
        # sign is never read as "k", so a changed sender is never taken for the same.
        plain = plain_address(address)
        if plain is None:
            return None
        found.append(plain)
    return sorted(set(found))


def _domains(value: object) -> list[str] | None:
    """``senderContains`` as tidy writes it: each ``@`` + a domain."""
    if not isinstance(value, list):
        return None
    found = []
    for entry in value:
        if not isinstance(entry, str) or not entry.startswith("@"):
            return None
        domain = entry[1:].strip()
        if not domain.isascii() or not is_domain(domain.lower()):
            return None
        domain = domain.lower()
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


def as_sent(rule: Mapping[str, Any]) -> dict:
    """A plan's rule as a receipt's ``snapshot`` records it: name, conditions, actions."""
    want = planned(rule)
    return {"name": rule["name"], "conditions": want["conditions"], "actions": want["actions"]}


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


def _stops(actions: Mapping[str, Any]) -> bool:
    """Whether a rule's actions may keep the rules after it from seeing a message: the
    two that do, or any action this build can't name (review of 9c575ca, N3)."""
    for key, value in _unannotated(actions).items():
        if _empty(value):
            continue
        if key in _STOPS or key not in _NOT_STOPPING:
            return True
    return False


def stoppers(rows: list[Mapping[str, Any]]) -> list[int]:
    """The numbers, in run order from 1, of enabled rules that may keep the rules after
    them from seeing a message (``stopProcessingRules``, ``permanentDelete``, or an action
    this build can't name)."""
    found = []
    for number, row in enumerate(_in_order(rows), 1):
        actions = row.get("actions") if isinstance(row.get("actions"), Mapping) else {}
        if row.get("isEnabled") is not False and _stops(actions):
            found.append(number)
    return found


def may_not_run(numbers: list[int]) -> str:
    """``understood.rule_may_not_run`` (§12.12): which earlier rules stop the rest. The
    new rule was asked to go after every rule; where Graph put it is in its reply
    (``placement``), so this says "asked to go after them", never that it runs last."""
    named = ", ".join(f"Rule {n}" for n in numbers)
    verb, them = ("stops", "it") if len(numbers) == 1 else ("stop", "them")
    return (
        f"{named} in the inbox rules list (in the order they run) {verb} the rules after "
        f"{them}, so the new rule, asked to go after them, may not see all the mail it matches."
    )


def differences(reply: object, rule: Mapping[str, Any], *, sequence: int) -> list[str]:
    """What Graph's reply to the POST says it stored that the approved rule didn't: in
    server words, never a value (review of 9c575ca, S3). Empty when it is the rule as
    sent. ``sequence`` is the place it was asked for: after every listed rule."""
    seen = view(reply)
    if seen is None:
        return ["its reply can't be read as the rule approved"]
    want = planned(rule)
    found = []
    if seen["name"] != want["name"]:
        found.append("its name")
    if not seen["enabled"]:
        found.append("it is switched off")
    if seen["conditions"] != want["conditions"]:
        found.append("its senders")
    if seen["actions"] != want["actions"]:
        found.append("what it does")
    placed = reply.get("sequence") if isinstance(reply, Mapping) else None
    if isinstance(placed, int) and not isinstance(placed, bool) and placed < sequence:
        found.append(
            f"its place in the order is {placed} where {sequence} was asked for, so it may "
            "run before rules that were there"
        )
    return found


def stored_unlike(parts: list[str]) -> str:
    """``understood.rule_stored_unlike_approved``: what differs, and what to do."""
    return (
        "Graph's answer shows the rule stored differently from the one approved ("
        + "; ".join(parts)
        + "). Check it in Outlook's inbox rules; outlook_undo deletes it as Graph holds it."
    )


RULES_UNREADABLE = (
    "Graph's answer to the inbox rules listing wasn't a list of rules, each with its id, "
    "so which rules are there can't be told."
)
RULES_UNREADABLE_ACTION = "Try again in a moment. Nothing was done on the strength of this answer."


def unreadable_rules(why: str = RULES_UNREADABLE) -> GraphAPIError:
    """A rules listing Graph answered (HTTP 200) with something that can't be read as one."""
    return GraphAPIError(200, "RulesListingUnreadable", why, action=RULES_UNREADABLE_ACTION)


def listing_rows(body: Mapping[str, Any]) -> list[dict]:
    """One page of the rules listing, read strictly: its ``value`` must be a list of
    objects each with a non-empty string ``id``, and its next link, if any, a non-empty
    string. Anything else raises (``unreadable_rules``): never an empty page on a guess.
    Every read of the listing goes through it (``list_rules``, ``read_first_page``, the
    resolver's rule matches)."""
    value = body.get("value")
    link = body.get("@odata.nextLink")
    if not (
        isinstance(value, list)
        and all(isinstance(r, dict) and isinstance(r.get("id"), str) and r["id"] for r in value)
        and (link is None or (isinstance(link, str) and link))
    ):
        raise unreadable_rules()
    return list(value)


async def list_rules(graph: IntentGraph) -> tuple[list[dict], bool]:
    """The inbox rules, at most ``RULE_PAGES`` pages, and whether the listing reached its
    end. Rule ids are not Outlook item ids, so no reply speaks for the id family.

    Read strictly (review of 0383c90, M1, and its follow-up): a page that isn't a proper
    listing (no ``value`` list, a row that isn't an object or has no string id, an error
    body on a 200) raises ``GraphAPIError`` ``RulesListingUnreadable``, never reading as
    an empty, whole listing. Its callers take a rule's absence to mean something: undo
    that the rule is gone, tidy's writer that it may write one, its look after an unknown
    outcome that the rule wasn't made."""
    body = await graph.get(RULES, ids=False)
    rows: list[dict] = []
    for page_number in range(RULE_PAGES):
        rows += listing_rows(body)
        link = body.get("@odata.nextLink")
        if not link:
            return rows, True
        if page_number + 1 < RULE_PAGES:
            body = await graph.follow(link, ids=False)
    return rows, False


async def read_first_page(graph: IntentGraph) -> list[dict]:
    """The rules listing's first page, read strictly (``listing_rows``): what tidy reads
    before it stores a rule plan and again before a carry-out's first write (review of
    9c575ca, B1). A refusal (a 403 on some personal mailboxes) or a reply that isn't a
    listing raises, so nothing is planned or written on it (review of 3eedbc1, N5)."""
    return listing_rows(await graph.get(RULES, ids=False))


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
    # ASCII only, as a selection is matched (review of 07e17c3): an override for a
    # Kelvin-sign look-alike is never read as this sender's.
    wanted = plain_address(address)
    body = await graph.get(OVERRIDES, ids=False)
    for page_number in range(OVERRIDE_PAGES):
        for row in body.get("value") or []:
            sender = row.get("senderEmailAddress") if isinstance(row, dict) else None
            if (
                wanted is not None
                and isinstance(sender, dict)
                and plain_address(sender.get("address")) == wanted
            ):
                return row, True
        link = body.get("@odata.nextLink")
        if not link:
            return None, True
        if page_number + 1 < OVERRIDE_PAGES:
            body = await graph.follow(link, ids=False)
    return None, False


def override_path(override_id: str) -> str:
    return f"{OVERRIDES}/{quote(shapes.check_id(override_id), safe='')}"
