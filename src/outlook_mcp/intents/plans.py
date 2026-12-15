"""Plans: the common header, routing, needs, blocked plans and the limits (contracts §5).

A plan tool builds a concrete plan, stores it in the server's memory
(``store.py``), and writes nothing. An act tool takes the ``plan_id`` and the
``summary`` the person approved, and carries out exactly the stored plan. The
agent never holds the plan it carries out, and nothing it sends back is trusted.

What this module computes, all of it pure and all of it from the plan's items,
never from a stored conclusion:

- ``says`` (``summarize``): the summary the person approves, from the plan type's
  registered summarizer (``KINDS``), within the rules of ``says.py``;
- ``route``: which act tool may carry the plan out (§5.2). ``far_reaching`` for
  anything that reaches other people or keeps acting after the call;
  ``mailbox`` only for one-time changes to the user's own mailbox. Computed again
  from live state at carry-out time (``check_live_route``), where only a stricter
  route can result, and a stricter one refuses;
- ``needs``: the permission categories the act tools gate on (§9.1);
- whether a plan is blocked (§5.8), for review only and never stored.

The plan types (§5.4) register themselves in ``KINDS``; until one is registered, no
plan of that type can be made or stored. ``route`` and ``needs`` already know every
type's items, so a later step adds a tool, not a rule.

**Contract decisions here.** ``route`` reads what an item does, never its
``role``: an item is an attendee's answer only when its action is an attendee's and
the event's ``is_organizer`` is false; anything else is the organizer's write, which
reaches every attendee. An answer whose ``send_response`` isn't an explicit false
sends (Graph's default). ``EventRef`` and schedule items carry ``own_calendar``
(whether the calendar is the user's, as ``calendar_resolver`` decides), which §5.2
needs and §5.3 lacks; its absence routes ``far_reaching``. tidy's units are its
``ids`` (§5.5 "tidy id indexes"); every other type's are its ``items``. ``skip``
takes item numbers from 1 (amendment P-UI1).
"""

from __future__ import annotations

import secrets
import time
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import TYPE_CHECKING, Any

from outlook_mcp.errors import LEAVE_SETTINGS_TO_THE_USER, PlanRefusedError
from outlook_mcp.intents import receipts, shapes
from outlook_mcp.intents.budget import INTENT_DEADLINE_S
from outlook_mcp.intents.envelope import utc
from outlook_mcp.intents.says import SAYS_MAX_LINES, check_says, check_summary
from outlook_mcp.permissions import (
    CATEGORY_CALENDAR_WRITE,
    CATEGORY_MAIL_RULES,
    CATEGORY_MAIL_SEND,
    CATEGORY_MAIL_TRIAGE,
    VALID_CATEGORIES,
    missing_categories,
)
from outlook_mcp.tools.calendar_read import EVENT_KEY_PROPERTY_ID

if TYPE_CHECKING:
    from outlook_mcp.config import Config

PLAN_TYPES = shapes.PLAN_TYPES
CALENDAR_TYPES = frozenset({"schedule", "change_meeting", "clear_time", "answer_invites"})
# The plan tool for each type, for refusals that say where to make a new plan.
PLAN_TOOLS = {kind: f"outlook_{kind}" for kind in PLAN_TYPES}
MAILBOX, FAR_REACHING = shapes.MAILBOX, shapes.FAR_REACHING
ACT_TOOLS = {MAILBOX: "outlook_carry_out", FAR_REACHING: "outlook_carry_out_far_reaching"}
ROUTE_OF_TOOL = {tool: route for route, tool in ACT_TOOLS.items()}
# The plan types this version carries out, per route (§12.8, decided in 7b step 0; it
# replaces 7a's `BUILT_ACT_TOOLS`). A plan whose type isn't built for its route is shown
# in full, for review, and never stored (§5.8): it "needs a later version". It is
# checked three times, each failing closed: when planning (`blocked_for`), by
# `store.issue`, and by both act tools before any request (`plan_not_built`).
# 7b step 2 added tidy and undo on the far-reaching route, step 3 schedule and
# change_meeting (on both), and step 4 answer_invites and clear_time: every plan type.
_BUILT_TYPES = frozenset(
    {"tidy", "schedule", "undo", "change_meeting", "answer_invites", "clear_time"}
)
BUILT: dict[str, frozenset[str]] = {MAILBOX: _BUILT_TYPES, FAR_REACHING: _BUILT_TYPES}
# A tidy rule's actions that stay unbuilt whatever `BUILT` says of tidy (§12.12): a
# rule that marks new mail read, or deletes it unread, could answer read-receipt
# requests on every message it touches, from then on. They wait for the live check
# run with the owner's Outlook.com read-receipt setting (§14, §18).
RULE_ACTIONS_NOT_BUILT = frozenset({"mark_as_read", "delete"})
_EFFECT = {
    MAILBOX: "changes only your own mailbox, once",
    FAR_REACHING: "reaches other people or keeps acting",
}

# §5.7: a plan is usable for 15 minutes after it is made.
PLAN_TTL = timedelta(seconds=900)
# §5.9 limits.
TIDY_MAX_MESSAGES = 100
CALENDAR_MAX_EVENTS = 20
ATTENDEES_MAX_ADDED = 50
PLAN_MAX_BYTES = 65_536
SKIP_MAX = 100
# `skip` is drawn on the approval prompt, so it must stay on one row (review of #317, S1).
# P-UI1 on Claude Code 2.1.346 at 80x24: "skip: [10, …, 25]" (64 columns) was one row; at
# 72 the list moved onto three rows under "skip:", and 30 numbers took a row each, which
# hid line 1 of an 8-line summary. A longer skip is refused before any request.
SKIP_DRAWN_MAX = 64
SKIP_TOO_LONG = (
    f"skip must fit one row of the approval prompt ({SKIP_DRAWN_MAX} columns, as "
    "[3, 17] is drawn), or it pushes the summary's first line out of view. Leave out fewer "
    "items, or plan fewer."
)
ACT_DEADLINE_S = INTENT_DEADLINE_S
# A blocked plan's preview adds one line ahead of the type's own.
REVIEW_ONLY = "Review only: this plan can't be carried out — "
SKIPPED_REASONS = shapes.SKIPPED_REASONS
# What each role may do, per type (§5.4). A role that disagrees with the event's
# `is_organizer`, or an action outside the role's set, is refused.
_ROLE_ACTIONS = {
    ("change_meeting", "organizer"): frozenset(shapes.ORGANIZER_ACTIONS),
    ("change_meeting", "attendee"): frozenset(shapes.ATTENDEE_ACTIONS),
    ("clear_time", "organizer"): frozenset({"cancel", "delete", "move"}),
    ("clear_time", "attendee"): frozenset({"decline", "tentative"}),
}

# §5.12: the hidden property a created event carries, so a rerun finds it. Same GUID
# as the EventKey property (`calendar_read`).
INTENT_PLAN_PROPERTY_ID = EVENT_KEY_PROPERTY_ID.rsplit(" Name ", 1)[0] + " Name IntentPlan"

# What a meeting change emails, for `needs`' refusal text (§9.1).
_DOING = {
    "update": "change a meeting, which emails its attendees",
    "skip": "change a meeting, which emails its attendees",
    "end_series": "change a meeting, which emails its attendees",
    "move": "change a meeting, which emails its attendees",
    "cancel": "cancel a meeting, which emails every attendee",
    "delete": "cancel a meeting, which emails every attendee",
    "propose_time": "propose a new time to the organizer",
    "accept": "answer the organizer",
    "decline": "answer the organizer",
    "tentative": "answer the organizer",
}
_INVITE = "invite attendees"
_ANSWER = "answer invitations"
_SOMEONE_ELSES = "write to someone else's calendar"
# An item with people to notify that no other rule words (an undo item, say).
_NOTIFY = "email the people this plan names"

_HEADER = (
    "plan_id",
    "says",
    "route",
    "type",
    "made",
    "expires",
    "account",
    "needs",
    "zone",
    "items",
    "skipped",
)


@dataclass(frozen=True)
class PlanKind:
    """What a plan type registers (§5.4): its pure summarizer; its own strict check,
    run after the shared ones (required: every type checks its own shape); and the
    fields it adds to the shared schema, at the top of the plan and in its items.
    A field no schema names is refused (``shapes.check_fields``)."""

    summarize: Callable[[Mapping[str, Any]], list[str]]
    check: Callable[[Mapping[str, Any]], None]
    fields: Mapping[str, shapes.Field] = field(default_factory=dict)
    item_fields: Mapping[str, shapes.Field] = field(default_factory=dict)


# Filled by the plan types as they are built (steps 3 and 4), through `register`.
# A type that isn't here can't be made or stored.
KINDS: dict[str, PlanKind] = {}


def _shadowed(kind: PlanKind) -> list[str]:
    """Shared fields a plan type would redefine. Each shared field has one check, the
    same for every type: a type adds fields, it never loosens one (review R2-3)."""
    return sorted(
        {*(set(kind.fields) & set(shapes.PLAN_FIELDS))}
        | {*(set(kind.item_fields) & set(shapes.ITEM_FIELDS))}
    )


def register(name: str, kind: PlanKind) -> None:
    """Register a plan type once. A type that redefines a shared field is refused."""
    if name not in PLAN_TYPES:
        raise ValueError(f"unknown plan type {name!r}")
    if name in KINDS:
        raise ValueError(f"plan type {name!r} is already registered")
    if shadowed := _shadowed(kind):
        raise ValueError(f"plan type {name!r} redefines the shared field {', '.join(shadowed)}")
    KINDS[name] = kind


# ── Ids and markers ───────────────────────────────────────────────────────


def new_plan_id() -> str:
    """128 random bits, URL-safe: unguessable, and the store's key (§5.1)."""
    return secrets.token_urlsafe(16)


def plan_marker(plan_id: str, index: int) -> str:
    """The ``IntentPlan`` value a created event carries: ``<plan_id>:<i>`` (§5.12)."""
    if not shapes.is_plan_id(plan_id) or isinstance(index, bool) or not 0 <= index < 1000:
        raise ValueError("a marker names a plan id and an item")
    return f"{plan_id}:{index}"


def transaction_id(plan_id: str, index: int) -> str:
    """The ``transactionId`` an event create sends: ``<plan_id>-<i>`` (§5.11, P-T1)."""
    return plan_marker(plan_id, index).replace(":", "-")


# ── Units: what an act tool runs over ─────────────────────────────────────


def units(plan: Mapping[str, Any]) -> list:
    """tidy's message ids, or any other type's items. A tidy that keeps acting has one
    more: its rule or override, last, number N+1 after its N messages (§12.12)."""
    if plan["type"] != "tidy":
        return list(plan["items"])
    lasting = plan.get("from_now_on")
    return [*plan["ids"], *([lasting] if lasting is not None else [])]


def item_count(plan: Mapping[str, Any]) -> int:
    return len(units(plan))


def skippable(plan: Mapping[str, Any]) -> int:
    """How many of a plan's items ``skip`` may name: all of them, but for a tidy that
    keeps acting, whose rule or override the person approved as line 1 with the rest
    (§12.12, decided in 7b step 0): only its messages."""
    return len(plan["ids"]) if plan["type"] == "tidy" else item_count(plan)


def item_ref(plan: Mapping[str, Any], index: int) -> str | None:
    """The id an item acts on, for ``ItemResult.ref``; ``None`` for an event not yet made."""
    unit = units(plan)[index]
    if isinstance(unit, str):
        return unit
    for holder in ("event", "existing"):
        if isinstance(unit.get(holder), Mapping):
            return unit[holder]["id"]
    return unit.get("id")


def parse_skip(skip: object, count: int, *, lasting: bool = False) -> frozenset[int]:
    """``skip``'s item numbers (from 1, as the plan numbers them) as 0-based indexes.

    It only removes items: a number outside the plan, a repeat, a non-integer, more
    than ``SKIP_MAX`` of them, or a list drawn wider than ``SKIP_DRAWN_MAX`` columns
    (one row of the approval prompt) is refused (``ValueError``). ``count`` is what may
    be skipped (``skippable``); with ``lasting``, item ``count + 1`` is the plan's rule
    or override, which is refused with its own reason.
    """
    if skip is None:
        return frozenset()
    if not isinstance(skip, list):
        raise ValueError("skip takes a list of item numbers, like [3, 17]")
    if len(skip) > SKIP_MAX:
        raise ValueError(f"skip takes at most {SKIP_MAX} item numbers")
    seen: set[int] = set()
    for number in skip:
        if isinstance(number, bool) or not isinstance(number, int):
            raise ValueError("skip takes item numbers, like [3, 17]")
        if lasting and number == count + 1:
            raise ValueError(
                f"skip: item {number} is what this plan sets up from now on (a rule or "
                "override), approved with the rest. Make a plan without from_now_on to "
                "leave it out."
            )
        if not 1 <= number <= count:
            total = count + (1 if lasting else 0)
            raise ValueError(f"skip: there is no item {number}; this plan has {total}")
        if number - 1 in seen:
            raise ValueError(f"skip: item {number} is named twice")
        seen.add(number - 1)
    if len("[" + ", ".join(str(n) for n in skip) + "]") > SKIP_DRAWN_MAX:
        raise ValueError(SKIP_TOO_LONG)
    return frozenset(seen)


# ── §5.2 Routing ──────────────────────────────────────────────────────────

# Live facts per item index, read by an act tool before it writes (§5.10 step 4), for
# every item that touches an event: `own_calendar` (the event is on a calendar the
# user owns), `attendees` (addresses) and `is_organizer`. A fact that is missing
# counts against the plan. `None` for an index means the item is gone and nothing
# will be written to it.
LiveFacts = Mapping[int, "Mapping[str, Any] | None"]
_STORED_ONLY = object()
_NOT_READ = object()


def _mapping(value: object) -> Mapping[str, Any]:
    return value if isinstance(value, Mapping) else {}


def _addresses(entries: object) -> list[object]:
    """Addresses from a list of addresses or ``Who``s; anything else stays as it is."""
    if not isinstance(entries, list):
        return [entries] if entries else []
    return [e.get("address") if isinstance(e, Mapping) else e for e in entries]


def is_answer(kind: str, item: Mapping[str, Any]) -> bool:
    """Whether an item is an attendee answering someone else's meeting.

    Decided from what the item does, never from its ``role``: an attendee's action
    (accept, decline, tentative, propose a time) on an event the user doesn't
    organize. Anything else (cancel, update, delete, move, skip, end a series, or any
    action on an event the user organizes) is the organizer's write.
    """
    if kind not in ("change_meeting", "clear_time", "answer_invites"):
        return False
    action = item.get("answer") if kind == "answer_invites" else item.get("action")
    event = _mapping(item.get("event"))
    return action in shapes.ATTENDEE_ACTIONS and event.get("is_organizer") is False


def _event_reasons(answer: bool, own: object, attendees: object, facts: object) -> list[str]:
    """Why a write to one event reaches someone, from stored state and, at carry-out,
    live state. An answer reaches only its organizer (see ``_item_reasons``); any
    other write to an event with attendees reaches every one of them."""
    reasons = []
    if own is not True:
        reasons.append("is not on your own calendar")
    if not answer and (not isinstance(attendees, list) or attendees):
        reasons.append("has attendees")
    if facts is _STORED_ONLY:
        return reasons
    if facts is _NOT_READ or not isinstance(facts, Mapping):
        return [*reasons, "was not read before acting"]
    if facts.get("own_calendar") is not True:
        reasons.append("is not on your own calendar now")
    still_answer = answer and facts.get("is_organizer") is False
    if answer and not still_answer:
        reasons.append("may be organized by you now")
    live_attendees = facts.get("attendees")
    if not still_answer and (not isinstance(live_attendees, list) or live_attendees):
        reasons.append("has attendees now")
    return reasons


def _item_reasons(kind: str, item: Mapping[str, Any], facts: object) -> list[str]:
    """Why one item reaches other people or keeps acting; empty for a mailbox item."""
    reasons = []
    if item.get("notify"):
        reasons.append("emails people")
    if kind == "undo":
        if item.get("op") in shapes.FAR_REVERSALS or item.get("kind") in ("rule", "override"):
            reasons.append("changes what keeps acting on new mail")
        if item.get("kind") == "event":
            stored = _mapping(item.get("live"))
            reasons += _event_reasons(
                False, stored.get("calendar_owner_is_user"), stored.get("attendees"), facts
            )
        return reasons
    if kind == "schedule":
        if item.get("send_response") is True:
            reasons.append("sends a response")
        attendees = _addresses(item.get("attendees") or [])
        attendees += _addresses(_mapping(item.get("existing")).get("attendees") or [])
        return reasons + _event_reasons(False, item.get("own_calendar"), attendees, facts)
    event = _mapping(item.get("event"))
    answer = is_answer(kind, item)
    if answer:
        # Graph sends the response unless told sendResponse: false (M2).
        if item.get("send_response") is not False:
            reasons.append("sends a response")
        if item.get("action") == "propose_time":
            reasons.append("sends a proposal")
    elif item.get("send_response") is True:
        reasons.append("sends a response")
    attendees = _addresses(event.get("attendees") or [])
    attendees += _addresses(item.get("attendees_added") or [])
    return reasons + _event_reasons(answer, event.get("own_calendar"), attendees, facts)


def _touches_events(kind: str, item: Mapping[str, Any]) -> bool:
    return kind in CALENDAR_TYPES or (kind == "undo" and item.get("kind") == "event")


def _reasons(plan: Mapping[str, Any], live: LiveFacts | None) -> list[tuple[int, str, str]]:
    kind = plan.get("type")
    if kind not in PLAN_TYPES:
        raise ValueError("unknown plan type")
    if kind == "tidy":
        if plan.get("from_now_on") is not None:
            return [(-1, "from_now_on", "keeps acting on new mail")]
        return []
    found = []
    for index, item in enumerate(plan["items"]):
        item = _mapping(item)
        facts: object = _STORED_ONLY
        if live is not None and _touches_events(kind, item):
            facts = live.get(index, _NOT_READ)
            if facts is None:
                continue
        ref = item_ref(plan, index) or f"item {index + 1}"
        found += [(index, ref, reason) for reason in _item_reasons(kind, item, facts)]
    return found


def far_reasons(plan: Mapping[str, Any], live: LiveFacts | None = None) -> list[tuple[str, str]]:
    """``(ref, reason)`` for every item that makes ``plan`` far-reaching.

    With ``live``, each event item is judged on its stored state *and* its live
    state: an item whose live state wasn't read fails closed, and a gone item
    (``None``) is skipped, since nothing will be written to it.
    """
    return [(ref, reason) for _, ref, reason in _reasons(plan, live)]


def route(plan: Mapping[str, Any], live: LiveFacts | None = None) -> str:
    """``far_reaching`` if any item reaches other people or keeps acting, else ``mailbox``.

    A pure function of what the items do (and, at carry-out, the live facts). It
    never reads ``role``, ``others_wrote``, ``agent_wrote`` or a stored route, and a
    fact it needs and doesn't find counts as reaching someone.
    """
    return FAR_REACHING if _reasons(plan, live) else MAILBOX


def _tool_route(tool: str) -> str:
    if tool not in ROUTE_OF_TOOL:
        raise ValueError("not an act tool that carries out plans")
    return ROUTE_OF_TOOL[tool]


def check_route(plan: Mapping[str, Any], tool: str) -> str:
    """The route recomputed from the stored items; ``plan_wrong_tool`` if it isn't ``tool``'s."""
    wanted, actual = _tool_route(tool), route(plan)
    if actual != wanted:
        raise PlanRefusedError("plan_wrong_tool", effect=_EFFECT[actual], tool=ACT_TOOLS[actual])
    return actual


def check_live_route(plan: Mapping[str, Any], tool: str, live: LiveFacts) -> None:
    """Refuse (``plan_changed``) when live state makes an item reach more than planned.

    On ``outlook_carry_out``, any item that live state makes far-reaching: someone
    added to a meeting since the plan was made would otherwise get mail the approval
    never showed. On either tool, an undo of an event that now has attendees, or
    isn't on the user's own calendar: undo never notifies anyone (§6.2). Live state
    that became quieter never loosens a route.
    """
    found = _reasons(plan, live)
    if _tool_route(tool) == FAR_REACHING:
        found = [r for r in found if plan["type"] == "undo" and r[0] >= 0]
        found = [r for r in found if _mapping(plan["items"][r[0]]).get("kind") == "event"]
    if found:
        shown = "; ".join(f"{ref} {reason}" for _, ref, reason in found[:10])
        raise PlanRefusedError("plan_changed", changes=shown)


# ── Needs (§5.4, §9.1) ────────────────────────────────────────────────────


def _need(category: str, doing: str | None = None, emails: bool = False) -> dict:
    return {"category": category, "doing": doing, "emails": emails}


def _sends(kind: str, item: Mapping[str, Any]) -> Iterable[tuple[str, bool]]:
    """``(doing, emails)`` for each way one calendar item reaches someone (D5).

    The same facts ``route`` reads: an answer emails its organizer unless
    ``send_response`` is explicitly false; any other write emails the event's
    attendees; and an item with people to ``notify`` emails them, whatever else it
    says (7b step 0: the nit parked by #295's review).
    """
    if kind == "schedule":
        existing = item.get("existing")
        there = _mapping(existing).get("attendees") if existing is not None else []
        if item.get("attendees") or item.get("send_response") is True:
            yield _INVITE, True
        elif there or not isinstance(there, list):
            # A change to a meeting emails the people on it, whatever `notify` says.
            yield _DOING["update"], True
        elif item.get("notify"):
            yield _INVITE, True
        own = item.get("own_calendar")
    else:
        event = _mapping(item.get("event"))
        own = event.get("own_calendar")
        action = item.get("answer") if kind == "answer_invites" else item.get("action")
        if is_answer(kind, item):
            if (
                item.get("send_response") is not False
                or action == "propose_time"
                or item.get("notify")
            ):
                yield (_ANSWER if kind == "answer_invites" else _DOING[action]), True
        elif (
            item.get("notify")
            or item.get("send_response") is True
            or event.get("attendees")
            or item.get("attendees_added")
            or not isinstance(event.get("attendees"), list)
        ):
            yield _DOING.get(action, _DOING["update"]), True
    if own is not True:
        yield _SOMEONE_ELSES, False


def needs(plan: Mapping[str, Any]) -> list[dict]:
    """The categories carrying ``plan`` out needs, computed from its items (§9.1).

    The act tools gate on this value, computed again when they run, never on the
    ``needs`` stored in the plan.
    """
    kind = plan["type"]
    found: list[dict] = []

    def add(need: dict) -> None:
        if need not in found:
            found.append(need)

    if kind == "tidy":
        add(_need(CATEGORY_MAIL_TRIAGE))
        if "rule" in _mapping(plan.get("from_now_on")):
            add(_need(CATEGORY_MAIL_RULES))
    elif kind == "undo":
        for item in plan["items"]:
            add(_need(receipts.reverse_category(item["op"], item["kind"])))
            if item["kind"] == "event":
                stored = _mapping(item.get("live"))
                if stored.get("attendees") or stored.get("calendar_owner_is_user") is not True:
                    add(_need(CATEGORY_MAIL_SEND, _DOING["update"], True))
            if item.get("notify"):
                add(_need(CATEGORY_MAIL_SEND, _NOTIFY, True))
    elif kind in CALENDAR_TYPES:
        add(_need(CATEGORY_CALENDAR_WRITE))
        for item in plan["items"]:
            for doing, emails in _sends(kind, _mapping(item)):
                add(_need(CATEGORY_MAIL_SEND, doing, emails))
    else:
        raise ValueError("unknown plan type")
    return found


def needs_settings(plan: Mapping[str, Any]) -> list[str]:
    """Settings carrying ``plan`` out needs: inbox rules need ``mailbox_settings_write``."""
    rule = plan["type"] == "tidy" and "rule" in _mapping(plan.get("from_now_on"))
    rule = rule or (
        plan["type"] == "undo" and any(i.get("op") == "delete_rule" for i in plan["items"])
    )
    return ["mailbox_settings_write"] if rule else []


# ── Making and checking plans ─────────────────────────────────────────────


def summarize(plan: Mapping[str, Any]) -> list[str]:
    """``says``, from the plan type's registered summarizer, within the line rules."""
    kind = KINDS.get(plan["type"])
    if kind is None:
        raise LookupError(f"plan type {plan['type']!r} is not built yet")
    return check_says(kind.summarize(plan))


def check_summarized(summary: object, plan: Mapping[str, Any]) -> list[str]:
    """``says`` recomputed from the stored plan, refusing a ``summary`` that differs."""
    lines = summarize(plan)
    check_summary(summary, lines)
    return lines


def make_plan(
    kind: str,
    *,
    plan_id: str,
    account: str,
    zone: str,
    made: datetime,
    items: list | None = None,
    skipped: Iterable[Mapping[str, Any]] = (),
    **fields: Any,
) -> dict:
    """A plan with the §5.1 header, its ``route``, ``needs`` and ``says`` computed.

    ``items`` for every type but tidy, whose messages are ``fields["ids"]``. A plan
    tool never sets ``route``, ``needs`` or ``says`` itself.
    """
    if kind not in PLAN_TYPES:
        raise ValueError(f"unknown plan type {kind!r}")
    for computed in ("says", "route", "needs", "blocked", "expires", "type"):
        if computed in fields:
            raise TypeError(f"{computed} is computed, never given")
    plan: dict[str, Any] = {
        "plan_id": plan_id,
        "says": [],
        "route": MAILBOX,
        "type": kind,
        "made": utc(made),
        "expires": utc(made + PLAN_TTL),
        "account": account.strip().casefold(),
        "needs": [],
        "zone": zone,
        "items": [] if kind == "tidy" else list(items or []),
        "skipped": [dict(s) for s in skipped],
        **fields,
    }
    if kind == "tidy":
        del plan["items"]
    plan["route"] = route(plan)
    plan["needs"] = needs(plan)
    plan["says"] = summarize(plan)
    validate_plan(plan)
    return plan


def _check_header(plan: Mapping[str, Any]) -> None:
    if not isinstance(plan, Mapping):
        raise TypeError("a plan is an object")
    kind = plan.get("type")
    if kind not in PLAN_TYPES:
        raise ValueError(f"unknown plan type {kind!r}")
    required = [k for k in _HEADER if not (k == "items" and kind == "tidy")]
    if kind == "tidy":
        required.append("ids")
    missing = [key for key in required if key not in plan]
    if missing:
        raise ValueError(f"plan is missing {', '.join(missing)}")
    if "blocked" in plan:
        raise ValueError("a blocked plan is never stored (§5.8)")
    if not shapes.is_plan_id(plan["plan_id"]):
        raise ValueError("plan_id is not a plan id")
    check_says(plan["says"])
    if plan["route"] not in shapes.ROUTES:
        raise ValueError("route is unknown")
    made = shapes.check_utc(plan["made"], "made")
    if shapes.check_utc(plan["expires"], "expires") != made + PLAN_TTL:
        raise ValueError("expires is not 15 minutes after made")
    account = plan["account"]
    if (
        not isinstance(account, str)
        or not account
        or account != account.strip().casefold()
        or len(account) > 320
        or any(c.isspace() for c in account)
    ):
        raise ValueError("account must be the casefolded sign-in")
    shapes.check_plain(account, "account")
    shapes.check_zone(plan["zone"])
    if not isinstance(plan["needs"], list):
        raise ValueError("needs must be a list")
    for n, need in enumerate(plan["needs"]):
        if not isinstance(need, Mapping) or set(need) != {"category", "doing", "emails"}:
            raise ValueError(f"needs[{n}] must be {{category, doing, emails}}")
        if need["category"] not in VALID_CATEGORIES:
            raise ValueError(f"needs[{n}].category is unknown")
        if need["doing"] is not None:
            shapes.check_plain(need["doing"], f"needs[{n}].doing", 120)
        shapes.check_bool(need["emails"], f"needs[{n}].emails")
    skipped = plan["skipped"]
    if not isinstance(skipped, list) or len(skipped) > 50:
        raise ValueError("skipped must be a list of at most 50")
    for n, entry in enumerate(skipped):
        if not isinstance(entry, Mapping) or set(entry) != {"ref", "reason"}:
            raise ValueError(f"skipped[{n}] must be {{ref, reason}}")
        shapes.check_id(entry["ref"], f"skipped[{n}].ref")
        if entry["reason"] not in SKIPPED_REASONS:
            raise ValueError(f"skipped[{n}].reason is not a known reason")
    the_units = plan["ids"] if kind == "tidy" else plan["items"]
    if not isinstance(the_units, list) or not the_units:
        raise ValueError("a plan acts on at least one item")
    if kind != "tidy" and not all(isinstance(item, Mapping) for item in the_units):
        raise ValueError("items must be objects")
    if kind in ("schedule", "change_meeting") and len(the_units) != 1:
        raise ValueError(f"a {kind} plan has exactly one item")


def _check_consistency(plan: Mapping[str, Any]) -> None:
    """What the items say about themselves must agree (review M1, M2, S2).

    - A meeting item's ``role`` matches the event's ``is_organizer``, and its action
      is one that role can take. (``route`` doesn't read ``role`` at all; this only
      keeps a plan from saying two things.)
    - An answer to someone else's meeting states ``send_response``: Graph sends the
      response unless told not to, so it is never left to a default.
    - An undo of an event is planned only when its live read shows it on the user's
      own calendar with no attendees: anything else would notify someone, and goes
      to ``cannot_undo`` instead (§6.2).
    """
    kind = plan["type"]
    for n, item in enumerate(plan.get("items") or [], 1):
        if kind in ("change_meeting", "clear_time"):
            role = item.get("role")
            organizes = {"organizer": True, "attendee": False}.get(role)
            if (
                organizes is None
                or _mapping(item.get("event")).get("is_organizer") is not organizes
            ):
                raise ValueError(f"item {n}: its role disagrees with who organizes the event")
            if item.get("action") not in _ROLE_ACTIONS.get((kind, role), ()):
                raise ValueError(f"item {n}: its action is not one its role can take")
        if is_answer(kind, item) or kind == "answer_invites":
            if kind == "answer_invites" and _mapping(item.get("event")).get("is_organizer"):
                raise ValueError(f"item {n}: you can't answer a meeting you organize")
            if not isinstance(item.get("send_response"), bool):
                raise ValueError(f"item {n}: an answer must state send_response")
        if kind == "undo" and item.get("kind") == "event":
            stored = _mapping(item.get("live"))
            if stored.get("calendar_owner_is_user") is not True or stored.get("attendees") != []:
                raise ValueError(
                    f"item {n}: an event reversal that could reach anyone is never "
                    "planned; it goes to cannot_undo (§6.2)"
                )


def _too_large(limit: str) -> PlanRefusedError:
    return PlanRefusedError("plan_too_large", limit=limit)


def _check_caps(plan: Mapping[str, Any]) -> None:
    """§5.9: the caps are lowered rather than chunked, so a plan over one is refused."""
    kind = plan["type"]
    if kind == "tidy" and len(plan["ids"]) > TIDY_MAX_MESSAGES:
        raise _too_large(f"{TIDY_MAX_MESSAGES} messages")
    if kind in CALENDAR_TYPES:
        if len(plan["items"]) > CALENDAR_MAX_EVENTS:
            raise _too_large(f"{CALENDAR_MAX_EVENTS} events")
        for item in plan["items"]:
            added = item.get("attendees_added") or []
            if kind == "schedule":
                added = item.get("attendees") or []
            if len(added) > ATTENDEES_MAX_ADDED:
                raise _too_large(f"{ATTENDEES_MAX_ADDED} attendees added to an event")


def canonical(plan: Mapping[str, Any]) -> bytes:
    """The serialization a plan is sized, stored and sealed in."""
    return shapes.canonical(plan)


def validate_plan(plan: Mapping[str, Any]) -> None:
    """Refuse a plan that breaks any rule of §5.1, §1.3 or §5.9.

    The header and its types; the caps; other people's text only under
    ``others_wrote`` and the agent's under ``agent_wrote``; every steering field
    checked by type wherever it appears; ``says``, ``route`` and ``needs`` equal to
    what the items give; the plan type's own check; at most 64 KiB.
    """
    _check_header(plan)
    _check_caps(plan)
    _check_consistency(plan)
    kind = KINDS.get(plan["type"])
    if kind is None:
        raise LookupError(f"plan type {plan['type']!r} is not built yet")
    if shadowed := _shadowed(kind):
        # However the type got into KINDS, it never loosens a shared check (R2-3).
        raise ValueError(f"plan type redefines the shared field {', '.join(shadowed)}")
    items = shapes.Field(
        shapes.PLAN_FIELDS["items"].check, {**shapes.ITEM_FIELDS, **kind.item_fields}
    )
    schema = {**shapes.PLAN_FIELDS, **kind.fields, "items": items}
    shapes.check_fields({k: v for k, v in plan.items() if k != "says"}, schema, path="plan")
    if plan["route"] != route(plan):
        raise ValueError("route is not the route the items give")
    if plan["needs"] != needs(plan):
        raise ValueError("needs are not the needs the items give")
    if plan["says"] != summarize(plan):
        raise ValueError("says is not the summary the items give")
    kind.check(plan)
    if len(canonical(plan)) > PLAN_MAX_BYTES:
        raise _too_large("64 KiB")


# ── §12.8 What this version carries out ───────────────────────────────────


def _unbuilt_rule(plan: Mapping[str, Any]) -> bool:
    """A tidy rule that would mark new mail read or delete it (§12.12)."""
    rule = _mapping(_mapping(plan.get("from_now_on")).get("rule"))
    return bool(set(_mapping(rule.get("actions"))) & RULE_ACTIONS_NOT_BUILT)


def is_built(plan: Mapping[str, Any]) -> bool:
    """Whether this version can carry ``plan`` out: its type has a summarizer here
    (``KINDS``) and is built for the route its items give (``BUILT``), and it is not a
    rule this version leaves unbuilt. Anything that can't be told (an unknown type, an
    item ``route`` can't read) is not built: this fails closed."""
    kind = plan.get("type") if isinstance(plan, Mapping) else None
    if kind not in PLAN_TYPES or kind not in KINDS:
        return False
    try:
        units(plan)
        actual = route(plan)
    except (KeyError, TypeError, ValueError):
        return False
    if kind not in BUILT.get(actual, frozenset()):
        return False
    return not (kind == "tidy" and _unbuilt_rule(plan))


def not_built_what(plan: Mapping[str, Any]) -> str:
    """What this version can't carry out, in server words for ``plan_not_built``: the
    type and its effect, never a value the plan holds."""
    kind = plan.get("type") if isinstance(plan, Mapping) else None
    if kind not in PLAN_TYPES:
        return "a plan of a type it doesn't know"
    if kind == "tidy" and _unbuilt_rule(plan):
        return "a tidy plan whose rule marks mail read or deletes it"
    try:
        effect = _EFFECT[route(plan)]
    except (KeyError, TypeError, ValueError):
        return f"this {kind} plan"
    return f"a {kind} plan that {effect}"


def check_built(plan: Mapping[str, Any]) -> None:
    """Refuse (``plan_not_built``) a plan this version can't carry out (§12.8)."""
    if not is_built(plan):
        raise PlanRefusedError("plan_not_built", what=not_built_what(plan))


# ── §5.8 Blocked plans ────────────────────────────────────────────────────


def blocked_for(config: Config, plan: Mapping[str, Any]) -> dict | None:
    """Why ``plan`` can't be carried out under ``config``, or ``None`` if it can.

    Plan tools never gate (§9.1): this is the non-raising check. A blocked plan
    comes back in full for review, is not stored, and has no ``plan_id``.
    """
    missing = missing_categories(config, needs(plan))
    settings = [s for s in needs_settings(plan) if not getattr(config, s)]
    later = not is_built(plan)
    if not (later or config.read_only or missing or settings):
        return None
    parts = []
    if later:
        parts.append(
            f"This version can't carry out {not_built_what(plan)}: a later version of this "
            "server can."
        )
    if config.read_only:
        parts.append("The server is in read-only mode, so this plan can't be carried out.")
    if missing:
        named = ", ".join(sorted({need["category"] for need in missing}))
        parts.append(f"Carrying it out needs {named}, which allow_categories withholds.")
    if settings:
        parts.append(f"Carrying it out needs the {', '.join(settings)} setting.")
    return {
        "later_version": later,
        "read_only": bool(config.read_only),
        "missing": missing,
        "needs_setting": settings,
        "message": " ".join([*parts, LEAVE_SETTINGS_TO_THE_USER]),
    }


def review_only(plan: Mapping[str, Any], blocked: Mapping[str, Any]) -> dict:
    """The preview of a blocked plan: ``says[0]`` says so, and there is no ``plan_id``."""
    categories = sorted({need["category"] for need in blocked["missing"]})
    if blocked.get("later_version"):
        reason = "needs a later version"
    elif blocked["read_only"]:
        reason = "read-only mode"
    elif len(categories) == 1:
        reason = f"needs {categories[0]}"
    elif categories:
        reason = f"needs {len(categories)} permissions"
    else:
        reason = "needs a setting"
    lines = check_says([REVIEW_ONLY + reason, *plan["says"]], max_lines=SAYS_MAX_LINES + 1)
    return {**plan, "plan_id": None, "says": lines, "blocked": dict(blocked)}


# ── §5.9 The deadline, and the act tools' request ceiling ─────────────────


class ActDeadline:
    """No new batch or action starts once ``ACT_DEADLINE_S`` have passed (§5.10 step 6)."""

    def __init__(self, seconds: float = ACT_DEADLINE_S, clock: Callable[[], float] | None = None):
        self._clock = clock or time.monotonic
        self._ends = self._clock() + seconds

    def may_start(self) -> bool:
        return self._clock() < self._ends

    def left(self) -> float:
        """Seconds until no new batch may start: what a throttled write may wait."""
        return max(0.0, self._ends - self._clock())


# A tidy move reads its target folder again before writing (§5.11, review S1): the
# well-known folders' ids (5, one $batch) and the folder with its parents, up to the
# top (at most 1 + tidy.FOLDER_DEPTH_MAX = 11; review R2-1).
WELL_KNOWN_READS = 5
FOLDER_READS = 11
TIDY_TARGET_READS = WELL_KNOWN_READS + FOLDER_READS
_TIDY_MOVES = frozenset({"archive", "move", "delete"})


# A schedule carry-out reads at most 4 (the plan's marker, the calendar and the default
# calendar; or the event, one occurrence of a series, the view of its calendar and, off the
# default one, the calendar listing) and writes once (7a step 4).
SCHEDULE_ACT_REQUESTS = 6
# A meeting change reads the event (a series' master is the event its plan names) and its
# calendar as schedule does, and writes once: 5, with the same room (§12.9).
CHANGE_MEETING_ACT_REQUESTS = 6


# A plan over many events (§12.10, §12.11) reads each one, and the calendar view that lists
# it, with the rest (each again alone when the batch doesn't confirm the id family: 4), and
# both again just before its own write, then writes it: 7 an event. A series is looked for
# by one of its occurrences, read each time too: 3 more. Measured for 20: 138, and 197 for
# series. A view takes one more request for each 100 events past the first 100 within a day
# of the event, which no ceiling here counts: a call that runs out reports what it did, and
# the next one goes on (``act.OUT_OF_REQUESTS``).
MANY_EVENTS = frozenset({"answer_invites", "clear_time"})
MANY_EVENTS_EACH = 7
MANY_EVENTS_SERIES = 3
MOVE_VIEW_READS = 2  # a move reads the window it moves things to again


# A tidy that keeps acting (§12.8): a rule's first page of the rules listing read before
# any write (review of 9c575ca, B1), its 10 pages before the POST, the POST, and 10 more
# to look for it when the POST's outcome is unknown (S2): 22. An override's 5 pages read
# before any write, its write, and 5 more to look for it: 11.
RULE_ACT_REQUESTS = 22
OVERRIDE_ACT_REQUESTS = 11
# An undo that deletes a rule finds it in the inbox rules listing, read once, at most 10
# pages (`inbox_rules.RULE_PAGES`): Graph answers a GET of a rule that doesn't exist with
# 500, never 404 (live, 2026-12-13). The rule's item keeps its 4, which cover the DELETE.
UNDO_RULE_LISTING_READS = 10


def act_ceiling(plan: Mapping[str, Any]) -> int:
    """Counted Graph requests a carry-out may make (§1.8): tidy 2 + messages + 2, plus
    the target folder's reads for a move, plus a rule's 11 or an override's 6 (§12.8);
    schedule and change_meeting 6; undo 4 per item + 4 (a read, a read again alone if its
    batch reply doesn't confirm the id family, and a write), and 1 more per event (its
    calendar's view is read the same way: 5, measured 101 for 20; the 4 over cover a series'
    occurrence and the calendar listing), and when mail moves, the well-known folders' ids
    and each folder mail goes back to with its parents (review of #299, R1), and when a
    rule is deleted, the inbox rules listing (``UNDO_RULE_LISTING_READS``); a plan over
    many events 7 per event + 4, 3 more per series, and a move's window again; the others 2
    per item + 2.

    A ceiling allows one page for each look at a calendar. On a fuller one a run can reach
    it: what wasn't written is then ``out_of_requests`` (``act``), for the next call."""
    count = item_count(plan)
    if plan["type"] == "tidy":
        reads = TIDY_TARGET_READS if plan.get("action") in _TIDY_MOVES else 0
        lasting = _mapping(plan.get("from_now_on"))
        more = RULE_ACT_REQUESTS if "rule" in lasting else 0
        more += OVERRIDE_ACT_REQUESTS if "override" in lasting else 0
        return 4 + len(plan["ids"]) + reads + more
    if plan["type"] == "schedule":
        return SCHEDULE_ACT_REQUESTS
    if plan["type"] == "change_meeting":
        return CHANGE_MEETING_ACT_REQUESTS
    if plan["type"] == "undo":
        items = [_mapping(item) for item in plan["items"]]
        folders = {item.get("to_folder") for item in items if item.get("op") == "move_back"}
        moves = folders or any(item.get("op") == "draft_to_deleted_items" for item in items)
        reads = WELL_KNOWN_READS + FOLDER_READS * len(folders) if moves else 0
        if any(item.get("op") == "delete_rule" for item in items):
            reads += UNDO_RULE_LISTING_READS
        return 4 + 4 * count + sum(1 for item in items if item.get("kind") == "event") + reads
    if plan["type"] in MANY_EVENTS:
        kinds = [_mapping(_mapping(item).get("event")).get("type") for item in plan["items"]]
        series = MANY_EVENTS_SERIES * kinds.count("seriesMaster")
        moved = MOVE_VIEW_READS if plan.get("how") == "move" else 0
        return 4 + MANY_EVENTS_EACH * count + series + moved
    return 2 + 2 * count
