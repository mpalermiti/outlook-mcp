"""``outlook_undo``: plan reversing what a receipt records (contracts §6.1, §6.2, §5.4 undo).

A plan tool. It takes a receipt an act or private tool returned **in this run of the
server**, reads every item it names, live, and stores a plan of the reversals that
are still safe to make. ``outlook_carry_out`` carries it out (``run_undo``, below). It
writes nothing itself.

**Which receipts.** Only one whose seal verifies under this process's key
(``receipts.validate_receipt``): a changed or forged receipt, or one made before the
server restarted, is refused (``receipt_unverified``), as is one for another sign-in
or a ``$ref``. All of that happens before any request.

**What it reverses** (§6.2), newest first, reversible ones before hard deletes:

- a message moved, or deleted to Deleted Items: moved back;
- read state, categories, a follow-up flag: set back to what they were;
- a draft it made: moved to Deleted Items (never a hard delete, the house rule);
- a task, contact or event it made: **deleted**, which can't be undone itself, so its
  ``says`` line starts "Can't be undone";
- a contact or event it changed: patched back, only the fields §6.2.1 allows.

**What it leaves alone, and says so** (``left_out``, with a line of what to do by hand):

- anything **changed since** the receipt: an etag that moved on, a message filed
  elsewhere, a state someone set again. Reversing it would undo the person's own
  change. The same check runs again at carry-out, and an item that changed in between
  is reported (``failed``, ``changed_since``) and left as it is;
- an item Graph gave no version for (no etag to check): ``no_version``;
- an **event that would email anyone**: one that now has attendees, or sits on someone
  else's calendar, decided from a live read, never from the receipt (``would_notify``).
  At carry-out an event that gained attendees since the plan refuses the whole plan;
- a rule or a Focused Inbox override, which keeps acting (``keeps_acting``); and any kind
  this version doesn't reverse (``not_built``). No 7a tool records either;
- what is gone, or already as it was.

So an undo plan is always ``mailbox``: it reaches no one and leaves nothing acting.

**What the person reads** (``summarize``): what can't be undone first, then what goes
to Deleted Items, then the rest, then one line on what was left out, each within
``PROMPT_WIDTH`` columns. Counts aggregate. A subject, title, name or folder path sits
in its line's «…» slot; nothing else of anyone's text reaches a line.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import TYPE_CHECKING, Any
from urllib.parse import quote

from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import act, budget, plans, private, receipts, shapes, tidy
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.envelope import (
    build_envelope,
    build_next,
    others_wrote,
    section,
    suggestion,
)
from outlook_mcp.intents.says import PROMPT_WIDTH, display_width, slot_line
from outlook_mcp.intents.schedule import (
    CALENDAR_SELECT,
    EVENT_SELECT,
    SHOW_AS,
    attendee_addresses,
    graph_time,
    owns,
    when_of,
)
from outlook_mcp.intents.shapes import Field
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.validation import validate_birthday

if TYPE_CHECKING:
    from outlook_mcp.config import Config
    from outlook_mcp.intents.store import Claim, PlanStore

TOOL = "outlook_undo"
UNDO_MAX = plans.TIDY_MAX_MESSAGES
DELETED_ITEMS = receipts.DELETED_ITEMS
# The reversals this version plans, as (op, kind): what 7a's tools record. The rest of
# §6.2.1 is by hand (`not_built`).
BUILT = frozenset(
    {
        ("move_back", "message"),
        ("restore_read_state", "message"),
        ("restore_categories", "message"),
        ("restore_flag", "message"),
        ("draft_to_deleted_items", "draft"),
        ("delete_task", "task"),
        ("delete_contact", "contact"),
        ("delete_event", "event"),
        ("patch_contact", "contact"),
        ("patch_event", "event"),
    }
)
_MESSAGE_OPS = frozenset(
    {
        "move_back",
        "restore_read_state",
        "restore_categories",
        "restore_flag",
        "draft_to_deleted_items",
    }
)
_HARD = ("delete_event", "delete_contact", "delete_task")
# Reversals whose precondition is the version (etag) the receipt recorded.
_VERSIONED = frozenset(
    {"draft_to_deleted_items", "delete_task", "delete_contact", "delete_event"}
    | {"patch_contact", "patch_event"}
)
_KEEPS_ACTING = frozenset({"rule", "override"})

BY_HAND = {
    "changed_since": (
        "It changed after the receipt was made, so undo leaves it as it is now. Change it "
        "back by hand if that is still wanted."
    ),
    "no_version": (
        "Graph gave no version for it when it was made, so undo can't check it is unchanged. "
        "Delete or change it by hand."
    ),
    "would_notify": (
        "Undoing it would email people: the event now has attendees, or is on someone "
        "else's calendar. Change or cancel it by hand in Outlook."
    ),
    "keeps_acting": (
        "Rules and Focused Inbox overrides are changed by hand in Outlook's settings in "
        "this version."
    ),
    "not_built": "This version can't reverse this kind of change. Reverse it by hand.",
    "gone": "It no longer exists.",
    "already_so": "It is already as it was before.",
    "cannot_undo": "No tool can reverse this. Deal with it by hand.",
}
# The "Left out" line's words, in the order shown.
_LEFT_WORDS = {
    "changed_since": "{n} changed since",
    "no_version": "{n} with no version",
    "would_notify": "{n} that would email people",
    "keeps_acting": "{n} that keep acting",
    "not_built": "{n} not reversible here",
    "gone": "{n} gone",
    "already_so": "{n} already undone",
}


# ── Reading what a receipt names ──────────────────────────────────────────


@dataclass
class Live:
    """One item as read now: its body (``None`` for a 404), and for an event whether
    its calendar is the user's own."""

    body: dict | None
    own: bool | None = None


def _q(value: str) -> str:
    return quote(value, safe="")


_MESSAGE_SELECT = "id,parentFolderId,isRead,categories,flag,isDraft,subject"
# A contact's restorable fields (§6.2.1) as Graph names them; `phones` stands for three.
_CONTACT_GRAPH = {
    "phones": ("mobilePhone", "businessPhones", "homePhones"),
    "birthday": ("birthday",),
}
_PHONES = ("mobilePhone", "businessPhones", "homePhones")


def _contact_select(rev: Mapping[str, Any]) -> str:
    text = (rev.get("set") or {}).get("others_wrote") or {}
    fields = ["id", "displayName"]
    for key in text:
        fields += list(_CONTACT_GRAPH.get(key, (key,)))
    if "categories" in (rev.get("set") or {}):
        fields.append("categories")
    return ",".join(dict.fromkeys(fields))


def _read_request(rev: Mapping[str, Any]) -> tuple[str, dict, bool]:
    """Where an item is read, its query, and whether its reply carries Outlook ids."""
    item_id, kind = rev["id"], rev["kind"]
    if kind in ("message", "draft"):
        return f"/me/messages/{_q(item_id)}", {"$select": _MESSAGE_SELECT}, True
    if kind == "contact":
        return f"/me/contacts/{_q(item_id)}", {"$select": _contact_select(rev)}, True
    if kind == "task":
        return f"/me/todo/lists/{_q(rev['parent'])}/tasks/{_q(item_id)}", {}, False
    select = EVENT_SELECT + (",body" if "body" in _text(rev) else "")
    return f"/me/events/{_q(item_id)}", {"$select": select}, True


def _text(rev: Mapping[str, Any]) -> dict:
    return dict((rev.get("set") or {}).get("others_wrote") or {})


def _body_or_none(reply: dict | GraphAPIError) -> dict | None:
    if isinstance(reply, GraphAPIError):
        if reply.status_code == 404:
            return None
        raise reply
    return reply


async def read_items(graph: IntentGraph, revs: list[Mapping[str, Any]]) -> list[Live]:
    """Read every item, in ``$batch``es: Outlook items (messages, contacts, events) in
    one set, To Do tasks and event calendars in another (their replies carry no
    Outlook ids, so they never speak for the id family). A 404 is ``None``; any other
    failure is raised, so nothing is planned or written on a guess."""
    outlook: list[tuple[int, str, dict]] = []
    plain: list[tuple[int, str, dict]] = []
    events = []
    for n, rev in enumerate(revs):
        path, params, ids = _read_request(rev)
        (outlook if ids else plain).append((n, path, params))
        if rev["kind"] == "event":
            events.append(n)
            plain.append((n, f"{path}/calendar", {"$select": CALENDAR_SELECT}))
    if events:
        plain.append((-1, "/me/calendar", {"$select": "owner"}))
    read: dict[int, dict | None] = {}
    if outlook:
        replies = await graph.get_many([(p, q) for _, p, q in outlook], ids=True)
        for (n, _, _), reply in zip(outlook, replies, strict=True):
            read[n] = _body_or_none(reply)
    calendars: dict[int, dict | None] = {}
    default: dict | None = None
    if plain:
        replies = await graph.get_many([(p, q) for _, p, q in plain], ids=False)
        for (n, path, _), reply in zip(plain, replies, strict=True):
            if n == -1:
                default = _calendar_or_none(reply)
            elif path.endswith("/calendar"):
                calendars[n] = _calendar_or_none(reply)
            else:
                read[n] = _body_or_none(reply)
    found = []
    for n, rev in enumerate(revs):
        live = Live(read.get(n))
        if rev["kind"] == "event" and live.body is not None:
            calendar = calendars.get(n)
            live.own = calendar is not None and owns(calendar, default)
        found.append(live)
    return found


def _calendar_or_none(reply: dict | GraphAPIError) -> dict | None:
    """A calendar as read; a 403 or 404 leaves it unknown, which counts as someone
    else's (``calendar_resolver``'s rule): no write happens on a guess."""
    if isinstance(reply, GraphAPIError):
        if reply.status_code in (403, 404):
            return None
        raise reply
    return reply


# ── Deciding: proceed, or left out and why ────────────────────────────────


def _categories(value: object) -> list[str]:
    names = value if isinstance(value, list) else []
    return sorted(n.casefold() for n in names if isinstance(n, str))


def live_flag(row: Mapping[str, Any]) -> dict:
    """A message's flag as a receipt records it: ``{status, start, due}`` (§6.1)."""
    flag = row.get("flag") if isinstance(row.get("flag"), Mapping) else {}
    status = flag.get("flagStatus")
    return {
        "status": status if status in shapes.FLAG_STATUSES else "notFlagged",
        "start": private.when_from_graph(flag.get("startDateTime")),
        "due": private.when_from_graph(flag.get("dueDateTime")),
    }


def _flag_key(flag: Mapping[str, Any] | None) -> tuple:
    """What a flag means, for comparing: its status and its instants."""
    if not flag:
        return ("notFlagged", None, None)
    return (
        flag.get("status") or "notFlagged",
        (flag.get("start") or {}).get("utc"),
        (flag.get("due") or {}).get("utc"),
    )


def _real(folder: str, known: Mapping[str, str]) -> str:
    """A folder id, with a well-known name (``deleteditems``) read as the folder's id."""
    return known.get(folder.casefold(), folder)


def classify(rev: Mapping[str, Any], live: Live, known: Mapping[str, str]) -> str:
    """One reversal against the item as read now: ``proceed``; ``already_so`` when it is
    already as it was; ``gone``; ``would_notify`` for an event that would email anyone;
    ``changed_since`` when it is neither as the receipt left it nor as it was."""
    body = live.body
    if body is None:
        return "gone"
    op, expect, wanted = rev["op"], rev.get("expect") or {}, rev.get("set") or {}
    if op == "move_back":
        where = body.get("parentFolderId")
        if where == _real(rev["to_folder"], known):
            return "already_so"
        return "proceed" if where == _real(expect["folder"], known) else "changed_since"
    if op == "draft_to_deleted_items":
        if body.get("parentFolderId") == known.get(DELETED_ITEMS):
            return "already_so"
        if body.get("isDraft") is not True or private.etag(body.get("@odata.etag")) != expect.get(
            "etag"
        ):
            return "changed_since"
        return "proceed"
    if op == "restore_read_state":
        now = body.get("isRead")
        if now is wanted["isRead"]:
            return "already_so"
        return "proceed" if now is expect["isRead"] else "changed_since"
    if op == "restore_categories":
        now = _categories(body.get("categories"))
        if now == _categories(wanted["categories"]):
            return "already_so"
        return "proceed" if now == _categories(expect["categories"]) else "changed_since"
    if op == "restore_flag":
        now = _flag_key(live_flag(body))
        if now == _flag_key(wanted["flag"]):
            return "already_so"
        return "proceed" if now == _flag_key(expect["flag"]) else "changed_since"
    if rev["kind"] == "event":
        if live.own is not True or attendee_addresses(body):
            return "would_notify"
    if private.etag(body.get("@odata.etag")) != expect.get("etag"):
        return "changed_since"
    return "proceed"


def _name(rev: Mapping[str, Any], body: Mapping[str, Any]) -> dict:
    """What the person reads to know which item: someone's words, for the «…» slot."""
    if rev["kind"] in ("event", "draft"):
        return others_wrote(subject=body.get("subject"))
    if rev["kind"] == "contact":
        return others_wrote(name=body.get("displayName"))
    if rev["kind"] == "task":
        return others_wrote(title=body.get("title"))
    return {}


def _left_reason(rev: Mapping[str, Any]) -> str | None:
    """Why a reversal is left out before anything is read, or None to read it."""
    if rev["op"] in shapes.FAR_REVERSALS or rev["kind"] in _KEEPS_ACTING:
        return "keeps_acting"
    if (rev["op"], rev["kind"]) not in BUILT or (rev["kind"] == "task" and not rev.get("parent")):
        return "not_built"
    if rev["op"] in _VERSIONED and not (rev.get("expect") or {}).get("etag"):
        return "no_version"
    return None


# ── The plan type (§5.4 undo) ─────────────────────────────────────────────


def _plural(n: int, one: str, many: str | None = None) -> str:
    return f"{n} {one if n == 1 else many or one + 's'}"


def _path(path: str, before: str, after: str = "") -> str:
    return tidy.fit_path(path, before, after, width=PROMPT_WIDTH)


def _move_lines(items: list[Mapping[str, Any]]) -> list[str]:
    """One line per folder messages go back to, at most two; then a count."""
    by_folder: dict[tuple[str, bool], list] = {}
    for item in items:
        out_of_bin = item["from_folder"] == DELETED_ITEMS
        by_folder.setdefault((item["folder_path"], out_of_bin), []).append(item)
    if len(by_folder) > 2:
        return [f"Move {_plural(len(items), 'message')} back to {len(by_folder)} folders"]
    lines = []
    for (path, out_of_bin), group in by_folder.items():
        messages = _plural(len(group), "message")
        before = (
            f"Restore {messages} from Deleted Items to "
            if out_of_bin
            else f"Move {messages} back to "
        )
        lines.append(slot_line(before, _path(path, before), width=PROMPT_WIDTH))
    return lines


def _one_or_many(
    group: list[Mapping[str, Any]], one: str, many: str, key: str, after: str = ""
) -> str:
    """``one«name»after`` for a single item, else the count line ``many``."""
    if len(group) == 1:
        name = group[0].get("others_wrote", {}).get(key)
        return slot_line(one, name, after, width=PROMPT_WIDTH)
    return many.format(n=len(group))


def _effect_lines(items: list[Mapping[str, Any]]) -> list[str]:
    by_op: dict[str, list] = {}
    for item in items:
        by_op.setdefault(item["op"], []).append(item)
    lines: list[str] = []
    cant = "Can't be undone: delete "
    if group := by_op.get("delete_event"):
        lines.append(
            _one_or_many(group, f"{cant}your event ", f"{cant}{{n}} events you added", "subject")
        )
    if group := by_op.get("delete_contact"):
        lines.append(
            _one_or_many(group, f"{cant}the contact ", f"{cant}{{n}} contacts you added", "name")
        )
    if group := by_op.get("delete_task"):
        lines.append(
            _one_or_many(group, f"{cant}the task ", f"{cant}{{n}} tasks you added", "title")
        )
    if group := by_op.get("draft_to_deleted_items"):
        if len(group) == 1:
            lines.append(
                slot_line(
                    "Move the draft ",
                    group[0].get("others_wrote", {}).get("subject"),
                    " to Deleted Items",
                    width=PROMPT_WIDTH,
                )
            )
        else:
            lines.append(f"Move {len(group)} drafts to Deleted Items")
    if group := by_op.get("move_back"):
        lines += _move_lines(group)
    if group := by_op.get("restore_read_state"):
        for read, word in ((False, "unread"), (True, "read")):
            n = sum(1 for item in group if item["set"]["isRead"] is read)
            if n:
                lines.append(f"Mark {_plural(n, 'message')} {word} again")
    if group := by_op.get("restore_categories"):
        lines.append(f"Put back the categories on {_plural(len(group), 'message')}")
    if group := by_op.get("restore_flag"):
        flags = "flag" if len(group) == 1 else "flags"
        lines.append(f"Put back the follow-up {flags} on {_plural(len(group), 'message')}")
    if group := by_op.get("patch_contact"):
        many = "Put back {n} contacts as they were"
        lines.append(_one_or_many(group, "Put back the contact ", many, "name", " as it was"))
    if group := by_op.get("patch_event"):
        many = "Put back {n} events as they were"
        lines.append(_one_or_many(group, "Put back your event ", many, "subject", " as it was"))
    return lines


def _left_lines(counts: Mapping[str, int]) -> list[str]:
    parts = [_LEFT_WORDS[r].format(n=counts[r]) for r in _LEFT_WORDS if counts.get(r)]
    lines: list[str] = []
    for opening in ("Left out: ", "Also left out: ", "And left out: "):
        line, rest = "", []
        for part in parts:
            trial = f"{line}, {part}" if line else f"{opening}{part}"
            if display_width(trial) <= PROMPT_WIDTH:
                line = trial
            else:
                rest.append(part)
        if line:
            lines.append(line)
        parts = rest
        if not parts:
            break
    return lines


TOO_MANY_KINDS = (
    "This receipt holds more kinds of change than one approval can show, so undo can't plan "
    "it: a summary never hides what it does. Reverse its changes by hand."
)


def summarize(plan: Mapping[str, Any]) -> list[str]:
    """``says`` for an undo plan: what can't be undone first, then what goes to Deleted
    Items, then the rest, then what was left out. At most 10 lines of ``PROMPT_WIDTH``.

    Every effect has its line: a plan whose lines would pass 10 is refused, never cut
    (P-UI1, 7a step 4: a line like "And 4 more kinds of change" left the approver unable
    to say what they were approving). No 7a tool's receipt comes near it.
    """
    lines = [*_effect_lines(plan["items"]), *_left_lines(plan["not_undone"])]
    if len(lines) > plans.SAYS_MAX_LINES:
        raise ValueError(TOO_MANY_KINDS)
    return lines


_ITEM_KEYS = frozenset({"op", "kind", "id", "parent", "set", "expect", "live", "others_wrote"})
_MOVE_KEYS = frozenset({"from_folder", "to_folder", "folder_path"})


def _check_counts(value: object, where: str) -> None:
    if not isinstance(value, Mapping):
        raise ValueError(f"{where}: must be an object")
    for reason, count in value.items():
        if reason not in _LEFT_WORDS:
            raise ValueError(f"{where}: {reason!r} is not a reason undo leaves something out")
        if isinstance(count, bool) or not isinstance(count, int) or not 1 <= count <= 1000:
            raise ValueError(f"{where}.{reason}: must be a count")


def check(plan: Mapping[str, Any]) -> None:
    """The undo type's own strict check: what each reversal holds agrees with its op,
    hard deletes come last, and what was left out adds up."""
    items = plan["items"]
    if len(items) > UNDO_MAX:
        raise ValueError(f"an undo plan reverses at most {UNDO_MAX} changes")
    hard_seen = False
    for n, item in enumerate(items, 1):
        op, kind = item.get("op"), item.get("kind")
        if (op, kind) not in BUILT:
            raise ValueError(f"item {n}: this version doesn't plan {op!r} of a {kind!r}")
        allowed = _ITEM_KEYS | (_MOVE_KEYS if op == "move_back" else set())
        if set(item) - allowed or not {"op", "kind", "id", "set", "expect", "live"} <= set(item):
            raise ValueError(f"item {n}: holds fields its op doesn't")
        expect, wanted = item["expect"], item["set"]
        if op == "move_back":
            if not _MOVE_KEYS <= set(item) or expect != {"folder": item["from_folder"]}:
                raise ValueError(f"item {n}: a move back starts where the receipt left it")
            shapes.check_plain(item["folder_path"], f"item {n}.folder_path")
        if op in _VERSIONED and not expect.get("etag"):
            raise ValueError(f"item {n}: a {op} needs the version it expects")
        if op == "draft_to_deleted_items" and expect.get("is_draft") is not True:
            raise ValueError(f"item {n}: only a draft goes to Deleted Items")
        if op.startswith("restore_"):
            field = {"restore_read_state": "isRead", "restore_categories": "categories"}.get(
                op, "flag"
            )
            if set(wanted) != {field} or set(expect) != {field}:
                raise ValueError(f"item {n}: a {op} sets and expects {field} only")
        if op.startswith("patch_"):
            receipts._check_was(kind, wanted, f"item {n}.set")
        hard = op in _HARD
        if hard_seen and not hard:
            raise ValueError("hard deletes come after every reversible change")
        hard_seen = hard_seen or hard
    counts = plan["not_undone"]
    _check_counts(counts, "not_undone")
    for reason in {s["reason"] for s in plan["skipped"]}:
        listed = sum(1 for s in plan["skipped"] if s["reason"] == reason)
        if reason not in counts or listed > counts[reason]:
            raise ValueError("skipped is a part of not_undone")
    if sum(counts.values()) < len(plan["skipped"]):
        raise ValueError("skipped is a part of not_undone")
    summarize(plan)


FIELDS = {"not_undone": Field(_check_counts)}
ITEM_FIELDS = {"folder_path": Field(shapes.plain_text())}
plans.register(
    "undo", plans.PlanKind(summarize=summarize, check=check, fields=FIELDS, item_fields=ITEM_FIELDS)
)


# ── The plan tool ─────────────────────────────────────────────────────────


def _left_item(rev: Mapping[str, Any], reason: str, body: Mapping[str, Any] | None = None) -> dict:
    return {
        "ref": rev["id"],
        "op": rev["op"],
        "kind": rev["kind"],
        "reason": reason,
        "by_hand": BY_HAND[reason],
        "others_wrote": _name(rev, body or {}),
    }


def _planned(rev: dict, live: Live, paths: Mapping[str, str]) -> dict:
    item = dict(rev)
    body = live.body or {}
    name = _name(rev, body)
    if name:
        item["others_wrote"] = name
    if rev["kind"] == "event":
        item["live"] = {
            "etag": private.etag(body.get("@odata.etag")),
            "is_organizer": body.get("isOrganizer") is True,
            "calendar_owner_is_user": True,
            "attendees": [],
        }
    if rev["op"] == "move_back":
        item["folder_path"] = paths[rev["to_folder"]]
    return item


async def plan_undo(
    graph_client: Any,
    *,
    receipt: object,
    config: Config,
    signed_in: str | None = None,
    loaded_tools: frozenset[str] = frozenset(),
    now: datetime | None = None,
    plan_store: PlanStore | None = None,
) -> dict:
    """Plan reversing ``receipt`` (§6.2) and answer with the plan and its ``plan_id``.

    The receipt is verified before any request. Nothing is written: the plan is stored,
    unless it is blocked (§5.8) or nothing is left to reverse.
    """
    from outlook_mcp.intents.store import STORE

    plan_store = plan_store if plan_store is not None else STORE
    moment = (now or datetime.now(timezone.utc)).replace(microsecond=0)
    account = private.require_account(signed_in)
    verified = receipts.validate_receipt(receipt, account=account)
    data = verified.data
    reversals = receipts.reverse_ops(verified)
    if len(reversals) > UNDO_MAX:
        raise ValueError(
            f"This receipt lists {len(reversals)} changes; undo reverses at most {UNDO_MAX} "
            "at once."
        )
    left: list[dict] = []
    todo: list[dict] = []
    for rev in reversals:
        reason = _left_reason(rev)
        if reason is None:
            todo.append(rev)
        else:
            left.append(_left_item(rev, reason))

    limit = min(budget.CEILINGS[TOOL], 40 + 2 * len(todo))
    spent = RequestBudget(limit)
    async with IntentGraph(graph_client.credential, spent) as graph:
        try:
            moves = [r for r in todo if r["op"] in ("move_back", "draft_to_deleted_items")]
            known = await tidy.well_known_ids(graph) if moves else {}
            reads = await read_items(graph, todo) if todo else []
            proceed = []
            for rev, live in zip(todo, reads, strict=True):
                verdict = classify(rev, live, known)
                if verdict == "proceed":
                    proceed.append((rev, live))
                else:
                    left.append(_left_item(rev, verdict, live.body))
            paths: dict[str, str] = {}
            for folder in dict.fromkeys(
                r["to_folder"] for r, _ in proceed if r["op"] == "move_back"
            ):
                where = await tidy.read_folder(graph, _real(folder, known), known)
                paths[folder] = where["folder_path"]
        except BudgetExhausted:
            raise ValueError(
                f"Planning used up this call's {spent.limit} requests reading what the receipt "
                "names."
            ) from None
    planned = [_planned(rev, live, paths) for rev, live in proceed]
    # Reversible changes first, hard deletes last (§5.10 step 5); newest first within each.
    planned.sort(key=lambda item: item["op"] in _HARD)
    counts: dict[str, int] = {}
    for entry in left:
        counts[entry["reason"]] = counts.get(entry["reason"], 0) + 1
    by_hand = list(left) + [
        {
            "ref": entry["ref"],
            "op": None,
            "kind": None,
            "reason": "cannot_undo",
            "by_hand": f"{BY_HAND['cannot_undo']} ({entry['what']})",
            "others_wrote": {},
        }
        for entry in data["cannot_undo"]
    ]
    understood = {
        "receipt": {"from_tool": data["from_tool"], "run": data["run"], "made": data["made"]},
        "changes": len(reversals),
        "left_out": counts,
    }
    sections = [section("left_out", by_hand, cap=UNDO_MAX)]
    if not planned:
        env = build_envelope(
            tool=TOOL,
            outcome="nothing_to_do",
            as_of=moment,
            understood=understood,
            sections=sections,
            failed_sections=[],
            graph_requests=spent.spent,
            next=[],
        )
        return {**env, "plan": None, "plan_id": None}

    plan_id = plans.new_plan_id()
    plan = plans.make_plan(
        "undo",
        plan_id=plan_id,
        account=account,
        zone=private.write_zone(config.timezone),
        made=moment,
        items=planned,
        skipped=[{"ref": e["ref"], "reason": e["reason"]} for e in left][:50],
        receipt=understood["receipt"],
        not_undone=counts,
    )
    blocked = plans.blocked_for(config, plan)
    if blocked is not None:
        preview = plans.review_only(plan, blocked)
        stored_id, outcome, offers = None, "blocked", []
    else:
        preview = plan_store.issue(plan)
        stored_id, outcome = plan_id, "planned"
        offers = [suggestion("carry_out", "outlook_carry_out", {"plan_id": plan_id})]
    numbered = [
        {"n": n, "op": item["op"], "ref": item["id"], "others_wrote": item.get("others_wrote", {})}
        for n, item in enumerate(planned, 1)
    ]
    env = build_envelope(
        tool=TOOL,
        outcome=outcome,
        as_of=moment,
        understood=understood,
        sections=[section("reversals", numbered, cap=UNDO_MAX), *sections],
        failed_sections=[],
        graph_requests=spent.spent,
        next=build_next(offers, loaded_tools),
    )
    return {**env, "plan": preview, "plan_id": stored_id}


# ── Carrying it out ───────────────────────────────────────────────────────


def flag_body(flag: Mapping[str, Any] | None) -> dict:
    """A flag (§6.1) as Graph takes it back."""
    if not flag or flag["status"] == "notFlagged":
        return {"flagStatus": "notFlagged"}
    body: dict[str, Any] = {"flagStatus": flag["status"]}
    if flag.get("start") and flag.get("due"):
        body["startDateTime"] = graph_time(flag["start"])
        body["dueDateTime"] = graph_time(flag["due"])
    return body


def _message_write(item: Mapping[str, Any], live: Mapping[str, Any]) -> act.Write:
    """A message reversal as a ``$batch`` write, with its redo op (§6.2: "the undo run's
    own receipt allows a redo")."""
    op, item_id = item["op"], item["id"]
    url = f"/me/messages/{_q(item_id)}"
    here = live.get("parentFolderId")
    if op in ("move_back", "draft_to_deleted_items"):
        target = item["to_folder"] if op == "move_back" else DELETED_ITEMS

        def after(reply: Mapping[str, Any]) -> dict | None:
            moved = (
                (reply.get("body") or {}).get("id")
                if isinstance(reply.get("body"), Mapping)
                else None
            )
            try:
                if op == "draft_to_deleted_items":
                    return receipts.deleted(moved, here)
                return receipts.moved(moved, here, item["to_folder"])
            except (TypeError, ValueError):
                return None

        request = {"method": "POST", "url": url + "/move", "body": {"destinationId": target}}
        return act.Write(item["index"], request, None, after)
    wanted = item["set"]
    if op == "restore_read_state":
        body = {"isRead": wanted["isRead"]}
        redo = receipts.read_state(item_id, was=bool(live.get("isRead")), now=wanted["isRead"])
    elif op == "restore_categories":
        now = [c for c in live.get("categories") or [] if isinstance(c, str)]
        body = {"categories": list(wanted["categories"])}
        redo = receipts.categories("message", item_id, was=now, now=list(wanted["categories"]))
    else:
        restored = wanted["flag"] or {"status": "notFlagged", "start": None, "due": None}
        body = {"flag": flag_body(wanted["flag"])}
        redo = receipts.flag(item_id, was=live_flag(live), now=restored)
    return act.Write(item["index"], {"method": "PATCH", "url": url, "body": body}, redo)


def _contact_patch(wanted: Mapping[str, Any]) -> dict:
    body: dict[str, Any] = {}
    for key, value in (wanted.get("others_wrote") or {}).items():
        if key == "phones":
            body.update({k: v for k, v in (value or {}).items() if k in _PHONES})
        elif key == "birthday":
            body["birthday"] = (
                validate_birthday(value).strftime("%Y-%m-%dT%H:%M:%SZ") if value else None
            )
        else:
            body[key] = value
    if "categories" in wanted:
        body["categories"] = list(wanted["categories"])
    return body


def _contact_was(wanted: Mapping[str, Any], live: Mapping[str, Any]) -> dict:
    """The contact's fields undo is about to write, as they are now (the redo's ``was``)."""
    text: dict[str, Any] = {}
    for key, value in (wanted.get("others_wrote") or {}).items():
        if key == "phones":
            text["phones"] = {k: live.get(k) for k in (value or {})}
        elif key == "birthday":
            stored = live.get("birthday")
            text["birthday"] = stored[:10] if isinstance(stored, str) else None
        else:
            text[key] = live.get(key)
    was: dict[str, Any] = {"others_wrote": text}
    if "categories" in wanted:
        was["categories"] = [c for c in live.get("categories") or [] if isinstance(c, str)]
    return was


def _event_patch(wanted: Mapping[str, Any]) -> dict:
    body: dict[str, Any] = {}
    for key in ("start", "end"):
        if wanted.get(key):
            body[key] = graph_time(wanted[key])
    if wanted.get("showAs") not in (None, "unknown"):
        body["showAs"] = wanted["showAs"]
    if "categories" in wanted:
        body["categories"] = list(wanted["categories"])
    text = wanted.get("others_wrote") or {}
    if "subject" in text:
        body["subject"] = text["subject"] or ""
    if "location" in text:
        body["location"] = {"displayName": text["location"] or ""}
    if "body" in text:
        body["body"] = {"contentType": "text", "content": text["body"] or ""}
    return body


def _event_was(wanted: Mapping[str, Any], live: Mapping[str, Any]) -> dict:
    was: dict[str, Any] = {}
    if "start" in wanted:
        was["start"] = when_of(live.get("start"), live.get("originalStartTimeZone"))
    if "end" in wanted:
        was["end"] = when_of(live.get("end"), live.get("originalEndTimeZone"))
    if "showAs" in wanted:
        show = live.get("showAs")
        was["showAs"] = show if show in (*SHOW_AS, "unknown") else "unknown"
    if "categories" in wanted:
        was["categories"] = [c for c in live.get("categories") or [] if isinstance(c, str)]
    text = {}
    for key in wanted.get("others_wrote") or {}:
        if key == "location":
            text[key] = ((live.get("location") or {}).get("displayName")) or ""
        elif key == "body":
            text[key] = ((live.get("body") or {}).get("content")) or ""
        else:
            text[key] = live.get(key) or ""
    if text:
        was["others_wrote"] = text
    return was


async def _write_single(
    graph: IntentGraph, claim: Claim, item: Mapping[str, Any], live: Mapping[str, Any]
) -> tuple[dict, bool]:
    """A contact, event or task reversal, one request, ``If-Match`` on what Graph versions."""
    index, op, item_id = item["index"], item["op"], item["id"]
    etag = private.etag(live.get("@odata.etag"))
    if op == "delete_task":
        path = f"/me/todo/lists/{_q(item['parent'])}/tasks/{_q(item_id)}"
        # To Do's If-Match is unproven (P-B4): the read just made is the precondition.
        call = lambda: graph.delete(path)  # noqa: E731
        return await act.send_one(claim, index, call, after=lambda reply: [], records=False)
    kind_path = "/me/contacts/" if item["kind"] == "contact" else "/me/events/"
    path = kind_path + _q(item_id)
    if op in ("delete_contact", "delete_event"):
        call = lambda: graph.delete(path, if_match=etag)  # noqa: E731
        return await act.send_one(claim, index, call, after=lambda reply: [], records=False)
    wanted = item["set"]
    if op == "patch_contact":
        body, was = _contact_patch(wanted), _contact_was(wanted, live)
    else:
        body, was = _event_patch(wanted), _event_was(wanted, live)
    try:
        before = receipts.updated(item["kind"], item_id, was=was, etag_after=etag)
    except (TypeError, ValueError):
        return act.item_result_for(claim, index, "failed", "unrecordable"), False

    def after(reply: Mapping[str, Any]) -> list[dict]:
        new = private.etag(reply.get("@odata.etag"))
        return [{**before, "etag_after": new}] if new else []

    call = lambda: graph.write("PATCH", path, body, if_match=etag)  # noqa: E731
    return await act.send_one(claim, index, call, after=after)


async def run_undo(graph: IntentGraph, claim: Claim, deadline: plans.ActDeadline) -> list[dict]:
    """Carry out an undo plan: read every item again, refuse the plan if an event would
    now email anyone, leave out what changed since, then write: messages in ``$batch``es,
    the rest one at a time, hard deletes last. One ``ItemResult`` per item."""
    items = claim.plan["items"]
    results: dict[int, dict] = {}

    def result(index: int, status: str, code: str | None = None, message: str | None = None):
        results[index] = act.item_result_for(claim, index, status, code, message)

    for index, earlier in claim.earlier().items():
        result(index, earlier)
    for index in claim.skip:
        if index not in results:
            result(index, "skipped_by_request")
    todo = claim.todo()
    if todo:
        revs = [{**items[i], "index": i} for i in todo]
        known: dict[str, str] = {}
        if any(r["op"] in ("move_back", "draft_to_deleted_items") for r in revs):
            body = await graph.get(f"/me/mailFolders/{DELETED_ITEMS}", {"$select": "id"}, ids=False)
            known[DELETED_ITEMS] = body.get("id")
        reads = await read_items(graph, revs)
        facts: dict[int, Any] = {}
        verdicts = {}
        for rev, live in zip(revs, reads, strict=True):
            if rev["kind"] == "event":
                facts[rev["index"]] = (
                    None
                    if live.body is None
                    else {
                        "own_calendar": live.own,
                        "attendees": attendee_addresses(live.body),
                        "is_organizer": live.body.get("isOrganizer"),
                    }
                )
            verdicts[rev["index"]] = classify(rev, live, known)
        # An event that would now email anyone refuses the whole plan, before any write.
        claim.check_live_route(facts)
        batch: list[act.Write] = []
        single: list[tuple[dict, dict]] = []
        for rev, live in zip(revs, reads, strict=True):
            verdict = verdicts[rev["index"]]
            if verdict == "gone":
                result(rev["index"], "gone", "not_found")
            elif verdict == "already_so":
                result(rev["index"], "already_so")
            elif verdict != "proceed":
                # Changed since the plan: reported, and left as the person has it now.
                result(rev["index"], "failed", verdict)
            elif rev["op"] in _MESSAGE_OPS:
                try:
                    batch.append(_message_write(rev, live.body or {}))
                except (TypeError, ValueError):
                    result(rev["index"], "failed", "unrecordable")
            else:
                single.append((rev, live.body or {}))
        stopped = await act.send_batches(graph, claim, deadline, batch, result)
        for rev, live in single:
            if stopped or not deadline.may_start():
                result(rev["index"], "not_attempted", "stopped" if stopped else "deadline")
                continue
            done, stop = await _write_single(graph, claim, rev, live)
            results[rev["index"]] = done
            stopped = stopped or stop
    return [results[index] for index in range(len(items))]


act.register_runner("undo", run_undo)
