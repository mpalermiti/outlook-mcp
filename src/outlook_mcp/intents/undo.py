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
  is reported (``failed``, ``changed_since``) and left as it is. For an event change
  alone, a moved etag on its own is not a change (live fix of #299): Outlook.com saves an
  event again by itself shortly after its note changes, so one whose etag moved while
  everything undo compares (``schedule.CONTENT_FIELDS``) is as the change left it
  (``only_resaved``) is still reversed;
- an item Graph gave no version for (no etag to check): ``no_version``;
- an **event that would email anyone**: one that now has attendees, or sits on someone
  else's calendar, decided from a live read, never from the receipt (``would_notify``).
  At carry-out an event that gained attendees since the plan refuses the whole plan;
- a Focused Inbox override, which keeps acting (``keeps_acting``; its receipt keeps
  ``was`` for a later version, §12.12); and any kind this version doesn't reverse
  (``not_built``);
- what is gone, or already as it was;
- after the review of #299, two of tidy's rules (``guard``):
  - **where mail goes back to** is read as tidy reads a target (``tidy.read_folder``: the
    folder ids walked to the top, Deleted Items and Junk Email known by id). A folder
    that is gone (``folder_gone``), now inside Deleted Items or Junk Email
    (``folder_in_bin``), Outbox, or whose place can't be told (``folder_unusable``) gets
    no mail. At carry-out it is read again, and a move whose folder is no longer as the
    plan read it is reported (``failed``, ``folder_changed``) and not made;
  - **read receipts** (tidy reviews S5, R2-3, R2-4): undo never marks read, and never
    moves into Junk Email or Deleted Items, unread mail that may ask for a read receipt
    (``read_receipt``; ``tidy.asks_for_read_receipt``, so a row without the field counts
    as asking). A draft is the user's own, unsent: no receipt can go to anyone.

**A rule tidy made** (7b step 2, §12.12) is deleted: ``delete_rule``, read live at plan
time and again at carry-out, each time found in the inbox rules listing, read once per
call (never a ``GET`` by its id, which Graph answers 500 for a rule that doesn't exist,
live 2026-12-13). Absent from a listing that reached its end is ``gone``; a listing that
failed, wasn't a proper listing, or didn't end without it, raises. It is deleted only
while it is switched on and everything but its place in the order is as the receipt's
``snapshot`` recorded it (``inbox_rules.matches_snapshot``); otherwise it is
``changed_since`` and left as the person has it. A rule has no etag: its listing row,
read at the start of the carry-out, before the messages' writes, is the precondition
(§5.11). Its delete can't be undone, and it changes what keeps acting, so the plan
routes ``far_reaching`` and needs ``mail_rules`` and ``mailbox_settings_write``;
the other reversals ride with it on ``outlook_carry_out_far_reaching`` (§5.2). It is
written last, and only when no other item of the run was left unattempted (§12.8).
Without a rule, an undo plan is ``mailbox``: it reaches no one and leaves nothing acting.

**What the person reads** (``summarize``): what can't be undone first, then what goes
to Deleted Items, then the rest, then what was left out, each within ``PROMPT_WIDTH``
columns. Counts aggregate. A subject, title, name or folder path sits in its line's
«…» slot; nothing else of anyone's text reaches a line.

**What the agent reads** (review of #299, R3): the plan without its items, which a
``reversals`` section lists once, by the number ``skip`` takes, with each one's op, id
and name; a ``left_out`` section of the same shape, with the reason; and each reason's
by-hand line once, in ``understood.by_hand``. A 100-item answer stays within the
24,000-character cap.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import TYPE_CHECKING, Any
from urllib.parse import quote

from outlook_mcp.calendar_resolver import event_calendars, still_on
from outlook_mcp.errors import GraphAPIError, PlanRefusedError
from outlook_mcp.intents import act, budget, inbox_rules, plans, private, receipts, shapes, tidy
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
    CONTENT_FIELDS,
    EVENT_SELECT,
    SHOW_AS,
    attendee_addresses,
    event_content,
    graph_time,
    note_of,
    when_of,
)
from outlook_mcp.intents.shapes import Field
from outlook_mcp.intents.transport import IntentGraph, not_found
from outlook_mcp.validation import validate_birthday

if TYPE_CHECKING:
    from outlook_mcp.config import Config
    from outlook_mcp.intents.store import Claim, PlanStore

TOOL = "outlook_undo"
UNDO_MAX = plans.TIDY_MAX_MESSAGES
# What keeps acting, reversed: a rule's delete, an override's. A tidy run records at most
# one, beside up to 100 message changes, so undo takes 100 changes plus that one (decided
# in 7b step 2, fix round 1: a 100-message tidy that adds a rule left a 101-change receipt
# undo refused, and a plan that can be carried out must be undoable).
LASTING_REVERSALS = frozenset(
    {("delete_rule", "rule"), ("delete_override", "override"), ("restore_override", "override")}
)


def _counted(reversals: list[Mapping[str, Any]]) -> tuple[int, int]:
    """How many reversals count against ``UNDO_MAX``, and how many keep acting."""
    lasting = sum(1 for r in reversals if (r.get("op"), r.get("kind")) in LASTING_REVERSALS)
    return len(reversals) - lasting, lasting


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
        # 7b step 2 (§12.12): a rule tidy made. An override stays by hand.
        ("delete_rule", "rule"),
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
# Hard deletes: last in a plan, first in its summary. A rule's comes last of all: it
# changes what keeps acting (§12.8).
_HARD = ("delete_event", "delete_contact", "delete_task", "delete_rule")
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
        "A Focused Inbox override is changed back by hand in Outlook's settings in this version."
    ),
    "not_built": "This version can't reverse this kind of change. Reverse it by hand.",
    "gone": "It no longer exists.",
    "already_so": "It is already as it was before.",
    "cannot_undo": "No tool can reverse this. Deal with it by hand.",
    "read_receipt": (
        "It is unread and may ask for a read receipt, so marking it read, or moving it into "
        "Junk Email or Deleted Items, could tell the sender. Change it by hand if that is "
        "still wanted."
    ),
    "folder_gone": "The folder it goes back to no longer exists. File it by hand.",
    "folder_in_bin": (
        "The folder it goes back to is now inside Deleted Items or Junk Email, where mail "
        "can be removed for good. Move it by hand if that is still wanted."
    ),
    "folder_unusable": (
        "Undo won't move mail into the folder it goes back to: it is Outbox, where mail "
        "can be sent, or where it sits can't be told (too deep, or a folder above it "
        "couldn't be read). Move it by hand."
    ),
}
# The "Left out" line's words, in the order shown.
_LEFT_WORDS = {
    "changed_since": "{n} changed since",
    "no_version": "{n} with no version",
    "would_notify": "{n} that would email people",
    "read_receipt": "{n} asking for a read receipt",
    "folder_gone": "{n} whose folder is gone",
    "folder_in_bin": "{n} whose folder is in a bin",
    "folder_unusable": "{n} whose folder can't be used",
    "keeps_acting": "{n} that keep acting",
    "not_built": "{n} not reversible here",
    "gone": "{n} gone",
    "already_so": "{n} already undone",
}


# ── Reading what a receipt names ──────────────────────────────────────────


@dataclass
class Live:
    """One item as read now: its body (``None`` for a 404), and for an event whether it is
    on a calendar of the user's own, and which (``None``: the default one)."""

    body: dict | None
    own: bool | None = None
    calendar_id: str | None = None


def _q(value: str) -> str:
    return quote(value, safe="")


_MESSAGE_SELECT = "id,parentFolderId,isRead,isReadReceiptRequested,categories,flag,isDraft,subject"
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
    # A rule is never read here: `read_items` finds it in the rules listing.
    fields = EVENT_SELECT.split(",") + (["body"] if "body" in _text(rev) else [])
    if (rev.get("expect") or {}).get("content"):
        # Everything the change's digest covers, for when only the etag moved (`classify`).
        fields += CONTENT_FIELDS
    return f"/me/events/{_q(item_id)}", {"$select": ",".join(dict.fromkeys(fields))}, True


def _text(rev: Mapping[str, Any]) -> dict:
    return dict((rev.get("set") or {}).get("others_wrote") or {})


def _body_or_none(reply: dict | GraphAPIError, *, task: bool = False) -> dict | None:
    if isinstance(reply, GraphAPIError):
        if not_found(reply, task=task):
            return None
        raise reply
    return reply


RULES_UNLISTED = (
    "The inbox holds more rules than this server lists ({pages} pages), so undo can't tell "
    "whether the rule tidy made is still there, and does nothing on a guess. Reverse this "
    "receipt by hand: delete that rule in Outlook's inbox rules if it is still there, and "
    "move the mail back. Or remove rules you no longer use, so the list fits, and undo again."
)
RULE_LISTED_TWICE = (
    "Graph's inbox rules listing holds one rule id twice, with different contents, so "
    "which is the rule as it is now can't be told."
)


async def _rules_by_id(graph: IntentGraph, wanted: list[str]) -> dict[str, dict | None]:
    """Each rule in ``wanted`` as the inbox rules listing holds it, read once however many
    (``inbox_rules.list_rules``, read strictly, at most ``RULE_PAGES`` pages), or ``None`` for one
    a listing that reached its end doesn't hold: gone.

    Never a GET by id. Live, 2026-12-13: Graph answers a GET of a rule that doesn't exist
    (one deleted, or a made-up id) with 500 ``ErrorInternalServerError``, never 404, so
    that read can't tell a rule the person deleted in Outlook from a failure, and every
    undo of such a receipt refused (review S4 asks for ``gone``). A rule found is the live
    rule, wherever the listing stopped. Raised, so nothing is planned or written on a
    guess: a failed listing; a page that isn't a proper listing (a reply with no
    list of rules each with its id reads as nothing, never as "gone"; review of 0383c90,
    M1); one id listed twice with different contents (N2); and a rule not found in a
    listing that didn't reach its end."""
    rows, whole = await inbox_rules.list_rules(graph)
    listed: dict[str, dict] = {}
    for row in rows:
        if listed.setdefault(row["id"], row) != row:
            raise inbox_rules.unreadable_rules(RULE_LISTED_TWICE)
    if not whole and any(rule_id not in listed for rule_id in wanted):
        raise ValueError(RULES_UNLISTED.format(pages=inbox_rules.RULE_PAGES))
    return {rule_id: listed.get(rule_id) for rule_id in wanted}


async def read_items(
    graph: IntentGraph, revs: list[Mapping[str, Any]], *, carrying: bool = False
) -> list[Live]:
    """Read every item, in ``$batch``es: Outlook items (messages, contacts, events) in
    one set, To Do tasks in another (their replies carry no Outlook ids, so they never
    speak for the id family). A 404 is ``None``, and so is To Do's 400 for a task its list
    no longer holds (``transport.not_found``, P-B4); any other failure is raised, so
    nothing is planned or written on a guess.

    Then which calendar each event is on: looked for when planning (``event_calendars``);
    at carry-out (``carrying``) only the one the plan found is looked at (``still_on``).

    A rule is found in the inbox rules listing, read first and once (``_rules_by_id``):
    a GET of a rule that doesn't exist answers 500, never 404 (live, 2026-12-13)."""
    outlook: list[tuple[int, str, dict]] = []
    plain: list[tuple[int, str, dict]] = []
    events = []
    rules = []
    for n, rev in enumerate(revs):
        if rev["kind"] == "rule":
            rules.append(n)
            continue
        path, params, ids = _read_request(rev)
        (outlook if ids else plain).append((n, path, params))
        if rev["kind"] == "event":
            events.append(n)
    read: dict[int, dict | None] = {}
    if rules:
        listed = await _rules_by_id(graph, [revs[n]["id"] for n in rules])
        for n in rules:
            read[n] = listed[revs[n]["id"]]
    if outlook:
        replies = await graph.get_many([(p, q) for _, p, q in outlook], ids=True)
        for (n, _, _), reply in zip(outlook, replies, strict=True):
            read[n] = _body_or_none(reply)
    if plain:
        replies = await graph.get_many([(p, q) for _, p, q in plain], ids=False)
        for (n, _, _), reply in zip(plain, replies, strict=True):
            read[n] = _body_or_none(reply, task=revs[n]["kind"] == "task")
    found = [Live(read.get(n)) for n in range(len(revs))]
    there = [n for n in events if found[n].body is not None]
    bodies = [found[n].body for n in there]
    if carrying:
        calendars = [revs[n]["live"].get("calendar_id") for n in there]
        own = await still_on(graph, list(zip(bodies, calendars, strict=True)))
        homes = list(zip(own, calendars, strict=True))
    else:
        homes = await event_calendars(graph, bodies)
    for n, (own, calendar_id) in zip(there, homes, strict=True):
        found[n].own, found[n].calendar_id = own, calendar_id
    return found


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
    if op == "delete_rule":
        # Switched on, and all but its place in the order as the receipt recorded it.
        snapshot = expect.get("snapshot") or {}
        return "proceed" if inbox_rules.matches_snapshot(body, snapshot) else "changed_since"
    if rev["kind"] == "event":
        if live.own is not True or attendee_addresses(body):
            return "would_notify"
    if private.etag(body.get("@odata.etag")) != expect.get("etag") and not only_resaved(rev, body):
        return "changed_since"
    return "proceed"


def only_resaved(rev: Mapping[str, Any], body: Mapping[str, Any]) -> bool:
    """Whether an event whose etag moved on since a change made here was only saved
    again by Outlook (live fix of #299: Outlook.com does so by itself shortly after a
    note changes, so the change's own etag is gone before undo reads it).

    True only for a ``patch_event`` whose receipt kept what the change left
    (``expect.content``, the digest of its reply), read with a version to write against
    (undo's PATCH sends ``If-Match`` with it), and with everything undo compares
    (``schedule.CONTENT_FIELDS``: each field it writes back, the place whole, the note as
    a person sees it) as the change left it. Any edit of those is ``changed_since``, and
    so is a moved etag on anything else, a created event included."""
    content = (rev.get("expect") or {}).get("content")
    return (
        rev["op"] == "patch_event"
        and isinstance(content, str)
        and private.etag(body.get("@odata.etag")) is not None
        and event_content(body) == content
    )


# Where a message goes back to, as read: tidy's target shape, or why it can't be used.
Where = Mapping[str, Any] | str


async def read_destinations(
    graph: IntentGraph, folders: list[str], known: Mapping[str, str], *, carrying: bool = False
) -> dict[str, Where]:
    """Each folder messages go back to, read now as tidy reads a target
    (``tidy.read_folder``: its path, and from the folder ids walked to the top whether it
    is a well-known folder or sits inside a bin). A 404 is ``folder_gone``; a walk that
    can't reach the top is ``folder_unusable``, never "not in a bin" (tidy review R2-1).

    Any other failed read: when planning it is raised, so nothing is planned on a guess;
    at carry-out (``carrying``) it is ``folder_unusable`` for the moves into that folder
    alone, and the other items go ahead, as a 404 does (round 2, N8)."""
    found: dict[str, Where] = {}
    for folder in dict.fromkeys(folders):
        try:
            found[folder] = await tidy.read_folder(graph, _real(folder, known), known)
        except GraphAPIError as error:
            if error.status_code == 404:
                found[folder] = "folder_gone"
            elif carrying:
                found[folder] = "folder_unusable"
            else:
                raise
        except ValueError:
            found[folder] = "folder_unusable"
    return found


def _as_tidy_action(rev: Mapping[str, Any], where: Where | None) -> str | None:
    """The tidy action a reversal amounts to, for tidy's read-receipt rule: a move back
    into Deleted Items is a delete, any other a move; setting a message read is mark_read."""
    if rev["op"] == "move_back":
        known = where if isinstance(where, Mapping) else {}
        return "delete" if known.get("well_known") == "deleteditems" else "move"
    if rev["op"] == "restore_read_state":
        return "mark_read" if (rev.get("set") or {}).get("isRead") is True else "mark_unread"
    return None


def guard(
    rev: Mapping[str, Any],
    body: Mapping[str, Any],
    where: Where | None,
    planned: Mapping[str, Any] | None = None,
) -> str:
    """After ``classify`` says ``proceed``, what the item alone can't tell (review of #299):

    - a move back: the folder as read now (``read_destinations``) is gone, can't be used
      (Outbox, or its place unknown), or is inside a bin; at carry-out, ``planned`` is the
      folder as the plan read it, and anything different is ``folder_changed``;
    - tidy's read-receipt rule, reused, not copied (``tidy.withholds_read_receipts``,
      ``tidy.asks_for_read_receipt``): unread mail that may ask for a receipt is never
      marked read, or moved into Junk Email or Deleted Items (``read_receipt``).
    """
    if rev["op"] == "move_back":
        if not isinstance(where, Mapping):
            return where if isinstance(where, str) else "folder_unusable"
        if planned is not None and dict(where) != dict(planned):
            return "folder_changed"
        if where.get("within") is not None:
            return "folder_in_bin"
        if where.get("well_known") == "outbox":
            return "folder_unusable"
    action = _as_tidy_action(rev, where)
    if (
        action is not None
        and tidy.withholds_read_receipts(action, where)
        and tidy.asks_for_read_receipt(body)
    ):
        return "read_receipt"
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
    built = (rev["op"], rev["kind"]) in BUILT
    if not built and (rev["op"] in shapes.FAR_REVERSALS or rev["kind"] in _KEEPS_ACTING):
        return "keeps_acting"
    if not built or (rev["kind"] == "task" and not rev.get("parent")):
        return "not_built"
    if rev["op"] in _VERSIONED and not (rev.get("expect") or {}).get("etag"):
        return "no_version"
    if rev["op"] == "delete_rule" and not (rev.get("expect") or {}).get("snapshot"):
        # Nothing to check the live rule against: never deleted on a guess.
        return "no_version"
    return None


# ── The plan type (§5.4 undo) ─────────────────────────────────────────────


def _plural(n: int, one: str, many: str | None = None) -> str:
    return f"{n} {one if n == 1 else many or one + 's'}"


def _path(path: str, before: str, after: str = "") -> str:
    return tidy.fit_path(path, before, after, width=PROMPT_WIDTH)


def _folders_by_ref(plan: Mapping[str, Any]) -> dict[str, dict]:
    """The plan's ``folders``, each as tidy's target shape, by the ``to_folder`` its
    moves name (round 2, N1: each folder is stored once per plan, not once per move)."""
    return {
        entry.get("to_folder"): {key: entry.get(key) for key in _FOLDER_KEYS}
        for entry in plan.get("folders") or []
        if isinstance(entry, Mapping)
    }


def _move_lines(items: list[Mapping[str, Any]], folders: Mapping[str, Mapping]) -> list[str]:
    """One line per folder messages go back to, at most two; then a count. Deleted Items
    and Junk Email always get a line of their own: a count never hides a bin."""
    by_folder: dict[tuple[str, bool], list] = {}
    bins: set[tuple[str, bool]] = set()
    for item in items:
        folder = folders.get(item["to_folder"])
        if folder is None:
            raise ValueError("a move back goes to a folder the plan read")
        out_of_bin = item["expect"]["folder"] == DELETED_ITEMS
        key = (folder["folder_path"], out_of_bin)
        by_folder.setdefault(key, []).append(item)
        if folder["well_known"] in tidy.BINS:
            bins.add(key)
    named = [key for key in by_folder if key in bins]
    rest = [key for key in by_folder if key not in bins]
    if len(rest) > 2:
        n = sum(len(by_folder[key]) for key in rest)
        tail = [f"Move {_plural(n, 'message')} back to {len(rest)} folders"]
    else:
        named += rest
        tail = []
    lines = []
    for path, out_of_bin in named:
        messages = _plural(len(by_folder[(path, out_of_bin)]), "message")
        before = (
            f"Restore {messages} from Deleted Items to "
            if out_of_bin
            else f"Move {messages} back to "
        )
        lines.append(slot_line(before, _path(path, before), width=PROMPT_WIDTH))
    return lines + tail


def _one_or_many(
    group: list[Mapping[str, Any]], one: str, many: str, key: str, after: str = ""
) -> str:
    """``one«name»after`` for a single item, else the count line ``many``."""
    if len(group) == 1:
        name = group[0].get("others_wrote", {}).get(key)
        return slot_line(one, name, after, width=PROMPT_WIDTH)
    return many.format(n=len(group))


RULE_LINE = "Can't be undone: delete your rule from tidy"


def _effect_lines(items: list[Mapping[str, Any]], folders: Mapping[str, Mapping]) -> list[str]:
    by_op: dict[str, list] = {}
    for item in items:
        by_op.setdefault(item["op"], []).append(item)
    lines: list[str] = []
    if group := by_op.get("delete_rule"):
        # §12.12: two lines, first. The name is the server's own ("outlook-mcp tidy
        # <date> <plan id>"), which the read just made shows unchanged: no «…» slot,
        # which would cut the part that tells two rules apart. A tidy run makes one rule.
        if len(group) != 1:
            raise ValueError("an undo plan deletes at most one rule")
        lines += [RULE_LINE, f"Rule: {group[0]['expect']['snapshot']['name']}"]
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
        lines += _move_lines(group, folders)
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
    """What was left out, its parts packed into lines of ``PROMPT_WIDTH``. Every part
    gets a place: past three lines they keep coming, and ``summarize`` refuses a plan
    whose lines pass ``plans.SAYS_MAX_LINES``, rather than drop one."""
    parts = [_LEFT_WORDS[r].format(n=counts[r]) for r in _LEFT_WORDS if counts.get(r)]
    lines: list[str] = []
    openings = ("Left out: ", "Also left out: ")
    while parts:
        opening = openings[len(lines)] if len(lines) < len(openings) else "And left out: "
        line, rest = "", []
        for part in parts:
            trial = f"{line}, {part}" if line else f"{opening}{part}"
            if display_width(trial) <= PROMPT_WIDTH:
                line = trial
            else:
                rest.append(part)
        if not line:  # pragma: no cover - every part fits a line of its own
            raise ValueError(TOO_MANY_KINDS)
        lines.append(line)
        parts = rest
    return lines


TOO_MANY_KINDS = (
    "This receipt holds more kinds of change than one approval can show, so undo can't plan "
    "it: a summary never hides what it does. Reverse its changes by hand."
)
# An undo that deletes a rule is held to 8 lines (P-UI1 on Claude Code 2.1.346): its own
# words when that is the cause (review of 1020309, N-d). A tidy receipt needs 5 at most.
TOO_MANY_LINES_WITH_A_RULE = (
    "Undoing this receipt deletes a rule, and its summary would pass the {most} lines an "
    "approval of removing a rule shows whole, so undo can't plan it: a summary never hides "
    "what it does. Reverse its changes by hand."
)
# A 100-message tidy with Outlook's ids is about 52 KB (round 2, N1); only a receipt
# whose mail goes back to many folders with long names can pass 64 KiB.
TOO_LARGE = (
    "Undoing this receipt would make a plan larger than the 64 KiB one plan may hold, so "
    "nothing was planned. Undo takes a whole receipt and can't split it: reverse its "
    "changes by hand in Outlook."
)


def summarize(plan: Mapping[str, Any]) -> list[str]:
    """``says`` for an undo plan: what can't be undone first, then what goes to Deleted
    Items, then the rest, then what was left out. At most 8 lines of ``PROMPT_WIDTH``
    (``plans.SAYS_MAX_LINES``; 10 until Claude Code 2.1.346 drew two more rows on the
    approval prompt).

    Every effect has its line: a plan whose lines would pass 8 is refused, never cut
    (P-UI1, 7a step 4: a line like "And 4 more kinds of change" left the approver unable
    to say what they were approving). No 7a tool's receipt comes near it.
    """
    lines = [
        *_effect_lines(plan["items"], _folders_by_ref(plan)),
        *_left_lines(plan["not_undone"]),
    ]
    # Deleting a rule changes what keeps acting: its approval shows at most 8 lines, as a
    # tidy that sets one does (P-UI1 on Claude Code 2.1.346; tidy.FAR_REACHING_MAX_LINES).
    deletes_a_rule = any(item.get("op") == "delete_rule" for item in plan["items"])
    if deletes_a_rule and len(lines) > tidy.FAR_REACHING_MAX_LINES:
        raise ValueError(TOO_MANY_LINES_WITH_A_RULE.format(most=tidy.FAR_REACHING_MAX_LINES))
    if len(lines) > plans.SAYS_MAX_LINES:
        raise ValueError(TOO_MANY_KINDS)
    return lines


_ITEM_KEYS = frozenset({"op", "kind", "id", "parent", "set", "expect", "live", "others_wrote"})
# A move back names where it goes; where it starts is its `expect.folder` (round 2, N1:
# the receipt's `from_folder` repeated it on every item).
_MOVE_KEYS = frozenset({"to_folder"})
# Where a message goes back to, as the plan read it: tidy's target shape. The plan holds
# each folder once (`folders`), with the `to_folder` its moves name.
_FOLDER_KEYS = frozenset({"folder_id", "folder_path", "well_known", "within"})
_FOLDER_ENTRY_KEYS = _FOLDER_KEYS | {"to_folder"}
_WELL_KNOWN = frozenset(tidy.WELL_KNOWN_READ) - {"msgfolderroot"}


def _folders(value: object, where: str) -> None:
    if not isinstance(value, list) or not 1 <= len(value) <= UNDO_MAX:
        raise ValueError(f"{where}: must be a list of 1 to {UNDO_MAX} folders")
    for n, entry in enumerate(value):
        if not isinstance(entry, Mapping) or set(entry) != _FOLDER_ENTRY_KEYS:
            raise ValueError(
                f"{where}[{n}]: must be {{to_folder, folder_id, folder_path, well_known, within}}"
            )


def _well_known(value: object, where: str) -> None:
    if value is not None and value not in _WELL_KNOWN:
        raise ValueError(f"{where}: is not a folder known by name")


def _within(value: object, where: str) -> None:
    if value is not None and value not in tidy.BINS:
        raise ValueError(f"{where}: must be deleteditems, junkemail or null")


def _check_counts(value: object, where: str) -> None:
    if not isinstance(value, Mapping):
        raise ValueError(f"{where}: must be an object")
    for reason, count in value.items():
        if reason not in _LEFT_WORDS:
            raise ValueError(f"{where}: {reason!r} is not a reason undo leaves something out")
        if isinstance(count, bool) or not isinstance(count, int) or not 1 <= count <= 1000:
            raise ValueError(f"{where}.{reason}: must be a count")


def _check_folders(plan: Mapping[str, Any]) -> None:
    """The plan's ``folders``: one entry per folder its moves go back to, no more, each
    the folder read for that ``to_folder``, and never inside a bin or Outbox (R1, N1)."""
    entries = plan.get("folders")
    if entries is None:
        entries = []
    else:
        _folders(entries, "folders")
    named = [entry["to_folder"] for entry in entries]
    if len(set(named)) != len(named):
        raise ValueError("folders: each folder is held once")
    moves = {item["to_folder"] for item in plan["items"] if item.get("op") == "move_back"}
    if set(named) != moves:
        raise ValueError("folders: exactly the folders the moves go back to")
    for n, entry in enumerate(entries):
        where = f"folders[{n}]"
        _well_known(entry["well_known"], f"{where}.well_known")
        _within(entry["within"], f"{where}.within")
        if entry["folder_id"] != entry["to_folder"] and (
            entry["to_folder"].casefold() not in _WELL_KNOWN
        ):
            raise ValueError(f"{where}: the folder read is the one mail goes back to")
        # Never into a folder inside a bin, or Outbox (review of #299, R1).
        if entry["within"] is not None or entry["well_known"] == "outbox":
            raise ValueError(f"{where}: undo moves no mail into a bin's folder or Outbox")


def check(plan: Mapping[str, Any]) -> None:
    """The undo type's own strict check: what each reversal holds agrees with its op,
    hard deletes come last, the folders mail goes back to are each held once, and what
    was left out adds up."""
    items = plan["items"]
    changes, lasting = _counted(items)
    if changes > UNDO_MAX or lasting > 1:
        raise ValueError(
            f"an undo plan reverses at most {UNDO_MAX} changes and one rule or override"
        )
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
            if not _MOVE_KEYS <= set(item) or set(expect) != {"folder"} or wanted:
                raise ValueError(f"item {n}: a move back starts where the receipt left it")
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
        if op == "delete_rule":
            if wanted or set(expect) != {"snapshot"} or not expect["snapshot"].get("name"):
                raise ValueError(f"item {n}: a rule's delete expects its snapshot, nothing else")
            if n != len(items):
                raise ValueError("a rule's delete comes last: it changes what keeps acting")
        hard = op in _HARD
        if hard_seen and not hard:
            raise ValueError("hard deletes come after every reversible change")
        hard_seen = hard_seen or hard
    _check_folders(plan)
    counts = plan["not_undone"]
    _check_counts(counts, "not_undone")
    for reason in {s["reason"] for s in plan["skipped"]}:
        listed = sum(1 for s in plan["skipped"] if s["reason"] == reason)
        if reason not in counts or listed > counts[reason]:
            raise ValueError("skipped is a part of not_undone")
    if sum(counts.values()) < len(plan["skipped"]):
        raise ValueError("skipped is a part of not_undone")
    summarize(plan)


FIELDS = {
    "not_undone": Field(_check_counts),
    "folders": Field(
        _folders,
        {
            "to_folder": Field(shapes.check_id),
            "folder_id": Field(shapes.check_id),
            "folder_path": Field(shapes.plain_text()),
            "well_known": Field(_well_known),
            "within": Field(_within),
        },
    ),
}
plans.register("undo", plans.PlanKind(summarize=summarize, check=check, fields=FIELDS))


# ── The plan tool ─────────────────────────────────────────────────────────


def _left_item(rev: Mapping[str, Any], reason: str, body: Mapping[str, Any] | None = None) -> dict:
    """One left-out reversal as the answer lists it: its id, op and reason, and its name
    when it has one. The reason's by-hand line is given once, in ``understood.by_hand``
    (review of #299, R3: a line repeated a hundred times passed the size cap)."""
    item = {"ref": rev["id"], "op": rev["op"], "reason": reason}
    name = _name(rev, body or {})
    if name:
        item["others_wrote"] = name
    return item


def _planned(rev: dict, live: Live) -> dict:
    """A reversal as the plan stores it. A move back keeps ``to_folder`` and its
    ``expect.folder``; the receipt's ``from_folder`` repeats the latter and is dropped,
    and the folder as read is the plan's, once (round 2, N1). An event on another calendar
    than the default one keeps that calendar's id (``live.calendar_id``), for the carry-out
    to look at again."""
    item = {k: v for k, v in rev.items() if k != "from_folder"}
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
        if live.calendar_id is not None:
            item["live"]["calendar_id"] = live.calendar_id
    return item


def _folders_read(planned: list[Mapping[str, Any]], wheres: Mapping[str, Where]) -> list[dict]:
    """The plan's ``folders``: each folder its moves go back to, once, as read (N1)."""
    named = dict.fromkeys(item["to_folder"] for item in planned if item["op"] == "move_back")
    return [{"to_folder": ref, **dict(wheres[ref])} for ref in named]


async def judge(
    graph: IntentGraph,
    revs: list[Mapping[str, Any]],
    reads: list[Live],
    known: Mapping[str, str],
    *,
    planned: Mapping[str, Mapping[str, Any]] | None = None,
) -> tuple[list[str], dict[str, Where]]:
    """Every reversal's verdict, the same at plan time and at carry-out: ``classify`` on
    the item as read, then, for those that may go ahead, the folders messages go back to
    (read once each) and ``guard``. ``planned``: at carry-out, the plan's folders by
    ``to_folder``; each must still be as the plan read it, and one the plan doesn't hold
    is never as it read it. Returns the verdicts and the folders as read."""
    verdicts = [classify(rev, live, known) for rev, live in zip(revs, reads, strict=True)]
    folders = [
        rev["to_folder"]
        for rev, verdict in zip(revs, verdicts, strict=True)
        if verdict == "proceed" and rev["op"] == "move_back"
    ]
    wheres = await read_destinations(graph, folders, known, carrying=planned is not None)
    for n, (rev, live) in enumerate(zip(revs, reads, strict=True)):
        if verdicts[n] == "proceed":
            verdicts[n] = guard(
                rev,
                live.body or {},
                wheres.get(rev.get("to_folder")),
                None if planned is None else planned.get(rev.get("to_folder"), {}),
            )
    return verdicts, wheres


def _preview(plan: Mapping[str, Any]) -> dict:
    """The plan as the answer shows it: everything but its items and ``skipped``, which
    the ``reversals`` and ``left_out`` sections list once each (§5.9 ``ids_preview``, as
    tidy leaves out its ids; review of #299, R3), and the ``folders`` its ``says``
    already names (round 2, N1)."""
    return {k: v for k, v in plan.items() if k not in ("items", "skipped", "folders")}


def _planning_limit(todo: list[Mapping[str, Any]]) -> int:
    """The requests planning may make (§1.8): 40, 2 per reversal read by its id, 1 more per
    event (the calendar view that lists it), and the inbox rules listing's ``RULE_PAGES``
    when a rule is read (once, however many rules), within the tool's ceiling: 250, a
    receipt's 100 changes and its rule's listing."""
    rules = sum(1 for rev in todo if rev["kind"] == "rule")
    views = sum(1 for rev in todo if rev["kind"] == "event")
    share = 40 + 2 * (len(todo) - rules) + views + (inbox_rules.RULE_PAGES if rules else 0)
    return min(budget.CEILINGS[TOOL], share)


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
    changes, lasting = _counted(reversals)
    if changes > UNDO_MAX or lasting > 1:
        raise ValueError(
            f"This receipt lists {len(reversals)} changes; undo reverses at most {UNDO_MAX} "
            "and one rule or override "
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

    spent = RequestBudget(_planning_limit(todo))
    async with IntentGraph(graph_client.credential, spent) as graph:
        try:
            moves = [r for r in todo if r["op"] in ("move_back", "draft_to_deleted_items")]
            known = await tidy.well_known_ids(graph) if moves else {}
            reads = await read_items(graph, todo) if todo else []
            verdicts, wheres = await judge(graph, todo, reads, known)
        except BudgetExhausted:
            raise ValueError(
                f"Planning used up this call's {spent.limit} requests reading what the receipt "
                "names."
            ) from None
    proceed = []
    for rev, live, verdict in zip(todo, reads, verdicts, strict=True):
        if verdict == "proceed":
            proceed.append((rev, live))
        else:
            left.append(_left_item(rev, verdict, live.body))
    planned = [_planned(rev, live) for rev, live in proceed]
    # Reversible changes first, hard deletes last (§5.10 step 5), and a rule's delete,
    # which changes what keeps acting, last of all (§12.8); newest first within each.
    planned.sort(key=lambda item: (item["op"] in _HARD, item["op"] == "delete_rule"))
    counts: dict[str, int] = {}
    for entry in left:
        counts[entry["reason"]] = counts.get(entry["reason"], 0) + 1
    listed = list(left) + [
        {"ref": entry["ref"], "reason": "cannot_undo", "what": entry["what"]}
        for entry in data["cannot_undo"]
    ]
    understood = {
        "receipt": {"from_tool": data["from_tool"], "run": data["run"], "made": data["made"]},
        "changes": len(reversals),
        "left_out": counts,
        "by_hand": {
            reason: BY_HAND[reason] for reason in dict.fromkeys(entry["reason"] for entry in listed)
        },
    }
    # 100 changes, the rule or override, and the receipt's own cannot_undo entry.
    sections = [section("left_out", listed, cap=UNDO_MAX + 2)]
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
    folders = _folders_read(planned, wheres)
    try:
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
            **({"folders": folders} if folders else {}),
        )
    except PlanRefusedError as error:
        # "Ask for fewer items" can't be done: undo takes a whole receipt (round 2, N1).
        if error.code != "plan_too_large":
            raise
        raise ValueError(TOO_LARGE) from None
    blocked = plans.blocked_for(config, plan)
    if blocked is not None:
        preview = _preview(plans.review_only(plan, blocked))
        stored_id, outcome, offers = None, "blocked", []
    else:
        preview = _preview(plan_store.issue(plan))
        stored_id, outcome = plan_id, "planned"
        # The act tool the route names: the far-reaching one when a rule is deleted. Each
        # named as written, so the hint scan reads it.
        if plan["route"] == plans.FAR_REACHING:
            offer = suggestion("carry_out", "outlook_carry_out_far_reaching", {"plan_id": plan_id})
        else:
            offer = suggestion("carry_out", "outlook_carry_out", {"plan_id": plan_id})
        offers = [offer]
    # One numbered list, the numbers `skip` takes: no field the agent can't use.
    numbered = []
    for n, item in enumerate(planned, 1):
        entry = {"n": n, "op": item["op"], "ref": item["id"]}
        if item.get("others_wrote"):
            entry["others_wrote"] = item["others_wrote"]
        numbered.append(entry)
    env = build_envelope(
        tool=TOOL,
        outcome=outcome,
        as_of=moment,
        understood=understood,
        sections=[section("reversals", numbered, cap=UNDO_MAX + 1), *sections],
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
        # In the format it was read in (review of #299, R4): an HTML note stays HTML.
        kind = wanted.get("bodyType") or "text"
        body["body"] = {"contentType": kind, "content": text["body"] or ""}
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
            text[key], was["bodyType"] = note_of(live)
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
    if op == "delete_rule":
        # A rule has no etag: the rules listing read at the start of this carry-out, before
        # the messages' writes (up to 100, with any throttling waits), is the precondition
        # (§5.11, §12.12). A change the person makes to the rule in that window isn't seen,
        # as it wasn't when the rule was read by its id. What Graph answers a DELETE of a
        # rule removed since is unproven (its GET answers 500): a 404 is `gone`, a 5xx
        # `unknown_outcome`, and neither is sent again.
        path = inbox_rules.rule_path(item_id)
        call = lambda: graph.delete(path)  # noqa: E731
        return await act.send_one(claim, index, call, after=lambda reply: [], records=False)
    kind_path = "/me/contacts/" if item["kind"] == "contact" else "/me/events/"
    path = kind_path + _q(item_id)
    if op in ("delete_contact", "delete_event"):
        call = lambda: graph.delete(path, if_match=etag)  # noqa: E731
        return await act.send_one(claim, index, call, after=lambda reply: [], records=False)
    wanted = item["set"]
    try:
        if op == "patch_contact":
            body, was = _contact_patch(wanted), _contact_was(wanted, live)
        else:
            body, was = _event_patch(wanted), _event_was(wanted, live)
        before = receipts.updated(item["kind"], item_id, was=was, etag_after=etag)
    except (TypeError, ValueError):
        # No redo can be recorded, so nothing is written (a write never goes out
        # without its receipt op).
        return act.item_result_for(claim, index, "failed", "unrecordable"), False

    def after(reply: Mapping[str, Any]) -> list[dict]:
        new = private.etag(reply.get("@odata.etag"))
        if not new:
            return []
        redo = {**before, "etag_after": new}
        if item["kind"] == "event":  # so the redo survives Outlook's own save too
            redo["content_after"] = event_content(reply)
        return [redo]

    call = lambda: graph.write("PATCH", path, body, if_match=etag)  # noqa: E731
    return await act.send_one(claim, index, call, after=after)


async def run_undo(graph: IntentGraph, claim: Claim, deadline: plans.ActDeadline) -> list[dict]:
    """Carry out an undo plan: read every item again, refuse the plan if an event would
    now email anyone, then judge each item as the plan did (``judge``, with every folder
    mail goes back to read again and held to what the plan read), leave out what changed
    since, and write: messages in ``$batch``es, the rest one at a time, hard deletes last.
    One ``ItemResult`` per item."""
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
            known = await tidy.well_known_ids(graph)
        reads = await read_items(graph, revs, carrying=True)
        # ``None``: nothing will be written to it. An event an earlier call put back, or
        # one left out, isn't read again, and must not refuse the rest.
        facts: dict[int, Any] = dict.fromkeys(
            i for i, item in enumerate(items) if item["kind"] == "event"
        )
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
        # An event that would now email anyone refuses the whole plan, before any write.
        claim.check_live_route(facts)
        verdicts, _ = await judge(graph, revs, reads, known, planned=_folders_by_ref(claim.plan))
        batch: list[act.Write] = []
        single: list[tuple[dict, dict]] = []
        for rev, live, verdict in zip(revs, reads, verdicts, strict=True):
            if verdict == "gone":
                result(rev["index"], "gone", "not_found")
            elif verdict == "already_so":
                result(rev["index"], "already_so")
            elif verdict != "proceed":
                # Changed since the plan, or where it goes no longer as the plan read it:
                # reported, and left as the person has it now.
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
            if rev["op"] == "delete_rule" and not stopped:
                # What keeps acting goes last, and only when nothing before it in this
                # run was left unattempted (§12.8).
                if any(r["status"] == "not_attempted" for r in results.values()):
                    result(rev["index"], "not_attempted", "waits_for_the_rest")
                    continue
            if stopped or not deadline.may_start():
                result(rev["index"], "not_attempted", "stopped" if stopped else "deadline")
                continue
            done, stop = await _write_single(graph, claim, rev, live)
            results[rev["index"]] = done
            stopped = stopped or stop
    return [results[index] for index in range(len(items))]


act.register_runner("undo", run_undo)
