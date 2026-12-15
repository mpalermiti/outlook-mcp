"""Undo receipts (contracts §6.1), and what ``undo`` builds from one (§6.2).

A receipt lists what a call did, in the order done, so ``outlook_undo`` can plan its
reversal. It goes out to the agent and comes back, so it is **sealed**: an HMAC-SHA256
under the process key (``keys.py``) over its canonical form, in its ``seal`` field.

- ``validate_receipt`` checks the seal first, in constant time, and plans nothing from
  a receipt whose seal doesn't verify (``receipt_unverified``). A forged receipt could
  otherwise ask undo to patch or delete anything, in more detail than a summary of 10
  lines can show.
- Only a ``VerifiedReceipt`` can be expanded into reversals (``reverse_ops``), so
  undo can only reverse what this run of the server did.
- **Lifetime: until the server restarts.** The key is drawn when the process starts,
  so a receipt from an earlier run is refused, saying so, and its changes have to be
  reversed by hand.
- It still holds its shape, its sign-in and its size, and an undo plan is still
  worded from the reversal it will really do and checked against live state (§6.2).

Ops are recorded **expanded** while a call runs (full ids, ``moved`` and friends
below), and ``build_receipts`` writes them compactly: ids as a shared ``prefix`` plus
the ``rest`` of each (ops name an id by index ``i``), folders as ``f0``, ``f1``….
A move records the id Graph *returned* for the moved message, so undo targets it
whichever id family the process got (§6.3).
"""

from __future__ import annotations

import base64
import binascii
import json
import os
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from datetime import datetime
from typing import Any

from outlook_mcp.errors import ReceiptError
from outlook_mcp.intents import keys, shapes
from outlook_mcp.intents.envelope import utc
from outlook_mcp.permissions import (
    CATEGORY_CALENDAR_WRITE,
    CATEGORY_CONTACTS_WRITE,
    CATEGORY_MAIL_DRAFTS,
    CATEGORY_MAIL_RULES,
    CATEGORY_MAIL_TRIAGE,
    CATEGORY_TODO_WRITE,
)

RECEIPT_VERSION = 1
RECEIPT_MAX_BYTES = 65_536
RECEIPT_MAX_OPS = 1_000
ID_FAMILIES = ("immutable", "rest", "mixed")
# The tools that return receipts (§6.1). The act tools' `run` is their plan_id.
RUN_TOOLS = frozenset({"outlook_carry_out", "outlook_carry_out_far_reaching"})
RECEIPT_TOOLS = RUN_TOOLS | {
    "outlook_compose",
    "outlook_capture_task",
    "outlook_follow_up",
    "outlook_save_contact",
    "outlook_send",
}
CREATED_KINDS = tuple(k for k in shapes.RECEIPT_KINDS if k != "message")
UPDATED_KINDS = ("contact", "event", "task")
FLAG_STATUSES = shapes.FLAG_STATUSES
# `cannot_undo` entries: fixed server text (§6.1).
CANNOT_UNDO = {
    "sent": "a sent message",
    "received": "an invitation, cancellation or response people received",
    "rule_acted": "a rule may already have acted on mail that arrived since",
    "others_calendar": "an event added to, or changed on, someone else's calendar",
}
_RECEIPT_KEYS = frozenset(
    {
        "seal",
        "v",
        "type",
        "from_tool",
        "run",
        "made",
        "account",
        "id_family",
        "ids",
        "folders",
        "ops",
        "cannot_undo",
    }
)

# §6.2.1: the fields a `was` may restore, per kind. Text fields sit under
# `was.others_wrote` (§1.3); the rest at the top level. Anything else is refused.
_TOP_FIELDS = {
    "contact": frozenset({"categories"}),
    "event": frozenset({"start", "end", "showAs", "categories", "bodyType"}),
    "task": frozenset({"dueDateTime", "importance", "status", "categories"}),
}
_TEXT_FIELDS = {
    "contact": frozenset(
        {
            "givenName",
            "surname",
            "middleName",
            "title",
            "jobTitle",
            "companyName",
            "emailAddresses",
            "phones",
            "birthday",
            "personalNotes",
            "homeAddress",
            "businessAddress",
            "otherAddress",
        }
    ),
    "event": frozenset({"subject", "location", "body"}),
    "task": frozenset({"title", "body"}),
}


@dataclass(frozen=True)
class Reversal:
    """How undo reverses one op (§6.2): its ReverseOp, the category it needs, and
    whether it is a hard delete ("Can't be undone" in ``says``)."""

    op: str
    category: str
    hard_delete: bool = False


REVERSALS: dict[tuple[str, str], Reversal] = {
    ("moved", "message"): Reversal("move_back", CATEGORY_MAIL_TRIAGE),
    ("deleted", "message"): Reversal("move_back", CATEGORY_MAIL_TRIAGE),
    ("read_state", "message"): Reversal("restore_read_state", CATEGORY_MAIL_TRIAGE),
    ("categories", "message"): Reversal("restore_categories", CATEGORY_MAIL_TRIAGE),
    ("categories", "contact"): Reversal("restore_categories", CATEGORY_CONTACTS_WRITE),
    ("flag", "message"): Reversal("restore_flag", CATEGORY_MAIL_TRIAGE),
    # A created draft goes to Deleted Items, never a hard delete (house rule).
    ("created", "draft"): Reversal("draft_to_deleted_items", CATEGORY_MAIL_DRAFTS),
    ("created", "task"): Reversal("delete_task", CATEGORY_TODO_WRITE, True),
    ("created", "checklist_item"): Reversal("delete_checklist_item", CATEGORY_TODO_WRITE, True),
    ("created", "linked_resource"): Reversal("delete_linked_resource", CATEGORY_TODO_WRITE, True),
    ("created", "contact"): Reversal("delete_contact", CATEGORY_CONTACTS_WRITE, True),
    ("created", "event"): Reversal("delete_event", CATEGORY_CALENDAR_WRITE, True),
    ("created", "rule"): Reversal("delete_rule", CATEGORY_MAIL_RULES, True),
    # An override is deleted, or put back as it was (`restore_override`, below).
    ("created", "override"): Reversal("delete_override", CATEGORY_MAIL_TRIAGE),
    ("updated", "contact"): Reversal("patch_contact", CATEGORY_CONTACTS_WRITE),
    ("updated", "event"): Reversal("patch_event", CATEGORY_CALENDAR_WRITE),
    ("updated", "task"): Reversal("patch_task", CATEGORY_TODO_WRITE),
}
# A created attachment has no reversal of its own: it goes with its draft.
_NO_REVERSAL = frozenset({("created", "attachment")})
_CATEGORY_OF = {(r.op, kind): r.category for (_, kind), r in REVERSALS.items()} | {
    ("restore_override", "override"): CATEGORY_MAIL_TRIAGE
}


def reverse_category(op: str, kind: str) -> str:
    """The permission category a ReverseOp needs. An unknown pair is refused (KeyError)."""
    return _CATEGORY_OF[(op, kind)]


# ── Recording ops (expanded: full ids) ────────────────────────────────────


def _flag(value: Mapping[str, Any] | None, where: str) -> dict | None:
    if value is None:
        return None
    _check_flag(value, where)
    return dict(value)


def moved(moved_id: str, from_folder: str, to_folder: str) -> dict:
    """A message moved. ``moved_id`` is the id the move *returned* (§6.1), not the old one."""
    return {
        "op": "moved",
        "kind": "message",
        "id": shapes.check_id(moved_id),
        "from": shapes.check_id(from_folder),
        "to": shapes.check_id(to_folder),
    }


def deleted(deleted_id: str, from_folder: str) -> dict:
    """A message moved to Deleted Items; ``deleted_id`` is its id there."""
    return {
        "op": "deleted",
        "kind": "message",
        "id": shapes.check_id(deleted_id),
        "from": shapes.check_id(from_folder),
    }


def read_state(message_id: str, *, was: bool, now: bool) -> dict:
    return {
        "op": "read_state",
        "kind": "message",
        "id": shapes.check_id(message_id),
        "was": shapes.check_bool(was, "was"),
        "set": shapes.check_bool(now, "set"),
    }


def categories(kind: str, item_id: str, *, was: list[str], now: list[str]) -> dict:
    if kind not in ("message", "contact"):
        raise ValueError(f"categories are recorded for messages and contacts, not {kind!r}")
    _check_categories(was, "was")
    _check_categories(now, "set")
    return {
        "op": "categories",
        "kind": kind,
        "id": shapes.check_id(item_id),
        "was": list(was),
        "set": list(now),
    }


def flag(message_id: str, *, was: Mapping[str, Any] | None, now: Mapping[str, Any]) -> dict:
    return {
        "op": "flag",
        "kind": "message",
        "id": shapes.check_id(message_id),
        "was": _flag(was, "was"),
        "set": _flag(now, "set"),
    }


def created(
    kind: str,
    item_id: str,
    *,
    parent: str | None = None,
    etag_after: str | None = None,
    snapshot: Mapping[str, Any] | None = None,
) -> dict:
    """Something created: a draft, task, event, contact, rule, override and so on."""
    op = {
        "op": "created",
        "kind": kind,
        "id": shapes.check_id(item_id),
        "parent": parent,
        "etag_after": etag_after,
    }
    if snapshot is not None:
        op["snapshot"] = dict(snapshot)
    check_op(op)
    return op


def updated(
    kind: str,
    item_id: str,
    *,
    was: Mapping[str, Any],
    etag_after: str,
    content_after: str | None = None,
) -> dict:
    """Something changed in place; ``was`` holds only the restorable fields (§6.2.1).

    ``content_after``, an event's alone: the digest of what undo compares of it as
    the change left it (``schedule.event_content`` of the write's reply), which tells
    Outlook.com's own later save of the event from an edit (live fix of #299). It comes
    with the reply, so the op is sized here with room for it.

    Refused (``ValueError``) when no receipt could hold it: ``build_receipts`` splits
    ops across receipts but never one op, so an op it can't hold would fail the call
    after its write. A 20,000-character note in four-byte characters is 80 KB (review
    of #299, round 2, N3)."""
    op = {
        "op": "updated",
        "kind": kind,
        "id": shapes.check_id(item_id),
        "was": dict(was),
        "etag_after": etag_after,
    }
    if content_after is not None:
        op["content_after"] = content_after
    check_op(op)
    sized = {**op, "content_after": "A" * 43} if kind == "event" else op
    if len(shapes.canonical(_receipt(_LARGEST_HEADER, [sized], []))) > RECEIPT_MAX_BYTES:
        raise ValueError("it is larger than a whole receipt")
    return op


def cannot_undo(reason: str, ref: str | None) -> dict:
    """A ``cannot_undo`` entry, from the fixed texts in ``CANNOT_UNDO``."""
    return {"what": CANNOT_UNDO[reason], "ref": None if ref is None else shapes.check_id(ref)}


# ── Writing receipts ──────────────────────────────────────────────────────

_FOLDER_KEYS = ("from", "to")


def _compact(ops: list[dict]) -> tuple[dict, dict, list[dict]]:
    ids: list[str] = []
    folders: list[str] = []
    for op in ops:
        if op["id"] not in ids:
            ids.append(op["id"])
        for key in _FOLDER_KEYS:
            if key in op and op[key] not in folders:
                folders.append(op[key])
    prefix = os.path.commonprefix(ids) if len(ids) > 1 else ""
    written = []
    for op in ops:
        entry = {k: v for k, v in op.items() if k != "id"}
        entry["i"] = ids.index(op["id"])
        for key in _FOLDER_KEYS:
            if key in op:
                entry[key] = f"f{folders.index(op[key])}"
        written.append(entry)
    return (
        {"prefix": prefix, "rest": [i[len(prefix) :] for i in ids]},
        {f"f{n}": folder for n, folder in enumerate(folders)},
        written,
    )


def _seal(receipt: Mapping[str, Any]) -> str:
    """The receipt's seal: HMAC-SHA256 under the process key over its canonical form."""
    body = {k: v for k, v in receipt.items() if k != "seal"}
    tag = keys.PROCESS_KEY.mac(keys.RECEIPT_SEAL, shapes.canonical(body))
    return base64.urlsafe_b64encode(tag).decode("ascii").rstrip("=")


# The longest header a receipt carries, for sizing one op before its write (`updated`).
_LARGEST_HEADER = {
    "v": RECEIPT_VERSION,
    "type": "receipt",
    "from_tool": "outlook_carry_out_far_reaching",
    "run": "p" * 64,
    "made": "2026-12-03T17:00:00Z",
    "account": "a" * 320,
    "id_family": "immutable",
}


def _receipt(header: dict, ops: list[dict], undoable: list[dict]) -> dict:
    ids, folders, written = _compact(ops)
    receipt = {**header, "ids": ids, "folders": folders, "ops": written, "cannot_undo": undoable}
    return {**receipt, "seal": _seal(receipt)}


def build_receipts(
    *,
    from_tool: str,
    run: str | None,
    made: datetime,
    account: str,
    id_family: str,
    ops: Iterable[Mapping[str, Any]],
    cannot: Iterable[Mapping[str, Any]] = (),
) -> list[dict]:
    """The receipt for ``ops`` (expanded, in the order done), split at 64 KiB.

    The first is the envelope's ``receipt``, any more are ``receipt_more``; each is
    a whole receipt on its own, sealed on its own. ``cannot`` holds ``cannot_undo``
    entries, kept in the first.
    """
    if from_tool not in RECEIPT_TOOLS:
        raise ValueError(f"{from_tool!r} does not return receipts")
    if (from_tool in RUN_TOOLS) != shapes.is_plan_id(run):
        raise ValueError("an act tool's receipt names its plan_id as run; no other does")
    if id_family not in ID_FAMILIES:
        raise ValueError(f"unknown id family {id_family!r}")
    if not isinstance(account, str) or not account.strip():
        raise ValueError("a receipt names the sign-in it was made for")
    header = {
        "v": RECEIPT_VERSION,
        "type": "receipt",
        "from_tool": from_tool,
        "run": run,
        "made": utc(made),
        "account": account.strip().casefold(),
        "id_family": id_family,
    }
    pending = [dict(op) for op in ops]
    for op in pending:
        check_op(op)
    undoable = [dict(entry) for entry in cannot]
    chunks: list[dict] = []
    current: list[dict] = []
    for op in pending:
        trial = _receipt(header, [*current, op], undoable if not chunks else [])
        if len(shapes.canonical(trial)) <= RECEIPT_MAX_BYTES:
            current.append(op)
            continue
        if not current:
            raise ValueError("one op is larger than a whole receipt")
        chunks.append(_receipt(header, current, undoable if not chunks else []))
        current = [op]
    if current or not chunks:
        chunks.append(_receipt(header, current, undoable if not chunks else []))
    return chunks


def id_family_now() -> str:
    """The id family to record: this process's, or ``mixed`` when none is known yet.

    With the immutable-id switch on and no reply heard, the family is a guess, and
    ``mixed`` is the safe one: a rerun then reports moved mail ``gone`` rather than
    ``already_done`` (§6.3).
    """
    from outlook_mcp.intents import ids

    if ids.ID_FAMILY.family is not None:
        return ids.ID_FAMILY.family
    return "mixed" if ids.IMMUTABLE_IDS else "rest"


# ── Reading receipts back ─────────────────────────────────────────────────


def _invalid(problem: str) -> ReceiptError:
    return ReceiptError("receipt_invalid", problem)


def _check_categories(value: object, where: str) -> None:
    if not isinstance(value, list) or len(value) > 25:
        raise ValueError(f"{where}: categories must be a list of at most 25 names")
    for n, name in enumerate(value):
        shapes.check_plain(name, f"{where}[{n}]", 255)


def _check_flag(value: object, where: str) -> None:
    shapes.check_flag(value, where)


def _check_was(kind: str, was: object, where: str) -> None:
    """A ``was`` (§6.2.1): only the fields undo may restore, free text nested."""
    if not isinstance(was, Mapping):
        raise ValueError(f"{where}: must be an object")
    top = _TOP_FIELDS[kind]
    for key, value in was.items():
        if key in ("others_wrote", "agent_wrote"):
            if not isinstance(value, Mapping) or set(value) - _TEXT_FIELDS[kind]:
                raise ValueError(f"{where}.{key}: holds a field undo may not restore")
        elif key not in top:
            raise ValueError(f"{where}: holds a field undo may not restore")
    fields = {key: shapes.RESTORED_FIELDS[key] for key in top}
    shapes.check_fields(dict(was), fields, path=where, restore=True)
    # A note's format goes with a note: on its own it would restore nothing.
    if "bodyType" in was and "body" not in (was.get("others_wrote") or {}):
        raise ValueError(f"{where}.bodyType: is the format of a note it doesn't hold")


_EXPANDED_KEYS = {
    "moved": {"op", "kind", "id", "from", "to"},
    "deleted": {"op", "kind", "id", "from"},
    "read_state": {"op", "kind", "id", "was", "set"},
    "categories": {"op", "kind", "id", "was", "set"},
    "flag": {"op", "kind", "id", "was", "set"},
    "created": {"op", "kind", "id", "parent", "etag_after"},
    "updated": {"op", "kind", "id", "was", "etag_after"},
}


def _check_op_body(op: Mapping[str, Any], where: str) -> None:
    """The parts of an op that are the same expanded and written."""
    name, kind = op.get("op"), op.get("kind")
    if (name, kind) not in REVERSALS and (name, kind) not in _NO_REVERSAL:
        raise ValueError(f"{where} is not an op a receipt holds")
    if name == "read_state":
        shapes.check_bool(op["was"], f"{where}.was")
        shapes.check_bool(op["set"], f"{where}.set")
    elif name == "categories":
        _check_categories(op["was"], f"{where}.was")
        _check_categories(op["set"], f"{where}.set")
    elif name == "flag":
        if op["was"] is not None:
            _check_flag(op["was"], f"{where}.was")
        _check_flag(op["set"], f"{where}.set")
    elif name == "created":
        if op["parent"] is not None:
            shapes.check_id(op["parent"], f"{where}.parent")
        if op["etag_after"] is not None:
            shapes.check_etag(op["etag_after"], f"{where}.etag_after")
        if "snapshot" in op:
            if not isinstance(op["snapshot"], Mapping):
                raise ValueError(f"{where}.snapshot: must be an object")
            shapes.check_fields(
                dict(op["snapshot"]), shapes.SNAPSHOT_FIELDS, path=f"{where}.snapshot", restore=True
            )
    elif name == "updated":
        _check_was(kind, op["was"], f"{where}.was")
        shapes.check_etag(op["etag_after"], f"{where}.etag_after")
        if "content_after" in op:
            if kind != "event":
                raise ValueError(f"{where}.content_after: only an event change keeps one")
            shapes.check_digest(op["content_after"], f"{where}.content_after")


# Fields an op may hold beyond its own: a created item's snapshot, and an event
# change's digest of what it left (live fix of #299).
_OPTIONAL_KEYS = {"created": "snapshot", "updated": "content_after"}


def _check_keys(op: Mapping[str, Any], fields: set[str], where: str) -> None:
    have = set(op)
    if op.get("op") in _OPTIONAL_KEYS:
        have.discard(_OPTIONAL_KEYS[op["op"]])
    if have != fields:
        raise ValueError(f"{where} has the wrong fields for its op")


def check_op(op: Mapping[str, Any]) -> None:
    """An expanded op (full ids), as a run records it; ``ValueError`` if it is off shape."""
    fields = _EXPANDED_KEYS.get(op.get("op"))  # type: ignore[arg-type]
    if fields is None:
        raise ValueError("unknown op")
    _check_keys(op, fields, "op")
    shapes.check_id(op["id"], "op.id")
    for key in _FOLDER_KEYS:
        if key in op:
            shapes.check_id(op[key], f"op.{key}")
    _check_op_body(op, "op")


def _written_keys(name: str) -> set[str]:
    return (_EXPANDED_KEYS[name] - {"id"}) | {"i"}


@dataclass(frozen=True)
class VerifiedReceipt:
    """A receipt whose seal verified under this process's key: the only kind undo plans
    from. Made only by ``validate_receipt``."""

    data: dict


def _seal_verifies(receipt: Mapping[str, Any]) -> bool:
    seal = receipt.get("seal")
    if not isinstance(seal, str) or len(seal) != 43:
        return False
    try:
        tag = base64.urlsafe_b64decode(seal + "=")
    except (binascii.Error, ValueError):
        return False
    body = {k: v for k, v in receipt.items() if k != "seal"}
    return keys.PROCESS_KEY.verify(keys.RECEIPT_SEAL, tag, shapes.canonical(body))


def validate_receipt(receipt: object, *, account: str) -> VerifiedReceipt:
    """``receipt`` if ``outlook_undo`` may plan from it; otherwise ``ReceiptError``.

    Refused: a ``$ref`` object (``ref_literal``: the agent must pass the receipt
    itself); one whose seal doesn't verify, because it was changed or made before
    the server restarted (``receipt_unverified``); one made for another sign-in
    (``receipt_account``); and anything off the shape of §6.1, over 64 KiB, or
    holding an op or a field §6.2.1 doesn't restore (``receipt_invalid``). The
    refusal names the problem in server words and never quotes the receipt.
    """
    if isinstance(receipt, Mapping) and "$ref" in receipt:
        raise ReceiptError("ref_literal")
    if not isinstance(receipt, Mapping):
        raise _invalid("it is not an object")
    try:
        size = len(shapes.canonical(receipt))
    except (TypeError, ValueError):
        raise _invalid("it is not plain JSON") from None
    if size > RECEIPT_MAX_BYTES:
        raise _invalid("it is larger than 64 KiB")
    if "seal" not in receipt or not _seal_verifies(receipt):
        raise ReceiptError("receipt_unverified")
    if set(receipt) != _RECEIPT_KEYS:
        raise _invalid("its fields are not a receipt's")
    if receipt["v"] != RECEIPT_VERSION or receipt["v"] is True or receipt["type"] != "receipt":
        raise _invalid("its version is not one this server reads")
    owner = receipt["account"]
    if not isinstance(owner, str) or owner.strip().casefold() != account.strip().casefold():
        raise ReceiptError("receipt_account")
    try:
        _validate_body(receipt)
    except (ValueError, KeyError, TypeError) as error:
        raise _invalid(str(error)) from None
    return VerifiedReceipt(json.loads(shapes.canonical(receipt)))


def _validate_body(receipt: Mapping[str, Any]) -> None:
    tool = receipt["from_tool"]
    if tool not in RECEIPT_TOOLS:
        raise ValueError("from_tool is not a tool that returns receipts")
    if (tool in RUN_TOOLS) != shapes.is_plan_id(receipt["run"]) or (
        tool not in RUN_TOOLS and receipt["run"] is not None
    ):
        raise ValueError("run does not fit from_tool")
    shapes.check_utc(receipt["made"], "made")
    if receipt["id_family"] not in ID_FAMILIES:
        raise ValueError("id_family is unknown")
    table = receipt["ids"]
    if not isinstance(table, Mapping) or set(table) != {"prefix", "rest"}:
        raise ValueError("ids must be {prefix, rest}")
    prefix, rest = table["prefix"], table["rest"]
    if not isinstance(prefix, str) or not isinstance(rest, list) or len(rest) > RECEIPT_MAX_OPS:
        raise ValueError("ids must be a prefix and a list")
    for n, tail in enumerate(rest):
        if not isinstance(tail, str):
            raise ValueError(f"ids.rest[{n}] must be text")
        shapes.check_id(prefix + tail, f"ids[{n}]")
    folders = receipt["folders"]
    if not isinstance(folders, Mapping):
        raise ValueError("folders must be an object")
    for key, folder in folders.items():
        if key != f"f{list(folders).index(key)}":
            raise ValueError("folders are named f0, f1, … in order")
        shapes.check_id(folder, f"folders.{key}")
    ops = receipt["ops"]
    if not isinstance(ops, list) or len(ops) > RECEIPT_MAX_OPS:
        raise ValueError("ops must be a list")
    for n, op in enumerate(ops):
        where = f"op {n + 1}"
        if not isinstance(op, Mapping) or op.get("op") not in _EXPANDED_KEYS:
            raise ValueError(f"{where} has an unknown shape")
        _check_keys(op, _written_keys(op["op"]), where)
        index = op["i"]
        if isinstance(index, bool) or not isinstance(index, int) or not 0 <= index < len(rest):
            raise ValueError(f"{where} names an id the receipt doesn't hold")
        for key in _FOLDER_KEYS:
            if key in op and op[key] not in folders:
                raise ValueError(f"{where} names a folder the receipt doesn't hold")
        _check_op_body(op, where)
    entries = receipt["cannot_undo"]
    if not isinstance(entries, list) or len(entries) > RECEIPT_MAX_OPS:
        raise ValueError("cannot_undo must be a list")
    for n, entry in enumerate(entries):
        if not isinstance(entry, Mapping) or set(entry) != {"what", "ref"}:
            raise ValueError(f"cannot_undo[{n}] must be {{what, ref}}")
        if entry["what"] not in CANNOT_UNDO.values():
            raise ValueError(f"cannot_undo[{n}] is not server text")
        if entry["ref"] is not None:
            shapes.check_id(entry["ref"], f"cannot_undo[{n}].ref")


def _verified(receipt: object) -> dict:
    if not isinstance(receipt, VerifiedReceipt):
        raise TypeError("undo plans only from a receipt validate_receipt verified")
    return receipt.data


def expand(verified: VerifiedReceipt) -> list[dict]:
    """A verified receipt's ops with full ids and folder ids, in the order done."""
    receipt = _verified(verified)
    prefix, rest = receipt["ids"]["prefix"], receipt["ids"]["rest"]
    folders = receipt["folders"]
    ops = []
    for op in receipt["ops"]:
        entry = {k: v for k, v in op.items() if k != "i"}
        entry["id"] = prefix + rest[op["i"]]
        for key in _FOLDER_KEYS:
            if key in op:
                entry[key] = folders[op[key]]
        ops.append(entry)
    return ops


# ── What undo builds (§6.2) ───────────────────────────────────────────────

DELETED_ITEMS = "deleteditems"


def reverse_op(op: Mapping[str, Any]) -> dict:
    """The ``ReverseOp`` skeleton (§6.2.1) for one expanded op.

    ``set`` is what will be written, ``expect`` the receipt's precondition. ``live``
    is left empty: ``outlook_undo`` fills it from its own reads, and decides from
    them, never from the receipt, whether an event reversal would email anyone.
    """
    name, kind = op["op"], op["kind"]
    reversal = REVERSALS[(name, kind)]
    out: dict[str, Any] = {
        "op": reversal.op,
        "kind": kind,
        "id": op["id"],
        "parent": op.get("parent"),
        "set": {},
        "expect": {},
        "live": {},
    }
    if name == "moved":
        out.update(from_folder=op["to"], to_folder=op["from"], expect={"folder": op["to"]})
    elif name == "deleted":
        out.update(
            from_folder=DELETED_ITEMS, to_folder=op["from"], expect={"folder": DELETED_ITEMS}
        )
    elif name == "read_state":
        out.update(set={"isRead": op["was"]}, expect={"isRead": op["set"]})
    elif name == "categories":
        out.update(set={"categories": op["was"]}, expect={"categories": op["set"]})
    elif name == "flag":
        out.update(set={"flag": op["was"]}, expect={"flag": op["set"]})
    elif name == "created":
        snapshot = op.get("snapshot") or {}
        if kind == "draft":
            out["expect"] = {"is_draft": True, "etag": op["etag_after"]}
        elif kind == "event":
            out["expect"] = {"etag": op["etag_after"], "attendees": []}
        elif kind == "rule":
            out["expect"] = {"snapshot": dict(snapshot)}
        elif kind == "override":
            if snapshot.get("was") is not None:
                out["op"] = "restore_override"
                out["set"] = {"classify_as": snapshot["was"]}
            out["expect"] = {"classify_as": snapshot.get("classify_as")}
        else:
            out["expect"] = {"etag": op["etag_after"]}
    elif name == "updated":
        out.update(set=dict(op["was"]), expect={"etag": op["etag_after"]})
        if "content_after" in op:
            out["expect"]["content"] = op["content_after"]
    return out


def reverse_ops(verified: VerifiedReceipt) -> list[dict]:
    """Every reversal a verified receipt asks for, newest first (§6.2)."""
    return [
        reverse_op(op)
        for op in reversed(expand(verified))
        if (op["op"], op["kind"]) not in _NO_REVERSAL
    ]


def is_hard_delete(reverse: Mapping[str, Any]) -> bool:
    """Whether a ReverseOp deletes for good: its ``says`` line starts "Can't be undone"."""
    return any(
        r.hard_delete
        for (_, kind), r in REVERSALS.items()
        if r.op == reverse["op"] and kind == reverse["kind"]
    )
