"""``outlook_follow_up``: the follow-up marker on one message (contracts §8.1).

The marker is a dated follow-up flag, a PATCH of a message's ``flag``:

- ``startDateTime`` is always sent, today at 00:00, because a due date without one
  is a 400 [doc D1]; ``dueDateTime`` is ``by``, a date (00:00) or a time, and both
  are wall times in the config's zone, named in IANA terms (P-D4 checks the round
  trip). A ``by`` before today is refused.
- ``clear`` marks the flag complete. A message with no open flag is left alone.

``thread`` (a conversation id) works on the conversation's marker (review of #298):

- **Clearing** completes every open flag in the conversation, wherever it is. The
  moment one clears a follow-up is when the reply has come, and then the latest
  message is the reply, not the flagged one. More open flags than one call clears
  (``OPEN_FLAGS_MAX``) are refused before anything is written, so the answer never
  says ``done`` with a marker still open.
- **Flagging** re-dates the conversation's newest open flag when it has one, so a
  second call never adds a second marker. With none, it flags the newest message
  that is not a draft and is not in Junk or Deleted Items: whoever can thread a
  message into the conversation shouldn't choose where the marker lands.
- The answer names each message it flagged: sender, folder (its name, read after the
  write, within the ceiling) and time received.
- **Part done.** Clearing writes one PATCH per open flag. One that fails after the
  first leaves the flags already completed, so the answer is ``done`` and ``partial``
  with those, their receipt, the failure, and the ids still open
  (``understood.still_open``), as capture_task reports its tasks. Raising would hide
  flags that changed, and a retry would report one fewer (review of #298, R2-1).

Only the user sees a flag. ``catch_up`` and ``open_loops`` find the marker by its
flag (F1 and F2, ``flags.py``). To Do mirrors flagged mail into its
``flaggedEmails`` list, which the read tools skip, and this creates no task of its
own, so the marker is counted once (§8.3).

The receipt records each flag as it was and as it is after (op ``flag``), so undo
can put the old one back. Each op is built before its PATCH.
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any
from urllib.parse import quote

from outlook_mcp.errors import NoMatchError
from outlook_mcp.intents import budget, flags, private, receipts, shapes
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.envelope import failure, others_wrote, section, utc
from outlook_mcp.intents.people import is_valid_address, parse_time, sender_of
from outlook_mcp.intents.resolver import Lookup, open_lookup
from outlook_mcp.permissions import CATEGORY_MAIL_TRIAGE
from outlook_mcp.tools.mail_read import RECEIVED_FLOOR
from outlook_mcp.validation import sanitize_output, validate_graph_id

TOOL = "outlook_follow_up"
MESSAGE_SELECT = "id,conversationId,subject,isDraft,flag,from,receivedDateTime,parentFolderId"
# A thread's newest messages read to find its latest one to flag.
THREAD_TOP = 10
# The open flags one call clears or re-dates in a conversation; one more is read, so
# more than this is seen, and refused before anything is written.
OPEN_FLAGS_MAX = 4
TOO_MANY_OPEN = (
    f"This conversation has more than {OPEN_FLAGS_MAX} open follow-up flags. Nothing was "
    "written. Clear or re-date them one at a time with message_id."
)


def _flag_of(row: dict) -> dict:
    """A message's flag as a receipt records it: ``{status, start, due}`` (§6.1)."""
    flag = row.get("flag") if isinstance(row.get("flag"), dict) else {}
    status = flag.get("flagStatus")
    return {
        "status": status if status in shapes.FLAG_STATUSES else "notFlagged",
        "start": private.when_from_graph(flag.get("startDateTime")),
        "due": private.when_from_graph(flag.get("dueDateTime")),
    }


def _shown(flag: dict) -> dict:
    """The flag as the answer shows it: its status, and its times in UTC."""
    return {
        "status": flag["status"],
        "start": private.utc_of(flag["start"]),
        "due": private.utc_of(flag["due"]),
    }


def _conversation(conversation_id: str, *, open_only: bool) -> str:
    """The conversation's mail, floor first as `mail_thread.list_thread` sends it (the
    order-by needs it); with ``open_only``, only its open flags, as F1 reads them."""
    clauses = f"receivedDateTime ge {RECEIVED_FLOOR} and conversationId eq '{conversation_id}'"
    return clauses + (" and flag/flagStatus eq 'flagged'" if open_only else "")


async def _thread_rows(lookup: Lookup, conversation_id: str, *, open_only: bool, top: int):
    body = await lookup.graph.get(
        "/me/messages",
        {
            "$filter": _conversation(conversation_id, open_only=open_only),
            "$orderby": "receivedDateTime desc",
            "$top": top,
            "$select": MESSAGE_SELECT,
        },
    )
    return [r for r in body.get("value") or [] if isinstance(r.get("id"), str)]


async def _open_flags(lookup: Lookup, conversation_id: str) -> list[dict]:
    """The conversation's open flags, newest first; more than one call handles refuses."""
    rows = await _thread_rows(lookup, conversation_id, open_only=True, top=OPEN_FLAGS_MAX + 1)
    # Graph filtered on the status; the rows are checked again rather than trusted.
    rows = [r for r in rows if (r.get("flag") or {}).get("flagStatus") == "flagged"]
    if len(rows) > OPEN_FLAGS_MAX:
        raise ValueError(TOO_MANY_OPEN)
    return rows


async def _latest_to_flag(lookup: Lookup, conversation_id: str) -> dict:
    """The conversation's newest message that is not a draft, outside Junk and Deleted
    Items (whoever can thread mail into it shouldn't choose where the marker lands)."""
    left_out = await flags.not_reply_folders(lookup)
    if left_out is None:
        raise ValueError(
            "Couldn't tell which of this conversation's messages are in Junk or Deleted "
            "Items. Nothing was written. Flag one with message_id instead."
        )
    rows = await _thread_rows(lookup, conversation_id, open_only=False, top=THREAD_TOP)
    for row in rows:
        if row.get("isDraft") is not True and row.get("parentFolderId") not in left_out:
            return row
    raise NoMatchError("thread", conversation_id, ["its newest messages, Junk and Deleted aside"])


async def _folder_names(lookup: Lookup, rows: list[dict]) -> dict[str, str]:
    """The names of the folders ``rows`` sit in, as many as the budget left can read,
    in one batch. The user's own words, shown as a folder path is (§1.3)."""
    wanted = list(
        dict.fromkeys(r["parentFolderId"] for r in rows if isinstance(r.get("parentFolderId"), str))
    )[: max(lookup.graph.budget.remaining, 0)]
    replies = await lookup.graph.batch(
        [f"/me/mailFolders/{quote(f, safe='')}?$select=displayName" for f in wanted], ids=False
    )
    names = {}
    for folder, reply in zip(wanted, replies, strict=True):
        name = (reply.get("body") or {}).get("displayName")
        if 200 <= (reply.get("status") or 0) < 300 and isinstance(name, str) and name:
            names[folder] = sanitize_output(name)
    return names


def _item(row: dict, flag: dict, folders: dict[str, str]) -> dict:
    """A flagged message as the answer shows it, naming whose and where it is."""
    address, name = sender_of(row)
    received = parse_time(row.get("receivedDateTime"))
    return {
        "kind": "message",
        "id": row["id"],
        "conversation_id": row.get("conversationId"),
        "from": {"address": address} if address and is_valid_address(address) else None,
        "received": utc(received) if received else None,
        "folder": folders.get(row.get("parentFolderId")),
        "flag": _shown(flag),
        "why": [],
        "warnings": [],
        "others_wrote": others_wrote(
            subject=row.get("subject"),
            name=name,
            address_text=None if address and is_valid_address(address) else address,
        ),
    }


async def follow_up(
    graph_client: Any,
    *,
    message_id: str | None = None,
    thread: str | None = None,
    by: str | None = None,
    clear: bool = False,
    config: Any,
    signed_in: str | None = None,
    now: datetime | None = None,
) -> dict:
    """Flag a message, or a conversation's marker, to follow up by ``by``, or complete
    it (§8.1).

    ``signed_in`` is the saved sign-in, which the receipt names; ``now`` is fixed by
    tests.
    """
    private.gate(config, CATEGORY_MAIL_TRIAGE, TOOL)
    moment = now or datetime.now(timezone.utc)

    # Every argument is checked before any request goes out.
    if (message_id is None) == (thread is None):
        raise ValueError("Pass message_id, or thread (a conversation id): one of them.")
    if not isinstance(clear, bool):
        raise ValueError("clear must be true or false.")
    if clear and by is not None:
        raise ValueError("clear=True marks the flag complete; leave `by` out.")
    if not clear and by is None:
        raise ValueError("by is when to follow up: a date or time, such as 2026-12-04 or +3d.")
    target = validate_graph_id(message_id if message_id is not None else thread)
    zone = private.write_zone(config.timezone)
    due = None if clear else private.due_time(by, "by", zone, moment)
    account = private.require_account(signed_in)

    if clear:
        body: dict = {"flag": {"flagStatus": "complete"}}
    else:
        start = {"dateTime": private.today_start(zone, moment), "timeZone": zone}
        body = {
            "flag": {
                "flagStatus": "flagged",
                "startDateTime": start,
                "dueDateTime": private.graph_time(due),
            }
        }
        dated = {
            "status": "flagged",
            "start": private.when_from_graph(start),
            "due": private.when_from_graph(private.graph_time(due)),
        }

    spent = RequestBudget(budget.CEILINGS[TOOL])
    understood: dict = {"message_id": message_id, "thread": thread, "clear": clear}
    async with open_lookup(graph_client, spent, now=moment, zone=zone, signed_in=account) as lookup:
        if thread is not None:
            open_rows = await _open_flags(lookup, target)
            understood["open_flags"] = len(open_rows)
            if clear:
                rows = open_rows
            elif open_rows:
                # Re-date the conversation's marker; never add a second one.
                rows = open_rows[:1]
            else:
                rows = [await _latest_to_flag(lookup, target)]
            understood["redated"] = not clear and bool(open_rows)
        else:
            row = await lookup.graph.get(
                f"/me/messages/{quote(target, safe='')}", {"$select": MESSAGE_SELECT}
            )
            row.setdefault("id", target)
            # Nothing open to clear: writing `complete` would add a finished flag.
            rows = [row] if not clear or _flag_of(row)["status"] == "flagged" else []

        # Each op is built before its PATCH: a write never goes out without its receipt.
        plans = []
        for row in rows:
            was = _flag_of(row)
            expected = {**was, "status": "complete"} if clear else dated
            op = private.prepare(
                lambda r=row, w=was, e=expected: receipts.flag(r["id"], was=w, now=e)
            )
            plans.append((row, was, expected, op))

        done: list[tuple[dict, dict]] = []
        ops: list[dict] = []
        broke: Exception | None = None
        for row, was, expected, op in plans:
            try:
                reply = await lookup.graph.write(
                    "PATCH", f"/me/messages/{quote(row['id'], safe='')}", body
                )
            except private.AFTER_WRITE_ERRORS as error:
                if not done:
                    raise  # nothing written: the error is the answer
                broke = error
                break
            # Graph answers with the message; without one, the flag is what was sent.
            now_flag = _flag_of(reply) if isinstance(reply.get("flag"), dict) else expected
            try:
                op = receipts.flag(row["id"], was=was, now=now_flag)
            except ValueError:
                now_flag = expected  # what Graph answered doesn't fit a receipt; what was sent does
            done.append((row, now_flag))
            ops.append(op)

        # After the writes: where each message is, if the budget left can say.
        folders = await private.after_write(_folder_names(lookup, [r for r, _ in done]), {})

    understood["changed"] = bool(done)
    failed = []
    if broke is not None:
        code = getattr(broke, "error_code", None)
        failed.append(failure("messages", "graph_error", code=code, message=str(broke)))
        cleared = {r["id"] for r, _ in done}
        understood["still_open"] = [r["id"] for r, *_ in plans if r["id"] not in cleared]
    if done:
        shown = done
    elif message_id is not None:
        shown = [(row, _flag_of(row))]  # the message, as it is: no open flag to clear
    else:
        shown = []  # a conversation with no open flag to clear
    understood["by"] = (
        None
        if due is None
        else {
            "value": due["value"],
            "local": due["local"],
            "utc": private.utc_of(private.when_from_graph(private.graph_time(due))),
            "zone": zone,
        }
    )
    return private.answer(
        TOOL,
        "done",
        now=moment,
        understood=understood,
        sections=[
            section("messages", [_item(r, f, folders) for r, f in shown], cap=OPEN_FLAGS_MAX + 1)
        ],
        graph_requests=spent.spent,
        ops=ops,
        signed_in=account,
        failed_sections=failed,
    )
