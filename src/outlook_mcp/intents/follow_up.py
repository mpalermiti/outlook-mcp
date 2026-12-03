"""``outlook_follow_up``: the follow-up marker on one message (contracts §8.1).

The marker is a dated follow-up flag, one PATCH of the message's ``flag``:

- ``startDateTime`` is always sent, today at 00:00, because a due date without one
  is a 400 [doc D1]; ``dueDateTime`` is ``by``, a date (00:00) or a time, and both
  are wall times in the config's zone, named in IANA terms (P-D4 checks the round
  trip). A ``by`` before today is refused.
- ``thread`` (a conversation id) flags whichever of its messages is latest, in any
  folder, drafts aside.
- ``clear`` marks the flag complete. A message with no open flag is left alone.

Only the user sees a flag. ``catch_up`` and ``open_loops`` find the marker by its
flag (F1 and F2, ``flags.py``). To Do mirrors flagged mail into its
``flaggedEmails`` list, which the read tools skip, and this creates no task of its
own, so the marker is counted once (§8.3).

The receipt records the flag as it was and as it is after (op ``flag``), so undo
can put the old one back.
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any
from urllib.parse import quote

from outlook_mcp.errors import NoMatchError
from outlook_mcp.intents import budget, private, receipts, shapes
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.envelope import others_wrote, section
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.permissions import CATEGORY_MAIL_TRIAGE
from outlook_mcp.tools.mail_read import RECEIVED_FLOOR
from outlook_mcp.validation import validate_graph_id

TOOL = "outlook_follow_up"
MESSAGE_SELECT = "id,conversationId,subject,isDraft,flag"
# A thread's newest messages read to find its latest one that is not a draft.
THREAD_TOP = 10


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


async def _latest_in(graph: IntentGraph, conversation_id: str) -> dict:
    """The conversation's newest message that is not a draft, in any folder."""
    body = await graph.get(
        "/me/messages",
        {
            # Floor first, as `mail_thread.list_thread` sends it: the order-by needs it.
            "$filter": (
                f"receivedDateTime ge {RECEIVED_FLOOR} and conversationId eq '{conversation_id}'"
            ),
            "$orderby": "receivedDateTime desc",
            "$top": THREAD_TOP,
            "$select": MESSAGE_SELECT,
        },
    )
    for row in body.get("value") or []:
        if row.get("isDraft") is not True and isinstance(row.get("id"), str):
            return row
    raise NoMatchError("thread", conversation_id, ["its newest messages"])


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
    """Flag one message to follow up by ``by``, or mark its flag complete (§8.1).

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

    spent = RequestBudget(budget.CEILINGS[TOOL])
    async with IntentGraph(graph_client.credential, spent) as graph:
        if thread is not None:
            row = await _latest_in(graph, target)
        else:
            row = await graph.get(
                f"/me/messages/{quote(target, safe='')}", {"$select": MESSAGE_SELECT}
            )
        flagged_id = str(row.get("id") or target)
        was = _flag_of(row)

        if clear and was["status"] != "flagged":
            # Nothing open to clear: writing `complete` would add a finished flag.
            now_flag, ops = was, []
        else:
            if clear:
                body: dict = {"flag": {"flagStatus": "complete"}}
                expected = {**was, "status": "complete"}
            else:
                start = {"dateTime": private.today_start(zone, moment), "timeZone": zone}
                body = {
                    "flag": {
                        "flagStatus": "flagged",
                        "startDateTime": start,
                        "dueDateTime": private.graph_time(due),
                    }
                }
                expected = {
                    "status": "flagged",
                    "start": private.when_from_graph(start),
                    "due": private.when_from_graph(private.graph_time(due)),
                }
            reply = await graph.write("PATCH", f"/me/messages/{quote(flagged_id, safe='')}", body)
            # Graph answers with the message; without one, the flag is what was sent.
            now_flag = _flag_of(reply) if isinstance(reply.get("flag"), dict) else expected
            ops = [receipts.flag(flagged_id, was=was, now=now_flag)]

    item = {
        "kind": "message",
        "id": flagged_id,
        "conversation_id": row.get("conversationId"),
        "flag": _shown(now_flag),
        "why": [],
        "warnings": [],
        "others_wrote": others_wrote(subject=row.get("subject")),
    }
    understood: dict = {
        "message_id": message_id,
        "thread": thread,
        "clear": clear,
        "changed": bool(ops),
        "by": None
        if due is None
        else {
            "value": due["value"],
            "local": due["local"],
            "utc": private.utc_of(private.when_from_graph(private.graph_time(due))),
            "zone": zone,
        },
    }
    return private.answer(
        TOOL,
        "done",
        now=moment,
        understood=understood,
        sections=[section("message", [item], cap=1)],
        graph_requests=spent.spent,
        receipt=private.receipt_for(TOOL, ops, signed_in=signed_in, now=moment),
    )
