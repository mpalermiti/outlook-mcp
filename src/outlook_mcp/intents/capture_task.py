"""``outlook_capture_task``: tasks in one of the user's own To Do lists (§12.6, §9.1).

One to ten titles, one POST each, all to one list: the default list (To Do's
``defaultList``), or the one ``task_list`` names, by its name or its id.

- **Own lists only.** A list someone else owns (``isOwner`` false) is refused
  outright, whatever the settings: a task there shows its owner what was written.
  The ``flaggedEmails`` list mirrors flagged mail and takes no tasks (§8.3).
- **Times** are typed (§3): ``due`` is a date or a time, a wall time in the config's
  zone, and not before today. ``reminder`` rings at ``due``, so it needs a ``due``
  with a time: a date alone would ring at midnight (review of #298, S4).
- **The link back.** ``from_message_id`` or ``from_event_id`` adds a
  ``linkedResources`` entry to each task, in the same POST: the source's Outlook
  link, its id, and its subject as the link's name (the sender's words, shown on
  the task as the link; nothing reads them to act).
- **Receipt.** One ``created task`` op per task, with its list as ``parent``. Undo
  deletes them, which To Do can't take back (§6.2).
- **Part made.** A POST that fails after the first leaves the tasks made so far, so
  the answer is ``done`` with those, ``partial``, the failure, and the indexes of the
  titles not made, whatever the failure was. Raising would hide tasks that exist, and
  a retry would make them twice.
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any
from urllib.parse import quote

from outlook_mcp.errors import NoMatchError, OutlookMCPError
from outlook_mcp.intents import budget, private, receipts
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.envelope import failure, others_wrote, section, why
from outlook_mcp.intents.resolver import check_words
from outlook_mcp.intents.transport import IntentGraph, counted
from outlook_mcp.permissions import CATEGORY_TODO_WRITE
from outlook_mcp.tools.todo import fetch_all_task_lists
from outlook_mcp.validation import sanitize_output, validate_graph_id

TOOL = "outlook_capture_task"
TITLES_MAX = 10
TITLE_MAX = 255
LINK_NAME_MAX = 255
SOURCE_SELECT = "id,subject,webLink"


def _wellknown(task_list: Any) -> str:
    known = getattr(task_list, "wellknown_list_name", None)
    return str(getattr(known, "value", known) or "")


def _choose_list(lists: list[Any], wanted: str | None) -> Any:
    """The list to write to: the default, or the one ``wanted`` names (its id or name).

    Refused: a name that matches no list of the user's, two lists of that name, and
    a list someone else owns.
    """
    usable = [t for t in lists if _wellknown(t) != "flaggedEmails"]
    if wanted is None:
        found = [t for t in usable if _wellknown(t) == "defaultList"]
        if not found:
            raise NoMatchError("task list", "your default list", ["your To Do lists"])
    else:
        found = [t for t in usable if t.id == wanted]
        if not found:
            found = [t for t in usable if (t.display_name or "").casefold() == wanted.casefold()]
        if not found:
            raise NoMatchError("task list", wanted, ["your To Do lists"])
        if len(found) > 1:
            raise ValueError(
                f"{len(found)} of your lists are called '{sanitize_output(wanted)[:60]}'. "
                f"Pass one by its id: {', '.join(str(t.id) for t in found)}. Nothing was written."
            )
    chosen = found[0]
    if getattr(chosen, "is_owner", None) is not True:
        raise ValueError(
            "outlook_capture_task adds tasks only to your own lists, and someone else owns "
            "this one: a task there shows them what you wrote. Nothing was written."
        )
    return chosen


def _link(source: dict, source_id: str) -> dict | None:
    """The ``linkedResources`` entry pointing back at a message or event, or ``None``
    when Graph gave it no Outlook link to point at."""
    web_link = source.get("webLink")
    if not isinstance(web_link, str) or not web_link.startswith("https://"):
        return None
    subject = source.get("subject")
    name = sanitize_output(subject)[:LINK_NAME_MAX] if isinstance(subject, str) else None
    return {
        "webUrl": web_link,
        "applicationName": "Outlook",
        "displayName": name or "Outlook",
        "externalId": source_id,
    }


async def capture_task(
    graph_client: Any,
    *,
    titles: list[str],
    task_list: str | None = None,
    due: str | None = None,
    reminder: bool = False,
    from_message_id: str | None = None,
    from_event_id: str | None = None,
    config: Any,
    signed_in: str | None = None,
    now: datetime | None = None,
) -> dict:
    """Add one task per title to one of the user's own lists (§12.6).

    ``signed_in`` is the saved sign-in the receipt names; ``now`` is fixed by tests.
    """
    private.gate(config, CATEGORY_TODO_WRITE, TOOL)
    moment = now or datetime.now(timezone.utc)

    # Every argument is checked before any request goes out.
    if not isinstance(titles, list) or not 1 <= len(titles) <= TITLES_MAX:
        raise ValueError(f"titles is a list of 1 to {TITLES_MAX} task titles.")
    titles = [private.one_line(t, f"titles[{n}]", TITLE_MAX) for n, t in enumerate(titles)]
    wanted = check_words(task_list, "task_list") if task_list is not None else None
    if not isinstance(reminder, bool):
        raise ValueError("reminder must be true or false.")
    if reminder and (due is None or private.is_date_only(due)):
        raise ValueError(
            "reminder rings at `due`, so due needs a time as well as a date, such as "
            "2026-12-04T09:00."
        )
    if from_message_id is not None and from_event_id is not None:
        raise ValueError("Link the tasks to one source: from_message_id or from_event_id.")
    source_id = from_message_id if from_message_id is not None else from_event_id
    if source_id is not None:
        source_id = validate_graph_id(source_id)
    zone = private.write_zone(config.timezone)
    dated = private.due_time(due, "due", zone, moment) if due is not None else None
    account = private.require_account(signed_in)

    spent = RequestBudget(min(budget.CEILINGS[TOOL], 10 + 2 * len(titles)))
    async with IntentGraph(graph_client.credential, spent) as graph:
        lists = await fetch_all_task_lists(counted(graph_client.sdk_client, spent, graph.limiter))
        chosen = _choose_list(lists, wanted)
        link = None
        if source_id is not None:
            kind = "messages" if from_message_id is not None else "events"
            source = await graph.get(
                f"/me/{kind}/{quote(source_id, safe='')}", {"$select": SOURCE_SELECT}
            )
            link = _link(source, source_id)

        made: list[tuple[str, dict]] = []
        broke: Exception | None = None
        path = f"/me/todo/lists/{quote(chosen.id, safe='')}/tasks"
        for title in titles:
            body: dict[str, Any] = {"title": title}
            if dated is not None:
                body["dueDateTime"] = private.graph_time(dated)
            if reminder:
                body["isReminderOn"] = True
                body["reminderDateTime"] = private.graph_time(dated)
            if link is not None:
                body["linkedResources"] = [link]
            try:
                reply = await graph.write("POST", path, body, ids=False)
            except (OutlookMCPError, *private.AFTER_WRITE_ERRORS) as error:
                if not made:
                    raise  # nothing written: the error is the answer
                broke = error
                break
            made.append((title, reply))

    ops: list[dict] = []
    missing: list[str] = []
    items = []
    for title, reply in made:
        task_id = reply.get("id")
        try:
            if not isinstance(task_id, str):
                raise ValueError("no id")
            ops.append(
                receipts.created(
                    "task",
                    task_id,
                    parent=chosen.id,
                    etag_after=private.etag(reply.get("@odata.etag")),
                )
            )
        except ValueError:
            missing.append(private.NO_ID)
        items.append(
            {
                "kind": "task",
                "id": task_id,
                "list_id": chosen.id,
                "due": dated["local"][:10] if dated else None,
                "status": reply.get("status") or "notStarted",
                "importance": reply.get("importance") or "normal",
                "linked_message_id": from_message_id if link else None,
                "linked_event_id": from_event_id if link else None,
                "why": [why("linked_to_message")] if link and from_message_id else [],
                "warnings": [],
                "agent_wrote": private.agent_wrote(title=title),
                "others_wrote": others_wrote(task_list=chosen.display_name),
            }
        )
    failed = []
    understood: dict = {
        "task_list": chosen.id,
        "due": None
        if dated is None
        else {"value": dated["value"], "local": dated["local"], "zone": zone},
        "reminder": reminder,
        "linked": link is not None,
    }
    if broke is not None:
        code = getattr(broke, "error_code", None)
        failed.append(failure("tasks", "graph_error", code=code, message=str(broke)))
        understood["not_created"] = list(range(len(made), len(titles)))
    return private.answer(
        TOOL,
        "done",
        now=moment,
        understood=understood,
        sections=[section("tasks", items, cap=TITLES_MAX)],
        graph_requests=spent.spent,
        ops=ops,
        signed_in=account,
        missing=missing,
        failed_sections=failed,
    )
