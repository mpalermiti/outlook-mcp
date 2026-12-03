"""The act tools' shared procedure (contracts §5.10), and ``outlook_carry_out``.

An act tool takes a ``plan_id`` and the ``summary`` the person approved, and carries
out exactly the plan the server stored. Nothing else it is sent is trusted.

The steps, in order:

1. **Claim** (``store.claim``, one locked block): find the plan, verify its seal,
   refuse it if running, expired, finished (unless this is a replay of the same
   summary, which returns the stored outcome and acts on nothing) or made for another
   sign-in.
2. **Recompute** from the stored items: the summary, refusing any difference
   (``plan_summary_mismatch``) before anything else; the route, refusing a plan meant
   for the other act tool (``plan_wrong_tool``); the needs.
3. **Gate,** before any Graph request: ``read_only``, then each needed category. This
   tool can never need ``mail_send`` or ``mail_rules``, or a setting: a plan that
   would is refused here even if the route check let it through.
4. **Read live state,** recompute the route from it, and refuse a plan it made
   stricter (``plan_changed``). For tidy: one membership listing of the source folder.
5. **Write,** in ``$batch``es of 20, in plan order, marking each item in flight just
   before its write. No new batch starts after 45 seconds.
6. **Return** every item's result and a sealed receipt of everything every run of the
   plan did. Nothing is raised once anything was written.

``outlook_carry_out`` carries out ``mailbox`` plans only: one-time changes to the
user's own mailbox that reach no one and leave nothing acting. In this version that
is tidy (§5.4); the far-reaching tool is a later version's.
"""

from __future__ import annotations

from collections.abc import Awaitable, Callable, Mapping
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import TYPE_CHECKING, Any
from urllib.parse import quote

import httpx

from outlook_mcp.errors import (
    AuthRequiredError,
    GraphAPIError,
    PlanRefusedError,
    ReadOnlyError,
)
from outlook_mcp.intents import plans, receipts, shapes, tidy
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.envelope import build_envelope
from outlook_mcp.intents.resolver import _graph_time
from outlook_mcp.intents.store import STORE, Claim, PlanStore, Replay, item_result
from outlook_mcp.intents.transport import MAX_BATCH, IntentGraph
from outlook_mcp.permissions import CATEGORY_MAIL_RULES, CATEGORY_MAIL_SEND, check_permission

if TYPE_CHECKING:
    from outlook_mcp.config import Config

CARRY_OUT = "outlook_carry_out"
# What `outlook_carry_out` may never need: anything that reaches people or keeps acting.
_NEVER_ON_THE_MAILBOX_ROUTE = frozenset({CATEGORY_MAIL_SEND, CATEGORY_MAIL_RULES})
OUTCOMES = ("carried_out", "partly_carried_out")


def _now() -> datetime:
    return datetime.now(timezone.utc).replace(microsecond=0)


# ── Step 3: the gates ─────────────────────────────────────────────────────


def gate(claim: Claim, config: Config, tool: str) -> None:
    """§5.10 step 3, before any Graph request: read-only, then every needed category.

    The needs are the ones ``claim`` computed from the stored items, never a stored
    list. On ``outlook_carry_out`` a need for ``mail_send`` or ``mail_rules``, or for a
    setting, means the plan reaches people or keeps acting: the route check refused
    that already, and this refuses it again rather than trust one check.
    """
    if config.read_only:
        raise ReadOnlyError(tool)
    if tool == CARRY_OUT:
        far = [n for n in claim.needs if n["category"] in _NEVER_ON_THE_MAILBOX_ROUTE]
        if far or claim.needs_settings:
            raise PlanRefusedError(
                "plan_wrong_tool",
                effect=plans._EFFECT[plans.FAR_REACHING],
                tool=plans.ACT_TOOLS[plans.FAR_REACHING],
            )
    for need in claim.needs:
        check_permission(config, need["category"], tool)


# ── tidy (§5.4, §5.10 steps 4-5, §5.11) ───────────────────────────────────


def _flag_of(row: Mapping[str, Any], zone: str) -> dict | None:
    """A message's flag as a receipt records it (§6.1), or ``None`` when a date on it
    can't be read: such a message isn't written, since undo couldn't put it back."""
    flag = row.get("flag") if isinstance(row.get("flag"), Mapping) else {}
    status = flag.get("flagStatus") or "notFlagged"
    if status not in shapes.FLAG_STATUSES:
        return None
    found: dict[str, Any] = {"status": status}
    for key, graph_key in (("start", "startDateTime"), ("due", "dueDateTime")):
        value = flag.get(graph_key)
        if value is None:
            found[key] = None
            continue
        moment = _graph_time(value)
        if moment is None:
            return None
        found[key] = shapes.when_at(moment, zone)
    return found


def _categories_of(row: Mapping[str, Any]) -> list[str]:
    value = row.get("categories")
    return [c for c in value if isinstance(c, str)] if isinstance(value, list) else []


def _already_so(action: str, row: Mapping[str, Any], plan: Mapping[str, Any]) -> bool:
    """Whether a message already is what the plan would make it (no write, no receipt)."""
    if action == "mark_read":
        return row.get("isRead") is True
    if action == "mark_unread":
        return row.get("isRead") is False
    if action == "categorize":
        wanted = plan["target"]["category"].casefold()
        return any(c.casefold() == wanted for c in _categories_of(row))
    flag = row.get("flag") if isinstance(row.get("flag"), Mapping) else {}
    status = flag.get("flagStatus") or "notFlagged"
    if action == "flag":
        return status == "flagged"
    if action == "unflag":
        return status == "notFlagged"
    return False


def _write_for(plan: Mapping[str, Any], message_id: str, row: Mapping[str, Any]) -> dict:
    """The one request that carries out ``plan``'s action on one message."""
    url = f"/me/messages/{quote(message_id, safe='')}"
    action = plan["action"]
    if action in tidy.MOVES:
        return {
            "method": "POST",
            "url": url + "/move",
            "body": {"destinationId": plan["target"]["folder_id"]},
        }
    if action in ("mark_read", "mark_unread"):
        body: dict[str, Any] = {"isRead": action == "mark_read"}
    elif action == "categorize":
        body = {"categories": [*_categories_of(row), plan["target"]["category"]]}
    else:
        body = {"flag": {"flagStatus": "flagged" if action == "flag" else "notFlagged"}}
    return {"method": "PATCH", "url": url, "body": body}


def _op_before(plan: Mapping[str, Any], message_id: str, row: Mapping[str, Any]) -> Any:
    """What the receipt will record for a PATCH, built **before** the write: a message
    whose state can't be recorded is not written (undo must be able to put it back).
    For a move the op needs the id the move returns, so it is built after."""
    action = plan["action"]
    if action in tidy.MOVES:
        return None
    if action in ("mark_read", "mark_unread"):
        was = row.get("isRead")
        return receipts.read_state(message_id, was=was, now=action == "mark_read")
    if action == "categorize":
        was = _categories_of(row)
        return receipts.categories(
            "message", message_id, was=was, now=[*was, plan["target"]["category"]]
        )
    was = _flag_of(row, plan["zone"])
    if was is None:
        raise ValueError("the message's flag can't be recorded")
    status = "flagged" if action == "flag" else "notFlagged"
    return receipts.flag(message_id, was=was, now={"status": status, "start": None, "due": None})


def _op_after(plan: Mapping[str, Any], reply: Mapping[str, Any]) -> dict | None:
    """A move's receipt op, naming the id the move returned (§6.1)."""
    body = reply.get("body") if isinstance(reply.get("body"), Mapping) else {}
    moved = body.get("id")
    try:
        if plan["action"] == "delete":
            return receipts.deleted(moved, plan["source_folder_id"])
        return receipts.moved(moved, plan["source_folder_id"], plan["target"]["folder_id"])
    except (ValueError, TypeError):
        return None


async def _membership(graph: IntentGraph, plan: Mapping[str, Any]) -> tuple[dict[str, dict], bool]:
    """§5.11: one listing of the source folder, at most 2 pages of 1,000, bounded by the
    plan's own received window and selection. Each listed message's id, read state,
    categories and flag; and whether the listing reached its end."""
    from outlook_mcp.intents.preconditions import MEMBERSHIP_PAGES, MEMBERSHIP_TOP

    body = await graph.get(
        f"/me/mailFolders/{quote(plan['source_folder_id'], safe='')}/messages",
        {
            "$filter": tidy.membership_filter(plan),
            "$orderby": "receivedDateTime asc",
            "$select": "id,isRead,categories,flag",
            "$top": MEMBERSHIP_TOP,
        },
    )
    listed: dict[str, dict] = {}
    for page_number in range(MEMBERSHIP_PAGES):
        for row in body.get("value") or []:
            if isinstance(row, dict) and isinstance(row.get("id"), str):
                listed[row["id"]] = row
        link = body.get("@odata.nextLink")
        if not link:
            return listed, True
        if page_number + 1 < MEMBERSHIP_PAGES:
            body = await graph.follow(link)
    return listed, False


async def _check_target(graph: IntentGraph, plan: Mapping[str, Any]) -> None:
    """§5.11's last row: read the target folder again before the first write, and refuse
    (``plan_changed``) if it is gone, renamed or moved, into Deleted Items say, since the
    plan was made: the summary named it where it was (review S1)."""
    try:
        known = await tidy.well_known_ids(graph)
        now = await tidy.read_folder(graph, plan["target"]["folder_id"], known)
    except GraphAPIError as error:
        if error.status_code == 404:
            raise PlanRefusedError("plan_changed", changes=_TARGET_GONE) from None
        raise
    except ValueError:
        # The walk couldn't reach the top: where the folder is now is unknown (R2-1).
        raise PlanRefusedError("plan_changed", changes=_TARGET_UNKNOWN) from None
    if now != plan["target"]:
        raise PlanRefusedError("plan_changed", changes=_TARGET_MOVED)


_TARGET_GONE = "the folder this plan moves mail to is gone"
_TARGET_MOVED = "the folder this plan moves mail to was renamed, moved or deleted"
_TARGET_UNKNOWN = "where the folder this plan moves mail to sits can no longer be told"


def _graph_code(reply: Mapping[str, Any]) -> tuple[str | None, str | None]:
    body = reply.get("body") if isinstance(reply.get("body"), Mapping) else {}
    error = body.get("error") if isinstance(body.get("error"), Mapping) else {}
    code = error.get("code")
    message = error.get("message")
    return (
        code if isinstance(code, str) and code.isascii() and code.isprintable() else None,
        message if isinstance(message, str) else None,
    )


async def run_tidy(graph: IntentGraph, claim: Claim, deadline: plans.ActDeadline) -> list[dict]:
    """Carry out a tidy plan's messages; one ``ItemResult`` per planned message."""
    plan = claim.plan
    ids: list[str] = plan["ids"]
    action = plan["action"]
    results: dict[int, dict] = {}

    def result(index: int, status: str, code: str | None = None, message: str | None = None):
        results[index] = item_result_for(claim, index, status, code, message)

    for index, earlier in claim.earlier().items():
        result(index, earlier)
    for index in claim.skip:
        if index not in results:
            result(index, "skipped_by_request")
    todo = claim.todo()
    if todo:
        if action in tidy.MOVES:
            await _check_target(graph, plan)
        listed, whole = await _membership(graph, plan)
        # Live state can't widen a tidy plan's route, but the check runs for every type.
        claim.check_live_route({})
        work: list[Write] = []
        for index in todo:
            row = listed.get(ids[index])
            if row is None:
                # Not in the folder, or no longer matching: never touched. A blind move
                # would undo the person's own filing (§5.11).
                if whole:
                    result(index, "gone", "not_in_folder")
                else:
                    result(index, "not_attempted", "membership_unconfirmed")
                continue
            if _already_so(action, row, plan):
                result(index, "already_so")
                continue
            try:
                op = _op_before(plan, ids[index], row)
            except ValueError:
                result(index, "failed", "unrecordable")
                continue
            work.append(
                Write(
                    index,
                    _write_for(plan, ids[index], row),
                    op,
                    lambda reply: _op_after(plan, reply),
                )
            )
        await send_batches(graph, claim, deadline, work, result)
    return [results[index] for index in range(len(ids))]


@dataclass(frozen=True)
class Write:
    """One message write for ``send_batches``: the item, its request (a move or a PATCH
    of ``/me/messages/{id}``), the receipt op built before it (a PATCH's), or how to
    build one from Graph's reply (a move's, which names the id it returned)."""

    index: int
    request: dict
    op: Any
    after: Callable[[Mapping[str, Any]], Any] | None = None


async def send_batches(
    graph: IntentGraph,
    claim: Claim,
    deadline: plans.ActDeadline,
    work: list[Write],
    result: Callable[..., None],
    *,
    stopped: bool = False,
) -> bool:
    """Send message writes in ``$batch``es of 20, in order (§5.10 step 5), each item
    marked in flight first and recorded as its reply arrives (review S3); only a 429 is
    sent again (S4). No new batch starts after the deadline, or after a 401 or 403.
    Returns whether the run was stopped."""

    def record(write: Write, reply: Mapping[str, Any]) -> bool:
        """One write's answer, into the store and the results; True to stop the run."""
        index = write.index
        status = reply.get("status") if isinstance(reply.get("status"), int) else 0
        code, message = _graph_code(reply)
        if 200 <= status < 300:
            done_op = write.op
            if done_op is None and write.after is not None:
                done_op = write.after(reply)
            claim.done(index, [done_op] if done_op is not None else [])
            result(index, "done", None if done_op else "not_in_receipt")
        elif status == 404:
            claim.failed(index)
            result(index, "gone", code or "not_found", message)
        elif 400 <= status < 500:
            # Definite: nothing ran (a 429 here is one the deadline left no time to
            # wait for). A rerun takes it.
            claim.failed(index)
            result(index, "failed", code, message)
            # A 401 or 403 stops the run (§5.10 step 6).
            return status in (401, 403)
        else:
            # A 5xx or no answer: it may have happened. It stays in flight, so a rerun
            # reports it and never writes it again (review S4: nothing replays it).
            result(index, "unknown_outcome", code or "no_answer", message)
        return False

    for first in range(0, len(work), MAX_BATCH):
        chunk = work[first : first + MAX_BATCH]
        if stopped or not deadline.may_start():
            for write in chunk:
                result(write.index, "not_attempted", "stopped" if stopped else "deadline")
            continue
        for write in chunk:
            claim.start(write.index)
        answered: set[int] = set()

        def on_reply(n: int, reply: dict, final: bool, chunk=chunk, answered=answered):
            # Recorded as each reply arrives, before any wait for a throttled write, so
            # a call cancelled while waiting keeps every write that ran (review S3).
            nonlocal stopped
            if not final:
                claim.failed(chunk[n].index)  # a 429 ran nothing; it is sent again
                return
            answered.add(n)
            stopped = record(chunk[n], reply) or stopped

        def on_resend(ns: list[int], chunk=chunk):
            for n in ns:
                claim.start(chunk[n].index)

        try:
            await graph.batch_write(
                [write.request for write in chunk],
                may_wait=lambda seconds: seconds < deadline.left(),
                on_reply=on_reply,
                on_resend=on_resend,
            )
        except GraphAPIError as error:
            # The whole envelope failed. A 4xx ran nothing; anything else may have.
            definite = 400 <= error.status_code < 500
            for n, write in enumerate(chunk):
                if n in answered:
                    continue
                if definite:
                    claim.failed(write.index)
                    result(write.index, "failed", error.error_code, error.message)
                else:
                    result(write.index, "unknown_outcome", error.error_code, error.message)
            stopped = stopped or definite
            continue
        except httpx.HTTPError as error:
            # No answer (a timeout, a dropped connection): any of it may have run.
            for n, write in enumerate(chunk):
                if n not in answered:
                    result(write.index, "unknown_outcome", "no_answer", type(error).__name__)
            stopped = True
            continue
    return stopped


def item_result_for(
    claim: Claim, index: int, status: str, code: str | None = None, message: str | None = None
) -> dict:
    """An ``ItemResult`` for the plan's item ``index`` (from 0), numbered from 1."""
    safe_code = code[:120] if code else None
    return item_result(
        index + 1, plans.item_ref(claim.plan, index), status, code=safe_code, message=message
    )


async def send_one(
    claim: Claim,
    index: int,
    call: Callable[[], Awaitable[Any]],
    *,
    after: Callable[[Mapping[str, Any]], list[dict]],
    records: bool = True,
) -> tuple[dict, bool]:
    """One write of one item, outside a ``$batch``: an event's create or change, and
    undo's contact, event and task writes (§5.10 step 5). Marked in flight first; sent
    once, and again only after a 429 (``IntentGraph.write``, ``delete``).

    - done: its receipt ops (``after(reply)``), or ``not_in_receipt`` when it should
      have had one (``records``) and Graph's reply couldn't make it;
    - a 404 is ``gone``; a 412 (``If-Match`` found it changed) is ``failed`` with
      ``changed_since``; any other 4xx is ``failed``, and a 401 or 403 stops the run;
    - a 5xx or no answer is ``unknown_outcome``: it may have happened, so it stays in
      flight and no rerun sends it again.

    Returns the ``ItemResult`` and whether the run should stop.
    """
    claim.start(index)
    try:
        reply = await call()
    except GraphAPIError as error:
        status = error.status_code
        if status == 404:
            claim.failed(index)
            return item_result_for(claim, index, "gone", error.error_code, error.message), False
        if status == 412:
            claim.failed(index)
            return item_result_for(claim, index, "failed", "changed_since", error.message), False
        if 400 <= status < 500:
            claim.failed(index)
            failed = item_result_for(claim, index, "failed", error.error_code, error.message)
            return failed, status in (401, 403)
        unknown = item_result_for(claim, index, "unknown_outcome", error.error_code, error.message)
        return unknown, False
    except httpx.HTTPError as error:
        return item_result_for(
            claim, index, "unknown_outcome", "no_answer", type(error).__name__
        ), True
    ops = after(reply if isinstance(reply, Mapping) else {})
    claim.done(index, ops)
    return item_result_for(
        claim, index, "done", None if ops or not records else "not_in_receipt"
    ), False


# How each plan type is carried out. tidy's is here; schedule and undo add theirs when
# their modules load (`register_runner`), as their plan types register in `plans.KINDS`.
RUNNERS: dict[str, Callable[..., Awaitable[list[dict]]]] = {"tidy": run_tidy}


def register_runner(kind: str, runner: Callable[..., Awaitable[list[dict]]]) -> None:
    """Add a plan type's runner, once."""
    if kind not in plans.PLAN_TYPES or kind in RUNNERS:
        raise ValueError(f"no second runner for {kind!r}")
    RUNNERS[kind] = runner


# ── The procedure ─────────────────────────────────────────────────────────


def _envelope(
    tool: str,
    *,
    outcome: str,
    moment: datetime,
    plan_id: str,
    kind: str | None,
    skip: object,
    items: list[dict],
    made: list[dict] | None,
    requests: int,
    replayed: bool,
) -> dict:
    understood = {"plan_id": plan_id, "type": kind, "skip": skip, "replayed": replayed}
    env = build_envelope(
        tool=tool,
        outcome=outcome,
        as_of=moment,
        understood=understood,
        sections=[],
        failed_sections=[],
        graph_requests=requests,
        next=[],
        trim=False,
    )
    env["partial"] = outcome != "carried_out"
    env["items"] = items
    env["receipt"] = made[0] if made else None
    if made and len(made) > 1:
        env["receipt_more"] = made[1:]
    return env


async def carry_out(
    graph_client: Any,
    *,
    tool: str,
    summary: object,
    plan_id: object,
    skip: object,
    config: Config,
    account: str | None,
    now: datetime | None = None,
    plan_store: PlanStore | None = None,
    deadline: plans.ActDeadline | None = None,
) -> dict:
    """§5.10: carry out the stored plan ``plan_id`` exactly as ``summary`` reads."""
    if tool not in plans.BUILT_ACT_TOOLS:
        raise ValueError(f"{tool} is not an act tool this version carries plans out with")
    plan_store = plan_store if plan_store is not None else STORE
    moment = now or _now()
    if not account:
        raise AuthRequiredError()
    held = plan_store.claim(plan_id, tool=tool, summary=summary, account=account, skip=skip)
    if isinstance(held, Replay):
        return _envelope(
            tool,
            outcome=held.outcome,
            moment=moment,
            plan_id=str(plan_id),
            kind=None,
            skip=skip,
            items=held.items,
            made=held.receipts,
            requests=0,
            replayed=True,
        )
    claim = held
    try:
        gate(claim, config, tool)
        runner = RUNNERS.get(claim.plan["type"])
        if runner is None:
            raise PlanRefusedError(
                "plan_wrong_tool",
                effect=plans._EFFECT[plans.route(claim.plan)],
                tool=plans.ACT_TOOLS[plans.route(claim.plan)],
            )
        spent = RequestBudget(plans.act_ceiling(claim.plan))
        async with IntentGraph(graph_client.credential, spent) as graph:
            try:
                items = await runner(graph, claim, deadline or plans.ActDeadline())
            except BudgetExhausted:  # pragma: no cover - the ceiling covers every request
                raise ValueError("The plan used up its request ceiling.") from None
        ops = claim.ops()
        made = None
        if ops:
            made = receipts.build_receipts(
                from_tool=tool,
                run=claim.plan_id,
                made=moment,
                account=claim.plan["account"],
                id_family=receipts.id_family_now(),
                ops=ops,
            )
        outcome = claim.finish(items, made)
        return _envelope(
            tool,
            outcome=outcome,
            moment=moment,
            plan_id=claim.plan_id,
            kind=claim.plan["type"],
            skip=skip,
            items=items,
            made=made,
            requests=spent.spent,
            replayed=False,
        )
    finally:
        claim.release()
