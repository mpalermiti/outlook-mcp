"""The act tools' shared procedure (contracts §5.10): ``outlook_carry_out`` and
``outlook_carry_out_far_reaching`` (§12.8).

An act tool takes a ``plan_id`` and the ``summary`` the person approved, and carries
out exactly the plan the server stored. Nothing else it is sent is trusted.

The steps, in order:

1. **Claim** (``store.claim``, one locked block): find the plan, verify its seal,
   refuse it if running, expired, finished (unless this is a replay of the same
   summary, which returns the stored outcome and acts on nothing), made for another
   sign-in, or one this version can't carry out (``plan_not_built``, §12.8).
2. **Recompute** from the stored items: the summary, refusing any difference
   (``plan_summary_mismatch``) before anything else; the route, refusing a plan meant
   for the other act tool (``plan_wrong_tool``); the needs.
3. **Gate,** before any Graph request: ``read_only``, then each needed category.
   ``outlook_carry_out`` can never need ``mail_send`` or ``mail_rules``, or a setting:
   a plan that would is refused here even if the route check let it through.
   ``outlook_carry_out_far_reaching`` gates ``mail_send`` through a literal
   ``check_sends_mail`` with its own name, so the send scan finds it (§9.4), and a
   setting turned off since the plan was made refuses (``plan_needs_setting``).
4. **Read live state,** recompute the route from it, and refuse a plan it made
   stricter (``plan_changed``). For tidy: one membership listing of the source folder;
   for an override, the sender's override, which must still be as the plan read it.
5. **Write,** in ``$batch``es of 20, in plan order, marking each item in flight just
   before its write. What reaches no one comes first; what keeps acting (a rule or an
   override) last, and only when no earlier item of the run was left unattempted.
   No new batch starts after 45 seconds.
6. **Return** every item's result and a sealed receipt of everything every run of the
   plan did, with a ``cannot_undo`` entry for a rule (§6.1). Nothing is raised once
   anything was written.

``outlook_carry_out`` carries out ``mailbox`` plans: one-time changes to the user's own
mailbox that reach no one and leave nothing acting. ``outlook_carry_out_far_reaching``
carries out ``far_reaching`` ones: a tidy that adds a rule or a Focused Inbox override,
an undo that deletes a rule tidy made (7b step 2), an event that invites people, is on
someone else's calendar, or changes a meeting, and a change, cancellation or answer that
emails someone (``plans.BUILT``; step 3).
"""

from __future__ import annotations

from collections.abc import Awaitable, Callable, Mapping
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import TYPE_CHECKING, Any
from urllib.parse import quote

import httpx

from outlook_mcp.errors import (
    RULE_LIST_DENIED,
    RULE_WRITE_STILL_DENIED,
    AuthRequiredError,
    GraphAPIError,
    PlanRefusedError,
    ReadOnlyError,
)
from outlook_mcp.intents import inbox_rules, plans, receipts, shapes, tidy
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.envelope import build_envelope
from outlook_mcp.intents.resolver import _graph_time
from outlook_mcp.intents.store import STORE, Claim, PlanStore, Replay, item_result
from outlook_mcp.intents.transport import MAX_BATCH, IntentGraph
from outlook_mcp.permissions import (
    CATEGORY_MAIL_RULES,
    CATEGORY_MAIL_SEND,
    check_permission,
    check_sends_mail,
)

if TYPE_CHECKING:
    from outlook_mcp.config import Config

CARRY_OUT = "outlook_carry_out"
CARRY_OUT_FAR_REACHING = "outlook_carry_out_far_reaching"
# What a `mail_send` need with no words of its own would email (never expected: every
# such need `plans.needs` builds names what it does).
_EMAILS = "email the people this plan names"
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

    On ``outlook_carry_out_far_reaching`` (§12.8), in this order: read-only; each
    category but ``mail_send`` (``mail_rules`` included); each ``mail_send`` need
    through the literal ``check_sends_mail`` with this tool's name, so the send scan
    finds it (§9.4) and the refusal says what would be emailed; then a needed setting
    that is off (``mailbox_settings_write``, for a rule), which refuses with
    ``plan_needs_setting``: the plan was made while it was on.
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
        return
    for need in claim.needs:
        if need["category"] != CATEGORY_MAIL_SEND:
            check_permission(config, need["category"], tool)
    for need in claim.needs:
        if need["category"] == CATEGORY_MAIL_SEND:
            check_sends_mail(
                config,
                "outlook_carry_out_far_reaching",
                need["doing"] or _EMAILS,
                emails=need["emails"],
            )
    for setting in claim.needs_settings:
        if not getattr(config, setting, False):
            raise PlanRefusedError("plan_needs_setting", setting=setting)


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
    plan's own received window and selection. Each listed message's id, sender, received
    time, read state, categories and flag (the sender and time so each row is held to
    the selection here too: review of a6a57fc, finding 1); and whether the listing
    reached its end."""
    from outlook_mcp.intents.preconditions import MEMBERSHIP_PAGES, MEMBERSHIP_TOP

    body = await graph.get(
        f"/me/mailFolders/{quote(plan['source_folder_id'], safe='')}/messages",
        {
            "$filter": tidy.membership_filter(plan),
            "$orderby": "receivedDateTime asc",
            "$select": "id,from,receivedDateTime,isRead,categories,flag,parentFolderId",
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


# A rule write refused with 403 (live run on da03f85). The setting is on, or the plan
# couldn't have run (`plan_needs_setting`), so the classic tools' "already asked" text.
RULE_WRITE_DENIED_ITEM = (
    "Graph refused the rule (403), so it was not written. If this sign-in predates "
    "mailbox_settings_write, run `outlook-mcp auth` again, restart and plan again; "
    "outlook_undo with this receipt puts back the messages this run moved."
)
RULE_WRITE_DENIED_NOTE = (
    RULE_WRITE_STILL_DENIED
    + " The messages this run moved stay where they went: outlook_undo with this run's "
    "receipt puts them back, and a new plan, once the sign-in carries the scope, adds "
    "the rule."
)
# A planned message the membership listing shows outside the plan's selection, or
# without what the check needs (review of a6a57fc, finding 1). Server words only.
_OUTSIDE_SELECTION = (
    "Listed now with a folder, sender, received time or state this plan didn't select, so "
    "it was left as it is."
)
_UNCONFIRMED = (
    "Listed without the folder, sender, received time or state needed to check it against "
    "this plan's selection, so it was not touched."
)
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
    """Carry out a tidy plan: one ``ItemResult`` per planned message, then, for a plan
    that keeps acting, one more for its rule or override (number N+1, §12.12).

    What reaches no one goes first: the messages. The rule or override is written last,
    and only when no message of this run was left unattempted (a deadline, a run stopped
    by a 401 or 403, a listing that didn't reach its end): a lasting change never goes
    ahead of a one-time one that didn't happen (§12.8).

    Before any write, what would refuse the whole plan is read: the target folder, an
    override as it is now, and the inbox rules' first page (a mailbox that refuses its
    rules listing refuses the plan with nothing written: review of 9c575ca, B1). A rule
    or override an earlier run left in flight is looked for, never written again (S2)."""
    plan = claim.plan
    ids: list[str] = plan["ids"]
    count = len(ids)
    lasting = plan.get("from_now_on")
    action = plan["action"]
    results: dict[int, dict] = {}

    def result(index: int, status: str, code: str | None = None, message: str | None = None):
        results[index] = item_result_for(claim, index, status, code, message)

    earlier = claim.earlier()
    for index, status in earlier.items():
        result(index, status)
    for index in claim.skip:
        if index not in results:
            result(index, "skipped_by_request")
    todo = claim.todo()
    messages = [index for index in todo if index < count]
    last = lasting is not None and count in todo
    stopped = False
    if todo:
        if action in tidy.MOVES:
            await _check_target(graph, plan)
        override = None
        if last and "override" in lasting:
            # Read before any write: an override the person changed since the plan
            # refuses the whole plan, with nothing written (§12.12).
            override = await _override_now(graph, lasting["override"])
        if last and "rule" in lasting:
            await _rules_readable(graph)
        # Live state can't widen a tidy plan's route, but the check runs for every type.
        claim.check_live_route({})
        if messages:
            stopped = await _write_messages(graph, claim, deadline, messages, result)
        if last:
            unattempted = any(
                r["status"] == "not_attempted" for i, r in results.items() if i < count
            )
            if stopped or unattempted:
                result(count, "not_attempted", "stopped" if stopped else "waits_for_messages")
            elif not deadline.may_start():
                result(count, "not_attempted", "deadline")
            elif "rule" in lasting:
                results[count] = await _write_rule(graph, claim, lasting["rule"])
            else:
                results[count] = await _write_override(graph, claim, lasting["override"], override)
    if lasting is not None and earlier.get(count) == "unknown_outcome":
        # In flight when an earlier run ended: looked for, never written again.
        results[count] = await _look_for_lasting(graph, claim, lasting)
    return [results[index] for index in range(plans.item_count(plan))]


async def _write_messages(
    graph: IntentGraph,
    claim: Claim,
    deadline: plans.ActDeadline,
    todo: list[int],
    result: Callable[..., None],
) -> bool:
    """tidy's messages (§5.11): one membership listing, then the writes in batches.
    Returns whether the run was stopped."""
    plan = claim.plan
    ids: list[str] = plan["ids"]
    action = plan["action"]
    listed, whole = await _membership(graph, plan)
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
        held = tidy.in_selection(
            row,
            plan["selection"],
            action,
            plan["as_of"],
            plan["source_folder_id"],
            membership=True,
        )
        if held is False:
            # Graph listed it, but not as the plan selected it: never acted on.
            result(index, "gone", "outside_selection", _OUTSIDE_SELECTION)
            continue
        if held is None:
            # What the check needs is missing: the stricter reading, and a rule waits.
            result(index, "not_attempted", "selection_unconfirmed", _UNCONFIRMED)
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
    return await send_batches(graph, claim, deadline, work, result)


# ── What keeps acting: a rule or an override (§12.12) ─────────────────────

_OVERRIDE_CHANGED = "the Focused Inbox override for this sender changed since the plan was made"
# Any id: a receipt op is built from the plan before the write, so a write never goes
# out without one; the id Graph gives replaces this one after.
_PROBE_ID = "AQAAAProbe="
# What an item whose outcome stays unknown says, naming the rule by the server's own
# name so the person can find it (review of 9c575ca, S2), and that undo can't reach it:
# no id was confirmed, so the receipt doesn't hold it (review of 3eedbc1, S3).
_RULE_UNKNOWN = (
    "Graph didn't say whether the rule «{name}» was made. It was not sent again, and "
    "outlook_undo can't remove it: look for it in Outlook's inbox rules and delete it "
    "if it's there."
)
# The same for the run, in `understood.rule_unconfirmed`.
RULE_UNCONFIRMED_NOTE = (
    "The rule «{name}» may have been made, but Graph didn't confirm it, so this run's "
    "receipt doesn't hold it and outlook_undo can't remove it. If it is in Outlook's inbox "
    "rules, the person deletes it there."
)
_OVERRIDE_UNKNOWN = (
    "Graph didn't say whether this sender's Focused Inbox setting was changed; it was not "
    "sent again."
)


def _id_of(reply: Mapping[str, Any]) -> str | None:
    try:
        return shapes.check_id(reply.get("id"))
    except ValueError:
        return None


async def _rules_readable(graph: IntentGraph) -> None:
    """The inbox rules' first page, read before any write (review of 9c575ca, B1): some
    personal mailboxes refuse every rules listing (``errors.RULE_LIST_DENIED``), and the
    rule can't be placed after the others without it. A refusal here raises with nothing
    written; a 403 says why in ``RULE_LIST_DENIED``'s words. Read strictly, as every
    rules read is: a page that isn't a listing raises ``RulesListingUnreadable`` before
    any message moves (review of 3eedbc1, N5)."""
    try:
        await inbox_rules.read_first_page(graph)
    except GraphAPIError as error:
        if error.status_code == 403:
            error.action = RULE_LIST_DENIED
        raise


async def _rules_listed(graph: IntentGraph) -> tuple[list[dict], bool, str | None]:
    """The rules listing after a write: never raises (§5.10 step 7). The rows, whether the
    listing reached its end, and, when it failed, a code saying why.

    ``list_rules`` reads strictly: a 200 that isn't a rules listing raises its
    ``GraphAPIError`` (``RulesListingUnreadable``, status 200), caught here as
    ``rules_unreadable``, so it never reads as a whole, empty listing: not as room to
    write the rule, nor, after an unknown outcome, as the rule not being there."""
    try:
        rows, whole = await inbox_rules.list_rules(graph)
    except GraphAPIError as error:
        return [], False, "rules_unreadable_403" if error.status_code == 403 else "rules_unreadable"
    except BudgetExhausted:
        return [], False, OUT_OF_REQUESTS
    except (httpx.HTTPError, ValueError):
        return [], False, "rules_unreadable"
    return rows, whole, None


def _rule_ops(rule: Mapping[str, Any], reply: Mapping[str, Any]) -> list[dict]:
    """``created rule`` from Graph's reply (or the row found), its snapshot the rule as
    Graph holds it; the rule as sent when the reply can't be read that way, or the
    receipt refuses what Graph gave (review N6). Empty when it names no id."""
    made = _id_of(reply)
    if made is None:
        return []
    sent = inbox_rules.as_sent(rule)
    snapshot = inbox_rules.snapshot_of(reply) or sent
    try:
        return [receipts.created("rule", made, snapshot=snapshot)]
    except ValueError:
        return [receipts.created("rule", made, snapshot=sent)]


def _rule_cannot(reply: Mapping[str, Any]) -> list[dict]:
    return [receipts.cannot_undo("rule_acted", _id_of(reply))]


async def _override_now(graph: IntentGraph, override: Mapping[str, Any]) -> tuple[str, Any]:
    """The sender's override as it is now, judged against the plan: ``already_so``;
    ``unlisted`` when it isn't found and the listing didn't reach its end; ``write`` with
    the row to change, or ``None`` to post a new one. One that is neither as planned nor
    as the plan read it (``was``) refuses the plan (``plan_changed``)."""
    row, whole = await inbox_rules.read_override(graph, override["address"])
    if row is None and not whole:
        return "unlisted", None
    now = inbox_rules.classify_as(row)
    if now == override["classify_as"]:
        return "already_so", None
    if now != override["was"]:
        raise PlanRefusedError("plan_changed", changes=_OVERRIDE_CHANGED)
    return "write", row


def _override_snapshot(override: Mapping[str, Any]) -> dict:
    return {
        "address": override["address"],
        "classify_as": override["classify_as"],
        "was": override["was"],
    }


async def _write_override(
    graph: IntentGraph, claim: Claim, override: Mapping[str, Any], found: tuple[str, Any] | None
) -> dict:
    """One write: a PATCH of the sender's override when there is one (Graph refuses a
    second POST for a sender, as the classic tool found), else a POST. Recorded as
    ``created override`` with ``was`` (§12.12), which undo leaves by hand in 7b."""
    index = len(claim.plan["ids"])
    verdict, row = found or ("unlisted", None)
    if verdict == "already_so":
        return item_result_for(claim, index, "already_so")
    if verdict != "write":
        return item_result_for(claim, index, "failed", "overrides_unlisted")
    snapshot = _override_snapshot(override)
    try:
        receipts.created("override", _PROBE_ID, snapshot=snapshot)
    except ValueError:
        return item_result_for(claim, index, "failed", "unrecordable")
    if row is not None:
        existing = _id_of(row)
        if existing is None:
            return item_result_for(claim, index, "failed", "override_unaddressable")
        path, body = inbox_rules.override_path(existing), {"classifyAs": override["classify_as"]}
        method = "PATCH"
    else:
        existing = None
        path = inbox_rules.OVERRIDES
        body = {
            "classifyAs": override["classify_as"],
            "senderEmailAddress": {"address": override["address"]},
        }
        method = "POST"

    def after(reply: Mapping[str, Any]) -> list[dict]:
        made = existing or _id_of(reply)
        return [receipts.created("override", made, snapshot=snapshot)] if made else []

    done, _ = await send_one(
        claim, index, lambda: graph.write(method, path, body, ids=False), after=after
    )
    if done["status"] == "gone":
        # The override was removed between the read and the PATCH: not set, so not
        # finished (review N7). The unit is pending again; a rerun reads it afresh.
        return item_result_for(claim, index, "failed", "override_gone")
    if done["status"] == "unknown_outcome":
        # Read again at once, as a rule is looked for: once every message is done the
        # plan finishes, and a later call only replays (review of 1020309, S-new-1).
        return await _look_for_override(graph, claim, override, done["code"])
    return done


async def _write_rule(graph: IntentGraph, claim: Claim, rule: Mapping[str, Any]) -> dict:
    """List the inbox rules (at most 10 pages), then one POST of the rule asked to go
    after every one of them (§12.12):

    - a listing that fails or doesn't reach its end leaves it unwritten
      (``rules_unreadable``, ``rules_unlisted``) and returns, never raises: messages
      may already have moved (review of 9c575ca, B1);
    - an enabled rule doing the same already is ``already_done``, nothing written;
    - an earlier enabled rule that may stop the rest is named in
      ``understood.rule_may_not_run``;
    - the POST is sent again only after a 429; a 5xx or no answer is looked for at once
      by its name and contents, and recorded when found (S2); never sent again;
    - Graph's reply is held to what was approved and to where it was asked to go, and a
      difference is said in ``understood.rule_stored_unlike_approved`` (S3).

    Recorded as ``created rule`` with Graph's reply, in the plan's terms, as its
    ``snapshot``, and a ``cannot_undo`` entry: a rule may act on mail before it is
    undone."""
    index = len(claim.plan["ids"])
    try:
        receipts.created("rule", _PROBE_ID, snapshot=inbox_rules.as_sent(rule))
        inbox_rules.wire(rule, sequence=1)
    except ValueError:
        return item_result_for(claim, index, "failed", "unrecordable")
    rows, whole, failure = await _rules_listed(graph)
    if failure == OUT_OF_REQUESTS:
        return out_of_requests(claim, index)
    if failure is not None:
        why = "refused to list" if failure.endswith("403") else "couldn't list"
        message = f"Graph {why} the inbox rules, so the rule was not written."
        return item_result_for(claim, index, "failed", "rules_unreadable", message)
    if not whole:
        return item_result_for(claim, index, "failed", "rules_unlisted")
    if any(inbox_rules.same_rule(row, rule) for row in rows):
        return item_result_for(claim, index, "already_done")
    if stops := inbox_rules.stoppers(rows):
        claim.notes["rule_may_not_run"] = inbox_rules.may_not_run(stops)
    sequence = inbox_rules.next_sequence(rows)
    body = inbox_rules.wire(rule, sequence=sequence)

    def after(reply: Mapping[str, Any]) -> list[dict]:
        if parts := inbox_rules.differences(reply, rule, sequence=sequence):
            claim.notes["rule_stored_unlike_approved"] = inbox_rules.stored_unlike(parts)
        return _rule_ops(rule, reply)

    refused: list[int] = []

    async def post() -> Any:
        try:
            return await graph.write("POST", inbox_rules.RULES, body, ids=False)
        except GraphAPIError as error:
            refused.append(error.status_code)
            raise

    done, _ = await send_one(claim, index, post, after=after, cannot=_rule_cannot)
    if done["status"] == "unknown_outcome":
        return await _look_for_rule(graph, claim, rule, done["code"])
    if done["status"] == "failed" and refused == [403]:
        # Live, a sign-in from before `mailbox_settings_write` (MailboxSettings.Read
        # only): the messages moved, then the rule was refused. Say what to do, in the
        # classic rule tools' words; nothing is sent again (live run on da03f85).
        claim.notes["rule_write_denied"] = RULE_WRITE_DENIED_NOTE
        return item_result_for(claim, index, "failed", done["code"], RULE_WRITE_DENIED_ITEM)
    return done


async def _look_for_rule(
    graph: IntentGraph, claim: Claim, rule: Mapping[str, Any], code: str | None
) -> dict:
    """A rule whose POST outcome is unknown, looked for by the server's own name and the
    same contents (§12.12; review of 9c575ca, S2). Found: recorded as made, with its
    snapshot and ``cannot_undo`` entry, so undo can delete it. Not found, or the listing
    unreadable: still ``unknown_outcome``, in flight, never sent again, naming the rule
    and saying that undo can't remove it, in the item and in ``understood.rule_unconfirmed``
    (review of 3eedbc1, S3)."""
    index = len(claim.plan["ids"])
    rows, _, _ = await _rules_listed(graph)
    for row in rows:
        if row.get("displayName") == rule["name"] and inbox_rules.same_rule(row, rule):
            claim.done(index, _rule_ops(rule, row), _rule_cannot(row))
            return item_result_for(claim, index, "done", "found_after_unknown_outcome")
    message = _RULE_UNKNOWN.format(name=rule["name"])
    claim.notes["rule_unconfirmed"] = RULE_UNCONFIRMED_NOTE.format(name=rule["name"])
    return item_result_for(claim, index, "unknown_outcome", code or "no_answer", message)


async def _look_for_override(
    graph: IntentGraph, claim: Claim, override: Mapping[str, Any], code: str | None = None
) -> dict:
    """An override whose write's outcome is unknown, read again, at once and on a rerun:
    as planned now, it is recorded as set (``found_after_unknown_outcome``); anything
    else, a listing that didn't end included, stays ``unknown_outcome`` and is never
    sent again. A sender the person set to Other by hand in those seconds would be
    recorded too (review N-c): harmless while an override is undone by hand."""
    index = len(claim.plan["ids"])
    try:
        row, _ = await inbox_rules.read_override(graph, override["address"])
    except (GraphAPIError, httpx.HTTPError, BudgetExhausted, ValueError):
        row = None
    made = _id_of(row) if isinstance(row, Mapping) else None
    if made is not None and inbox_rules.classify_as(row) == override["classify_as"]:
        op = receipts.created("override", made, snapshot=_override_snapshot(override))
        claim.done(index, [op])
        return item_result_for(claim, index, "done", "found_after_unknown_outcome")
    return item_result_for(claim, index, "unknown_outcome", code or "no_answer", _OVERRIDE_UNKNOWN)


async def _look_for_lasting(graph: IntentGraph, claim: Claim, lasting: Mapping[str, Any]) -> dict:
    """A rerun's rule or override that an earlier run left in flight (§5.6): looked for,
    never written again (review of 9c575ca, S2)."""
    if "rule" in lasting:
        return await _look_for_rule(graph, claim, lasting["rule"], None)
    return await _look_for_override(graph, claim, lasting["override"])


# The call reached its request ceiling (``plans.act_ceiling``). A request is counted before
# it leaves, so one the ceiling refused was never sent, and the item stays to do.
OUT_OF_REQUESTS = "out_of_requests"
NOT_SENT_YET = (
    "This call had made every request it may before this one's turn, so nothing was sent for "
    "it. Call again with the same summary to go on. If that gets no further, plan fewer at "
    "once, or use Outlook."
)


def out_of_requests(claim: Claim, index: int) -> dict:
    return item_result_for(claim, index, "not_attempted", OUT_OF_REQUESTS, NOT_SENT_YET)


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
        except BudgetExhausted:
            # The writes are counted before the envelope leaves: none of them was sent.
            for write in chunk:
                claim.failed(write.index)
                result(write.index, "not_attempted", OUT_OF_REQUESTS, NOT_SENT_YET)
            continue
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


def _safe_code(code: object) -> str | None:
    """A code fit for an ``ItemResult``: plain printable ASCII, at most 120 characters.
    Graph's error code goes through here on every path, so a code ``check_plain`` would
    refuse can never raise after a write (review of 9c575ca, B1)."""
    if not isinstance(code, str) or not code:
        return None
    code = code[:120]
    return code if code.isascii() and code.isprintable() else None


def item_result_for(
    claim: Claim, index: int, status: str, code: str | None = None, message: str | None = None
) -> dict:
    """An ``ItemResult`` for the plan's item ``index`` (from 0), numbered from 1."""
    safe_code = _safe_code(code)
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
    cannot: Callable[[Mapping[str, Any]], list[dict]] | None = None,
    unsure: frozenset[int] = frozenset(),
) -> tuple[dict, bool]:
    """One write of one item, outside a ``$batch``: an event's create or change, a rule
    or an override, and undo's contact, event, task and rule writes (§5.10 step 5).
    Marked in flight first; sent once, and again only after a 429
    (``IntentGraph.write``, ``delete``).

    - done: its receipt ops (``after(reply)``) and ``cannot_undo`` entries
      (``cannot(reply)``), or ``not_in_receipt`` when it should have had an op
      (``records``) and Graph's reply couldn't make it;
    - a 404 is ``gone``; a 412 (``If-Match`` found it changed) is ``failed`` with
      ``changed_since``; any other 4xx is ``failed``, and a 401 or 403 stops the run;
    - a 5xx, no answer, or a 4xx in ``unsure`` (one that can follow a write Graph made)
      is ``unknown_outcome``: it may have happened, so it stays in flight and no rerun
      sends it again;
    - a write the request ceiling refused never left: ``not_attempted``, for the next call.

    Returns the ``ItemResult`` and whether the run should stop.
    """
    claim.start(index)
    try:
        reply = await call()
    except BudgetExhausted:
        claim.failed(index)
        return out_of_requests(claim, index), False
    except GraphAPIError as error:
        status = error.status_code
        if status == 404:
            claim.failed(index)
            return item_result_for(claim, index, "gone", error.error_code, error.message), False
        if status == 412:
            claim.failed(index)
            return item_result_for(claim, index, "failed", "changed_since", error.message), False
        if 400 <= status < 500 and status not in unsure:
            claim.failed(index)
            failed = item_result_for(claim, index, "failed", error.error_code, error.message)
            return failed, status in (401, 403)
        unknown = item_result_for(claim, index, "unknown_outcome", error.error_code, error.message)
        return unknown, False
    except httpx.HTTPError as error:
        return item_result_for(
            claim, index, "unknown_outcome", "no_answer", type(error).__name__
        ), True
    answer = reply if isinstance(reply, Mapping) else {}
    try:
        ops = after(answer)
    except (TypeError, ValueError):
        # Done in Graph whatever the receipt holds: never fail the call after a write.
        ops = []
    try:
        entries = cannot(answer) if cannot is not None else []
    except (TypeError, ValueError):
        entries = []
    claim.done(index, ops, entries)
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
    notes: Mapping[str, str] | None = None,
) -> dict:
    understood = {"plan_id": plan_id, "type": kind, "skip": skip, "replayed": replayed}
    understood.update(notes or {})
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


MAY_BE_DONE = (
    "Graph didn't say whether this was done, so it may have been, with any emails it sends. "
    "It was not sent again: look in Outlook before planning it again."
)


def _cut_short(claim: Claim, before: Mapping[int, str]) -> list[dict]:
    """Every item's result when the ceiling was reached while a plan was being checked:
    what is done, by this call or one before it (``before``, as ``Claim.earlier``), and the
    rest, which nothing was sent for."""
    now, results = claim.earlier(), []
    for index in range(plans.item_count(claim.plan)):
        status = before.get(index) or now.get(index)
        if index not in before and status == "already_done":
            status = "done"
        if status is None and index in claim.skip:
            status = "skipped_by_request"
        if status is None:
            results.append(out_of_requests(claim, index))
        else:
            message = MAY_BE_DONE if status == "unknown_outcome" else None
            results.append(item_result_for(claim, index, status, message=message))
    return results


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
    if tool not in plans.ROUTE_OF_TOOL:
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
        try:
            # The claim refused a plan this version can't carry out; checked again here,
            # before the gates and any request, rather than trust one check (§12.8).
            plans.check_built(claim.plan)
            gate(claim, config, tool)
            runner = RUNNERS.get(claim.plan["type"])
            if runner is None:
                raise PlanRefusedError("plan_not_built", what=plans.not_built_what(claim.plan))
            spent = RequestBudget(plans.act_ceiling(claim.plan))
            before = claim.earlier()
            async with IntentGraph(graph_client.credential, spent) as graph:
                try:
                    items = await runner(graph, claim, deadline or plans.ActDeadline())
                except BudgetExhausted:
                    # While checking the plan: a write that meets the ceiling is an item's
                    # result (`send_one`, `send_batches`), and never raises.
                    items = _cut_short(claim, before)
        except PlanRefusedError as refusal:
            # A refusal of a plan an earlier call carried out in part never says nothing
            # was done (§11.1; review of 9c575ca, N8): reruns are routine for far-reaching
            # plans, whose rule waits for every message.
            raise refusal.again(partly=claim.partly) from None
        ops, cannot = claim.ops(), claim.cannot()
        made = None
        if ops or cannot:
            made = receipts.build_receipts(
                from_tool=tool,
                run=claim.plan_id,
                made=moment,
                account=claim.plan["account"],
                id_family=receipts.id_family_now(),
                ops=ops,
                cannot=cannot,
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
            notes=claim.notes,
        )
    finally:
        claim.release()
