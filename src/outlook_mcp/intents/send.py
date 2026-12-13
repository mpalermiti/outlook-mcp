"""``outlook_send``: send one draft ``outlook_compose`` made, exactly as its summary reads.

Contracts §9.3 and §12.7. The tool takes only ``summary`` and ``handle`` (amendment
P-UI1; the handle decided after P-UI1's run): the recipients, subject, files, send time
and a check of the text are lines of the summary, which compose returned as
``ready_to_send`` with the handle, 22 random characters standing for the draft's id in
this process (``draft_summary.HANDLES``). The server reads the
draft again, recomputes the summary (``draft_summary``) and refuses any difference,
so what the person approved is what goes. It is the act tool for sending: marked
destructive, gated on ``mail_send`` as the classic sends are.

The steps:

1. **Gates,** before any request: ``read_only``, then a literal
   ``check_permission(config, CATEGORY_MAIL_SEND, "outlook_send")`` (the send scan finds
   it, §9.4), then the arguments and the saved sign-in. Then the handle: one this run's
   compose didn't hand to this account, or one past its 15 minutes, is
   ``not_composed``. Every step below runs on the draft it stands for.
2. **Claim** the draft, in one synchronous block before the first ``await``: a draft a
   call in this process is already sending is refused (``send_in_progress``), and a
   ``finally`` lets it go whatever happens. Two calls on one draft in one server, a
   client's retry or an agent's parallel calls, can't both pass (review of #309, B1).
   Two servers on one mailbox are left to the mark and to Graph (P-S2).
3. **Read,** in one unordered ``$batch`` with the body as HTML: the draft and its
   hidden properties, its files, Drafts' id and the sent table's first page; then the
   sent table's other pages and Q7 for up to five recipients it doesn't hold.
4. **Check**, in §9.3's order, each a ``SendMismatchError`` before any write: in
   Drafts and a draft (``not_a_draft``), compose's seal (``not_composed``), no mark
   (``send_in_progress``), sendable (``not_sendable``), showable whole
   (``send_unshowable``), and the summary equal to the one recomputed
   (``send_mismatch``, naming only which parts differ).
5. **Mark** it: one PATCH sets ``IntentSend`` to a random value and the time.
6. **Read again,** the draft and its files: a PATCH's reply carries neither the
   property it set nor the files. The mark must be this call's, and the summary
   recomputed from this read must still equal ``summary``; otherwise this call's mark
   is taken off and the send refused. One request is left between that read and the
   send: ``/send`` takes no ``If-Match`` (§18).
7. **Send:** one POST through ``IntentGraph.send_once``, sent once whatever comes back
   (review of #311, S1). A 429 takes the mark off and refuses (``throttled``, with the
   Retry-After as information): nothing in the call waits, and the next call reads and
   checks the draft again, so an edit made while Graph throttled is never sent unseen.
   Any other 4xx takes the mark off; a 5xx, a 404, a 408 or no answer leaves it and says
   the message may have gone (``MESSAGE_MAY_HAVE_BEEN_SENT``).

Whenever the send certainly didn't go and this call's mark can't be taken off, or can't
be confirmed as this call's, this run remembers it (``_UNSENT``), so a later call here
replaces it and goes on through every check (review of #311, R2-1, R2-3). The only mark
nothing replaces is one on a send whose outcome is unknown.
8. **Answer** ``sent``, or ``scheduled`` for a draft holding a send time, with a receipt
   whose one ``cannot_undo`` entry is the send: a sent message can't be taken back.

At most 16 counted requests, under a ceiling of 17 (§9.3).
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any

import httpx

from outlook_mcp.errors import (
    MESSAGE_MAY_HAVE_BEEN_SENT,
    GraphAPIError,
    SendMismatchError,
    retry_after_of,
    wrap_http_status_error,
)
from outlook_mcp.intents import budget, private, receipts
from outlook_mcp.intents import draft_summary as drafts
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.envelope import build_envelope, utc
from outlook_mcp.intents.resolver import open_lookup
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.permissions import CATEGORY_MAIL_SEND, check_permission

TOOL = "outlook_send"
OUTCOMES = ("sent", "scheduled")
# Held back from the reads for what follows the mark: its PATCH, the read again (2),
# the send, and a PATCH taking the mark off.
AFTER_MARK = 5
# Drafts a call in this process is sending: ids only, in memory, action state (§0).
_SENDING: set[str] = set()
# Drafts this server certainly did not send, whose mark it could not take off or could
# not confirm as its own (a throttled or failed PATCH or read after it): draft id to the
# mark this server wrote. A later call in this run that reads exactly that mark treats
# it as none and goes on through every check (review of #311, R2-1). Another server's
# mark never matches it. Ids and random values only, in memory, action state (§0);
# the oldest is dropped past `_UNSENT_MAX`, and that draft then answers
# `send_in_progress`. After a restart the draft's seal no longer verifies anyway, so it
# is `not_composed`: make it again with compose, or the person sends it from Outlook.
_UNSENT: dict[str, str] = {}
_UNSENT_MAX = 256

UNTIL_THEN = "Until then, the person can still stop it by deleting it in Outlook."
NOTHING_SENT = "Nothing was sent."
_TRANSPORT_ERRORS = (httpx.HTTPError, TimeoutError)


def _now() -> datetime:
    return datetime.now(timezone.utc).replace(microsecond=0)


async def send(
    graph_client: Any,
    *,
    summary: object,
    handle: object,
    config: Any,
    signed_in: str | None,
    now: datetime | None = None,
) -> dict:
    """§9.3: send the draft ``handle`` stands for exactly as ``summary`` reads, or refuse."""
    check_permission(config, CATEGORY_MAIL_SEND, "outlook_send")
    given = drafts.summary_argument(summary)
    if not drafts.is_handle(handle):
        raise ValueError("handle must be ready_to_send.handle from outlook_compose, unchanged.")
    assert isinstance(handle, str)
    account = private.require_account(signed_in)
    moment = now or _now()
    # The handle and the claim: one synchronous block, before the first await (review
    # of #309, B1). The claim is the draft's, so two handles to one draft send once.
    draft_id = drafts.HANDLES.draft_for(handle, account, moment)
    if draft_id is None:
        raise SendMismatchError("not_composed")
    if draft_id in _SENDING:
        raise SendMismatchError("send_in_progress")
    _SENDING.add(draft_id)
    try:
        return await _send(graph_client, given, draft_id, config, account, moment)
    finally:
        _SENDING.discard(draft_id)


def _view(row: object, files: object, drafts_id: str | None) -> drafts.Draft:
    """The draft as read, or ``not_a_draft``; a failed read of its files is raised."""
    why = drafts.not_a_draft(row, drafts_id)
    if why is not None:
        raise SendMismatchError("not_a_draft", why=why)
    if isinstance(files, GraphAPIError):
        raise files
    assert isinstance(row, dict) and isinstance(files, dict)
    return drafts.read_draft(row, files)


def _not_sent(error: GraphAPIError, note: str) -> GraphAPIError:
    """``error`` with ``note`` after its hint: what this call left behind."""
    action = f"{error.action} {note}" if error.action else note
    return GraphAPIError(error.status_code, error.error_code, error.message, action=action)


async def _take_off(graph: IntentGraph, path: str) -> bool:
    """Take this call's mark off the draft; False when the PATCH fails."""
    try:
        await graph.write("PATCH", path, drafts.marker_body(""))
    except (GraphAPIError, BudgetExhausted, *_TRANSPORT_ERRORS):
        return False
    return True


def _remember_unsent(draft_id: str, marker: str) -> None:
    """Note that ``draft_id`` carries this server's ``marker`` on a send that didn't go."""
    _UNSENT.pop(draft_id, None)
    _UNSENT[draft_id] = marker
    while len(_UNSENT) > _UNSENT_MAX:
        _UNSENT.pop(next(iter(_UNSENT)))


async def _unmark(graph: IntentGraph, path: str, draft_id: str, marker: str) -> None:
    """The send certainly didn't go and the mark is this call's: take it off, and when
    Graph refuses that too (throttled, as it often is right after a 429), remember it,
    so a later call in this run can still send (review of #311, R2-1)."""
    if not await _take_off(graph, path):
        _remember_unsent(draft_id, marker)


async def _send(
    graph_client: Any,
    given: list[str],
    draft_id: str,
    config: Any,
    account: str,
    moment: datetime,
) -> dict:
    zone = private.write_zone(config.timezone)
    ceiling = budget.CEILINGS[TOOL]
    spent = RequestBudget(ceiling - AFTER_MARK)
    path = drafts.draft_path(draft_id)
    # Nothing in a send waits on a Retry-After, and nothing is sent again after one: a
    # throttled request comes back as its 429 and the call refuses (review of #311, S1).
    async with open_lookup(
        graph_client, spent, now=moment, zone=zone, signed_in=account, wait_when_throttled=False
    ) as lookup:
        graph = lookup.graph
        # Step 3: read. Step 4: check, before any write.
        try:
            row, files, folder = await lookup.get_many_with_sent_table(
                [*drafts.draft_reads(draft_id), drafts.DRAFTS_READ], ids=False, prefer=drafts.HTML
            )
            drafts_id = drafts.drafts_folder(folder)
            draft = _view(row, files, drafts_id)
            # A mark this server left on a send that certainly didn't go is no mark.
            stale = _UNSENT.get(draft_id)
            drafts.check(draft, account=account, draft_id=draft_id, now=moment, stale=stale)
            table = await lookup.sent_table()
            unknown = drafts.unknown_recipients(draft.recipients, table)
            letters = await drafts.letters_to(graph, unknown[: drafts.LETTERS_CHECKED], strict=True)
        except BudgetExhausted:  # pragma: no cover - the ceiling covers every read
            raise ValueError(
                "outlook_send used up its Graph requests before sending. Nothing was sent."
            ) from None
        except GraphAPIError as error:
            if error.status_code == 429:
                raise SendMismatchError("throttled", retry_after=error.retry_after) from None
            raise
        expected = drafts.summarize(draft, table, letters, zone=zone, account=account)
        drafts.mismatch(given, expected)

        # Step 5: the mark. What is held back from the reads is spent from here.
        spent.limit = ceiling
        marker = drafts.new_marker(moment)
        try:
            await graph.write("PATCH", path, drafts.marker_body(marker))
        except GraphAPIError as error:
            if error.status_code == 429:  # not taken: no mark to take off
                raise SendMismatchError("throttled", retry_after=error.retry_after) from None
            if not 400 <= error.status_code < 500:
                _remember_unsent(draft_id, marker)  # it may have landed; nothing was sent
            raise _not_sent(error, NOTHING_SENT) from None
        except _TRANSPORT_ERRORS as error:
            _remember_unsent(draft_id, marker)
            raise GraphAPIError(
                0,
                "NoAnswer",
                f"Graph gave no answer to marking the draft ({type(error).__name__}).",
                action=NOTHING_SENT,
            ) from None
        # The stale mark, if any, is overwritten by this call's.
        _UNSENT.pop(draft_id, None)

        # Step 6: read again, and take this call's mark off on any difference.
        row = files = None
        try:
            row, files = await graph.get_many(
                drafts.draft_reads(draft_id), ids=False, prefer=drafts.HTML
            )
            again = _view(row, files, drafts_id)
        except SendMismatchError:
            # Gone, sent, or out of Drafts: nothing of this call's to take off unless the
            # read shows a draft still carrying this call's mark.
            if _carries(row, marker):
                await _unmark(graph, path, draft_id, marker)
            raise
        except (GraphAPIError, *_TRANSPORT_ERRORS) as error:
            if _carries(row, marker):
                # The draft read back carrying this call's mark; only its files failed.
                await _unmark(graph, path, draft_id, marker)
            else:
                # Unread, so whose mark is on it can't be confirmed (two servers on one
                # mailbox, review of #311, R2-3): it is left as it is. The send never
                # went, so this run remembers its own mark and a later call may replace it.
                _remember_unsent(draft_id, marker)
            if isinstance(error, GraphAPIError) and error.status_code == 429:
                raise SendMismatchError("throttled", retry_after=error.retry_after) from None
            if isinstance(error, GraphAPIError):
                raise _not_sent(error, NOTHING_SENT) from None
            raise GraphAPIError(
                0,
                "NoAnswer",
                f"Graph gave no answer to reading the draft ({type(error).__name__}).",
                action=NOTHING_SENT,
            ) from None
        try:
            drafts.check(again, account=account, draft_id=draft_id, now=moment, marker=marker)
            recomputed = drafts.summarize(again, table, letters, zone=zone, account=account)
            drafts.mismatch(given, recomputed, while_sending=True)
        except SendMismatchError:
            # Another call's mark, or none: not this call's to take off.
            if again.marker == marker:
                await _unmark(graph, path, draft_id, marker)
            raise

        # Step 7: the send, once (`send_once`): never sent again, not after a 429 and
        # not after a 5xx, and nothing waits. A 429 takes the mark off and refuses, so the
        # next call reads and checks the draft again before anything goes (S1).
        try:
            reply = await graph.send_once(f"{path}/send")
        except _TRANSPORT_ERRORS as error:
            raise GraphAPIError(
                0,
                "NoAnswer",
                f"Graph gave no answer to the send ({type(error).__name__}).",
                action=MESSAGE_MAY_HAVE_BEEN_SENT,
            ) from None
        status = reply.status_code
        if status == 429:
            # Not taken: the mark comes off, or this run remembers it (R2-1).
            await _unmark(graph, path, draft_id, marker)
            raise SendMismatchError("throttled", retry_after=retry_after_of(reply.headers))
        if not 200 <= status < 300:
            error = _graph_error(reply)
            if 400 <= status < 500 and status not in _OUTCOME_UNKNOWN:
                # Refused for certain: nothing went, and the mark comes off.
                await _unmark(graph, path, draft_id, marker)
                raise _not_sent(error, NOTHING_SENT)
            raise GraphAPIError(
                status, error.error_code, error.message, action=MESSAGE_MAY_HAVE_BEEN_SENT
            )
    return _answer(draft_id, recomputed, account, moment, spent.spent)


# A 404 one request after the draft read as there means someone sent, moved or deleted
# it in that moment; a 408 says only that something timed out. Neither says the send
# failed, so each is answered as a 5xx is: the mark stays (review of #311, N1).
_OUTCOME_UNKNOWN = frozenset({404, 408})


def _carries(row: object, marker: str) -> bool:
    """Whether a draft as read is still a draft carrying this call's mark."""
    return (
        isinstance(row, dict)
        and row.get("isDraft") is True
        and drafts.property_value(row, drafts.SEND_PROPERTY_ID) == marker
    )


def _graph_error(reply: httpx.Response) -> GraphAPIError:
    """A refused send's reply as the ``GraphAPIError`` the other raw paths raise."""
    try:
        reply.raise_for_status()
    except httpx.HTTPStatusError as exc:
        return wrap_http_status_error(exc)
    return GraphAPIError(
        reply.status_code, "UnexpectedStatus", f"Graph answered the send {reply.status_code}."
    )


def _answer(
    draft_id: str, summary: drafts.Summary, account: str, moment: datetime, requests: int
) -> dict:
    """``sent`` or ``scheduled``, and the receipt's one ``cannot_undo`` entry. The mail has
    gone: nothing here may fail the call."""
    understood: dict[str, Any] = {"draft_id": draft_id}
    if summary.send_time is not None:
        understood["send_at"] = utc(summary.send_time)
        understood["until_then"] = UNTIL_THEN
    try:
        receipt = receipts.build_receipts(
            from_tool=TOOL,
            run=None,
            made=moment,
            account=account,
            id_family=receipts.id_family_now(),
            ops=[],
            cannot=[receipts.cannot_undo("sent", draft_id)],
        )[0]
    except ValueError:
        receipt = None
        understood["no_receipt"] = private.UNSEALED
    env = build_envelope(
        tool=TOOL,
        outcome="scheduled" if summary.send_time is not None else "sent",
        as_of=moment,
        understood=understood,
        sections=[],
        failed_sections=[],
        graph_requests=requests,
        next=[],
        trim=False,
    )
    env["receipt"] = receipt
    return env
