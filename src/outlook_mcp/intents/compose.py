"""``outlook_compose``: a draft for the user to review, and never a send (§12.6, §9.1).

One call, no plan: compose writes one draft in the user's own Drafts folder. **It
never sends.** The draft is made by the classic drafts code
(``mail_drafts.create_draft``) through the counted SDK client: a new one with a
POST to the user's messages, a reply or forward with createReply, createReplyAll
or createForward, its body then patched in above the quote. Nothing here names a
sending call, and ``tests/test_intent_compose.py`` holds that no request it makes is
one the live-test guard counts as a send.

- **Recipients.** ``to``, ``cc`` and ``bcc`` take addresses, or names. A name is
  resolved with purpose ``act`` (§2.2): used only when it is a single person the
  user has written to. Anything else answers ``candidates`` and writes nothing; a
  name matching nobody raises ``NoMatchError``. Every name is resolved before
  deciding, so a ``choose`` suggestion carries the whole list, each name as the
  address it resolved to.
- **Who** (§5.3). Every recipient of the draft as stored (Graph picks a reply's)
  comes back as ``{address, known, warnings}``: known when the sent table, a search
  of older sent mail (Q7, for up to five it doesn't hold) or the name's resolution
  says the user has written to it; the warnings of §2.5. An exact address is
  drafted whatever its warnings: they travel in the answer.
- **Body.** Read as Markdown, the safe subset ``_mail_body`` converts; plain text
  reads the same. So the tool takes no ``is_markdown``, and the INSTRUCTIONS bullet
  about it is not sent to a process that loads only the intent tools.
- **Receipt** (§6.1). The draft (undo moves it to Deleted Items) and, for a reply or
  a forward, the original's read state when making the draft marked it read:
  Exchange does that as part of the create.
- **After the write** nothing fails the call: a read that fails leaves a field empty.

Not built in 7a, against the contracts' page: ``finish`` and ``draft_id`` (editing a
draft has no receipt op that undoes it), ``files``, ``importance``, and
``ready_to_send``, which waits for the tool it feeds (7b).
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any
from urllib.parse import quote

from outlook_mcp.intents import budget, private, receipts, shapes
from outlook_mcp.intents.budget import BudgetExhausted, RequestBudget
from outlook_mcp.intents.envelope import build_next, others_wrote, section, suggestion
from outlook_mcp.intents.people import (
    is_meeting_message,
    is_valid_address,
    person_warnings,
    recipients,
)
from outlook_mcp.intents.resolver import (
    RECIPIENTS_SELECT,
    SEARCH_TOP,
    SENT_PATH,
    Candidate,
    Filters,
    Lookup,
    check_words,
    open_lookup,
    resolve,
)
from outlook_mcp.intents.transport import IntentGraph, build_url
from outlook_mcp.permissions import CATEGORY_MAIL_DRAFTS
from outlook_mcp.tools import mail_drafts
from outlook_mcp.validation import validate_graph_id

TOOL = "outlook_compose"
MODES = ("new", "reply", "reply_all", "forward")
FIELDS = ("to", "cc", "bcc")
RECIPIENTS_MAX = 50
SUBJECT_MAX = 255
CANDIDATES = 5
# Q7 reads, for recipients the sent table doesn't hold (§2.6), as `send` will make.
LETTERS_CHECKED = 5
# Held back from resolving names for what follows them: the draft's own requests (at
# most six: the original's read state before and after, createReply, the body PATCH,
# the classic read-back and this one) and the Q7 reads.
WRITE_RESERVE = 6 + LETTERS_CHECKED
READ_BACK = "id,conversationId,subject,toRecipients,ccRecipients,bccRecipients,isDraft"
TOO_MANY_NAMES = (
    "Resolving these names used up the Graph requests this call may make, before "
    "anything was written. Nothing was written. Pass addresses for some of them "
    '(outlook_find(kind="person") finds one).'
)


def _check(body, to, cc, bcc, subject, mode, message_id) -> list[tuple[str, int, str]]:
    """Every argument, before any request; the recipients as (field, index, words)."""
    if mode not in MODES:
        raise ValueError(f"mode must be one of: {', '.join(MODES)}.")
    if not isinstance(body, str):
        raise ValueError("body must be text: plain or Markdown.")
    if mode == "new":
        if message_id is not None:
            raise ValueError(
                "message_id is for reply, reply_all and forward; a new draft takes none."
            )
        if not to or subject is None or not str(subject).strip():
            raise ValueError("A new draft needs `to` and `subject`.")
    else:
        if message_id is None:
            raise ValueError(f"mode {mode} needs message_id: the message it answers or forwards.")
        validate_graph_id(message_id)
        if mode == "forward" and not to:
            raise ValueError("A forward needs `to`: Graph has nobody to pick for it.")
    if subject is not None:
        # Empty would replace a reply's "RE: …" with nothing; leave it out to keep Graph's.
        private.one_line(subject, "subject", SUBJECT_MAX)
    entries = []
    for name, values in zip(FIELDS, (to, cc, bcc), strict=True):
        if values is None:
            continue
        if not isinstance(values, list):
            raise ValueError(f"{name} must be a list of addresses or names.")
        for index, value in enumerate(values):
            entries.append((name, index, check_words(value, f"{name}[{index}]")))
    if len(entries) > RECIPIENTS_MAX:
        raise ValueError(f"A draft here takes at most {RECIPIENTS_MAX} recipients.")
    return entries


async def _resolve_names(
    lookup: Lookup, entries: list[tuple[str, int, str]]
) -> tuple[dict, dict[str, Candidate], list, list[dict]]:
    """Each entry as an address: an address as given, a name by the resolver (§2.2).

    Returns the resolved addresses by (field, index), the candidates names resolved
    to, the names still unclear with their resolutions, and what each name became.
    """
    resolved: dict[tuple[str, int], str] = {}
    named: dict[str, Candidate] = {}
    pending: list = []
    names: list[dict] = []
    for field, index, words in entries:
        if is_valid_address(words):
            resolved[(field, index)] = words.lower()
            continue
        resolution = await resolve(lookup, "person", words, Filters(), "act", CANDIDATES)
        target = resolution.proceed("act")  # NoMatchError when it matched nobody
        if target is None:
            pending.append(((field, index), resolution))
            continue
        address = target.item["address"]
        resolved[(field, index)] = address
        named[address] = target
        names.append(
            {"field": field, "index": index, "address": address, "outcome": resolution.outcome}
        )
    return resolved, named, pending, names


async def _letters(graph: IntentGraph, addresses: list[str]) -> set[str]:
    """Q7 (§2.6): which of ``addresses`` older sent mail shows a letter to."""
    if not addresses:
        return set()
    urls = [
        build_url(
            SENT_PATH,
            {"$search": f'"recipients:{a}"', "$select": RECIPIENTS_SELECT, "$top": SEARCH_TOP},
        )
        for a in addresses
    ]
    found = set()
    for address, reply in zip(addresses, await graph.batch(urls), strict=True):
        if not 200 <= (reply.get("status") or 0) < 300:
            continue
        rows = (reply.get("body") or {}).get("value") or []
        # A search hit counts only when the letter really lists the address (P-SE1).
        if any(
            not is_meeting_message(row) and any(a == address for a, _ in recipients(row))
            for row in rows
        ):
            found.add(address)
    return found


async def _whos(
    lookup: Lookup, people: list[tuple[str, str | None]], named: dict[str, Candidate]
) -> tuple[dict, list[str]]:
    """``Who`` (§5.3) for each ``(address, name on the draft)``: whether the user has
    written to it, and its warnings (§2.5), from the sent table, Q7 and the names' own
    resolutions. The name is read as the resolver reads one (review of #298, M3): a
    reply's recipient is Graph's pick, under the name its sender gave, and a known
    name at another address is the commonest spoof.

    Also returns the unknown addresses past the ``LETTERS_CHECKED`` that Q7 read: their
    ``first_time`` comes from the scanned letters alone.
    """
    table = await lookup.sent_table()
    names: dict[str, str | None] = {}
    for address, name in people:
        if not names.get(address):
            names[address] = name if name and name.casefold() != address else None
    unique = list(names)
    unknown = [
        a
        for a in unique
        if is_valid_address(a) and table.get(a) is None and not (a in named and named[a].known)
    ]
    letters = await _letters(lookup.graph, unknown[:LETTERS_CHECKED])
    out: dict[str, dict] = {}
    for address in unique:
        if not is_valid_address(address):
            out[address] = {
                "address": None,
                "known": False,
                "warnings": ["invalid_address"],
                "others_wrote": others_wrote(address_text=address),
            }
            continue
        written = (
            table.get(address) is not None
            or address in letters
            or (address in named and named[address].known)
        )
        codes = [
            w["code"]
            for w in person_warnings(address, names[address], table, written=written, contacts=[])
        ]
        for w in named[address].item["warnings"] if address in named else []:
            if w["code"] not in codes:
                codes.append(w["code"])
        out[address] = shapes.who(address, known=written, warnings=codes)
    return out, unknown[LETTERS_CHECKED:]


def _unchecked(addresses: list[str]) -> dict:
    """``Who`` when the checks could not run: nothing claimed either way."""
    return {
        a: {"address": a if is_valid_address(a) else None, "known": False, "warnings": []}
        for a in addresses
    }


async def compose(
    graph_client: Any,
    *,
    body: str,
    to: list[str] | None = None,
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
    subject: str | None = None,
    mode: str = "new",
    message_id: str | None = None,
    config: Any,
    signed_in: str | None = None,
    loaded_tools: frozenset[str] = frozenset(),
    now: datetime | None = None,
) -> dict:
    """Write one draft (§12.6); never send it.

    ``signed_in`` is the saved sign-in (one of the user's own addresses, and the one
    the receipt names); ``loaded_tools`` the tools ``next`` may name; ``now`` is
    fixed by tests.
    """
    private.gate(config, CATEGORY_MAIL_DRAFTS, TOOL)
    moment = now or datetime.now(timezone.utc)
    entries = _check(body, to, cc, bcc, subject, mode, message_id)
    given = dict(zip(FIELDS, (to, cc, bcc), strict=True))
    account = private.require_account(signed_in)
    # Built before anything is written: the op for the original's read state, which
    # drafting a reply or forward changes.
    read_op = (
        None
        if message_id is None
        else private.prepare(lambda: receipts.read_state(message_id, was=False, now=True))
    )

    ceiling = budget.CEILINGS[TOOL]
    spent = RequestBudget(ceiling - WRITE_RESERVE)
    async with open_lookup(
        graph_client, spent, now=moment, zone=config.timezone, signed_in=account
    ) as lookup:
        try:
            await lookup.sent_table()
            resolved, named, pending, names = await _resolve_names(lookup, entries)
        except BudgetExhausted:
            raise ValueError(TOO_MANY_NAMES) from None
        if pending:
            return _candidates(
                mode,
                message_id,
                subject,
                given,
                resolved,
                pending,
                names,
                moment,
                spent,
                loaded_tools,
            )

        # The write: what is left of the ceiling is the reserve.
        spent.limit = ceiling
        source_path = f"/me/messages/{quote(message_id, safe='')}" if message_id else None
        source_unread = False
        if source_path is not None:
            source = await lookup.graph.get(source_path, {"$select": "id,isRead"})
            source_unread = source.get("isRead") is False
        lists = {
            field: None
            if values is None
            else [resolved[(field, index)] for index in range(len(values))]
            for field, values in given.items()
        }
        made = await mail_drafts.create_draft(
            lookup.sdk,
            lists["to"],
            subject,
            body,
            lists["cc"],
            lists["bcc"],
            is_markdown=True,
            reply_to_message_id=message_id if mode in ("reply", "reply_all") else None,
            reply_all=mode == "reply_all",
            forward_message_id=message_id if mode == "forward" else None,
            config=config,
        )
        draft_id = made["draft_id"]

        # After the write: nothing below may fail the call.
        stored = await private.after_write(
            lookup.graph.get(f"/me/messages/{quote(draft_id, safe='')}", {"$select": READ_BACK}), {}
        )
        ops, missing = [], []
        try:
            ops.append(
                receipts.created(
                    "draft", draft_id, etag_after=private.etag(stored.get("@odata.etag"))
                )
            )
        except ValueError:
            missing.append(private.NO_ID)
        if source_unread:
            later = await private.after_write(
                lookup.graph.get(source_path, {"$select": "id,isRead"}), {}
            )
            if later.get("isRead") is True:
                ops.append(read_op)
        on_draft = {
            field: list(recipients(stored, (key,)))
            if stored
            else [(a.lower(), None) for a in made[field]]
            for field, key in zip(
                FIELDS, ("toRecipients", "ccRecipients", "bccRecipients"), strict=True
            )
        }
        everyone = [person for field in FIELDS for person in on_draft[field]]
        checks = await private.after_write(_whos(lookup, everyone, named), None)

    checked = checks is not None
    whos, unconfirmed = checks if checked else (_unchecked([a for a, _ in everyone]), [])
    item = {
        "kind": "draft",
        "id": draft_id,
        "conversation_id": stored.get("conversationId"),
        **{field: [whos[a] for a, _ in on_draft[field]] for field in FIELDS},
        "why": [],
        "warnings": [],
        "others_wrote": others_wrote(subject=stored.get("subject") if stored else made["subject"]),
    }
    understood = {
        "mode": mode,
        "message_id": message_id,
        "body_format": "markdown",
        "names": names,
        "recipients_checked": checked,
    }
    if unconfirmed:
        # Older sent mail was searched for five unknown addresses, as `send` will; these
        # are `first_time` by the scanned letters alone.
        understood["first_time_unconfirmed"] = unconfirmed
    return private.answer(
        TOOL,
        "done",
        now=moment,
        understood=understood,
        sections=[section("draft", [item], cap=1)],
        graph_requests=spent.spent,
        ops=ops,
        signed_in=account,
        missing=missing,
    )


def _candidates(
    mode, message_id, subject, given, resolved, pending, names, moment, spent, loaded_tools
) -> dict:
    """The first unclear name's candidates, and nothing written (§2.2).

    ``choose`` offers each candidate the user has written to that carries no
    blocking warning (§1.7 rule 5), as the whole call again with every name an
    address. With a second unclear name there is nothing whole to offer: the agent
    asks the person.
    """
    (field, index), resolution = pending[0]
    offers = []
    if len(pending) == 1:
        for candidate in resolution.candidates:
            if candidate.blocking or not candidate.known:
                continue
            args: dict[str, Any] = {"mode": mode}
            if message_id is not None:
                args["message_id"] = message_id
            for name, values in given.items():
                if values is None:
                    continue
                args[name] = [
                    candidate.item["address"]
                    if (name, i) == (field, index)
                    else resolved[(name, i)]
                    for i in range(len(values))
                ]
            needs = ["body"] + (["subject"] if subject is not None else [])
            offers.append(suggestion("choose", TOOL, args, needs))
    understood = {
        "mode": mode,
        "message_id": message_id,
        "unresolved": {"field": field, "index": index, "outcome": resolution.outcome},
        "still_unresolved": len(pending),
        "names": names,
    }
    if resolution.not_searched:
        understood["not_searched"] = list(resolution.not_searched)
    return private.answer(
        TOOL,
        "candidates",
        now=moment,
        understood=understood,
        sections=[
            section(
                "candidates",
                [c.item for c in resolution.candidates],
                cap=CANDIDATES,
                total=resolution.total,
            )
        ],
        graph_requests=spent.spent,
        next=build_next(offers, loaded_tools | {TOOL}),
    )
