"""The resolver (contracts §2): names, words and exact references to items, with reasons.

``outlook_find`` is this module exposed as a tool, and every intent tool that
takes a name or search words calls the same ``resolve``. It answers with an
outcome and ranked candidates, and the outcome is what makes acting safe:

- **exact**: the words were an id, an address or a Message-ID, and it was found;
- **single**: exactly one candidate, with no blocking warning, that passes the
  known test for its kind (for a person: the owner has sent them a letter);
- **candidates**: anything else that matched. A tool that acts writes nothing and
  returns these; a read tool may go on with a single unknown one;
- **nothing_found**.

With no words, ``list_items`` answers what is there instead (``find``, 1.36.1): a
folder's mail newest first, or every Inbox rule. Its outcome is ``answered``.

Ranking uses only Sent Items and saved contacts (``people``); received mail only
discovers people, at no score. Every Graph request is counted (``transport``).

Where the code depends on how Graph behaves on a personal mailbox, the probe that
settles it is named (``P-xx``, contracts §14) and the conservative choice is the
one built.
"""

from __future__ import annotations

import asyncio
import contextlib
import math
import re
from collections.abc import AsyncIterator
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone
from typing import Any
from urllib.parse import quote
from zoneinfo import ZoneInfo

from outlook_mcp import sender_auth
from outlook_mcp._windows_zones import WINDOWS_TO_IANA
from outlook_mcp.calendar_resolver import fetch_all_calendars
from outlook_mcp.errors import GraphAPIError, NoMatchError
from outlook_mcp.folder_resolver import (
    fetch_all_top_level_folders,
    resolve_folder_id,
    walk_folder_tree,
)
from outlook_mcp.intents import inbox_rules
from outlook_mcp.intents.budget import NotSupported, RequestBudget
from outlook_mcp.intents.envelope import (
    LIST_MAX,
    OTHERS_WROTE_CAPS,
    has_blocking_warning,
    others_wrote,
    sender_auth_result,
    utc,
    warn,
    why,
)
from outlook_mcp.intents.people import (
    SentTable,
    _loose,
    build_sent_table,
    is_meeting_message,
    is_valid_address,
    name_match,
    norm_name,
    parse_time,
    person_score,
    person_warnings,
    recipients,
    sender_of,
)
from outlook_mcp.intents.selection import (
    MailSelection,
    filter_query,
    kql_words,
    matches_locally,
    search_kql,
)
from outlook_mcp.intents.transport import IntentGraph, build_url, counted
from outlook_mcp.meeting_mail import MEETING_SELECT, meeting_of_row
from outlook_mcp.tools.mail_read import (
    RECEIVED_FLOOR,
    SEARCH_SELECT,
    SUMMARY_SELECT,
    VALID_CLASSIFICATIONS,
)
from outlook_mcp.tools.todo import fetch_all_task_lists
from outlook_mcp.validation import (
    has_control_characters,
    sanitize_output,
    validate_graph_id,
    validate_internet_message_id,
)

KINDS = ("person", "message", "thread", "file", "event", "task", "draft", "rule", "folder")
PURPOSES = ("read", "act")
WORDS_MAX = 200
LIMIT_MAX = 10
# A listing (no words, 1.36.1): mail newest first, or rules, at most LIST_MAX (envelope).
LISTS = ("message", "rule")
# A draft is not a message anyone sent, so mail kinds leave drafts out; a listing of
# the Drafts folder would say "nothing is there" (review S2). outlook_list_drafts is in
# the follow-up core, so it is loaded whenever find is.
DRAFTS_REFUSED = (
    "Drafts aren't messages to find: outlook_list_drafts lists them, and "
    "find(kind=draft) with words searches them."
)

# §2.6, Q1: the newest letters, 100 a page, at most 3 pages.
SENT_PATH = "/me/mailFolders/sentitems/messages"
# `parentFolderId` tells the Sent Items folder's id, and `subject` backs up P-SI1 (people.py),
# beyond the contracts' list; the eventMessage cast asks for the meeting-message type
# (P-SI1), and a sent table refused it is read again without it.
SENT_SELECT_PLAIN = (
    "from,toRecipients,ccRecipients,bccRecipients,sentDateTime,conversationId,"
    "parentFolderId,subject"
)
SENT_SELECT = SENT_SELECT_PLAIN + ",microsoft.graph.eventMessage/meetingMessageType"
SENT_PAGES = 3
# Q1's query, newest first; `sent_table` and `get_with_sent_table` send it.
_SENT_QUERY = {"$select": SENT_SELECT, "$orderby": "sentDateTime desc", "$top": 100}
RECIPIENTS_SELECT = "toRecipients,ccRecipients,bccRecipients,sentDateTime,subject"
# The phones too (the step-6 eval: "what's Sam's number?" took a contact read per
# candidate after find had already read each contact).
CONTACT_PHONES = "businessPhones,mobilePhone,homePhones"
CONTACT_SEARCH_SELECT = f"id,displayName,givenName,surname,emailAddresses,{CONTACT_PHONES}"
CONTACT_EXACT_SELECT = f"id,displayName,emailAddresses,{CONTACT_PHONES}"
SEARCH_TOP = 25
# The candidates that get the per-person reads (Q5-Q7), in one batch.
ENRICHED = 5
FIRST_SEEN_TIMEOUT_S = 5.0
HEADER_SELECT = "id,from,internetMessageHeaders"
HEADER_READS = 5
# `isDraft` beyond the contract's list: a draft is not a message anyone sent, so it
# is left out of message, thread and file results (``find(kind="draft")`` finds it).
# `internetMessageHeaders` too: live (P-F5), lists and `$search` return it, so the sender
# check reads it off the row instead of reading each message again.
_MORE_SELECT = (
    ",toRecipients,ccRecipients,parentFolderId,isDraft,internetMessageHeaders," + MEETING_SELECT
)
MESSAGE_SELECT = SUMMARY_SELECT + _MORE_SELECT
# A `$search` gets the tab wrong, so it isn't asked for it (`mail_read.SEARCH_SELECT`);
# `_in_tab` reads it by id, with this.
SEARCH_MESSAGE_SELECT = SEARCH_SELECT + _MORE_SELECT
TAB_SELECT = "inferenceClassification"
# A `$search` hands back regular ids whatever the request asked for (live round 1); this
# turns them into the immutable ids every other reply carries, one request per search.
TRANSLATE_PATH = "/me/translateExchangeIds"
FILE_MESSAGES = 10
ATTACHMENT_SELECT = "id,name,size,contentType,isInline"
EVENT_SELECT = (
    "id,subject,start,end,isAllDay,isOrganizer,organizer,responseStatus,isCancelled,"
    "showAs,seriesMasterId,type,attendees"
)
EVENT_CALENDARS = 5
EVENT_PAGES = 3
EVENT_TOP = 100
EVENT_DEFAULT_BACK = timedelta(days=30)
EVENT_DEFAULT_AHEAD = timedelta(days=180)
TASK_LISTS = 8
TASK_TOP = 100
ID_MIN = 32  # words this long that pass the id check are tried as an id first (§2.2)

_RESPONSES = frozenset(
    {"none", "notResponded", "accepted", "tentativelyAccepted", "declined", "organizer"}
)
_SHOW_AS = frozenset({"free", "tentative", "busy", "oof", "workingElsewhere", "unknown"})
_TASK_STATUS = frozenset({"notStarted", "inProgress", "completed", "waitingOnOthers", "deferred"})
_IMPORTANCE = frozenset({"low", "normal", "high"})
_MIME_TYPE = re.compile(r"^[a-z0-9!#$&^_.+-]+/[a-z0-9!#$&^_.+-]+$")
# The longest content type shown: it sits outside `others_wrote` (the read tools' review,
# E2), so a type longer than any real one is not shown.
MIME_TYPE_MAX = 100
_NAME_WHY = {
    "address": "exact_address",
    "full": "exact_name",
    "first_or_last": "first_name",
    "prefix": "name_prefix",
    "contains": "name_contains",
    "local_part": "name_contains",
}


# ── Inputs and results ────────────────────────────────────────────────────


@dataclass(frozen=True)
class Filters:
    """What narrows a resolution (§2.1), already validated by the calling tool."""

    sender: str | None = None  # a person reference: words or an address
    after: datetime | None = None
    before: datetime | None = None
    window: tuple[datetime, datetime] | None = None
    has_file: bool | None = None
    folder: str | None = None
    task_list: str | None = None
    tab: str | None = None  # the Inbox's "focused" or "other" mail


@dataclass
class Candidate:
    """One ranked match: the item the envelope carries, and whether it is known.

    ``check_missing`` is set when a sender check was due and did not run (its read
    failed, or it was never made): such a candidate is never ``single``. Mail the
    owner sent, and a person who never wrote to them, have nothing to check.
    """

    item: dict
    known: bool
    sort_key: tuple = ()
    check_missing: bool = False

    @property
    def blocking(self) -> bool:
        return has_blocking_warning(self.item)


@dataclass
class Resolution:
    kind: str
    words: str
    outcome: str
    target: Candidate | None
    candidates: list[Candidate]
    total: int
    understood: dict
    sources: list[str]
    # What the search could not reach (a capped list, a calendar past the limit), in
    # fixed server words. Non-empty means the answer may be missing matches.
    not_searched: list[str] = field(default_factory=list)
    # A listing's count may be a floor (no `$count`); and where its next page starts.
    total_exact: bool = True
    next_before: datetime | None = None

    def proceed(self, purpose: str) -> Candidate | None:
        """What a tool of ``purpose`` goes on with (§2.2 step 4), or ``None`` to return
        the candidates and write nothing. Nothing found raises ``NoMatchError``; an
        ``incomplete`` search writes nothing either, since it cannot say there is no
        match. ``find`` reports its outcome instead of calling this."""
        if self.outcome in ("exact", "single"):
            return self.target
        if self.outcome == "incomplete":
            return None
        if self.outcome == "nothing_found":
            raise NoMatchError(self.kind, self.words, self.sources)
        only = self.candidates[0] if len(self.candidates) == 1 else None
        if purpose == "read" and only is not None and not only.blocking:
            return only  # fails only the known test: a read goes on, warnings and all
        return None


@dataclass
class Lookup:
    """Everything one resolution reads through, for one tool call."""

    graph: IntentGraph
    sdk: Any  # the SDK client, counted against the same budget
    now: datetime
    zone: str
    signed_in: str | None
    _sent: SentTable | None = None
    # Whether the sent table stopped with letters left unread (its pages ran out), and
    # the oldest letter it did read: a bound matters only for what is older than that.
    sent_capped: bool = False
    sent_oldest: datetime | None = None

    async def sent_table(self, pages: int = SENT_PAGES) -> SentTable:
        """Q1, once per call and never kept after it (house rule; decision D6 is open).
        ``pages`` of 100 letters: three for a person, two for catch_up (G1)."""
        if self._sent is None:
            try:
                first: dict | GraphAPIError = await self.graph.get(SENT_PATH, _SENT_QUERY)
            except GraphAPIError as error:
                first = error
            await self._build_sent(first, pages)
        assert self._sent is not None
        return self._sent

    async def get_with_sent_table(self, path: str, params: dict, pages: int = SENT_PAGES) -> dict:
        """One read and Q1's first page in one request, when the table is not read yet:
        neither depends on the other (step 7a, step 0). The read's failure raises as
        ``graph.get`` would; the table is built as ``sent_table`` builds it."""
        if self._sent is not None:
            return await self.graph.get(path, params)
        body, first = await self.graph.get_many([(path, params), (SENT_PATH, _SENT_QUERY)])
        if isinstance(body, GraphAPIError):
            raise body
        await self._build_sent(first, pages)
        return body

    async def get_many_with_sent_table(
        self,
        requests: list[tuple[str, dict]],
        *,
        ids: bool = True,
        prefer: str | None = None,
        pages: int = SENT_PAGES,
    ) -> list[dict | GraphAPIError]:
        """Several independent reads and Q1's first page in one request, when the table
        is not read yet (``outlook_send``'s first read, §9.3 step 3). Each read's result
        is what ``graph.get_many`` gives, a body or the error, for the caller; the
        table is built as ``sent_table`` builds it."""
        if self._sent is not None:
            return await self.graph.get_many(requests, ids=ids, prefer=prefer)
        *bodies, first = await self.graph.get_many(
            [*requests, (SENT_PATH, _SENT_QUERY)], ids=ids, prefer=prefer
        )
        await self._build_sent(first, pages)
        return bodies

    async def _build_sent(self, first: dict | GraphAPIError, pages: int) -> None:
        """The sent table from Q1's first page (or its failure), and its later pages."""
        if isinstance(first, GraphAPIError):
            # P-SI1: a mailbox that refuses the eventMessage cast is read without it;
            # the type annotation and the subject still drop meeting messages.
            if first.status_code != 400:
                raise first
            first = await self.graph.get(SENT_PATH, {**_SENT_QUERY, "$select": SENT_SELECT_PLAIN})
        body = first
        rows = list(body.get("value") or [])
        for _ in range(pages - 1):
            link = body.get("@odata.nextLink")
            if not isinstance(link, str) or not link:
                break
            body = await self.graph.follow(link)
            rows += body.get("value") or []
        left = body.get("@odata.nextLink")
        self.sent_capped = isinstance(left, str) and bool(left)
        times = [t for t in (parse_time(r.get("sentDateTime")) for r in rows) if t]
        self.sent_oldest = min(times) if times else None
        self._sent = build_sent_table(rows, signed_in=self.signed_in)


@contextlib.asynccontextmanager
async def open_lookup(
    graph_client: Any,
    budget: RequestBudget,
    *,
    now: datetime,
    zone: str,
    signed_in: str | None,
    wait_when_throttled: bool = True,
) -> AsyncIterator[Lookup]:
    """A ``Lookup`` over ``graph_client`` (its credential and SDK client) for one call.
    ``wait_when_throttled=False`` hands a 429 back at once (``IntentGraph``)."""
    async with IntentGraph(
        graph_client.credential, budget, wait_when_throttled=wait_when_throttled
    ) as graph:
        yield Lookup(
            graph=graph,
            sdk=counted(graph_client.sdk_client, budget, graph.limiter),
            now=now,
            zone=zone,
            signed_in=signed_in,
        )


def check_words(words: object, what: str = "words") -> str:
    """1-200 characters, none of them control characters (§2.1)."""
    if not isinstance(words, str) or not words.strip():
        raise ValueError(f"{what} must be 1-{WORDS_MAX} characters of names or search words.")
    if len(words) > WORDS_MAX:
        raise ValueError(f"{what} is {len(words)} characters; at most {WORDS_MAX} are read.")
    if has_control_characters(words) or any(c in words for c in "\r\n\t"):
        raise ValueError(f"{what} must be one line with no control characters.")
    return words.strip()


async def resolve(
    lookup: Lookup,
    kind: str,
    words: str,
    filters: Filters,
    purpose: str,
    limit: int = 5,
) -> Resolution:
    """Resolve ``words`` to ranked ``kind`` candidates (§2.1), with the outcome of §2.2."""
    if kind not in KINDS:
        raise ValueError(f"kind must be one of: {', '.join(KINDS)}.")
    if purpose not in PURPOSES:
        raise ValueError(f"purpose must be one of: {', '.join(PURPOSES)}.")
    if isinstance(limit, bool) or not isinstance(limit, int) or not 1 <= limit <= LIMIT_MAX:
        raise ValueError(f"limit must be a whole number from 1 to {LIMIT_MAX}.")
    words = check_words(words)
    if filters.sender is not None:
        check_words(filters.sender, "sender")

    if kind == "person":
        found = await _people(lookup, words, limit, light=False)
    elif kind in ("message", "thread", "file", "draft"):
        found = await _mail(lookup, kind, words, filters, purpose, limit)
    elif kind == "event":
        found = await _events(lookup, words, filters)
    elif kind == "task":
        found = await _tasks(lookup, words, filters)
    elif kind == "rule":
        found = await _rules(lookup, words)
    else:
        found = await _folders(lookup, words)
    return _finish(lookup, kind, words, filters, limit, found)


async def list_items(lookup: Lookup, kind: str, filters: Filters, limit: int = 5) -> Resolution:
    """What is there, with no words (``find``, 1.36.1): ``message``, the mail a filter
    selects, newest first; ``rule``, every Inbox rule in rule order. ``answered``, or
    ``candidates`` and ``nothing_found`` when a sender's name is not one person."""
    if kind not in LISTS:
        raise ValueError(f"A listing is of kind {' or '.join(LISTS)}.")
    if isinstance(limit, bool) or not isinstance(limit, int) or not 1 <= limit <= LIST_MAX:
        raise ValueError(f"limit must be a whole number from 1 to {LIST_MAX}.")
    if filters.sender is not None:
        check_words(filters.sender, "sender")
    found = await (_rules(lookup, None) if kind == "rule" else _listed_mail(lookup, filters, limit))
    return _finish(lookup, kind, None, filters, limit, found)


@dataclass
class _Found:
    """What one kind's search found, before the act-on-match rule is applied."""

    ranked: list[Candidate] = field(default_factory=list)
    exact: bool = False
    sources: list[str] = field(default_factory=list)
    # Set when the result is about another kind: an ambiguous sender's people.
    kind: str | None = None
    notes: dict = field(default_factory=dict)
    not_searched: list[str] = field(default_factory=list)
    # A listing: its order in words, its count when Graph gave one, and the next page.
    listed: str | None = None
    total: int | None = None
    total_exact: bool = True
    next_before: datetime | None = None


def _finish(
    lookup: Lookup, kind: str, words: str | None, filters: Filters, limit: int, found: _Found
) -> Resolution:
    ranked = sorted(found.ranked, key=lambda c: c.sort_key)
    only = ranked[0] if len(ranked) == 1 else None
    if found.listed is not None and found.kind is None:
        outcome, target = "answered", None  # what is there: nothing to choose between
    elif found.exact and ranked:
        outcome, target, ranked = "exact", ranked[0], ranked[:1]
    elif (
        only is not None
        and only.known
        and not only.blocking
        and not only.check_missing
        and found.kind is None
        and not found.not_searched  # a match past the cap could be a second one
    ):
        outcome, target = "single", only
    elif ranked:
        outcome, target = "candidates", None
    elif found.not_searched:
        outcome, target = "incomplete", None
    else:
        outcome, target = "nothing_found", None
    understood = {
        "kind": kind,
        **({"words": sanitize_output(words)} if words is not None else {}),
        "filters": _filters_echo(filters),
        "queries": list(lookup.graph.queries),
        **found.notes,
    }
    if found.kind is not None:
        understood["matched_kind"] = found.kind
    if found.not_searched:
        understood["not_searched"] = list(found.not_searched)
    return Resolution(
        kind=kind,
        words=words,
        outcome=outcome,
        target=target,
        candidates=ranked[:limit],
        total=found.total if found.total is not None else len(ranked),
        understood=understood,
        sources=found.sources,
        not_searched=list(found.not_searched),
        total_exact=found.total_exact,
        next_before=found.next_before,
    )


def _filters_echo(filters: Filters) -> dict:
    return {
        "sender": sanitize_output(filters.sender) if filters.sender else None,
        "after": utc(filters.after) if filters.after else None,
        "before": utc(filters.before) if filters.before else None,
        "has_file": filters.has_file,
        "folder": sanitize_output(filters.folder) if filters.folder else None,
        "task_list": sanitize_output(filters.task_list) if filters.task_list else None,
        "tab": filters.tab,
    }


# ── Shared helpers ────────────────────────────────────────────────────────


def _id_shaped(words: str) -> bool:
    """Words that could be a Graph id: tried as one first, falling through on 400 or 404."""
    if len(words) < ID_MIN:
        return False
    try:
        validate_graph_id(words)
    except ValueError:
        return False
    return True


def _missing(error: GraphAPIError) -> bool:
    return error.status_code in (400, 404)


def label_score(words: str, label: str | None) -> int:
    """How well ``words`` name a label (§2.3): exact phrase 40, every word 30, at least
    half the words 15, any word 5. Both sides compare after ``norm_name``."""
    query = norm_name(words) or _loose(words)
    text = norm_name(label or "") or _loose(label or "")
    if not query or not text:
        return 0
    if f" {query} " in f" {text} ":
        return 40
    wanted = query.split()
    tokens = set(text.split())
    hits = sum(1 for w in wanted if w in tokens)
    if hits == len(wanted):
        return 30
    if hits * 2 >= len(wanted):
        return 15
    return 5 if hits else 0


def _graph_time(value: object) -> datetime | None:
    """A Graph ``dateTimeTimeZone`` as an aware UTC datetime, or ``None``.

    Calendar views come back in UTC (no ``outlook.timezone`` preference is sent);
    flags may carry an IANA or a Windows zone name.
    """
    if not isinstance(value, dict):
        return None
    raw = value.get("dateTime")
    if not isinstance(raw, str) or len(raw) < 19:
        return None
    try:
        naive = datetime.fromisoformat(raw[:19])
    except ValueError:
        return None
    name = value.get("timeZone") or "UTC"
    try:
        zone: Any = (
            timezone.utc
            if name in ("UTC", "tzone://Microsoft/Utc")
            else ZoneInfo(WINDOWS_TO_IANA.get(name, name))
        )
    except (ValueError, KeyError, OSError):
        return None
    return naive.replace(tzinfo=zone).astimezone(timezone.utc)


def _address(value: str | None) -> str | None:
    return value if value and is_valid_address(value) else None


def _enum(value: object, allowed: frozenset[str], default: str) -> str:
    return value if isinstance(value, str) and value in allowed else default


def _time_sort(moment: datetime | None) -> float:
    return -moment.timestamp() if moment else math.inf


def _sender_warnings(address: str | None, name: str | None, table: SentTable) -> list[dict]:
    """The people warnings on a message's sender or an event's organizer, without
    ``first_time``, which belongs to people being written to."""
    if address is None:
        return []
    # One of the owner's own addresses is checked for what its name hides, not as a
    # lookalike of the people they write to: a note to self is no impostor of them.
    # Whether the message is really theirs is the folder's and the sender check's job.
    own = address in table.me
    found = person_warnings(
        address, name, table, written=own or table.get(address) is not None, contacts=[]
    )
    return [w for w in found if w["code"] != "first_time"]


def _verdict_warnings(result: str) -> list[dict]:
    if result == "failed":
        return [warn("sender_failed")]
    if result == "unverified":
        return [warn("sender_unverified")]
    return []


def _headers_of(row: dict) -> list[tuple[str, str]]:
    found = []
    for header in row.get("internetMessageHeaders") or []:
        if isinstance(header, dict):
            name, value = header.get("name"), header.get("value")
            if isinstance(name, str) and isinstance(value, str):
                found.append((name, value))
    return found


@dataclass
class HeaderRead:
    """One message's headers, read: Microsoft's verdict on its From domain, and whether
    it is mailing-list or machine mail (§4.3)."""

    verdict: dict
    bulk: bool
    auto: bool


def _bulk_and_auto(headers: list[tuple[str, str]]) -> tuple[bool, bool]:
    """``bulk_sender``: ``List-Unsubscribe``, ``List-Id`` or ``Precedence: bulk|list``.
    ``auto_generated``: ``Auto-Submitted`` other than ``no``, ``Precedence:
    auto_reply|junk``, an ``X-Autoreply``/``X-Autorespond`` header (out-of-office
    replies), or a ``multipart/report`` body (a bounce). Names in any case."""
    bulk = auto = False
    for name, value in headers:
        key, said = name.strip().lower(), value.strip().lower()
        if key in ("list-unsubscribe", "list-id"):
            bulk = True
        elif key == "precedence" and said in ("bulk", "list"):
            bulk = True
        elif key == "precedence" and said in ("auto_reply", "junk"):
            auto = True
        elif key == "auto-submitted" and said != "no":
            auto = True
        elif key in ("x-autoreply", "x-autorespond"):
            auto = True
        elif key == "content-type" and said.startswith("multipart/report"):
            auto = True
    return bulk, auto


def header_read(row: dict) -> HeaderRead | None:
    """The headers on ``row``, read, or ``None`` when its reply carried none: then
    neither the sender check nor the bulk check is made, and nothing is guessed. A
    value that is not a list (null) counts as none: it is not a reading of "no list
    headers" (review of 1.37.1, N1). One function for find's rows and the read tools'
    single-message reads, so a message is list mail to both or to neither."""
    if not isinstance(row.get("internetMessageHeaders"), list):
        return None
    headers = _headers_of(row)
    address, _ = sender_of(row)
    bulk, auto = _bulk_and_auto(headers)
    verdict = sender_auth.sender_authentication(headers, address or "")
    return HeaderRead(verdict=verdict, bulk=bulk, auto=auto)


async def _header_reads(
    lookup: Lookup, rows: list[dict], *, read_missing: bool = True
) -> dict[str, HeaderRead]:
    """Each message's headers, read (``header_read``), by message id.

    P-F5, settled live: ``internetMessageHeaders`` comes back on lists, ``$search``
    and delta replies, so they are read off the row. A row without the key is read on
    its own, the documented single-message read, at most ``HEADER_READS`` of them;
    live, only a message with no headers at all (a draft) lacks the key, and its own
    read lacks it too, so that row stays unchecked. A row whose headers never came
    back is left out, so it reads as not checked.
    """
    reads: dict[str, HeaderRead] = {}
    missing: list[str] = []
    for row in rows:
        message_id = row.get("id")
        if not isinstance(message_id, str):
            continue
        read = header_read(row)
        if read is not None:
            reads[message_id] = read
        else:
            missing.append(message_id)
    wanted = missing[:HEADER_READS] if read_missing else []
    if not wanted:
        return reads
    # ``ids=False``: no id from these replies is handed out, so one that doesn't confirm
    # immutable ids isn't read again. Each is then one request, as ``_in_tab`` reckons.
    replies = await lookup.graph.batch(
        [f"/me/messages/{quote(m, safe='')}?$select={HEADER_SELECT}" for m in wanted], ids=False
    )
    for message_id, reply in zip(wanted, replies, strict=True):
        body = reply.get("body") if isinstance(reply.get("body"), dict) else {}
        read = header_read(body) if 200 <= (reply.get("status") or 0) < 300 else None
        if read is not None:
            reads[message_id] = read
    return reads


async def _immutable(lookup: Lookup, rows: list[dict]) -> list[dict]:
    """``rows`` from a ``$search`` with their ids in the process's id family.

    Live round 1: a ``$search`` hands back regular ids even when its
    Preference-Applied says immutable, while lists and filters hand back immutable
    ones, so one message could reach the agent under two ids. One
    ``POST /me/translateExchangeIds`` (restId to restImmutableEntryId; it reads and
    changes nothing) turns them into the ids the rest of the process hands out.
    Skipped when Graph gives this mailbox regular ids everywhere (family ``rest``). A
    failed or partial translation keeps the regular ids and makes the family
    ``mixed``, so the mismatch is on record rather than silent. Contact ids go the
    same way; that translation is unprobed (contracts §14, P-SR1).
    """
    wanted = [r["id"] for r in rows if isinstance(r.get("id"), str)]
    if not wanted or lookup.graph.id_family.family == "rest":
        return rows
    try:
        body = await lookup.graph.post(
            TRANSLATE_PATH,
            {
                "inputIds": wanted,
                "sourceIdType": "restId",
                "targetIdType": "restImmutableEntryId",
            },
        )
    except GraphAPIError:
        lookup.graph.id_family.observe(None)
        return rows
    targets = {
        v.get("sourceId"): v.get("targetId")
        for v in body.get("value") or []
        if isinstance(v, dict) and isinstance(v.get("targetId"), str) and v.get("targetId")
    }
    translated = [{**r, "id": targets[r["id"]]} if r.get("id") in targets else r for r in rows]
    if any(isinstance(r.get("id"), str) and r["id"] not in targets for r in rows):
        lookup.graph.id_family.observe(None)
    return translated


async def _in_tab(lookup: Lookup, rows: list[dict], tab: str) -> tuple[list[dict], int]:
    """The ``rows`` of a ``$search`` that are in the Inbox's ``tab``, and how many of them
    weren't read.

    A ``$search`` says "focused" of every message, those in Other too (measured
    2026-12-31), so each row is read by id, in ``$batch``. That is one counted request a
    row, so it comes after every other check and takes what the call has left, less the
    header reads still to come: the best matches first. A row that couldn't be read is in
    neither tab: it is left out, never guessed, and the caller says so."""
    headers = sum(1 for r in rows if header_read(r) is None)
    room = max(0, lookup.graph.budget.remaining - min(HEADER_READS, headers))
    wanted = rows[:room]
    replies = await lookup.graph.batch(
        [f"/me/messages/{quote(r['id'], safe='')}?$select={TAB_SELECT}" for r in wanted],
        ids=False,
    )
    kept, unread = [], len(rows) - len(wanted)
    for row, reply in zip(wanted, replies, strict=True):
        body = reply.get("body") if isinstance(reply.get("body"), dict) else {}
        read = body.get(TAB_SELECT) if 200 <= (reply.get("status") or 0) < 300 else None
        if read not in VALID_CLASSIFICATIONS:
            unread += 1
        elif read == tab:
            kept.append(row)
    return kept, unread


# ── People (§2.6 Q1-Q8) ───────────────────────────────────────────────────


@dataclass
class _Person:
    address: str
    name_points: int = 0
    name_kind: str | None = None
    contact_id: str | None = None
    contact_name: str | None = None
    contact_phones: str | None = None  # the saved contact's, as the owner typed them
    sent_name: str | None = None
    received_name: str | None = None
    written: tuple[int, datetime | None, str] | None = None  # count, last, basis
    first_sent: datetime | None = None
    received_only: bool = False
    # Whether a name that matched the words came from the owner's own mail or contacts:
    # a sent letter's recipient name, a saved contact, or the exact address. Only such a
    # match may make a person known. A name seen only in received mail never does,
    # whichever query found the address; Q7 proves letters, not the name (review S1).
    trusted_name: bool = False
    first_seen: datetime | None = None
    first_seen_basis: str = "none"
    verdict: dict | None = None
    # A sender check was due on their latest message and did not run (review S2).
    check_failed: bool = False

    def take_name(self, points: int, kind: str | None, *, trusted: bool) -> None:
        """Keep the best name match; ``trusted`` when the name came from the owner."""
        if points > self.name_points:
            self.name_points, self.name_kind = points, kind
        if points and trusted:
            self.trusted_name = True

    def score(self, now: datetime) -> int:
        count, last = (self.written[0], self.written[1]) if self.written else (0, None)
        return person_score(
            name=self.name_points,
            count=count,
            last=last,
            saved_contact=self.contact_id is not None,
            now=now,
        )

    def sort_key(self, now: datetime) -> tuple:
        last = self.written[1] if self.written else None
        return (-self.score(now), 0 if self.written else 1, _time_sort(last), self.address)


def _q(words: str, prefix: str = "") -> str | None:
    """A KQL search value from the agent's words, or ``None`` when nothing is left."""
    cleaned = kql_words(words)
    return f'"{prefix}{cleaned}"' if cleaned else None


def _conversation_filter(conversation_id: str) -> str:
    """One conversation's mail, floor first as in ``mail_thread.list_thread``; sorted
    newest first here, so the latest message leads."""
    return (
        f"receivedDateTime ge {RECEIVED_FLOOR} and conversationId eq '{_literal(conversation_id)}'"
    )


def _literal(value: str) -> str:
    """``value`` inside an OData string literal: each quote doubled."""
    return value.replace("'", "''")


def _from_filter(address: str) -> str:
    """Mail from one address, with the received-time floor first (``RECEIVED_FLOOR``:
    Graph refuses an ``$orderby`` on received time unless its clause leads)."""
    return (
        f"receivedDateTime ge {RECEIVED_FLOOR} and "
        f"from/emailAddress/address eq '{_literal(address)}'"
    )


async def _people(lookup: Lookup, words: str, limit: int, *, light: bool) -> _Found:
    """Person candidates (§2.6). ``light`` is the narrowing path: Q1, Q2 and Q8 only, at
    most five requests, with no per-person reads."""
    table = await lookup.sent_table()
    people: dict[str, _Person] = {}
    contacts: list[tuple[str, str]] = []
    sources = ["sent mail"]
    # The reads that may have stopped early, for the answer's coverage line (PR 288).
    capped_reads: list[str] = []

    def person(address: str) -> _Person:
        found = people.get(address)
        if found is None:
            found = people[address] = _Person(address)
            entry = table.get(address)
            if entry is not None:
                found.written = (entry.count, entry.last, "scan")
                found.sent_name, found.first_sent = entry.name, entry.first
        return found

    if is_valid_address(words.strip()):
        address = words.strip().lower()
        target = person(address)
        target.take_name(100, "address", trusted=True)
        if not light:
            sources.append("contacts")
            body = await lookup.graph.get(
                "/me/contacts",
                {
                    "$filter": f"emailAddresses/any(a:a/address eq '{_literal(address)}')",
                    "$select": CONTACT_EXACT_SELECT,
                    "$top": 5,
                },
            )
            for row in body.get("value") or []:
                target.contact_id = row.get("id") if isinstance(row.get("id"), str) else None
                target.contact_name = row.get("displayName")
                target.contact_phones = contact_phones(row)
                break
            await _enrich(lookup, [target], words)
        return _Found(
            ranked=[_person_candidate(target, table, contacts, lookup.now, checked=not light)],
            exact=True,
            sources=sources,
        )

    for entry in table.entries.values():
        points, kind = name_match(words, entry.name, entry.address)
        if points:
            person(entry.address).take_name(points, kind, trusted=True)
    from_sent = bool(people)

    search = _q(words)
    from_contacts = False
    if search:
        sources.append("contacts")
        body = await lookup.graph.get(
            "/me/contacts",
            {"$search": search, "$select": CONTACT_SEARCH_SELECT, "$top": SEARCH_TOP},
        )
        if _came_back_full(body, SEARCH_TOP):
            capped_reads.append(f"contacts_beyond_{SEARCH_TOP}")
        for row in await _immutable(lookup, body.get("value") or []):
            display = row.get("displayName") if isinstance(row.get("displayName"), str) else None
            given_surname = " ".join(
                str(row.get(k) or "") for k in ("givenName", "surname")
            ).strip()
            for email in row.get("emailAddresses") or []:
                address = str((email or {}).get("address") or "").strip().lower()
                if not is_valid_address(address) or address in table.me:
                    continue
                contacts.append((display or "", address))
                best = max(
                    name_match(words, display, address), name_match(words, given_surname, address)
                )
                if best[0]:
                    found = person(address)
                    found.take_name(*best, trusted=True)
                    found.contact_id = row.get("id") if isinstance(row.get("id"), str) else None
                    found.contact_name = display
                    found.contact_phones = contact_phones(row)
                    from_contacts = True

    if search and not light and len(people) < limit:
        # Q4: people who only wrote to the owner. They are discovered, never ranked up.
        sources.append("received mail")
        body = await lookup.graph.get(
            "/me/messages",
            {"$search": _q(words, "from:"), "$select": "from,receivedDateTime", "$top": SEARCH_TOP},
        )
        if _came_back_full(body, SEARCH_TOP):
            capped_reads.append(f"received_mail_beyond_{SEARCH_TOP}")
        for row in body.get("value") or []:
            address, name = sender_of(row)
            if not address or address in table.me or not is_valid_address(address):
                continue
            points, kind = name_match(words, name, address)
            if not points:
                continue
            known_already = address in people
            found = person(address)
            # A name from received mail: it finds the person, never makes them known.
            found.take_name(points, kind, trusted=False)
            found.received_name = found.received_name or name
            if not known_already and found.written is None:
                found.received_only = True

    if search and not from_sent and not from_contacts:
        # Q8: people written to more than the scanned letters ago.
        sources.append("older sent mail")
        body = await lookup.graph.get(
            SENT_PATH,
            {"$search": _q(words, "to:"), "$select": RECIPIENTS_SELECT, "$top": SEARCH_TOP},
        )
        hits: dict[str, list[datetime | None]] = {}
        for row in body.get("value") or []:
            if is_meeting_message(row):
                continue
            for address, name in recipients(row):
                if address in table.me or not is_valid_address(address):
                    continue
                points, kind = name_match(words, name, address)
                if points:
                    found = person(address)
                    # The recipient name on the owner's own letter: a trusted name.
                    found.take_name(points, kind, trusted=True)
                    found.sent_name = found.sent_name or name
                    hits.setdefault(address, []).append(parse_time(row.get("sentDateTime")))
        for address, times in hits.items():
            found = people[address]
            if found.written is None:
                stamps = [t for t in times if t is not None]
                found.written = (len(times), max(stamps) if stamps else None, "search")
                found.received_only = False

    ordered = sorted(people.values(), key=lambda p: p.sort_key(lookup.now))
    if not light:
        await _enrich(lookup, ordered[:ENRICHED], words)
    if lookup.sent_capped and "older sent mail" not in sources:
        capped_reads.insert(0, f"sent_mail_beyond_{SENT_PAGES * 100}")
    return _Found(
        ranked=[
            _person_candidate(p, table, contacts, lookup.now, checked=not light)
            for p in people.values()
        ],
        sources=sources,
        notes={"person_reads_capped": capped_reads} if capped_reads else {},
    )


async def _enrich(lookup: Lookup, chosen: list[_Person], words: str) -> None:
    """The per-person reads for the top candidates (§2.6): the latest received message
    and its sender check (Q6), letters beyond the scan (Q7), then first contact (Q5)
    under its own timeout."""
    if not chosen:
        return
    urls: list[str] = []
    slots: list[tuple[str, _Person]] = []
    for p in chosen:
        # Q6: the latest message from them, with its headers for the sender check.
        urls.append(
            build_url(
                "/me/messages",
                {
                    "$filter": _from_filter(p.address),
                    "$orderby": "receivedDateTime desc",
                    "$top": 1,
                    "$select": HEADER_SELECT,
                },
            )
        )
        slots.append(("latest", p))
        if p.written is None:
            # Q7: letters to them older than the scan.
            urls.append(
                build_url(
                    SENT_PATH,
                    {
                        "$search": f'"recipients:{p.address}"',
                        "$select": RECIPIENTS_SELECT,
                        "$top": SEARCH_TOP,
                    },
                )
            )
            slots.append(("letters", p))
    replies = await lookup.graph.batch(urls)

    needs_read: list[tuple[str, _Person]] = []
    for (slot, p), reply in zip(slots, replies, strict=True):
        if not 200 <= (reply.get("status") or 0) < 300:
            # Left as not done, and nothing is assumed: a failed sender check keeps
            # the person from being acted on alone (review S2).
            p.check_failed = p.check_failed or slot == "latest"
            continue
        rows = (reply.get("body") or {}).get("value") or []
        if slot == "latest" and rows:
            row = rows[0]
            _, name = sender_of(row)
            p.received_name = p.received_name or name
            if "internetMessageHeaders" in row:
                p.verdict = sender_auth.sender_authentication(_headers_of(row), p.address)
            elif isinstance(row.get("id"), str):
                # P-F5: headers may not come back on a list. The fallback is the
                # documented single-message read (contracts §2.6 Q6).
                needs_read.append((row["id"], p))
        elif slot == "letters":
            # P-SE1, settled live: KQL `recipients:probe@example.com` also returns a
            # letter to `probe@example.com.example`. Only letters that really list the
            # address count, and meeting messages never do.
            letters = [
                row
                for row in rows
                if not is_meeting_message(row) and any(a == p.address for a, _ in recipients(row))
            ]
            if letters:
                dated = [t for t in (parse_time(r.get("sentDateTime")) for r in letters) if t]
                p.written = (len(letters), max(dated) if dated else None, "search")
                p.received_only = False
                # These letters prove the owner wrote to the address. Their recipient
                # names are the owner's own, so one matching the words is trusted.
                for row in letters:
                    for address, name in recipients(row):
                        if address == p.address and name and name_match(words, name, address)[0]:
                            p.trusted_name = True
                            p.sent_name = p.sent_name or name
    if needs_read:
        reads = await _header_reads(lookup, [{"id": m} for m, _ in needs_read])
        for message_id, p in needs_read:
            read = reads.get(message_id)
            p.verdict = read.verdict if read is not None else None
            p.check_failed = p.verdict is None

    # Q5: the first message ever received from them.
    first_urls = [
        build_url(
            "/me/messages",
            {
                "$filter": _from_filter(p.address),
                "$orderby": "receivedDateTime asc",
                "$top": 1,
                "$select": "id,receivedDateTime",
            },
        )
        for p in chosen
    ]
    try:
        # P-LAT1: on a large mailbox this walk can be long, so it has its own limit.
        firsts = await asyncio.wait_for(lookup.graph.batch(first_urls), FIRST_SEEN_TIMEOUT_S)
    except asyncio.TimeoutError:
        for p in chosen:
            p.first_seen, p.first_seen_basis = None, "none"
        return
    for p, reply in zip(chosen, firsts, strict=True):
        rows = []
        if 200 <= (reply.get("status") or 0) < 300:
            rows = (reply.get("body") or {}).get("value") or []
        seen = parse_time(rows[0].get("receivedDateTime")) if rows else None
        if seen is not None:
            p.first_seen, p.first_seen_basis = seen, "received"
        elif p.first_sent is not None:
            p.first_seen, p.first_seen_basis = p.first_sent, "sent"


def _came_back_full(body: dict, top: int) -> bool:
    """A ``$top``-bounded read that came back full or with a nextLink: it may have more."""
    return bool(body.get("@odata.nextLink")) or len(body.get("value") or []) >= top


def contact_phones(row: dict) -> str | None:
    """A contact's phone numbers, business first, as one line, or ``None``."""
    numbers = [
        *(row.get("businessPhones") or []),
        *([row["mobilePhone"]] if row.get("mobilePhone") else []),
        *(row.get("homePhones") or []),
    ]
    # Whole numbers only, as many as fit the cap: never one cut in the middle.
    kept: list[str] = []
    for number in (str(n) for n in numbers if n):
        if len(", ".join([*kept, number])) > OTHERS_WROTE_CAPS["phones"]:
            break
        kept.append(number)
    return ", ".join(kept) or None


def _person_candidate(
    p: _Person,
    table: SentTable,
    contacts: list[tuple[str, str]],
    now: datetime,
    *,
    checked: bool,
) -> Candidate:
    """A person candidate (§2.4). ``checked``: whether the per-person reads ran."""
    names = [n for n in (p.contact_name, p.sent_name, p.received_name) if n]
    warnings: dict[str, dict] = {}
    for name in names or [None]:
        for w in person_warnings(
            p.address, name, table, written=p.written is not None, contacts=contacts
        ):
            warnings.setdefault(w["code"], w)
    auth = sender_auth_result(p.verdict)
    if p.received_only or (p.written is not None and not p.trusted_name):
        warnings.setdefault("received_only", warn("received_only"))
    if auth["result"] == "failed":
        warnings.setdefault("sender_failed", warn("sender_failed"))

    reasons = []
    if p.name_kind:
        reasons.append(why(_NAME_WHY[p.name_kind]))
    written_to = None
    if p.written is not None:
        count, last, basis = p.written
        written_to = {"count": count, "last": utc(last) if last else None, "basis": basis}
        reasons.append(why("written_to", **{k: v for k, v in written_to.items() if v is not None}))
    if p.contact_id is not None:
        reasons.append(why("saved_contact"))

    score = p.score(now)
    item = {
        "kind": "person",
        "id": f"person:{p.address}",
        "address": p.address,
        "contact_id": p.contact_id,
        "first_seen": utc(p.first_seen) if p.first_seen else None,
        "first_seen_basis": p.first_seen_basis,
        "written_to": written_to,
        "sender_auth": auth,
        "signals": {
            "score": score,
            "name_match": p.name_kind,
            "saved_contact": p.contact_id is not None,
        },
        "why": reasons,
        "warnings": list(warnings.values()),
        "others_wrote": others_wrote(name=names[0] if names else None, phones=p.contact_phones),
    }
    return Candidate(
        item=item,
        known=p.written is not None and p.trusted_name,
        sort_key=p.sort_key(now),
        # The light path makes no sender check at all, so it never acts alone.
        check_missing=p.check_failed or not checked,
    )


# ── Mail: message, thread, file, draft ────────────────────────────────────


async def _mail(
    lookup: Lookup, kind: str, words: str, filters: Filters, purpose: str, limit: int
) -> _Found:
    select = MESSAGE_SELECT

    # §2.2 step 1: exact references.
    if kind in ("message", "draft") and _id_shaped(words):
        try:
            row = await lookup.graph.get(
                f"/me/messages/{quote(words, safe='')}", {"$select": select}
            )
        except GraphAPIError as error:
            if not _missing(error):
                raise
        else:
            if kind == "draft" and row.get("isDraft") is True:
                return _Found(
                    ranked=[_draft_candidate(row, words, search=False)],
                    exact=True,
                    sources=["drafts"],
                )
            if kind == "message":
                table = await lookup.sent_table()
                reads = await _header_reads(lookup, _others([row], table), read_missing=False)
                return _Found(
                    ranked=[_mail_candidate(row, table, reads, words, None, search=False)],
                    exact=True,
                    sources=["mail"],
                )
    if kind == "thread" and _id_shaped(words):
        try:
            body = await lookup.graph.get(
                "/me/messages",
                {
                    "$filter": _conversation_filter(words),
                    "$orderby": "receivedDateTime desc",
                    "$top": 10,
                    "$select": MESSAGE_SELECT,
                },
            )
        except GraphAPIError as error:
            if not _missing(error):
                raise
        else:
            rows = body.get("value") or []
            if rows:
                table = await lookup.sent_table()
                count = None if body.get("@odata.nextLink") else len(rows)
                reads = await _header_reads(lookup, _others(rows, table), read_missing=False)
                candidate = _thread_candidate(rows, table, reads, words, search=False, count=count)
                return _Found(ranked=[candidate], exact=True, sources=["mail"])
    if kind == "message" and words.startswith("<") and words.endswith(">") and "@" in words:
        # The shape of `mail_read.resolve_message_id` (reuse of its query), read here so
        # the ids come back in this process's id family (contracts §6.3).
        literal = validate_internet_message_id(words).replace("'", "''")
        body = await lookup.graph.get(
            "/me/messages",
            {"$filter": f"internetMessageId eq '{literal}'", "$select": select, "$top": 10},
        )
        table = await lookup.sent_table()
        rows = body.get("value") or []
        reads = await _header_reads(lookup, _others(rows, table), read_missing=False)
        ranked = [_mail_candidate(r, table, reads, words, None, search=False) for r in rows]
        return _Found(ranked=ranked, exact=len(rows) == 1, sources=["mail"])

    senders = await _sender_addresses(lookup, filters, purpose, limit)
    if isinstance(senders, _Found):
        return senders

    select = SEARCH_MESSAGE_SELECT
    path = "/me/messages"
    if kind == "draft":
        path = "/me/mailFolders/drafts/messages"
    elif filters.folder:
        folder_id = await resolve_folder_id(lookup.sdk, filters.folder)
        path = f"/me/mailFolders/{quote(folder_id, safe='')}/messages"

    selection = MailSelection(
        words=words,
        folder=filters.folder,
        from_=senders,
        newer_than=filters.after,
        older_than=filters.before,
        has_attachments=True if kind == "file" else filters.has_file,
        focused=filters.tab,
    )
    query = {"$search": search_kql(selection), "$select": select, "$top": SEARCH_TOP}
    if kind == "draft":
        body = await lookup.graph.get(path, query)  # the owner's own: no sent table
    else:
        # The search and the sent table in one request: neither needs the other, and
        # the table's reply still sets the id family before the search's ids are
        # translated (step 7a, step 0).
        body = await lookup.get_with_sent_table(path, query)
    rows = [r for r in body.get("value") or [] if matches_locally(r, selection)]
    not_searched: list[str] = []
    if body.get("@odata.nextLink"):
        not_searched.append(f"matches after the first {SEARCH_TOP}")
    # P-AT1, settled live: KQL `attachment:` matches only the start of a file's name,
    # which this words search finds too, so no second search is sent. A word inside a
    # name is found only by the local match on the fetched attachment names below.
    notes = {"selection": selection.echo(), "sender_resolved": senders[0] if senders else None}
    if kind == "draft":
        # The owner's own: no sent table is needed to know them.
        rows = await _immutable(lookup, rows)
        ranked = [_draft_candidate(r, words) for r in rows if r.get("isDraft") is not False]
        return _Found(ranked=ranked, sources=["drafts"], notes=notes, not_searched=not_searched)
    rows = [r for r in rows if r.get("isDraft") is not True]
    # The sent table's list reply comes first, so the id family is known before the
    # search's ids are translated into it.
    table = await lookup.sent_table()
    rows = await _immutable(lookup, rows)
    sources = ["mail"]

    # Provisional order, to choose whose tab and headers are read.
    rows.sort(key=lambda r: _mail_sort(r, words, table))
    if filters.tab is not None:
        rows, unread = await _in_tab(lookup, rows, filters.tab)
        if unread:
            one = "message" if unread == 1 else "messages"
            not_searched.append(f"{unread} matching {one} whose tab (Focused or Other) wasn't read")
    if kind == "thread":
        threads: dict[str, list[dict]] = {}
        for row in rows:
            threads.setdefault(str(row.get("conversationId") or row.get("id")), []).append(row)
        latest = [
            max(group, key=lambda r: r.get("receivedDateTime") or "") for group in threads.values()
        ]
        latest.sort(key=lambda r: _mail_sort(r, words, table))
        reads = await _header_reads(lookup, _others(latest, table))
        ranked = [
            _thread_candidate(
                threads[str(r.get("conversationId") or r.get("id"))],
                table,
                reads,
                words,
                search=True,
            )
            for r in latest
        ]
        return _Found(ranked=ranked, sources=sources, notes=notes, not_searched=not_searched)

    if kind == "file":
        with_files = rows[:FILE_MESSAGES]
        if len(rows) > FILE_MESSAGES:
            not_searched.append(f"the files of matching messages after the first {FILE_MESSAGES}")
        replies = await lookup.graph.batch(
            [
                f"/me/messages/{quote(r['id'], safe='')}/attachments?$select={ATTACHMENT_SELECT}"
                for r in with_files
            ]
        )
        found_files: list[tuple[dict, dict]] = []
        unread = 0
        for row, reply in zip(with_files, replies, strict=True):
            if not 200 <= (reply.get("status") or 0) < 300:
                unread += 1
                continue
            for attachment in (reply.get("body") or {}).get("value") or []:
                if attachment.get("isInline") is True:
                    continue
                if label_score(words, attachment.get("name")) > 0:
                    found_files.append((row, attachment))
        if unread:
            not_searched.append(f"the files of {unread} matching messages whose list failed")
        file_rows = list({r["id"]: r for r, _ in found_files}.values())
        reads = await _header_reads(lookup, _others(file_rows, table))
        ranked = [_file_candidate(r, a, table, reads, words) for r, a in found_files]
        return _Found(ranked=ranked, sources=sources, notes=notes, not_searched=not_searched)

    reads = await _header_reads(lookup, _others(rows, table))
    ranked = [_mail_candidate(r, table, reads, words, filters.folder) for r in rows]
    return _Found(ranked=ranked, sources=sources, notes=notes, not_searched=not_searched)


async def _sender_addresses(
    lookup: Lookup, filters: Filters, purpose: str, limit: int
) -> list[str] | _Found:
    """The sender filter's addresses, through the light path unless it's an address; or
    the answer when a name is not one person (nothing, or the people to choose from)."""
    if not filters.sender:
        return []
    if is_valid_address(filters.sender.strip()):
        return [filters.sender.strip().lower()]
    # A name narrows through the light path (§2.6). An ambiguous sender is answered
    # with the people, so the next call can pass one address.
    limit = min(limit, LIMIT_MAX)
    light = await _people(lookup, filters.sender, limit, light=True)
    people = _finish(lookup, "person", filters.sender, Filters(), limit, light)
    if people.outcome == "nothing_found":
        return _Found(sources=people.sources, notes={"sender_resolved": None})
    chosen = people.proceed(purpose)
    if chosen is None:
        return _Found(ranked=people.candidates, sources=people.sources, kind="person")
    return [chosen.item["address"]]


def listing_query(selection: MailSelection, limit: int) -> dict:
    """A listing's query (§4.3 filter mode): newest first, counted, and one row past
    ``limit``, to tell where the next page starts."""
    return {
        "$filter": filter_query(selection),
        "$orderby": "receivedDateTime desc",
        "$select": MESSAGE_SELECT,
        "$top": limit + 1,
        "$count": "true",
    }


def continuation(
    first: datetime, last: datetime, following: datetime | None
) -> tuple[datetime, bool]:
    """Where a newest-first listing goes on: ``(before, crowded)``, ``before`` exclusive.

    ``first`` and ``last`` are the newest and oldest shown, ``following`` the next row
    not shown (``None``: not known). Graph gives whole seconds, so:

    - the next row in an earlier second: ``last``. Nothing repeats, nothing is skipped.
    - the next row in ``last``'s second, or not known: a second later, so that second
      shows again rather than lose a row. That is progress only while the page reaches
      past it to a newer second (review S1).
    - the whole page in that one second, and more of it may follow: no ``before`` lists
      the rest of the second (there is no tie-break finer than a second), and a second
      later would list this page again forever. So ``last``: the next call goes on to
      older mail, and ``crowded`` is true, for the line to say some of it is not listed.
    """
    first, last = first.replace(microsecond=0), last.replace(microsecond=0)
    if following is not None and following.replace(microsecond=0) < last:
        return last, False
    later = last + timedelta(seconds=1)
    if later <= first:
        return later, False
    return last, True


async def _listed_mail(lookup: Lookup, filters: Filters, limit: int) -> _Found:
    """The mail a filter selects in one folder, or in all mail, newest first (§4.3
    filter mode): no words, so no ranking, no search caveats and no id translation."""
    senders = await _sender_addresses(lookup, filters, "read", limit)
    if isinstance(senders, _Found):
        return senders
    path = "/me/messages"
    if filters.folder:
        folder_id = await resolve_folder_id(lookup.sdk, filters.folder)
        if _id_shaped(filters.folder):
            # find refuses Drafts by name before any request; a folder given by its id
            # (a name resolves to an id too, so the reference decides) needs one read.
            drafts = await lookup.graph.get("/me/mailFolders/drafts", {"$select": "id"}, ids=False)
            if drafts.get("id") == folder_id:
                raise ValueError(DRAFTS_REFUSED)
        path = f"/me/mailFolders/{quote(folder_id, safe='')}/messages"
    selection = MailSelection(
        folder=filters.folder,
        from_=senders,
        newer_than=filters.after,
        older_than=filters.before,
        has_attachments=filters.has_file,
        focused=filters.tab,
    )
    body = await lookup.get_with_sent_table(path, listing_query(selection, limit))
    rows = [
        r for r in body.get("value") or [] if isinstance(r, dict) and r.get("isDraft") is not True
    ]
    shown = rows[:limit]
    more = len(rows) > limit or bool(body.get("@odata.nextLink"))
    total, exact = len(shown) + (1 if more else 0), not more
    count = body.get("@odata.count")
    # P-F1: `$count` is exact; but with a row past the page in hand, a count no larger
    # than the page is behind what was read (review S3), and is not taken.
    if isinstance(count, int) and not isinstance(count, bool):
        if count > len(shown) or (count == len(shown) and not more):
            total, exact = count, True
    table = await lookup.sent_table()
    reads = await _header_reads(lookup, _others(shown, table))
    ranked = []
    for at, row in enumerate(shown):
        candidate = _mail_candidate(row, table, reads, "", filters.folder, search=False)
        candidate.sort_key = (at,)  # Graph's order: newest first
        ranked.append(candidate)
    notes: dict = {
        "selection": selection.echo(),
        "sender_resolved": senders[0] if senders else None,
        "listed": "newest first",
    }
    next_before = None
    times = [parse_time(r.get("receivedDateTime")) for r in shown]
    if more and times and times[0] is not None and times[-1] is not None:
        beyond = parse_time(rows[limit].get("receivedDateTime")) if len(rows) > limit else None
        next_before, crowded = continuation(times[0], times[-1], beyond)
        notes["next_before"] = utc(next_before)
        if crowded:
            notes["crowded_second"] = utc(next_before)
    unchecked = sum(1 for c in ranked if c.check_missing)
    if unchecked:
        notes["senders_not_checked"] = unchecked
    return _Found(
        ranked=ranked,
        sources=["mail"],
        notes=notes,
        listed="newest first",
        total=total,
        total_exact=exact,
        next_before=next_before,
    )


def _from_owner(row: dict, table: SentTable) -> bool:
    """Whether the owner really sent this message: it is in Sent Items, or a draft.

    Never the From address: that is the one field a sender picks freely, so mail in
    the Inbox or Junk that claims the owner's own address is someone else's until
    its sender check says otherwise (review B1). Mail the owner sent and later moved
    out of Sent Items is treated the same way, which only costs a `single`.
    """
    if row.get("isDraft") is True:
        return True
    folder = row.get("parentFolderId")
    return table.sent_folder is not None and folder == table.sent_folder


def _others(rows: list[dict], table: SentTable) -> list[dict]:
    """Rows the owner didn't send: each gets a sender check, the owner's addresses included."""
    return [r for r in rows if not _from_owner(r, table)]


def _known_sender(row: dict, table: SentTable) -> bool:
    """The known test for a message (§2.2): the owner sent it, or its sender is written to."""
    if _from_owner(row, table):
        return True
    address = _address(sender_of(row)[0])
    return address is not None and address not in table.me and table.get(address) is not None


def _mail_sort(row: dict, words: str, table: SentTable) -> tuple:
    score = label_score(words, row.get("subject")) + 10
    score += 15 if _known_sender(row, table) else 0
    return (-score, _time_sort(parse_time(row.get("receivedDateTime"))), str(row.get("id")))


def _list_mail_warnings(read: HeaderRead) -> list[dict]:
    """``bulk_sender`` and ``auto_generated``, from headers that were read. Not blocking:
    a newsletter is still something to open, archive or tidy."""
    found = [warn("bulk_sender")] if read.bulk else []
    return found + ([warn("auto_generated")] if read.auto else [])


def _from(
    row: dict, table: SentTable, reads: dict[str, HeaderRead], *, list_mail: bool = False
) -> tuple[dict, dict, list[dict], bool]:
    """``from`` for an item, the text for ``others_wrote``, warnings, and whether the
    sender check that was due is missing (it failed, or was never made).

    ``list_mail``: the warnings also say whether the headers mark mailing-list or
    machine mail (a message item's, 1.37.1: the B023 eval's agent, listing an Inbox
    with no words, had only subjects to tell a newsletter by). Only from headers that
    were read: mail the owner sent, and a row whose headers never came back, get
    neither, as they get no sender check.
    """
    address, name = sender_of(row)
    valid = _address(address)
    owner = _from_owner(row, table)
    read = None if owner else reads.get(str(row.get("id")))
    verdict = read.verdict if read is not None else None
    auth = sender_auth_result(verdict)
    shown = {"address": valid, "known": _known_sender(row, table), "sender_auth": auth}
    wrote: dict = {"name": name}
    warnings = _verdict_warnings(auth["result"])
    if not owner:
        warnings += _sender_warnings(valid, name, table)
    if address and not valid:
        wrote["address_text"] = address
        warnings.append(warn("invalid_address"))
    if list_mail and read is not None:
        warnings += _list_mail_warnings(read)
    return shown, wrote, warnings, not owner and verdict is None


def _search_warnings(search: bool) -> list[dict]:
    return [warn("search_ranked"), warn("index_lag_possible")] if search else []


def _to_me(row: dict, table: SentTable) -> str:
    if any(a in table.me for a, _ in recipients(row, ("toRecipients",))):
        return "to"
    if any(a in table.me for a, _ in recipients(row, ("ccRecipients",))):
        return "cc"
    return "none"


def _flag(row: dict) -> dict | None:
    flag = row.get("flag") if isinstance(row.get("flag"), dict) else {}
    status = flag.get("flagStatus")
    if status not in ("flagged", "complete"):
        return None
    start, due = _graph_time(flag.get("startDateTime")), _graph_time(flag.get("dueDateTime"))
    return {
        "status": status,
        "start": utc(start) if start else None,
        "due": utc(due) if due else None,
    }


def _mail_candidate(
    row: dict,
    table: SentTable,
    reads: dict[str, HeaderRead],
    words: str,
    folder: str | None,
    *,
    search: bool = True,
) -> Candidate:
    shown, wrote, warnings, unchecked = _from(row, table, reads, list_mail=True)
    received_at = parse_time(row.get("receivedDateTime"))
    score = label_score(words, row.get("subject")) + (10 if search else 0)
    score += 15 if shown["known"] else 0
    reasons = [why("search_match")] if search else []
    owner = _from_owner(row, table)
    if shown["known"] and not owner:
        reasons.append(why("sender_written_to"))
    to_me = _to_me(row, table)
    if to_me == "to":
        reasons.append(why("you_are_on_to"))
    elif to_me == "cc":
        reasons.append(why("you_are_on_cc"))
    if row.get("hasAttachments") is True:
        reasons.append(why("has_attachments"))
    if row.get("importance") == "high":
        reasons.append(why("high_importance"))
    item = {
        "kind": "message",
        "id": row.get("id"),
        "conversation_id": row.get("conversationId"),
        "received": utc(received_at) if received_at else None,
        "folder": sanitize_output(folder) if folder else None,
        "folder_id": row.get("parentFolderId"),
        "from": shown,
        "to_me": to_me,
        "has_attachments": row.get("hasAttachments") is True,
        "is_read": row.get("isRead") is True,
        "flag": _flag(row),
        "meeting": meeting_of_row(row, yours=owner),
        "first_seen": None,
        "signals": {"score": score, "name_match": None, "saved_contact": False},
        "why": reasons,
        "warnings": _search_warnings(search) + warnings,
        "others_wrote": others_wrote(
            subject=row.get("subject"),
            preview=row.get("bodyPreview"),
            name=wrote.get("name"),
            address_text=wrote.get("address_text"),
        ),
    }
    return Candidate(
        item=item,
        known=shown["known"],
        sort_key=(-score, _time_sort(received_at), str(row.get("id"))),
        check_missing=unchecked,
    )


def _thread_candidate(
    rows: list[dict],
    table: SentTable,
    reads: dict[str, HeaderRead],
    words: str,
    *,
    search: bool,
    count: int | None = None,
) -> Candidate:
    last = max(rows, key=lambda r: r.get("receivedDateTime") or "")
    shown, wrote, warnings, unchecked = _from(last, table, reads)
    last_at = parse_time(last.get("receivedDateTime"))
    # The owner's messages in the thread are the ones in Sent Items, not the ones whose
    # From names them (review B1).
    mine = [r for r in rows if _from_owner(r, table)]
    score = label_score(words, last.get("subject")) + (10 if search else 0)
    score += 15 if shown["known"] or mine else 0
    reasons = [why("search_match")] if search else []
    if mine:
        stamps = [t for t in (parse_time(r.get("receivedDateTime")) for r in mine) if t]
        at = {"at": utc(max(stamps))} if stamps else {}
        reasons.append(why("you_wrote_in_thread", **at))
    elif shown["known"]:
        reasons.append(why("sender_written_to"))
    from_me = _from_owner(last, table)
    conversation = last.get("conversationId")
    item = {
        "kind": "thread",
        "id": conversation,
        "conversation_id": conversation,
        "last_message_id": last.get("id"),
        "last_from": {"address": shown["address"], "known": shown["known"]},
        "last_at": utc(last_at) if last_at else None,
        "message_count": count,
        "waits_on": "them" if from_me else "me",
        "waiting_since": utc(last_at) if last_at else None,
        "first_seen": None,
        "sender_auth": shown["sender_auth"],
        "signals": {"score": score, "name_match": None, "saved_contact": False},
        "why": reasons,
        "warnings": _search_warnings(search) + warnings,
        "others_wrote": others_wrote(
            subject=last.get("subject"),
            preview=last.get("bodyPreview"),
            name=wrote.get("name"),
            address_text=wrote.get("address_text"),
        ),
    }
    return Candidate(
        item=item,
        known=bool(mine) or shown["known"],
        sort_key=(-score, _time_sort(last_at), str(conversation)),
        check_missing=unchecked,
    )


def _file_candidate(
    row: dict, attachment: dict, table: SentTable, reads: dict[str, HeaderRead], words: str
) -> Candidate:
    shown, wrote, warnings, unchecked = _from(row, table, reads)
    received_at = parse_time(row.get("receivedDateTime"))
    score = label_score(words, attachment.get("name")) + 10 + (15 if shown["known"] else 0)
    content_type = str(attachment.get("contentType") or "").strip().lower()
    size = attachment.get("size")
    reasons = [why("search_match")]
    if shown["known"] and not _from_owner(row, table):
        reasons.append(why("sender_written_to"))
    item = {
        "kind": "file",
        "id": attachment.get("id"),
        "message_id": row.get("id"),
        "size": size if isinstance(size, int) and not isinstance(size, bool) else None,
        "content_type": content_type
        if _MIME_TYPE.fullmatch(content_type) and len(content_type) <= MIME_TYPE_MAX
        else None,
        "from": shown,
        "received": utc(received_at) if received_at else None,
        "first_seen": None,
        "signals": {"score": score, "name_match": None, "saved_contact": False},
        "why": reasons,
        "warnings": _search_warnings(True) + warnings,
        "others_wrote": others_wrote(
            file_name=attachment.get("name"),
            subject=row.get("subject"),
            name=wrote.get("name"),
            address_text=wrote.get("address_text"),
        ),
    }
    return Candidate(
        item=item,
        known=shown["known"],
        sort_key=(-score, _time_sort(received_at), str(attachment.get("id"))),
        check_missing=unchecked,
    )


def _draft_candidate(row: dict, words: str, *, search: bool = True) -> Candidate:
    """A draft: the owner's own, so it always passes the known test."""
    score = label_score(words, row.get("subject")) + (10 if search else 0)
    to = [a for a, _ in recipients(row, ("toRecipients", "ccRecipients")) if is_valid_address(a)]
    item = {
        "kind": "draft",
        "id": row.get("id"),
        "conversation_id": row.get("conversationId"),
        "to": to,
        "has_attachments": row.get("hasAttachments") is True,
        "signals": {"score": score, "name_match": None, "saved_contact": False},
        "why": [why("search_match")] if search else [],
        "warnings": _search_warnings(search),
        "others_wrote": others_wrote(subject=row.get("subject"), preview=row.get("bodyPreview")),
    }
    received_at = parse_time(row.get("receivedDateTime"))
    return Candidate(
        item=item, known=True, sort_key=(-score, _time_sort(received_at), str(row.get("id")))
    )


# ── Events ────────────────────────────────────────────────────────────────


async def _events(lookup: Lookup, words: str, filters: Filters) -> _Found:
    """Events on the owner's calendars (§2.6): calendar views, matched locally on the
    subject and on attendee names and addresses, since Graph has no search on events."""
    if _id_shaped(words):
        try:
            row = await lookup.graph.get(
                f"/me/events/{quote(words, safe='')}", {"$select": EVENT_SELECT}
            )
        except GraphAPIError as error:
            if not _missing(error):
                raise
        else:
            table = await lookup.sent_table() if row.get("isOrganizer") is not True else None
            return _Found(
                ranked=[_event_candidate(row, None, table, words, lookup)],
                exact=True,
                sources=["your calendars"],
            )

    start, end = filters.window or (
        lookup.now - EVENT_DEFAULT_BACK,
        lookup.now + EVENT_DEFAULT_AHEAD,
    )
    calendars = await fetch_all_calendars(lookup.sdk)
    calendars.sort(key=lambda c: 0 if getattr(c, "is_default_calendar", False) else 1)
    matched: dict[str, tuple[dict, str]] = {}
    not_searched: list[str] = []
    if len(calendars) > EVENT_CALENDARS:
        not_searched.append(
            f"{len(calendars) - EVENT_CALENDARS} more calendars after the first {EVENT_CALENDARS}"
        )
    for calendar in calendars[:EVENT_CALENDARS]:
        body = await lookup.graph.get(
            f"/me/calendars/{quote(calendar.id, safe='')}/calendarView",
            {
                "startDateTime": utc(start),
                "endDateTime": utc(end),
                "$select": EVENT_SELECT,
                "$top": EVENT_TOP,
            },
        )
        for page in range(EVENT_PAGES):
            for row in body.get("value") or []:
                if isinstance(row.get("id"), str) and _event_match(words, row):
                    matched.setdefault(row["id"], (row, calendar.id))
            link = body.get("@odata.nextLink")
            if not isinstance(link, str) or not link:
                break
            if page == EVENT_PAGES - 1:
                not_searched.append(
                    f"events after the first {EVENT_PAGES * EVENT_TOP} on calendar {calendar.id}"
                )
                break
            body = await lookup.graph.follow(link)

    needs_table = any(row.get("isOrganizer") is not True for row, _ in matched.values())
    table = await lookup.sent_table() if needs_table else None
    ranked = [_event_candidate(row, cal, table, words, lookup) for row, cal in matched.values()]
    return _Found(
        ranked=ranked,
        sources=["your calendars"],
        notes={"window": {"start": utc(start), "end": utc(end)}},
        not_searched=not_searched,
    )


def _attendees(row: dict) -> list[tuple[str, str | None]]:
    """``(address, name)`` of each attendee, addresses lowercased."""
    return list(recipients(row, ("attendees",)))


def _event_match(words: str, row: dict) -> bool:
    if label_score(words, row.get("subject")):
        return True
    people = _attendees(row) + [p for p in [sender_of({"from": row.get("organizer")})] if p[0]]
    return any(name_match(words, name, address)[0] for address, name in people if address)


def _event_candidate(
    row: dict, calendar: str | None, table: SentTable | None, words: str, lookup: Lookup
) -> Candidate:
    organizer, organizer_name = sender_of({"from": row.get("organizer")})
    organizer = _address(organizer)
    # Graph's word only: an organizer address that is the owner's own proves nothing,
    # since an invitation can name any organizer (review B1). P-SI1 also checks that
    # Exchange leaves `isOrganizer` false on an incoming invitation naming the owner.
    is_organizer = row.get("isOrganizer") is True
    written = bool(table and organizer and table.get(organizer) is not None)
    response = _enum((row.get("responseStatus") or {}).get("response"), _RESPONSES, "none")
    show_as = _enum(row.get("showAs"), _SHOW_AS, "unknown")
    start, end = _graph_time(row.get("start")), _graph_time(row.get("end"))
    with_them = any(
        name_match(words, name, address)[0] for address, name in _attendees(row) if address
    )
    subject_points = label_score(words, row.get("subject"))
    score = max(subject_points, 30 if with_them else 0) + (15 if is_organizer or written else 0)

    reasons: list[dict] = []
    if is_organizer:
        reasons.append(why("organizer_you"))
    elif written:
        reasons.append(why("organizer_written_to"))
    if not is_organizer and response in ("none", "notResponded"):
        reasons.append(why("not_responded"))
    zone = ZoneInfo(lookup.zone) if lookup.zone != "UTC" else timezone.utc
    if start and start.astimezone(zone).date() == lookup.now.astimezone(zone).date():
        reasons.append(why("today"))
    if row.get("isCancelled") is True:
        reasons.append(why("cancelled"))
    if with_them:
        reasons.append(why("meeting_with_them"))

    warnings: list[dict] = []
    # P-SI1 (b), live: a received meeting that names the owner as organizer reads
    # isOrganizer false with response `organizer`; the owner's own event reads true.
    # Such a received "organizer" response is a stranger's invitation too.
    if not is_organizer and not written and response in ("none", "notResponded", "organizer"):
        warnings.append(warn("stranger_invite"))
    if show_as == "free":
        warnings.append(warn("shows_free"))
    if response == "declined":
        warnings.append(warn("declined"))
    if row.get("isAllDay") is True:
        warnings.append(warn("all_day"))
    if table is not None and not is_organizer:
        warnings += _sender_warnings(organizer, organizer_name, table)

    def when(moment: datetime | None) -> dict | None:
        if moment is None:
            return None
        return {
            "utc": utc(moment),
            "local": moment.astimezone(zone).isoformat(),
            "zone": lookup.zone,
        }

    item = {
        "kind": "event",
        "id": row.get("id"),
        "series_master_id": row.get("seriesMasterId"),
        "start": when(start),
        "end": when(end),
        "all_day": row.get("isAllDay") is True,
        "calendar": calendar,
        "is_organizer": is_organizer,
        "organizer": {"address": organizer, "known": is_organizer or written},
        "response": response,
        "show_as": show_as,
        "is_cancelled": row.get("isCancelled") is True,
        "attendee_count": len(row.get("attendees") or []),
        "first_seen": None,
        "signals": {"score": score, "name_match": None, "saved_contact": False},
        "why": reasons,
        "warnings": warnings,
        "others_wrote": others_wrote(subject=row.get("subject"), organizer_name=organizer_name),
    }
    future = start is not None and start >= lookup.now
    tie = (0, start.timestamp()) if future and start else (1, _time_sort(start))
    return Candidate(
        item=item, known=is_organizer or written, sort_key=(-score, tie, str(row.get("id")))
    )


# ── Tasks ─────────────────────────────────────────────────────────────────


def _list_name(task_list: Any) -> str:
    known = getattr(task_list, "wellknown_list_name", None)
    return str(getattr(known, "value", known) or "")


async def _tasks(lookup: Lookup, words: str, filters: Filters) -> _Found:
    """Open tasks in the owner's lists (§2.6), matched on title. The flagged-email list
    is skipped: it mirrors flagged mail.

    To Do ids are not immutable-id resources, so these replies don't speak for the
    id family (``ids=False``); P-A6 settles whether the preference touches them.
    """
    lists = [t for t in await fetch_all_task_lists(lookup.sdk) if _list_name(t) != "flaggedEmails"]
    if filters.task_list:
        wanted = filters.task_list.strip()
        lists = [
            t
            for t in lists
            if t.id == wanted or (t.display_name or "").casefold() == wanted.casefold()
        ]
        if not lists:
            raise ValueError(
                f"No task list called '{sanitize_output(wanted)[:60]}'. Pass a list's name or id."
            )
    not_searched: list[str] = []
    if len(lists) > TASK_LISTS:
        not_searched.append(
            f"{len(lists) - TASK_LISTS} more task lists after the first {TASK_LISTS}"
        )
    lists = lists[:TASK_LISTS]

    if _id_shaped(words):
        for task_list in lists:
            try:
                row = await lookup.graph.get(
                    f"/me/todo/lists/{quote(task_list.id, safe='')}/tasks/{quote(words, safe='')}",
                    ids=False,
                )
            except GraphAPIError as error:
                if not _missing(error):
                    raise
                continue
            return _Found(
                ranked=[
                    _task_candidate(
                        row, task_list.id, words, filters, lookup, task_list.display_name
                    )
                ],
                exact=True,
                sources=["your task lists"],
            )

    ranked: list[Candidate] = []
    for task_list in lists:
        path = f"/me/todo/lists/{quote(task_list.id, safe='')}/tasks"
        try:
            # P-H1a: whether To Do takes this filter on a personal account. On a 400 the
            # list is read unfiltered; open tasks are picked out locally either way.
            body = await lookup.graph.get(
                path, {"$filter": "status ne 'completed'", "$top": TASK_TOP}, ids=False
            )
        except GraphAPIError as error:
            if error.status_code != 400:
                raise
            body = await lookup.graph.get(path, {"$top": TASK_TOP}, ids=False)
        rows = body.get("value") or []
        if body.get("@odata.nextLink") or len(rows) >= TASK_TOP:
            not_searched.append(f"tasks after the first {TASK_TOP} in task list {task_list.id}")
        for row in rows:
            if row.get("status") == "completed" or not label_score(words, row.get("title")):
                continue
            if filters.window and not _due_in(row, filters.window, lookup.zone):
                continue
            ranked.append(
                _task_candidate(row, task_list.id, words, filters, lookup, task_list.display_name)
            )
    # How many lists were read, for the answer's coverage line.
    return _Found(
        ranked=ranked,
        sources=["your task lists"],
        notes={"task_lists_read": len(lists)},
        not_searched=not_searched,
    )


def _due(row: dict) -> date | None:
    raw = (
        (row.get("dueDateTime") or {}).get("dateTime")
        if isinstance(row.get("dueDateTime"), dict)
        else None
    )
    try:
        return date.fromisoformat(raw[:10]) if isinstance(raw, str) else None
    except ValueError:
        return None


def _due_in(row: dict, window: tuple[datetime, datetime], zone_name: str) -> bool:
    """Whether a task's due day starts inside ``window`` (To Do due dates are days)."""
    due = _due(row)
    if due is None:
        return False
    zone = ZoneInfo(zone_name) if zone_name != "UTC" else timezone.utc
    starts = datetime.combine(due, datetime.min.time(), tzinfo=zone)
    return window[0] <= starts < window[1]


def _task_candidate(
    row: dict,
    list_id: str,
    words: str,
    filters: Filters,
    lookup: Lookup,
    list_name: str | None = None,
) -> Candidate:
    due = _due(row)
    zone = ZoneInfo(lookup.zone) if lookup.zone != "UTC" else timezone.utc
    today = lookup.now.astimezone(zone).date()
    reasons: list[dict] = []
    if due is not None:
        if due == today:
            reasons.append(why("due_today"))
        elif due < today and row.get("status") != "completed":
            reasons.append(why("overdue", due=due.isoformat()))
        if filters.window:
            reasons.append(why("due_in_window"))
    score = label_score(words, row.get("title"))
    item = {
        "kind": "task",
        "id": row.get("id"),
        "list_id": list_id,
        "due": due.isoformat() if due else None,
        "status": _enum(row.get("status"), _TASK_STATUS, "notStarted"),
        "importance": _enum(row.get("importance"), _IMPORTANCE, "normal"),
        "linked_message_id": None,
        "signals": {"score": score, "name_match": None, "saved_contact": False},
        "why": reasons,
        "warnings": [],
        # The list's name is its owner's words (the step-6 eval: agents listed every
        # task list to name the one a match is on).
        "others_wrote": others_wrote(title=row.get("title"), task_list=list_name),
    }
    return Candidate(
        item=item,
        known=True,
        sort_key=(-score, due.isoformat() if due else "9999-12-31", str(row.get("id"))),
    )


# ── Rules and folders ─────────────────────────────────────────────────────


async def _rules(lookup: Lookup, words: str | None) -> _Found:
    """Inbox rules, matched on their names, or every one in rule order when there are
    no words. Some personal mailboxes refuse rules (403): that is reported as not
    supported, not as a failure. The page is read strictly (``inbox_rules.listing_rows``):
    a reply that isn't a rules listing fails the section, never reading as no rules."""
    try:
        body = await lookup.graph.get(inbox_rules.RULES, ids=False)
    except GraphAPIError as error:
        if error.status_code == 403:
            raise NotSupported(error) from None
        raise
    rows = inbox_rules.listing_rows(body)
    # Graph has not been seen to page rules; if it does, the rest is not claimed.
    unread = ["rules after the first page"] if body.get("@odata.nextLink") else []
    if words is None:
        exact, chosen = [], rows
    else:
        exact = [r for r in rows if r["id"] == words]
        chosen = exact or [r for r in rows if label_score(words, r.get("displayName"))]
    ranked = []
    for row in chosen:
        score = 0 if words is None else 100 if exact else label_score(words, row.get("displayName"))
        sequence = row.get("sequence")
        sequence = (
            sequence if isinstance(sequence, int) and not isinstance(sequence, bool) else None
        )
        item = {
            "kind": "rule",
            "id": row["id"],
            "enabled": row.get("isEnabled") is True,
            "sequence": sequence,
            "signals": {"score": score, "name_match": None, "saved_contact": False},
            "why": [],
            "warnings": [],
            "others_wrote": others_wrote(title=row.get("displayName")),
        }
        if inbox_rules.sends_mail_out(row):
            # Not to whom: that is `outlook_list_rules`' to show.
            item["sends_mail_out"] = True
        order = (math.inf if sequence is None else sequence,) if words is None else (-score,)
        ranked.append(Candidate(item=item, known=True, sort_key=(*order, row["id"])))
    if words is None:
        return _Found(
            ranked=ranked,
            sources=["inbox rules"],
            notes={"listed": "in rule order"},
            not_searched=unread,
            listed="in rule order",
        )
    return _Found(ranked=ranked, exact=bool(exact), sources=["inbox rules"], not_searched=unread)


def _folder_item(folder_id: str, path: str, score: int) -> Candidate:
    item = {
        "kind": "folder",
        "id": folder_id,
        "path": sanitize_output(path),
        "signals": {"score": score, "name_match": None, "saved_contact": False},
        "why": [],
        "warnings": [],
        "others_wrote": {},
    }
    return Candidate(item=item, known=True, sort_key=(-score, path.casefold(), folder_id))


async def _folders(lookup: Lookup, words: str) -> _Found:
    """A folder by well-known name, path, id or display name (``resolve_folder_id``,
    reuse). Where that refuses (an ambiguous or unknown name), the folder tree is
    walked and every folder whose name matches the words is a candidate."""
    try:
        folder_id = await resolve_folder_id(lookup.sdk, words)
    except ValueError:
        folder_id = None
    if folder_id is not None:
        if folder_id == words.strip() and _id_shaped(folder_id):
            # An id is passed through unchecked by the resolver: confirm it exists.
            try:
                row = await lookup.graph.get(
                    f"/me/mailFolders/{quote(folder_id, safe='')}",
                    {"$select": "id,displayName"},
                    ids=False,
                )
            except GraphAPIError as error:
                if not _missing(error):
                    raise
            else:
                name = (
                    row.get("displayName") if isinstance(row.get("displayName"), str) else folder_id
                )
                return _Found(
                    ranked=[_folder_item(folder_id, name, 100)], exact=True, sources=["folders"]
                )
        else:
            return _Found(
                ranked=[_folder_item(folder_id, words.strip(), 100)],
                exact=True,
                sources=["folders"],
            )

    ranked = []
    top = await fetch_all_top_level_folders(lookup.sdk)
    async for folder, path in walk_folder_tree(lookup.sdk, top):
        score = label_score(words, folder.display_name)
        if score and isinstance(folder.id, str):
            ranked.append(_folder_item(folder.id, path, score))
    return _Found(ranked=ranked, sources=["folders"])
