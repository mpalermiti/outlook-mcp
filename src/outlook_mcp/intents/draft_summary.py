"""What a draft is sent under: its reads, its seal and its summary (contracts §9.3, §12.12).

``outlook_send`` sends one draft that ``outlook_compose`` made, exactly as its summary
reads, and takes nothing but that summary and the draft's handle. Both tools work from
this module, so the summary compose hands out (``ready_to_send``) is the one send
recomputes and accepts:

- **The handle** (``HANDLES``, decided after P-UI1): compose hands out 22 random
  characters that stand for the draft's Graph id, kept in this process only (at most
  64, 15 minutes each, as plans are). The 152-character id wrapped to three rows of
  Claude Code's approval prompt and pushed the summary off an 80×24 screen. A handle
  maps only to a draft compose made in this run, for the account that made it; every
  check below still runs on that draft.

- **The reads** (``draft_reads``): the draft with its hidden properties and its body
  as HTML, its files (one page of 50), and Drafts' id. Then the sent table (Q1) and,
  for up to five recipients it doesn't hold, in sorted order, older sent mail (Q7:
  ``letters_to``), so both tools mark the same addresses.
- **The seal** (``seal_of``, ``seal_verifies``): compose marks every draft it writes
  with an HMAC under the process key over the sign-in and the draft's id. A draft the
  person wrote, one a classic tool wrote, a copy (another id) and one made before a
  restart (another key) carry none that verifies. It says where the draft came from;
  it is not a secret (§5.5).
- **The summary** (``send_summary``): at most 8 lines of 62 columns (after P-UI1),
  each starting with a Latin letter, other people's words only in a line's one «…»
  slot. What it can't undo comes first; every recipient is named in full, by address,
  never "and N more"; a lookalike gets two lines naming what it looks like. Only the
  files aggregate: a count, a total and the first name, the second name when a line is
  left. A draft that can't be shown whole is refused, never cut.
- **The checks** (``check``), in the order of §9.3's table, each a
  ``SendMismatchError`` before anything is written.

The text check is the first 11 characters (66 bits) of the base64url SHA-256 of the
body as Graph gives it under ``outlook.body-content-type="html"``, and of every file's
id, name, exact size and type from the attachments listing (review of #311, S2): the
files lines show a count, a rounded total and two names, and the check binds the rest,
so a file swapped, added or removed is a different summary. It guards against drift
with an honest agent (the draft changing between compose's answer and the send), not
against the agent, which writes the text; the person reads that in the conversation
(review of #309, S10).
"""

from __future__ import annotations

import base64
import binascii
import hashlib
import json
import os
import re
import secrets
import threading
from collections import OrderedDict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from typing import Any
from urllib.parse import quote
from zoneinfo import ZoneInfo

from outlook_mcp.errors import GraphAPIError, SendMismatchError
from outlook_mcp.intents import keys, shapes
from outlook_mcp.intents.envelope import is_domain, utc
from outlook_mcp.intents.people import (
    SentTable,
    is_meeting_message,
    is_valid_address,
    person_warnings,
    recipients,
)
from outlook_mcp.intents.resolver import RECIPIENTS_SELECT, SEARCH_TOP, SENT_PATH
from outlook_mcp.intents.says import (
    PROMPT_WIDTH,
    SAYS_MAX_LINES,
    check_says,
    cleaned,
    display_width,
    slot_line,
)
from outlook_mcp.intents.transport import IntentGraph, build_url, sub_error
from outlook_mcp.tools.calendar_read import EVENT_KEY_PROPERTY_ID
from outlook_mcp.tools.mail_drafts import _PR_DEFERRED_SEND_TIME_ID

# ── The reads (§9.3 step 3) ───────────────────────────────────────────────

# The hidden properties, under the GUID the event key and a plan's marker use.
_GUID_PREFIX = EVENT_KEY_PROPERTY_ID.rsplit(" Name ", 1)[0]
COMPOSE_PROPERTY_ID = f"{_GUID_PREFIX} Name IntentCompose"
SEND_PROPERTY_ID = f"{_GUID_PREFIX} Name IntentSend"
SEND_TIME_PROPERTY_ID = _PR_DEFERRED_SEND_TIME_ID
DRAFT_SELECT = (
    "isDraft,parentFolderId,from,subject,toRecipients,ccRecipients,bccRecipients,replyTo,"
    "body,bodyPreview"
)
EXPAND = (
    "singleValueExtendedProperties($filter="
    f"id eq '{SEND_PROPERTY_ID}' or id eq '{COMPOSE_PROPERTY_ID}' "
    f"or id eq '{SEND_TIME_PROPERTY_ID}')"
)
# Each file's id and type too (review of #311, S2): the check binds every file, so one
# swapped for another of the same name and size is a different summary. Metadata only.
FILES_SELECT = "id,name,size,contentType,isInline"
FILES_PAGE = 50
DRAFTS_READ: tuple[str, dict] = ("/me/mailFolders/drafts", {"$select": "id"})
# The body as HTML, as compose wrote it, so both tools hash the same text.
HTML = 'outlook.body-content-type="html"'
# Older sent mail is searched for this many recipients the sent table doesn't hold (Q7).
LETTERS_CHECKED = 5


def draft_path(draft_id: str) -> str:
    return f"/me/messages/{quote(draft_id, safe='')}"


def draft_reads(draft_id: str, *, also: str = "") -> list[tuple[str, dict]]:
    """The draft with its hidden properties, and its files. ``also`` adds fields to the
    draft's ``$select`` (compose's own: its id and conversation)."""
    path = draft_path(draft_id)
    return [
        (path, {"$select": DRAFT_SELECT + also, "$expand": EXPAND}),
        (f"{path}/attachments", {"$select": FILES_SELECT, "$top": FILES_PAGE}),
    ]


async def letters_to(graph: IntentGraph, addresses: list[str], *, strict: bool = False) -> set[str]:
    """Q7 (§2.6): which of ``addresses`` older sent mail shows a letter to.

    A search that failed counts as no letter (the mark over-reports). ``strict``, for
    ``outlook_send``, raises it instead: a throttled or failed search would otherwise
    change a mark and read as the draft having changed."""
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
            if strict:
                raise sub_error(reply)
            continue
        rows = (reply.get("body") or {}).get("value") or []
        # A search hit counts only when the letter really lists the address (P-SE1).
        if any(
            not is_meeting_message(row) and any(a == address for a, _ in recipients(row))
            for row in rows
        ):
            found.add(address)
    return found


def unknown_recipients(addresses: Iterable[str], table: SentTable) -> list[str]:
    """The valid addresses the sent table doesn't hold, sorted: Q7 reads the first five,
    in this order, in compose and in send alike, so the two summaries agree. Past five,
    an address counts as first time: the mark over-reports, never under-reports."""
    return sorted({a for a in addresses if is_valid_address(a) and table.get(a) is None})


# ── The seal (§9.3, §12.12) ───────────────────────────────────────────────


def _account(account: str) -> bytes:
    return account.strip().casefold().encode("utf-8")


def seal_of(account: str, draft_id: str) -> str:
    """The mark compose writes on a draft: base64url HMAC-SHA256 under the process key,
    over the signed-in account and the draft's id."""
    tag = keys.PROCESS_KEY.mac(keys.COMPOSE_SEAL, _account(account), draft_id.encode("utf-8"))
    return base64.urlsafe_b64encode(tag).decode("ascii").rstrip("=")


def seal_verifies(value: object, account: str, draft_id: str) -> bool:
    """Whether ``value`` is this run's seal for this account and this draft id."""
    if not isinstance(value, str) or not value or len(value) > 64:
        return False
    try:
        tag = base64.b64decode(value + "=" * (-len(value) % 4), altchars=b"-_", validate=True)
    except (binascii.Error, ValueError):
        return False
    return len(tag) == 32 and keys.PROCESS_KEY.verify(
        keys.COMPOSE_SEAL, tag, _account(account), draft_id.encode("utf-8")
    )


def seal_body(value: str) -> dict:
    """The PATCH that writes the seal, and nothing else."""
    return {"singleValueExtendedProperties": [{"id": COMPOSE_PROPERTY_ID, "value": value}]}


def new_marker(now: datetime) -> str:
    """``IntentSend``: 16 random bytes and the time, so the read after the PATCH can tell
    this call's mark from any other's (§9.3 step 5)."""
    return f"{secrets.token_urlsafe(16)}:{utc(now)}"


def marker_body(value: str) -> dict:
    """The PATCH that sets ``IntentSend`` (or, with "", takes it off), and nothing else.
    A single extended property can't be deleted, so an empty value is no mark."""
    return {"singleValueExtendedProperties": [{"id": SEND_PROPERTY_ID, "value": value}]}


# ── The handle (§9.3; decided after P-UI1) ────────────────────────────────

# As a plan: 15 minutes (plans.PLAN_TTL) and at most 64 (store.MAX_ENTRIES), the oldest
# dropped. Not imported from there, which would tie this module to the plan store.
HANDLE_TTL = timedelta(minutes=15)
HANDLES_MAX = 64


def is_handle(value: object) -> bool:
    """A handle's shape: 22 URL-safe characters, ``secrets.token_urlsafe(16)``'s, as a
    plan id's. A Graph id is far longer, so one passed by habit is a bad argument."""
    return shapes.is_plan_id(value)


@dataclass(frozen=True)
class _Handed:
    draft_id: str
    account: str
    until: datetime


class DraftHandles:
    """compose's handles to the drafts it made, for ``outlook_send`` (§9.3): a random
    handle to the draft's Graph id and the account that made it, in this process only.
    Action state, not mailbox data: ids and the user's own address. Never written to
    disk, logged or pickled; a restart or a fork starts empty, so an older handle is
    unknown (``not_composed``), as the draft's seal no longer verifies either."""

    def __init__(self, *, max_entries: int = HANDLES_MAX, ttl: timedelta = HANDLE_TTL) -> None:
        self._max = max_entries
        self._ttl = ttl
        self._lock = threading.Lock()
        self._handed: OrderedDict[str, _Handed] = OrderedDict()

    def __repr__(self) -> str:
        return f"<DraftHandles: {len(self._handed)}>"

    def __getstate__(self) -> Any:
        raise TypeError("send handles never leave this process")

    def __len__(self) -> int:
        return len(self._handed)

    def _prune(self, now: datetime) -> None:
        for handle, handed in list(self._handed.items()):
            if now >= handed.until:
                del self._handed[handle]

    def issue(self, account: str, draft_id: str, now: datetime) -> str:
        """A new handle for ``draft_id``, made by compose for ``account`` at ``now``."""
        handle = secrets.token_urlsafe(16)
        with self._lock:
            self._prune(now)
            self._handed[handle] = _Handed(
                draft_id=draft_id, account=account.strip().casefold(), until=now + self._ttl
            )
            while len(self._handed) > self._max:
                self._handed.popitem(last=False)
        return handle

    def draft_for(self, handle: str, account: str, now: datetime) -> str | None:
        """The draft ``handle`` stands for, or None: unknown, expired (it is then
        forgotten) or handed to another account."""
        with self._lock:
            self._prune(now)
            handed = self._handed.get(handle)
        if handed is None or handed.account != account.strip().casefold():
            return None
        return handed.draft_id

    def clear(self) -> None:
        with self._lock:
            self._handed.clear()


# The process's handles. Module level, as the plan store, so a draft composed in one
# stateless HTTP request is sent in another.
HANDLES = DraftHandles()


def _forget_handles_after_fork() -> None:
    """A forked child starts with none: its key is new, so no seal would verify."""
    HANDLES.clear()


if hasattr(os, "register_at_fork"):
    os.register_at_fork(after_in_child=_forget_handles_after_fork)


# ── The draft as read ─────────────────────────────────────────────────────


@dataclass(frozen=True)
class File:
    name: str | None
    size: int
    kind: str  # "file", "inline" (shown in the body) or "link" (a cloud file's link)
    id: str | None = None
    content_type: str | None = None
    odata_type: str | None = None


@dataclass(frozen=True)
class Draft:
    """What the summary and the checks read of a draft: a pure view of Graph's JSON."""

    is_draft: bool
    folder: str | None
    sender: str | None
    subject: str | None
    to: tuple[str, ...]
    cc: tuple[str, ...]
    bcc: tuple[str, ...]
    reply_to: tuple[str, ...]
    body: str
    preview: str
    seal: str | None
    marker: str | None
    send_time: str | None  # PR_DEFERRED_SEND_TIME as Graph gives it
    files: tuple[File, ...]
    files_whole: bool

    @property
    def recipients(self) -> tuple[str, ...]:
        return self.to + self.cc + self.bcc


def _addresses(entries: object) -> tuple[str, ...]:
    """Each entry's address, lowercased; "" for one without an address, which is never
    one to send to (``not_sendable``)."""
    found = []
    for entry in entries if isinstance(entries, list) else []:
        email = entry.get("emailAddress") if isinstance(entry, Mapping) else None
        address = email.get("address") if isinstance(email, Mapping) else None
        found.append(address.strip().lower() if isinstance(address, str) else "")
    return tuple(found)


def property_value(row: Mapping[str, Any], property_id: str) -> str | None:
    """A hidden property's value as read, or None when it is missing or empty."""
    for entry in row.get("singleValueExtendedProperties") or []:
        if not isinstance(entry, Mapping):
            continue
        if str(entry.get("id") or "").casefold() == property_id.casefold():
            value = entry.get("value")
            return value if isinstance(value, str) and value else None
    return None


def _file(row: Mapping[str, Any]) -> File:
    odata = str(row.get("@odata.type") or "").casefold()
    size = row.get("size")
    if "referenceattachment" in odata:
        kind = "link"
    else:
        kind = "inline" if row.get("isInline") is True else "file"
    text = {k: row.get(k) if isinstance(row.get(k), str) else None for k in _FILE_TEXT}
    return File(
        name=text["name"],
        size=size if isinstance(size, int) and not isinstance(size, bool) and size > 0 else 0,
        kind=kind,
        id=text["id"],
        content_type=text["contentType"],
        odata_type=text["@odata.type"],
    )


_FILE_TEXT = ("name", "id", "contentType", "@odata.type")


def read_draft(row: Mapping[str, Any], files: Mapping[str, Any]) -> Draft:
    """The draft and its files as Graph's JSON gives them."""
    author = row.get("from") if isinstance(row.get("from"), Mapping) else {}
    sender = author.get("emailAddress")
    address = sender.get("address") if isinstance(sender, Mapping) else None
    body = row.get("body") if isinstance(row.get("body"), Mapping) else {}
    listed = files.get("value") if isinstance(files.get("value"), list) else []
    return Draft(
        is_draft=row.get("isDraft") is True,
        folder=row.get("parentFolderId") if isinstance(row.get("parentFolderId"), str) else None,
        sender=address.strip().lower() if isinstance(address, str) and address.strip() else None,
        subject=row.get("subject") if isinstance(row.get("subject"), str) else None,
        to=_addresses(row.get("toRecipients")),
        cc=_addresses(row.get("ccRecipients")),
        bcc=_addresses(row.get("bccRecipients")),
        reply_to=_addresses(row.get("replyTo")),
        body=body.get("content") if isinstance(body.get("content"), str) else "",
        preview=row.get("bodyPreview") if isinstance(row.get("bodyPreview"), str) else "",
        seal=property_value(row, COMPOSE_PROPERTY_ID),
        marker=property_value(row, SEND_PROPERTY_ID),
        send_time=property_value(row, SEND_TIME_PROPERTY_ID),
        files=tuple(_file(f) for f in listed if isinstance(f, Mapping)),
        files_whole=not files.get("@odata.nextLink") and len(listed) <= FILES_PAGE,
    )


_INSTANT = re.compile(
    r"^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})(?:\.\d+)?(Z|[+-]\d{2}:\d{2})?$", re.IGNORECASE
)


def send_time_of(value: str | None) -> datetime | None:
    """PR_DEFERRED_SEND_TIME as an aware UTC time. Graph gives it as UTC; a value with
    no zone is read as UTC. ``ValueError`` when it can't be read at all."""
    if value is None:
        return None
    found = _INSTANT.match(value.strip())
    if found is None:
        raise ValueError("unreadable send time")
    stamp, zone = found.groups()
    moment = datetime.fromisoformat(stamp + ("+00:00" if zone in (None, "Z", "z") else zone))
    return moment.astimezone(timezone.utc)


# ── The summary (§9.3) ────────────────────────────────────────────────────

WIDTH = PROMPT_WIDTH
# A send's summary has a plan's 8 lines (§9.3; decided after P-UI1 on Claude Code
# 2.1.346). 2.1.346 draws two more rows on every act tool's approval prompt, and send's
# 9 lines (one under a plan's 10, for 2.1.340's fold hint) hid line 1 at 80×24. Its
# description now takes one row, as outlook_carry_out's does, with no fold hint: 13 rows
# beside the summary, so 8 lines need 21 of the 23 and leave two to spare.
SUMMARY_MAX_LINES = SAYS_MAX_LINES
# The parts of a summary, in the order a refusal names them (§9.3's check table).
PARTS = ("recipients", "subject", "files", "send time", "sender", "replies", "marks", "text")
FIRST_TIME = " (first time)"
LOOKALIKE = " (lookalike)"
# §2.5's warnings that make an address a lookalike here, highest first. A display name
# is never shown, so the name warnings don't apply (§9.3).
LOOKALIKE_CODES = ("lookalike_address", "lookalike_domain", "idn_domain")
ADDRESS = "Address: "  # a long one, on the line under its opening and mark
NO_TEXT = "(no text)"
NO_NAME = "(no name)"
NOBODY = "no one"
CANT_UNDO_NOW = "Can't be undone: send this email now"
WHICH_YOU_WRITE_TO = ", which you write to"

# Why a draft can't be shown whole (`send_unshowable`): server words, no address.
TOO_MANY_LINES = f"its summary needs {{n}} lines, and an approval shows {SUMMARY_MAX_LINES}"
ADDRESS_TOO_WIDE = "an address is wider than a summary line"
LOOKALIKE_TOO_WIDE = "a lookalike's lines are wider than a summary line"
LOOKALIKE_UNNAMED = "what a lookalike address looks like can't be shown"
TOO_MANY_FILES = "its files don't fit one page of 50"
UNREADABLE_TIME = "its send time can't be read"
UNSAFE_LINE = "a summary line can't be shown as it is"

# Why a draft can't be sent as it is (`not_sendable`): no recipient's text is echoed.
NO_RECIPIENT = "it has no recipient"
INVALID_ADDRESS = "one of its addresses is not a valid address"
TOO_SOON = "its send time is less than a minute away, or past"


class Unshowable(Exception):  # noqa: N818 - a refusal's reason, raised to `check`
    def __init__(self, why: str) -> None:
        super().__init__(why)
        self.why = why


@dataclass(frozen=True)
class Summary:
    """The lines, each with the part of the draft it shows."""

    lines: list[str]
    parts: list[str]
    send_time: datetime | None


def _on(moment: datetime, zone: str) -> str:
    local = moment.astimezone(ZoneInfo(zone))
    return f"{local:%a} {local.day} {local:%b %Y} at {local:%H:%M}"


def size_text(size: int) -> str:
    """A total size as a person reads it: 512 bytes, 120 KB, 1.2 MB, 3.4 GB."""
    if size < 1024:
        return f"{size} byte{'' if size == 1 else 's'}"
    kb = size / 1024
    if kb < 1000:
        return f"{max(1, round(kb))} KB"
    mb = kb / 1024
    if mb < 1000:
        return f"{mb:.1f} MB"
    return f"{mb / 1024:.1f} GB"


def text_check(body: str, files: Iterable[File] = ()) -> str:
    """The first 11 characters (66 bits) of the base64url SHA-256 of the body and then,
    by id, of every file as the listing gives it: its id, name, exact size, type, and
    whether it is inline (review of #311, S2). The files lines show a count, a rounded
    total and two names; this binds the rest, so adding, removing or swapping any file
    changes it. A draft with no file hashes its body alone, as before."""
    digest = hashlib.sha256(body.encode("utf-8"))
    for file in sorted(files, key=lambda f: (f.id or "", f.name or "", f.size)):
        fields = [file.id, file.name, file.size, file.content_type, file.kind, file.odata_type]
        encoded = json.dumps(fields, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        digest.update(len(encoded).to_bytes(8, "big") + encoded)
    return base64.urlsafe_b64encode(digest.digest()).decode("ascii")[:11]


@dataclass(frozen=True)
class Mark:
    """What follows an address: "" (written to before), first time, or a lookalike with
    its highest warning and the known address or domain it looks like. ``warnings`` is
    every code the address has, for a plan's ``Who`` (``invitees``)."""

    suffix: str
    code: str | None = None
    like: str | None = None
    warnings: tuple[str, ...] = ()


def marks(addresses: Iterable[str], table: SentTable, letters: set[str]) -> dict[str, Mark]:
    """Each valid recipient's mark (§9.3, review of #309, S6). "(lookalike)" wins over
    "(first time)": a lookalike is unknown, so always first time too. ``idn_domain``
    is a lookalike here even for an address written to: it over-reports."""
    found: dict[str, Mark] = {}
    for address in addresses:
        if address in found or not is_valid_address(address):
            continue
        # The user's own addresses are never in the table; mail to oneself is no stranger's.
        known = table.get(address) is not None or address in letters or address in table.me
        warnings = person_warnings(address, None, table, written=known, contacts=[])
        by_code = {w["code"]: w for w in warnings}
        highest = next((code for code in LOOKALIKE_CODES if code in by_code), None)
        codes = tuple(by_code)
        if highest is not None:
            found[address] = Mark(LOOKALIKE, highest, by_code[highest].get("like"), codes)
        elif not known:
            found[address] = Mark(FIRST_TIME, warnings=codes)
        else:
            found[address] = Mark("", warnings=codes)
    return found


def packed(first: str, more: str, entries: list[str]) -> list[str]:
    """``entries`` after ``first``, then on ``more`` lines, each line within the width.
    Every entry is named in full: an address too wide for a line with its opening and its
    mark goes on the next, and one too wide for that refuses the draft."""
    lines: list[str] = []
    current, filled = first, False
    for entry in entries:
        trial = f"{current}, {entry}" if filled else current + entry
        if display_width(trial) <= WIDTH:
            current, filled = trial, True
            continue
        if filled:
            lines.append(current)
            current, filled = more, False
        if display_width(current + entry) <= WIDTH:
            current, filled = current + entry, True
            continue
        lines += _on_its_own_line(current, entry)
        current = more
    if filled:
        lines.append(current)
    return lines


def _on_its_own_line(opening: str, entry: str) -> list[str]:
    """ "Invites (first time):", then "Address: …". The opening and the mark come first, so
    the address is read knowing both. The label is there because every line starts with a
    Latin letter (P-UI1), and an address can start with a digit. An address holds no
    space, so what follows the first one is its mark."""
    address, _, mark = entry.partition(" ")
    known = f" {mark}" in (FIRST_TIME, LOOKALIKE) or not mark
    lines = [f"{opening.rstrip(': ')}{f' {mark}' if mark else ''}:", f"{ADDRESS}{address}"]
    if not (known and is_valid_address(address)) or max(map(display_width, lines)) > WIDTH:
        raise Unshowable(ADDRESS_TOO_WIDE)
    return lines


def lookalike_lines(address: str, mark: Mark) -> list[str]:
    """ "Lookalike: <address>", then its highest warning's line (§9.3)."""
    first = f"Lookalike: {address}"
    if mark.code == "idn_domain":
        second = "Its domain is in punycode (xn--): check the spelling"
    elif mark.code == "lookalike_address":
        if not isinstance(mark.like, str) or not is_valid_address(mark.like):
            raise Unshowable(LOOKALIKE_UNNAMED)
        second = f"It looks like {mark.like}"
    else:
        if not isinstance(mark.like, str) or not is_domain(mark.like):
            raise Unshowable(LOOKALIKE_UNNAMED)
        second = f"Its domain looks like {mark.like}"
    if mark.code != "idn_domain" and display_width(second + WHICH_YOU_WRITE_TO) <= WIDTH:
        second += WHICH_YOU_WRITE_TO
    if display_width(first) > WIDTH or display_width(second) > WIDTH:
        raise Unshowable(LOOKALIKE_TOO_WIDE)
    return [first, second]


def _slot_text(text: str | None, empty: str) -> str:
    """Another person's text for a slot, or ``empty`` when nothing of it would show."""
    return text if cleaned(text) else empty


def _files_lines(files: tuple[File, ...]) -> tuple[list[str], str | None]:
    """The files' lines, and the line naming a second file when there is room for it."""
    attached = [f for f in files if f.kind == "file"]
    inline = sum(1 for f in files if f.kind == "inline")
    links = sum(1 for f in files if f.kind == "link")
    total = size_text(sum(f.size for f in attached))
    if not attached:
        lines = ["No files"]
    elif len(attached) == 1:
        lines = [slot_line(f"File ({total}): ", _slot_text(attached[0].name, NO_NAME), width=WIDTH)]
    else:
        lines = [
            slot_line(
                f"Files: {len(attached)} ({total}); first ",
                _slot_text(attached[0].name, NO_NAME),
                width=WIDTH,
            )
        ]
    also = []
    if inline:
        also.append(f"{inline} inline image{'' if inline == 1 else 's'}")
    if links:
        also.append(f"{links} cloud link{'' if links == 1 else 's'}")
    if also:
        lines.append("Also " + " and ".join(also))
    second = None
    if len(attached) >= 2:
        second = slot_line("And ", _slot_text(attached[1].name, NO_NAME), width=WIDTH)
    return lines, second


def send_summary(
    draft: Draft,
    table: SentTable,
    letters: set[str],
    *,
    zone: str,
    account: str,
) -> Summary:
    """The summary a draft is sent under (§9.3): a pure function of the reads.

    ``zone`` is the configured zone a send time is shown in; ``account`` the signed-in
    address, whose own ``from`` needs no line. Raises ``Unshowable`` when the draft
    can't be shown whole in 8 lines of 62 columns.
    """
    tagged: list[tuple[str, str]] = []
    if draft.send_time is None:
        when = None
        tagged.append(("send time", CANT_UNDO_NOW))
    else:
        try:
            when = send_time_of(draft.send_time)
        except ValueError:
            raise Unshowable(UNREADABLE_TIME) from None
        assert when is not None
        tagged.append(("send time", f"Can't be undone: send this email on {_on(when, zone)}"))
        tagged.append(("send time", f"Times in {zone}"))
    if draft.sender is not None and draft.sender != account.strip().casefold():
        if display_width(f"From: {draft.sender}") > WIDTH:
            raise Unshowable(ADDRESS_TOO_WIDE)
        tagged.append(("sender", f"From: {draft.sender}"))
    tagged.append(("subject", slot_line("Subject: ", draft.subject, width=WIDTH)))

    found = marks(draft.recipients, table, letters)
    for field, first, more in (
        ("to", "To: ", "Also to: "),
        ("cc", "Cc: ", "Also cc: "),
        ("bcc", "Bcc: ", "Also bcc: "),
    ):
        addresses = getattr(draft, field)
        if not addresses:
            if field == "to":
                tagged.append(("recipients", first + NOBODY))
            continue
        # `check` refuses an invalid address first; were one here, it is first time.
        entries = [a + found.get(a, Mark(FIRST_TIME)).suffix for a in addresses]
        tagged += [("recipients", line) for line in packed(first, more, entries)]
    for address, mark in found.items():
        if mark.code is not None:
            tagged += [("marks", line) for line in lookalike_lines(address, mark)]
    if draft.reply_to:
        replies = packed("Replies go to: ", "Also replies to: ", list(draft.reply_to))
        tagged += [("replies", line) for line in replies]

    files, second = _files_lines(draft.files)
    tagged += [("files", line) for line in files]
    preview = _slot_text(draft.preview, NO_TEXT)
    check = text_check(draft.body, draft.files)
    text = slot_line("Text ", preview, f" check {check}", width=WIDTH)
    # The second file's name only when it and the text line both fit: the files
    # aggregate, the names of people never do.
    if second is not None and len(tagged) + 2 <= SUMMARY_MAX_LINES:
        tagged.append(("files", second))
    tagged.append(("text", text))

    if len(tagged) > SUMMARY_MAX_LINES:
        raise Unshowable(TOO_MANY_LINES.format(n=len(tagged)))
    lines = [line for _, line in tagged]
    try:
        check_says(lines)
    except ValueError:
        raise Unshowable(UNSAFE_LINE) from None
    if any(display_width(line) > WIDTH for line in lines):
        raise Unshowable(UNSAFE_LINE)
    return Summary(lines=lines, parts=[part for part, _ in tagged], send_time=when)


# ── The checks (§9.3 step 4) ──────────────────────────────────────────────


def not_a_draft(read: object, drafts_id: str | None) -> str | None:
    """Why the read isn't a draft in Drafts, or None. A failed read that isn't a 404 is
    raised: nothing is sent on a guess."""
    if isinstance(read, GraphAPIError):
        if read.status_code == 404:
            return "it can't be found: it was sent, moved or deleted"
        raise read
    if not isinstance(read, Mapping) or read.get("isDraft") is not True:
        return "it is not a draft"
    if drafts_id is None or read.get("parentFolderId") != drafts_id:
        # An undo of compose moves the draft to Deleted Items, where it is still a draft.
        return "it is not in Drafts"
    return None


def drafts_folder(read: object) -> str | None:
    """Drafts' id, from its read; a failed read is raised."""
    if isinstance(read, GraphAPIError):
        raise read
    found = read.get("id") if isinstance(read, Mapping) else None
    return found if isinstance(found, str) and found else None


def _not_sendable(draft: Draft, now: datetime) -> str | None:
    if not draft.recipients:
        return NO_RECIPIENT
    addresses = (*draft.recipients, *draft.reply_to, *([draft.sender] if draft.sender else []))
    if not all(is_valid_address(a) for a in addresses):
        return INVALID_ADDRESS
    try:
        when = send_time_of(draft.send_time)
    except ValueError:
        return None  # shown as unshowable, next
    if when is not None and when - now < timedelta(minutes=1):
        return TOO_SOON
    return None


def check(
    draft: Draft,
    *,
    account: str,
    draft_id: str,
    now: datetime,
    marker: str | None = None,
    stale: str | None = None,
) -> None:
    """The checks that need no summary, in §9.3's order: compose's seal, the send mark,
    then whether it can be sent at all. ``marker`` is this call's mark after it set it
    (§9.3 step 6); before, any mark refuses but ``stale``, a mark this run left on a send
    that certainly didn't go (``send._UNSENT``), which counts as none."""
    if not seal_verifies(draft.seal, account, draft_id):
        raise SendMismatchError("not_composed")
    left_by_this_run = marker is None and stale is not None and draft.marker == stale
    if draft.marker != marker and not left_by_this_run:
        raise SendMismatchError("send_in_progress")
    why = _not_sendable(draft, now)
    if why is not None:
        raise SendMismatchError("not_sendable", why=why)
    if not draft.files_whole:
        raise SendMismatchError("send_unshowable", why=TOO_MANY_FILES)


def summarize(
    draft: Draft, table: SentTable, letters: set[str], *, zone: str, account: str
) -> Summary:
    """``send_summary``, its refusal as ``send_unshowable``."""
    try:
        return send_summary(draft, table, letters, zone=zone, account=account)
    except Unshowable as refusal:
        raise SendMismatchError("send_unshowable", why=refusal.why) from None


# ── Comparing a summary (§9.3, the last row) ──────────────────────────────

_PREFIXES = (
    ("Can't be undone: send this email", "send time"),
    ("Times in ", "send time"),
    ("From: ", "sender"),
    ("Subject: ", "subject"),
    ("To: ", "recipients"),
    ("Also to: ", "recipients"),
    ("Cc: ", "recipients"),
    ("Also cc: ", "recipients"),
    ("Bcc: ", "recipients"),
    ("Also bcc: ", "recipients"),
    ("Lookalike: ", "marks"),
    ("It looks like ", "marks"),
    ("Its domain ", "marks"),
    ("Replies go to: ", "replies"),
    ("Also replies to: ", "replies"),
    ("No files", "files"),
    ("File (", "files"),
    ("Files: ", "files"),
    ("Also ", "files"),
    ("And «", "files"),
    ("Text «", "text"),
)
_OTHER = "lines that aren't part of this draft's summary"


def summary_argument(summary: object) -> list[str]:
    """The agent's ``summary``: 1 to 8 lines of text, compared exactly as sent.

    No normal form is forgiven (review of #317, R3-S1, which main's ``check_summary``
    follows too): the prompt draws the lines the agent sent, and decomposed Hangul, say,
    is the same text drawn wider than the line the server measured. Every recomputed
    line is NFC (``check_says``), so passing ``ready_to_send.summary`` unchanged matches.
    """
    if (
        not isinstance(summary, list)
        or not 1 <= len(summary) <= SUMMARY_MAX_LINES
        or not all(isinstance(line, str) for line in summary)
    ):
        raise ValueError(
            f"summary must be 1 to {SUMMARY_MAX_LINES} lines: ready_to_send.summary from "
            "outlook_compose, unchanged."
        )
    return list(summary)


# The opening of a long address (``_on_its_own_line``), with its mark.
_OPENING = re.compile(
    r"((?:Also )?(?:to|cc|bcc|replies to)|Replies go to)( \((?:first time|lookalike)\))?:",
    re.IGNORECASE,
)


def _rejoined(lines: Iterable[str]) -> list[str]:
    """``lines`` with each long address back on one line, as a short one is shown, so a
    changed draft is told by its parts whichever way its addresses were written."""
    found: list[str] = []
    for line in lines:
        opening = _OPENING.fullmatch(found[-1]) if found else None
        if opening and line.startswith(ADDRESS):
            found[-1] = f"{opening[1]}: {line.removeprefix(ADDRESS)}{opening[2] or ''}"
        else:
            found.append(line)
    return found


def _part_of(line: str) -> str:
    for prefix, part in _PREFIXES:
        if line.startswith(prefix):
            return part
    return _OTHER


def _people(lines: list[str]) -> list[tuple[str, str]]:
    """The field and address of everyone on recipient lines, without their marks."""
    found = []
    for line in lines:
        opening, _, rest = line.partition(": ")
        field = opening.lower().removeprefix("also ")
        for entry in rest.split(", "):
            found.append((field, entry.removesuffix(FIRST_TIME).removesuffix(LOOKALIKE)))
    return found


def differing_parts(given: list[str], expected: Summary) -> list[str]:
    """Which parts of the draft ``given`` shows differently from ``expected``: names of
    parts only, never a line (review of #309, S10)."""
    mine: dict[str, list[str]] = {}
    theirs: dict[str, list[str]] = {}
    for line in _rejoined(given):
        theirs.setdefault(_part_of(line), []).append(line)
    for part, line in zip(expected.parts, expected.lines, strict=True):
        mine.setdefault(part, []).append(line)
    mine = {part: _rejoined(lines) for part, lines in mine.items()}
    found = [p for p in PARTS if theirs.get(p, []) != mine.get(p, [])]
    if "recipients" in found and _people(theirs.get("recipients", [])) == _people(
        mine.get("recipients", [])
    ):
        found.remove("recipients")
        if "marks" not in found:
            found.append("marks")
    if theirs.get(_OTHER):
        found.append(_OTHER)
    return [p for p in (*PARTS, _OTHER) if p in found] or ["the order of its lines"]


def mismatch(given: list[str], expected: Summary, *, while_sending: bool = False) -> None:
    """Refuse unless ``given`` is ``expected``, line for line (§9.3, the last row)."""
    if given == expected.lines:
        return
    parts = differing_parts(given, expected)
    if while_sending:
        raise SendMismatchError("send_changed_while_sending", parts=", ".join(parts))
    if "text" in parts:
        # The text line's check covers the text and every file: its wording names both.
        others = [p for p in parts if p not in ("text", "files")]
        also = f", and so did its {', '.join(others)}" if others else ""
        raise SendMismatchError("send_text_changed", also=also)
    raise SendMismatchError("send_mismatch", parts=", ".join(parts))


# ── compose's `ready_to_send` (§12.12) ────────────────────────────────────

# Why `ready_to_send` is null (`understood.not_ready`): the refusal `outlook_send` would
# give, as a fixed word, beside `not_ready_why`, that refusal's own server words.
NOT_READY = {
    "not_a_draft": "not_a_draft",
    "not_composed": "unsealed",
    "send_in_progress": "send_in_progress",
    "not_sendable": "not_sendable",
    "send_unshowable": "unshowable",
}
UNSEALED = NOT_READY["not_composed"]
# The draft, its files, Drafts' id, the sent table or the Q7 reads couldn't be read.
UNREAD = "unread"


def readiness(
    read: list,
    table: SentTable,
    letters: set[str],
    *,
    draft_id: str,
    account: str,
    zone: str,
    now: datetime,
) -> tuple[list[str] | None, str | None, str | None]:
    """compose's read-back through ``outlook_send``'s own checks and summary, so the
    lines are the ones send will accept: ``(lines, None, None)``, or ``(None,
    not_ready, why)`` with the refusal send would give."""
    row, files, folder = read
    try:
        why = not_a_draft(row, drafts_folder(folder))
        if why is not None:
            raise SendMismatchError("not_a_draft", why=why)
        if isinstance(files, GraphAPIError):
            raise files
        draft = read_draft(row, files)
        check(draft, account=account, draft_id=draft_id, now=now)
        return summarize(draft, table, letters, zone=zone, account=account).lines, None, None
    except SendMismatchError as refusal:
        found = refusal.fields.get("why")
        return None, NOT_READY[refusal.code], found if isinstance(found, str) else None
    except GraphAPIError:
        return None, UNREAD, None
