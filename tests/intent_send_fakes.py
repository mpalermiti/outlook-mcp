"""Drafts behind the fake Graph, for the ``outlook_send`` tests (contracts §9.3, §12.7).

``DraftBox`` holds Graph-shaped drafts with their hidden properties, keeps each
property by its id as Graph does (a PATCH of one leaves the others), answers a read's
``$expand`` with only the properties its filter names, lists each draft's files, and
takes ``/send``: the draft leaves Drafts and is no longer a draft. Hooks let a test
change a draft between two requests, and queue the replies Graph gives a PATCH or a
send. It proves logic, not Graph behaviour: the live tier's ``live_send`` tests do that.
"""

from __future__ import annotations

import html
import re
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

from outlook_mcp.intents import draft_summary
from tests.intent_fakes import ME, SENT_FOLDER, WELL_KNOWN, FakeGraph, Seen, addr, error, page

DRAFTS_ID = WELL_KNOWN["drafts"]
DELETED_ID = WELL_KNOWN["deleteditems"]
DRAFT = "AAMkAD" + "d" * 40
SOURCE = "AAMkAD" + "s" * 40
_EXPANDED = re.compile(r"id eq '([^']*)'")
_TAG = re.compile(r"<[^>]*>")


def preview_of(content: str) -> str:
    """``bodyPreview`` as Graph makes it from a body: its text, whitespace collapsed."""
    return " ".join(html.unescape(_TAG.sub(" ", content or "")).split())[:255]


def file(
    name: str | None,
    size: int = 1000,
    *,
    inline: bool = False,
    link: bool = False,
    file_id: str | None = None,
    content_type: str = "application/octet-stream",
) -> dict:
    """A file on a draft as its attachments listing selects it."""
    kind = "referenceAttachment" if link else "fileAttachment"
    row: dict[str, Any] = {"@odata.type": f"#microsoft.graph.{kind}", "size": size}
    row["isInline"] = inline
    row["contentType"] = content_type
    if file_id is not None:
        row["id"] = file_id
    if name is not None:
        row["name"] = name
    return row


def draft_row(
    draft_id: str = DRAFT,
    *,
    to: tuple[str, ...] = ("pat@example.org",),
    cc: tuple[str, ...] = (),
    bcc: tuple[str, ...] = (),
    reply_to: tuple[str, ...] = (),
    subject: str | None = "Lunch",
    body: str = "<html><body><p>Hi Pat</p></body></html>",
    preview: str = "Hi Pat",
    sender: str | None = ME,
    folder: str = DRAFTS_ID,
    is_draft: bool = True,
    sealed_for: str | None = ME,
    send_time: str | None = None,
    marker: str | None = None,
) -> dict:
    """A draft as Graph stores it. ``sealed_for`` writes compose's seal for that account
    and this id (None: no seal, as a draft the person or a classic tool wrote)."""
    properties = []
    if sealed_for is not None:
        properties.append(
            {
                "id": draft_summary.COMPOSE_PROPERTY_ID,
                "value": draft_summary.seal_of(sealed_for, draft_id),
            }
        )
    if send_time is not None:
        properties.append({"id": draft_summary.SEND_TIME_PROPERTY_ID, "value": send_time})
    if marker is not None:
        properties.append({"id": draft_summary.SEND_PROPERTY_ID, "value": marker})
    return {
        "id": draft_id,
        "@odata.etag": 'W/"draft-1"',
        "isDraft": is_draft,
        "parentFolderId": folder,
        "from": addr(sender) if sender else None,
        "subject": subject,
        "toRecipients": [addr(a) for a in to],
        "ccRecipients": [addr(a) for a in cc],
        "bccRecipients": [addr(a) for a in bcc],
        "replyTo": [addr(a) for a in reply_to],
        "body": {"contentType": "html", "content": body},
        "bodyPreview": preview,
        "singleValueExtendedProperties": properties,
    }


@dataclass
class DraftBox:
    """The drafts a send test works on, installed on a ``FakeGraph`` (after ``Mailbox``,
    so its routes come first)."""

    fake: FakeGraph
    rows: dict[str, dict] = field(default_factory=dict)
    files: dict[str, list[dict]] = field(default_factory=dict)
    # Drafts whose files listing has a next page: more than one page of 50.
    more_files: set[str] = field(default_factory=set)
    # Every `/send` POST, and the drafts a send took.
    posts: list[str] = field(default_factory=list)
    sent: list[str] = field(default_factory=list)
    # Replies Graph gives the next sends or PATCHes, in order: (status, body[, headers]).
    send_replies: list[tuple] = field(default_factory=list)
    patch_replies: list[tuple] = field(default_factory=list)
    # Called with (draft_id, PATCH body) before a PATCH is applied, and with the draft
    # id before each read of a draft: a test's chance to change it in between.
    before_patch: Callable[[str, dict], None] | None = None
    before_read: Callable[[str], None] | None = None

    def add(self, row: dict, files: list[dict] | None = None) -> dict:
        self.rows[row["id"]] = row
        self.files[row["id"]] = list(files or [])
        return row

    def property(self, draft_id: str, property_id: str) -> str | None:
        return draft_summary.property_value(self.rows[draft_id], property_id)

    def install(self) -> DraftBox:
        on = self.fake.on
        on(r"/me/messages/([^/]+)", self._read)
        on(r"/me/messages/([^/]+)", self._patch, "PATCH")
        on(r"/me/messages/([^/]+)/send", self._send, "POST")
        on(r"/me/messages/([^/]+)/attachments", self._files)
        on("/me/messages", self._create, "POST")
        on(r"/me/messages/([^/]+)/createReply", self._reply, "POST")
        return self

    def source(self, sender: str, subject: str = "Budget") -> dict:
        """A received message to reply to, unread."""
        return self.add(
            {
                "id": SOURCE,
                "isDraft": False,
                "isRead": False,
                "parentFolderId": WELL_KNOWN["inbox"],
                "from": addr(sender),
                "subject": subject,
                "singleValueExtendedProperties": [],
            }
        )

    def _new_row(self, message: dict, **fields: Any) -> dict:
        content = (message.get("body") or {}).get("content") or ""
        row = draft_row(DRAFT, sealed_for=None, **fields)
        row["body"] = message.get("body") or {"contentType": "html", "content": ""}
        row["bodyPreview"] = preview_of(content)
        row["singleValueExtendedProperties"] = [
            dict(p) for p in message.get("singleValueExtendedProperties") or []
        ]
        return self.add(row)

    def _create(self, seen: Seen, match) -> Any:
        """POST /me/messages: a new draft, as compose makes one."""
        body = seen.body or {}
        people = {
            key: tuple(r["emailAddress"]["address"] for r in body.get(key) or [])
            for key in ("toRecipients", "ccRecipients", "bccRecipients")
        }
        row = self._new_row(
            body,
            to=people["toRecipients"],
            cc=people["ccRecipients"],
            bcc=people["bccRecipients"],
            subject=body.get("subject"),
        )
        return 201, {k: v for k, v in row.items() if k != "singleValueExtendedProperties"}

    def _reply(self, seen: Seen, match) -> Any:
        """createReply: a draft to the original's sender, the original marked read."""
        original = self.rows[match.group(1)]
        original["isRead"] = True
        message = (seen.body or {}).get("Message") or (seen.body or {}).get("message") or {}
        quote = {
            "contentType": "html",
            "content": "<html><body><hr><p>the original</p></body></html>",
        }
        row = self._new_row(
            {"body": quote},
            to=(original["from"]["emailAddress"]["address"],),
            subject=message.get("subject") or f"RE: {original['subject']}",
        )
        return 201, {k: v for k, v in row.items() if k != "singleValueExtendedProperties"}

    def _read(self, seen: Seen, match) -> Any:
        draft_id = match.group(1)
        if self.before_read is not None:
            self.before_read(draft_id)
        row = self.rows.get(draft_id)
        if row is None:
            return error(404, "ErrorItemNotFound", "The specified object was not found.")
        answer = {k: v for k, v in row.items() if k != "singleValueExtendedProperties"}
        wanted = {i.casefold() for i in _EXPANDED.findall(seen.params.get("$expand") or "")}
        properties = [
            p for p in row["singleValueExtendedProperties"] if p["id"].casefold() in wanted
        ]
        if properties:
            answer["singleValueExtendedProperties"] = properties
        return answer

    def _patch(self, seen: Seen, match) -> Any:
        draft_id = match.group(1)
        if self.before_patch is not None:
            self.before_patch(draft_id, seen.body)
        if self.patch_replies:
            return self.patch_replies.pop(0)
        row = self.rows.get(draft_id)
        if row is None:
            return error(404, "ErrorItemNotFound")
        written = dict(seen.body or {})
        kept = {p["id"].casefold(): p for p in row["singleValueExtendedProperties"]}
        for prop in written.pop("singleValueExtendedProperties", None) or []:
            kept[prop["id"].casefold()] = dict(prop)
        row.update(written)
        if "body" in written:
            row["bodyPreview"] = preview_of((written["body"] or {}).get("content") or "")
        row["singleValueExtendedProperties"] = list(kept.values())
        row["@odata.etag"] = 'W/"draft-2"'
        # A PATCH's reply doesn't carry the extended property it set (Microsoft's pages).
        return {k: v for k, v in row.items() if k != "singleValueExtendedProperties"}

    def _send(self, seen: Seen, match) -> Any:
        draft_id = match.group(1)
        self.posts.append(draft_id)
        if self.send_replies:
            reply = self.send_replies.pop(0)
            if isinstance(reply, Exception):
                raise reply  # no answer: the connection failed
            return reply
        row = self.rows.get(draft_id)
        if row is None or row.get("isDraft") is not True:
            return error(404, "ErrorItemNotFound")
        row["isDraft"] = False
        row["parentFolderId"] = SENT_FOLDER
        self.sent.append(draft_id)
        return 202, None

    def _files(self, seen: Seen, match) -> Any:
        draft_id = match.group(1)
        listed = self.files.get(draft_id, [])
        top = int(seen.params.get("$top") or 10)
        more = draft_id in self.more_files
        return page(listed[:top], "https://graph.microsoft.com/v1.0/next" if more else None)
