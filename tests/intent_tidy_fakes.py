"""A small mailbox for ``outlook_tidy`` and ``outlook_carry_out``, over ``FakeGraph``.

Folders and messages are Graph-shaped JSON. The fake answers what the two tools send:
folder reads and listings (the SDK's included, for ``resolve_folder_id``), message
listings with the ``$filter`` clauses tidy builds, ``$count``, paging, the Focused
Inbox overrides, and ``$batch`` moves and PATCHes. A move keeps the message's id, as
an immutable id does. It proves logic; what Graph does with the queries is the live
guards' job (``test_live_intent_tidy.py``).
"""

from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone

from tests.intent_fakes import GRAPH, FakeGraph, Seen, addr, error, filtered, ordered, page

ACCOUNT = "owner@example.com"
ZONE = "America/Los_Angeles"
NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)
ROOT = "root-id"
INBOX = "inbox-id"
ARCHIVE = "archive-id"
DELETED = "deleted-id"
RECEIPTS = "receipts-id"
JUNK = "junk-id"
OUTBOX = "outbox-id"
HEBREW_FOLDER = "rtl-id"
HEBREW = "תיקייה 3"
# Graph's words for a GET of an inbox rule that doesn't exist (live, 2026-12-13).
RULE_READ_MISSING = "An internal server error occurred. The operation failed."


def stamp(days_ago: float) -> str:
    return (NOW - timedelta(days=days_ago)).strftime("%Y-%m-%dT%H:%M:%SZ")


def message(
    n: int,
    *,
    sender: str = "news@example.com",
    days_ago: float = 30,
    folder: str = INBOX,
    read: bool = False,
    categories: list[str] | None = None,
    flag: dict | None = None,
    subject: str | None = None,
) -> dict:
    return {
        "id": f"AAMkMsg{n:03d}",
        "from": addr(sender),
        "receivedDateTime": stamp(days_ago - n / 1000),
        "subject": subject if subject is not None else f"Newsletter {n}",
        "isRead": read,
        # Graph returns it whenever it is selected; a row without it counts as asking.
        "isReadReceiptRequested": False,
        "categories": list(categories or []),
        "flag": flag or {"flagStatus": "notFlagged"},
        "parentFolderId": folder,
    }


_FROM = re.compile(r"^from/emailAddress/address eq '((?:[^']|'')*)'$")


def _keep(row: dict, clause: str) -> bool:
    clause = clause.strip()
    if clause.startswith("(") and clause.endswith(")"):
        return any(_keep(row, part) for part in clause[1:-1].split(" or "))
    if (found := _FROM.match(clause)) is not None:
        wanted = found.group(1).replace("''", "'")
        return (row.get("from") or {}).get("emailAddress", {}).get("address", "").lower() == wanted
    if clause == "isRead eq false":
        return row.get("isRead") is False
    if clause == "isRead eq true":
        return row.get("isRead") is True
    if clause == "flag/flagStatus eq 'flagged'":
        return (row.get("flag") or {}).get("flagStatus") == "flagged"
    if clause.startswith("receivedDateTime"):
        return bool(filtered([row], clause))
    raise AssertionError(f"the fake doesn't know the clause {clause!r}")


@dataclass
class TidyMailbox:
    """Folders, messages and overrides, and the fake that answers for them."""

    messages: list[dict] = field(default_factory=list)
    overrides: list[dict] = field(default_factory=list)
    # Sub-request replies to force, by message id: (status, body).
    force: dict[str, tuple[int, dict]] = field(default_factory=dict)
    count_supported: bool = True
    folders: dict[str, dict] = field(
        default_factory=lambda: {
            ROOT: {"id": ROOT, "displayName": "Top of Information Store", "parentFolderId": "x"},
            INBOX: {"id": INBOX, "displayName": "Inbox", "parentFolderId": ROOT},
            ARCHIVE: {"id": ARCHIVE, "displayName": "Archive", "parentFolderId": ROOT},
            DELETED: {"id": DELETED, "displayName": "Deleted Items", "parentFolderId": ROOT},
            RECEIPTS: {"id": RECEIPTS, "displayName": "Receipts", "parentFolderId": INBOX},
            HEBREW_FOLDER: {"id": HEBREW_FOLDER, "displayName": HEBREW, "parentFolderId": ROOT},
            JUNK: {"id": JUNK, "displayName": "Junk Email", "parentFolderId": ROOT},
            OUTBOX: {"id": OUTBOX, "displayName": "Outbox", "parentFolderId": ROOT},
        }
    )
    writes: list[Seen] = field(default_factory=list)
    # Inbox rules, Graph-shaped (7b step 2): the listing pages `rules_page` at a time,
    # and `rules_endless` gives every page a next link (a listing that never ends).
    rules: list[dict] = field(default_factory=list)
    rules_page: int = 50
    rules_endless: bool = False
    # Every rules listing page from `rules_listing_from` (0 is the first) answers this
    # (status, body) or (status, body, headers) instead, when set: a failure, or a 200
    # that isn't a listing, on the first page or a later one.
    rules_listing: tuple | None = None
    rules_listing_from: int = 0
    # The next this many rules listing requests answer 429 with `Retry-After: 0`.
    rules_throttled: int = 0
    # Called with the mailbox after each rule POST is answered (made or not): a listing
    # that goes wrong only after the write, say.
    after_rule_post: Callable[[TidyMailbox], None] | None = None
    # The next rule POST, or override write, answers this (status, body) instead; with
    # `rule_post_made` the rule is made first, as a 5xx that did happen would.
    rule_post: tuple[int, dict] | None = None
    rule_post_made: bool = False
    # Fields Graph changes on the rule it stores (and replies with), as a mailbox that
    # ignores a requested `sequence` would.
    rule_stored_changes: dict = field(default_factory=dict)
    override_write: tuple[int, dict] | None = None
    # With `override_write_made`, the forced reply comes after the write happened.
    override_write_made: bool = False
    overrides_endless: bool = False
    # Message ids every listing of their folder returns whatever its `$filter` says: a
    # Graph that answers a filter with a row that doesn't match it (review of a6a57fc,
    # finding 1). Tidy must hold each row to the selection itself.
    slipped: set[str] = field(default_factory=set)
    # Message ids every listing of any folder returns: a row listed under a folder it
    # isn't in (review of 07e17c3, nit 4). Tidy holds each row's parentFolderId too.
    slipped_anywhere: set[str] = field(default_factory=set)

    WELL_KNOWN = {
        "msgfolderroot": ROOT,
        "inbox": INBOX,
        "archive": ARCHIVE,
        "deleteditems": DELETED,
        "junkemail": JUNK,
        "outbox": OUTBOX,
    }

    def folder_id(self, ref: str) -> str:
        return self.WELL_KNOWN.get(ref.lower(), ref)

    def by_id(self, message_id: str) -> dict | None:
        return next((m for m in self.messages if m["id"] == message_id), None)

    def in_folder(self, folder: str) -> list[dict]:
        return [m for m in self.messages if m["parentFolderId"] == folder]

    def fake(self) -> FakeGraph:
        graph = FakeGraph()
        graph.on(r"/me/mailFolders", self._top_level)
        graph.on(r"/me/mailFolders/([^/]+)/childFolders", self._children)
        graph.on(r"/me/mailFolders/([^/]+)", self._folder)
        graph.on(r"/me/mailFolders/([^/]+)/messages", self._list)
        graph.on(r"/me/inferenceClassification/overrides", self._list_overrides)
        graph.on(r"/me/messages/([^/]+)/move", self._move, method="POST")
        graph.on(r"/me/messages/([^/]+)", self._patch, method="PATCH")
        graph.on(r"/me/mailFolders/inbox/messageRules", self._list_rules)
        graph.on(r"/me/mailFolders/inbox/messageRules", self._post_rule, method="POST")
        graph.on(r"/me/mailFolders/inbox/messageRules/([^/]+)", self._get_rule)
        graph.on(r"/me/mailFolders/inbox/messageRules/([^/]+)", self._delete_rule, method="DELETE")
        graph.on(r"/me/inferenceClassification/overrides", self._post_override, method="POST")
        graph.on(
            r"/me/inferenceClassification/overrides/([^/]+)", self._patch_override, method="PATCH"
        )
        return graph

    # ── Inbox rules and Focused Inbox overrides (7b step 2) ─────────────

    def _list_rules(self, seen: Seen, match):
        if self.rules_throttled:
            self.rules_throttled -= 1
            return (*error(429, "ApplicationThrottled"), {"Retry-After": "0"})
        start = int(seen.params.get("$skiptoken") or 0)
        if self.rules_listing is not None and start // self.rules_page >= self.rules_listing_from:
            return self.rules_listing
        body: dict = {"value": [dict(r) for r in self.rules[start : start + self.rules_page]]}
        if self.rules_endless or start + self.rules_page < len(self.rules):
            body["@odata.nextLink"] = (
                f"{GRAPH}/me/mailFolders/inbox/messageRules?$skiptoken={start + self.rules_page}"
            )
        return body

    def _list_overrides(self, seen: Seen, match) -> dict:
        link = f"{GRAPH}/me/inferenceClassification/overrides?$skiptoken=1"
        return page(self.overrides, link if self.overrides_endless else None)

    def _post_rule(self, seen: Seen, match):
        self.writes.append(seen)
        answer = self._make_rule(seen)
        if self.after_rule_post is not None:
            self.after_rule_post(self)
        return answer

    def _make_rule(self, seen: Seen):
        forced = None
        if self.rule_post is not None:
            forced, self.rule_post = self.rule_post, None
            if not self.rule_post_made:
                return forced
        rule = {
            "id": f"AQAAARule{len(self.rules) + 1}=",
            "hasError": False,
            "isReadOnly": False,
            **seen.body,
            **self.rule_stored_changes,
        }
        self.rules.append(rule)
        return forced or (201, dict(rule))

    def rule(self, rule_id: str) -> dict | None:
        return next((r for r in self.rules if r.get("id") == rule_id), None)

    def _get_rule(self, seen: Seen, match):
        # Live, 2026-12-13: Graph answers a GET of a rule that doesn't exist (one deleted,
        # or a made-up id) with 500 ErrorInternalServerError, never 404. Only the listing
        # tells a rule that is gone.
        row = self.rule(match.group(1))
        if row is None:
            return error(500, "ErrorInternalServerError", RULE_READ_MISSING)
        return dict(row)

    def _delete_rule(self, seen: Seen, match):
        self.writes.append(seen)
        row = self.rule(match.group(1))
        if row is None:
            return error(404, "ErrorItemNotFound")
        self.rules.remove(row)
        return 204, None

    def _post_override(self, seen: Seen, match):
        self.writes.append(seen)
        forced = None
        if self.override_write is not None:
            forced, self.override_write = self.override_write, None
            if not self.override_write_made:
                return forced
        row = {"id": f"ov-{len(self.overrides) + 1}", **seen.body}
        self.overrides.append(row)
        return forced or (201, dict(row))

    def _patch_override(self, seen: Seen, match):
        self.writes.append(seen)
        if self.override_write is not None:
            forced, self.override_write = self.override_write, None
            return forced
        row = next((o for o in self.overrides if o.get("id") == match.group(1)), None)
        if row is None:
            return error(404, "ErrorItemNotFound")
        row.update(seen.body)
        return dict(row)

    # ── Folders ─────────────────────────────────────────────────────────

    def _counted(self, folder: dict) -> dict:
        """A folder as Graph lists it, with its childFolderCount (the name walk reads it)."""
        children = sum(1 for f in self.folders.values() if f["parentFolderId"] == folder["id"])
        return {**folder, "childFolderCount": children}

    def _top_level(self, seen: Seen, match) -> dict:
        return page(
            [self._counted(f) for f in self.folders.values() if f["parentFolderId"] == ROOT]
        )

    def _children(self, seen: Seen, match) -> dict:
        parent = self.folder_id(match.group(1))
        return page(
            [self._counted(f) for f in self.folders.values() if f["parentFolderId"] == parent]
        )

    def _folder(self, seen: Seen, match):
        folder = self.folders.get(self.folder_id(match.group(1)))
        return folder if folder else error(404, "ErrorItemNotFound")

    # ── Messages ────────────────────────────────────────────────────────

    def _list(self, seen: Seen, match) -> dict:
        everything = self.in_folder(self.folder_id(match.group(1)))
        rows = everything
        text = seen.params.get("$filter") or ""
        for clause in _split_and(text):
            rows = [r for r in rows if _keep(r, clause)]
        rows += [r for r in everything if r["id"] in self.slipped and r not in rows]
        rows += [r for r in self.messages if r["id"] in self.slipped_anywhere and r not in rows]
        rows = ordered(rows, seen)
        top = int(seen.params.get("$top") or 10)
        start = int(seen.params.get("$skiptoken") or 0)
        chunk = rows[start : start + top]
        selected = (seen.params.get("$select") or "").split(",")
        shown = [{k: v for k, v in r.items() if k in selected or k == "id"} for r in chunk]
        body: dict = {"value": shown}
        if seen.params.get("$count") == "true" and self.count_supported:
            body["@odata.count"] = len(rows)
        if start + top < len(rows):
            kept = {k: v for k, v in seen.params.items() if k not in ("$skiptoken",)}
            from urllib.parse import quote

            query = "&".join(f"{k}={quote(v, safe='')}" for k, v in kept.items())
            body["@odata.nextLink"] = f"{GRAPH}{seen.path}?$skiptoken={start + top}&{query}"
        return body

    def _forced(self, message_id: str):
        return self.force.get(message_id)

    def _move(self, seen: Seen, match):
        self.writes.append(seen)
        message_id = match.group(1)
        if forced := self._forced(message_id):
            return forced
        row = self.by_id(message_id)
        if row is None:
            return error(404, "ErrorItemNotFound")
        row["parentFolderId"] = self.folder_id(seen.body["destinationId"])
        return 201, dict(row)

    def _patch(self, seen: Seen, match):
        self.writes.append(seen)
        message_id = match.group(1)
        if forced := self._forced(message_id):
            return forced
        row = self.by_id(message_id)
        if row is None:
            return error(404, "ErrorItemNotFound")
        for key, value in seen.body.items():
            if key == "flag":
                row["flag"] = {**row.get("flag", {}), **value}
            else:
                row[key] = value
        return dict(row)


def _split_and(text: str) -> list[str]:
    """Top-level `and` clauses; a parenthesized OR group stays whole."""
    parts, depth, current = [], 0, ""
    tokens = text.split(" ")
    for token in tokens:
        if depth == 0 and token == "and":
            parts.append(current.strip())
            current = ""
            continue
        depth += token.count("(") - token.count(")")
        current += token + " "
    if current.strip():
        parts.append(current.strip())
    return parts
