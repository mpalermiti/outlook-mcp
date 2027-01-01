"""A recorded Graph fake for the intent tests: one handler for the raw path and the SDK.

``FakeGraph`` answers every request an intent call makes, the SDK's included (a
real ``GraphServiceClient`` built over the same ``httpx.MockTransport``), and
records what was sent. It proves logic, not Graph behaviour: what Graph does with
a query is the live guards' job (``test_live_intent_queries.py``).

Counting follows the contracts: every top-level request is one Graph operation,
except a ``$batch`` envelope, which counts as its sub-requests.
"""

from __future__ import annotations

import asyncio
import json
import re
from collections.abc import Callable
from dataclasses import dataclass, field
from types import SimpleNamespace
from typing import Any
from urllib.parse import quote, unquote

import httpx

GRAPH = "https://graph.microsoft.com/v1.0"
APPLIED = 'IdType="ImmutableId"'


@dataclass
class Seen:
    """One request as Graph received it."""

    method: str
    path: str
    params: dict[str, str]
    headers: dict[str, str]
    body: Any = None
    in_batch: bool = False

    @property
    def search(self) -> str | None:
        return self.params.get("$search")

    @property
    def filter(self) -> str | None:
        return self.params.get("$filter")


Handler = Callable[[Seen, re.Match], Any]


@dataclass
class Route:
    method: str
    pattern: re.Pattern
    handler: Handler


@dataclass
class FakeGraph:
    """Routes by method and path; a handler returns a body, ``(status, body)``, or
    ``(status, body, headers)`` for a reply that carries its own (``Retry-After``)."""

    routes: list[Route] = field(default_factory=list)
    seen: list[Seen] = field(default_factory=list)
    # What `Preference-Applied` says on id-bearing replies: the id family Graph granted.
    preference_applied: str | None = APPLIED
    # Whether a `$batch` sub-response carries it too (P-A4). False: a Graph that honours
    # the preference on lone requests but leaves the header off sub-responses.
    batch_preference_applied: bool = True
    # (predicate, seconds): replies to matching requests are held this long.
    delays: list[tuple[Callable[[Seen], bool], float]] = field(default_factory=list)

    def on(self, path: str, handler: Handler, method: str = "GET") -> None:
        self.routes.insert(0, Route(method, re.compile(rf"^{path}$", re.IGNORECASE), handler))

    # ── Counting ────────────────────────────────────────────────────────

    @property
    def operations(self) -> list[Seen]:
        """Every counted Graph operation: top-level requests and batch sub-requests."""
        return [s for s in self.seen if not (s.path.endswith("/$batch") and not s.in_batch)]

    @property
    def counted(self) -> int:
        return len(self.operations)

    def searches(self) -> list[str]:
        return [s.search for s in self.operations if s.search]

    def filters(self) -> list[str]:
        return [s.filter for s in self.operations if s.filter]

    # ── Transport ───────────────────────────────────────────────────────

    async def handle(self, request: httpx.Request) -> httpx.Response:
        path = unquote(request.url.path).removeprefix("/v1.0")
        params = dict(request.url.params)
        headers = {k.lower(): v for k, v in request.headers.items()}
        body = json.loads(request.content) if request.content else None
        if request.method == "POST" and path == "/$batch":
            self.seen.append(Seen("POST", path, params, headers, body))
            replies = [self._sub(sub) for sub in body["requests"]]
            await self._delay(s for s in self.seen[-len(replies) :])
            return httpx.Response(200, json={"responses": replies})
        await self._delay([Seen(request.method, path, params, headers, body)])
        status, payload, reply_headers = self._dispatch(
            Seen(request.method, path, params, headers, body)
        )
        return httpx.Response(status, json=payload, headers=reply_headers)

    def _sub(self, sub: dict) -> dict:
        url = httpx.URL(GRAPH + sub["url"])
        seen = Seen(
            sub["method"],
            unquote(url.path).removeprefix("/v1.0"),
            dict(url.params),
            {k.lower(): v for k, v in (sub.get("headers") or {}).items()},
            sub.get("body"),
            in_batch=True,
        )
        status, payload, headers = self._dispatch(seen)
        if not self.batch_preference_applied:
            headers = {k: v for k, v in headers.items() if k != "Preference-Applied"}
        return {"id": sub["id"], "status": status, "headers": headers, "body": payload}

    def _dispatch(self, seen: Seen) -> tuple[int, Any, dict]:
        self.seen.append(seen)
        for route in self.routes:
            match = route.pattern.match(seen.path)
            if match and route.method == seen.method:
                answer = route.handler(seen, match)
                if isinstance(answer, tuple) and len(answer) == 3:
                    status, payload, headers = answer[0], answer[1], dict(answer[2])
                else:
                    status, payload = answer if isinstance(answer, tuple) else (200, answer)
                    headers = {}
                if (
                    200 <= status < 300
                    and self.preference_applied
                    and "immutableid" in seen.headers.get("prefer", "").lower()
                ):
                    headers["Preference-Applied"] = self.preference_applied
                return status, payload, headers
        return 404, _error("ErrorItemNotFound", f"no fake route for {seen.method} {seen.path}"), {}

    async def _delay(self, requests) -> None:
        """Hold the reply when a delay rule matches any request in it."""
        for seen in requests:
            for matches, seconds in self.delays:
                if matches(seen):
                    await asyncio.sleep(seconds)
                    return

    # ── Clients ─────────────────────────────────────────────────────────

    def http_client(self) -> httpx.AsyncClient:
        return httpx.AsyncClient(transport=httpx.MockTransport(self.handle))

    def graph_client(self) -> SimpleNamespace:
        """A ``GraphClient`` stand-in: a real SDK client and a credential, both fake."""
        return SimpleNamespace(sdk_client=self._sdk_client(), credential=FakeCredential())

    def _sdk_client(self):
        from kiota_authentication_azure.azure_identity_authentication_provider import (
            AzureIdentityAuthenticationProvider,
        )
        from msgraph import GraphServiceClient
        from msgraph import graph_request_adapter as gra
        from msgraph_core import GraphClientFactory

        http_client = GraphClientFactory.create_with_default_middleware(
            client=self.http_client(), options=getattr(gra, "options", None)
        )
        auth = AzureIdentityAuthenticationProvider(
            FakeCredential(), scopes=["https://graph.microsoft.com/.default"]
        )
        return GraphServiceClient(request_adapter=gra.GraphRequestAdapter(auth, http_client))


class FakeCredential:
    def get_token(self, *args, **kwargs):
        from azure.core.credentials import AccessToken

        return AccessToken("not-a-real-token", 9_999_999_999)


def _error(code: str, message: str) -> dict:
    return {"error": {"code": code, "message": message}}


def error(status: int, code: str, message: str = "refused") -> tuple[int, dict]:
    return status, _error(code, message)


def page(items: list[dict], next_link: str | None = None) -> dict:
    body: dict = {"value": items}
    if next_link:
        body["@odata.nextLink"] = next_link
    return body


# ── Graph-shaped rows ─────────────────────────────────────────────────────

ME = "me@example.com"
# Live round 1: `$search` hands back an item's regular (REST) id, whatever the request
# asked for, while lists and filters hand back the immutable one. The fake spells a
# search hit's id as this prefix plus the item's own id, and translateExchangeIds
# maps it back.
REST = "rest-"


def as_rest(row: dict) -> dict:
    """``row`` as a `$search` returns it: its id in the regular family."""
    return {**row, "id": REST + str(row.get("id"))}


# With none of these in its `$select`, a message `$search` says
# `inferenceClassification: "focused"` of every message, those in Other too. With one of
# them, or no `$select`, every row is right (measured 2026-12-31, each in the Inbox;
# over all mail the headers, and the two lists the tools send).
MAKES_THE_TAB_RIGHT = frozenset(
    {
        "toRecipients",
        "ccRecipients",
        "bccRecipients",
        "replyTo",
        "internetMessageHeaders",
        "body",
        "uniqueBody",
    }
)


def tells_the_tab(select: str | None) -> bool:
    """Whether a message `$search` with this `$select` is right about Focused and Other."""
    return not select or not MAKES_THE_TAB_RIGHT.isdisjoint(select.split(","))


def as_hit(row: dict, seen: Seen) -> dict:
    """A message as the `$search` ``seen`` returns it."""
    hit = as_rest(row)
    if "inferenceClassification" in hit and not tells_the_tab(seen.params.get("$select")):
        hit["inferenceClassification"] = "focused"
    return hit


# The Sent Items folder's id: a message there is one the owner really sent.
SENT_FOLDER = "sent-id"


def addr(address: str, name: str | None = None) -> dict:
    return {"emailAddress": {"address": address, "name": name if name is not None else address}}


def letter(
    to: list,
    *,
    sent: str = "2026-11-01T10:00:00Z",
    cc: list | None = None,
    bcc: list | None = None,
    sender: str = ME,
    odata_type: str | None = None,
    conversation: str = "conv-1",
) -> dict:
    """A Sent Items row as Q1 selects it.

    ``to``, ``cc`` and ``bcc`` take addresses or ``(address, name)`` pairs.
    """

    def people(entries):
        return [addr(*e) if isinstance(e, tuple) else addr(e) for e in entries or []]

    row = {
        "from": addr(sender, "Me"),
        "toRecipients": people(to),
        "ccRecipients": people(cc),
        "bccRecipients": people(bcc),
        "sentDateTime": sent,
        "conversationId": conversation,
        "parentFolderId": SENT_FOLDER,
    }
    if odata_type:
        row["@odata.type"] = odata_type
    return row


def meeting_response(to: str, *, sent: str = "2026-11-02T10:00:00Z") -> dict:
    """An accept sent to an organizer: a meeting message, not a letter."""
    return letter([to], sent=sent, odata_type="#microsoft.graph.eventMessageResponse")


# ── A mailbox behind the fake ─────────────────────────────────────────────

_RECEIVED = re.compile(r"^received(>=|<=)(\d{4}-\d{2}-\d{2})$", re.IGNORECASE)
_FILTER_FROM = re.compile(r"from/emailAddress/address eq '([^']*)'")
_FILTER_CONVERSATION = re.compile(r"conversationId eq '([^']*)'")
_FILTER_MESSAGE_ID = re.compile(r"^internetMessageId eq '(.*)'$")
_FILTER_CONTACT = re.compile(r"emailAddresses/any\(a:a/address eq '([^']*)'\)")


def _property(term: str) -> str | None:
    """The property a KQL restriction names (`received`, `from`, ...), or None for a word."""
    match = re.match(r"^([A-Za-z]+)(?::|>=|<=|>|<|=)", term)
    return match.group(1).lower() if match else None


def kql_clauses(value: str) -> list[list[str]]:
    """A `$search` value as AND'd clauses, each a list of OR'd terms.

    As Graph does (live session 2): two restrictions on one property with only a space
    between them are OR'd, so `received>=X received<=Y` bounds nothing; an explicit AND
    between them makes both hold.
    """
    text = value[1:-1] if value.startswith('"') and value.endswith('"') else value
    clauses = [[t for t in g.split() if t != "OR"] for g in re.findall(r"\(([^)]*)\)", text)]
    joined = False  # the previous term and this one have an AND between them
    for term in re.sub(r"\([^)]*\)", " ", text).split():
        if term == "AND":
            joined = True
            continue
        prop = _property(term)
        before = clauses[-1] if clauses else []
        if prop and not joined and len(before) >= 1 and _property(before[-1]) == prop:
            before.append(term)
        else:
            clauses.append([term])
        joined = False
    return clauses


def _people_text(row: dict, keys: tuple[str, ...]) -> str:
    found = []
    for key in keys:
        entries = row.get(key)
        entries = [entries] if isinstance(entries, dict) else entries or []
        for entry in entries:
            email = entry.get("emailAddress") or {}
            found += [str(email.get("address") or ""), str(email.get("name") or "")]
    return " ".join(found).casefold()


def kql_term(term: str, row: dict) -> bool:
    """A loose stand-in for Graph's KQL: enough to route the queries the resolver sends."""
    received = _RECEIVED.match(term)
    if received:
        day = (row.get("receivedDateTime") or "")[:10]
        op, bound = received.groups()
        return bool(day) and (day >= bound if op == ">=" else day <= bound)
    prop, sep, value = term.partition(":")
    value = value.casefold()
    if sep and prop.lower() == "from":
        return value in _people_text(row, ("from",))
    if sep and prop.lower() == "to":
        return value in _people_text(row, ("toRecipients",))
    if sep and prop.lower() == "recipients":
        return value in _people_text(row, ("toRecipients", "ccRecipients", "bccRecipients"))
    if sep and prop.lower() == "hasattachments":
        return bool(row.get("hasAttachments")) is (value == "true")
    if sep and prop.lower() == "subject":
        return value in str(row.get("subject") or "").casefold()
    if sep and prop.lower() == "attachment":
        # P-AT1, live: `attachment:` matches the start of a file's name only.
        return any(name.casefold().startswith(value) for name in row.get("_attachment_names", []))
    text = " ".join(
        [
            str(row.get("subject") or ""),
            str(row.get("bodyPreview") or ""),
            _people_text(row, ("from",)),
        ]
    ).casefold()
    # Plain words also find a file whose name starts with them (P-AT1, live).
    names = row.get("_attachment_names", [])
    return term.casefold() in text or any(n.casefold().startswith(term.casefold()) for n in names)


def kql_matches(value: str, row: dict) -> bool:
    return all(any(kql_term(t, row) for t in clause) for clause in kql_clauses(value))


def _select(row: dict, seen: Seen, headers_on_lists: bool = True) -> dict:
    out = dict(row)
    selected = (seen.params.get("$select") or "").split(",")
    if "internetMessageHeaders" not in selected or not headers_on_lists:
        out.pop("internetMessageHeaders", None)
    # Graph gives these two only to a `$select` that casts to eventMessage.
    for name in ("meetingMessageType", "type"):
        if selected != [""] and f"microsoft.graph.eventMessage/{name}" not in selected:
            out.pop(name, None)
    return out


def _paged(items: list[dict], seen: Seen, path: str, size: int | None = None) -> dict:
    top = int(seen.params.get("$top") or size or 10)
    start = int(seen.params.get("$skiptoken") or 0)
    chunk = items[start : start + top]
    more = start + top < len(items)
    if not more:
        return page(chunk)
    # The link keeps the request's other options, as Graph's do, so a filtered list
    # pages through the same rows.
    kept = {k: v for k, v in seen.params.items() if k not in ("$skiptoken", "$top")}
    query = "&".join(f"{k}={quote(v, safe='')}" for k, v in kept.items())
    link = f"{GRAPH}{path}?$skiptoken={start + top}&$top={top}" + (f"&{query}" if query else "")
    return page(chunk, link)


_TIME_CLAUSE = re.compile(r"^(receivedDateTime|sentDateTime) (ge|gt|le|lt) (\S+)$")
_FLAGGED = "flag/flagStatus eq 'flagged'"
# find's listing (1.36.1): one property equal to a string or a bool.
_EQ_CLAUSE = re.compile(
    r"^(inferenceClassification|hasAttachments|isDraft) eq (?:'([^']*)'|(true|false))$"
)
# Well-known folder names, and the parentFolderId the rows here carry for each.
WELL_KNOWN = {
    "inbox": "inbox-id",
    "archive": "archive-id",
    "junkemail": "junk-id",
    "deleteditems": "deleted-id",
    "drafts": "drafts-id",
}


def filtered(rows: list[dict], text: str | None) -> list[dict]:
    """The time and flag clauses of a `$filter`, applied; other clauses are routed
    by the handlers themselves."""
    for clause in (text or "").split(" and "):
        clause = clause.strip()
        if (timed := _TIME_CLAUSE.match(clause)) is not None:
            field_name, op, bound = timed.groups()

            def keep(row, field_name=field_name, op=op, bound=bound[:19]):
                value = str(row.get(field_name) or "")[:19]
                return (
                    bool(value)
                    and {
                        "ge": value >= bound,
                        "gt": value > bound,
                        "le": value <= bound,
                        "lt": value < bound,
                    }[op]
                )

            rows = [r for r in rows if keep(r)]
        elif clause == _FLAGGED:
            rows = [r for r in rows if (r.get("flag") or {}).get("flagStatus") == "flagged"]
        elif (equal := _EQ_CLAUSE.match(clause)) is not None:
            name, text, flag = equal.groups()
            if text is not None:
                rows = [r for r in rows if r.get(name) == text]
            else:
                rows = [r for r in rows if bool(r.get(name)) is (flag == "true")]
        elif (sender := _FILTER_FROM.fullmatch(clause)) is not None:
            address = sender.group(1).replace("''", "'").casefold()
            rows = [r for r in rows if _people_text(r, ("from",)).split(" ")[0] == address]
    return rows


def counted(body: dict, seen: Seen, rows: list[dict], supported: bool = True) -> dict:
    """``body`` with ``@odata.count`` when the request asked for it (``$count=true``)."""
    if supported and seen.params.get("$count") == "true":
        body["@odata.count"] = len(rows)
    return body


def ordered(rows: list[dict], seen: Seen, default: str = "receivedDateTime") -> list[dict]:
    orderby = seen.params.get("$orderby") or f"{default} desc"
    field_name, _, direction = orderby.partition(" ")
    return sorted(rows, key=lambda r: r.get(field_name) or "", reverse=direction != "asc")


@dataclass
class Mailbox:
    """A small mailbox the fake answers from. Every list here is Graph-shaped JSON."""

    sent: list[dict] = field(default_factory=list)
    received: list[dict] = field(default_factory=list)
    contacts: list[dict] = field(default_factory=list)
    calendars: list[dict] = field(default_factory=list)
    events: dict[str, list[dict]] = field(default_factory=dict)
    task_lists: list[dict] = field(default_factory=list)
    tasks: dict[str, list[dict]] = field(default_factory=dict)
    rules: Any = field(default_factory=list)  # a list, or (status, body) to refuse
    folders: list[dict] = field(default_factory=list)
    child_folders: dict[str, list[dict]] = field(default_factory=dict)
    attachments: dict[str, list[dict]] = field(default_factory=dict)
    # P-F5: whether `internetMessageHeaders` comes back on a list's `$select`.
    headers_on_lists: bool = True
    # P-H1a: whether To Do takes `$filter=status ne 'completed'`.
    task_filter_supported: bool = True
    # P-AT1: whether a message search takes KQL `attachment:`.
    attachment_search_supported: bool = True
    # P-SI1: whether a list's $select takes the eventMessage cast.
    cast_select_supported: bool = True
    # Whether translateExchangeIds answers (live round 1: it does).
    translate_supported: bool = True
    # P-F1: whether a list answers `$count=true` with `@odata.count`.
    count_supported: bool = True

    def install(self, fake: FakeGraph) -> FakeGraph:
        on = fake.on
        on("/me/messages", self._messages)
        on(r"/me/mailFolders/([^/]+)/messages", self._folder_messages)
        on(r"/me/messages/([^/]+)", self._message)
        on(r"/me/messages/([^/]+)/attachments", self._attachments)
        on("/me/contacts", self._contacts)
        on(r"/me/contacts/([^/]+)", self._contact)
        on("/me/translateExchangeIds", self._translate, method="POST")
        on("/me/calendars", lambda seen, m: _paged(self.calendars, seen, "/me/calendars", 100))
        on(r"/me/calendars/([^/]+)/calendarView", self._calendar_view)
        on("/me/calendarView", self._primary_view)
        on(r"/me/events/([^/]+)", self._event)
        on(r"/me/events/([^/]+)/attachments", self._attachments)
        on("/me/todo/lists", lambda seen, m: page(self.task_lists))
        on(r"/me/todo/lists/([^/]+)/tasks", self._tasks)
        on(r"/me/todo/lists/([^/]+)/tasks/([^/]+)", self._task)
        on("/me/mailFolders/inbox/messageRules", self._rules)
        on("/me/mailFolders", lambda seen, m: page(self.folders))
        on(r"/me/mailFolders/([a-z]+)", self._well_known_folder)
        on(
            r"/me/mailFolders/([^/]+)/childFolders",
            lambda seen, m: page(self.child_folders.get(m.group(1), [])),
        )
        return fake

    # Mail

    def _sent_items(self, seen: Seen, match) -> Any:
        if "microsoft.graph.eventMessage" in (seen.params.get("$select") or "") and not (
            self.cast_select_supported
        ):
            return error(400, "BadRequest", "Could not find a property named 'eventMessage'")
        if seen.search:
            # Live round 1: a Sent Items `$search` hands back regular ids too.
            hits = [r for r in self.sent if kql_matches(seen.search, r)]
            return page([as_hit(r, seen) for r in hits[: int(seen.params.get("$top") or 25)]])
        rows = filtered(self.sent, seen.filter)
        newest = ordered(rows, seen, "sentDateTime")
        return _paged(newest, seen, "/me/mailFolders/sentitems/messages", 100)

    def _all_mail(self) -> list[dict]:
        """`/me/messages` covers every folder: received mail and the letters in Sent
        Items that carry an id (the sent table's bare rows here have none)."""
        return self.received + [r for r in self.sent if "id" in r]

    def _messages(self, seen: Seen, match) -> Any:
        rows = self._all_mail()
        if seen.search:
            if "attachment:" in seen.search and not self.attachment_search_supported:
                return error(400, "BadRequest", "Invalid search query")
            hits = [r for r in rows if kql_matches(seen.search, self._named(r))]
            hits.sort(key=lambda r: r.get("receivedDateTime") or "", reverse=True)
            top = int(seen.params.get("$top") or 10)
            return page(
                [as_hit(_select(r, seen, self.headers_on_lists), seen) for r in hits[:top]],
                self._more(seen, len(hits) > top),
            )
        wanted = seen.filter or ""
        if (by_id := _FILTER_MESSAGE_ID.match(wanted)) is not None:
            literal = by_id.group(1).replace("''", "'")
            return page([_select(r, seen) for r in rows if r.get("internetMessageId") == literal])
        if (by_conversation := _FILTER_CONVERSATION.search(wanted)) is not None:
            hits = [r for r in rows if r.get("conversationId") == by_conversation.group(1)]
        elif (by_sender := _FILTER_FROM.search(wanted)) is not None:
            address = by_sender.group(1).replace("''", "'").casefold()
            hits = [r for r in rows if _people_text(r, ("from",)).split(" ")[0] == address]
        else:
            hits = list(rows)
        hits = filtered(hits, wanted)
        descending = "desc" in (seen.params.get("$orderby") or "desc")
        hits.sort(key=lambda r: r.get("receivedDateTime") or "", reverse=descending)
        top = int(seen.params.get("$top") or 10)
        body = page([_select(r, seen, self.headers_on_lists) for r in hits[:top]])
        return counted(body, seen, hits, self.count_supported)

    def _named(self, row: dict) -> dict:
        """The row with its non-inline attachments' names, for KQL `attachment:`."""
        names = [
            str(a.get("name") or "")
            for a in self.attachments.get(row.get("id"), [])
            if not a.get("isInline")
        ]
        return {**row, "_attachment_names": names}

    def _folder_messages(self, seen: Seen, match) -> Any:
        folder = match.group(1)
        if folder == "sentitems":
            return self._sent_items(seen, match)
        if folder == "drafts":
            rows = [r for r in self.received if r.get("isDraft")]
        else:
            ids = {folder, WELL_KNOWN.get(folder.lower(), folder)}
            rows = [r for r in self.received if r.get("parentFolderId") in ids]
        if seen.filter and not seen.search:
            path = f"/me/mailFolders/{folder}/messages"
            hits = [
                _select(r, seen, self.headers_on_lists)
                for r in ordered(filtered(rows, seen.filter), seen)
            ]
            return counted(_paged(hits, seen, path, 10), seen, hits, self.count_supported)
        hits = [r for r in rows if not seen.search or kql_matches(seen.search, self._named(r))]
        chosen = hits[: int(seen.params.get("$top") or 10)]
        shown = [_select(r, seen, self.headers_on_lists) for r in chosen]
        return page([as_hit(r, seen) for r in shown] if seen.search else shown)

    def _more(self, seen: Seen, more: bool) -> str | None:
        return f"{GRAPH}{seen.path}?$skiptoken=next" if more else None

    def _well_known_folder(self, seen: Seen, match) -> Any:
        name = match.group(1).lower()
        if name == "sentitems":
            return {"id": SENT_FOLDER}
        if name in WELL_KNOWN:
            return {"id": WELL_KNOWN[name]}
        return error(404, "ErrorItemNotFound")

    def _message(self, seen: Seen, match) -> Any:
        # A read by either id finds the item and echoes the id it was given (live).
        given = match.group(1)
        for row in self._all_mail():
            if row["id"] == given.removeprefix(REST):
                return {**_select(row, seen), "id": given}
        return error(404, "ErrorItemNotFound", "The specified object was not found in the store.")

    def _attachments(self, seen: Seen, match) -> Any:
        return page(self.attachments.get(match.group(1).removeprefix(REST), []))

    def _translate(self, seen: Seen, match) -> Any:
        """POST /me/translateExchangeIds, restId to restImmutableEntryId (live round 1)."""
        if not self.translate_supported:
            return error(500, "InternalServerError", "translation failed")
        body = seen.body or {}
        assert body.get("sourceIdType") == "restId", body
        assert body.get("targetIdType") == "restImmutableEntryId", body
        return {
            "value": [
                {"sourceId": i, "targetId": i.removeprefix(REST)}
                for i in body.get("inputIds") or []
                if i.startswith(REST)
            ]
        }

    # Contacts

    def _contacts(self, seen: Seen, match) -> Any:
        if seen.search:
            term = seen.search.strip('"').casefold()
            hits = [
                c
                for c in self.contacts
                if any(
                    w.startswith(term) or term in w
                    for w in " ".join(
                        [str(c.get("displayName") or "")]
                        + [str(e.get("address") or "") for e in c.get("emailAddresses") or []]
                    )
                    .casefold()
                    .split()
                )
                or term in str(c.get("displayName") or "").casefold()
            ]
            return page([as_rest(c) for c in hits[: int(seen.params.get("$top") or 10)]])
        if (exact := _FILTER_CONTACT.search(seen.filter or "")) is not None:
            address = exact.group(1).casefold()
            return page(
                [
                    c
                    for c in self.contacts
                    if any(
                        str(e.get("address") or "").casefold() == address
                        for e in c.get("emailAddresses") or []
                    )
                ]
            )
        return page(self.contacts)

    def _contact(self, seen: Seen, match) -> Any:
        for row in self.contacts:
            if row["id"] == match.group(1):
                return row
        return error(404, "ErrorItemNotFound")

    # Calendar

    def _calendar_view(self, seen: Seen, match) -> Any:
        # A followed nextLink keeps the request's options (`_paged`); one without them
        # reads unbounded.
        start = seen.params.get("startDateTime", "0000")
        end = seen.params.get("endDateTime", "9999")
        events = [
            e
            for e in self.events.get(match.group(1), [])
            if e["start"]["dateTime"][:19] < end[:19] and e["end"]["dateTime"][:19] > start[:19]
        ]
        if (seen.params.get("$orderby") or "").startswith("start/dateTime"):
            events.sort(key=lambda e: e["start"]["dateTime"][:19])
        return _paged(events, seen, f"/me/calendars/{match.group(1)}/calendarView", 10)

    def _primary_view(self, seen: Seen, match) -> Any:
        """`/me/calendarView`: the default calendar's view."""
        default = next(
            (c["id"] for c in self.calendars if c.get("isDefaultCalendar")),
            self.calendars[0]["id"] if self.calendars else "",
        )
        view = re.match(r"(.*)", default)
        return self._calendar_view(seen, view)

    def _event(self, seen: Seen, match) -> Any:
        for events in self.events.values():
            for event in events:
                if event["id"] == match.group(1):
                    return event
        return error(404, "ErrorItemNotFound")

    # To Do and rules

    def _tasks(self, seen: Seen, match) -> Any:
        tasks = self.tasks.get(match.group(1), [])
        if seen.filter:
            if not self.task_filter_supported:
                return error(400, "BadRequest", "Invalid filter clause")
            tasks = [t for t in tasks if t.get("status") != "completed"]
        return page(tasks[: int(seen.params.get("$top") or 10)])

    def _task(self, seen: Seen, match) -> Any:
        for task in self.tasks.get(match.group(1), []):
            if task["id"] == match.group(2):
                return task
        return error(404, "ErrorItemNotFound")

    def _rules(self, seen: Seen, match) -> Any:
        return self.rules if isinstance(self.rules, tuple) else page(self.rules)


def received(
    msg_id: str,
    sender: str,
    subject: str,
    *,
    name: str | None = None,
    when: str = "2026-11-20T09:00:00Z",
    to: list[str] | None = None,
    cc: list[str] | None = None,
    conversation: str | None = None,
    folder: str = "inbox-id",
    attachments: bool = False,
    headers: list[dict] | None = None,
    draft: bool = False,
    internet_message_id: str | None = None,
) -> dict:
    """A message as the mail queries select it."""
    return {
        "id": msg_id,
        "subject": subject,
        "bodyPreview": f"preview of {subject}",
        "from": addr(sender, name or sender.split("@")[0].title()),
        "toRecipients": [addr(a) for a in (to if to is not None else [ME])],
        "ccRecipients": [addr(a) for a in cc or []],
        "receivedDateTime": when,
        "isRead": False,
        "importance": "normal",
        "hasAttachments": attachments,
        "categories": [],
        "flag": {"flagStatus": "notFlagged"},
        "conversationId": conversation or f"conv-{msg_id}",
        "inferenceClassification": "focused",
        "parentFolderId": folder,
        "isDraft": draft,
        "internetMessageId": internet_message_id or f"<{msg_id}@mail.example.com>",
        "internetMessageHeaders": headers if headers is not None else [],
    }


def auth_header(verdict: str, domain: str) -> list[dict]:
    """Microsoft's Authentication-Results stamp for a From domain."""
    return [
        {
            "name": "Authentication-Results",
            "value": f"spf=pass smtp.mailfrom={domain}; dkim=pass header.d={domain}; "
            f"dmarc={verdict} action=none header.from={domain};compauth={verdict} reason=100",
        }
    ]


def contact(contact_id: str, name: str, *addresses: str) -> dict:
    given, _, surname = name.partition(" ")
    return {
        "id": contact_id,
        "displayName": name,
        "givenName": given,
        "surname": surname,
        "emailAddresses": [{"address": a, "name": name} for a in addresses],
    }


def event(
    event_id: str,
    subject: str,
    start: str,
    end: str,
    *,
    organizer: str = ME,
    organizer_name: str = "Me",
    is_organizer: bool = True,
    response: str = "organizer",
    attendees: list[tuple[str, str]] | None = None,
    show_as: str = "busy",
    all_day: bool = False,
) -> dict:
    return {
        "id": event_id,
        "subject": subject,
        "start": {"dateTime": start, "timeZone": "UTC"},
        "end": {"dateTime": end, "timeZone": "UTC"},
        "isAllDay": all_day,
        "isOrganizer": is_organizer,
        "organizer": addr(organizer, organizer_name),
        "responseStatus": {"response": response},
        "isCancelled": False,
        "showAs": show_as,
        "seriesMasterId": None,
        "type": "singleInstance",
        "attendees": [
            {"emailAddress": {"address": a, "name": n}, "type": "required"}
            for a, n in attendees or []
        ],
    }
