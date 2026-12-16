"""The intent tools' counted path to Graph: raw requests with budget, limiter and id family.

``IntentGraph`` is how an intent call reads anything that carries an Outlook id
(messages, events, contacts, attachments). Raw httpx rather than the SDK, for
three reasons:

- **Ids.** Each request carries ``Prefer: IdType="ImmutableId"`` and each reply's
  ``Preference-Applied`` is read (``ids``); a ``$batch`` carries the header on the
  envelope and on every sub-request.
- **Annotations.** The sent table needs each item's ``@odata.type`` to drop
  meeting messages, which the SDK turns into model classes.
- **Counting.** Every request spends from the call's budget before it leaves and
  holds the process limiter while it is out (``budget``).

The SDK helpers the intent tools reuse as they are (folders, calendars, To Do
lists) go through ``counted``, which spends and holds the same way. Their ids are
not affected by the preference (containers, and To Do), so they need no header.

Every URL that receives the token is checked against Graph's host first, and
throttled replies are retried with ``Retry-After`` (``throttle``), as on the
repo's other raw paths.
"""

from __future__ import annotations

import asyncio
import json
import re
from collections.abc import Callable, Mapping
from typing import Any
from urllib.parse import parse_qsl, quote, urlsplit

import httpx

from outlook_mcp.errors import (
    GraphAPIError,
    graph_json,
    inner_error_code,
    retry_after_of,
    wrap_http_status_error,
)
from outlook_mcp.intents import budget as _budget
from outlook_mcp.intents import ids as _ids
from outlook_mcp.intents.budget import RequestBudget, WeightedLimiter, batch_units
from outlook_mcp.intents.ids import IdFamily, combine_prefer, immutable_applied
from outlook_mcp.throttle import parse_retry_after, retry_throttled_subrequests, send_with_retry
from outlook_mcp.tools._delta import require_graph_url

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
GRAPH_TOKEN_SCOPE = "https://graph.microsoft.com/.default"
MAX_BATCH = 20  # Graph's limit on sub-requests per `$batch`
_TIMEOUT_S = 30.0

# The query parameters whose values `understood.queries` echoes (§2.1): the
# `$filter` and KQL strings sent, which hold only addresses, dates and the agent's words.
_ECHOED = ("$filter", "$search")


def make_client() -> httpx.AsyncClient:
    """The httpx client for one intent call. Tests replace this with a mock transport."""
    return httpx.AsyncClient(timeout=_TIMEOUT_S)


def build_url(path: str, params: Mapping[str, Any] | None = None) -> str:
    """``path`` with its query: keys as written (``$filter``), values percent-encoded."""
    if not params:
        return path
    query = "&".join(f"{key}={quote(str(value), safe='')}" for key, value in params.items())
    return f"{path}?{query}"


def sub_error(reply: dict) -> GraphAPIError:
    """A failed ``$batch`` sub-response as the ``GraphAPIError`` the SDK path would raise."""
    body = reply.get("body") if isinstance(reply.get("body"), dict) else {}
    err = body.get("error") if isinstance(body.get("error"), dict) else {}
    status = reply.get("status") if isinstance(reply.get("status"), int) else 0
    error = GraphAPIError(
        status,
        str(err.get("code") or "UnknownError"),
        str(err.get("message") or f"Graph API error (status {status})"),
        inner_code=inner_error_code(err),
    )
    headers = reply.get("headers")
    error.retry_after = retry_after_of(headers if isinstance(headers, Mapping) else None)
    return error


# What To Do answers a GET of a task its list doesn't hold, a deleted task included:
# a 400 `invalidRequest` with this inner code, never a 404 (live, 7a step 5, P-B4).
TASK_NOT_IN_LIST = "ParentFolderDoesNotContainTaskWithGivenId"


def not_found(error: GraphAPIError, *, task: bool = False) -> bool:
    """Whether a failed read says the item doesn't exist: a 404, or, on a To Do task
    read (``task``), To Do's 400 whose inner code is exactly ``TASK_NOT_IN_LIST``.
    Any other 400, and that code on any other read, is a real failure."""
    if error.status_code == 404:
        return True
    return task and error.status_code == 400 and error.inner_code == TASK_NOT_IN_LIST


def _is_search(url: str) -> bool:
    """Whether a request URL is a `$search`, whose ids come back regular (live round 1)."""
    return any(key == "$search" for key, _ in parse_qsl(urlsplit(url).query))


def _header(headers: Any, name: str) -> str | None:
    """A header from an httpx reply or a ``$batch`` sub-response's plain dict."""
    if isinstance(headers, httpx.Headers):
        return headers.get(name)
    if isinstance(headers, Mapping):
        for key, value in headers.items():
            if isinstance(key, str) and key.lower() == name.lower():
                return value if isinstance(value, str) else None
    return None


class IntentGraph:
    """Counted raw Graph reads for one intent call. Use as ``async with``."""

    def __init__(
        self,
        credential: Any,
        budget: RequestBudget,
        *,
        id_family: IdFamily | None = None,
        limiter: WeightedLimiter | None = None,
        wait_when_throttled: bool = True,
    ) -> None:
        self.credential = credential
        self.budget = budget
        # False for `outlook_send` (review of #311, S1): a throttled request comes back as
        # its 429 at once, never waited out or sent again, so nothing in the call sleeps
        # on a Retry-After and the draft is never sent after a wait no read covered. Also
        # for answer_invites' last read, whose answer is worth no wait.
        self.wait_when_throttled = wait_when_throttled
        # The process-wide family and limiter unless given, looked up per call.
        self.id_family = id_family or _ids.ID_FAMILY
        self.limiter = limiter or _budget.LIMITER
        # Every `$filter` and `$search` value sent, in order, for `understood.queries`.
        self.queries: list[str] = []
        self._client: httpx.AsyncClient | None = None
        self._token: str | None = None

    async def __aenter__(self) -> IntentGraph:
        self._client = make_client()
        return self

    async def __aexit__(self, *exc_info: object) -> None:
        if self._client is not None:
            await self._client.aclose()
            self._client = None

    def _headers(self, prefer: str | None = None) -> dict[str, str]:
        if self._token is None:
            self._token = self.credential.get_token(GRAPH_TOKEN_SCOPE).token
        return {
            "Authorization": f"Bearer {self._token}",
            "Accept": "application/json",
            "Accept-Encoding": "gzip",
            "Prefer": combine_prefer(prefer),
        }

    def _note(self, url: str) -> None:
        for key, value in parse_qsl(urlsplit(url).query, keep_blank_values=True):
            if key in _ECHOED and value not in self.queries:
                self.queries.append(value)

    async def _send(
        self,
        method: str,
        url: str,
        *,
        units: int,
        content: str | None = None,
        prefer: str | None = None,
        retry_on: tuple[int, ...] | None = None,
        extra: Mapping[str, str] | None = None,
    ):
        assert self._client is not None, "IntentGraph is used inside `async with`"
        headers = self._headers(prefer)
        if content is not None:
            headers["Content-Type"] = "application/json"
        headers.update(extra or {})
        retry = {} if retry_on is None else {"retry_on": retry_on}
        if not self.wait_when_throttled:
            retry = {"retry_on": ()}
        async with self.limiter.hold(units):
            response = await send_with_retry(
                self._client, method, url, headers=headers, content=content, **retry
            )
        try:
            response.raise_for_status()
        except httpx.HTTPStatusError as exc:
            raise wrap_http_status_error(exc) from None
        return response

    async def get(
        self,
        path: str,
        params: Mapping[str, Any] | None = None,
        *,
        ids: bool = True,
        prefer: str | None = None,
    ) -> dict:
        """One counted GET of ``path`` (``/me/...``). ``ids`` says whether the reply carries
        Outlook ids, and so whether its ``Preference-Applied`` speaks for the id family.
        ``prefer`` is another preference (a delta's page size), combined with the id one."""
        url = build_url(path, params)
        return await self._get_url(GRAPH_BASE + url, ids=ids, prefer=prefer)

    async def follow(self, next_link: str, *, ids: bool = True, prefer: str | None = None) -> dict:
        """One counted GET of an ``@odata.nextLink`` (or a delta link), after checking it
        is a Graph URL."""
        return await self._get_url(
            require_graph_url(next_link, source="@odata.nextLink"), ids=ids, prefer=prefer
        )

    async def _get_url(self, url: str, *, ids: bool, prefer: str | None = None) -> dict:
        self.budget.spend(1)
        self._note(url)
        response = await self._send("GET", url, units=1, prefer=prefer)
        if ids and not _is_search(url):
            # P-A2: whether a personal mailbox honours the preference at all. Not
            # assumed either way: the reply says which family it is (ids.py). A
            # `$search` reply never votes: live, it hands back regular ids while its
            # Preference-Applied says immutable, so the resolver translates its ids.
            self.id_family.observe(response.headers.get("Preference-Applied"))
        return graph_json(response)

    async def write(
        self,
        method: str,
        path: str,
        body: dict | None,
        *,
        ids: bool = True,
        if_match: str | None = None,
    ) -> dict:
        """One counted write, a POST or a PATCH of a JSON body to ``path`` (``/me/...``).

        For the private intent tools (``outlook_compose`` and the rest), which write
        in the user's own mailbox, and ``outlook_send``'s mark. Re-sent only after a
        429, which says the request was not taken (never when the client doesn't wait
        on throttling): never after a 5xx, whose write may have happened, so a retry
        could leave a second draft, task or contact (#131's rule). ``outlook_send``'s
        ``/send`` itself goes through ``send_once``, never through this. ``ids`` says
        whether the reply carries Outlook ids, and so speaks for the id family;
        ``if_match`` is the etag the write expects to find. A reply with no body
        answers ``{}``.
        """
        if method not in ("POST", "PATCH"):
            raise ValueError(f"IntentGraph.write sends POST or PATCH, not {method!r}")
        self.budget.spend(1)
        response = await self._send(
            method,
            GRAPH_BASE + path,
            units=1,
            content=None if body is None else json.dumps(body),
            retry_on=(429,),
            extra={"If-Match": if_match} if if_match else None,
        )
        if ids:
            self.id_family.observe(response.headers.get("Preference-Applied"))
        return graph_json(response) if response.content else {}

    async def send_once(self, path: str) -> httpx.Response:
        """One counted POST with no body, sent once whatever comes back: ``outlook_send``'s
        ``/send`` (review of #311, S1). Never sent again, not after a 429 and not after a
        5xx, and nothing here waits; the reply comes back unread for the caller to judge.
        A connection that fails raises its ``httpx`` error, as any request's does."""
        if not _SEND_URL.fullmatch(path):
            raise ValueError("IntentGraph.send_once sends only a draft's /send")
        assert self._client is not None, "IntentGraph is used inside `async with`"
        self.budget.spend(1)
        async with self.limiter.hold(1):
            return await self._client.post(GRAPH_BASE + path, headers=self._headers())

    async def delete(self, path: str, *, if_match: str | None = None) -> None:
        """One counted DELETE: undo's hard delete of an event, contact or To Do task the
        server created (contracts §6.2), or of an inbox rule tidy made (7b step 2,
        §12.12), and nothing else (a message is only ever moved to Deleted Items, the
        house rule). Sent once, and again only after a 429, as ``write`` is;
        ``if_match`` is the etag the item must still have (a rule has none)."""
        if not _DELETE_URL.fullmatch(path):
            raise ValueError(
                "IntentGraph.delete removes only an event, a contact, a task or an inbox rule"
            )
        self.budget.spend(1)
        await self._send(
            "DELETE",
            GRAPH_BASE + path,
            units=1,
            retry_on=(429,),
            extra={"If-Match": if_match} if if_match else None,
        )

    async def post(self, path: str, body: dict) -> dict:
        """One counted POST of a JSON body to ``path``, for the one call find makes
        that way: ``translateExchangeIds``, which reads and changes nothing."""
        self.budget.spend(1)
        response = await self._send("POST", GRAPH_BASE + path, units=1, content=json.dumps(body))
        return graph_json(response)

    async def get_many(
        self,
        requests: list[tuple[str, Mapping[str, Any] | None]],
        *,
        ids: bool = True,
        prefer: str | None = None,
    ) -> list[dict | GraphAPIError]:
        """Independent GETs of ``(path, params)``, in one unordered ``$batch`` when there
        are several: one request out instead of one each (step 7a, step 0: test 4 made
        3.7 times classic's Graph requests). Each result is the body ``get`` would
        return, or the ``GraphAPIError`` it would raise, for the caller to raise or
        handle as it did. Counted as ``get`` would count them: one each. ``prefer`` is
        another preference every read carries (a message body as HTML), combined with
        the id one."""
        if len(requests) == 1:
            path, params = requests[0]
            try:
                return [await self.get(path, params, ids=ids, prefer=prefer)]
            except GraphAPIError as error:
                return [error]
        replies = await self.batch([build_url(p, q) for p, q in requests], ids=ids, prefer=prefer)
        return [
            reply["body"]
            if isinstance(reply.get("status"), int)
            and 200 <= reply["status"] < 300
            and isinstance(reply.get("body"), dict)
            else sub_error(reply)
            for reply in replies
        ]

    async def batch(
        self, urls: list[str], *, ids: bool = True, prefer: str | None = None
    ) -> list[dict]:
        """GET each relative URL in unordered ``$batch`` envelopes of at most 20.

        Every sub-request is counted before the first envelope leaves, so a batch
        that would pass the budget sends nothing. Replies come back in input
        order as ``{status, headers, body}``; a failed sub-request is returned,
        not raised, and ``sub_error`` reads it. With ``ids``, a successful
        sub-response without ``Preference-Applied`` for immutable ids is read again
        alone (one more request, counted), and that reply stands in for it.
        ``prefer`` goes on every sub-request, combined with the id preference.
        """
        if not urls:
            return []
        self.budget.spend(len(urls))
        for url in urls:
            self._note(url)
        replies: list[dict] = []
        for first in range(0, len(urls), MAX_BATCH):
            chunk = urls[first : first + MAX_BATCH]
            requests = [
                {
                    "id": str(n),
                    "method": "GET",
                    "url": url,
                    "headers": {"Prefer": combine_prefer(prefer)},
                }
                for n, url in enumerate(chunk)
            ]

            async def post(reqs: list[dict], units: int = batch_units(ordered=False)) -> dict:
                response = await self._send(
                    "POST",
                    GRAPH_BASE + "/$batch",
                    units=units,
                    content=json.dumps({"requests": reqs}),
                )
                return graph_json(response)

            by_id = await retry_throttled_subrequests(
                post, requests, **({} if self.wait_when_throttled else {"max_retries": 0})
            )
            for n in range(len(chunk)):
                reply = by_id.get(str(n)) or {
                    "status": 0,
                    "headers": {},
                    "body": {"error": {"code": "NoResponse", "message": "no sub-response"}},
                }
                status = reply.get("status")
                if (
                    ids
                    and isinstance(status, int)
                    and 200 <= status < 300
                    and not _is_search(chunk[n])
                ):
                    applied = _header(reply.get("headers"), "Preference-Applied")
                    if immutable_applied(applied):
                        self.id_family.observe(applied)
                    else:
                        # P-A4 is unproven: a sub-response that doesn't say its ids are
                        # immutable is read again alone, whose reply says which family
                        # it is, as any lone read's does. Fail closed: a batch's
                        # silence never hands out regular ids (review of #296, M1).
                        body = await self._get_url(GRAPH_BASE + chunk[n], ids=True, prefer=prefer)
                        reply = {"status": 200, "headers": {}, "body": body}
                replies.append(reply)
        return replies

    async def batch_write(
        self,
        writes: list[dict],
        *,
        may_wait: Callable[[float], bool] | None = None,
        on_reply: Callable[[int, dict, bool], None] | None = None,
        on_resend: Callable[[list[int]], None] | None = None,
    ) -> list[dict]:
        """Send writes, each ``{method, url, body}``, in one unordered ``$batch`` of at most
        20: the act tools' moves and PATCHes (contracts §5.10 step 5).

        - **Only those two.** ``POST /me/messages/{id}/move`` and ``PATCH
          /me/messages/{id}``; anything else is refused before it leaves (review N2).
        - **Counted** per sub-request before the envelope leaves, held on all four
          limiter units, with the id preference, so a move returns the moved message in
          the process's family.
        - **Only a 429 is sent again**, envelope or sub-request: Graph ran nothing it
          throttled. A 503 or any other 5xx is returned as it came, never replayed: it
          may have run (#131, review S4). A wait happens only when ``may_wait(seconds)``
          allows it (the act deadline); otherwise the throttled writes come back as
          their 429 (review S3). Resends are not counted again, as kiota's aren't.
        - **Replies are reported as they arrive** (``on_reply(index, reply, final)``),
          before any wait, so a call cancelled while it waits has already recorded what
          ran. ``final`` is False for a 429 that will be sent again; ``on_resend`` hears
          which, just before.

        Returns every reply in input order. A sub-request Graph never answered is
        ``status: 0``. An envelope that fails outright raises ``GraphAPIError``.
        """
        if not writes:
            return []
        if len(writes) > MAX_BATCH:
            raise ValueError(f"at most {MAX_BATCH} writes per batch")
        for write in writes:
            method, url = write.get("method"), str(write.get("url"))
            allowed = _MOVE_URL if method == "POST" else _PATCH_URL if method == "PATCH" else None
            if allowed is None or not allowed.fullmatch(url):
                raise ValueError("batch_write sends only a message move or a message PATCH")
        self.budget.spend(len(writes))
        requests = [
            {
                "id": str(n),
                "method": write["method"],
                "url": write["url"],
                "body": write["body"],
                "headers": {"Prefer": combine_prefer(None), "Content-Type": "application/json"},
            }
            for n, write in enumerate(writes)
        ]
        replies: dict[int, dict] = {}

        def settle(n: int, reply: dict, final: bool = True) -> None:
            if final:
                replies[n] = reply
                status = reply.get("status")
                if isinstance(status, int) and 200 <= status < 300:
                    self.id_family.observe(_header(reply.get("headers"), "Preference-Applied"))
            if on_reply is not None:
                on_reply(n, reply, final)

        pending = requests
        for attempt in range(_WRITE_RETRIES + 1):
            last = attempt == _WRITE_RETRIES
            response = await self._post_once(json.dumps({"requests": pending}))
            if response.status_code == 429:
                throttled = [int(r["id"]) for r in pending]
                wait = parse_retry_after(dict(response.headers), _WRITE_BACKOFF * (2**attempt))
                retry = not last and (may_wait is None or may_wait(wait))
                for n in throttled:
                    settle(n, _throttled(response.status_code), final=not retry)
                if not retry:
                    break
                await _sleep(wait)
                if on_resend is not None:
                    on_resend(throttled)
                continue
            try:
                response.raise_for_status()
            except httpx.HTTPStatusError as exc:
                raise wrap_http_status_error(exc) from None
            subs = {str(s.get("id")): s for s in (graph_json(response).get("responses") or [])}
            again, wait = [], 0.0
            for request in pending:
                n = int(request["id"])
                sub = subs.get(request["id"]) or _NO_ANSWER
                if sub.get("status") == 429 and not last:
                    again.append(request)
                    wait = max(wait, parse_retry_after(sub.get("headers") or {}, 0.0))
                else:
                    settle(n, sub)
            if not again:
                break
            wait = wait or _WRITE_BACKOFF * (2**attempt)
            retry = may_wait is None or may_wait(wait)
            for request in again:
                settle(int(request["id"]), _throttled(429), final=not retry)
            if not retry:
                break
            await _sleep(wait)
            if on_resend is not None:
                on_resend([int(r["id"]) for r in again])
            pending = again
        return [replies.get(n, _NO_ANSWER) for n in range(len(writes))]

    async def _post_once(self, content: str) -> httpx.Response:
        """One ``$batch`` envelope, sent once: the write path never replays (see above)."""
        assert self._client is not None, "IntentGraph is used inside `async with`"
        headers = {**self._headers(), "Content-Type": "application/json"}
        async with self.limiter.hold(batch_units(ordered=False)):
            return await self._client.post(GRAPH_BASE + "/$batch", headers=headers, content=content)


# The write path's own retry rule: a 429 only, at most three times, within the caller's
# deadline. `_sleep` is a seam for tests.
_WRITE_RETRIES = 3
_WRITE_BACKOFF = 2.0
_sleep = asyncio.sleep
_MOVE_URL = re.compile(r"/me/messages/[^/?#]+/move")
_PATCH_URL = re.compile(r"/me/messages/[^/?#]+")
_DELETE_URL = re.compile(
    r"/me/(?:events|contacts)/[^/?#]+|/me/todo/lists/[^/?#]+/tasks/[^/?#]+"
    r"|/me/mailFolders/inbox/messageRules/[^/?#]+"
)
_SEND_URL = re.compile(r"/me/messages/[^/?#]+/send")
_NO_ANSWER = {
    "status": 0,
    "headers": {},
    "body": {"error": {"code": "NoResponse", "message": "no sub-response"}},
}


def _throttled(status: int) -> dict:
    return {
        "status": status,
        "headers": {},
        "body": {"error": {"code": "throttled", "message": "Graph asked to wait; not sent"}},
    }


class _Counted:
    """An SDK client, or any builder under it, whose requests spend and hold the limiter.

    The SDK's fluent builders end every request in an awaited method (``get`` here;
    the others for completeness), so wrapping attribute access and calls is enough
    to see each request before it goes out. What a request returns is not wrapped.
    """

    _REQUESTS = frozenset({"get", "post", "patch", "put", "delete"})

    def __init__(self, target: Any, budget: RequestBudget, limiter: WeightedLimiter) -> None:
        self._target = target
        self._budget = budget
        self._limiter = limiter

    def __getattr__(self, name: str) -> Any:
        attr = getattr(self._target, name)
        if name in self._REQUESTS and callable(attr):

            async def request(*args: Any, **kwargs: Any) -> Any:
                self._budget.spend(1)
                async with self._limiter.hold(1):
                    return await attr(*args, **kwargs)

            return request
        return _Counted(attr, self._budget, self._limiter)

    def __call__(self, *args: Any, **kwargs: Any) -> Any:
        return _Counted(self._target(*args, **kwargs), self._budget, self._limiter)


def counted(sdk_client: Any, budget: RequestBudget, limiter: WeightedLimiter | None = None) -> Any:
    """``sdk_client`` with every request counted against ``budget`` and held on ``limiter``
    (the process limiter unless given)."""
    return _Counted(sdk_client, budget, limiter or _budget.LIMITER)
