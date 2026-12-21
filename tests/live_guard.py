"""Guards for the tiers that reach a real mailbox: whose mailbox, and who may get mail.

The live tiers run against a pair of throwaway test accounts the project owns,
signed in only inside the container ``scripts/live-tests.sh`` starts. Nothing in
this repository names them: their addresses reach the run through the
environment, from a file kept outside the repository.

Three decisions, each pure (no network, no sign-in) so ``tests/test_live_guards.py``
can pin them offline; ``tests/conftest.py`` wires them in:

1. **May this test run at all?** (:func:`refusal`) Decided before any sign-in is
   touched. A live test needs the test accounts configured, or — for the read-only
   ``live`` tier only — the owner's explicit opt-in to run it against their own
   mailbox (``OUTLOOK_MCP_LIVE_OWN_MAILBOX=1``).
2. **Is the signed-in account one of them?** (:func:`account_refusal`) Decided from
   ``/me``, which must answer, and the saved sign-in record, which must agree with it.
   If ``/me`` fails, the test refuses: the record alone is never enough.
3. **May this request go out?** (:class:`ReadOnly`, :class:`NeverSends`,
   :class:`SendGuard`) While a live test runs, every HTTP request the process makes,
   through the SDK, a tool's own client or a raw ``httpx``/``requests`` call, passes
   through :func:`guarding` first. ``live`` and ``integration`` may only read.
   ``live_write`` may change the mailbox but not send: no ``sendMail`` or send,
   reply, forward or RSVP action, no invitation, no change to a meeting with
   attendees, no forwarding rule, automatic reply or calendar sharing.
   ``live_send`` may send, but each recipient must be the paired test account,
   checked on the request itself before it leaves, and each send is counted
   against the run's budget. A draft's send names no one, so its recipients (and
   Reply-To) are read first, from the draft (``draft_send_target``), and held to
   the same rule; so is the organizer of an invitation that is answered
   (``answer_target``), also when the answer asks to tell no one. Both writing
   tiers refuse an event write inside a ``$batch`` (``batched_event_write``): no
   look reaches inside one. Every tier refuses a ``$batch`` it cannot read for
   certain (``unreadable_batch``).
"""

from __future__ import annotations

import contextlib
import json
import re
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from urllib.parse import quote, unquote, urlsplit

import pytest

# ── Settings, from the environment ────────────────────────────────────────

ACCOUNT_ENV = "OUTLOOK_MCP_TEST_ACCOUNT"
PAIR_ENV = "OUTLOOK_MCP_TEST_PAIR"
PAIR_CONFIG_DIR_ENV = "OUTLOOK_MCP_TEST_PAIR_CONFIG_DIR"
PAIR_CAN_SEND_ENV = "OUTLOOK_MCP_TEST_PAIR_CAN_SEND"
OWN_MAILBOX_ENV = "OUTLOOK_MCP_LIVE_OWN_MAILBOX"
SEND_ENV = "OUTLOOK_MCP_LIVE_SEND"
SEND_BUDGET_ENV = "OUTLOOK_MCP_LIVE_SEND_BUDGET"

# The most real sends one run may make. New Outlook.com accounts have very low
# sending limits, and one that sends too much too soon is locked.
MAX_SEND_BUDGET = 10

# Every tier that reaches a real mailbox. tests/conftest.py's offline isolation
# leaves exactly these alone.
LIVE_MARKERS = ("integration", "live", "live_write", "live_send")

# What the owner's own-mailbox opt-in may run: the read-only query-shape tier.
OWN_MAILBOX_TIERS = frozenset({"live"})

# Subjects and names carry these, so anything a crash leaks is easy to find, and
# so the clean-up helpers can never touch an item a test did not create.
LIVE_WRITE_SUBJECT = "[outlook-mcp live-write guard] safe to delete"
LIVE_WRITE_NAME = "LiveWriteGuard-SafeToDelete"
LIVE_SEND_SUBJECT = "[outlook-mcp live-send guard] safe to delete"
MARKERS = (LIVE_WRITE_SUBJECT, LIVE_WRITE_NAME, LIVE_SEND_SUBJECT)
# An inbox rule or Focused Inbox override has no subject to mark (7b step 2): the live
# tests make theirs for this made-up sender, at a reserved domain no mail comes from,
# and a rule also carries tidy's own name. `live_mailbox` finds and removes exactly
# those (`is_test_rule`, `is_test_override`), never anything else.
LIVE_RULE_SENDER = "outlook-mcp-live-rule@example.com"


def _address(value: str | None) -> str | None:
    value = (value or "").strip().casefold()
    return value or None


def _on(environ: Mapping[str, str], name: str) -> bool:
    return environ.get(name, "").strip() == "1"


@dataclass(frozen=True)
class LiveSettings:
    """What the environment says about the run. Addresses are casefolded."""

    account: str | None = None
    pair: str | None = None
    own_mailbox: bool = False
    send: bool = False
    send_budget: int | None = None
    pair_config_dir: str | None = None
    pair_can_send: bool = False

    @property
    def test_accounts(self) -> frozenset[str]:
        return frozenset(a for a in (self.account, self.pair) if a)


def settings_from(environ: Mapping[str, str]) -> LiveSettings:
    budget_text = environ.get(SEND_BUDGET_ENV, "").strip()
    try:
        budget = int(budget_text) if budget_text else None
    except ValueError:
        budget = None
    if budget is not None and not 0 <= budget <= MAX_SEND_BUDGET:
        budget = None
    return LiveSettings(
        account=_address(environ.get(ACCOUNT_ENV)),
        pair=_address(environ.get(PAIR_ENV)),
        own_mailbox=_on(environ, OWN_MAILBOX_ENV),
        send=_on(environ, SEND_ENV),
        send_budget=budget,
        pair_config_dir=environ.get(PAIR_CONFIG_DIR_ENV, "").strip() or None,
        pair_can_send=_on(environ, PAIR_CAN_SEND_ENV),
    )


# ── 1 and 2: whose mailbox ────────────────────────────────────────────────

_HOW_TO_RUN = (
    "Live tiers run against the project's test accounts, inside the container "
    "`scripts/live-tests.sh <tier>` starts (RELEASING.md). To run the read-only `live` "
    f"tier against your own mailbox as a smoke check, set {OWN_MAILBOX_ENV}=1."
)


def live_tiers_of(item) -> frozenset[str]:
    """The live markers a test carries, however they were applied."""
    return frozenset(m for m in LIVE_MARKERS if item.get_closest_marker(m))


def own_mailbox_allows(tiers: frozenset[str], settings: LiveSettings) -> bool:
    return settings.own_mailbox and bool(tiers) and tiers <= OWN_MAILBOX_TIERS


def refusal(tiers: frozenset[str], settings: LiveSettings) -> str | None:
    """Why a test in these tiers may not run at all — before any sign-in is read.

    None when it may go on to the account check (or, under the own-mailbox opt-in,
    straight to the test).
    """
    if not tiers:
        return None
    if "live_send" in tiers and not (settings.account and settings.pair):
        return (
            f"Refusing to run: the send tier needs both test accounts named ({ACCOUNT_ENV} "
            f"and {PAIR_ENV}); it mails only between them. " + _HOW_TO_RUN
        )
    if settings.test_accounts:
        return None
    if own_mailbox_allows(tiers, settings):
        return None
    if settings.own_mailbox:
        return (
            f"Refusing to run: {OWN_MAILBOX_ENV}=1 covers only the read-only `live` tier, "
            f"and this test is in {sorted(tiers)}. " + _HOW_TO_RUN
        )
    return f"Refusing to run: no test account is named ({ACCOUNT_ENV}). " + _HOW_TO_RUN


def identity_of(me: Mapping | None, record_username: str | None) -> str | None:
    """The signed-in address, or None: when ``/me`` named no one, or the sources disagree.

    A personal account reports its address as ``userPrincipalName``; ``mail`` is
    often null. ``/me`` must name the account: it is what the token can reach, and
    a failed or empty answer (pass ``{}`` or None) means unknown, never "trust the
    record". The saved sign-in record, which names the account the token cache
    belongs to, must agree when present.
    """
    me = me if isinstance(me, Mapping) else {}
    from_me = {
        value
        for value in (_address(me.get("userPrincipalName")), _address(me.get("mail")))
        if value
    }
    if len(from_me) != 1:
        return None
    who = from_me.pop()
    record = _address(record_username)
    return who if record is None or record == who else None


def account_refusal(identity: str | None, tiers: frozenset[str], settings: LiveSettings) -> str:
    """Why the signed-in account may not run these tiers; "" when it may."""
    if not tiers or own_mailbox_allows(tiers, settings):
        return ""
    if identity is None:
        return (
            "Refusing to run: could not tell which account is signed in (/me did not "
            "answer with one, or it disagrees with the saved sign-in record)."
        )
    if "live_send" in tiers and identity != settings.account:
        return (
            f"Refusing to run: the send tier runs only as the main test account ({ACCOUNT_ENV}); "
            "the signed-in account is not it."
        )
    if identity in settings.test_accounts:
        return ""
    # The address is left out on purpose: this text lands in logs.
    return (
        f"Refusing to run: the signed-in account is not one of the test accounts "
        f"({ACCOUNT_ENV}, {PAIR_ENV}). " + _HOW_TO_RUN
    )


# ── 3: what may leave ─────────────────────────────────────────────────────


class Refused(pytest.fail.Exception):
    """A request the live guards stopped before it left.

    A pytest failure, which is a BaseException, so a tool's ``except Exception``
    cannot turn it into "the message may have been sent".
    """


class SendRefused(Refused):
    """The request would have sent mail it may not send."""


class WriteRefused(Refused):
    """A read-only tier tried to change something."""


@dataclass(frozen=True)
class Send:
    """A request that makes Exchange send mail.

    ``recipients`` is None when they cannot be read off the request itself (a reply
    goes to whoever wrote the original), so nothing can vouch for them.
    """

    what: str
    recipients: tuple[str, ...] | None


# Actions on a message or event whose POST sends mail to people the request does
# not name: the draft's recipients, the original's sender, the meeting's organizer
# or attendees.
_SENDING_ACTIONS = {
    "send": "send a draft",
    "reply": "reply",
    "replyall": "reply all",
    "forward": "forward",
    "cancel": "cancel a meeting",
    "accept": "accept an invitation",
    "decline": "decline an invitation",
    "tentativelyaccept": "tentatively accept an invitation",
}
_RESPONSES = {"accept", "decline", "tentativelyaccept"}
# A rule that forwards or redirects sends every matching message on, for good.
_FORWARDING_ACTIONS = ("forwardto", "redirectto", "forwardasattachmentto")

# Token requests go here, as POSTs; they are not Graph and are never mail.
SIGN_IN_HOSTS = frozenset(
    {"login.microsoftonline.com", "login.live.com", "login.windows.net", "login.microsoft.com"}
)
_READS = frozenset({"GET", "HEAD"})

# Graph accepts an action by its qualified name (`microsoft.graph.sendMail`) and a
# key in parentheses (`events('id')`); both are read as the plain form.
_QUALIFIER = "microsoft.graph."
_KEYED = re.compile(r"^([^()]+)\((.*)\)$")


def _folded(value):
    """``value`` with every object key casefolded, all the way down."""
    if isinstance(value, Mapping):
        return {str(k).casefold(): _folded(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_folded(v) for v in value]
    return value


def _segment(raw: str) -> list[str]:
    part = unquote(raw)
    keyed = _KEYED.match(part)
    if keyed:
        name, key = keyed.group(1), keyed.group(2)
        if len(key) >= 2 and key[0] == key[-1] == "'":
            key = key[1:-1]
        found = [name] + ([key] if key else [])
    else:
        found = [part]
    return [p[len(_QUALIFIER) :] if p.lower().startswith(_QUALIFIER) else p for p in found]


def _segments(url: str) -> list[str]:
    parts = [p for raw in urlsplit(url).path.split("/") if raw for p in _segment(raw)]
    if parts and parts[0].lower() in ("v1.0", "beta"):
        parts = parts[1:]
    return parts


def _host(url: str) -> str:
    return (urlsplit(url).hostname or "").lower()


def _reads_only(url: str, parts: list[str]) -> bool:
    """A POST that reads and changes nothing: ``/me/translateExchangeIds`` on Graph.

    It turns ids from one format into another. ``outlook_find`` needs it because a
    ``$search`` hands back regular ids while lists hand back immutable ones (live
    round 1, 2026-11-26). Only that path, on Graph, through ``/me``.
    """
    return _host(url) == "graph.microsoft.com" and [p.lower() for p in parts] == [
        "me",
        "translateexchangeids",
    ]


def _addresses(entries) -> tuple[str, ...]:
    found = []
    for entry in entries or []:
        email = entry.get("emailaddress") if isinstance(entry, Mapping) else None
        address = email.get("address") if isinstance(email, Mapping) else None
        found.append(_address(address if isinstance(address, str) else None) or "")
    return tuple(found)


def _event_id(parts: list[str]) -> str | None:
    """The id after the last ``events`` segment, if the path names one event."""
    for i in range(len(parts) - 1, -1, -1):
        if parts[i].lower() == "events":
            return parts[i + 1] if i + 1 < len(parts) else None
    return None


def wants_body(method: str, url: str) -> bool:
    """Whether :func:`classify` needs this request's body to decide."""
    if method.upper() not in ("POST", "PATCH", "PUT"):
        return False
    names = [p.lower() for p in _segments(url)]
    return bool(names) and (
        names[-1] in ("sendmail", "$batch", "events", "mailboxsettings")
        or "events" in names
        or "messagerules" in names
        or names[-1] in _RESPONSES
    )


def classify(
    method: str,
    url: str,
    body: Mapping | None,
    meetings: Mapping[str, tuple[str, ...]] | None = None,
    drafts: Mapping[str, tuple[str, ...]] | None = None,
) -> Send | None:
    """The mail this request makes Exchange send, or None when it sends none.

    ``meetings`` are meetings that have attendees, by id: ones this run created,
    or ones the guard looked up before letting a change through. Changing or
    deleting one sends them an update or a cancellation. ``drafts`` are the
    recipients and Reply-To of drafts the guard read just before this request
    sends one (``draft_send_target``), or the organizer of an invitation it answers
    (``answer_target``); either is otherwise to recipients the request does not name.
    """
    method = method.upper()
    meetings = meetings or {}
    drafts = drafts or {}
    parts = _segments(url)
    if not parts:
        return None
    names = [p.lower() for p in parts]
    last = names[-1]
    # Graph reads property names without regard to case, and the SDK writes some
    # capitalised ({"Message": ..., "SaveToSentItems": ...}): compare them folded.
    body = _folded(body) if isinstance(body, Mapping) else {}

    if method == "POST" and last == "$batch":
        found = [
            classify(
                r.get("method", ""),
                "/" + str(r.get("url", "")).lstrip("/"),
                r.get("body"),
                meetings,
            )
            for r in body.get("requests") or []
            if isinstance(r, Mapping)
        ]
        found = [s for s in found if s]
        if not found:
            return None
        if any(s.recipients is None for s in found):
            return Send("; ".join(s.what for s in found), None)
        return Send("; ".join(s.what for s in found), tuple(a for s in found for a in s.recipients))

    if method == "POST" and last == "sendmail":
        message = body.get("message") if isinstance(body.get("message"), Mapping) else {}
        recipients = sum(
            (_addresses(message.get(k)) for k in ("torecipients", "ccrecipients", "bccrecipients")),
            (),
        )
        # Not recipients, but a reply to the message goes there: held to the same rule.
        recipients += _addresses(message.get("replyto"))
        return Send("sendMail", recipients)

    if method in ("POST", "PATCH", "PUT") and "messagerules" in names:
        actions = body.get("actions") if isinstance(body.get("actions"), Mapping) else {}
        if any(actions.get(k) for k in _FORWARDING_ACTIONS):
            return Send("a rule that forwards or redirects mail", None)
    if method in ("PATCH", "PUT", "POST") and last == "mailboxsettings":
        if "automaticrepliessetting" in body:
            return Send("automatic replies", None)
    if method in ("POST", "PATCH") and "calendarpermissions" in names:
        return Send("a calendar sharing invitation", None)

    event_id = _event_id(parts)
    if method == "POST" and last in _SENDING_ACTIONS:
        if last in _RESPONSES and body.get("sendresponse") is False:
            return None  # answered without telling the organizer
        draft = draft_send_target(method, url)
        if draft is not None and draft in drafts:
            return Send(_SENDING_ACTIONS[last], drafts[draft])
        answered = answer_target(method, url)
        if answered is not None and answered in drafts:
            return Send(_SENDING_ACTIONS[last], drafts[answered])
        if last == "cancel" and event_id in meetings:
            return Send(_SENDING_ACTIONS[last], meetings[event_id])
        return Send(_SENDING_ACTIONS[last], None)

    if method == "POST" and last == "events":
        attendees = _addresses(body.get("attendees"))
        return Send("an invitation", attendees) if attendees else None

    if event_id is None:
        return None
    if method == "PATCH":
        attendees = _addresses(body.get("attendees"))
        if attendees or event_id in meetings:
            return Send("a meeting update", attendees + meetings.get(event_id, ()))
        return None
    if method == "DELETE" and parts[-1] == event_id and event_id in meetings:
        return Send("a meeting cancellation", meetings[event_id])
    return None


def draft_send_target(method: str, url: str) -> str | None:
    """The draft a request sends: the id in a POST to ``…/messages/{id}/send``, else
    None. Only that shape: a send inside a ``$batch`` names no one and is refused."""
    parts = _segments(url)
    if method.upper() != "POST" or len(parts) < 3:
        return None
    if parts[-1].lower() != "send" or parts[-3].lower() != "messages":
        return None
    return parts[-2]


def _is_an_answer(url: str) -> bool:
    return (_segments(url) or [""])[-1].lower() in _RESPONSES


def answer_target(method: str, url: str) -> str | None:
    """The invitation a request answers: the id in a POST to ``…/events/{id}/accept``,
    ``/decline`` or ``/tentativelyAccept``, else None. Its response goes to the event's
    organizer, whom the request does not name (7b-2 step 3b)."""
    parts = _segments(url)
    if method.upper() != "POST" or len(parts) < 3:
        return None
    if not _is_an_answer(url) or parts[-3].lower() != "events":
        return None
    return parts[-2]


# What a draft's send would mail: its recipients, and Reply-To, where answers go.
_DRAFT_PEOPLE = ("toRecipients", "ccRecipients", "bccRecipients", "replyTo")

# The Graph SDK writes `/me` as this placeholder and puts `/me` back only inside its own
# middleware (kiota's UrlReplaceHandler, with msgraph's pair). A request the guard builds
# carries no kiota options, so msgraph_core's AsyncGraphTransport sends it straight out,
# placeholder and all, and Graph knows no such user (live 7b step 1, P-S2). So the
# guard's own looks name the path as Graph receives it. Only where the SDK puts it, the
# first segment after the version: anywhere else the look keeps it and Graph refuses
# the look, which refuses the request. A client without the SDK's middleware that sends
# the placeholder itself has its draft look read from /me and is counted, then fails at
# Graph: one unit of the budget for a send that cannot happen (review of 2f665e4, N1, N2).
# However many slashes come before it: the client the live tiers build (`GraphClient`,
# either way the immutable-id switch is set) has a base URL ending in a slash, and the
# SDK's template adds one, so the guard sees `/v1.0//users/me-token-to-replace/…`
# (live P-S2 run 2, 12-11: every look kept the placeholder and both sends were refused).
# Graph itself accepts the double slash: the SDK sends every request that way, its own
# sends included, and live 12-11's drafts and sends were answered as usual.
_SDK_ME = re.compile(r"^(/(?:v1\.0|beta))/+users/me-token-to-replace/")


def _as_graph_gets_it(url: str) -> str:
    """``url`` with the SDK's placeholder for ``/me`` put back, as its middleware does."""
    split = urlsplit(url)
    return split._replace(path=_SDK_ME.sub(r"\1/me/", split.path, count=1)).geturl()


def draft_recipients_url(url: str) -> str:
    """Where to read whom ``url`` mails: the draft it sends, for its recipients, or the
    invitation it answers, for its organizer."""
    split = urlsplit(_as_graph_gets_it(url))
    raw = [r for r in split.path.split("/") if r]
    wanted = "organizer" if answer_target("POST", url) else ",".join(_DRAFT_PEOPLE)
    return f"{split.scheme}://{split.netloc}/{'/'.join(raw[:-1])}?$select={wanted}"


def _people_found(url: str, target: str, status: int, content) -> dict[str, tuple[str, ...]]:
    """What the look at ``draft_recipients_url(url)`` says, as ``drafts`` for classify."""
    if answer_target("POST", url) is None:
        return _draft_people_found(target, status, content)
    found = _folded(_json(content)) if status == 200 else None
    organizer = found.get("organizer") if isinstance(found, Mapping) else None
    (address,) = _addresses([organizer])
    if not address:
        raise SendRefused(
            f"Refused before it left: could not read the organizer of the invitation it would "
            f"answer (HTTP {status}), so nobody can vouch for who would get the response."
        )
    return {target: (address,)}


def _draft_people_found(draft_id: str, status: int, content) -> dict[str, tuple[str, ...]]:
    """What a read of the draft says, as ``drafts`` for classify: every address it would
    mail. A failed read refuses: nobody can vouch for who would get it.

    So does a 200 without all four lists. ``$select`` of the four answers with each, an
    empty one as ``[]`` (live P-S2 run 2, 12-11, read all four keys), so a missing or null
    one is a read that went wrong, not "no one there" (review of e4a754f, r6, obs. 2).
    Graph answers this GET 200; any other status refuses (review of 5cb439b, N5)."""
    if status != 200:
        raise SendRefused(
            f"Refused before it left: could not read the recipients of the draft it would "
            f"send (HTTP {status}), so they cannot be checked."
        )
    found = _folded(_json(content))
    found = found if isinstance(found, Mapping) else {}
    missing = [key for key in _DRAFT_PEOPLE if not isinstance(found.get(key.casefold()), list)]
    if missing:
        raise SendRefused(
            f"Refused before it left: could not read the recipients of the draft it would "
            f"send (HTTP {status} without {', '.join(missing)}), so they cannot be checked."
        )
    people = sum((_addresses(found[key.casefold()]) for key in _DRAFT_PEOPLE), ())
    return {draft_id: people}


def event_write_target(method: str, url: str) -> str | None:
    """The event a request changes or removes (a PATCH, DELETE or cancel of the
    event itself, not of its attachments), else None."""
    parts = _segments(url)
    event_id = _event_id(parts)
    if event_id is None:
        return None
    method = method.upper()
    if method in ("PATCH", "DELETE") and parts[-1] == event_id:
        return event_id
    if method == "POST" and parts[-1].lower() == "cancel":
        return event_id
    return None


# Path segments a write to an event goes through.
_EVENT_SEGMENTS = frozenset({"events", "calendarview"})

_BATCHED_EVENT_WRITE = (
    "Refused before it left: this request changes an event inside a $batch, where the guard "
    "cannot read the event's attendees first, and a change to a meeting would mail them. "
    "Send event changes one at a time."
)


_UNREADABLE_BATCH = (
    "Refused before it left: could not read this $batch for certain (its body, a key "
    "written twice, or a sub-request's method or URL), so what it would do cannot be checked."
)

# Headers that would make a sub-request do another method than the one it names.
_METHOD_OVERRIDES = frozenset({"x-http-method", "x-http-method-override", "x-method-override"})


def _is_batch(method: str, url: str) -> bool:
    parts = _segments(url)
    return method.upper() == "POST" and bool(parts) and parts[-1].lower() == "$batch"


def _sub_request_names(url: str) -> set[str] | None:
    """The segment names of a batched sub-request's path: decoded once, then split on
    ``/`` and ``\\``. None when anything in it is still encoded after that one decoding,
    which Graph might decode again (review of 5cb439b, N1: `%2F` hid `events`)."""
    path = unquote(urlsplit("/" + url.lstrip("/")).path)
    if "%" in path:
        return None
    return {name.lower() for raw in re.split(r"[/\\]", path) if raw for name in _segment(raw)}


def unreadable_batch(method: str, url: str, body: Mapping | None) -> bool:
    """Whether this is a ``$batch`` the guard cannot read for certain, and so refuses:
    a body that is not one JSON object (``guarding`` reads it strictly, so a key written
    twice counts), no non-empty ``requests`` list of objects, a sub-request without a
    string method and URL or with a method override, or a write whose path hides its
    segments. Every guard that looks inside a batch refuses one (review of 5cb439b, S1).
    ``tools/batch.py`` and the intent transport send ``json.dumps`` of a dict, ids
    quoted once, which reads cleanly."""
    if not _is_batch(method, url):
        return False
    requests = (_folded(body) or {}).get("requests") if isinstance(body, Mapping) else None
    if not isinstance(requests, list) or not requests:
        return True
    for sub in requests:
        if not isinstance(sub, Mapping):
            return True
        sub_method, sub_url, headers = sub.get("method"), sub.get("url"), sub.get("headers")
        if not isinstance(sub_method, str) or not isinstance(sub_url, str):
            return True
        if headers is not None and not isinstance(headers, Mapping):
            return True
        if _METHOD_OVERRIDES & set(headers or {}):
            return True
        if sub_method.upper() not in _READS and _sub_request_names(sub_url) is None:
            return True
    return False


def batched_event_write(method: str, url: str, body: Mapping | None) -> bool:
    """Whether this is a ``$batch`` with a sub-request that writes to an event: anything
    but a read under ``events`` or ``calendarView``, creating one included.

    No look reaches inside a batch, so the attendees of an event changed there are never
    read (review of e4a754f, r6, observation 1). Nothing batches an event write, so the
    writing tiers refuse one outright, even on an event the run created."""
    if not _is_batch(method, url):
        return False
    requests = (_folded(body) or {}).get("requests") if isinstance(body, Mapping) else None
    for sub in requests if isinstance(requests, list) else []:
        if not isinstance(sub, Mapping) or str(sub.get("method", "")).upper() in _READS:
            continue
        names = _sub_request_names(str(sub.get("url", "")))
        if names is None or names & _EVENT_SEGMENTS:
            return True
    return False


def attendees_url(url: str, event_id: str) -> str:
    """Where to read the attendees of the event ``url`` changes."""
    split = urlsplit(_as_graph_gets_it(url))
    raw = [r for r in split.path.split("/") if r]
    for i in range(len(raw) - 1, -1, -1):
        name = unquote(raw[i]).split("(", 1)[0].lower()
        if name.removeprefix(_QUALIFIER) == "events":
            path = "/".join(raw[:i] + ["events", quote(event_id, safe="")])
            break
    else:  # pragma: no cover - event_write_target found an events segment
        path = "/".join(raw)
    return f"{split.scheme}://{split.netloc}/{path}?$select=attendees"


class ReadOnly:
    """``live`` and ``integration``, the own-mailbox smoke check included: reads only.

    Anything but a GET (or a ``$batch`` of GETs) to anything but the sign-in
    service is refused before it leaves.
    """

    def __init__(self, tier: str = "this tier") -> None:
        self.tier = tier

    def lookup(self, method: str, url: str) -> str | None:
        return None

    def draft_lookup(self, method: str, url: str) -> str | None:
        return None  # nothing but a read leaves this tier

    def before(
        self, method: str, url: str, body: Mapping | None, existing=None, drafts=None
    ) -> None:
        method = method.upper()
        if method in _READS or _host(url) in SIGN_IN_HOSTS:
            return
        parts = _segments(url)
        if method == "POST" and _reads_only(url, parts):
            return
        if _is_batch(method, url) and not unreadable_batch(method, url, body):
            requests = _folded(body)["requests"]
            if all(r["method"].upper() in _READS for r in requests):
                return
        raise WriteRefused(
            f"Refused before it left: {self.tier} is read-only, and this is a {method}. "
            "A test that changes the mailbox belongs in live_write."
        )

    def created(self, event_id: str, attendees: tuple[str, ...]) -> None:
        """Nothing is created in a read-only tier."""


class NeverSends:
    """``live_write``: it may change the mailbox, but no request may send mail, and none
    may answer an invitation, even without telling its organizer.

    An event it did not create this run may be someone's meeting, where a change
    or delete would mail the attendees: before one goes, :func:`guarding` reads
    the event's attendees, and the change is refused if it has any. Inside a
    ``$batch`` they cannot be read, so an event write there is refused outright.
    """

    meetings: Mapping[str, tuple[str, ...]] = {}

    def __init__(self, tier: str = "this tier") -> None:
        self.tier = tier
        self.known: set[str] = set()  # attendee-free events this run created

    def lookup(self, method: str, url: str) -> str | None:
        target = event_write_target(method, url)
        return target if target is not None and target not in self.known else None

    def draft_lookup(self, method: str, url: str) -> str | None:
        return None  # a draft's send is refused whoever it is to

    def before(
        self, method: str, url: str, body: Mapping | None, existing=None, drafts=None
    ) -> None:
        if _host(url) in SIGN_IN_HOSTS:
            return
        if unreadable_batch(method, url, body):
            raise SendRefused(_UNREADABLE_BATCH)
        if batched_event_write(method, url, body):
            raise SendRefused(_BATCHED_EVENT_WRITE)
        if method.upper() == "POST" and _is_an_answer(url):
            # Untold too: the organizer isn't read here, so it can't be held to the pair.
            raise SendRefused(
                f"Refused before it left: {self.tier} may not answer an invitation, told or "
                "not. That belongs in the live_send tier."
            )
        sent = classify(method, url, body, existing)
        if sent:
            raise SendRefused(
                f"Refused before it left: {self.tier} may not send mail, and this request "
                f"would ({sent.what}). Sending tests belong in the live_send tier."
            )

    def created(self, event_id: str, attendees: tuple[str, ...]) -> None:
        self.known.add(event_id)


@dataclass
class SendGuard:
    """The ``live_send`` tier's rule: mail goes only to the pair, and is counted.

    A test reserves the sends it will make before making any (:meth:`reserve`), so
    a test that cannot finish — an invitation it could not then cancel — never
    starts. Every send draws on the reservation, after each recipient is checked.
    An event write inside a ``$batch`` is refused outright, as in ``live_write``.
    """

    pair: str
    budget: int
    used: int = 0
    reserved: int = 0
    meetings: dict[str, tuple[str, ...]] = field(default_factory=dict)
    known: set[str] = field(default_factory=set)
    log: list[str] = field(default_factory=list)

    def __post_init__(self) -> None:
        pair = _address(self.pair)
        if not pair or "@" not in pair:
            raise ValueError("SendGuard needs the pair account's address")
        if not 0 <= self.budget <= MAX_SEND_BUDGET:
            raise ValueError(f"the send budget must be 0 to {MAX_SEND_BUDGET}")
        self.pair = pair

    def reserve(self, sends: int) -> str:
        """Hold ``sends`` for the calling test; the reason it cannot, else ""."""
        if self.reserved:
            return "a send reservation is already open; release it first"
        left = self.budget - self.used
        if sends > left:
            return (
                f"Skipped to stay within this run's send budget: the test needs {sends} "
                f"send(s), {left} of {self.budget} left (scripts/live-tests.sh --sends N)."
            )
        self.reserved = sends
        return ""

    def release(self) -> None:
        self.reserved = 0

    def authorize(self, what: str, recipients: Iterable[str] | None, *, to: str | None = None):
        """Check every recipient, then count one send — or refuse before it goes."""
        self._only_the_pair(what, recipients, _address(to) or self.pair)
        if self.reserved <= 0:
            raise SendRefused(
                f"Refused before it left: {what} is a send the test did not reserve "
                f"({self.used} of {self.budget} used this run)."
            )
        self.reserved -= 1
        self.used += 1
        self.log.append(what)

    @staticmethod
    def _only_the_pair(what: str, recipients: Iterable[str] | None, allowed: str) -> None:
        if recipients is None:
            raise SendRefused(
                f"Refused before it left: {what} sends to recipients the request does not "
                "name, so they cannot be checked."
            )
        recipients = tuple(_address(r) or "" for r in recipients)
        if not recipients:
            raise SendRefused(f"Refused before it left: {what} names no recipient.")
        strangers = [r for r in recipients if not r or r != allowed]
        if strangers:
            raise SendRefused(
                f"Refused before it left: {what} is addressed to {len(strangers)} "
                "recipient(s) other than the paired test account."
            )

    def lookup(self, method: str, url: str) -> str | None:
        return None  # an event it did not create is refused outright

    def draft_lookup(self, method: str, url: str) -> str | None:
        """A draft's send, or an answer to an invitation: its recipients, or the
        organizer, are read first and held to the pair rule."""
        return draft_send_target(method, url) or answer_target(method, url)

    def before(
        self, method: str, url: str, body: Mapping | None, existing=None, drafts=None
    ) -> None:
        if _host(url) in SIGN_IN_HOSTS:
            return
        if unreadable_batch(method, url, body):
            raise SendRefused(_UNREADABLE_BATCH)
        if batched_event_write(method, url, body):
            raise SendRefused(_BATCHED_EVENT_WRITE)
        sent = classify(method, url, body, self.meetings, drafts)
        if sent is None:
            if method.upper() == "POST" and _is_an_answer(url):
                # Asked to tell no one, so it isn't counted. Whether Graph then tells no one
                # is what the tests are there to show: only the pair may find out.
                organizer = (drafts or {}).get(answer_target(method, url) or "")
                self._only_the_pair("an answer that tells no one", organizer, self.pair)
            target = event_write_target(method, url)
            if target is not None and target not in self.meetings and target not in self.known:
                raise SendRefused(
                    "Refused before it left: the send tier changes or deletes only events it "
                    "created this run, and this is not one of them: it could be someone's "
                    "meeting, and the change would mail its attendees."
                )
            return
        self.authorize(sent.what, sent.recipients)
        invited = event_write_target(method, url) if method.upper() == "PATCH" else None
        if invited is not None and sent.recipients:
            # Someone is on it from now on, so removing it is a send too.
            self.meetings[invited] = tuple(dict.fromkeys(sent.recipients))

    def created(self, event_id: str, attendees: tuple[str, ...]) -> None:
        if attendees:
            self.meetings[event_id] = attendees
        else:
            self.known.add(event_id)

    def own_day(self, day: Mapping) -> str:
        """Let the test change one day of a series it created, given the day as Graph
        returned it: Graph makes the days, so no reply to a create names them. Only a day
        nobody is on, of a series this run created. Returns its id."""
        day_id, series = day.get("id"), day.get("seriesMasterId")
        ours = isinstance(series, str) and (series in self.known or series in self.meetings)
        if not (isinstance(day_id, str) and day_id and ours and day.get("attendees") == []):
            raise SendRefused(
                "Not a day this test may change: it must name a series this run created, "
                "and list nobody."
            )
        self.known.add(day_id)
        return day_id


# ── Holding every request to the guard ────────────────────────────────────


class _RepeatedKeyError(ValueError):
    """A JSON object that names one key twice, in any case."""


def _no_repeated_keys(pairs: list[tuple[str, object]]) -> dict:
    seen: set[str] = set()
    for key, _ in pairs:
        if key.casefold() in seen:
            raise _RepeatedKeyError(key)
        seen.add(key.casefold())
    return dict(pairs)


def _json(content, *, strict: bool = False) -> Mapping | None:
    """``content`` read as a JSON object; a marker when it is not one. ``strict`` also
    makes a key written twice unreadable: Python keeps the last copy, and another parser
    may keep the first (review of 5cb439b, S1)."""
    if not content:
        return None
    try:
        value = json.loads(content, object_pairs_hook=_no_repeated_keys if strict else None)
    except (ValueError, UnicodeDecodeError):
        return {"<unreadable body>": True}
    return value if isinstance(value, Mapping) else {"<not an object>": True}


def _request_body(method: str, url: str, content) -> Mapping | None:
    """What ``before`` judges a request by: its body, when :func:`wants_body`. A
    ``$batch``'s is read strictly, so a key written twice refuses the batch."""
    return _json(content, strict=_is_batch(method, url))


# Graph's word that the item does not exist. Any other 404 (`ErrorInvalidUser` for a
# user it has no such name for, `ResourceNotFound` for a path it has no route for, a body
# it did not write) says the look itself was wrong, which the guard cannot tell from a
# meeting (review of 2f665e4, S1).
_GONE = "ErrorItemNotFound"


def _error_code(content) -> str | None:
    error = (_json(content) or {}).get("error")
    code = error.get("code") if isinstance(error, Mapping) else None
    return code if isinstance(code, str) else None


def _attendees_found(event_id: str, status: int, content) -> dict[str, tuple[str, ...]] | None:
    """What a look at the event's attendees says, as ``meetings`` for classify; None when
    Graph says the event is gone, so there is no one to tell.

    Anything else that is not a read of the attendees list refuses: another 404, any
    other failure, and a 200 without the list (``$select=attendees`` always answers with
    it; a 204 or a minimal return is not "no attendees", review of 2f665e4, S2). Graph
    answers this GET 200, so another 2xx refuses too (review of 5cb439b, N5)."""
    if status == 404 and _error_code(content) == _GONE:
        return None
    found = _folded(_json(content)) if status == 200 else None
    attendees = found.get("attendees") if isinstance(found, Mapping) else None
    if not isinstance(attendees, list):
        raise SendRefused(
            f"Refused before it left: could not read the attendees of the event it would "
            f"change (HTTP {status}), so it cannot tell whether the change would mail them."
        )
    attendees = _addresses(attendees)
    return {event_id: attendees} if attendees else {}


def _not_gone_after_all(looked_gone: bool, status: int) -> None:
    """The tripwire behind a look that said the event was gone: a change that then
    succeeds shows the look read something other than what the change acted on, and the
    change may have mailed the event's attendees. That cannot be called back; it is made
    loud the first time, instead of passing unseen (review of 2f665e4, S1)."""
    if looked_gone and 200 <= status < 300:
        raise SendRefused(
            "Stopped after it left: the guard's look said the event did not exist, and the "
            f"change succeeded (HTTP {status}), so the look read something else and the "
            "change may have mailed the event's attendees. Fix the look before the next run."
        )


def _created_event(method: str, url: str, body: Mapping | None, status: int):
    """The attendees of an event this request created, or None if it created none."""
    parts = _segments(url)
    if method.upper() != "POST" or not parts or parts[-1].lower() != "events":
        return None
    if not 200 <= status < 300:
        return None
    return _addresses((_folded(body) or {}).get("attendees") if isinstance(body, Mapping) else None)


def _remember(guard, content, attendees) -> None:
    created = _json(content)
    if isinstance(created, Mapping) and isinstance(created.get("id"), str):
        guard.created(created["id"], attendees)


def _drafts_for(drafts: dict) -> dict:
    """``before``'s ``drafts`` keyword, only when a draft was read: a guard that never
    looks a draft up (one that refuses any send) keeps its four-argument ``before``."""
    return {"drafts": drafts} if drafts else {}


def _look_headers(headers) -> dict[str, str]:
    """What the guard's own look takes from the request it holds: the token, and the id
    preference, so an immutable id in the path is read as the request names it. Whether
    Graph reads one without the preference is unproven (``live_mailbox.Contacts.read``).

    Only the ``IdType`` part of ``Prefer``: another preference, ``return=minimal`` say,
    could turn the look into a 2xx with nothing in it (review of 2f665e4, S2). Split as
    ``outlook_mcp.intents.ids`` splits it; this module imports nothing from the package."""
    if headers is None:
        return {}
    taken = {"Authorization": token} if (token := headers.get("Authorization")) else {}
    parts = [p.strip() for p in (headers.get("Prefer") or "").split(",")]
    id_form = [p for p in parts if p.partition("=")[0].strip().lower() == "idtype"]
    if id_form:
        taken["Prefer"] = ", ".join(id_form)
    return taken


@contextlib.contextmanager
def guarding(guard):
    """Hold every HTTP request this process makes to ``guard`` before it leaves.

    Patches the send methods of ``httpx.AsyncClient``, ``httpx.Client`` and
    ``requests.Session``, so it covers the SDK's client, the clients the tools
    open themselves (``$batch``, delta, MIME, upload sessions) and any raw call a
    test makes. A child process is not covered: ``tests/live_mailbox.py``, the
    only one the tiers start, keeps its own rules. A created event is remembered,
    so a later change or delete of it is judged for what it sends. A change the
    attendees look let go because Graph said the event was gone, and that then
    succeeds, fails loudly after it left (:func:`_not_gone_after_all`).
    """
    import httpx

    patch = pytest.MonkeyPatch()
    async_send = httpx.AsyncClient.send
    sync_send = httpx.Client.send

    async def guarded_async(client, request, *args, **kwargs):
        method, url = request.method, str(request.url)
        body = (
            _request_body(method, url, await request.aread()) if wants_body(method, url) else None
        )
        existing = {}
        target = guard.lookup(method, url)
        if target is not None:
            look = client.build_request(
                "GET", attendees_url(url, target), headers=_look_headers(request.headers)
            )
            found = await async_send(client, look)
            existing = _attendees_found(target, found.status_code, found.content)
        drafts = {}
        draft = guard.draft_lookup(method, url)
        if draft is not None:
            look = client.build_request(
                "GET", draft_recipients_url(url), headers=_look_headers(request.headers)
            )
            found = await async_send(client, look)
            drafts = _people_found(url, draft, found.status_code, found.content)
        guard.before(method, url, body, existing or {}, **_drafts_for(drafts))
        response = await async_send(client, request, *args, **kwargs)
        _not_gone_after_all(existing is None, response.status_code)
        attendees = _created_event(method, url, body, response.status_code)
        if attendees is not None:
            _remember(guard, await response.aread(), attendees)
        return response

    def guarded_sync(client, request, *args, **kwargs):
        method, url = request.method, str(request.url)
        body = _request_body(method, url, request.read()) if wants_body(method, url) else None
        existing = {}
        target = guard.lookup(method, url)
        if target is not None:
            look = client.build_request(
                "GET", attendees_url(url, target), headers=_look_headers(request.headers)
            )
            found = sync_send(client, look)
            existing = _attendees_found(target, found.status_code, found.content)
        drafts = {}
        draft = guard.draft_lookup(method, url)
        if draft is not None:
            look = client.build_request(
                "GET", draft_recipients_url(url), headers=_look_headers(request.headers)
            )
            found = sync_send(client, look)
            drafts = _people_found(url, draft, found.status_code, found.content)
        guard.before(method, url, body, existing or {}, **_drafts_for(drafts))
        response = sync_send(client, request, *args, **kwargs)
        _not_gone_after_all(existing is None, response.status_code)
        attendees = _created_event(method, url, body, response.status_code)
        if attendees is not None:
            _remember(guard, response.read(), attendees)
        return response

    patch.setattr(httpx.AsyncClient, "send", guarded_async)
    patch.setattr(httpx.Client, "send", guarded_sync)

    try:
        import requests
    except ImportError:  # pragma: no cover - msal depends on it
        requests = None
    if requests is not None:
        session_send = requests.Session.send

        def guarded_requests(session, request, **kwargs):
            method, url = (request.method or "GET"), request.url
            body = _request_body(method, url, request.body) if wants_body(method, url) else None
            existing = {}
            target = guard.lookup(method, url)
            if target is not None:
                look = requests.Request(
                    "GET", attendees_url(url, target), headers=_look_headers(request.headers)
                ).prepare()
                found = session_send(session, look, timeout=30)
                existing = _attendees_found(target, found.status_code, found.content)
            drafts = {}
            draft = guard.draft_lookup(method, url)
            if draft is not None:
                look = requests.Request(
                    "GET", draft_recipients_url(url), headers=_look_headers(request.headers)
                ).prepare()
                found = session_send(session, look, timeout=30)
                drafts = _people_found(url, draft, found.status_code, found.content)
            guard.before(method, url, body, existing or {}, **_drafts_for(drafts))
            response = session_send(session, request, **kwargs)
            _not_gone_after_all(existing is None, response.status_code)
            attendees = _created_event(method, url, body, response.status_code)
            if attendees is not None:
                _remember(guard, response.content, attendees)
            return response

        patch.setattr(requests.Session, "send", guarded_requests)
    try:
        yield guard
    finally:
        patch.undo()
