"""The live tiers' guards, tested offline with stand-in accounts and fakes.

``tests/live_guard.py`` decides whose mailbox a live test may touch and who may
get mail from it. Those decisions only run for real inside the live tiers, which
CI never selects, so a guard that quietly stopped refusing would not fail anything
until it was needed. They are pinned here instead, with nothing live involved:
the addresses below are made up (example.com/example.org), and the Graph client
is the one the live tiers build (``GraphClient``), with only its last transport faked.
"""

from __future__ import annotations

import inspect
import json
import re
from types import SimpleNamespace
from urllib.parse import urlsplit

import httpx
import pytest
from azure.core.credentials import AccessToken
from kiota_abstractions.api_error import APIError

from outlook_mcp.config import Config
from outlook_mcp.graph import GraphClient
from outlook_mcp.intents import ids
from outlook_mcp.tools.calendar_write import create_event, delete_event, rsvp
from outlook_mcp.tools.mail_write import send_message
from tests import live_mailbox
from tests.live_guard import (
    ACCOUNT_ENV,
    LIVE_SEND_SUBJECT,
    MAX_SEND_BUDGET,
    OWN_MAILBOX_ENV,
    PAIR_ENV,
    SEND_BUDGET_ENV,
    SEND_ENV,
    LiveSettings,
    NeverSends,
    ReadOnly,
    SendGuard,
    SendRefused,
    WriteRefused,
    account_refusal,
    answer_target,
    attendees_url,
    batched_event_write,
    classify,
    draft_recipients_url,
    draft_send_target,
    guarding,
    identity_of,
    refusal,
    settings_from,
)

MAIN = "main-test@example.com"
PAIR = "pair-test@example.com"
OWNER = "someone@example.org"
STRANGER = "stranger@example.org"
GRAPH = "https://graph.microsoft.com/v1.0"

TEST_PAIR = LiveSettings(account=MAIN, pair=PAIR)
NOTHING = LiveSettings()
OWN = LiveSettings(own_mailbox=True)

LIVE = frozenset({"live"})
INTEGRATION = frozenset({"integration"})
WRITE = frozenset({"live_write"})
SEND = frozenset({"live_send"})


def _who(*addresses):
    return [{"emailAddress": {"address": a}} for a in addresses]


# ── Settings ──────────────────────────────────────────────────────────────


def test_settings_come_from_the_environment_casefolded():
    settings = settings_from(
        {
            ACCOUNT_ENV: " Main-Test@Example.com ",
            PAIR_ENV: PAIR,
            SEND_ENV: "1",
            SEND_BUDGET_ENV: "3",
        }
    )
    assert settings.account == MAIN
    assert settings.test_accounts == {MAIN, PAIR}
    assert settings.send and settings.send_budget == 3
    assert not settings.own_mailbox


@pytest.mark.parametrize("budget", ["", "three", "-1", str(MAX_SEND_BUDGET + 1)])
def test_a_budget_that_is_not_a_count_is_no_budget(budget):
    assert settings_from({SEND_BUDGET_ENV: budget}).send_budget is None


def test_an_opt_in_is_exactly_1():
    assert not settings_from({OWN_MAILBOX_ENV: "true"}).own_mailbox
    assert settings_from({OWN_MAILBOX_ENV: "1"}).own_mailbox


# ── Whose mailbox: before any sign-in ─────────────────────────────────────


@pytest.mark.parametrize("tiers", [LIVE, INTEGRATION, WRITE])
def test_with_no_test_account_and_no_opt_in_every_live_tier_is_refused(tiers):
    assert "no test account is named" in refusal(tiers, NOTHING)


def test_the_own_mailbox_opt_in_covers_the_read_only_live_tier_only():
    assert refusal(LIVE, OWN) is None
    for tiers in (INTEGRATION, WRITE, LIVE | WRITE):
        assert "covers only the read-only `live` tier" in refusal(tiers, OWN)
    assert "needs both test accounts" in refusal(SEND, OWN)


def test_the_send_tier_needs_both_accounts_named():
    assert "needs both test accounts" in refusal(SEND, NOTHING)
    assert "needs both test accounts" in refusal(SEND, LiveSettings(account=MAIN))
    assert refusal(SEND, TEST_PAIR) is None


def test_an_offline_test_is_never_refused():
    assert refusal(frozenset(), NOTHING) is None
    assert account_refusal(None, frozenset(), NOTHING) == ""


# ── Whose mailbox: the signed-in account ──────────────────────────────────


@pytest.mark.parametrize("tiers", [LIVE, INTEGRATION, WRITE, SEND])
def test_a_wrong_account_is_refused_in_every_tier(tiers):
    reason = account_refusal(OWNER, tiers, TEST_PAIR)
    assert reason.startswith("Refusing to run")
    assert OWNER not in reason  # the text lands in logs


@pytest.mark.parametrize("tiers", [LIVE, INTEGRATION, WRITE])
def test_either_test_account_may_run_the_other_tiers(tiers):
    assert account_refusal(MAIN, tiers, TEST_PAIR) == ""
    assert account_refusal(PAIR, tiers, TEST_PAIR) == ""


def test_the_send_tier_runs_only_as_the_main_account():
    assert account_refusal(MAIN, SEND, TEST_PAIR) == ""
    assert "only as the main test account" in account_refusal(PAIR, SEND, TEST_PAIR)


def test_an_unknown_account_is_refused():
    assert "could not tell which account" in account_refusal(None, WRITE, TEST_PAIR)


def test_the_opt_in_lets_any_account_run_live_but_nothing_else():
    both = LiveSettings(account=MAIN, pair=PAIR, own_mailbox=True)
    assert account_refusal(OWNER, LIVE, both) == ""
    assert account_refusal(OWNER, WRITE, both).startswith("Refusing to run")


def test_identity_needs_every_source_to_agree():
    assert identity_of({"userPrincipalName": "Main-Test@example.com", "mail": None}, None) == MAIN
    assert identity_of({"userPrincipalName": MAIN}, MAIN.upper()) == MAIN
    assert identity_of({"userPrincipalName": MAIN, "mail": PAIR}, None) is None
    assert identity_of({"userPrincipalName": MAIN}, PAIR) is None
    assert identity_of({}, None) is None


def test_a_failed_me_is_never_made_up_from_the_saved_record():
    """/me that did not answer leaves the account unknown, which refuses: the
    saved sign-in record alone is not enough (fail closed)."""
    assert identity_of({}, MAIN) is None
    assert identity_of(None, MAIN) is None
    assert identity_of({"error": {"code": "TooManyRequests"}}, MAIN) is None
    assert "could not tell which account" in account_refusal(
        identity_of({}, MAIN), WRITE, TEST_PAIR
    )


# ── Who may get mail: what counts as a send ───────────────────────────────


def test_send_mail_names_every_recipient():
    body = {
        "Message": {  # capitalised, as the SDK writes it
            "toRecipients": _who(PAIR),
            "ccRecipients": _who(MAIN),
            "bccRecipients": _who(STRANGER),
            "replyTo": _who(OWNER),
        }
    }
    sent = classify("POST", f"{GRAPH}/me/sendMail", body)
    assert sent.what == "sendMail"
    assert sent.recipients == (PAIR, MAIN, STRANGER, OWNER)


@pytest.mark.parametrize(
    "path", ["messages/m1/send", "messages/m1/reply", "messages/m1/replyAll", "events/e1/forward"]
)
def test_a_send_whose_recipients_the_request_does_not_name(path):
    sent = classify("POST", f"{GRAPH}/me/{path}", {})
    assert sent is not None and sent.recipients is None


def test_an_event_is_an_invitation_only_with_attendees():
    assert classify("POST", f"{GRAPH}/me/events", {"subject": "x"}) is None
    sent = classify("POST", f"{GRAPH}/me/calendars/c1/events", {"attendees": _who(PAIR)})
    assert sent == classify("POST", f"{GRAPH}/me/events", {"attendees": _who(PAIR)})
    assert sent.recipients == (PAIR,)


def test_changing_or_deleting_a_meeting_this_run_made_sends_to_its_attendees():
    meetings = {"AAMk=": (PAIR,)}
    patch = classify("PATCH", f"{GRAPH}/me/events/AAMk%3D", {"subject": "y"}, meetings)
    assert patch.recipients == (PAIR,)
    cancel = classify("DELETE", f"{GRAPH}/me/events/AAMk%3D", None, meetings)
    assert cancel.what == "a meeting cancellation" and cancel.recipients == (PAIR,)
    assert classify("DELETE", f"{GRAPH}/me/events/other", None, meetings) is None
    assert classify("PATCH", f"{GRAPH}/me/events/other", {"subject": "y"}, meetings) is None


def test_answering_an_invitation_sends_unless_told_not_to():
    assert classify("POST", f"{GRAPH}/me/events/e1/accept", {"sendResponse": True})
    assert classify("POST", f"{GRAPH}/me/events/e1/decline", {})
    assert classify("POST", f"{GRAPH}/me/events/e1/accept", {"sendResponse": False}) is None


def test_a_batch_is_looked_inside():
    reads = {"requests": [{"id": "1", "method": "GET", "url": "/me/messages/m1"}]}
    assert classify("POST", f"{GRAPH}/$batch", reads) is None
    sends = {
        "requests": [
            {"id": "1", "method": "GET", "url": "/me/messages/m1"},
            {"id": "2", "method": "POST", "url": "/me/messages/m1/reply", "body": {}},
        ]
    }
    assert classify("POST", f"{GRAPH}/$batch", sends).recipients is None


def test_reads_and_unsent_drafts_are_not_sends():
    draft = {"subject": "x", "toRecipients": _who(STRANGER)}
    assert classify("POST", f"{GRAPH}/me/messages", draft) is None
    assert classify("POST", f"{GRAPH}/me/messages/m1/createReply", {}) is None
    assert classify("GET", f"{GRAPH}/me/events", None) is None
    assert classify("DELETE", f"{GRAPH}/me/messages/m1", None) is None


# ── Who may get mail: the two guards ──────────────────────────────────────


def test_never_sends_refuses_any_send_and_allows_the_write_tier():
    guard = NeverSends(tier="live_write")
    with pytest.raises(SendRefused, match="live_write may not send"):
        guard.before("POST", f"{GRAPH}/me/sendMail", {"message": {"toRecipients": _who(PAIR)}})
    with pytest.raises(SendRefused):
        guard.before("POST", f"{GRAPH}/me/events", {"attendees": _who(PAIR)})
    guard.before("POST", f"{GRAPH}/me/events", {"subject": "no attendees"})
    guard.before("DELETE", f"{GRAPH}/me/events/e1", None)
    guard.before("POST", f"{GRAPH}/me/messages", {"toRecipients": _who(STRANGER)})


def test_a_send_to_anyone_but_the_pair_is_refused_and_not_counted():
    guard = SendGuard(pair=PAIR, budget=3)
    assert guard.reserve(1) == ""
    for recipients in ([STRANGER], [PAIR, STRANGER], [MAIN], []):
        with pytest.raises(SendRefused):
            guard.authorize("sendMail", recipients)
    assert guard.used == 0 and guard.reserved == 1


def test_a_send_with_recipients_it_cannot_read_is_refused():
    guard = SendGuard(pair=PAIR, budget=3)
    guard.reserve(1)
    with pytest.raises(SendRefused, match="cannot be checked"):
        guard.before("POST", f"{GRAPH}/me/messages/m1/reply", {})
    assert guard.used == 0


def test_the_pair_is_matched_whatever_its_case():
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    guard.authorize("sendMail", [PAIR.upper()])
    assert guard.used == 1


def test_the_budget_is_enforced():
    guard = SendGuard(pair=PAIR, budget=2)
    assert "needs 3 send(s), 2 of 2 left" in guard.reserve(3)
    assert guard.reserve(2) == ""
    guard.authorize("one", [PAIR])
    guard.authorize("two", [PAIR])
    with pytest.raises(SendRefused, match="did not reserve"):
        guard.authorize("three", [PAIR])
    guard.release()
    assert "0 of 2 left" in guard.reserve(1)
    assert guard.used == 2 and guard.log == ["one", "two"]


_DAY = {"id": "day2", "seriesMasterId": "series", "attendees": []}


def test_a_day_of_the_runs_own_series_may_be_changed():
    """Graph makes a series' days, so no reply to a create names them."""
    guard = SendGuard(pair=PAIR, budget=2)
    guard.created("series", ())
    day = f"{GRAPH}/me/events/day2"
    with pytest.raises(SendRefused, match="not one of them"):
        guard.before("PATCH", day, {"subject": "x"})

    assert guard.own_day(_DAY) == "day2"
    guard.before("PATCH", day, {"subject": "x"})

    assert guard.used == 0


@pytest.mark.parametrize(
    "wrong",
    [
        {"seriesMasterId": "someone-elses"},
        {"seriesMasterId": None},
        {"attendees": [{"emailAddress": {"address": PAIR}}]},
        {"attendees": None},
        {"id": ""},
    ],
)
def test_only_an_empty_day_of_a_series_the_run_created_is_its_own(wrong):
    guard = SendGuard(pair=PAIR, budget=2)
    guard.created("series", ())

    with pytest.raises(SendRefused, match="a series this run created"):
        guard.own_day({**_DAY, **wrong})

    assert guard.known == {"series"}


@pytest.mark.parametrize("method", ["DELETE", "PATCH"])
def test_an_event_someone_was_invited_to_later_counts_when_it_changes(method):
    """Created with nobody on it, then the pair is invited: its cancellation is mail too."""
    guard = SendGuard(pair=PAIR, budget=3)
    guard.created("series", ())
    day = f"{GRAPH}/me/events/{guard.own_day(_DAY)}"
    guard.reserve(2)
    guard.before("PATCH", day, {"attendees": [{"emailAddress": {"address": PAIR}}]})
    assert guard.used == 1

    guard.before(method, day, {"subject": "x"} if method == "PATCH" else None)

    assert guard.used == 2 and guard.reserved == 0


def test_an_unreserved_send_is_refused():
    guard = SendGuard(pair=PAIR, budget=5)
    with pytest.raises(SendRefused, match="did not reserve"):
        guard.authorize("sendMail", [PAIR])


def test_the_send_tier_changes_only_events_it_made():
    guard = SendGuard(pair=PAIR, budget=1)
    for method in ("DELETE", "PATCH"):
        with pytest.raises(SendRefused, match="only events it created"):
            guard.before(method, f"{GRAPH}/me/events/someone-elses", {"subject": "x"})
    guard.created("mine", (PAIR,))
    guard.reserve(1)
    guard.before("DELETE", f"{GRAPH}/me/events/mine", None)
    assert guard.log == ["a meeting cancellation"]


# Review of e4a754f (r6), observation 1: a change inside a `$batch` gets no attendees look,
# so an event write there could mail a meeting's attendees unseen. Nothing batches one
# today; both writing tiers refuse it outright, even on an event the run created.
_BATCHED_EVENT_WRITES = [
    {"method": "PATCH", "url": "/me/events/e1", "body": {"subject": "moved"}},
    {"method": "DELETE", "url": "/me/events/e1"},
    {"method": "DELETE", "url": "me/events('e1')"},
    {"method": "POST", "url": "/me/events/e1/cancel", "body": {"comment": "x"}},
    {"method": "POST", "url": "/me/events/e1/forward", "body": {"toRecipients": _who(PAIR)}},
    {"method": "POST", "url": "/me/events/e1/dismissReminder"},
    {"method": "POST", "url": "/me/events/e1/attachments", "body": {"name": "a.txt"}},
    {"method": "PATCH", "url": "/me/calendars/c1/events/e1", "body": {"subject": "moved"}},
    {"method": "POST", "url": "/me/events", "body": {"subject": "no attendees"}},
    # Review of 5cb439b (r7), N2: calendarView, the keys in another case, an absolute URL.
    {"method": "PATCH", "url": "/me/calendarView/e1", "body": {"subject": "moved"}},
    {"Method": "DELETE", "URL": "/me/events/e1"},
    {"method": "delete", "url": f"{GRAPH}/me/events/e1"},
    # N1: an encoded slash or a backslash no longer hides the segment.
    {"method": "DELETE", "url": "/me%2Fevents%2Fe1"},
    {"method": "DELETE", "url": "/me\\events\\e1"},
    {"method": "DELETE", "url": "/me/ev%65nts/e1"},
]


def _batch_with(write: dict) -> dict:
    return {
        "requests": [{"id": "1", "method": "GET", "url": "/me/messages/m1"}, {"id": "2", **write}]
    }


def _write_id(write: dict) -> str:
    folded = {key.lower(): value for key, value in write.items()}
    return f"{folded['method']} {folded['url'].removeprefix(GRAPH)}"


@pytest.mark.parametrize("write", _BATCHED_EVENT_WRITES, ids=_write_id)
def test_a_batch_that_writes_an_event_is_refused_in_both_writing_tiers(write):
    batch = _batch_with(write)
    with pytest.raises(SendRefused, match="changes an event inside a \\$batch"):
        NeverSends(tier="live_write").before("POST", f"{GRAPH}/$batch", batch)
    guard = SendGuard(pair=PAIR, budget=1)
    guard.created("e1", ())  # even one the run made: a batch is never looked inside
    guard.reserve(1)
    with pytest.raises(SendRefused, match="changes an event inside a \\$batch"):
        guard.before("POST", f"{GRAPH}/$batch", batch)
    assert guard.used == 0 and guard.reserved == 1


def test_the_event_check_alone_reads_a_sub_request_without_a_method_as_a_write():
    """N2: the guards refuse such a batch as unreadable first; the event check holds on
    its own too, so neither rests on the other."""
    for sub in ({"url": "/me/events/e1"}, {"method": None, "url": "/me/events/e1"}):
        assert batched_event_write("POST", f"{GRAPH}/$batch", {"requests": [sub]})


def test_a_batch_that_reads_events_or_writes_mail_is_not_an_event_write():
    reads = {
        "requests": [
            {"id": "1", "method": "GET", "url": "/me/events/e1?$select=attendees"},
            {"id": "2", "method": "GET", "url": "/me/calendarView?startDateTime=x"},
        ]
    }
    NeverSends(tier="live_write").before("POST", f"{GRAPH}/$batch", reads)
    SendGuard(pair=PAIR, budget=1).before("POST", f"{GRAPH}/$batch", reads)
    moves = {"requests": [{"id": "1", "method": "PATCH", "url": "/me/messages/m1", "body": {}}]}
    NeverSends(tier="live_write").before("POST", f"{GRAPH}/$batch", moves)


@pytest.mark.parametrize("tier", ["live_write", "live_send"])
async def test_a_batched_event_write_never_leaves(tier):
    graph = _Recorder(events={"e1": ()})
    guard = NeverSends(tier=tier) if tier == "live_write" else SendGuard(pair=PAIR, budget=1)
    batch = _batch_with({"method": "DELETE", "url": "/me/events/e1"})
    async with httpx.AsyncClient(transport=httpx.MockTransport(graph)) as client:
        with guarding(guard), pytest.raises(SendRefused, match="inside a \\$batch"):
            await client.post(f"{GRAPH}/$batch", json=batch)
    assert graph.seen == []


# ── More that sends: qualified names, rules, automatic replies, sharing ───


@pytest.mark.parametrize(
    ("path", "body"),
    [
        ("me/microsoft.graph.sendMail", {"message": {"toRecipients": _who(STRANGER)}}),
        ("users/u1/sendMail", {"message": {"toRecipients": _who(STRANGER)}}),
        ("me/messages/m1/microsoft.graph.send", {}),
        ("me/messages('m1')/microsoft.graph.reply", {}),
    ],
)
def test_send_actions_are_caught_in_every_spelling_graph_accepts(path, body):
    assert classify("POST", f"{GRAPH}/{path}", body)
    with pytest.raises(SendRefused):
        NeverSends().before("POST", f"{GRAPH}/{path}", body)


@pytest.mark.parametrize("action", ["forwardTo", "redirectTo", "forwardAsAttachmentTo"])
def test_a_rule_that_forwards_or_redirects_is_refused_in_every_tier(action):
    body = {"displayName": "r", "actions": {action: _who(STRANGER)}}
    for method, path in (
        ("POST", "me/mailFolders/inbox/messageRules"),
        ("PATCH", "me/mailFolders/inbox/messageRules/r1"),
    ):
        with pytest.raises(SendRefused):
            NeverSends().before(method, f"{GRAPH}/{path}", body)
        guard = SendGuard(pair=PAIR, budget=1)
        guard.reserve(1)
        with pytest.raises(SendRefused, match="cannot be checked"):
            guard.before(method, f"{GRAPH}/{path}", body)


def test_a_rule_that_only_files_mail_is_not_a_send():
    body = {"actions": {"moveToFolder": "f1", "markAsRead": True}}
    assert classify("POST", f"{GRAPH}/me/mailFolders/inbox/messageRules", body) is None


def test_automatic_replies_are_refused_in_every_tier():
    body = {"automaticRepliesSetting": {"status": "alwaysEnabled"}}
    with pytest.raises(SendRefused, match="automatic replies"):
        NeverSends().before("PATCH", f"{GRAPH}/me/mailboxSettings", body)
    assert classify("PATCH", f"{GRAPH}/me/mailboxSettings", {"timeZone": "UTC"}) is None


def test_sharing_a_calendar_is_refused():
    body = {"emailAddress": {"address": STRANGER}, "role": "read"}
    with pytest.raises(SendRefused, match="sharing"):
        NeverSends().before("POST", f"{GRAPH}/me/calendar/calendarPermissions", body)


def test_a_meeting_named_in_parentheses_is_still_that_meeting():
    meetings = {"AAMk=": (PAIR,)}
    sent = classify("DELETE", f"{GRAPH}/me/events('AAMk%3D')", None, meetings)
    assert sent.what == "a meeting cancellation"


# ── Read-only tiers ───────────────────────────────────────────────────────


def test_the_read_only_tiers_send_nothing_but_reads():
    guard = ReadOnly(tier="live")
    guard.before("GET", f"{GRAPH}/me/messages", None)
    guard.before("POST", "https://login.microsoftonline.com/consumers/oauth2/v2.0/token", None)
    batch = {"requests": [{"id": "1", "method": "GET", "url": "/me/messages/m1"}]}
    guard.before("POST", f"{GRAPH}/$batch", batch)
    for method, path, body in (
        ("PATCH", "me/messages/m1", {"isRead": True}),
        ("DELETE", "me/events/e1", None),
        ("POST", "me/messages", {"subject": "a draft"}),
        ("POST", "$batch", {"requests": [{"id": "1", "method": "PATCH", "url": "/me/x"}]}),
        ("PUT", "me/contacts/c1/photo/$value", None),
    ):
        with pytest.raises(WriteRefused, match="live is read-only"):
            guard.before(method, f"{GRAPH}/{path}", body)


# ── Through `guarding`: the real tools, the real SDK, and raw calls ───────


def _as_graph_reads(path: str) -> str:
    """``path`` as Graph reads it. The live tiers' SDK client sends `/v1.0//me/…` (its
    base URL ends in a slash and its template adds one), and Graph answers that as
    `/v1.0/me/…`: every classic tool's request goes out so. Only the slashes right after
    the version: nowhere else has Graph been seen to forgive one (review of 5cb439b, N3)."""
    return re.sub(r"^(/(?:v1\.0|beta))/+", r"\1/", path)


def test_the_fakes_forgive_only_the_slashes_graph_was_seen_to_forgive():
    assert _as_graph_reads("/v1.0//me/messages/d1") == "/v1.0/me/messages/d1"
    assert _as_graph_reads("/v1.0///me/events/e1") == "/v1.0/me/events/e1"
    assert _as_graph_reads("/v1.0/me/messages//d1") == "/v1.0/me/messages//d1"
    assert _as_graph_reads("//v1.0/me/messages/d1") == "//v1.0/me/messages/d1"


def _to_me(request) -> bool:
    """Whether a request names the signed-in mailbox as Graph receives it: `/me`.

    The SDK writes `/me` as `/users/me-token-to-replace` and puts `/me` back only in
    its own middleware, which a request the guard builds itself skips (live 7b step 1,
    P-S2). Graph has no user by that name."""
    return _as_graph_reads(request.url.path).startswith("/v1.0/me/")


def _no_such_user():
    return httpx.Response(404, json={"error": {"code": "ErrorInvalidUser"}})


class _Fake:
    """What reached a fake Graph: ``seen`` as Graph reads each path, and ``wire`` exactly
    as it arrived (method, decoded path, ``Prefer``), for the guard's own looks."""

    def __init__(self) -> None:
        self.seen: list[tuple[str, str]] = []
        self.wire: list[tuple[str, str, str | None]] = []

    def record(self, request) -> None:
        self.seen.append((request.method, _as_graph_reads(request.url.path)))
        self.wire.append((request.method, request.url.path, request.headers.get("Prefer")))


class _Credential:
    def get_token(self, *args, **kwargs):
        return AccessToken("not-a-real-token", 9_999_999_999)


def _built_as_live(handler, monkeypatch, *, immutable_ids: bool):
    """The SDK client exactly as the live tiers build it: ``GraphClient`` over a credential
    (conftest's ``send_graph_client``), with the immutable-id switch as the tier sets it
    (on in ``test_live_intent_send.client``, so through ``ids.sdk_client()``). Only the
    last transport, httpx's own, is faked: every hook and middleware a live run has, runs,
    and ``guarding`` sees what it sees live, `/v1.0//users/me-token-to-replace/…`."""
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", immutable_ids)

    async def wire(transport, request):
        await request.aread()
        return handler(request)

    monkeypatch.setattr(httpx.AsyncHTTPTransport, "handle_async_request", wire)
    return GraphClient(_Credential()).sdk_client


@pytest.fixture(params=["classic", "immutable ids"])
def live_sdk(request, monkeypatch):
    """Builds an SDK client both ways a live tier does: a classic process's, and one
    with the intent tools' immutable-id switch on."""
    immutable = request.param == "immutable ids"
    return lambda handler: _built_as_live(handler, monkeypatch, immutable_ids=immutable)


class _Recorder(_Fake):
    """A Graph endpoint that records what reached it and answers like Graph.

    ``events`` holds the attendees of events that already exist, for the
    guard's look before it lets a change through. Any read or change of an event it
    does not hold is answered 404 ``ErrorItemNotFound``, as Graph answers one.
    """

    def __init__(self, events: dict | None = None) -> None:
        super().__init__()
        self.events = events or {}

    def __call__(self, request):
        self.record(request)
        if not _to_me(request):
            return _no_such_user()
        if request.method == "POST" and request.url.path.endswith("/events"):
            sent = json.loads(request.content)
            self.events["meeting-1"] = ()  # it exists now: a change to it is answered
            return httpx.Response(201, json={"id": "meeting-1", "subject": sent.get("subject")})
        if "/events/" in request.url.path:
            event_id = request.url.path.rsplit("/", 1)[-1]
            if event_id not in self.events:
                return httpx.Response(404, json={"error": {"code": "ErrorItemNotFound"}})
            if request.method == "GET" and self.events[event_id] is None:
                return httpx.Response(503, json={"error": {"code": "ServiceUnavailable"}})
            if request.method == "GET":
                return httpx.Response(200, json={"attendees": _who(*self.events[event_id])})
        return httpx.Response(202 if request.method == "POST" else 204)


_CONFIG = Config(timezone="UTC")


async def test_the_send_tool_cannot_reach_a_stranger(live_sdk):
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    graph = _Recorder()
    sdk = live_sdk(graph)
    with guarding(guard):
        with pytest.raises(SendRefused):
            await send_message(sdk, to=[PAIR], cc=[STRANGER], subject="s", body="b", config=_CONFIG)
        assert graph.seen == [] and guard.used == 0

        await send_message(sdk, to=[PAIR], subject="s", body="b", config=_CONFIG)
    assert graph.seen == [("POST", "/v1.0/me/sendMail")] and guard.used == 1


async def test_an_invitation_and_its_cancellation_are_both_counted(live_sdk):
    guard = SendGuard(pair=PAIR, budget=2)
    guard.reserve(2)
    sdk = live_sdk(_Recorder())
    with guarding(guard):
        created = await create_event(
            sdk,
            subject="s",
            start="2030-01-07T17:00:00",
            end="2030-01-07T17:30:00",
            timezone="UTC",
            attendees=[PAIR],
            config=_CONFIG,
        )
        assert guard.meetings == {created["event_id"]: (PAIR,)}
        await delete_event(sdk, created["event_id"], config=_CONFIG)
    assert guard.log == ["an invitation", "a meeting cancellation"]
    assert guard.used == 2


async def test_an_invitation_beyond_the_budget_never_leaves(live_sdk):
    guard = SendGuard(pair=PAIR, budget=0)
    graph = _Recorder()
    sdk = live_sdk(graph)
    with guarding(guard), pytest.raises(SendRefused):
        await create_event(
            sdk,
            subject="s",
            start="2030-01-07T17:00:00",
            end="2030-01-07T17:30:00",
            timezone="UTC",
            attendees=[PAIR],
            config=_CONFIG,
        )
    assert graph.seen == []


async def test_the_send_tier_changes_no_event_it_did_not_create(live_sdk):
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    graph = _Recorder()
    with guarding(guard), pytest.raises(SendRefused, match="only events it created"):
        await live_sdk(graph).me.events.by_event_id("foreign").patch(_subject("x"))
    assert graph.seen == []


def _subject(text):
    from msgraph.generated.models.event import Event

    return Event(subject=text)


async def test_the_write_tier_sends_nothing_through_the_sdk(live_sdk):
    graph = _Recorder()
    sdk = live_sdk(graph)
    with guarding(NeverSends(tier="live_write")), pytest.raises(SendRefused):
        await send_message(sdk, to=[PAIR], subject="s", body="b", config=_CONFIG)
    assert graph.seen == []


async def test_the_write_tier_may_not_change_an_existing_meeting(live_sdk):
    """An event the run did not create may be someone's meeting: its attendees are
    read first, and a change that would mail them is refused."""
    graph = _Recorder(events={"meeting": (STRANGER,), "plain": (), "flaky": None})
    sdk = live_sdk(graph)
    with guarding(NeverSends(tier="live_write")) as guard:
        with pytest.raises(SendRefused, match="a meeting update"):
            await sdk.me.events.by_event_id("meeting").patch(_subject("moved"))
        with pytest.raises(SendRefused, match="a meeting cancellation"):
            await delete_event(sdk, "meeting", config=_CONFIG)
        with pytest.raises(SendRefused, match="could not read the attendees"):
            await delete_event(sdk, "flaky", config=_CONFIG)
        await sdk.me.events.by_event_id("plain").patch(_subject("fine"))
        # Graph says the item is gone (404 ErrorItemNotFound): no one to tell, so the
        # delete goes, and Graph refuses it.
        with pytest.raises(APIError):
            await delete_event(sdk, "gone", config=_CONFIG)

        created = await create_event(
            sdk,
            subject="s",
            start="2030-01-07T17:00:00",
            end="2030-01-07T17:30:00",
            timezone="UTC",
            config=_CONFIG,
        )
        await delete_event(sdk, created["event_id"], config=_CONFIG)  # its own: no look
    assert ("PATCH", "/v1.0/me/events/meeting") not in graph.seen
    assert ("DELETE", "/v1.0/me/events/meeting") not in graph.seen
    assert ("DELETE", "/v1.0/me/events/gone") in graph.seen
    assert created["event_id"] in guard.known
    assert graph.seen.count(("GET", "/v1.0/me/events/meeting-1")) == 0
    # Each look as it reached the wire: at /me, one slash, whatever the SDK wrote.
    looks = [path for method, path, _ in graph.wire if method == "GET"]
    assert looks == [
        f"/v1.0/me/events/{e}" for e in ("meeting", "meeting", "flaky", "plain", "gone")
    ]


async def test_a_raw_async_httpx_call_is_held_too():
    import httpx

    graph = _Recorder()
    client = httpx.AsyncClient(transport=httpx.MockTransport(graph))
    body = {"message": {"toRecipients": _who(STRANGER)}}
    with guarding(NeverSends(tier="live_write")), pytest.raises(SendRefused):
        await client.post(f"{GRAPH}/me/sendMail", json=body)
    with guarding(ReadOnly(tier="live")), pytest.raises(WriteRefused):
        await client.patch(f"{GRAPH}/me/messages/m1", json={"isRead": True})
    assert graph.seen == []
    await client.aclose()


def test_a_raw_sync_httpx_call_is_held_too():
    import httpx

    graph = _Recorder()
    client = httpx.Client(transport=httpx.MockTransport(graph))
    with guarding(NeverSends(tier="live_write")), pytest.raises(SendRefused):
        client.post(f"{GRAPH}/me/messages/m1/reply", json={"comment": "x"})
    assert graph.seen == []


def test_a_raw_requests_call_is_held_too():
    import requests

    session = requests.Session()
    body = {"message": {"toRecipients": _who(STRANGER)}}
    with guarding(NeverSends(tier="live_write")), pytest.raises(SendRefused):
        session.post(f"{GRAPH}/me/sendMail", json=body)
    with guarding(ReadOnly(tier="live")), pytest.raises(WriteRefused):
        session.delete(f"{GRAPH}/me/messages/m1")


def test_guarding_puts_everything_back():
    import httpx
    import requests

    before = (httpx.AsyncClient.send, httpx.Client.send, requests.Session.send)
    with guarding(ReadOnly()):
        assert httpx.Client.send is not before[1]
    assert (httpx.AsyncClient.send, httpx.Client.send, requests.Session.send) == before


def test_the_send_guard_wants_a_real_pair_and_a_small_budget():
    with pytest.raises(ValueError):
        SendGuard(pair="", budget=1)
    with pytest.raises(ValueError):
        SendGuard(pair=PAIR, budget=MAX_SEND_BUDGET + 1)
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    with pytest.raises(SendRefused):
        guard.authorize("sendMail", [""])


def test_the_read_only_tiers_admit_the_one_post_that_changes_nothing():
    """`POST /me/translateExchangeIds` turns ids from one format into another and
    changes nothing in the mailbox: `find` needs it because `$search` hands back
    regular ids (live round 1). Only that path on Graph, only through `/me`."""
    guard = ReadOnly(tier="live")
    body = {"inputIds": ["AQMk"], "sourceIdType": "restId", "targetIdType": "restImmutableEntryId"}
    guard.before("POST", f"{GRAPH}/me/translateExchangeIds", body)
    for url in (
        f"{GRAPH}/me/messages/m1/translateExchangeIds",
        f"{GRAPH}/users/someone@example.com/translateExchangeIds",
        "https://evil.example/v1.0/me/translateExchangeIds",
    ):
        with pytest.raises(WriteRefused, match="live is read-only"):
            guard.before("POST", url, body)
    with pytest.raises(WriteRefused, match="live is read-only"):
        guard.before("PATCH", f"{GRAPH}/me/translateExchangeIds", body)


# ── A draft's send (outlook_send, 7b step 1) ──────────────────────────────
#
# `POST …/messages/{id}/send` names no one: the draft holds who gets it. The send tier
# reads the draft's recipients and Reply-To just before, and holds them to the pair
# rule; the other tiers refuse it without reading.


class _Drafts(_Fake):
    """A Graph endpoint holding drafts: a GET answers who each would mail."""

    def __init__(self, drafts: dict) -> None:
        super().__init__()
        self.drafts = drafts

    def __call__(self, request):
        self.record(request)
        if not _to_me(request):
            return _no_such_user()
        draft_id = request.url.path.split("/messages/", 1)[-1].split("/", 1)[0]
        if request.method == "GET":
            people = self.drafts.get(draft_id)
            if people is None:
                return httpx.Response(503, json={"error": {"code": "ServiceUnavailable"}})
            assert "toRecipients" in request.url.params["$select"]
            return httpx.Response(200, json=people)
        return httpx.Response(202)


def _people(to=(), cc=(), bcc=(), reply_to=()):
    return {
        "toRecipients": _who(*to),
        "ccRecipients": _who(*cc),
        "bccRecipients": _who(*bcc),
        "replyTo": _who(*reply_to),
    }


@pytest.mark.parametrize(
    ("url", "found"),
    [
        (f"{GRAPH}/me/messages/d1/send", "d1"),
        (f"{GRAPH}/users/u1/messages/d1/send", "d1"),
        (f"{GRAPH}/me/messages('d1')/microsoft.graph.send", "d1"),
        (f"{GRAPH}/me/messages/d1/reply", None),
        (f"{GRAPH}/me/sendMail", None),
        (f"{GRAPH}/me/events/e1/send", None),
    ],
)
def test_a_drafts_send_is_known_by_its_path(url, found):
    assert draft_send_target("POST", url) == found
    assert draft_send_target("GET", url) is None


_PLACEHOLDER = "/users/me-token-to-replace"


@pytest.mark.parametrize(
    ("url", "look"),
    [
        (f"{GRAPH}{_PLACEHOLDER}/messages/d1/send", "/v1.0/me/messages/d1"),
        # The live tiers' client writes two slashes before it (P-S2 run 2, 12-11).
        (f"{GRAPH}/{_PLACEHOLDER}/messages/d1/send", "/v1.0/me/messages/d1"),
        (f"{GRAPH}//{_PLACEHOLDER}/messages/d1/send", "/v1.0/me/messages/d1"),
        (
            f"https://graph.microsoft.com/beta/{_PLACEHOLDER}/messages/d1/send",
            "/beta/me/messages/d1",
        ),
        (f"{GRAPH}/me/messages/d1/send", "/v1.0/me/messages/d1"),
        (f"{GRAPH}//me/messages/d1/send", "/v1.0/me/messages/d1"),
        # Not where the SDK writes it: kept, so Graph refuses the look (review, N1).
        (
            f"{GRAPH}{_PLACEHOLDER}-x/mailFolders{_PLACEHOLDER}/messages/d1/send",
            f"/v1.0{_PLACEHOLDER}-x/mailFolders{_PLACEHOLDER}/messages/d1",
        ),
        (
            f"{GRAPH}//mailFolders/{_PLACEHOLDER}/messages/d1/send",
            f"/v1.0/mailFolders{_PLACEHOLDER}/messages/d1",
        ),
    ],
)
def test_a_look_puts_me_back_only_where_the_sdk_writes_it(url, look):
    assert urlsplit(draft_recipients_url(url)).path == look


@pytest.mark.parametrize(
    ("url", "look"),
    [
        (f"{GRAPH}{_PLACEHOLDER}/events/e1", "/v1.0/me/events/e1"),
        (f"{GRAPH}/{_PLACEHOLDER}/events/e1", "/v1.0/me/events/e1"),
        (
            f"{GRAPH}//{_PLACEHOLDER}/calendars/c1/events/e1/cancel",
            "/v1.0/me/calendars/c1/events/e1",
        ),
        (f"{GRAPH}//me/events/e1", "/v1.0/me/events/e1"),
        (
            f"{GRAPH}//mailFolders/{_PLACEHOLDER}/events/e1",
            f"/v1.0/mailFolders{_PLACEHOLDER}/events/e1",
        ),
    ],
)
def test_an_attendees_look_puts_me_back_only_where_the_sdk_writes_it(url, look):
    assert urlsplit(attendees_url(url, "e1")).path == look


def test_a_drafts_send_is_to_the_people_read_from_it():
    sent = classify("POST", f"{GRAPH}/me/messages/d1/send", None, drafts={"d1": (PAIR,)})
    assert sent.what == "send a draft" and sent.recipients == (PAIR,)
    # Another draft's recipients say nothing about this one.
    unread = classify("POST", f"{GRAPH}/me/messages/d2/send", None, drafts={"d1": (PAIR,)})
    assert unread.recipients is None


@pytest.mark.asyncio
async def test_the_send_tier_sends_a_draft_only_to_the_pair_and_counts_it():
    import httpx

    graph = _Drafts(
        {
            "ok": _people(to=(PAIR,)),
            "cc": _people(to=(PAIR,), cc=(STRANGER,)),
            "bcc": _people(to=(PAIR,), bcc=(STRANGER,)),
            "replies": _people(to=(PAIR,), reply_to=(STRANGER,)),
            "nobody": _people(),
            "flaky": None,
        }
    )
    client = httpx.AsyncClient(transport=httpx.MockTransport(graph))
    guard = SendGuard(pair=PAIR, budget=2)
    guard.reserve(1)
    with guarding(guard):
        for refused in ("cc", "bcc", "replies", "nobody"):
            with pytest.raises(SendRefused):
                await client.post(f"{GRAPH}/me/messages/{refused}/send")
        with pytest.raises(SendRefused, match="could not read the recipients"):
            await client.post(f"{GRAPH}/me/messages/flaky/send")
        assert guard.used == 0
        await client.post(f"{GRAPH}/me/messages/ok/send")
        assert guard.used == 1 and guard.log == ["send a draft"]
        # Beyond the reservation, even to the pair.
        with pytest.raises(SendRefused, match="did not reserve"):
            await client.post(f"{GRAPH}/me/messages/ok/send")
    posted = [path for method, path in graph.seen if method == "POST"]
    assert posted == ["/v1.0/me/messages/ok/send"]
    await client.aclose()


def test_a_drafts_send_through_sync_httpx_is_read_and_held_too():
    """Review of #311, N10: the sync client's look at the draft, as the async one's."""
    import httpx

    graph = _Drafts({"cc": _people(to=(PAIR,), cc=(STRANGER,)), "ok": _people(to=(PAIR,))})
    client = httpx.Client(transport=httpx.MockTransport(graph))
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    with guarding(guard):
        with pytest.raises(SendRefused):
            client.post(f"{GRAPH}/me/messages/cc/send")
        client.post(f"{GRAPH}/me/messages/ok/send")
    assert guard.used == 1
    assert [p for m, p in graph.seen if m == "POST"] == ["/v1.0/me/messages/ok/send"]
    assert ("GET", "/v1.0/me/messages/cc") in graph.seen


@pytest.mark.asyncio
async def test_a_drafts_send_through_the_sdk_is_read_from_me(live_sdk):
    """Live 7b step 1, P-S2: the classic `send_draft` goes through the SDK, whose URL
    says `/users/me-token-to-replace` until its middleware rewrites it. The guard's own
    look skips that middleware, so it must name `/me` itself, or Graph refuses the look
    and the guard refuses every SDK send."""
    from outlook_mcp.tools.mail_drafts import send_draft

    graph = _Drafts({"ok": _people(to=(PAIR,)), "cc": _people(to=(PAIR,), cc=(STRANGER,))})
    sdk = live_sdk(graph)
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    with guarding(guard):
        with pytest.raises(SendRefused, match="other than the paired"):
            await send_draft(sdk, "cc", config=_CONFIG)
        await send_draft(sdk, "ok", config=_CONFIG)
    assert guard.used == 1
    looked = [p for m, p, _ in graph.wire if m == "GET"]
    assert looked == ["/v1.0/me/messages/cc", "/v1.0/me/messages/ok"]
    assert [p for m, p in graph.seen if m == "POST"] == ["/v1.0/me/messages/ok/send"]


# An immutable id as Graph hands one out: URL-safe base64, so `-` and `_`, and `=` padding,
# which the SDK writes into the path as `%3D`. Made up.
_IMMUTABLE_ID = "AAkALgAAAAAAHYQDEapmEc2byACqAC-EWg0A_bQz3lgXEqbD2PSXcUxFgAAAgEMAAAAzZ9-_x=="


@pytest.mark.asyncio
async def test_a_classic_drafts_send_on_the_send_tiers_client_is_read_from_me(monkeypatch):
    """Live P-S2 run 2 (12-11): on the client the send tier builds (immutable ids on, so
    `ids.sdk_client()`), the SDK hands the guard `/v1.0//users/me-token-to-replace/…`. The
    look kept the placeholder, Graph answered 404, and the guard refused both classic
    sends. What reaches the wire is asserted here, not what the guard meant to build."""
    from outlook_mcp.tools.mail_drafts import send_draft

    graph = _Drafts({_IMMUTABLE_ID: _people(to=(PAIR,))})
    sdk = _built_as_live(graph, monkeypatch, immutable_ids=True)
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    with guarding(guard):
        assert await send_draft(sdk, _IMMUTABLE_ID, config=_CONFIG) == {
            "status": "sent",
            "draft_id": _IMMUTABLE_ID,
        }
    (look_method, look_path, look_prefer), (send_method, send_path, send_prefer) = graph.wire
    assert (look_method, look_path) == ("GET", f"/v1.0/me/messages/{_IMMUTABLE_ID}")
    assert look_prefer == ids.IMMUTABLE_ID_PREFERENCE
    assert send_method == "POST" and send_prefer == ids.IMMUTABLE_ID_PREFERENCE
    assert _as_graph_reads(send_path) == f"/v1.0/me/messages/{_IMMUTABLE_ID}/send"
    assert guard.used == 1 and guard.log == ["send a draft"]


@pytest.mark.asyncio
async def test_an_sdk_event_change_on_the_live_client_is_read_from_me(monkeypatch):
    """The attendees look has the same path rule: on the immutable-id client, a change
    to someone's meeting is refused for what it would mail, and a change to an event
    with no attendees goes, each after one look at `/me/events/{id}`."""
    meeting, plain = f"{_IMMUTABLE_ID[:-2]}A=", _IMMUTABLE_ID
    graph = _Recorder(events={meeting: (STRANGER,), plain: ()})
    sdk = _built_as_live(graph, monkeypatch, immutable_ids=True)
    with guarding(NeverSends(tier="live_write")):
        with pytest.raises(SendRefused, match="a meeting update"):
            await sdk.me.events.by_event_id(meeting).patch(_subject("moved"))
        await delete_event(sdk, plain, config=_CONFIG)
    immutable = ids.IMMUTABLE_ID_PREFERENCE
    assert graph.wire[:2] == [
        ("GET", f"/v1.0/me/events/{meeting}", immutable),
        ("GET", f"/v1.0/me/events/{plain}", immutable),
    ]
    assert [(m, _as_graph_reads(p)) for m, p, _ in graph.wire[2:]] == [
        ("DELETE", f"/v1.0/me/events/{plain}")
    ]


@pytest.mark.asyncio
async def test_a_drafts_look_asks_for_ids_as_its_send_does():
    """The look reads the id in the send's path with the send's id preference: whether
    Graph reads an immutable id without it is unproven (live_mailbox.Contacts.read)."""
    import httpx

    immutable = 'IdType="ImmutableId"'
    asked = []

    def graph(request):
        if request.method == "GET":
            asked.append(request.headers.get("Prefer"))
            return httpx.Response(200, json=_people(to=(PAIR,)))
        return httpx.Response(202)

    client = httpx.AsyncClient(transport=httpx.MockTransport(graph))
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    with guarding(guard):
        await client.post(f"{GRAPH}/me/messages/d1/send", headers={"Prefer": immutable})
    assert asked == [immutable] and guard.used == 1
    await client.aclose()


def test_a_drafts_send_through_requests_is_read_and_held_too():
    import requests

    def answer(session, request, **kwargs):
        response = requests.Response()
        response.status_code = 200 if request.method == "GET" else 202
        people = _people(to=(PAIR,), bcc=(STRANGER,))
        response._content = json.dumps(people).encode() if request.method == "GET" else b""
        return response

    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    patch = pytest.MonkeyPatch()
    patch.setattr(requests.Session, "send", answer)
    try:
        with guarding(guard), pytest.raises(SendRefused):
            requests.Session().post(f"{GRAPH}/me/messages/d1/send")
    finally:
        patch.undo()
    assert guard.used == 0


@pytest.mark.asyncio
async def test_the_other_tiers_refuse_a_drafts_send_without_reading_it():
    import httpx

    graph = _Drafts({"ok": _people(to=(PAIR,))})
    client = httpx.AsyncClient(transport=httpx.MockTransport(graph))
    with guarding(NeverSends(tier="live_write")), pytest.raises(SendRefused):
        await client.post(f"{GRAPH}/me/messages/ok/send")
    with guarding(ReadOnly(tier="live")), pytest.raises(WriteRefused):
        await client.post(f"{GRAPH}/me/messages/ok/send")
    assert graph.seen == []
    await client.aclose()


# ── What the guard's own looks trust (review of 2f665e4, S1 and S2) ───────
#
# A look is a request the guard builds itself, so a mistake in building it (a wrong
# path, a wrong id form) is answered with an error, never with "no one to tell". Only
# Graph's word that the event is gone (404 `ErrorItemNotFound`) or a read of its
# attendees list lets a change go, and a look carries only the request's id preference.
# Each rule is held on all three clients `guarding` patches.

_CLIENTS = ("async httpx", "sync httpx", "requests")
_EVENT = f"{GRAPH}/me/events/e1"
_ITEM_NOT_FOUND = (404, {"error": {"code": "ErrorItemNotFound"}})


class _Looks:
    """A Graph endpoint that answers the guard's look with ``look`` and the request
    itself with ``write``, each a status and a JSON body (raw bytes, or None for none).
    Records the method, path and ``Prefer`` of what reached it."""

    def __init__(self, look, write=(204, None)) -> None:
        self.look, self.write = look, write
        self.seen: list[tuple[str, str, str | None]] = []

    def answer(self, method: str, path: str, prefer: str | None) -> tuple[int, bytes]:
        self.seen.append((method, path, prefer))
        status, content = self.look if method == "GET" else self.write
        if content is None:
            return status, b""
        return status, content if isinstance(content, bytes) else json.dumps(content).encode()

    @property
    def methods(self) -> list[str]:
        return [method for method, _, _ in self.seen]


async def _through(
    client: str, graph: _Looks, guard, method: str, url: str, prefer=None, content=None
):
    """``method url`` sent through one kind of client while ``guard`` holds it, with
    ``content`` (bytes) as its body when given."""
    import requests

    headers = {"Prefer": prefer} if prefer else None
    if client == "requests":

        def answer(session, request, **kwargs):
            path = urlsplit(request.url).path
            status, content = graph.answer(request.method, path, request.headers.get("Prefer"))
            response = requests.Response()
            response.status_code, response._content = status, content
            return response

        patch = pytest.MonkeyPatch()
        patch.setattr(requests.Session, "send", answer)
        try:
            with guarding(guard):
                requests.Session().request(method, url, headers=headers, data=content)
        finally:
            patch.undo()
        return

    def handler(request):
        prefer = request.headers.get("Prefer")
        status, content = graph.answer(request.method, request.url.path, prefer)
        return httpx.Response(status, content=content)

    transport = httpx.MockTransport(handler)
    with guarding(guard):
        if client == "sync httpx":
            with httpx.Client(transport=transport) as sync_client:
                sync_client.request(method, url, headers=headers, content=content)
        else:
            async with httpx.AsyncClient(transport=transport) as async_client:
                await async_client.request(method, url, headers=headers, content=content)


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize(
    "look",
    [
        (404, {"error": {"code": "ErrorInvalidUser"}}),
        (404, {"error": {"code": "ResourceNotFound"}}),
        (404, b"<html>Not Found</html>"),
        (404, None),
    ],
    ids=["no-such-user", "no-such-route", "not-json", "no-body"],
)
async def test_only_graphs_item_not_found_says_an_event_is_gone(client, look):
    """S1: a 404 for any other reason is a look that went wrong (live 7b step 1 found one:
    the SDK's placeholder for /me), not an event with no one to tell."""
    graph = _Looks(look)
    with pytest.raises(SendRefused, match="could not read the attendees"):
        await _through(client, graph, NeverSends(tier="live_write"), "DELETE", _EVENT)
    assert graph.methods == ["GET"]


@pytest.mark.parametrize("client", _CLIENTS)
async def test_a_change_to_an_event_that_is_gone_still_goes(client):
    """Deleting an event twice, or one already removed, is not refused: Graph says the
    item is gone, and the change then fails at Graph."""
    graph = _Looks(_ITEM_NOT_FOUND, write=_ITEM_NOT_FOUND)
    await _through(client, graph, NeverSends(tier="live_write"), "DELETE", _EVENT)
    assert graph.methods == ["GET", "DELETE"]


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize("method", ["DELETE", "PATCH"])
async def test_a_change_that_succeeds_after_the_look_said_gone_fails_loudly(client, method):
    """S1's tripwire: the look said the event did not exist, and the change succeeded,
    so the look read something else. What was mailed cannot be called back, but the
    first time it happens fails the test instead of passing unseen."""
    graph = _Looks(_ITEM_NOT_FOUND, write=(204, None))
    with pytest.raises(SendRefused, match="said the event did not exist"):
        await _through(client, graph, NeverSends(tier="live_write"), method, _EVENT)
    assert graph.methods == ["GET", method]


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize(
    "look",
    [
        (204, None),
        (200, {"id": "e1"}),
        (200, {"attendees": None}),
        (200, b"<html></html>"),
    ],
    ids=["no-content", "no-attendees-key", "attendees-null", "not-json"],
)
async def test_a_look_that_reads_no_attendees_list_refuses(client, look):
    """S2: `$select=attendees` always answers with the list. A 2xx without it (a minimal
    return, say) is not "no attendees"."""
    graph = _Looks(look)
    with pytest.raises(SendRefused, match="could not read the attendees"):
        await _through(client, graph, NeverSends(tier="live_write"), "DELETE", _EVENT)
    assert graph.methods == ["GET"]


@pytest.mark.parametrize("client", _CLIENTS)
async def test_an_event_whose_attendees_list_is_empty_may_change(client):
    graph = _Looks((200, {"attendees": []}))
    await _through(client, graph, NeverSends(tier="live_write"), "DELETE", _EVENT)
    assert graph.methods == ["GET", "DELETE"]


_ASKED = 'IdType="ImmutableId", return=minimal, outlook.timezone="UTC"'


def _id_preferences():
    from outlook_mcp.intents import ids

    immutable = ids.IMMUTABLE_ID_PREFERENCE
    return [
        (_ASKED, immutable),
        (ids.combine_prefer("odata.maxpagesize=10"), immutable),
        ('return=minimal, IdType="RestId"', 'IdType="RestId"'),
        ("return=minimal", None),
        (None, None),
    ]


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize(("asked", "looked"), _id_preferences())
async def test_the_attendees_look_asks_only_for_the_changes_id_form(client, asked, looked):
    """S2: the look reads the id in the path as the request names it, and takes no other
    preference: one like `return=minimal` could make its answer a 2xx with no body."""
    graph = _Looks((200, {"attendees": []}))
    guard = NeverSends(tier="live_write")
    await _through(client, graph, guard, "DELETE", _EVENT, prefer=asked)
    (_, _, look), (_, _, change) = graph.seen
    assert look == looked
    assert change == asked


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize(("asked", "looked"), _id_preferences())
async def test_the_drafts_look_asks_only_for_the_sends_id_form(client, asked, looked):
    graph = _Looks((200, _people(to=(PAIR,))), write=(202, None))
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    await _through(client, graph, guard, "POST", f"{GRAPH}/me/messages/d1/send", prefer=asked)
    (_, _, look), (_, _, sent) = graph.seen
    assert look == looked
    assert sent == asked and guard.used == 1


def _without(key: str) -> dict:
    people = _people(to=(PAIR,))
    del people[key]
    return people


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize(
    "look",
    [
        *(
            (200, _without(key))
            for key in ("toRecipients", "ccRecipients", "bccRecipients", "replyTo")
        ),
        (200, {**_people(to=(PAIR,)), "bccRecipients": None}),
        (200, {"id": "d1"}),
        (204, None),
        (200, b"<html></html>"),
    ],
    ids=["no-to", "no-cc", "no-bcc", "no-reply-to", "bcc-null", "none", "no-content", "not-json"],
)
async def test_a_drafts_look_that_lacks_a_recipients_list_refuses(client, look):
    """Review of e4a754f (r6), observation 2: live P-S2 run 2 read all four lists in the
    draft look's 200, so one that lacks any of them is not "no one there": it refuses."""
    graph = _Looks(look, write=(202, None))
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    with pytest.raises(SendRefused, match="could not read the recipients"):
        await _through(client, graph, guard, "POST", f"{GRAPH}/me/messages/d1/send")
    assert graph.methods == ["GET"] and guard.used == 0


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize("status", [203, 206])
async def test_a_look_answered_other_than_200_refuses(client, status):
    """Review of 5cb439b (r7), N5: Graph answers both looks, a GET of one item, with 200.
    Any other status, a 2xx carrying the lists included, is not a read to trust."""
    draft = _Looks((status, _people(to=(PAIR,))), write=(202, None))
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    with pytest.raises(SendRefused, match="could not read the recipients"):
        await _through(client, draft, guard, "POST", f"{GRAPH}/me/messages/d1/send")
    event = _Looks((status, {"attendees": []}))
    with pytest.raises(SendRefused, match="could not read the attendees"):
        await _through(client, event, NeverSends(tier="live_write"), "DELETE", _EVENT)
    assert draft.methods == event.methods == ["GET"] and guard.used == 0


# ── Answering an invitation (7b-2 step 3b) ──────────────────────────────
#
# A response goes to the meeting's organizer, whom the request does not name: the send
# tier reads the organizer first and holds them to the pair rule; the others refuse it
# without reading.

_ANSWERS = ("accept", "decline", "tentativelyAccept")


def _organizer(address) -> dict:
    return {"organizer": {"emailAddress": {"name": "Someone", "address": address}}}


@pytest.mark.parametrize(
    ("url", "found"),
    [
        (f"{GRAPH}/me/events/e1/accept", "e1"),
        (f"{GRAPH}/me/calendars/c1/events/e1/tentativelyAccept", "e1"),
        (f"{GRAPH}/me/events('e1')/microsoft.graph.decline", "e1"),
        (f"{GRAPH}/me/events/e1/cancel", None),
        (f"{GRAPH}/me/events/e1/forward", None),
        (f"{GRAPH}/me/messages/m1/accept", None),
        (f"{GRAPH}/me/messages/m1/send", None),
    ],
)
def test_an_answer_is_known_by_its_path(url, found):
    assert answer_target("POST", url) == found
    assert answer_target("GET", url) is None


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize("answer", _ANSWERS)
async def test_the_send_tier_answers_only_the_pairs_invitation_and_counts_it(client, answer):
    url = f"{GRAPH}/me/events/e1/{answer}"
    graph = _Looks((200, _organizer(PAIR.upper())), write=(202, None))
    guard = SendGuard(pair=PAIR, budget=2)
    guard.reserve(1)
    await _through(client, graph, guard, "POST", url, content=b'{"sendResponse": true}')
    assert [(m, p) for m, p, _ in graph.seen] == [
        ("GET", "/v1.0/me/events/e1"),
        ("POST", f"/v1.0/me/events/e1/{answer}"),
    ]
    assert guard.used == 1 and len(guard.log) == 1
    # Beyond the reservation, even to the pair.
    with pytest.raises(SendRefused, match="did not reserve"):
        await _through(client, graph, guard, "POST", url, content=b"{}")
    assert guard.used == 1 and graph.methods.count("POST") == 1

    stranger = _Looks((200, _organizer(STRANGER)), write=(202, None))
    guard.release()
    guard.reserve(1)
    with pytest.raises(SendRefused, match="other than the paired test account"):
        await _through(client, stranger, guard, "POST", url, content=b'{"sendResponse": true}')
    assert stranger.methods == ["GET"] and guard.used == 1


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize(
    "look",
    [
        (404, {"error": {"code": "ErrorItemNotFound"}}),
        (503, {"error": {"code": "ServiceUnavailable"}}),
        (206, _organizer(PAIR)),
        (200, {"id": "e1"}),
        (200, {"organizer": None}),
        (200, _organizer("")),
        (200, _organizer(None)),
        (200, b"<html></html>"),
    ],
    ids=["gone", "down", "partial", "no-organizer", "null", "empty", "no-address", "not-json"],
)
async def test_an_answer_whose_organizer_cannot_be_read_never_leaves(client, look):
    graph = _Looks(look, write=(202, None))
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    with pytest.raises(SendRefused, match="could not read the organizer"):
        await _through(client, graph, guard, "POST", f"{GRAPH}/me/events/e1/accept")
    assert graph.methods == ["GET"] and guard.used == 0


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize("answer", _ANSWERS)
async def test_an_answer_that_tells_no_one_is_not_a_send_and_still_only_the_pairs(client, answer):
    """It isn't counted. But that Graph tells no one is what the live check is there to
    show, so a stranger's invitation is never answered that way either."""
    url, untold = f"{GRAPH}/me/events/e1/{answer}", b'{"sendResponse": false}'
    graph = _Looks((200, _organizer(PAIR)), write=(202, None))
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    await _through(client, graph, guard, "POST", url, content=untold)
    assert graph.methods == ["GET", "POST"] and guard.used == 0 and guard.reserved == 1

    stranger = _Looks((200, _organizer(STRANGER)), write=(202, None))
    with pytest.raises(SendRefused, match="other than the paired test account"):
        await _through(client, stranger, guard, "POST", url, content=untold)
    assert stranger.methods == ["GET"] and guard.used == 0 and guard.reserved == 1


async def test_an_answer_to_something_that_is_no_event_never_leaves():
    """Nobody to read: an untold answer names no one either."""
    graph = _Looks((200, _organizer(PAIR)), write=(202, None))
    guard = SendGuard(pair=PAIR, budget=1)
    url = f"{GRAPH}/me/messages/m1/accept"
    with pytest.raises(SendRefused, match="cannot be checked"):
        await _through("async httpx", graph, guard, "POST", url, content=b'{"sendResponse": false}')
    assert graph.seen == []


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize("answer", _ANSWERS)
@pytest.mark.parametrize("told", [b'{"sendResponse": true}', b'{"sendResponse": false}', None])
async def test_the_write_tier_refuses_an_answer_without_reading_it(client, answer, told):
    """Told or not: this tier reads no organizer, so it can't hold an untold answer to the
    pair, as the send tier does."""
    graph = _Looks((200, _organizer(PAIR)), write=(202, None))
    with pytest.raises(SendRefused, match="answer an invitation"):
        await _through(
            client,
            graph,
            NeverSends(tier="live_write"),
            "POST",
            f"{GRAPH}/me/events/e1/{answer}",
            content=told,
        )
    assert graph.seen == []


@pytest.mark.parametrize("response", ["accept", "decline", "tentative"])
async def test_the_rsvp_tool_is_held_to_the_same_rules(live_sdk, response):
    """``outlook_rsvp``'s own body, which spells the key ``SendResponse``: told, it is a
    counted send; untold, it is not one, but no other tier may make it (#279)."""

    def endpoint(request):
        seen.append((request.method, request.url.path.rsplit("/", 1)[-1]))
        if request.method == "GET":
            return httpx.Response(200, json=_organizer(PAIR))
        return httpx.Response(202)

    seen: list[tuple[str, str]] = []
    sdk = live_sdk(endpoint)
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    with guarding(guard):
        await rsvp(sdk, "e1", response, send_response=False, config=_CONFIG)
        assert guard.used == 0
        await rsvp(sdk, "e1", response, config=_CONFIG)
        assert guard.used == 1
    assert [m for m, _ in seen] == ["GET", "POST", "GET", "POST"]

    seen.clear()
    with guarding(NeverSends(tier="live_write")):
        for told in (True, False):
            with pytest.raises(SendRefused):
                await rsvp(sdk, "e1", response, send_response=told, config=_CONFIG)
    assert seen == []


# The pair's side of that: `live_mailbox invite` and `cancel-invite` run in a child
# process no guard covers, so their own rules are held here.

_MARKER = f"{LIVE_SEND_SUBJECT} answer 0a1b2c3d"


class _PairCalendar(_Fake):
    """The pair's calendar, holding ``events``."""

    def __init__(self, events=()) -> None:
        super().__init__()
        self.events = list(events)
        self.bodies: list[dict] = []

    def __call__(self, request):
        self.record(request)
        if request.method == "GET":
            return httpx.Response(200, json={"value": self.events})
        self.bodies.append(json.loads(request.content))
        return httpx.Response(201 if request.url.path.endswith("/events") else 202, json={})

    @property
    def posted(self) -> list[str]:
        return [path for method, path in self.seen if method == "POST"]


def _pair_box(graph) -> live_mailbox.Mailbox:
    """The pair's Mailbox, past its account check, over a fake."""
    box = object.__new__(live_mailbox.Mailbox)
    box.expected, box.other = PAIR, MAIN
    box.roles = {MAIN: "account", PAIR: "pair"}
    box.http = httpx.Client(base_url=GRAPH, transport=httpx.MockTransport(graph))
    return box


def _pairs_event(*people, **change) -> dict:
    mine = {"id": "e1", "subject": _MARKER, "isOrganizer": True, "isCancelled": False}
    return {**mine, **_organizer(PAIR), "attendees": _who(*people), **change}


def _asked(marker=_MARKER, allow_send=True, hour=20, daily=1) -> SimpleNamespace:
    return SimpleNamespace(marker=marker, allow_send=allow_send, hour=hour, daily=daily)


def test_the_pairs_messages_are_counted_marked_or_not():
    held = {"inbox": 4, "junkemail": 3}

    def graph(request):
        assert request.method == "GET"
        return httpx.Response(200, json={"totalItemCount": held[request.url.path.split("/")[-1]]})

    asked = SimpleNamespace(folder=["inbox", "junkemail"])
    assert live_mailbox.cmd_count(_pair_box(graph), asked) == {"count": 7}


def test_the_pair_invites_the_main_account_alone():
    graph = _PairCalendar()
    assert live_mailbox.cmd_invite(_pair_box(graph), _asked()) == {"invited": True}
    assert graph.posted == ["/v1.0/me/events"]
    (body,) = graph.bodies
    assert body["subject"] == _MARKER
    assert [a["emailAddress"]["address"] for a in body["attendees"]] == [MAIN]


def test_the_pair_invites_at_the_hour_asked():
    """A window of the calendar can then hold one invitation and not another (7b-2 step 4)."""
    graph = _PairCalendar()
    live_mailbox.cmd_invite(_pair_box(graph), _asked(hour=18))
    (body,) = graph.bodies
    assert body["start"]["dateTime"][11:] == "18:00:00"
    assert body["end"]["dateTime"][11:] == "18:30:00"
    assert "recurrence" not in body


def test_the_pair_invites_to_a_daily_series_with_one_invitation():
    """Ten meetings to answer for one send, and one cancellation takes them all back."""
    graph = _PairCalendar()
    live_mailbox.cmd_invite(_pair_box(graph), _asked(daily=10))
    (body,) = graph.bodies
    assert [a["emailAddress"]["address"] for a in body["attendees"]] == [MAIN]
    assert body["recurrence"]["pattern"] == {"type": "daily", "interval": 1}
    ends = body["recurrence"]["range"]
    assert (ends["type"], ends["numberOfOccurrences"]) == ("numbered", 10)
    assert ends["startDate"] == body["start"]["dateTime"][:10]


@pytest.mark.parametrize(
    "asked", [_asked(marker=""), _asked(marker="Lunch"), _asked(allow_send=False)]
)
@pytest.mark.parametrize("command", ["invite", "cancel-invite"])
def test_the_pair_sends_nothing_unmarked_or_uncounted(command, asked):
    graph = _PairCalendar([_pairs_event(MAIN)] if command == "cancel-invite" else [])
    with pytest.raises(live_mailbox.Refused):
        live_mailbox.COMMANDS[command](_pair_box(graph), asked)
    assert graph.posted == []


def test_the_pair_invites_once_per_marker():
    graph = _PairCalendar([_pairs_event(MAIN)])
    with pytest.raises(live_mailbox.Refused, match="already"):
        live_mailbox.cmd_invite(_pair_box(graph), _asked())
    assert graph.posted == []


def test_the_pair_cancels_its_own_marked_meeting():
    graph = _PairCalendar([_pairs_event(MAIN), _pairs_event(MAIN, id="e2", subject="Lunch")])
    assert live_mailbox.cmd_cancel_invite(_pair_box(graph), _asked()) == {"cancelled": True}
    assert graph.posted == ["/v1.0/me/events/e1/cancel"]


@pytest.mark.parametrize(
    "events",
    [
        [],
        [_pairs_event(MAIN), _pairs_event(MAIN, id="e2")],
        [_pairs_event(MAIN, isOrganizer=False)],
        [_pairs_event(MAIN, isCancelled=True)],
        [_pairs_event(STRANGER)],
        [_pairs_event(MAIN, STRANGER)],
        [_pairs_event()],
    ],
    ids=["none", "two", "invited-to", "cancelled", "stranger", "one-more", "nobody"],
)
def test_the_pair_cancels_nothing_else(events):
    graph = _PairCalendar(events)
    with pytest.raises(live_mailbox.Refused):
        live_mailbox.cmd_cancel_invite(_pair_box(graph), _asked())
    assert graph.posted == []


# On 2026-12-17 Graph refused the pair's invitation with a 403 and the log held only the
# status. Whether Microsoft blocked its sending is in the body.

_SUSPENDED = {
    "error": {
        "code": "ErrorAccountSuspend",
        "message": f"Account suspended.\nFollow the instructions in {PAIR}'s Inbox.",
    }
}


def _helper(monkeypatch, capsys, response) -> str:
    """The last line of stderr when Graph answers the pair's invitation with ``response``."""

    def graph(request):
        return httpx.Response(200, json={"value": []}) if request.method == "GET" else response

    box = _pair_box(graph)
    monkeypatch.setattr(live_mailbox, "Mailbox", lambda role: box)
    asked = ["--as", "pair", "invite", "--marker", _MARKER, "--allow-send"]
    assert live_mailbox.main(asked) == 1
    said = capsys.readouterr()
    assert said.out == ""
    return said.err.strip().splitlines()[-1]


def test_a_refused_call_says_why_and_names_no_one(monkeypatch, capsys):
    last = _helper(monkeypatch, capsys, httpx.Response(403, json=_SUSPENDED))
    assert last.startswith("Graph answered 403, ErrorAccountSuspend: Account suspended. Follow")
    assert "@" not in last


@pytest.mark.parametrize("body", [b"", b"<html>", b"[]", b'{"error": "no"}'])
def test_a_refused_call_with_no_reason_says_so(monkeypatch, capsys, body):
    last = _helper(monkeypatch, capsys, httpx.Response(403, content=body))
    assert last == "Graph answered 403, no reason given"


def test_the_helpers_own_source_is_not_read_as_a_lock():
    """pytest prints ``run`` when it raises, and the evals repo's guard reads the log."""
    assert live_mailbox.LOCKED not in inspect.getsource(live_mailbox.run)


# ── A `$batch` the guard cannot read (review of 5cb439b, r7, S1, N1, N4) ──
#
# A batch is judged by its sub-requests, so one whose body Python reads differently from
# Graph, or not at all, could carry anything: a trailing comma or a comment Graph's
# parser may forgive, a key written twice (Python keeps the last copy), a path whose
# segments still encoded after one decoding, a method named twice. Every guard that
# looks inside a batch refuses one before it leaves.

_DELETE = '{"id": "1", "method": "DELETE", "url": "/me/events/e1"}'
_READ = '{"id": "2", "method": "GET", "url": "/me/messages/m1"}'


def _to(address: str) -> str:
    return f'"toRecipients": [{{"emailAddress": {{"address": "{address}"}}}}]'


_UNREADABLE_BATCHES = {
    "trailing-comma": f'{{"requests": [{_DELETE},]}}',
    "comment": f'{{"requests": [/* x */ {_DELETE}]}}',
    "single-quotes": "{'requests': [" + _DELETE.replace('"', "'") + "]}",
    "repeated-key": f'{{"requests": [{_DELETE}], "requests": [{_READ}]}}',
    "repeated-key-other-case": f'{{"requests": [{_DELETE}], "Requests": [{_READ}]}}',
    "repeated-method": '{"requests": [{"id": "1", "method": "DELETE", "method": "GET", '
    '"url": "/me/events/e1"}]}',
    # The pair last: Python would read only that copy, and Graph may read the first.
    "repeated-recipients": '{"requests": [{"id": "1", "method": "POST", "url": "/me/sendMail", '
    f'"body": {{"message": {{{_to(STRANGER)}, {_to(PAIR)}}}}}}}]}}',
    "top-level-array": f"[{_DELETE}]",
    "requests-an-object": f'{{"requests": {_DELETE}}}',
    "no-requests": f'{{"value": [{_DELETE}]}}',
    "no-sub-requests": '{"requests": []}',
    "a-sub-request-not-an-object": '{"requests": ["DELETE /me/events/e1"]}',
    "no-method": '{"requests": [{"id": "1", "url": "/me/events/e1"}]}',
    "no-url": '{"requests": [{"id": "1", "method": "DELETE"}]}',
    "method-not-a-string": '{"requests": [{"id": "1", "method": ["DELETE"], '
    '"url": "/me/events/e1"}]}',
    "method-override": '{"requests": [{"id": "1", "method": "GET", "url": "/me/events/e1", '
    '"headers": {"X-HTTP-Method-Override": "DELETE"}}]}',
    "encoded-twice": '{"requests": [{"id": "1", "method": "DELETE", "url": "/me/%2565vents/e1"}]}',
    "empty": "",
    "plain-text": "DELETE /me/events/e1",
}


def _tier(name: str):
    if name == "live":
        return ReadOnly(tier="live")
    if name == "live_write":
        return NeverSends(tier="live_write")
    guard = SendGuard(pair=PAIR, budget=1)
    guard.reserve(1)
    return guard


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize("tier", ["live", "live_write", "live_send"])
@pytest.mark.parametrize("body", _UNREADABLE_BATCHES.values(), ids=_UNREADABLE_BATCHES.keys())
async def test_a_batch_the_guard_cannot_read_never_leaves(client, tier, body):
    graph = _Looks((200, {}), write=(200, {"responses": []}))
    guard = _tier(tier)
    if tier == "live":
        refused = pytest.raises(WriteRefused, match="live is read-only")
    else:
        refused = pytest.raises(SendRefused, match="could not read this \\$batch")
    with refused:
        await _through(client, graph, guard, "POST", f"{GRAPH}/$batch", content=body.encode())
    assert graph.seen == []
    assert getattr(guard, "used", 0) == 0


@pytest.mark.parametrize("client", _CLIENTS)
@pytest.mark.parametrize("tier", ["live", "live_write", "live_send"])
async def test_a_batch_written_as_json_dumps_writes_it_still_goes(client, tier):
    """What `tools/batch.py` and the intent transport send: `json.dumps` of a dict, ids
    quoted once. Reads pass every tier; a message move passes the writing tiers."""
    reads = {"requests": [json.loads(_READ), {"id": "3", "method": "GET", "url": "/me/events/e1"}]}
    moves = {
        "requests": [
            {"id": "1", "method": "POST", "url": "/me/messages/AAMk-a_b%3D/move", "body": {}},
            {"id": "2", "method": "PATCH", "url": "/me/messages/AAMk-a_b%3D", "body": {}},
        ]
    }
    for batch in (reads, moves) if tier != "live" else (reads,):
        graph = _Looks((200, {}), write=(200, {"responses": []}))
        content = json.dumps(batch).encode()
        await _through(client, graph, _tier(tier), "POST", f"{GRAPH}/$batch", content=content)
        assert graph.methods == ["POST"]


# ── What the send tier writes to its log (review of 2f665e4, S3) ──────────


def test_a_sends_answer_is_logged_without_graphs_own_words():
    """`test_live_intent_send._answer`: Exchange's recipient errors can name the
    recipient, so only the guard's own refusal, which names roles and never an address,
    is logged as text. Any other error is its class, HTTP status and Graph's code."""
    from outlook_mcp.errors import GraphAPIError
    from tests.test_live_intent_send import _answer

    assert _answer({"status": "sent"}) == "sent"
    refusal = "Refused before it left: send a draft names no recipient."
    assert _answer(SendRefused(f"{refusal}\nmore")) == f"SendRefused: {refusal}"
    graph = GraphAPIError(400, "ErrorInvalidRecipients", f"Recipient {STRANGER} is invalid.")
    assert _answer(graph) == "GraphAPIError 400 ErrorInvalidRecipients"
    assert _answer(RuntimeError(f"no route to {STRANGER}")) == "RuntimeError"
