"""``meeting``: a mail read says when a message is an invitation, and to what.

The 7b-2 eval's S736 ("I can't make trivia. Let Jordan know."): the message was an
invitation to a weekly series, but neither the search nor the opened message said so,
and agents wrote a reply about one evening without asking which. The rows here carry
what Graph gave for that message on 2026-12-21 (``test_live_meeting_mail.py``).
"""

from __future__ import annotations

import pytest
from kiota_serialization_json.json_parse_node import JsonParseNode
from msgraph.generated.models.message import Message

from outlook_mcp.intents import coverage, envelope, ids, transport
from outlook_mcp.intents.brief import MESSAGE_SELECT as BRIEF_SELECT
from outlook_mcp.intents.coverage import COVERAGE_MAX
from outlook_mcp.intents.flags import F1_SHOWN_SELECT
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.resolver import MESSAGE_SELECT
from outlook_mcp.meeting_mail import MEETING_SELECT, meeting_of_row
from outlook_mcp.tools import mail_read
from tests import test_intent_brief as brief
from tests import test_intent_catch_up as catch_up
from tests.intent_fakes import FakeGraph, Mailbox, auth_header, letter, received
from tests.test_intent_find import run

REQUEST = "#microsoft.graph.eventMessageRequest"
TO_A_SERIES = {
    "@odata.type": REQUEST,
    "meetingMessageType": "meetingRequest",
    "type": "seriesMaster",
}
ASK_WHICH = "ask whether they mean one day or all"
ON_THE_CALENDAR = "Answer an invitation on the calendar, not by email."


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    return graph


def trivia(**meeting) -> Mailbox:
    row = received("m1", "jordan@example.com", "Thursday trivia", folder="inbox-id")
    return Mailbox(sent=[letter(["jordan@example.com"])], received=[{**row, **meeting}])


# ── What Graph's types say ────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("message_type", "what"),
    [
        ("meetingRequest", "invitation"),
        ("meetingCancelled", "cancellation"),
        ("meetingAccepted", "accepted"),
        ("meetingTenativelyAccepted", "tentative"),
        ("meetingTentativelyAccepted", "tentative"),
        ("meetingDeclined", "declined"),
    ],
)
@pytest.mark.parametrize(
    ("event_type", "of"),
    [
        ("singleInstance", "one_meeting"),
        ("seriesMaster", "series"),
        ("occurrence", "one_day_of_series"),
        ("exception", "one_day_of_series"),
    ],
)
def test_each_kind_of_meeting_email_is_named(message_type, what, event_type, of):
    row = {"meetingMessageType": message_type, "type": event_type}
    assert meeting_of_row(row) == {"what": what, "of": of}


@pytest.mark.parametrize(
    "row",
    [
        {},
        {"@odata.type": "#microsoft.graph.message", "subject": "Accepted: lunch"},
        {"meetingMessageType": None, "type": None},
        {"meetingMessageType": "none"},
        {"meetingMessageType": "somethingNew", "type": "seriesMaster"},
        {"type": "seriesMaster"},
    ],
)
def test_ordinary_or_unknown_mail_is_not_called_a_meeting(row):
    assert meeting_of_row(row) is None


def test_a_read_that_did_not_ask_still_knows_an_invitation_but_not_to_what():
    assert meeting_of_row({"@odata.type": REQUEST}) == {"what": "invitation"}
    assert meeting_of_row({**TO_A_SERIES, "type": "somethingNew"}) == {"what": "invitation"}


# ── The opened message ────────────────────────────────────────────────────

_RAW = {"id": "m1", "subject": "Thursday trivia", "bodyPreview": "We need a fifth."}


def _both(raw: dict, *, concise: bool = False) -> list[dict]:
    """The two read paths' answer for one message: the SDK's, then ``$batch``'s."""
    message = JsonParseNode(raw).get_object_value(Message)
    return [
        mail_read._format_read_message_from_sdk(message, "text", concise, None, False),
        mail_read._format_read_message_from_raw(raw, "text", concise, False),
    ]


@pytest.mark.parametrize("concise", [False, True])
def test_an_opened_invitation_says_it_is_one_and_that_it_is_a_series(concise):
    for shown in _both({**_RAW, **TO_A_SERIES}, concise=concise):
        assert shown["meeting"] == {"what": "invitation", "of": "series"}


def test_an_opened_letter_has_no_meeting_field():
    for shown in _both({**_RAW, "@odata.type": "#microsoft.graph.message"}):
        assert "meeting" not in shown


# ── Every read that shows it asks for it ──────────────────────────────────


@pytest.mark.parametrize(
    "select", [MESSAGE_SELECT, BRIEF_SELECT, F1_SHOWN_SELECT, mail_read._SENDER_AUTH_SELECT]
)
def test_every_read_that_shows_the_field_asks_for_it(select):
    assert set(MEETING_SELECT.split(",")) <= set(select.split(","))
    assert all(field.strip() == field and field for field in select.split(","))


# ── outlook_find ──────────────────────────────────────────────────────────


async def test_find_says_an_invitation_is_to_a_series_and_to_ask_which(fake):
    env = await run(fake, trivia(**TO_A_SERIES), kind="message", words="trivia")

    (item,) = env["sections"][0]["items"]
    assert item["meeting"] == {"what": "invitation", "of": "series"}
    assert ON_THE_CALENDAR in env["coverage"] and ASK_WHICH in env["coverage"]


async def test_a_listing_says_so_too(fake):
    env = await run(fake, trivia(**TO_A_SERIES), kind="message", words=None)

    assert env["sections"][0]["items"][0]["meeting"]["of"] == "series"
    assert ASK_WHICH in env["coverage"]


async def test_an_invitation_to_one_meeting_asks_nothing_about_days(fake):
    one = {**TO_A_SERIES, "type": "singleInstance"}
    env = await run(fake, trivia(**one), kind="message", words="trivia")

    assert ON_THE_CALENDAR in env["coverage"] and ASK_WHICH not in env["coverage"]


@pytest.mark.parametrize(
    "meeting",
    [{}, {**TO_A_SERIES, "@odata.type": None, "meetingMessageType": "meetingCancelled"}],
    ids=["a letter", "a cancellation"],
)
async def test_other_mail_gets_no_advice_about_answering(fake, meeting):
    env = await run(fake, trivia(**meeting), kind="message", words="trivia")

    assert "invitation" not in env["coverage"]


async def test_an_ordinary_message_costs_nothing_more(fake):
    env = await run(fake, trivia(), kind="message", words="trivia")

    assert "meeting" not in envelope.lighten(env)["sections"][0]["items"][0]


# ── Who sent it (review of #337) ──────────────────────────────────────────


def own_invitation() -> dict:
    """The organizer's copy in Sent Items, which Graph types as a request too (P-SI1)."""
    row = {**letter(["jordan@example.com"]), "receivedDateTime": "2026-11-20T10:00:00Z"}
    return {**row, "id": "own1", "subject": "Thursday trivia", **TO_A_SERIES}


@pytest.mark.parametrize("words", ["trivia", None], ids=["a search", "a listing"])
async def test_an_invitation_the_owner_sent_is_theirs_and_is_not_to_be_answered(fake, words):
    env = await run(fake, Mailbox(sent=[own_invitation()]), kind="message", words=words)

    (item,) = env["sections"][0]["items"]
    assert item["meeting"] == {"what": "invitation", "of": "series", "yours": True}
    assert "invitation" not in env["coverage"]


async def test_an_invitation_whose_sender_failed_a_check_gets_no_advice(fake):
    """Anyone can send one. It keeps its label and its warning."""
    row = received(
        "m1",
        "stranger@example.net",
        "Win a prize",
        folder="inbox-id",
        headers=auth_header("fail", "example.net"),
    )
    box = Mailbox(sent=[], received=[{**row, **TO_A_SERIES}])
    env = await run(fake, box, kind="message", words=None)

    (item,) = env["sections"][0]["items"]
    assert item["meeting"]["what"] == "invitation"
    assert "sender_failed" in [w["code"] for w in item["warnings"]]
    assert "invitation" not in env["coverage"]


# ── outlook_brief and outlook_catch_up ────────────────────────────────────


def _meetings(env: dict) -> list[dict]:
    return [i["meeting"] for s in env["sections"] for i in s["items"] if i.get("meeting")]


def _from_sam() -> dict:
    row = received("inv", brief.SAM, "Thursday trivia", when="2026-11-20T09:00:00Z")
    return {**row, **TO_A_SERIES}


@pytest.mark.parametrize("asked", [{"person": brief.SAM}, {"topic": "trivia"}], ids=str)
async def test_brief_says_so_and_says_to_ask_which(fake, asked):
    box = brief.mailbox()
    box.received.append(_from_sam())
    env = await brief.run(fake, box, **asked)

    assert {"what": "invitation", "of": "series"} in _meetings(env)
    assert ON_THE_CALENDAR in env["coverage"] and ASK_WHICH in env["coverage"]


async def test_brief_gives_no_advice_about_the_owners_own_invitation(fake):
    box = brief.mailbox()
    box.sent.append(own_invitation())
    env = await brief.run(fake, box, topic="trivia")

    assert {"what": "invitation", "of": "series", "yours": True} in _meetings(env)
    assert ON_THE_CALENDAR not in env["coverage"]


async def test_a_flagged_invitation_in_catch_up_says_it_is_to_a_series(fake):
    parts = catch_up.mailbox()
    parts[0].received.append({**_from_sam(), "flag": catch_up.flagged("2026-11-26")})
    env = await catch_up.run(fake, parts)

    assert {"what": "invitation", "of": "series"} in _meetings(env)
    assert ASK_WHICH in env["coverage"]


# ── The line's room ───────────────────────────────────────────────────────


async def test_a_crowded_line_gives_up_other_words_before_the_advice(fake):
    """Thirty letters each way, and the line is full of what was not read or listed."""
    box = brief.mailbox()
    for n in range(30):
        when = f"2026-11-{1 + n % 24:02d}T08:{n:02d}:00Z"
        box.received.append(
            received(f"x{n}", brief.SAM, f"Note {n}", conversation=f"cx{n}", when=when)
        )
        to = (brief.SAM, "Sam")
        box.sent.append(brief.sent_row(f"sx{n}", to, when, conversation=f"cs{n}"))
    box.received.append(
        {**received("inv", brief.SAM, "Trivia", when="2026-11-25T09:00:00Z"), **TO_A_SERIES}
    )
    env = await brief.run(fake, box, person=brief.SAM)

    assert {"what": "invitation", "of": "series"} in _meetings(env)
    assert ASK_WHICH in env["coverage"]
    assert len(env["coverage"]) <= COVERAGE_MAX


def _capped(sections: int, invitation: dict | None, monkeypatch) -> tuple[dict, coverage.Facts]:
    """An answer whose every section is capped, with a route to the rest of each."""
    monkeypatch.setattr(
        coverage, "not_read", lambda scope: "Not read: mail older than a year." if scope else ""
    )
    letter_item = {"kind": "message", "warnings": []}
    env = {
        "outcome": "answered",
        "understood": {},
        "partial": False,
        "sections": [
            {
                "name": f"section_{n}",
                "status": "ok",
                "count": 12,
                "items": [letter_item] * 4 + ([invitation] if invitation and n == 0 else []),
                "capped": True,
            }
            for n in range(sections)
        ],
    }
    facts = coverage.Facts(proven=True)
    facts.lead, facts.after = "Read", "Open a body only where a preview can't answer."
    facts.reads = [("your Inbox, Sent Items and flagged mail", ())]
    facts.scope = ["older"]
    return env, facts


FROM_A_STRANGER = {
    "kind": "message",
    "meeting": {"what": "invitation", "of": "series"},
    "warnings": [{"code": "first_time"}, {"code": "sender_unverified"}],
}


def _statuses(route_length: int):
    """A status whose routes are given up level by level, as ``coverage.status`` does."""
    routes = ["r" * route_length + ".", "h" * (route_length // 2) + ".", "Shown in part."]
    return lambda env, facts, level=0: routes[level]


@pytest.mark.parametrize("scope", [[], ["older"]], ids=["read-all", "not-all-read"])
def test_an_invitation_never_costs_the_line_what_says_what_is_missing(monkeypatch, scope):
    """The 1.39.0 security review: anyone can send an invitation, and near the cap the
    advice about it pushed out where the rest of a cut list is. Whatever the length, the
    line keeps the status and the Not read clause it has with no invitation shown."""
    kept = advised = 0
    for length in range(300, 640):
        monkeypatch.setattr(coverage, "status", _statuses(length))
        env, facts = _capped(3, None, monkeypatch)
        facts.scope = scope
        without = coverage._compose(env, facts)
        env, facts = _capped(3, FROM_A_STRANGER, monkeypatch)
        facts.scope = scope
        shown = coverage._compose(env, facts)

        assert len(shown) <= COVERAGE_MAX
        for level in range(3):
            said = _statuses(length)(None, None, level)
            assert (said in shown) == (said in without), length
        assert ("Not read:" in shown) == ("Not read:" in without), length
        kept += 1
        advised += ASK_WHICH in shown
    assert 0 < advised < kept  # it is given where there is room, and gives way where not


def test_the_advice_outlives_what_was_read_and_how_to_open_a_body(monkeypatch):
    env, facts = _capped(3, FROM_A_STRANGER, monkeypatch)
    monkeypatch.setattr(coverage, "status", lambda env, facts, level: "S" * 420)
    line = coverage._compose(env, facts)
    assert ASK_WHICH in line and "Not read:" in line and "S" * 420 in line
    assert "Open a body" not in line


def test_the_status_stays_when_even_the_advice_has_no_room(monkeypatch):
    invited = {"meeting": {"what": "invitation", "of": "series"}, "warnings": []}
    env = {"sections": [{"name": "messages", "status": "ok", "items": [invited]}]}
    monkeypatch.setattr(coverage, "settle_partial", lambda env, facts: None)
    monkeypatch.setattr(coverage, "not_read", lambda scope: "")
    monkeypatch.setattr(coverage, "status", lambda env, facts, level: "S" * (COVERAGE_MAX - 20))

    assert coverage._compose(env, coverage.Facts()) == "S" * (COVERAGE_MAX - 20)
