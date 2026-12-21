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

from outlook_mcp.intents import envelope, ids, transport
from outlook_mcp.intents.brief import MESSAGE_SELECT as BRIEF_SELECT
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.resolver import MESSAGE_SELECT
from outlook_mcp.meeting_mail import MEETING_SELECT, meeting_of_row
from outlook_mcp.tools import mail_read
from tests.intent_fakes import FakeGraph, Mailbox, letter, received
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


@pytest.mark.parametrize("select", [MESSAGE_SELECT, BRIEF_SELECT, mail_read._SENDER_AUTH_SELECT])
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
