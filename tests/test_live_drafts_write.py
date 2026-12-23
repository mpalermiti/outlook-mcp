"""Write-tier live guards for drafts in a thread: is the body where Outlook puts a reply?

The mock and wire tests prove what we send. Only Graph can say where a reply draft's
text ends up and what happens to the quoted original: ``comment`` on createReply joins
a multi-line text's lines with spaces on an HTML message, and ``message.body`` replaces
the quote (checked against an Exchange Online mailbox). So these create real reply and
forward drafts of recent Inbox messages, read each back, and delete it. One more class
checks that a draft's result names the draft it made: its saved subject and its Outlook
on the web link (#268).

Nothing is sent: no test here calls a send, and every draft is deleted in a
``finally`` (``tests/test_live_tiers_never_send.py`` holds that line). Every draft,
new, reply or forward, is addressed to ``live.write.guard@example.com`` with
LIVE_WRITE_SUBJECT as its subject, replacing the sender and "RE:" subject Graph picks
for a reply, so no draft names a real correspondent and anything a crash leaks is
greppable in Drafts. Each test checks the draft Graph made carries both.

Creating a reply or forward draft marks the original as read: Exchange does that as
part of the create. The original's read state is put back after each test, so the
mailbox is left as it was found.

    scripts/live-tests.sh live_write -- tests/test_live_drafts_write.py
"""

from __future__ import annotations

import re
from contextlib import asynccontextmanager
from html.parser import HTMLParser

import pytest

from outlook_mcp.tools.mail_drafts import create_draft, delete_draft, update_draft
from tests.conftest import LIVE_WRITE_SUBJECT

pytestmark = [pytest.mark.live_write, pytest.mark.asyncio]

_BODY_OPEN_TAG = re.compile(r"<body\b[^>]*>", re.IGNORECASE)
# The rule Outlook draws above the quoted original's header block.
_QUOTE_SEPARATOR = re.compile(r"<hr\b", re.IGNORECASE)
_GUARD_TO = ["live.write.guard@example.com"]
_TEXT = f"{LIVE_WRITE_SUBJECT}\nsecond line\n\nsecond paragraph\n\n- item one\n- item two"
_HTML = (
    f"<p>{LIVE_WRITE_SUBJECT}<br>second line</p><p>second paragraph</p>"
    "<ul><li>item one</li><li>item two</li></ul>"
)


# The messages a test drafted a reply or forward from: (client, id, was it read).
_ORIGINALS: list[tuple[object, str, bool]] = []


@pytest.fixture(autouse=True)
async def _originals_keep_their_read_state():
    """Put back the read state a reply or forward draft took from its original."""
    yield
    from msgraph.generated.models.message import Message

    while _ORIGINALS:
        sdk, message_id, was_read = _ORIGINALS.pop()
        if not was_read:
            await sdk.me.messages.by_message_id(message_id).patch(Message(is_read=False))


async def _recent_inbox_message(sdk, content_type: str):
    """One of the 25 newest Inbox messages whose body is ``content_type``.

    Remembered, so `_originals_keep_their_read_state` can undo what drafting from
    it does to its read state.
    """
    from msgraph.generated.users.item.mail_folders.item.messages.messages_request_builder import (
        MessagesRequestBuilder,
    )

    from outlook_mcp.pagination import build_request_config

    config = build_request_config(
        MessagesRequestBuilder.MessagesRequestBuilderGetQueryParameters,
        {"$top": 25, "$select": "id,body,conversationId,isRead"},
    )
    page = await sdk.me.mail_folders.by_mail_folder_id("inbox").messages.get(
        request_configuration=config
    )
    for message in page.value or []:
        if (
            message.body
            and message.body.content_type
            and message.body.content_type.value == content_type
        ):
            _ORIGINALS.append((sdk, message.id, bool(message.is_read)))
            return message
    pytest.skip(f"None of the 25 newest Inbox messages has a {content_type} body")


@asynccontextmanager
async def _created(client, config, **kwargs):
    """A guard draft's create result; the draft is deleted on the way out."""
    created = await create_draft(
        client.sdk_client, to=_GUARD_TO, subject=LIVE_WRITE_SUBJECT, config=config, **kwargs
    )
    try:
        yield created
    finally:
        await delete_draft(client.sdk_client, created["draft_id"], config=config)


@asynccontextmanager
async def _draft(client, config, **kwargs):
    async with _created(client, config, **kwargs) as created:
        yield created["draft_id"]


async def _read(sdk, draft_id: str):
    from msgraph.generated.users.item.messages.item.message_item_request_builder import (
        MessageItemRequestBuilder,
    )

    from outlook_mcp.pagination import build_request_config

    config = build_request_config(
        MessageItemRequestBuilder.MessageItemRequestBuilderGetQueryParameters,
        {"$select": "body,isDraft,conversationId,subject,toRecipients,ccRecipients"},
    )
    return await sdk.me.messages.by_message_id(draft_id).get(request_configuration=config)


def _assert_addressed_to_the_guard(draft) -> None:
    """Ours, not Graph's: a reply would go to the original's sender, titled "RE: ..."."""
    assert [r.email_address.address for r in draft.to_recipients or []] == _GUARD_TO
    assert not draft.cc_recipients
    assert draft.subject == LIVE_WRITE_SUBJECT


class _TextRuns(HTMLParser):
    """Each run of text between two tags, entities decoded, minus style and script."""

    _NOT_SHOWN = {"style", "script"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.runs: list[str] = []
        self._not_shown = 0

    def handle_starttag(self, tag, attrs):
        if tag in self._NOT_SHOWN:
            self._not_shown += 1

    def handle_endtag(self, tag):
        if tag in self._NOT_SHOWN and self._not_shown:
            self._not_shown -= 1

    def handle_data(self, data):
        if not self._not_shown:
            self.runs.append(data)


# Zero-width and format characters: invisible, and Graph may add or drop them.
_INVISIBLE = dict.fromkeys(map(ord, "\u200b\u200c\u200d\u2060\ufeff\u034f"))


def _visible_text(html: str) -> str:
    """The characters a reader sees, whitespace and invisible characters removed.

    Graph rewrites a draft's HTML when it saves one (attribute order and quoting,
    inline styles, entities), most visibly in heavy marketing mail, so the quote's
    markup after our PATCH is not byte-for-byte the markup Graph quoted. Its text
    is, up to layout: Graph re-indents or joins markup between two tags, drops an
    empty inline element inside a word (``Sa<span></span>le``) and escapes a bare
    ``<``. So the runs are joined with nothing between them and every whitespace
    character is removed, and with them the zero-width and format characters.
    """
    parser = _TextRuns()
    parser.feed(html)
    parser.close()
    return "".join("".join(parser.runs).translate(_INVISIBLE).split())


def _first_difference(expected: str, actual: str) -> str:
    """Where two :func:`_visible_text` results part, with the text around it."""
    at = next(
        (i for i, (x, y) in enumerate(zip(expected, actual)) if x != y),
        min(len(expected), len(actual)),
    )
    start = max(at - 60, 0)
    return (
        f"first difference at visible character {at} of {len(expected)} "
        f"(kept: {len(actual)}; whitespace removed):\n"
        f"  quoted: {expected[start : at + 120]!r}\n"
        f"  kept:   {actual[start : at + 120]!r}"
    )


class TestThreadDraftBodies:
    @pytest.mark.parametrize("action", ["reply_to_message_id", "forward_message_id"])
    async def test_plain_text_on_an_html_message_keeps_its_layout_above_the_quote(
        self, real_graph_client, live_write_config, action
    ):
        sdk = real_graph_client.sdk_client
        source = (await _recent_inbox_message(sdk, "html")).id

        # The draft Graph makes with no text: its quote is the reference.
        async with _draft(
            real_graph_client, live_write_config, body="", **{action: source}
        ) as empty_id:
            quote = (await _read(sdk, empty_id)).body.content
        async with _draft(
            real_graph_client, live_write_config, body=_TEXT, **{action: source}
        ) as draft_id:
            draft = await _read(sdk, draft_id)

        quote_opening = _BODY_OPEN_TAG.search(quote)
        assert quote_opening is not None, "Graph's draft with no text has no <body> tag"
        assert _QUOTE_SEPARATOR.search(quote, quote_opening.end()), (
            "Graph's draft with no text has no <hr> above the quote, so there is no "
            "separator to check our text is above"
        )
        quoted_text = _visible_text(quote[quote_opening.end() :])
        assert quoted_text, "Graph's quote has no text, so there is nothing to check survived"

        assert draft.is_draft is True
        _assert_addressed_to_the_guard(draft)
        assert draft.body.content_type.value == "html"
        content = draft.body.content
        opening = _BODY_OPEN_TAG.search(content)
        assert opening is not None, "Graph's reply draft has no <body> tag"
        separator = _QUOTE_SEPARATOR.search(content, opening.end())
        assert separator is not None, "the draft lost the <hr> above the quote"
        # Our HTML as written, right after <body> and above the quote's separator.
        above = content[opening.end() : separator.start()]
        assert above.startswith(_HTML), above[:300]
        # The original quoted below it, with every word a reader sees. Not its markup
        # byte for byte: Graph normalises a draft's HTML when our PATCH saves it.
        kept_text = _visible_text(content[opening.end() + len(_HTML) :])
        assert kept_text == quoted_text, _first_difference(quoted_text, kept_text)

    async def test_plain_text_on_a_plain_text_message_stays_text_above_the_quote(
        self, real_graph_client, live_write_config
    ):
        sdk = real_graph_client.sdk_client
        source = await _recent_inbox_message(sdk, "text")

        async with _draft(
            real_graph_client, live_write_config, body="", reply_to_message_id=source.id
        ) as empty_id:
            quote = (await _read(sdk, empty_id)).body.content
        async with _draft(
            real_graph_client, live_write_config, body=_TEXT, reply_to_message_id=source.id
        ) as draft_id:
            draft = await _read(sdk, draft_id)

        assert draft.is_draft is True
        _assert_addressed_to_the_guard(draft)
        assert draft.conversation_id == source.conversation_id
        assert draft.body.content_type.value == "text"
        content = draft.body.content.replace("\r\n", "\n")
        assert content.startswith(_TEXT + "\n"), content[:300]
        assert content.endswith(quote.replace("\r\n", "\n").lstrip("\n"))


def _assert_names_the_draft(result: dict, subject: str) -> None:
    """The subject Graph saved (#268), and a link that opens the draft to edit (#292).

    The link is made from the ``/owa/?ItemID=`` one Graph gives, so this fails if Graph
    starts to give another form, which would come back as it is.
    """
    assert result["subject"] == subject
    link = result["web_link"]
    assert isinstance(link, str), link
    assert link.startswith("https://outlook.live.com/mail/deeplink/compose/"), link


class TestDraftResultsNameTheDraft:
    """#268: Graph fills ``subject`` and ``webLink`` where the result takes them from.

    The mocks prove both are asked for and passed on; only Graph can say they come
    back: on the answer to the create call, on the read-back of a draft made in a
    thread, and on the answer to an update's PATCH.
    """

    async def test_a_new_draft_and_its_update(self, real_graph_client, live_write_config):
        async with _created(real_graph_client, live_write_config, body="b") as created:
            _assert_names_the_draft(created, LIVE_WRITE_SUBJECT)

            renamed = f"{LIVE_WRITE_SUBJECT} (updated)"
            updated = await update_draft(
                real_graph_client.sdk_client,
                created["draft_id"],
                subject=renamed,
                config=live_write_config,
            )
            _assert_names_the_draft(updated, renamed)

    @pytest.mark.parametrize("action", ["reply_to_message_id", "forward_message_id"])
    async def test_a_thread_draft(self, real_graph_client, live_write_config, action):
        source = (await _recent_inbox_message(real_graph_client.sdk_client, "html")).id

        async with _created(
            real_graph_client, live_write_config, body="b", **{action: source}
        ) as created:
            _assert_names_the_draft(created, LIVE_WRITE_SUBJECT)
