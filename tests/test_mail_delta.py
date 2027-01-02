"""Tests for mail delta tool."""

from unittest.mock import AsyncMock, MagicMock, patch

import pytest

from outlook_mcp.tools.mail_delta import _format_message_delta, list_inbox_delta

# What Graph's cursors for this tool actually look like. A cursor is checked
# against the tool's own endpoint, so a made-up path is refused like any other
# foreign one; each fixture below is this endpoint plus a token naming the page.
DELTA = "https://graph.microsoft.com/v1.0/me/mailFolders('INBOX')/messages/delta"

# ── Helpers ──────────────────────────────────────────────────────────


def _raw_message(**overrides) -> dict:
    """Build a raw Graph JSON message dict (the wire shape)."""
    base = {
        "id": "AAMkAG123=",
        "subject": "Test Subject",
        "from": {"emailAddress": {"address": "sender@test.com", "name": "Sender"}},
        "receivedDateTime": "2026-05-21T10:00:00Z",
        "isRead": False,
        "importance": "normal",
        "bodyPreview": "Preview text",
        "hasAttachments": False,
        "categories": [],
        "flag": {"flagStatus": "notFlagged"},
        "conversationId": "conv123",
        "inferenceClassification": "focused",
    }
    base.update(overrides)
    return base


def _mock_graph_client():
    """Build a minimal graph_client that delta tools accept.

    Delta tools need ``.sdk_client`` (used by ``resolve_folder_id`` on
    the first call only) and ``.credential`` (used to mint raw bearer
    tokens for the httpx call).
    """
    client = MagicMock()
    client.credential = MagicMock()
    return client


def _patch_resolve(folder_id: str = "INBOX_ID"):
    return patch(
        "outlook_mcp.tools.mail_delta.resolve_folder_id",
        new=AsyncMock(return_value=folder_id),
    )


def _http_response(body: dict, status: int = 200):
    """Mock an httpx.Response with .json() and .raise_for_status()."""
    r = MagicMock()
    r.status_code = status
    r.json = MagicMock(return_value=body)
    r.raise_for_status = MagicMock()
    return r


def _async_client_with(responses):
    """Patch httpx.AsyncClient so its .get() walks a queue of responses."""
    responses = list(responses)

    async def fake_get(url, headers=None):
        return responses.pop(0)

    fake_client = MagicMock()
    fake_client.get = AsyncMock(side_effect=fake_get)
    fake_client.__aenter__ = AsyncMock(return_value=fake_client)
    fake_client.__aexit__ = AsyncMock(return_value=False)

    return patch(
        "outlook_mcp.tools._delta.httpx.AsyncClient",
        return_value=fake_client,
    ), fake_client


# ── Formatter ────────────────────────────────────────────────────────


class TestFormatMessageDelta:
    def test_maps_basic_fields(self):
        out = _format_message_delta(_raw_message())
        assert out["id"] == "AAMkAG123="
        assert out["subject"] == "Test Subject"
        assert out["from_email"] == "sender@test.com"
        assert out["from_name"] == "Sender"
        assert out["is_read"] is False
        assert out["importance"] == "normal"
        assert out["flag"] == "notFlagged"
        assert out["conversation_id"] == "conv123"
        assert out["classification"] == "focused"

    def test_missing_from_node(self):
        out = _format_message_delta(_raw_message(**{"from": None}))
        assert out["from_email"] == ""
        assert out["from_name"] == ""

    def test_missing_subject(self):
        out = _format_message_delta(_raw_message(subject=None))
        assert out["subject"] == "(no subject)"


# ── First call ───────────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_first_call_returns_messages_and_delta_token():
    body = {
        "value": [_raw_message(id="m1"), _raw_message(id="m2")],
        "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/mailFolders('INBOX')/messages/delta?$deltatoken=abc",
    }
    patch_client, _ = _async_client_with([_http_response(body)])
    with _patch_resolve(), patch_client:
        result = await list_inbox_delta(_mock_graph_client(), folder="inbox", page_size=50)

    assert len(result["messages"]) == 2
    assert result["messages"][0]["id"] == "m1"
    assert all(m["is_deleted"] is False for m in result["messages"])
    assert result["delta_token"] == body["@odata.deltaLink"]
    assert result["has_more"] is False


# ── Subsequent call with delta_token ─────────────────────────────────


@pytest.mark.asyncio
async def test_subsequent_call_uses_delta_token_as_url():
    prior_token = (
        "https://graph.microsoft.com/v1.0/me/mailFolders('INBOX')/messages/delta?$deltatoken=abc"
    )
    new_delta = (
        "https://graph.microsoft.com/v1.0/me/mailFolders('INBOX')/messages/delta?$deltatoken=def"
    )
    body = {
        "value": [_raw_message(id="changed1", subject="Updated")],
        "@odata.deltaLink": new_delta,
    }
    patch_client, fake_client = _async_client_with([_http_response(body)])
    with _patch_resolve(), patch_client:
        # resolve_folder_id should NOT be called on a delta-token call
        result = await list_inbox_delta(
            _mock_graph_client(), folder="inbox", delta_token=prior_token
        )

    # The delta_token URL was used verbatim
    called_url = fake_client.get.call_args.args[0]
    assert called_url == prior_token

    assert len(result["messages"]) == 1
    assert result["messages"][0]["subject"] == "Updated"
    assert result["delta_token"] == new_delta
    assert result["has_more"] is False


# ── Safety cap ───────────────────────────────────────────────────────


@pytest.mark.asyncio
async def test_cap_reached_returns_nextlink_and_has_more():
    """200 messages with page_size=50 → cap=200 hit exactly; nextLink returned."""
    page = lambda i, link: {  # noqa: E731
        "value": [_raw_message(id=f"m{i * 50 + n}") for n in range(50)],
        "@odata.nextLink": link,
    }
    # Cap is page_size * 4 = 200; deliver 4 nextLink pages of 50 each, the
    # last one also a nextLink so the cap triggers.
    responses = [
        _http_response(page(0, f"{DELTA}?$skiptoken=page2")),
        _http_response(page(1, f"{DELTA}?$skiptoken=page3")),
        _http_response(page(2, f"{DELTA}?$skiptoken=page4")),
        _http_response(page(3, f"{DELTA}?$skiptoken=page5")),
    ]
    patch_client, fake_client = _async_client_with(responses)
    with _patch_resolve(), patch_client:
        result = await list_inbox_delta(_mock_graph_client(), folder="inbox", page_size=50)

    assert len(result["messages"]) == 200
    assert result["has_more"] is True
    assert result["delta_token"] == f"{DELTA}?$skiptoken=page5"
    # 4 HTTP calls total — the 4th came back with a nextLink that we hand
    # to the caller instead of following.
    assert fake_client.get.await_count == 4


# ── Final page reached after several pages ───────────────────────────


@pytest.mark.asyncio
async def test_follows_nextlink_until_deltalink():
    """Two nextLink pages then a deltaLink — should follow both, return deltaLink."""
    responses = [
        _http_response(
            {
                "value": [_raw_message(id="m1")],
                "@odata.nextLink": f"{DELTA}?$skiptoken=p2",
            }
        ),
        _http_response(
            {
                "value": [_raw_message(id="m2")],
                "@odata.deltaLink": f"{DELTA}?$skiptoken=delta-final",
            }
        ),
    ]
    patch_client, fake_client = _async_client_with(responses)
    with _patch_resolve(), patch_client:
        result = await list_inbox_delta(_mock_graph_client(), folder="inbox", page_size=50)

    assert len(result["messages"]) == 2
    assert result["delta_token"] == f"{DELTA}?$skiptoken=delta-final"
    assert result["has_more"] is False
    assert fake_client.get.await_count == 2


# ── Tombstones (@removed) ────────────────────────────────────────────


@pytest.mark.asyncio
async def test_removed_item_collapses_to_id_only():
    body = {
        "value": [
            _raw_message(id="m1"),
            {"id": "m2-deleted", "@removed": {"reason": "deleted"}},
        ],
        "@odata.deltaLink": f"{DELTA}?$skiptoken=delta",
    }
    patch_client, _ = _async_client_with([_http_response(body)])
    with _patch_resolve(), patch_client:
        result = await list_inbox_delta(_mock_graph_client())

    assert result["messages"][0] == {**result["messages"][0], "is_deleted": False}
    tomb = result["messages"][1]
    assert tomb == {"id": "m2-deleted", "is_deleted": True}
    # No other fields on a tombstone — agents shouldn't see stale data.
    assert set(tomb.keys()) == {"id", "is_deleted"}


# ── No changes (empty value, only deltaLink) ─────────────────────────


@pytest.mark.asyncio
async def test_no_changes_returns_empty_list_and_delta_token():
    body = {
        "value": [],
        "@odata.deltaLink": f"{DELTA}?$skiptoken=delta-same",
    }
    patch_client, _ = _async_client_with([_http_response(body)])
    with _patch_resolve(), patch_client:
        result = await list_inbox_delta(
            _mock_graph_client(), delta_token=f"{DELTA}?$skiptoken=prior-delta"
        )

    assert result["messages"] == []
    assert result["delta_token"] == f"{DELTA}?$skiptoken=delta-same"
    assert result["has_more"] is False


@pytest.mark.asyncio
async def test_no_links_at_all_returns_none_token():
    """If Graph returns neither nextLink nor deltaLink, hand back None."""
    body = {"value": []}
    patch_client, _ = _async_client_with([_http_response(body)])
    with _patch_resolve(), patch_client:
        result = await list_inbox_delta(_mock_graph_client())

    assert result["messages"] == []
    assert result["delta_token"] is None
    assert result["has_more"] is False


# ── Bootstrap window (outlook_changes_since) ────────────────────────


@pytest.mark.asyncio
async def test_received_since_asks_graph_for_that_window_only():
    """The digest's first sync: Graph filters, rather than sending the whole folder.

    `receivedDateTime ge` is the one `$filter` message delta accepts. Graph
    encodes it into the nextLink and deltaLink, so the rest of the round, and
    every later round, stay inside it without being asked again. It is
    percent-encoded: `require_graph_url` refuses a URL with a space in it.
    """
    from datetime import datetime, timedelta, timezone

    body = {"value": [], "@odata.deltaLink": f"{DELTA}?$deltatoken=abc"}
    patch_client, fake_client = _async_client_with([_http_response(body)])
    since = datetime(2026, 5, 21, 8, 0, tzinfo=timezone(timedelta(hours=2)))
    with _patch_resolve(), patch_client:
        await list_inbox_delta(_mock_graph_client(), page_size=50, received_since=since)

    url = fake_client.get.call_args.args[0]
    headers = fake_client.get.await_args.kwargs["headers"]
    assert url == (
        "https://graph.microsoft.com/v1.0/me/mailFolders/INBOX_ID/messages/delta"
        "?$filter=receivedDateTime%20ge%202026-05-21T06:00:00Z"
    )
    assert "$top" not in url
    assert headers["Prefer"] == "odata.maxpagesize=50"


@pytest.mark.asyncio
async def test_received_since_is_not_added_to_a_cursor():
    """A cursor already carries the filter of the round it belongs to."""
    from datetime import datetime, timezone

    prior = f"{DELTA}?$deltatoken=abc"
    body = {"value": [], "@odata.deltaLink": f"{DELTA}?$deltatoken=def"}
    patch_client, fake_client = _async_client_with([_http_response(body)])
    with _patch_resolve(), patch_client:
        await list_inbox_delta(
            _mock_graph_client(),
            delta_token=prior,
            received_since=datetime(2026, 5, 21, tzinfo=timezone.utc),
        )

    assert fake_client.get.call_args.args[0] == prior


class TestCompression:
    @pytest.mark.asyncio
    async def test_delta_get_requests_gzip(self):
        """Delta pages are large and highly compressible; polling agents refetch constantly."""
        body = {"value": [], "@odata.deltaLink": f"{DELTA}?$deltatoken=abc"}
        patch_client, fake_client = _async_client_with([_http_response(body)])
        with _patch_resolve(), patch_client:
            await list_inbox_delta(_mock_graph_client(), folder="inbox", page_size=50)

        headers = fake_client.get.await_args.kwargs["headers"]
        assert headers["Accept-Encoding"] == "gzip"


class TestPageSizing:
    @pytest.mark.asyncio
    async def test_initial_delta_uses_maxpagesize_header_without_top(self):
        """$top caps total items returned by Graph on /messages/delta; Prefer sizes pages."""
        body = {"value": [_raw_message(id="m1")], "@odata.deltaLink": f"{DELTA}?$deltatoken=abc"}
        patch_client, fake_client = _async_client_with([_http_response(body)])
        with _patch_resolve(), patch_client:
            await list_inbox_delta(_mock_graph_client(), folder="inbox", page_size=25)

        url = fake_client.get.call_args.args[0]
        headers = fake_client.get.await_args.kwargs["headers"]
        assert url == "https://graph.microsoft.com/v1.0/me/mailFolders/INBOX_ID/messages/delta"
        assert "$top" not in url
        assert headers["Prefer"] == "odata.maxpagesize=25"

    @pytest.mark.asyncio
    async def test_maxpagesize_combines_with_immutable_id_preference(self, monkeypatch):
        """With intent tools loaded, Prefer carries both odata.maxpagesize and IdType."""
        from outlook_mcp.intents import ids

        monkeypatch.setattr(ids, "IMMUTABLE_IDS", True)
        body = {"value": [], "@odata.deltaLink": f"{DELTA}?$deltatoken=abc"}
        patch_client, fake_client = _async_client_with([_http_response(body)])
        with _patch_resolve(), patch_client:
            await list_inbox_delta(_mock_graph_client(), folder="inbox", page_size=40)

        headers = fake_client.get.await_args.kwargs["headers"]
        parts = [p.strip() for p in headers["Prefer"].split(",")]
        assert "odata.maxpagesize=40" in parts
        assert 'IdType="ImmutableId"' in parts
