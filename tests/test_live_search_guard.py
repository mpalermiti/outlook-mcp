"""Exercise the live search guard's folder choice without mailbox credentials."""

import importlib.util
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, MagicMock

import pytest


@pytest.fixture
def guard():
    spec = importlib.util.spec_from_file_location(
        "search_query_guard", Path(__file__).with_name("test_live_query_shape.py")
    )
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.mark.asyncio
async def test_a_small_inbox_does_not_hide_a_populated_archive(guard, monkeypatch):
    monkeypatch.delenv("OUTLOOK_MCP_LIVE_SEARCH_FOLDER", raising=False)
    listing = AsyncMock(
        return_value={
            "folders": [
                {"id": "inbox-id", "total": 13},
                {"id": "archive-id", "total": 400},
                {"id": "sent-id", "total": 100},
            ]
        }
    )
    search = AsyncMock(
        return_value={
            "count": 275,
            "messages": [{"id": str(i)} for i in range(275)],
            "cursor": None,
            "incomplete": "Older matches may be missing",
        }
    )
    monkeypatch.setattr(guard, "list_folders", listing)
    monkeypatch.setattr(guard, "search_mail", search)
    client = _client_with_well_known({"deleteditems": "deleted-id", "junkemail": "junk-id"})
    try:
        await guard.test_a_search_graph_cut_short_says_so(SimpleNamespace(sdk_client=client))
    except pytest.skip.Exception as exc:
        pytest.fail(f"the populated archive must exercise the guard, not skip: {exc}")
    assert search.call_args.kwargs["folder"] == "archive-id"
    listing.assert_awaited_once_with(client)


def _client_with_well_known(ids: dict[str, str]) -> MagicMock:
    """A client whose `by_mail_folder_id(name).get()` answers each well-known folder's id;
    any other folder read fails the test."""
    client = MagicMock()

    def by_id(name):
        assert name in ids, f"the default pick read folder {name!r}"
        return SimpleNamespace(get=AsyncMock(return_value=SimpleNamespace(id=ids[name])))

    client.me.mail_folders.by_mail_folder_id.side_effect = by_id
    return client


@pytest.mark.asyncio
async def test_the_default_pick_skips_deleted_items_and_junk(guard, monkeypatch):
    """Deleted Items' totalItemCount counts deleted events, contacts and tasks too, which
    no mail search returns (the test account held 419 such items and no messages), and
    Junk is no folder to search either: the default pick passes over both."""
    monkeypatch.delenv("OUTLOOK_MCP_LIVE_SEARCH_FOLDER", raising=False)
    listing = AsyncMock(
        return_value={
            "folders": [
                {"id": "inbox-id", "total": 320},
                {"id": "deleted-id", "total": 419},
                {"id": "junk-id", "total": 900},
            ]
        }
    )
    search = AsyncMock(
        return_value={
            "count": 320,
            "messages": [{"id": str(i)} for i in range(320)],
            "cursor": None,
        }
    )
    monkeypatch.setattr(guard, "list_folders", listing)
    monkeypatch.setattr(guard, "search_mail", search)
    client = _client_with_well_known({"deleteditems": "deleted-id", "junkemail": "junk-id"})
    await guard.test_a_search_graph_cut_short_says_so(SimpleNamespace(sdk_client=client))
    assert search.call_args.kwargs["folder"] == "inbox-id"


@pytest.mark.asyncio
async def test_only_deleted_items_and_junk_populated_skips(guard, monkeypatch):
    """With every populated folder skipped, the test skips and says how to choose one."""
    monkeypatch.delenv("OUTLOOK_MCP_LIVE_SEARCH_FOLDER", raising=False)
    listing = AsyncMock(
        return_value={
            "folders": [
                {"id": "inbox-id", "total": 93},
                {"id": "deleted-id", "total": 419},
            ]
        }
    )
    search = AsyncMock()
    monkeypatch.setattr(guard, "list_folders", listing)
    monkeypatch.setattr(guard, "search_mail", search)
    client = _client_with_well_known({"deleteditems": "deleted-id", "junkemail": "junk-id"})
    with pytest.raises(pytest.skip.Exception, match="OUTLOOK_MCP_LIVE_SEARCH_FOLDER"):
        await guard.test_a_search_graph_cut_short_says_so(SimpleNamespace(sdk_client=client))
    search.assert_not_awaited()


@pytest.mark.asyncio
async def test_an_explicit_folder_can_reach_beyond_the_listing(guard, monkeypatch):
    monkeypatch.setenv("OUTLOOK_MCP_LIVE_SEARCH_FOLDER", "Chosen")
    resolve = AsyncMock(return_value="chosen-id")
    listing = AsyncMock()
    search = AsyncMock(
        return_value={
            "count": 275,
            "messages": [{"id": str(i)} for i in range(275)],
            "cursor": None,
            "incomplete": "Older matches may be missing",
        }
    )
    monkeypatch.setattr(guard, "resolve_folder_id", resolve)
    monkeypatch.setattr(guard, "list_folders", listing)
    monkeypatch.setattr(guard, "search_mail", search)
    client = MagicMock()
    client.me.mail_folders.by_mail_folder_id.return_value.get = AsyncMock(
        return_value=SimpleNamespace(total_item_count=400)
    )
    await guard.test_a_search_graph_cut_short_says_so(SimpleNamespace(sdk_client=client))
    resolve.assert_awaited_once_with(client, "Chosen")
    assert search.call_args.kwargs["folder"] == "chosen-id"
    listing.assert_not_awaited()
