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
    # The whole tree, child folders included (review of #294, S5).
    listing.assert_awaited_once_with(client, recursive=True)


def _client_with_well_known(ids: dict[str, object]) -> MagicMock:
    """A client whose `by_mail_folder_id(name).get()` answers each well-known folder's id,
    or raises what ``ids`` holds for it; any other folder read fails the test."""
    client = MagicMock()

    def by_id(name):
        assert name in ids, f"the default pick read folder {name!r}"
        answer = ids[name]
        if isinstance(answer, BaseException):
            return SimpleNamespace(get=AsyncMock(side_effect=answer))
        return SimpleNamespace(get=AsyncMock(return_value=SimpleNamespace(id=answer)))

    client.me.mail_folders.by_mail_folder_id.side_effect = by_id
    return client


def _api_error(status: int) -> Exception:
    from kiota_abstractions.api_error import APIError

    error = APIError(f"status {status}")
    error.response_status_code = status
    return error


@pytest.mark.asyncio
async def test_a_child_folder_is_picked_and_deleted_items_subtree_never(guard, monkeypatch):
    """The largest folder anywhere in the tree, outside Deleted Items and Junk and
    everything below them."""
    monkeypatch.delenv("OUTLOOK_MCP_LIVE_SEARCH_FOLDER", raising=False)
    listing = AsyncMock(
        return_value={
            "folders": [
                {"id": "inbox-id", "total": 93, "parent_id": "root"},
                {"id": "travel-id", "total": 350, "parent_id": "inbox-id"},
                {"id": "deleted-id", "total": 419, "parent_id": "root"},
                {"id": "old-folder-id", "total": 900, "parent_id": "deleted-id"},
                {"id": "junk-id", "total": 950, "parent_id": "root"},
            ]
        }
    )
    search = AsyncMock(
        return_value={
            "count": 350,
            "messages": [{"id": str(i)} for i in range(350)],
            "cursor": None,
        }
    )
    monkeypatch.setattr(guard, "list_folders", listing)
    monkeypatch.setattr(guard, "search_mail", search)
    client = _client_with_well_known({"deleteditems": "deleted-id", "junkemail": "junk-id"})
    await guard.test_a_search_graph_cut_short_says_so(SimpleNamespace(sdk_client=client))
    assert search.call_args.kwargs["folder"] == "travel-id"


@pytest.mark.asyncio
async def test_a_failed_read_of_deleted_items_id_fails_rather_than_pick_it(guard, monkeypatch):
    """The old fallback: a throttled read of Deleted Items' id skipped nothing, and the
    test picked Deleted Items again. Only a 404 (no such folder) means nothing to skip."""
    monkeypatch.delenv("OUTLOOK_MCP_LIVE_SEARCH_FOLDER", raising=False)
    listing = AsyncMock(
        return_value={"folders": [{"id": "deleted-id", "total": 419, "parent_id": "root"}]}
    )
    search = AsyncMock()
    monkeypatch.setattr(guard, "list_folders", listing)
    monkeypatch.setattr(guard, "search_mail", search)
    throttled = _client_with_well_known({"deleteditems": _api_error(429), "junkemail": "junk-id"})
    with pytest.raises(Exception, match="status 429"):
        await guard.test_a_search_graph_cut_short_says_so(SimpleNamespace(sdk_client=throttled))
    search.assert_not_awaited()
    # A mailbox with no Junk folder has nothing there to skip.
    listing.return_value = {
        "folders": [
            {"id": "deleted-id", "total": 419, "parent_id": "root"},
            {"id": "inbox-id", "total": 320, "parent_id": "root"},
        ]
    }
    search.return_value = {
        "count": 320,
        "messages": [{"id": str(i)} for i in range(320)],
        "cursor": None,
    }
    no_junk = _client_with_well_known({"deleteditems": "deleted-id", "junkemail": _api_error(404)})
    await guard.test_a_search_graph_cut_short_says_so(SimpleNamespace(sdk_client=no_junk))
    assert search.call_args.kwargs["folder"] == "inbox-id"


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
    with pytest.raises(pytest.skip.Exception) as skipped:
        await guard.test_a_search_graph_cut_short_says_so(SimpleNamespace(sdk_client=client))
    # Said plainly: no folder is big enough, which one is biggest, and how to choose.
    said = str(skipped.value)
    assert "no mail folder outside Deleted Items and Junk holds more than 300" in said
    assert "inbox-id" in said and "93" in said and "OUTLOOK_MCP_LIVE_SEARCH_FOLDER" in said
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
