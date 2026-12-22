"""Whether Outbox is recognized in a real mailbox, however it is named. Read-only.

Run with: scripts/live-tests.sh live (RELEASING.md 1b), against the project's
test accounts. Deselected by default, so the offline suite and CI never run them.

Without ``mail_send`` the classic tools refuse to put mail in Outbox, which they tell from
another folder by the id Graph gives each. Only Graph can say whether two reads of one
folder give one id. Every call here is refused before it writes, and the tier refuses
anything but a read before it leaves.
"""

from __future__ import annotations

import pytest
from kiota_abstractions.base_request_configuration import RequestConfiguration

from outlook_mcp.config import Config
from outlook_mcp.errors import PermissionDeniedError
from outlook_mcp.folder_resolver import (
    fetch_all_top_level_folders,
    resolve_target_folder,
)
from outlook_mcp.intents import ids
from outlook_mcp.permissions import CATEGORY_MAIL_DRAFTS, CATEGORY_MAIL_TRIAGE
from outlook_mcp.tools.mail_triage import move_message

pytestmark = [pytest.mark.live, pytest.mark.asyncio]

DRAFTS_ONLY = Config(
    client_id="test", allow_categories=[CATEGORY_MAIL_DRAFTS, CATEGORY_MAIL_TRIAGE]
)


@pytest.fixture(params=[False, True], ids=["default-ids", "immutable-ids"])
def client(request, monkeypatch):
    monkeypatch.setattr(ids, "IMMUTABLE_IDS", request.param)
    return request.getfixturevalue("real_graph_client").sdk_client


async def test_outbox_is_refused_by_name_by_id_and_as_a_listing_names_it(client):
    found = await client.me.mail_folders.by_mail_folder_id("outbox").get()
    listed = [f for f in await fetch_all_top_level_folders(client) if f.id == found.id]
    # The id it has when the other kind is asked for, should Graph spell a folder's two ways.
    immutable = RequestConfiguration()
    immutable.headers.add("Prefer", ids.IMMUTABLE_ID_PREFERENCE)
    other = await client.me.mail_folders.by_mail_folder_id("outbox").get(
        request_configuration=immutable
    )
    print("live observation: outbox listed", len(listed), "one spelling", other.id == found.id)
    names = ["outbox", found.id, other.id, *(f.display_name for f in listed)]
    for name in names:
        with pytest.raises(PermissionDeniedError, match="Outbox"):
            await move_message(client, "AAMkAG123=", name, config=DRAFTS_ONLY)


async def test_no_other_folder_is_taken_for_it(client):
    outbox = await client.me.mail_folders.by_mail_folder_id("outbox").get()
    others = [f for f in await fetch_all_top_level_folders(client) if f.id != outbox.id]
    assert others
    for folder in others[:4]:
        kept = await resolve_target_folder(client, folder.id, DRAFTS_ONLY, "outlook_move_message")
        assert kept == folder.id
