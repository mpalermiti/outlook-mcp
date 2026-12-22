"""Mail put in Outbox may be sent, so the classic tools need ``mail_send`` to put it there.

The 1.39.0 security review: with ``mail_drafts`` and ``mail_triage`` alone (the README's
draft-only policy), an agent could write a draft to anyone and move it to Outbox. Tidy and
undo already leave Outbox alone. Whether Outlook.com sends such a draft hasn't been
measured, so the refusal says "may".
"""

from __future__ import annotations

from types import SimpleNamespace
from unittest.mock import AsyncMock, MagicMock

import pytest
from kiota_abstractions.api_error import APIError

from outlook_mcp.config import Config
from outlook_mcp.errors import PermissionDeniedError, ReadOnlyError
from outlook_mcp.tools.batch import batch_triage
from outlook_mcp.tools.mail_rules import create_rule, update_rule
from outlook_mcp.tools.mail_thread import copy_message
from outlook_mcp.tools.mail_triage import move_message

pytestmark = pytest.mark.asyncio

OUTBOX_ID = "AQMkOutbox" + "o" * 60 + "="
OUTBOX_ID_REWRITTEN = "AAMkOutbox" + "o" * 60 + "="  # another spelling of the same folder
RECEIPTS_ID = "AQMkReceipts" + "r" * 60 + "="

WITHHELD = Config(client_id="t", allow_categories=["mail_drafts", "mail_triage", "mail_rules"])
ALLOWED = Config(client_id="t", allow_categories=["mail_triage", "mail_rules", "mail_send"])
OPEN = Config(client_id="t")


class Box:
    """A mailbox whose folders answer by id, and that remembers what was written."""

    def __init__(self):
        self.folders = {
            "outbox": SimpleNamespace(id=OUTBOX_ID),
            OUTBOX_ID: SimpleNamespace(id=OUTBOX_ID),
            OUTBOX_ID_REWRITTEN: SimpleNamespace(id=OUTBOX_ID),
            RECEIPTS_ID: SimpleNamespace(id=RECEIPTS_ID),
        }
        self.read: list[str] = []
        self.client = MagicMock()
        listed = SimpleNamespace(
            value=[
                SimpleNamespace(id=OUTBOX_ID, display_name="Postausgang", child_folder_count=0),
                SimpleNamespace(id=RECEIPTS_ID, display_name="Receipts", child_folder_count=0),
            ],
            odata_next_link=None,
        )
        self.client.me.mail_folders.get = AsyncMock(return_value=listed)
        message = self.client.me.messages.by_message_id.return_value
        self.move, self.copy = AsyncMock(), AsyncMock()
        message.move.post, message.copy.post = self.move, self.copy
        self.batch = AsyncMock(
            return_value=b'{"responses": [{"id": "0", "status": 201, "body": {}}]}'
        )
        self.client.request_adapter.send_primitive_async = self.batch
        self.rules = MagicMock()
        self.rules.get = AsyncMock(return_value=SimpleNamespace(value=[], odata_next_link=None))
        self.rules.post = AsyncMock(
            return_value=SimpleNamespace(id="r", display_name="n", sequence=100, actions=None)
        )
        self.rule = self.rules.by_message_rule_id.return_value
        self.rule.get = AsyncMock(
            return_value=SimpleNamespace(
                id="r", is_enabled=True, has_error=False, sequence=1, actions=None
            )
        )
        self.rule.patch = AsyncMock(
            return_value=SimpleNamespace(id="r", display_name="n", is_enabled=True, sequence=1)
        )
        self.client.me.mail_folders.by_mail_folder_id.side_effect = self._folder

    def _folder(self, ref: str):
        async def get(request_configuration=None):
            self.read.append(ref)
            found = self.folders[ref]
            if isinstance(found, Exception):
                raise found
            return found

        return SimpleNamespace(get=get, message_rules=self.rules)

    @property
    def written(self) -> list:
        writes = (self.move, self.copy, self.batch, self.rules.post, self.rule.patch)
        return [w for w in writes if w.called]


async def _move(box, folder, config):
    return await move_message(box.client, "AAMkAG123=", folder, config=config)


async def _copy(box, folder, config):
    return await copy_message(box.client, "AAMkAG123=", folder, config=config)


async def _batch(box, folder, config):
    return await batch_triage(box.client, ["AAMkAG123="], "move", folder, config=config)


async def _rule_moves(box, folder, config):
    return await create_rule(
        box.client, "n", config=config, subject_contains=["x"], move_to_folder=folder
    )


async def _rule_copies(box, folder, config):
    return await create_rule(
        box.client, "n", config=config, subject_contains=["x"], copy_to_folder=folder
    )


async def _rule_repointed(box, folder, config):
    return await update_rule(box.client, "rule-1", config=config, move_to_folder=folder)


ROUTES = [_move, _copy, _batch, _rule_moves, _rule_copies, _rule_repointed]
NAMED = {
    "its name": "outbox",
    "its name in capitals, spaced": " OutBox ",
    "its id": OUTBOX_ID,
    "another spelling of its id": OUTBOX_ID_REWRITTEN,
    "its name in the mailbox's language": "Postausgang",
}


@pytest.mark.parametrize("folder", NAMED.values(), ids=NAMED)
@pytest.mark.parametrize("route", ROUTES)
async def test_outbox_is_refused_however_it_is_named(route, folder):
    box = Box()
    with pytest.raises(PermissionDeniedError) as exc:
        await route(box, folder, WITHHELD)

    assert "Outbox" in str(exc.value) and "may send email" in str(exc.value)
    assert "'mail_send'" in str(exc.value)
    assert box.written == []


@pytest.mark.parametrize("route", ROUTES)
async def test_another_folder_still_works_without_mail_send(route):
    box = Box()
    await route(box, "Receipts", WITHHELD)
    assert len(box.written) == 1


@pytest.mark.parametrize("route", ROUTES)
async def test_a_well_known_folder_costs_no_read(route):
    box = Box()
    await route(box, "archive", WITHHELD)
    assert len(box.written) == 1 and box.read == []


@pytest.mark.parametrize("config", [ALLOWED, OPEN], ids=["mail_send", "no-policy"])
@pytest.mark.parametrize("folder", ["outbox", OUTBOX_ID], ids=["name", "id"])
@pytest.mark.parametrize("route", ROUTES)
async def test_nothing_is_refused_or_read_where_mail_send_is_not_withheld(route, folder, config):
    box = Box()
    await route(box, folder, config)
    assert len(box.written) == 1 and box.read == []


@pytest.mark.parametrize("missing", ["outbox", RECEIPTS_ID])
@pytest.mark.parametrize("route", ROUTES)
async def test_a_folder_graph_gives_no_id_for_is_refused(route, missing):
    """It can't be told from Outbox."""
    box = Box()
    box.folders[missing] = SimpleNamespace(id=None)
    with pytest.raises(PermissionDeniedError, match="mail_send"):
        await route(box, RECEIPTS_ID, WITHHELD)
    assert box.written == []


@pytest.mark.parametrize("error", [RuntimeError("no answer"), APIError("busy", 503)], ids=repr)
@pytest.mark.parametrize("failing", ["outbox", RECEIPTS_ID])
@pytest.mark.parametrize("route", ROUTES)
async def test_a_failed_read_writes_nothing(route, failing, error):
    box = Box()
    box.folders[failing] = error
    with pytest.raises(type(error)):
        await route(box, RECEIPTS_ID, WITHHELD)
    assert box.written == []


@pytest.mark.parametrize("route", ROUTES)
async def test_read_only_comes_first(route):
    box = Box()
    with pytest.raises(ReadOnlyError):
        await route(box, "outbox", Config(client_id="t", read_only=True))
    assert box.written == [] and box.read == []


async def test_a_batch_that_does_not_move_is_never_checked():
    box = Box()
    await batch_triage(box.client, ["AAMkAG123="], "categorize", "outbox", config=WITHHELD)
    assert len(box.written) == 1 and box.read == []


@pytest.mark.parametrize("route", ROUTES)
async def test_a_mailbox_with_no_outbox_moves_mail_as_before(route):
    box = Box()
    box.folders["outbox"] = APIError("not found", 404)
    await route(box, RECEIPTS_ID, WITHHELD)
    assert len(box.written) == 1
