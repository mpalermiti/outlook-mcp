"""``outlook_save_contact``: add a contact, or update the one with that address (§12.6).

Never a duplicate: an address is looked up first (Q3, §2.6), and a match is updated
rather than a second contact made. Two contacts with the address are candidates,
and nothing is written. ``person`` is an address or a contact id, never a name:
a name is the resolver's job (``outlook_find``), and its read costs more than this
tool's ceiling. An update changes only the fields passed, each shown before
(someone else's words, since whoever saved the contact typed them) and after (the
agent's), and its receipt keeps the old values so undo can put them back.
"""

from __future__ import annotations

from datetime import datetime, timezone

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import ReceiptError
from outlook_mcp.intents import ids, receipts, transport
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.save_contact import save_contact
from tests.intent_fakes import ME, FakeGraph, Mailbox, addr, auth_header, contact, letter

NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)
MESSAGE = "AAMkAD" + "m" * 40
SAM = "AAMkAD" + "s" * 40
OTHER = "AAMkAD" + "t" * 40


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    sam = {
        **contact(SAM, "Sam Jones", "sam@example.com"),
        "companyName": "Old Co {marker}",
        "jobTitle": None,
        "mobilePhone": "+1 555 0100",
        "businessPhones": ["+1 555 0199"],
        "homePhones": [],
        "birthday": None,
        "personalNotes": "",
        "@odata.etag": 'W/"sam-1"',
    }
    graph.box = Mailbox(
        contacts=[sam],
        received=[
            {
                "id": MESSAGE,
                "subject": "Hello",
                "from": addr("pat@example.org", "Pat {marker} Lee"),
                "receivedDateTime": "2026-12-01T10:00:00Z",
            }
        ],
    )
    graph.box.install(graph)

    def create(seen, match):
        row = {"id": "AAMkAD" + "n" * 40, "@odata.etag": 'W/"new-1"', **seen.body}
        graph.box.contacts.append(row)
        return 201, row

    def update(seen, match):
        row = next(c for c in graph.box.contacts if c["id"] == match.group(1))
        row.update(seen.body)
        row["@odata.etag"] = 'W/"sam-2"'
        return dict(row)

    graph.on("/me/contacts", create, "POST")
    graph.on(r"/me/contacts/([^/]+)", update, "PATCH")
    return graph


async def run(fake, **args):
    return await save_contact(fake.graph_client(), config=Config(), signed_in=ME, now=NOW, **args)


def writes(fake):
    return [s for s in fake.seen if s.method in ("POST", "PATCH")]


@pytest.mark.asyncio
async def test_a_new_address_is_created_with_the_fields(fake):
    env = await run(
        fake,
        person="Alex@Example.com",
        fields={
            "given_name": "Alex",
            "surname": "Kim",
            "company": "Acme",
            "birthday": "1990-05-01",
        },
    )
    (sent,) = writes(fake)
    assert sent.method == "POST" and sent.path == "/me/contacts"
    assert sent.body == {
        "emailAddresses": [{"address": "alex@example.com", "name": "Alex Kim"}],
        "givenName": "Alex",
        "surname": "Kim",
        "companyName": "Acme",
        "birthday": "1990-05-01T11:59:00Z",
    }
    lookup = next(s for s in fake.seen if s.filter)
    assert lookup.filter == "emailAddresses/any(a:a/address eq 'alex@example.com')"
    assert env["outcome"] == "done"
    (item,) = env["sections"][0]["items"]
    assert item["address"] == "alex@example.com" and item["created"] is True
    assert item["after"] == {
        "agent_wrote": {
            "given_name": "Alex",
            "surname": "Kim",
            "company": "Acme",
            "birthday": "1990-05-01",
        }
    }
    (op,) = receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))
    assert op["op"] == "created" and op["kind"] == "contact" and op["etag_after"] == 'W/"new-1"'


@pytest.mark.asyncio
async def test_a_known_address_is_updated_never_duplicated(fake):
    env = await run(
        fake, person="sam@example.com", fields={"company": "New Co", "job_title": "CFO"}
    )
    (sent,) = writes(fake)
    assert sent.method == "PATCH" and sent.path == f"/me/contacts/{SAM}"
    assert sent.body == {"companyName": "New Co", "jobTitle": "CFO"}
    assert sent.headers["if-match"] == 'W/"sam-1"'
    (item,) = env["sections"][0]["items"]
    assert item["created"] is False and item["contact_id"] == SAM
    assert item["before"] == {"others_wrote": {"company": "Old Co {marker}"}}
    assert item["after"] == {"agent_wrote": {"company": "New Co", "job_title": "CFO"}}
    verified = receipts.validate_receipt(env["receipt"], account=ME)
    (op,) = receipts.expand(verified)
    assert op["op"] == "updated" and op["etag_after"] == 'W/"sam-2"'
    assert op["was"] == {"others_wrote": {"companyName": "Old Co {marker}", "jobTitle": None}}
    (reverse,) = receipts.reverse_ops(verified)
    assert reverse["op"] == "patch_contact" and reverse["expect"] == {"etag": 'W/"sam-2"'}


@pytest.mark.asyncio
async def test_phones_are_restorable_as_they_were(fake):
    env = await run(
        fake, person="sam@example.com", fields={"business_phone": "+1 555 0123", "mobile_phone": ""}
    )
    (sent,) = writes(fake)
    assert sent.body == {"businessPhones": ["+1 555 0123"], "mobilePhone": None}
    (op,) = receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))
    assert op["was"] == {
        "others_wrote": {
            "phones": {"businessPhones": ["+1 555 0199"], "mobilePhone": "+1 555 0100"}
        }
    }


@pytest.mark.asyncio
async def test_nothing_new_writes_nothing(fake):
    env = await run(fake, person="sam@example.com", fields={"mobile_phone": "+1 555 0100"})
    assert writes(fake) == []
    assert env["outcome"] == "done" and env["receipt"] is None
    assert env["understood"]["changed"] is False


@pytest.mark.asyncio
async def test_a_contact_id_updates_that_contact(fake):
    await run(fake, person=SAM, fields={"notes": "met at the fair"})
    (sent,) = writes(fake)
    assert sent.path == f"/me/contacts/{SAM}" and sent.body == {"personalNotes": "met at the fair"}


@pytest.mark.asyncio
async def test_two_contacts_with_the_address_are_candidates_and_nothing_is_written(fake):
    fake.box.contacts.append(contact(OTHER, "Samuel J", "sam@example.com"))
    env = await run(fake, person="sam@example.com", fields={"company": "New Co"})
    assert writes(fake) == []
    assert env["outcome"] == "candidates" and env["receipt"] is None
    items = env["sections"][0]["items"]
    assert {i["contact_id"] for i in items} == {SAM, OTHER}
    chosen = [s["args"] for s in env["next"] if s["template"] == "choose"]
    assert chosen == [{"person": SAM}, {"person": OTHER}]
    assert all(s["needs"] == ["fields"] for s in env["next"])


@pytest.mark.asyncio
async def test_from_message_saves_its_sender_with_their_name(fake):
    env = await run(fake, from_message_id=MESSAGE)
    (sent,) = writes(fake)
    assert sent.body == {
        "emailAddresses": [{"address": "pat@example.org", "name": "Pat {marker} Lee"}],
        "givenName": "Pat {marker}",
        "surname": "Lee",
        "displayName": "Pat {marker} Lee",
    }
    (item,) = env["sections"][0]["items"]
    # The sender chose that name: it is someone else's words.
    assert item["others_wrote"] == {"name": "Pat {marker} Lee"}
    assert "{marker}" not in str({k: v for k, v in item.items() if k != "others_wrote"})


@pytest.mark.parametrize(
    "args",
    [
        {},
        {"person": "sam@example.com", "from_message_id": MESSAGE},
        {"person": "Sam Jones"},
        {"person": "sam@example.com", "fields": {"nickname": "Sammy"}},
        {"person": "sam@example.com", "fields": {"birthday": "May 1st"}},
        {"person": "sam@example.com", "fields": {"company": "x" * 300}},
        {"person": "sam@example.com", "fields": {"company": "line\nbreak"}},
        {"person": "sam@example.com", "fields": {"company": 7}},
        {"person": "sam@example.com", "fields": []},
    ],
)
@pytest.mark.asyncio
async def test_arguments_are_checked_before_any_request(fake, args):
    with pytest.raises(ValueError):
        await run(fake, **args)
    assert fake.seen == []


@pytest.mark.asyncio
async def test_a_name_is_pointed_at_find(fake):
    with pytest.raises(ValueError, match="outlook_find"):
        await run(fake, person="Sam Jones")


@pytest.mark.asyncio
async def test_it_stays_within_its_ceiling(fake):
    env = await run(fake, from_message_id=MESSAGE, fields={"company": "Acme"})
    assert env["graph_requests"] == fake.counted <= 10


@pytest.mark.asyncio
async def test_a_reply_without_an_etag_answers_done_and_says_why_there_is_no_receipt(fake):
    """The PATCH happened, so the answer is `done`; a receipt needs the etag Graph
    gives the changed contact, and the answer says it has none rather than going quiet."""
    fake.on(r"/me/contacts/([^/]+)", lambda seen, m: {"id": SAM}, "PATCH")
    env = await run(fake, person="sam@example.com", fields={"company": "New Co"})
    assert env["outcome"] == "done"
    assert env["sections"][0]["items"][0]["contact_id"] == SAM
    assert env["receipt"] is None
    assert "etag" in env["understood"]["no_receipt"]


# ── The review of #298 ────────────────────────────────────────────────────

SPOOF = "AAMkAD" + "v" * 40


def sam_row(fake) -> dict:
    return fake.box.contacts[0]


def from_message(fake, sender: str, name: str, *, headers=None) -> None:
    row = {
        "id": SPOOF,
        "subject": "Hello",
        "from": addr(sender, name),
        "receivedDateTime": "2026-12-01T10:00:00Z",
        "parentFolderId": "inbox-id",
    }
    if headers is not None:
        row["internetMessageHeaders"] = headers
    fake.box.received.append(row)


@pytest.mark.asyncio
async def test_m1_changing_a_stored_birthday_keeps_its_receipt(fake):
    """Graph stores a birthday as a date-time (20 characters); the receipt keeps the
    date, which is all a birthday holds."""
    sam_row(fake)["birthday"] = "1980-02-03T11:59:00Z"
    env = await run(fake, person="sam@example.com", fields={"birthday": "1990-05-01"})
    (sent,) = writes(fake)
    assert sent.body == {"birthday": "1990-05-01T11:59:00Z"}
    assert env["receipt"] is not None
    (op,) = receipts.expand(receipts.validate_receipt(env["receipt"], account=ME))
    assert op["was"] == {"others_wrote": {"birthday": "1980-02-03"}}
    assert env["sections"][0]["items"][0]["before"] == {"others_wrote": {"birthday": "1980-02-03"}}


@pytest.mark.asyncio
async def test_m1_a_change_whose_receipt_cannot_be_made_is_not_written(fake):
    """A write never goes out without its receipt: notes longer than a receipt keeps
    are refused before the PATCH, saying why."""
    sam_row(fake)["personalNotes"] = "n" * 20_001
    with pytest.raises(ReceiptError) as refused:
        await run(fake, person="sam@example.com", fields={"notes": "short"})
    assert refused.value.code == "receipt_unmade"
    assert "Nothing was written" in str(refused.value)
    assert writes(fake) == []


@pytest.mark.asyncio
async def test_n_a_contact_read_without_its_etag_is_not_changed(fake):
    """Without the version it read, the PATCH can't be pinned with If-Match."""
    sam_row(fake).pop("@odata.etag")
    with pytest.raises(ValueError, match="version"):
        await run(fake, person="sam@example.com", fields={"company": "New Co"})
    assert writes(fake) == []


@pytest.mark.asyncio
async def test_s5_replacing_business_phones_shows_every_number_it_replaces(fake):
    sam_row(fake)["businessPhones"] = ["+1 555 0199", "+1 555 0200"]
    env = await run(fake, person="sam@example.com", fields={"business_phone": "+1 555 0300"})
    (sent,) = writes(fake)
    assert sent.body == {"businessPhones": ["+1 555 0300"]}
    item = env["sections"][0]["items"][0]
    assert item["before"] == {"others_wrote": {"business_phone": "+1 555 0199, +1 555 0200"}}
    assert item["after"] == {"agent_wrote": {"business_phone": "+1 555 0300"}}


@pytest.mark.asyncio
async def test_s2_a_senders_name_that_fails_the_checks_is_not_saved_and_is_warned_of(fake):
    """The sender chose that name. One that hides another address, a bidi override or
    400 characters of filler is left out of the contact, and the answer says why."""
    from_message(fake, "pat@evil.example", "Sam Jones <sam@example.com>\u202e" + "x" * 400)
    env = await run(fake, from_message_id=SPOOF)
    (sent,) = writes(fake)
    assert sent.body == {"emailAddresses": [{"address": "pat@evil.example"}]}
    item = env["sections"][0]["items"][0]
    assert "name_contains_other_address" in [w["code"] for w in item["warnings"]]
    assert env["understood"]["sender_name_kept"] is False


@pytest.mark.asyncio
async def test_s2_a_senders_name_like_someone_you_write_to_is_warned_of_and_not_saved(fake):
    fake.box.sent = [letter([("sam.jones@example.com", "Sam Jones")])]
    from_message(fake, "s.jones@freemail.example", "Sam Jones")
    env = await run(fake, from_message_id=SPOOF)
    (sent,) = writes(fake)
    assert sent.body == {"emailAddresses": [{"address": "s.jones@freemail.example"}]}
    codes = [w["code"] for w in env["sections"][0]["items"][0]["warnings"]]
    assert "lookalike_name" in codes
    assert env["understood"]["sender_name_kept"] is False


@pytest.mark.asyncio
async def test_s2_a_sender_whose_check_failed_is_saved_with_the_warning(fake):
    """An exact reference is acted on, and the warning travels (§2.5)."""
    from_message(fake, "pat@lee.example", "Pat Lee", headers=auth_header("fail", "lee.example"))
    env = await run(fake, from_message_id=SPOOF)
    assert writes(fake)[0].body["givenName"] == "Pat"
    codes = [w["code"] for w in env["sections"][0]["items"][0]["warnings"]]
    assert "sender_failed" in codes
    assert env["understood"]["sender_name_kept"] is True


@pytest.mark.asyncio
async def test_a_message_from_you_is_not_saved_as_a_contact(fake):
    from_message(fake, ME, "Me")
    with pytest.raises(ValueError, match="from you"):
        await run(fake, from_message_id=SPOOF)
    assert writes(fake) == []
