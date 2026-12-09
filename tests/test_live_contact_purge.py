"""The live tiers' contact purge, tested offline against a fake Graph.

On Outlook.com a contact DELETE only moves the contact to Deleted Items, out of every
listing, and a birthday it had keeps its series on the read-only Birthdays calendar. So
``tests/live_mailbox.py`` purges marked test contacts instead: ``clean`` and the live
tests' own clean-ups (``purge_test_contacts``). That code only runs for real inside the
live tiers, which CI never selects, so it is pinned here, over a fake account that
answers as Graph is known to (a purge by immutable id in Deleted Items, proven live in
7a step 5) or might (everything a live run has yet to settle: a purge outside Deleted
Items, a purge by a regular id). Nothing here reaches the network.
"""

from __future__ import annotations

import itertools
import json
from types import SimpleNamespace

import httpx
import pytest

from tests import live_mailbox
from tests.live_guard import LIVE_WRITE_NAME, PAIR_CONFIG_DIR_ENV
from tests.live_mailbox import Contacts, NotMarkedError, PurgeError, purge_test_contacts

BIN = "deleted-items-folder"
CONTACTS = "contacts-folder"
PURGES = "recoverable-items-purges"
TOKEN = "fake-token"


class FakeGraph:
    """A fake account's contacts, answering the requests the purge makes.

    ``outside`` is what a purge does to a contact outside Deleted Items: ``purges``,
    ``refused`` (400), ``moves`` (204, but only moved it to Deleted Items) or
    ``stays`` (204, nothing happened). ``regular_ids`` says whether a purge takes a
    regular id; ``contacts_path_in_bin`` and ``folder_path_in_bin`` whether
    ``/me/contacts/{id}/permanentDelete`` and the Deleted Items folder's own path purge
    a contact there; ``purged_readable`` whether a purged contact can still be read by
    its immutable id (from Recoverable Items); ``folder_miss`` is what a read through
    Deleted Items' folder answers for a contact not there; ``refuse_regular_read`` makes
    a read by a regular id that asks for immutable ids a 400; ``fail`` answers every
    purge with that status. A regular id changes when its contact moves; an immutable id
    never does.
    """

    def __init__(
        self,
        *,
        outside: str = "purges",
        regular_ids: bool = True,
        contacts_path_in_bin: bool = True,
        folder_path_in_bin: bool = True,
        purged_readable: bool = False,
        folder_miss: int = 404,
        refuse_regular_read: bool = False,
        fail: int | None = None,
    ) -> None:
        self.outside = outside
        self.regular_ids = regular_ids
        self.contacts_path_in_bin = contacts_path_in_bin
        self.folder_path_in_bin = folder_path_in_bin
        self.purged_readable = purged_readable
        self.folder_miss = folder_miss
        self.refuse_regular_read = refuse_regular_read
        self.fail = fail
        self.contacts: dict[str, dict] = {}
        self.requests: list[tuple[str, str, str]] = []
        self._ids = itertools.count(1)

    # The account.
    def add(self, name: str, *, folder: str = CONTACTS, address: str | None = None) -> dict:
        n = next(self._ids)
        contact = {
            # `=` in an id, as Graph's carry, to hold the quoting to account.
            "immutable": f"imm-{n}=",
            "regular": f"reg-{n}-0",
            "moves": 0,
            "displayName": name,
            "givenName": name,
            "surname": "",
            "emailAddresses": [{"address": address}] if address else [],
            "folder": folder,
        }
        self.contacts[contact["immutable"]] = contact
        return contact

    def where(self, contact: dict) -> str:
        return contact["folder"]

    def _find(self, contact_id: str) -> dict | None:
        for c in self.contacts.values():
            if c["folder"] != PURGES and contact_id in (c["immutable"], c["regular"]):
                return c
            if c["folder"] == PURGES and self.purged_readable and contact_id == c["immutable"]:
                return c
        return None

    def _move(self, contact: dict, folder: str) -> None:
        contact["folder"] = folder
        contact["moves"] += 1
        n = contact["immutable"].split("-")[1].rstrip("=")
        contact["regular"] = f"reg-{n}-{contact['moves']}"

    def _view(self, c: dict, immutable: bool) -> dict:
        return {
            "id": c["immutable"] if immutable else c["regular"],
            "displayName": c["displayName"],
            "givenName": c["givenName"],
            "surname": c["surname"],
            "emailAddresses": c["emailAddresses"],
            "parentFolderId": c["folder"],
        }

    # What was sent.
    def writes(self) -> list[tuple[str, str]]:
        return [(m, p) for m, p, _ in self.requests if m in ("POST", "DELETE", "PATCH")]

    # Graph.
    def __call__(self, request: httpx.Request) -> httpx.Response:
        assert request.url.host == "graph.microsoft.com", request.url
        assert request.headers.get("authorization") == f"Bearer {TOKEN}"
        method, path = request.method, request.url.path.removeprefix("/v1.0")
        prefer = request.headers.get("prefer", "")
        self.requests.append((method, path, prefer))
        immutable = 'IdType="ImmutableId"' in prefer
        applied = {"Preference-Applied": 'IdType="ImmutableId"'} if immutable else {}
        parts = path.strip("/").split("/")

        def listing(rows):
            return httpx.Response(200, json={"value": [self._view(c, immutable) for c in rows]})

        if method == "GET":
            if path == "/me/mailFolders/deleteditems":
                return httpx.Response(200, json={"id": BIN})
            if path == "/me/contacts":
                return listing(c for c in self.contacts.values() if c["folder"] == CONTACTS)
            if path == f"/me/contactFolders/{BIN}/contacts":
                return listing(c for c in self.contacts.values() if c["folder"] == BIN)
            if parts[:2] == ["me", "contacts"] and len(parts) == 3:
                found = self._find(parts[2])
                if found is None:
                    return httpx.Response(404, json={"error": {"code": "ErrorItemNotFound"}})
                if self.refuse_regular_read and immutable and parts[2] == found["regular"]:
                    return httpx.Response(400, json={"error": {"code": "ErrorInvalidIdMalformed"}})
                return httpx.Response(200, json=self._view(found, immutable), headers=applied)
            if parts[:4] == ["me", "contactFolders", BIN, "contacts"] and len(parts) == 5:
                found = self._find(parts[4])
                if found is None or found["folder"] != BIN:
                    return httpx.Response(self.folder_miss, json={"error": {"code": "NotHere"}})
                return httpx.Response(200, json=self._view(found, immutable), headers=applied)
            if path in (
                "/me/messages",
                "/me/mailFolders",
                "/me/mailFolders/deleteditems/childFolders",
                "/me/calendars",
                "/me/todo/lists",
            ):
                return httpx.Response(200, json={"value": []})

        if method == "POST" and parts[-1] == "permanentDelete":
            if self.fail:
                return httpx.Response(self.fail, json={"error": {"code": "Throttled"}})
            contact_id = parts[-2]
            found = self._find(contact_id)
            if found is None or found["folder"] == PURGES:
                return httpx.Response(404, json={"error": {"code": "ErrorItemNotFound"}})
            if contact_id == found["regular"] and not self.regular_ids:
                return httpx.Response(400, json={"error": {"code": "ErrorInvalidIdMalformed"}})
            by_folder = parts[:4] == ["me", "contactFolders", BIN, "contacts"]
            if found["folder"] == BIN:
                if self.folder_path_in_bin if by_folder else self.contacts_path_in_bin:
                    self._move(found, PURGES)
                    return httpx.Response(204)
                return httpx.Response(400, json={"error": {"code": "ErrorInvalidRequest"}})
            if by_folder:
                return httpx.Response(404, json={"error": {"code": "ErrorItemNotFound"}})
            if self.outside == "refused":
                return httpx.Response(400, json={"error": {"code": "ErrorInvalidRequest"}})
            if self.outside == "purges":
                self._move(found, PURGES)
            elif self.outside == "moves":
                self._move(found, BIN)
            return httpx.Response(204)

        if method == "DELETE" and parts[:2] == ["me", "contacts"] and len(parts) == 3:
            found = self._find(parts[2])
            if found is None:
                return httpx.Response(404, json={"error": {"code": "ErrorItemNotFound"}})
            self._move(found, PURGES if found["folder"] == BIN else BIN)
            return httpx.Response(204)

        raise AssertionError(f"the fake Graph has no answer for {method} {path}")


def _contacts(fake: FakeGraph) -> Contacts:
    http = httpx.Client(
        base_url=live_mailbox.GRAPH,
        headers={"Authorization": f"Bearer {TOKEN}"},
        transport=httpx.MockTransport(fake),
    )
    return Contacts(http)


def _credential():
    return SimpleNamespace(get_token=lambda scope: SimpleNamespace(token=TOKEN))


def _mailbox(fake: FakeGraph) -> live_mailbox.Mailbox:
    """A Mailbox past its account check, over the fake."""
    box = object.__new__(live_mailbox.Mailbox)
    box.http = _contacts(fake).http
    return box


# ── One purge ─────────────────────────────────────────────────────────────


def test_the_proven_path_a_marked_contact_in_deleted_items_by_its_immutable_id():
    """What 7a step 5 did live: one POST, by the immutable id, asking for immutable ids."""
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == "immutable id, in Deleted Items: by its id"
    assert fake.where(contact) == PURGES
    assert fake.writes() == [("POST", f"/me/contacts/{contact['immutable']}/permanentDelete")]
    posted = [prefer for m, _, prefer in fake.requests if m == "POST"]
    assert posted == ['IdType="ImmutableId"']


def test_a_fresh_read_comes_just_before_the_purge():
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    _contacts(fake).purge(contact["immutable"])

    methods = [(m, p) for m, p, _ in fake.requests]
    post = methods.index(("POST", f"/me/contacts/{contact['immutable']}/permanentDelete"))
    about_it = [r for r in methods[:post] if contact["immutable"] in r[1]]
    assert about_it[-1] == ("GET", f"/me/contacts/{contact['immutable']}")
    assert not [m for m, _ in methods[:post] if m != "GET"], "nothing written before the read"


@pytest.mark.parametrize("folder", [CONTACTS, BIN])
def test_a_contact_with_no_marker_is_never_purged(folder):
    """A purge can't be undone: the fresh read must show a marker, or nothing is written."""
    fake = FakeGraph()
    contact = fake.add("Someone Real", folder=folder)

    with pytest.raises(NotMarkedError):
        _contacts(fake).purge(contact["immutable"])

    assert fake.writes() == []
    assert fake.where(contact) == folder


def test_a_contact_renamed_since_it_was_listed_is_left_alone():
    """Listed with a marker, read again without one: the read just before decides."""
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)
    contacts = _contacts(fake)
    (listed,) = contacts.marked(deleted_items=True)
    contact["displayName"] = contact["givenName"] = "Renamed By Someone"

    with pytest.raises(NotMarkedError):
        contacts.purge(listed["id"])
    assert fake.writes() == []


@pytest.mark.parametrize(
    "field", ["displayName", "givenName", "surname"], ids=["display", "given", "surname"]
)
def test_a_marker_in_any_name_field_is_enough(field):
    fake = FakeGraph()
    contact = fake.add("Plain", folder=BIN)
    contact[field] = f"{LIVE_WRITE_NAME}-After"

    assert _contacts(fake).purge(contact["immutable"])
    assert fake.where(contact) == PURGES


def test_a_contact_already_gone_is_left_alone():
    fake = FakeGraph()

    assert _contacts(fake).purge("imm-404=") is None
    assert fake.writes() == []


@pytest.mark.parametrize("status", [429, 500, 503])
def test_a_throttle_or_a_server_error_is_raised_not_worked_around(status):
    """As for messages: say so, don't settle for less, and never fall back to a soft delete."""
    fake = FakeGraph(fail=status)
    contact = fake.add(LIVE_WRITE_NAME)

    with pytest.raises(httpx.HTTPStatusError):
        _contacts(fake).purge(contact["immutable"])

    assert fake.writes() == [("POST", f"/me/contacts/{contact['immutable']}/permanentDelete")]
    assert fake.where(contact) == CONTACTS


# ── The ways a live run has yet to settle ─────────────────────────────────


def test_outside_deleted_items_a_purge_taken_at_once_is_checked_by_a_read():
    fake = FakeGraph(outside="purges")
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == "immutable id, outside Deleted Items: by its id"
    assert fake.where(contact) == PURGES
    assert len(fake.writes()) == 1
    assert fake.requests[-1][:2] == (
        "GET",
        f"/me/contactFolders/{BIN}/contacts/{contact['immutable']}",
    ), "after the purge, the contact is looked for in Deleted Items too"


def test_a_400_from_deleted_items_folder_read_means_not_there():
    """The check after a purge reads through Deleted Items' folder too; a contact not
    in that folder may answer 400 there rather than 404, which is not a failure."""
    fake = FakeGraph(outside="purges", folder_miss=400)
    contact = fake.add(LIVE_WRITE_NAME)

    assert _contacts(fake).purge(contact["immutable"]) == (
        "immutable id, outside Deleted Items: by its id"
    )
    assert fake.where(contact) == PURGES


def test_a_purged_contact_still_readable_in_recoverable_items_counts_as_purged():
    fake = FakeGraph(outside="purges", purged_readable=True)
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == "immutable id, outside Deleted Items: by its id"
    assert len(fake.writes()) == 1


def test_a_regular_id_refused_falls_back_to_the_immutable_id():
    """A test whose client hands out regular ids: the run says whether Graph took one."""
    fake = FakeGraph(regular_ids=False)
    contact = fake.add(LIVE_WRITE_NAME)
    regular = contact["regular"]

    way = _contacts(fake).purge(regular)

    assert way == (
        "regular id, outside Deleted Items: by its immutable id (refused first: by its id 400)"
    )
    assert fake.writes() == [
        ("POST", f"/me/contacts/{regular}/permanentDelete"),
        ("POST", f"/me/contacts/{contact['immutable']}/permanentDelete"),
    ]
    assert fake.where(contact) == PURGES


def test_a_regular_id_refused_on_read_with_immutable_ids_is_read_plainly():
    """Unproven either way: if Graph refuses a regular id in the URL while immutable ids
    are asked for, the contact is read without asking, and the report says so."""
    fake = FakeGraph(refuse_regular_read=True)
    contact = fake.add(LIVE_WRITE_NAME)
    regular = contact["regular"]

    way = _contacts(fake).purge(regular)

    assert way == "id (Graph gave no immutable id), outside Deleted Items: by its id"
    assert ("GET", f"/me/contacts/{regular}", "") in fake.requests
    assert fake.writes() == [("POST", f"/me/contacts/{regular}/permanentDelete")]
    assert fake.where(contact) == PURGES


def test_a_regular_id_taken_is_said_so():
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["regular"])

    assert way == "regular id, outside Deleted Items: by its id"
    assert len(fake.writes()) == 1


def test_refused_outside_deleted_items_it_is_moved_there_and_purged_from_there():
    fake = FakeGraph(outside="refused")
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == (
        "immutable id, outside Deleted Items: moved to Deleted Items; by its id "
        "(refused first: by its id 400)"
    )
    assert fake.writes() == [
        ("POST", f"/me/contacts/{contact['immutable']}/permanentDelete"),
        ("DELETE", f"/me/contacts/{contact['immutable']}"),
        ("POST", f"/me/contacts/{contact['immutable']}/permanentDelete"),
    ]
    assert fake.where(contact) == PURGES
    # The moved contact is read again, marker and all, before its purge.
    methods = [(m, p) for m, p, _ in fake.requests]
    delete = methods.index(("DELETE", f"/me/contacts/{contact['immutable']}"))
    assert ("GET", f"/me/contacts/{contact['immutable']}") in methods[delete + 1 : -1]


def test_a_regular_id_refused_everywhere_outside_deleted_items_takes_every_step():
    """The most a purge writes: two refusals, the move, the purge."""
    fake = FakeGraph(outside="refused", regular_ids=False)
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["regular"])

    assert way.startswith("regular id, outside Deleted Items: moved to Deleted Items; by its id")
    assert "by its id 400, by its immutable id 400" in way
    assert len(fake.writes()) == 4
    assert fake.where(contact) == PURGES


def test_a_purge_that_only_moved_the_contact_is_followed_into_deleted_items():
    """A 204 outside Deleted Items is not taken on trust: a contact it only moved is
    purged from there, and the run says so."""
    fake = FakeGraph(outside="moves")
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == (
        "immutable id, outside Deleted Items: by its id; which only moved it to Deleted Items; "
        "by its id"
    )
    assert fake.where(contact) == PURGES
    assert len(fake.writes()) == 2


def test_a_purge_that_left_the_contact_where_it_was_fails():
    fake = FakeGraph(outside="stays")
    contact = fake.add(LIVE_WRITE_NAME)

    with pytest.raises(PurgeError, match="still there"):
        _contacts(fake).purge(contact["immutable"])


def test_in_deleted_items_the_folder_path_is_the_fallback():
    """The probe's own fallback: /me/contactFolders/{Deleted Items}/contacts/{id}."""
    fake = FakeGraph(contacts_path_in_bin=False)
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == "immutable id, in Deleted Items: by its folder (refused first: by its id 400)"
    assert fake.writes()[-1] == (
        "POST",
        f"/me/contactFolders/{BIN}/contacts/{contact['immutable']}/permanentDelete",
    )
    assert fake.where(contact) == PURGES


def test_in_deleted_items_every_way_refused_fails_and_says_which():
    fake = FakeGraph(contacts_path_in_bin=False, folder_path_in_bin=False)
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    with pytest.raises(PurgeError, match="by its id 400, by its folder 400"):
        _contacts(fake).purge(contact["immutable"])

    assert fake.where(contact) == BIN
    assert [m for m, _ in fake.writes()] == ["POST", "POST"]


def test_a_soft_delete_is_never_claimed_as_a_purge():
    """Refused outside Deleted Items and again once moved there: the move happened, the
    purge didn't, and the run fails saying so rather than counting it done."""
    fake = FakeGraph(outside="refused", contacts_path_in_bin=False, folder_path_in_bin=False)
    contact = fake.add(LIVE_WRITE_NAME)

    with pytest.raises(PurgeError, match="by its id 400, by its id 400, by its folder 400"):
        _contacts(fake).purge(contact["immutable"])

    assert fake.where(contact) == BIN
    assert [m for m, _ in fake.writes()] == ["POST", "DELETE", "POST", "POST"]


# ── clean and leftovers ───────────────────────────────────────────────────


def _account():
    fake = FakeGraph()
    old = [fake.add(LIVE_WRITE_NAME, folder=BIN) for _ in range(3)]
    new = fake.add(f"{LIVE_WRITE_NAME} Roundtrip")
    strangers = [fake.add("Real Person"), fake.add("Real Person", folder=BIN)]
    return fake, old, new, strangers


def test_clean_purges_marked_contacts_in_deleted_items_and_in_contacts():
    fake, old, new, strangers = _account()

    answer = live_mailbox.cmd_clean(_mailbox(fake), None)

    assert answer["deleted"]["contacts_in_deleted_items"] == 3
    assert answer["deleted"]["contacts"] == 1
    assert answer["contact_purges"] == {
        "immutable id, in Deleted Items: by its id": 3,
        "immutable id, outside Deleted Items: by its id": 1,
    }
    assert all(fake.where(c) == PURGES for c in [*old, new])
    assert [fake.where(c) for c in strangers] == [CONTACTS, BIN]
    # Deleted Items first: what is there is proven to purge.
    purged = [p for m, p in fake.writes()]
    assert purged[:3] == [f"/me/contacts/{c['immutable']}/permanentDelete" for c in old]
    assert not [m for m, _ in fake.writes() if m == "DELETE"], "nothing is only deleted"
    json.dumps(answer)  # it goes to stdout as one JSON line


def test_clean_goes_on_past_a_contact_it_cannot_purge_and_says_why():
    fake = FakeGraph(contacts_path_in_bin=False, folder_path_in_bin=False)
    stuck = fake.add(LIVE_WRITE_NAME, folder=BIN)
    fine = fake.add(f"{LIVE_WRITE_NAME} Roundtrip")

    answer = live_mailbox.cmd_clean(_mailbox(fake), None)

    assert answer["deleted"]["contacts_in_deleted_items"] == 0
    assert answer["deleted"]["contacts"] == 1
    (why,) = answer["not_purged"]
    assert why.startswith(f"{LIVE_WRITE_NAME}: no way purged a marked contact")
    assert fake.where(stuck) == BIN
    assert fake.where(fine) == PURGES


def test_leftovers_lists_contacts_in_deleted_items_under_their_own_key():
    fake, old, new, strangers = _account()

    answer = live_mailbox.cmd_leftovers(_mailbox(fake), None)

    assert answer["leftovers"]["contacts"] == [f"{LIVE_WRITE_NAME} Roundtrip"]
    assert answer["leftovers"]["contacts_in_deleted_items"] == [LIVE_WRITE_NAME] * 3
    assert answer["total"] == 4
    assert fake.writes() == []


def test_check_leftovers_prints_how_each_contact_was_purged(monkeypatch, capsys):
    monkeypatch.delenv(PAIR_CONFIG_DIR_ENV, raising=False)
    answers = {
        "clean": {
            "deleted": {"contacts_in_deleted_items": 23},
            "kept": [],
            "contact_purges": {"immutable id, in Deleted Items: by its id": 23},
        },
        "leftovers": {"leftovers": {"contacts_in_deleted_items": []}, "total": 0},
    }
    monkeypatch.setattr(live_mailbox, "run", lambda role, command: answers[command])

    assert live_mailbox.check_leftovers(clean=True) == 0
    said = capsys.readouterr().out
    assert "contacts purged, immutable id, in Deleted Items: by its id: 23" in said


# ── purge_test_contacts: a live test's clean-up ───────────────────────────


def test_a_teardown_purges_its_contacts_by_id_and_reports_each_way():
    fake = FakeGraph()
    made = fake.add(LIVE_WRITE_NAME)
    other = fake.add(LIVE_WRITE_NAME)

    with pytest.warns(UserWarning, match=r"live observation \(contact purge\)") as said:
        ways = purge_test_contacts(
            _credential(),
            [made["regular"], None, "", made["regular"]],
            transport=httpx.MockTransport(fake),
        )

    assert ways == ["regular id, outside Deleted Items: by its id"]
    assert [str(w.message) for w in said] == [
        "live observation (contact purge): regular id, outside Deleted Items: by its id"
    ]
    assert fake.where(made) == PURGES
    assert fake.where(other) == CONTACTS, "only the ids it was given"


def test_a_teardown_finds_what_a_product_delete_moved_by_marker_and_address():
    """Undo deleted the contact under test: it sits in Deleted Items, under an id the
    test may not hold. Marker and address find it; nothing else there is touched."""
    fake = FakeGraph()
    address = "live.write.undo@example.com"
    moved = fake.add(LIVE_WRITE_NAME, folder=BIN, address=address)
    someone_elses = fake.add(LIVE_WRITE_NAME, folder=BIN, address="other@example.com")
    unmarked = fake.add("Real Person", folder=BIN, address=address)

    with pytest.warns(UserWarning):
        ways = purge_test_contacts(
            _credential(),
            ["reg-gone"],
            address=address.upper(),
            transport=httpx.MockTransport(fake),
        )

    assert ways == ["immutable id, in Deleted Items: by its id"]
    assert fake.where(moved) == PURGES
    assert fake.where(someone_elses) == BIN
    assert fake.where(unmarked) == BIN


def test_a_teardown_tries_every_contact_before_raising():
    fake = FakeGraph()
    unmarked = fake.add("Real Person")
    marked = fake.add(LIVE_WRITE_NAME)

    with pytest.warns(UserWarning), pytest.raises(NotMarkedError):
        purge_test_contacts(
            _credential(),
            [unmarked["immutable"], marked["immutable"]],
            transport=httpx.MockTransport(fake),
        )

    assert fake.where(unmarked) == CONTACTS
    assert fake.where(marked) == PURGES


def test_a_teardown_stops_at_a_throttle():
    """Throttled is the account saying stop: no next contact, no fallback."""
    fake = FakeGraph(fail=429)
    first, second = fake.add(LIVE_WRITE_NAME), fake.add(LIVE_WRITE_NAME)

    with pytest.raises(httpx.HTTPStatusError):
        purge_test_contacts(
            _credential(),
            [first["immutable"], second["immutable"]],
            transport=httpx.MockTransport(fake),
        )

    assert fake.writes() == [("POST", f"/me/contacts/{first['immutable']}/permanentDelete")]
