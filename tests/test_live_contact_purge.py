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
from urllib.parse import quote, unquote

import httpx
import pytest

from tests import live_mailbox
from tests.live_guard import (
    LIVE_WRITE_NAME,
    PAIR_CONFIG_DIR_ENV,
    NeverSends,
    ReadOnly,
    WriteRefused,
    classify,
    guarding,
)
from tests.live_mailbox import (
    GONE,
    IMMUTABLE_IDS,
    Contacts,
    ListingTooLongError,
    NotMarkedError,
    PurgeError,
    purge_test_contacts,
)

# Ids carry `/`, `+` and `=`, as Graph's immutable ids do: the fake checks every path
# segment went out quoted, so a missing quote fails here rather than live.
BIN = "deleted/items+folder="
CONTACTS = "contacts-folder"
PURGES = "recoverable-items-purges"
TOKEN = "fake-token"
GRAPH_V1 = "https://graph.microsoft.com/v1.0"


class FakeGraph:
    """A fake account's contacts, answering the requests the purge makes.

    ``outside`` is what a purge does to a contact outside Deleted Items: ``purges``,
    ``refused`` (400), ``moves`` (204, but only moved it to Deleted Items) or
    ``stays`` (204, nothing happened); ``in_bin`` is the same for a contact in Deleted
    Items (``purges`` or ``stays``). ``regular_ids`` says whether a purge takes a
    regular id; ``contacts_path_in_bin`` and ``folder_path_in_bin`` whether
    ``/me/contacts/{id}/permanentDelete`` and the Deleted Items folder's own path purge
    a contact there; ``purged_readable`` whether a purged contact can still be read by
    its immutable id (from Recoverable Items); ``folder_miss`` is what a read through
    Deleted Items' folder answers for a contact not there; ``refuse_regular_read``
    makes a read by a regular id that asks for immutable ids a 400; ``fail`` answers
    every purge with that status; ``page_size`` splits the contact listings into pages.
    ``bin_plain`` is Deleted Items' id when read without asking for immutable ids, and
    ``bin_parent`` the ``parentFolderId`` a contact there reports. A regular id
    changes when its contact moves; an immutable id never does.
    """

    def __init__(
        self,
        *,
        outside: str = "purges",
        in_bin: str = "purges",
        regular_ids: bool = True,
        contacts_path_in_bin: bool = True,
        folder_path_in_bin: bool = True,
        purged_readable: bool = False,
        folder_miss: int = 404,
        refuse_regular_read: bool = False,
        fail: int | None = None,
        page_size: int | None = None,
        bin_plain: str = BIN,
        bin_parent: str = BIN,
    ) -> None:
        self.outside = outside
        self.in_bin = in_bin
        self.regular_ids = regular_ids
        self.contacts_path_in_bin = contacts_path_in_bin
        self.folder_path_in_bin = folder_path_in_bin
        self.purged_readable = purged_readable
        self.folder_miss = folder_miss
        self.refuse_regular_read = refuse_regular_read
        self.fail = fail
        self.page_size = page_size
        self.bin_plain = bin_plain
        self.bin_parent = bin_parent
        self.contacts: dict[str, dict] = {}
        self.requests: list[tuple[str, str, str]] = []  # method, decoded path, Prefer
        self.raw: list[str] = []  # each request's path as sent
        self.pages: list[tuple[str, int, str]] = []  # listing path, $skip, Prefer
        self._ids = itertools.count(1)

    # The account.
    def add(self, name: str, *, folder: str = CONTACTS, address: str | None = None) -> dict:
        n = next(self._ids)
        contact = {
            "n": n,
            "immutable": f"imm/{n}+x=",
            "regular": f"reg+{n}/0=",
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
        contact["regular"] = f"reg+{contact['n']}/{contact['moves']}="

    def _view(self, c: dict, immutable: bool) -> dict:
        return {
            "id": c["immutable"] if immutable else c["regular"],
            "displayName": c["displayName"],
            "givenName": c["givenName"],
            "surname": c["surname"],
            "emailAddresses": c["emailAddresses"],
            "parentFolderId": self.bin_parent if c["folder"] == BIN else c["folder"],
        }

    # What was sent.
    def writes(self) -> list[tuple[str, str]]:
        return [(m, p) for m, p, _ in self.requests if m in ("POST", "DELETE", "PATCH")]

    # Graph.
    def __call__(self, request: httpx.Request) -> httpx.Response:
        assert request.url.host == "graph.microsoft.com", request.url
        assert request.headers.get("authorization") == f"Bearer {TOKEN}"
        raw = request.url.raw_path.decode("ascii").split("?", 1)[0]
        self.raw.append(raw)
        raw_parts = raw.strip("/").split("/")
        assert raw_parts[0] == "v1.0", raw
        parts = [unquote(p) for p in raw_parts[1:]]
        for sent, meant in zip(raw_parts[1:], parts):
            assert sent == quote(meant, safe=""), f"sent unquoted: {sent!r} in {raw!r}"
        method, path = request.method, "/" + "/".join(parts)
        prefer = request.headers.get("prefer", "")
        self.requests.append((method, path, prefer))
        immutable = 'IdType="ImmutableId"' in prefer
        applied = {"Preference-Applied": 'IdType="ImmutableId"'} if immutable else {}

        def gone(status: int = 404) -> httpx.Response:
            return httpx.Response(status, json={"error": {"code": "ErrorItemNotFound"}})

        def listing(rows) -> httpx.Response:
            rows = list(rows)
            skip = int(request.url.params.get("$skip", "0"))
            size = self.page_size or len(rows) or 1
            self.pages.append((path, skip, prefer))
            body = {"value": [self._view(c, immutable) for c in rows[skip : skip + size]]}
            if skip + size < len(rows):
                body["@odata.nextLink"] = (
                    f"{GRAPH_V1}/{'/'.join(raw_parts[1:])}?$skip={skip + size}"
                )
            return httpx.Response(200, json=body)

        in_folder = len(parts) >= 4 and parts[:4] == ["me", "contactFolders", BIN, "contacts"]
        if method == "GET":
            if parts == ["me", "mailFolders", "deleteditems"]:
                return httpx.Response(200, json={"id": BIN if immutable else self.bin_plain})
            if parts == ["me", "contacts"]:
                return listing(c for c in self.contacts.values() if c["folder"] == CONTACTS)
            if in_folder and len(parts) == 4:
                return listing(c for c in self.contacts.values() if c["folder"] == BIN)
            if parts[:2] == ["me", "contacts"] and len(parts) == 3:
                found = self._find(parts[2])
                if found is None:
                    return gone()
                if self.refuse_regular_read and immutable and parts[2] == found["regular"]:
                    return gone(400)
                return httpx.Response(200, json=self._view(found, immutable), headers=applied)
            if in_folder and len(parts) == 5:
                found = self._find(parts[4])
                if found is None or found["folder"] != BIN:
                    return gone(self.folder_miss)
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
                return httpx.Response(self.fail, json={"error": {"code": "Refused"}})
            contact_id = parts[-2]
            found = self._find(contact_id)
            if found is None or found["folder"] == PURGES:
                return gone()
            if contact_id == found["regular"] and not self.regular_ids:
                return gone(400)
            if found["folder"] == BIN:
                if not (self.folder_path_in_bin if in_folder else self.contacts_path_in_bin):
                    return gone(400)
                if self.in_bin == "purges":
                    self._move(found, PURGES)
                return httpx.Response(204)
            if in_folder:
                return gone()
            if self.outside == "refused":
                return gone(400)
            if self.outside == "purges":
                self._move(found, PURGES)
            elif self.outside == "moves":
                self._move(found, BIN)
            return httpx.Response(204)

        if method == "DELETE" and parts[:2] == ["me", "contacts"] and len(parts) == 3:
            found = self._find(parts[2])
            if found is None:
                return gone()
            self._move(found, PURGES if found["folder"] == BIN else BIN)
            return httpx.Response(204)

        raise AssertionError(f"the fake Graph has no answer for {method} {path}")


def _http(fake: FakeGraph) -> httpx.Client:
    return httpx.Client(
        base_url=live_mailbox.GRAPH,
        headers={"Authorization": f"Bearer {TOKEN}"},
        transport=httpx.MockTransport(fake),
    )


def _contacts(fake: FakeGraph) -> Contacts:
    return Contacts(_http(fake))


def _credential():
    return SimpleNamespace(get_token=lambda scope: SimpleNamespace(token=TOKEN))


def _mailbox(fake: FakeGraph) -> live_mailbox.Mailbox:
    """A Mailbox past its account check, over the fake."""
    box = object.__new__(live_mailbox.Mailbox)
    box.http = _http(fake)
    return box


# ── One purge ─────────────────────────────────────────────────────────────


def test_the_proven_path_a_marked_contact_in_deleted_items_by_its_immutable_id():
    """What 7a step 5 did live: one POST, by the immutable id, asking for immutable ids;
    then the contact no longer reads, by its id or through Deleted Items."""
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == "immutable id, in Deleted Items: by its id"
    assert fake.where(contact) == PURGES
    assert fake.writes() == [("POST", f"/me/contacts/{contact['immutable']}/permanentDelete")]
    posted = [prefer for m, _, prefer in fake.requests if m == "POST"]
    assert posted == ['IdType="ImmutableId"']
    assert [r[:2] for r in fake.requests[-2:]] == [
        ("GET", f"/me/contacts/{contact['immutable']}"),
        ("GET", f"/me/contactFolders/{BIN}/contacts/{contact['immutable']}"),
    ]


def test_ids_with_a_slash_a_plus_and_an_equals_sign_go_out_quoted():
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    _contacts(fake).purge(contact["immutable"])

    assert "/v1.0/me/contacts/imm%2F1%2Bx%3D/permanentDelete" in fake.raw
    assert "/v1.0/me/contactFolders/deleted%2Fitems%2Bfolder%3D/contacts/imm%2F1%2Bx%3D" in (
        fake.raw
    )
    # Control: the fake refuses an id sent as is, so the check above can fail.
    with pytest.raises(AssertionError, match="sent unquoted"):
        _http(fake).get(f"/me/contacts/{contact['immutable']}")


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

    assert _contacts(fake).purge("imm/404=") is None
    assert fake.writes() == []


@pytest.mark.parametrize("folder", [CONTACTS, BIN])
@pytest.mark.parametrize("status", [403, 429, 500, 503])
def test_a_403_a_throttle_or_a_server_error_stops_at_once(status, folder):
    """No next way and no plain DELETE: a 403 is also how a blocked account or a missing
    permission answers, and an account saying stop gets no further write."""
    fake = FakeGraph(fail=status)
    contact = fake.add(LIVE_WRITE_NAME, folder=folder)

    with pytest.raises(httpx.HTTPStatusError):
        _contacts(fake).purge(contact["immutable"])

    assert fake.writes() == [("POST", f"/me/contacts/{contact['immutable']}/permanentDelete")]
    assert fake.where(contact) == folder


# ── The ways a live run has yet to settle ─────────────────────────────────


def test_outside_deleted_items_a_purge_counts_once_the_contact_no_longer_reads():
    fake = FakeGraph(outside="purges")
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == "immutable id, outside Deleted Items: by its id"
    assert fake.where(contact) == PURGES
    assert len(fake.writes()) == 1
    assert [r[:2] for r in fake.requests[-2:]] == [
        ("GET", f"/me/contacts/{contact['immutable']}"),
        ("GET", f"/me/contactFolders/{BIN}/contacts/{contact['immutable']}"),
    ], "after the purge, the contact is looked for by its id and in Deleted Items"


def test_a_400_from_deleted_items_folder_read_means_not_there():
    """Read through Deleted Items' folder, a contact not there may answer 400 rather
    than 404, the way To Do answers for a task its list doesn't hold."""
    fake = FakeGraph(outside="purges", folder_miss=400)
    contact = fake.add(LIVE_WRITE_NAME)

    assert _contacts(fake).purge(contact["immutable"]) == (
        "immutable id, outside Deleted Items: by its id"
    )
    assert fake.where(contact) == PURGES


def test_a_purged_contact_that_still_reads_by_its_id_is_not_counted_done():
    """Out of both folders but still readable (in Recoverable Items, say): not done,
    and the error says where it was found."""
    fake = FakeGraph(outside="purges", purged_readable=True)
    contact = fake.add(LIVE_WRITE_NAME)

    with pytest.raises(PurgeError, match="still reads by its id, in another folder"):
        _contacts(fake).purge(contact["immutable"])
    assert len(fake.writes()) == 1


def test_a_purge_answered_in_deleted_items_that_left_the_contact_there_fails():
    fake = FakeGraph(in_bin="stays")
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    with pytest.raises(PurgeError, match="still reads by its id, in Deleted Items"):
        _contacts(fake).purge(contact["immutable"])
    assert fake.where(contact) == BIN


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
    purge = len(methods) - 1 - methods[::-1].index(("POST", fake.writes()[-1][1]))
    assert ("GET", f"/me/contacts/{contact['immutable']}") in methods[delete + 1 : purge]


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

    with pytest.raises(PurgeError, match="still reads by its id, where it was"):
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


def test_deleted_items_is_known_by_its_id_in_either_family_and_the_fallback_is_said():
    """Deleted Items' id is read asking for immutable ids, as the contact reads ask; a
    contact whose folder only matches the id read without asking is still in Deleted
    Items, and its report says which matched."""
    fake = FakeGraph(
        bin_plain="deleted-items-as-read-plainly", bin_parent="deleted-items-as-read-plainly"
    )
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == (
        "immutable id, in Deleted Items (by Deleted Items' id as read without immutable ids): "
        "by its id"
    )
    folder_reads = [p for m, p, prefer in fake.requests if p == "/me/mailFolders/deleteditems"]
    assert len(folder_reads) == 2
    first = next(r for r in fake.requests if r[1] == "/me/mailFolders/deleteditems")
    assert first[2] == 'IdType="ImmutableId"', "the form every contact read uses comes first"


# ── Under the tiers' guards ───────────────────────────────────────────────


def test_under_live_writes_guard_every_request_goes_out_and_none_is_a_send():
    """`live_write`'s guard (`NeverSends`) holds each request the purge makes, even the
    longest chain (a refusal, the move, the purge), and classes none as a send."""

    class Watching(NeverSends):
        def __init__(self) -> None:
            super().__init__(tier="live_write")
            self.seen: list[tuple[str, object]] = []

        def before(self, method, url, body, existing=None):
            self.seen.append((method, classify(method, url, body, existing)))
            super().before(method, url, body, existing)

    fake = FakeGraph(outside="refused")
    contact = fake.add(LIVE_WRITE_NAME)
    guard = Watching()

    with guarding(guard), pytest.warns(UserWarning):
        purge_test_contacts(
            _credential(), [contact["immutable"]], transport=httpx.MockTransport(fake)
        )

    assert fake.where(contact) == PURGES
    assert len(guard.seen) == len(fake.requests), "every request passed through the guard"
    assert {m for m, _ in guard.seen} == {"GET", "POST", "DELETE"}
    assert [sent for _, sent in guard.seen if sent] == []


def test_under_a_read_only_guard_the_purge_is_refused_before_it_leaves():
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME)

    with guarding(ReadOnly(tier="live")), pytest.raises(WriteRefused):
        purge_test_contacts(
            _credential(), [contact["immutable"]], transport=httpx.MockTransport(fake)
        )

    assert fake.writes() == [], "the POST never reached Graph"
    assert fake.where(contact) == CONTACTS


# ── clean and leftovers ───────────────────────────────────────────────────


def _account(**kwargs):
    fake = FakeGraph(**kwargs)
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


def _second_pages(fake: FakeGraph) -> list[tuple[str, str]]:
    return [(path, prefer) for path, skip, prefer in fake.pages if skip]


def test_leftovers_and_clean_follow_every_page_of_both_listings():
    """Two to a page: the third marked contact in each folder is on page two."""
    fake, old, new, strangers = _account(page_size=2)
    more = fake.add(f"{LIVE_WRITE_NAME} Second", folder=CONTACTS)

    left = live_mailbox.cmd_leftovers(_mailbox(fake), None)
    assert len(left["leftovers"]["contacts_in_deleted_items"]) == 3
    assert len(left["leftovers"]["contacts"]) == 2
    assert _second_pages(fake) == [
        ("/me/contacts", 'IdType="ImmutableId"'),
        (f"/me/contactFolders/{BIN}/contacts", 'IdType="ImmutableId"'),
    ], "the next page asks for immutable ids too"

    answer = live_mailbox.cmd_clean(_mailbox(fake), None)
    assert answer["deleted"]["contacts_in_deleted_items"] == 3
    assert answer["deleted"]["contacts"] == 2
    assert all(fake.where(c) == PURGES for c in [*old, new, more])


def test_a_teardowns_sweep_follows_every_page():
    fake = FakeGraph(page_size=2)
    address = "live.write.undo@example.com"
    moved = [fake.add(LIVE_WRITE_NAME, folder=BIN, address=address) for _ in range(3)]

    with pytest.warns(UserWarning):
        ways = purge_test_contacts(
            _credential(), [], address=address, transport=httpx.MockTransport(fake)
        )

    assert len(ways) == 3
    assert all(fake.where(c) == PURGES for c in moved)
    assert _second_pages(fake) == [(f"/me/contactFolders/{BIN}/contacts", 'IdType="ImmutableId"')]


def test_a_listing_past_its_page_cap_raises_rather_than_stop_quietly():
    fake = FakeGraph(page_size=2)
    for _ in range(5):
        fake.add(LIVE_WRITE_NAME)
    http = _http(fake)
    params = {"$select": "id", "$top": "2"}

    assert len(live_mailbox._get_all(http, "/me/contacts", params, IMMUTABLE_IDS, pages=3)) == 5
    with pytest.raises(ListingTooLongError, match="/me/contacts runs past 2 pages"):
        live_mailbox._get_all(http, "/me/contacts", params, IMMUTABLE_IDS, pages=2)


def _check_leftovers_with(monkeypatch, cleaned: dict) -> int:
    monkeypatch.delenv(PAIR_CONFIG_DIR_ENV, raising=False)
    answers = {
        "clean": cleaned,
        "leftovers": {"leftovers": {"contacts_in_deleted_items": []}, "total": 0},
    }
    monkeypatch.setattr(live_mailbox, "run", lambda role, command: answers[command])
    return live_mailbox.check_leftovers(clean=True)


def test_check_leftovers_prints_how_each_contact_was_purged(monkeypatch, capsys):
    cleaned = {
        "deleted": {"contacts_in_deleted_items": 23},
        "kept": [],
        "contact_purges": {"immutable id, in Deleted Items: by its id": 23},
        "not_purged": [],
    }

    assert _check_leftovers_with(monkeypatch, cleaned) == 0
    said = capsys.readouterr().out
    assert "contacts purged, immutable id, in Deleted Items: by its id: 23" in said
    assert "not purged" not in said


def test_check_leftovers_prints_each_contact_not_purged(monkeypatch, capsys):
    cleaned = {
        "deleted": {"contacts_in_deleted_items": 0},
        "kept": [],
        "contact_purges": {},
        "not_purged": [f"{LIVE_WRITE_NAME}: no way purged a marked contact (...)"],
    }

    _check_leftovers_with(monkeypatch, cleaned)
    said = capsys.readouterr().out
    assert f"  not purged: {LIVE_WRITE_NAME}: no way purged a marked contact (...)" in said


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


def test_a_teardown_says_so_when_an_id_no_longer_reads():
    fake = FakeGraph()

    with pytest.warns(UserWarning) as said:
        ways = purge_test_contacts(_credential(), ["reg+9/0="], transport=httpx.MockTransport(fake))

    assert ways == [GONE]
    assert [str(w.message) for w in said] == [f"live observation (contact purge): {GONE}"]
    assert fake.writes() == []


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
            ["reg+gone/0="],
            address=address.upper(),
            transport=httpx.MockTransport(fake),
        )

    assert ways == [GONE, "immutable id, in Deleted Items: by its id"]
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
