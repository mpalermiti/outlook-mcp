"""The live tiers' contact purge, tested offline against a fake Graph.

On Outlook.com a contact DELETE only moves the contact to Deleted Items, out of every
listing, and a birthday it had keeps its series on the read-only Birthdays calendar. So
``tests/live_mailbox.py`` purges marked test contacts instead: ``clean`` and the live
tests' own clean-ups (``purge_test_contacts``). That code only runs for real inside the
live tiers, which CI never selects, so it is pinned here, over a fake account that
answers as Graph is known to or might.

Known (live, 12-09, `clean` on the main test account, then evals probe
p45_purged_contact_folder_a): a purge by immutable id in Deleted Items answers 2xx, and
the contact still reads by its id afterwards from Recoverable Items' Purges folder,
which Graph names `recoverableitemspurges` (not in the v1.0 docs, but taken, in both
id forms). So the fake keeps a purged contact readable in Purges, named, by default.
Still to settle: a purge outside Deleted Items, and a purge by a regular id. Nothing
here reaches the network.
"""

from __future__ import annotations

import itertools
import json
import os
import subprocess
import sys
from pathlib import Path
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
    CLEAN_CAP_ENV,
    DEFAULT_CLEAN_CAP,
    DEFAULT_PAIR_CLEAN_CAP,
    GONE,
    IMMUTABLE_IDS,
    PAIR_CLEAN_CAP_ENV,
    CappedWrites,
    Contacts,
    ListingTooLongError,
    NotMarkedError,
    PurgeError,
    Refused,
    WriteCapReachedError,
    clean_cap,
    purge_test_contacts,
)

# Ids carry `/`, `+` and `=`, as Graph's immutable ids do: the fake checks every path
# segment went out quoted, so a missing quote fails here rather than live.
BIN = "deleted/items+folder="
CONTACTS = "contacts-folder"
TOP = "top/of+store="  # msgfolderroot: the parent of Contacts and Deleted Items
ELSEWHERE = "elsewhere/folder="  # a folder of the user's own, under the top
RI_ROOT = "recoverable/root+items="  # Recoverable Items' root, outside the top
PURGES = "recoverable/purges+folder="
DELETIONS = "recoverable/deletions+folder="
GONE_FOLDER = "(no longer reads)"
FOLDERS = {
    BIN: ("Deleted Items", TOP),
    CONTACTS: ("Contacts", TOP),
    ELSEWHERE: ("Elsewhere", TOP),
    PURGES: ("Purges", RI_ROOT),
    DELETIONS: ("Deletions", RI_ROOT),
}
WELL_KNOWN = {
    "deleteditems": BIN,
    "recoverableitemsdeletions": DELETIONS,
    "recoverableitemspurges": PURGES,
}
PURGED = {PURGES, DELETIONS, GONE_FOLDER}
# Where the default fake's purge leaves a contact, as the report names it: Purges, by the
# well-known name Graph takes for it (p45_purged_contact_folder_a, 12-09).
IN_PURGES = "now in Recoverable Items (purges)"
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
    a contact there. ``purge_to`` is where a purge puts the contact: ``PURGES`` (as
    live, still readable by its immutable id), ``DELETIONS``, ``ELSEWHERE`` (a folder
    outside Recoverable Items) or ``GONE_FOLDER`` (it no longer reads). ``purges_name``
    says whether Graph takes ``recoverableitemspurges`` as a well-known name: it does
    (p45_purged_contact_folder_a, 12-09), though the v1.0 docs don't list it; off, Purges
    can't be named. ``folder_miss`` is what a read through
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
        purge_to: str = PURGES,
        purges_name: bool = True,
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
        self.purge_to = purge_to
        self.purges_name = purges_name
        self.folder_miss = folder_miss
        self.refuse_regular_read = refuse_regular_read
        self.fail = fail
        self.page_size = page_size
        self.bin_plain = bin_plain
        self.bin_parent = bin_parent
        self.contacts: dict[str, dict] = {}
        # Inbox rules and Focused Inbox overrides (7b step 2), Graph-shaped; a status in
        # `rules_fail` answers the rules listing instead.
        self.rules: list[dict] = []
        self.overrides: list[dict] = []
        self.rules_fail: int | None = None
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
        """The contact an id reads. A regular id changes when its contact moves, so a
        contact moved out of the user's folders reads by its immutable id only."""
        for c in self.contacts.values():
            if c["folder"] == GONE_FOLDER:
                continue
            ids = (c["immutable"], c["regular"]) if c["folder"] in (CONTACTS, BIN) else ()
            if contact_id in ids or contact_id == c["immutable"]:
                return c
        return None

    def _folder(self, folder_id: str, *, immutable: bool) -> dict:
        name, parent = FOLDERS[folder_id]
        shown = folder_id if immutable or folder_id != BIN else self.bin_plain
        return {"id": shown, "displayName": name, "parentFolderId": parent}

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
            if parts[:2] == ["me", "mailFolders"] and len(parts) == 3:
                key = parts[2]
                if key == "recoverableitemspurges" and not self.purges_name:
                    return gone(400)
                if key in WELL_KNOWN:
                    return httpx.Response(
                        200, json=self._folder(WELL_KNOWN[key], immutable=immutable)
                    )
                return gone()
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
            if path == "/me/mailFolders/inbox/messageRules":
                if self.rules_fail:
                    return httpx.Response(self.rules_fail, json={"error": {"code": "Denied"}})
                return httpx.Response(200, json={"value": [dict(r) for r in self.rules]})
            if path == "/me/inferenceClassification/overrides":
                return httpx.Response(200, json={"value": [dict(o) for o in self.overrides]})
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
            if found is None or found["folder"] not in (CONTACTS, BIN):
                return gone()
            if contact_id == found["regular"] and not self.regular_ids:
                return gone(400)
            if found["folder"] == BIN:
                if not (self.folder_path_in_bin if in_folder else self.contacts_path_in_bin):
                    return gone(400)
                if self.in_bin == "purges":
                    self._move(found, self.purge_to)
                return httpx.Response(204)
            if in_folder:
                return gone()
            if self.outside == "refused":
                return gone(400)
            if self.outside == "purges":
                self._move(found, self.purge_to)
            elif self.outside == "moves":
                self._move(found, BIN)
            return httpx.Response(204)

        if method == "DELETE" and parts[:4] == ["me", "mailFolders", "inbox", "messageRules"]:
            before = len(self.rules)
            self.rules = [r for r in self.rules if r["id"] != parts[4]]
            return httpx.Response(204) if len(self.rules) < before else gone()
        if method == "DELETE" and parts[:3] == ["me", "inferenceClassification", "overrides"]:
            before = len(self.overrides)
            self.overrides = [o for o in self.overrides if o["id"] != parts[3]]
            return httpx.Response(204) if len(self.overrides) < before else gone()

        if method == "DELETE" and parts[:2] == ["me", "contacts"] and len(parts) == 3:
            found = self._find(parts[2])
            if found is None:
                return gone()
            self._move(found, DELETIONS if found["folder"] == BIN else BIN)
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
    """What 7a step 5 and the 12-09 clean did live: one POST, by the immutable id, asking
    for immutable ids; then the contact still reads by its id, from Purges in
    Recoverable Items, which counts as purged."""
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == f"immutable id, in Deleted Items: by its id; {IN_PURGES}"
    assert fake.where(contact) == PURGES
    assert fake.writes() == [("POST", f"/me/contacts/{contact['immutable']}/permanentDelete")]
    posted = [prefer for m, _, prefer in fake.requests if m == "POST"]
    assert posted == ['IdType="ImmutableId"']
    methods = [r[:2] for r in fake.requests]
    post = methods.index(fake.writes()[0])
    assert ("GET", f"/me/contacts/{contact['immutable']}") in methods[post + 1 :]


def test_ids_with_a_slash_a_plus_and_an_equals_sign_go_out_quoted():
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)
    gone = fake.add(LIVE_WRITE_NAME)
    gone["folder"] = GONE_FOLDER

    _contacts(fake).purge(contact["immutable"])
    _contacts(fake).purge(gone["immutable"])

    assert "/v1.0/me/contacts/imm%2F1%2Bx%3D/permanentDelete" in fake.raw
    assert "/v1.0/me/contactFolders/deleted%2Fitems%2Bfolder%3D/contacts/imm%2F2%2Bx%3D" in (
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


def test_outside_deleted_items_a_purge_that_lands_in_recoverable_items_counts():
    fake = FakeGraph(outside="purges")
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == f"immutable id, outside Deleted Items: by its id; {IN_PURGES}"
    assert fake.where(contact) == PURGES
    assert len(fake.writes()) == 1


def test_a_purged_contact_that_no_longer_reads_counts_and_is_said_so():
    """Gone by its id (404) and through Deleted Items' folder (404)."""
    fake = FakeGraph(purge_to=GONE_FOLDER)
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == "immutable id, outside Deleted Items: by its id; now gone"
    assert [r[:2] for r in fake.requests[-2:]] == [
        ("GET", f"/me/contacts/{contact['immutable']}"),
        ("GET", f"/me/contactFolders/{BIN}/contacts/{contact['immutable']}"),
    ], "after the purge, the contact is looked for by its id and in Deleted Items"


def test_a_400_from_deleted_items_folder_read_means_not_there():
    """Read through Deleted Items' folder, a contact not there may answer 400 rather
    than 404, the way To Do answers for a task its list doesn't hold."""
    fake = FakeGraph(purge_to=GONE_FOLDER, folder_miss=400)
    contact = fake.add(LIVE_WRITE_NAME)

    assert _contacts(fake).purge(contact["immutable"]) == (
        "immutable id, outside Deleted Items: by its id; now gone"
    )
    assert fake.where(contact) == GONE_FOLDER


# ── What counts as purged: Recoverable Items, positively, or nothing ──────


def test_purges_is_known_only_by_the_name_graph_takes_for_it():
    """Read asking for immutable ids, as the contact reads ask, and before any write, so
    a refusal there stops the purge before it writes."""
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    _contacts(fake).purge(contact["immutable"])

    methods = [(m, p, prefer) for m, p, prefer in fake.requests]
    named = methods.index(("GET", "/me/mailFolders/recoverableitemspurges", 'IdType="ImmutableId"'))
    first_write = next(i for i, (m, _, _) in enumerate(methods) if m == "POST")
    assert named < first_write
    assert not [p for _, p, _ in methods if p == f"/me/mailFolders/{PURGES}"], (
        "no folder is read by its id: a folder's parent never stands in for its name"
    )


def test_if_graph_does_not_name_purges_every_purge_fails_closed():
    """Nothing then identifies Purges, so nothing is counted: not its parent, not its
    display name."""
    fake = FakeGraph(purges_name=False)
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    with pytest.raises(PurgeError, match="in a folder other than Recoverable Items' Purges"):
        _contacts(fake).purge(contact["immutable"])
    assert len(fake.writes()) == 1


def test_a_purge_that_lands_in_deletions_is_not_counted():
    """Deletions is Recoverable Items too, but the user can still recover from it, and
    p45 never saw a purge land there: fail closed, naming it."""
    fake = FakeGraph(purge_to=DELETIONS)
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    with pytest.raises(PurgeError, match=r"in Recoverable Items \(deletions\), not Purges"):
        _contacts(fake).purge(contact["immutable"])


def test_a_purged_contact_in_a_folder_outside_recoverable_items_is_not_counted():
    """Readable by its id from a folder of the user's own: fail closed, saying so."""
    fake = FakeGraph(purge_to=ELSEWHERE)
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)

    with pytest.raises(PurgeError, match="in a folder other than Recoverable Items' Purges"):
        _contacts(fake).purge(contact["immutable"])
    assert len(fake.writes()) == 1


# ── A contact purged before (M1, review of #313) ───────────────────────────


def test_a_contact_already_in_purges_is_answered_with_no_write():
    """A purged contact still reads by its id, so a second purge of it would send a
    POST, a DELETE and a POST and then fail. It is known at the first read instead."""
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME, folder=BIN)
    contacts = _contacts(fake)
    contacts.purge(contact["immutable"])
    sent = len(fake.writes())

    again = contacts.purge(contact["immutable"])

    assert again == "immutable id, already in Recoverable Items (purges): nothing sent"
    assert len(fake.writes()) == sent
    assert fake.where(contact) == PURGES


def test_a_contact_already_in_purges_but_not_marked_is_still_refused():
    fake = FakeGraph()
    contact = fake.add("Someone Real", folder=PURGES)

    with pytest.raises(NotMarkedError):
        _contacts(fake).purge(contact["immutable"])
    assert fake.writes() == []


def test_a_teardown_given_one_contact_in_both_id_families_writes_once():
    """The review's R2: the same contact by its regular id and by its immutable id."""
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME)

    with pytest.warns(UserWarning):
        ways = purge_test_contacts(
            _credential(),
            [contact["regular"], contact["immutable"]],
            transport=httpx.MockTransport(fake),
        )

    assert ways == [
        f"regular id, outside Deleted Items: by its id; {IN_PURGES}",
        "immutable id, already in Recoverable Items (purges): nothing sent",
    ]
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
        f"regular id, outside Deleted Items: by its immutable id; {IN_PURGES} "
        "(refused first: by its id 400)"
    )
    assert fake.writes() == [
        ("POST", f"/me/contacts/{regular}/permanentDelete"),
        ("POST", f"/me/contacts/{contact['immutable']}/permanentDelete"),
    ]
    assert fake.where(contact) == PURGES


def test_a_regular_id_refused_on_read_with_immutable_ids_is_read_plainly_and_fails_closed():
    """Unproven either way: if Graph refuses a regular id in the URL while immutable ids
    are asked for, the contact is read without asking and purged by that id. With no
    immutable id to check by, not reading afterwards proves nothing (a regular id
    changes when its contact moves, a soft delete included), so it is not counted."""
    fake = FakeGraph(refuse_regular_read=True)
    contact = fake.add(LIVE_WRITE_NAME)
    regular = contact["regular"]

    with pytest.raises(PurgeError, match="gave no immutable id to check it by"):
        _contacts(fake).purge(regular)

    assert ("GET", f"/me/contacts/{regular}", "") in fake.requests
    assert fake.writes() == [("POST", f"/me/contacts/{regular}/permanentDelete")]


def test_a_regular_id_taken_is_said_so():
    fake = FakeGraph()
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["regular"])

    assert way == f"regular id, outside Deleted Items: by its id; {IN_PURGES}"
    assert len(fake.writes()) == 1


def test_refused_outside_deleted_items_it_is_moved_there_and_purged_from_there():
    fake = FakeGraph(outside="refused")
    contact = fake.add(LIVE_WRITE_NAME)

    way = _contacts(fake).purge(contact["immutable"])

    assert way == (
        f"immutable id, outside Deleted Items: moved to Deleted Items; by its id; {IN_PURGES} "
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
        f"by its id; {IN_PURGES}"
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

    assert way == (
        f"immutable id, in Deleted Items: by its folder; {IN_PURGES} (refused first: by its id 400)"
    )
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
        f"by its id; {IN_PURGES}"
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
        f"immutable id, in Deleted Items: by its id; {IN_PURGES}": 3,
        f"immutable id, outside Deleted Items: by its id; {IN_PURGES}": 1,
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


def _check_leftovers_with(monkeypatch, cleaned: dict, calls: list | None = None) -> int:
    monkeypatch.delenv(PAIR_CONFIG_DIR_ENV, raising=False)
    answers = {
        "clean": cleaned,
        "leftovers": {"leftovers": {"contacts_in_deleted_items": []}, "total": 0},
    }

    def fake_run(role, command, *rest):
        if calls is not None:
            calls.append((role, command, *rest))
        return answers[command]

    monkeypatch.setattr(live_mailbox, "run", fake_run)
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

    assert ways == [f"regular id, outside Deleted Items: by its id; {IN_PURGES}"]
    assert [str(w.message) for w in said] == [
        "live observation (contact purge): regular id, outside Deleted Items: by its id; "
        + IN_PURGES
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

    assert ways == [GONE, f"immutable id, in Deleted Items: by its id; {IN_PURGES}"]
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


# ── The write cap: a run never writes more than its booked estimate ───────
#
# The live tiers book one write estimate per run and per account (this project's traffic
# limits: 30 for the main account's clean, 20 for the pair's), and the first purging
# `clean` (12-09) wrote about 198 against 30.


def test_each_account_has_its_own_cap_with_defaults_inside_its_booking():
    assert clean_cap({}) == clean_cap({}, "main") == DEFAULT_CLEAN_CAP == 25
    assert clean_cap({}, "pair") == DEFAULT_PAIR_CLEAN_CAP == 20
    both = {CLEAN_CAP_ENV: "30", PAIR_CLEAN_CAP_ENV: "20"}
    assert (clean_cap(both, "main"), clean_cap(both, "pair")) == (30, 20)
    assert clean_cap({CLEAN_CAP_ENV: "30"}, "pair") == 20, "the main cap is not the pair's"
    assert clean_cap({CLEAN_CAP_ENV: " "}) == 25, "blank is unset"


@pytest.mark.parametrize("bad", ["0", "-3", "thirty", "2.5"])
@pytest.mark.parametrize("name", [CLEAN_CAP_ENV, PAIR_CLEAN_CAP_ENV])
def test_a_cap_set_to_something_unusable_is_refused_not_replaced(name, bad):
    """Set but not a number of writes: say so, rather than run on a default."""
    role = "pair" if name == PAIR_CLEAN_CAP_ENV else "main"
    with pytest.raises(Refused, match=name):
        clean_cap({name: bad}, role)


def test_clean_refuses_a_max_writes_below_one():
    fake = FakeGraph()
    fake.add(LIVE_WRITE_NAME, folder=BIN)

    with pytest.raises(Refused, match="--max-writes"):
        live_mailbox.cmd_clean(_mailbox(fake), SimpleNamespace(max_writes=0))
    assert fake.writes() == []


def test_capped_writes_refuses_the_write_past_the_cap_before_it_leaves():
    fake = FakeGraph()
    made = [fake.add(LIVE_WRITE_NAME, folder=BIN) for _ in range(3)]
    http = CappedWrites(_http(fake), 2)
    paths = [f"/me/contacts/{quote(c['immutable'], safe='')}/permanentDelete" for c in made]

    http.post(paths[0])
    http.delete(f"/me/contacts/{quote(made[1]['immutable'], safe='')}")
    with pytest.raises(WriteCapReachedError, match="2 writes"):
        http.post(paths[2])

    assert len(fake.writes()) == 2 and http.used == 2
    http.get("/me/contacts")  # reads still pass


def test_clean_stops_at_its_write_cap_and_the_next_run_carries_on():
    fake = FakeGraph()
    marked = [fake.add(LIVE_WRITE_NAME, folder=BIN) for _ in range(5)]

    answer = live_mailbox.cmd_clean(_mailbox(fake), SimpleNamespace(max_writes=3))

    assert (answer["capped"], answer["writes"], answer["max_writes"]) == (True, 3, 3)
    assert answer["deleted"]["contacts_in_deleted_items"] == 3
    assert len(fake.writes()) == 3, "the fourth purge never left"
    assert sum(fake.where(c) == BIN for c in marked) == 2

    again = live_mailbox.cmd_clean(_mailbox(fake), SimpleNamespace(max_writes=3))
    assert (again["capped"], again["writes"]) == (False, 2)
    assert all(fake.where(c) == PURGES for c in marked)


def test_clean_takes_its_cap_from_the_environment_when_none_is_given(monkeypatch):
    monkeypatch.setenv(CLEAN_CAP_ENV, "2")
    fake = FakeGraph()
    for _ in range(4):
        fake.add(LIVE_WRITE_NAME, folder=BIN)

    answer = live_mailbox.cmd_clean(_mailbox(fake), None)

    assert (answer["capped"], answer["writes"], answer["max_writes"]) == (True, 2, 2)


def test_a_purge_the_cap_stopped_midway_is_never_counted():
    """Refused outside Deleted Items, moved there, and then the cap: the contact waits
    in Deleted Items for the next run, and nothing counts it purged."""
    fake = FakeGraph(outside="refused")
    contact = fake.add(LIVE_WRITE_NAME)

    answer = live_mailbox.cmd_clean(_mailbox(fake), SimpleNamespace(max_writes=2))

    assert answer["capped"] is True
    assert answer["deleted"]["contacts"] == 0 and answer["contact_purges"] == {}
    assert [m for m, _ in fake.writes()] == ["POST", "DELETE"]
    assert fake.where(contact) == BIN


def test_check_leftovers_passes_the_cap_and_fails_a_capped_clean(monkeypatch, capsys):
    monkeypatch.setenv(CLEAN_CAP_ENV, "30")
    calls: list = []
    cleaned = {
        "deleted": {"contacts_in_deleted_items": 30},
        "kept": [],
        "contact_purges": {},
        "not_purged": [],
        "writes": 30,
        "max_writes": 30,
        "capped": True,
    }

    assert _check_leftovers_with(monkeypatch, cleaned, calls) == 1, "the next run must go on"
    assert calls[0] == ("main", "clean", "--max-writes", "30")
    said = capsys.readouterr().out
    assert "main: 30 write(s), at most 30" in said
    assert "stopped at its write cap of 30: run clean again for the rest" in said


def test_check_leftovers_gives_each_account_its_own_cap(monkeypatch, capsys):
    monkeypatch.setenv(CLEAN_CAP_ENV, "30")
    monkeypatch.setenv(PAIR_CLEAN_CAP_ENV, "20")
    calls: list = []
    cleaned = {"deleted": {}, "kept": [], "writes": 0, "capped": False}
    answers = {
        "clean": cleaned,
        "leftovers": {"leftovers": {}, "total": 0},
    }

    def fake_run(role, command, *rest):
        calls.append((role, command, *rest))
        return answers[command]

    monkeypatch.setattr(live_mailbox, "run", fake_run)
    monkeypatch.setenv(PAIR_CONFIG_DIR_ENV, "/pair")

    assert live_mailbox.check_leftovers(clean=True) == 0
    assert [c for c in calls if c[1] == "clean"] == [
        ("main", "clean", "--max-writes", "30"),
        ("pair", "clean", "--max-writes", "20"),
    ]
    said = capsys.readouterr().out
    assert "main: 0 write(s), at most 30" in said and "pair: 0 write(s), at most 20" in said


def test_check_leftovers_uses_the_default_cap_without_one_set(monkeypatch, capsys):
    monkeypatch.delenv(CLEAN_CAP_ENV, raising=False)
    calls: list = []
    cleaned = {"deleted": {}, "kept": [], "writes": 0, "max_writes": 25, "capped": False}

    assert _check_leftovers_with(monkeypatch, cleaned, calls) == 0
    assert calls[0] == ("main", "clean", "--max-writes", "25")
    assert "write cap" not in capsys.readouterr().out


def test_a_teardowns_sweep_stops_at_its_cap_and_says_what_it_left():
    fake = FakeGraph()
    address = "live.write.undo@example.com"
    moved = [fake.add(LIVE_WRITE_NAME, folder=BIN, address=address) for _ in range(4)]

    with pytest.warns(UserWarning) as said:
        ways = purge_test_contacts(
            _credential(), [], address=address, sweep_cap=2, transport=httpx.MockTransport(fake)
        )

    assert len(ways) == 2
    assert sum(fake.where(c) == BIN for c in moved) == 2
    assert len(fake.writes()) == 2
    assert (
        "live observation (contact purge): the Deleted Items sweep stopped at its cap of "
        "2 writes; 2 marked contact(s) with the test's address left for clean"
    ) in [str(w.message) for w in said]


def test_the_teardown_sweep_cap_defaults_to_five():
    assert live_mailbox.SWEEP_CAP == 5


# ── The runner hands the cap to the container ─────────────────────────────

SCRIPT = Path(__file__).resolve().parent.parent / "scripts" / "live-tests.sh"


def _runner(tmp_path: Path, *args: str) -> tuple[subprocess.CompletedProcess, str]:
    """``scripts/live-tests.sh`` with a ``docker`` that logs each call and succeeds:
    the build hands back an image id, and nothing runs."""
    env_file = tmp_path / "live-tests.env"
    env_file.write_text(
        "OUTLOOK_MCP_TEST_ACCOUNT=main@example.com\n"
        "OUTLOOK_MCP_TEST_PAIR=pair@example.com\n"
        "OUTLOOK_MCP_LIVE_VOLUME=cap-test-main\n"
        "OUTLOOK_MCP_LIVE_PAIR_VOLUME=cap-test-pair\n"
    )
    bin_dir = tmp_path / "bin"
    bin_dir.mkdir()
    calls = tmp_path / "docker-calls"
    docker = bin_dir / "docker"
    docker.write_text(
        "#!/bin/sh\n"
        f'echo "$*" >> "{calls}"\n'
        'if [ "$1" = build ]; then\n'
        "  while [ $# -gt 0 ]; do\n"
        '    if [ "$1" = --iidfile ]; then echo sha256:fake > "$2"; fi\n'
        "    shift\n"
        "  done\n"
        "fi\n"
        "exit 0\n"
    )
    docker.chmod(0o755)
    env = {k: v for k, v in os.environ.items() if k != "OUTLOOK_MCP_LIVE_ENV_FILE"}
    env["PATH"] = f"{bin_dir}{os.pathsep}{env.get('PATH', '')}"
    result = subprocess.run(
        ["bash", str(SCRIPT), "--env-file", str(env_file), *args],
        capture_output=True,
        text=True,
        env=env,
        timeout=60,
    )
    return result, calls.read_text() if calls.exists() else ""


runner_only = pytest.mark.skipif(sys.platform == "win32", reason="the runner is a bash script")


@runner_only
def test_the_runner_passes_cleans_cap_into_the_container(tmp_path):
    result, calls = _runner(tmp_path, "--max-writes", "30", "clean")

    assert result.returncode == 0, result.stderr
    (run,) = [line for line in calls.splitlines() if line.startswith("run ")]
    assert f"-e {CLEAN_CAP_ENV}=30" in run
    assert run.endswith("python -m tests.live_mailbox check-leftovers --clean")


@runner_only
def test_the_runner_passes_the_pairs_cap_on_its_own(tmp_path):
    result, calls = _runner(tmp_path, "--max-writes", "30", "--pair-max-writes", "20", "clean")

    assert result.returncode == 0, result.stderr
    (run,) = [line for line in calls.splitlines() if line.startswith("run ")]
    assert f"-e {CLEAN_CAP_ENV}=30" in run and f"-e {PAIR_CLEAN_CAP_ENV}=20" in run


@runner_only
def test_without_a_cap_the_runner_sets_none_and_the_default_applies(tmp_path):
    result, calls = _runner(tmp_path, "clean")

    assert result.returncode == 0, result.stderr
    assert CLEAN_CAP_ENV not in calls


@runner_only
@pytest.mark.parametrize(
    ("args", "why"),
    [
        (["--max-writes", "thirty", "clean"], "--max-writes takes a number"),
        (["--max-writes", "0", "clean"], "--max-writes takes a number"),
        (["--max-writes", "", "clean"], "--max-writes takes a number"),
        (["--max-writes", "30", "live_write"], "--max-writes is for clean"),
        (["--pair-max-writes", "x", "clean"], "--pair-max-writes takes a number"),
        (["--pair-max-writes", "20", "leftovers"], "--pair-max-writes is for clean"),
    ],
)
def test_the_runner_refuses_a_cap_it_cannot_use(tmp_path, args, why):
    result, calls = _runner(tmp_path, *args)

    assert result.returncode == 2
    assert why in result.stderr
    assert "run " not in calls


# ── The live tests' inbox rules and overrides (7b step 2) ─────────────────

_TIDY_NAME = "outlook-mcp tidy 2026-12-11 Ab3_-x"


def _rule(rule_id: str, *, name: str = _TIDY_NAME, sender: str | None = None, **extra) -> dict:
    from tests.live_guard import LIVE_RULE_SENDER

    address = LIVE_RULE_SENDER if sender is None else sender
    return {
        "id": rule_id,
        "displayName": name,
        "sequence": 3,
        "isEnabled": True,
        "conditions": {"fromAddresses": [{"emailAddress": {"address": address}}], **extra},
        "actions": {"moveToFolder": "folder-1", "stopProcessingRules": False},
    }


def _override(override_id: str, address: str) -> dict:
    return {
        "id": override_id,
        "classifyAs": "other",
        "senderEmailAddress": {"address": address},
    }


def _ruled_account():
    from tests.live_guard import LIVE_RULE_SENDER

    fake = FakeGraph()
    ours = _rule("rule-ours")
    fake.rules = [
        ours,
        # The owner's own tidy rule, for a real sender: never touched.
        _rule("rule-owner-tidy", sender="news@example.org"),
        # Named by someone else, for our sender: never touched.
        _rule("rule-hand-made", name="Newsletters"),
        # Tidy's name and our sender, but another condition too: not one a test made.
        _rule("rule-wider", subjectContains=["invoice"]),
        # Two senders, ours among them: not one a test made.
        {
            **_rule("rule-two"),
            "conditions": {
                "fromAddresses": [
                    {"emailAddress": {"address": LIVE_RULE_SENDER}},
                    {"emailAddress": {"address": "boss@example.org"}},
                ]
            },
        },
    ]
    fake.overrides = [
        _override("ov-ours", LIVE_RULE_SENDER.upper()),
        _override("ov-owner", "friend@example.org"),
    ]
    return fake


def test_is_test_rule_takes_only_tidys_name_and_the_live_sender():
    fake = _ruled_account()
    found = [r["id"] for r in fake.rules if live_mailbox.is_test_rule(r)]
    assert found == ["rule-ours"]
    assert not live_mailbox.is_test_rule({"displayName": _TIDY_NAME})
    assert not live_mailbox.is_test_rule("not a rule")


def test_leftovers_lists_the_live_tests_rule_and_override_and_nothing_else():
    fake = _ruled_account()

    answer = live_mailbox.cmd_leftovers(_mailbox(fake), None)

    assert answer["leftovers"]["inbox_rules"] == [_TIDY_NAME]
    assert len(answer["leftovers"]["overrides"]) == 1
    assert "@" not in json.dumps(answer["leftovers"]["overrides"]), "no address is shown"
    assert answer["total"] == 2 and answer["notes"] == []
    assert fake.writes() == []


def test_clean_removes_only_the_live_tests_rule_and_override():
    fake = _ruled_account()

    answer = live_mailbox.cmd_clean(_mailbox(fake), None)

    assert answer["deleted"]["inbox_rules"] == 1
    assert answer["deleted"]["overrides"] == 1
    assert [r["id"] for r in fake.rules] == [
        "rule-owner-tidy",
        "rule-hand-made",
        "rule-wider",
        "rule-two",
    ]
    assert [o["id"] for o in fake.overrides] == ["ov-owner"]
    assert fake.writes() == [
        ("DELETE", "/me/mailFolders/inbox/messageRules/rule-ours"),
        ("DELETE", "/me/inferenceClassification/overrides/ov-ours"),
    ]


def test_clean_stops_at_its_write_cap_on_rules_too():
    fake = _ruled_account()
    fake.rules.append(_rule("rule-ours-2"))

    answer = live_mailbox.cmd_clean(_mailbox(fake), SimpleNamespace(max_writes=1))

    assert answer["capped"] is True and answer["writes"] == 1
    assert [r["id"] for r in fake.rules if live_mailbox.is_test_rule(r)] == ["rule-ours-2"]


def test_a_mailbox_that_refuses_its_rules_listing_is_noted_not_failed():
    fake = _ruled_account()
    fake.rules_fail = 403

    left = live_mailbox.cmd_leftovers(_mailbox(fake), None)
    assert left["leftovers"]["inbox_rules"] == []
    assert left["notes"] == ["inbox rules not listed (403)"]
    cleaned = live_mailbox.cmd_clean(_mailbox(fake), None)
    assert cleaned["deleted"]["inbox_rules"] == 0
    assert cleaned["notes"] == ["inbox rules not listed (403)"]
    assert cleaned["deleted"]["overrides"] == 1


def test_a_rules_listing_past_its_page_cap_is_noted_never_read_as_empty(monkeypatch):
    """`get_all` raises past its cap rather than stop quietly; `leftovers` says the rules
    weren't listed, and `clean` removes none of them (review of 1020309, N-f)."""
    fake = _ruled_account()
    box = _mailbox(fake)
    real = box.get_all

    def capped(path, params=None, pages=20):
        if path == live_mailbox.RULES:
            raise live_mailbox.ListingTooLongError(f"{path} runs past {pages} pages")
        return real(path, params, pages=pages)

    monkeypatch.setattr(box, "get_all", capped)
    left = live_mailbox.cmd_leftovers(box, None)
    assert left["leftovers"]["inbox_rules"] == []
    assert left["notes"] == ["inbox rules not listed (ListingTooLongError)"]
    cleaned = live_mailbox.cmd_clean(box, None)
    assert cleaned["deleted"]["inbox_rules"] == 0
    assert [r["id"] for r in fake.rules if live_mailbox.is_test_rule(r)] == ["rule-ours"]
