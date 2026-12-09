"""A test account's mailbox seen from outside the test: find, clean up, answer.

The ``live_send`` tier sends from the main test account to its pair, then needs to
look in the pair's mailbox, and both need cleaning up afterwards. Each account's
sign-in lives in its own settings directory (and, on Linux, its token cache under
``$HOME/.IdentityService``), so an account is reached by starting a process pointed
at its directory — never by switching accounts inside the test process::

    python -m tests.live_mailbox --as pair find --marker "<subject marker>" --wait 180

:func:`run` does that from a test, and ``check-leftovers`` (what
``scripts/live-tests.sh`` runs after a writing tier) does it for both accounts;
``check-leftovers --clean`` (``scripts/live-tests.sh clean``) first deletes what a
crash left, where deleting it sends nothing.

Contacts are purged, never only deleted: on Outlook.com a contact DELETE moves it to
Deleted Items, out of every listing, and a birthday it had stays behind on the
read-only Birthdays calendar. :class:`Contacts` finds and purges them, for ``clean``
and, in process, for the live tests' own clean-ups (:func:`purge_test_contacts`).

Guarded on its own, whatever the caller asks:

* It reads ``/me`` first, and refuses unless the account is the one ``--as`` names
  (``OUTLOOK_MCP_TEST_ACCOUNT`` or ``OUTLOOK_MCP_TEST_PAIR``).
* It deletes only items that carry a live-test marker (``tests/live_guard.MARKERS``),
  and never a meeting that has attendees: deleting one sends a cancellation, or
  answers the organizer. A contact is purged only after a fresh read of it shows a
  marker: a purge can't be undone.
* It sends only with ``--allow-send``: ``reply`` and ``accept``, once each, and only
  to the other test account. The calling test counts that send against its run's
  budget before it starts this process.

Output is one JSON object on the last line of stdout. Addresses never appear in
it: a sender is reported as ``account``, ``pair`` or ``other``.
"""

from __future__ import annotations

import argparse
import functools
import json
import os
import subprocess
import sys
import time
import warnings
from collections.abc import Iterable
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import quote

REPO = Path(__file__).resolve().parent.parent
GRAPH = "https://graph.microsoft.com/v1.0"
TOKEN_SCOPE = "https://graph.microsoft.com/.default"
FOLDERS = ("inbox", "junkemail", "sentitems", "deleteditems", "drafts")
POLL_SECONDS = 10


class Refused(SystemExit):
    """The helper will not do what it was asked."""

    def __init__(self, why: str) -> None:
        super().__init__(f"live_mailbox refused: {why}")


# ── From a test: start the helper as one of the two accounts ──────────────


class MailboxError(RuntimeError):
    pass


def run(role: str, *args: str, timeout: float = 420) -> dict:
    """Run the helper as ``role`` ("main" or "pair") and return its JSON answer."""
    from tests.live_guard import settings_from

    settings = settings_from(os.environ)
    env = dict(os.environ)
    if role == "pair":
        if not settings.pair_config_dir:
            raise MailboxError("the pair account's settings directory is not mounted")
        env.update(HOME=settings.pair_config_dir, OUTLOOK_MCP_CONFIG_DIR=settings.pair_config_dir)
    proc = subprocess.run(
        [sys.executable, "-m", "tests.live_mailbox", "--as", role, *args],
        cwd=REPO,
        env=env,
        capture_output=True,
        text=True,
        timeout=timeout,
    )
    answer = _last_json(proc.stdout)
    if proc.returncode != 0 or answer is None:
        # The unencrypted-cache notice is expected in the container; leave it out.
        lines = [x for x in (proc.stderr or "").strip().splitlines() if "unencrypted" not in x]
        tail = "\n".join(lines[-6:])
        if "service abuse mode" in (proc.stderr or ""):
            tail = (
                "Microsoft reports the account is in service abuse mode: locked until its "
                "owner signs in on the web and verifies it. " + tail
            )
        raise MailboxError(f"live_mailbox --as {role} {args[0]} failed ({proc.returncode}): {tail}")
    return answer


def _last_json(stdout: str) -> dict | None:
    for line in reversed((stdout or "").strip().splitlines()):
        if line.startswith("{"):
            try:
                return json.loads(line)
            except ValueError:
                return None
    return None


# ── Inside the helper process ──────────────────────────────────────────────


class Mailbox:
    """Raw Graph calls as the signed-in account, after checking who that is."""

    def __init__(self, role: str) -> None:
        import httpx

        from outlook_mcp.auth import AuthManager, _load_auth_record
        from outlook_mcp.config import load_config
        from tests.live_guard import identity_of, settings_from

        settings = settings_from(os.environ)
        self.expected = settings.account if role == "main" else settings.pair
        self.other = settings.pair if role == "main" else settings.account
        if not self.expected or not self.other:
            raise Refused("both test accounts must be named (OUTLOOK_MCP_TEST_ACCOUNT/_PAIR)")
        self.roles = {settings.account: "account", settings.pair: "pair"}

        auth = AuthManager(load_config())
        if not auth.try_cached_token():
            raise Refused(f"the {role} account is not signed in in this settings directory")
        token = auth.get_credential().get_token(TOKEN_SCOPE).token
        self.http = httpx.Client(
            base_url=GRAPH, headers={"Authorization": f"Bearer {token}"}, timeout=30
        )
        me = self.get("/me", {"$select": "userPrincipalName,mail"})
        record = _load_auth_record()
        if identity_of(me, getattr(record, "username", None)) != self.expected:
            raise Refused(f"the signed-in account is not the {role} test account")

    # Plain HTTP, raising on anything but success.
    def get(self, path: str, params: dict | None = None) -> dict:
        return _get(self.http, path, params)

    def get_all(self, path: str, params: dict | None = None, pages: int = 20) -> list[dict]:
        return _get_all(self.http, path, params, pages=pages)

    @functools.cached_property
    def contacts(self) -> Contacts:
        """Marked contacts, found and purged: never left in Deleted Items."""
        return Contacts(self.http)

    def role_of(self, address: str | None) -> str:
        return self.roles.get((address or "").strip().casefold(), "other")

    def sender_role(self, message: dict) -> str:
        return self.role_of(((message.get("from") or {}).get("emailAddress") or {}).get("address"))

    # Messages.
    def messages(self, marker: str, folders: list[str]) -> list[dict]:
        found = []
        for folder in folders:
            listing = self.get(
                f"/me/mailFolders/{folder}/messages",
                {
                    "$select": "id,subject,from,replyTo,conversationId,receivedDateTime",
                    "$orderby": "receivedDateTime desc",
                    "$top": "50",
                },
            )
            for m in listing.get("value", []):
                if marker in (m.get("subject") or ""):
                    full = self.get(f"/me/messages/{m['id']}")
                    found.append(
                        {
                            "id": m["id"],
                            "folder": folder,
                            "subject": m.get("subject"),
                            "from": self.sender_role(m),
                            "reply_to": [
                                self.role_of((r.get("emailAddress") or {}).get("address"))
                                for r in m.get("replyTo") or []
                            ],
                            "conversation_id": m.get("conversationId"),
                            "type": full.get("@odata.type", "#microsoft.graph.message"),
                            "meeting_message_type": full.get("meetingMessageType"),
                        }
                    )
        return found

    def permanently_delete(self, message_id: str) -> bool:
        response = self.http.post(f"/me/messages/{message_id}/permanentDelete")
        if response.status_code == 404:
            return False
        if response.is_success:
            return True
        if response.status_code not in (400, 405, 501):
            response.raise_for_status()  # throttled or failing: say so, don't settle for less
        # The account does not support permanentDelete: a plain DELETE instead.
        response = self.http.delete(f"/me/messages/{message_id}")
        if response.status_code == 404:
            return False
        response.raise_for_status()
        return True

    # Contacts: purged through `self.contacts` (`Contacts.purge`), never only deleted.

    # Events.
    def events(self, marker: str) -> list[dict]:
        found = []
        for e in self.get_all(
            "/me/calendar/events",
            {
                "$select": "id,subject,isCancelled,isOrganizer,organizer,attendees,responseStatus",
                "$top": "100",
            },
        ):
            if marker in (e.get("subject") or ""):
                found.append(
                    {
                        "id": e["id"],
                        "subject": e.get("subject"),
                        "is_cancelled": bool(e.get("isCancelled")),
                        "is_organizer": bool(e.get("isOrganizer")),
                        "organizer": self.role_of(
                            ((e.get("organizer") or {}).get("emailAddress") or {}).get("address")
                        ),
                        "response": (e.get("responseStatus") or {}).get("response"),
                        "attendees": [
                            {
                                "who": self.role_of((a.get("emailAddress") or {}).get("address")),
                                "response": (a.get("status") or {}).get("response"),
                            }
                            for a in e.get("attendees") or []
                        ],
                    }
                )
        return found


def _get(http, path: str, params: dict | None = None, headers: dict | None = None) -> dict:
    response = http.get(path, params=params, headers=headers)
    response.raise_for_status()
    return response.json()


class ListingTooLongError(RuntimeError):
    """A listing ran past its page cap, so what it would report is incomplete."""


def _get_all(
    http, path: str, params: dict | None = None, headers: dict | None = None, pages: int = 20
) -> list[dict]:
    """Every row of a listing, following ``@odata.nextLink`` for up to ``pages`` pages.

    Past the cap it raises (:class:`ListingTooLongError`) rather than stop quietly: a
    leftovers count or a clean-up that missed rows would read as complete.
    """
    found: list[dict] = []
    page = _get(http, path, params, headers)
    for _ in range(pages - 1):
        found += page.get("value", [])
        link = page.get("@odata.nextLink")
        if not link:
            return found
        page = _get(http, link, None, headers)
    found += page.get("value", [])
    if page.get("@odata.nextLink"):
        raise ListingTooLongError(
            f"{path} runs past {pages} pages; raise the cap rather than report part of it"
        )
    return found


def _q(value: str) -> str:
    return quote(value, safe="")


# ── Contacts: purged, never left in Deleted Items ──────────────────────────
#
# On Outlook.com a contact DELETE only moves the contact to Deleted Items, where
# neither /me/contacts nor a message listing shows it. A contact with a birthday has a
# series on the read-only Birthdays calendar, which Graph refuses to delete, and which
# stays while the contact sits there. Proven live (7a step 5, on the main test
# account): Deleted Items' contacts list at /me/contactFolders/{its id}/contacts, and
# `POST /me/contacts/{immutable id}/permanentDelete` there answers 204 and takes the
# birthday series with it at once.
#
# Live, 12-09 (`clean` on the main test account, 198 contacts): every purge answered
# 2xx, the contacts left Deleted Items, and each still read by its id from another
# folder. That is Graph's documented permanentDelete: the item goes to "the purges
# folder in the dumpster" (Recoverable Items) until retention removes it. So a purge
# counts when the contact no longer reads, or reads from a folder positively known to
# be Recoverable Items; anything else fails closed. Not yet proven: a purge of a
# contact still outside Deleted Items, a purge by a regular id, and how Graph names the
# Purges folder. Each purge reports the way it went, so a live run settles them.

CONTACT_FIELDS = "id,displayName,givenName,middleName,surname,emailAddresses,parentFolderId"
# Every contact request asks for immutable ids, which survive the move to Deleted
# Items: one id names the contact before a soft delete and after it.
IMMUTABLE_IDS = {"Prefer": 'IdType="ImmutableId"'}
# How Graph says "not this way" rather than "failing": the next way is tried. Anything
# else is raised at once, as for messages: a throttle or a server error, and a 403
# too, which is also how a blocked account or a missing permission answers. An account
# saying stop gets no further write.
_NOT_THIS_WAY = (400, 404, 405, 501)
# What a teardown reports for an id that no longer reads.
GONE = "not found by its id, so nothing purged (already gone, or moved under another id)"
# Recoverable Items' folders, by the well-known names Graph may take: Deletions is
# documented (v1.0); Purges, where permanentDelete puts an item, is not, and is tried.
RECOVERABLE_ITEMS = ("recoverableitemspurges", "recoverableitemsdeletions")

# ── Write caps ────────────────────────────────────────────────────────────
#
# The live tiers book one write estimate per run (the evaluation repo's traffic
# ledger); the first purging `clean` (12-09) wrote about 198 against an estimate of 30.
# So `clean` stops at a cap, says so, and exits non-zero for the next run to go on.

CLEAN_CAP_ENV = "OUTLOOK_MCP_LIVE_CLEAN_MAX_WRITES"
DEFAULT_CLEAN_CAP = 25
# A teardown's Deleted Items sweep (marker and address) can find old leftovers as well
# as its own contact; past this many writes it leaves the rest to `clean`.
SWEEP_CAP = 5


def clean_cap(environ) -> int:
    """`clean`'s write cap: ``OUTLOOK_MCP_LIVE_CLEAN_MAX_WRITES`` when it is a positive
    number, else 25."""
    try:
        cap = int((environ.get(CLEAN_CAP_ENV) or "").strip())
    except ValueError:
        return DEFAULT_CLEAN_CAP
    return cap if cap > 0 else DEFAULT_CLEAN_CAP


class WriteCapReachedError(RuntimeError):
    """The run's write cap is spent: the write past it was never sent."""


class CappedWrites:
    """``http`` with at most ``cap`` writes (POST, PATCH, PUT, DELETE) through it; the
    one past the cap is refused before it leaves. Reads pass."""

    def __init__(self, http, cap: int) -> None:
        self.http = http
        self.cap = cap
        self.used = 0

    def get(self, *args, **kwargs):
        return self.http.get(*args, **kwargs)

    def _write(self, method: str, *args, **kwargs):
        if self.used >= self.cap:
            raise WriteCapReachedError(f"this run's cap of {self.cap} writes is spent")
        self.used += 1
        return getattr(self.http, method)(*args, **kwargs)

    def post(self, *args, **kwargs):
        return self._write("post", *args, **kwargs)

    def patch(self, *args, **kwargs):
        return self._write("patch", *args, **kwargs)

    def put(self, *args, **kwargs):
        return self._write("put", *args, **kwargs)

    def delete(self, *args, **kwargs):
        return self._write("delete", *args, **kwargs)


class NotMarkedError(RuntimeError):
    """A contact about to be purged carries no live-test marker: it is left alone."""


class PurgeError(RuntimeError):
    """A marked contact was not purged: no way was taken, or it still reads by its id."""


def is_marked_contact(contact: dict) -> bool:
    """Whether a contact's name carries a live-test marker (``live_guard.MARKERS``)."""
    from tests.live_guard import MARKERS

    names = [contact.get(k) or "" for k in ("displayName", "givenName", "middleName", "surname")]
    return any(marker in name for name in names for marker in MARKERS)


def contact_addresses(contact: dict) -> set[str]:
    return {
        (e.get("address") or "").strip().casefold()
        for e in contact.get("emailAddresses") or []
        if isinstance(e, dict)
    } - {""}


@dataclass(frozen=True)
class FoundContact:
    """A contact as one fresh read found it."""

    row: dict
    # Graph said the reply's ids are immutable (`Preference-Applied`).
    immutable: bool
    in_deleted_items: bool
    # How "in Deleted Items" was decided, when not by the id read as every read asks.
    note: str = ""


class Contacts:
    """Marked test contacts, found and purged, over ``http``: an ``httpx.Client`` already
    pointed at Graph as the signed-in test account.

    The one implementation ``clean``, ``leftovers`` and the live tests' clean-ups
    (:func:`purge_test_contacts`) share.
    """

    def __init__(self, http) -> None:
        self.http = http
        self._deleted_items: tuple[str, str] | None = None
        # The parent Deleted Items reads with: the top of the user's folders.
        self._top: set[str] = set()
        # Recoverable Items: its folders known by name (id -> name), its root, and the
        # folders read by id while placing a purged contact (id -> folder, or None).
        self._recoverable: dict[str, str] | None = None
        self._recoverable_root: set[str] = set()
        self._folders: dict[str, dict | None] = {}

    def deleted_items_ids(self) -> tuple[str, str]:
        """Deleted Items' id read asking for immutable ids, as every contact read here
        asks (and as the probe read it), then read without asking.

        Folder ids are said not to change with the id family, but nothing has shown a
        contact's ``parentFolderId`` and the folder's own id agree in either form, so a
        contact is in Deleted Items when its folder is either one, and the report says
        when it took the second.
        """
        if self._deleted_items is None:
            path, select = "/me/mailFolders/deleteditems", {"$select": "id,parentFolderId"}
            asked = _get(self.http, path, select, IMMUTABLE_IDS)
            plain = _get(self.http, path, select)
            self._deleted_items = (asked["id"], plain["id"])
            self._top = {f["parentFolderId"] for f in (asked, plain) if f.get("parentFolderId")}
        return self._deleted_items

    def deleted_items_id(self) -> str:
        return self.deleted_items_ids()[0]

    def marked(self, *, deleted_items: bool = False) -> list[dict]:
        """Marked contacts in the default Contacts folder, or in Deleted Items."""
        path = (
            f"/me/contactFolders/{_q(self.deleted_items_id())}/contacts"
            if deleted_items
            else "/me/contacts"
        )
        params = {"$select": CONTACT_FIELDS, "$top": "100"}
        return [c for c in _get_all(self.http, path, params, IMMUTABLE_IDS) if is_marked_contact(c)]

    def read(self, contact_id: str) -> FoundContact | None:
        """The contact as Graph has it now; None only when it no longer reads by its id.

        Read through /me/contacts, which reaches a contact in Deleted Items by its
        immutable id (7a step 4); on a 404 there, through Deleted Items' own contact
        folder, where a 400 or a 404 means it isn't there. If /me/contacts refuses the
        id (400) while immutable ids are asked for, it is read once more without asking:
        unproven either way, and the purge's report says so.
        """
        params = {"$select": CONTACT_FIELDS}
        direct = f"/me/contacts/{_q(contact_id)}"
        response = self.http.get(direct, params=params, headers=IMMUTABLE_IDS)
        if response.status_code == 400:
            response = self.http.get(direct, params=params)
        if response.status_code == 404:
            folder = f"/me/contactFolders/{_q(self.deleted_items_id())}/contacts"
            response = self.http.get(
                f"{folder}/{_q(contact_id)}", params=params, headers=IMMUTABLE_IDS
            )
            if response.status_code in (400, 404):
                return None
        response.raise_for_status()
        applied = (response.headers.get("Preference-Applied") or "").lower()
        row = response.json()
        asked, plain = self.deleted_items_ids()
        parent = row.get("parentFolderId")
        if parent == asked:
            return FoundContact(row, "immutableid" in applied, True)
        if parent == plain:
            note = " (by Deleted Items' id as read without immutable ids)"
            return FoundContact(row, "immutableid" in applied, True, note)
        return FoundContact(row, "immutableid" in applied, False)

    def recoverable_items(self) -> dict[str, str]:
        """Recoverable Items' folders Graph names, by id: id -> short name.

        Each well-known name in ``RECOVERABLE_ITEMS`` is read asking for immutable ids,
        as every contact read asks, then without; a name Graph refuses (400 or 404) is
        left out. Deletions' parent is Recoverable Items' root, unless it is the top of
        the user's own folders (where Deleted Items sits), which is never taken for it.
        """
        if self._recoverable is None:
            self.deleted_items_ids()  # the top of the user's folders, to rule out
            found: dict[str, str] = {}
            for name in RECOVERABLE_ITEMS:
                for headers in (IMMUTABLE_IDS, None):
                    response = self.http.get(
                        f"/me/mailFolders/{name}",
                        params={"$select": "id,parentFolderId"},
                        headers=headers,
                    )
                    if response.status_code in (400, 404):
                        break
                    response.raise_for_status()
                    folder = response.json()
                    found.setdefault(folder["id"], name.removeprefix("recoverableitems"))
                    if name == "recoverableitemsdeletions" and folder.get("parentFolderId"):
                        self._recoverable_root.add(folder["parentFolderId"])
            self._recoverable_root -= self._top
            self._recoverable = found
        return self._recoverable

    def recoverable_place(self, folder_id: str | None) -> str | None:
        """Where in Recoverable Items ``folder_id`` is, named; None unless positively known.

        Known by a well-known name Graph takes, or by the folder's own parent being
        Recoverable Items' root (the folder read by its id, asking for immutable ids).
        Deleted Items, the folder a contact came from, a folder that can't be read, and
        any other folder are not known to be there.
        """
        if not folder_id:
            return None
        named = self.recoverable_items()
        if folder_id in named:
            return f"Recoverable Items ({named[folder_id]})"
        if not self._recoverable_root:
            return None
        if folder_id not in self._folders:
            response = self.http.get(
                f"/me/mailFolders/{_q(folder_id)}",
                params={"$select": "id,displayName,parentFolderId"},
                headers=IMMUTABLE_IDS,
            )
            if response.status_code in (400, 403, 404):
                self._folders[folder_id] = None
            else:
                response.raise_for_status()
                self._folders[folder_id] = response.json()
        folder = self._folders[folder_id]
        if folder and folder.get("parentFolderId") in self._recoverable_root:
            return f"Recoverable Items («{folder.get('displayName') or 'a folder'}», by its parent)"
        return None

    def purge(self, contact_id: str) -> str | None:
        """Purge one marked contact for good, wherever it is.

        Returns the way it went, for the run to report: whether the id given was
        regular or immutable, whether the contact was in Deleted Items, which request
        Graph took, and which it refused first. None when the contact no longer reads.

        A fresh read comes first, and a contact whose name carries no marker is never
        purged (:class:`NotMarkedError`). The ways, in order: by the id given; by its
        immutable id, when the id given was another; in Deleted Items, by its folder
        (the probe's fallback). A contact outside Deleted Items that is refused every
        way is moved there with a plain DELETE (its immutable id stays), read again,
        and purged from there.

        A purge counts once the contact no longer reads by its id, directly or through
        Deleted Items, or reads from a folder positively known to be Recoverable Items
        (:meth:`recoverable_place`), where Graph's permanentDelete puts it; the report
        names which. If a purge outside Deleted Items only moved it there, it is purged
        from there. Still in Deleted Items, still where it was, or in any folder not
        known to be Recoverable Items: :class:`PurgeError`, saying where. A soft delete
        never passes for a purge.
        """
        first = self.read(contact_id)
        if first is None:
            return None
        _require_marked_contact(first.row)
        immutable_id = first.row["id"]
        family = (
            ("immutable id" if immutable_id == contact_id else "regular id")
            if first.immutable
            else "id (Graph gave no immutable id)"
        )
        where = "in" if first.in_deleted_items else "outside"
        found_as = f"{family}, {where} Deleted Items{first.note}"
        said: list[str] = []
        refused: list[str] = []

        found = first
        way = self._try(self._ways(contact_id, found), refused)
        if way is None and not found.in_deleted_items:
            # Refused outside Deleted Items: move it to where a purge is proven.
            self._move_to_deleted_items(immutable_id)
            said.append("moved to Deleted Items")
            found = self._read_marked(immutable_id)
            way = self._try(self._ways(immutable_id, found), refused)
        if way is None:
            raise PurgeError(f"no way purged a marked contact ({found_as}): {', '.join(refused)}")
        said.append(way)

        after = self.read(immutable_id)
        if after is not None and after.in_deleted_items and not found.in_deleted_items:
            # Taken outside Deleted Items, and only moved there: purge it from there.
            said.append("which only moved it to Deleted Items")
            _require_marked_contact(after.row)
            way = self._try(self._ways(immutable_id, after), refused)
            if way is None:
                raise PurgeError(
                    "a purge only moved a marked contact to Deleted Items, and no way "
                    f"purged it there: {', '.join(refused)}"
                )
            said.append(way)
            after = self.read(immutable_id)
        if after is None and not first.immutable:
            # A regular id changes when its contact moves: not reading by it proves nothing.
            raise PurgeError(
                f"Graph took the purge ({found_as}: {'; '.join(said)}), but gave no "
                "immutable id to check it by, so whether the contact left can't be told"
            )
        if after is None:
            said.append("now gone")
        else:
            parent = after.row.get("parentFolderId")
            recoverable = None
            if after.in_deleted_items:
                place = f"in Deleted Items{after.note}"
            elif parent == first.row.get("parentFolderId"):
                place = "where it was"
            else:
                recoverable = self.recoverable_place(parent)
                place = "in a folder not known to be Recoverable Items"
            if recoverable is None:
                raise PurgeError(
                    f"Graph took the purge ({found_as}: {'; '.join(said)}), and the contact "
                    f"still reads by its id, {place}"
                )
            said.append(f"now in {recoverable}")
        before = f" (refused first: {', '.join(refused)})" if refused else ""
        return f"{found_as}: {'; '.join(said)}{before}"

    # The steps of a purge.
    def _read_marked(self, contact_id: str) -> FoundContact:
        found = self.read(contact_id)
        if found is None:
            raise PurgeError("a marked contact could no longer be read by its immutable id")
        _require_marked_contact(found.row)
        return found

    def _ways(self, contact_id: str, found: FoundContact) -> list[tuple[str, str]]:
        row = found.row
        ways = [("by its id", f"/me/contacts/{_q(contact_id)}/permanentDelete")]
        if row["id"] != contact_id:
            ways.append(("by its immutable id", f"/me/contacts/{_q(row['id'])}/permanentDelete"))
        if found.in_deleted_items:
            folder = f"/me/contactFolders/{_q(self.deleted_items_id())}/contacts/{_q(row['id'])}"
            ways.append(("by its folder", f"{folder}/permanentDelete"))
        return ways

    def _try(self, ways: list[tuple[str, str]], refused: list[str]) -> str | None:
        for label, path in ways:
            response = self.http.post(path, headers=IMMUTABLE_IDS)
            if response.is_success:
                return label
            if response.status_code not in _NOT_THIS_WAY:
                response.raise_for_status()
            refused.append(f"{label} {response.status_code}")
        return None

    def _move_to_deleted_items(self, contact_id: str) -> None:
        response = self.http.delete(f"/me/contacts/{_q(contact_id)}", headers=IMMUTABLE_IDS)
        if response.status_code == 404:
            raise PurgeError("a marked contact was gone before it could be moved to Deleted Items")
        response.raise_for_status()


def _require_marked_contact(contact: dict) -> None:
    if not is_marked_contact(contact):
        raise NotMarkedError("refusing to purge a contact whose name carries no live-test marker")


def purge_test_contacts(
    credential,
    ids: Iterable[str | None],
    *,
    address: str | None = None,
    sweep_cap: int = SWEEP_CAP,
    transport=None,
) -> list[str]:
    """For a live test's ``finally``: purge the marked contacts it made.

    ``ids`` are the contacts the test made or found, in either id family. ``address``,
    for a test whose product call deleted its contact (undo removing one it created):
    the marked contacts in Deleted Items that carry that address are purged too,
    whatever their id has become, up to ``sweep_cap`` writes: older leftovers with
    that address can be there too, and past the cap they are left for ``clean``, and
    the run is told how many.

    Each id's outcome is reported as a run warning ("live observation (contact
    purge)"): the way its purge went, or that it no longer read (``GONE``). A contact
    that is not marked, or that wasn't purged, doesn't stop the others: the first such
    failure is raised once every contact is tried. A throttle, a 403 or a server error
    stops at once. In the test process, so the tier's guard holds each request;
    ``transport`` is for the offline tests.
    """
    import httpx

    token = credential.get_token(TOKEN_SCOPE).token
    done: list[str] = []
    notes: list[str] = []
    failed: list[Exception] = []

    def purge(contacts: Contacts, contact_id: str) -> None:
        try:
            way = contacts.purge(contact_id)
        except (NotMarkedError, PurgeError) as error:
            failed.append(error)
        else:
            done.append(way or GONE)

    try:
        with httpx.Client(
            base_url=GRAPH,
            headers={"Authorization": f"Bearer {token}"},
            timeout=30,
            transport=transport,
        ) as http:
            contacts = Contacts(http)
            for contact_id in dict.fromkeys(i for i in ids if i):
                purge(contacts, contact_id)
            if address:
                wanted = address.strip().casefold()
                rows = [
                    row
                    for row in contacts.marked(deleted_items=True)
                    if wanted in contact_addresses(row)
                ]
                sweep = Contacts(CappedWrites(http, sweep_cap))
                for n, row in enumerate(rows):
                    try:
                        purge(sweep, row["id"])
                    except WriteCapReachedError:
                        notes.append(
                            f"the Deleted Items sweep stopped at its cap of {sweep_cap} "
                            f"writes; {len(rows) - n} marked contact(s) with the test's "
                            "address left for clean"
                        )
                        break
    finally:
        for way in done + notes:
            warnings.warn(f"live observation (contact purge): {way}", stacklevel=2)
    if failed:
        raise failed[0]
    return done


def _require_marker(marker: str) -> str:
    from tests.live_guard import MARKERS

    if not any(m in marker for m in MARKERS):
        raise Refused("--marker must contain a live-test marker (tests/live_guard.MARKERS)")
    return marker


def _poll(fetch, done, wait: float):
    deadline = time.monotonic() + wait
    while True:
        got = fetch()
        if done(got) or time.monotonic() >= deadline:
            return got
        time.sleep(POLL_SECONDS)


def cmd_whoami(box: Mailbox, args) -> dict:
    """Only that the account is reachable and is the one expected (checked on start)."""
    return {"reachable": True}


def cmd_find(box: Mailbox, args) -> dict:
    marker = _require_marker(args.marker)

    def fetch():
        found = box.messages(marker, args.folder)
        if args.kind:
            found = [m for m in found if m["meeting_message_type"] == args.kind]
        return found

    found = _poll(fetch, lambda got: len(got) >= args.min, args.wait)
    return {"messages": found}


def cmd_purge(box: Mailbox, args) -> dict:
    marker = _require_marker(args.marker)
    deleted = sum(box.permanently_delete(m["id"]) for m in box.messages(marker, args.folder))
    return {"deleted": deleted}


def cmd_events(box: Mailbox, args) -> dict:
    marker = _require_marker(args.marker)
    return {
        "events": _poll(lambda: box.events(marker), lambda got: len(got) >= args.min, args.wait)
    }


def cmd_remove_events(box: Mailbox, args) -> dict:
    """Delete this account's copies of marked meetings someone else organized.

    Waits for each copy to show as cancelled first: deleting a copy of a live
    meeting could answer the organizer, and the cancellation is what this test bed
    sends anyway.
    """
    marker = _require_marker(args.marker)

    def settled(events):
        return all(e["is_cancelled"] or e["is_organizer"] for e in events)

    events = _poll(lambda: box.events(marker), settled, args.wait)
    removed = kept = 0
    for e in events:
        if e["is_organizer"] or not e["is_cancelled"]:
            kept += 1
            continue
        response = box.http.delete(f"/me/events/{e['id']}")
        if response.status_code != 404:
            response.raise_for_status()
        removed += 1
    return {"removed": removed, "kept": kept}


def cmd_reply(box: Mailbox, args) -> dict:
    marker = _require_marker(args.marker)
    if not args.allow_send:
        raise Refused("reply sends mail; pass --allow-send once the test has counted it")
    found = [
        m for m in box.messages(marker, ["inbox", "junkemail"]) if m["type"].endswith("message")
    ]
    if len(found) != 1:
        raise Refused(f"expected one marked message to reply to, found {len(found)}")
    message = found[0]
    if message["from"] != box.role_of(box.other):
        raise Refused("the message to reply to is not from the other test account")
    if any(r != message["from"] for r in message["reply_to"]):
        raise Refused("the message's Reply-To names someone other than its sender")
    box.http.post(
        f"/me/messages/{message['id']}/reply", json={"comment": args.comment}
    ).raise_for_status()
    return {"replied": True}


def cmd_accept(box: Mailbox, args) -> dict:
    marker = _require_marker(args.marker)
    if not args.allow_send:
        raise Refused("accept sends a response; pass --allow-send once the test has counted it")
    found = [e for e in box.events(marker) if not e["is_organizer"]]
    if len(found) != 1:
        raise Refused(f"expected one marked invitation to accept, found {len(found)}")
    event = found[0]
    if event["organizer"] != box.role_of(box.other):
        raise Refused("the invitation is not from the other test account")
    box.http.post(
        f"/me/events/{event['id']}/accept", json={"sendResponse": True}
    ).raise_for_status()
    return {"accepted": True}


def cmd_leftovers(box: Mailbox, args) -> dict:
    """Every item on this account that still carries a live-test marker. Read-only."""
    from tests.live_guard import MARKERS

    def marked(text) -> bool:
        return any(m in (text or "") for m in MARKERS)

    found: dict[str, list[str]] = {
        "messages": [
            m.get("subject")
            for m in box.get_all("/me/messages", {"$select": "subject", "$top": "250"})
            if marked(m.get("subject"))
        ],
        "calendars": [],
        "events": [],
        "contacts": [_contact_name(c) for c in box.contacts.marked()],
        # Soft-deleted, where no contact listing shows them; a birthday among them keeps
        # its Birthdays-calendar series. `clean` purges them.
        "contacts_in_deleted_items": [
            _contact_name(c) for c in box.contacts.marked(deleted_items=True)
        ],
        "task_lists": [],
        "tasks": [],
        # The mail folders a live_write test made (tidy's), at the top or in Deleted Items.
        "mail_folders": [f.get("displayName") for f in _marked_folders(box, marked)],
    }
    for cal in box.get_all("/me/calendars", {"$select": "id,name"}):
        if marked(cal.get("name")):
            found["calendars"].append(cal.get("name"))
        found["events"] += [
            e.get("subject")
            for e in box.get_all(
                f"/me/calendars/{cal['id']}/events", {"$select": "subject", "$top": "250"}
            )
            if marked(e.get("subject"))
        ]
    for todo_list in box.get_all("/me/todo/lists"):
        if marked(todo_list.get("displayName")):
            found["task_lists"].append(todo_list.get("displayName"))
        found["tasks"] += [
            t.get("title")
            for t in box.get_all(f"/me/todo/lists/{todo_list['id']}/tasks", {"$top": "100"})
            if marked(t.get("title"))
        ]
    return {"leftovers": found, "total": sum(len(v) for v in found.values())}


def _contact_name(contact: dict) -> str | None:
    return contact.get("displayName") or contact.get("givenName")


def _marked_folders(box: Mailbox, marked) -> list[dict]:
    """Mail folders whose name carries a marker: at the top of the tree, or deleted."""
    found = []
    for path in ("/me/mailFolders", "/me/mailFolders/deleteditems/childFolders"):
        found += [
            f
            for f in box.get_all(path, {"$select": "id,displayName", "$top": "100"})
            if marked(f.get("displayName"))
        ]
    return found


def cmd_clean(box: Mailbox, args) -> dict:
    """Delete every marked item on this account whose deletion sends nothing.

    For what a crash or a dropped connection leaves behind: a create whose reply
    never arrived leaves an item the test never learnt the id of. Messages, events
    with no attendees, contacts, To Do tasks and lists. A marked meeting with
    attendees is reported, not deleted: deleting it would send a cancellation.

    Contacts are purged (:meth:`Contacts.purge`), those already in Deleted Items
    first, then those in Contacts; ``contact_purges`` counts the ways they went, and
    ``not_purged`` says why any one wasn't.

    At most ``--max-writes`` writes (else :func:`clean_cap`): the write past it is
    never sent, the run stops there (``capped``), and the next run carries on. A
    contact the cap stops midway (moved to Deleted Items, not yet purged) is not
    counted, and the next run finds it there.
    """
    from tests.live_guard import MARKERS

    cap = getattr(args, "max_writes", None) or clean_cap(os.environ)
    box.http = CappedWrites(box.http, cap)
    box.__dict__.pop("contacts", None)  # built again over the capped client

    def marked(text) -> bool:
        return any(m in (text or "") for m in MARKERS)

    def delete(path: str) -> None:
        response = box.http.delete(path)
        if response.status_code != 404:
            response.raise_for_status()

    done = {
        "messages": 0,
        "events": 0,
        "contacts": 0,
        "contacts_in_deleted_items": 0,
        "tasks": 0,
        "task_lists": 0,
        "mail_folders": 0,
    }
    kept: list[str] = []
    ways: dict[str, int] = {}
    not_purged: list[str] = []
    try:
        _clean(box, marked, delete, done, kept, ways, not_purged)
        capped = False
    except WriteCapReachedError:
        capped = True
    return {
        "deleted": done,
        "kept": kept,
        "contact_purges": ways,
        "not_purged": not_purged,
        "writes": box.http.used,
        "max_writes": cap,
        "capped": capped,
    }


def _clean(box, marked, delete, done, kept, ways, not_purged) -> None:
    """`clean`'s deletes, in order, until done or until the write cap stops them."""
    for m in box.get_all("/me/messages", {"$select": "id,subject", "$top": "250"}):
        if marked(m.get("subject")):
            done["messages"] += box.permanently_delete(m["id"])
    for folder in _marked_folders(box, marked):
        # Its messages carry the marker too and went above; the folder itself last.
        response = box.http.post(f"/me/mailFolders/{folder['id']}/permanentDelete")
        if response.status_code not in (200, 204, 404):
            delete(f"/me/mailFolders/{folder['id']}")
        done["mail_folders"] += 1
    for cal in box.get_all("/me/calendars", {"$select": "id"}):
        for e in box.get_all(
            f"/me/calendars/{cal['id']}/events",
            {"$select": "id,subject,attendees,isOrganizer", "$top": "250"},
        ):
            if not marked(e.get("subject")):
                continue
            if e.get("attendees"):
                kept.append(f"meeting with attendees: {e.get('subject')}")
                continue
            delete(f"/me/events/{e['id']}")
            done["events"] += 1
    for area, in_deleted_items in (("contacts_in_deleted_items", True), ("contacts", False)):
        for c in box.contacts.marked(deleted_items=in_deleted_items):
            try:
                way = box.contacts.purge(c["id"])
            except (NotMarkedError, PurgeError) as error:
                # That contact only: the rest go on, and `leftovers` lists what stayed.
                not_purged.append(f"{_contact_name(c)}: {error}")
                continue
            if way:
                done[area] += 1
                ways[way] = ways.get(way, 0) + 1
    for todo_list in box.get_all("/me/todo/lists"):
        if marked(todo_list.get("displayName")) and todo_list.get("wellknownListName") not in (
            "defaultList",
            "flaggedEmails",
        ):
            delete(f"/me/todo/lists/{todo_list['id']}")
            done["task_lists"] += 1
            continue
        for t in box.get_all(f"/me/todo/lists/{todo_list['id']}/tasks", {"$top": "100"}):
            if marked(t.get("title")):
                delete(f"/me/todo/lists/{todo_list['id']}/tasks/{t['id']}")
                done["tasks"] += 1


def check_leftovers(clean: bool = False) -> int:
    """Both accounts: print what is left, exit non-zero if anything is.

    The main account must be reachable. The pair is checked when it is mounted; if
    it cannot be reached, that is said, not counted: the send tier skips without it,
    so nothing can have been left there by a run that could not reach it.

    ``clean`` runs each account's ``clean`` under the write cap (:func:`clean_cap`,
    from ``OUTLOOK_MCP_LIVE_CLEAN_MAX_WRITES``), and a clean the cap stopped makes
    this exit non-zero, so the next run carries on.
    """
    from tests.live_guard import settings_from

    total = 0
    capped = False
    cap = clean_cap(os.environ)
    for role in ["main"] + (["pair"] if settings_from(os.environ).pair_config_dir else []):
        try:
            if clean:
                cleaned = run(role, "clean", "--max-writes", str(cap))
                print(f"{role}: deleted {cleaned['deleted']}")
                print(f"{role}: {cleaned.get('writes', 0)} write(s), at most {cap}")
                if cleaned.get("capped"):
                    capped = True
                    print(f"  stopped at its write cap of {cap}: run clean again for the rest")
                for way, count in cleaned.get("contact_purges", {}).items():
                    print(f"  contacts purged, {way}: {count}")
                for item in cleaned.get("not_purged", []):
                    print(f"  not purged: {item}")
                for item in cleaned["kept"]:
                    print(f"  kept, deleting it would send mail: {item}")
            answer = run(role, "leftovers")
        except MailboxError as exc:
            if role == "main":
                raise
            print(f"{role}: could not check — {exc}")
            continue
        total += answer["total"]
        print(f"{role}: {answer['total']} marked item(s) left")
        for area, items in answer["leftovers"].items():
            for item in items:
                print(f"  {area}: {item}")
    return 1 if total or capped else 0


COMMANDS = {
    "whoami": cmd_whoami,
    "find": cmd_find,
    "purge": cmd_purge,
    "events": cmd_events,
    "remove-events": cmd_remove_events,
    "reply": cmd_reply,
    "accept": cmd_accept,
    "leftovers": cmd_leftovers,
    "clean": cmd_clean,
}


def main(argv: list[str] | None = None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    if argv[:1] == ["check-leftovers"]:
        return check_leftovers(clean="--clean" in argv[1:])
    parser = argparse.ArgumentParser(prog="python -m tests.live_mailbox")
    parser.add_argument("--as", dest="role", choices=("main", "pair"), required=True)
    parser.add_argument("command", choices=sorted(COMMANDS))
    parser.add_argument("--marker", default="")
    parser.add_argument("--folder", action="append", choices=FOLDERS)
    parser.add_argument("--kind", help="a meetingMessageType, e.g. meetingRequest")
    parser.add_argument("--min", type=int, default=1)
    parser.add_argument("--wait", type=float, default=0)
    parser.add_argument("--comment", default="")
    parser.add_argument("--allow-send", action="store_true")
    parser.add_argument("--max-writes", type=int, help="clean: the most writes this run makes")
    args = parser.parse_args(argv)
    args.folder = args.folder or ["inbox", "junkemail"]
    print(json.dumps(COMMANDS[args.command](Mailbox(args.role), args)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
