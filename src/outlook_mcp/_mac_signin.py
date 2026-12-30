"""Carry a Mac sign-in over to the Keychain entry azure-identity 1.27 reads (#244).

azure-identity keeps the token cache in the macOS Keychain, service
``Microsoft.Developer.IdentityService``. Up to 1.26 every named cache on the
Mac shared one item there, account ``MSALCache``. From 1.27 a named cache has an
item of its own, with the cache's file name as the account: for this server,
``outlook-mcp.nocae``. A sign-in saved under 1.26 is still in the shared item,
where 1.27 does not look, so an upgraded install would report "not
authenticated".

``carry_over`` copies it across before the silent sign-in, once for each saved
sign-in record:

- Only the entries of the record's own account and app registration are
  copied: its account, its refresh tokens and the app's metadata. The shared
  item may hold other apps' and other accounts' sign-ins, and those stay where
  they are. Access and ID tokens are not copied; the first refresh brings new
  ones.
- The shared item is only ever read. Other apps use it, and a downgrade to an
  earlier release needs it as it was.
- The shared item is not trusted: any program of the user's can write it. An
  entry is copied only under the key MSAL itself files it under, so one filed
  under another sign-in's key cannot replace that sign-in. A refresh token is
  copied only when its time is missing or plain digits, because MSAL sorts a
  record's tokens by that time and one it cannot read stops every sign-in.
- The new item is shared by every outlook-mcp instance on the Mac, so it is
  merged into under the lock azure-identity's own cache takes, never replaced.
  Nothing is removed from it, and an account or app entry already there is
  kept.
- One sign-in or the other, never a mix. A refresh token is copied only when
  it was written after every refresh token the new item already holds for the
  record. Every release from 1.32.0 to 1.39.2 read the shared item, so on the
  first start after the upgrade a later token there is the sign-in in use, and
  MSAL tries the newest first. An older one stays behind: MSAL keeps tokens for
  different scope lists apart and falls back from one to the next, so an older
  token copied beside a newer sign-in could be used in its place. A later one
  made for another scope list is added beside the token the new item holds,
  and that older token stays as MSAL's second choice: taking it out on the
  shared item's word would let a planted entry sign the user out.
- When the shared item has been looked at, a marker file next to the record
  says so, and the Keychain is not read for it again: reading an item another
  program created can make macOS ask for permission. The marker names the
  record and the time its file was written. A new record, or one saved again
  by an earlier release, is looked at once more.
- Any failure, such as permission refused, the lock held or text that is not a
  token cache, changes nothing and is tried again at the next start. The
  server then answers as it would have without this module: not authenticated,
  run ``outlook-mcp auth``. One failure is final: the shared item refused while
  the new one already holds this sign-in. The server is signed in, and macOS
  is not made to ask at every start.

The item and file names are azure-identity's and msal_extensions' own, and
private to them. ``tests/test_mac_signin.py`` compares them with what the
installed versions use, and fails when they move again.
"""

from __future__ import annotations

import hashlib
import json
import logging
import os
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from outlook_mcp.config import atomic_write

logger = logging.getLogger(__name__)

KEYCHAIN_SERVICE = "Microsoft.Developer.IdentityService"
# The account every named cache shared, up to azure-identity 1.26.
SHARED_ACCOUNT = "MSALCache"
# azure-identity adds this to the name of a cache that is not for CAE tokens,
# the only kind this server has (graph.py).
_NOT_CAE = ".nocae"

# The sections of an MSAL token cache that are copied, in MSAL's own names.
_ACCOUNT = "Account"
_REFRESH_TOKEN = "RefreshToken"
_APP_METADATA = "AppMetadata"

# When MSAL wrote a refresh token: a string of digits, seconds since 1970.
_TIME = "last_modification_time"

Cache = dict[str, Any]


def on_a_mac() -> bool:
    return sys.platform == "darwin"


def account_of(cache_name: str) -> str:
    """The Keychain account azure-identity 1.27 keeps the named cache under."""
    return cache_name + _NOT_CAE


def signal_file(cache_name: str) -> str:
    """The file whose modified time tells a running cache to read the item again."""
    return os.path.expanduser(os.path.join("~", ".IdentityService", account_of(cache_name)))


def lock_file(cache_name: str) -> str:
    """The lock msal_extensions' cache holds while it changes the item."""
    return signal_file(cache_name) + ".lockfile"


@dataclass(frozen=True)
class _SignIn:
    """What a saved sign-in record names: one account, in one app registration."""

    home_account_id: str
    client_id: str
    environment: str

    @classmethod
    def of(cls, record: Any) -> _SignIn | None:
        named = [getattr(record, name, None) for name in ("home_account_id", "client_id")]
        host = getattr(record, "authority", None)
        if not all(isinstance(value, str) and value for value in (*named, host)):
            return None
        # MSAL writes the sign-in host in lower case, and compares it exactly.
        return cls(named[0], named[1], host.lower())

    def owns(self, section: str, entry: Any) -> bool:
        """Whether a cache entry is this sign-in's, compared as MSAL finds its own."""
        if not isinstance(entry, dict) or entry.get("environment") != self.environment:
            return False
        if section == _APP_METADATA:
            return entry.get("client_id") == self.client_id
        if entry.get("home_account_id") != self.home_account_id:
            return False
        if section == _ACCOUNT:
            return True
        secret = entry.get("secret")
        return entry.get("client_id") == self.client_id and isinstance(secret, str) and bool(secret)

    def key_of(self, section: str, entry: dict) -> str | None:
        """The key MSAL files this sign-in's entry under, or None when a part is not text.

        MSAL's own forms (`TokenCache.key_makers`), written out here because they
        decide what may be copied; a test holds them to the installed MSAL.
        """
        if section == _APP_METADATA:
            return f"appmetadata-{self.environment}-{self.client_id}"
        last = entry.get("realm" if section == _ACCOUNT else "target")
        if last is None:
            last = ""
        if not isinstance(last, str):
            return None
        middle = [] if section == _ACCOUNT else [_REFRESH_TOKEN, self.client_id, ""]
        return "-".join([self.home_account_id, self.environment, *middle, last]).lower()

    def entries_in(self, cache: Cache, *, to_copy: bool = False) -> dict[str, dict[str, dict]]:
        """This sign-in's entries in a cache, as MSAL would find them.

        With `to_copy`, only those safe to put in another item: filed under
        MSAL's own key, and a refresh token only with a time MSAL can sort by.
        """
        found: dict[str, dict[str, dict]] = {}
        for section in (_ACCOUNT, _REFRESH_TOKEN, _APP_METADATA):
            entries = cache.get(section)
            if isinstance(entries, dict):
                found[section] = {
                    key: entry
                    for key, entry in entries.items()
                    if self.owns(section, entry)
                    and (not to_copy or self._may_copy(section, key, entry))
                }
        return found

    def _may_copy(self, section: str, key: str, entry: dict) -> bool:
        if key != self.key_of(section, entry):
            return False
        return section != _REFRESH_TOKEN or _TIME not in entry or _is_plain_time(entry[_TIME])

    def stamp(self, record_path: Path) -> str:
        """Names this sign-in as the record file holds it now, without repeating it."""
        try:
            written = str(record_path.stat().st_mtime_ns)
        except OSError:
            written = ""
        text = "\n".join((self.home_account_id, self.client_id, self.environment, written))
        return hashlib.sha256(text.encode("utf-8")).hexdigest()


def carry_over(record: Any, *, cache_name: str, record_path: Path, marker: Path) -> None:
    """Copy the record's sign-in to the Keychain item 1.27 reads, unless that is done.

    Never raises: a sign-in that could not be carried over is a sign-in that is
    not found, which the caller already handles.
    """
    if not on_a_mac():
        return
    sign_in = _SignIn.of(record)
    if sign_in is None:
        return
    try:
        stamp = sign_in.stamp(record_path)
        if _marked(marker, stamp):
            return
        copied = _copy(sign_in, cache_name)
    except Exception as exc:
        # The exception's type only: its text can hold a path or a Keychain status,
        # and nothing from the cache may reach a log.
        logger.warning(
            "Could not carry the saved sign-in over from the earlier Keychain entry (%s).",
            type(exc).__name__,
        )
        return
    if copied:
        logger.info("Carried the saved sign-in over to this server's own Keychain entry.")
    _mark(marker, stamp)


def settle(record: Any, *, record_path: Path, marker: Path) -> None:
    """Note that this record's sign-in needs nothing from the shared item.

    For a sign-in just made: it went to the new item, and is the newest there is.
    """
    if not on_a_mac():
        return
    sign_in = _SignIn.of(record)
    if sign_in is not None:
        _mark(marker, sign_in.stamp(record_path))


def _marked(marker: Path, stamp: str) -> bool:
    try:
        return marker.read_text(encoding="utf-8").strip() == stamp
    except (OSError, ValueError):
        return False


def _mark(marker: Path, stamp: str) -> None:
    try:
        atomic_write(marker, stamp + "\n")
    except OSError:
        # Without the marker the next start looks again, and finds nothing to add.
        logger.debug("Could not write %s", marker.name)


def _copy(sign_in: _SignIn, cache_name: str) -> bool:
    """Merge the sign-in's entries from the shared item into the cache's own.

    True when the new item was changed. Raises when either item could not be
    read as it should, or the new one could not be locked or written. A shared
    item that could not be read is passed over when the new one already holds
    this sign-in: the server is signed in without it.
    """
    # Imported here: only a Mac needs them, and azure-identity imports them as late.
    from msal_extensions import CrossPlatLock, KeychainPersistence

    signal = signal_file(cache_name)
    own_item = KeychainPersistence(signal, KEYCHAIN_SERVICE, account_of(cache_name))
    shared_item = KeychainPersistence(signal, KEYCHAIN_SERVICE, SHARED_ACCOUNT)

    # Both are read before the lock is taken. macOS may ask permission to read
    # the shared item, and no other process should wait on a dialog.
    signed_in = _is_a_sign_in(sign_in.entries_in(_read(own_item)))
    try:
        ours = sign_in.entries_in(_read_shared(shared_item), to_copy=True)
    except Exception:
        if signed_in:
            # Most likely "Deny" to that dialog. There is a sign-in to use, so
            # this is settled, and the dialog is not shown at every start.
            return False
        raise
    if not ours.get(_REFRESH_TOKEN):
        return False  # no sign-in of this record to carry over

    os.makedirs(os.path.dirname(signal), exist_ok=True)
    with CrossPlatLock(lock_file(cache_name)):
        cache = _read(own_item)  # again: another process may have written since
        if not _merge(cache, ours, sign_in):
            return False
        # The only write to the Keychain in this module, and never to the shared
        # item. It also touches the signal file, so running caches read again.
        own_item.save(json.dumps(cache))
    return True


def _is_a_sign_in(entries: dict[str, dict[str, dict]]) -> bool:
    """Whether these entries are enough for azure-identity to sign in silently."""
    return bool(entries.get(_ACCOUNT)) and bool(entries.get(_REFRESH_TOKEN))


def _read_shared(shared_item: Any) -> Cache:
    """What the shared item holds, or nothing when it is not a token cache."""
    try:
        return _read(shared_item)
    except ValueError:
        # 1.26 could not read it either: there is no sign-in in it to keep.
        return {}


def _read(item: Any) -> Cache:
    """A Keychain item's token cache; empty when the item does not exist.

    Raises ValueError for text that is not a JSON object, and whatever the
    Keychain raises when it refuses.
    """
    from msal_extensions.persistence import PersistenceNotFound

    try:
        text = item.load()
    except PersistenceNotFound:
        return {}
    cache = json.loads(text) if text.strip() else {}
    if not isinstance(cache, dict):
        raise ValueError("not a token cache")
    return cache


def _merge(cache: Cache, ours: dict[str, dict[str, dict]], sign_in: _SignIn) -> bool:
    """Add `ours` to `cache`, removing nothing from it. True when it changed.

    An account or app entry is added when its key is free. A refresh token is
    added, or put in place of the one under its key, only when it was written
    after every refresh token `cache` already holds for the sign-in.
    """
    held_tokens = sign_in.entries_in(cache).get(_REFRESH_TOKEN, {})
    newest_held = max((_written(token) for token in held_tokens.values()), default=-1)
    changed = False
    for section, entries in ours.items():
        if not entries:
            continue
        held = cache.setdefault(section, {})
        if not isinstance(held, dict):
            raise ValueError("not a token cache")
        for key, entry in entries.items():
            if section == _REFRESH_TOKEN:
                wanted = _written(entry) > newest_held
            else:
                wanted = key not in held
            if wanted:
                held[key] = entry
                changed = True
    return changed


def _is_plain_time(value: Any) -> bool:
    """A time as MSAL writes it: digits only, and no more of them than a time has.

    `int()` takes more than that (a sign, spaces, other scripts' digits) and
    refuses a very long run of digits; MSAL writes none of those.
    """
    return isinstance(value, str) and value.isascii() and value.isdigit() and len(value) <= 20


def _written(entry: Any) -> int:
    """When a refresh token was written; one without a readable time counts as oldest."""
    value = entry.get(_TIME) if isinstance(entry, dict) else None
    return int(value) if _is_plain_time(value) else 0
