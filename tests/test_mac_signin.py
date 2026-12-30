"""A Mac that upgrades to azure-identity 1.27 stays signed in (#244).

Up to azure-identity 1.26 every named token cache on a Mac shared one Keychain
item, account ``MSALCache``. 1.27 keeps this server's under an account named
after the cache, ``outlook-mcp.nocae``, where a sign-in saved before is not
found. ``outlook_mcp._mac_signin`` copies it across before the silent sign-in.

These tests run the real path: ``AuthManager``, azure-identity's credential, the
MSAL client, msal_extensions' Keychain store, lock and persisted cache. Two
things are faked: the Keychain itself (``tests/fake_keychain.py``, put in place
by conftest for the ``fake_keychain`` marker) and the HTTP wire (``Wire``).
"""

from __future__ import annotations

import json
import logging
import os
import re
import sys
import time
import types
import urllib.parse

import msal_extensions
import pytest
import requests
from azure.identity import TokenCachePersistenceOptions
from azure.identity import _persistent_cache as azure_cache

from outlook_mcp import _mac_signin
from outlook_mcp import auth as auth_module
from outlook_mcp.auth import GRAPH_DEFAULT_SCOPE, AuthManager
from outlook_mcp.config import Config
from tests import fake_keychain
from tests.mac_signin_fakes import (
    ACCESS_TOKEN,
    CLIENT_ID,
    ID_TOKEN,
    NARROW_SCOPES,
    OTHER_CLIENT_ID,
    OTHER_USER,
    OTHER_USERNAME,
    OWN,
    REFRESH_TOKEN,
    SERVICE,
    SHARED,
    USER,
    USERNAME,
    cache_with,
    client_info,
    held,
    home_account_id,
    record,
    refresh_tokens,
)

pytestmark = pytest.mark.fake_keychain

TOKEN_URL = "https://login.microsoftonline.com/consumers/oauth2/v2.0/token"
NEW_ACCESS_TOKEN = "made-up-access-token-from-the-refresh"
SECRETS = (REFRESH_TOKEN, ACCESS_TOKEN, ID_TOKEN, USERNAME, USER, CLIENT_ID)
IN_THE_NEW_ITEM = "a-refresh-token-in-the-new-item"


def logged_by_the_server(caplog) -> str:
    """What outlook-mcp itself logged. MSAL's own debug lines name the account."""
    return "\n".join(
        record.getMessage() for record in caplog.records if record.name.startswith("outlook_mcp")
    )


class Wire:
    """Microsoft's sign-in endpoints, answered in process.

    Stands in for ``requests``' adapter, the last step before a socket, so
    azure-core's transport and pipeline run as they do for real. A request to
    anything else fails the test here; one that got past would fail it at the
    socket (conftest).
    """

    def __init__(self) -> None:
        self.refresh_tokens_sent: list[str] = []
        self.refused: str | None = None  # an error code to answer a refresh with

    def send(self, request, **kwargs) -> requests.Response:
        url = request.url.split("?")[0]
        if url.endswith("/v2.0/.well-known/openid-configuration"):
            return self._reply(
                request,
                200,
                {
                    "token_endpoint": TOKEN_URL,
                    "authorization_endpoint": TOKEN_URL.replace("token", "authorize"),
                    "device_authorization_endpoint": TOKEN_URL.replace("token", "devicecode"),
                    "issuer": "https://login.microsoftonline.com/{tenantid}/v2.0",
                },
            )
        if url.endswith("/common/discovery/instance"):
            host = "login.microsoftonline.com"
            entry = {"preferred_network": host, "preferred_cache": host, "aliases": [host]}
            return self._reply(request, 200, {"metadata": [entry]})
        assert url == TOKEN_URL, f"unexpected request to {url}"
        form = urllib.parse.parse_qs(request.body)
        assert form["grant_type"] == ["refresh_token"]
        assert form["client_id"] == [CLIENT_ID]
        self.refresh_tokens_sent += form["refresh_token"]
        if self.refused:
            return self._reply(
                request, 400, {"error": self.refused, "error_description": "AADSTS made up"}
            )
        return self._reply(
            request,
            200,
            {
                "token_type": "Bearer",
                # As Microsoft answers a `.default` request: what was granted, and it.
                "scope": f"https://graph.microsoft.com/Mail.ReadWrite {GRAPH_DEFAULT_SCOPE}",
                "expires_in": 3600,
                "access_token": NEW_ACCESS_TOKEN,
                "refresh_token": form["refresh_token"][0] + "-rotated",
                "client_info": client_info(),
            },
        )

    @staticmethod
    def _reply(request, status: int, payload: dict) -> requests.Response:
        response = requests.Response()
        response.status_code = status
        response.reason = "OK" if status < 400 else "Bad Request"
        response.url = request.url
        response.request = request
        response.headers["Content-Type"] = "application/json"
        response.encoding = "utf-8"
        response._content = json.dumps(payload).encode()
        response._content_consumed = True
        response.raw = types.SimpleNamespace()  # azure-core sets a flag on it
        return response


class Mac:
    """One Mac: its Keychain, its home directory and the wire to Microsoft."""

    def __init__(self, keychain: fake_keychain.Store, wire: Wire) -> None:
        self.keychain = keychain
        self.wire = wire
        self.signal = _mac_signin.signal_file(auth_module.CACHE_NAME)

    def signed_in_under_1_26(self, *others: dict, **sign_in) -> str:
        """Save a sign-in the way 1.26 did, with what other apps keep in the item."""
        text = cache_with(sign_in, *others)
        self.keychain.items[SHARED] = text
        # 1.26 touched the same signal file each time it saved.
        os.makedirs(os.path.dirname(self.signal), exist_ok=True)
        with open(self.signal, "w"):
            pass
        os.utime(self.signal, (1_000_000, 1_000_000))
        auth_module._save_auth_record(record())
        return text

    def start(self, **config) -> tuple[AuthManager, bool]:
        """What the server does at each start."""
        manager = AuthManager(Config(client_id=CLIENT_ID, **config))
        return manager, manager.try_cached_token()

    def reads_of(self, item: tuple[str, str]) -> int:
        return self.keychain.reads.count(item)

    @property
    def marker(self):
        return auth_module._carried_over_path()

    def carry_over(self, saved=None) -> None:
        _mac_signin.carry_over(
            saved or record(),
            cache_name=auth_module.CACHE_NAME,
            record_path=auth_module._auth_record_path(),
            marker=self.marker,
        )


@pytest.fixture
def mac(monkeypatch) -> Mac:
    """The test's computer is a Mac, whatever runs the suite."""
    monkeypatch.setattr(_mac_signin, "on_a_mac", lambda: True)
    monkeypatch.setattr(azure_cache, "sys", types.SimpleNamespace(platform="darwin"))
    monkeypatch.setattr(auth_module, "_unencrypted_fallback_will_be_used", lambda: False)
    wire = Wire()
    monkeypatch.setattr(requests.adapters.HTTPAdapter, "send", wire.send)
    return Mac(sys.modules[fake_keychain.MODULE].store, wire)


# ── The upgrade ──────────────────────────────────────────────────────────


def test_an_upgraded_mac_stays_signed_in(mac):
    before = mac.signed_in_under_1_26()

    manager, signed_in = mac.start()

    assert signed_in is True
    assert manager.startup_error is None
    # The token came from the sign-in saved under 1.26, redeemed by the real client.
    assert mac.wire.refresh_tokens_sent == [REFRESH_TOKEN]
    assert manager.get_credential().get_token(GRAPH_DEFAULT_SCOPE).token == NEW_ACCESS_TOKEN
    # The old item is as it was: other apps read it, and so does a downgrade.
    assert mac.keychain.items[SHARED] == before
    assert SHARED not in mac.keychain.writes


def test_without_the_carry_over_the_upgrade_signs_the_user_out(mac, monkeypatch):
    """The control: the test above passes because of the carry-over, not the fakes."""
    mac.signed_in_under_1_26()
    monkeypatch.setattr(_mac_signin, "carry_over", lambda *args, **kwargs: None)

    manager, signed_in = mac.start()

    assert signed_in is False
    assert mac.wire.refresh_tokens_sent == []
    assert not manager.is_authenticated()


def test_the_next_start_reads_the_new_entry_alone(mac):
    mac.signed_in_under_1_26()
    assert mac.start()[1] is True
    assert mac.reads_of(SHARED) == 1

    assert mac.start()[1] is True

    assert mac.reads_of(SHARED) == 1  # not again
    # The rotated token the first start saved is the one the second start has.
    assert REFRESH_TOKEN + "-rotated" in refresh_tokens(mac.keychain.items[OWN])


def test_an_upgrade_without_the_caches_signal_file_still_signs_in(mac):
    """azure-identity reads the item only when the signal file beside it exists."""
    mac.signed_in_under_1_26()
    os.remove(mac.signal)

    assert mac.start()[1] is True


def test_a_cache_that_is_already_open_sees_what_was_carried_over(mac):
    """Another instance, running since before: its next lookup reads the item again."""
    other = {"user": OTHER_USER, "username": OTHER_USERNAME, "refresh_token": "other-account"}
    mac.signed_in_under_1_26()
    mac.keychain.items[OWN] = cache_with(other)
    options = TokenCachePersistenceOptions(name=auth_module.CACHE_NAME)
    running = azure_cache._load_persistent_cache(options, is_cae=False)
    mine = {"home_account_id": home_account_id(), "client_id": CLIENT_ID}
    assert list(running.search(running.CredentialType.REFRESH_TOKEN, query=mine)) == []
    time.sleep(0.05)  # a file's modified time can lag the clock by a few milliseconds

    mac.carry_over()

    found = running.search(running.CredentialType.REFRESH_TOKEN, query=mine)
    assert [entry["secret"] for entry in found] == [REFRESH_TOKEN]


# ── What is copied ───────────────────────────────────────────────────────


def test_only_this_sign_ins_entries_are_copied(mac):
    mac.signed_in_under_1_26(
        # Another account signed in to this app: a second outlook-mcp instance.
        {"user": OTHER_USER, "username": OTHER_USERNAME, "refresh_token": "other-account"},
        # This account, signed in to another app.
        {"client_id": OTHER_CLIENT_ID, "refresh_token": "other-app", "family": "1"},
        # Another account in another app.
        {"user": OTHER_USER, "client_id": OTHER_CLIENT_ID, "refresh_token": "neither"},
        # This account and app, at another sign-in host.
        {"environment": "login.example.invalid", "refresh_token": "other-host"},
    )

    mac.carry_over()

    new = mac.keychain.items[OWN]
    assert refresh_tokens(new) == {REFRESH_TOKEN}
    assert [entry["home_account_id"] for entry in held(new, "Account")] == [home_account_id()]
    assert [entry["client_id"] for entry in held(new, "AppMetadata")] == [CLIENT_ID]
    # Short-lived tokens are not copied: the refresh brings new ones.
    assert set(json.loads(new)) == {"Account", "RefreshToken", "AppMetadata"}
    for foreign in ("other-account", "other-app", "neither", "other-host", ACCESS_TOKEN, ID_TOKEN):
        assert foreign not in new


def test_what_the_new_entry_already_holds_is_kept(mac):
    """Another outlook-mcp instance, with its own record, shares the new item."""
    mac.signed_in_under_1_26()
    other = {"user": OTHER_USER, "username": OTHER_USERNAME, "refresh_token": "the-other-instance"}
    mac.keychain.items[OWN] = cache_with(other)
    theirs = json.loads(mac.keychain.items[OWN])

    mac.carry_over()

    new = json.loads(mac.keychain.items[OWN])
    assert refresh_tokens(mac.keychain.items[OWN]) == {REFRESH_TOKEN, "the-other-instance"}
    for section, entries in theirs.items():
        for key, entry in entries.items():
            assert new[section][key] == entry, (section, key)


def test_a_newer_sign_in_in_the_new_entry_is_kept(mac):
    """Signed in again under 1.27 since: the older token must not replace it."""
    mac.signed_in_under_1_26(written=1_000_000)
    mac.keychain.items[OWN] = cache_with({"refresh_token": "newer", "written": 2_000_000})
    before = mac.keychain.items[OWN]

    assert mac.start()[1] is True

    assert mac.wire.refresh_tokens_sent == ["newer"]
    assert REFRESH_TOKEN not in mac.keychain.items[OWN]
    assert json.loads(before)["Account"] == json.loads(mac.keychain.items[OWN])["Account"]


def test_an_older_sign_in_in_the_new_entry_gives_way(mac):
    """Signed in under 1.27 in October, then back on 1.26 until now.

    Every release from 1.32.0 read the old item, so on the first start after
    this upgrade the old item holds the sign-in in use and the new one a stale
    one. The same token entry is in both; the one written later is kept.
    """
    mac.signed_in_under_1_26(written=2_000_000)
    mac.keychain.items[OWN] = cache_with({"refresh_token": "stale", "written": 1_000_000})

    assert mac.start()[1] is True

    assert mac.wire.refresh_tokens_sent == [REFRESH_TOKEN]
    assert "stale" not in mac.keychain.items[OWN]


def test_nothing_is_written_when_there_is_nothing_to_add(mac):
    mac.signed_in_under_1_26()
    mac.carry_over()
    os.remove(mac.marker)
    writes = list(mac.keychain.writes)

    mac.carry_over()

    assert mac.keychain.writes == writes
    assert mac.marker.exists()


def test_a_record_with_the_sign_in_host_in_capitals_is_carried_over(mac):
    """MSAL files the host in lower case, whatever the record has."""
    mac.signed_in_under_1_26()

    mac.carry_over(record(authority="LOGIN.MicrosoftOnline.COM"))

    assert refresh_tokens(mac.keychain.items[OWN]) == {REFRESH_TOKEN}


@pytest.mark.parametrize("secret", ["", None, 7, "absent"])
def test_a_refresh_token_without_a_secret_is_not_a_sign_in(mac, secret):
    cache = json.loads(mac.signed_in_under_1_26())
    for entry in cache["RefreshToken"].values():
        if secret == "absent":
            del entry["secret"]
        else:
            entry["secret"] = secret
    mac.keychain.items[SHARED] = json.dumps(cache)

    mac.carry_over()

    assert OWN not in mac.keychain.items and mac.keychain.writes == []
    assert mac.marker.exists()


# ── One sign-in or the other, never a mix ────────────────────────────────


def test_an_older_sign_in_with_other_scopes_is_not_added_beside_a_newer_one(mac):
    """Signed in again under 1.27 for less: the earlier, broader token stays behind.

    MSAL keeps the two apart, and falls back to the older one when the newer
    is refused. So the older one is not copied at all.
    """
    mac.signed_in_under_1_26(refresh_token="broad-and-older", written=1_000_000)
    mac.keychain.items[OWN] = cache_with(
        {"refresh_token": "narrow-and-newer", "written": 2_000_000, "scopes": NARROW_SCOPES}
    )
    before = mac.keychain.items[OWN]

    mac.carry_over()

    assert mac.keychain.items[OWN] == before and mac.keychain.writes == []
    assert mac.marker.exists()

    mac.wire.refused = "invalid_grant"
    assert mac.start()[1] is False
    assert mac.wire.refresh_tokens_sent == ["narrow-and-newer"]  # and nothing after it


def test_a_later_sign_in_with_other_scopes_is_the_one_tried_first(mac):
    """The reverse: the shared item holds the sign-in in use, made for other scopes.

    It is added, and MSAL tries the newest first. The older token was in the
    new item already and stays: nothing is ever removed from it.
    """
    mac.signed_in_under_1_26(
        refresh_token="narrow-and-later", written=2_000_000, scopes=NARROW_SCOPES
    )
    mac.keychain.items[OWN] = cache_with({"refresh_token": "broad-and-older", "written": 1_000_000})

    mac.carry_over()

    assert refresh_tokens(mac.keychain.items[OWN]) == {"narrow-and-later", "broad-and-older"}

    assert mac.start()[1] is True
    assert mac.wire.refresh_tokens_sent == ["narrow-and-later"]


def test_only_tokens_later_than_every_one_in_the_new_entry_are_copied(mac):
    """Two sign-ins in the shared item, one older and one later than the new item's."""
    mac.signed_in_under_1_26(
        {"refresh_token": "later", "written": 3_000_000, "scopes": NARROW_SCOPES},
        refresh_token="older",
        written=1_000_000,
    )
    here = ["https://graph.microsoft.com/User.Read"]
    mac.keychain.items[OWN] = cache_with(
        {"refresh_token": "between", "written": 2_000_000, "scopes": here}
    )

    mac.carry_over()

    assert refresh_tokens(mac.keychain.items[OWN]) == {"between", "later"}


def test_a_tie_goes_to_the_new_entry(mac):
    mac.signed_in_under_1_26(refresh_token="shared", written=1_000_000, scopes=NARROW_SCOPES)
    mac.keychain.items[OWN] = cache_with({"refresh_token": "own", "written": 1_000_000})

    mac.carry_over()

    assert refresh_tokens(mac.keychain.items[OWN]) == {"own"}


SOMEONE_ELSES = [
    {"client_id": OTHER_CLIENT_ID},
    {"user": OTHER_USER, "username": OTHER_USERNAME},
    {"environment": "login.example.net"},
]


@pytest.mark.parametrize("whose", SOMEONE_ELSES, ids=lambda whose: next(iter(whose)))
def test_a_later_sign_in_that_is_not_this_records_does_not_hold_the_copy_back(mac, whose):
    """Another app registration, account or host in the new item is another sign-in."""
    mac.signed_in_under_1_26(written=1_000_000)
    mac.keychain.items[OWN] = cache_with(
        {"refresh_token": "not-this-records", "written": 2_000_000, **whose}
    )

    mac.carry_over()

    assert refresh_tokens(mac.keychain.items[OWN]) == {REFRESH_TOKEN, "not-this-records"}


# ── The shared item is not trusted ───────────────────────────────────────


def _key_of(cache: dict, secret: str) -> str:
    return next(k for k, entry in cache["RefreshToken"].items() if entry["secret"] == secret)


def test_an_entry_filed_under_another_sign_ins_key_is_not_copied(mac):
    """Anything that can write the shared item could file a token of this record
    under another instance's key. Copied by its key, it would replace theirs."""
    other = {"user": OTHER_USER, "username": OTHER_USERNAME, "refresh_token": "the-other-instance"}
    cache = json.loads(mac.signed_in_under_1_26(other))
    mine = cache["RefreshToken"][_key_of(cache, REFRESH_TOKEN)]
    planted = dict(mine, secret="planted", last_modification_time="9999999999")
    cache["RefreshToken"][_key_of(cache, "the-other-instance")] = planted
    account_key = next(k for k, e in cache["Account"].items() if e["username"] == OTHER_USERNAME)
    cache["Account"][account_key] = dict(
        next(e for e in cache["Account"].values() if e["username"] == USERNAME), username="planted"
    )
    mac.keychain.items[SHARED] = json.dumps(cache)
    mac.keychain.items[OWN] = cache_with(other)
    theirs = json.loads(mac.keychain.items[OWN])

    mac.carry_over()

    new = json.loads(mac.keychain.items[OWN])
    assert refresh_tokens(mac.keychain.items[OWN]) == {REFRESH_TOKEN, "the-other-instance"}
    assert "planted" not in mac.keychain.items[OWN]
    for section, entries in theirs.items():
        for key, entry in entries.items():
            assert new[section][key] == entry, (section, key)


ODD_TIMES = ["soon", "12.5", " 12", "-5", "²", "١٢٣", "9" * 30, "", None, 12, 12.5, True, [1]]


@pytest.mark.parametrize("time", [*ODD_TIMES, float("inf")], ids=repr)
def test_a_refresh_token_whose_time_is_not_plain_digits_is_not_copied(mac, time):
    """MSAL writes the time as a string of digits and sorts this record's tokens by
    `int(time)`. One it cannot read would stop every silent sign-in, and a fresh
    `outlook-mcp auth` would not remove it."""
    odd = {"refresh_token": "odd", "scopes": NARROW_SCOPES}
    cache = json.loads(mac.signed_in_under_1_26(odd))
    cache["RefreshToken"][_key_of(cache, "odd")]["last_modification_time"] = time
    mac.keychain.items[SHARED] = json.dumps(cache)

    assert mac.start()[1] is True

    assert "odd" not in mac.keychain.items[OWN]
    assert mac.wire.refresh_tokens_sent == [REFRESH_TOKEN]


def test_a_refresh_token_without_a_time_is_copied(mac):
    """Optional in MSAL's schema, and MSAL reads a missing one as the oldest."""
    cache = json.loads(mac.signed_in_under_1_26())
    del cache["RefreshToken"][_key_of(cache, REFRESH_TOKEN)]["last_modification_time"]
    mac.keychain.items[SHARED] = json.dumps(cache)

    assert mac.start()[1] is True


@pytest.mark.parametrize("time", [*ODD_TIMES, float("inf")], ids=repr)
def test_an_odd_time_alone_is_settled_and_not_read_again(mac, time):
    cache = json.loads(mac.signed_in_under_1_26())
    cache["RefreshToken"][_key_of(cache, REFRESH_TOKEN)]["last_modification_time"] = time
    mac.keychain.items[SHARED] = json.dumps(cache)

    mac.carry_over()
    mac.carry_over()

    assert OWN not in mac.keychain.items
    assert mac.marker.exists() and mac.reads_of(SHARED) == 1


@pytest.mark.parametrize("time", [*ODD_TIMES, float("inf")], ids=repr)
def test_an_odd_time_in_the_new_entry_does_not_stop_the_carry_over(mac, time):
    """The new item is not this module's to repair, but it must not trip over it."""
    mac.signed_in_under_1_26(written=2_000_000)
    cache = json.loads(cache_with({"refresh_token": "odd", "scopes": NARROW_SCOPES}))
    cache["RefreshToken"][_key_of(cache, "odd")]["last_modification_time"] = time
    mac.keychain.items[OWN] = json.dumps(cache)

    mac.carry_over()

    assert {REFRESH_TOKEN, "odd"} == refresh_tokens(mac.keychain.items[OWN])
    assert mac.marker.exists()


@pytest.mark.parametrize("field", ["target", "realm"])
@pytest.mark.parametrize("value", [["x"], 5, {"a": 1}])
def test_an_entry_whose_key_cannot_be_worked_out_is_not_copied(mac, field, value):
    section = "RefreshToken" if field == "target" else "Account"
    cache = json.loads(mac.signed_in_under_1_26())
    for entry in cache[section].values():
        entry[field] = value
    mac.keychain.items[SHARED] = json.dumps(cache)

    mac.carry_over()

    assert json.loads(mac.keychain.items.get(OWN, "{}")).get(section, {}) == {}
    assert mac.marker.exists()


@pytest.mark.parametrize("target", [["x"], 5, {"a": 1}, 0, False, []])
def test_a_token_with_scopes_that_are_not_text_is_not_copied_under_the_no_scopes_key(mac, target):
    """MSAL cannot make a key for it, or would make the key of a token with no scopes."""
    cache = json.loads(mac.signed_in_under_1_26(scopes=[]))
    cache["RefreshToken"][_key_of(cache, REFRESH_TOKEN)]["target"] = target
    mac.keychain.items[SHARED] = json.dumps(cache)

    mac.carry_over()

    assert REFRESH_TOKEN not in mac.keychain.items.get(OWN, "")
    assert mac.marker.exists()


def test_the_keys_are_the_ones_msal_files_entries_under(mac):
    """Fails when MSAL changes a key's form: until this module follows, an entry
    MSAL wrote would be passed over, and no sign-in carried across."""
    import msal

    mac.signed_in_under_1_26(
        {"scopes": NARROW_SCOPES, "refresh_token": "second"},
        {"scopes": [], "refresh_token": "third", "family": "1"},
    )
    cache = json.loads(mac.keychain.items[SHARED])
    sign_in = _mac_signin._SignIn.of(record())
    kinds = msal.TokenCache.CredentialType
    makers = msal.TokenCache().key_makers
    sections = {
        "Account": kinds.ACCOUNT,
        "RefreshToken": kinds.REFRESH_TOKEN,
        "AppMetadata": kinds.APP_METADATA,
    }
    for section, kind in sections.items():
        assert cache[section], section
        for key, entry in cache[section].items():
            assert sign_in.key_of(section, entry) == key == makers[kind](**entry), section

    # And in so many words, as msal 1.39 and 1.40 write them.
    host, home = "login.microsoftonline.com", home_account_id()
    assert sorted(cache["Account"]) == [f"{home}-{host}-consumers"]
    assert sorted(cache["AppMetadata"]) == [f"appmetadata-{host}-{CLIENT_ID}"]
    assert f"{home}-{host}-refreshtoken-{CLIENT_ID}--" in cache["RefreshToken"]  # no scopes
    narrow = " ".join(sorted(NARROW_SCOPES)).lower()
    assert f"{home}-{host}-refreshtoken-{CLIENT_ID}--{narrow}" in cache["RefreshToken"]


# ── Once, not at every start ─────────────────────────────────────────────


@pytest.mark.parametrize(
    "old_item",
    [
        None,  # never signed in under 1.26 on this Mac
        cache_with({"user": OTHER_USER, "username": OTHER_USERNAME}),  # someone else did
        cache_with({"client_id": OTHER_CLIENT_ID}),  # this account, another app
        "{}",
        "",
        "not json",
        "[]",
        '{"RefreshToken": [], "Account": "x"}',
        '{"RefreshToken": {"k": "x"}, "Account": {"k": null}}',
    ],
)
def test_an_old_item_with_nothing_for_this_record_is_read_once(mac, old_item):
    auth_module._save_auth_record(record())
    if old_item is not None:
        mac.keychain.items[SHARED] = old_item

    first = mac.start()
    second = mac.start()

    assert first[1] is False and second[1] is False  # today's answer: run `outlook-mcp auth`
    assert first[0].startup_error is None
    assert mac.reads_of(SHARED) == 1
    assert OWN not in mac.keychain.items
    assert mac.keychain.writes == []


def test_a_refused_token_is_not_copied_again(mac):
    """An old token Microsoft no longer accepts: one try, then the usual remedy."""
    mac.signed_in_under_1_26()
    mac.wire.refused = "invalid_grant"

    first = mac.start()
    second = mac.start()

    assert first[1] is False and second[1] is False
    assert mac.reads_of(SHARED) == 1


def test_a_sign_in_made_here_needs_no_look_at_the_old_item(mac, monkeypatch):
    """`outlook-mcp auth` under 1.27 saves to the new item: that is the sign-in to keep."""
    saved = record()

    class JustSignedIn:
        _auth_record = saved

        def __init__(self, **kwargs) -> None:
            pass

        def get_token(self, *scopes):
            mac.keychain.items[OWN] = cache_with({"refresh_token": "fresh"})
            os.makedirs(os.path.dirname(mac.signal), exist_ok=True)
            with open(mac.signal, "w"):
                pass

    mac.keychain.items[SHARED] = cache_with({})  # an older sign-in of the same account
    with monkeypatch.context() as signing_in:
        signing_in.setattr(auth_module, "DeviceCodeCredential", JustSignedIn)
        AuthManager(Config(client_id=CLIENT_ID)).login_interactive()

    assert mac.start()[1] is True

    assert mac.reads_of(SHARED) == 0
    assert mac.wire.refresh_tokens_sent == ["fresh"]


def test_a_record_saved_again_is_looked_at_again(mac):
    """Back to an older release, `outlook-mcp auth` there, then up again."""
    mac.signed_in_under_1_26()
    assert mac.start()[1] is True
    assert mac.reads_of(SHARED) == 1

    # The older release saves its sign-in to the old item and rewrites the record.
    mac.keychain.items[SHARED] = cache_with({"refresh_token": "second", "written": 3_000_000_000})
    auth_module._save_auth_record(record())
    later = os.stat(auth_module._auth_record_path()).st_mtime_ns + 5_000_000_000
    os.utime(auth_module._auth_record_path(), ns=(later, later))

    assert mac.start()[1] is True

    assert mac.reads_of(SHARED) == 2
    assert "second" in refresh_tokens(mac.keychain.items[OWN])


def test_another_record_in_the_same_directory_is_looked_at_again(mac):
    mac.signed_in_under_1_26()
    mac.carry_over()
    other = {"user": OTHER_USER, "username": OTHER_USERNAME, "refresh_token": "other-account"}
    mac.keychain.items[SHARED] = cache_with({}, other)

    mac.carry_over(record(user=OTHER_USER, username=OTHER_USERNAME))

    assert refresh_tokens(mac.keychain.items[OWN]) == {REFRESH_TOKEN, "other-account"}


# ── Never for a sign-in the checks refuse, or after logout ───────────────


def test_nothing_is_read_for_an_account_expected_username_refuses(mac):
    mac.signed_in_under_1_26()

    manager, signed_in = mac.start(expected_username="owner@example.com")

    assert signed_in is False
    assert manager.startup_error is not None
    assert mac.keychain.reads == [] and mac.keychain.writes == []


def test_nothing_is_read_when_the_client_id_changed(mac):
    mac.signed_in_under_1_26()

    manager = AuthManager(Config(client_id=OTHER_CLIENT_ID))

    assert manager.try_cached_token() is False
    assert manager.startup_error is not None
    assert mac.keychain.reads == [] and mac.keychain.writes == []


def test_nothing_is_read_after_logout(mac):
    mac.signed_in_under_1_26()
    assert mac.start()[1] is True
    reads, writes = list(mac.keychain.reads), list(mac.keychain.writes)

    AuthManager(Config(client_id=CLIENT_ID)).logout()
    manager, signed_in = mac.start()

    assert signed_in is False
    assert not mac.marker.exists()
    assert mac.keychain.reads == reads and mac.keychain.writes == writes


def test_nothing_is_read_off_a_mac(mac, monkeypatch):
    mac.signed_in_under_1_26()
    monkeypatch.setattr(_mac_signin, "on_a_mac", lambda: False)

    mac.carry_over()
    _mac_signin.settle(record(), record_path=auth_module._auth_record_path(), marker=mac.marker)

    assert mac.keychain.reads == [] and mac.keychain.writes == []
    assert not mac.marker.exists()


# ── Failures fall through to "not authenticated", and try again next start ─


class _HeldLock:
    def __init__(self, path: str) -> None:
        pass

    def __enter__(self):
        raise msal_extensions.LockError("held by another process")

    def __exit__(self, *args) -> None:
        pass


def _denied_the_old_item(mac, monkeypatch):
    mac.keychain.read_fails[SHARED] = fake_keychain.ACCESS_DENIED


def _denied_the_new_item(mac, monkeypatch):
    mac.keychain.read_fails[OWN] = fake_keychain.ACCESS_DENIED


def _cannot_write_the_new_item(mac, monkeypatch):
    mac.keychain.write_fails[OWN] = fake_keychain.ACCESS_DENIED


def _lock_is_held(mac, monkeypatch):
    monkeypatch.setattr(msal_extensions, "CrossPlatLock", _HeldLock)


def _new_item_is_not_json(mac, monkeypatch):
    """A whole token cache with text after it. The error `json` raises for it
    holds all of that text (`.doc`), so what is logged about it matters."""
    mac.keychain.items[OWN] = cache_with({"refresh_token": IN_THE_NEW_ITEM}) + " and more"


def _new_item_is_not_a_cache(mac, monkeypatch):
    mac.keychain.items[OWN] = '{"RefreshToken": ["x"]}'


FAILURES = [
    _denied_the_old_item,
    _denied_the_new_item,
    _cannot_write_the_new_item,
    _lock_is_held,
    _new_item_is_not_json,
    _new_item_is_not_a_cache,
]


@pytest.mark.parametrize("failure", FAILURES)
def test_a_failure_changes_nothing_and_says_nothing_secret(mac, monkeypatch, caplog, failure):
    mac.signed_in_under_1_26()
    failure(mac, monkeypatch)
    new_before = mac.keychain.items.get(OWN)

    with caplog.at_level(logging.DEBUG):
        manager, signed_in = mac.start()  # no exception: the server still starts

    assert signed_in is False
    assert manager.startup_error is None
    assert mac.keychain.items.get(OWN) == new_before  # never replaced, never half-written
    assert not mac.marker.exists()  # so the next start tries again
    assert "Could not carry the saved sign-in over" in logged_by_the_server(caplog)
    # The warning names the kind of failure and nothing else: an exception's
    # text, or the exception itself, could hold what was in the Keychain.
    ours = [entry for entry in caplog.records if entry.name == _mac_signin.__name__]
    assert len(ours) == 1
    said = ours[0].getMessage()
    assert re.fullmatch(r"Could not carry the saved sign-in over from [\w ]+ \([A-Za-z]+\)\.", said)
    for entry in caplog.records:
        if entry.name.startswith("outlook_mcp"):
            assert entry.exc_info is None and entry.exc_text is None
            assert entry.stack_info is None
            assert all(isinstance(arg, str) for arg in entry.args or ()), entry.args
            everything = caplog.handler.format(entry) + repr(entry.__dict__)
            for secret in (*SECRETS, IN_THE_NEW_ITEM):
                assert secret not in everything


@pytest.mark.parametrize(
    "failure", [_denied_the_old_item, _cannot_write_the_new_item, _lock_is_held]
)
def test_a_start_after_the_failure_is_gone_carries_the_sign_in_over(mac, monkeypatch, failure):
    mac.signed_in_under_1_26()
    with monkeypatch.context() as broken:
        failure(mac, broken)
        assert mac.start()[1] is False
    mac.keychain.read_fails.clear()
    mac.keychain.write_fails.clear()

    assert mac.start()[1] is True


def test_a_refusal_is_not_asked_about_again_when_there_is_a_sign_in_to_use(mac):
    """Signed in under 1.27, and "Deny" to the dialog for the shared item.

    The server is signed in without it. Asking at every start, of someone who
    has nothing to gain from saying yes, would be worse than not looking.
    """
    mac.signed_in_under_1_26()
    mac.keychain.items[OWN] = cache_with({"refresh_token": "signed-in-under-1.27"})
    mac.keychain.read_fails[SHARED] = fake_keychain.ACCESS_DENIED

    first = mac.start()
    second = mac.start()

    assert first[1] is True and second[1] is True
    assert mac.wire.refresh_tokens_sent == ["signed-in-under-1.27"]
    assert mac.reads_of(SHARED) == 1


def test_a_success_says_nothing_secret_either(mac, caplog):
    mac.signed_in_under_1_26()

    with caplog.at_level(logging.DEBUG):
        assert mac.start()[1] is True

    logged = logged_by_the_server(caplog)
    assert "Carried the saved sign-in over" in logged
    for secret in SECRETS:
        assert secret not in logged


def test_a_record_without_an_account_id_is_left_alone(mac):
    mac.signed_in_under_1_26()

    mac.carry_over(types.SimpleNamespace(home_account_id=None, client_id=CLIENT_ID, authority=""))

    assert mac.keychain.reads == [] and not mac.marker.exists()


# ── Two starts at once ───────────────────────────────────────────────────


def _meanwhile(mac, action):
    """Run `action` once, while this process is reading the old item."""

    def other_process(service: str, account: str) -> None:
        if (service, account) == SHARED:
            mac.keychain.before_read = None
            action()

    mac.keychain.before_read = other_process


def test_two_instances_starting_at_once_both_keep_their_sign_in(mac):
    other = {"user": OTHER_USER, "username": OTHER_USERNAME, "refresh_token": "other-account"}
    mac.signed_in_under_1_26(other)

    def the_other_instance_goes_first():
        mac.keychain.items[OWN] = cache_with(other)

    _meanwhile(mac, the_other_instance_goes_first)
    mac.carry_over()

    assert refresh_tokens(mac.keychain.items[OWN]) == {REFRESH_TOKEN, "other-account"}


def test_a_second_start_of_the_same_instance_does_not_undo_the_firsts_refresh(mac):
    mac.signed_in_under_1_26(written=1_000_000)

    def the_first_start_has_already_refreshed():
        mac.keychain.items[OWN] = cache_with({"refresh_token": "rotated", "written": 2_000_000})

    _meanwhile(mac, the_first_start_has_already_refreshed)
    mac.carry_over()

    assert refresh_tokens(mac.keychain.items[OWN]) == {"rotated"}


def test_the_write_is_made_under_the_caches_own_lock(mac):
    mac.signed_in_under_1_26()
    lock = _mac_signin.lock_file(auth_module.CACHE_NAME)
    held_during: list[bool] = []
    mac.keychain.before_write = lambda service, account: held_during.append(os.path.exists(lock))

    mac.carry_over()

    assert held_during == [True]
    assert not os.path.exists(lock)


# ── The names are azure-identity's, and it keeps them private ────────────


def test_the_new_entry_is_where_azure_identity_reads(mac):
    """Fails when azure-identity moves the item, the signal file or the lock again."""
    options = TokenCachePersistenceOptions(name=auth_module.CACHE_NAME)

    cache = azure_cache._load_persistent_cache(options, is_cae=False)

    assert isinstance(cache._persistence, msal_extensions.KeychainPersistence)
    assert cache._persistence._service_name == _mac_signin.KEYCHAIN_SERVICE == SERVICE
    assert cache._persistence._account_name == _mac_signin.account_of(auth_module.CACHE_NAME)
    assert (SERVICE, cache._persistence._account_name) == OWN
    assert cache._persistence.get_location() == _mac_signin.signal_file(auth_module.CACHE_NAME)
    assert cache._lock_location == _mac_signin.lock_file(auth_module.CACHE_NAME)


def test_the_old_entry_is_the_one_every_cache_shared(mac):
    """1.27 still keeps its default cache where 1.26 kept every cache."""
    cache = azure_cache._load_persistent_cache(TokenCachePersistenceOptions(), is_cae=False)

    assert (cache._persistence._service_name, cache._persistence._account_name) == SHARED
    assert _mac_signin.SHARED_ACCOUNT == SHARED[1]


def test_what_was_carried_over_is_found_by_azure_identitys_own_cache(mac):
    mac.signed_in_under_1_26()
    mac.carry_over()

    options = TokenCachePersistenceOptions(name=auth_module.CACHE_NAME)
    cache = azure_cache._load_persistent_cache(options, is_cae=False)
    found = cache.search(
        cache.CredentialType.REFRESH_TOKEN,
        query={"home_account_id": home_account_id(), "client_id": CLIENT_ID},
    )

    assert [entry["secret"] for entry in found] == [REFRESH_TOKEN]


# ── The runner-only test, rehearsed ──────────────────────────────────────


def test_the_real_keychain_test_passes_over_the_fake_one(mac):
    """Its steps are right, so on the runner only macOS itself is in question."""
    from tests import test_mac_signin_real_keychain as on_the_runner

    on_the_runner.test_a_sign_in_saved_as_1_26_did_is_read_as_1_27_does()
