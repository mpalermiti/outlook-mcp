"""The Mac sign-in carry-over against a real Keychain (#244). GitHub's macOS runner only.

``tests/test_mac_signin.py`` runs the same code over an in-memory Keychain. What
it cannot show is that macOS itself behaves as that stand-in does: two accounts
under one service, an item read back by the program that made it, an item that
does not exist yet. So this writes a made-up sign-in to the runner's own
Keychain the way azure-identity 1.26 did, carries it over, and reads it the way
1.27 does.

It must never run on a Mac someone is signed in on: it reads the shared item
every azure-identity app uses, and writes this server's own. Three things keep
it away, each enough alone:

- ``tests/conftest.py`` lets a test reach the Keychain only on a GitHub-hosted
  macOS runner whose job sets ``OUTLOOK_MCP_REAL_KEYCHAIN_TEST=1``, with a home
  directory no sign-in was ever kept in (``real_keychain_allowed``). Anywhere
  else the offline guard refuses the Keychain store and every call under it,
  marker or not.
- The fixture below skips the test without that same answer.
- Every token, id and name written is made up.

Where the job asked for the Keychain and did not get it, the test fails rather
than skips: a skip would look like a pass.
"""

from __future__ import annotations

import json
import os

import msal_extensions
import pytest
from azure.identity import TokenCachePersistenceOptions
from azure.identity import _persistent_cache as azure_cache

from outlook_mcp import _mac_signin
from outlook_mcp import auth as auth_module
from tests import conftest
from tests.mac_signin_fakes import (
    CLIENT_ID,
    OTHER_CLIENT_ID,
    OTHER_USER,
    OTHER_USERNAME,
    REFRESH_TOKEN,
    SERVICE,
    SHARED,
    USERNAME,
    home_account_id,
    record,
    refresh_tokens,
    sign_in,
)

pytestmark = pytest.mark.real_keychain

OTHERS = [
    {"user": OTHER_USER, "username": OTHER_USERNAME, "refresh_token": "another-account"},
    {"client_id": OTHER_CLIENT_ID, "refresh_token": "another-app"},
]


@pytest.fixture(autouse=True)
def only_on_the_hosted_runner():
    if conftest.real_keychain_run:
        return
    if os.environ.get(conftest.REAL_KEYCHAIN_ENV):
        pytest.fail(
            f"{conftest.REAL_KEYCHAIN_ENV} is set, but this is not a GitHub-hosted macOS "
            "runner with an empty home directory, so the Keychain stays shut."
        )
    pytest.skip("writes to a real Keychain: GitHub's macOS runner only (ci.yml, keychain-macos)")


def test_a_sign_in_saved_as_1_26_did_is_read_as_1_27_does():
    name = auth_module.CACHE_NAME
    signal = _mac_signin.signal_file(name)

    # As 1.26 did: msal_extensions' cache over the one shared item, under this
    # cache's own signal file and lock. Each entry is its own locked write.
    shared_item = msal_extensions.KeychainPersistence(signal, *SHARED)
    saved_by_1_26 = msal_extensions.PersistedTokenCache(shared_item)
    sign_in(saved_by_1_26)
    for other in OTHERS:
        sign_in(saved_by_1_26, **other)
    before = shared_item.load()
    assert refresh_tokens(before) == {REFRESH_TOKEN, "another-account", "another-app"}
    auth_module._save_auth_record(record())

    def carry_over() -> None:
        _mac_signin.carry_over(
            record(),
            cache_name=name,
            record_path=auth_module._auth_record_path(),
            marker=auth_module._carried_over_path(),
        )

    carry_over()

    # As 1.27 does: azure-identity's own cache for this name.
    options = TokenCachePersistenceOptions(name=name)
    read_by_1_27 = azure_cache._load_persistent_cache(options, is_cae=False)
    mine = {"home_account_id": home_account_id(), "client_id": CLIENT_ID}
    tokens = read_by_1_27.search(read_by_1_27.CredentialType.REFRESH_TOKEN, query=mine)
    assert [token["secret"] for token in tokens] == [REFRESH_TOKEN]
    accounts = read_by_1_27.search(read_by_1_27.CredentialType.ACCOUNT)
    assert [account["username"] for account in accounts] == [USERNAME]

    # Nothing of anyone else's came along, and the shared item is as it was.
    own_item = msal_extensions.KeychainPersistence(signal, SERVICE, _mac_signin.account_of(name))
    assert refresh_tokens(own_item.load()) == {REFRESH_TOKEN}
    assert set(json.loads(own_item.load())) == {"Account", "RefreshToken", "AppMetadata"}
    assert shared_item.load() == before

    # Done once: with the shared item gone bad, a second start does not notice.
    assert auth_module._carried_over_path().is_file()
    after = own_item.load()
    shared_item.save("not a token cache")
    carry_over()
    assert own_item.load() == after
