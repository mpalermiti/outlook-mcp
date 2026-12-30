"""An in-memory macOS Keychain for the offline suite.

``msal_extensions.KeychainPersistence`` imports ``msal_extensions.osx`` when it is
built and calls the Keychain through that module's ``Keychain`` class.
``tests/conftest.py`` puts ``module(store)`` in its place for a test marked
``fake_keychain``, so the real persistence, lock and cache code run against a
dictionary and nothing reaches the Keychain of the computer running the tests.
"""

from __future__ import annotations

import types
from collections.abc import Callable

# msal_extensions.osx, the module replaced.
MODULE = "msal_extensions.osx"

# What macOS answers for an item that does not exist, and when the user says no.
ITEM_NOT_FOUND = -25300
ACCESS_DENIED = -128


class KeychainError(OSError):
    """As msal_extensions.osx.KeychainError: the status is all it carries."""

    ACCESS_DENIED = ACCESS_DENIED
    NO_SUCH_KEYCHAIN = -25294
    NO_DEFAULT = -25307
    ITEM_NOT_FOUND = ITEM_NOT_FOUND

    def __init__(self, exit_status: int) -> None:
        super().__init__()
        self.exit_status = exit_status


class Store:
    """Every item, by (service, account), and what was done to them."""

    def __init__(self) -> None:
        self.items: dict[tuple[str, str], str] = {}
        self.reads: list[tuple[str, str]] = []
        self.writes: list[tuple[str, str]] = []
        # (service, account) -> the status a read or a write of it fails with.
        self.read_fails: dict[tuple[str, str], int] = {}
        self.write_fails: dict[tuple[str, str], int] = {}
        # Called just before each read is answered, or each write made: what
        # another process did meanwhile, or a look at the moment itself.
        self.before_read: Callable[[str, str], None] | None = None
        self.before_write: Callable[[str, str], None] | None = None

    def get(self, service: str, account: str) -> str:
        self.reads.append((service, account))
        if self.before_read is not None:
            self.before_read(service, account)
        if (service, account) in self.read_fails:
            raise KeychainError(self.read_fails[(service, account)])
        if (service, account) not in self.items:
            raise KeychainError(ITEM_NOT_FOUND)
        return self.items[(service, account)]

    def set(self, service: str, account: str, value: str) -> None:
        self.writes.append((service, account))
        if self.before_write is not None:
            self.before_write(service, account)
        if (service, account) in self.write_fails:
            raise KeychainError(self.write_fails[(service, account)])
        self.items[(service, account)] = value


def module(store: Store) -> types.ModuleType:
    """A stand-in for msal_extensions.osx whose Keychain is `store`."""

    class Keychain:
        def __init__(self, filename: str | None = None) -> None:
            assert filename is None, "msal_extensions only ever opens the default keychain"

        def __enter__(self) -> Keychain:
            return self

        def __exit__(self, *args: object) -> None:
            return None

        def get_generic_password(self, service: str, account_name: str) -> str:
            return store.get(service, account_name)

        def set_generic_password(self, service: str, account_name: str, value: str) -> None:
            store.set(service, account_name, value)

    fake = types.ModuleType(MODULE)
    fake.Keychain = Keychain
    fake.KeychainError = KeychainError
    fake.store = store
    return fake
