"""The process key: HMAC-SHA256 under 32 random bytes that live only in this process.

Three things are sealed with it, each under its own context string so one seal can
never stand in for another:

- **Receipts** (contracts §6.1, as decided for step 7a). A receipt goes out to the
  agent and comes back to ``outlook_undo``; only one whose seal verifies is planned
  from, so undo can only reverse what this run of the server did. The key is drawn
  when the process starts, so after a restart every earlier receipt is refused
  (``receipt_unverified``) and has to be reversed by hand.
- **Stored plans** (``store.py``). A tripwire against the server's own bugs, not a
  boundary: code in this process that can write the store can use this key too.
- **Drafts ``outlook_compose`` writes** (``draft_summary.py``): the mark that lets
  ``outlook_send`` send only a draft this run made. A restart draws a new key, so a
  draft made before it is refused (``not_composed``), as a receipt is.

The key never leaves this object: no attribute prints it, it can't be pickled or
copied, nothing logs it, and it is never part of an exception. A forked child draws
a new one. Seals are compared with ``hmac.compare_digest``.
"""

from __future__ import annotations

import hashlib
import hmac
import os
import secrets
import weakref
from typing import Any

PLAN_SEAL = b"outlook-mcp plan seal v1\x00"
RECEIPT_SEAL = b"outlook-mcp receipt seal v1\x00"
# The mark `outlook_compose` leaves on each draft it writes, over the sign-in and the
# draft's id, so `outlook_send` sends only a draft this run of the server made
# (contracts §9.3, §12.12): a provenance mark, not a secret.
COMPOSE_SEAL = b"outlook-mcp compose seal v1\x00"


class ProcessKey:
    """Holds one key. It never leaves: not printed, pickled or copied."""

    __slots__ = ("_key", "__weakref__")

    def __init__(self) -> None:
        self._key = secrets.token_bytes(32)
        _KEYS.add(self)

    def rekey(self) -> None:
        """Draw a new key: every earlier seal stops verifying."""
        self._key = secrets.token_bytes(32)

    def mac(self, context: bytes, *parts: bytes) -> bytes:
        """HMAC-SHA256 over ``context`` and each part, length-prefixed so parts can't shift."""
        message = context + b"".join(len(part).to_bytes(8, "big") + part for part in parts)
        return hmac.new(self._key, message, hashlib.sha256).digest()

    def verify(self, context: bytes, tag: bytes, *parts: bytes) -> bool:
        """Whether ``tag`` is this key's seal over the parts, compared in constant time."""
        return hmac.compare_digest(self.mac(context, *parts), tag)

    def __repr__(self) -> str:
        return "<process key: in this process's memory only>"

    def __getstate__(self) -> Any:
        # pickle, copy and deepcopy all ask for the state: there is none to give.
        raise TypeError("the process key never leaves this process")


_KEYS: weakref.WeakSet[ProcessKey] = weakref.WeakSet()


def _after_fork_in_child() -> None:
    """A forked child draws new keys: nothing sealed by the parent verifies in it."""
    for key in list(_KEYS):
        key.rekey()


if hasattr(os, "register_at_fork"):
    os.register_at_fork(after_in_child=_after_fork_in_child)

# The process's key: receipts, and the process's plan store.
PROCESS_KEY = ProcessKey()
