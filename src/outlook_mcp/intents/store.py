"""The plan store (contracts §5.5), run state (§5.6), expiry (§5.7) and reruns (§5.12).

A process-wide map, ``plan_id → stored plan + run state``, in this process's memory
only: never written to disk or logged, and gone at exit. It is short-lived **action
state** (what the server proposed and the person may approve, and what was done),
never a cache of mailbox data, and never used to answer a read.

**What an act tool trusts.** Only the ``plan_id`` (128 random bits: it names a plan
the server built, it can't be guessed) and the ``summary``, which must equal the
summary recomputed from the stored plan. The plan itself never comes back from
the agent.

**The seal, and what it protects.** Each stored plan is kept as the exact bytes
the server made, with an HMAC-SHA256 over them and its ``plan_id`` under the store's
``keys.ProcessKey``. Every claim verifies the seal (``hmac.compare_digest``) before it
trusts a byte, and decodes a fresh copy. It is a **tripwire against the server's own
bugs**, not a security boundary:

- it catches an entry put in the store by anything but ``issue``, one sealed by
  another store or process, one changed after it was sealed (an aliasing bug, a
  stray write), and it means nothing done to a decoded plan reaches the stored one;
  all of these are refused (``plan_integrity``) and the entry discarded;
- it does not stop code running in this process: anything that can write the store
  can also use the key, and the run state (state, items done, ops, results) sits
  outside the seal. What keeps a plan from running twice is that state's own
  transitions, made only here under the lock (``finished`` is never left), not the
  seal. A debugger attached to the process is outside what an MCP server can defend.

**Bounds and lifetime.** At most 64 plans of 64 KiB. When full, the oldest
``issued`` plan is evicted, leaving a tombstone; ``running``, ``partly`` and
``finished`` ones never are, and if all 64 are, ``issue`` refuses
(``plan_store_full``). A plan is usable for 15 minutes; then a content-free
tombstone remembers it for 45 more, so a late call is told "expired", "evicted" or
"already carried out" rather than "unknown". At most 256 tombstones. Every access
prunes first, in the same locked block, so no call ever sees an expired plan. Expiry
reads the wall clock: setting it back lengthens a plan's life. The monotonic clock
would be worse, since it stops while a Mac sleeps.

**Run state.** A claim moves a plan to ``running`` atomically under a lock (MCP
serves requests concurrently, over stdio too, and sync handlers run on threads),
and ``Claim.release`` in the act tool's ``finally`` moves it back: to its earlier
state after a refusal that wrote nothing, to ``partly`` after any write that did
not finish, or to ``finished``. Per item: ``pending``, ``in_flight`` (marked just
before a call that can email someone) and ``done``. A rerun reports an
``in_flight`` item as ``unknown_outcome`` and never sends it again.
"""

from __future__ import annotations

import itertools
import json
import logging
import os
import threading
import weakref
from collections import OrderedDict
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from typing import Any

from outlook_mcp.errors import PlanRefusedError
from outlook_mcp.intents import keys, plans, receipts, shapes
from outlook_mcp.intents.says import check_summary
from outlook_mcp.validation import sanitize_output

logger = logging.getLogger(__name__)

MAX_ENTRIES = 64
MAX_TOMBSTONES = 256
TOMBSTONE_TTL = timedelta(minutes=45)
# A run that never released (a bug, or a call stuck past every timeout) stops holding
# its slot this long after its plan expired; its tombstone says it was partly done.
ABANDONED_AFTER = timedelta(minutes=15)

ISSUED, RUNNING, PARTLY, FINISHED = "issued", "running", "partly", "finished"
# Per item. SKIPPED is final: a run that wrote anything keeps its skips, so a rerun
# never does what the person excluded.
PENDING, IN_FLIGHT, DONE, SKIPPED = "pending", "in_flight", "done", "skipped"
_EARLIER = {DONE: "already_done", IN_FLIGHT: "unknown_outcome", SKIPPED: "skipped_by_request"}

# ItemResult.status (§5.10). The first five end an item; the others leave it to a rerun.
ITEM_STATUSES = (
    "done",
    "already_done",
    "already_so",
    "gone",
    "skipped_by_request",
    "failed",
    "not_attempted",
    "unknown_outcome",
)
_RESULT_KEYS = frozenset({"index", "ref", "status", "code", "message"})
_UNFINISHED = frozenset({"failed", "not_attempted"})
_NOT_CARRIED_OUT = _UNFINISHED | {"unknown_outcome"}


def _now() -> datetime:
    return datetime.now(timezone.utc)


def _at(moment: datetime) -> str:
    return moment.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")


@dataclass
class _Entry:
    plan_id: str
    kind: str
    blob: bytes = field(repr=False)
    mac: bytes = field(repr=False)
    made: datetime
    expires: datetime
    order: int
    units: list[str]
    state: str = ISSUED
    ops: list[dict] = field(default_factory=list, repr=False)
    # `cannot_undo` entries (§6.1) the runs recorded: a rule's "may already have acted".
    cannot: list[dict] = field(default_factory=list, repr=False)
    finished_at: datetime | None = None
    outcome: str | None = None
    results: list[dict] | None = field(default=None, repr=False)
    receipts: list[dict] | None = field(default=None, repr=False)
    # What an item's event held when a run first read it as planned: a digest, no content.
    seen: dict[int, str] = field(default_factory=dict, repr=False)


@dataclass(frozen=True)
class Tombstone:
    """What is left of a plan after it expired or was evicted: no content at all."""

    plan_id: str
    kind: str
    state: str
    made: datetime
    finished_at: datetime | None
    evicted: bool
    until: datetime


@dataclass(frozen=True)
class Replay:
    """A finished plan called again with the same summary: the stored outcome, and
    nothing done (§5.6). A client that timed out or lost the reply gets its receipt."""

    outcome: str
    items: list[dict]
    receipts: list[dict] | None


def item_result(
    number: int,
    ref: str | None,
    status: str,
    *,
    code: str | None = None,
    message: str | None = None,
) -> dict:
    """One ``ItemResult`` (§5.10). ``number`` is the item's number in the plan, from 1:
    the number ``skip`` takes. ``message`` is Graph's text, sanitized and cut."""
    if isinstance(number, bool) or not isinstance(number, int) or number < 1:
        raise ValueError("an item number counts from 1")
    if status not in ITEM_STATUSES:
        raise ValueError(f"unknown item status {status!r}")
    if ref is not None:
        shapes.check_id(ref, "ref")
    if code is not None:
        shapes.check_plain(code, "code", 120)
    return {
        "index": number,
        "ref": ref,
        "status": status,
        "code": code,
        "message": None if message is None else sanitize_output(message)[:300],
    }


def outcome_of(results: Iterable[Mapping[str, Any]]) -> str:
    """``carried_out``, or ``partly_carried_out`` when any item failed, wasn't tried, or
    has an unknown outcome."""
    statuses = {result["status"] for result in results}
    return "partly_carried_out" if statuses & _NOT_CARRIED_OUT else "carried_out"


class PlanStore:
    """The store. ``STORE`` is the process's one; tests make their own with a clock."""

    def __init__(
        self,
        *,
        clock: Callable[[], datetime] | None = None,
        key: keys.ProcessKey | None = None,
        max_entries: int = MAX_ENTRIES,
        max_tombstones: int = MAX_TOMBSTONES,
    ) -> None:
        self._clock = clock or _now
        self._sealer = key or keys.ProcessKey()
        self._max_entries = max_entries
        self._max_tombstones = max_tombstones
        self._clear()
        _STORES.add(self)

    def _reset(self) -> None:
        """After a fork: a new key and an empty store."""
        self._sealer.rekey()
        self._clear()

    def _seal(self, plan_id: str, blob: bytes) -> bytes:
        return self._sealer.mac(keys.PLAN_SEAL, plan_id.encode("ascii"), blob)

    def _clear(self) -> None:
        self._lock = threading.RLock()
        self._entries: dict[str, _Entry] = {}
        self._tombstones: OrderedDict[str, Tombstone] = OrderedDict()
        self._order = itertools.count()

    def __repr__(self) -> str:
        return f"<PlanStore: {len(self._entries)} plans, {len(self._tombstones)} tombstones>"

    def __getstate__(self) -> Any:
        raise TypeError("the plan store never leaves this process")

    # ── Pruning, eviction and tombstones ──────────────────────────────────

    def _bury(self, entry: _Entry, *, evicted: bool) -> None:
        del self._entries[entry.plan_id]
        state = PARTLY if entry.state == RUNNING else entry.state
        self._tombstones[entry.plan_id] = Tombstone(
            plan_id=entry.plan_id,
            kind=entry.kind,
            state=state,
            made=entry.made,
            finished_at=entry.finished_at,
            evicted=evicted,
            until=entry.expires + TOMBSTONE_TTL,
        )
        self._tombstones.move_to_end(entry.plan_id)
        while len(self._tombstones) > self._max_tombstones:
            self._tombstones.popitem(last=False)

    def _prune(self, now: datetime) -> None:
        for entry in list(self._entries.values()):
            if now < entry.expires:
                continue
            if entry.state == RUNNING and now < entry.expires + ABANDONED_AFTER:
                continue
            self._bury(entry, evicted=False)
        for plan_id, tomb in list(self._tombstones.items()):
            if now >= tomb.until:
                del self._tombstones[plan_id]

    def _evict(self) -> None:
        waiting = [e for e in self._entries.values() if e.state == ISSUED]
        if not waiting:
            raise PlanRefusedError("plan_store_full")
        self._bury(min(waiting, key=lambda e: (e.made, e.order)), evicted=True)

    def prune(self) -> None:
        with self._lock:
            self._prune(self._clock())

    def __len__(self) -> int:
        with self._lock:
            self._prune(self._clock())
            return len(self._entries)

    def tombstone_count(self) -> int:
        with self._lock:
            self._prune(self._clock())
            return len(self._tombstones)

    def tombstone(self, plan_id: str) -> Tombstone | None:
        with self._lock:
            self._prune(self._clock())
            return self._tombstones.get(plan_id)

    def state_of(self, plan_id: str) -> str | None:
        """A stored plan's run state, or ``None``: no content, for diagnostics and tests."""
        with self._lock:
            self._prune(self._clock())
            entry = self._entries.get(plan_id)
            return entry.state if entry else None

    # ── Issue ─────────────────────────────────────────────────────────────

    def issue(self, plan: Mapping[str, Any]) -> dict:
        """Store a plan a plan tool built; return the preview: exactly what was stored.

        The plan is checked in full first (``plans.validate_plan``): a blocked plan, or
        one that breaks any rule, is never stored; nor is one this version can't carry
        out on its route (``plan_not_built``, §12.8).
        """
        with self._lock:
            now = self._clock()
            self._prune(now)
            plans.validate_plan(plan)
            plans.check_built(plan)
            plan_id = plan["plan_id"]
            if plan_id in self._entries or plan_id in self._tombstones:
                raise ValueError("this plan_id was already issued")
            made = shapes.check_utc(plan["made"], "made")
            expires = made + plans.PLAN_TTL
            if not made <= now + timedelta(seconds=1) or now >= expires:
                raise ValueError("a plan is stored when it is made, not later")
            # Insertion order kept, so the preview reads header first; the size is the
            # same as the canonical form's.
            blob = json.dumps(
                plan, ensure_ascii=False, separators=(",", ":"), allow_nan=False
            ).encode("utf-8")
            if len(self._entries) >= self._max_entries:
                self._evict()
            self._entries[plan_id] = _Entry(
                plan_id=plan_id,
                kind=plan["type"],
                blob=blob,
                mac=self._seal(plan_id, blob),
                made=made,
                expires=expires,
                order=next(self._order),
                units=[PENDING] * plans.item_count(plan),
            )
            return json.loads(blob)

    # ── Claim ─────────────────────────────────────────────────────────────

    def _missing(self, plan_id: object) -> PlanRefusedError:
        tomb = self._tombstones.get(plan_id) if shapes.is_plan_id(plan_id) else None
        if tomb is None:
            return PlanRefusedError("plan_unknown")
        if tomb.evicted:
            return PlanRefusedError("plan_evicted")
        if tomb.state == FINISHED:
            return PlanRefusedError("plan_finished", at=_at(tomb.finished_at or tomb.made))
        return PlanRefusedError(
            "plan_expired",
            partly=tomb.state == PARTLY,
            at=_at(tomb.made + plans.PLAN_TTL),
            plan_tool=plans.PLAN_TOOLS[tomb.kind],
        )

    def _discard(self, entry: _Entry) -> PlanRefusedError:
        del self._entries[entry.plan_id]
        logger.warning("A stored plan failed its integrity check and was discarded.")
        return PlanRefusedError("plan_integrity")

    def claim(
        self,
        plan_id: object,
        *,
        tool: str,
        summary: object,
        account: str | None,
        skip: object = None,
    ) -> Claim | Replay:
        """§5.10 steps 1 and 2, in one locked block with no ``await``.

        Prune; find the plan (or say why not); verify its seal; refuse it if running,
        expired or made for another sign-in; recompute ``says`` and refuse any other
        ``summary``; recompute the route and refuse the wrong act tool; check ``skip``.
        Then claim it, and compute ``needs`` for the gates. A finished plan with the
        same summary gives a ``Replay`` and nothing is claimed. Any refusal leaves the
        plan as it was.
        """
        tool_route = plans.ROUTE_OF_TOOL.get(tool)
        if tool_route is None:
            raise ValueError(f"{tool!r} is not an act tool that carries out plans")
        with self._lock:
            now = self._clock()
            self._prune(now)
            entry = self._entries.get(plan_id) if shapes.is_plan_id(plan_id) else None
            if entry is None:
                raise self._missing(plan_id)
            if entry.plan_id != plan_id or not self._sealer.verify(
                keys.PLAN_SEAL, entry.mac, plan_id.encode("ascii"), entry.blob
            ):
                raise self._discard(entry)
            plan = json.loads(entry.blob)
            if plan.get("plan_id") != plan_id:
                raise self._discard(entry)
            if entry.state == RUNNING:
                raise PlanRefusedError("plan_running")
            # The sealed expiry, as well as the entry's own copy of it.
            if now >= min(entry.expires, shapes.check_utc(plan["expires"], "expires")):
                self._bury(entry, evicted=False)
                raise self._missing(plan_id)
            partly = entry.state == PARTLY
            if not isinstance(account, str) or account.strip().casefold() != plan["account"]:
                raise PlanRefusedError("plan_account", partly=partly)
            # Before anything reads the plan by its type: one this version can't carry
            # out, an unknown type included, is refused, however it got here (§12.8).
            plans.check_built(plan)
            says = plans.summarize(plan)
            if says != plan["says"]:
                # The server can no longer reproduce what the person was shown.
                raise self._discard(entry)
            if entry.state == FINISHED:
                try:
                    check_summary(summary, says)
                except PlanRefusedError:
                    raise PlanRefusedError(
                        "plan_finished", at=_at(entry.finished_at or entry.made)
                    ) from None
                plans.check_route(plan, tool)
                return Replay(
                    outcome=entry.outcome or "carried_out",
                    items=json.loads(json.dumps(entry.results or [])),
                    receipts=json.loads(json.dumps(entry.receipts)) if entry.receipts else None,
                )
            try:
                check_summary(summary, says)
                plans.check_route(plan, tool)
            except PlanRefusedError as refusal:
                # Say that part of a partly-run plan was already carried out.
                raise refusal.again(partly=partly) from None
            lasting = plans.skippable(plan) < len(entry.units)
            skipped = plans.parse_skip(skip, plans.skippable(plan), lasting=lasting)
            needs = plans.needs(plan)
            prior, entry.state = entry.state, RUNNING
            return Claim(
                self, entry, plan, says=says, needs=needs, skip=skipped, tool=tool, prior=prior
            )


class Claim:
    """One act call's hold on a plan, from ``claim`` until ``release``.

    Use it as a context manager, or call ``release`` in a ``finally``: that is what
    puts the plan back, including on ``CancelledError`` (a client timeout).
    """

    def __init__(
        self,
        store: PlanStore,
        entry: _Entry,
        plan: dict,
        *,
        says: list[str],
        needs: list[dict],
        skip: frozenset[int],
        tool: str,
        prior: str,
    ) -> None:
        self.plan = plan
        self.says = says
        self.needs = needs
        self.needs_settings = plans.needs_settings(plan)
        self.skip = skip
        self.tool = tool
        self._store = store
        self._entry = entry
        self._prior = prior
        self._open = True
        self._wrote = False
        self._finished = False
        # What a run tells the agent beyond its items (a rule that may never run, say):
        # server words, added to the answer's `understood`; never stored.
        self.notes: dict[str, str] = {}

    @property
    def plan_id(self) -> str:
        return self._entry.plan_id

    @property
    def partly(self) -> bool:
        """Whether an earlier call carried out part of this plan: a refusal of this call
        must not say nothing was done (§11.1)."""
        return self._prior == PARTLY

    def __enter__(self) -> Claim:
        return self

    def __exit__(self, *exc: object) -> None:
        self.release()

    def _holding(self) -> None:
        if not self._open:
            raise RuntimeError("this claim was released")

    def todo(self) -> list[int]:
        """Indexes still to run: pending, and not skipped."""
        with self._store._lock:
            return [
                i for i, s in enumerate(self._entry.units) if s == PENDING and i not in self.skip
            ]

    def earlier(self) -> dict[int, str]:
        """What earlier runs left: ``already_done``; ``unknown_outcome`` for an item that
        was in flight when a run was cut short (never sent again); ``skipped_by_request``
        for one an earlier run skipped (never run later)."""
        with self._store._lock:
            return {i: _EARLIER[s] for i, s in enumerate(self._entry.units) if s != PENDING}

    def now(self) -> datetime:
        """The time as the store tells it, at the moment of asking."""
        return self._store._clock()

    def saw(self, index: int, digest: str) -> None:
        """Keep what an item read as, for a later run of this plan (``seen``)."""
        with self._store._lock:
            self._holding()
            self._entry.seen[index] = digest

    def seen(self, index: int) -> str | None:
        with self._store._lock:
            return self._entry.seen.get(index)

    def check_live_route(self, live: plans.LiveFacts) -> None:
        """§5.10 step 4: refuse when live state makes the route stricter than this tool's."""
        plans.check_live_route(self.plan, self.tool, live)

    def _set(self, index: int, state: str, allowed: tuple[str, ...]) -> None:
        with self._store._lock:
            self._holding()
            units = self._entry.units
            if index in self.skip or not 0 <= index < len(units) or units[index] not in allowed:
                raise ValueError(f"item {index + 1} is not one this run may change")
            units[index] = state

    def start(self, index: int) -> None:
        """Mark an item in flight, just before any write to it. If the run is cut short
        here, a rerun reports it ``unknown_outcome`` and never writes it again."""
        self._set(index, IN_FLIGHT, (PENDING,))
        self._wrote = True

    def failed(self, index: int) -> None:
        """A call that failed definitely (a 4xx): the item may be tried again."""
        self._set(index, PENDING, (PENDING, IN_FLIGHT))

    def done(
        self,
        index: int,
        ops: Iterable[Mapping[str, Any]] = (),
        cannot: Iterable[Mapping[str, Any]] = (),
    ) -> None:
        """Mark an item done and record the receipt ops it produced (expanded), and any
        ``cannot_undo`` entries (§6.1) for what no op can reverse."""
        recorded = [dict(op) for op in ops]
        for op in recorded:
            receipts.check_op(op)
        entries = [dict(entry) for entry in cannot]
        for entry in entries:
            if set(entry) != {"what", "ref"} or entry["what"] not in receipts.CANNOT_UNDO.values():
                raise ValueError("a cannot_undo entry is one of the server's fixed texts")
        self._set(index, DONE, (PENDING, IN_FLIGHT))
        with self._store._lock:
            self._entry.ops.extend(recorded)
            self._entry.cannot.extend(entries)
            self._wrote = True

    def ops(self) -> list[dict]:
        """Every op recorded for this plan, across runs, in the order done (§5.5)."""
        with self._store._lock:
            return json.loads(json.dumps(self._entry.ops))

    def cannot(self) -> list[dict]:
        """Every ``cannot_undo`` entry recorded for this plan, across runs."""
        with self._store._lock:
            return json.loads(json.dumps(self._entry.cannot))

    def finish(self, results: list[dict], made: list[dict] | None) -> str:
        """Record the run's ``ItemResult``s and receipts; return the outcome.

        ``finished`` unless an item failed or wasn't tried, which leaves ``partly``
        for a rerun, or the plan as it was when nothing in it has been done, or may have
        been: a later refusal never says part of it was. A finished plan's outcome and
        receipts are kept until it expires, for a repeat call with the same summary.
        """
        with self._store._lock:
            self._holding()
            if len(results) != len(self._entry.units):
                raise ValueError("finish takes one ItemResult per item")
            for number, result in enumerate(results, 1):
                if not isinstance(result, Mapping) or set(result) != _RESULT_KEYS:
                    raise ValueError(f"result {number} is not an ItemResult")
                if result["index"] != number or result["status"] not in ITEM_STATUSES:
                    raise ValueError(f"result {number} is out of order or has no known status")
            outcome = outcome_of(results)
            unfinished = any(r["status"] in _UNFINISHED for r in results)
            self._keep_skips()
            entry = self._entry
            untouched = not {DONE, IN_FLIGHT} & set(entry.units)
            if unfinished and untouched:
                entry.state = self._prior
            else:
                entry.state = PARTLY if unfinished else FINISHED
            entry.outcome = outcome
            entry.results = json.loads(json.dumps(results))
            entry.receipts = json.loads(json.dumps(made)) if made else None
            if not unfinished:
                entry.finished_at = self._store._clock()
            self._finished = True
            return outcome

    def release(self) -> None:
        """Put the plan back. Idempotent; call it in a ``finally``."""
        with self._store._lock:
            if not self._open:
                return
            self._open = False
            if not self._finished:
                if self._wrote:
                    self._keep_skips()
                self._entry.state = PARTLY if self._wrote else self._prior

    def _keep_skips(self) -> None:
        """This run did something, or said what it left out: its skips become final for
        every later run."""
        for index in self.skip:
            if self._entry.units[index] == PENDING:
                self._entry.units[index] = SKIPPED


# Every store in the process, so a forked child can reset them all.
_STORES: weakref.WeakSet[PlanStore] = weakref.WeakSet()


def _after_fork_in_child() -> None:
    """A forked child draws new keys and starts empty: no plan crosses a fork."""
    for plan_store in list(_STORES):
        plan_store._reset()


if hasattr(os, "register_at_fork"):
    os.register_at_fork(after_in_child=_after_fork_in_child)

# The process's store, sealed with the process key. Module level, not the lifespan
# context, so it doesn't depend on how the SDK enters the lifespan per request: a plan
# made in one stateless HTTP request is carried out in another (§5.5).
STORE = PlanStore(key=keys.PROCESS_KEY)
