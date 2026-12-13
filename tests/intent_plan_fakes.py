"""Plans for the plan machinery's tests, in the shapes of contracts §5.3 and §5.4.

The plan types themselves (their tools, summaries and strict shapes) land in later
steps. Until then these tests register a stand-in summarizer for each type
(``register_kinds``): pure over the items, with one «…» slot per event, so the
machinery around it (route, needs, the store, the summary check) is tested on the
real item shapes.
"""

from __future__ import annotations

from datetime import datetime, timedelta, timezone

from outlook_mcp.intents import plans, shapes
from outlook_mcp.intents.says import slot_line

ACCOUNT = "owner@example.com"
ZONE = "America/Los_Angeles"
NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)
MARK = "MARKER-ʘ-other people's words"


def at(minutes: int) -> datetime:
    return NOW + timedelta(minutes=minutes)


def when(minutes: int) -> dict:
    return shapes.when_at(at(minutes), ZONE)


def who(address: str, known: bool = True) -> dict:
    return shapes.who(address, known=known)


def event_ref(
    n: int = 1,
    *,
    attendees: tuple[str, ...] = (),
    is_organizer: bool = True,
    own_calendar: bool = True,
    subject: str = "Dinner",
    organizer: str = ACCOUNT,
) -> dict:
    return shapes.event_ref(
        id=f"AAMkEvent{n}",
        etag=f'W/"CQAAABYAAAA{n}"',
        series_master_id=None,
        type="singleInstance",
        is_organizer=is_organizer,
        own_calendar=own_calendar,
        start=when(60 * n),
        end=when(60 * n + 30),
        organizer=who(organizer),
        attendees=list(attendees),
        subject=subject,
    )


def schedule_item(*, attendees=(), own_calendar=True, notify=None) -> dict:
    return {
        "op": "create",
        "calendar_id": None,
        "own_calendar": own_calendar,
        "fields": {
            "agent_wrote": {"subject": "Dentist", "location": None, "body": None},
            "start": when(120),
            "end": when(180),
            "online": False,
            "recurrence": None,
            "show_as": "busy",
            "key": None,
        },
        "attendees": [who(a) for a in attendees],
        "marker": None,  # filled by make(), which knows the plan id
        "from_message_id": None,
        "availability": "others_unknown" if attendees else "no_attendees",
        "conflicts": [],
        "notify": list(attendees if notify is None else notify),
    }


def meeting_item(
    *,
    role="organizer",
    action="update",
    attendees=(),
    notify=(),
    send_response=False,
    own_calendar=True,
    subject="Dinner",
    n=1,
) -> dict:
    return {
        "event": event_ref(
            n,
            attendees=attendees,
            is_organizer=role == "organizer",
            own_calendar=own_calendar,
            subject=subject,
        ),
        "scope": "occurrence",
        "role": role,
        "action": action,
        "before": {"start": when(60), "end": when(90)},
        "after": {"start": when(120), "end": when(150)},
        "attendees_added": [],
        "attendees_removed": [],
        "notify": list(notify),
        "send_response": send_response,
        "agent_wrote": {"note": None},
        "proposed": None,
    }


def clear_item(*, role="organizer", action="delete", attendees=(), notify=(), send=False, n=1):
    return {
        "event": event_ref(n, attendees=attendees, is_organizer=role == "organizer"),
        "role": role,
        "action": action,
        "notify": list(notify),
        "send_response": send,
    }


def invite_item(*, send_response: bool, n: int = 1, own_calendar: bool = True) -> dict:
    return {
        "event": event_ref(
            n,
            attendees=(ACCOUNT, "host@example.com"),
            is_organizer=False,
            own_calendar=own_calendar,
            organizer="host@example.com",
        ),
        "organizer": who("host@example.com"),
        "answer": "accept",
        "send_response": send_response,
        "clashes_with": [],
    }


def reverse_op(op: str = "move_back", kind: str = "message", **extra) -> dict:
    base = {
        "op": op,
        "kind": kind,
        "id": "AAMkMessage1",
        "parent": None,
        "set": {},
        "expect": {},
        "live": {},
    }
    if op == "move_back":
        base.update(from_folder="AAMkArchive", to_folder="AAMkInbox")
    base.update(extra)
    return base


TIDY_FIELDS = {"action": "archive", "from_now_on": None}


def summarize(plan: dict) -> list[str]:
    """The stand-in summary: one count line, then one slot line per event."""
    units = plans.units(plan)
    lines = [f"{plan['type']}: {len(units)} item(s), route {plan['route']}"]
    for item in units:
        event = item.get("event") if isinstance(item, dict) else None
        if event:
            lines.append(slot_line("Event ", event["others_wrote"].get("subject")))
    return lines[: plans.SAYS_MAX_LINES]


def check(plan: dict) -> None:
    """The stand-in for a plan type's own strict check: the shared checks only."""


# This version's own table of the plan types it carries out per route (§12.8), kept
# before any test stands in for every type.
SHIPPED_BUILT = dict(plans.BUILT)


def register_kinds(monkeypatch) -> None:
    """Every type gets the stand-in summarizer, and counts as built on both routes: what
    these tests exercise is the machinery around a type (route, needs, the store, the
    summary check), not which types this version carries out (``SHIPPED_BUILT``)."""
    for kind in plans.PLAN_TYPES:
        monkeypatch.setitem(plans.KINDS, kind, plans.PlanKind(summarize=summarize, check=check))
    monkeypatch.setattr(
        plans, "BUILT", {route: frozenset(plans.PLAN_TYPES) for route in shapes.ROUTES}
    )


def make(
    kind: str = "clear_time",
    items: list | None = None,
    *,
    plan_id: str | None = None,
    made: datetime = NOW,
    account: str = ACCOUNT,
    **fields,
) -> dict:
    if kind == "tidy":
        fields = {**TIDY_FIELDS, **fields}
        fields.setdefault("ids", [f"AAMkMessage{n}" for n in range(3)])
    elif items is None:
        items = [clear_item()]
    plan_id = plan_id or plans.new_plan_id()
    if kind == "schedule":
        items = [{**item, "marker": plans.plan_marker(plan_id, n)} for n, item in enumerate(items)]
    return plans.make_plan(
        kind,
        plan_id=plan_id,
        account=account,
        zone=ZONE,
        made=made,
        items=items,
        **fields,
    )
