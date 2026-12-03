"""Calendars, events, contacts and To Do tasks for ``outlook_schedule`` and ``outlook_undo``.

Graph-shaped JSON over ``FakeGraph``, added to the tidy mailbox's routes, so one fake
answers everything an undo can touch: messages and folders (``TidyMailbox``), events
on the user's calendars, contacts and To Do tasks. The fake answers what the tools
send: the calendar listing (the SDK's, for ``calendar_resolver``), the key and marker
``$filter`` on a calendar's events, the calendar view, an event's calendar, a create,
a PATCH and a DELETE honouring ``If-Match``, and a message by id. Every change to an
item gives it a new etag, as Graph's change key does. It proves logic; what Graph does
with the queries is the live guards' job (``test_live_intent_schedule_undo.py``).
"""

from __future__ import annotations

import itertools
import re
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone

from tests.intent_fakes import FakeGraph, error, page
from tests.intent_tidy_fakes import ACCOUNT, NOW, TidyMailbox

PRIMARY = "AAMkCalPrimary"
KIDS = "AAMkCalKids"
SHARED = "AAMkCalShared"
TASK_LIST = "AAMkListTasks"
_PROPERTY = re.compile(r"ep/id eq '([^']+)' and ep/value eq '((?:[^']|'')*)'")


def utc(minutes: float) -> str:
    """A Graph UTC wall time, ``minutes`` after NOW."""
    return (NOW + timedelta(minutes=minutes)).strftime("%Y-%m-%dT%H:%M:%S.0000000")


def calendar(cal_id: str, name: str, *, owner: str = ACCOUNT, default: bool = False) -> dict:
    return {
        "id": cal_id,
        "name": name,
        "isDefaultCalendar": default,
        "canEdit": True,
        "owner": {"name": "Owner", "address": owner},
    }


@dataclass
class OwnBox(TidyMailbox):
    """The tidy mailbox, plus calendars, events, contacts and tasks."""

    calendars: dict[str, dict] = field(
        default_factory=lambda: {
            PRIMARY: calendar(PRIMARY, "Calendar", default=True),
            KIDS: calendar(KIDS, "Kids"),
            SHARED: calendar(SHARED, "Team", owner="boss@example.com"),
        }
    )
    events: dict[str, dict] = field(default_factory=dict)
    contacts: dict[str, dict] = field(default_factory=dict)
    tasks: dict[str, dict] = field(default_factory=dict)
    posted: list = field(default_factory=list)
    # Requests by (method, path) to answer with (status, body) instead, once each.
    fail: dict[tuple[str, str], tuple[int, dict]] = field(default_factory=dict)
    _counter: itertools.count = field(default_factory=lambda: itertools.count(1))

    # ── Building ────────────────────────────────────────────────────────

    def etag(self) -> str:
        return f'W/"CQAAABYAAA{next(self._counter):04d}"'

    def event(
        self,
        n: int,
        *,
        subject: str = "Dentist",
        start: float = 120,
        minutes: float = 60,
        cal: str = PRIMARY,
        attendees: tuple[str, ...] = (),
        key: str | None = None,
        marker: str | None = None,
        show_as: str = "busy",
        kind: str = "singleInstance",
        organizer: bool = True,
        cancelled: bool = False,
        location: str = "",
    ) -> dict:
        props = {}
        if key is not None:
            props["String {51f1f359-76ee-427e-ac52-22691bf5b2f8} Name EventKey"] = key
        if marker is not None:
            props["String {51f1f359-76ee-427e-ac52-22691bf5b2f8} Name IntentPlan"] = marker
        row = {
            "id": f"AAMkEvent{n:03d}",
            "@odata.etag": self.etag(),
            "subject": subject,
            "start": {"dateTime": utc(start), "timeZone": "UTC"},
            "end": {"dateTime": utc(start + minutes), "timeZone": "UTC"},
            "originalStartTimeZone": "Pacific Standard Time",
            "originalEndTimeZone": "Pacific Standard Time",
            "location": {"displayName": location},
            "showAs": show_as,
            "attendees": [{"emailAddress": {"address": a}, "type": "required"} for a in attendees],
            "isOrganizer": organizer,
            "organizer": {"emailAddress": {"address": ACCOUNT if organizer else "x@example.com"}},
            "type": kind,
            "seriesMasterId": None,
            "isCancelled": cancelled,
            "isAllDay": False,
            "body": {"contentType": "text", "content": ""},
            "_calendar": cal,
            "_props": props,
        }
        self.events[row["id"]] = row
        return row

    def contact(self, n: int, *, name: str = "Ann Lee", **fields) -> dict:
        row = {
            "id": f"AAMkContact{n:03d}",
            "@odata.etag": self.etag(),
            "displayName": name,
            "givenName": name.split()[0],
            "surname": name.split()[-1],
            **fields,
        }
        self.contacts[row["id"]] = row
        return row

    def task(self, n: int, *, title: str = "Send the invoice") -> dict:
        row = {"id": f"AAMkTask{n:03d}", "@odata.etag": self.etag(), "title": title}
        self.tasks[row["id"]] = row
        return row

    def draft(self, n: int, *, subject: str = "Re: lunch", folder: str = "drafts-id") -> dict:
        row = {
            "id": f"AAMkDraft{n:03d}",
            "@odata.etag": self.etag(),
            "subject": subject,
            "isDraft": True,
            "isRead": True,
            "categories": [],
            "flag": {"flagStatus": "notFlagged"},
            "parentFolderId": folder,
            "receivedDateTime": "2026-12-03T16:00:00Z",
            "from": {"emailAddress": {"address": ACCOUNT}},
        }
        self.messages.append(row)
        return row

    # ── The fake ────────────────────────────────────────────────────────

    def fake(self) -> FakeGraph:
        graph = super().fake()
        graph.on(r"/me/messages/([^/]+)", self._get_message)
        graph.on(r"/me/messages/([^/]+)/move", self._move_etag, method="POST")
        graph.on(r"/me/messages/([^/]+)", self._patch_etag, method="PATCH")
        graph.on(r"/me/calendars", self._calendars)
        graph.on(r"/me/calendar", lambda s, m: self._default())
        graph.on(r"/me/calendars/([^/]+)", self._calendar)
        graph.on(r"/me/events", self._list_events)
        graph.on(r"/me/calendars/([^/]+)/events", self._list_events)
        graph.on(r"/me/calendarView", self._view)
        graph.on(r"/me/calendars/([^/]+)/calendarView", self._view)
        graph.on(r"/me/events", self._create, method="POST")
        graph.on(r"/me/calendars/([^/]+)/events", self._create, method="POST")
        graph.on(r"/me/events/([^/]+)", self._get_event)
        graph.on(r"/me/events/([^/]+)/calendar", self._event_calendar)
        graph.on(r"/me/events/([^/]+)", self._patch_event, method="PATCH")
        graph.on(r"/me/events/([^/]+)", self._delete_event, method="DELETE")
        graph.on(r"/me/contacts/([^/]+)", self._get_contact)
        graph.on(r"/me/contacts/([^/]+)", self._patch_contact, method="PATCH")
        graph.on(r"/me/contacts/([^/]+)", self._delete_contact, method="DELETE")
        graph.on(r"/me/todo/lists/([^/]+)/tasks/([^/]+)", self._get_task)
        graph.on(r"/me/todo/lists/([^/]+)/tasks/([^/]+)", self._delete_task, method="DELETE")
        return graph

    def _failing(self, seen):
        return self.fail.pop((seen.method, seen.path), None)

    def _get_message(self, seen, match):
        row = self.by_id(match.group(1))
        return dict(row) if row else error(404, "ErrorItemNotFound")

    def _move_etag(self, seen, match):
        if failed := self._failing(seen):
            return failed
        answer = self._move(seen, match)
        row = self.by_id(match.group(1))
        if isinstance(answer, tuple) and answer[0] < 300 and row is not None:
            row["@odata.etag"] = self.etag()
            return 201, dict(row)
        return answer

    def _patch_etag(self, seen, match):
        if failed := self._failing(seen):
            return failed
        answer = self._patch(seen, match)
        row = self.by_id(match.group(1))
        if row is not None and isinstance(answer, dict):
            row["@odata.etag"] = self.etag()
            return dict(row)
        return answer

    # Calendars

    def _sdk_calendar(self, row: dict) -> dict:
        return {k: v for k, v in row.items()}

    def _calendars(self, seen, match):
        return page([self._sdk_calendar(c) for c in self.calendars.values()])

    def _default(self):
        return next(c for c in self.calendars.values() if c["isDefaultCalendar"])

    def _calendar(self, seen, match):
        row = self.calendars.get(match.group(1))
        return dict(row) if row else error(404, "ErrorItemNotFound")

    # Events

    def _shown(self, row: dict) -> dict:
        return {k: v for k, v in row.items() if not k.startswith("_")}

    def _on(self, match) -> str:
        groups = match.groups()
        return groups[0] if groups else PRIMARY

    def _list_events(self, seen, match):
        cal = self._on(match)
        rows = [e for e in self.events.values() if e["_calendar"] == cal]
        found = _PROPERTY.search(seen.params.get("$filter") or "")
        if found:
            prop, value = found.group(1), found.group(2).replace("''", "'")
            rows = [e for e in rows if e["_props"].get(prop) == value]
        top = int(seen.params.get("$top") or 10)
        return page([self._shown(e) for e in rows[:top]])

    def _view(self, seen, match):
        cal = self._on(match)
        start = _parse(seen.params["startDateTime"])
        end = _parse(seen.params["endDateTime"])
        rows = [
            e
            for e in self.events.values()
            if e["_calendar"] == cal
            and _parse(e["start"]["dateTime"]) < end
            and _parse(e["end"]["dateTime"]) > start
        ]
        top = int(seen.params.get("$top") or 10)
        return page([self._shown(e) for e in rows[:top]])

    def _create(self, seen, match):
        self.posted.append(seen)
        if failed := self._failing(seen):
            return failed
        body = seen.body
        n = 900 + len(self.events)
        row = self.event(
            n,
            subject=body["subject"],
            cal=self._on(match),
            show_as=body.get("showAs", "busy"),
            location=(body.get("location") or {}).get("displayName", ""),
        )
        row["start"] = body["start"]
        row["end"] = body["end"]
        row["_props"] = {p["id"]: p["value"] for p in body.get("singleValueExtendedProperties", [])}
        row["attendees"] = list(body.get("attendees") or [])
        return 201, self._shown(row)

    def _get_event(self, seen, match):
        row = self.events.get(match.group(1))
        return self._shown(row) if row else error(404, "ErrorItemNotFound")

    def _event_calendar(self, seen, match):
        row = self.events.get(match.group(1))
        if row is None:
            return error(404, "ErrorItemNotFound")
        return dict(self.calendars[row["_calendar"]])

    def _stale(self, seen, row) -> bool:
        wanted = seen.headers.get("if-match")
        return wanted is not None and wanted != row["@odata.etag"]

    def _patch_event(self, seen, match):
        self.writes.append(seen)
        if failed := self._failing(seen):
            return failed
        row = self.events.get(match.group(1))
        if row is None:
            return error(404, "ErrorItemNotFound")
        if self._stale(seen, row):
            return error(412, "ErrorIrresolvableConflict")
        for key, value in seen.body.items():
            row[key] = value
        row["@odata.etag"] = self.etag()
        return self._shown(row)

    def _delete_event(self, seen, match):
        self.writes.append(seen)
        if failed := self._failing(seen):
            return failed
        row = self.events.get(match.group(1))
        if row is None:
            return error(404, "ErrorItemNotFound")
        if self._stale(seen, row):
            return error(412, "ErrorIrresolvableConflict")
        del self.events[row["id"]]
        return 204, None

    # Contacts and tasks

    def _get_contact(self, seen, match):
        row = self.contacts.get(match.group(1))
        return dict(row) if row else error(404, "ErrorItemNotFound")

    def _patch_contact(self, seen, match):
        self.writes.append(seen)
        row = self.contacts.get(match.group(1))
        if row is None:
            return error(404, "ErrorItemNotFound")
        if self._stale(seen, row):
            return error(412, "ErrorIrresolvableConflict")
        row.update(seen.body)
        row["@odata.etag"] = self.etag()
        return dict(row)

    def _delete_contact(self, seen, match):
        self.writes.append(seen)
        row = self.contacts.get(match.group(1))
        if row is None:
            return error(404, "ErrorItemNotFound")
        if self._stale(seen, row):
            return error(412, "ErrorIrresolvableConflict")
        del self.contacts[row["id"]]
        return 204, None

    def _get_task(self, seen, match):
        row = self.tasks.get(match.group(2))
        return dict(row) if row and match.group(1) == TASK_LIST else error(404, "ErrorItemNotFound")

    def _delete_task(self, seen, match):
        self.writes.append(seen)
        row = self.tasks.get(match.group(2))
        if row is None or match.group(1) != TASK_LIST:
            return error(404, "ErrorItemNotFound")
        del self.tasks[row["id"]]
        return 204, None


def _parse(value: str) -> datetime:
    text = value.rstrip("Z")
    if "." in text:
        text = text.split(".")[0]
    return datetime.strptime(text, "%Y-%m-%dT%H:%M:%S").replace(tzinfo=timezone.utc)
