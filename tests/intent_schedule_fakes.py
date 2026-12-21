"""Calendars, events, contacts and To Do tasks for ``outlook_schedule`` and ``outlook_undo``.

Graph-shaped JSON over ``FakeGraph``, added to the tidy mailbox's routes, so one fake
answers everything an undo can touch: messages and folders (``TidyMailbox``), events
on the user's calendars, contacts and To Do tasks. The fake answers what the tools
send: the calendar listing (the SDK's, for ``calendar_resolver``), the key and marker
``$filter`` on a calendar's events, the calendar view (paged), a create,
a PATCH and a DELETE honouring ``If-Match``, a message by id, and Sent Items, listed or
searched, for who the person has written to. Every change to an item gives it a new
etag, as Graph's change key does. An event's calendar is answered as Outlook.com does:
the default one, whichever it is on (probe p60). ``MeetingBox`` adds invitations, series, and the
calls that answer or cancel a meeting. It proves logic; what Graph does with the queries
is the live guards' job (``test_live_intent_schedule_undo.py``, and for meetings the
``live_send`` files ``test_live_intent_change_meeting*.py``).
"""

from __future__ import annotations

import itertools
import re
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from urllib.parse import urlencode
from zoneinfo import ZoneInfo

from outlook_mcp.intents.schedule import zone_of
from tests.intent_fakes import GRAPH, FakeGraph, _paged, error, kql_matches, page
from tests.intent_tidy_fakes import ACCOUNT, NOW, TidyMailbox

PRIMARY = "AAMkCalPrimary"
KIDS = "AAMkCalKids"
SHARED = "AAMkCalShared"
TASK_LIST = "AAMkListTasks"
_PROPERTY = re.compile(r"ep/id eq '([^']+)' and ep/value eq '((?:[^']|'')*)'")


def task_not_in_list() -> tuple[int, dict]:
    """What To Do answers a GET of a task its list doesn't hold, a deleted one included:
    a 400 that names it in the inner code, not a 404 (live, 7a step 5, P-B4; evals
    ``probes/p41_if_match_a.results.md``)."""
    return 400, {
        "error": {
            "code": "invalidRequest",
            "message": "Parent folder specified does not contain a Task with given Id",
            "innerError": {"code": "ParentFolderDoesNotContainTaskWithGivenId"},
        }
    }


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
    # Letters in Sent Items (`intent_fakes.letter`), newest first.
    sent: list[dict] = field(default_factory=list)
    # Requests by (method, path) to answer with (status, body) instead, once each, or to
    # fail with an exception (no answer at all).
    fail: dict[tuple[str, str], tuple | BaseException] = field(default_factory=dict)
    # As `fail`, but the write is made first: its answer is what gets lost.
    lost: dict[tuple[str, str], tuple | BaseException] = field(default_factory=dict)
    # An all-day event is a floating date, read as that date's UTC midnight: how many hours
    # after it the calendar view has it start (8: midnight in Los Angeles).
    midnight: float = 8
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

    def onto(self, row: dict, cal: str) -> None:
        """Move an event, its whole series with it, to another calendar."""
        series = {row["id"], row["seriesMasterId"]} - {None}
        for event in self.events.values():
            if event["id"] in series or event["seriesMasterId"] in series:
                event["_calendar"] = cal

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
        graph.on(r"/me/mailFolders/sentitems/messages", self._sent_items)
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
        return self._raised(self.fail.pop((seen.method, seen.path), None))

    def _answer(self, seen, answer):
        """A write's own answer, or the one that got lost on the way (``lost``)."""
        return self._raised(self.lost.pop((seen.method, seen.path), None)) or answer

    def _raised(self, answer):
        if isinstance(answer, BaseException):
            raise answer
        return answer

    def _sent_items(self, seen, match):
        rows = self.sent
        if seen.search:
            rows = [r for r in rows if kql_matches(seen.search, r)]
        return page(rows[: int(seen.params.get("$top") or 10)])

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
        """The calendar view, with events that only touch the window too: Graph gave one
        ending exactly at the window's start (7a eval, B032). The end is taken the same
        way, which only leaves the plan more to filter."""
        if failed := self._failing(seen):
            return failed
        cal = self._on(match)
        if cal not in self.calendars:
            return error(404, "ErrorItemNotFound")
        start = _parse(seen.params["startDateTime"])
        end = _parse(seen.params["endDateTime"])
        rows = []
        # A series is in the view as its occurrences, never as its master.
        for e in [e for e in self.events.values() if e["type"] != "seriesMaster"]:
            floats = timedelta(hours=self.midnight if e["isAllDay"] else 0)
            first, last = (_parse(e[key]["dateTime"]) + floats for key in ("start", "end"))
            if e["_calendar"] == cal and first <= end and last >= start:
                rows.append(e)
        rows.sort(key=lambda e: e["start"]["dateTime"])
        top, skip = (int(seen.params.get(k) or d) for k, d in (("$top", 10), ("$skip", 0)))
        link = None
        if len(rows) > skip + top:
            query = {**seen.params, "$skip": skip + top}
            link = f"{GRAPH}{seen.path}?{urlencode(query)}"
        return page([self._shown(e) for e in rows[skip : skip + top]], link)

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
        return self._answer(seen, (201, self._shown(row)))

    def _get_event(self, seen, match):
        if failed := self._failing(seen):
            return failed
        row = self.events.get(match.group(1))
        return self._shown(row) if row else error(404, "ErrorItemNotFound")

    def _event_calendar(self, seen, match):
        """The default calendar, whichever the event is on: what Outlook.com answers (p60)."""
        if match.group(1) not in self.events:
            return error(404, "ErrorItemNotFound")
        return dict(self._default())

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
        return self._answer(seen, self._shown(row))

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
        return self._answer(seen, (204, None))

    # Contacts and tasks

    def _get_contact(self, seen, match):
        if failed := self._failing(seen):
            return failed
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
        if failed := self._failing(seen):
            return failed
        row = self.tasks.get(match.group(2))
        return dict(row) if row and match.group(1) == TASK_LIST else task_not_in_list()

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


# ── What Outlook.com does that OwnBox doesn't (live fix of #299) ─────────────

# Outlook.com gives an event's note back as an HTML document whatever format it was
# written in. The first form is how a reply renders it; the second how a read gives it
# once Outlook has saved the event again by itself: the same note, wrapped differently.
_REPLY_HTML = (
    '<html>\r\n<head>\r\n<meta http-equiv="Content-Type" content="text/html; charset=utf-8">'
    "\r\n</head>\r\n<body>\r\n{inner}\r\n</body>\r\n</html>\r\n"
)
_RESAVED_HTML = (
    '<html><head>\r\n<meta http-equiv="Content-Type" content="text/html; charset=utf-8">'
    '<meta name="Generator" content="Microsoft Exchange Server">\r\n'
    '<style type="text/css" style="display:none">\r\n<!--\r\np {{margin-top:0}}\r\n-->\r\n'
    '</style></head>\r\n<body dir="ltr">\r\n{inner}\r\n</body></html>'
)
# The fields Graph's full event has that OwnBox's rows don't, as Graph gives them.
_GRAPH_DEFAULTS = {
    "categories": [],
    "importance": "normal",
    "sensitivity": "normal",
    "isReminderOn": True,
    "reminderMinutesBeforeStart": 15,
    "hasAttachments": False,
    "isOnlineMeeting": False,
    "onlineMeetingProvider": "unknown",
    "responseRequested": True,
    "allowNewTimeProposals": True,
    "recurrence": None,
}


def _inner(note: dict) -> str:
    """A note's body as Outlook.com renders it inside its HTML document."""
    content = note.get("content") or ""
    if (note.get("contentType") or "").lower() == "html":
        found = re.search(r"(?is)<body[^>]*>(.*)</body>", content)
        return (found.group(1) if found else content).strip()
    if not content:
        return ""
    escaped = content.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return '<div class="PlainText">' + escaped.replace("\n", "<br>\r\n") + "</div>"


def _place(row: dict) -> None:
    """A place written by its name alone, as Graph gives it back: free text in
    ``location`` and the same one in ``locations``, as Graph's own examples show; no
    place is an empty one and no ``locations``."""
    name = (row.get("location") or {}).get("displayName") or ""
    if not name:
        row["location"] = {
            "displayName": "",
            "locationType": "default",
            "uniqueIdType": "unknown",
            "address": {},
            "coordinates": {},
        }
        row["locations"] = []
        return
    place = {
        "displayName": name,
        "locationType": "default",
        "uniqueId": name,
        "uniqueIdType": "private",
    }
    row["location"], row["locations"] = place, [dict(place)]


@dataclass
class OutlookComBox(OwnBox):
    """OwnBox with three things Outlook.com does, found live (#299):

    - a note is kept as an HTML document, whatever format it was written in, and a
      reply or a read gives it as one;
    - a write that changes the note is followed by a save of Outlook's own: before the
      next read, the event's etag (and ``lastModifiedDateTime``) moves and its note is
      wrapped differently, and nothing a person can see changes (``resaves``);
    - a read answers its ``$select`` alone (with ``id`` and ``@odata.etag``), as Graph
      does, while a write's reply is the whole event.

    A place comes back as Graph's whole place, ``locations`` too (``_place``).
    """

    resaves: bool = True
    _pending: set[str] = field(default_factory=set)

    def event(self, n: int, **kwargs) -> dict:
        row = super().event(n, **kwargs)
        row.update({k: (list(v) if isinstance(v, list) else v) for k, v in _GRAPH_DEFAULTS.items()})
        row["body"] = {"contentType": "html", "content": _REPLY_HTML.format(inner="")}
        row["lastModifiedDateTime"] = "2026-12-03T16:00:00Z"
        _place(row)
        return row

    def resave(self, event_id: str) -> None:
        """Outlook's own save: a new etag, the note wrapped again, nothing else."""
        row = self.events[event_id]
        row["@odata.etag"] = self.etag()
        row["lastModifiedDateTime"] = "2026-12-03T16:00:05Z"
        row["body"] = {
            "contentType": "html",
            "content": _RESAVED_HTML.format(inner=_inner(row["body"])),
        }

    def _settle(self) -> None:
        for event_id in sorted(self._pending):
            if event_id in self.events:
                self.resave(event_id)
        self._pending.clear()

    def _selected(self, row: dict, seen) -> dict:
        shown = self._shown(row)
        wanted = [f for f in (seen.params.get("$select") or "").split(",") if f]
        if not wanted:
            return shown
        return {k: v for k, v in shown.items() if k in {"id", "@odata.etag", *wanted}}

    def _written(self, row: dict, seen) -> None:
        if "location" in (seen.body or {}):
            _place(row)
        if "body" in (seen.body or {}):
            row["body"] = {
                "contentType": "html",
                "content": _REPLY_HTML.format(inner=_inner(row["body"])),
            }
            if self.resaves:
                self._pending.add(row["id"])

    def _create(self, seen, match):
        answer = super()._create(seen, match)
        if isinstance(answer, tuple) and answer[0] == 201:
            row = self.events[answer[1]["id"]]
            row["body"] = dict((seen.body or {}).get("body") or row["body"])
            self._written(row, seen)
            return 201, self._shown(row)
        return answer

    def _patch_event(self, seen, match):
        self._settle()
        answer = super()._patch_event(seen, match)
        row = self.events.get(match.group(1))
        if isinstance(answer, dict) and row is not None:
            self._written(row, seen)
            return self._shown(row)
        return answer

    def _delete_event(self, seen, match):
        self._settle()
        return super()._delete_event(seen, match)

    def _get_event(self, seen, match):
        self._settle()
        row = self.events.get(match.group(1))
        return self._selected(row, seen) if row else error(404, "ErrorItemNotFound")

    def _list_events(self, seen, match):
        self._settle()
        listed = super()._list_events(seen, match)
        by_id = {e["id"]: e for e in self.events.values()}
        return page([self._selected(by_id[e["id"]], seen) for e in listed["value"]])


# ── Meetings someone else organizes, series, answers and cancellations ────

HOST = "host@example.com"
_ANSWERS = {
    "accept": "accepted",
    "decline": "declined",
    "tentativelyAccept": "tentativelyAccepted",
}


@dataclass
class MeetingBox(OutlookComBox):
    """OutlookComBox with meetings (§12.9): an invitation from ``HOST``, a series with its
    occurrences, ``/cancel``, ``/accept``, ``/decline`` and ``/tentativelyAccept``, and a
    master's edited and deleted occurrences, which a read gives only when ``$select`` names
    them. ``told`` lists everyone each write emailed, one entry a write: the attendees of a
    meeting its organizer changes (the old list and the new), or the organizer of one that
    is answered with a response. An answer with a stale ``If-Match`` is refused, and a
    declined invitation leaves the calendar, as Outlook.com does both (live, 2026-12-15).
    One occurrence accepted or marked tentative turns the rest of a series nobody has
    answered tentative; one declined changes no other (live, 2026-12-16; ``_spread``).
    What Graph really sends is the live tests' to show. ``latest_first`` turns round the
    order ``/instances`` gives a series' occurrences in: Graph's isn't documented."""

    told: list[frozenset[str]] = field(default_factory=list)
    latest_first: bool = False

    def invitation(self, n: int, *, host: str = HOST, response: str = "none", **kwargs) -> dict:
        kwargs.setdefault("attendees", (ACCOUNT, "kim@example.org"))
        row = self.event(n, organizer=False, **kwargs)
        row["organizer"] = {"emailAddress": {"name": "The Host", "address": host}}
        row["responseStatus"] = {"response": response, "time": "0001-01-01T00:00:00Z"}
        return row

    def series(
        self, n: int, *, count: int = 4, host: str | None = None, first: float = 120, **kwargs
    ) -> dict:
        """A weekly series: its master, and ``count`` occurrences ``n + 1`` onward."""
        make = self.event if host is None else self.invitation
        more = {} if host is None else {"host": host}
        master = make(n, kind="seriesMaster", start=first, **more, **kwargs)
        day = _parse(master["start"]["dateTime"]).date()
        master["recurrence"] = {
            "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["thursday"]},
            "range": {
                "type": "noEnd",
                "startDate": day.isoformat(),
                "endDate": "0001-01-01",
                "recurrenceTimeZone": "Pacific Standard Time",
                "numberOfOccurrences": 0,
            },
        }
        master["exceptionOccurrences"], master["cancelledOccurrences"] = [], []
        for i in range(count):
            row = make(
                n + 1 + i, kind="occurrence", start=first + i * 7 * 24 * 60, **more, **kwargs
            )
            row["seriesMasterId"] = master["id"]
        return master

    def fake(self) -> FakeGraph:
        graph = super().fake()
        graph.on(r"/me/events/([^/]+)/instances", self._instances)
        graph.on(r"/me/events/([^/]+)/cancel", self._cancel_event, method="POST")
        for path in _ANSWERS:
            graph.on(rf"/me/events/([^/]+)/({path})", self._answer_event, method="POST")
        return graph

    def _tell(self, people: set[str]) -> None:
        if people:
            self.told.append(frozenset(people))

    def _people(self, row: dict) -> set[str]:
        return {a["emailAddress"]["address"].lower() for a in row["attendees"]} - {ACCOUNT}

    def _get_event(self, seen, match):
        if failed := self._failing(seen):
            return failed
        return super()._get_event(seen, match)

    def _instances(self, seen, match):
        """With what only touches the window too, as ``_view``."""
        if failed := self._failing(seen):
            return failed
        start, end = (_parse(seen.params[k]) for k in ("startDateTime", "endDateTime"))
        rows = [
            e
            for e in self.events.values()
            if e["seriesMasterId"] == match.group(1)
            and _parse(e["start"]["dateTime"]) <= end
            and _parse(e["end"]["dateTime"]) >= start
        ]
        rows.sort(key=lambda e: e["start"]["dateTime"], reverse=self.latest_first)
        return _paged([self._selected(e, seen) for e in rows], seen, seen.path)

    def _patch_event(self, seen, match):
        row = self.events.get(match.group(1))
        before = self._people(row) if row else set()
        was = {a["emailAddress"]["address"]: a for a in (row or {}).get("attendees", [])}
        etag = row and row["@odata.etag"]
        try:
            return super()._patch_event(seen, match)
        finally:
            if row is not None and row["@odata.etag"] != etag:  # made, whatever came back
                row["attendees"] = [dict(a) for a in row["attendees"]]
                for attendee in row["attendees"]:
                    old = was.get(attendee["emailAddress"]["address"], {})
                    attendee.setdefault("status", old.get("status", {"response": "none"}))
                self._tell(before | self._people(row))
                if "recurrence" in seen.body:
                    self._end(row)

    def _end(self, master: dict) -> None:
        """Drop the occurrences after a series' last date, a date in its own zone."""
        zone = ZoneInfo(zone_of(master["originalStartTimeZone"]))
        last = master["recurrence"]["range"]["endDate"]
        for row in [e for e in self.events.values() if e["seriesMasterId"] == master["id"]]:
            if _parse(row["start"]["dateTime"]).astimezone(zone).date().isoformat() > last:
                del self.events[row["id"]]

    def _cancel_event(self, seen, match):
        self.writes.append(seen)
        if failed := self._failing(seen):
            return failed
        row = self.events.get(match.group(1))
        if row is None:
            return error(404, "ErrorItemNotFound")
        if row["isOrganizer"] is not True:
            return error(400, "ErrorInvalidRequest", "You need to be an organizer to cancel")
        self._tell(self._people(row))
        for other in [e for e in self.events.values() if e["seriesMasterId"] == row["id"]]:
            del self.events[other["id"]]
        del self.events[row["id"]]
        return self._answer(seen, (202, None))

    def _answer_event(self, seen, match):
        self.writes.append(seen)
        if failed := self._failing(seen):
            return failed
        row = self.events.get(match.group(1))
        if row is None:
            return error(404, "ErrorItemNotFound")
        if row["isOrganizer"] is True:
            return error(400, "ErrorInvalidRequest", "You can't respond to your own meeting")
        if self._stale(seen, row):  # held on an answer too (P-B1 b, live 2026-12-15)
            return error(412, "ErrorIrresolvableConflict")
        # The SDK spells it `SendResponse`, the raw path `sendResponse`: Graph folds case.
        if {k.lower(): v for k, v in seen.body.items()}.get("sendresponse", True):
            self._tell({row["organizer"]["emailAddress"]["address"]})
        if match.group(2) == "decline":  # it leaves the calendar (live, 2026-12-15)
            for other in [e for e in self.events.values() if e["seriesMasterId"] == row["id"]]:
                del self.events[other["id"]]
            del self.events[row["id"]]
            return self._answer(seen, (202, None))
        row["responseStatus"] = {"response": _ANSWERS[match.group(2)], "time": utc(0)}
        row["@odata.etag"] = self.etag()
        self._spread(row)
        return self._answer(seen, (202, None))

    def _spread(self, row: dict) -> None:
        """What accepting one occurrence, or answering it tentative, does in a series nobody
        has answered: that one becomes an exception, and the series itself and every other
        occurrence read as tentative, though the organizer is told of none of them. In a
        series answered already nothing else changes here: that isn't measured."""
        master = self.events.get(row["seriesMasterId"] or "")
        if master is None:
            return
        accepted = row["responseStatus"]["response"] == "accepted"
        row["type"], row["showAs"] = "exception", "busy" if accepted else "tentative"
        if master["responseStatus"]["response"] not in ("none", "notResponded"):
            return
        for other in self.events.values():
            if other is master or (other["seriesMasterId"] == master["id"] and other is not row):
                other["responseStatus"] = {"response": "tentativelyAccepted", "time": utc(0)}
                other["showAs"] = "tentative"
                other["@odata.etag"] = self.etag()


# ── Many events at once (§12.10, §12.11) ──────────────────────────────────

WORKING_HOURS = {
    "daysOfWeek": ["monday", "tuesday", "wednesday", "thursday", "friday"],
    "startTime": "09:00:00.0000000",
    "endTime": "17:00:00.0000000",
    "timeZone": {"name": "Pacific Standard Time"},
}


@dataclass
class ManyBox(MeetingBox):
    """MeetingBox with what a plan over many events reads: a calendar view in start order
    that answers its ``$select``, and the mailbox's working hours.
    ``on_write`` is called before each write is made, with how many came before it. With
    ``siblings``, moving one occurrence gives its series' others a new version, and
    nothing else, as a series kept in one item would."""

    working_hours: dict | tuple = field(default_factory=lambda: dict(WORKING_HOURS))
    on_write: object = None
    siblings: bool = False

    def fake(self) -> FakeGraph:
        graph = super().fake()
        graph.on(r"/me/mailboxSettings/workingHours", self._working_hours)
        return graph

    def _working_hours(self, seen, match):
        return self.working_hours

    def _view(self, seen, match):
        """The tools ask for the view in start order; the calendar lookup only searches it."""
        looking = seen.params.get("$select") == "id,seriesMasterId"
        assert looking or seen.params.get("$orderby") == "start/dateTime"
        answer = super()._view(seen, match)
        if isinstance(answer, dict):
            answer["value"] = [self._selected(self.events[e["id"]], seen) for e in answer["value"]]
        return answer

    def _get_event(self, seen, match):
        """Asked for its calendar too, an event names the default one, whichever it is on:
        what Outlook.com answers (p60)."""
        answer = super()._get_event(seen, match)
        if isinstance(answer, dict) and "calendar" in (seen.params.get("$expand") or ""):
            answer["calendar"] = {"id": self._default()["id"]}
        return answer

    def _writing(self) -> None:
        if callable(self.on_write):
            self.on_write(len(self.writes))

    def _patch_event(self, seen, match):
        self._writing()
        answer = super()._patch_event(seen, match)
        row = self.events.get(match.group(1), {})
        if self.siblings and row.get("seriesMasterId"):
            for other in self.events.values():
                if other["seriesMasterId"] == row["seriesMasterId"] and other is not row:
                    other["@odata.etag"] = self.etag()
        return answer

    def _delete_event(self, seen, match):
        self._writing()
        return super()._delete_event(seen, match)

    def _cancel_event(self, seen, match):
        self._writing()
        return super()._cancel_event(seen, match)

    def _answer_event(self, seen, match):
        self._writing()
        return super()._answer_event(seen, match)
