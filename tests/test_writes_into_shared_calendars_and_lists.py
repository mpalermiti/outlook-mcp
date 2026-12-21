"""Writing into a calendar or To Do list someone else owns needs `mail_send`.

A calendar or list another person shared with this account is theirs to read:
whatever is written there — an event, a file on one, a task, a checklist step —
is shown to them, the same as an invitation would be. An invitation already
needs `mail_send` under a policy that withholds it, so content added to
someone else's calendar or list does too.

Ownership is looked up only under a policy that withholds `mail_send`; with
`mail_send` allowed (or no policy at all) the write costs no extra request.
What cannot be shown to be the user's own counts as someone else's, including
a lookup Graph answers with a 403. Any other failed lookup (a 404, a lapsed
sign-in, the network) is reported as it is, and nothing is written.

Deleting, completing, ticking a step and an RSVP that tells no one add no content
and are left alone. (A cancellation and an RSVP the organizer is sent are email, and
need `mail_send` on any calendar: ``test_calendar_write``.)
"""

from __future__ import annotations

import re
from unittest.mock import AsyncMock, MagicMock

import httpx
import pytest
from kiota_abstractions.api_error import APIError
from msgraph.generated.models.calendar import Calendar
from msgraph.generated.models.email_address import EmailAddress
from msgraph.generated.models.todo_task_list import TodoTaskList
from msgraph.generated.models.wellknown_list_name import WellknownListName

from outlook_mcp.config import Config
from outlook_mcp.errors import LEAVE_SETTINGS_TO_THE_USER, PermissionDeniedError, ReadOnlyError
from outlook_mcp.tools.calendar_attachments import attach_to_event, remove_event_attachment
from outlook_mcp.tools.calendar_write import create_event, delete_event, rsvp, update_event
from outlook_mcp.tools.todo import (
    add_checklist_item,
    complete_task,
    create_task,
    delete_checklist_item,
    delete_task,
    list_task_lists,
    update_checklist_item,
    update_task,
)
from outlook_mcp.tools.todo_attachments import delete_task_attachment, upload_task_attachment
from tests.intent_fakes import error
from tests.intent_schedule_fakes import KIDS, PRIMARY, SHARED, MeetingBox

_ME = "Me@Outlook.com"
_JANE = "jane@example.com"


def _cfg(tmp_path, *categories, **kwargs):
    return Config(
        client_id="test",
        allow_categories=list(categories),
        attachments_dir=str(tmp_path),
        **kwargs,
    )


def _api_error(status):
    """What the SDK raises for a Graph error status (``ODataError`` is a subclass)."""
    return APIError(f"Graph answered {status}", response_status_code=status)


# A lookup failure Graph did not answer with a 403: reported as it is, never as
# a `mail_send` refusal. Factories, so each test raises its own exception.
_OTHER_FAILURES = [
    pytest.param(lambda: _api_error(404), id="404"),
    pytest.param(lambda: _api_error(401), id="401"),
    pytest.param(lambda: RuntimeError("connection reset"), id="not-a-graph-error"),
]

_ACCESS_DENIED = {"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}}
_NOT_FOUND = {"error": {"code": "ErrorItemNotFound", "message": "Not found."}}


def _wire_client(answers):
    """The real SDK pipeline over a mock transport, answering by (method, path)."""
    from azure.core.credentials import AccessToken
    from kiota_authentication_azure.azure_identity_authentication_provider import (
        AzureIdentityAuthenticationProvider,
    )
    from msgraph import GraphServiceClient
    from msgraph import graph_request_adapter as _gra
    from msgraph_core import GraphClientFactory

    class _Credential:
        def get_token(self, *args, **kwargs):
            return AccessToken("not-a-real-token", 9_999_999_999)

    sent: list[httpx.Request] = []

    def handle(request: httpx.Request) -> httpx.Response:
        sent.append(request)
        key = (request.method, request.url.path)
        if key in answers:
            status, body = answers[key]
            return httpx.Response(status, json=body) if body is not None else httpx.Response(status)
        raise AssertionError(f"unexpected request: {request.method} {request.url}")

    http_client = GraphClientFactory.create_with_default_middleware(
        options=_gra.options,
        client=httpx.AsyncClient(transport=httpx.MockTransport(handle)),
    )
    auth = AzureIdentityAuthenticationProvider(
        _Credential(), scopes=["https://graph.microsoft.com/.default"]
    )
    return GraphServiceClient(request_adapter=_gra.GraphRequestAdapter(auth, http_client)), sent


# ── calendars: create_event(calendar=…) ──────────────────────────────────────


def _calendar(cal_id, name, owner, *, is_default=False):
    """A calendar as the `/me/calendars` listing returns it; `owner=None` is one
    listed without an owner at all."""
    cal = Calendar(id=cal_id, name=name, can_edit=True, is_default_calendar=is_default)
    if owner is not None:
        cal.owner = EmailAddress(name="Owner", address=owner)
    return cal


def _listing():
    return [
        _calendar("DEF=", "Calendar", _ME, is_default=True),
        # Same owner as the default, in another case: still the user's own.
        _calendar("KIDS=", "Kids", _ME.lower()),
        _calendar("JANE=", "Jane", _JANE),
    ]


def _create_client(calendars):
    client = MagicMock()
    client.me.calendars.get = AsyncMock(
        return_value=MagicMock(value=list(calendars), odata_next_link=None)
    )
    client.me.events.post = AsyncMock(return_value=MagicMock(id="AAMkNEW=", subject="Dentist"))
    secondary = MagicMock()
    secondary.events.post = AsyncMock(return_value=MagicMock(id="AAMkNEW=", subject="Dentist"))
    client.me.calendars.by_calendar_id = MagicMock(return_value=secondary)
    client.me.calendar.get = AsyncMock()
    return client, secondary


async def _create(client, config, calendar):
    return await create_event(
        client,
        subject="Dentist",
        start="2026-11-03T09:00:00",
        end="2026-11-03T09:30:00",
        calendar=calendar,
        config=config,
    )


class TestCreatingInAChosenCalendar:
    async def test_an_own_calendar_besides_the_default_is_calendar_only(self, tmp_path):
        client, secondary = _create_client(_listing())

        result = await _create(client, _cfg(tmp_path, "calendar_write"), "Kids")

        assert result["status"] == "created"
        client.me.calendars.by_calendar_id.assert_called_once_with("KIDS=")
        secondary.events.post.assert_called_once()
        # Decided from the listing the resolver already made, nothing more.
        client.me.calendars.get.assert_called_once()
        client.me.calendar.get.assert_not_called()

    async def test_the_default_calendar_by_name_is_always_own(self, tmp_path):
        """Even listed with no owner: the default calendar is the user's."""
        client, secondary = _create_client(
            [_calendar("DEF=", "Calendar", None, is_default=True), _calendar("J=", "J", _JANE)]
        )

        await _create(client, _cfg(tmp_path, "calendar_write"), "Calendar")

        secondary.events.post.assert_called_once()

    async def test_a_calendar_someone_else_owns_needs_mail_send(self, tmp_path):
        client, secondary = _create_client(_listing())

        with pytest.raises(PermissionDeniedError) as exc:
            await _create(client, _cfg(tmp_path, "calendar_write"), "Jane")

        message = str(exc.value)
        assert "mail_send" in message
        assert "owner will see" in message
        assert "sends email" not in message
        assert LEAVE_SETTINGS_TO_THE_USER in message
        secondary.events.post.assert_not_called()
        client.me.events.post.assert_not_called()

    async def test_it_passes_once_mail_send_is_allowed(self, tmp_path):
        client, secondary = _create_client(_listing())

        await _create(client, _cfg(tmp_path, "calendar_write", "mail_send"), "Jane")

        secondary.events.post.assert_called_once()
        client.me.calendars.get.assert_called_once()
        client.me.calendar.get.assert_not_called()

    async def test_an_unrestricted_server_writes_there_as_before(self, tmp_path):
        client, secondary = _create_client(_listing())

        await _create(client, _cfg(tmp_path), "Jane")

        secondary.events.post.assert_called_once()
        client.me.calendars.get.assert_called_once()

    @pytest.mark.parametrize(
        "owner",
        [None, EmailAddress(name="Someone"), EmailAddress(address="")],
        ids=["no-owner", "owner-without-address", "empty-address"],
    )
    async def test_a_calendar_whose_owner_is_unknown_is_refused(self, tmp_path, owner):
        mystery = _calendar("MYST=", "Mystery", None)
        mystery.owner = owner
        client, secondary = _create_client([*_listing(), mystery])

        with pytest.raises(PermissionDeniedError, match="mail_send"):
            await _create(client, _cfg(tmp_path, "calendar_write"), "Mystery")

        secondary.events.post.assert_not_called()

    async def test_with_no_default_calendar_listed_nothing_counts_as_own(self, tmp_path):
        client, secondary = _create_client([_calendar("KIDS=", "Kids", _ME)])

        with pytest.raises(PermissionDeniedError, match="mail_send"):
            await _create(client, _cfg(tmp_path, "calendar_write"), "Kids")

        secondary.events.post.assert_not_called()

    async def test_a_default_calendar_without_an_owner_confirms_nothing(self, tmp_path):
        client, secondary = _create_client(
            [_calendar("DEF=", "Calendar", None, is_default=True), _calendar("K=", "Kids", _ME)]
        )

        with pytest.raises(PermissionDeniedError, match="mail_send"):
            await _create(client, _cfg(tmp_path, "calendar_write"), "Kids")

        secondary.events.post.assert_not_called()


class TestCreatingInAChosenCalendarOnTheWire:
    _LISTED = [
        {
            "id": "AAMkDEF=",
            "name": "Calendar",
            "canEdit": True,
            "isDefaultCalendar": True,
            "owner": {"name": "Me", "address": _ME},
        },
        {
            "id": "AAMkJANE=",
            "name": "Jane",
            "canEdit": True,
            "isDefaultCalendar": False,
            "owner": {"name": "Jane", "address": _JANE},
        },
        {
            "id": "AAMkKIDS=",
            "name": "Kids",
            "canEdit": True,
            "isDefaultCalendar": False,
            "owner": {"name": "Me", "address": _ME.upper()},
        },
    ]

    def _client(self):
        return _wire_client(
            {
                ("GET", "/v1.0/me/calendars"): (200, {"value": self._LISTED}),
                ("POST", "/v1.0/me/calendars/AAMkKIDS=/events"): (
                    201,
                    {"id": "AAMkNEW=", "subject": "Dentist"},
                ),
            }
        )

    async def test_someone_elses_calendar_is_refused_after_the_one_listing(self, tmp_path):
        client, sent = self._client()

        with pytest.raises(PermissionDeniedError, match="mail_send"):
            await _create(client, _cfg(tmp_path, "calendar_write"), "Jane")

        assert [(r.method, r.url.path) for r in sent] == [("GET", "/v1.0/me/calendars")]
        # Owner and isDefaultCalendar come back only while nothing narrows the
        # listing to other fields.
        assert "$select" not in sent[0].url.params

    async def test_an_own_calendar_is_the_listing_and_the_post(self, tmp_path):
        client, sent = self._client()

        await _create(client, _cfg(tmp_path, "calendar_write"), "Kids")

        assert [(r.method, r.url.path) for r in sent] == [
            ("GET", "/v1.0/me/calendars"),
            ("POST", "/v1.0/me/calendars/AAMkKIDS=/events"),
        ]


# ── calendars: writes addressed by event id ──────────────────────────────────


@pytest.fixture
def box():
    """A mailbox with the event ``_event`` puts on one of its calendars, behind the real
    SDK. It answers as Outlook.com does: `/me/events/{id}/calendar` gives the default
    calendar for every event, so only a calendar's own view says what is on it."""
    mailbox = MeetingBox()
    mailbox.graph = mailbox.fake()
    mailbox.client = mailbox.graph.graph_client().sdk_client

    def attached(seen, match):
        mailbox.writes.append(seen)
        return 201, {"@odata.type": "#microsoft.graph.fileAttachment", "id": "ATT1="}

    mailbox.graph.on(r"/me/events/([^/]+)/attachments", attached, method="POST")
    return mailbox


EVENT = "AAMkEvent001"


def _reads(box):
    return [(s.method, s.path) for s in box.graph.seen]


async def _update(box, config):
    return await update_event(box.client, event_id=EVENT, subject="Renamed", config=config)


async def _attach(box, config):
    return await attach_to_event(box.client, EVENT, ["ticket.txt"], config=config)


_EVENT_WRITES = [pytest.param(_update, id="update_event"), pytest.param(_attach, id="attach")]
_LOOKUP = [("GET", f"/me/events/{EVENT}"), ("GET", "/me/calendarView")]


class TestWritesToAnEventOnSomeoneElsesCalendar:
    """The lookup itself, case by case, is ``test_event_calendar``'s."""

    @pytest.fixture(autouse=True)
    def _file(self, tmp_path):
        (tmp_path / "ticket.txt").write_bytes(b"seat 12A")

    @pytest.mark.parametrize("write", _EVENT_WRITES)
    async def test_an_event_on_the_default_calendar_is_calendar_only(self, box, tmp_path, write):
        box.event(1)

        await write(box, _cfg(tmp_path, "calendar_write"))

        assert len(box.writes) == 1
        # The default calendar lists it: no other one is read.
        assert _reads(box)[:2] == _LOOKUP
        assert ("GET", "/me/calendars") not in _reads(box)

    @pytest.mark.parametrize("write", _EVENT_WRITES)
    async def test_an_event_on_an_own_calendar_is_calendar_only(self, box, tmp_path, write):
        box.event(1, cal=KIDS)

        await write(box, _cfg(tmp_path, "calendar_write"))

        assert len(box.writes) == 1
        assert _reads(box)[:4] == [
            *_LOOKUP,
            ("GET", "/me/calendars"),
            ("GET", f"/me/calendars/{KIDS}/calendarView"),
        ]

    @pytest.mark.parametrize("write", _EVENT_WRITES)
    async def test_an_event_on_someone_elses_calendar_needs_mail_send(self, box, tmp_path, write):
        box.event(1, cal=SHARED)

        with pytest.raises(PermissionDeniedError) as exc:
            await write(box, _cfg(tmp_path, "calendar_write"))

        assert "mail_send" in str(exc.value)
        assert "owner will see" in str(exc.value)
        assert "sends email" not in str(exc.value)
        assert LEAVE_SETTINGS_TO_THE_USER in str(exc.value)
        assert box.writes == []

    @pytest.mark.parametrize("write", _EVENT_WRITES)
    @pytest.mark.parametrize(
        "categories", [("calendar_write", "mail_send"), ()], ids=["mail_send", "no-policy"]
    )
    async def test_with_mail_send_allowed_there_is_no_lookup(
        self, box, tmp_path, write, categories
    ):
        box.event(1, cal=SHARED)

        await write(box, _cfg(tmp_path, *categories))

        assert len(box.writes) == len(box.graph.seen) == 1

    @pytest.mark.parametrize("write", _EVENT_WRITES)
    @pytest.mark.parametrize(
        "unsure",
        [
            pytest.param(lambda box: box.calendars[KIDS].update(owner=None), id="no-owner"),
            pytest.param(lambda box: box.calendars[PRIMARY].update(owner={}), id="default-unowned"),
            pytest.param(lambda box: _fail(box, f"/me/events/{EVENT}", 403), id="event-403"),
            pytest.param(lambda box: _fail(box, "/me/calendars", 403), id="calendars-403"),
            pytest.param(
                lambda box: _fail(box, f"/me/calendars/{KIDS}/calendarView", 403), id="view-403"
            ),
        ],
    )
    async def test_an_owner_that_cannot_be_confirmed_is_refused(self, box, tmp_path, write, unsure):
        box.event(1, cal=KIDS)
        unsure(box)

        with pytest.raises(PermissionDeniedError, match="mail_send"):
            await write(box, _cfg(tmp_path, "calendar_write"))

        assert box.writes == []

    @pytest.mark.parametrize("write", _EVENT_WRITES)
    @pytest.mark.parametrize(
        ("path", "status"),
        [(f"/me/events/{EVENT}", 404), (f"/me/events/{EVENT}", 401)]
        + [(path, 401) for path in ("/me/calendarView", "/me/calendars")],
    )
    async def test_any_other_failed_lookup_is_reported_as_it_is(
        self, box, tmp_path, write, path, status
    ):
        """A stale id or a lapsed sign-in is not a reason to ask for `mail_send`."""
        box.event(1, cal=KIDS)
        _fail(box, path, status)

        with pytest.raises(APIError) as exc:
            await write(box, _cfg(tmp_path, "calendar_write"))

        assert exc.value.response_status_code == status
        assert box.writes == []

    async def test_a_lookup_that_never_reached_graph_is_reported_as_it_is(self, box, tmp_path):
        box.event(1)
        box.fail[("GET", "/me/calendarView")] = httpx.ConnectError("connection reset")

        with pytest.raises(httpx.ConnectError):
            await _update(box, _cfg(tmp_path, "calendar_write"))

        assert box.writes == []

    @pytest.mark.parametrize("write", _EVENT_WRITES)
    async def test_read_only_and_the_category_are_checked_first(self, box, tmp_path, write):
        box.event(1, cal=SHARED)

        with pytest.raises(ReadOnlyError):
            await write(box, _cfg(tmp_path, "calendar_write", read_only=True))
        with pytest.raises(PermissionDeniedError, match="calendar_write"):
            await write(box, _cfg(tmp_path, "mail_drafts"))

        assert box.graph.seen == []

    async def test_writes_that_add_nothing_are_left_alone(self, box, tmp_path):
        """Deleting an event nobody is invited to, an RSVP that tells no one and
        removing a file put no content in front of the calendar's owner."""
        box.invitation(1, cal=SHARED)
        box.event(2, cal=SHARED)
        box.graph.on(r"/me/events/([^/]+)/attachments/ATT1=", lambda s, m: (204, None), "DELETE")
        config = _cfg(tmp_path, "calendar_write")

        await remove_event_attachment(box.client, EVENT, "ATT1=", config=config)
        await rsvp(box.client, EVENT, "accept", send_response=False, config=config)
        await delete_event(box.client, "AAMkEvent002", config=config)

        assert _reads(box) == [
            ("DELETE", f"/me/events/{EVENT}/attachments/ATT1="),
            ("POST", f"/me/events/{EVENT}/accept"),
            # Whether it emails anyone, not whose calendar it is on.
            ("GET", "/me/events/AAMkEvent002"),
            ("DELETE", "/me/events/AAMkEvent002"),
        ]
        assert box.told == []

    @pytest.mark.parametrize("cal", [PRIMARY, SHARED])
    async def test_what_emails_someone_is_refused_whoever_owns_the_calendar(
        self, box, tmp_path, cal
    ):
        """Over the real SDK, so ``isOrganizer`` and ``attendees`` are read as Graph spells
        them, not as a mock does."""
        box.event(1, cal=cal, attendees=(_JANE,))
        box.invitation(2, cal=cal)
        config = _cfg(tmp_path, "calendar_write")

        for refused in (
            delete_event(box.client, EVENT, config=config),
            delete_event(box.client, "AAMkEvent002", config=config),
            rsvp(box.client, "AAMkEvent002", "decline", config=config),
            update_event(box.client, event_id=EVENT, start="2026-12-20T10:00:00", config=config),
            update_event(box.client, event_id=EVENT, attendees=[], config=config),
        ):
            with pytest.raises(PermissionDeniedError, match="mail_send"):
                await refused

        assert {method for method, _ in _reads(box)} <= {"GET"}
        assert box.told == []


def _fail(box, path, status):
    """Answer a read of ``path`` with ``status``."""
    box.graph.on(re.escape(path), lambda seen, match: error(status, "ErrorFake"))


# ── To Do lists ──────────────────────────────────────────────────────────────


def _default_list():
    return TodoTaskList(
        id="DEFAULT=",
        display_name="Tasks",
        is_owner=True,
        is_shared=False,
        wellknown_list_name=WellknownListName.DefaultList,
    )


def _todo_client(task_list=None, *, lookup_error=None, lists=None):
    """A client whose own default list is `DEFAULT=`; any list's own GET
    answers ``task_list``."""
    client = MagicMock()
    client.me.todo.lists.get = AsyncMock(
        return_value=MagicMock(
            value=list(lists) if lists is not None else [_default_list()], odata_next_link=None
        )
    )
    list_item = client.me.todo.lists.by_todo_task_list_id.return_value
    list_item.get = AsyncMock(return_value=task_list, side_effect=lookup_error)
    list_item.tasks.post = AsyncMock(return_value=MagicMock(id="T1=", title="Buy milk"))
    task_item = list_item.tasks.by_todo_task_id.return_value
    task_item.patch = AsyncMock()
    task_item.delete = AsyncMock()
    task_item.checklist_items.post = AsyncMock(return_value=MagicMock(id="C1=", display_name="x"))
    task_item.checklist_items.by_checklist_item_id.return_value.patch = AsyncMock()
    task_item.checklist_items.by_checklist_item_id.return_value.delete = AsyncMock()
    uploaded = MagicMock(id="A1=")
    uploaded.name = "note.txt"
    task_item.attachments.post = AsyncMock(return_value=uploaded)
    task_item.attachments.by_attachment_base_id.return_value.delete = AsyncMock()
    return client, list_item, task_item


def _todo_writes_sent(list_item, task_item):
    return (
        list_item.tasks.post.await_count
        + task_item.patch.await_count
        + task_item.checklist_items.post.await_count
        + task_item.checklist_items.by_checklist_item_id.return_value.patch.await_count
        + task_item.attachments.post.await_count
    )


def _shared(is_owner=False):
    return TodoTaskList(id="SHARED=", display_name="Family", is_owner=is_owner, is_shared=True)


_TODO_WRITES = [
    pytest.param(
        lambda c, cfg, lid: create_task(c, "Buy milk", list_id=lid, config=cfg), id="create_task"
    ),
    pytest.param(
        lambda c, cfg, lid: update_task(c, "T1=", list_id=lid, title="Buy oat milk", config=cfg),
        id="update_task",
    ),
    pytest.param(
        lambda c, cfg, lid: add_checklist_item(c, "T1=", "Step", list_id=lid, config=cfg),
        id="add_checklist_item",
    ),
    pytest.param(
        lambda c, cfg, lid: update_checklist_item(
            c, "T1=", "C1=", display_name="Step", list_id=lid, config=cfg
        ),
        id="rename_checklist_item",
    ),
    pytest.param(
        lambda c, cfg, lid: upload_task_attachment(c, "T1=", "note.txt", list_id=lid, config=cfg),
        id="upload_task_attachment",
    ),
]


class TestWritesToSomeoneElsesList:
    @pytest.fixture(autouse=True)
    def _file(self, tmp_path):
        (tmp_path / "note.txt").write_bytes(b"milk, eggs")

    @pytest.mark.parametrize("write", _TODO_WRITES)
    async def test_the_default_list_needs_no_lookup(self, tmp_path, write):
        client, list_item, task_item = _todo_client(_shared())

        await write(client, _cfg(tmp_path, "todo_write"), None)

        assert _todo_writes_sent(list_item, task_item) == 1
        client.me.todo.lists.by_todo_task_list_id.assert_called_with("DEFAULT=")
        list_item.get.assert_not_called()

    @pytest.mark.parametrize("write", _TODO_WRITES)
    async def test_a_list_someone_else_owns_needs_mail_send(self, tmp_path, write):
        client, list_item, task_item = _todo_client(_shared())

        with pytest.raises(PermissionDeniedError) as exc:
            await write(client, _cfg(tmp_path, "todo_write"), "SHARED=")

        assert "mail_send" in str(exc.value)
        assert "owner will see" in str(exc.value)
        assert "sends email" not in str(exc.value)
        assert LEAVE_SETTINGS_TO_THE_USER in str(exc.value)
        assert _todo_writes_sent(list_item, task_item) == 0
        list_item.get.assert_awaited_once_with()

    @pytest.mark.parametrize("write", _TODO_WRITES)
    async def test_it_passes_once_mail_send_is_allowed_with_no_lookup(self, tmp_path, write):
        client, list_item, task_item = _todo_client(_shared())

        await write(client, _cfg(tmp_path, "todo_write", "mail_send"), "SHARED=")

        assert _todo_writes_sent(list_item, task_item) == 1
        list_item.get.assert_not_called()

    @pytest.mark.parametrize("write", _TODO_WRITES)
    async def test_an_unrestricted_server_makes_no_lookup(self, tmp_path, write):
        client, list_item, task_item = _todo_client(_shared())

        await write(client, _cfg(tmp_path), "SHARED=")

        assert _todo_writes_sent(list_item, task_item) == 1
        list_item.get.assert_not_called()

    @pytest.mark.parametrize("write", _TODO_WRITES)
    async def test_an_own_list_is_todo_only(self, tmp_path, write):
        client, list_item, task_item = _todo_client(_shared(is_owner=True))

        await write(client, _cfg(tmp_path, "todo_write"), "SHARED=")

        assert _todo_writes_sent(list_item, task_item) == 1

    @pytest.mark.parametrize("write", _TODO_WRITES)
    @pytest.mark.parametrize(
        "case",
        [
            pytest.param({"task_list": _shared(is_owner=None)}, id="no-isOwner"),
            pytest.param({"task_list": None}, id="empty-answer"),
            pytest.param(
                {"task_list": _shared(is_owner=True), "lookup_error": _api_error(403)},
                id="lookup-403",
            ),
        ],
    )
    async def test_an_owner_that_cannot_be_confirmed_is_refused(self, tmp_path, write, case):
        client, list_item, task_item = _todo_client(**case)

        with pytest.raises(PermissionDeniedError, match="mail_send"):
            await write(client, _cfg(tmp_path, "todo_write"), "SHARED=")

        assert _todo_writes_sent(list_item, task_item) == 0

    @pytest.mark.parametrize("write", _TODO_WRITES)
    @pytest.mark.parametrize("failure", _OTHER_FAILURES)
    async def test_any_other_failed_lookup_is_reported_as_it_is(self, tmp_path, write, failure):
        """A mistyped list id or a lapsed sign-in is not a reason to ask for `mail_send`."""
        error = failure()
        client, list_item, task_item = _todo_client(_shared(is_owner=True), lookup_error=error)

        with pytest.raises(type(error)) as exc:
            await write(client, _cfg(tmp_path, "todo_write"), "SHARED=")

        assert exc.value is error
        assert _todo_writes_sent(list_item, task_item) == 0

    @pytest.mark.parametrize("write", _TODO_WRITES)
    async def test_a_fallback_first_list_is_not_taken_as_the_default(self, tmp_path, write):
        """With no `defaultList` found, `_resolve_list_id` falls back to the
        first list, which may be a shared one: it is looked up like any other."""
        client, list_item, task_item = _todo_client(_shared(), lists=[_shared()])

        with pytest.raises(PermissionDeniedError, match="mail_send"):
            await write(client, _cfg(tmp_path, "todo_write"), None)

        assert _todo_writes_sent(list_item, task_item) == 0

    @pytest.mark.parametrize("write", _TODO_WRITES)
    async def test_read_only_and_the_category_are_checked_first(self, tmp_path, write):
        client, list_item, task_item = _todo_client(_shared())

        with pytest.raises(ReadOnlyError):
            await write(client, _cfg(tmp_path, "todo_write", read_only=True), "SHARED=")
        with pytest.raises(PermissionDeniedError, match="todo_write"):
            await write(client, _cfg(tmp_path, "calendar_write"), "SHARED=")

        list_item.get.assert_not_called()

    async def test_writes_that_add_nothing_are_left_alone(self, tmp_path):
        """Completing, deleting and ticking a step put no new content in the list."""
        client, list_item, task_item = _todo_client(_shared())
        config = _cfg(tmp_path, "todo_write")
        steps = task_item.checklist_items.by_checklist_item_id.return_value

        await complete_task(client, "T1=", list_id="SHARED=", config=config)
        await delete_task(client, "T1=", list_id="SHARED=", config=config)
        await update_checklist_item(
            client, "T1=", "C1=", is_checked=True, list_id="SHARED=", config=config
        )
        await delete_checklist_item(client, "T1=", "C1=", list_id="SHARED=", config=config)
        await delete_task_attachment(client, "T1=", "A1=", list_id="SHARED=", config=config)

        assert task_item.patch.await_count == 1
        task_item.delete.assert_awaited_once()
        steps.patch.assert_awaited_once()
        steps.delete.assert_awaited_once()
        task_item.attachments.by_attachment_base_id.return_value.delete.assert_awaited_once()
        list_item.get.assert_not_called()


class TestListLookupOnTheWire:
    async def test_the_lookup_is_a_plain_get_of_the_list(self, tmp_path):
        """No `$select`: To Do lists answer one with a 400 on consumer accounts."""
        client, sent = _wire_client(
            {
                ("GET", "/v1.0/me/todo/lists/SHARED="): (
                    200,
                    {
                        "id": "SHARED=",
                        "displayName": "Family",
                        "isOwner": False,
                        "isShared": True,
                        "wellknownListName": "none",
                    },
                ),
            }
        )

        with pytest.raises(PermissionDeniedError, match="mail_send"):
            await create_task(
                client, "Buy milk", list_id="SHARED=", config=_cfg(tmp_path, "todo_write")
            )

        assert [(r.method, r.url.path) for r in sent] == [("GET", "/v1.0/me/todo/lists/SHARED=")]
        assert sent[0].url.query == b""

    async def test_an_own_list_is_the_lookup_and_the_post(self, tmp_path):
        client, sent = _wire_client(
            {
                ("GET", "/v1.0/me/todo/lists/OWN="): (
                    200,
                    {"id": "OWN=", "displayName": "Mine", "isOwner": True, "isShared": False},
                ),
                ("POST", "/v1.0/me/todo/lists/OWN=/tasks"): (201, {"id": "T1=", "title": "x"}),
            }
        )

        await create_task(client, "Buy milk", list_id="OWN=", config=_cfg(tmp_path, "todo_write"))

        assert [(r.method, r.url.path) for r in sent] == [
            ("GET", "/v1.0/me/todo/lists/OWN="),
            ("POST", "/v1.0/me/todo/lists/OWN=/tasks"),
        ]

    async def test_a_403_on_the_lookup_is_refused_as_unconfirmed(self, tmp_path):
        client, sent = _wire_client({("GET", "/v1.0/me/todo/lists/SHARED="): (403, _ACCESS_DENIED)})

        with pytest.raises(PermissionDeniedError, match="mail_send"):
            await create_task(
                client, "Buy milk", list_id="SHARED=", config=_cfg(tmp_path, "todo_write")
            )

        assert [(r.method, r.url.path) for r in sent] == [("GET", "/v1.0/me/todo/lists/SHARED=")]

    async def test_a_404_on_the_lookup_is_graphs_own_error(self, tmp_path):
        client, sent = _wire_client({("GET", "/v1.0/me/todo/lists/GONE="): (404, _NOT_FOUND)})

        with pytest.raises(APIError) as exc:
            await create_task(
                client, "Buy milk", list_id="GONE=", config=_cfg(tmp_path, "todo_write")
            )

        assert exc.value.response_status_code == 404
        assert [(r.method, r.url.path) for r in sent] == [("GET", "/v1.0/me/todo/lists/GONE=")]


class TestTaskListsSayWhoOwnsThem:
    async def test_the_listing_reports_is_owner_and_is_shared(self):
        client, _ = _wire_client(
            {
                ("GET", "/v1.0/me/todo/lists"): (
                    200,
                    {
                        "value": [
                            {
                                "id": "DEFAULT=",
                                "displayName": "Tasks",
                                "isOwner": True,
                                "isShared": False,
                                "wellknownListName": "defaultList",
                            },
                            {
                                "id": "SHARED=",
                                "displayName": "Family",
                                "isOwner": False,
                                "isShared": True,
                                "wellknownListName": "none",
                            },
                        ]
                    },
                ),
            }
        )

        result = await list_task_lists(client)

        assert [
            (lst["id"], lst["is_default"], lst["is_owner"], lst["is_shared"])
            for lst in result["task_lists"]
        ] == [("DEFAULT=", True, True, False), ("SHARED=", False, False, True)]

    async def test_a_list_reported_without_them_says_so(self):
        """Missing is reported as null, not as a guess either way."""
        client, _, _ = _todo_client(lists=[TodoTaskList(id="L=", display_name="Mine")])

        (listed,) = (await list_task_lists(client))["task_lists"]

        assert listed["is_owner"] is None
        assert listed["is_shared"] is None
