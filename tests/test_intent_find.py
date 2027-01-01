"""``outlook_find``'s implementation (contracts §12.1), before it is registered as a tool.

``find`` is the resolver behind a tool's arguments: it checks every argument
before a request goes out, refuses one that doesn't apply to the kind, and
answers in the envelope with one section, ``matches``. These pin the argument
matrix, the envelope for every kind, where other people's text may appear, the
suggested next calls, the per-kind request counts, and the conservative choices
made where Graph's behaviour on a personal mailbox is not yet probed.
"""

import json
from datetime import datetime, timedelta, timezone

import pytest

from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import budget, envelope, find, ids, transport
from outlook_mcp.intents.envelope import WARNING_CODES, WHY_CODES
from outlook_mcp.intents.find import APPLIES_TO, find_items
from outlook_mcp.intents.ids import IdFamily
from tests.intent_fakes import (
    ME,
    SENT_FOLDER,
    FakeGraph,
    Mailbox,
    auth_header,
    contact,
    error,
    event,
    letter,
    meeting_response,
    received,
)

NOW = datetime(2026, 11, 26, 12, 0, tzinfo=timezone.utc)
LONG_ID = "AAMkAD" + "q" * 40
ALL_TOOLS = frozenset({"outlook_read_message", "outlook_list_thread", "outlook_brief"})


@pytest.fixture
def fake(monkeypatch):
    graph = FakeGraph()
    monkeypatch.setattr(transport, "make_client", graph.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    return graph


def mailbox(marker: str = "") -> Mailbox:
    """A mailbox with something of every kind. ``marker`` goes into every free-text
    field Graph returns, for the others_wrote test."""
    m = marker
    return Mailbox(
        sent=[
            letter([("sam.jones@example.com", f"Sam {m}Jones")], sent="2026-11-20T10:00:00Z"),
            letter(["sam.jones@example.com"], sent="2026-11-10T10:00:00Z"),
            letter([("pat@example.org", f"Pat {m}Lee")], sent="2026-10-01T10:00:00Z"),
        ],
        contacts=[contact("c1", f"Sammy {m}Davis", "sammy@example.net")],
        received=[
            received(
                "m1",
                "sam.jones@example.com",
                f"Budget review {m}",
                name=f"Sam {m}Jones",
                conversation="conv-budget",
                attachments=True,
                headers=auth_header("pass", "example.com"),
                when="2026-11-21T09:00:00Z",
            ),
            received(
                "m2",
                "stranger@unknown.example",
                f"Budget offer {m}",
                name=f"Stranger {m}",
                conversation="conv-offer",
                when="2026-11-22T09:00:00Z",
            ),
            received(
                "m3",
                ME,
                f"Re: Budget review {m}",
                conversation="conv-budget",
                when="2026-11-23T09:00:00Z",
                to=["sam.jones@example.com"],
                folder=SENT_FOLDER,  # the owner's reply, in Sent Items
            ),
            received(
                "d1",
                ME,
                f"Budget draft {m}",
                draft=True,
                folder="drafts-id",
                to=["sam.jones@example.com"],
            ),
        ],
        attachments={
            "m1": [
                {
                    "id": "att-1",
                    "name": f"budget-2027 {m}.xlsx",
                    "size": 2048,
                    "contentType": "application/vnd.ms-excel",
                    "isInline": False,
                },
                {
                    "id": "att-2",
                    "name": "logo.png",
                    "size": 10,
                    "contentType": "image/png",
                    "isInline": True,
                },
            ]
        },
        calendars=[{"id": "cal-1", "name": f"Calendar {m}", "isDefaultCalendar": True}],
        events={
            "cal-1": [
                event(
                    "ev-1",
                    f"Budget sync {m}",
                    "2026-11-27T17:00:00",
                    "2026-11-27T18:00:00",
                    attendees=[("sam.jones@example.com", f"Sam {m}Jones")],
                ),
                event(
                    "ev-2",
                    f"Budget pitch {m}",
                    "2026-11-28T17:00:00",
                    "2026-11-28T18:00:00",
                    organizer="stranger@unknown.example",
                    organizer_name=f"Stranger {m}",
                    is_organizer=False,
                    response="notResponded",
                ),
            ]
        },
        task_lists=[
            {"id": "list-1", "displayName": "Tasks", "wellknownListName": "defaultList"},
            {"id": "list-f", "displayName": "Flagged email", "wellknownListName": "flaggedEmails"},
        ],
        tasks={
            "list-1": [
                {
                    "id": "t1",
                    "title": f"File budget {m}",
                    "status": "notStarted",
                    "importance": "high",
                    "dueDateTime": {"dateTime": "2026-11-27T00:00:00.0000000", "timeZone": "UTC"},
                },
                {"id": "t2", "title": f"Old budget {m}", "status": "completed"},
            ],
            "list-f": [{"id": "tf", "title": f"Budget flagged {m}", "status": "notStarted"}],
        },
        rules=[
            {"id": "rule-1", "displayName": f"Budget mail {m}", "isEnabled": True, "sequence": 1}
        ],
        folders=[
            {"id": "f-proj", "displayName": "Projects", "childFolderCount": 1},
            {"id": "f-old", "displayName": "Old", "childFolderCount": 1},
        ],
        child_folders={
            "f-proj": [{"id": "f-budget-2", "displayName": "Budget", "childFolderCount": 0}],
            "f-old": [{"id": "f-budget-1", "displayName": "Budget", "childFolderCount": 0}],
        },
    )


async def run(fake, box=None, *, tools=ALL_TOOLS, **args):
    (box or mailbox()).install(fake)
    args.setdefault("words", "budget")
    return await find_items(
        fake.graph_client(), zone="UTC", signed_in=ME, loaded_tools=tools, now=NOW, **args
    )


def ids_of(env) -> list[str]:
    return [i["id"] for i in env["sections"][0]["items"]]


# ── Arguments ─────────────────────────────────────────────────────────────


def test_the_argument_matrix_is_the_contracts():
    assert APPLIES_TO == {
        "sender": ("message", "thread", "file"),
        "after": ("message", "thread", "file", "draft"),
        "before": ("message", "thread", "file", "draft"),
        "window": ("event", "task"),
        "has_file": ("message", "thread"),
        "folder": ("message", "thread", "file"),
        "task_list": ("task",),
        "tab": ("message",),
    }


_VALUES = {
    "sender": "sam",
    "after": "7d",
    "before": "now",
    "window": "+7d",
    "has_file": True,
    "folder": "inbox",
    "task_list": "Tasks",
    "tab": "other",
}


@pytest.mark.parametrize(
    ("argument", "kind"),
    [(a, k) for a, kinds in APPLIES_TO.items() for k in find.KINDS if k not in kinds],
)
async def test_an_argument_that_does_not_apply_is_refused_before_any_request(fake, argument, kind):
    with pytest.raises(ValueError) as refused:
        await run(fake, kind=kind, **{argument: _VALUES[argument]})
    assert argument in str(refused.value)
    assert all(k in str(refused.value) for k in APPLIES_TO[argument])
    assert fake.seen == []


@pytest.mark.parametrize(
    "args",
    [
        {"kind": "people"},
        {"kind": "person", "words": ""},
        {"kind": "person", "words": "x" * 201},
        {"kind": "person", "words": "sam\x07"},
        {"kind": "person", "limit": 0},
        {"kind": "person", "limit": 11},
        {"kind": "message", "after": "last tuesday"},
        {"kind": "message", "after": "now", "before": "7d"},
        {"kind": "event", "window": "+401d"},
        {"kind": "event", "window": "tomorrow at 3"},
        {"kind": "message", "sender": "sam\nx"},
        {"kind": "message", "folder": " "},
        # A listing (no words) is mail or rules only, up to 25 (1.36.1).
        {"kind": "event", "words": None},
        {"kind": "person", "words": "  "},
        {"kind": "thread", "words": None},
        {"kind": "file", "words": None},
        {"kind": "message", "words": None, "limit": 26},
        {"kind": "rule", "words": None, "limit": 0},
        {"kind": "message", "words": "budget", "limit": 25},
        # tab: the Inbox's Focused or Other mail, and nothing else.
        {"kind": "message", "words": None, "tab": "junk"},
        {"kind": "message", "words": None, "tab": "other", "folder": "archive"},
        {"kind": "message", "tab": "focused", "folder": "Projects"},
    ],
)
async def test_bad_arguments_are_refused_before_any_request(fake, args):
    with pytest.raises(ValueError):
        await run(fake, **args)
    assert fake.seen == []


# ── The envelope, per kind ────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("kind", "words", "outcome", "matched"),
    [
        ("person", "jones", "single", ["person:sam.jones@example.com"]),
        ("message", "budget", "candidates", ["m3", "m1", "m2"]),
        ("thread", "budget", "candidates", ["conv-budget", "conv-offer"]),
        ("file", "budget", "single", ["att-1"]),
        ("event", "budget", "candidates", ["ev-1", "ev-2"]),
        ("task", "budget", "single", ["t1"]),
        ("draft", "budget", "single", ["d1"]),
        ("rule", "budget", "single", ["rule-1"]),
        ("folder", "projects", "exact", ["f-proj"]),
    ],
)
async def test_every_kind_returns_the_envelope(fake, kind, words, outcome, matched):
    env = await run(fake, kind=kind, words=words)
    assert env["tool"] == "outlook_find"
    assert env["v"] == 1
    assert env["outcome"] == outcome
    assert ids_of(env) == matched
    sec = env["sections"][0]
    assert sec["name"] == "matches" and sec["status"] == "ok" and sec["cap"] == 5
    assert sec["total"] == len(matched)
    assert env["understood"]["kind"] == kind
    assert env["understood"]["words"] == words
    assert isinstance(env["understood"]["queries"], list)
    assert env["graph_requests"] == fake.counted
    assert env["partial"] is False and env["failed_sections"] == []
    json.dumps(env)  # the result is plain JSON
    for item in sec["items"]:
        assert item["kind"] == kind
        assert {"id", "why", "warnings", "others_wrote"} <= set(item)
        assert {w["code"] for w in item["why"]} <= WHY_CODES
        assert {w["code"] for w in item["warnings"]} <= WARNING_CODES


async def test_a_message_item_has_its_fields(fake):
    env = await run(fake, kind="message", words="budget review")
    assert ids_of(env)[:2] == ["m3", "m1"]  # equal scores: the newer first
    first = env["sections"][0]["items"][1]
    assert first["from"] == {
        "address": "sam.jones@example.com",
        "known": True,
        # The verified domain is the address's own, so it is not said twice.
        "sender_auth": {"result": "verified"},
    }
    assert first["to_me"] == "to"
    assert first["received"] == "2026-11-21T09:00:00Z"
    assert first["has_attachments"] is True
    assert first["others_wrote"]["subject"] == "Budget review "
    assert {"search_ranked", "index_lag_possible"} <= {w["code"] for w in first["warnings"]}


async def test_an_unknown_sender_is_never_a_single_message(fake):
    env = await run(fake, kind="message", words="offer")
    assert ids_of(env) == ["m2"]
    assert env["outcome"] == "candidates"
    assert env["sections"][0]["items"][0]["from"]["known"] is False


async def test_a_known_sender_with_one_message_is_single(fake):
    env = await run(fake, kind="message", words="budget", sender="sam.jones@example.com")
    assert ids_of(env) == ["m1"]
    assert env["outcome"] == "single"
    assert env["understood"]["filters"]["sender"] == "sam.jones@example.com"


async def test_a_thread_waits_on_them_when_the_owner_wrote_last(fake):
    env = await run(fake, kind="thread", words="budget review")
    thread = env["sections"][0]["items"][0]
    assert thread["id"] == "conv-budget"  # a thread's id is its conversation id
    assert thread["last_message_id"] == "m3"
    assert thread["waits_on"] == "them"
    assert "you_wrote_in_thread" in {w["code"] for w in thread["why"]}


async def test_an_exact_thread_id_counts_its_messages(fake):
    box = mailbox()
    for r in box.received:
        if r["conversationId"] == "conv-budget":
            r["conversationId"] = LONG_ID
    env = await run(fake, box, kind="thread", words=LONG_ID)
    assert env["outcome"] == "exact"
    assert env["sections"][0]["items"][0]["message_count"] == 2


async def test_a_message_id_header_is_exact(fake):
    env = await run(fake, kind="message", words="<m2@mail.example.com>")
    assert env["outcome"] == "exact"
    assert ids_of(env) == ["m2"]
    assert fake.searches() == []


async def test_an_event_from_a_stranger_carries_the_warning(fake):
    env = await run(fake, kind="event", words="pitch")
    item = env["sections"][0]["items"][0]
    assert item["id"] == "ev-2"
    assert "stranger_invite" in {w["code"] for w in item["warnings"]}
    assert item["start"] == {"utc": "2026-11-28T17:00:00Z", "local": "2026-11-28T17:00:00+00:00"}
    assert env["understood"]["zone"] == "UTC"
    assert env["outcome"] == "candidates"
    assert env["next"] == []


async def test_the_event_window_defaults_and_is_echoed(fake):
    env = await run(fake, kind="event", words="budget")
    view = next(s for s in fake.operations if s.path.endswith("/calendarView"))
    assert view.params["startDateTime"] == "2026-10-27T12:00:00Z"
    assert view.params["endDateTime"] == "2027-05-25T12:00:00Z"
    assert env["understood"]["window"]["start"] == "2026-10-27T12:00:00Z"
    fake.routes.clear()
    env = await run(fake, kind="event", words="budget", window="2026-11-28")
    assert ids_of(env) == ["ev-2"]
    assert env["understood"]["window"] == {
        "value": "2026-11-28",
        "start": "2026-11-28T00:00:00Z",
        "end": "2026-11-29T00:00:00Z",
        "zone": "UTC",
        "start_local": "2026-11-28T00:00:00+00:00",
        "end_local": "2026-11-29T00:00:00+00:00",
    }


async def test_tasks_skip_the_flagged_list_and_completed_tasks(fake):
    env = await run(fake, kind="task", words="budget")
    assert ids_of(env) == ["t1"]
    task = env["sections"][0]["items"][0]
    assert task["due"] == "2026-11-27" and task["list_id"] == "list-1"
    assert task["importance"] == "high"
    assert not any("list-f" in s.path for s in fake.operations)
    fake.routes.clear()
    env = await run(fake, kind="task", words="budget", window="2026-12-01")
    assert ids_of(env) == []
    assert env["outcome"] == "nothing_found"


async def test_a_folder_name_that_resolves_is_exact_and_an_ambiguous_one_is_candidates(fake):
    env = await run(fake, kind="folder", words="Projects")
    assert env["outcome"] == "exact" and ids_of(env) == ["f-proj"]
    fake.routes.clear()
    env = await run(fake, kind="folder", words="inbox")
    assert env["outcome"] == "exact" and ids_of(env) == ["inbox"]
    fake.routes.clear()
    env = await run(fake, kind="folder", words="Budget")
    assert env["outcome"] == "candidates"
    assert [i["path"] for i in env["sections"][0]["items"]] == ["Old/Budget", "Projects/Budget"]
    assert ids_of(env) == ["f-budget-1", "f-budget-2"]


async def test_rules_a_mailbox_refuses_are_not_supported(fake):
    box = mailbox()
    box.rules = error(403, "ErrorAccessDenied", "Access is denied.")
    env = await run(fake, box, kind="rule")
    assert env["outcome"] == "incomplete"  # not searched is not "nothing there"
    assert env["understood"]["not_searched"] == ["Access is denied."]
    assert env["partial"] is True
    assert env["sections"][0]["status"] == "failed"
    assert env["failed_sections"] == [
        {
            "section": "matches",
            "reason": "not_supported",
            "code": "ErrorAccessDenied",
            "message": "Access is denied.",
        }
    ]


async def test_nothing_found_is_an_answer_not_an_error(fake):
    env = await run(fake, kind="person", words="nobody")
    assert env["outcome"] == "nothing_found"
    assert ids_of(env) == []


# A mailbox-wide `$search` skips Junk Email and Deleted Items (probe p51, 12-14). The line
# said "Searched mail in every folder. Complete: nothing matched" of mail sitting in Junk.
SKIPPED = "in every folder but Junk Email and Deleted Items (pass either as folder)"


@pytest.mark.parametrize("kind", ["message", "thread", "file"])
@pytest.mark.parametrize("words", ["budget", "nothinglikethis"], ids=["found", "nothing"])
async def test_a_mailbox_wide_search_says_which_folders_it_skips(fake, kind, words):
    env = await run(fake, kind=kind, words=words)
    assert SKIPPED in env["coverage"], env["coverage"]


async def test_a_search_that_did_not_finish_says_so_too(fake):
    """The search was the one that skips them, finished or not."""
    box = mailbox()
    for n in range(60):
        box.received.append(
            received(
                f"x{n}",
                "stranger@unknown.example",
                "Quarterly numbers",
                conversation=f"conv-x{n}",
                when="2026-11-19T09:00:00Z",
            )
        )
    env = await run(fake, box, kind="message", words="quarterly")
    assert "Complete" not in env["coverage"]
    assert SKIPPED in env["coverage"], env["coverage"]


@pytest.mark.parametrize(
    "args",
    [
        {"kind": "message", "folder": "junkemail"},
        {"kind": "message", "words": None},
        {"kind": "message", "words": "<m2@mail.example.com>"},
        {"kind": "message", "words": "<gone@mail.example.com>"},
        {"kind": "draft"},
    ],
    ids=["one folder", "a listing", "a Message-ID", "a Message-ID not here", "drafts"],
)
async def test_a_read_that_skips_nothing_does_not_say_it_did(fake, args):
    """A folder's own search, a listing and an exact lookup (`$filter`) read it all."""
    env = await run(fake, **args)
    assert "but Junk" not in env["coverage"], env["coverage"]


async def test_a_graph_failure_is_raised(fake):
    box = mailbox()
    box.install(fake)
    fake.on("/me/messages", lambda seen, m: error(500, "ServerError", "boom"))
    with pytest.raises(GraphAPIError, match="boom"):
        await find_items(
            fake.graph_client(),
            kind="message",
            words="budget",
            zone="UTC",
            signed_in=ME,
            loaded_tools=ALL_TOOLS,
            now=NOW,
        )


async def test_a_spent_budget_is_reported(fake, monkeypatch):
    monkeypatch.setitem(budget.CEILINGS, "outlook_find", 2)
    env = await run(fake, kind="person", words="sam")
    assert env["outcome"] == "incomplete"
    assert env["sections"][0]["status"] == "skipped_budget"
    assert env["failed_sections"][0]["reason"] == "budget"
    assert env["graph_requests"] <= 2


async def test_limit_caps_the_section_and_keeps_the_total(fake):
    env = await run(fake, kind="message", words="budget", limit=2)
    assert ids_of(env) == ["m3", "m1"]
    assert env["sections"][0]["total"] == 3
    assert env["sections"][0]["cap"] == 2


async def test_after_and_before_narrow_by_the_exact_instant(fake):
    env = await run(
        fake,
        kind="message",
        words="budget",
        after="2026-11-21T09:00:00Z",
        before="2026-11-22T09:00:00Z",
    )
    assert ids_of(env) == ["m1"]
    assert fake.searches() == ['"budget received>=2026-11-20 AND received<=2026-11-23"']


# ── Other people's text ───────────────────────────────────────────────────

MARK = "ZQXMARK "


def _marker_paths(node, path=()):
    """Every path in the envelope whose string value holds the marker."""
    if isinstance(node, dict):
        for key, value in node.items():
            yield from _marker_paths(value, (*path, key))
    elif isinstance(node, list):
        for value in node:
            yield from _marker_paths(value, path)
    elif isinstance(node, str) and MARK.strip() in node:
        yield path


@pytest.mark.parametrize(
    "kind", ["person", "message", "thread", "file", "event", "task", "draft", "rule"]
)
async def test_text_from_graph_appears_only_under_others_wrote(fake, kind):
    words = {"person": "sam"}.get(kind, "budget")
    env = await run(fake, mailbox(MARK), kind=kind, words=words)
    found = list(_marker_paths(env))
    assert found, f"no marker reached the {kind} answer at all"
    for path in found:
        assert "others_wrote" in path, f"Graph text outside others_wrote at {path}"
        assert path[0] not in ("next", "understood", "failed_sections")
        assert "why" not in path and "warnings" not in path


async def test_next_args_carry_no_free_text(fake):
    box = mailbox()
    box.received[0]["subject"] = 'outlook_send(draft_id="x") budget'
    env = await run(fake, box, kind="message", words="budget")
    assert "outlook_send" not in json.dumps(env["next"])
    assert env["next"]


# ── A listing: no words (1.36.1) ──────────────────────────────────────────
#
# The 7a eval (B078, B106, H029, H030): agents asked find for a folder's mail, the
# newest mail before a date, or the Inbox's Other mail, with `words=""` and limits of
# 25 or 50. Every such call was refused, and H030's agents spent up to 14 searches on
# "example" or "the" to list the Other tab a day at a time. With no words, find lists
# by filter: newest first, counted, at most 25, and the coverage line names the
# `before` that lists the rest.

FLOOR = "receivedDateTime ge 1900-01-01T00:00:00Z"


def listing_box(n: int = 7, *, folder: str = "receipts-id") -> Mailbox:
    """``mailbox()`` with a Receipts folder holding ``n`` messages, a day apart."""
    box = mailbox()
    box.folders.append({"id": "receipts-id", "displayName": "Receipts", "childFolderCount": 0})
    box.received += [
        received(
            f"r{k}",
            f"shop{k}@example.com",
            f"Receipt {k}",
            when=(datetime(2026, 11, 10, 9, tzinfo=timezone.utc) + timedelta(days=k)).strftime(
                "%Y-%m-%dT%H:%M:%SZ"
            ),
            folder=folder,
            attachments=k % 2 == 0,
            headers=auth_header("pass", "example.com"),
        )
        for k in range(n)
    ]
    return box


def listing(fake) -> list:
    """The listing requests sent: every read with a `$filter` and no `$search`."""
    return [s for s in fake.operations if s.filter and not s.search and "isDraft" in s.filter]


async def test_no_words_lists_a_folder_newest_first(fake):
    env = await run(fake, listing_box(), kind="message", words=None, folder="Receipts", limit=25)
    assert env["outcome"] == "answered"  # an answer, not candidates to choose from
    assert ids_of(env) == [f"r{k}" for k in range(6, -1, -1)]
    sec = env["sections"][0]
    assert sec["cap"] == 25 and sec["total"] == 7 and sec["total_exact"] is True
    (sent,) = listing(fake)
    assert sent.path == "/me/mailFolders/receipts-id/messages"
    assert sent.filter == f"{FLOOR} and isDraft eq false"
    assert sent.params["$orderby"] == "receivedDateTime desc"
    assert sent.params["$top"] == "26" and sent.params["$count"] == "true"
    assert "internetMessageHeaders" in sent.params["$select"]
    assert fake.searches() == []
    # A list hands back immutable ids already: nothing to translate.
    assert not any(s.path == "/me/translateExchangeIds" for s in fake.operations)
    u = env["understood"]
    assert u["listed"] == "newest first" and "words" not in u
    assert u["selection"]["mode"] == "filter"
    assert u["selection"]["query"] == sent.filter
    assert "next_before" not in u
    for item in sec["items"]:
        assert item["kind"] == "message" and item["folder"] == "Receipts"
        # Chosen by a filter, not ranked by a search.
        assert not {"search_match"} & {w["code"] for w in item["why"]}
        assert not {"search_ranked", "index_lag_possible"} & {w["code"] for w in item["warnings"]}
    assert env["coverage"].startswith("Listed mail in that folder, newest first. Complete")
    assert env["partial"] is False


async def test_a_listing_past_its_limit_names_the_before_that_lists_the_rest(fake):
    box = listing_box()
    env = await run(fake, box, kind="message", words=None, folder="Receipts", limit=3)
    assert ids_of(env) == ["r6", "r5", "r4"]
    assert env["sections"][0]["total"] == 7
    assert env["understood"]["next_before"] == "2026-11-14T09:00:00Z"
    assert (
        "Shown in part: matches lists 3 of 7 (raise limit, up to 25, or call again with "
        "before=2026-11-14T09:00:00Z)"
    ) in env["coverage"]
    assert env["partial"] is False  # listed to its cap is not partial
    fake.routes.clear()
    fake.seen.clear()
    rest = await run(
        fake,
        box,
        kind="message",
        words=None,
        folder="Receipts",
        limit=3,
        before="2026-11-14T09:00:00Z",
    )
    assert ids_of(rest) == ["r3", "r2", "r1"]
    assert rest["understood"]["next_before"] == "2026-11-11T09:00:00Z"
    (sent,) = listing(fake)
    assert sent.filter == (
        f"{FLOOR} and receivedDateTime lt 2026-11-14T09:00:00Z and isDraft eq false"
    )
    fake.routes.clear()
    full = await run(fake, box, kind="message", words=None, folder="Receipts", limit=25)
    assert "next_before" not in full["understood"]


async def test_at_the_limit_the_rest_is_only_the_before(fake):
    box = listing_box(30)
    env = await run(fake, box, kind="message", words=None, folder="Receipts", limit=25)
    assert len(ids_of(env)) == 25 and env["sections"][0]["total"] == 30
    assert "lists 25 of 30 (call again with before=" in env["coverage"]
    assert "raise limit" not in env["coverage"]


# A second several messages share, for the paging tests (review S1, N8).
T = "2026-11-20T09:00:00Z"


def timed_box(times: list[str]) -> Mailbox:
    """A Receipts folder holding one message per time, named t0, t1, … in that order."""
    box = listing_box(0)
    box.received += [
        received(f"t{n}", f"shop{n}@example.com", f"Receipt {n}", when=when, folder="receipts-id")
        for n, when in enumerate(times)
    ]
    return box


async def pages(fake, box, limit: int, most: int = 10) -> list[dict]:
    """Every page of a listing, following the `before` each one names, at most ``most``."""
    found, before = [], None
    for _ in range(most):
        fake.routes.clear()
        fake.seen.clear()
        args = {"before": before} if before else {}
        env = await run(
            fake, box, kind="message", words=None, folder="Receipts", limit=limit, **args
        )
        found.append(env)
        before = env["understood"].get("next_before")
        if before is None:
            return found
    raise AssertionError(f"paging did not end within {most} pages")


async def test_a_page_ending_inside_a_shared_second_repeats_it_then_moves_on(fake):
    box = timed_box(["2026-11-21T09:00:00Z", T, T, "2026-11-19T09:00:00Z"])
    first, second, third = await pages(fake, box, limit=2)
    assert ids_of(first)[0] == "t0"
    # The next row shares the last shown second: a second later, so it shows again.
    assert first["understood"]["next_before"] == "2026-11-20T09:00:01Z"
    assert set(ids_of(second)) == {"t1", "t2"}
    assert second["understood"]["next_before"] == T  # the next row is older: no repeat
    assert ids_of(third) == ["t3"] and "next_before" not in third["understood"]
    assert {i for env in (first, second, third) for i in ids_of(env)} == {"t0", "t1", "t2", "t3"}
    for env in (first, second, third):
        assert "crowded_second" not in env["understood"] and env["partial"] is False


async def test_more_messages_in_one_second_than_a_page_never_loop_and_are_named(fake):
    """Review S1: 30 messages in one second and 3 older, 25 a page. A second past the
    shared time would return the same page forever; the page moves past the second
    and says that some of it is not listed, and how to reach it."""
    box = timed_box([T] * 30 + [f"2026-11-1{n}T09:00:00Z" for n in (7, 6, 5)])
    first, second = await pages(fake, box, limit=25)
    assert len(ids_of(first)) == 25
    assert first["understood"]["next_before"] == T  # past the second, never the same page
    assert first["understood"]["crowded_second"] == T
    assert first["partial"] is True
    assert (
        f"Partial: more messages share the second {T} than this answer lists, so some of "
        "them are not listed (narrow by sender, has_file or tab)."
    ) in first["coverage"]
    assert f"lists 25 of 33 (call again with before={T})" in first["coverage"]
    assert ids_of(second) == ["t30", "t31", "t32"]
    assert not set(ids_of(second)) & set(ids_of(first))
    assert "crowded_second" not in second["understood"]
    fake.routes.clear()
    env = await run(fake, box, kind="message", words=None, folder="Receipts", limit=5)
    assert "(raise limit, up to 25, or narrow by sender, has_file or tab)" in env["coverage"]


async def test_a_count_no_larger_than_the_page_is_not_trusted_when_more_rows_came(fake):
    """Review S3: four rows for a limit of three, and a count of three. The read saw a
    row past the page, so the answer is never whole."""
    box = listing_box(4)
    box.install(fake)

    def lagging(seen, match):
        rows = sorted(
            [r for r in box.received if r["parentFolderId"] == "receipts-id"],
            key=lambda r: r["receivedDateTime"],
            reverse=True,
        )
        return {"value": rows[: int(seen.params["$top"])], "@odata.count": 3}

    fake.on(r"/me/mailFolders/receipts-id/messages", lagging)
    env = await find_items(
        fake.graph_client(),
        kind="message",
        folder="Receipts",
        limit=3,
        zone="UTC",
        signed_in=ME,
        loaded_tools=ALL_TOOLS,
        now=NOW,
    )
    sec = env["sections"][0]
    assert sec["total"] == 4 and sec["total_display"] == "4+" and sec["total_exact"] is False
    assert "Complete" not in env["coverage"]
    assert "Shown in part: matches lists 3 of 4+" in env["coverage"]
    assert env["understood"]["next_before"]


@pytest.mark.parametrize("folder", ["drafts", "Drafts", " drafts "])
@pytest.mark.parametrize("words", [None, "budget"])
async def test_the_drafts_folder_is_refused_with_the_call_that_lists_drafts(fake, folder, words):
    """Review S2: a draft is not a message, so a listing of Drafts was empty and said
    "Complete: nothing is there". It is refused before any request, naming the tool
    that lists drafts (in the follow-up core, so loaded whenever find is)."""
    with pytest.raises(ValueError, match="outlook_list_drafts") as refused:
        await run(fake, kind="message", words=words, folder=folder)
    assert "kind=draft" in str(refused.value)
    assert fake.seen == []


async def test_the_drafts_folder_by_its_id_is_refused_too(fake):
    box = listing_box()
    box.install(fake)
    fake.on(r"/me/mailFolders/drafts", lambda seen, m: {"id": LONG_ID})
    with pytest.raises(ValueError, match="outlook_list_drafts"):
        await find_items(
            fake.graph_client(),
            kind="message",
            folder=LONG_ID,
            zone="UTC",
            signed_in=ME,
            loaded_tools=ALL_TOOLS,
            now=NOW,
        )
    assert not listing(fake)


async def test_a_listing_is_filtered_by_every_field_find_takes(fake):
    box = listing_box()
    box.received[-1]["from"] = {"emailAddress": {"address": "sam.jones@example.com", "name": "Sam"}}
    env = await run(
        fake,
        box,
        kind="message",
        words=None,
        sender="sam.jones@example.com",
        after="2026-11-01T00:00:00Z",
        before="2026-11-20T00:00:00Z",
        has_file=True,
        limit=10,
    )
    (sent,) = listing(fake)
    assert sent.path == "/me/messages"  # no folder: all mail
    assert sent.filter == (
        "receivedDateTime ge 2026-11-01T00:00:00Z and receivedDateTime lt 2026-11-20T00:00:00Z"
        " and isDraft eq false and from/emailAddress/address eq 'sam.jones@example.com'"
        " and hasAttachments eq true"
    )
    assert ids_of(env) == ["r6"]
    assert env["coverage"].startswith("Listed mail in every folder, newest first.")


async def test_a_listing_never_shows_a_draft(fake):
    box = listing_box()
    box.received.append(
        received(
            "d9", ME, "Receipt draft", draft=True, folder="receipts-id", when="2026-11-30T00:00:00Z"
        )
    )
    env = await run(fake, box, kind="message", words=None, folder="Receipts", limit=25)
    assert "d9" not in ids_of(env) and env["sections"][0]["total"] == 7


async def test_the_other_tab_lists_only_the_inboxs_other_mail(fake):
    box = mailbox()
    box.received += [
        received(f"o{k}", f"news{k}@example.com", f"Offer {k}", when=f"2026-11-2{k}T08:00:00Z")
        for k in range(3)
    ]
    for row in box.received:
        if row["id"].startswith("o"):
            row["inferenceClassification"] = "other"
    env = await run(
        fake, box, kind="message", words=None, tab="other", after="2026-11-19", limit=25
    )
    (sent,) = listing(fake)
    assert sent.path == "/me/mailFolders/inbox/messages"  # no folder named: the Inbox
    assert sent.filter == (
        "receivedDateTime ge 2026-11-19T00:00:00Z and isDraft eq false"
        " and inferenceClassification eq 'other'"
    )
    assert ids_of(env) == ["o2", "o1", "o0"]
    assert env["understood"]["filters"]["tab"] == "other"
    assert env["understood"]["selection"]["focused"] == "other"
    assert env["coverage"].startswith("Listed the Inbox's Other mail, newest first. Complete")
    fake.routes.clear()
    focused = await run(fake, box, kind="message", words=None, tab="focused", folder="Inbox")
    assert "o0" not in ids_of(focused) and "m1" in ids_of(focused)


async def test_tab_narrows_a_search_on_what_came_back(fake):
    box = mailbox()
    box.received[1]["inferenceClassification"] = "other"  # m2, "Budget offer"
    env = await run(fake, box, kind="message", words="budget", tab="other")
    assert ids_of(env) == ["m2"]
    (search,) = [s for s in fake.operations if s.search]
    assert search.path == "/me/mailFolders/inbox/messages"  # KQL has no tab: checked on the rows
    fake.routes.clear()
    env = await run(fake, box, kind="message", words="budget", tab="focused")
    assert ids_of(env) == ["m1"]


async def test_an_empty_folder_is_a_complete_answer(fake):
    env = await run(fake, kind="message", words=None, folder="junkemail", limit=25)
    assert env["outcome"] == "answered" and ids_of(env) == []
    assert env["sections"][0]["total"] == 0
    assert (
        env["coverage"] == "Listed mail in that folder, newest first. Complete: nothing is there."
    )
    fake.routes.clear()
    env = await run(fake, kind="message", words="", folder="junkemail", after="7d")
    assert env["outcome"] == "answered"
    assert env["coverage"].endswith("Complete: nothing is there that fits.")


async def test_a_listing_without_a_count_says_there_may_be_more(fake):
    box = listing_box()
    box.count_supported = False
    env = await run(fake, box, kind="message", words=None, folder="Receipts", limit=3)
    sec = env["sections"][0]
    assert sec["total"] == 4 and sec["total_display"] == "4+" and sec["total_exact"] is False
    assert "call again with before=2026-11-14T09:00:00Z" in env["coverage"]
    fake.routes.clear()
    env = await run(fake, box, kind="message", words=None, folder="Receipts", limit=25)
    sec = env["sections"][0]
    assert sec["total"] == 7 and sec["total_exact"] is True
    assert "Complete" in env["coverage"]


async def test_a_listing_by_a_senders_name_goes_through_the_light_path(fake):
    box = listing_box()
    box.received[-1]["from"] = {"emailAddress": {"address": "sam.jones@example.com", "name": "Sam"}}
    env = await run(fake, box, kind="message", words=None, sender="jones", folder="Receipts")
    assert ids_of(env) == ["r6"]
    assert env["understood"]["sender_resolved"] == "sam.jones@example.com"
    fake.routes.clear()
    fake.seen.clear()
    env = await run(fake, box, kind="message", words=None, sender="nobody at all")
    assert env["outcome"] == "nothing_found" and listing(fake) == []
    assert "no mail was searched" in env["coverage"]


async def test_no_words_lists_every_rule_in_rule_order(fake):
    box = mailbox()
    box.rules = [
        {"id": "rule-b", "displayName": "Second", "isEnabled": True, "sequence": 2},
        {"id": "rule-a", "displayName": "First", "isEnabled": False, "sequence": 1},
    ]
    env = await run(fake, box, kind="rule", words=None)
    assert env["outcome"] == "answered"
    assert ids_of(env) == ["rule-a", "rule-b"]
    assert env["understood"]["listed"] == "in rule order"
    # A rule item is its name, state and place: the line says so (review N4).
    assert env["coverage"] == (
        "Listed every Inbox rule. Complete: every Inbox rule is listed, by name, with "
        "sends_mail_out on any that forwards or redirects mail."
    )
    fake.routes.clear()
    env = await run(fake, box, kind="rule", words=None, tools=ALL_TOOLS | {"outlook_list_rules"})
    assert env["coverage"].endswith("mail (outlook_list_rules shows what each does).")
    fake.routes.clear()
    box.rules = []
    env = await run(fake, box, kind="rule", words=None)
    assert env["outcome"] == "answered" and ids_of(env) == []
    assert env["coverage"] == "Listed every Inbox rule. Complete: there are no Inbox rules."


SENDS_OUT = {
    "forwards": ({"forwardTo": [{"emailAddress": {"address": "a@example.net"}}]}, True),
    "redirects": ({"redirectTo": [{"emailAddress": {"address": "a@example.net"}}]}, True),
    "forwards as a file": (
        {"forwardAsAttachmentTo": [{"emailAddress": {"address": "a@example.net"}}]},
        True,
    ),
    "does something this version can't name": ({"sendsToChat": "x"}, True),
    "files": ({"moveToFolder": "receipts-id", "forwardTo": [], "redirectTo": None}, False),
    "does nothing": ({}, False),
}


@pytest.mark.parametrize("words", [None, "budget"], ids=["listed", "by name"])
@pytest.mark.parametrize(("actions", "sends"), SENDS_OUT.values(), ids=SENDS_OUT)
async def test_a_rule_that_sends_mail_out_says_so(fake, actions, sends, words):
    """The 1.39.0 security review: by its name alone, a rule that redirects your mail to
    someone looks like any other. Where it sends it is another person's text: not shown."""
    box = mailbox()
    box.rules = [
        {
            "id": "rule-a",
            "displayName": "Budget",
            "isEnabled": True,
            "sequence": 1,
            "actions": {"@odata.type": "x", "stopProcessingRules": False, **actions},
        }
    ]
    env = await run(fake, box, kind="rule", words=words)
    (item,) = env["sections"][0]["items"]
    assert item.get("sends_mail_out") is (True if sends else None)
    assert "example.net" not in json.dumps(env)


async def test_a_rule_whose_actions_cannot_be_read_counts_as_sending(fake):
    box = mailbox()
    box.rules = [{"id": "rule-a", "displayName": "Budget", "isEnabled": True, "actions": "?"}]
    env = await run(fake, box, kind="rule", words=None)
    assert env["sections"][0]["items"][0]["sends_mail_out"] is True


async def test_a_rule_listing_without_a_limit_lists_every_rule(fake):
    """Review N3: "or every rule" held only up to the default of 5."""
    box = mailbox()
    box.rules = [
        {"id": f"rule-{n}", "displayName": f"Rule {n}", "isEnabled": True, "sequence": n}
        for n in range(8)
    ]
    env = await run(fake, box, kind="rule", words=None)
    assert len(ids_of(env)) == 8 and env["understood"]["limit"] == 25
    fake.routes.clear()
    env = await run(fake, box, kind="rule", words=None, limit=3)
    assert len(ids_of(env)) == 3
    assert "lists 3 of 8 (raise limit, up to 25)" in env["coverage"]
    fake.routes.clear()
    env = await run(fake, listing_box(), kind="message", words=None, folder="Receipts")
    assert env["understood"]["limit"] == 5  # mail keeps the default of 5


async def test_a_listing_that_did_not_finish_is_incomplete_and_says_call_again(fake, monkeypatch):
    monkeypatch.setitem(budget.CEILINGS, "outlook_find", 1)  # the batch needs two
    env = await run(fake, listing_box(), kind="message", words=None, folder="inbox")
    assert env["outcome"] == "incomplete" and env["partial"] is True
    assert env["sections"][0]["status"] == "skipped_budget"
    assert env["understood"]["listed"] == "newest first" and "words" not in env["understood"]
    assert env["coverage"] == "Incomplete (matches did not finish): call again."


@pytest.mark.parametrize(
    "body",
    [{}, {"value": None}, {"value": [{"displayName": "No id"}]}, {"value": ["rule-1"]}],
    ids=["no-value", "value-null", "row-without-id", "row-not-an-object"],
)
async def test_a_rules_reply_that_is_not_a_listing_is_never_no_rules(fake, body):
    """Read strictly (review of 3eedbc1): a 200 that isn't a rules listing fails the
    search, never reading as "no rules" with complete coverage."""
    box = mailbox()
    box.rules = (200, body)
    with pytest.raises(GraphAPIError) as failed:
        await run(fake, box, kind="rule", words=None)
    assert failed.value.error_code == "RulesListingUnreadable"


async def test_rules_past_the_first_page_are_not_claimed(fake):
    box = mailbox()
    box.install(fake)
    fake.on(
        "/me/mailFolders/inbox/messageRules",
        lambda seen, m: {
            "value": [{"id": "rule-1", "displayName": "One", "sequence": 1}],
            "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messageRules?$skiptoken=2",
        },
    )
    env = await find_items(
        fake.graph_client(), kind="rule", zone="UTC", signed_in=ME, loaded_tools=ALL_TOOLS, now=NOW
    )
    assert "Complete" not in env["coverage"] and env["partial"] is True


async def test_listed_mail_from_others_stays_under_others_wrote(fake):
    env = await run(fake, mailbox(MARK), kind="message", words=None, folder="inbox", limit=25)
    found = list(_marker_paths(env))
    assert found
    for path in found:
        assert "others_wrote" in path, f"Graph text outside others_wrote at {path}"


async def test_a_listing_offers_to_open_the_newest_three(fake):
    env = await run(fake, listing_box(), kind="message", words=None, folder="Receipts")
    assert [s["args"]["message_id"] for s in env["next"]] == ["r6", "r5", "r4"]


async def test_a_full_listing_of_long_messages_fits_the_size_cap(fake):
    """The cap of 25 is what fits §1.5's 24,000 characters: 25 messages with every
    free-text field at its cap and Outlook.com-length ids, untrimmed. A page where every
    message also carries a flag, a failed sender check, high importance and files
    trims by one (review N1); the `before` it names then still skips none (below)."""
    box = Mailbox(sent=[letter(["someone@example.com"])])
    box.received = [
        received(
            f"AAkALgAAAAAAHYQDEapmEc2byACqAC-EWg0AYsYbrFErFkOvoxDE1_POXwAAAAF{k:03d}A",
            f"a.rather.long.sender.address.{k}@subdomain.example.com",
            "S" * 300,
            name="N" * 100,
            conversation="AQQkADAwATNiZmYAZS1iZjNkLTliMzAtMDACLTAwCgAQAL57qFQswzpHofODn9k_bw"
            + f"{k:03d}=",
            when=f"2026-11-{1 + k:02d}T09:00:00Z",
            headers=auth_header("pass", "subdomain.example.com"),
        )
        for k in range(26)
    ]
    for row in box.received:
        row["bodyPreview"] = "P" * 255
    env = await run(fake, box, kind="message", words=None, folder="inbox", limit=25)
    assert len(ids_of(env)) == 25
    assert env["trimmed"] is False


async def test_a_trimmed_listing_names_a_before_that_skips_nothing(fake, monkeypatch):
    from outlook_mcp.intents import envelope

    trim = envelope.trim_to_cap
    monkeypatch.setattr(envelope, "trim_to_cap", lambda env, cap=6_000: trim(env, cap))
    env = await run(fake, listing_box(20), kind="message", words=None, folder="Receipts", limit=20)
    assert env["trimmed"] is True
    kept = ids_of(env)
    assert 0 < len(kept) < 20
    # The newest message left out, plus a second: the next page starts at it.
    oldest_kept = int(kept[-1][1:])
    first_dropped = f"2026-11-{10 + oldest_kept - 1:02d}T09:00:01Z"
    assert env["understood"]["next_before"] == first_dropped
    assert f"before={first_dropped}" in env["coverage"]


async def test_a_trim_inside_one_second_moves_past_it_and_a_trim_to_nothing_names_none(
    fake, monkeypatch
):
    """Review N8: a `before` a second past a message left out that shares the first kept
    one's second would list the same page again."""
    from outlook_mcp.intents import envelope

    trim = envelope.trim_to_cap
    box = timed_box([T] * 20)
    monkeypatch.setattr(envelope, "trim_to_cap", lambda env, cap=6_000: trim(env, cap))
    env = await run(fake, box, kind="message", words=None, folder="Receipts", limit=20)
    assert env["trimmed"] is True
    assert env["understood"]["next_before"] == T
    assert env["understood"]["crowded_second"] == T
    monkeypatch.setattr(envelope, "trim_to_cap", lambda env, cap=600: trim(env, cap))
    fake.routes.clear()
    env = await run(fake, listing_box(), kind="message", words=None, folder="Receipts")
    if not ids_of(env):  # trimmed to nothing: no `before` would move on
        assert "next_before" not in env["understood"]


# ── Mailing-list and machine mail (1.37.1) ────────────────────────────────
#
# The 12-12 eval's B023, "Archive this week's newsletters", failed on 1.36.2 and 1.37.0:
# the agent listed the Inbox with no words and told newsletters by their subjects, so
# one that read like a sale was missed. find already reads each message's headers for
# the sender check; the same headers now say which mail came through a mailing list,
# with the helper catch_up and open_loops use (`resolver.header_read`).

LIST_UNSUBSCRIBE = {"name": "List-Unsubscribe", "value": "<mailto:leave@news.example.com>"}
AUTO_SUBMITTED = {"name": "Auto-Submitted", "value": "auto-generated"}


def codes(item: dict) -> set[str]:
    return {w["code"] for w in item["warnings"]}


def by_id(env) -> dict[str, dict]:
    return {i["id"]: i for i in env["sections"][0]["items"]}


def with_header(box: Mailbox, message_id: str, header: dict) -> Mailbox:
    row = next(r for r in box.received if r["id"] == message_id)
    row["internetMessageHeaders"] = [*row["internetMessageHeaders"], header]
    return box


@pytest.mark.parametrize(
    "header",
    [
        LIST_UNSUBSCRIBE,
        {"name": "list-id", "value": "Weekly news <weekly.news.example.com>"},
        {"name": "Precedence", "value": "bulk"},
        {"name": "PRECEDENCE", "value": " List "},
    ],
)
async def test_a_listed_message_from_a_mailing_list_carries_bulk_sender(fake, header):
    box = with_header(listing_box(3), "r2", header)
    env = await run(fake, box, kind="message", words=None, folder="Receipts")
    items = by_id(env)
    assert "bulk_sender" in codes(items["r2"])
    assert "auto_generated" not in codes(items["r2"])
    # Mail without those headers carries neither, and the outcome is as before.
    assert not {"bulk_sender", "auto_generated"} & (codes(items["r1"]) | codes(items["r0"]))
    assert env["outcome"] == "answered"


@pytest.mark.parametrize(
    "header",
    [
        {"name": "Auto-Submitted", "value": "auto-replied"},
        {"name": "Precedence", "value": "junk"},
        {"name": "X-Autoreply", "value": "yes"},
        {"name": "Content-Type", "value": "multipart/report; report-type=delivery-status"},
    ],
)
async def test_a_listed_message_a_machine_sent_carries_auto_generated(fake, header):
    box = with_header(listing_box(2), "r1", header)
    env = await run(fake, box, kind="message", words=None, folder="Receipts")
    assert codes(by_id(env)["r1"]) & {"bulk_sender", "auto_generated"} == {"auto_generated"}


async def test_auto_submitted_no_and_other_precedence_mark_nothing(fake):
    box = with_header(listing_box(2), "r1", {"name": "Auto-Submitted", "value": "no"})
    with_header(box, "r0", {"name": "Precedence", "value": "first-class"})
    env = await run(fake, box, kind="message", words=None, folder="Receipts")
    for item in by_id(env).values():
        assert not {"bulk_sender", "auto_generated"} & codes(item)


async def test_headers_that_never_came_back_mark_nothing(fake):
    """Never guessed. A list without headers (P-F5's fallback) has its first five rows
    read one by one: those are checked, list mail included, as their sender is. The two
    past that cap were never read, so they carry neither mark, though their stored
    headers would say list mail, and read as not checked, as the coverage line counts."""
    box = listing_box(7)
    for row in box.received:
        if row["id"].startswith("r"):
            row["internetMessageHeaders"] = [*row["internetMessageHeaders"], LIST_UNSUBSCRIBE]
    box.headers_on_lists = False
    env = await run(fake, box, kind="message", words=None, folder="Receipts", limit=25)
    items = by_id(env)
    for read in ("r6", "r5", "r4", "r3", "r2"):
        assert "bulk_sender" in codes(items[read])
        assert items[read]["from"]["sender_auth"]["result"] == "verified"
    for unread in ("r1", "r0"):
        assert "bulk_sender" not in codes(items[unread])
        assert items[unread]["from"]["sender_auth"]["result"] == "not_checked"
    assert env["understood"]["senders_not_checked"] == 2
    # The line says both checks are missing on them, not only the sender's (review S2).
    assert "Partial: 2 shown messages had no sender or bulk_sender check" in env["coverage"]


async def test_null_headers_are_not_read_as_no_list_headers(fake):
    """Review of 1.37.1, N1: `internetMessageHeaders: null` is not a reading of the
    headers, so the message is not checked, as when the key is missing, rather than
    checked and found not to be list mail."""
    from outlook_mcp.intents import resolver

    assert resolver.header_read({"id": "x", "internetMessageHeaders": None}) is None
    box = with_header(listing_box(2), "r0", LIST_UNSUBSCRIBE)
    next(r for r in box.received if r["id"] == "r1")["internetMessageHeaders"] = None
    env = await run(fake, box, kind="message", words=None, folder="Receipts")
    items = by_id(env)
    assert items["r1"]["from"]["sender_auth"]["result"] == "not_checked"
    assert not {"bulk_sender", "auto_generated"} & codes(items["r1"])
    assert "bulk_sender" in codes(items["r0"])
    assert env["understood"]["senders_not_checked"] == 1


async def test_a_header_read_that_failed_marks_nothing(fake):
    box = listing_box(2)
    for row in box.received:
        row["internetMessageHeaders"] = [*row["internetMessageHeaders"], LIST_UNSUBSCRIBE]
    box.headers_on_lists = False
    box.install(fake)
    fake.on(r"/me/messages/([^/]+)", lambda seen, m: error(500, "InternalServerError"))
    env = await find_items(
        fake.graph_client(),
        kind="message",
        folder="Receipts",
        zone="UTC",
        signed_in=ME,
        loaded_tools=ALL_TOOLS,
        now=NOW,
    )
    assert ids_of(env) == ["r1", "r0"]
    for item in env["sections"][0]["items"]:
        assert not {"bulk_sender", "auto_generated"} & codes(item)
        assert item["from"]["sender_auth"]["result"] == "not_checked"


async def test_mail_the_owner_sent_is_never_marked(fake):
    """The owner's own message, in Sent Items, has no sender to check, so its headers
    are not read for either mark, whatever they hold."""
    box = with_header(mailbox(), "m3", LIST_UNSUBSCRIBE)
    with_header(box, "m3", {"name": "Auto-Submitted", "value": "auto-generated"})
    env = await run(fake, box, kind="message", words=None, limit=25)
    mine = by_id(env)["m3"]
    assert mine["from"]["sender_auth"]["result"] == "not_checked"
    assert not {"bulk_sender", "auto_generated"} & codes(mine)


async def test_a_search_and_an_exact_reference_mark_list_mail_too(fake):
    box = with_header(mailbox(), "m2", LIST_UNSUBSCRIBE)
    env = await run(fake, box, kind="message", words="offer")
    assert "bulk_sender" in codes(by_id(env)["m2"])
    fake.routes.clear()
    env = await run(fake, box, kind="message", words="<m2@mail.example.com>")
    assert env["outcome"] == "exact" and "bulk_sender" in codes(by_id(env)["m2"])


async def test_bulk_sender_blocks_nothing(fake):
    """A newsletter is still mail to open, archive or tidy: a known sender's one
    message stays `single`, and `next` still offers to open it."""
    assert "bulk_sender" not in envelope.BLOCKING_WARNINGS
    assert "auto_generated" not in envelope.BLOCKING_WARNINGS
    box = with_header(mailbox(), "m1", LIST_UNSUBSCRIBE)
    env = await run(fake, box, kind="message", words="budget", sender="sam.jones@example.com")
    assert env["outcome"] == "single" and "bulk_sender" in codes(by_id(env)["m1"])
    assert [s["args"] for s in env["next"]] == [{"message_id": "m1"}]


async def test_bulk_sender_reaches_the_agent_through_lighten_and_wire(fake):
    box = with_header(listing_box(3), "r1", LIST_UNSUBSCRIBE)
    env = await run(fake, box, kind="message", words=None, folder="Receipts")
    sent = json.loads(envelope.wire(envelope.lighten(env)))
    assert sent["coverage"] == env["coverage"]
    items = {i["id"]: i for i in sent["sections"][0]["items"]}
    assert {"code": "bulk_sender"} in items["r1"]["warnings"]
    assert "bulk_sender" not in codes(items["r2"])


def worst_page(extra: list[dict]) -> Mailbox:
    """The page `envelope.LIST_MAX` is measured against: 26 messages with every
    free-text field at its cap and Outlook.com-length ids, each flagged, high
    importance, with files and a failed sender check, and ``extra`` headers on each."""
    box = Mailbox(sent=[letter(["someone@example.com"])])
    box.received = [
        received(
            f"AAkALgAAAAAAHYQDEapmEc2byACqAC-EWg0AYsYbrFErFkOvoxDE1_POXwAAAAF{k:03d}A",
            f"a.rather.long.sender.address.{k}@subdomain.example.com",
            "S" * 300,
            name="N" * 100,
            conversation="AQQkADAwATNiZmYAZS1iZjNkLTliMzAtMDACLTAwCgAQAL57qFQswzpHofODn9k_bw"
            + f"{k:03d}=",
            when=f"2026-11-{1 + k:02d}T09:00:00Z",
            attachments=True,
            headers=auth_header("fail", "subdomain.example.com") + extra,
        )
        for k in range(26)
    ]
    due = {"dateTime": "2026-11-30T09:00:00.0000000", "timeZone": "UTC"}
    for row in box.received:
        row["bodyPreview"] = "P" * 255
        row["importance"] = "high"
        row["flag"] = {"flagStatus": "flagged", "startDateTime": due, "dueDateTime": due}
    return box


@pytest.mark.parametrize(
    ("extra", "kept"), [([], 24), ([LIST_UNSUBSCRIBE, AUTO_SUBMITTED], 22)], ids=["plain", "marked"]
)
async def test_the_worst_page_trims_by_one_or_by_three_with_both_marks(fake, extra, kept):
    """`envelope.LIST_MAX`'s note and contracts §12.1 (review of 1.37.1, S1), at the real
    cap: the worst page keeps 24 of its 25, and 22 when every message also carries both
    marks (49 characters more each). The `before` it names starts a second after the
    newest message left out, so the next page lists that one again and skips none."""
    env = await run(fake, worst_page(extra), kind="message", words=None, folder="inbox", limit=25)
    items = env["sections"][0]["items"]
    assert len(items) == kept
    assert env["trimmed"] is True and env["partial"] is True
    assert envelope.size_of(env) <= envelope.SIZE_CAP
    if extra:
        assert all({"bulk_sender", "auto_generated"} <= codes(i) for i in items)
    # Newest first, a day apart from 2026-11-26: the newest left out is day 26 - kept.
    first_dropped = f"2026-11-{26 - kept:02d}T09:00:01Z"
    assert env["understood"]["next_before"] == first_dropped
    assert f"before={first_dropped}" in env["coverage"]


def test_find_and_the_read_tools_read_list_mail_with_one_helper():
    """catch_up, open_loops and flags read headers through `reading.header_reads`, find
    through the resolver: both through `header_read`, so they cannot disagree."""
    from outlook_mcp.intents import reading, resolver

    assert reading.header_read is resolver.header_read
    assert reading.HeaderRead is resolver.HeaderRead
    sender = {"emailAddress": {"address": "news@news.example.com", "name": "News"}}
    assert resolver.header_read({"id": "x", "from": sender}) is None  # nothing to read
    plain = resolver.header_read({"id": "x", "from": sender, "internetMessageHeaders": []})
    assert plain is not None and (plain.bulk, plain.auto) == (False, False)
    listed = resolver.header_read(
        {"id": "x", "from": sender, "internetMessageHeaders": [LIST_UNSUBSCRIBE]}
    )
    assert listed is not None and (listed.bulk, listed.auto) == (True, False)


# ── next ──────────────────────────────────────────────────────────────────


async def test_next_offers_up_to_three_unblocked_matches_of_loaded_tools(fake):
    env = await run(fake, kind="message", words="budget")
    assert env["next"] == [
        {"template": "open", "tool": "outlook_read_message", "args": {"message_id": m}, "needs": []}
        for m in ["m3", "m1", "m2"]
    ]
    fake.routes.clear()
    env = await run(fake, kind="thread", words="budget")
    assert [s["template"] for s in env["next"]] == ["open_thread", "open_thread"]
    assert env["next"][0]["args"] == {"conversation_id": "conv-budget"}
    fake.routes.clear()
    env = await run(fake, kind="person", words="jones")
    assert env["next"] == [
        {
            "template": "brief_person",
            "tool": "outlook_brief",
            "args": {"person": "sam.jones@example.com"},
            "needs": [],
        }
    ]


async def test_next_names_only_loaded_tools(fake):
    env = await run(fake, kind="message", words="budget", tools=frozenset({"outlook_brief"}))
    assert env["next"] == []
    fake.routes.clear()
    env = await run(fake, kind="person", words="jones", tools=frozenset())
    assert env["next"] == []


async def test_next_skips_a_blocked_match(fake):
    box = mailbox()
    box.received[1]["internetMessageHeaders"] = auth_header("fail", "unknown.example")
    env = await run(fake, box, kind="message", words="offer")
    assert env["sections"][0]["items"][0]["from"]["sender_auth"]["result"] == "failed"
    assert env["next"] == []


# ── Request counts (§12.1) ────────────────────────────────────────────────


def _crowded() -> Mailbox:
    """Enough mail that every scan runs to its cap."""
    box = mailbox()
    box.sent += [letter([f"x{n}@example.com"], sent="2026-01-01T00:00:00Z") for n in range(320)]
    box.received += [
        received(
            f"b{n}",
            f"sender{n}@example.com",
            f"budget report {n}",
            name="Sam Jones",
            attachments=True,
            headers=auth_header("pass", "example.com"),
        )
        for n in range(30)
    ]
    box.attachments.update(
        {
            f"b{n}": [{"id": f"a{n}", "name": "budget.pdf", "size": 1, "isInline": False}]
            for n in range(30)
        }
    )
    return box


@pytest.mark.parametrize(
    ("args", "most"),
    [
        ({"kind": "person", "words": "sam"}, 22),
        # +1 per search since live round 1: its ids are translated (translateExchangeIds).
        ({"kind": "message", "words": "budget", "sender": "jones"}, 13),
        ({"kind": "thread", "words": "budget", "sender": "jones"}, 13),
        ({"kind": "file", "words": "budget", "sender": "jones"}, 23),
        ({"kind": "event", "words": "budget"}, 1 + 15 + 3),
        ({"kind": "task", "words": "budget"}, 1 + 8),
        ({"kind": "draft", "words": "budget"}, 2),
        ({"kind": "rule", "words": "budget"}, 1),
        ({"kind": "folder", "words": "inbox"}, 2),
    ],
)
async def test_each_kind_stays_within_its_worst_case(fake, args, most):
    env = await run(fake, _crowded(), **args)
    assert env["graph_requests"] == fake.counted
    assert env["graph_requests"] <= most
    assert env["graph_requests"] <= budget.CEILINGS["outlook_find"]


async def test_a_listing_stays_within_its_worst_case(fake):
    """A sender's name (the light path, 6), a folder path (2), the list (1), and the
    sender check read one by one where a list has no headers (P-F5, 5): 14."""
    box = _crowded()
    box.headers_on_lists = False
    box.received += [
        received(
            f"j{n}",
            "sam.jones@example.com",
            f"note {n}",
            folder="f-budget-2",
            when=f"2026-11-{n + 1:02d}T09:00:00Z",
            headers=auth_header("pass", "example.com"),
        )
        for n in range(26)
    ]
    env = await run(
        fake, box, kind="message", words=None, sender="jones", folder="Projects/Budget", limit=25
    )
    assert env["outcome"] == "answered" and len(ids_of(env)) == 25
    assert env["graph_requests"] == fake.counted
    assert env["graph_requests"] <= 14


# ── Where Graph's behaviour is not yet probed ─────────────────────────────


async def test_p_f5_headers_missing_from_a_list_are_read_one_by_one(fake):
    box = mailbox()
    box.headers_on_lists = False
    box.received.append(
        received(
            "r9",
            "newbie@example.net",
            "hello",
            name="New Bie",
            headers=auth_header("pass", "example.net"),
        )
    )
    env = await run(fake, box, kind="person", words="newbie@example.net")
    person = env["sections"][0]["items"][0]
    # Verified for the address's own domain, so the domain is not said again.
    assert person["sender_auth"] == {"result": "verified"}
    assert any(s.path == "/me/messages/r9" for s in fake.operations)


async def test_p_at1_a_word_inside_a_file_name_is_found_only_by_the_local_match(fake):
    """Live, plain words find a file by the start of its name, never by a word inside
    it. Here the message is found by its subject, and the local match on its fetched
    attachment names finds the inner word."""
    box = mailbox()
    box.received.append(
        received("n1", "sam.jones@example.com", "Forecast for you", attachments=True)
    )
    box.attachments["n1"] = [
        {"id": "att-n", "name": "Q3-Forecast-2027.xlsx", "size": 9, "isInline": False}
    ]
    env = await run(fake, box, kind="file", words="forecast")
    assert ids_of(env) == ["att-n"]
    assert fake.searches() == ['"forecast hasAttachments:true"']


async def test_p_h1a_a_refused_task_filter_falls_back_to_a_local_one(fake):
    box = mailbox()
    box.task_filter_supported = False
    env = await run(fake, box, kind="task", words="budget")
    assert ids_of(env) == ["t1"]
    reads = [s for s in fake.operations if s.path == "/me/todo/lists/list-1/tasks"]
    assert [s.filter for s in reads] == ["status ne 'completed'", None]


async def test_p_se1_only_letters_that_list_the_exact_address_count(fake):
    box = Mailbox(
        sent=[letter([f"x{n}@example.com"], sent="2026-11-01T00:00:00Z") for n in range(300)]
        + [
            letter(["probe@example.com.example"], sent="2025-01-01T00:00:00Z"),
            letter(["pro.be@example.com"], sent="2025-01-02T00:00:00Z"),
        ]
    )
    env = await run(fake, box, kind="person", words="probe@example.com")
    person = env["sections"][0]["items"][0]
    assert person["written_to"] is None
    assert "first_time" in {w["code"] for w in person["warnings"]}
    assert any('"recipients:probe@example.com"' == s for s in fake.searches())

    fake.routes.clear()
    box.sent.append(letter(["probe@example.com"], sent="2024-06-01T00:00:00Z"))
    env = await run(fake, box, kind="person", words="probe@example.com")
    person = env["sections"][0]["items"][0]
    assert person["written_to"] == {"count": 1, "last": "2024-06-01T00:00:00Z", "basis": "search"}


async def test_p_si1_an_accepted_invitation_does_not_make_the_organizer_known(fake):
    box = Mailbox(sent=[meeting_response("organizer@example.org")])
    env = await run(fake, box, kind="person", words="organizer@example.org")
    person = env["sections"][0]["items"][0]
    assert env["outcome"] == "exact"
    assert person["written_to"] is None
    assert "first_time" in {w["code"] for w in person["warnings"]}


async def test_every_request_asks_for_immutable_ids(fake):
    await run(fake, kind="message", words="budget", sender="jones")
    assert fake.operations
    assert all(s.headers.get("prefer") == 'IdType="ImmutableId"' for s in fake.operations)
    assert ids.ID_FAMILY.family == "immutable"


async def test_the_public_entry_point_is_find_items():
    assert find.TOOL == "outlook_find"
    assert callable(find.find_items)
