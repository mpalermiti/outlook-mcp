"""Coverage never claims "Complete" for a read that may have stopped early.

The second PR 288 review's scenarios, one test each: a bounded read that came back
full (brief's newest 10 or 15, open_loops' 25 search hits), a search that never ran
(find with a sender name that matched no one, or several people), mail that is
counted and not listed (catch_up's other mail), a calendar round with pages left, a
skipped gap or a dropped cursor, a day past its 30 events, failed sender checks, a
route that starts too late west of UTC, and a long status cut at the cap. Each
failed on 5e55eb2.
"""

from __future__ import annotations

from outlook_mcp import toolsets
from outlook_mcp.intents import coverage
from tests import test_intent_agenda as agenda_t
from tests import test_intent_brief as brief_t
from tests import test_intent_catch_up as catch_up_t
from tests import test_intent_find as find_t
from tests import test_intent_open_loops as open_loops_t
from tests.intent_fakes import ME, Mailbox, auth_header, error, letter, page, received

fake = agenda_t.fake
INTENTS_ALONE = toolsets.loaded_tools({"intents"})
WHOLE = "Complete"


def _prior(fake, pattern: str):
    return next(
        r.handler for r in fake.routes if r.method == "GET" and r.pattern.pattern == pattern
    )


# ── F1: outlook_brief(person) reads the newest 10 from them and calls it whole ──


async def test_brief_person_with_more_mail_than_it_read_is_not_complete(fake):
    """14 messages from Sam in the window, each its own conversation, each to the owner
    alone and unanswered. P2 asks `$top=10`, never looks for a nextLink, and the four
    oldest waits are not read. The line still says "waits either way ... Complete"."""
    box = brief_t.mailbox()
    # No letter to Sam inside the window (with one, the section shows "10 of 11" by
    # accident: a wrong count, 14 are there, but not "Complete").
    box.sent = [r for r in box.sent if r["id"] != "s1"]
    box.received += [
        received(
            f"w{n:02}",
            brief_t.SAM,
            f"Question {n}",
            name="Sam Jones",
            conversation=f"conv-w{n:02}",
            when=f"2026-11-{n + 1:02}T09:00:00Z",
            headers=auth_header("pass", "example.com"),
        )
        for n in range(1, 13)
    ]
    box.install(fake)
    prior = _prior(fake, "^/me/messages$")

    def messages(seen, match):
        body = prior(seen, match)
        # As Graph does: a filtered list that holds more than `$top` carries a nextLink.
        if isinstance(body, dict) and "from/emailAddress/address eq" in (seen.filter or ""):
            if len(body.get("value") or []) >= int(seen.params.get("$top") or 10):
                body["@odata.nextLink"] = "https://graph.microsoft.com/v1.0/me/messages?$skip=10"
        return body

    fake.on("/me/messages", messages)
    env = await brief_t.read_brief(
        fake.graph_client(),
        zone="UTC",
        signed_in=ME,
        loaded_tools=INTENTS_ALONE,
        now=brief_t.NOW,
        person=brief_t.SAM,
    )
    loops = {i["id"] for i in brief_t.section(env, "open_loops")["items"]}
    assert "conv-w01" not in loops  # the oldest wait on the owner was never read
    assert WHOLE not in env["coverage"], env["coverage"]


# ── F2: outlook_brief(topic) is capped at 15 search hits and calls it whole ──


async def test_brief_topic_capped_at_fifteen_hits_is_not_complete(fake):
    box = brief_t.mailbox()
    box.received += [
        received(
            f"b{n:02}",
            f"p{n}@example.org",
            f"Budget item {n}",
            conversation=f"conv-b{n:02}",
            when=f"2026-11-{n + 1:02}T09:00:00Z",
        )
        for n in range(1, 21)
    ]
    env = await brief_t.run(fake, box, topic="budget", tools=INTENTS_ALONE)
    mail = brief_t.section(env, "mail")
    assert mail["total_exact"] is False and mail["total_display"].endswith("+")
    assert WHOLE not in env["coverage"], env["coverage"]


# ── F3: outlook_open_loops(words=…) keeps only the first 25 search hits ──


async def test_open_loops_words_past_the_first_25_hits_is_not_complete(fake):
    """L8 reads `$top=25` and ignores the nextLink. A conversation that waits on the
    owner and matches the words, but is hit number 26, is dropped without a word."""
    box = open_loops_t.mailbox()
    box.received += [
        {
            **received(
                f"n{n:02}",
                f"news{n}@list.example",
                f"Invoice digest {n}",
                conversation=f"conv-n{n:02}",
                when=f"2026-11-26T{n % 10:02}:{n:02}:00Z",
            ),
            "inferenceClassification": "other",
        }
        for n in range(25)
    ]
    box.received.append(
        received(
            "wait",
            open_loops_t.SAM,
            "Invoice 42 needs your sign-off",
            conversation="conv-wait",
            when="2026-11-18T09:00:00Z",
            headers=auth_header("pass", "example.com"),
        )
    )
    env = await open_loops_t.run(fake, box, words="invoice", tools=INTENTS_ALONE)
    shown = open_loops_t.ids_in(env, "waiting_on_me")
    assert "conv-wait" in shown or WHOLE not in env["coverage"], env["coverage"]


# ── F4: outlook_find(kind=message, sender=<name>) that never searched mail ──


async def test_find_message_with_an_unresolved_sender_did_not_search_mail(fake):
    """The sender name goes through the light person path (sent mail, contacts): someone
    who only writes to the owner is not found, so no mail search is sent at all. The
    line still says mail in every folder was searched and a classic search would read
    the same."""
    box = find_t.mailbox()
    box.received.append(
        received(
            "bill-1",
            "billing@acme.example",
            "Budget invoice",
            name="Acme Billing",
            conversation="conv-acme",
            when="2026-11-25T09:00:00Z",
        )
    )
    env = await find_t.run(fake, box, kind="message", words="budget", sender="Acme Billing")
    assert env["outcome"] == "nothing_found"
    assert not [q for q in fake.searches() if "budget" in q.lower()]  # mail never searched
    line = env["coverage"]
    assert "classic search would read the same" not in line, line
    assert "Searched mail in every folder" not in line, line


async def test_find_message_with_an_ambiguous_sender_did_not_search_mail(fake):
    """Two people match the sender name: the answer is the people, and no mail was
    searched. The line says "Searched mail in every folder. Complete"."""
    box = find_t.mailbox()
    box.sent.append(letter([("sam.other@example.net", "Sam Other")], sent="2026-11-22T10:00:00Z"))
    env = await find_t.run(fake, box, kind="message", words="budget", sender="sam")
    assert env["outcome"] == "candidates" and env["understood"]["matched_kind"] == "person"
    line = env["coverage"]
    assert "Searched mail in every folder" not in line, line
    assert WHOLE not in line, line


# ── F5: outlook_catch_up counts "other" mail, lists none of it, and says Complete ──


async def test_catch_up_mail_filed_as_other_is_not_listed_yet_complete(fake):
    """A message to the owner alone, from someone they write to, that Outlook filed as
    Other: it is in no section (other_mail has cap 0), and the line says no other tool
    needs to check."""
    parts = catch_up_t.mailbox()
    parts[0].received.append(
        {
            **received(
                "o1",
                catch_up_t.JO,
                "Can you confirm by Friday?",
                name="Jo",
                conversation="conv-jo-other",
                when="2026-11-26T10:30:00Z",
            ),
            "inferenceClassification": "other",
        }
    )
    env = await catch_up_t.run(fake, parts, tools=INTENTS_ALONE | {"outlook_list_inbox"})
    shown = {i["id"] for s in env["sections"] for i in s["items"]}
    assert "o1" not in shown and env["understood"]["other_mail_total"] >= 1
    line = env["coverage"]
    # Either the line is not "Complete", or it says other mail is counted and names
    # the tool that lists it.
    assert WHOLE not in line or "outlook_list_inbox" in line, line


# ── F6: a calendar delta round left unfinished is still "Complete" ──


async def test_catch_up_with_an_unfinished_calendar_round_is_not_complete(fake):
    parts = catch_up_t.install(fake, catch_up_t.mailbox())
    first = await catch_up_t.run(fake, install_it=False)
    link = catch_up_t.CAL_LINK

    def delta(seen, match):
        # Every page of the round has one change and a nextLink: G6 stops after two.
        n = int(seen.params.get("$skiptoken") or 0)
        body = page(
            [
                catch_up_t.ev(
                    f"chg-{n}",
                    "2026-11-27T16:00:00",
                    "2026-11-27T17:00:00",
                    modified="2026-11-26T13:00:00Z",
                )
            ]
        )
        body["@odata.nextLink"] = f"{link}?$skiptoken={n + 1}"
        return body

    fake.on(r"/me/calendarView/delta", delta)
    env = await catch_up_t.run(
        fake, install_it=False, now=catch_up_t.LATER, cursor=first["cursor"], tools=INTENTS_ALONE
    )
    changes = catch_up_t.section(env, "calendar_changes")
    assert changes["total_exact"] is False  # the code knows more changes are to come
    assert WHOLE not in env["coverage"], env["coverage"]
    del parts


# ── F7: a day that shows 30 of 35 events is "Complete" ──


async def test_agenda_day_capped_at_thirty_events_is_not_complete(fake):
    box = Mailbox(
        calendars=[{"id": "cal-1", "name": "Calendar", "isDefaultCalendar": True}],
        events={
            "cal-1": [
                agenda_t.ev(
                    f"ev-{n:02}",
                    f"2026-11-26T{9 + n // 4:02}:{(n % 4) * 15:02}:00",
                    f"2026-11-26T{9 + n // 4:02}:{(n % 4) * 15 + 10:02}:00",
                )
                for n in range(35)
            ]
        },
    )
    env = await agenda_t.run(fake, box, include_tasks=False)
    today = agenda_t.day(env, "2026-11-26")
    assert len(today["events"]) == 30 and today["events_total"] == 35
    assert env["trimmed"] is False
    assert WHOLE not in env["coverage"], env["coverage"]


# ── F8: the route for capped needs_reply misses mail west of UTC ──


async def test_the_list_inbox_route_reaches_every_arrival_in_a_zone_west_of_utc(fake):
    """`after=<the UTC date of since>` is read by outlook_list_inbox as local midnight
    (validation.validate_datetime). In America/Los_Angeles that is 08:00Z, so arrivals
    between `since` (here 02:00Z) and 08:00Z are not reached by the step the line names."""
    from datetime import datetime, timezone

    from outlook_mcp.validation import validate_datetime

    zone = "America/Los_Angeles"
    now = datetime(2026, 11, 26, 2, 0, tzinfo=timezone.utc)  # 6pm on the 25th, local
    parts = catch_up_t.mailbox()
    parts[0].received += [
        received(
            f"d{n}",
            f"p{n}@example.com",
            "Hi",
            conversation=f"cd{n}",
            when=f"2026-11-25T0{3 + n % 5}:{n:02}:00Z",
        )
        for n in range(14)
    ]
    catch_up_t.install(fake, parts)
    loaded = frozenset({"outlook_list_inbox"})
    env = await catch_up_t.read_catch_up(
        fake.graph_client(), zone=zone, signed_in=ME, loaded_tools=loaded, now=now
    )
    since = env["understood"]["arrivals"]["since"]
    line = env["coverage"]
    assert "Shown in part: needs_reply" in line
    import re

    after = re.search(r"outlook_list_inbox\(after=([^)]+)\)", line).group(1)
    reached_from = validate_datetime(after, zone)
    assert reached_from <= since, f"route starts at {reached_from}, arrivals since {since}"


# ── F9: failed sender checks leave items not_checked under "Complete" ──


async def test_catch_up_with_failed_sender_checks_is_not_called_complete(fake):
    """G3's header reads all fail (a 500 on each sub-request). Every shown message
    carries sender_auth `not_checked`, and the line says no other tool needs to check."""
    parts = catch_up_t.mailbox()
    # Without Kim's reply there is no reply to confirm, so nothing else makes it partial.
    parts[0].received = [r for r in parts[0].received if r["id"] != "a9"]
    catch_up_t.install(fake, parts)
    prior = _prior(fake, "^/me/messages/([^/]+)$")

    def one(seen, match):
        if "internetMessageHeaders" in (seen.params.get("$select") or ""):
            return error(500, "InternalServerError")
        return prior(seen, match)

    fake.on(r"/me/messages/([^/]+)", one)
    env = await catch_up_t.run(fake, install_it=False, tools=INTENTS_ALONE)
    unchecked = [
        i["id"]
        for s in env["sections"]
        if s["name"] in ("needs_reply", "replies_to_you")
        for i in s["items"]
        if i["from"]["sender_auth"]["result"] == "not_checked"
    ]
    assert unchecked
    assert WHOLE not in env["coverage"], env["coverage"]


# ── F10: the line is cut from its end when the status alone is long ──


def test_a_long_status_is_never_cut_by_the_final_cap():
    """`_compose` shortens only the Read clause; `with_coverage` then cuts the whole
    line at 600 from the end. With every catch_up section shown in part, the tail is
    longer than 600 on its own, and the end of the status is lost."""
    names = (
        "needs_reply",
        "replies_to_you",
        "follow_ups",
        "invites",
        "meetings_today",
        "tasks_due",
        "calendar_changes",
    )
    item = {"kind": "message", "id": "m"}
    env = {
        "outcome": "answered",
        "partial": True,
        "trimmed": False,
        "cursor": "c",
        "understood": {
            "arrivals": {"since": "2026-11-25T12:00:00Z", "total": 90, "has_more": False},
            "horizon": "2026-11-27T00:00:00Z",
            "not_covered": [
                "mail_outside_inbox",
                "junk",
                "secondary_calendars",
                "events_beyond_200",
                "task_lists_beyond_6",
                "tasks_beyond_100",
            ],
            "flags_not_checked": 4,
            "reply_checks_failed": ["a", "b"],
            "replies_unconfirmed": ["c"],
            "flags_beyond_first_page": True,
        },
        "sections": [
            {
                "name": n,
                "status": "ok",
                "items": [item] * 10,
                "total": 40,
                "total_display": "40",
                "cap": 10,
            }
            for n in names
        ],
    }
    loaded = toolsets.loaded_tools({"intents"}) | {"outlook_list_inbox"}
    line = coverage.catch_up(env, loaded, task_lists=6)
    placed = coverage.with_coverage(env, line)["coverage"]
    assert len(line) <= coverage.COVERAGE_MAX, f"{len(line)} characters before the cut"
    assert "flags past the first page were not read" in placed, placed


# ── F11: outlook_brief(meeting) reads 10 search hits and 3 messages' files ──


async def test_brief_meeting_capped_at_ten_hits_is_not_complete(fake):
    box = brief_t.mailbox()
    box.received += [
        received(
            f"m{n:02}",
            brief_t.SAM,
            f"Budget sync follow-up {n}",
            name="Sam Jones",
            conversation=f"conv-m{n:02}",
            when=f"2026-11-{n + 1:02}T09:00:00Z",
            attachments=True,
        )
        for n in range(1, 15)
    ]
    env = await brief_t.run(fake, box, meeting="budget sync", tools=INTENTS_ALONE)
    assert len(brief_t.section(env, "recent")["items"]) < 14  # the search stopped at 10
    assert WHOLE not in env["coverage"], env["coverage"]


# ── F12: a cursor that could not be used, or a gap, is still "Complete" ──


async def test_catch_up_that_skipped_a_gap_is_not_complete(fake):
    """A stale cursor from 56 days ago: the read restarts 31 days back, and
    `understood.gap` holds the 25 days nobody read. The line says Complete."""
    from outlook_mcp.intents import cursor

    parts = catch_up_t.install(fake, catch_up_t.mailbox())
    old = cursor.CursorState(
        acct=cursor.account_tag(ME),
        made="2026-10-01T12:00:00Z",
        mail=cursor.MailState(
            link=f"{catch_up_t.MAIL_LINK}?$deltatoken=round1",
            created_only=True,
            bootstrap_from=None,
        ),
        cal=cursor.CalState(
            link=f"{catch_up_t.CAL_LINK}?$deltatoken=c1",
            start="2026-11-25T12:00:00Z",
            end="2026-12-26T12:00:00Z",
        ),
    )
    parts[1].stale = True
    env = await catch_up_t.run(
        fake, install_it=False, cursor=cursor.encode(old), tools=INTENTS_ALONE
    )
    assert env["understood"]["gap"]
    assert WHOLE not in env["coverage"], env["coverage"]


async def test_catch_up_whose_cursor_was_reset_is_not_complete(fake):
    """A cursor made six days ago that is not this account's is dropped, and the call
    reads the default 24 hours: five days since the last call are not read."""
    from outlook_mcp.intents import cursor

    other = cursor.CursorState(
        acct=cursor.account_tag("someone@example.org"),
        made="2026-11-20T09:00:00Z",
        mail=cursor.MailState(link="", created_only=True, bootstrap_from=None),
        cal=cursor.CalState(link="", start="2026-11-25T09:00:00Z", end="2026-12-26T09:00:00Z"),
    )
    env = await catch_up_t.run(fake, cursor=cursor.encode(other), tools=INTENTS_ALONE)
    assert env["understood"]["cursor"].startswith("reset")
    line = env["coverage"]
    assert WHOLE not in line or "cursor" in line, line


# ── The should-fixes and nits beyond the repros ───────────────────────────


def _catch_up_env(**understood):
    item = {"kind": "message", "id": "m", "from": {"sender_auth": {"result": "verified"}}}
    return {
        "outcome": "answered",
        "partial": False,
        "trimmed": False,
        "cursor": "c",
        "understood": {
            "arrivals": {"since": "2026-11-25T12:00:00Z", "total": 30, "has_more": False},
            "horizon": "2026-11-27T00:00:00Z",
            "not_covered": ["mail_outside_inbox", "junk", "secondary_calendars"],
            **understood,
        },
        "sections": [
            {
                "name": n,
                "status": "ok",
                "items": [item] * 10,
                "total": total,
                "total_display": str(total),
                "cap": 10,
            }
            for n, total in (("follow_ups", 12), ("invites", 11))
        ],
    }


def test_capped_follow_ups_and_invites_name_routes_that_reach_them():
    """S6: follow_ups pointed at open_loops, which lists only old flagged letters you
    sent; invites pointed at agenda's default window (today), not catch_up's 30 days."""
    line = coverage.catch_up(_catch_up_env(), INTENTS_ALONE, task_lists=1)
    assert "follow_ups lists 10 of 12 (no loaded tool reaches it)" in line
    assert "invites lists 10 of 11 (outlook_agenda(window=+30d) lists them)" in line
    assert WHOLE not in line


def test_catch_up_with_more_letters_than_it_read_says_so():
    """Threads you answered are told by your newest letters only."""
    env = _catch_up_env(not_covered=["mail_outside_inbox", "junk", "sent_beyond_200"])
    line = coverage.catch_up(env, INTENTS_ALONE, task_lists=1)
    assert "only your newest 200 letters were read" in line and WHOLE not in line


def test_catch_up_with_focus_mail_says_meeting_requests_are_not_reported():
    """N3: meeting requests are left out of arrivals for invites, which focus=mail drops."""
    env = _catch_up_env()
    env["sections"] = [
        {"name": "needs_reply", "status": "ok", "items": [], "total": 0, "cap": 10},
        {"name": "replies_to_you", "status": "ok", "items": [], "total": 0, "cap": 10},
        {"name": "follow_ups", "status": "ok", "items": [], "total": 0, "cap": 10},
    ]
    line = coverage.catch_up(env, INTENTS_ALONE, task_lists=None)
    assert "meeting requests are reported only with focus all or calendar" in line
    assert WHOLE not in line


async def test_agenda_tasks_past_the_cap_with_today_in_the_window_name_a_list(fake):
    """S6, N4: with today in the window every overdue task is listed, so a shorter
    window doesn't reach more; and "or overdue" only when the window holds today."""
    env = {
        "outcome": "answered",
        "partial": False,
        "trimmed": False,
        "understood": {"calendars": [{"id": "c"}], "include_tasks": True},
        "sections": [
            {
                "name": "tasks_due",
                "status": "ok",
                "items": [{}] * 30,
                "total": 34,
                "cap": 30,
                "total_display": "34",
            }
        ],
    }
    line = coverage.agenda(env, {"outlook_list_tasks"}, task_lists=2, today=True)
    assert "tasks_due lists 30 of 34 (outlook_list_tasks lists them)" in line
    later = coverage.agenda(env, set(), task_lists=2, today=False)
    assert "tasks_due lists 30 of 34 (a shorter window shows them)" in later
    assert "or overdue" not in later and "or overdue" in line
    env = await agenda_t.run(fake, window="2026-12-01/2026-12-20")
    assert "(due in the window; undated" in env["coverage"]


def test_open_loops_without_an_archive_folder_does_not_claim_one():
    """N5: "Read Inbox, Archive and Sent Items" beside "Not read: archive"."""
    env = {
        "outcome": "answered",
        "partial": False,
        "trimmed": False,
        "understood": {"window": {"start": "a", "end": "b"}, "not_covered": ["junk", "archive"]},
        "sections": [{"name": "waiting_on_me", "status": "ok", "items": [], "total": 0, "cap": 25}],
    }
    line = coverage.open_loops(env, INTENTS_ALONE)
    assert (
        line.startswith("Read Inbox and Sent Items, a to b") and "Archive (there is none)" in line
    )


async def test_brief_files_past_their_cap_are_said(fake):
    """N1: files come from the first three messages with files; more were skipped."""
    box = brief_t.mailbox()
    box.received += [
        received(
            f"f{n}",
            brief_t.SAM,
            f"File {n}",
            name="Sam Jones",
            conversation=f"conv-f{n}",
            when=f"2026-11-2{n}T09:00:00Z",
            attachments=True,
        )
        for n in range(1, 6)
    ]
    env = await brief_t.run(fake, box, person=brief_t.SAM, tools=INTENTS_ALONE)
    assert "files_beyond_3_messages" in env["understood"]["not_covered"]
    assert "files from only the first 3 messages with files" in env["coverage"]
    assert WHOLE not in env["coverage"]


async def test_find_person_with_a_full_contact_search_says_so(fake):
    """N2: the contact search stops at 25 with no nextLink check."""
    box = find_t.mailbox()
    box.contacts += [
        {
            "id": f"cx{n}",
            "displayName": f"Sammy Extra{n}",
            "givenName": "Sammy",
            "surname": f"Extra{n}",
            "emailAddresses": [{"address": f"sammy{n}@example.org", "name": "Sammy"}],
        }
        for n in range(30)
    ]
    env = await find_t.run(fake, box, kind="person", words="sammy", limit=10)
    assert "only the first 25 matching contacts were read" in env["coverage"]
    assert WHOLE not in env["coverage"]


async def test_brief_who_phones_are_kept_whole(fake):
    """N7: the brief's phones were joined and cut at 120, maybe mid-number."""
    box = brief_t.mailbox()
    box.contacts[0]["businessPhones"] = [f"+1 (619) 555-01{n:02d} ext. 4{n:03d}" for n in range(8)]
    env = await brief_t.run(fake, box, person=brief_t.SAM)
    phones = brief_t.section(env, "who")["items"][0]["others_wrote"]["phones"]
    assert len(phones) <= 120 and not phones.endswith("…")
