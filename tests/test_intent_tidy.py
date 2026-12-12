"""``outlook_tidy`` (contracts §5.4 tidy, §4, §5.8, §5.9): the plan type and the tool.

The plan type: its summary (what the person approves) and its own strict check. The
tool: the queries it sends, the plan it stores, the envelope, and every refusal it
makes before a request leaves. It never writes, and never gates on permissions.
"""

from __future__ import annotations

import ast
import copy
import inspect
import json

import pytest

from outlook_mcp.config import Config
from outlook_mcp.intents import ids, plans, says, shapes, store, tidy, transport
from outlook_mcp.intents.ids import IdFamily
from tests.intent_tidy_fakes import (
    ACCOUNT,
    ARCHIVE,
    DELETED,
    HEBREW,
    INBOX,
    NOW,
    RECEIPTS,
    ZONE,
    TidyMailbox,
    message,
)

ALL = frozenset({"outlook_tidy", "outlook_carry_out", "outlook_carry_out_far_reaching"})


@pytest.fixture
def box(monkeypatch):
    mailbox = TidyMailbox()
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake
    return mailbox


@pytest.fixture
def plan_store():
    return store.PlanStore(clock=lambda: NOW)


async def plan(box, plan_store, config=None, **kwargs):
    kwargs.setdefault("action", "archive")
    return await tidy.plan_tidy(
        box.graph.graph_client(),
        config=config or Config(),
        zone=ZONE,
        signed_in=ACCOUNT,
        loaded_tools=ALL,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )


def writes(box) -> list:
    return [s for s in box.graph.operations if s.method != "GET"]


# ── The plan type ─────────────────────────────────────────────────────────


def test_tidy_is_registered_and_redefines_no_shared_field():
    kind = plans.KINDS["tidy"]
    assert kind.summarize is tidy.summarize and kind.check is tidy.check
    assert not set(kind.fields) & set(shapes.PLAN_FIELDS)
    assert not kind.item_fields
    with pytest.raises(ValueError, match="already registered"):
        plans.register("tidy", kind)


@pytest.mark.parametrize(
    ("action", "to", "first"),
    [
        ("archive", None, "Archive 3 messages to «Archive»"),
        ("move", "Inbox/Receipts", "Move 3 messages to «Inbox/Receipts»"),
        ("delete", None, "Delete 3 messages: they go to Deleted Items"),
        ("mark_read", None, "Mark 3 messages as read"),
        ("mark_unread", None, "Mark 3 messages as unread"),
        ("categorize", "Receipts", "Categorize 3 messages: «Receipts»"),
        ("flag", None, "Flag 3 messages for follow-up"),
        ("unflag", None, "Clear the flag on 3 messages"),
    ],
)
async def test_each_action_plans_and_says_what_it_does(box, plan_store, action, to, first):
    flag = {"flagStatus": "flagged"} if action == "unflag" else None
    read = action == "mark_unread"
    box.messages = [message(n, flag=flag, read=read) for n in range(3)]
    env = await plan(box, plan_store, action=action, to=to)
    assert env["outcome"] == "planned"
    says_ = env["plan"]["says"]
    assert says_[0] == first
    assert says_[1] == "Which: all 3 in «Inbox»"
    assert says_[2] == "Received 3 Nov 2026"
    assert says_[3] == "From news@example.com (3)"
    assert says.check_says(says_) == says_
    assert plan_store.state_of(env["plan_id"]) == "issued"
    assert writes(box) == []


async def test_the_filter_mode_query_is_exact(box, plan_store):
    box.messages = [message(n, sender="a@example.com") for n in range(3)]
    await plan(
        box,
        plan_store,
        sender=["A@example.com", "b@example.com"],
        older_than="2026-11-20",
        unread=True,
    )
    (listing,) = [s for s in box.graph.operations if s.path.endswith("/messages")]
    assert listing.path == f"/me/mailFolders/{INBOX}/messages"
    assert listing.params["$filter"] == (
        "receivedDateTime ge 1900-01-01T00:00:00Z and receivedDateTime lt 2026-11-20T08:00:00Z"
        " and (from/emailAddress/address eq 'a@example.com' or "
        "from/emailAddress/address eq 'b@example.com') and isRead eq false"
    )
    assert listing.params["$orderby"] == "receivedDateTime asc"
    assert listing.params["$top"] == "100"
    assert listing.params["$count"] == "true"
    # The flag and folder too, so unflag's clause and the folder are held to the row
    # here (reviews of a6a57fc, finding 1, and 07e17c3, nit 4).
    assert listing.params["$select"] == (
        "id,from,receivedDateTime,subject,isRead,isReadReceiptRequested,flag,parentFolderId"
    )
    assert "immutableid" in listing.headers["prefer"].lower()


async def test_only_mail_received_before_the_plan_is_selected(box, plan_store):
    box.messages = [message(0)]
    await plan(box, plan_store)
    (listing,) = [s for s in box.graph.operations if s.path.endswith("/messages")]
    assert listing.params["$filter"] == (
        "receivedDateTime ge 1900-01-01T00:00:00Z and receivedDateTime le 2026-12-03T17:00:00Z"
    )


async def test_the_oldest_100_are_planned_and_the_count_is_exact(box, plan_store):
    box.messages = [message(n, days_ago=200 - n) for n in range(130)]
    env = await plan(box, plan_store)
    stored = env["plan"]
    assert stored["count"] == {
        "total": 130,
        "total_display": "130",
        "exact": True,
        "covered": 100,
        "remaining": 30,
    }
    assert stored["says"][1] == "Which: the oldest 100 of 130 in «Inbox»"
    assert "ids" not in stored  # the preview lists them by number instead
    numbers = [item["n"] for item in env["sections"][0]["items"]]
    assert numbers == list(range(1, 101))
    assert env["sections"][0]["items"][0]["others_wrote"] == {"subject": "Newsletter 0"}


async def test_without_a_count_the_total_is_at_least(box, plan_store):
    box.count_supported = False
    box.messages = [message(n) for n in range(130)]
    env = await plan(box, plan_store)
    count = env["plan"]["count"]
    assert count["exact"] is False and count["total_display"] == "100+"
    assert env["plan"]["says"][1] == "Which: the oldest 100 of 100+ in «Inbox»"


async def test_a_domain_scans_oldest_first_and_matches_locally(box, plan_store):
    box.messages = [
        message(n, sender="x@linkedin.com" if n % 3 == 0 else "y@other.com") for n in range(30)
    ]
    env = await plan(box, plan_store, sender=["linkedin.com", "y@keep.com"])
    (listing,) = [s for s in box.graph.operations if s.path.endswith("/messages")]
    assert "from/emailAddress" not in listing.params["$filter"]
    assert "$count" not in listing.params and listing.params["$top"] == "100"
    stored = env["plan"]
    assert stored["resolved"]["mode"] == "scan"
    assert stored["count"]["covered"] == 10 and stored["count"]["exact"] is True
    assert {s["address"] for s in stored["by_sender"]} == {"x@linkedin.com"}


async def test_a_scan_that_stops_at_ten_pages_says_how_much_it_read(box, plan_store):
    box.messages = [
        message(n, sender="x@linkedin.com" if n % 50 == 0 else "y@other.com", days_ago=5000 - n)
        for n in range(1_050)
    ]
    env = await plan(box, plan_store, sender=["linkedin.com"])
    count = env["plan"]["count"]
    assert count == {
        "total": 20,
        "total_display": "20+ (scanned 1,000)",
        "exact": False,
        "covered": 20,
        "remaining": None,
    }
    assert env["plan"]["says"][1] == "Which: the oldest 20 of 20+ in «Inbox»"
    assert len([s for s in box.graph.operations if "/messages" in s.path]) == 10


async def test_mark_read_selects_unread_mail_unless_told(box, plan_store):
    box.messages = [message(0, read=True), message(1, read=False)]
    env = await plan(box, plan_store, action="mark_read")
    assert env["plan"]["selection"]["unread"] is True
    assert env["plan"]["count"]["covered"] == 1
    env = await plan(box, plan_store, action="mark_unread")
    assert env["plan"]["selection"]["unread"] is False


async def test_unflag_selects_flagged_mail(box, plan_store):
    box.messages = [message(0, flag={"flagStatus": "flagged"}), message(1)]
    env = await plan(box, plan_store, action="unflag")
    assert env["plan"]["count"]["covered"] == 1
    (listing,) = [s for s in box.graph.operations if s.path.endswith("/messages")]
    assert listing.params["$filter"].endswith("and flag/flagStatus eq 'flagged'")


async def test_senders_are_aggregated_into_at_most_three_lines(box, plan_store):
    senders = [f"sender{n:02d}@example-domain-number-{n}.com" for n in range(14)]
    box.messages = [message(n, sender=senders[n % 14]) for n in range(60)]
    env = await plan(box, plan_store)
    lines = env["plan"]["says"]
    assert lines[3].startswith("From sender")
    assert lines[4].startswith("Also from sender")
    assert lines[5].startswith("And ") and lines[5].endswith("from other senders")
    assert len(lines) == 6
    assert all(says.display_width(line) <= 70 for line in lines)


async def test_a_right_to_left_folder_name_sits_in_the_slot(box, plan_store):
    box.messages = [message(0), message(1)]
    env = await plan(box, plan_store, action="move", to=HEBREW)
    first = env["plan"]["says"][0]
    assert first == f"Move 2 messages to «{HEBREW}»"
    assert says.check_says([first]) == [first]


async def test_a_right_to_left_category_sits_in_the_slot(box, plan_store):
    box.messages = [message(0)]
    env = await plan(box, plan_store, action="categorize", to="שנה 2024")
    assert env["plan"]["says"][0] == "Categorize 1 message: «שנה 2024»"


async def test_nothing_matched_is_nothing_to_do_and_stores_nothing(box, plan_store):
    env = await plan(box, plan_store)
    assert env["outcome"] == "nothing_to_do"
    assert env["plan"] is None and env["plan_id"] is None and env["next"] == []
    assert len(plan_store) == 0


async def test_the_envelope_offers_the_act_tool_with_the_plan_id_only(box, plan_store):
    box.messages = [message(0)]
    env = await plan(box, plan_store)
    assert env["next"] == [
        {
            "template": "carry_out",
            "tool": "outlook_carry_out",
            "args": {"plan_id": env["plan_id"]},
            "needs": [],
        }
    ]
    assert env["plan"]["plan_id"] == env["plan_id"]
    assert env["plan"]["route"] == "mailbox"
    assert env["plan"]["needs"] == [{"category": "mail_triage", "doing": None, "emails": False}]


# ── Blocked plans (§5.8) ──────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("config", "reason"),
    [
        (Config(read_only=True), "read-only mode"),
        (Config(allow_categories=["calendar_write"]), "needs mail_triage"),
    ],
)
async def test_a_blocked_plan_is_shown_and_never_stored(box, plan_store, config, reason):
    box.messages = [message(0)]
    env = await plan(box, plan_store, config)
    assert env["outcome"] == "blocked"
    assert env["plan_id"] is None and env["plan"]["plan_id"] is None
    assert env["plan"]["says"][0] == f"Review only: this plan can't be carried out — {reason}"
    assert env["next"] == []
    assert len(plan_store) == 0


async def test_from_now_on_rule_routes_far_and_is_stored_for_its_act_tool(box, plan_store):
    """7b step 2: a rule keeps acting, so it routes `far_reaching`, and
    `outlook_carry_out_far_reaching` carries it out: the plan is stored, its lines held
    to 62 columns, its first "From now on, without asking: …" (§12.12)."""
    box.messages = [message(0, sender="n@example.com")]
    env = await plan(
        box,
        plan_store,
        Config(mailbox_settings_write=True),
        action="move",
        to="Inbox/Receipts",
        sender=["n@example.com", "m@example.com"],
        from_now_on="rule",
    )
    assert env["outcome"] == "planned" and env["plan_id"] is not None
    shown = env["plan"]
    assert shown["route"] == "far_reaching"
    assert shown["says"][0] == "From now on, without asking: move new mail from 2 senders"
    assert shown["says"][1] == "The rule moves it to «Inbox/Receipts»"
    assert shown["says"][2] == "Rule senders: n@example.com, m@example.com"
    assert all(says.display_width(line) <= 62 for line in shown["says"])
    rule = shown["from_now_on"]["rule"]
    assert rule["name"] == f"outlook-mcp tidy 2026-12-03 {env['plan_id'][:6]}"
    assert rule["conditions"] == {"from_addresses": ["n@example.com", "m@example.com"]}
    assert rule["actions"] == {"move_to_folder": RECEIPTS} and rule["deletes"] is False
    assert {"category": "mail_rules", "doing": None, "emails": False} in shown["needs"]
    assert [s["tool"] for s in env["next"]] == ["outlook_carry_out_far_reaching"]
    assert plan_store.state_of(env["plan_id"]) == "issued"
    assert writes(box) == []


async def test_a_rule_without_the_setting_is_for_review_only(box, plan_store):
    box.messages = [message(0, sender="n@example.com")]
    env = await plan(box, plan_store, sender=["n@example.com"], from_now_on="rule")
    assert env["outcome"] == "blocked" and env["plan_id"] is None
    assert env["plan"]["blocked"]["needs_setting"] == ["mailbox_settings_write"]
    assert env["plan"]["says"][0] == "Review only: this plan can't be carried out — needs a setting"
    assert len(plan_store) == 0


async def test_a_deleting_rule_says_delete_first_and_needs_a_later_version(box, plan_store):
    box.messages = [message(0, sender="n@example.com")]
    env = await plan(
        box,
        plan_store,
        Config(mailbox_settings_write=True),
        action="delete",
        sender=["n@example.com"],
        from_now_on="rule",
    )
    assert env["outcome"] == "blocked" and env["plan"]["blocked"]["later_version"] is True
    assert env["plan"]["says"][1] == "From now on, without asking, DELETE new mail from 1 sender"
    assert env["plan"]["from_now_on"]["rule"]["deletes"] is True


async def test_from_now_on_other_reads_the_override_as_it_is(box, plan_store):
    box.messages = [message(0, sender="n@example.com")]
    box.overrides = [{"senderEmailAddress": {"address": "N@example.com"}, "classifyAs": "focused"}]
    env = await plan(box, plan_store, sender=["n@example.com"], from_now_on="other")
    override = env["plan"]["from_now_on"]["override"]
    assert override == {"address": "n@example.com", "classify_as": "other", "was": "focused"}
    assert env["plan"]["says"][0] == (
        "From now on, without asking: one sender's mail goes to Other"
    )
    assert env["plan"]["says"][1] == "That sender: n@example.com"
    # The person once pinned this sender to Focused: the summary says so (review N2).
    assert env["plan"]["says"][2] == "That sender is set to always go to Focused now"
    assert env["plan"]["route"] == "far_reaching" and env["outcome"] == "planned"


# ── Refusals before any request ───────────────────────────────────────────


@pytest.mark.parametrize(
    ("kwargs", "words"),
    [
        ({"action": "shred"}, "action must be one of"),
        ({"action": "move"}, "move needs `to`"),
        ({"action": "categorize"}, "categorize needs `to`"),
        ({"action": "archive", "to": "Elsewhere"}, "takes no `to`"),
        ({"sender": ["not an address"]}, "not an address or a domain"),
        ({"sender": ["a@b"]}, "not an address"),
        ({"sender": [f"a{n}@example.com" for n in range(11)]}, "at most 10 addresses"),
        ({"newer_than": "2026-11-20", "older_than": "2026-11-10"}, "earlier than"),
        ({"older_than": "next tuesday"}, "older_than"),
        ({"from_now_on": "rule"}, "needs sender"),
        ({"from_now_on": "rule", "sender": ["a@b.com"], "action": "flag"}, "can't keep doing"),
        ({"from_now_on": "rule", "sender": ["a@b.com", "b.com"]}, "addresses or domains"),
        ({"from_now_on": "other", "sender": ["a@b.com", "c@d.com"]}, "exactly one sender"),
        ({"from_now_on": "other", "sender": ["b.com"]}, "exactly one sender"),
        ({"from_now_on": "always"}, "from_now_on"),
        ({"folder": "  "}, "folder names"),
        ({"action": "categorize", "to": "a‮b"}, "control"),
    ],
)
async def test_bad_arguments_are_refused_before_any_request(box, plan_store, kwargs, words):
    with pytest.raises(ValueError, match=words):
        await plan(box, plan_store, **kwargs)
    assert box.graph.counted == 0


async def test_without_a_sign_in_nothing_is_planned(box, plan_store):
    from outlook_mcp.errors import AuthRequiredError

    with pytest.raises(AuthRequiredError):
        await tidy.plan_tidy(
            box.graph.graph_client(),
            action="archive",
            config=Config(),
            zone=ZONE,
            signed_in=None,
            now=NOW,
            plan_store=plan_store,
        )
    assert box.graph.counted == 0


async def test_moving_to_the_folder_the_mail_is_in_is_refused(box, plan_store):
    box.messages = [message(0, folder=ARCHIVE)]
    with pytest.raises(ValueError, match="already in that folder"):
        await plan(box, plan_store, folder="archive")
    assert writes(box) == []


async def test_a_folder_path_is_read_from_the_top(box, plan_store):
    box.messages = [message(0, folder=RECEIPTS)]
    env = await plan(box, plan_store, folder="Inbox/Receipts", action="delete")
    assert env["plan"]["resolved"]["folder_path"] == "Inbox/Receipts"
    assert env["plan"]["target"] == {
        "folder_id": DELETED,
        "folder_path": "Deleted Items",
        "well_known": "deleteditems",
        "within": None,
    }
    reads = [s.path for s in box.graph.operations if s.path.startswith("/me/mailFolders/")]
    assert "/me/mailFolders/msgfolderroot" in reads


# ── The plan type's own check ─────────────────────────────────────────────


@pytest.mark.parametrize(
    "corrupt",
    [
        lambda p: p["count"].update(covered=3),
        lambda p: p["count"].update(total=2),
        lambda p: p["count"].update(remaining=7),
        lambda p: p["count"].update(total_display="4,000"),
        lambda p: p.update(target={"category": "x"}),
        lambda p: p.update(target=None),
        lambda p: p.update(target={"folder_id": INBOX, "folder_path": "Inbox"}),
        lambda p: p["resolved"].update(folder_id=ARCHIVE),
        lambda p: p["resolved"].update(mode="scan"),
        lambda p: p.update(ids=p["ids"][:3] + p["ids"][:1]),
        lambda p: p.update(by_sender=[{"address": "a@example.com", "count": 5}]),
        lambda p: p.update(by_sender=[{"address": "b@example.com", "count": 1}] * 2),
        lambda p: p["oldest"].update(received="2027-01-01T00:00:00Z"),
        lambda p: p["selection"].update(**{"from": ["A@example.com"]}),
        lambda p: (
            p["selection"].update(newer_than="2026-12-01T00:00:00Z", older_than=None)
            or p["selection"].update(older_than="2026-11-01T00:00:00Z")
        ),
        lambda p: p.update(action="move"),
        lambda p: p.update(
            from_now_on={
                "rule": {
                    "name": "outlook-mcp tidy 2026-12-03 abcdef",
                    "conditions": {"from_addresses": ["a@example.com"]},
                    "actions": {"move_to_folder": ARCHIVE},
                    "deletes": False,
                }
            }
        ),
        lambda p: p.update(
            from_now_on={
                "override": {"address": "z@example.com", "classify_as": "other", "was": None}
            }
        ),
        lambda p: p.pop("by_sender"),
        lambda p: p["count"].update(extra=1),
    ],
)
async def test_the_tidy_check_refuses_a_plan_that_disagrees_with_itself(box, plan_store, corrupt):
    box.messages = [message(n, sender="a@example.com") for n in range(4)]
    env = await plan(box, plan_store)
    good = json.loads(plan_store._entries[env["plan_id"]].blob)
    plans.validate_plan(good)
    bad = copy.deepcopy(good)
    corrupt(bad)
    with pytest.raises((ValueError, KeyError, TypeError)):
        plans.validate_plan(bad)


# ── Never a write, never a gate ───────────────────────────────────────────


def test_the_plan_tool_never_gates_and_never_writes():
    tree = ast.parse(inspect.getsource(tidy))
    called = {
        node.func.attr if isinstance(node.func, ast.Attribute) else getattr(node.func, "id", "")
        for node in ast.walk(tree)
        if isinstance(node, ast.Call)
    }
    assert not called & {"check_permission", "check_sends_mail", "batch_write", "post", "patch"}


def test_the_membership_window_ends_a_second_past_the_newest_planned_message():
    """A stored time is cut to the second, so the carry-out listing's upper bound is a
    second past the newest planned message, and `lt`."""
    plan = {
        "oldest": {"received": "2026-12-01T00:00:00Z"},
        "newest": {"received": "2026-12-03T17:00:00Z"},
        "selection": {
            "from": ["a@example.com"],
            "from_domain": [],
            "older_than": None,
            "newer_than": None,
            "unread": True,
        },
        "action": "mark_read",
    }
    assert tidy.membership_filter(plan) == (
        "receivedDateTime ge 2026-12-01T00:00:00Z and receivedDateTime lt 2026-12-03T17:00:01Z"
        " and from/emailAddress/address eq 'a@example.com'"
    )
    # mark_read's own effect is left out of the carry-out listing: a message read since
    # is still in the folder, and `already_so` (review N1).


@pytest.mark.parametrize(
    "category",
    [
        "Rec«eipts",  # the slot would drop the mark: the person would read another name
        "Receipts‹›",
        "Re" + "́" * 5 + "ceipts",  # stacked marks the slot trims
        "A category name far too long to be shown whole in one summary line",
        "Receipts, invoices and bills of 2026",  # 36 columns: the slot shows 35
    ],
)
async def test_a_category_is_shown_exactly_as_it_will_be_written_or_refused(
    box, plan_store, category
):
    box.messages = [message(0)]
    with pytest.raises(ValueError, match="category"):
        await plan(box, plan_store, action="categorize", to=category)
    assert box.graph.counted == 0


async def test_a_long_folder_path_is_shown_by_its_end(box, plan_store):
    deep = {
        "p1": ("Projects for the client with a long name", "inbox-id"),
        "p2": ("Quarterly reviews and their follow ups", "p1"),
        "p3": ("Q1", "p2"),
        "p4": ("Q2", "p2"),
    }
    for folder_id, (name, parent) in deep.items():
        box.folders[folder_id] = {"id": folder_id, "displayName": name, "parentFolderId": parent}
    box.messages = [message(0)]
    above = "Inbox/Projects for the client with a long name/Quarterly reviews and their follow ups"
    one = await plan(box, plan_store, action="move", to=f"{above}/Q1")
    two = await plan(box, plan_store, action="move", to=f"{above}/Q2")
    first, second = one["plan"]["says"][0], two["plan"]["says"][0]
    assert first != second
    assert first.endswith("/Q1»") and second.endswith("/Q2»")
    assert "«Inbox/…/" in first  # the top folder stays (review M2)
    assert says.check_says([first, second]) == [first, second]
    # The whole path is still in the plan.
    assert one["plan"]["target"]["folder_path"].startswith("Inbox/Projects for the client")
