"""``outlook_carry_out_far_reaching`` (contracts §5.10, §12.8, §12.12): the act tool for
plans that reach other people or keep acting after the call. 7b step 2 builds it with
tidy's runner, extended for a rule or a Focused Inbox override, and undo's.

Every refusal path the mailbox tool has, for this tool; a plan for the other tool
refused naming it; the gates (read-only, each category, the literal ``mail_send`` gate,
a setting turned off since the plan); a plan this version can't carry out refused
three times over (when planning, by the store, by both act tools); then what a run
does: the messages first, the rule or override last and only when no message was left
unattempted, a 5xx never sent again, and the receipt's ``created`` op and
``cannot_undo`` entry.
"""

from __future__ import annotations

import json
from datetime import timedelta

import httpx
import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import (
    LEAVE_SETTINGS_TO_THE_USER,
    PermissionDeniedError,
    PlanRefusedError,
    ReadOnlyError,
)
from outlook_mcp.intents import act, ids, plans, receipts, store, tidy, transport
from outlook_mcp.intents.ids import IdFamily
from outlook_mcp.intents.says import FROM_NOW_ON, PROMPT_WIDTH, display_width
from tests.intent_tidy_fakes import (
    ACCOUNT,
    ARCHIVE,
    DELETED,
    INBOX,
    NOW,
    RECEIPTS,
    ZONE,
    TidyMailbox,
    message,
)

CARRY_OUT = "outlook_carry_out"
FAR = "outlook_carry_out_far_reaching"
ALL = frozenset({"outlook_tidy", CARRY_OUT, FAR})
# Rules need mailbox_settings_write (§10.6); every other permission is open.
RULES_ON = Config(mailbox_settings_write=True)
SENDER = "news@example.com"
RULES_PATH = "/me/mailFolders/inbox/messageRules"
OVERRIDES_PATH = "/me/inferenceClassification/overrides"


class Clock:
    def __init__(self):
        self.now = NOW

    def __call__(self):
        return self.now


class Deadline:
    """An ``ActDeadline`` that allows ``starts`` batches or actions, then no more."""

    def __init__(self, starts: int):
        self.starts = starts

    def may_start(self) -> bool:
        self.starts -= 1
        return self.starts >= 0

    def left(self) -> float:
        """Seconds a throttled write may wait: none are throttled here."""
        return 30.0


@pytest.fixture
def box(monkeypatch):
    mailbox = TidyMailbox()
    fake = mailbox.fake()
    monkeypatch.setattr(transport, "make_client", fake.http_client)
    monkeypatch.setattr(ids, "ID_FAMILY", IdFamily())
    mailbox.graph = fake
    return mailbox


@pytest.fixture
def clock():
    return Clock()


@pytest.fixture
def plan_store(clock):
    return store.PlanStore(clock=clock)


async def make_plan(box, plan_store, n=3, config=RULES_ON, expect="planned", **kwargs):
    if not box.messages:
        box.messages = [message(i) for i in range(n)]
    kwargs.setdefault("action", "archive")
    kwargs.setdefault("sender", [SENDER])
    kwargs.setdefault("from_now_on", "rule")
    env = await tidy.plan_tidy(
        box.graph.graph_client(),
        config=config,
        zone=ZONE,
        signed_in=ACCOUNT,
        loaded_tools=ALL,
        now=NOW,
        plan_store=plan_store,
        **kwargs,
    )
    assert env["outcome"] == expect, env["outcome"]
    box.graph.seen.clear()
    return env


_SAYS = object()


async def run(box, plan_store, env, *, summary=_SAYS, config=RULES_ON, account=ACCOUNT, **kw):
    return await act.carry_out(
        box.graph.graph_client(),
        tool=kw.pop("tool", FAR),
        summary=env["plan"]["says"] if summary is _SAYS else summary,
        plan_id=kw.pop("plan_id", env["plan_id"]),
        skip=kw.pop("skip", None),
        config=config,
        account=account,
        now=NOW,
        plan_store=plan_store,
        **kw,
    )


def writes(box) -> list:
    return [s for s in box.graph.operations if s.method != "GET"]


def requests(box) -> int:
    return box.graph.counted


def rule_posts(box) -> list:
    return [s for s in writes(box) if s.path == RULES_PATH]


def stored(plan_store, env) -> dict:
    return json.loads(plan_store._entries[env["plan_id"]].blob)


def put(plan_store, plan: dict) -> None:
    """Put a plan in the store directly, sealed as `issue` would, past every check
    `issue` makes: what the act tools must refuse on their own."""
    blob = json.dumps(plan, ensure_ascii=False, separators=(",", ":")).encode()
    made = NOW
    plan_store._entries[plan["plan_id"]] = store._Entry(
        plan_id=plan["plan_id"],
        kind=str(plan.get("type")),
        blob=blob,
        mac=plan_store._seal(plan["plan_id"], blob),
        made=made,
        expires=made + plans.PLAN_TTL,
        order=0,
        units=[store.PENDING] * 4,
    )


# ── Planning: a rule or an override is stored for this tool ───────────────


async def test_a_rule_plan_is_stored_and_offered_to_this_tool(box, plan_store):
    env = await make_plan(box, plan_store)
    plan = env["plan"]
    assert plan["route"] == "far_reaching" and env["plan_id"] is not None
    assert plan_store.state_of(env["plan_id"]) == "issued"
    assert plan["says"][0] == f"{FROM_NOW_ON}archive new mail from 1 sender"
    assert plan["says"][1] == "The rule moves it to «Archive»"
    assert plan["says"][2] == f"Rule senders: {SENDER}"
    assert all(display_width(line) <= PROMPT_WIDTH for line in plan["says"])
    (offer,) = env["next"]
    assert (offer["template"], offer["tool"]) == ("carry_out", FAR)
    assert offer["args"] == {"plan_id": env["plan_id"]}


async def test_a_rule_plan_needs_mail_rules_and_the_setting(box, plan_store):
    env = await make_plan(box, plan_store)
    needs = {n["category"] for n in env["plan"]["needs"]}
    assert needs == {"mail_triage", "mail_rules"}
    assert plans.needs_settings(stored(plan_store, env)) == ["mailbox_settings_write"]


@pytest.mark.parametrize(
    ("action", "to", "first"),
    [
        ("archive", None, "archive new mail from 1 sender"),
        ("move", "Inbox/Receipts", "move new mail from 1 sender"),
        ("categorize", "Receipts", "categorize mail from 1 sender"),
    ],
)
async def test_archive_move_and_categorize_rules_ship(box, plan_store, action, to, first):
    env = await make_plan(box, plan_store, action=action, to=to)
    assert env["outcome"] == "planned"
    assert env["plan"]["says"][0] == FROM_NOW_ON + first


@pytest.mark.parametrize("action", ["mark_read", "delete"])
async def test_mark_read_and_delete_rules_need_a_later_version(box, plan_store, action):
    """§12.12: until the read-receipt check passes with the owner's setting, these stay
    refused: shown for review, never stored."""
    env = await make_plan(box, plan_store, action=action, expect="blocked")
    assert env["plan_id"] is None and len(plan_store) == 0
    assert env["plan"]["blocked"]["later_version"] is True
    assert env["plan"]["says"][0] == (
        "Review only: this plan can't be carried out — needs a later version"
    )
    assert "a later version" in env["plan"]["blocked"]["message"]
    assert env["next"] == []
    assert writes(box) == []


async def test_a_rule_line_never_passes_62_columns(box, plan_store):
    """A 35-column category and ten senders, the widest a rule plan's lines get."""
    # Ten addresses as short as an address gets fill the rule's two sender lines.
    senders = [f"s{n}@x.io" for n in range(10)]
    box.messages = [message(i, sender=senders[i]) for i in range(10)]
    category = "C" * 35
    env = await make_plan(box, plan_store, action="categorize", to=category, sender=senders)
    lines = env["plan"]["says"]
    assert lines[0] == f"{FROM_NOW_ON}categorize mail from 10 senders"
    assert lines[1] == f"The rule's category: «{category}»"
    assert len(lines) <= 10
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines), lines


async def test_a_domain_shows_and_is_written_with_its_at_sign(box, plan_store):
    box.messages = [message(i, sender="a@example.org") for i in range(2)]
    env = await make_plan(box, plan_store, action="categorize", to="News", sender=["example.org"])
    # Said on the consent screen: the rule matches any sender containing it (S1).
    assert env["plan"]["says"][0].endswith("categorize mail from 1 domain")
    assert "Senders containing: @example.org" in env["plan"]["says"]
    assert "@example.org.example.net" in env["understood"]["rule_matches"]
    await run(box, plan_store, env)
    (post,) = rule_posts(box)
    assert post.body["conditions"] == {"senderContains": ["@example.org"]}


async def test_a_rule_with_addresses_and_domains_is_refused_before_any_request(box, plan_store):
    """Outlook runs a rule only on mail that meets every condition, so addresses and
    domains in one rule would match nothing: never planned (decided in 7b step 2)."""
    box.messages = [message(0)]
    with pytest.raises(ValueError, match="addresses or domains"):
        await make_plan(box, plan_store, sender=[SENDER, "example.org"])
    assert requests(box) == 0


async def test_an_override_plan_is_stored_and_says_its_first_line(box, plan_store):
    env = await make_plan(box, plan_store, from_now_on="other")
    lines = env["plan"]["says"]
    assert lines[0] == f"{FROM_NOW_ON}one sender's mail goes to Other"
    assert lines[1] == f"That sender: {SENDER}"
    assert env["plan"]["route"] == "far_reaching"
    assert plan_store.state_of(env["plan_id"]) == "issued"
    assert all(display_width(line) <= PROMPT_WIDTH for line in lines)


async def test_an_override_whose_sender_cant_fit_its_line_is_refused(box, plan_store):
    """Refused, never cut, and before any request: the address is the agent's own
    `sender` (review of #317, N3), and the refusal says what to leave out."""
    long = "a" * 40 + "@" + "b" * 20 + ".example.com"
    box.messages = [message(0, sender=long)]
    with pytest.raises(ValueError, match="Leave from_now_on out"):
        await make_plan(box, plan_store, from_now_on="other", sender=[long])
    assert requests(box) == 0


# ── A run: the messages, then the rule ────────────────────────────────────


async def test_a_rule_is_written_after_the_messages_as_the_last_item(box, plan_store):
    env = await make_plan(box, plan_store)
    result = await run(box, plan_store, env)
    assert result["tool"] == FAR and result["outcome"] == "carried_out"
    assert [i["index"] for i in result["items"]] == [1, 2, 3, 4]
    assert [i["status"] for i in result["items"]] == ["done"] * 4
    # The three moves come first, in a batch; the rule's POST last, on its own.
    kinds = [("move" if s.path.endswith("/move") else s.path) for s in writes(box)]
    assert kinds == ["move", "move", "move", RULES_PATH]
    (post,) = rule_posts(box)
    assert not post.in_batch
    rule = stored(plan_store, env)["from_now_on"]["rule"]
    assert post.body == {
        "displayName": rule["name"],
        "sequence": 1,
        "isEnabled": True,
        "conditions": {"fromAddresses": [{"emailAddress": {"address": SENDER}}]},
        "actions": {"moveToFolder": ARCHIVE, "stopProcessingRules": False},
    }
    verified = receipts.validate_receipt(result["receipt"], account=ACCOUNT)
    ops = receipts.expand(verified)
    assert [o["op"] for o in ops] == ["moved"] * 3 + ["created"]
    created = ops[-1]
    assert created["kind"] == "rule" and created["id"] == box.rules[0]["id"]
    assert created["snapshot"] == {
        "name": rule["name"],
        "conditions": {"from_addresses": [SENDER]},
        "actions": {"move_to_folder": ARCHIVE},
    }
    assert result["receipt"]["cannot_undo"] == [
        {"what": receipts.CANNOT_UNDO["rule_acted"], "ref": box.rules[0]["id"]}
    ]
    assert plan_store.state_of(env["plan_id"]) == "finished"


async def test_a_rule_never_forwards_redirects_or_stops_other_rules(box, plan_store):
    env = await make_plan(box, plan_store, action="move", to="Inbox/Receipts")
    await run(box, plan_store, env)
    (post,) = rule_posts(box)
    actions = post.body["actions"]
    assert actions == {"moveToFolder": RECEIPTS, "stopProcessingRules": False}
    for key in ("forwardTo", "redirectTo", "forwardAsAttachmentTo", "permanentDelete"):
        assert key not in actions


async def test_a_categorize_rule_assigns_the_category(box, plan_store):
    env = await make_plan(box, plan_store, action="categorize", to="Receipts")
    await run(box, plan_store, env)
    (post,) = rule_posts(box)
    assert post.body["actions"] == {"assignCategories": ["Receipts"], "stopProcessingRules": False}


async def test_the_rule_goes_after_every_existing_rule(box, plan_store):
    box.rules = [
        {"id": "AQAAAOld1=", "displayName": "a", "sequence": 3, "isEnabled": True, "actions": {}},
        {"id": "AQAAAOld2=", "displayName": "b", "sequence": 7, "isEnabled": False, "actions": {}},
        {"id": "AQAAAOld3=", "displayName": "c", "isEnabled": True, "actions": {}},
    ]
    env = await make_plan(box, plan_store)
    await run(box, plan_store, env)
    assert rule_posts(box)[0].body["sequence"] == 8


async def test_a_rules_listing_that_doesnt_end_leaves_the_rule_unwritten(box, plan_store):
    box.rules = [
        {"id": f"AQAAAOld{n}=", "displayName": "x", "sequence": n, "actions": {}}
        for n in range(1, 3)
    ]
    box.rules_page, box.rules_endless = 1, True
    env = await make_plan(box, plan_store)
    result = await run(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"] * 3 + ["failed"]
    assert result["items"][3]["code"] == "rules_unlisted"
    assert rule_posts(box) == []
    listings = [s for s in box.graph.operations if s.path == RULES_PATH and s.method == "GET"]
    # The first page before any write (B1), then the 10 pages before the POST.
    assert len(listings) == 11
    assert result["outcome"] == "partly_carried_out"
    assert plan_store.state_of(env["plan_id"]) == "partly"


async def test_an_identical_enabled_rule_is_already_done(box, plan_store):
    env = await make_plan(box, plan_store)
    same = {
        "id": "AQAAAMine=",
        "displayName": "set by hand",
        "sequence": 2,
        "isEnabled": True,
        "conditions": {"fromAddresses": [{"emailAddress": {"address": SENDER, "name": "N"}}]},
        "actions": {"moveToFolder": ARCHIVE, "stopProcessingRules": False},
    }
    box.rules = [same]
    result = await run(box, plan_store, env)
    assert result["items"][3]["status"] == "already_done"
    assert rule_posts(box) == []
    # A disabled copy doesn't count: the rule is written.
    box.rules = [{**same, "isEnabled": False}]
    box.messages = [message(i) for i in range(10, 12)]
    again = await make_plan(box, plan_store)
    assert (await run(box, plan_store, again))["items"][-1]["status"] == "done"
    assert len(rule_posts(box)) == 1


async def test_an_earlier_rule_that_stops_processing_is_named(box, plan_store):
    box.rules = [
        {"id": "AQAAAOld1=", "displayName": "a", "sequence": 1, "isEnabled": True,
         "actions": {"moveToFolder": RECEIPTS}},
        {"id": "AQAAAOld2=", "displayName": "b", "sequence": 2, "isEnabled": True,
         "actions": {"stopProcessingRules": True}},
        {"id": "AQAAAOld3=", "displayName": "c", "sequence": 3, "isEnabled": False,
         "actions": {"permanentDelete": True}},
    ]  # fmt: skip
    env = await make_plan(box, plan_store)
    result = await run(box, plan_store, env)
    warning = result["understood"]["rule_may_not_run"]
    assert "Rule 2" in warning and "Rule 3" not in warning and "Rule 1" not in warning
    assert result["items"][3]["status"] == "done"


async def test_a_rule_waits_until_no_message_is_left_unattempted(box, plan_store):
    """§12.8: a lasting change is attempted only when no earlier item of the run is
    `not_attempted`. A rerun does the rest, the rule last."""
    env = await make_plan(box, plan_store, n=25)
    result = await run(box, plan_store, env, deadline=Deadline(1))
    statuses = [i["status"] for i in result["items"]]
    assert statuses == ["done"] * 20 + ["not_attempted"] * 6
    assert rule_posts(box) == []
    assert plan_store.state_of(env["plan_id"]) == "partly"
    again = await run(box, plan_store, env)
    assert [i["status"] for i in again["items"]] == ["already_done"] * 20 + ["done"] * 6
    assert len(rule_posts(box)) == 1


async def test_a_rule_after_a_run_stopped_by_a_403_is_not_attempted(box, plan_store):
    env = await make_plan(box, plan_store, n=2)
    box.force["AAMkMsg000"] = (403, {"error": {"code": "ErrorAccessDenied", "message": "x"}})
    result = await run(box, plan_store, env)
    assert result["items"][-1]["status"] == "not_attempted"
    assert rule_posts(box) == []


async def test_a_5xx_on_the_rule_is_unknown_and_never_sent_again(box, plan_store):
    env = await make_plan(box, plan_store)
    box.rule_post = (503, {"error": {"code": "ServiceUnavailable", "message": "busy"}})
    result = await run(box, plan_store, env)
    assert result["items"][3]["status"] == "unknown_outcome"
    assert len(rule_posts(box)) == 1
    assert plan_store.state_of(env["plan_id"]) == "finished"
    # The same call again returns the stored outcome; nothing is sent.
    replay = await run(box, plan_store, env)
    assert replay["understood"]["replayed"] is True
    assert len(rule_posts(box)) == 1


async def test_an_in_flight_rule_is_reported_and_never_resent_on_a_rerun(box, plan_store):
    """A message left unattempted makes a rerun; the rule, in flight when an earlier run
    was cut short, is `unknown_outcome` and never written again (§5.6)."""
    env = await make_plan(box, plan_store, n=2)
    entry = plan_store._entries[env["plan_id"]]
    entry.units[2] = store.IN_FLIGHT
    entry.state = store.PARTLY
    result = await run(box, plan_store, env)
    assert result["items"][2]["status"] == "unknown_outcome"
    assert rule_posts(box) == []


async def test_a_4xx_on_the_rule_fails_it_and_a_rerun_writes_it(box, plan_store):
    env = await make_plan(box, plan_store)
    box.rule_post = (400, {"error": {"code": "ErrorInvalidRule", "message": "no"}})
    result = await run(box, plan_store, env)
    assert result["items"][3]["status"] == "failed"
    assert result["items"][3]["code"] == "ErrorInvalidRule"
    assert plan_store.state_of(env["plan_id"]) == "partly"
    again = await run(box, plan_store, env)
    assert again["items"][3]["status"] == "done"
    assert len(rule_posts(box)) == 2


async def test_skip_takes_only_the_messages_numbers(box, plan_store):
    env = await make_plan(box, plan_store)
    with pytest.raises(ValueError, match="rule"):
        await run(box, plan_store, env, skip=[4])
    assert requests(box) == 0
    result = await run(box, plan_store, env, skip=[1])
    assert [i["status"] for i in result["items"]] == [
        "skipped_by_request",
        "done",
        "done",
        "done",
    ]


async def test_the_rules_ceiling_covers_ten_pages_and_the_post(box, plan_store):
    env = await make_plan(box, plan_store)
    plan = stored(plan_store, env)
    # A rule: the first page before any write, 10 before the POST, the POST, and 10 to
    # look for it after an unknown outcome. An override: 5, its write, 5.
    assert plans.act_ceiling(plan) == 4 + 3 + plans.TIDY_TARGET_READS + 22
    other = await make_plan(box, plan_store, from_now_on="other", action="mark_read")
    assert plans.act_ceiling(stored(plan_store, other)) == 4 + 3 + 11


# ── Overrides ─────────────────────────────────────────────────────────────


async def test_an_override_is_posted_after_the_messages(box, plan_store):
    env = await make_plan(box, plan_store, from_now_on="other")
    result = await run(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"] * 4
    last = writes(box)[-1]
    assert (last.method, last.path) == ("POST", OVERRIDES_PATH)
    assert last.body == {"classifyAs": "other", "senderEmailAddress": {"address": SENDER}}
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    created = ops[-1]
    assert (created["op"], created["kind"], created["id"]) == ("created", "override", "ov-1")
    assert created["snapshot"] == {"address": SENDER, "classify_as": "other", "was": None}
    assert result["receipt"]["cannot_undo"] == []


async def test_an_existing_override_is_changed_in_place(box, plan_store):
    """The classic tool's finding: Graph refuses a second POST for one sender, so the
    override the plan read is PATCHed (decided in 7b step 2)."""
    box.overrides = [
        {"id": "ov-9", "senderEmailAddress": {"address": SENDER}, "classifyAs": "focused"}
    ]
    env = await make_plan(box, plan_store, from_now_on="other")
    result = await run(box, plan_store, env)
    last = writes(box)[-1]
    assert (last.method, last.path) == ("PATCH", f"{OVERRIDES_PATH}/ov-9")
    assert last.body == {"classifyAs": "other"}
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert ops[-1]["snapshot"] == {"address": SENDER, "classify_as": "other", "was": "focused"}


async def test_an_override_already_as_planned_is_already_so(box, plan_store):
    env = await make_plan(box, plan_store, from_now_on="other")
    box.overrides = [
        {"id": "ov-9", "senderEmailAddress": {"address": SENDER.upper()}, "classifyAs": "other"}
    ]
    result = await run(box, plan_store, env)
    assert result["items"][-1]["status"] == "already_so"
    assert not [s for s in writes(box) if "inferenceClassification" in s.path]


async def test_an_override_changed_since_the_plan_refuses_with_nothing_written(box, plan_store):
    env = await make_plan(box, plan_store, from_now_on="other")
    box.overrides = [
        {"id": "ov-9", "senderEmailAddress": {"address": SENDER}, "classifyAs": "focused"}
    ]
    with pytest.raises(PlanRefusedError) as refused:
        await run(box, plan_store, env)
    assert refused.value.code == "plan_changed"
    assert writes(box) == []
    assert plan_store.state_of(env["plan_id"]) == "issued"


# ── Gates, before any request ─────────────────────────────────────────────


async def _refused(box, plan_store, env, code, **kwargs):
    with pytest.raises(PlanRefusedError) as refused:
        await run(box, plan_store, env, **kwargs)
    assert refused.value.code == code
    assert writes(box) == []
    return refused.value


async def test_read_only_refuses_before_any_request(box, plan_store):
    env = await make_plan(box, plan_store)
    with pytest.raises(ReadOnlyError):
        await run(box, plan_store, env, config=Config(read_only=True, mailbox_settings_write=True))
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_a_withheld_mail_rules_refuses_before_any_request(box, plan_store):
    env = await make_plan(box, plan_store)
    withheld = Config(allow_categories=["mail_triage"], mailbox_settings_write=True)
    with pytest.raises(PermissionDeniedError) as refused:
        await run(box, plan_store, env, config=withheld)
    assert "category 'mail_rules'" in str(refused.value)
    assert FAR in str(refused.value)
    assert requests(box) == 0


async def test_a_setting_turned_off_since_the_plan_refuses(box, plan_store):
    env = await make_plan(box, plan_store)
    refused = await _refused(box, plan_store, env, "plan_needs_setting", config=Config())
    assert "mailbox_settings_write" in str(refused)
    assert str(refused).rstrip().endswith(LEAVE_SETTINGS_TO_THE_USER)
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_mail_send_goes_through_the_literal_gate(box, plan_store, monkeypatch):
    """§9.4: a far-reaching plan that emails people is gated by `check_sends_mail` with
    this tool's name, so the send scan finds it, and the refusal says what would be
    emailed. A stand-in meeting plan, as if its step had landed."""
    from tests.intent_plan_fakes import make, meeting_item, register_kinds

    register_kinds(monkeypatch)
    plan = make("change_meeting", [meeting_item(attendees=("sam@example.com",))])
    assert plan["route"] == "far_reaching"
    plan_store.issue(plan)
    seen = []
    real = act.check_sends_mail

    def spy(config, tool, doing, *, emails=True):
        seen.append((tool, doing, emails))
        return real(config, tool, doing, emails=emails)

    monkeypatch.setattr(act, "check_sends_mail", spy)
    withheld = Config(allow_categories=["calendar_write"])
    with pytest.raises(PermissionDeniedError) as refused:
        await run(box, plan_store, {"plan": plan, "plan_id": plan["plan_id"]}, config=withheld)
    assert "category 'mail_send'" in str(refused.value)
    assert "change a meeting, which emails its attendees" in str(refused.value)
    assert seen == [(FAR, "change a meeting, which emails its attendees", True)]
    assert requests(box) == 0


# ── The route, and what this version can carry out ────────────────────────


async def test_a_mailbox_plan_is_refused_naming_the_other_tool(box, plan_store):
    env = await make_plan(box, plan_store, from_now_on=None, sender=None)
    refused = await _refused(box, plan_store, env, "plan_wrong_tool")
    assert CARRY_OUT in str(refused) and FAR not in str(refused)
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_a_rule_plan_is_refused_by_the_mailbox_tool(box, plan_store):
    env = await make_plan(box, plan_store)
    refused = await _refused(box, plan_store, env, "plan_wrong_tool", tool=CARRY_OUT)
    assert FAR in str(refused)
    assert requests(box) == 0


def test_built_names_the_plan_types_per_route():
    every = frozenset(
        {"tidy", "schedule", "undo", "change_meeting", "answer_invites", "clear_time"}
    )
    assert plans.BUILT == {"mailbox": every, "far_reaching": every}


async def test_the_store_refuses_a_plan_this_version_cant_carry_out(box, plan_store):
    env = await make_plan(box, plan_store, action="mark_read", expect="blocked")
    shown = {k: v for k, v in env["plan"].items() if k != "blocked"}
    rebuilt = {**shown, "says": shown["says"][1:], "plan_id": plans.new_plan_id()}
    rebuilt["from_now_on"]["rule"]["name"] = tidy.rule_name(rebuilt)
    rebuilt["ids"] = ["AAMkMsg000", "AAMkMsg001", "AAMkMsg002"]
    plans.validate_plan(rebuilt)
    with pytest.raises(PlanRefusedError) as refused:
        plan_store.issue(rebuilt)
    assert refused.value.code == "plan_not_built"
    assert len(plan_store) == 0


@pytest.mark.parametrize("tool", [CARRY_OUT, FAR])
async def test_both_act_tools_refuse_a_plan_not_built_put_in_the_store(box, plan_store, tool):
    env = await make_plan(box, plan_store, action="mark_read", expect="blocked")
    shown = {k: v for k, v in env["plan"].items() if k != "blocked"}
    rebuilt = {**shown, "says": shown["says"][1:], "plan_id": plans.new_plan_id()}
    rebuilt["from_now_on"]["rule"]["name"] = tidy.rule_name(rebuilt)
    rebuilt["ids"] = ["AAMkMsg000", "AAMkMsg001", "AAMkMsg002"]
    put(plan_store, rebuilt)
    refused = await _refused(
        box, plan_store, {"plan": rebuilt, "plan_id": rebuilt["plan_id"]}, "plan_not_built",
        tool=tool,
    )  # fmt: skip
    assert "later version" in str(refused)
    assert requests(box) == 0
    assert plan_store.state_of(rebuilt["plan_id"]) == "issued"


@pytest.mark.parametrize("tool", [CARRY_OUT, FAR])
async def test_both_act_tools_refuse_an_unknown_or_unregistered_type(
    box, plan_store, tool, monkeypatch
):
    from tests.intent_plan_fakes import make, meeting_item, register_kinds

    register_kinds(monkeypatch)
    meeting = make("change_meeting", [meeting_item()])
    monkeypatch.delitem(plans.KINDS, "change_meeting")
    put(plan_store, meeting)
    for plan in (meeting, {**meeting, "plan_id": plans.new_plan_id(), "type": "mystery"}):
        put(plan_store, plan)
        with pytest.raises(PlanRefusedError) as refused:
            await run(
                box,
                plan_store,
                {"plan": plan, "plan_id": plan["plan_id"]},
                tool=tool,
                summary=["anything"],
            )
        assert refused.value.code == "plan_not_built"
        assert "mystery" not in str(refused.value)
    assert requests(box) == 0


async def test_a_type_no_version_built_is_refused_by_both_tools(box, plan_store, monkeypatch):
    """Every type is built since 7b-2 step 4, so a version without clear_time stands in."""
    from tests.intent_plan_fakes import SHIPPED_BUILT, clear_item, make, register_kinds

    register_kinds(monkeypatch)
    plan = make("clear_time", [clear_item()])
    without = {route: types - {"clear_time"} for route, types in SHIPPED_BUILT.items()}
    monkeypatch.setattr(plans, "BUILT", without)
    assert plans.blocked_for(Config(), plan)["later_version"] is True
    with pytest.raises(PlanRefusedError) as refused:
        plan_store.issue(plan)
    assert refused.value.code == "plan_not_built"
    put(plan_store, plan)
    for tool in (CARRY_OUT, FAR):
        with pytest.raises(PlanRefusedError) as refused:
            await run(box, plan_store, {"plan": plan, "plan_id": plan["plan_id"]}, tool=tool)
        assert refused.value.code == "plan_not_built"
    assert requests(box) == 0


# ── Every refusal path of the mailbox tool, for this one ──────────────────


async def test_an_unknown_plan_id_is_refused(box, plan_store):
    env = await make_plan(box, plan_store)
    for forged in (plans.new_plan_id(), "not-a-plan-id", None):
        await _refused(box, plan_store, env, "plan_unknown", plan_id=forged)
    assert requests(box) == 0


async def test_a_summary_that_differs_is_refused_before_any_request(box, plan_store):
    env = await make_plan(box, plan_store)
    lines = list(env["plan"]["says"])
    for changed in (lines[1:], [lines[0] + " ", *lines[1:]], [*lines, "And more"]):
        await _refused(box, plan_store, env, "plan_summary_mismatch", summary=changed)
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_an_expired_plan_is_refused(box, plan_store, clock):
    env = await make_plan(box, plan_store)
    clock.now = NOW + timedelta(minutes=15)
    await _refused(box, plan_store, env, "plan_expired")
    assert requests(box) == 0


async def test_another_sign_in_is_refused(box, plan_store):
    env = await make_plan(box, plan_store)
    await _refused(box, plan_store, env, "plan_account", account="other@example.com")
    assert requests(box) == 0


async def test_a_finished_plan_with_another_summary_is_refused(box, plan_store):
    env = await make_plan(box, plan_store)
    await run(box, plan_store, env)
    box.graph.seen.clear()
    await _refused(box, plan_store, env, "plan_finished", summary=["Something else"])
    assert requests(box) == 0


async def test_an_altered_stored_plan_is_discarded(box, plan_store):
    env = await make_plan(box, plan_store)
    entry = plan_store._entries[env["plan_id"]]
    changed = json.loads(entry.blob)
    changed["from_now_on"]["rule"]["actions"]["move_to_folder"] = RECEIPTS
    entry.blob = json.dumps(changed, ensure_ascii=False, separators=(",", ":")).encode()
    await _refused(box, plan_store, env, "plan_integrity")
    assert requests(box) == 0


async def test_a_concurrent_call_is_refused_while_one_runs(box, plan_store):
    import asyncio

    env = await make_plan(box, plan_store)
    box.graph.delays.append((lambda seen: seen.in_batch, 0.3))
    first = asyncio.ensure_future(run(box, plan_store, env))
    await asyncio.sleep(0.05)
    with pytest.raises(PlanRefusedError) as refused:
        await run(box, plan_store, env)
    assert refused.value.code == "plan_running"
    assert (await first)["outcome"] == "carried_out"
    assert len(rule_posts(box)) == 1


def test_the_description_takes_one_row_of_the_approval_prompt():
    """As outlook_carry_out's (1.36.2, P-UI1 on Claude Code 2.1.346): the box wraps a
    line past 70 columns, so one line of at most 68, and one row, not two, so an 8-line
    summary has a row to spare at 80x24 (with two rows this tool had none). It says what
    the agent passes: the `says` the person approved as `summary`, as is, and item
    numbers as `skip`. What it does is its name."""
    import outlook_mcp.server as server

    tool = server.mcp._tool_manager.get_tool(FAR)
    if tool is None:
        pytest.skip("intents not loaded in this selection")
    (line,) = tool.description.splitlines()
    assert len(line) <= 68, line
    for needed in ("summary", "`says`", "the person approved", "as is", "skip", "item numbers"):
        assert needed in line, needed


# ── Fix round 1: the review of 9c575ca (B1, S1-S3, nits) and P-UI1 on 2.1.346 ──

from outlook_mcp.errors import RULE_LIST_DENIED, GraphAPIError  # noqa: E402
from outlook_mcp.intents import inbox_rules  # noqa: E402


def _rules_answer_after(box, n: int, answer):
    """The rules listing answers normally ``n`` times, then ``answer`` (a (status, body),
    or an exception to raise, as no answer at all)."""
    calls = {"n": 0}

    def handler(seen, match):
        calls["n"] += 1
        if calls["n"] <= n:
            return box._list_rules(seen, match)
        if isinstance(answer, BaseException):
            raise answer
        return answer

    box.graph.on(r"/me/mailFolders/inbox/messageRules", handler)


@pytest.mark.parametrize(
    "answer",
    [
        (403, {"error": {"code": "ErrorAccessDenied", "message": "no"}}),
        (503, {"error": {"code": "ServiceUnavailable", "message": "busy"}}),
        httpx.ConnectError("dropped"),
    ],
    ids=["403", "503", "no-answer"],
)
async def test_b1_a_rules_listing_that_fails_after_the_messages_returns_their_receipt(
    box, plan_store, answer
):
    """§5.10 step 7: nothing is raised once anything was written. The messages moved;
    their results and receipt come back, and the rule is `failed`, unwritten."""
    env = await make_plan(box, plan_store)
    _rules_answer_after(box, 1, answer)  # the first page before any write reads fine
    result = await run(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"] * 3 + ["failed"]
    assert result["items"][3]["code"] == "rules_unreadable"
    assert "rule was not written" in result["items"][3]["message"]
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert [o["op"] for o in ops] == ["moved"] * 3
    assert rule_posts(box) == []
    assert plan_store.state_of(env["plan_id"]) == "partly"


async def test_b1_a_mailbox_that_refuses_its_rules_refuses_the_plan_before_any_write(
    box, plan_store
):
    env = await make_plan(box, plan_store)
    _rules_answer_after(box, 0, (403, {"error": {"code": "ErrorAccessDenied", "message": "x"}}))
    with pytest.raises(GraphAPIError) as refused:
        await run(box, plan_store, env)
    assert refused.value.action == RULE_LIST_DENIED
    assert writes(box) == []
    assert plan_store.state_of(env["plan_id"]) == "issued"


async def test_b1_a_rule_is_never_planned_on_a_mailbox_that_refuses_its_rules(box, plan_store):
    box.messages = [message(i) for i in range(2)]
    _rules_answer_after(box, 0, (403, {"error": {"code": "ErrorAccessDenied", "message": "x"}}))
    with pytest.raises(GraphAPIError) as refused:
        await make_plan(box, plan_store)
    assert refused.value.action == RULE_LIST_DENIED
    assert len(plan_store) == 0


async def test_b1_a_graph_code_no_result_can_hold_never_raises_after_a_write(box, plan_store):
    env = await make_plan(box, plan_store)
    box.rule_post = (400, {"error": {"code": "Bad‮code", "message": "no"}})
    result = await run(box, plan_store, env)
    assert result["items"][3]["status"] == "failed" and result["items"][3]["code"] is None
    assert [i["status"] for i in result["items"][:3]] == ["done"] * 3


async def test_s2_a_rule_whose_post_outcome_is_unknown_is_found_and_recorded(box, plan_store):
    env = await make_plan(box, plan_store)
    box.rule_post = (503, {"error": {"code": "ServiceUnavailable", "message": "busy"}})
    box.rule_post_made = True  # Graph made it, then failed to say so
    result = await run(box, plan_store, env)
    assert result["items"][3]["status"] == "done"
    assert result["items"][3]["code"] == "found_after_unknown_outcome"
    assert len(rule_posts(box)) == 1, "never sent again"
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert (ops[-1]["op"], ops[-1]["kind"], ops[-1]["id"]) == (
        "created",
        "rule",
        box.rules[0]["id"],
    )
    assert result["receipt"]["cannot_undo"][0]["ref"] == box.rules[0]["id"]


async def test_s2_a_rule_not_found_stays_unknown_and_names_itself(box, plan_store):
    env = await make_plan(box, plan_store)
    box.rule_post = (503, {"error": {"code": "ServiceUnavailable", "message": "busy"}})
    result = await run(box, plan_store, env)
    item = result["items"][3]
    assert item["status"] == "unknown_outcome"
    name = stored(plan_store, env)["from_now_on"]["rule"]["name"]
    assert f"«{name}»" in item["message"] and "not sent again" in item["message"]
    assert "outlook_undo can't remove it" in item["message"]
    assert "outlook_undo can't remove it" in result["understood"]["rule_unconfirmed"]
    assert len(rule_posts(box)) == 1


# A 200 that isn't a rules listing (review of 0383c90, M1, and its follow-up): read
# strictly, it is `rules_unreadable`, never a whole, empty listing.
GARBLED_LISTINGS = {
    "no-value": lambda box: {},
    "value-null": lambda box: {"value": None},
    # The rule Graph made, listed without its id: read leniently, it was "found" and
    # recorded as done with nothing in the receipt for undo to delete.
    "made-rule-without-id": lambda box: {
        "value": [{k: v for k, v in box.rules[0].items() if k != "id"}]
    },
}


@pytest.mark.parametrize("garbled", list(GARBLED_LISTINGS.values()), ids=list(GARBLED_LISTINGS))
async def test_a_garbled_listing_before_the_post_leaves_the_rule_unwritten(
    box, plan_store, garbled
):
    box.rules = [{"id": "AQAAAOld1=", "displayName": "x", "sequence": 1, "actions": {}}]
    env = await make_plan(box, plan_store)
    _rules_answer_after(box, 1, (200, garbled(box)))  # the first page before any write reads
    result = await run(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"] * 3 + ["failed"]
    assert result["items"][3]["code"] == "rules_unreadable"
    assert "couldn't list the inbox rules" in result["items"][3]["message"]
    assert rule_posts(box) == []
    assert result["outcome"] == "partly_carried_out"


@pytest.mark.parametrize("garbled", list(GARBLED_LISTINGS.values()), ids=list(GARBLED_LISTINGS))
async def test_n5_a_garbled_first_page_refuses_before_any_message_moves(box, plan_store, garbled):
    """Review of 3eedbc1, N5: the first page read before any write is strict too, so a
    reply that isn't a listing refuses the carry-out as a failed listing does, nothing
    written, and refuses a rule plan before it is stored."""
    box.rules = [{"id": "AQAAAOld1=", "displayName": "x", "sequence": 1, "actions": {}}]
    env = await make_plan(box, plan_store)
    _rules_answer_after(box, 0, (200, garbled(box)))
    with pytest.raises(GraphAPIError) as refused:
        await run(box, plan_store, env)
    assert refused.value.error_code == "RulesListingUnreadable"
    assert str(refused.value).startswith(inbox_rules.RULES_UNREADABLE)
    assert writes(box) == []
    assert {m["parentFolderId"] for m in box.messages} == {INBOX}
    assert plan_store.state_of(env["plan_id"]) == "issued"

    held = len(plan_store)
    with pytest.raises(GraphAPIError) as not_planned:
        await make_plan(box, plan_store)
    assert not_planned.value.error_code == "RulesListingUnreadable"
    assert len(plan_store) == held


@pytest.mark.parametrize("garbled", list(GARBLED_LISTINGS.values()), ids=list(GARBLED_LISTINGS))
async def test_an_unreadable_post_reply_then_a_garbled_listing_stays_unknown(
    box, plan_store, garbled
):
    """Graph makes the rule but answers the POST with something that isn't a JSON object,
    and then the listing that looks for it is garbled. The carry-out says it couldn't
    confirm (`unknown_outcome`, naming the rule; never sent again), never that the rule
    is missing or found. The receipt holds the three moves and nothing for the rule: no id
    was confirmed, so undo can't reach it, and the item says where to look."""
    env = await make_plan(box, plan_store)
    box.rule_post, box.rule_post_made = (201, []), True

    def garble_the_listing(b):
        b.rules_listing = (200, garbled(b))

    box.after_rule_post = garble_the_listing
    result = await run(box, plan_store, env)
    item = result["items"][3]
    assert [i["status"] for i in result["items"][:3]] == ["done"] * 3
    assert (item["status"], item["code"]) == ("unknown_outcome", "UnreadableResponse")
    name = stored(plan_store, env)["from_now_on"]["rule"]["name"]
    assert item["message"] == (
        f"Graph didn't say whether the rule «{name}» was made. It was not sent again, and "
        "outlook_undo can't remove it: look for it in Outlook's inbox rules and delete it "
        "if it's there."
    )
    # Said for the run too (review of 3eedbc1, S3): the receipt can't hold the rule.
    assert result["understood"]["rule_unconfirmed"] == (
        f"The rule «{name}» may have been made, but Graph didn't confirm it, so this run's "
        "receipt doesn't hold it and outlook_undo can't remove it. If it is in Outlook's "
        "inbox rules, the person deletes it there."
    )
    assert len(rule_posts(box)) == 1 and len(box.rules) == 1  # made, sent once
    # Not all confirmed done, and finished: a rerun only replays, never posts again.
    assert result["outcome"] == "partly_carried_out"
    assert plan_store.state_of(env["plan_id"]) == "finished"
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert [(o["op"], o["kind"]) for o in ops] == [("moved", "message")] * 3
    assert result["receipt"]["cannot_undo"] == []


async def test_an_unreadable_post_reply_with_a_readable_listing_finds_the_rule(box, plan_store):
    """The control: the same unreadable POST reply, and a listing that reads: the rule is
    found by its name and contents and recorded, so undo can delete it."""
    env = await make_plan(box, plan_store)
    box.rule_post, box.rule_post_made = (201, []), True
    result = await run(box, plan_store, env)
    assert (result["items"][3]["status"], result["items"][3]["code"]) == (
        "done",
        "found_after_unknown_outcome",
    )
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert (ops[-1]["op"], ops[-1]["kind"], ops[-1]["id"]) == (
        "created",
        "rule",
        box.rules[0]["id"],
    )
    assert "rule_unconfirmed" not in result["understood"]


async def test_s2_a_rerun_looks_for_a_rule_left_in_flight(box, plan_store):
    """A run cut short with the rule in flight and a message still to do: the rerun moves
    the message, finds the rule by its name and contents, and records it, sending no
    second POST."""
    env = await make_plan(box, plan_store, n=2)
    plan = stored(plan_store, env)
    entry = plan_store._entries[env["plan_id"]]
    entry.units[2] = store.IN_FLIGHT
    entry.state = store.PARTLY
    body = inbox_rules.wire(plan["from_now_on"]["rule"], sequence=1)
    box.rules = [{"id": "AQAAAMade=", **body}]
    result = await run(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done", "done", "done"]
    assert result["items"][2]["code"] == "found_after_unknown_outcome"
    assert rule_posts(box) == []
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert ops[-1]["id"] == "AQAAAMade="


@pytest.mark.parametrize(
    ("changes", "words"),
    [
        ({"sequence": 1}, "its place in the order is 1 where 3 was asked for"),
        (
            {"conditions": {"fromAddresses": [{"emailAddress": {"address": "x@example.com"}}]}},
            "its senders",
        ),
        ({"actions": {"moveToFolder": "AAMkElsewhere", "stopProcessingRules": True}}, "reply"),
    ],
    ids=["sequence", "senders", "unreadable"],
)
async def test_s3_a_rule_graph_stored_unlike_the_approved_one_is_said(
    box, plan_store, changes, words
):
    box.rules = [
        {"id": f"AQAAAOld{n}=", "displayName": "x", "sequence": n, "actions": {}} for n in (1, 2)
    ]
    env = await make_plan(box, plan_store)
    box.rule_stored_changes = changes
    result = await run(box, plan_store, env)
    note = result["understood"]["rule_stored_unlike_approved"]
    assert words in note and "Outlook's inbox rules" in note
    assert result["items"][3]["status"] == "done"
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert ops[-1]["kind"] == "rule", "the receipt is kept, so undo can delete it"


async def test_s3_no_note_when_graph_stored_the_rule_as_approved(box, plan_store):
    env = await make_plan(box, plan_store)
    result = await run(box, plan_store, env)
    assert "rule_stored_unlike_approved" not in result["understood"]


async def test_n6_a_snapshot_the_receipt_refuses_falls_back_to_the_rule_as_sent(box, plan_store):
    env = await make_plan(box, plan_store, action="categorize", to="Receipts")
    box.rule_stored_changes = {
        "actions": {"assignCategories": ["Rec‮ipts"], "stopProcessingRules": False}
    }
    result = await run(box, plan_store, env)
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert ops[-1]["snapshot"]["actions"] == {"assign_categories": ["Receipts"]}


async def test_n7_an_override_gone_before_its_patch_is_not_finished(box, plan_store):
    box.overrides = [
        {"id": "ov-9", "senderEmailAddress": {"address": SENDER}, "classifyAs": "focused"}
    ]
    env = await make_plan(box, plan_store, from_now_on="other")
    box.override_write = (404, {"error": {"code": "ErrorItemNotFound", "message": "gone"}})
    result = await run(box, plan_store, env)
    assert result["items"][-1]["status"] == "failed"
    assert result["items"][-1]["code"] == "override_gone"
    assert result["outcome"] == "partly_carried_out"


async def test_n4_a_sender_setting_that_cant_be_told_refuses_the_override_plan(box, plan_store):
    box.messages = [message(0)]
    box.overrides_endless = True
    with pytest.raises(ValueError, match="5 pages"):
        await make_plan(box, plan_store, from_now_on="other")


async def test_n8_a_refusal_after_a_partial_run_never_says_nothing_was_done(box, plan_store):
    env = await make_plan(box, plan_store, n=25)
    await run(box, plan_store, env, deadline=Deadline(1))
    assert plan_store.state_of(env["plan_id"]) == "partly"
    box.graph.seen.clear()
    refused = await _refused(box, plan_store, env, "plan_needs_setting", config=Config())
    assert "This call did nothing more" in str(refused)
    assert "Nothing was done." not in str(refused)


def test_n1_the_writer_refuses_what_the_plan_schema_would():
    rule = {
        "name": "outlook-mcp tidy 2026-12-03 abcdef",
        "conditions": {"sender_contains": ["example.org"]},
        "actions": {"assign_categories": ["News"]},
    }
    assert inbox_rules.wire(rule, sequence=1)["conditions"] == {"senderContains": ["@example.org"]}
    for bad in (
        {**rule, "name": "Newsletters"},
        {**rule, "conditions": {"sender_contains": ["@evil"]}},
        {**rule, "actions": {"assign_categories": []}},
    ):
        with pytest.raises(ValueError):
            inbox_rules.wire(bad, sequence=1)


def test_n3_an_action_this_build_cant_name_counts_as_stopping():
    rows = [
        {"sequence": 1, "isEnabled": True, "actions": {"moveToFolder": "f"}},
        {"sequence": 2, "isEnabled": True, "actions": {"someNewAction": True}},
        {"sequence": 3, "isEnabled": True, "actions": {"permanentDelete": True}},
        {"sequence": 4, "isEnabled": False, "actions": {"stopProcessingRules": True}},
    ]
    assert inbox_rules.stoppers(rows) == [2, 3]
    assert "asked to go after them" in inbox_rules.may_not_run([2, 3])
    assert "runs last" not in inbox_rules.may_not_run([2])


# ── P-UI1 on Claude Code 2.1.346: a far-reaching summary is at most 8 lines ──


async def test_a_rule_plan_at_its_widest_fits_eight_lines_and_line_one_leads(box, plan_store):
    senders = [f"s{n}@x.io" for n in range(10)]
    box.messages = [message(i, sender=senders[i % 10]) for i in range(100)]
    env = await make_plan(
        box, plan_store, action="move", to="Inbox/Receipts", sender=senders, n=100
    )
    lines = env["plan"]["says"]
    assert len(lines) <= 8
    assert lines[0] == f"{FROM_NOW_ON}move new mail from 10 senders"
    assert not [line for line in lines if line.startswith(("From s", "Also from", "And "))]


async def test_a_blocked_rule_with_a_read_receipt_line_stays_within_eight(box, plan_store):
    box.messages = [message(i) for i in range(3)]
    box.messages[0]["isReadReceiptRequested"] = True
    env = await make_plan(box, plan_store, action="mark_read", expect="blocked")
    plan_lines = env["plan"]["says"][1:]  # the review line is not part of the plan
    # The rule's 3 lines, the action, the read-receipt line, which, received.
    assert len(plan_lines) == 7
    assert plan_lines[0] == f"{FROM_NOW_ON}mark mail from 1 sender as read"


async def test_an_override_plan_at_its_widest_fits_eight_lines(box, plan_store):
    """The widest an override gets: a sender pinned to Focused (N2's line), a move into a
    folder inside Deleted Items (its line), and one left out for a read receipt."""
    long = "quarterly.newsletters@members-updates.example.com"
    box.folders["bin-sub"] = {"id": "bin-sub", "displayName": "Old", "parentFolderId": DELETED}
    box.overrides = [
        {"id": "ov-1", "senderEmailAddress": {"address": long}, "classifyAs": "focused"}
    ]
    box.messages = [message(i, sender=long) for i in range(3)]
    box.messages[0]["isReadReceiptRequested"] = True
    env = await make_plan(
        box, plan_store, action="move", to="Deleted Items/Old", sender=[long], from_now_on="other"
    )
    lines = env["plan"]["says"]
    assert len(lines) == 8, lines
    assert lines[0] == f"{FROM_NOW_ON}one sender's mail goes to Other"
    assert "That sender is set to always go to Focused now" in lines
    assert "That folder is inside Deleted Items" in lines


async def test_a_far_reaching_plan_past_its_cap_is_refused_never_cut(box, plan_store, monkeypatch):
    monkeypatch.setattr(tidy, "FAR_REACHING_MAX_LINES", 4)
    box.messages = [message(i) for i in range(3)]
    with pytest.raises(ValueError, match="4 lines"):
        await make_plan(box, plan_store)
    assert len(plan_store) == 0


# ── Fix round 2: the review of 1020309 ────────────────────────────────────


async def test_s_new_1_an_override_whose_write_outcome_is_unknown_is_found(box, plan_store):
    """An override's unknown outcome is read again in the run that hit it, as a rule's
    is: a run whose messages all finished replays, so a later call never would."""
    env = await make_plan(box, plan_store, from_now_on="other")
    box.override_write = (503, {"error": {"code": "ServiceUnavailable", "message": "busy"}})
    box.override_write_made = True  # Graph set it, then failed to say so
    result = await run(box, plan_store, env)
    assert result["items"][-1]["status"] == "done"
    assert result["items"][-1]["code"] == "found_after_unknown_outcome"
    posts = [s for s in writes(box) if s.path == OVERRIDES_PATH]
    assert len(posts) == 1, "never sent again"
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert (ops[-1]["op"], ops[-1]["kind"], ops[-1]["id"]) == ("created", "override", "ov-1")
    assert plan_store.state_of(env["plan_id"]) == "finished"


async def test_s_new_1_an_override_not_found_stays_unknown(box, plan_store):
    env = await make_plan(box, plan_store, from_now_on="other")
    box.override_write = (503, {"error": {"code": "ServiceUnavailable", "message": "busy"}})
    result = await run(box, plan_store, env)
    item = result["items"][-1]
    assert item["status"] == "unknown_outcome" and "not sent again" in item["message"]
    assert len([s for s in writes(box) if s.path == OVERRIDES_PATH]) == 1


# ── Merging 1.36.2: #317's rules on the far-reaching path (its review's N3) ──
#
# A rule or override plan is carried out from 7b step 2, so it holds to everything 1.36.2
# holds a plan that can be carried out to: every line at most 62 columns as the prompt
# draws it (a quote or a backslash counts 2), at most 8 lines, the summary compared
# exactly as stored, a `skip` on one row, and the arguments exactly as typed
# (`test_intent_exact_arguments.py`). The worst cases: the most senders a rule names, the
# longest address and domain its lines show whole, the longest folder paths and category,
# quotes and backslashes. A sender too long or too many is refused before any request,
# saying what to leave out; nothing is cut.

from datetime import datetime, timezone  # noqa: E402
from unicodedata import normalize  # noqa: E402

N3_NOW = datetime(2026, 12, 3, 17, 0, tzinfo=timezone.utc)
# Ten addresses of 7 characters: the most a rule names, filling both sender lines.
TEN = [f"a{n}@x.io" for n in range(10)]
LONGEST_ADDRESS = "q" * 36 + "@example.com"  # 48: "Rule senders: " + it is 62
SECOND_LONGEST = "r" * 31 + "@example.com"  # 43: "More rule senders: " + it is 62
FIVE_DOMAINS = ["d1.example.com", "d2.example.com", "d3.example.com", "d4.example.com", "e.io"]
LONGEST_DOMAIN = "d" * 29 + ".example.com"  # 41: "Senders containing: @" + it is 62
LONGEST_OVERRIDE = "o" * 37 + "@example.com"  # 49: "That sender: " + it is 62
# The widest folder a plan that keeps acting shows whole: 39 columns on "Move 100
# messages to «…»" and "The rule moves it to «…»", a quote or backslash counting 2
# (review of a6a57fc, finding 2: never cut); 36 on "Archive 100 messages to «…»".
_MOVE_BASE = 'Projects/"Q4" \\ Vendors/'
QUOTED_PATH = _MOVE_BASE + "x" * (39 - display_width(_MOVE_BASE))
_ARCHIVE_BASE = 'Archive/"2026" \\ '
QUOTED_ARCHIVE = _ARCHIVE_BASE + "y" * (36 - display_width(_ARCHIVE_BASE))
_BIN_BASE = 'Deleted Items/"Old" \\ news/""'
# The widest source folder "Which: the oldest 100 of 1,284,000+ in «…»" shows whole: 21
# columns (round 4 follow-up: a plan that keeps acting never shows its folder cut).
_SOURCE_BASE = 'Inbox/"News" \\ '
QUOTED_SOURCE = {
    "folder_id": "AAMkN3Source",
    "folder_path": _SOURCE_BASE + "s" * (21 - display_width(_SOURCE_BASE)),
}
QUOTED_CATEGORY = '"' * 17 + "C"  # 35 columns as drawn, the most a category has
SENDER_SETS = {
    "ten-addresses": TEN,
    "longest-address": [LONGEST_ADDRESS],
    "two-longest-addresses": [LONGEST_ADDRESS, SECOND_LONGEST],
    "five-domains": FIVE_DOMAINS,
    "longest-domain": [LONGEST_DOMAIN],
}


def _drawn(line: str) -> int:
    """Columns ``line`` takes as the prompt draws it: its JSON string's body, each
    character of an escape drawn as one column."""
    body = json.dumps(line, ensure_ascii=False)[1:-1]
    return display_width(body.translate({ord('"'): "x", ord("\\"): "x"}))


def _target(action: str) -> dict | None:
    if action == "move":
        return {
            "folder_id": "AAMkN3Target",
            "folder_path": QUOTED_PATH,
            "well_known": None,
            "within": None,
        }
    if action == "archive":
        return {
            "folder_id": "AAMkArchive",
            "folder_path": QUOTED_ARCHIVE,
            "well_known": "archive",
            "within": None,
        }
    if action == "delete":
        return {
            "folder_id": "AAMkDeleted",
            "folder_path": "Deleted Items",
            "well_known": "deleteditems",
            "within": None,
        }
    if action == "categorize":
        return {"category": QUOTED_CATEGORY}
    return None


def _n3_plan(action: str, senders: list[str], *, covered=100, read_receipts=0, **kwargs) -> dict:
    """A plan as tidy builds it from what it read: the oldest ``covered`` of a folder of
    more than a million, every one from the senders named."""
    addresses = [s for s in senders if "@" in s]
    domains = [s for s in senders if "@" not in s]
    froms = addresses or [f"x{n}@{d}" for n, d in enumerate(domains)]
    rows = [
        {
            "id": f"AAMkN3Message{i:03d}",
            "from": {"emailAddress": {"address": froms[i % len(froms)]}},
            "receivedDateTime": (N3_NOW - timedelta(days=200 - i)).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "subject": f"Invented {i}",
        }
        for i in range(covered)
    ]
    return tidy.build_plan(
        plan_id=plans.new_plan_id(),
        account=ACCOUNT,
        zone=ZONE,
        made=N3_NOW,
        action=action,
        selection={
            "from": addresses,
            "from_domain": domains,
            "older_than": None,
            "newer_than": None,
            "unread": None,
        },
        source=QUOTED_SOURCE,
        target=_target(action),
        rows=rows,
        total=1_284_000,
        exact=False,
        read_receipts=read_receipts,
        **kwargs,
    )


def _held_to_the_prompt(lines: list[str]) -> None:
    assert 1 <= len(lines) <= plans.SAYS_MAX_LINES == tidy.FAR_REACHING_MAX_LINES, lines
    assert lines[0].startswith(
        ("From now on, without asking: ", "From now on, without asking, ")
    ), lines
    for line in lines:
        assert display_width(line) <= PROMPT_WIDTH, (line, display_width(line))
        assert _drawn(line) <= PROMPT_WIDTH, (line, _drawn(line))


@pytest.mark.parametrize("senders", list(SENDER_SETS.values()), ids=list(SENDER_SETS))
@pytest.mark.parametrize("action", ["archive", "move", "categorize", "mark_read", "delete"])
def test_n3_every_line_of_a_rule_plan_at_its_widest_holds_to_62_as_drawn(action, senders):
    """Line 1 at the most senders ("mark mail from 10 senders as read" is 62), the
    rule's own target line with a path or category of quotes and backslashes, both
    sender lines full, and the run's lines beside them. Mark-read and delete rules are
    planned in full though blocked, with the most read-receipt lines they can have."""
    blocked = action in ("mark_read", "delete")
    plan = _n3_plan(
        action,
        senders,
        covered=1 if blocked else 100,
        read_receipts=99 if blocked else 0,
        from_now_on="rule",
    )
    _held_to_the_prompt(plan["says"])
    who = "domain" if "@" not in senders[0] else "sender"
    n = len(senders)
    assert f"from {n} {who}" + ("s" if n > 1 else "") in plan["says"][0]


def test_n3_line_one_is_62_at_its_widest_and_never_cut():
    plan = _n3_plan("mark_read", TEN, covered=1, read_receipts=99, from_now_on="rule")
    assert plan["says"][0] == f"{FROM_NOW_ON}mark mail from 10 senders as read"
    assert display_width(plan["says"][0]) == PROMPT_WIDTH
    plan = _n3_plan("move", [LONGEST_ADDRESS, SECOND_LONGEST], from_now_on="rule")
    assert plan["says"][2:4] == [
        f"Rule senders: {LONGEST_ADDRESS}",
        f"More rule senders: {SECOND_LONGEST}",
    ]
    assert [display_width(line) for line in plan["says"][2:4]] == [62, 62]
    plan = _n3_plan("categorize", [LONGEST_DOMAIN], from_now_on="rule")
    assert plan["says"][1] == f"The rule's category: «{QUOTED_CATEGORY}»"
    assert plan["says"][2] == f"Senders containing: @{LONGEST_DOMAIN}"


def test_n3_an_override_plan_at_its_widest_holds_to_62_as_drawn():
    """The longest address its line shows whole, a sender pinned to Focused, a move into
    a folder of quotes inside Deleted Items, and the most read-receipt lines: 8 lines."""
    target = {
        "folder_id": "AAMkN3Bin",
        # 42 columns, the most "Move 1 message to «…»" shows whole (finding 2).
        "folder_path": _BIN_BASE + "z" * (42 - display_width(_BIN_BASE)),
        "well_known": None,
        "within": "deleteditems",
    }
    plan = tidy.build_plan(
        plan_id=plans.new_plan_id(),
        account=ACCOUNT,
        zone=ZONE,
        made=N3_NOW,
        action="move",
        selection={
            "from": [LONGEST_OVERRIDE],
            "from_domain": [],
            "older_than": None,
            "newer_than": None,
            "unread": None,
        },
        source=QUOTED_SOURCE,
        target=target,
        rows=[
            {
                "id": "AAMkN3Message000",
                "from": {"emailAddress": {"address": LONGEST_OVERRIDE}},
                "receivedDateTime": "2026-06-01T17:00:00Z",
                "subject": "Invented",
            }
        ],
        total=1_284_000,
        exact=False,
        read_receipts=99,
        from_now_on="other",
        override_was="focused",
    )
    lines = plan["says"]
    assert len(lines) == 8
    assert lines[1] == f"That sender: {LONGEST_OVERRIDE}" and display_width(lines[1]) == 62
    _held_to_the_prompt(lines)


@pytest.mark.parametrize(
    ("senders", "words"),
    [
        (["q" * 37 + "@example.com"], "1 of the rule's senders is longer"),
        (["q" * 37 + "@example.com", "s" * 40 + "@example.com"], "2 of the rule's senders are"),
        (["d" * 30 + ".example.com"], "a domain of at most 41"),
        ([f"a{n}@xy.io" for n in range(10)], "Name fewer senders, or shorter ones"),
        ([LONGEST_ADDRESS, "s" * 32 + "@example.com"], "Name fewer senders, or shorter ones"),
    ],
    ids=["address-49", "two-too-long", "domain-42", "ten-of-8", "second-too-long-for-line-2"],
)
def test_n3_a_rule_whose_senders_cant_show_whole_is_refused_saying_what_to_leave_out(
    senders, words
):
    with pytest.raises(ValueError) as refused:
        _n3_plan("move", senders, from_now_on="rule")
    assert words in str(refused.value)
    assert "nothing was planned" in str(refused.value)
    assert "at most 48 characters" in tidy.RULE_SENDER_TOO_LONG.format(
        n=1, be="is", them="it", addresses=48, domains=41
    )


def test_n3_an_override_whose_sender_cant_show_whole_is_refused_saying_what_to_leave_out():
    with pytest.raises(ValueError) as refused:
        tidy.check_lasting_senders({"from": ["o" + LONGEST_OVERRIDE], "from_domain": []}, "other")
    assert str(refused.value) == tidy.OVERRIDE_SENDER_TOO_LONG.format(most=49)
    assert "Leave from_now_on out" in str(refused.value)


@pytest.mark.parametrize(
    ("from_now_on", "sender"),
    [
        ("rule", ["q" * 37 + "@example.com"]),
        ("rule", ["d" * 30 + ".example.com"]),
        ("rule", [f"a{n}@xy.io" for n in range(10)]),
        ("other", ["o" + LONGEST_OVERRIDE]),
    ],
    ids=["rule-address", "rule-domain", "rule-too-many", "override-address"],
)
async def test_n3_senders_that_cant_show_whole_are_refused_before_any_request(
    box, plan_store, from_now_on, sender
):
    """What a far-reaching plan's own lines name depends only on the agent's `sender`,
    so it is checked with the other arguments: no request, nothing stored."""
    box.messages = [message(0, sender=sender[0] if "@" in sender[0] else f"x@{sender[0]}")]
    with pytest.raises(ValueError, match="nothing was planned"):
        await make_plan(box, plan_store, from_now_on=from_now_on, sender=sender)
    assert requests(box) == 0
    assert len(plan_store) == 0


async def test_n3_a_widest_rule_plan_is_carried_out_and_its_summary_compared_exactly(
    box, plan_store
):
    """End to end: a rule with the longest address its line shows, a category with an
    accent, carried out by the far-reaching tool. A line sent in another normal form is
    drawn wider than the stored line, so it is refused before any request (1.36.2's
    exact comparison); the stored lines as they are pass."""
    box.messages = [message(i, sender=LONGEST_ADDRESS) for i in range(3)]
    category = "Café receipts " + '"2026"'
    env = await make_plan(
        box, plan_store, action="categorize", to=category, sender=[LONGEST_ADDRESS]
    )
    lines = env["plan"]["says"]
    _held_to_the_prompt(lines)
    assert f"Rule senders: {LONGEST_ADDRESS}" in lines
    nfd = [normalize("NFD", line) for line in lines]
    assert nfd != lines
    await _refused(box, plan_store, env, "plan_summary_mismatch", summary=nfd)
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"
    result = await run(box, plan_store, env)
    assert result["outcome"] == "carried_out"
    (post,) = rule_posts(box)
    assert post.body["conditions"] == {
        "fromAddresses": [{"emailAddress": {"address": LONGEST_ADDRESS}}]
    }


async def test_n3_a_skip_too_long_for_one_row_is_refused_before_any_request(box, plan_store):
    """1.36.2's one-row `skip` (review of #317, S1) on the far-reaching tool: the plan
    stays, nothing is requested, and a skip that fits one row runs."""
    box.messages = [message(i) for i in range(45)]
    env = await make_plan(box, plan_store)
    with pytest.raises(ValueError, match="one row"):
        await run(box, plan_store, env, skip=list(range(10, 28)))
    assert requests(box) == 0
    assert plan_store.state_of(env["plan_id"]) == "issued"
    result = await run(box, plan_store, env, skip=list(range(10, 26)))
    assert sum(i["status"] == "skipped_by_request" for i in result["items"]) == 16
    # Skipped by request is not left unattempted: the rule is still written, last.
    assert result["items"][-1]["status"] == "done" and len(rule_posts(box)) == 1


# ── Review of a6a57fc (round 4), finding 1: every row held to the selection ──
#
# A plan with `from_now_on` shows no count of this run's senders: its rule's or
# override's own lines name them. That holds only if every message it acts on is from
# them, so tidy never takes Graph's `$filter` on trust: each listed row is held to the
# selection locally (sender, received window, read state, flag), when planning and
# again in the carry-out's membership listing. A row outside it is never acted on, and
# the answer says how many were left out; a row that can't be checked is left out too.

from tests.intent_fakes import addr  # noqa: E402

BANK = "ceo@bank.example"


def _slip(box, *messages):
    box.messages += list(messages)
    box.slipped |= {m["id"] for m in messages}


@pytest.mark.parametrize("from_now_on", ["rule", "other", None])
async def test_r4_a_row_graph_slips_past_the_filter_is_left_out_and_counted(
    box, plan_store, from_now_on
):
    """Every tidy plan, far-reaching or not: Graph answers the sender filter with two rows
    from someone else. They are not in the plan, the answer counts them, and the count
    Graph gave for that listing is no longer taken as exact."""
    box.messages = [message(i) for i in range(3)]
    _slip(box, message(3, sender=BANK), message(4, sender=BANK))
    env = await make_plan(box, plan_store, from_now_on=from_now_on)
    planned = json.loads(plan_store._entries[env["plan_id"]].blob)
    assert planned["ids"] == ["AAMkMsg000", "AAMkMsg001", "AAMkMsg002"]
    assert [s["address"] for s in planned["by_sender"]] == [SENDER]
    assert planned["count"]["exact"] is False and planned["count"]["covered"] == 3
    assert env["understood"]["outside_selection_left_out"] == 2
    assert "left out" in env["understood"]["outside_selection"]
    assert all(BANK not in line for line in env["plan"]["says"])


async def test_r4_the_carried_out_plan_never_touches_a_slipped_row(box, plan_store):
    box.messages = [message(i) for i in range(3)]
    _slip(box, message(3, sender=BANK))
    env = await make_plan(box, plan_store)
    result = await run(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done"] * 4
    moved = [s.path for s in writes(box) if s.path.endswith("/move")]
    assert len(moved) == 3 and not [p for p in moved if "AAMkMsg003" in p]


@pytest.mark.parametrize(
    ("slipped", "kwargs"),
    [
        (lambda: message(3, read=True), {"unread": True}),
        (lambda: message(3, days_ago=-2), {}),
        (lambda: {**message(3), "from": None}, {}),
        (lambda: {**message(3), "receivedDateTime": "not a time"}, {}),
    ],
    ids=["read-under-unread", "received-after-the-plan", "no-sender", "no-readable-time"],
)
async def test_r4_a_row_outside_the_window_or_uncheckable_is_left_out(
    box, plan_store, slipped, kwargs
):
    box.messages = [message(i) for i in range(3)]
    _slip(box, slipped())
    env = await make_plan(box, plan_store, **kwargs)
    assert env["understood"]["outside_selection_left_out"] == 1
    result = await run(box, plan_store, env)
    assert len([s for s in writes(box) if s.path.endswith("/move")]) == 3
    assert result["outcome"] == "carried_out"


async def test_r4_a_domain_scan_counts_only_a_slip_not_another_domains_mail(box, plan_store):
    """A domain plan scans and matches senders itself, so mail from other senders is
    not a slip; a row at the domain that the date or read clause should have kept out
    is."""
    box.messages = [message(i, sender=f"p{i}@example.org") for i in range(3)]
    box.messages += [message(3, sender="x@other.example")]
    _slip(box, message(4, sender="q@example.org", read=True))
    env = await make_plan(
        box, plan_store, action="categorize", to="News", sender=["example.org"], unread=True
    )
    assert env["understood"]["outside_selection_left_out"] == 1
    assert len(env["plan"]["says"]) <= 8


async def test_r4_carry_out_never_acts_on_a_planned_row_now_outside_the_selection(box, plan_store):
    """The membership listing is held to the selection too: a planned message Graph now
    lists with another sender is `gone`, `outside_selection`, never written; the rule,
    which the summary names by its senders, is still written last."""
    env = await make_plan(box, plan_store)
    box.messages[1]["from"] = addr(BANK)
    box.slipped.add("AAMkMsg001")
    result = await run(box, plan_store, env)
    statuses = [(i["status"], i["code"]) for i in result["items"]]
    assert statuses[1] == ("gone", "outside_selection")
    assert result["items"][1]["message"]
    assert not [s for s in writes(box) if "AAMkMsg001" in s.path]
    assert statuses[0][0] == statuses[2][0] == "done"
    assert statuses[3][0] == "done" and len(rule_posts(box)) == 1


async def test_r4_carry_out_leaves_a_row_it_cant_check_unattempted(box, plan_store):
    """Stricter when it can't tell: a membership row with no sender is not attempted,
    and the rule waits for it."""
    env = await make_plan(box, plan_store)
    box.messages[1]["from"] = None
    box.slipped.add("AAMkMsg001")
    result = await run(box, plan_store, env)
    assert (result["items"][1]["status"], result["items"][1]["code"]) == (
        "not_attempted",
        "selection_unconfirmed",
    )
    assert not [s for s in writes(box) if "AAMkMsg001" in s.path]
    assert result["items"][3]["status"] == "not_attempted"
    assert rule_posts(box) == []


@pytest.mark.parametrize("from_now_on", ["rule", None])
def test_r4_tidy_check_refuses_a_sender_count_outside_the_selection(from_now_on):
    """Store integrity: a plan whose counted senders aren't all ones its selection names
    is refused, sorted and summed correctly or not."""
    plan = _n3_plan("move", ["a0@x.io"], covered=3, from_now_on=from_now_on)
    tidy.check(plan)
    tampered = {
        **plan,
        "by_sender": [{"address": "a0@x.io", "count": 2}, {"address": BANK, "count": 1}],
    }
    with pytest.raises(ValueError, match="by_sender names a sender the selection doesn't"):
        tidy.check(tampered)


# ── Review of a6a57fc (round 4), finding 2: a standing rule's folder, whole ──
#
# "The rule moves it to «Clients/…/Reviews»" can stand for two folders. A plan that keeps
# acting shows the folder it files into whole on every line that names it, or is
# refused, saying to pick a folder with a shorter path or leave from_now_on out; never
# cut. A one-time tidy keeps #312's cut (the plan holds the whole path).

ACME = "Clients/Acme Holdings International/Projects 2026/Invoices and statements/Reviews"
ZETA = "Clients/Zeta Partners Worldwide Ltd/Projects 2026/Invoices and statements/Reviews"


def _move_target(path: str, within: str | None = None) -> dict:
    return {
        "folder_id": "AAMkF" + str(abs(hash(path)))[:8],
        "folder_path": path,
        "well_known": None,
        "within": within,
    }


def _plan_into(
    path: str, from_now_on: str | None, within: str | None = None, *, source: str = "Inbox"
) -> dict:
    sender = LONGEST_OVERRIDE if from_now_on == "other" else "a0@x.io"
    rows = [
        {
            "id": f"AAMkR4Message{i:03d}",
            "from": {"emailAddress": {"address": sender}},
            "receivedDateTime": (N3_NOW - timedelta(days=100 - i)).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "subject": f"Invented {i}",
        }
        for i in range(100)
    ]
    return tidy.build_plan(
        plan_id=plans.new_plan_id(),
        account=ACCOUNT,
        zone=ZONE,
        made=N3_NOW,
        action="move",
        selection={
            "from": [sender],
            "from_domain": [],
            "older_than": None,
            "newer_than": None,
            "unread": None,
        },
        source={"folder_id": "AAMkR4Source", "folder_path": source},
        target=_move_target(path, within),
        rows=rows,
        total=100,
        exact=True,
        from_now_on=from_now_on,
    )


def test_r4_two_folders_that_differ_in_the_middle_read_the_same_cut():
    """#312's cut, kept for a one-time tidy: both read «Clients/…/Reviews»."""
    acme, zeta = _plan_into(ACME, None)["says"], _plan_into(ZETA, None)["says"]
    assert acme[0] == zeta[0] == "Move 100 messages to «Clients/…/Reviews»"


@pytest.mark.parametrize("path", [ACME, ZETA], ids=["acme", "zeta"])
@pytest.mark.parametrize("from_now_on", ["rule", "other"])
def test_r4_a_plan_that_keeps_acting_never_shows_its_folder_cut(path, from_now_on):
    with pytest.raises(ValueError) as refused:
        _plan_into(path, from_now_on)
    text = str(refused.value)
    assert "can't be shown whole" in text and "nothing was planned" in text
    assert "shorter path" in text and "from_now_on" in text


def test_r4_the_longest_folder_a_rule_shows_whole_and_one_column_more():
    room = PROMPT_WIDTH - display_width("The rule moves it to ") - 2
    assert room == PROMPT_WIDTH - display_width("Move 100 messages to ") - 2 == 39
    base = 'Projects/"Q4" \\ Vendors/'
    path = base + "x" * (room - display_width(base))
    says = _plan_into(path, "rule")["says"]
    assert says[1] == f"The rule moves it to «{path}»"
    assert f"Move 100 messages to «{path}»" in says
    assert display_width(says[1]) == PROMPT_WIDTH
    with pytest.raises(ValueError, match="can't be shown whole"):
        _plan_into(path + "x", "rule")


def test_r4_a_rules_category_is_always_whole():
    """A category is refused before any request unless the action line shows it whole
    (`check_category`), and the rule's line has more room than that."""
    rule_room = PROMPT_WIDTH - display_width("The rule's category: ") - 2
    assert tidy.category_room() <= rule_room
    plan = _n3_plan("categorize", ["a0@x.io"], from_now_on="rule")
    assert plan["says"][1] == f"The rule's category: «{QUOTED_CATEGORY}»"


async def test_r4_a_rule_into_a_folder_it_cant_show_whole_stores_and_writes_nothing(
    box, plan_store
):
    name = "Invoices and statements reviewed in 2026"
    box.folders["long"] = {"id": "long", "displayName": name, "parentFolderId": INBOX}
    box.messages = [message(i) for i in range(3)]
    with pytest.raises(ValueError, match="can't be shown whole"):
        await make_plan(box, plan_store, action="move", to=f"Inbox/{name}")
    assert len(plan_store) == 0 and writes(box) == []


# ── Round 4, follow-up: the folder a plan that keeps acting tidies, whole too ──
#
# "Which: the oldest 100 of 1,284 in «Inbox/…/Reviews»" can stand for two folders as the
# target's line could. A plan with `from_now_on` shows its source folder whole, in
# whatever room the line leaves at 62 columns, or is refused before anything is stored,
# as for the target. A one-time tidy keeps the cut.

ACME_SOURCE = "Inbox/Clients Acme Holdings International/Reviews"
ZETA_SOURCE = "Inbox/Clients Zeta Partners Worldwide Ltd/Reviews"


def _plan_from(path: str, from_now_on: str | None, *, total: int = 1_284) -> dict:
    sender = "a0@x.io"
    rows = [
        {
            "id": f"AAMkR5Message{i:03d}",
            "from": {"emailAddress": {"address": sender}},
            "receivedDateTime": (N3_NOW - timedelta(days=100 - i)).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "subject": f"Invented {i}",
        }
        for i in range(100)
    ]
    return tidy.build_plan(
        plan_id=plans.new_plan_id(),
        account=ACCOUNT,
        zone=ZONE,
        made=N3_NOW,
        action="move",
        selection={
            "from": [sender],
            "from_domain": [],
            "older_than": None,
            "newer_than": None,
            "unread": None,
        },
        source={"folder_id": "AAMkR5Source", "folder_path": path},
        target=_move_target("Inbox/Receipts"),
        rows=rows,
        total=total,
        exact=True,
        from_now_on=from_now_on,
    )


def test_r5_two_source_folders_that_differ_in_the_middle_read_the_same_cut():
    """The one-time tidy keeps the cut: both read the same."""
    acme = [line for line in _plan_from(ACME_SOURCE, None)["says"] if line.startswith("Which")]
    zeta = [line for line in _plan_from(ZETA_SOURCE, None)["says"] if line.startswith("Which")]
    assert acme == zeta and "…" in acme[0]


@pytest.mark.parametrize("path", [ACME_SOURCE, ZETA_SOURCE], ids=["acme", "zeta"])
@pytest.mark.parametrize("from_now_on", ["rule", "other"])
def test_r5_a_plan_that_keeps_acting_never_shows_its_source_cut(path, from_now_on):
    with pytest.raises(ValueError) as refused:
        if from_now_on == "other":
            _plan_into("Inbox/Receipts", "other", source=path)
        else:
            _plan_from(path, "rule")
    text = str(refused.value)
    assert "this plan tidies" in text and "can't be shown whole" in text
    assert "nothing was planned" in text and "shorter path" in text and "from_now_on" in text


def test_r5_the_longest_source_the_which_line_shows_whole_and_one_column_more():
    """At 100 of 1,284 the line leaves 26 columns for the folder: one of 26, quotes
    counting 2, shows whole at 62; one of 27 is refused."""
    before = "Which: the oldest 100 of 1,284 in "
    room = PROMPT_WIDTH - display_width(before) - 2
    assert room == 26
    base = 'Inbox/"V" \\ '
    path = base + "p" * (room - display_width(base))
    says = _plan_from(path, "rule")["says"]
    assert f"{before}«{path}»" in says
    assert display_width(f"{before}«{path}»") == PROMPT_WIDTH
    with pytest.raises(ValueError, match="this plan tidies"):
        _plan_from(path + "p", "rule")


async def test_r5_a_rule_from_a_folder_it_cant_show_whole_stores_and_writes_nothing(
    box, plan_store
):
    # "Which: all 3 in «…»" leaves 44 columns; this path is 54.
    name = "Clients Acme Holdings International Reviews 2026"
    box.folders["deep"] = {"id": "deep", "displayName": name, "parentFolderId": INBOX}
    box.messages = [message(i, folder="deep") for i in range(3)]
    with pytest.raises(ValueError, match="this plan tidies"):
        await make_plan(box, plan_store, folder=f"Inbox/{name}")
    assert len(plan_store) == 0 and writes(box) == []
    # Without from_now_on the same folder is tidied, its line cut as before.
    env = await make_plan(box, plan_store, folder=f"Inbox/{name}", from_now_on=None)
    assert env["outcome"] == "planned"


# ── Review of 07e17c3 (round 5) ────────────────────────────────────────────

from outlook_mcp.intents import inbox_rules as rules_module  # noqa: E402
from outlook_mcp.intents import people  # noqa: E402

KELVIN = "\u212a"  # KELVIN SIGN: lowercases to an ASCII "k"


# Finding 1: on a plan that keeps acting, a folder name the summary can't show as it is
# (invisible or control characters taken out, spaces run together, no name at all)
# refuses the plan: two such folders would read the same, whole.

HIDDEN_NAMES = {
    "zero-width-space": "Receipts\u200b",
    "doubled-space": "Tax  2026",
    "soft-hyphen": "Ba\u00adnk",
    "trailing-space": "Receipts ",
    "no-name": "",
}


@pytest.mark.parametrize("name", list(HIDDEN_NAMES.values()), ids=list(HIDDEN_NAMES))
@pytest.mark.parametrize("from_now_on", ["rule", "other"])
async def test_r6_a_target_name_the_summary_cant_show_as_it_is_refuses(
    box, plan_store, name, from_now_on
):
    box.folders["AAMkHidden="] = {"id": "AAMkHidden=", "displayName": name, "parentFolderId": INBOX}
    box.messages = [message(i) for i in range(3)]
    with pytest.raises(ValueError) as refused:
        await make_plan(box, plan_store, action="move", to="AAMkHidden=", from_now_on=from_now_on)
    text = str(refused.value)
    assert "can't show as it is" in text and "Rename the folder" in text
    assert "from_now_on" in text
    assert len(plan_store) == 0 and writes(box) == []


async def test_r6_a_source_or_parent_name_the_summary_cant_show_refuses(box, plan_store):
    """Every segment of the path: here the folder tidied sits in a parent whose name has
    a zero-width space."""
    box.folders["AAMkOddParent="] = {
        "id": "AAMkOddParent=",
        "displayName": "Clients\u200b",
        "parentFolderId": INBOX,
    }
    box.folders["AAMkChild="] = {
        "id": "AAMkChild=",
        "displayName": "Acme",
        "parentFolderId": "AAMkOddParent=",
    }
    box.messages = [message(i, folder="AAMkChild=") for i in range(3)]
    with pytest.raises(ValueError, match="this plan tidies has a name the summary can't show"):
        await make_plan(box, plan_store, folder="AAMkChild=")
    assert len(plan_store) == 0 and writes(box) == []


@pytest.mark.parametrize("name", list(HIDDEN_NAMES.values()), ids=list(HIDDEN_NAMES))
async def test_r6_a_one_time_tidy_into_such_a_folder_is_unchanged(box, plan_store, name):
    box.folders["AAMkHidden="] = {"id": "AAMkHidden=", "displayName": name, "parentFolderId": INBOX}
    box.messages = [message(i) for i in range(3)]
    env = await make_plan(box, plan_store, action="move", to="AAMkHidden=", from_now_on=None)
    assert env["outcome"] == "planned"


async def test_r6_a_plain_name_with_a_slash_is_shown_as_it_is(box, plan_store):
    """A "/" in a name is written "//" in a path: notation, not a change."""
    box.folders["AAMkSlash="] = {"id": "AAMkSlash=", "displayName": "A/B", "parentFolderId": INBOX}
    box.messages = [message(i) for i in range(3)]
    env = await make_plan(box, plan_store, action="move", to="AAMkSlash=")
    assert "The rule moves it to «Inbox/A//B»" in env["plan"]["says"]


# Nit 3, as asked: senders are matched on ASCII only, and a domain is what follows the
# address's one "@", exactly.


@pytest.mark.parametrize(
    ("address", "selection", "matched"),
    [
        ("kate@x.io", {"from": ["kate@x.io"], "from_domain": []}, True),
        ("Kate@X.IO", {"from": ["kate@x.io"], "from_domain": []}, True),
        (f"{KELVIN}ate@x.io", {"from": ["kate@x.io"], "from_domain": []}, False),
        (f"a@{KELVIN}.io", {"from": [], "from_domain": ["k.io"]}, False),
        ("b@evil.com@x.io", {"from": [], "from_domain": ["evil.com"]}, False),
        ("b@evil.com@x.io", {"from": [], "from_domain": ["x.io"]}, False),
        ("a@sub.x.io", {"from": [], "from_domain": ["x.io"]}, False),
        ("a@x.io.evil.com", {"from": [], "from_domain": ["x.io"]}, False),
        ("A@X.io", {"from": [], "from_domain": ["x.io"]}, True),
    ],
)
def test_r6_sender_matching_is_ascii_and_exact(address, selection, matched):
    row = {"from": {"emailAddress": {"address": address}}}
    assert tidy.matches_sender(row, selection) is matched


def test_r6_a_non_ascii_or_malformed_sender_cant_be_checked():
    selection = {
        "from": ["kate@x.io"],
        "from_domain": [],
        "older_than": None,
        "newer_than": None,
        "unread": None,
    }
    for address in (f"{KELVIN}ate@x.io", "kate@x.io@y.io", "kate"):
        row = {
            "from": {"emailAddress": {"address": address}},
            "receivedDateTime": "2026-06-01T17:00:00Z",
            "parentFolderId": INBOX,
        }
        assert tidy.in_selection(row, selection, "move", "2026-12-03T17:00:00Z", INBOX) is None
    assert people.plain_address(f"{KELVIN}ate@x.io") is None
    assert people.plain_address(" Kate@X.io ") == "kate@x.io"


async def test_r6_a_kelvin_sign_row_graph_slips_in_is_left_out(box, plan_store):
    box.messages = [message(i, sender="kate@x.io") for i in range(3)]
    _slip(box, message(3, sender=f"{KELVIN}ate@x.io"))
    env = await make_plan(box, plan_store, sender=["kate@x.io"])
    assert env["understood"]["outside_selection_left_out"] == 1
    stored = json.loads(plan_store._entries[env["plan_id"]].blob)
    assert "AAMkMsg003" not in stored["ids"]


def test_r6_by_sender_never_counts_a_folded_address():
    rows = [
        {"from": {"emailAddress": {"address": "kate@x.io"}}},
        {"from": {"emailAddress": {"address": f"{KELVIN}ate@x.io"}}},
    ]
    assert tidy.by_sender(rows) == [{"address": "kate@x.io", "count": 1}]


def test_r6_graphs_rule_and_override_rows_are_read_on_ascii_only():
    """The same rule for what Graph holds: a rule naming the Kelvin form, or an
    override for it, is never read as the plain sender's."""
    rule = {"emailAddress": {"address": f"{KELVIN}ate@x.io"}}
    assert rules_module._addresses([rule]) is None
    assert rules_module._addresses([{"emailAddress": {"address": "Kate@x.io"}}]) == ["kate@x.io"]
    assert rules_module._domains([f"@{KELVIN}.io"]) is None


async def test_r6_an_override_for_a_folded_address_is_not_the_senders(box, plan_store):
    box.overrides = [
        {
            "id": "ov-k",
            "senderEmailAddress": {"address": f"{KELVIN}ate@x.io"},
            "classifyAs": "focused",
        }
    ]
    box.messages = [message(i, sender="kate@x.io") for i in range(3)]
    env = await make_plan(box, plan_store, sender=["kate@x.io"], from_now_on="other")
    assert "That sender is set to always go to Focused now" not in env["plan"]["says"]


# Nit 4, as asked: a row's folder is held too. Each row's parentFolderId must be the
# folder tidied, when planning and in the carry-out's membership listing.


async def test_r6_a_row_listed_from_another_folder_is_left_out_and_counted(box, plan_store):
    box.messages = [message(i) for i in range(3)]
    stray = message(3, folder=ARCHIVE)
    box.messages.append(stray)
    box.slipped_anywhere.add(stray["id"])
    env = await make_plan(box, plan_store)
    assert env["understood"]["outside_selection_left_out"] == 1
    stored = json.loads(plan_store._entries[env["plan_id"]].blob)
    assert stored["ids"] == ["AAMkMsg000", "AAMkMsg001", "AAMkMsg002"]


async def test_r6_carry_out_never_moves_a_row_listed_from_another_folder(box, plan_store):
    env = await make_plan(box, plan_store)
    box.messages[1]["parentFolderId"] = ARCHIVE
    box.slipped_anywhere.add("AAMkMsg001")
    result = await run(box, plan_store, env)
    assert (result["items"][1]["status"], result["items"][1]["code"]) == (
        "gone",
        "outside_selection",
    )
    assert not [s for s in writes(box) if "AAMkMsg001" in s.path]


def test_r6_a_row_without_its_folder_cant_be_checked():
    selection = {
        "from": [],
        "from_domain": [],
        "older_than": None,
        "newer_than": None,
        "unread": None,
    }
    row = {"receivedDateTime": "2026-06-01T17:00:00Z"}
    assert tidy.in_selection(row, selection, "move", "2026-12-03T17:00:00Z", INBOX) is None
    row["parentFolderId"] = ARCHIVE
    assert tidy.in_selection(row, selection, "move", "2026-12-03T17:00:00Z", INBOX) is False
    row["parentFolderId"] = INBOX
    assert tidy.in_selection(row, selection, "move", "2026-12-03T17:00:00Z", INBOX) is True


# ── Review of eccb77c (round 6) ────────────────────────────────────────────

# Finding 1: the `sender` argument is read as Graph's data is, ASCII and one "@" checked
# before lowercasing, so a Kelvin-sign sender never plans for the plain address.


@pytest.mark.parametrize(
    "entry",
    [f"{KELVIN}ate@x.io", f"a@{KELVIN}.io", f"{KELVIN}.io", "kate@x.io@y.io", "käte@x.io"],
    ids=["kelvin-local", "kelvin-domain-in-address", "kelvin-domain", "two-at", "non-ascii"],
)
@pytest.mark.parametrize("from_now_on", ["rule", "other", None])
async def test_r7_a_sender_argument_that_isnt_plain_ascii_is_refused_before_any_request(
    box, plan_store, entry, from_now_on
):
    box.messages = [message(i, sender="kate@x.io") for i in range(3)]
    with pytest.raises(ValueError, match="sender") as refused:
        await make_plan(box, plan_store, sender=[entry], from_now_on=from_now_on)
    assert "ASCII" in str(refused.value)
    assert requests(box) == 0 and len(plan_store) == 0


def test_r7_parse_senders_validates_before_it_lowercases():
    assert tidy.parse_senders([" Kate@X.io ", "X.IO"]) == (["kate@x.io"], ["x.io"])
    for entry in (f"{KELVIN}ate@x.io", f"{KELVIN}.io", "kate@x.io@y.io"):
        with pytest.raises(ValueError, match="ASCII"):
            tidy.parse_senders([entry])


# Nit 2: a name that starts or ends with "/" makes the shown path ambiguous ("A/" › "B"
# and "A" › "/B" both read «Inbox/A///B»), so a plan that keeps acting refuses it.


@pytest.mark.parametrize(
    ("parent", "child"), [("A/", "B"), ("A", "/B")], ids=["parent-ends", "child-starts"]
)
async def test_r7_a_name_at_a_slash_edge_refuses_a_plan_that_keeps_acting(
    box, plan_store, parent, child
):
    box.folders["AAMkSlashParent="] = {
        "id": "AAMkSlashParent=",
        "displayName": parent,
        "parentFolderId": INBOX,
    }
    box.folders["AAMkSlashChild="] = {
        "id": "AAMkSlashChild=",
        "displayName": child,
        "parentFolderId": "AAMkSlashParent=",
    }
    box.messages = [message(i) for i in range(3)]
    with pytest.raises(ValueError, match="can't show as it is"):
        await make_plan(box, plan_store, action="move", to="AAMkSlashChild=")
    assert len(plan_store) == 0 and writes(box) == []
    env = await make_plan(box, plan_store, action="move", to="AAMkSlashChild=", from_now_on=None)
    assert env["outcome"] == "planned"


# Nit 3: a name the «…» slot would change is a folder-name problem, not a length one.


@pytest.mark.parametrize(
    "name",
    ["Receiptsㅤ", "Recei͏pts", "Receipts️", "Receipts⠀", "Café", "A»B"],
    ids=[
        "hangul-filler",
        "grapheme-joiner",
        "variation-selector",
        "braille-blank",
        "decomposed",
        "guillemet",
    ],
)
async def test_r7_a_name_the_slot_would_change_gets_the_folder_name_message(box, plan_store, name):
    box.folders["AAMkSlotName="] = {
        "id": "AAMkSlotName=",
        "displayName": name,
        "parentFolderId": INBOX,
    }
    box.messages = [message(i) for i in range(3)]
    with pytest.raises(ValueError) as refused:
        await make_plan(box, plan_store, action="move", to="AAMkSlotName=")
    assert "can't show as it is" in str(refused.value)
    assert "shorter path" not in str(refused.value)
    assert len(plan_store) == 0 and writes(box) == []


# Nit 4: the folder check holds in a scan too.


async def test_r7_a_scan_leaves_out_a_row_listed_from_another_folder(box, plan_store):
    box.messages = [message(i, sender=f"p{i}@example.org") for i in range(3)]
    stray = message(3, sender="q@example.org", folder=ARCHIVE)
    box.messages.append(stray)
    box.slipped_anywhere.add(stray["id"])
    env = await make_plan(box, plan_store, action="categorize", to="News", sender=["example.org"])
    assert env["understood"]["outside_selection_left_out"] == 1
    stored = json.loads(plan_store._entries[env["plan_id"]].blob)
    assert stray["id"] not in stored["ids"] and len(stored["ids"]) == 3


# ── Live run on da03f85: a rule write refused for its consent ─────────────
#
# A sign-in made before `mailbox_settings_write` was set holds MailboxSettings.Read
# only, so Graph answers the rule's POST with 403 ErrorAccessDenied after the messages
# have moved. The item and the answer say what to do, in the classic rule tools' words
# (`errors.RULE_WRITE_STILL_DENIED`: the setting is on, or this plan couldn't run), and
# that undo puts the messages back. Nothing is sent again or reordered.

from outlook_mcp.errors import RULE_WRITE_STILL_DENIED  # noqa: E402

_DENIED = (403, {"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}})


async def test_r8_a_rule_refused_for_its_consent_says_what_to_do(box, plan_store):
    env = await make_plan(box, plan_store)
    box.rule_post = _DENIED
    result = await run(box, plan_store, env)
    assert [i["status"] for i in result["items"]] == ["done", "done", "done", "failed"]
    rule = result["items"][3]
    assert rule["code"] == "ErrorAccessDenied"
    assert "outlook-mcp auth" in rule["message"] and "outlook_undo" in rule["message"]
    assert "mailbox_settings_write" in rule["message"]
    note = result["understood"]["rule_write_denied"]
    assert note.startswith(RULE_WRITE_STILL_DENIED)
    assert "outlook_undo" in note
    # One POST, after the three moves: never sent again, never reordered.
    kinds = [("move" if s.path.endswith("/move") else s.path) for s in writes(box)]
    assert kinds == ["move", "move", "move", RULES_PATH]
    ops = receipts.expand(receipts.validate_receipt(result["receipt"], account=ACCOUNT))
    assert [op["op"] for op in ops] == ["moved"] * 3


async def test_r8_another_refusal_of_the_rule_keeps_graphs_words(box, plan_store):
    env = await make_plan(box, plan_store)
    box.rule_post = (400, {"error": {"code": "ErrorInvalidRule", "message": "no"}})
    result = await run(box, plan_store, env)
    assert result["items"][3]["message"] == "no"
    assert "rule_write_denied" not in result["understood"]
