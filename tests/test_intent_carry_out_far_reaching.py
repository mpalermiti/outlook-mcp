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
    assert "Rule senders: @example.org" in env["plan"]["says"]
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
    long = "a" * 40 + "@" + "b" * 20 + ".example.com"
    box.messages = [message(0, sender=long)]
    with pytest.raises(ValueError, match="62 columns"):
        await make_plan(box, plan_store, from_now_on="other", sender=[long])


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
    assert len(listings) == 10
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
    assert plans.act_ceiling(plan) == 4 + 3 + plans.TIDY_TARGET_READS + 11
    other = await make_plan(box, plan_store, from_now_on="other", action="mark_read")
    assert plans.act_ceiling(stored(plan_store, other)) == 4 + 3 + 6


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
    assert plans.BUILT == {
        "mailbox": frozenset({"tidy", "schedule", "undo"}),
        "far_reaching": frozenset({"tidy", "undo"}),
    }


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


async def test_a_schedule_with_people_is_not_built_on_either_tool(box, plan_store, monkeypatch):
    from tests.intent_plan_fakes import SHIPPED_BUILT, make, register_kinds, schedule_item

    register_kinds(monkeypatch)
    plan = make("schedule", [schedule_item(attendees=("sam@example.com",))])
    # The stand-ins count every type as built; this version's own table says otherwise.
    monkeypatch.setattr(plans, "BUILT", SHIPPED_BUILT)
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


def test_the_description_fits_the_two_lines_an_approval_prompt_folds_to():
    import outlook_mcp.server as server

    tool = server.mcp._tool_manager.get_tool(FAR)
    if tool is None:
        pytest.skip("intents not loaded in this selection")
    lines = tool.description.splitlines()
    assert len(lines) <= 2
    assert all(len(line) <= 68 for line in lines), lines
    assert "summary" in tool.description and "skip" in tool.description
