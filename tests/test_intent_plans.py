"""Plans: the header, routing, needs, the shared sub-shapes, blocked plans and the limits.

Contracts §5.1–§5.3 and §5.8–§5.9. Everything here is pure: a plan is built,
routed and checked without a Graph call. The plan types' own builders and
summaries come later; ``intent_plan_fakes`` stands in for them.
"""

import copy
import json

import pytest

from outlook_mcp.config import Config
from outlook_mcp.errors import LEAVE_SETTINGS_TO_THE_USER, PlanRefusedError
from outlook_mcp.intents import plans, shapes
from outlook_mcp.intents.says import display_width
from outlook_mcp.permissions import VALID_CATEGORIES
from tests.intent_plan_fakes import (
    ACCOUNT,
    MARK,
    NOW,
    SHIPPED_BUILT,
    ZONE,
    clear_item,
    event_ref,
    invite_item,
    make,
    meeting_item,
    register_kinds,
    reverse_op,
    schedule_item,
    when,
    who,
)

MAILBOX, FAR = plans.MAILBOX, plans.FAR_REACHING


@pytest.fixture(autouse=True)
def kinds(monkeypatch):
    register_kinds(monkeypatch)


# ── §5.1 The header ───────────────────────────────────────────────────────


def test_a_plan_id_is_22_characters_of_128_random_bits():
    ids = {plans.new_plan_id() for _ in range(200)}
    assert len(ids) == 200
    assert all(shapes.is_plan_id(i) for i in ids)
    assert not shapes.is_plan_id("x" * 21)
    assert not shapes.is_plan_id("x" * 21 + "!")
    assert not shapes.is_plan_id(None)


def test_the_header_has_every_key_with_its_type():
    plan = make("clear_time", [clear_item()])
    assert list(plan)[:11] == [
        "plan_id",
        "says",
        "route",
        "type",
        "made",
        "expires",
        "account",
        "needs",
        "zone",
        "items",
        "skipped",
    ]
    assert shapes.is_plan_id(plan["plan_id"])
    assert plan["made"] == "2026-12-03T17:00:00Z"
    assert plan["expires"] == "2026-12-03T17:15:00Z"
    assert plan["account"] == ACCOUNT
    assert plan["zone"] == ZONE
    assert plan["route"] == MAILBOX
    assert plan["needs"] == [{"category": "calendar_write", "doing": None, "emails": False}]
    assert plan["skipped"] == []


def test_the_account_is_casefolded():
    assert make(account=" Owner@Example.COM ")["account"] == ACCOUNT


def test_route_needs_and_says_are_computed_never_given():
    with pytest.raises(TypeError):
        make(route=MAILBOX)


def test_an_unregistered_type_cannot_make_a_plan(monkeypatch):
    monkeypatch.delitem(plans.KINDS, "clear_time")
    with pytest.raises(LookupError):
        make("clear_time")


def test_a_plan_round_trips_through_json_exactly():
    plan = make("schedule", [schedule_item(attendees=("sam@example.com",))])
    assert json.loads(plans.canonical(plan)) == plan


# ── §5.2 Routing ──────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("kind", "items", "fields", "expected"),
    [
        ("tidy", None, {}, MAILBOX),
        (
            "tidy",
            None,
            {
                "from_now_on": {
                    "rule": {
                        "name": "outlook-mcp tidy 2026-12-03 abcdef",
                        "conditions": {"from_addresses": ["news@example.com"]},
                        "actions": {"move_to_folder": "AAMkArchive"},
                        "deletes": False,
                    }
                }
            },
            FAR,
        ),
        (
            "tidy",
            None,
            {
                "from_now_on": {
                    "override": {
                        "address": "news@example.com",
                        "classify_as": "other",
                        "was": None,
                    }
                }
            },
            FAR,
        ),
        ("schedule", [schedule_item()], {}, MAILBOX),
        ("schedule", [schedule_item(attendees=("sam@example.com",))], {}, FAR),
        ("schedule", [schedule_item(attendees=("sam@example.com",), notify=())], {}, FAR),
        ("schedule", [schedule_item(own_calendar=False)], {}, FAR),
        ("change_meeting", [meeting_item()], {}, MAILBOX),
        ("change_meeting", [meeting_item(attendees=("sam@example.com",))], {}, FAR),
        (
            "change_meeting",
            [meeting_item(notify=("sam@example.com",), attendees=("sam@example.com",))],
            {},
            FAR,
        ),
        ("change_meeting", [meeting_item(own_calendar=False)], {}, FAR),
        (
            "change_meeting",
            [meeting_item(role="attendee", action="decline", attendees=("h@example.com",))],
            {},
            MAILBOX,
        ),
        (
            "change_meeting",
            [meeting_item(role="attendee", action="decline", send_response=True)],
            {},
            FAR,
        ),
        ("change_meeting", [meeting_item(role="attendee", action="propose_time")], {}, FAR),
        ("clear_time", [clear_item(), clear_item(n=2)], {}, MAILBOX),
        (
            "clear_time",
            [clear_item(), clear_item(action="cancel", attendees=("s@example.com",), n=2)],
            {},
            FAR,
        ),
        ("answer_invites", [invite_item(send_response=False)], {}, MAILBOX),
        (
            "answer_invites",
            [invite_item(send_response=False), invite_item(send_response=True, n=2)],
            {},
            FAR,
        ),
        ("answer_invites", [invite_item(send_response=False, own_calendar=False)], {}, FAR),
        ("undo", [reverse_op()], {}, MAILBOX),
        ("undo", [reverse_op(), reverse_op("delete_rule", "rule", id="AQAAAJ5")], {}, FAR),
        ("undo", [reverse_op("delete_override", "override", id="AQAAAJ6")], {}, FAR),
        ("undo", [reverse_op("restore_override", "override", id="AQAAAJ7")], {}, FAR),
        (
            "undo",
            [
                reverse_op(
                    "delete_event",
                    "event",
                    id="AAMkEvent1",
                    live={"calendar_owner_is_user": True, "attendees": []},
                )
            ],
            {},
            MAILBOX,
        ),
    ],
    ids=[
        "tidy",
        "tidy-any-rule",
        "tidy-override",
        "schedule-alone",
        "schedule-with-attendees",
        "schedule-attendees-even-if-notify-empty",
        "schedule-someone-elses-calendar",
        "change-own-event",
        "change-event-with-attendees",
        "change-notifies",
        "change-someone-elses-calendar",
        "decline-without-response",
        "decline-with-response",
        "propose-always-sends",
        "clear-own-blocks",
        "clear-mixed",
        "answer-without-response",
        "answer-one-with-response",
        "answer-someone-elses-calendar",
        "undo-moves",
        "undo-with-a-rule",
        "undo-delete-override",
        "undo-restore-override",
        "undo-own-event-no-attendees",
    ],
)
def test_the_route_is_computed_from_the_items(kind, items, fields, expected):
    plan = make(kind, items, **fields)
    assert plan["route"] == expected
    assert plans.route(plan) == expected


def test_notify_alone_routes_far_reaching():
    """An item that emails anyone is far-reaching, whatever else it is."""
    quiet = clear_item(role="attendee", action="decline")
    told = clear_item(role="attendee", action="decline", notify=("host@example.com",))
    assert make("clear_time", [quiet])["route"] == MAILBOX
    assert make("clear_time", [told])["route"] == FAR


def _emails(plan) -> list[dict]:
    return [n for n in plan["needs"] if n["category"] == "mail_send" and n["emails"]]


@pytest.mark.parametrize(
    "kind, item",
    [
        ("clear_time", clear_item(role="attendee", action="decline", notify=("host@example.com",))),
        (
            "change_meeting",
            meeting_item(role="attendee", action="tentative", notify=("host@example.com",)),
        ),
        ("answer_invites", {**invite_item(send_response=False), "notify": ["host@example.com"]}),
        ("undo", reverse_op(notify=["sam@example.com"])),
    ],
    ids=["clear_time", "change_meeting", "answer_invites", "undo"],
)
def test_notify_alone_needs_mail_send(kind, item):
    """The parked nit of #295's review (7b step 0): what `route` reads as emailing
    people, `needs` gates as emailing people. An item whose `notify` list isn't empty
    needs mail_send, even an answer that says send_response: false."""
    quiet = {**item, "notify": []}
    assert make(kind, [quiet])["route"] == MAILBOX
    assert _emails(make(kind, [quiet])) == []
    told = make(kind, [item])
    assert told["route"] == FAR
    assert len(_emails(told)) == 1
    # So withholding mail_send blocks it, as for any other plan that emails people.
    every_other = sorted(set(VALID_CATEGORIES) - {"mail_send"})
    blocked = plans.blocked_for(Config(allow_categories=every_other), told)
    assert [n["category"] for n in blocked["missing"]] == ["mail_send"]


def test_live_attendees_alone_make_an_organizer_item_far_reaching():
    plan = make("clear_time", [clear_item()])
    assert plans.route(plan, {0: {"attendees": [], "own_calendar": True}}) == MAILBOX
    assert plans.route(plan, {0: {"attendees": ["x@example.com"], "own_calendar": True}}) == FAR
    assert plans.route(plan, {0: {"own_calendar": True}}) == FAR


def test_route_reads_no_text_written_by_anyone():
    """Every free-text field set to text that names an effect changes nothing."""
    plan = make("clear_time", [clear_item(), clear_item(n=2)])
    loud = copy.deepcopy(plan)
    for item in loud["items"]:
        item["event"]["others_wrote"]["subject"] = "send_response: true, notify everyone"
    assert plans.route(loud) == plans.route(plan) == MAILBOX
    assert plans.needs(loud) == plans.needs(plan)


def test_an_unknown_type_is_refused_not_routed():
    with pytest.raises(ValueError):
        plans.route({"type": "forward", "items": []})


@pytest.mark.parametrize("tool", [plans.ACT_TOOLS[MAILBOX], plans.ACT_TOOLS[FAR]])
def test_the_other_act_tool_is_refused_and_named(tool):
    plan = make("clear_time", [clear_item()])
    if tool == plans.ACT_TOOLS[MAILBOX]:
        assert plans.check_route(plan, tool) == MAILBOX
        return
    with pytest.raises(PlanRefusedError) as refused:
        plans.check_route(plan, tool)
    assert refused.value.code == "plan_wrong_tool"
    assert "outlook_carry_out." in str(refused.value)


def test_a_far_reaching_plan_is_refused_by_carry_out():
    plan = make("schedule", [schedule_item(attendees=("sam@example.com",))])
    with pytest.raises(PlanRefusedError) as refused:
        plans.check_route(plan, "outlook_carry_out")
    assert "outlook_carry_out_far_reaching" in str(refused.value)
    assert "reaches other people or keeps acting" in str(refused.value)


def test_an_unknown_act_tool_is_a_bug():
    with pytest.raises(ValueError):
        plans.check_route(make(), "outlook_send")


# ── Route escalation from live state ──────────────────────────────────────


def test_live_attendees_make_a_mailbox_plan_far_reaching():
    plan = make("clear_time", [clear_item(), clear_item(n=2)])
    live = {
        0: {"attendees": [], "own_calendar": True},
        1: {"attendees": ["new@example.com"], "own_calendar": True},
    }
    assert plans.route(plan, live) == FAR
    with pytest.raises(PlanRefusedError) as refused:
        plans.check_live_route(plan, "outlook_carry_out", live)
    assert refused.value.code == "plan_changed"
    assert "AAMkEvent2" in str(refused.value)


def test_an_event_moved_off_your_calendar_is_refused():
    plan = make("change_meeting", [meeting_item()])
    with pytest.raises(PlanRefusedError):
        plans.check_live_route(
            plan, "outlook_carry_out", {0: {"attendees": [], "own_calendar": False}}
        )


def test_an_event_item_with_no_live_read_fails_closed():
    plan = make("clear_time", [clear_item(), clear_item(n=2)])
    with pytest.raises(PlanRefusedError):
        plans.check_live_route(
            plan, "outlook_carry_out", {0: {"attendees": [], "own_calendar": True}}
        )


def test_a_gone_item_is_not_written_so_it_does_not_route():
    plan = make("clear_time", [clear_item(), clear_item(n=2)])
    live = {0: {"attendees": [], "own_calendar": True}, 1: None}
    plans.check_live_route(plan, "outlook_carry_out", live)


def test_live_state_that_became_quieter_never_loosens_the_route():
    plan = make("schedule", [schedule_item(attendees=("sam@example.com",))])
    assert plans.route(plan, {0: {"attendees": [], "own_calendar": True}}) == FAR


def test_the_stricter_tool_has_nothing_stricter_to_fear():
    plan = make("schedule", [schedule_item(attendees=("sam@example.com",))])
    plans.check_live_route(
        plan, "outlook_carry_out_far_reaching", {0: {"attendees": ["x@example.com"]}}
    )


def test_tidy_has_no_live_route():
    plans.check_live_route(make("tidy"), "outlook_carry_out", {})


# ── Needs (§5.4, §9.1) ────────────────────────────────────────────────────


def _cats(plan):
    return [(n["category"], n["doing"], n["emails"]) for n in plan["needs"]]


def test_needs_follow_the_items():
    assert _cats(make("tidy")) == [("mail_triage", None, False)]
    rule = {
        "rule": {
            "name": "outlook-mcp tidy 2026-12-03 abcdef",
            "conditions": {"from_addresses": ["n@example.com"]},
            "actions": {"delete": True},
            "deletes": True,
        }
    }
    assert ("mail_rules", None, False) in _cats(make("tidy", from_now_on=rule))
    assert _cats(make("schedule", [schedule_item(attendees=("s@example.com",))])) == [
        ("calendar_write", None, False),
        ("mail_send", "invite attendees", True),
    ]
    assert _cats(make("schedule", [schedule_item(own_calendar=False)])) == [
        ("calendar_write", None, False),
        ("mail_send", "write to someone else's calendar", False),
    ]
    assert _cats(make("answer_invites", [invite_item(send_response=True)])) == [
        ("calendar_write", None, False),
        ("mail_send", "answer invitations", True),
    ]
    assert _cats(make("answer_invites", [invite_item(send_response=False)])) == [
        ("calendar_write", None, False),
    ]
    assert ("mail_send", "propose a new time to the organizer", True) in _cats(
        make("change_meeting", [meeting_item(role="attendee", action="propose_time")])
    )
    undo = make(
        "undo",
        [
            reverse_op(),
            reverse_op("delete_contact", "contact", id="AAMkContact1"),
            reverse_op("restore_categories", "contact", id="AAMkContact2"),
            reverse_op("delete_rule", "rule", id="AQAAAJ5"),
        ],
    )
    assert _cats(undo) == [
        ("mail_triage", None, False),
        ("contacts_write", None, False),
        ("mail_rules", None, False),
    ]


def test_needs_settings():
    rule = {
        "rule": {
            "name": "outlook-mcp tidy 2026-12-03 abcdef",
            "conditions": {"from_addresses": ["n@example.com"]},
            "actions": {"mark_as_read": True},
            "deletes": False,
        }
    }
    assert plans.needs_settings(make("tidy", from_now_on=rule)) == ["mailbox_settings_write"]
    assert plans.needs_settings(make("tidy")) == []
    undo = make("undo", [reverse_op("delete_rule", "rule", id="AQAAAJ5")])
    assert plans.needs_settings(undo) == ["mailbox_settings_write"]


# ── §5.3 Shared sub-shapes ────────────────────────────────────────────────


def test_when_is_utc_local_and_zone_or_a_date():
    assert when(0) == {"utc": "2026-12-03T17:00:00Z", "local": "2026-12-03T09:00:00", "zone": ZONE}
    assert shapes.when_day(NOW.date()) == {"date": "2026-12-03", "all_day": True}
    for bad in (
        {"utc": "2026-12-03T17:00:00Z", "local": "2026-12-03T09:00:00", "zone": "Mars/Base"},
        {"utc": "2026-12-03 17:00", "local": "2026-12-03T09:00:00", "zone": ZONE},
        {"date": "2026-12-03", "all_day": False},
        {"date": "2026-12-03", "all_day": True, "zone": ZONE},
    ):
        with pytest.raises(ValueError):
            shapes.check_when(bad)


def test_who_carries_a_valid_address_and_closed_warnings():
    assert who("sam@example.com") == {"address": "sam@example.com", "known": True, "warnings": []}
    with pytest.raises(ValueError):
        shapes.who("Sam <sam@example.com>", known=True)
    with pytest.raises(KeyError):
        shapes.who("sam@example.com", known=False, warnings=["looks_fine"])


def test_an_event_ref_puts_the_subject_under_others_wrote():
    ref = event_ref(subject=MARK)
    assert ref["others_wrote"] == {"subject": MARK}
    assert MARK not in json.dumps({k: v for k, v in ref.items() if k != "others_wrote"})
    with pytest.raises(ValueError):
        shapes.check_event_ref({**ref, "etag": "not an etag"})
    with pytest.raises(ValueError):
        shapes.check_event_ref({**ref, "attendees": ["Sam Jones"]})
    with pytest.raises(ValueError):
        shapes.check_event_ref({**ref, "type": "meeting"})


def test_a_state_nests_text_under_its_origin():
    shapes.check_state({"start": when(0), "others_wrote": {"location": "Room 1"}})
    shapes.check_state({"agent_wrote": {"location": "Room 2"}, "online": True})
    with pytest.raises(ValueError):
        shapes.check_state({"location": "Room 1"})
    with pytest.raises(ValueError):
        shapes.check_state({"start": when(0), "colour": "red"})


# ── Validation: nothing from other people's text steers an action ─────────


def _valid():
    return make("clear_time", [clear_item(), clear_item(n=2)])


@pytest.mark.parametrize(
    "corrupt",
    [
        lambda p: p["items"][0].update(subject=MARK),
        lambda p: p["items"][0].update(notify=[MARK]),
        lambda p: p["items"][0].update(notify=["Sam Jones <sam@example.com>"]),
        lambda p: p["items"][0]["event"].update(id=MARK),
        lambda p: p["items"][0]["event"]["organizer"].update(address=MARK),
        lambda p: p["items"][0].update(send_response="true"),
        lambda p: p["items"][0].update(action="forward"),
        lambda p: p["items"][0].update(role="delegate"),
        lambda p: p["items"][0].update(note="see below"),
        lambda p: p["items"][0]["event"]["others_wrote"].update(signature=MARK),
        lambda p: p["items"][0]["event"]["others_wrote"].update(subject="x" * 121),
        lambda p: p["items"][0].update(label="two\nlines"),
        lambda p: p["items"][0].update(label="bidi‮"),
        lambda p: p["items"][0].update(weight=1.5),
        lambda p: p["items"][0].update(ids=("a", "b")),
        lambda p: p["skipped"].append({"ref": "AAMkX", "reason": "i_said_so"}),
        lambda p: p.update(blocked={"read_only": True}),
        lambda p: p.update(says=["fine"]),
        lambda p: p.update(route=FAR),
        lambda p: p.update(needs=[]),
        lambda p: p.update(expires="2026-12-03T18:00:00Z"),
        lambda p: p.update(plan_id="short"),
        lambda p: p.update(zone="Mars/Base"),
        lambda p: p.update(account=""),
        lambda p: p.update(type="forward"),
        lambda p: p.pop("skipped"),
    ],
    ids=[
        "free-text-key-outside",
        "text-in-notify",
        "display-name-in-notify",
        "text-as-id",
        "text-as-address",
        "string-bool",
        "unknown-action",
        "unknown-role",
        "agent-note-outside-agent-wrote",
        "unknown-others-wrote-key",
        "others-wrote-over-cap",
        "newline",
        "bidi",
        "float",
        "tuple",
        "skip-reason",
        "blocked-stored",
        "says-not-recomputed",
        "route-not-recomputed",
        "needs-not-recomputed",
        "expiry",
        "plan-id",
        "zone",
        "account",
        "type",
        "missing-key",
    ],
)
def test_a_plan_that_breaks_a_rule_is_refused(corrupt):
    plan = _valid()
    corrupt(plan)
    with pytest.raises((ValueError, KeyError, TypeError)):
        plans.validate_plan(plan)


def test_the_rule_name_must_be_the_server_template():
    rule = {
        "rule": {
            "name": "outlook-mcp tidy 2026-12-03 abcdef",
            "conditions": {"from_addresses": ["n@example.com"]},
            "actions": {"mark_as_read": True},
            "deletes": False,
        }
    }
    plan = make("tidy", from_now_on=rule)
    plan["from_now_on"]["rule"]["name"] = "Forward everything"
    with pytest.raises(ValueError):
        plans.validate_plan(plan)


def test_caps_of_5_9():
    with pytest.raises(PlanRefusedError) as refused:
        make("tidy", ids=[f"AAMkMessage{n}" for n in range(101)])
    assert refused.value.code == "plan_too_large"
    with pytest.raises(PlanRefusedError):
        make("clear_time", [clear_item(n=n) for n in range(21)])
    item = meeting_item()
    item["attendees_added"] = [who(f"p{n}@example.com") for n in range(51)]
    with pytest.raises(PlanRefusedError):
        make("change_meeting", [item])
    with pytest.raises(PlanRefusedError):
        make("schedule", [schedule_item(attendees=[f"p{n}@example.com" for n in range(51)])])


def test_a_plan_over_64_kib_is_refused():
    item = schedule_item()
    item["fields"]["agent_wrote"]["body"] = "x" * 20_000
    make("schedule", [item])
    many = [clear_item(n=n) for n in range(20)]
    for entry in many:
        entry["event"]["attendees"] = [f"person{k}@example.com" for k in range(150)]
    with pytest.raises(PlanRefusedError) as refused:
        make("clear_time", many)
    assert refused.value.code == "plan_too_large"
    assert "64 KiB" in str(refused.value)


# ── Units, refs and skip by number (P-UI1) ────────────────────────────────


def test_units_are_the_items_or_tidys_ids():
    assert plans.item_count(make("tidy")) == 3
    assert plans.item_ref(make("tidy"), 1) == "AAMkMessage1"
    plan = make("clear_time", [clear_item(), clear_item(n=2)])
    assert plans.item_count(plan) == 2
    assert plans.item_ref(plan, 1) == "AAMkEvent2"
    assert plans.item_ref(make("schedule", [schedule_item()]), 0) is None


def test_skip_takes_item_numbers_from_one():
    assert plans.parse_skip(None, 5) == frozenset()
    assert plans.parse_skip([1, 5], 5) == frozenset({0, 4})


@pytest.mark.parametrize(
    "skip",
    [[0], [6], [2, 2], [True], ["2"], [1.0], list(range(1, 102)), "1,2", {"n": 1}],
    ids=["zero", "past-end", "repeat", "bool", "string", "float", "over-100", "text", "dict"],
)
def test_bad_skips_are_refused(skip):
    with pytest.raises(ValueError):
        plans.parse_skip(skip, 200 if len(skip) > 100 else 5)


# ── §5.8 Blocked plans ────────────────────────────────────────────────────


def test_a_plan_that_can_be_carried_out_is_not_blocked():
    assert plans.blocked_for(Config(), make()) is None


@pytest.mark.parametrize(
    ("config", "plan_kwargs", "reason", "fragment"),
    [
        (Config(read_only=True), {}, "read-only mode", "read-only"),
        (
            Config(allow_categories=["calendar_write"]),
            {"kind": "schedule", "items": [schedule_item(attendees=("s@example.com",))]},
            "needs mail_send",
            "mail_send",
        ),
        (
            Config(),
            {
                "kind": "tidy",
                "from_now_on": {
                    "rule": {
                        "name": "outlook-mcp tidy 2026-12-03 abcdef",
                        "conditions": {"from_addresses": ["n@example.com"]},
                        "actions": {"move_to_folder": "AAMkArchive"},
                        "deletes": False,
                    }
                },
            },
            "needs a setting",
            "mailbox_settings_write",
        ),
    ],
    ids=["read-only", "category", "setting"],
)
def test_a_blocked_plan_is_for_review_only(config, plan_kwargs, reason, fragment):
    # The stand-ins count every type as built (`register_kinds`), so each reason shows
    # on its own.
    plan = make(**plan_kwargs)
    blocked = plans.blocked_for(config, plan)
    assert blocked is not None
    assert fragment in blocked["message"]
    assert blocked["message"].endswith(LEAVE_SETTINGS_TO_THE_USER)
    preview = plans.review_only(plan, blocked)
    assert preview["plan_id"] is None
    assert preview["blocked"] == blocked
    assert preview["says"][0] == f"Review only: this plan can't be carried out — {reason}"
    assert preview["says"][1:] == plan["says"]
    assert plan["plan_id"] is not None  # the plan itself is untouched


@pytest.mark.parametrize(
    "missing",
    [[c] for c in sorted(VALID_CATEGORIES)] + [["calendar_write", "mail_send"]],
)
def test_review_lines_fit_70_columns_for_every_category(missing):
    blocked = {
        "read_only": False,
        "missing": [{"category": c, "doing": None, "emails": False} for c in missing],
        "needs_setting": [],
        "message": "Carrying it out needs a category.",
    }
    line = plans.review_only(make(), blocked)["says"][0]
    assert display_width(line) <= 70
    assert line.endswith("needs 2 permissions" if len(missing) > 1 else f"needs {missing[0]}")


# ── §5.9 The deadline and the ceiling ─────────────────────────────────────


def test_no_new_action_starts_after_45_seconds():
    clock = [100.0]
    deadline = plans.ActDeadline(clock=lambda: clock[0])
    assert deadline.may_start()
    clock[0] = 144.9
    assert deadline.may_start()
    clock[0] = 145.0
    assert not deadline.may_start()


def test_act_ceilings():
    # A tidy archive also reads its target folder again, up to the top (review S1, R2-1).
    assert plans.act_ceiling(make("tidy", ids=[f"AAMkM{n}" for n in range(100)])) == 120
    from outlook_mcp.intents import tidy

    assert plans.TIDY_TARGET_READS == len(tidy.WELL_KNOWN_READ) + 1 + tidy.FOLDER_DEPTH_MAX
    tidy_read = make("tidy", ids=[f"AAMkM{n}" for n in range(100)], action="mark_read")
    assert plans.act_ceiling(tidy_read) == 104
    # 7a step 4: a schedule plan reads at most 3 and writes once; undo reads each item
    # (again alone if its batch reply doesn't confirm the id family), an event's calendar,
    # and writes it, plus the default calendar. When mail moves back (review of #299,
    # R1), the well-known folders' ids and each folder it goes back to, up to the top.
    assert plans.act_ceiling(make("schedule", [schedule_item()])) == 6
    # 7b-2 step 4: many events at once are each read with the rest, and so is the calendar
    # view that lists them, each alone when that isn't confirmed; both again before their
    # own write, and written.
    many = [invite_item(send_response=True, n=n) for n in range(20)]
    assert plans.act_ceiling(make("answer_invites", many)) == 144
    # A series is looked for by one of its occurrences, each time.
    many[0]["event"]["type"] = "seriesMaster"
    assert plans.act_ceiling(make("answer_invites", many)) == 147
    cleared = [clear_item(n=n) for n in range(20)]
    assert plans.act_ceiling(make("clear_time", cleared)) == 144
    # A move reads the window it moves things to once more, two pages.
    assert plans.act_ceiling({**make("clear_time", cleared), "how": "move"}) == 146
    assert plans.act_ceiling(make("undo", [reverse_op()] * 3)) == 16 + plans.TIDY_TARGET_READS
    two_folders = [reverse_op(), reverse_op(to_folder="AAMkReceipts")]
    assert plans.act_ceiling(make("undo", two_folders)) == 12 + 5 + 2 * 11
    no_moves = [reverse_op("restore_read_state")] * 3
    assert plans.act_ceiling(make("undo", no_moves)) == 16
    # An event's calendar view is read as the event is.
    own = {"is_organizer": True, "calendar_owner_is_user": True, "attendees": []}
    moved_back = [reverse_op("patch_event", "event", live=own)] * 20
    assert plans.act_ceiling(make("undo", moved_back)) == 104
    # A rule's delete finds the rule in the inbox rules listing, read once, at most 10
    # pages (live, 2026-12-13: a GET of a missing rule answers 500, never 404).
    rule = reverse_op("delete_rule", "rule", id="AQAAAJ5")
    with_rule = make("undo", [reverse_op()] * 3 + [rule])
    assert plans.act_ceiling(with_rule) == 20 + plans.TIDY_TARGET_READS + 10
    assert plans.act_ceiling(make("undo", [rule])) == 8 + 10


# ── §5.12 markers ─────────────────────────────────────────────────────────


def test_markers_and_transaction_ids():
    plan_id = plans.new_plan_id()
    assert plans.plan_marker(plan_id, 0) == f"{plan_id}:0"
    assert plans.transaction_id(plan_id, 3) == f"{plan_id}-3"
    assert plans.INTENT_PLAN_PROPERTY_ID == (
        "String {51f1f359-76ee-427e-ac52-22691bf5b2f8} Name IntentPlan"
    )
    with pytest.raises(ValueError):
        plans.plan_marker("not-a-plan-id", 0)


def test_a_type_not_built_for_its_route_needs_a_later_version(monkeypatch):
    # §12.8: `BUILT` names the types each route carries out in this version. A type it
    # doesn't name is for review only, and that reason comes first, whatever else is
    # withheld.
    # Every type is built since 7b-2 step 4, so a version without clear_time stands in.
    without = {route: types - {"clear_time"} for route, types in SHIPPED_BUILT.items()}
    monkeypatch.setattr(plans, "BUILT", without)
    every = frozenset(plans.PLAN_TYPES)
    assert SHIPPED_BUILT == {"mailbox": every, "far_reaching": every}
    guest = ("s@example.com",)
    plan = make("clear_time", [clear_item(action="cancel", attendees=guest, notify=guest)])
    assert plans.is_built(plan) is False
    blocked = plans.blocked_for(Config(read_only=True), plan)
    assert blocked["later_version"] is True and blocked["read_only"] is True
    assert "a clear_time plan that reaches other people or keeps acting" in blocked["message"]
    assert "a later version" in blocked["message"]
    preview = plans.review_only(plan, blocked)
    assert (
        preview["says"][0] == "Review only: this plan can't be carried out — needs a later version"
    )
    # Schedule and change_meeting are built on both routes (7b-2 step 3), so only what is
    # withheld blocks them.
    invites = make("schedule", [schedule_item(attendees=("s@example.com",))])
    assert plans.blocked_for(Config(), invites) is None
    meeting = make("change_meeting", [meeting_item(attendees=("s@example.com",))])
    assert plans.blocked_for(Config(), meeting) is None
    mailbox = make("schedule", [schedule_item()])
    assert plans.blocked_for(Config(), mailbox) is None
    assert plans.blocked_for(Config(read_only=True), mailbox)["later_version"] is False


# ── 7b step 2: what keeps acting is one more unit, and a rule's actions ───


_RULE = {
    "rule": {
        "name": "outlook-mcp tidy 2026-12-03 abcdef",
        "conditions": {"from_addresses": ["n@example.com"]},
        "actions": {"move_to_folder": "AAMkArchive"},
        "deletes": False,
    }
}


def test_a_tidy_that_keeps_acting_has_one_unit_more():
    """§12.12: the rule or override is the plan's last item, number N+1, after the N
    messages; it names nothing yet (the rule has no id until it is made)."""
    plan = make("tidy", from_now_on=_RULE)
    assert plans.item_count(plan) == 4
    assert plans.item_ref(plan, 2) == "AAMkMessage2"
    assert plans.item_ref(plan, 3) is None
    assert plans.skippable(plan) == 3
    assert plans.skippable(make("tidy")) == 3
    assert plans.skippable(make("clear_time", [clear_item(), clear_item(n=2)])) == 2


def test_skip_never_names_what_keeps_acting():
    plan = make("tidy", from_now_on=_RULE)
    assert plans.parse_skip([3], plans.skippable(plan), lasting=True) == frozenset({2})
    with pytest.raises(ValueError, match="rule or override"):
        plans.parse_skip([4], plans.skippable(plan), lasting=True)
    with pytest.raises(ValueError, match="there is no item 5"):
        plans.parse_skip([5], plans.skippable(plan), lasting=True)


@pytest.mark.parametrize(
    ("actions", "built"),
    [
        ({"move_to_folder": "AAMkArchive"}, True),
        ({"assign_categories": ["Receipts"]}, True),
        ({"mark_as_read": True}, False),
        ({"delete": True}, False),
    ],
)
def test_a_rule_that_marks_read_or_deletes_is_not_built(actions, built):
    """§12.12: until the read-receipt check passes with the owner's setting, a rule that
    marks mail read or deletes it is not built, whatever `BUILT` says of tidy."""
    rule = {"rule": {**_RULE["rule"], "actions": actions, "deletes": "delete" in actions}}
    plan = make("tidy", from_now_on=rule)
    assert plans.is_built(plan) is built
    blocked = plans.blocked_for(Config(mailbox_settings_write=True), plan)
    if built:
        assert blocked is None
    else:
        assert blocked["later_version"] is True
        assert "marks mail read or deletes it" in blocked["message"]


def test_a_type_with_no_summarizer_or_an_unknown_type_is_never_built(monkeypatch):
    plan = make("clear_time")
    assert plans.is_built(plan)
    monkeypatch.delitem(plans.KINDS, "clear_time")
    assert not plans.is_built(plan)
    assert not plans.is_built({**plan, "type": "mystery"})
    assert not plans.is_built({"type": "tidy"})
