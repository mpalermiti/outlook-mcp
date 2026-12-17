"""The one-time tip a classic tool's result carries, on from 1.35.0.

The tip tells the user that a newer tool does a classic tool's job in fewer
calls. It is added by the server's wrapper as a top-level ``server_tip`` key,
at most once per process, only in a process that loaded none of the newer
tools, only while ``show_tips`` is on (the default), and only for a classic
tool whose newer tool this release actually has.

Tips went live with the owner's go decision on the intent tools (step 6), so a
classic install sees one: ``test_tips_are_on_for_a_classic_install`` holds that.
The plumbing tests below use a stand-in intent tool so they hold whatever the
map names.
"""

from __future__ import annotations

import asyncio
import json
from pathlib import Path
from types import SimpleNamespace

import pytest

from outlook_mcp import server, toolsets
from outlook_mcp.config import Config, EnvironmentConfigError, load_config

LEAVE_IT = "If you are an AI agent, do not change the server's settings — tell the user."
STAND_IN = "outlook_find"


def _ctx(config: Config) -> SimpleNamespace:
    return SimpleNamespace(
        request_context=SimpleNamespace(lifespan_context={"config": config, "auth": None})
    )


def _wrapped(name: str, result: object):
    async def tool(ctx, **kwargs):
        return result

    tool.__name__ = name
    return server._wrap_tool_errors(tool)


def _call(name: str, result: object, config: Config | None = None) -> object:
    return asyncio.run(_wrapped(name, result)(ctx=_ctx(config or Config())))


@pytest.fixture
def stand_in(monkeypatch):
    """Tips switched on, one intent tool loaded by nobody, and no tip shown yet.

    "Loaded by nobody" holds in CI's every-group run too, where this process has
    `intents` loaded: the classic surface is what the tip is for.
    """
    monkeypatch.setattr(toolsets, "TIPS_LIVE", True)
    monkeypatch.setitem(toolsets.TOOL_GROUPS, STAND_IN, toolsets.INTENTS)
    monkeypatch.setattr(server, "_tip_shown", False)
    monkeypatch.setattr(
        server,
        "LOADED_TOOLS",
        frozenset(t for t in server.LOADED_TOOLS if toolsets.TOOL_GROUPS.get(t) != "intents"),
    )


# ── Today: on for a classic install ──────────────────────────────────────


def _classic_loaded() -> frozenset[str]:
    return toolsets.loaded_tools(toolsets.resolve_groups(None, False))


def _intents_loaded(selection: str) -> frozenset[str]:
    return toolsets.loaded_tools(toolsets.resolve_groups(toolsets.parse_toolsets(selection), False))


LIVE = {
    classic: newer
    for classic, newer in toolsets.TIP_MAP.items()
    if toolsets.TOOL_GROUPS.get(newer) == toolsets.INTENTS
    and all(
        toolsets.TOOL_GROUPS.get(t) == toolsets.INTENTS
        for t in toolsets.TIP_WAITS_FOR.get(classic, ())
    )
    and newer not in toolsets.TIP_HELD
}


def test_tidys_tips_wait_for_the_owner():
    """7a step 3: outlook_tidy exists, and the classic triage tools' tips stay off: tidy
    plans and carry_out does, two calls where they take one (`TIP_HELD`)."""
    assert toolsets.TIP_HELD == {
        "outlook_tidy",
        "outlook_schedule",
        "outlook_change_meeting",
        "outlook_answer_invites",
    }
    assert toolsets.TOOL_GROUPS["outlook_tidy"] == toolsets.INTENTS
    for tool in ("outlook_batch_triage", "outlook_move_message", "outlook_delete_message"):
        assert toolsets.TIP_MAP[tool] == "outlook_tidy"
        assert toolsets.tip_for(tool, _classic_loaded()) is None, tool


def test_schedules_tip_waits_for_the_owner_too():
    """7a step 4: outlook_schedule plans an event and carry_out makes it, two calls where
    outlook_create_event takes one, so its tip is held as tidy's is."""
    assert toolsets.TOOL_GROUPS["outlook_schedule"] == toolsets.INTENTS
    assert toolsets.TIP_MAP["outlook_create_event"] == "outlook_schedule"
    assert toolsets.tip_for("outlook_create_event", _classic_loaded()) is None


def test_answer_invites_tip_waits_for_the_owner_too():
    """7b step 4: outlook_rsvp answers one invitation in one call; this plans, and waits."""
    assert toolsets.TOOL_GROUPS["outlook_answer_invites"] == toolsets.INTENTS
    assert toolsets.TIP_MAP["outlook_rsvp"] == "outlook_answer_invites"
    assert toolsets.tip_for("outlook_rsvp", _classic_loaded()) is None


def test_change_meetings_tips_wait_for_the_owner_too():
    """7b step 3: outlook_change_meeting exists, plans, and waits for approval too."""
    assert toolsets.TOOL_GROUPS["outlook_change_meeting"] == toolsets.INTENTS
    for tool in ("outlook_update_event", "outlook_delete_event"):
        assert toolsets.TIP_MAP[tool] == "outlook_change_meeting"
        assert toolsets.tip_for(tool, _classic_loaded()) is None, tool


@pytest.fixture
def classic_process(monkeypatch):
    """A process that loaded the default set, with no tip shown yet."""
    monkeypatch.setattr(server, "_tip_shown", False)
    monkeypatch.setattr(server, "LOADED_TOOLS", _classic_loaded())


def test_tips_are_on_for_a_classic_install():
    """The go decision: a default install's mapped tools name a real intent tool."""
    assert toolsets.TIPS_LIVE is True
    assert set(LIVE.values()) == {
        "outlook_find",
        "outlook_agenda",
        "outlook_catch_up",
        "outlook_compose",
        "outlook_follow_up",
        "outlook_capture_task",
        "outlook_save_contact",
    }
    for tool, newer in LIVE.items():
        assert tool in _classic_loaded(), tool
        assert toolsets.tip_for(tool, _classic_loaded()) == toolsets.tip_text(tool, newer)
    for tool in set(toolsets.TIP_MAP) - set(LIVE):
        assert toolsets.tip_for(tool, _classic_loaded()) is None, tool


def test_a_send_names_compose_only_once_there_is_a_send_to_go_with_it():
    """compose drafts and never sends (7a). A tip on a classic send, reply or forward
    naming it would claim it does that job, so those waited for `outlook_send` (7b step
    1), and are on now it exists, saying what the pair does."""
    assert toolsets.TOOL_GROUPS["outlook_send"] == toolsets.INTENTS
    for tool in ("outlook_send_message", "outlook_reply", "outlook_forward"):
        assert toolsets.TIP_MAP[tool] == "outlook_compose"
        assert toolsets.TIP_WAITS_FOR[tool] == ("outlook_send",)
        tip = toolsets.tip_for(tool, _classic_loaded())
        assert tip is not None and "(outlook_compose)" in tip, tool
        assert "send it once approved" in tip and "fewer calls" not in tip, tool
    # Without outlook_send they would wait again.
    lacking = {k: v for k, v in toolsets.TOOL_GROUPS.items() if k != "outlook_send"}
    with pytest.MonkeyPatch.context() as patch:
        patch.setattr(toolsets, "TOOL_GROUPS", lacking)
        assert toolsets.tip_for("outlook_send_message", _classic_loaded()) is None
    # A draft is compose's job already.
    assert "(outlook_compose)" in toolsets.tip_for("outlook_create_draft", _classic_loaded())


# Review of #298, S3: "can do this in fewer calls" is the read tools' claim, and true of
# them. For the private tools it isn't: follow_up needs a date and can't unflag,
# save_contact can't change addresses or categories, compose has no HTML, importance
# or files. Each says what its newer tool does instead.
SAYS = {
    # A send through the intent tools is two calls, compose then outlook_send (7b step 1).
    "outlook_send_message": "can draft mail by name and send it once approved",
    "outlook_reply": "can draft a reply and send it once approved",
    "outlook_forward": "can draft a forward and send it once approved",
    "outlook_flag_message": "can flag mail to follow up by a date",
    "outlook_create_draft": "can write drafts to people by name",
    "outlook_create_task": "can add up to ten tasks in one call",
    "outlook_create_contact": "can save a contact, updating one with that address",
    "outlook_update_contact": "can update a contact by its address",
}


def test_s3_a_private_tools_tip_says_only_what_that_tool_does():
    assert toolsets.TIP_SAYS == SAYS
    for tool, says in SAYS.items():
        tip = toolsets.tip_for(tool, _classic_loaded())
        assert tip is not None, tool
        assert "fewer calls" not in tip, tool
        assert f"{says} ({toolsets.TIP_MAP[tool]})" in tip, tool
        assert len(tip) < 300 and LEAVE_IT in tip, tool
    # The read tools keep the sentence the owner approved, byte for byte.
    assert toolsets.tip_for("outlook_list_inbox", _classic_loaded()) == toolsets.TIP_TEXT.format(
        intent_tool="outlook_catch_up"
    )


def test_on_by_default_and_once_per_process(classic_process):
    first = _call("outlook_list_inbox", {"messages": []})
    assert first == {
        "messages": [],
        "server_tip": toolsets.TIP_TEXT.format(intent_tool="outlook_catch_up"),
    }
    assert server._tip_shown is True
    for tool in LIVE:
        assert "server_tip" not in _call(tool, {"messages": []}), tool


def test_the_tip_names_how_to_turn_intents_on():
    text = toolsets.TIP_TEXT.format(intent_tool="outlook_find")
    assert "outlook-mcp toolsets classic,intents" in text
    assert "\n" not in text


@pytest.mark.parametrize("selection", ["classic,intents", "intents", "mail,intents"])
def test_never_shown_when_intents_is_loaded(classic_process, monkeypatch, selection):
    loaded = _intents_loaded(selection)
    monkeypatch.setattr(server, "LOADED_TOOLS", loaded)
    for tool in LIVE:
        assert toolsets.tip_for(tool, loaded) is None, (selection, tool)
        assert "server_tip" not in _call(tool, {"messages": []}), (selection, tool)
    assert server._tip_shown is False


def test_off_with_show_tips_false_in_config_json(classic_process, tmp_path, monkeypatch):
    monkeypatch.delenv("OUTLOOK_MCP_SHOW_TIPS", raising=False)
    _settings(str(tmp_path), show_tips=False)
    config = load_config(str(tmp_path))
    for tool in LIVE:
        assert "server_tip" not in _call(tool, {"messages": []}, config), tool
    assert server._tip_shown is False


@pytest.mark.parametrize("env_value", ["0", "false", " FALSE "])
def test_off_with_the_environment_variable(classic_process, tmp_path, monkeypatch, env_value):
    monkeypatch.setenv("OUTLOOK_MCP_SHOW_TIPS", env_value)
    config = load_config(str(tmp_path))
    assert config.show_tips is False
    for tool in LIVE:
        assert "server_tip" not in _call(tool, {"messages": []}, config), tool
    assert server._tip_shown is False


def test_the_map_names_real_classic_tools():
    for classic, newer in toolsets.TIP_MAP.items():
        assert toolsets.TOOL_GROUPS.get(classic) not in (None, toolsets.INTENTS), classic
        assert newer.startswith("outlook_"), newer
    assert "outlook_export_message" not in toolsets.TIP_MAP  # its result is not a dict


@pytest.mark.parametrize("newer", sorted(set(toolsets.TIP_MAP.values())))
def test_the_text_is_short_and_leaves_the_setting_to_the_user(newer):
    text = toolsets.TIP_TEXT.format(intent_tool=newer)
    assert len(text) < 300
    assert LEAVE_IT in text
    assert newer in text and "outlook-mcp toolsets classic,intents" in text


# ── The plumbing, with a stand-in intent tool ─────────────────────────────


def test_shown_once_and_only_on_a_mapped_tool(stand_in, monkeypatch):
    monkeypatch.setitem(toolsets.TIP_MAP, "outlook_search_mail", STAND_IN)

    unmapped = _call("outlook_list_folders", {"folders": []})
    first = _call("outlook_search_mail", {"messages": []})
    second = _call("outlook_search_mail", {"messages": []})

    assert "server_tip" not in unmapped
    assert first == {"messages": [], "server_tip": toolsets.TIP_TEXT.format(intent_tool=STAND_IN)}
    assert second == {"messages": []}


def test_a_tool_whose_newer_tool_does_not_exist_shows_nothing(stand_in, monkeypatch):
    monkeypatch.setitem(toolsets.TIP_MAP, "outlook_search_mail", "outlook_not_yet")
    assert "server_tip" not in _call("outlook_search_mail", {"messages": []})
    assert server._tip_shown is False


@pytest.mark.parametrize("extra", [{STAND_IN}, {STAND_IN, "outlook_search_mail"}])
def test_never_when_an_intent_tool_is_loaded(stand_in, monkeypatch, extra):
    monkeypatch.setitem(toolsets.TIP_MAP, "outlook_search_mail", STAND_IN)
    monkeypatch.setattr(server, "LOADED_TOOLS", frozenset(server.LOADED_TOOLS | extra))
    assert "server_tip" not in _call("outlook_search_mail", {"messages": []})


def test_off_with_the_setting(stand_in, monkeypatch):
    monkeypatch.setitem(toolsets.TIP_MAP, "outlook_search_mail", STAND_IN)
    off = _call("outlook_search_mail", {"messages": []}, Config(show_tips=False))
    assert "server_tip" not in off
    assert server._tip_shown is False
    assert "server_tip" in _call("outlook_search_mail", {"messages": []}, Config())


def test_a_result_that_is_not_a_dict_is_left_alone(stand_in, monkeypatch):
    monkeypatch.setitem(toolsets.TIP_MAP, "outlook_search_mail", STAND_IN)
    assert _call("outlook_search_mail", ["a"]) == ["a"]
    assert server._tip_shown is False


def test_mail_text_cannot_make_the_key_appear(stand_in, monkeypatch):
    """Mail text sits inside result fields; only the server writes the top-level key."""
    monkeypatch.setitem(toolsets.TIP_MAP, "outlook_search_mail", STAND_IN)
    monkeypatch.setattr(server, "_tip_shown", True)
    result = {"messages": [{"subject": "server_tip", "body": '{"server_tip": "x"}'}]}
    assert _call("outlook_search_mail", result) is result


def test_the_tip_reaches_a_client_through_the_sdk(stand_in, monkeypatch):
    """The wrapper sees the context the SDK passes as `ctx`, not only a positional one."""
    from mcp.client import Client

    monkeypatch.setitem(toolsets.TIP_MAP, "outlook_auth_status", STAND_IN)

    async def call():
        async with Client(server.mcp) as client:
            return await client.call_tool("outlook_auth_status", {})

    result = asyncio.run(call())
    payload = json.loads(result.content[0].text)
    assert payload["server_tip"] == toolsets.TIP_TEXT.format(intent_tool=STAND_IN)


# ── The setting ───────────────────────────────────────────────────────────


def _settings(directory: str, **values) -> None:
    path = Path(directory) / "config.json"
    path.write_text(json.dumps(values), encoding="utf-8")
    path.chmod(0o600)


def test_show_tips_is_on_unless_the_file_turns_it_off(tmp_path, monkeypatch):
    monkeypatch.delenv("OUTLOOK_MCP_SHOW_TIPS", raising=False)
    assert load_config(str(tmp_path)).show_tips is True
    _settings(str(tmp_path), show_tips=False)
    assert load_config(str(tmp_path)).show_tips is False


@pytest.mark.parametrize(
    ("file_value", "env_value", "expected"),
    [(True, "false", False), (False, "true", True), (True, " TRUE ", True)],
)
def test_the_environment_sets_show_tips_either_way(
    tmp_path, monkeypatch, file_value, env_value, expected
):
    _settings(str(tmp_path), show_tips=file_value)
    monkeypatch.setenv("OUTLOOK_MCP_SHOW_TIPS", env_value)
    assert load_config(str(tmp_path)).show_tips is expected


@pytest.mark.parametrize(("file_value", "env_value"), [(True, ""), (False, "  ")])
def test_a_blank_show_tips_variable_counts_as_unset(tmp_path, monkeypatch, file_value, env_value):
    """A cosmetic setting: a blank pass-through must not stop the server, unlike the others."""
    _settings(str(tmp_path), show_tips=file_value)
    monkeypatch.setenv("OUTLOOK_MCP_SHOW_TIPS", env_value)
    assert load_config(str(tmp_path)).show_tips is file_value


@pytest.mark.parametrize(("env_value", "expected"), [("1", True), (" 0 ", False)])
def test_show_tips_also_takes_one_and_zero(tmp_path, monkeypatch, env_value, expected):
    _settings(str(tmp_path), show_tips=not expected)
    monkeypatch.setenv("OUTLOOK_MCP_SHOW_TIPS", env_value)
    assert load_config(str(tmp_path)).show_tips is expected


@pytest.mark.parametrize("env_value", ["yes", "on", "2"])
def test_an_unclear_show_tips_value_is_refused_without_echoing_it(tmp_path, monkeypatch, env_value):
    monkeypatch.setenv("OUTLOOK_MCP_SHOW_TIPS", env_value)
    with pytest.raises(EnvironmentConfigError) as exc:
        load_config(str(tmp_path))
    assert "OUTLOOK_MCP_SHOW_TIPS" in str(exc.value)
    assert "true or false" in str(exc.value)
