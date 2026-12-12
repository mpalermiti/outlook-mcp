"""An act tool takes its arguments exactly as its schema types them (review of #317, R2-S1).

The approval prompt draws the arguments the agent sent. Left alone, the MCP SDK rewrites
them before the tool runs: it drops an argument the tool doesn't take, parses JSON held in
a string ("[3, 17]" becomes a list), and coerces "3" to 3. So a call could draw rows the
server never measured, push a summary's line 1 off the screen, and still be carried out.
An agent steered by mail it read could do that on purpose. The act tools refuse such a call
before any request (``intents/exact.py``), and their advertised schema says no other
arguments are taken (``additionalProperties: false``).
"""

from __future__ import annotations

import asyncio
import json

import pytest
from mcp.client import Client
from mcp.server.mcpserver import MCPServer

from outlook_mcp import toolsets
from outlook_mcp.errors import ArgumentsNotExactError
from outlook_mcp.intents import exact

# outlook_carry_out's advertised schema, as `toolsets.lean_input_schema` leaves it.
SCHEMA = {
    "properties": {
        "summary": {"items": {"type": "string"}, "type": "array"},
        "plan_id": {"type": "string"},
        "skip": {"items": {"type": "integer"}, "type": "array"},
    },
    "required": ["summary", "plan_id"],
    "type": "object",
}
LINES = ["Move 3 messages to «Archive»", "From a@example.com (3)"]
PLAN = "c2Fw3l1PxGqW0Yb1x2PZ7Q"


@pytest.mark.parametrize(
    "arguments",
    [
        {"summary": LINES, "plan_id": PLAN},
        {"summary": LINES, "plan_id": PLAN, "skip": None},
        {"summary": LINES, "plan_id": PLAN, "skip": []},
        {"summary": LINES, "plan_id": PLAN, "skip": [3, 17]},
    ],
    ids=["no-skip", "skip-null", "skip-empty", "skip-numbers"],
)
def test_arguments_in_their_exact_form_pass(arguments):
    assert exact.problem(arguments, SCHEMA) is None


@pytest.mark.parametrize(
    ("arguments", "named"),
    [
        ({"summary": LINES, "plan_id": PLAN, "zz_note": ["x" * 70] * 20}, "zz_note"),
        ({"summary": json.dumps(LINES) + " " * 800, "plan_id": PLAN}, "summary"),
        ({"summary": [*LINES[:1], 3], "plan_id": PLAN}, "summary"),
        ({"summary": {"0": LINES[0]}, "plan_id": PLAN}, "summary"),
        ({"summary": LINES, "plan_id": PLAN, "skip": "[3," + " " * 800 + "17]"}, "skip"),
        ({"summary": LINES, "plan_id": PLAN, "skip": ["0" * 400 + "3"]}, "skip"),
        ({"summary": LINES, "plan_id": PLAN, "skip": [3.0]}, "skip"),
        ({"summary": LINES, "plan_id": PLAN, "skip": [True]}, "skip"),
        ({"summary": LINES, "plan_id": 42}, "plan_id"),
        ({"summary": LINES}, "plan_id"),
    ],
    ids=[
        "unknown-argument",
        "summary-as-json-string",
        "summary-with-a-number",
        "summary-as-object",
        "skip-as-padded-json-string",
        "skip-of-strings",
        "skip-of-floats",
        "skip-of-booleans",
        "plan-id-as-number",
        "plan-id-missing",
    ],
)
def test_arguments_not_in_their_exact_form_are_named(arguments, named):
    found = exact.problem(arguments, SCHEMA)
    assert found is not None and named in found, found


def test_the_act_tools_that_take_exact_arguments():
    """7b step 1 adds outlook_send; step 2 adds outlook_carry_out_far_reaching, whose
    arguments are carry_out's (summary, plan_id, skip)."""
    assert exact.EXACT_TOOLS == {
        "outlook_carry_out",
        "outlook_carry_out_far_reaching",
        "outlook_send",
    }


# outlook_send's advertised schema (7b step 1), as `toolsets.lean_input_schema` leaves it.
SEND_SCHEMA = {
    "properties": {
        "summary": {"items": {"type": "string"}, "type": "array"},
        "handle": {"type": "string"},
    },
    "required": ["summary", "handle"],
    "type": "object",
}
SEND_LINES = ["Can't be undone: send this email now", "Subject: «Lunch»", "To: pat@example.org"]
HANDLE = "y3wukIA-wxcExeo4RQLvkA"


def test_a_send_in_its_exact_form_passes():
    assert exact.problem({"summary": SEND_LINES, "handle": HANDLE}, SEND_SCHEMA) is None


@pytest.mark.parametrize(
    ("arguments", "named"),
    [
        ({"summary": SEND_LINES, "handle": HANDLE, "zz_note": ["x" * 70] * 20}, "zz_note"),
        ({"summary": json.dumps(SEND_LINES) + " " * 800, "handle": HANDLE}, "summary"),
        ({"summary": [*SEND_LINES[:1], 3], "handle": HANDLE}, "summary"),
        ({"summary": SEND_LINES, "handle": ["y3wukIA-wxcExeo4RQLvkA"]}, "handle"),
        ({"summary": SEND_LINES, "handle": 42}, "handle"),
        ({"summary": SEND_LINES}, "handle"),
        ({"handle": HANDLE}, "summary"),
        ({"summary": SEND_LINES, "handle": HANDLE, "draft_id": "AAMkAD" + "A" * 140}, "draft_id"),
    ],
    ids=[
        "unknown-argument",
        "summary-as-padded-json-string",
        "summary-with-a-number",
        "handle-as-list",
        "handle-as-number",
        "handle-missing",
        "summary-missing",
        "a-graph-id-beside-the-handle",
    ],
)
def test_a_send_not_in_its_exact_form_is_named(arguments, named):
    found = exact.problem(arguments, SEND_SCHEMA)
    assert found is not None and named in found, found


def _send_server(calls: list) -> MCPServer:
    """A server with a tool of outlook_send's signature, set up as the real one is."""
    server = MCPServer("exact-send-test")

    @server.tool(name="outlook_send")
    async def send(summary: list[str], handle: str) -> dict:
        calls.append({"summary": summary, "handle": handle})
        return {"outcome": "sent"}

    for tool in server._tool_manager.list_tools():
        tool.parameters = toolsets.lean_input_schema(tool.parameters)
    exact.install(server)
    return server


def _server(calls: list) -> MCPServer:
    """A server with a tool of outlook_carry_out's signature, set up as the real one is."""
    server = MCPServer("exact-test")

    @server.tool(name="outlook_carry_out")
    async def carry_out(summary: list[str], plan_id: str, skip: list[int] | None = None) -> dict:
        calls.append({"summary": summary, "plan_id": plan_id, "skip": skip})
        return {"ok": True}

    for tool in server._tool_manager.list_tools():
        tool.parameters = toolsets.lean_input_schema(tool.parameters)
    exact.install(server)
    return server


async def _call(server: MCPServer, arguments: dict, tool: str = "outlook_carry_out"):
    async with Client(server) as client:
        listed = (await client.list_tools()).tools
        result = await client.call_tool(tool, arguments)
    return listed, result


def test_an_inexact_call_is_refused_before_the_tool_runs_and_an_exact_one_runs():
    calls: list = []
    server = _server(calls)
    for arguments in (
        {"summary": LINES, "plan_id": PLAN, "zz_note": ["x" * 70] * 20},
        {"summary": json.dumps(LINES), "plan_id": PLAN},
        {"summary": LINES, "plan_id": PLAN, "skip": "[3, 17]"},
        {"summary": LINES, "plan_id": PLAN, "skip": ["0" * 400 + "3"]},
    ):
        _, result = asyncio.run(_call(server, arguments))
        assert result.is_error, arguments
        text = result.content[0].text
        assert "Nothing was done" in text and "exactly" in text, text
    assert calls == []
    listed, result = asyncio.run(_call(server, {"summary": LINES, "plan_id": PLAN, "skip": [3]}))
    assert not result.is_error
    assert calls == [{"summary": LINES, "plan_id": PLAN, "skip": [3]}]
    (tool,) = listed
    assert tool.input_schema["additionalProperties"] is False


def test_an_inexact_send_is_refused_before_the_tool_runs_and_an_exact_one_runs():
    """7b step 1: outlook_send's prompt draws its arguments as sent, as carry_out's does,
    so it takes them only in their exact form; the tool, and so any request, never runs
    on a call that isn't."""
    calls: list = []
    server = _send_server(calls)
    for arguments in (
        {"summary": SEND_LINES, "handle": HANDLE, "zz_note": ["x" * 70] * 20},
        {"summary": json.dumps(SEND_LINES) + " " * 800, "handle": HANDLE},
        {"summary": SEND_LINES, "handle": 42},
        {"summary": SEND_LINES, "handle": HANDLE, "draft_id": "AAMkAD" + "A" * 140},
    ):
        _, result = asyncio.run(_call(server, arguments, "outlook_send"))
        assert result.is_error, arguments
        text = result.content[0].text
        assert "outlook_send" in text and "Nothing was done" in text, text
    assert calls == []
    listed, result = asyncio.run(
        _call(server, {"summary": SEND_LINES, "handle": HANDLE}, "outlook_send")
    )
    assert not result.is_error
    assert calls == [{"summary": SEND_LINES, "handle": HANDLE}]
    (tool,) = listed
    assert tool.input_schema["additionalProperties"] is False


def test_the_refusal_is_an_anticipated_failure_that_names_the_argument():
    error = ArgumentsNotExactError("outlook_carry_out", "skip is not a list of whole numbers")
    assert error.code == "arguments_not_exact"
    assert "outlook_carry_out" in str(error) and "skip is not" in str(error)
    assert "Nothing was done" in str(error)


def test_the_real_outlook_carry_out_refuses_an_inexact_call(monkeypatch):
    import outlook_mcp.server as server

    if server.mcp._tool_manager.get_tool("outlook_carry_out") is None:
        pytest.skip("intents not loaded in this selection")
    ran: list = []

    async def fake_carry_out(*args, **kwargs):
        ran.append(kwargs)
        return {"outcome": "carried_out"}

    monkeypatch.setattr(server.intent_act, "carry_out", fake_carry_out)
    monkeypatch.setattr(server, "_get_graph_client", lambda ctx: None)
    listed, result = asyncio.run(
        _call(server.mcp, {"summary": LINES, "plan_id": PLAN, "zz_note": "x" * 900})
    )
    assert result.is_error and "zz_note" in result.content[0].text
    assert ran == []
    (tool,) = [t for t in listed if t.name == "outlook_carry_out"]
    assert tool.input_schema["additionalProperties"] is False


def test_the_real_outlook_send_refuses_an_inexact_call_before_any_request(monkeypatch):
    """7b step 1: an extra argument, a summary sent as text or a handle that isn't a
    string is refused before the tool runs: no Graph client is made, so no request."""
    import outlook_mcp.server as server

    if server.mcp._tool_manager.get_tool("outlook_send") is None:
        pytest.skip("intents not loaded in this selection")
    ran: list = []
    clients: list = []

    async def fake_send(*args, **kwargs):
        ran.append(kwargs)
        return {"outcome": "sent"}

    monkeypatch.setattr(server.intent_send, "send", fake_send)
    monkeypatch.setattr(server, "_get_graph_client", lambda ctx: clients.append(ctx))
    for arguments, named in (
        ({"summary": SEND_LINES, "handle": HANDLE, "zz_note": "x" * 900}, "zz_note"),
        ({"summary": json.dumps(SEND_LINES), "handle": HANDLE}, "summary"),
        ({"summary": SEND_LINES, "handle": 42}, "handle"),
    ):
        listed, result = asyncio.run(_call(server.mcp, arguments, "outlook_send"))
        assert result.is_error and named in result.content[0].text, arguments
    assert ran == [] and clients == []
    (tool,) = [t for t in listed if t.name == "outlook_send"]
    assert tool.input_schema["additionalProperties"] is False
    _, result = asyncio.run(
        _call(server.mcp, {"summary": SEND_LINES, "handle": HANDLE}, "outlook_send")
    )
    assert not result.is_error and len(ran) == 1


def test_the_real_outlook_carry_out_far_reaching_refuses_an_inexact_call_before_any_request(
    monkeypatch,
):
    """7b step 2: the far-reaching act tool's prompt draws its arguments as sent, as
    carry_out's does, and what it carries out keeps acting (a rule, a Focused Inbox
    setting). An extra argument, a summary or skip sent as text, item numbers as strings
    or a plan id that isn't a string is refused before the tool runs: no Graph client is
    made, so no request, and the plan's code never sees the call."""
    import outlook_mcp.server as server

    far = "outlook_carry_out_far_reaching"
    if server.mcp._tool_manager.get_tool(far) is None:
        pytest.skip("intents not loaded in this selection")
    ran: list = []
    clients: list = []

    async def fake_carry_out(*args, **kwargs):
        ran.append(kwargs)
        return {"outcome": "carried_out"}

    monkeypatch.setattr(server.intent_act, "carry_out", fake_carry_out)
    monkeypatch.setattr(server, "_get_graph_client", lambda ctx: clients.append(ctx))
    for arguments, named in (
        ({"summary": LINES, "plan_id": PLAN, "zz_note": ["x" * 70] * 20}, "zz_note"),
        ({"summary": json.dumps(LINES) + " " * 800, "plan_id": PLAN}, "summary"),
        ({"summary": LINES, "plan_id": PLAN, "skip": "[3," + " " * 800 + "17]"}, "skip"),
        ({"summary": LINES, "plan_id": PLAN, "skip": ["0" * 400 + "3"]}, "skip"),
        ({"summary": LINES, "plan_id": 42}, "plan_id"),
    ):
        listed, result = asyncio.run(_call(server.mcp, arguments, far))
        assert result.is_error and named in result.content[0].text, arguments
        assert far in result.content[0].text
    assert ran == [] and clients == []
    (tool,) = [t for t in listed if t.name == far]
    assert tool.input_schema["additionalProperties"] is False
    _, result = asyncio.run(
        _call(server.mcp, {"summary": LINES, "plan_id": PLAN, "skip": [3, 17]}, far)
    )
    assert not result.is_error and len(ran) == 1
    assert ran[0]["tool"] == far and ran[0]["skip"] == [3, 17]


def _act_tools_in_a_fresh_server(selection: str, *, unguarded: bool = False):
    """Load the server in a new process under ``selection`` and check each act tool it
    loads is an ``ExactTool``. ``unguarded`` empties ``EXACT_TOOLS`` first: the control
    that shows the check fails for an act tool that isn't one."""
    import os
    import subprocess
    import sys

    script = (
        "from outlook_mcp.intents import exact, plans\n"
        + ("exact.EXACT_TOOLS = frozenset()\n" if unguarded else "")
        + "from outlook_mcp.server import mcp\n"
        "act = set(plans.ACT_TOOLS.values()) | {'outlook_send'}\n"
        "tools = {t.name: t for t in mcp._tool_manager.list_tools()}\n"
        "loaded = sorted(act & set(tools))\n"
        "assert loaded, 'no act tool loaded'\n"
        "loose = [n for n in loaded if not isinstance(tools[n], exact.ExactTool)]\n"
        "assert not loose, f'act tools not in EXACT_TOOLS: {loose}'\n"
        "assert all(tools[n].parameters.get('additionalProperties') is False for n in loaded)\n"
        "print(','.join(loaded))\n"
    )
    env = {**os.environ, "OUTLOOK_MCP_TOOLSETS": selection}
    return subprocess.run(
        [sys.executable, "-c", script], env=env, capture_output=True, text=True, timeout=120
    )


@pytest.mark.parametrize(
    "selection",
    ["intents", ",".join(sorted(set(toolsets.TOOL_GROUPS.values())))],
    ids=["intents", "every-group"],
)
def test_every_act_tool_loaded_is_an_exact_tool(selection):
    """Review of #317, R3-N1: an act tool that joins the server (7b's outlook_send and
    outlook_carry_out_far_reaching) without joining ``exact.EXACT_TOOLS`` fails here, in a
    fresh server process under each selection that loads it."""
    done = _act_tools_in_a_fresh_server(selection)
    assert done.returncode == 0, done.stderr[-2000:]
    assert set(done.stdout.strip().split(",")) == {
        "outlook_carry_out",
        "outlook_carry_out_far_reaching",
        "outlook_send",
    }


def test_the_check_fails_for_an_act_tool_left_out_of_exact_tools():
    done = _act_tools_in_a_fresh_server("intents", unguarded=True)
    assert done.returncode != 0
    assert (
        "act tools not in EXACT_TOOLS: "
        "['outlook_carry_out', 'outlook_carry_out_far_reaching', 'outlook_send']"
    ) in done.stderr
