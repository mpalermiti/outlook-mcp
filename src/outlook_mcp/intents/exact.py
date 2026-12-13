"""The act tools take their arguments exactly as their schema types them (review of #317, R2-S1).

The approval prompt draws the arguments the agent sent. The MCP SDK rewrites them before a
tool runs: it drops an argument the tool doesn't take, parses JSON held in a string (so
``"[3, 17]"`` padded with spaces becomes ``[3, 17]``), and coerces ``"3"`` to ``3``. Each of
those can draw rows the server never measured and push a summary's line 1 off an 80x24
screen, while the server still sees a valid call. An agent steered by mail it read could
do that on purpose to hide a plan's headline. So an act tool:

- refuses, before the SDK touches them and before any request, a call whose arguments
  aren't each a JSON value of exactly its schema's type, or that names an argument the
  schema doesn't (``ExactTool.run``, ``ArgumentsNotExactError``); an optional argument may
  be ``null``, as leaving it out;
- advertises ``additionalProperties: false``, so its schema says so too.

The types are read from the tool's own advertised schema, so a tool that takes other
arguments (7b's ``outlook_send``) or the same ones (``outlook_carry_out_far_reaching``)
only joins ``EXACT_TOOLS``. What a value may then hold (a summary line, an item number, a handle) is
the tool's own check, after this one.
"""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any

from mcp.server.mcpserver.tools.base import Tool

from outlook_mcp.errors import ArgumentsNotExactError

# The act tools: what they do is what the person approves on the prompt. outlook_send
# joined in 7b step 1 (its summary and handle), outlook_carry_out_far_reaching in step 2
# (carry_out's summary, plan_id and skip; what it carries out keeps acting).
EXACT_TOOLS = frozenset({"outlook_carry_out", "outlook_carry_out_far_reaching", "outlook_send"})

_PLURAL = {"string": "strings", "integer": "whole numbers", "number": "numbers"}
_SINGULAR = {
    "string": "a string",
    "integer": "a whole number",
    "number": "a number",
    "boolean": "true or false",
    "object": "an object",
}


def _matches(value: object, schema: Mapping[str, Any]) -> bool:
    """Whether a JSON value is exactly of ``schema``'s type: no text standing for a list
    or a number, no true standing for 1, no 3.0 for 3."""
    if "anyOf" in schema:
        return any(_matches(value, branch) for branch in schema["anyOf"])
    kind = schema.get("type")
    if kind == "string":
        return isinstance(value, str)
    if kind == "integer":
        return isinstance(value, int) and not isinstance(value, bool)
    if kind == "number":
        return isinstance(value, int | float) and not isinstance(value, bool)
    if kind == "boolean":
        return isinstance(value, bool)
    if kind == "null":
        return value is None
    if kind == "array":
        items = schema.get("items", {})
        return isinstance(value, list) and all(_matches(v, items) for v in value)
    if kind == "object":
        return isinstance(value, dict)
    return False  # a type this check doesn't know is never taken on trust


def _describe(schema: Mapping[str, Any]) -> str:
    kind = schema.get("type")
    if kind == "array":
        items = schema.get("items", {}).get("type")
        return f"a list of {_PLURAL.get(items, 'values')}"
    return _SINGULAR.get(kind, "of its schema's type")


def problem(arguments: Mapping[str, Any], schema: Mapping[str, Any]) -> str | None:
    """What is wrong with ``arguments`` as sent, in server words, or None when each is a
    JSON value of exactly its type and none is unknown."""
    properties = schema.get("properties", {})
    for name in arguments:
        if name not in properties:
            return f"{name} is not one of its arguments"
    for name in schema.get("required", []):
        if name not in arguments:
            return f"{name} is missing"
    for name, value in arguments.items():
        optional = name not in schema.get("required", [])
        if value is None and optional:
            continue
        if not _matches(value, properties[name]):
            left_out = ", or left out" if optional else ""
            return f"{name} must be {_describe(properties[name])}{left_out}"
    return None


class ExactTool(Tool):
    """A tool that refuses arguments not in their exact form before the SDK reads them."""

    async def run(self, arguments: dict[str, Any], context: Any, convert_result: bool = False):
        found = problem(arguments, self.parameters)
        if found is not None:
            raise ArgumentsNotExactError(self.name, found)
        return await super().run(arguments, context, convert_result=convert_result)


def install(mcp: Any, names: frozenset[str] | None = None) -> None:
    """Make each loaded tool in ``names`` (``EXACT_TOOLS`` when not given) an ``ExactTool``
    with ``additionalProperties: false``. Runs after ``toolsets.configure``, on the schema
    it leaves. ``test_every_act_tool_loaded_is_an_exact_tool`` fails for an act tool left
    out of ``EXACT_TOOLS``."""
    manager = mcp._tool_manager
    for name in EXACT_TOOLS if names is None else names:
        tool = manager._tools.get(name)
        if tool is None or isinstance(tool, ExactTool):
            continue
        fields = {field: getattr(tool, field) for field in Tool.model_fields}
        exact = ExactTool.model_construct(_fields_set=tool.model_fields_set, **fields)
        exact.parameters = {**tool.parameters, "additionalProperties": False}
        manager._tools[name] = exact
