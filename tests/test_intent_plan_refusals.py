"""The plan and receipt refusals (intent contracts §11.1): each code, and its text.

A refusal is an anticipated failure: its text must reach the model whole, say
that nothing was done, and say what to do instead. None of them names a setting,
so none needs the leave-it-to-the-user sentence, and none may give a recipe.
"""

import pytest
from mcp.client import Client
from mcp.server.mcpserver import MCPServer
from mcp.server.mcpserver.exceptions import ToolError

from outlook_mcp.errors import (
    PLAN_REFUSAL_CODES,
    OutlookMCPError,
    PlanRefusedError,
    ReceiptError,
)
from outlook_mcp.server import _wrap_tool_errors

FIELDS = {
    "plan_expired": {"at": "14:15 UTC", "plan_tool": "outlook_tidy"},
    "plan_finished": {"at": "14:15 UTC"},
    "plan_too_large": {"limit": "64 KiB"},
    "plan_summary_mismatch": {"line": 2, "expected": "«Move 3 messages to Archive»"},
    "plan_wrong_tool": {"effect": "changes only your own mailbox, once", "tool": "outlook_x"},
    "plan_changed": {"changes": "AAMk1: the attendees changed"},
}


def _refusal(code: str) -> PlanRefusedError:
    return PlanRefusedError(code, **FIELDS.get(code, {}))


def test_the_codes_are_the_contracts_plus_the_integrity_check():
    assert PLAN_REFUSAL_CODES == {
        "plan_unknown",
        "plan_expired",
        "plan_finished",
        "plan_running",
        "plan_account",
        "plan_too_large",
        "plan_summary_mismatch",
        "plan_store_full",
        "plan_evicted",
        "plan_wrong_tool",
        "plan_changed",
        "plan_integrity",
    }


@pytest.mark.parametrize("code", sorted(PLAN_REFUSAL_CODES))
def test_each_refusal_is_an_anticipated_failure_with_its_code(code):
    error = _refusal(code)
    assert isinstance(error, OutlookMCPError)
    assert isinstance(error, ToolError)
    assert error.code == code


@pytest.mark.parametrize(
    "code", sorted(PLAN_REFUSAL_CODES - {"plan_too_large", "plan_store_full", "plan_running"})
)
def test_a_refused_act_call_says_nothing_was_done(code):
    assert "Nothing was done." in str(_refusal(code))


def test_an_unknown_code_is_a_bug():
    with pytest.raises(ValueError):
        PlanRefusedError("plan_maybe")


def test_the_summary_mismatch_names_the_line_and_the_way_out():
    text = str(_refusal("plan_summary_mismatch"))
    assert text.startswith("Line 2 of the summary doesn't match what this plan does")
    assert "«Move 3 messages to Archive»" in text
    assert text.endswith("Pass the plan's `says` lines unchanged as `summary`.")


def test_the_wrong_tool_names_the_right_one():
    assert "carry it out with outlook_x" in str(_refusal("plan_wrong_tool"))


def test_a_missing_field_is_a_bug_not_a_blank():
    with pytest.raises(KeyError):
        PlanRefusedError("plan_wrong_tool")


def test_field_text_is_sanitized_and_cut():
    text = str(PlanRefusedError("plan_changed", changes="a\x1b[31m\nb" + "x" * 2000))
    assert "\x1b" not in text and "\n" not in text
    assert len(text) < 800


@pytest.mark.parametrize(
    ("code", "fragment"),
    [
        ("ref_literal", "Pass the receipt object itself"),
        ("receipt_invalid", "op 3 has an unknown shape"),
        ("receipt_account", "different sign-in"),
        # A private tool refuses a write whose receipt it can't make (review of #298, M1).
        ("receipt_unmade", "Nothing was written"),
    ],
)
def test_receipt_refusals(code, fragment):
    error = ReceiptError(code, "op 3 has an unknown shape")
    assert isinstance(error, OutlookMCPError)
    assert error.code == code
    assert fragment in str(error)


def test_an_unknown_receipt_code_is_a_bug():
    with pytest.raises(ValueError):
        ReceiptError("receipt_maybe")


@pytest.mark.asyncio
@pytest.mark.parametrize("code", sorted(PLAN_REFUSAL_CODES))
async def test_the_text_reaches_the_client(code):
    server = MCPServer("plan-refusal-guard", version="0")

    @server.tool()
    @_wrap_tool_errors
    async def failing_tool() -> dict:
        raise _refusal(code)

    async with Client(server) as client:
        result = await client.call_tool("failing_tool", {})

    assert result.is_error is True
    assert result.content[0].text.endswith(str(_refusal(code)))
