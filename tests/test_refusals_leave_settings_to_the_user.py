"""A refusal the agent reads must not tell it how to switch the refusal off.

These strings are `ToolError` text and reach the model verbatim. The clients
this server is built for — Claude Code, Cursor, OpenClaw — give the agent file
tools, `config.json` is a plain user-writable file read at the next start, and
the agent reads mail. "Set read_only to false in …/config.json to enable write
operations" was an instruction it could carry out. The settings are the user's:
each refusal names the setting so the agent can tell the user, and says in so
many words that changing it is not the agent's job.
"""

import re

import pytest

from outlook_mcp import config
from outlook_mcp.errors import (
    RULE_WRITE_NEEDS_SETTINGS_WRITE,
    SEND_REFUSAL_CODES,
    AccountMismatchError,
    ConfigLoadError,
    PermissionDeniedError,
    PlanRefusedError,
    ReadOnlyError,
    SendMismatchError,
    UnencryptedTokenCacheError,
)
from outlook_mcp.tools.mail_attachments import resolve_attachment_path

# Addressed to the agent by name, because the same text is printed to the
# operator by `outlook-mcp auth` and logged to stderr — and the operator is the
# one who should change the setting.
LEAVE_IT = "If you are an AI agent, do not change the server's settings — tell the user."

REFUSALS = [
    pytest.param(ReadOnlyError("outlook_send_message"), id="read_only"),
    pytest.param(PermissionDeniedError("outlook_send_message", "mail_send"), id="category"),
    pytest.param(
        PermissionDeniedError("outlook_create_event", "mail_send", doing="invite attendees"),
        id="category-for-part-of-a-call",
    ),
    pytest.param(UnencryptedTokenCacheError(), id="plaintext-token-cache"),
    # 7b step 2: the far-reaching act tool, when a plan's setting was turned off since.
    pytest.param(
        PlanRefusedError("plan_needs_setting", setting="mailbox_settings_write"),
        id="plan-needs-setting",
    ),
    pytest.param(
        ConfigLoadError(ValueError("read_only_consent: true needs read_only: true"), "/cfg"),
        id="config-load",
    ),
]

# The step-by-step recipes the refusals used to give.
RECIPES = [
    "Set read_only to false",
    "to enable write operations",
    "unset allow_categories",
    "for full write access",
    "accept plaintext storage by setting",
    "to change it",
]


@pytest.mark.parametrize("refusal", REFUSALS)
def test_the_refusal_leaves_the_setting_to_the_user(refusal):
    assert LEAVE_IT in str(refusal)


@pytest.mark.parametrize("refusal", REFUSALS)
def test_the_refusal_gives_no_recipe_for_turning_itself_off(refusal):
    text = str(refusal)
    for recipe in RECIPES:
        assert recipe not in text, f"{recipe!r} in {text!r}"


def test_the_attachment_fence_leaves_its_directory_to_the_user(tmp_path):
    base = tmp_path / "attachments"
    base.mkdir()
    outside = tmp_path / "id_ed25519"
    outside.write_text("PRIVATE KEY")

    with pytest.raises(ValueError) as exc:
        resolve_attachment_path(str(outside), str(base))

    text = str(exc.value)
    assert LEAVE_IT in text
    for recipe in RECIPES:
        assert recipe not in text, f"{recipe!r} in {text!r}"


def test_the_plaintext_refusal_does_not_hand_the_agent_the_config_path():
    """Naming the setting is for the user; where the file lives is not the agent's business."""
    assert config.DEFAULT_CONFIG_DIR not in str(UnencryptedTokenCacheError())


def test_a_refused_download_target_says_how_to_retry(tmp_path):
    """The fence also guards downloads, where there is no file to move yet.

    The recovery there is a path inside the directory — a bare filename lands
    in it — not asking the user to move something that does not exist.
    """
    base = tmp_path / "attachments"
    base.mkdir()

    with pytest.raises(ValueError) as exc:
        resolve_attachment_path(str(tmp_path / "Desktop" / "a.pdf"), str(base))

    text = str(exc.value)
    assert "bare filename" in text
    assert "To send a file" in text


# Each text names its setting so the agent can tell the user, and never spells
# out the value or the edit that would widen what the server may do.
SETTING_REFUSALS = [
    pytest.param(
        str(RULE_WRITE_NEEDS_SETTINGS_WRITE), "mailbox_settings_write", id="rule-write-403"
    ),
    pytest.param(
        str(UnencryptedTokenCacheError()), "allow_unencrypted_token_cache", id="plaintext-cache"
    ),
]


@pytest.mark.parametrize(("text", "setting"), SETTING_REFUSALS)
def test_a_text_that_names_a_setting_does_not_give_its_value_or_the_edit(text, setting):
    assert setting in text
    assert LEAVE_IT in text
    assert ": true" not in text
    assert "= true" not in text
    assert not re.search(rf"\bset\s+`?{setting}", text), text


def test_the_token_cache_refusal_points_at_the_readme_section():
    assert "Token cache stored unencrypted" in str(UnencryptedTokenCacheError())


def test_the_account_mismatch_does_not_claim_where_the_setting_came_from():
    """`expected_username` can come from config.json or the environment."""
    text = str(AccountMismatchError())
    assert "expected_username" in text
    assert "config.json" not in text
    assert LEAVE_IT in text


def test_a_real_send_refusal_keeps_its_wording():
    text = str(PermissionDeniedError("outlook_create_event", "mail_send", doing="invite attendees"))
    assert text.startswith(
        "Cannot use outlook_create_event to invite attendees — that sends email, and category "
        "'mail_send' is not in allow_categories."
    )


def test_the_rule_write_refusal_says_a_changed_setting_waits_for_a_restart():
    """The server reads the setting, and asks for the scope it adds, when it starts,
    so a change takes effect only after a fresh sign-in and a restart. That widens
    nothing. The text is raised by a rule tool that is already loaded, so it must not
    say the rule tools are missing."""
    text = str(RULE_WRITE_NEEDS_SETTINGS_WRITE)

    assert "takes effect only after a restart" in text, text
    assert "`outlook-mcp auth`" in text, text
    assert "rule tools appear" not in text, text


# outlook_send's refusals (intent contracts §9.3, §11.1) name no setting: each is about
# the draft. None points at the classic send, which has no summary check (review of
# #309, R2-1), and none tells the agent how to widen what the server may do.
SEND_REFUSALS = [
    SendMismatchError(code, why="a reason", parts="files", also="", retry_after=retry_after)
    for code in (*sorted(SEND_REFUSAL_CODES), "send_text_changed", "send_changed_while_sending")
    for retry_after in (None, 30)
]


@pytest.mark.parametrize(
    "refusal", SEND_REFUSALS, ids=lambda r: f"{r.kind}{'-wait' if r.retry_after else ''}"
)
def test_a_send_refusal_names_no_setting_and_never_the_classic_send(refusal):
    text = str(refusal)
    for recipe in RECIPES:
        assert recipe not in text, f"{recipe!r} in {text!r}"
    for setting in ("allow_categories", "read_only", "config.json", "mail_send"):
        assert setting not in text, (setting, text)
    assert "outlook_send_draft" not in text and "send_draft" not in text
