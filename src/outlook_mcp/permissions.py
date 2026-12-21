"""Granular permission control for outlook-mcp write operations.

Each write tool is tagged with one of the categories defined below. At call
time, `check_permission` consults the active Config:

- If `read_only=True`, every write is blocked with `ReadOnlyError`.
- If `allow_categories` is an empty list, the server is "fully open" and all
  categories are permitted (legacy behavior).
- If `allow_categories` is non-empty, only tools whose category appears in the
  list are permitted; everything else raises `PermissionDeniedError`.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from typing import TYPE_CHECKING, Any

from outlook_mcp.errors import PermissionDeniedError, ReadOnlyError

if TYPE_CHECKING:
    from outlook_mcp.config import Config

# ---------------------------------------------------------------------------
# Category constants
# ---------------------------------------------------------------------------

CATEGORY_MAIL_SEND = "mail_send"
CATEGORY_MAIL_DRAFTS = "mail_drafts"
CATEGORY_MAIL_TRIAGE = "mail_triage"
CATEGORY_MAIL_FOLDERS = "mail_folders"
CATEGORY_MAIL_RULES = "mail_rules"
CATEGORY_CALENDAR_WRITE = "calendar_write"
CATEGORY_CONTACTS_WRITE = "contacts_write"
CATEGORY_TODO_WRITE = "todo_write"

VALID_CATEGORIES: set[str] = {
    CATEGORY_MAIL_SEND,
    CATEGORY_MAIL_DRAFTS,
    CATEGORY_MAIL_TRIAGE,
    CATEGORY_MAIL_FOLDERS,
    CATEGORY_MAIL_RULES,
    CATEGORY_CALENDAR_WRITE,
    CATEGORY_CONTACTS_WRITE,
    CATEGORY_TODO_WRITE,
}


def check_permission(config: Config, category: str, tool_name: str) -> None:
    """Enforce permission policy for a write tool.

    Raises:
        ReadOnlyError: if the server is in read-only mode.
        PermissionDeniedError: if `allow_categories` is a non-empty whitelist
            that does not include `category`.

    Returns:
        None if the call is permitted.
    """
    if config.read_only:
        raise ReadOnlyError(tool_name)

    # Empty list = fully open (legacy behavior, no whitelist).
    if not config.allow_categories:
        return None

    if category not in config.allow_categories:
        raise PermissionDeniedError(tool_name, category)

    return None


def missing_categories(config: Config, needs: Iterable[Mapping[str, Any]]) -> list[dict]:
    """The needs whose category ``allow_categories`` withholds, without raising.

    For the intent plan tools, which never gate (intent contracts §9.1): a plan whose
    needs are withheld comes back for review only, not stored (§5.8). Each need is a
    ``{category, doing, emails}`` dict; ``read_only`` is the caller's separate check.
    An empty ``allow_categories`` withholds nothing.
    """
    if not config.allow_categories:
        return []
    return [dict(need) for need in needs if need["category"] not in config.allow_categories]


def mail_send_withheld(config: Config) -> bool:
    """True when a whitelist is in force and ``mail_send`` is not on it."""
    return bool(config.allow_categories) and CATEGORY_MAIL_SEND not in config.allow_categories


def check_sends_mail(
    config: Config,
    tool_name: str,
    doing: str,
    *,
    emails: bool | None = True,
    instead: str | None = None,
) -> None:
    """Enforce ``mail_send`` on a write that emails other people as a side effect.

    A tool's own category covers what it is named for. An invitation, a changed
    or cancelled meeting and an RSVP are also emails, sent by Exchange to other
    people in the user's name, whether or not they carry text the agent wrote
    (#279), and that is the thing ``mail_send`` exists to gate. Called *after*
    the tool's own ``check_permission``, for the part of the call that sends;
    ``doing`` names that part for the refusal, and ``instead`` is a sentence
    naming the call that sends nothing, when there is one.

    ``emails=False`` is for a write that sends nothing but shows its content to
    someone else, such as one into a calendar or list another person owns: the
    same gate, with a refusal that says the owner will see it. ``emails=None``
    is for a write that can't be told to send nothing.

    Raises:
        ReadOnlyError: if the server is in read-only mode.
        PermissionDeniedError: if ``allow_categories`` is a non-empty whitelist
            without ``mail_send``.
    """
    if config.read_only:
        raise ReadOnlyError(tool_name)
    if mail_send_withheld(config):
        raise PermissionDeniedError(
            tool_name, CATEGORY_MAIL_SEND, doing=doing, emails=emails, instead=instead
        )
    return None
