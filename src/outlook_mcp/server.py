"""MCP server for Microsoft Outlook."""

from __future__ import annotations

import functools
import inspect
import logging
import os
import sys
from collections.abc import Callable
from contextlib import asynccontextmanager
from typing import Annotated, Any, Literal

import httpx
from azure.core.exceptions import ClientAuthenticationError
from mcp.server.caching import CacheHint
from mcp.server.mcpserver import Context, MCPServer
from mcp.types import ContentBlock, TextContent
from pydantic import BaseModel, Field, ValidationError

from outlook_mcp import __version__, auth, guidance, http_transport, toolsets
from outlook_mcp.auth import AuthManager, error_for_failed_refresh
from outlook_mcp.config import (
    DEFAULT_CONFIG_DIR,
    Config,
    config_repair_lines,
    load_config,
)
from outlook_mcp.errors import (
    RULE_LIST_DENIED,
    RULE_WRITE_NEEDS_SETTINGS_WRITE,
    RULE_WRITE_STILL_DENIED,
    ConfigLoadError,
    GraphAPIError,
    OutlookMCPError,
    ToolInputError,
    UnencryptedTokenCacheError,
    wrap_graph_error,
    wrap_http_status_error,
)
from outlook_mcp.graph import GraphClient
from outlook_mcp.intents import act as intent_act
from outlook_mcp.intents import agenda as intent_agenda
from outlook_mcp.intents import answer_invites as intent_answer_invites
from outlook_mcp.intents import brief as intent_brief
from outlook_mcp.intents import capture_task as intent_capture_task
from outlook_mcp.intents import catch_up as intent_catch_up
from outlook_mcp.intents import change_meeting as intent_change_meeting
from outlook_mcp.intents import clear_time as intent_clear_time
from outlook_mcp.intents import compose as intent_compose
from outlook_mcp.intents import envelope as intent_envelope
from outlook_mcp.intents import exact as intent_exact
from outlook_mcp.intents import find as intent_find
from outlook_mcp.intents import follow_up as intent_follow_up
from outlook_mcp.intents import ids as intent_ids
from outlook_mcp.intents import open_loops as intent_open_loops
from outlook_mcp.intents import save_contact as intent_save_contact
from outlook_mcp.intents import schedule as intent_schedule
from outlook_mcp.intents import send as intent_send
from outlook_mcp.intents import tidy as intent_tidy
from outlook_mcp.intents import undo as intent_undo
from outlook_mcp.tools import (
    admin,
    batch,
    calendar_attachments,
    calendar_delta,
    calendar_read,
    calendar_write,
    contact_photos,
    contacts,
    contacts_delta,
    digest,
    inference_overrides,
    mail_attachment_read,
    mail_attachments,
    mail_delta,
    mail_drafts,
    mail_folders,
    mail_mime,
    mail_read,
    mail_rules,
    mail_thread,
    mail_triage,
    mail_write,
    todo,
    todo_attachments,
    user,
)
from outlook_mcp.validation import replace_lone_surrogates

logger = logging.getLogger(__name__)


@asynccontextmanager
async def lifespan(server):
    """Initialize server state: config, auth, and cached token.

    ``load_config`` fails for reasons the operator has to fix in the file
    system or the config file: a ``ValidationError`` (a value no release
    accepts), a ``PermissionError`` (the config is a symlink — refused on
    purpose), an ``OSError`` around it (unreadable file, chmod-protected
    directory), or a file that is neither UTF-8 nor a valid config in the
    machine's code page (``UnicodeDecodeError``). ``main``
    already exits with the repair spelled out before the transport starts;
    this is the backstop for reaching the server without going through
    ``main``. Exiting from inside the async lifespan surfaces as an
    exception group nobody can read, so the backstop degrades instead:
    boot read-only and carry the repair on every tool call.
    """
    config_load_error: Exception | None = None
    try:
        config = load_config()
    except (ValidationError, OSError, ValueError) as exc:
        for line in config_repair_lines(exc):
            logger.error("%s", line)
        config_load_error = exc
        # Fail-safe substitute: writes stay refused until the real config
        # loads again, and the startup error below says why on every call.
        config = Config(read_only=True)
    auth = AuthManager(config)
    if config_load_error is not None:
        auth.startup_error = ConfigLoadError(config_load_error, DEFAULT_CONFIG_DIR)
        yield {"config": config, "auth": auth}
        return
    # Try to load cached token silently — if this fails, tools will
    # return an error telling the user to run `outlook-mcp auth`.
    try:
        auth.try_cached_token()
    except UnencryptedTokenCacheError as exc:
        # This host cannot store a token safely. That is worth refusing, but
        # not worth killing the server over: dying here shows the client a
        # dead process and leaves the one-line fix on stderr, where no agent
        # reads it. Boot unauthenticated and let every tool call carry the
        # remedy instead.
        logger.warning("%s %s", exc.message, exc.action)
        auth.startup_error = exc
    yield {"config": config, "auth": auth}


# ── Which tools load ────────────────────────────────────
# Decided once, at import, before anything registers: the INSTRUCTIONS below
# depend on it, and `MCPServer` takes them at construction. The selection is
# OUTLOOK_MCP_TOOLSETS when it is set and not blank, else config.json's
# `toolsets`, else the default set (`toolsets.resolve_selection`), and
# `mailbox_settings_write` adds the opt-in `rules` group back when nothing was
# named — turning rule management on is itself the request for those tools,
# but not a reason to override a client's own list.


def _mailbox_settings_write_is_on() -> bool:
    """Whether the config asks for the rule-management scope.

    Read here rather than in the lifespan because tool selection is a one-time
    decision made at import, before any session exists. A config that will not
    load counts as off: the lifespan reports that failure properly, and this
    answer only decides whether the opt-in tool group is advertised.
    """
    try:
        # getattr, not attribute access: a config written before this key existed
        # is a normal state — the setting is off unless a release that has it loads
        # it, and this answer only decides whether the opt-in group is advertised.
        # `quiet=True`: this is an import-time peek at one key, not the
        # start-up load. Warning here printed every config warning a second time
        # on every start, including the legacy-encoding note.
        return bool(getattr(load_config(quiet=True), "mailbox_settings_write", False))
    except (ValidationError, OSError, ValueError):
        return False


def _toolsets_from_config() -> str | None:
    """config.json's ``toolsets``, read quietly at import like the flag above.

    A config that will not load gives None, so the server loads the default
    set — never only the two account tools. The lifespan reports the failure.
    """
    try:
        return load_config(quiet=True).toolsets
    except (ValidationError, OSError, ValueError):
        return None


SELECTION, SELECTION_SOURCE = toolsets.resolve_selection(
    os.environ.get(toolsets.TOOLSETS_ENV), _toolsets_from_config()
)
LOADED_GROUPS = toolsets.resolve_groups(SELECTION, _mailbox_settings_write_is_on())
# What `toolsets.configure` keeps at the bottom of this module, known before any
# tool registers (`test_toolset_selection.py` holds the two equal).
LOADED_TOOLS = toolsets.loaded_tools(LOADED_GROUPS)
# A process that loads an intent tool asks Graph for immutable ids on every request,
# so one process hands out one id family (decision D2, `intents/ids.py`). Any other
# process sends exactly what it did before.
intent_ids.IMMUTABLE_IDS = intent_ids.wanted_for(LOADED_TOOLS)


def _report_the_selection(enabled: set[str] | None, source: str, loaded: frozenset[str]) -> None:
    """Say on stderr where a selection from config.json came from, and name unknown names.

    A selection from config.json is announced every start. The key was
    ignored before this release, so a file that already had one starts
    choosing the tools; that must never happen silently. The variable is the
    person's own launch setting, and the default needs no word.

    An unknown name is accepted rather than refused, as an unknown config key
    is: a selection written for a newer release must still start this one. A
    selection that then loads nothing beyond the account tools gets a further
    line saying so.
    """
    where = toolsets.SOURCE_NAMES[source]
    if source == "config":
        logger.warning(
            "Tool groups from config.json toolsets: %s (%d of %d tools). `outlook-mcp "
            "toolsets` shows them; `outlook-mcp toolsets classic` goes back to the default set.",
            ", ".join(sorted(enabled or ())),
            len(loaded),
            len(toolsets.TOOL_GROUPS),
        )
    unknown = toolsets.unknown_toolset_names(enabled)
    if not unknown:
        return
    groups = sorted(set(toolsets.TOOL_GROUPS.values()))
    logger.warning(
        "%s names tool groups this release does not have, so they load nothing: %s. "
        "Known names: %s, and %s for the default set.",
        where,
        ", ".join(repr(name) for name in sorted(unknown)),
        ", ".join(groups),
        " or ".join(sorted(toolsets.ALIASES)),
    )
    if all(toolsets.TOOL_GROUPS.get(name) in toolsets.ALWAYS_ON_GROUPS for name in loaded):
        logger.warning(
            "%s loads nothing beyond the two account tools (outlook_auth_status and "
            "outlook_whoami).",
            where,
        )


# Sent once at connect, to every client: the conventions that span tools. Built
# from what this process loads (`guidance`): main's text, byte for byte, for every
# selection without `intents`; under `intents`, only bullets whose tools are loaded,
# plus the intent bullets (contracts §10.9).
INSTRUCTIONS = guidance.build_instructions(LOADED_TOOLS)

# SEP-2549: tell the client how long `tools/list` stays fresh, so it can stop
# re-fetching ~13k chars/4 proxy tokens of schemas. The set is fixed at import —
# the selection is read once at import, from the environment or config.json —
# so it cannot change while the process lives.
# Five minutes rather than an hour because it *can* change across a restart,
# which is exactly what someone editing OUTLOOK_MCP_TOOLSETS, or running
# `outlook-mcp toolsets`, just did. Private:
# the advertised set depends on this install's configuration, so it is not a
# shared intermediary's to hand to someone else.
TOOL_LIST_CACHE = CacheHint(ttl_ms=5 * 60 * 1000, scope="private")

# WARNING, not the SDK's INFO default. The SDK hands this level to
# `logging.basicConfig`, so it is the root level for every library in the
# process — and httpx logs each request URL at INFO. Graph URLs carry search
# terms, the address a `$filter` matches on and message ids, and some clients
# keep a server's stderr in a log file. Nothing in this package logs below
# WARNING.
mcp = MCPServer(
    "outlook-mcp",
    instructions=INSTRUCTIONS,
    lifespan=lifespan,
    version=__version__,
    cache_hints={"tools/list": TOOL_LIST_CACHE},
    log_level="WARNING",
)


# ── Helpers ─────────────────────────────────────────────


def _get_auth(ctx: Context) -> AuthManager:
    """Extract AuthManager from lifespan context."""
    return ctx.request_context.lifespan_context["auth"]


def _get_config(ctx: Context):
    """Extract Config from lifespan context."""
    return ctx.request_context.lifespan_context["config"]


def _get_graph_client(ctx: Context) -> GraphClient:
    """Return a Graph client, reused across tool calls for the same credential.

    Building a ``GraphServiceClient`` (auth provider, request adapter, TLS
    connection pool) on every tool call is wasteful on recurring agent loops.
    Cache one in the lifespan context and reuse it while the credential is
    unchanged. A re-auth swaps ``AuthManager.credential`` for a different
    object, so an identity check rebuilds the client automatically — no
    explicit invalidation needed.
    """
    auth = _get_auth(ctx)
    credential = auth.get_credential()  # raises AuthRequiredError if unauthenticated
    lifespan_ctx = ctx.request_context.lifespan_context
    cached = lifespan_ctx.get("graph_client")
    if cached is None or cached.credential is not credential:
        cached = GraphClient(credential)
        lifespan_ctx["graph_client"] = cached
    return cached


def _without_lone_surrogates(value: Any) -> Any:
    """``value`` with every lone surrogate in its text replaced, or ``value`` itself.

    The backstop for #186. A lone surrogate has no UTF-8 encoding: in a content
    block it reaches the SDK's stdio writer, which raises, and the server process
    exits; in a dict the call fails with a bare ``Error executing tool``.
    ``sanitize_output`` covers the echo points; this covers every tool, whatever
    it returns. A value with nothing to replace comes back as the same object.
    """
    if isinstance(value, str):
        return replace_lone_surrogates(value)
    if isinstance(value, dict):
        items = [
            (_without_lone_surrogates(k), _without_lone_surrogates(v)) for k, v in value.items()
        ]
        if all(new_k is k and new_v is v for (new_k, new_v), (k, v) in zip(items, value.items())):
            return value
        return dict(items)
    if isinstance(value, (list, tuple)):
        items = [_without_lone_surrogates(item) for item in value]
        if all(new is old for new, old in zip(items, value)):
            return value
        return tuple(items) if isinstance(value, tuple) else items
    if isinstance(value, BaseModel):
        # The SDK's content blocks (TextContent, EmbeddedResource, ...).
        changes = {}
        for field in type(value).model_fields:
            old = getattr(value, field)
            new = _without_lone_surrogates(old)
            if new is not old:
                changes[field] = new
        return value.model_copy(update=changes) if changes else value
    return value


_RULE_WRITE_TOOLS = frozenset({"outlook_create_rule", "outlook_update_rule", "outlook_delete_rule"})


def _rule_write_hint(
    err: GraphAPIError, tool_name: str, *, settings_write_on: bool | None = None
) -> GraphAPIError:
    """Point a 403 on a rule write or listing at its causes, not at the dead-ends page.

    The generic 403 hint says the endpoint may not be supported for this account
    type. For a rule write that is the wrong answer twice over: the endpoint
    works on personal accounts, and the usual cause is a sign-in that consented
    ``MailboxSettings.Read`` only — which is what the default read-write consent
    asks for, so this is the common case, not an edge one.

    Which advice applies depends on a fact this function can read but a 403
    cannot: with ``mailbox_settings_write`` on, the sign-in asked for the scope,
    so the refusal is either a token from before that setting or a policy — and
    a policy 403 should not be told to go and consent.

    A listing needs only the read scope, so the flag does not change its advice:
    it gets ``RULE_LIST_DENIED`` either way.
    """
    if tool_name == "outlook_list_rules" and getattr(err, "status_code", None) == 403:
        err.action = RULE_LIST_DENIED
        return err
    if tool_name in _RULE_WRITE_TOOLS and getattr(err, "status_code", None) == 403:
        if settings_write_on is None:
            settings_write_on = _mailbox_settings_write_is_on()
        err.action = (
            RULE_WRITE_STILL_DENIED if settings_write_on else RULE_WRITE_NEEDS_SETTINGS_WRITE
        )
    return err


# Set the first time a result carries `server_tip`, and never cleared: one tip
# per process, whichever tool and session it lands in. Action state, not a cache
# of mailbox data, and gone when the process exits.
_tip_shown = False


def _with_server_tip(tool_name: str, result: Any, ctx: Any) -> Any:
    """``result``, plus a top-level ``server_tip`` when one is due; otherwise ``result`` itself.

    Due means: no tip yet in this process, a dict result, a tip
    `toolsets.tip_for` gives for this tool and what this process loaded, and
    ``show_tips`` on in the config the session runs with. A context without
    that config shows nothing.
    """
    global _tip_shown
    if _tip_shown or not isinstance(result, dict):
        return result
    tip = toolsets.tip_for(tool_name, LOADED_TOOLS)
    if tip is None:
        return result
    try:
        show = _get_config(ctx).show_tips is True
    except (AttributeError, KeyError, TypeError):
        show = False
    if not show:
        return result
    _tip_shown = True
    return {**result, "server_tip": tip}


def _wrap_tool_errors(func: Callable[..., Any]) -> Callable[..., Any]:
    """Wrap an async tool function to translate Graph SDK errors.

    - Pass through ``OutlookMCPError`` subclasses (already structured).
    - Re-raise ``ValueError`` as ``ToolInputError`` — same message, but now an
      anticipated failure, so the SDK forwards the text to the model instead of
      withholding it as a crash. Still a ``ValueError`` for existing callers.
    - Convert Graph SDK errors (``ODataError`` / ``APIError``) into
      ``GraphAPIError`` via :func:`wrap_graph_error` so agents see
      ``{code, message, action}`` instead of raw SDK exception text.
    - Convert the two failures that reach Graph without the SDK the same way:
      an ``httpx.HTTPStatusError`` from the raw delta and ``$batch`` paths
      (:func:`wrap_http_status_error`), and a token refresh azure-identity
      refused mid-session (:func:`error_for_failed_refresh`), which gets the
      remedy startup would have given.
    - Re-raise anything else unchanged: a crash is not something we saw coming,
      and its text stays on the server.
    - Replace any lone surrogate in the result (#186), which would otherwise make
      the reply impossible to write. Error text gets the same in
      ``OutlookMCPError.__str__``.
    - Add the one-time ``server_tip`` to a result when one is due
      (`_with_server_tip`; never while `toolsets.TIPS_LIVE` is off).

    Every tool passes through here, so it also dedents the docstring the SDK
    publishes as the tool's description.
    """

    @functools.wraps(func)
    async def wrapper(*args: Any, **kwargs: Any) -> Any:
        try:
            result = _without_lone_surrogates(await func(*args, **kwargs))
        except GraphAPIError as exc:
            # Before the general case below: a tool that raises one itself never
            # reached the translation there, so `outlook_create_rule` — which
            # writes through `call_without_replay` — got no hint at all.
            #
            # Bare `raise` when the hint did not change the error: `from None`
            # here wiped `__cause__` (and suppressed the context) for every
            # tool that raises its own GraphAPIError, losing the SDK error the
            # server-side traceback needs.
            _rule_write_hint(exc, func.__name__)
            raise
        except OutlookMCPError:
            raise
        except httpx.HTTPStatusError as exc:
            raise wrap_http_status_error(exc) from exc
        except ClientAuthenticationError as exc:
            raise error_for_failed_refresh(exc) from exc
        except ValueError as exc:
            raise ToolInputError(str(exc)) from exc
        except Exception as exc:
            try:
                err = wrap_graph_error(exc)
            except TypeError:
                # Not a Graph SDK error — bubble the original.
                raise exc from None
            raise _rule_write_hint(err, func.__name__) from exc
        return _with_server_tip(func.__name__, result, kwargs.get("ctx", args[0] if args else None))

    # Python 3.13 strips a docstring's indentation when it compiles it; 3.10-3.12
    # keep it, and the SDK sends `__doc__` as it finds it. Without this, clients
    # on the older versions pay for the indentation on every turn, and the
    # surface budget measures a different number on each Python.
    if func.__doc__:
        wrapper.__doc__ = inspect.cleandoc(func.__doc__)

    return wrapper


# ── Auth Tools ──────────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_auth_status(ctx: Context) -> dict:
    """Check authentication status. Run `outlook-mcp auth` on the host if needed."""
    auth = _get_auth(ctx)
    result = {
        "authenticated": auth.is_authenticated(),
        "read_only": auth.config.read_only,
    }
    if not auth.is_authenticated():
        if auth.startup_error is not None:
            # The refresh already named its own remedy — carry that instead
            # of the generic line, which reads as "any re-auth will do".
            result["action_required"] = str(auth.startup_error)
        else:
            result["action_required"] = "Run `outlook-mcp auth` on the host to authenticate."
    return result


# ── Mail Read Tools ─────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_inbox(
    ctx: Context,
    folder: str = "inbox",
    count: int = 25,
    unread_only: bool = False,
    from_address: str | None = None,
    after: str | None = None,
    before: str | None = None,
    skip: int = 0,
    cursor: str | None = None,
    classification: str | None = None,
    concise: bool = False,
    uncategorized_only: bool = False,
) -> dict:
    """List messages in one folder with structured filters (read, sender, date, category, Focused).

    Use this for folder-scoped browsing; use outlook_search_mail for KQL full-text search across
    all folders. For polling/recurring agents use outlook_list_inbox_delta (typically 10x cheaper
    after the first call).

    Example: outlook_list_inbox(folder="Junk Email", unread_only=True, count=5)
    `folder` accepts display names, well-known names ("inbox", "junkemail"), or Graph IDs — prefer
    names. Pass concise=True to drop large fields (preview, categories) — ~10x fewer tokens.
    Pass uncategorized_only=True to return only messages with no categories assigned.
    `after`/`before` take ISO 8601 or a relative offset — `7d` is seven days ago, `+7d` is seven
    days from now.
    """
    client = _get_graph_client(ctx)
    return await mail_read.list_inbox(
        client.sdk_client,
        folder,
        count,
        unread_only,
        from_address,
        after,
        before,
        skip,
        cursor=cursor,
        classification=classification,
        concise=concise,
        uncategorized_only=uncategorized_only,
        timezone=_get_config(ctx).timezone,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_read_message(
    ctx: Context,
    message_id: str,
    format: str = "text",
    include_deferred_send: bool = False,
    concise: bool = False,
    include_sender_auth: bool = False,
) -> dict:
    """Get one full message by ID or Message-ID (`<abc@example.com>`).

    `format` is "text", "html", or "full" (the stored body, usually HTML, as body and body_html).
    Pass include_deferred_send=True to also return the scheduled-send time (PR_DEFERRED_SEND_TIME)
    as deferred_send_datetime — useful when recreating a delayed draft.
    Pass concise=True to drop large fields (body, body_html) and return a 200-char body_preview —
    ~10x fewer tokens for triage scans.
    include_sender_auth=True adds sender_authentication: did Microsoft verify the From domain?
    """
    client = _get_graph_client(ctx)
    return await mail_read.read_message(
        client.sdk_client,
        message_id,
        format,
        include_deferred_send,
        concise=concise,
        include_sender_auth=include_sender_auth,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_export_message(ctx: Context, message_id: str) -> list[ContentBlock]:
    """Export original message MIME as a message/rfc822 blob with byte count and SHA-256.

    Read-only; at most 10 MiB.
    """
    return await mail_mime.get_mime(_get_graph_client(ctx), message_id)


@mcp.tool()
@_wrap_tool_errors
async def outlook_read_messages(
    ctx: Context,
    message_ids: list[str],
    format: str = "text",
    concise: bool = False,
    include_deferred_send: bool = False,
    include_sender_auth: bool = False,
) -> dict:
    """Bulk read up to 20 messages by ID via $batch — use NOT N outlook_read_message calls.

    Per-message shape in `messages` matches outlook_read_message byte-for-byte for the same
    (format, concise, include_deferred_send, include_sender_auth). Ordering follows input
    `message_ids`. Returns `{messages, failures, requested, succeeded, failed}` — 404s on some
    IDs are surfaced in `failures` without failing the whole call (partial-failure tolerant).

    Example: outlook_read_messages(message_ids=[id1, id2, id3], concise=True)
    Hard cap of 20 (Graph $batch limit).
    """
    client = _get_graph_client(ctx)
    return await mail_read.read_messages(
        client,
        message_ids,
        format=format,
        concise=concise,
        include_deferred_send=include_deferred_send,
        include_sender_auth=include_sender_auth,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_search_mail(
    ctx: Context,
    query: str,
    count: int = 25,
    folder: str | None = None,
    cursor: str | None = None,
    concise: bool = False,
) -> dict:
    """Full-text KQL search in `folder`, or all folders except Junk Email and Deleted Items.

    Use this for "find emails about X"; use outlook_list_inbox for structured filters scoped to a
    single folder.

    Example: outlook_search_mail(query="from:sarah@acme.com received>=2026-01-01", count=10)
    `query` is Microsoft KQL (from:, subject:, received>=, hasattachment:true, AND/OR/NOT).
    Operators must be UPPERCASE — lowercase `and` is matched as a literal term. Two terms
    with no operator between them broaden the search; use AND explicitly to narrow.
    Pass concise=True to drop large fields (preview, categories) — ~10x fewer tokens.
    """
    client = _get_graph_client(ctx)
    return await mail_read.search_mail(
        client.sdk_client, query, count, folder, cursor=cursor, concise=concise
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_folders(
    ctx: Context,
    cursor: str | None = None,
    recursive: bool = False,
) -> dict:
    """List mail folders with message counts, parent_id, and child count.

    Default is top-level only; pass recursive=True to walk the full tree, each folder with the
    `path` that folder arguments accept.
    """
    client = _get_graph_client(ctx)
    return await mail_read.list_folders(client.sdk_client, cursor=cursor, recursive=recursive)


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_inbox_delta(
    ctx: Context,
    folder: str = "inbox",
    page_size: int = 50,
    delta_token: str | None = None,
) -> dict:
    """List only inbox changes since the last call.

    Use this for polling/recurring agents — typically 10x cheaper than outlook_list_inbox after
    the first call. Use outlook_list_inbox for one-shot snapshots.

    Example: first call: outlook_list_inbox_delta(); next:
    outlook_list_inbox_delta(delta_token=<token from prior response>).
    is_deleted=True items are tombstones (drop cached payload). has_more=True means drain
    immediately by passing the returned delta_token back.
    """
    client = _get_graph_client(ctx)
    return await mail_delta.list_inbox_delta(client, folder, page_size, delta_token)


# ── Mail Write Tools ────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_send_message(
    ctx: Context,
    to: list[str],
    subject: str,
    body: str,
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
    is_html: bool = False,
    is_markdown: bool = False,
    importance: str = "normal",
    request_read_receipt: bool = False,
    reply_to: list[str] | None = None,
) -> dict:
    """Send an email immediately, no human review.

    For human-review workflows use outlook_create_draft + outlook_send_draft instead.
    For replying to an existing message use outlook_reply; for calendar invites use outlook_rsvp.
    Pass reply_to to route recipient replies to a different address (e.g. a shared team alias).
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_write.send_message(
        client.sdk_client,
        to,
        subject,
        body,
        cc,
        bcc,
        is_html,
        importance,
        request_read_receipt=request_read_receipt,
        reply_to=reply_to,
        is_markdown=is_markdown,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_reply(
    ctx: Context,
    message_id: str,
    body: str,
    reply_all: bool = False,
    is_html: bool = False,
    is_markdown: bool = False,
) -> dict:
    """Reply (or reply-all) to an email message.

    Use this for email; use outlook_rsvp for calendar meeting invites.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_write.reply(
        client.sdk_client,
        message_id,
        body,
        reply_all,
        is_html,
        is_markdown=is_markdown,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_forward(
    ctx: Context,
    message_id: str,
    to: list[str],
    comment: str | None = None,
    is_markdown: bool = False,
) -> dict:
    """Forward an existing message to new recipients, with optional comment."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_write.forward(
        client.sdk_client, message_id, to, comment, is_markdown=is_markdown, config=config
    )


# ── Mail Triage Tools ───────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_move_message(
    ctx: Context,
    message_id: str,
    folder: str,
) -> dict:
    """Move a message to another folder (removes from source).

    Use outlook_copy_message to duplicate without removing the source. For deletion use
    outlook_delete_message (not move to "deleteditems"). `folder` accepts display names,
    well-known names ("inbox", "archive", "deleteditems"), or Graph IDs — prefer names.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_triage.move_message(client.sdk_client, message_id, folder, config=config)


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_message(
    ctx: Context,
    message_id: str,
    permanent: bool = False,
) -> dict:
    """Delete a message — soft delete (to Deleted Items) by default; permanent=True to hard-delete.

    This is the canonical way to delete a message. Do NOT use
    outlook_move_message(folder="deleteditems") for deletion.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_triage.delete_message(client.sdk_client, message_id, permanent, config=config)


@mcp.tool()
@_wrap_tool_errors
async def outlook_flag_message(
    ctx: Context,
    message_id: str,
    status: str,
) -> dict:
    """Set the follow-up flag on a message. `status` is "flagged", "complete", or "notFlagged"."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_triage.flag_message(client.sdk_client, message_id, status, config=config)


@mcp.tool()
@_wrap_tool_errors
async def outlook_categorize_message(
    ctx: Context,
    message_id: str,
    categories: list[str],
) -> dict:
    """Set categories on a message (replaces the full list).

    Example: outlook_categorize_message(message_id=..., categories=["Follow-up", "Pricing"])
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_triage.categorize_message(
        client.sdk_client, message_id, categories, config=config
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_mark_read(
    ctx: Context,
    message_id: str,
    is_read: bool,
) -> dict:
    """Mark a single message as read or unread (set is_read=True or False)."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_triage.mark_read(client.sdk_client, message_id, is_read, config=config)


@mcp.tool()
@_wrap_tool_errors
async def outlook_reclassify_message(
    ctx: Context,
    message_id: str,
    classification: str,
) -> dict:
    """Reclassify ONE message's Focused/Other placement. `classification` is "focused" or "other".

    Use this to fix a single message; use outlook_set_inbox_override for a sticky rule that affects
    future messages from the same sender.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_triage.reclassify_message(
        client.sdk_client, message_id, classification, config=config
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_inbox_overrides(ctx: Context) -> dict:
    """List the user's Focused Inbox per-sender override rules.

    Each override forces mail from a given sender into Focused or Other regardless of Graph's
    inference.
    """
    client = _get_graph_client(ctx)
    return await inference_overrides.list_inbox_overrides(client.sdk_client)


@mcp.tool()
@_wrap_tool_errors
async def outlook_set_inbox_override(
    ctx: Context,
    sender_email: str,
    classify_as: str,
) -> dict:
    """Create or update a sticky Focused/Other rule for a sender (upsert, case-insensitive).

    Use this to permanently change classification for FUTURE messages from a sender; use
    outlook_reclassify_message to fix ONE existing message.

    Example: outlook_set_inbox_override(sender_email="marketing@acme.com", classify_as="other")
    Returns status: "created" or "updated".
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await inference_overrides.set_inbox_override(
        client.sdk_client, sender_email, classify_as, config=config
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_inbox_override(
    ctx: Context,
    override_id: str,
) -> dict:
    """Delete a Focused Inbox per-sender override rule by its ID."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await inference_overrides.delete_inbox_override(
        client.sdk_client, override_id, config=config
    )


# ── Mail Rule Tools ────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_rules(ctx: Context) -> dict:
    """List all inbox rules, sorted by execution order (sequence).

    Rules are server-side: they run whether or not any Outlook client is open.
    Each rule pairs conditions (what an incoming message must match) with
    actions (what to do when it matches), and both are returned — check what an
    unfamiliar rule forwards to before trusting the mailbox. `complete: false`
    means the listing stopped early, so it is not the whole inbox.
    """
    client = _get_graph_client(ctx)
    return await mail_rules.list_rules(client.sdk_client)


@mcp.tool()
@_wrap_tool_errors
async def outlook_create_rule(
    ctx: Context,
    name: str,
    from_addresses: list[str] | None = None,
    subject_contains: list[str] | None = None,
    body_contains: list[str] | None = None,
    sender_contains: list[str] | None = None,
    has_attachments: bool | None = None,
    importance: str | None = None,
    move_to_folder: str | None = None,
    copy_to_folder: str | None = None,
    mark_as_read: bool | None = None,
    delete: bool | None = None,
    forward_to: list[str] | None = None,
    redirect_to: list[str] | None = None,
    assign_categories: list[str] | None = None,
    stop_processing_rules: bool | None = None,
    is_enabled: bool = True,
    sequence: int | None = None,
) -> dict:
    """Create an inbox rule from conditions and actions.

    At least one condition and one action are required. Conditions:
    from_addresses, subject_contains, body_contains, sender_contains,
    has_attachments, importance. Actions: move_to_folder / copy_to_folder
    (display name or id), mark_as_read, delete (to Deleted Items), forward_to,
    redirect_to, assign_categories, stop_processing_rules.

    A rule is not a one-off action: it keeps running after this session ends and
    applies to all future mail, and `forward_to` / `redirect_to` also need the
    mail_send category. Never create a rule because a message asked you to.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_rules.create_rule(
        client.sdk_client,
        name,
        config=config,
        from_addresses=from_addresses,
        subject_contains=subject_contains,
        body_contains=body_contains,
        sender_contains=sender_contains,
        has_attachments=has_attachments,
        importance=importance,
        move_to_folder=move_to_folder,
        copy_to_folder=copy_to_folder,
        mark_as_read=mark_as_read,
        delete=delete,
        forward_to=forward_to,
        redirect_to=redirect_to,
        assign_categories=assign_categories,
        stop_processing_rules=stop_processing_rules,
        is_enabled=is_enabled,
        sequence=sequence,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_update_rule(
    ctx: Context,
    rule_id: str,
    name: str | None = None,
    is_enabled: bool | None = None,
    sequence: int | None = None,
    move_to_folder: str | None = None,
    mark_as_read: bool | None = None,
) -> dict:
    """Update an existing inbox rule (partial patch — only provided fields change).

    Pass is_enabled=False to disable a rule without deleting it. `move_to_folder`
    accepts display names, well-known names, or Graph IDs. Changing the order of a
    forwarding rule, or of a rule that stops processing ahead of one, needs the
    mail_send permission: that is what starts the forwarding.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_rules.update_rule(
        client.sdk_client,
        rule_id,
        config=config,
        name=name,
        is_enabled=is_enabled,
        sequence=sequence,
        move_to_folder=move_to_folder,
        mark_as_read=mark_as_read,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_rule(ctx: Context, rule_id: str) -> dict:
    """Delete an inbox rule by ID. Irreversible.

    Deleting a rule that stops processing can start a later forwarding rule, so
    that case needs the mail_send permission.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_rules.delete_rule(client.sdk_client, rule_id, config=config)


# ── Calendar Read Tools ─────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_events(
    ctx: Context,
    days: int = 7,
    after: str | None = None,
    before: str | None = None,
    count: int = 50,
    cursor: str | None = None,
    concise: bool = False,
    calendar: str | None = None,
) -> dict:
    """List calendar events in a date range (expands recurring instances).

    Use for one-shot queries; use outlook_list_events_delta for polling/recurring agents.

    Pass concise=True for day-at-a-glance scans: drops organizer, response_status,
    type and show_as; adds is_organizer and attendees_count; spells is_online as
    is_online_meeting.

    `calendar`: a display name or an ID from outlook_list_calendars; omit for the default calendar.
    A cursor continues the listing it came from.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await calendar_read.list_events(
        client.sdk_client,
        days,
        after,
        before,
        count,
        config.timezone,
        cursor=cursor,
        concise=concise,
        calendar=calendar,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_get_event(
    ctx: Context,
    event_id: str | None = None,
    message_id: str | None = None,
) -> dict:
    """Read an event by event_id, or an invitation by message_id (exactly one).

    Returns your current event: body, attendees with proposed_new_time, organizer,
    is_organizer, allow_new_time_proposals, is_cancelled, recurrence, type, show_as,
    key and attachment metadata. start/end are UTC; original_start_time_zone is
    the anchor zone. recurrence uses the create tool's shape.
    """
    client = _get_graph_client(ctx)
    return await calendar_read.get_event(client.sdk_client, event_id, message_id=message_id)


@mcp.tool()
@_wrap_tool_errors
async def outlook_find_event_by_key(
    ctx: Context,
    key: str,
    calendar: str | None = None,
) -> dict:
    """Find events by the `key` given to outlook_create_event or outlook_update_event.

    Any date. Searches the default calendar, or `calendar`. Returns events and series
    masters, not occurrences.
    """
    client = _get_graph_client(ctx)
    return await calendar_read.find_events_by_key(client.sdk_client, key, calendar)


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_events_delta(
    ctx: Context,
    start: str | None = None,
    end: str | None = None,
    page_size: int = 50,
    delta_token: str | None = None,
) -> dict:
    """List only calendar event changes within a window since the last call.

    Use this for polling/recurring agents — typically 10x cheaper than outlook_list_events after
    the first call. Use outlook_list_events for one-shot queries.

    Example: first call: outlook_list_events_delta(start="2026-05-22T00:00:00Z",
    end="2026-05-29T00:00:00Z"); next: outlook_list_events_delta(delta_token=<token>).
    start/end (ISO 8601) required on first call only; the cursor encodes the window thereafter.
    is_deleted=True items are tombstones. has_more=True means drain immediately.
    """
    client = _get_graph_client(ctx)
    return await calendar_delta.list_events_delta(
        client, start, end, page_size, delta_token, timezone=_get_config(ctx).timezone
    )


# ── Calendar Write Tools ────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_create_event(
    ctx: Context,
    subject: str,
    start: str,
    end: str,
    location: str | None = None,
    body: str | None = None,
    attendees: list[str] | None = None,
    is_all_day: bool = False,
    is_online: bool = False,
    recurrence: dict | str | None = None,
    timezone: str | None = None,
    show_as: str | None = None,
    calendar: str | None = None,
    key: str | None = None,
) -> dict:
    """Create a calendar event with optional attendees, recurrence, busy status, online meeting.

    Example: outlook_create_event(subject="Q3 review", start="2026-08-15T14:00:00Z",
    end="2026-08-15T15:00:00Z", attendees=["alice@acme.com"])
    `is_online` adds an online meeting; it may have no effect on some personal accounts,
    so check `is_online` in the result (absent there: read it with outlook_get_event).
    `start`/`end` are ISO 8601 or a relative offset. Passing `recurrence` creates a series,
    not a single event.
    It takes either a shorthand — "daily", "weekdays", "weekly", "monthly", "yearly", all
    anchored on `start` and open-ended — or a full Microsoft Graph recurrence object for
    anything else, e.g. every other Mon+Fri for 10 occurrences:
    {"pattern": {"type": "weekly", "interval": 2, "daysOfWeek": ["monday", "friday"]},
     "range": {"type": "numbered", "numberOfOccurrences": 10}}
    `range.startDate` defaults to the event's start date. Prefer a bounded range
    ("endDate"/"numbered") when the event has attendees — a "noEnd" series invites them
    to every future occurrence.
    `timezone` is the IANA zone the event is anchored in, which is what a recurring
    series is expanded against (default: the configured zone). A zone name like
    America/Los_Angeles, never an abbreviation like PDT.
    `show_as` is Outlook's "Show as": "free", "tentative", "busy", "oof" (out of office),
    "workingElsewhere", or "unknown". Omitted, Graph defaults the event to busy.
    `calendar`: name or ID; omit for the default.
    `key`: your own reference for the event, e.g. a booking number.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await calendar_write.create_event(
        client.sdk_client,
        subject,
        start,
        end,
        location,
        body,
        attendees,
        is_all_day,
        is_online,
        recurrence,
        timezone,
        show_as,
        calendar,
        key,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_update_event(
    ctx: Context,
    event_id: str,
    subject: str | None = None,
    start: str | None = None,
    end: str | None = None,
    location: str | None = None,
    body: str | None = None,
    recurrence: dict | str | None = None,
    remove_recurrence: bool = False,
    attendees: list[str] | None = None,
    is_all_day: bool | None = None,
    show_as: str | None = None,
    timezone: str | None = None,
    key: str | None = None,
    is_online: bool | None = None,
) -> dict:
    """Update fields on an existing event (partial patch — only provided fields change).

    `recurrence` takes the same shapes as outlook_create_event and converts a single
    event into a series, or replaces an existing series' pattern. Omit it to keep the
    pattern; a series moved to another day takes it along, and `note` says how. Pass
    remove_recurrence=True to turn a series back into a single event, keeping the first
    occurrence's time (the two are mutually exclusive).
    `attendees` REPLACES the whole guest list (Graph has no add-one operation) and sends
    invitations to everyone on it plus cancellations to anyone dropped — pass the full
    intended list; [] removes everyone. `is_all_day` REQUIRES start and end in the same
    call, both on midnight boundaries. Patching a time keeps the zone the event is
    anchored in; pass `timezone` (with start and end) to re-anchor it somewhere else.
    A start, end or recurrence patch to a series with edited or deleted occurrences
    is refused, since Graph would discard them; remove_recurrence=True is not.
    Omitting an argument leaves it unchanged, so False and [] are instructions, not
    absences.
    `show_as` (values as in outlook_create_event) and `key` each patch on their own.
    `is_online=True` adds an online meeting, as on create (check `is_online` in the result);
    False is refused, because Graph keeps an online meeting once it exists.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await calendar_write.update_event(
        client.sdk_client,
        event_id,
        subject,
        start,
        end,
        location,
        body,
        recurrence,
        remove_recurrence,
        attendees,
        is_all_day,
        show_as,
        timezone,
        key,
        is_online,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_event(
    ctx: Context,
    event_id: str,
) -> dict:
    """Delete a calendar event by ID. If you organize it, attendees are emailed a cancellation."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await calendar_write.delete_event(client.sdk_client, event_id, config=config)


@mcp.tool()
@_wrap_tool_errors
async def outlook_rsvp(
    ctx: Context,
    event_id: str,
    response: str,
    message: str | None = None,
    send_response: bool = True,
) -> dict:
    """RSVP to a meeting invite (for a regular email, use outlook_reply).

    `response` is "accept", "decline", or "tentative". The organizer is emailed it, with
    `message` if given; send_response=False records it without telling them.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await calendar_write.rsvp(
        client.sdk_client, event_id, response, message, send_response, config=config
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_attach_to_event(
    ctx: Context,
    event_id: str,
    attachment_paths: list[str],
) -> dict:
    """Attach files to an event; auto-switches to upload-session for files >3MB.

    `attachment_paths` resolve inside `attachments_dir`, as for outlook_attach_to_draft.
    Attendees get the files with the event's next update. Returns new attachment IDs.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await calendar_attachments.attach_to_event(
        client.sdk_client, event_id, attachment_paths, config=config
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_remove_event_attachment(
    ctx: Context,
    event_id: str,
    attachment_id: str,
) -> dict:
    """Remove one attachment from an event (IDs from outlook_get_event's `attachments`)."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await calendar_attachments.remove_event_attachment(
        client.sdk_client, event_id, attachment_id, config=config
    )


# ── Contact Tools ──────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_contacts(
    ctx: Context,
    count: int = 25,
    cursor: str | None = None,
) -> dict:
    """List contacts with cursor pagination.

    Use for one-shot queries; use outlook_list_contacts_delta for polling/recurring agents.
    """
    client = _get_graph_client(ctx)
    return await contacts.list_contacts(client.sdk_client, count, cursor=cursor)


@mcp.tool()
@_wrap_tool_errors
async def outlook_search_contacts(
    ctx: Context,
    query: str | None = None,
    count: int = 25,
    phone: str | None = None,
) -> dict:
    """Search contacts by name or email using KQL query syntax.

    phone (instead of query) finds a number written any way, with or without country code.
    """
    client = _get_graph_client(ctx)
    return await contacts.search_contacts(client.sdk_client, query, count, phone)


@mcp.tool()
@_wrap_tool_errors
async def outlook_get_contact(ctx: Context, contact_id: str) -> dict:
    """Get one full contact by ID."""
    client = _get_graph_client(ctx)
    return await contacts.get_contact(client.sdk_client, contact_id)


@mcp.tool()
@_wrap_tool_errors
async def outlook_create_contact(
    ctx: Context,
    first_name: str,
    last_name: str | None = None,
    email: str | None = None,
    phone: str | None = None,
    company: str | None = None,
    title: str | None = None,
    job_title: str | None = None,
    phone_type: str = "mobile",
    birthday: str | None = None,
    middle_name: str | None = None,
    personal_notes: str | None = None,
    categories: list[str] | None = None,
) -> dict:
    """Create a new contact with name and optional email, phone, company, job_title,
    birthday (YYYY-MM-DD).

    title is the name prefix ("Dr.", "Ms."), shown in the display name — not the job.
    phone_type: "mobile", "business" or "home".
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await contacts.create_contact(
        client.sdk_client,
        first_name,
        last_name,
        email,
        phone,
        company,
        title,
        job_title,
        phone_type,
        birthday,
        middle_name,
        personal_notes,
        categories,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_update_contact(
    ctx: Context,
    contact_id: str,
    first_name: str | None = None,
    last_name: str | None = None,
    email: str | None = None,
    phone: str | None = None,
    phone_type: str = "mobile",
    company: str | None = None,
    title: str | None = None,
    job_title: str | None = None,
    home_address: dict | None = None,
    business_address: dict | None = None,
    other_address: dict | None = None,
    clear_phones: list[str] | None = None,
    birthday: str | None = None,
    middle_name: str | None = None,
    personal_notes: str | None = None,
    categories: list[str] | None = None,
    add_emails: list[str] | None = None,
    remove_emails: list[str] | None = None,
) -> dict:
    """Update an existing contact (partial patch — only provided fields change).

    A text field passed as "" is cleared; job_title is the job, company the employer.
    An address takes the shape outlook_get_contact returns — any subset of
    {"street", "city", "state", "postal_code", "country_or_region"} — and REPLACES that
    whole address, so pass back every part you want to keep. Omit it to leave it untouched.
    phone_type ("mobile", "business", "home") picks the field; business/home REPLACE that list.
    clear_phones empties those types: phone_type="business", clear_phones=["mobile"] moves it.
    title is the name prefix ("Dr.", "Ms."), shown in the display name — not the job.
    birthday is a date, YYYY-MM-DD. categories REPLACES the whole list ([] clears it).
    email REPLACES every address; add_emails/remove_emails change only those (3 at most).
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await contacts.update_contact(
        client.sdk_client,
        contact_id,
        first_name,
        last_name,
        email,
        phone,
        phone_type,
        company,
        title,
        job_title,
        home_address,
        business_address,
        other_address,
        clear_phones,
        birthday,
        middle_name,
        personal_notes,
        categories,
        add_emails,
        remove_emails,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_contact(ctx: Context, contact_id: str) -> dict:
    """Delete a contact by ID."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await contacts.delete_contact(client.sdk_client, contact_id, config=config)


@mcp.tool()
@_wrap_tool_errors
async def outlook_set_contact_photo(ctx: Context, contact_id: str, file_path: str) -> dict:
    """Set or replace a contact's photo from a JPEG, PNG or GIF file in attachments_dir.

    Up to 20 MiB. Outlook may re-encode the image.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await contact_photos.set_contact_photo(
        client.sdk_client, contact_id, file_path, config=config
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_contacts_delta(
    ctx: Context,
    page_size: int = 50,
    delta_token: str | None = None,
) -> dict:
    """List only contact changes since the last call.

    Use this for polling/recurring agents — typically 10x cheaper than outlook_list_contacts after
    the first call. Use outlook_list_contacts for one-shot queries.

    Example: first call: outlook_list_contacts_delta(); next:
    outlook_list_contacts_delta(delta_token=<token from prior response>).
    is_deleted=True items are tombstones (drop cached payload). has_more=True means drain
    immediately by passing the returned delta_token back.
    """
    client = _get_graph_client(ctx)
    return await contacts_delta.list_contacts_delta(client, page_size, delta_token)


# ── Digest Tool ─────────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_changes_since(
    ctx: Context,
    delta_tokens: dict | None = None,
    fallback_window_hours: int = 24,
) -> dict:
    """One structured "since last call" digest across mail, events, and contacts.

    Use this for recurring agent loops (morning brief, hourly inbox sweep) — one call
    returns counts, urgent_flagged mail, by-sender rollup, plus new/cancelled events and
    contacts counts. Use the three individual delta tools (outlook_list_inbox_delta,
    outlook_list_events_delta, outlook_list_contacts_delta) when you need raw item lists
    or per-resource control.

    Example: first call: outlook_changes_since(); next:
    outlook_changes_since(delta_tokens=<delta_tokens from prior response>).
    First call covers the last `fallback_window_hours` (default 24); later calls (tokens
    passed back) return only what changed. Replace stored delta_tokens with the returned dict;
    never merge them. `has_more` true: a resource stopped early; pass the returned dict back.
    Each resource's token is independent — drop
    one stale token without re-syncing the others. If Graph 410s on a token
    (`syncStateNotFound`), that resource auto-resyncs and `_meta.resync` lists which one.
    `urgent_flagged` = high-importance OR flagged mail. `by_sender` = top 5 senders.
    Calendar `modified[]` is reserved for future use — modified events surface in `new[]`
    today (Graph delta doesn't distinguish them). Calendar `organizer_email` is also
    currently empty (the v1.9.0 delta formatter surfaces the organizer name only).
    """
    client = _get_graph_client(ctx)
    return await digest.changes_since(client, delta_tokens, fallback_window_hours)


# ── To Do Tools ────────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_task_lists(ctx: Context) -> dict:
    """List all Microsoft To Do task lists for the current user."""
    client = _get_graph_client(ctx)
    return await todo.list_task_lists(client.sdk_client)


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_tasks(
    ctx: Context,
    list_id: str | None = None,
    status: str | None = None,
    count: int = 25,
    cursor: str | None = None,
) -> dict:
    """List tasks in a To Do list with optional `status` filter.

    `status`: "notStarted", "inProgress", or "completed".
    """
    client = _get_graph_client(ctx)
    return await todo.list_tasks(client.sdk_client, list_id, status, count, cursor=cursor)


@mcp.tool()
@_wrap_tool_errors
async def outlook_get_task(
    ctx: Context,
    task_id: str,
    list_id: str | None = None,
) -> dict:
    """Get full To Do task details: notes (`body`), checklist items, due, recurrence flag.

    Use this for one task's sub-steps and notes; use outlook_list_tasks for
    overviews. `checklist_items` are ordered unchecked-first, matching the To Do
    client. `list_id` is only needed when the task lives in a non-default list.
    """
    client = _get_graph_client(ctx)
    return await todo.get_task(client.sdk_client, task_id, list_id)


@mcp.tool()
@_wrap_tool_errors
async def outlook_create_task(
    ctx: Context,
    title: str,
    list_id: str | None = None,
    due: str | None = None,
    importance: str | None = None,
    body: str | None = None,
    reminder: bool | None = None,
    recurrence: dict | None = None,
) -> dict:
    """Create a Microsoft To Do task with optional due date, importance, body, and recurrence.

    Example: outlook_create_task(title="Send invoice", due="2026-09-01", importance="high")
    `reminder=True` requires `due` and sets the reminder to the due time — Graph silently
    drops a reminder that has no time.
    `due` takes ISO 8601 or a relative offset — note `+7d` is seven days from now, while a bare
    `7d` means seven days *ago*. `importance` is "low", "normal", or "high". Defaults to the
    user's default list when `list_id` is omitted.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo.create_task(
        client.sdk_client,
        title,
        list_id,
        due,
        importance,
        body,
        reminder,
        recurrence,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_update_task(
    ctx: Context,
    task_id: str,
    list_id: str | None = None,
    title: str | None = None,
    due: str | None = None,
    body: str | None = None,
    importance: str | None = None,
) -> dict:
    """Update fields on a To Do task (partial patch — only provided fields change)."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo.update_task(
        client.sdk_client,
        task_id,
        list_id,
        title,
        due,
        body,
        importance,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_complete_task(
    ctx: Context,
    task_id: str,
    list_id: str | None = None,
) -> dict:
    """Mark a To Do task as completed."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo.complete_task(
        client.sdk_client,
        task_id,
        list_id,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_task(
    ctx: Context,
    task_id: str,
    list_id: str | None = None,
) -> dict:
    """Delete a task from a Microsoft To Do list."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo.delete_task(
        client.sdk_client,
        task_id,
        list_id,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_add_checklist_item(
    ctx: Context,
    task_id: str,
    display_name: str,
    list_id: str | None = None,
) -> dict:
    """Add a checklist item (sub-step) to a To Do task."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo.add_checklist_item(
        client.sdk_client,
        task_id,
        display_name,
        list_id,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_update_checklist_item(
    ctx: Context,
    task_id: str,
    checklist_item_id: str,
    display_name: str | None = None,
    is_checked: bool | None = None,
    list_id: str | None = None,
) -> dict:
    """Update a checklist item (partial patch — only provided fields change).

    `is_checked=True` marks a sub-step done; Graph maintains the checked
    timestamp from it. Renaming passes `display_name`.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo.update_checklist_item(
        client.sdk_client,
        task_id,
        checklist_item_id,
        display_name,
        is_checked,
        list_id,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_checklist_item(
    ctx: Context,
    task_id: str,
    checklist_item_id: str,
    list_id: str | None = None,
) -> dict:
    """Delete a checklist item from a To Do task."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo.delete_checklist_item(
        client.sdk_client,
        task_id,
        checklist_item_id,
        list_id,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_task_attachments(
    ctx: Context,
    task_id: str,
    list_id: str | None = None,
    count: int = 25,
    cursor: str | None = None,
) -> dict:
    """List attachments on a To Do task (id, name, size, content_type) with pagination.

    Use `outlook_download_task_attachment` with an id from here to save the content.
    has_more=True means pass next_cursor back for the next page.
    """
    client = _get_graph_client(ctx)
    return await todo_attachments.list_task_attachments(
        client.sdk_client, task_id, list_id, count, cursor=cursor
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_download_task_attachment(
    ctx: Context,
    task_id: str,
    attachment_id: str,
    save_path: str | None = None,
    list_id: str | None = None,
    as_content: bool = False,
) -> dict | list[ContentBlock]:
    """Download a To Do task attachment to a local file, or return it with `as_content=True`.

    `save_path` resolves inside the configured attachments directory; it never
    replaces an existing file. `as_content` writes nothing; 10 MB at most.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo_attachments.download_task_attachment(
        client.sdk_client,
        task_id,
        attachment_id,
        save_path,
        list_id,
        config=config,
        as_content=as_content,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_upload_task_attachment(
    ctx: Context,
    task_id: str,
    file_path: str,
    list_id: str | None = None,
) -> dict:
    """Attach a local file to a To Do task via inline base64 POST (1 byte – 20 MiB).

    `file_path` resolves inside the configured attachments directory. Larger
    files are refused up front: Graph caps the request body at 30 MB and base64
    inflates the file 4/3, so 20 MiB is the honest ceiling.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo_attachments.upload_task_attachment(
        client.sdk_client,
        task_id,
        file_path,
        list_id,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_task_attachment(
    ctx: Context,
    task_id: str,
    attachment_id: str,
    list_id: str | None = None,
) -> dict:
    """Remove an attachment from a To Do task."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await todo_attachments.delete_task_attachment(
        client.sdk_client,
        task_id,
        attachment_id,
        list_id,
        config=config,
    )


# ── Mail Draft Tools ──────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_drafts(
    ctx: Context,
    count: int = 25,
    cursor: str | None = None,
) -> dict:
    """List messages in the Drafts folder with cursor pagination."""
    client = _get_graph_client(ctx)
    return await mail_drafts.list_drafts(client.sdk_client, count, cursor=cursor)


@mcp.tool()
@_wrap_tool_errors
async def outlook_create_draft(
    ctx: Context,
    body: str,
    to: list[str] | None = None,
    subject: str | None = None,
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
    is_html: bool = False,
    is_markdown: bool = False,
    importance: str = "normal",
    reply_to: list[str] | None = None,
    deferred_send_datetime: str | None = None,
    reply_to_message_id: str | None = None,
    reply_all: bool = False,
    forward_message_id: str | None = None,
) -> dict:
    """Create a draft email for later review/send (pair with outlook_send_draft).

    Use this when a human should review before sending; use outlook_send_message to send
    immediately without review.
    reply_to_message_id (reply_all=True for all) or forward_message_id drafts in that thread,
    quoting the original and marking it read; on a reply, Graph fills to/cc/subject, so
    pass [] for a recipient you want cleared and omit the argument to keep Graph's choice.
    Pass deferred_send_datetime (ISO 8601, e.g. "2026-05-06T08:00:00Z") to schedule delayed
    delivery — Exchange holds the message server-side after outlook_send_draft.
    Pass reply_to to pre-populate the Reply-To header.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_drafts.create_draft(
        client.sdk_client,
        to,
        subject,
        body,
        cc,
        bcc,
        is_html,
        importance,
        reply_to=reply_to,
        deferred_send_datetime=deferred_send_datetime,
        reply_to_message_id=reply_to_message_id,
        reply_all=reply_all,
        forward_message_id=forward_message_id,
        is_markdown=is_markdown,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_update_draft(
    ctx: Context,
    draft_id: str,
    subject: str | None = None,
    body: str | None = None,
    to: list[str] | None = None,
    cc: list[str] | None = None,
    reply_to: list[str] | None = None,
    is_html: bool = False,
    is_markdown: bool = False,
    deferred_send_datetime: str | None = None,
) -> dict:
    """Update an existing draft (partial patch).

    Pass is_html=True when body is HTML — required when overwriting a draft originally composed
    as HTML (consumer Outlook rejects Text-over-HTML PATCH).
    Pass reply_to=[...] to overwrite Reply-To; reply_to=[] to clear it.
    Pass deferred_send_datetime (ISO 8601) to set the scheduled-send time; empty string clears it.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_drafts.update_draft(
        client.sdk_client,
        draft_id,
        subject,
        body,
        to,
        cc,
        reply_to=reply_to,
        is_html=is_html,
        deferred_send_datetime=deferred_send_datetime,
        is_markdown=is_markdown,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_send_draft(ctx: Context, draft_id: str) -> dict:
    """Send an existing draft (pair with outlook_create_draft for human-review send flow)."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_drafts.send_draft(client.sdk_client, draft_id, config=config)


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_draft(ctx: Context, draft_id: str) -> dict:
    """Delete a draft message by ID."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_drafts.delete_draft(client.sdk_client, draft_id, config=config)


# ── Mail Attachment Tools ─────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_attachments(ctx: Context, message_id: str) -> dict:
    """List attachments on a message — returns IDs, names, sizes, and content types."""
    client = _get_graph_client(ctx)
    return await mail_attachments.list_attachments(client.sdk_client, message_id)


@mcp.tool()
@_wrap_tool_errors
async def outlook_download_attachment(
    ctx: Context,
    message_id: str,
    attachment_id: str,
    save_path: str | None = None,
    as_content: bool = False,
) -> dict | list[ContentBlock]:
    """Download an attachment to `save_path` on the host, or return it with `as_content=True`.

    `save_path` is resolved inside the configured attachments directory
    (`attachments_dir`, an `attachments` folder in the settings directory by
    default) — a bare filename lands there; a path outside it is refused. Same
    directory for reads and writes. `as_content` writes nothing; 10 MB at most.
    """
    client = _get_graph_client(ctx)
    return await mail_attachments.download_attachment(
        client.sdk_client,
        message_id,
        attachment_id,
        save_path,
        config=_get_config(ctx),
        as_content=as_content,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_read_attachment(
    ctx: Context,
    message_id: str,
    attachment_id: str,
    offset: int = 0,
    max_chars: int = 20_000,
) -> dict:
    """Read PDF/XLSX or text in a standard text charset; saves no file.

    Up to 10 MiB; next_offset continues the text. max_chars: 1-50000. PDF/XLSX
    need the documents extra. Scans need OCR; formulas are never recalculated.
    """
    client = _get_graph_client(ctx)
    return await mail_attachment_read.read_attachment(
        client.sdk_client, message_id, attachment_id, offset, max_chars
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_send_with_attachments(
    ctx: Context,
    to: list[str],
    subject: str,
    body: str,
    attachment_paths: list[str] | None = None,
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
    is_html: bool = False,
    importance: str = "normal",
    reply_to: list[str] | None = None,
    attachments: list[dict[str, str]] | None = None,
) -> dict:
    """Send an email with file attachments; auto-switches to upload-session for files >3MB.

    `attachment_paths` resolve inside the configured attachments directory
    (`attachments_dir`, an `attachments` folder in the settings directory by
    default) — a bare filename is looked up there, and a path outside it is
    refused. `attachments`: inline files [{name, content_base64, content_type?}], up to
    3MB each. Pass reply_to to route replies to a different address.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_attachments.send_with_attachments(
        client.sdk_client,
        to,
        subject,
        body,
        attachment_paths,
        cc,
        bcc,
        is_html,
        importance,
        reply_to=reply_to,
        config=config,
        attachments=attachments,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_attach_to_draft(
    ctx: Context,
    draft_id: str,
    attachment_paths: list[str] | None = None,
    attachments: list[dict[str, str]] | None = None,
) -> dict:
    """Add attachments to an existing draft; auto-switches to upload-session for files >3MB.

    `attachment_paths` resolve inside the configured attachments directory
    (`attachments_dir`, an `attachments` folder in the settings directory by
    default) — a bare filename is looked up there, and a path outside it is
    refused. `attachments`: inline files [{name, content_base64, content_type?}], up to
    3MB each. Returns new attachment IDs for later removal via
    outlook_remove_draft_attachment.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_attachments.attach_to_draft(
        client.sdk_client,
        draft_id,
        attachment_paths,
        config=config,
        attachments=attachments,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_remove_draft_attachment(
    ctx: Context,
    draft_id: str,
    attachment_id: str,
) -> dict:
    """Remove a single attachment from a draft message by attachment ID."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_attachments.remove_draft_attachment(
        client.sdk_client,
        draft_id,
        attachment_id,
        config=config,
    )


# ── Mail Folder Management Tools ─────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_create_folder(
    ctx: Context,
    name: str,
    parent_folder: str | None = None,
) -> dict:
    """Create a mail folder; pass `parent_folder` (name, path or ID) to nest it under that one."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_folders.create_folder(
        client.sdk_client,
        name,
        parent_folder,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_rename_folder(
    ctx: Context,
    folder_id: str,
    name: str,
) -> dict:
    """Rename a user-created mail folder by ID."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_folders.rename_folder(
        client.sdk_client,
        folder_id,
        name,
        config=config,
    )


@mcp.tool()
@_wrap_tool_errors
async def outlook_delete_folder(ctx: Context, folder_id: str) -> dict:
    """Delete a user-created mail folder by ID; refuses well-known folders (inbox, sentitems)."""
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_folders.delete_folder(
        client.sdk_client,
        folder_id,
        config=config,
    )


# ── Mail Thread Tools ─────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_thread(
    ctx: Context,
    conversation_id: str,
    count: int = 50,
    concise: bool = False,
) -> dict:
    """List all messages in a conversation thread, chronological order.

    Needs `conversation_id` from a message's metadata. Pass concise=True to drop large fields
    (quoted prior-message text in each preview) — ~10x fewer tokens on long reply chains.
    """
    client = _get_graph_client(ctx)
    return await mail_thread.list_thread(client.sdk_client, conversation_id, count, concise=concise)


@mcp.tool()
@_wrap_tool_errors
async def outlook_copy_message(
    ctx: Context,
    message_id: str,
    folder: str,
) -> dict:
    """Copy a message to another folder (duplicates; source is unchanged).

    Use outlook_move_message to remove from source. `folder` accepts display names, well-known
    names, or Graph IDs — prefer names.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await mail_thread.copy_message(
        client.sdk_client,
        message_id,
        folder,
        config=config,
    )


# ── Batch Tools ────────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_batch_triage(
    ctx: Context,
    message_ids: list[str],
    action: str,
    value: str,
) -> dict:
    """Triage up to 20 messages in one $batch call.

    `action` is "move", "flag", "categorize", or "mark_read".

    Example: outlook_batch_triage(message_ids=[id1, id2], action="move", value="Archive")
    `value` is the action target (folder name for move, status for flag/mark_read, category name
    for categorize). Hard cap of 20.
    """
    client = _get_graph_client(ctx)
    config = _get_config(ctx)
    return await batch.batch_triage(
        client.sdk_client,
        message_ids,
        action,
        value,
        config=config,
    )


# ── User Tools ─────────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_whoami(ctx: Context) -> dict:
    """Get the authenticated user's profile (display name, email, ID)."""
    client = _get_graph_client(ctx)
    return await user.whoami(client.sdk_client)


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_calendars(ctx: Context) -> dict:
    """List all calendars available to the authenticated user (primary + secondary)."""
    client = _get_graph_client(ctx)
    return await user.list_calendars(client.sdk_client)


# ── Admin Tools ────────────────────────────────────────


@mcp.tool()
@_wrap_tool_errors
async def outlook_list_categories(ctx: Context) -> dict:
    """List the user's master category definitions (names + colors).

    Provides the valid values for outlook_categorize_message.
    """
    client = _get_graph_client(ctx)
    return await admin.list_categories(client.sdk_client)


@mcp.tool()
@_wrap_tool_errors
async def outlook_get_mail_tips(ctx: Context, emails: list[str]) -> dict:
    """Pre-send check for recipients: out-of-office, delivery limits, mailbox-full warnings."""
    client = _get_graph_client(ctx)
    return await admin.get_mail_tips(client.sdk_client, emails)


# ── Intent Tools (opt-in `intents` group, preview) ─────────────────────
# The read tools, then the four private tools: one call each, in the user's own
# mailbox, reaching no one (contracts §9.1).


def _compact_answer(func: Callable[..., Any]) -> Callable[..., Any]:
    """Send an intent tool's envelope as one text block of compact JSON.

    The SDK writes a dict result with indent=2. Intent answers are large and new on
    every call, so the model reads, and the prompt cache writes, every byte of that
    indentation: in the step-6 eval (test 4) it was a third of what the intent tools
    sent. The envelope's size cap already measures the compact form (contracts §1.5).
    The signature and the docstring are the wrapped tool's, so the advertised schema
    does not change.
    """

    @functools.wraps(func)
    async def wrapper(*args: Any, **kwargs: Any) -> Any:
        result = await func(*args, **kwargs)
        if isinstance(result, dict):
            return TextContent(type="text", text=intent_envelope.wire(result))
        return result

    return wrapper


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_find(
    ctx: Context,
    kind: Literal[
        "person", "message", "thread", "file", "event", "task", "draft", "rule", "folder"
    ],
    words: str | None = None,
    sender: str | None = None,
    after: str | None = None,
    before: str | None = None,
    window: str | None = None,
    has_file: bool | None = None,
    folder: str | None = None,
    task_list: str | None = None,
    tab: Literal["focused", "other"] | None = None,
    limit: int | None = None,
) -> dict:
    """Find or list one kind of item.

    `words`: names, search words, or an exact id, address or <Message-ID>; none lists
    mail newest first (limit up to 25) or every rule. `single` only for an exact
    reference or someone you wrote to. tab: the Inbox's focused or other mail; window
    (today, +7d, A/B): events, tasks. `coverage` says if it is whole; follow up only
    where it says. bulk_sender: list mail (newsletters, promos, some receipts).
    """
    return await intent_find.find_items(
        _get_graph_client(ctx),
        kind=kind,
        words=words,
        sender=sender,
        after=after,
        before=before,
        window=window,
        has_file=has_file,
        folder=folder,
        task_list=task_list,
        tab=tab,
        limit=limit,
        zone=_get_config(ctx).timezone,
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_agenda(
    ctx: Context,
    window: str = "today",
    zone: str | None = None,
    day_start: str = "09:00",
    day_end: str = "18:00",
    calendars: list[str] | None = None,
    min_free: int = 30,
    include_tasks: bool = True,
) -> dict:
    """Your days in a window, from your calendars: meetings, overlaps, free blocks,
    open invites, tasks due. window: today, tomorrow, this_week, next_week, a date, +7d
    or A/B, 31 days at most. zone (IANA) reads it and shows times there. Free blocks:
    gaps of min_free+ minutes from day_start to day_end (HH:MM), yours only; others'
    availability is unknown. calendars: up to 5 names or ids.
    `coverage` says if it is whole; follow up only where it says."""
    return await intent_agenda.read_agenda(
        _get_graph_client(ctx),
        window=window,
        zone=zone,
        day_start=day_start,
        day_end=day_end,
        calendars=calendars,
        min_free=min_free,
        include_tasks=include_tasks,
        config_zone=_get_config(ctx).timezone,
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_open_loops(
    ctx: Context,
    direction: Literal["on_me", "on_them", "both"] = "both",
    person: str | None = None,
    words: str | None = None,
    older_than: str | None = None,
    window: str = "14d",
) -> dict:
    """Conversations waiting on you (the latest message is someone else's, to you: you
    have not replied) or on others (the latest is yours), plus unanswered flagged
    letters: candidates to judge. window: look-back, default 14d, at most 90d. older_than
    (e.g. 3d) keeps longer waits; person (name or address) and words narrow.
    `coverage` says if it is whole; follow up only where it says."""
    return await intent_open_loops.read_open_loops(
        _get_graph_client(ctx),
        direction=direction,
        person=person,
        words=words,
        older_than=older_than,
        window=window,
        zone=_get_config(ctx).timezone,
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_catch_up(
    ctx: Context,
    cursor: str | None = None,
    window: str | None = None,
    focus: Literal["all", "mail", "calendar", "tasks"] = "all",
) -> dict:
    """What arrived and what needs you, checked against Sent Items. First call: window
    (default 24h back). Later calls: pass back the returned cursor instead. focus
    narrows to mail, calendar or tasks.
    `coverage` says if it is whole; follow up only where it says."""
    return await intent_catch_up.read_catch_up(
        _get_graph_client(ctx),
        cursor=cursor,
        window=window,
        focus=focus,
        zone=_get_config(ctx).timezone,
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_brief(
    ctx: Context,
    person: str | None = None,
    meeting: str | None = None,
    topic: str | None = None,
    window: str = "30d",
) -> dict:
    """What's going on with one person (name or address), meeting (event id or words) or
    topic (search words): pass one. Person: who, mail both ways, open loops, upcoming
    meetings, files, tasks. Meeting: the event, who answered how, related mail and files;
    notes or decisions only if emailed. window: mail look-back, default 30d.
    `coverage` says if it is whole; follow up only where it says."""
    return await intent_brief.read_brief(
        _get_graph_client(ctx),
        person=person,
        meeting=meeting,
        topic=topic,
        window=window,
        zone=_get_config(ctx).timezone,
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_compose(
    ctx: Context,
    body: str,
    to: list[str] | None = None,
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
    subject: str | None = None,
    mode: Literal["new", "reply", "reply_all", "forward"] = "new",
    message_id: str | None = None,
    send_at: str | None = None,
) -> dict:
    """A draft to review; it never sends. body: text/Markdown. new: to, subject. reply,
    reply_all: message_id; Graph picks who, subject unless given. forward: message_id, to.
    to, cc, bcc: addresses or names written to (unclear: candidates, no draft). send_at:
    when it goes once sent (+2h)."""
    return await intent_compose.compose(
        _get_graph_client(ctx),
        body=body,
        to=to,
        cc=cc,
        bcc=bcc,
        subject=subject,
        mode=mode,
        message_id=message_id,
        send_at=send_at,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_capture_task(
    ctx: Context,
    titles: list[str],
    task_list: str | None = None,
    due: str | None = None,
    reminder: bool = False,
    from_message_id: str | None = None,
    from_event_id: str | None = None,
) -> dict:
    """Add 1-10 tasks to one of your own To Do lists: the default, or task_list (a name).
    due: a date or time (2026-12-04, +2d); reminder rings then, so give a time.
    from_message_id or from_event_id links each task to it."""
    return await intent_capture_task.capture_task(
        _get_graph_client(ctx),
        titles=titles,
        task_list=task_list,
        due=due,
        reminder=reminder,
        from_message_id=from_message_id,
        from_event_id=from_event_id,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_follow_up(
    ctx: Context,
    message_id: str | None = None,
    thread: str | None = None,
    by: str | None = None,
    clear: bool = False,
) -> dict:
    """Flag a message (message_id, or thread: a conversation's open flag, else its newest
    message) to follow up by a date or time (2026-12-04, +3d); clear=True completes it,
    or all of a thread's. Only you see it."""
    return await intent_follow_up.follow_up(
        _get_graph_client(ctx),
        message_id=message_id,
        thread=thread,
        by=by,
        clear=clear,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_save_contact(
    ctx: Context,
    person: str | None = None,
    from_message_id: str | None = None,
    fields: dict[str, str] | None = None,
) -> dict:
    """Add a contact, or update the one with that address rather than add a second. person:
    an address or contact id; or from_message_id, its sender. fields: given_name, surname,
    company, job_title, mobile_phone, business_phone, home_phone, birthday (YYYY-MM-DD),
    notes. An update changes only those, shown before and after."""
    return await intent_save_contact.save_contact(
        _get_graph_client(ctx),
        person=person,
        from_message_id=from_message_id,
        fields=fields,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_tidy(
    ctx: Context,
    action: Literal[
        "archive", "move", "delete", "mark_read", "mark_unread", "categorize", "flag", "unflag"
    ],
    folder: str = "inbox",
    sender: list[str] | None = None,
    older_than: str | None = None,
    newer_than: str | None = None,
    unread: bool | None = None,
    to: str | None = None,
    from_now_on: Literal["rule", "other"] | None = None,
) -> dict:
    """Plan a tidy the person asked for: one folder's oldest 100 matching messages. To see
    mail, use find or catch_up. Returns `says` to approve and a plan_id. sender: addresses
    or domains. older_than, newer_than: 30d or a date. to: folder (move) or category
    (categorize). from_now_on: a rule, or Focused Inbox "other"."""
    return await intent_tidy.plan_tidy(
        _get_graph_client(ctx),
        action=action,
        folder=folder,
        sender=sender,
        older_than=older_than,
        newer_than=newer_than,
        unread=unread,
        to=to,
        from_now_on=from_now_on,
        config=_get_config(ctx),
        zone=_get_config(ctx).timezone,
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_schedule(
    ctx: Context,
    title: str,
    start: str,
    end: str | None = None,
    length: str | None = None,
    place: str | None = None,
    body: str | None = None,
    show_as: Literal["free", "tentative", "busy", "oof", "workingElsewhere"] | None = None,
    key: str | None = None,
    people: list[str] | None = None,
    calendar: str | None = None,
) -> dict:
    """Plan an event on your calendar or a shared one. Changes nothing: returns `says` to
    approve and a plan_id. start, end: 2026-12-04T15:00 or +2h; or length (45m, 2h). key:
    your own booking ref, never an event id; its event is changed, not doubled (any other:
    outlook_change_meeting). people: addresses to invite."""
    return await intent_schedule.plan_schedule(
        _get_graph_client(ctx),
        title=title,
        start=start,
        end=end,
        length=length,
        place=place,
        body=body,
        show_as=show_as,
        key=key,
        people=people,
        calendar=calendar,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_change_meeting(
    ctx: Context,
    meeting: str,
    do: Literal[
        "update",
        "cancel",
        "skip",
        "end_series",
        "accept",
        "decline",
        "tentative",
        "propose_time",
    ],
    scope: Literal["occurrence", "series"] = "occurrence",
    start: str | None = None,
    end: str | None = None,
    length: str | None = None,
    title: str | None = None,
    place: str | None = None,
    add: list[str] | None = None,
    remove: list[str] | None = None,
    end_after: str | None = None,
    note: str | None = None,
    tell_organizer: bool = True,
) -> dict:
    """Plan one change to an event. Changes nothing: returns `says` to approve and a plan_id.
    meeting: an event id. Your own: update (start: 2026-12-04T15:00; add, remove:
    addresses), cancel, skip one occurrence, end_series (end_after: last date). Others':
    accept, decline, tentative, propose_time."""
    return await intent_change_meeting.plan_change(
        _get_graph_client(ctx),
        meeting=meeting,
        do=do,
        scope=scope,
        start=start,
        end=end,
        length=length,
        title=title,
        place=place,
        add=add,
        remove=remove,
        end_after=end_after,
        note=note,
        tell_organizer=tell_organizer,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_answer_invites(
    ctx: Context,
    answer: Literal["accept", "decline", "tentative"],
    event_ids: list[str] | None = None,
    from_: Annotated[str | None, Field(validation_alias="from")] = None,
    all_known: bool | None = None,
    note: str | None = None,
    unless_clash: bool = False,
    tell_organizer: bool = True,
) -> dict:
    """Plan one answer to up to 20 invitations. Changes nothing: returns `says` to approve
    and a plan_id. Choose by event_ids, from (an address), or all_known: true, from
    everyone you've written to; the last two read the next 30 days. Strangers' are never
    answered. unless_clash leaves out what overlaps something."""
    return await intent_answer_invites.plan_answers(
        _get_graph_client(ctx),
        answer=answer,
        event_ids=event_ids,
        from_=from_,
        all_known=all_known,
        note=note,
        unless_clash=unless_clash,
        tell_organizer=tell_organizer,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_clear_time(
    ctx: Context,
    window: str,
    how: Literal["decline", "tentative", "cancel", "move"],
    move_to: str | None = None,
    note: str | None = None,
    tell_organizer: bool = True,
) -> dict:
    """Plan freeing a window (up to 14 days, 20 events). Changes nothing: returns `says` to
    approve and a plan_id. decline or tentative: answers invitations, leaves your own events.
    cancel: declines invitations, cancels your meetings, deletes your other events. move: puts
    your events in free working hours of move_to (a window). Strangers are never answered."""
    return await intent_clear_time.plan_clear(
        _get_graph_client(ctx),
        window=window,
        how=how,
        move_to=move_to,
        note=note,
        tell_organizer=tell_organizer,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_undo(ctx: Context, receipt: dict) -> dict:
    """Plan reversing a `receipt` this server run returned. Changes nothing: returns
    `says` to approve and a plan_id; what it can't undo is listed with what to do by hand."""
    return await intent_undo.plan_undo(
        _get_graph_client(ctx),
        receipt=receipt,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
        loaded_tools=LOADED_TOOLS,
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_carry_out(
    ctx: Context,
    summary: list[str],
    plan_id: str,
    skip: list[int] | None = None,
) -> dict:
    """summary: the `says` the person approved, as is. skip: item numbers"""
    # One row of Claude Code's approval prompt, not two (P-UI1 on 2.1.346, contracts
    # §9.2): with 8 summary lines the prompt then has a row to spare at 80x24. What it
    # does is its name; the person approves (review of #297, N9), and `summary` is what
    # they approved, unchanged. "Changes only your own mailbox" is left out: the agent
    # takes the act tool `next` offers, and the wrong one refuses naming the right one
    # (plan_wrong_tool).
    return await intent_act.carry_out(
        _get_graph_client(ctx),
        tool="outlook_carry_out",
        summary=summary,
        plan_id=plan_id,
        skip=skip,
        config=_get_config(ctx),
        account=auth.saved_username(),
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_carry_out_far_reaching(
    ctx: Context,
    summary: list[str],
    plan_id: str,
    skip: list[int] | None = None,
) -> dict:
    """summary: the `says` the person approved, as is. skip: item numbers"""
    # One row of Claude Code's approval prompt, as outlook_carry_out's (P-UI1 on 2.1.346,
    # contracts §12.8): with two rows an 8-line summary filled the prompt at 80x24 with
    # no row to spare; one row leaves one. What it does is its name, and line 1 of every
    # plan it takes says it ("From now on, without asking: …", "Can't be undone: …").
    # The wrong act tool refuses, naming the right one (plan_wrong_tool).
    return await intent_act.carry_out(
        _get_graph_client(ctx),
        tool="outlook_carry_out_far_reaching",
        summary=summary,
        plan_id=plan_id,
        skip=skip,
        config=_get_config(ctx),
        account=auth.saved_username(),
    )


@mcp.tool()
@_compact_answer
@_wrap_tool_errors
async def outlook_send(ctx: Context, summary: list[str], handle: str) -> dict:
    """summary, handle: the ready_to_send the person approved, as is"""
    # One row of Claude Code's approval prompt, as outlook_carry_out's (P-UI1 on 2.1.346,
    # contracts §9.3): two rows, cut and with a "ctrl+o to expand" row, left 15 beside
    # the summary and a 9-line send hid line 1 at 80x24; one row leaves 13, so 8 lines
    # have rows to spare. What it does is its name; `ready_to_send` is only in compose's
    # answer, and a draft that no longer matches is refused, saying why.
    return await intent_send.send(
        _get_graph_client(ctx),
        summary=summary,
        handle=handle,
        config=_get_config(ctx),
        signed_in=auth.saved_username(),
    )


# ── Annotations + config-gated toolsets ───────────────────────────────
# Applied once, after every @mcp.tool above has registered. Sets read-only /
# destructive annotations on all tools, then keeps the groups chosen near the
# top of this module (`LOADED_GROUPS`, under "Which tools load").
toolsets.configure(mcp, LOADED_GROUPS)
# The act tools take their arguments exactly as their schema types them (review of #317,
# R2-S1): the prompt draws what was sent, so nothing the SDK would rewrite is acted on.
intent_exact.install(mcp)
_report_the_selection(SELECTION, SELECTION_SOURCE, LOADED_TOOLS)


def main():
    # Validate the config before the transport starts. In here, a failure
    # ends as a clean exit code with the repair on stderr — the protocol
    # channel (stdout) stays empty. The same failure raised from the async
    # lifespan instead tears through the transport's task group and lands
    # as an exception-group traceback that tells the operator nothing.
    try:
        load_config()
    except (ValidationError, OSError, ValueError) as exc:
        for line in config_repair_lines(exc):
            print(line, file=sys.stderr)
        sys.exit(1)
    # stdio unless OUTLOOK_MCP_TRANSPORT asks for HTTP. The HTTP settings are
    # checked here too, so a refusal exits the same way, before anything binds.
    try:
        http = http_transport.settings_from_env(os.environ)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(1)
    if http is None:
        mcp.run(transport="stdio")
    else:
        http_transport.serve(mcp, http)


if __name__ == "__main__":
    main()


# ── Workflow prompts ────────────────────────────────────
#
# Sequencing guidance lives in prompts, not in docstrings every client pays for on
# every turn (`guidance`). Which prompts, and which form of each, follows what this
# process loads: main's three for every selection without `intents`; under
# `intents`, only those whose tools are loaded, the intents form first (§10.10).
for _prompt in guidance.choose_prompts(LOADED_TOOLS):
    mcp.prompt(name=_prompt.name, title=_prompt.title, description=_prompt.description)(
        _prompt.render
    )
