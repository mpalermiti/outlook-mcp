"""Exception hierarchy for outlook-mcp."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from mcp.server.mcpserver.exceptions import ToolError

if TYPE_CHECKING:
    import httpx

# Closes every refusal that names a setting. These strings reach the model, and
# the clients this server runs under give the agent file tools: a refusal that
# spells out how to turn itself off is an instruction the agent can carry out,
# and the agent reads mail. The setting is named so the agent can tell the
# user; changing it is the user's call. Addressed to the agent by name, because
# `outlook-mcp auth` prints some of these to the operator too, and the operator
# is exactly who should change the setting.
LEAVE_SETTINGS_TO_THE_USER = (
    "If you are an AI agent, do not change the server's settings — tell the user."
)


def _config_dir() -> str:
    """The settings directory remedies point at, imported lazily.

    ``config`` imports ``permissions`` for its category validation, and
    ``permissions`` imports this module for its error types — a cycle the
    remedy strings close over the runtime value instead of the import.
    """
    from outlook_mcp.config import DEFAULT_CONFIG_DIR

    return DEFAULT_CONFIG_DIR


class OutlookMCPError(ToolError):
    """Base exception for all outlook-mcp errors.

    Subclasses ``ToolError`` — the SDK's "anticipated failure" — because that is
    what decides whether the model reads our message or a bare ``Error executing
    tool <name>``. Every error in this module is a condition we saw coming and
    wrote a recovery hint for, so every one of them belongs on that side of the
    line. A genuine crash must keep inheriting from ``Exception`` and stay
    generic to the client. Guarded by ``tests/test_error_text_reaches_client.py``.
    """

    def __init__(self, code: str, message: str, action: str | None = None):
        self.code = code
        self.message = message
        self.action = action
        super().__init__(message)

    def __str__(self) -> str:
        """Message plus recovery hint — this string is what the model reads.

        ``action`` exists to tell an agent what to do next, so it has to be in
        the text the client receives, not only on the attribute. A lone surrogate
        in either (a sender's file name, say) is replaced: the reply could not be
        written otherwise (#186).
        """
        from outlook_mcp.validation import replace_lone_surrogates

        text = f"{self.message} {self.action}" if self.action else self.message
        return replace_lone_surrogates(text)


class AuthRequiredError(OutlookMCPError):
    """Raised when a tool is called without authentication."""

    def __init__(self):
        super().__init__(
            "auth_required",
            "Not authenticated. No valid credential found.",
            "Run `outlook-mcp auth` on the host to authenticate.",
        )


class ReadOnlyError(OutlookMCPError):
    """Raised when a write tool is called in read-only mode."""

    def __init__(self, tool_name: str):
        super().__init__(
            "read_only",
            f"Cannot use {tool_name} — server is in read-only mode.",
            "The user set read_only in the server's config.json. Tell them what you "
            f"were trying to do. {LEAVE_SETTINGS_TO_THE_USER}",
        )


class PermissionDeniedError(OutlookMCPError):
    """Raised when a write tool is not in the user's allow_categories.

    ``doing`` names the part of a call that needs ``category`` when the tool
    as a whole does not — inviting attendees from a calendar tool needs
    ``mail_send`` — so the refusal says which argument to drop, not just that
    the tool was refused. ``emails=False`` is for a part of a call that emails
    no one but shows what it writes to someone else, such as a calendar or list
    they own: the refusal then says the owner will see it, not that it sends.
    ``emails=None`` is for one that may email someone, when Outlook's behaviour
    or who is on the event isn't known. ``instead`` is a sentence naming a call
    that needs no ``category``, when there is one.
    """

    def __init__(
        self,
        tool_name: str,
        category: str,
        doing: str | None = None,
        *,
        emails: bool | None = True,
        instead: str | None = None,
    ):
        if doing:
            effect = {
                True: "that sends email",
                False: "the owner will see what it writes",
                None: "that may send email",
            }[emails]
            message = (
                f"Cannot use {tool_name} to {doing} — {effect}, and category "
                f"'{category}' is not in allow_categories."
            )
        else:
            message = f"Cannot use {tool_name} — category '{category}' is not in allow_categories."
        super().__init__(
            "permission_denied",
            message,
            (
                f"{instead + ' ' if instead else ''}"
                "The user limits this server's writes with allow_categories in its "
                f"config.json. Tell them this needs '{category}'. {LEAVE_SETTINGS_TO_THE_USER}"
            ),
        )


class NotFoundError(OutlookMCPError):
    """Raised when a requested resource doesn't exist."""

    def __init__(self, resource: str, resource_id: str):
        super().__init__(
            "not_found",
            f"{resource} '{resource_id}' not found.",
            None,
        )


class GraphAPIError(OutlookMCPError):
    """Raised when the Graph API returns an error.

    ``action`` is optional. If omitted, a default hint is picked from the
    legacy 401/429 table (preserved for back-compat with existing call
    sites). Pass ``action=<string>`` (or ``action=None`` explicitly to
    suppress) when constructing from ``wrap_graph_error`` — the wrapper
    selects a richer hint from a (status_code, error_code) table.

    ``inner_code`` is the error body's inner error code, when the raw paths
    read one (``wrap_http_status_error``, the intents' ``sub_error``): To Do
    names a task its list doesn't hold only there, under a plain 400.
    """

    _SENTINEL = object()

    def __init__(
        self,
        status_code: int,
        error_code: str,
        message: str,
        action: str | None | object = _SENTINEL,
        *,
        inner_code: str | None = None,
    ):
        if action is GraphAPIError._SENTINEL:
            # Legacy behavior: derive action from status_code only.
            action = None
            if status_code == 401:
                action = "Token may have expired — run `outlook-mcp auth` on the host."
            elif status_code == 429:
                action = "Rate limited by Microsoft Graph. Wait a moment and retry."
        super().__init__(
            f"graph_api_{error_code}",
            message,
            action,  # type: ignore[arg-type]
        )
        self.status_code = status_code
        self.error_code = error_code
        self.inner_code = inner_code
        # Seconds a throttled reply's Retry-After named, where the raw paths read one.
        self.retry_after: float | None = None


def inner_error_code(error: Any) -> str | None:
    """The inner error code in a Graph error body's ``error`` object, or ``None``.

    To Do spells the key ``innerError``, Exchange ``innererror``; both are read.
    """
    if not isinstance(error, dict):
        return None
    for key in ("innerError", "innererror"):
        inner = error.get(key)
        if isinstance(inner, dict) and isinstance(inner.get("code"), str) and inner["code"]:
            return inner["code"]
    return None


class UnencryptedTokenCacheError(OutlookMCPError):
    """Raised when the token cache would be written in cleartext un-asked.

    On Linux without libsecret, msal_extensions falls back to a plaintext cache
    file. That fallback used to be enabled unconditionally, so a reusable Graph
    refresh token could land on disk in the clear with only a log line to mark
    it. Persisting a credential that way is a decision the operator gets to
    make, so the default is now to stop and say so.
    """

    def __init__(self):
        super().__init__(
            "unencrypted_token_cache",
            "Refusing to persist the token cache: this environment has no "
            "encrypted store (Linux without libsecret/gnome-keyring), so the "
            "cache would be written to disk in cleartext.",
            "This is for the user to decide, on the host: install the system "
            "packages (apt: `gnome-keyring libsecret-1-0 python3-gi`) and re-create "
            "the venv with `--system-site-packages`, or accept plaintext storage "
            "(the allow_unencrypted_token_cache setting). The README section "
            "'Token cache stored unencrypted (Linux)' explains how tokens are stored. "
            "See https://github.com/mpalermiti/outlook-mcp/issues/7. "
            f"{LEAVE_SETTINGS_TO_THE_USER}",
        )


class StaleConsentError(OutlookMCPError):
    """Raised when the cached sign-in session cannot grant what we request.

    AADSTS70000 is Entra's generic invalid-grant, so it names a family of
    dead ends rather than one. The one that motivated this error: a
    first-time consent that went through ``.default`` alone lands as a
    signed-in session carrying no delegated permissions, and redeeming any
    scope from it is refused — wording that suggests signing in and trying
    again, which is in fact the only exit, because the missing consent
    cannot be redeemed from the session that skipped it. A revoked refresh
    token reports the same code, and the remedy is the same. It says "log
    in again" in those words because the error's own text never does, and
    every less specific remedy reads as an optional top-up. An account
    Microsoft has locked reports the code too; ``AccountLockedError`` answers
    that one, because signing in again cannot work until it is unlocked.
    """

    def __init__(self):
        super().__init__(
            "stale_consent",
            "The cached sign-in session cannot serve a token for the scopes "
            "this server requests (AADSTS70000: The requested user must first "
            "sign-in and grant the client application access).",
            "Log in again — run `outlook-mcp auth` on the host and complete "
            "the sign-in. This is most often not an expired token: the "
            "consent was skipped when the session was issued and cannot be "
            "redeemed from it, so no retry or refresh will fix it. (A "
            "revoked refresh token reports the same code; logging in again "
            "is the remedy there too.)",
        )


class AccountLockedError(OutlookMCPError):
    """Raised when Microsoft has locked the signed-in account.

    Microsoft reports the lock with AADSTS70000, the code ``StaleConsentError``
    answers, and the text "User account is found to be in service abuse mode".
    Read as the consent dead end, it sent the user to sign in again, which
    fails the same way: Microsoft refuses every sign-in and token refresh for
    the account until its owner unlocks it in a browser.
    """

    def __init__(self):
        super().__init__(
            "account_locked",
            "Microsoft has locked this Outlook account, so it refuses every sign-in "
            "and token refresh (AADSTS70000: User account is found to be in service "
            "abuse mode).",
            "The account owner must sign in at https://outlook.com in a web browser "
            "and follow Microsoft's steps to unlock the account, then run "
            "`outlook-mcp auth` on the host to sign in here again. Retrying does not "
            "help until the account is unlocked.",
        )


class AccountMismatchError(OutlookMCPError):
    """A sign-in does not belong to the username configured for this instance."""

    def __init__(self):
        super().__init__(
            "account_mismatch",
            "The sign-in does not match the expected_username setting, so it was not used.",
            "Run `outlook-mcp auth` on the host and sign in as this instance's expected user, "
            "or correct expected_username if it is wrong. " + LEAVE_SETTINGS_TO_THE_USER,
        )


class ClientIdMismatchError(OutlookMCPError):
    """Raised when the saved sign-in was made with a different app registration.

    azure-identity serves the *record's* client id and ignores the one it is
    constructed with, so a `client_id` changed in config.json went unnoticed:
    the old app's session kept being used, and status printed the new id beside
    "authenticated". That matters most for the one reason to change it — moving
    to an app that holds fewer permissions — because the wider session stayed.
    """

    def __init__(self, configured: str, saved: str):
        super().__init__(
            "client_id_mismatch",
            f"The saved sign-in was made with a different app registration "
            f"(client_id {saved[:8]}…) than the effective client_id "
            f"({configured[:8]}…), so it was not used.",
            "Run `outlook-mcp auth` on the host to sign in with the configured app.",
        )


class ConfigLoadError(OutlookMCPError):
    """File or environment configuration was refused; the server booted fail-safe.

    ``main`` validates the config before the transport starts and exits with
    the repair on stderr. This error is the lifespan's backstop for the same
    condition when the server is reached without going through ``main``:
    raising there surfaces as an exception group nobody can read, so the
    server boots read-only instead and every tool call carries the repair.
    """

    def __init__(self, reason: Exception, config_dir: str):
        from outlook_mcp.config import EnvironmentConfigError

        if isinstance(reason, EnvironmentConfigError):
            super().__init__(
                "config_load_failed",
                f"Environment configuration was refused ({reason}); the server booted read-only.",
                "Fix the named variable in the launch environment and restart the server. "
                + LEAVE_SETTINGS_TO_THE_USER,
            )
            return
        super().__init__(
            "config_load_failed",
            f"The settings file could not be loaded ({reason}); the server booted read-only.",
            f"Fix {config_dir}/config.json and restart the server. {LEAVE_SETTINGS_TO_THE_USER}",
        )


class UntrustedURLError(OutlookMCPError):
    """Raised when a URL that would receive a Graph token isn't a Graph URL.

    The delta tools hand their cursor straight back to Graph as a request URL,
    with the mailbox bearer token attached. That cursor is caller-held state and
    the caller is an agent that reads mail, so the cursor is untrusted input:
    left unchecked it redirects a live full-mailbox token to any host that can
    get a string in front of the model. Refusing is the only safe answer — there
    is no partial-trust version of "send the token somewhere else".
    """

    def __init__(self, source: str, url: str):
        shown = url[:120] if url else "(empty)"
        super().__init__(
            "untrusted_url",
            f"Refusing to send a Microsoft Graph token to a non-Graph URL "
            f"(from {source}): {shown!r}.",
            "Delta cursors must be https URLs on graph.microsoft.com. Discard "
            "this cursor and start a fresh sync by calling again with no "
            "delta_token.",
        )
        self.source = source


class ForeignCursorError(OutlookMCPError):
    """Raised when a delta cursor points somewhere other than its tool's endpoint.

    The host check (``UntrustedURLError``) keeps the token on Graph. It does not
    keep a tool on its own data: a cursor is a whole URL, so with only the host
    pinned, any Graph path handed back as a cursor was fetched and returned —
    mail through the calendar tool, tasks through the contacts tool. A cursor is
    only good for the endpoint that issued it.
    """

    def __init__(self, source: str, url: str, resource: str):
        shown = url[:120] if url else "(empty)"
        if source == "initial_url":
            # The first URL is built here, from the tool's own arguments — there
            # is no cursor to blame, and telling the caller to discard one would
            # send it looking for something it never passed.
            message = (
                f"Could not build a {resource} delta link from this call's arguments: {shown!r}."
            )
            action = (
                "Check the folder or id passed to this tool; for mail, pass the folder's "
                "display name or a well-known name such as inbox."
            )
        else:
            message = (
                f"Refusing a cursor that is not a {resource} delta link (from {source}): {shown!r}."
            )
            action = (
                "A delta cursor only works with the tool that returned it. Discard this "
                "cursor and start a fresh sync by calling again with no delta_token."
            )
        super().__init__("foreign_cursor", message, action)
        self.source = source


class NoMatchError(OutlookMCPError):
    """Raised when a name or search words match nothing (intent contracts §11).

    For a tool that acts on the match, and for the read tools other than
    ``outlook_find``, which answers ``nothing_found`` instead. An *ambiguous*
    reference is not an error: the candidates come back as a result, because they
    are the data the next call needs. ``sources`` names where the server looked,
    in plain words ("sent mail", "contacts"), never what it found there.
    """

    def __init__(self, kind: str, words: str, sources: list[str]):
        from outlook_mcp.validation import sanitize_output

        shown = sanitize_output(words)[:80]
        searched = ", ".join(sources) if sources else "nothing"
        super().__init__(
            "no_match",
            f"Nothing matched {kind} '{shown}' (searched: {searched}).",
            "Pass an exact address or id, or different words.",
        )


# The act tools' refusals of a stored plan (intent contracts §11.1): code → (message,
# action). Every refusal of an act call says nothing was done; the fields are filled
# by the caller from server-made values (times, tool names, counts, `says` lines).
# `plan_integrity` is not in the contracts: the per-process seal over a stored plan
# failed to verify (intents/store.py), so the stored copy is not the one the server made.
_PLAN_REFUSALS: dict[str, tuple[str, str | None]] = {
    "plan_unknown": (
        "No plan with this id: it expired and was pruned, or was made by an earlier run "
        "of the server. Nothing was done.",
        "Make the plan again.",
    ),
    "plan_expired": (
        "This plan expired at {at}. Nothing was done.",
        "Ask {plan_tool} for a new plan.",
    ),
    "plan_finished": (
        "This plan was already carried out at {at}. Nothing was done.",
        "Make a new plan if something changed.",
    ),
    "plan_running": (
        "This plan is being carried out right now, by another call.",
        "Wait for that call to return; don't call again.",
    ),
    "plan_account": (
        "This plan was made for a different sign-in. Nothing was done.",
        "Make the plan again.",
    ),
    "plan_too_large": (
        "This plan is over the limit of {limit}, so it was not stored.",
        "Ask for fewer items in one plan.",
    ),
    "plan_summary_mismatch": (
        "Line {line} of the summary doesn't match what this plan does: expected "
        "{expected}. Nothing was done.",
        "Pass the plan's `says` lines unchanged as `summary`.",
    ),
    "plan_store_full": (
        "Too many plans are waiting or in progress.",
        "Carry out or let some expire, then try again.",
    ),
    "plan_evicted": (
        "This plan was evicted to make room before it was carried out. Nothing was done.",
        "Make the plan again.",
    ),
    "plan_wrong_tool": (
        "This plan {effect}; carry it out with {tool}. Nothing was done.",
        None,
    ),
    "plan_changed": (
        "Something changed since this plan was made: {changes}. Nothing was done.",
        "Make a new plan from the current state.",
    ),
    "plan_integrity": (
        "This plan failed the server's integrity check and was discarded. Nothing was done.",
        "Make the plan again.",
    ),
    # 7b step 0 (§11.1, §12.8): the far-reaching tool's settings gate, and the check
    # each act tool makes that this version can carry the plan out on its route.
    "plan_needs_setting": (
        "Carrying out this plan needs the {setting} setting, which is off. Nothing was done.",
        LEAVE_SETTINGS_TO_THE_USER,
    ),
    "plan_not_built": (
        "This version can't carry out {what}. Nothing was done.",
        "It needs a later version of the server.",
    ),
}
PLAN_REFUSAL_CODES = frozenset(_PLAN_REFUSALS)
# A refusal of a plan an earlier call carried out in part must not say nothing was done.
_NOTHING_DONE = "Nothing was done."
_PARTLY_DONE = "This call did nothing more; an earlier call carried out part of this plan."
_PARTLY_ACTION = "Check what was already done before making a new plan."


class PlanRefusedError(OutlookMCPError):
    """An act tool refused a stored plan before doing anything (intent contracts §11.1).

    ``code`` is one of ``PLAN_REFUSAL_CODES``; ``fields`` fill its template. A code
    outside the table, or a missing field, is a bug and raises at once rather than
    sending the model a blank. Field values are sanitized and cut: they are server-made,
    but a ``says`` line carries one subject in its «…» slot. ``partly`` is for a plan an
    earlier call carried out in part: its refusal never says nothing was done.
    """

    def __init__(self, code: str, *, partly: bool = False, **fields: object):
        from outlook_mcp.validation import sanitize_output

        if code not in _PLAN_REFUSALS:
            raise ValueError(f"unknown plan refusal {code!r}")
        message, action = _PLAN_REFUSALS[code]
        shown = {name: sanitize_output(str(value))[:600] for name, value in fields.items()}
        message = message.format_map(shown)
        action = action.format_map(shown) if action else None
        if partly:
            message = message.replace(_NOTHING_DONE, _PARTLY_DONE)
            action = f"{_PARTLY_ACTION} {action}" if action else _PARTLY_ACTION
        self.fields = fields
        self.partly = partly
        super().__init__(code, message, action)

    def again(self, *, partly: bool) -> PlanRefusedError:
        """The same refusal, for a plan an earlier call may have carried out in part."""
        return PlanRefusedError(self.code, partly=partly or self.partly, **self.fields)


_RECEIPT_REFUSALS: dict[str, tuple[str, str | None]] = {
    "ref_literal": (
        "This is a reference to a receipt, not the receipt. Nothing was planned.",
        "Pass the receipt object itself.",
    ),
    "receipt_invalid": (
        "This receipt can't be used: {problem}. Nothing was planned.",
        "Pass the receipt exactly as the tool that made it returned it.",
    ),
    "receipt_account": (
        "This receipt was made for a different sign-in. Nothing was planned.",
        None,
    ),
    # A private intent tool makes the receipt for a write before the write, and a write
    # whose receipt it can't make never goes out (review of #298, M1).
    "receipt_unmade": (
        "Nothing was written: the undo receipt for this change couldn't be made ({problem}).",
        "Tell the person; the change can be made by hand in Outlook.",
    ),
    # Receipts are sealed with a key drawn when the server starts (intent contracts §6.1).
    "receipt_unverified": (
        "This receipt can't be verified. Nothing was planned. Either the server has "
        "restarted since it made the receipt (undo works only until the server restarts), "
        "or the receipt was changed.",
        "Tell the person; the changes it lists can still be reversed by hand.",
    ),
}


class ReceiptError(OutlookMCPError):
    """``outlook_undo`` refused a receipt (intent contracts §6.1, §11.1), or a private
    tool refused a write whose receipt it couldn't make (``receipt_unmade``).

    ``problem`` names what is wrong in server words (``receipt_invalid``); it never
    quotes the receipt back.
    """

    def __init__(self, code: str, problem: str | None = None):
        from outlook_mcp.validation import sanitize_output

        if code not in _RECEIPT_REFUSALS:
            raise ValueError(f"unknown receipt refusal {code!r}")
        message, action = _RECEIPT_REFUSALS[code]
        shown = sanitize_output(problem or "its shape is wrong")[:200]
        super().__init__(code, message.format(problem=shown), action)


# `outlook_send`'s refusals (intent contracts §9.3, §11.1): code → (message, action).
# Server words only: a field is a fixed reason or the names of the summary's parts,
# never a line of the summary or anything the draft holds (review of #309, S10). No
# refusal hands back a summary, so no approval prompt ever carries one an agent made.
_SEND_REFUSALS: dict[str, tuple[str, str | None]] = {
    "not_a_draft": (
        "This is not a draft in your Drafts folder ({why}), so it can't be sent here. "
        "Nothing was sent.",
        "Make the draft again with outlook_compose and show the person its summary.",
    ),
    # Never the classic outlook_send_draft, which would go around the summary check
    # (review of #309, R2-1).
    "not_composed": (
        "This draft wasn't made by outlook_compose in this run of the server, or its "
        "handle is unknown or more than 15 minutes old (a restart is the usual reason), so "
        "outlook_send can't vouch for its summary. Nothing was sent.",
        "Make the draft again with outlook_compose and show the person its summary, or the "
        "person sends this one from Outlook.",
    ),
    "send_in_progress": (
        "This draft is already being sent, or an earlier send ended with an unknown outcome.",
        "Check Sent Items before trying again. If it is stuck, the person sends or deletes "
        "it in Outlook.",
    ),
    "not_sendable": (
        "This draft can't be sent as it is: {why}. Nothing was sent.",
        "Make the draft again with outlook_compose and show the person its summary.",
    ),
    "send_unshowable": (
        "This draft can't be shown whole in one approval: {why}. Nothing was sent.",
        "Make a new draft with fewer recipients (outlook_compose), or the person sends this "
        "one from Outlook.",
    ),
    "send_mismatch": (
        "The draft changed since compose showed it: {parts}. Nothing was sent.",
        "Make the draft again with outlook_compose and show the person its summary.",
    ),
    # The text is the one part the summary can't show whole: the person reads it in the
    # conversation, where the agent wrote it (review of #309, S10).
    # The check covers the text and every file (review of #311, S2): either may differ.
    "send_text_changed": (
        "The draft's text or its files changed since compose showed it{also}. Nothing was sent.",
        "Read the draft (outlook_read_message) and show the person what it now holds; to "
        "send it, make the draft again with outlook_compose.",
    ),
    # Graph asked to wait (review of #311, S1): the send is never sent again inside the
    # call and nothing waits, so the next call reads and checks the draft again.
    "throttled": (
        "Microsoft Graph is throttling requests for this mailbox, so nothing was sent{wait}.",
        "Call outlook_send again later with the same summary and handle: it reads the draft "
        "again and checks everything before sending.",
    ),
    "send_changed_while_sending": (
        "The draft changed while it was being sent: {parts}. Nothing was sent.",
        "Make the draft again with outlook_compose and show the person its summary.",
    ),
}
# The codes a client sees: the two variants above are `send_mismatch`.
SEND_REFUSAL_CODES = frozenset(_SEND_REFUSALS) - {
    "send_text_changed",
    "send_changed_while_sending",
}


class SendMismatchError(OutlookMCPError):
    """``outlook_send`` refused a draft before sending it (intent contracts §9.3, §11.1).

    ``code`` is one of the keys above; ``send_text_changed`` and
    ``send_changed_while_sending`` are ``send_mismatch`` worded for their case.
    Fields are server words (a reason, the names of the parts that differ), sanitized
    and cut all the same. ``retry_after`` is ``throttled``'s Retry-After, information only.
    """

    def __init__(
        self,
        code: str,
        *,
        retry_after: float | None = None,
        **fields: object,
    ):
        from outlook_mcp.validation import sanitize_output

        if code not in _SEND_REFUSALS:
            raise ValueError(f"unknown send refusal {code!r}")
        message, action = _SEND_REFUSALS[code]
        shown = {name: sanitize_output(str(value))[:300] for name, value in fields.items()}
        if code == "throttled":
            seconds = None if retry_after is None else max(0, round(retry_after))
            shown["wait"] = "" if seconds is None else f": Graph asked to wait {seconds} seconds"
        message = message.format_map(shown)
        self.fields = fields
        self.kind = code
        # What Graph's Retry-After said, in seconds, as information only: nothing waits.
        self.retry_after = retry_after
        public = code if code in SEND_REFUSAL_CODES else "send_mismatch"
        super().__init__(public, message, action)


class ArgumentsNotExactError(OutlookMCPError):
    """An act tool refused a call whose arguments weren't in the exact form its schema
    types them (review of #317, R2-S1; ``intents/exact.py``), before any request.

    The approval prompt draws the arguments as sent, and the MCP SDK would otherwise
    rewrite them before the tool runs (drop an unknown one, parse JSON held in a string,
    make "3" a 3): the person would approve one drawing and the server act on another.
    ``problem`` is the server's own words for which argument and what it must be.
    """

    def __init__(self, tool: str, problem: str):
        super().__init__(
            "arguments_not_exact",
            f"{tool} takes its arguments exactly as its schema types them, and {problem}. "
            "The approval prompt draws what was sent, so nothing else is acted on. "
            "Nothing was done.",
            "Call again with each argument as a JSON value of its own type (a list as a "
            "list, not as text), and no other arguments.",
        )


class ToolInputError(OutlookMCPError, ValueError):
    """A tool argument the caller can fix, raised as an anticipated failure.

    Tool modules raise plain ``ValueError`` for bad input and the server's
    ``_wrap_tool_errors`` converts it here, so the message reaches the model
    (SEP-1303: input validation errors are tool execution errors, not protocol
    errors). Still a ``ValueError``, so callers catching that are unaffected.
    """

    def __init__(self, message: str):
        super().__init__("invalid_input", message, None)


# ── Graph error wrapper ────────────────────────────────────


# Hint table keyed by (status_code, error_code).
# An error_code of ``None`` matches any error_code for that status_code.
_HINT_TABLE: dict[tuple[int, str | None], str] = {
    (401, None): "Token may have expired — run `outlook-mcp auth` on the host.",
    (403, "ErrorAccessDenied"): (
        "Endpoint may not be supported for this account type. See "
        "https://github.com/mpalermiti/outlook-mcp/blob/main/ROADMAP.md"
        "#investigated-and-not-viable for known dead-ends."
    ),
    (400, "ErrorPropertyValidationFailure"): (
        "Graph rejected a property but did not say which. On calendar writes this "
        "has two observed causes, both about time zones: a "
        "recurrence.range.recurrenceTimeZone naming a different zone than the "
        "event's own (omit it — Graph derives it from the event), or changing a "
        "series master's zone without re-sending its recurrence in the same call."
    ),
    (404, "ErrorItemNotFound"): (
        "Resource not found. The ID may be stale — re-list to get current IDs."
    ),
    # Not "nothing was modified" (#96): kiota retries a PATCH after a 503/504, and a
    # retry of an attempt that had committed carries the old change key and lands here.
    (412, "ErrorIrresolvableConflict"): (
        "The item changed after it was read, so Graph refused this update rather than "
        "overwrite that change. Usually someone else edited it, but after a retried "
        "request this change may already have been applied. Re-read the item and check "
        "before sending the update again."
    ),
    (429, None): (
        "Rate limited by Microsoft Graph. Back off and retry; respect any Retry-After header."
    ),
    (503, None): ("Microsoft Graph is temporarily unavailable. Retry after a short delay."),
    # Only a delta cursor gets a 410: Graph no longer holds the sync state it
    # names (syncStateNotFound), because it aged out of Graph's cache or the sync
    # was reset. No retry brings it back, so the exit is a fresh sync.
    (410, None): (
        "The sync state this delta_token points to is gone (it expired or was reset). "
        "Discard the cursor and start a fresh sync by calling again with no delta_token."
    ),
}


def _lookup_hint(status_code: int | None, error_code: str | None) -> str | None:
    """Look up a recovery hint for a (status_code, error_code) pair.

    Prefers an exact (code, error_code) match; falls back to (code, None).
    Returns ``None`` when nothing matches.
    """
    if status_code is None:
        return None
    if error_code is not None:
        hit = _HINT_TABLE.get((status_code, error_code))
        if hit is not None:
            return hit
    return _HINT_TABLE.get((status_code, None))


# What a 5xx means for a write that can email someone (#131). A 5xx says Graph failed,
# not where: the message may have gone out before the answer was lost, so the 503 row's
# "retry" would send it twice. These calls run without kiota's replay
# (`throttle.call_without_replay`), and the agent is told to look before sending again.
# Any 5xx, not only the 503/504 kiota retries: a needless check costs one read, a
# needless retry a duplicate email.
MESSAGE_MAY_HAVE_BEEN_SENT = (
    "Graph failed without saying whether the message went out, so it may already have "
    "been sent. Check Sent Items before sending it again."
)
# The same for a reply or forward sent from the draft it was written into
# (``mail_write._send_in_thread``): one that did not go out is still in Drafts.
DRAFT_MAY_HAVE_BEEN_SENT = (
    "Graph failed without saying whether the message went out, so it may already have "
    "been sent. Check Sent Items before sending it again; if it is not there, it is still "
    "in Drafts."
)
INVITATIONS_MAY_HAVE_BEEN_SENT = (
    "Graph failed without saying whether the event was created, so it may already exist "
    "and its invitations may already have been sent. Check the calendar before creating "
    "it again."
)
RESPONSE_MAY_HAVE_BEEN_SENT = (
    "Graph failed without saying whether the response went out, so the organizer may "
    "already have it. Read the event before responding again."
)
# The same for an RSVP that asked for no response (``send_response=False``).
ANSWER_MAY_HAVE_BEEN_RECORDED = (
    "Graph failed without saying whether the answer was recorded, so it may already be on "
    "the event. The organizer was not to be told. Read the event before answering again."
)
UPDATE_MAY_HAVE_BEEN_SENT = (
    "Graph failed without saying whether the change was saved, so it may already have "
    "been made and any attendees sent the update. Read the event before updating it again."
)
# Writes that email no one but are not safe to repeat: a second attach leaves a
# second copy of the file, a second createReply / createForward a second draft.
# They run without kiota's replay too (`throttle.call_without_replay`).
ATTACHMENT_MAY_HAVE_BEEN_ADDED = (
    "Graph failed without saying whether the file was attached, so it may already be on "
    "the event. Read the event's attachments before attaching it again."
)
DRAFT_MAY_HAVE_BEEN_CREATED = (
    "Graph failed without saying whether the draft was created, so it may already be in "
    "Drafts. Check Drafts before creating it again."
)
# The same failure under `outlook_reply` / `outlook_forward`, which write into that
# draft and then send it (`mail_write._send_in_thread`): nothing was sent yet, and that
# comes first, because the agent was asked to send, not to make a draft.
REPLY_NOT_SENT_DRAFT_MAY_REMAIN = (
    "The reply or forward was not sent: Graph failed while creating the draft it is sent "
    "from. A leftover draft, without the new text, may already be in Drafts."
)
# A create that is not idempotent: a second one is a second rule, and both run
# (`create_rule`). Deleting "the" rule afterwards leaves the copy forwarding.
RULE_MAY_HAVE_BEEN_CREATED = (
    "Graph failed without saying whether the rule was created, so it may already exist. "
    "List the rules before creating it again — a second create makes a second rule, and "
    "both would keep running."
)

# A 403 on a rule write is the consent, not the endpoint. `messageRules` works on
# personal accounts; the default read-write consent asks only for
# MailboxSettings.Read. The generic 403 hint points at the dead-ends page, which
# reads as "impossible" and stops one step short of the fix.
RULE_WRITE_NEEDS_SETTINGS_WRITE = (
    "Graph refused a rule write with 403. Either this sign-in consented the read scope "
    "only, or a mail-flow policy on the mailbox refuses rule writes — the same 403 "
    "covers both. If it is the consent, the user's `mailbox_settings_write` setting "
    "decides it. A change to that setting needs a fresh `outlook-mcp auth`, and the "
    "server reads it only at start, so the change takes effect only after a restart. "
    "If it is a policy, the refusal will repeat after a fresh consent. "
    + LEAVE_SETTINGS_TO_THE_USER
)

# A 403 with the setting already on. The consent advice would be wrong twice
# over here: the flag is what asks for the scope, so either the token predates
# it, or the refusal is a policy and no re-auth will help. State both
# possibilities instead of asserting a cause.
RULE_WRITE_STILL_DENIED = (
    "Graph refused a write that this sign-in already asked to be allowed. Either the "
    "token predates `mailbox_settings_write` — run `outlook-mcp auth` again to consent to "
    "MailboxSettings.ReadWrite — or a mail-flow policy on the mailbox refused it. The "
    "message names a policy when that is the cause. If it is one, a fresh consent will "
    "not help: on a work or school mailbox only its administrator can change the policy, "
    "and a personal account has no administrator — so there the rule simply cannot be "
    "written. " + LEAVE_SETTINGS_TO_THE_USER
)

# A 403 on listing rules. Listing needs only the read scope, which the default
# consent asks for, so the write advice above does not fit. A live personal
# mailbox that reads its categories under that same scope still answered 403
# here, so the account itself may refuse rules. State both causes.
RULE_LIST_DENIED = (
    "Graph refused to list inbox rules with 403. Either this sign-in never consented to "
    "reading mailbox settings (MailboxSettings.Read, in the README's app registration), "
    "or Microsoft refuses rule access on this mailbox, as it has on some personal "
    "accounts. If it is the consent, run `outlook-mcp auth` again and restart the server. "
    "If the refusal repeats after a fresh sign-in, rules cannot be managed on this "
    "mailbox. " + LEAVE_SETTINGS_TO_THE_USER
)

# The same doubt for an event with no attendees, where nothing was emailed.
EVENT_MAY_HAVE_BEEN_CREATED = (
    "Graph failed without saying whether the event was created, so it may already exist. "
    "Check the calendar before creating it again."
)


def wrap_graph_error(exc: Exception, *, outcome_unknown: str | None = None) -> GraphAPIError:
    """Convert a Graph SDK exception into a structured ``GraphAPIError``.

    Catches the msgraph SDK's ``ODataError`` and its parent
    ``kiota_abstractions.api_error.APIError``. Extracts status code,
    error code, and message, and attaches a recovery hint when known.

    ``outcome_unknown`` replaces the hint on a 5xx, for a write whose effect a
    server error leaves in doubt (one of the outcome-unknown hints above).

    Raises ``TypeError`` if ``exc`` is not a recognized Graph SDK error —
    callers should pass through non-Graph exceptions unchanged.
    """
    # Lazy imports — these are heavy and only needed when an error actually
    # surfaces from the SDK.
    from kiota_abstractions.api_error import APIError

    try:
        from msgraph.generated.models.o_data_errors.o_data_error import (
            ODataError as _ODataError,
        )

        graph_types: tuple[type, ...] = (APIError, _ODataError)
    except ImportError:  # pragma: no cover — defensive
        graph_types = (APIError,)

    if not isinstance(exc, graph_types):
        raise TypeError(f"wrap_graph_error: not a Graph SDK error: {type(exc).__name__}")

    status_code: int | None = getattr(exc, "response_status_code", None)

    error_code: str | None = None
    message: str | None = getattr(exc, "message", None)

    inner = getattr(exc, "error", None)
    if inner is not None:
        # ODataError.error is a MainError(code, message, ...)
        ec = getattr(inner, "code", None)
        if ec:
            error_code = ec
        em = getattr(inner, "message", None)
        if em:
            # MainError.message is generally the user-friendly one.
            message = em

    if not error_code:
        error_code = "UnknownError"
    if not message:
        message = f"Graph API error (status {status_code})"

    hint = _lookup_hint(status_code, error_code)
    if outcome_unknown is not None and status_code is not None and status_code >= 500:
        hint = outcome_unknown

    return GraphAPIError(
        status_code if status_code is not None else 0,
        error_code,
        message,
        action=hint,
    )


def wrap_http_status_error(exc: Exception) -> GraphAPIError:
    """Convert a raw-httpx ``HTTPStatusError`` into a ``GraphAPIError``.

    The delta tools and ``outlook_read_messages`` reach Graph through httpx,
    not the SDK, so a refusal there arrives as ``httpx.HTTPStatusError``.
    ``wrap_graph_error`` does not recognise it, and the MCP SDK reports any
    unrecognised exception to the model as a bare ``Error executing tool
    <name>``. Graph's error body has the same ``{"error": {"code", "message"}}``
    shape on both paths, so this returns what the SDK path would, hint included.

    Built from the status and the body only. ``str(exc)`` names the request
    URL, and on the delta paths that URL is the caller's cursor.
    """
    response = exc.response  # type: ignore[attr-defined]
    status_code: int = response.status_code

    try:
        body = response.json()
    except ValueError:  # a gateway's HTML page, or no body at all
        body = None
    error = body.get("error") if isinstance(body, dict) else None

    error_code: str | None = None
    message: str | None = None
    if isinstance(error, dict):
        if isinstance(error.get("code"), str) and error["code"]:
            error_code = error["code"]
        if isinstance(error.get("message"), str) and error["message"]:
            message = error["message"]

    error_code = error_code or "UnknownError"
    message = message or f"Graph API error (status {status_code})"
    wrapped = GraphAPIError(
        status_code,
        error_code,
        message,
        action=_lookup_hint(status_code, error_code),
        inner_code=inner_error_code(error),
    )
    wrapped.retry_after = retry_after_of(response.headers)
    return wrapped


def retry_after_of(headers: Any) -> float | None:
    """A reply's ``Retry-After`` in seconds, or ``None`` when it has none it can read."""
    if not headers:
        return None
    for key, value in dict(headers).items():
        if isinstance(key, str) and key.lower() == "retry-after":
            try:
                return max(0.0, float(value))
            except (TypeError, ValueError):
                return None
    return None


def left_in_drafts(exc: Exception, draft_id: str) -> GraphAPIError:
    """``exc`` as the agent should read it when a draft made on the way could not be deleted.

    For a reply or forward whose draft was to be deleted after a failure: its PATCH or
    read-back in ``mail_drafts._create_in_thread``, its PATCH or a refused send in
    ``mail_write._send_in_thread``. The draft may then still be in Drafts, and the error
    says so and gives its id. A Graph error keeps its status, message and hint. Anything
    else, a dropped connection say, is named by its type only: its text can carry the
    request URL.
    """
    if isinstance(exc, GraphAPIError):
        # Already converted (`call_without_replay`); a copy, so `exc` stays the cause.
        error = GraphAPIError(exc.status_code, exc.error_code, exc.message, action=exc.action)
    else:
        try:
            error = wrap_graph_error(exc)
        except TypeError:
            error = GraphAPIError(
                0,
                "DraftNotFinished",
                f"Finishing the new draft failed ({type(exc).__name__}).",
                action=None,
            )
    left = (
        "The new draft could not be deleted either, so it may remain in Drafts. "
        f"The draft's id is {draft_id}."
    )
    error.action = f"{error.action} {left}" if error.action else left
    return error


def graph_json(response: httpx.Response) -> dict[str, Any]:
    """Read a raw-httpx Graph reply: the JSON object it carries, or ``GraphAPIError``.

    For the paths that reach Graph without the SDK (delta and ``$batch``),
    after ``raise_for_status()``. A bare ``response.json()`` raises
    ``JSONDecodeError`` (or ``UnicodeDecodeError`` for bytes that are not
    UTF-8), both ``ValueError``s, which ``_wrap_tool_errors`` reports as the
    caller's invalid input; and JSON that is not an object fails on its first
    ``.get()`` as a crash. Neither is a mistake in the arguments, and the reply
    may not be Graph's at all.
    """
    try:
        body = response.json()
    except ValueError:
        body = None
    if isinstance(body, dict):
        return body
    status_code = response.status_code
    raise GraphAPIError(
        status_code,
        "UnreadableResponse",
        f"The reply (HTTP {status_code}) was not a JSON object, so it could not be read "
        "as a Microsoft Graph response.",
        action=(
            "Retry after a short delay. If it keeps happening, something between this "
            "server and Microsoft Graph, such as a proxy, may be answering in its place."
        ),
    )
