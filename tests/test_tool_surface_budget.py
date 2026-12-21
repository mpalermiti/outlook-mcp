"""The tool surface is a per-turn cost, so it gets a ceiling.

Every client pays for all 71 tool schemas on every turn that includes them.
ROADMAP records a measured baseline of ~8,644 tokens (o200k proxy, 2026-07), and
that number is what makes the `OUTLOOK_MCP_TOOLSETS` gating worth having — but
nothing stopped it drifting upward one well-meant docstring at a time.

This is a budget, not a golden file. A golden snapshot of the schemas would fail
on every wording change and be regenerated without being read, which teaches
nobody anything. A ceiling only fires when the surface gets materially more
expensive, and that is the moment worth a conversation: adding a tool, or adding
a field to all 71.

Raising the ceiling is a legitimate outcome — a new tool has to go somewhere. It
just has to be deliberate, with the new number written down next to the reason.
"""

import inspect
import json
import os
import subprocess
import sys

import pytest
from mcp.client import Client

from outlook_mcp import toolsets
from outlook_mcp.server import mcp

# A chars/4 proxy. This is NOT the same measure as the ~8,644 o200k figure in
# ROADMAP.md — that one ran a real tokenizer, this one divides. Do not compare
# the two numbers or "reconcile" them; this file only ever compares itself to
# itself, which is all a drift guard needs.
CHARS_PER_TOKEN = 4

# Ceiling for the full tool surface. Measured at 11,206 on 1.20.0 with a
#
# 12,000 ceiling; raised to 13,500 for the eight To Do detail tools
# (get_task, checklist-item CRUD, task attachments), then to 13,650 after
# the attachment rewrite (measured 12,855 at the time) — each a deliberate
# "a new tool has to go somewhere" raise, not drift. Re-measured 13,154
# after the rebase onto main picked up #76's time-zone anchoring (which
# grew create/get/update_event, not just `outlook_create_event`'s new
# parameter) and the upload-session docstring note.
#
# 13,156 on the 68-tool surface: the two in-process account-switching tools
# came off (barely ~20 tokens between them — two of the smallest schemas on
# the surface), and the attachment-path docstrings stopped naming a default
# an override moves anyway (+22). Ceiling 13,300 holds ~1% headroom: room
# for a wording fix, not for another batch.
#
# 13,245 with `outlook_update_event`'s `timezone` argument and the sentence that
# says it re-anchors (+55), and one sentence saying a series with edited or
# deleted occurrences will not be reshaped (+34) — silent data loss, so it goes
# where the model reads it. The other refusals carry their remedies in the error
# text rather than in the schema every turn pays for.
#
# 13,004 on every Python once the descriptions are dedented (-239). Every number
# above was taken on an interpreter that keeps docstring indentation (3.10-3.12);
# the same 1.25.1 surface measured 13,243 there and 13,024 on 3.13, which strips
# it. Compare numbers from here on only with each other. Ceiling unchanged.
#
# 13,203 with the contact fixes, on the dedented measure: `job_title` on create
# and update (#119), then `phone_type` on both and `title` on update (#120,
# +101), then update's docstring saying `title` is the name prefix, as create's
# does (+23) — undescribed, models fill it with the job (#119). No raise.
#
# 13,261 with `clear_phones` on `outlook_update_contact` and its one-line example
# (+58): without it, moving a number from mobile to business left a copy in
# mobile (#120 follow-up). No raise; ~39 tokens of headroom left.
#
# 13,298 with `calendar` on `outlook_create_event` (#141, +37): the argument and
# one short line; that it takes a display name is in INSTRUCTIONS already, which
# every session gets once. No raise; 2 tokens of headroom left.
#
# 13,308 once #146 (`outlook_read_message` takes a Message-ID, +10) and #147
# (`calendar` on create, +37) landed together on 2026-10-23: each fit on its own,
# the pair did not. Raised to 13,500 at merge time — a deliberate step for the
# contributor batch reviewed that day, several of which carry their own raise to
# the same number. The ~1% convention resumes from whatever the batch measures.
#
# 13,326 with `birthday` on `outlook_create_contact` (+31) and
# `outlook_update_contact` (+34): the argument on each, and the words saying it is a
# date, YYYY-MM-DD. `outlook_get_contact` already returned it; nothing could write
# it. Two arguments do not fit the ~39 tokens left, so this is a deliberate raise to
# 13,500: ~1% headroom, as before.
#
# 13,397 with `company` on `outlook_update_contact` (+25 on today's main, 13,372):
# create set it and update could not, so a contact who changed employer kept the
# old one (#173). The argument alone, no new words. No raise.
#
# 13,586 with `middle_name`, `personal_notes` and `categories` on
# `outlook_create_contact` and `outlook_update_contact` (+189, on 13,397 with #174)
# and update's sentence that `categories` replaces the whole list ([] clears it):
# without it, adding one category with a one-item list drops the rest, silently.
# `outlook_get_contact` returned categories and notes that nothing could write
# (#175). Six arguments do not fit the ~100 tokens left, so this is a deliberate
# raise to 13,700: ~0.8% headroom.
#
# 13,724 with reply and forward drafts on `outlook_create_draft` (#143, +138 on
# 13,586): `reply_to_message_id`, `reply_all` and `forward_message_id` (+80), `to`
# and `subject` made optional because Graph fills a reply's (+20), and one docstring
# line saying so (+38). A new tool for it would have cost a whole second schema.
# Raised to 13,900 as one ceiling for this and #168 (`is_markdown`, stacked on
# this), which together measure ~13,820: ~0.6% headroom over the pair.
#
# 13,821 with `is_markdown` on the five tools that write a mail body (#168, +97 on
# 13,724 with #143): `outlook_send_message`, `outlook_reply`, `outlook_forward`,
# `outlook_create_draft` and `outlook_update_draft`, about 20 each for the boolean's
# schema. No docstring grew: the supported subset is one INSTRUCTIONS bullet, sent
# once per session. One ceiling for the pair, the 13,900 #143 set: reply and forward
# drafts (+138) and Markdown bodies (+97) together, ~0.6% headroom.
#
# 13,676 with add_emails and remove_emails on outlook_update_contact (#161):
# two list arguments and the line distinguishing them from email, which replaces
# the whole list (+90 on main at 13,586). The 13,700 ceiling still holds.
#
# 13,911 once #161 (`add_emails` and `remove_emails` on `outlook_update_contact`, +90)
# merged onto the mail stack (13,821, #131 #167 #143 #168): each fit its own base,
# together they do not. Raised at merge time to 14,100 as one ceiling for the contacts
# pair (#161, then #165 stacked on it, ~13,964 together): ~1% headroom.
#
# 13,729 with phone on outlook_search_contacts (#165, +53 on #162 at 13,676):
# the optional query argument and phone matching description. The contacts stack
# includes birthday, company, categories, notes and middle name now on main;
# its combined surface needs a 13,900 ceiling (~1% headroom), rather than the
# 13,600 discussed before those fields landed.
#
# 13,605 with attachments as content (#129, +233 on today's main, 13,372):
# `as_content` and an optional `save_path` on the two downloads, inline
# `attachments` and an optional `attachment_paths` on the two mail uploads (+159 in
# the schemas), and one short sentence each (+74). Four new arguments do not fit the
# ~128 tokens left, so this is a deliberate raise to 13,750: ~1% headroom.
#
# 13,819 after rebasing #129 onto main with #174 and #176 (+233 on 13,586).
# The added contact fields lifted main's ceiling to 13,700; this independent
# attachment feature needs a deliberate 14,000 ceiling (~1.3% headroom).
#
# 14,197 once #129 (downloads returned as content, inline uploads, +233) merged onto
# the contacts pair (13,964): over both the 14,100 set for the pair and the 14,000
# #129 set on its own base. Raised at merge time to 14,350: ~1% headroom.
#
# 13,594 with folder paths (#144, +8 on 13,586): `outlook_list_folders` says each
# folder carries the `path` folder arguments accept. The path rule itself went into
# INSTRUCTIONS, which every tool that takes a folder shares and which is sent once
# per session, not into five docstrings. No raise.
#
# 14,204 with folder paths after rebasing onto main with the mail stack,
# contacts pair and attachments as content; the 14,350 ceiling still holds.
#
# 13,802 on the 69-tool surface with event keys (#148, +208 on 13,594 with #144),
# raised to 13,900: `outlook_find_event_by_key` is +137 on its own, nearly all of
# it the schema every tool pays for; `key` on `outlook_create_event` (+39, the
# argument and one line), `outlook_update_event` (+30) and the word on
# `outlook_get_event` (+1). A `key` filter on `outlook_list_events` would have cost
# ~30, but that listing reads a seven-day window by default and returns
# occurrences, so the lookup before a create would miss a booking three weeks out
# and hand back occurrence IDs for a series. The guidance on using keys is in
# INSTRUCTIONS, paid once per session. ~0.7% headroom.
#
# 14,412 with event keys on the rebased folder-path stack. This exceeds the
# 14,350 base ceiling; 14,600 gives about 1.3% headroom.
#
# 14,091 on the 71-tool surface with event attachments (#153, +289 on 13,802 with
# #144 and #148), raised to 14,200: `outlook_attach_to_event` (+163) and
# `outlook_remove_event_attachment` (+117), most of each the schema every tool pays
# for, and `outlook_get_event` naming the attachment list it now returns (+6).
# Removal is its own tool, as for drafts and To Do; the listing rides on
# `outlook_get_event` rather than a third tool, at the cost of a second request
# only for an event that has files. The last of the three, so this is their
# combined number. ~0.8% headroom.
#
# 14,701 with event attachments on the rebased folder-path/event-key stack.
# The 14,600 parent ceiling no longer covers it; 14,850 gives about 1% headroom.
#
# 13,662 with include_sender_auth on the two read tools (#130, +76 on main
# at 13,586). The existing 13,700 ceiling covers the optional authentication
# field; guidance is in INSTRUCTIONS, paid once per session.
#
# 14,272 with sender authentication on current main (14,197); the existing
# 14,350 ceiling covers the opt-in read without a raise.
# 13,594 after the digest describes has_more and preserving the whole token
# dictionary (#156, +8 on main at 13,586). The ignored-filter fallback and
# bootstrap context add response metadata, not schema fields. No ceiling raise.
#
# 14,205 with the digest bootstrap fix on current main (14,197); the
# existing 14,350 ceiling covers it without a raise.
#
# 14,210 after clarifying that stored token dictionaries must be replaced,
# not merged (+5); still covered by the 14,350 ceiling.
# 14,790 measured after rebasing the digest onto current main.
# The existing 14,850 ceiling covers it; no raise.
# 14,813 on current main with the HTTP follow-ups: transport checks and
# operator errors add no tools or schema fields. The same measure holds on
# Python 3.10 and 3.13; no ceiling raise.
# 14,846 with `outlook_get_event`'s optional `message_id` (#196, +33); #194's
# calendar owner fields are response data, not schema. 72 / 15,024 with every
# group. No raise, but the default ceiling now has 4 tokens of headroom.
#
# 11,130 once `toolsets.lean_input_schema` drops Pydantic's filler from every
# advertised schema (-3,716, a quarter): the `title` restating each input's name
# and each tool's (-2,199), and an optional input's `null` branch and
# `"default": null` (-1,517). No wording changed and nothing the server accepts
# changed. Same on Python 3.10 and 3.13. The ceiling comes DOWN to 11,250 (~1%
# headroom), so the freed quarter cannot be spent a sentence at a time.
#
# Re-measured on 1.29.0 with this branch's rules group in the tree: the default surface
# is 71 / 11,130 — upstream's own head measures 11,130 as well, so the four opt-in tools
# change nothing a stock install pays. With the `rules` group (every group except
# `documents`) the surface is 75 / 11,951, documents 72 / 11,274 and all groups 76 / 12,095.
# Measured with the same `by_alias=True` dump the tests use, on Python 3.10.
# The rules ceiling is 12,150 (~1%), because a surface nobody loads by default should
# not get to raise everyone's ceiling.
# 11,142 once `outlook_read_message` says `full` is the stored body, not "both" (+12).
# No raise.
# 11,163 with the contact update clearing rule and job_title/company meanings (+21).
# Default/documents/MIME: 11,163 / 11,307 / 11,243. No ceiling changes.
# 11,144 once `outlook_download_task_attachment` stops claiming an atomic replace (-19).
# Default is 71 / 11,144; no ceiling changes.
# 11,173 with `is_online` on `outlook_update_event` and create's three-line warning cut to
# two (+29, #70). Default is 71 / 11,173; every group 77 / 12,218. No ceiling changes.
# 11,178 once `outlook_create_event` says `start`/`end` take a relative offset (+5, #74).
# Default/documents/rules/MIME: 11,178 / 11,322 / 11,999 / 11,258; every group 77 / 12,223.
# No ceiling changes.
# 11,200 once `outlook_update_event` says remove_recurrence=True is not refused for a
# series' changed occurrences (+7 on 11,193, #97). No ceiling changes.
# 11,205 once `outlook_create_draft` says a reply or forward draft marks the original read
# (+5): Exchange does that as part of the create, so a draft made for review takes away an
# unread message's unread state, and only the tool's own description can tell the model.
# Default/documents/rules/MIME: 11,205 / 11,350 / 12,026 / 11,285; every group 78 / 12,360.
# No ceiling changes.
# 11,206 with `outlook_rsvp`'s `send_response` (#279): the schema and what it does are +27
# (145 in all), paid for in `outlook_update_event` (-29: `show_as` and `key` share a line).
# `outlook_delete_event` says who is emailed in the length it had.
# Default/documents/rules/MIME/intents: 11,206 / 11,350 / 12,027 / 11,285 / 14,378; every
# group 96 / 15,533. No ceiling changes.
TOOL_SURFACE_CEILING = 12_150
DEFAULT_SURFACE_CEILING = 11_250

# 14,776 on the 71-tool default surface before the latest rebase;
# 14,954 with the optional documents group enabled (+178 for its one reader).
# Re-measured 14,813 / 14,991 after rebasing onto main c832373 (+37 on both
# surfaces from the digest and reply-draft descriptions); the reader still adds 178.
# Re-measured 2026-10-25 after the third document review on Python 3.10 and 3.13:
# default 71 / 14,813; every group 72 / 14,991; documents-only 3 / 302. Both
# INSTRUCTIONS are separate, sent once per session: unchanged 3,176 characters by
# default; 3,379 with PDF-only chunk guidance enabled.
# 72 / 11,274 with the lean schemas (documents-only 3 / 249); the documents ceiling
# comes down to 11,400 with it, again ~1% headroom.
DOCUMENT_SURFACE_CEILING = 11_400

# `prompts/list` is the cheap half of the bargain struck in 1.20.0: workflow
# guidance costs a name and one line here until someone invokes it. If that ever
# stops being true, the guidance has moved back into a place that is paid for
# on every turn.
PROMPT_SURFACE_CEILING = 200


def _proxy_tokens(payload: object) -> int:
    return len(json.dumps(payload, default=str)) // CHARS_PER_TOKEN


@pytest.mark.asyncio
async def test_the_default_surface_stays_within_budget():
    """What a stock install pays on every turn — 71 tools, rules not loaded.

    Measured by dropping the opt-in group from whatever this process registered,
    so the number is the same whether or not the machine running the suite has
    `mailbox_settings_write` on.
    """
    async with Client(mcp) as client:
        tools = (await client.list_tools()).tools

    hidden = toolsets.OFF_BY_DEFAULT
    default = [t for t in tools if toolsets.TOOL_GROUPS.get(t.name) not in hidden]
    cost = _proxy_tokens([t.model_dump(exclude_none=True, by_alias=True) for t in default])

    assert len(default) == 71
    assert cost <= DEFAULT_SURFACE_CEILING, (
        f"The 71-tool default surface now costs ~{cost} proxy tokens per turn, over the "
        f"{DEFAULT_SURFACE_CEILING} ceiling. Every user pays this on every turn. "
        f"Either trim it, or raise the ceiling deliberately and say why."
    )


def test_the_rules_group_fits_its_own_ceiling():
    """The opt-in surface is bounded too, in a process that actually loads it.

    A separate interpreter because tool selection happens at import: this is the
    only way to measure both surfaces without the suite depending on its own
    environment. `mailbox_settings_write` is unset there, so the group is loaded
    the way an env opt-in loads it.
    """
    code = (
        "import asyncio, json\n"
        "from mcp.client import Client\n"
        "from outlook_mcp import toolsets\n"
        "from outlook_mcp.server import mcp\n"
        "async def main():\n"
        "    async with Client(mcp) as c:\n"
        "        tools = (await c.list_tools()).tools\n"
        "    loaded = {t.name for t in tools if toolsets.TOOL_GROUPS.get(t.name) == 'rules'}\n"
        "    payload = [t.model_dump(exclude_none=True, by_alias=True) for t in tools]\n"
        "    cost = len(json.dumps(payload, default=str)) // 4\n"
        "    print(json.dumps({'cost': cost, 'rules': len(loaded), 'count': len(tools)}))\n"
        "asyncio.run(main())\n"
    )
    # Default groups plus `rules`: this measures the rules surface an install
    # that asks for rules actually loads, so this ceiling and the documents
    # ceiling bound different surfaces instead of the same one twice.
    env = {
        **os.environ,
        "OUTLOOK_MCP_TOOLSETS": ",".join(
            sorted(set(toolsets.TOOL_GROUPS.values()) - toolsets.OFF_BY_DEFAULT | {"rules"})
        ),
    }
    env.pop("PYTHONPATH", None)
    result = subprocess.run(
        [sys.executable, "-c", code],
        capture_output=True,
        text=True,
        env=env,
        timeout=120,
        check=True,
    )
    measured = json.loads(result.stdout.strip().splitlines()[-1])

    assert measured["rules"] == 4, result.stdout
    assert measured["count"] == 75, result.stdout
    assert measured["cost"] <= TOOL_SURFACE_CEILING, (
        f"The rules-enabled surface costs ~{measured['cost']} proxy tokens, over the "
        f"{TOOL_SURFACE_CEILING} ceiling. It is opt-in, so this is the budget for the "
        f"install that asked for it — trim it or raise the ceiling deliberately."
    )


@pytest.mark.asyncio
async def test_descriptions_carry_no_source_indentation():
    """The surface above is the same surface on every Python.

    Python 3.13 strips a docstring's indentation when it compiles it; 3.10-3.12
    keep it, and the SDK publishes ``__doc__`` as it finds it. So on the older
    versions every client paid for this file's indentation on every turn (~240
    proxy tokens on 1.25.1), and the budget measured a different surface
    depending on which Python ran it: #122 measured 13,224 on 3.13 and 13,448 on
    3.12 against a 13,300 ceiling.
    """
    async with Client(mcp) as client:
        tools = (await client.list_tools()).tools

    indented = [t.name for t in tools if t.description != inspect.cleandoc(t.description or "")]

    assert indented == []


@pytest.mark.asyncio
async def test_prompt_listing_stays_cheap():
    """Prompts earn their place by being nearly free until invoked."""
    async with Client(mcp) as client:
        prompts = (await client.list_prompts()).prompts

    cost = _proxy_tokens([p.model_dump(exclude_none=True, by_alias=True) for p in prompts])

    assert cost <= PROMPT_SURFACE_CEILING, (
        f"`prompts/list` now costs ~{cost} proxy tokens. A prompt's body is supposed "
        f"to live behind `prompts/get`, not in the listing."
    )


@pytest.mark.asyncio
async def test_gating_actually_reduces_the_surface():
    """The lever ROADMAP's baseline justifies has to still work."""
    from outlook_mcp import toolsets

    async with Client(mcp) as client:
        full = (await client.list_tools()).tools

    mail_only = [t for t in full if toolsets.TOOL_GROUPS.get(t.name) in {"mail", "account"}]

    assert (
        _proxy_tokens([t.model_dump(exclude_none=True, by_alias=True) for t in mail_only])
        < _proxy_tokens([t.model_dump(exclude_none=True, by_alias=True) for t in full]) // 2
    )


def test_documents_enabled_surface_has_an_explicit_budget():
    import os
    import subprocess
    import sys

    from outlook_mcp.toolsets import TOOL_GROUPS

    code = """import asyncio,json
from mcp.client import Client
from outlook_mcp.server import mcp
async def main():
    async with Client(mcp) as c:
        tools=(await c.list_tools()).tools
    payload=[t.model_dump(exclude_none=True,by_alias=True) for t in tools]
    print(json.dumps({"count":len(tools),"cost":len(json.dumps(payload,default=str))//4}))
asyncio.run(main())
"""
    result = subprocess.run(
        [sys.executable, "-c", code],
        env={
            **os.environ,
            # Default groups plus `documents`: the documents surface, 72 tools.
            # Loading rules too made this measure the same 76-tool surface as the
            # rules budget, so the documents reader could grow without this test
            # noticing.
            "OUTLOOK_MCP_TOOLSETS": ",".join(
                sorted(set(TOOL_GROUPS.values()) - toolsets.OFF_BY_DEFAULT | {"documents"})
            ),
        },
        capture_output=True,
        text=True,
        check=True,
    )
    measured = json.loads(result.stdout)
    assert measured["count"] == 72
    assert measured["cost"] <= DOCUMENT_SURFACE_CEILING, measured


# MIME export: default stays 71 / 11,130; default + mime is 72 / 11,209
# (+79 proxy tokens). All groups: 77 / 12,175. Measured on Python 3.13 with
# the by_alias=True dump above. Its own ceiling gives about 1% headroom,
# without raising the default, rules or document ceilings.
MIME_SURFACE_CEILING = 11_350


_LIST_TOOLS = """import asyncio,json
from mcp.client import Client
from outlook_mcp.server import mcp
async def main():
    async with Client(mcp) as c:
        tools=(await c.list_tools()).tools
    print(json.dumps([t.model_dump(exclude_none=True,by_alias=True) for t in tools]))
asyncio.run(main())
"""

_DEFAULT_GROUPS = set(toolsets.TOOL_GROUPS.values()) - toolsets.OFF_BY_DEFAULT


def _advertised_tools(groups: set[str]) -> list[dict]:
    """The ``tools/list`` a fresh process advertises with exactly ``groups`` loaded."""
    env = {**os.environ, "OUTLOOK_MCP_TOOLSETS": ",".join(sorted(groups))}
    env.pop("PYTHONPATH", None)
    result = subprocess.run(
        [sys.executable, "-c", _LIST_TOOLS],
        env=env,
        capture_output=True,
        text=True,
        timeout=120,
        check=True,
    )
    return json.loads(result.stdout.strip().splitlines()[-1])


def _assert_one_opt_in_tool_on_an_unchanged_default(group: str, tool: str) -> tuple[list, dict]:
    """Default + ``group`` is the default surface byte for byte, plus ``tool`` alone."""
    default = _advertised_tools(_DEFAULT_GROUPS)
    enabled = _advertised_tools(_DEFAULT_GROUPS | {group})
    added = [entry for entry in enabled if entry["name"] == tool]
    assert len(default) == 71
    assert len(enabled) == 72
    assert len(added) == 1
    assert [entry for entry in enabled if entry["name"] != tool] == default
    assert _proxy_tokens(default) <= DEFAULT_SURFACE_CEILING
    return enabled, added[0]


def test_mime_surface_has_its_own_budget_and_preserves_default_schemas():
    enabled, mime = _assert_one_opt_in_tool_on_an_unchanged_default(
        "mime", "outlook_export_message"
    )
    assert mime["annotations"]["readOnlyHint"] is True
    assert _proxy_tokens(enabled) <= MIME_SURFACE_CEILING


# Contact photos (#121): default stays 71 / 11,178; default + contact_photos is
# 72 / 11,288 (+110 proxy tokens). All groups: 78 / 12,333. Its own ceiling gives
# about 1% headroom, without raising the default or any other group's ceiling.
CONTACT_PHOTOS_SURFACE_CEILING = 11_400


def test_contact_photos_surface_has_its_own_budget_and_preserves_default_schemas():
    enabled, photo = _assert_one_opt_in_tool_on_an_unchanged_default(
        "contact_photos", "outlook_set_contact_photo"
    )
    assert photo["annotations"]["idempotentHint"] is True
    assert _proxy_tokens(enabled) <= CONTACT_PHOTOS_SURFACE_CEILING


# The intent tools (opt-in `intents` group, preview). `outlook_find` alone is 237 proxy
# tokens: its 369-character description and ten arguments, `kind` an enum of nine. The
# design gives the eighteen intent tools 4,750 together, about 264 each (intent
# contracts §10.11), so the group's own ceiling grows by a deliberate raise per tool.
# Default + intents was 72 / 11,443; `intents` alone (find and the two account tools)
# 3 / 342. All groups: 79 / 12,597. The default and every other ceiling are unchanged.
#
# `outlook_agenda` (§12.4) is 225: a 413-character description and seven arguments,
# none required. Find and agenda together are 462; default + intents is 73 / 11,668;
# `intents` alone 4 / 567; all groups 80 / 12,822. Raised from 245 and 11,550, by the
# one tool, with ~1% headroom.
#
# `outlook_open_loops` (§12.3) is 184: a 360-character description and five arguments,
# `direction` an enum of three. The three are 646; default + intents is 74 / 11,852;
# `intents` alone 5 / 751; all groups 81 / 13,006. Raised from 470 and 11,800.
#
# `outlook_catch_up` (§12.2) is 145: the contracts' own 285-character description and
# three arguments. The four are 791; default + intents is 75 / 11,997; `intents` alone
# 6 / 896; all groups 82 / 13,151. Raised from 655 and 11,980.
#
# `outlook_brief` (§12.5) is 167: a 390-character description and four arguments. The
# five read and find tools are 958, against the design's ~264 each; default + intents
# is 76 / 12,164; `intents` alone 7 / 1,063; all groups 83 / 13,318. Raised from 800
# and 12,120.
#
# The four private tools (7a step 2: §12.6, §9.1), against the owner's budget of about
# 200 each: `outlook_compose` 213 (a 313-character description and seven arguments,
# `mode` an enum of four; no `is_markdown`, its body is always read as Markdown, so
# the Markdown bullet stays out of an intents-only process's instructions),
# `outlook_capture_task` 159, `outlook_follow_up` 116, `outlook_save_contact` 156:
# 644 together, 161 each. The nine are 1,617 (970 before, on Python 3.13); default +
# intents is 80 / 12,822; `intents` alone 18 / 2,821; all groups 87 / 13,977. Raised
# from 970, 12,290 and 2,190, by these four, with ~1% headroom. The instructions are
# unchanged: 2,030 / 3,796 / 3,999 characters.
# After the review of #298, follow_up's and capture_task's descriptions say what `thread`
# and `reminder` do (+7, +4) and save_contact's drops "never a duplicate" (+1): the four
# are 656 (164 each), the nine 1,629; default + intents 80 / 12,835; `intents` alone
# 18 / 2,833; all groups 87 / 13,990. No raise.
# Round 2 of that review: follow_up's says clearing a thread clears all its flags (+4):
# the four are 660, the nine 1,633; default + intents 80 / 12,839; `intents` alone
# 18 / 2,837; all groups 87 / 13,994. No raise.
#
# 7a step 3, the first plan tool and its act tool, one deliberate raise for the pair,
# at the owner's ~200 per tool (the 7a plan's budget decision, below the design's 264):
# `outlook_tidy` (§5.4) is 219, a 289-character description and eight arguments,
# `action` an enum of eight; `outlook_carry_out` (§5.10) is 120, a 132-character
# description that stays within the two lines an approval prompt folds to (P-UI1),
# and three arguments. The eleven are 1,973; default + intents is 82 / 13,179;
# `intents` alone 20 / 3,177; all groups 89 / 14,333. Raised from 1,635, 12,950 and
# 2,850, with ~1% headroom.
#
# 7a step 4, the second and last plan tools, one deliberate raise for the pair, at the
# owner's ~200 per tool: `outlook_schedule` (§5.4 schedule) is 200, a 241-character
# description and ten arguments, `show_as` an enum of five; `outlook_undo` (§6.2) is 96,
# a 164-character description and one argument, the receipt. The thirteen are 2,270;
# default + intents is 84 / 13,475; `intents` alone 22 / 3,474; all groups 91 / 14,630.
# Raised from 1,990, 13,300 and 3,210, with ~1% headroom. The instructions with every
# group loaded are 3,968 characters, the undo bullet now sent (cap 4,000).
#
# 7a eval fix: `outlook_schedule`'s key is "your own booking ref, never an event id",
# and "Others can't be moved yet" (B032: an event's id passed as key planned a second
# event), 213; `outlook_tidy` is for a tidy the person asked for, "to see mail, use find
# or catch_up", without "Changes nothing" (agents had called it to list mail), 225. The
# thirteen are 2,289; default + intents is 84 / 13,495; `intents` alone 22 / 3,493; all
# groups 91 / 14,649. No raise: the wording was cut to fit.
#
# 1.36.1, find lists with no words (the 7a eval's B078, B106, H029, H030): `words` is
# optional and `tab` (an enum of two) is new, +12 for the schema. The description pays
# for it and the listing's sentence. Gone: the first line's list of kinds (the `kind`
# enum lists them), "else ranked `candidates`" (the instructions' candidates bullet),
# the window examples (the instructions give the grammar) and "sender, after, before
# and folder narrow mail" (a refusal names the kinds an argument applies to). find is
# 245, a 353-character description, as before; the thirteen 2,289; default + intents
# 84 / 13,495; `intents` alone 22 / 3,493; all groups 91 / 14,649. No raise.
# Its review: `limit` loses its advertised default (a rule listing defaults to every
# rule, mail to 5), -14, which buys back the window examples "(today, +7d, A/B)". find
# 245, a 368-character description; the thirteen 2,290; default + intents 84 / 13,495;
# `intents` alone 22 / 3,494; all groups 91 / 14,650: main's numbers. No raise.
#
# 1.36.2, P-UI1 on Claude Code 2.1.346 (two more rows on every act tool's approval
# prompt): `outlook_carry_out`'s description takes one row, a 66-character line, where
# it took two (132 characters), so 8 summary lines leave a row to spare at 80x24.
# carry_out 103 (-17); the thirteen 2,273; default + intents 84 / 13,479; `intents`
# alone 22 / 3,477; all groups 91 / 14,633. No ceiling moves.
# Its review, round 2 (R2-S1): the schema says `additionalProperties: false`, since the tool
# now refuses an argument it doesn't take (`intents/exact.py`), +8. carry_out 111; the
# thirteen 2,281; default + intents 84 / 13,486; `intents` alone 22 / 3,485; all groups
# 91 / 14,641. No ceiling moves.
# 7b step 1, `outlook_send` (§9.3, §12.7), at the owner's ~200 per tool: 104, a
# 126-character description within the two lines an approval prompt folds to (P-UI1
# amendment, item 4) and two arguments, `summary` and `draft_id`. compose gains
# `send_at` (+8 for the schema), paid for by its own description (313 to 282
# characters: "Write a draft" to "A draft", "unclear: candidates, no draft"; after the
# review of #311, N7, "send_at: when it goes once sent (+2h)" in the same 282): still
# 213. The fourteen are 2,394; default + intents 85 / 13,599; `intents` alone 23 /
# 3,598; all groups 92 / 14,754. Raised by send's 104 alone: 2,290 to 2,394, and
# `intents` alone 3,510 to 3,614. Default + intents still fits 13,600. The instructions
# with every group loaded are 3,988 characters (3,968 before; cap 4,000): the plan
# bullet now covers compose's `ready_to_send` and the draft's text, paid for by
# shortening four others.
# After P-UI1's run, `handle` (22 characters, compose's) replaces `draft_id` as send's
# second argument: send 103, the fourteen 2,393; default + intents 85 / 13,598;
# `intents` alone 23 / 3,597; all groups 92 / 14,753. No raise; the instructions are
# unchanged at 3,988.
# On merging 1.36.2 (P-UI1 on Claude Code 2.1.346): send's description takes one row,
# "summary, handle: the ready_to_send the person approved, as is" (61 characters; was
# 126 on two rows, cut, with a fold hint), and its schema says `additionalProperties:
# false`, as it joins `exact.EXACT_TOOLS` (+8). send 94; with 1.36.2's carry_out (111)
# the fourteen are 2,375; default + intents 85 / 13,581; `intents` alone 23 / 3,579;
# all groups 92 / 14,735. No ceiling moves.
#
# 7b step 2, `outlook_carry_out_far_reaching` (§12.8): 122, a 126-character description
# in the two lines an approval prompt folds to (P-UI1 amendment, item 4) and the three
# arguments `outlook_carry_out` takes, under a longer name; carry_out is 120. The fifteen
# are 2,515; default + intents 86 / 13,721; `intents` alone 24 / 3,719; all groups
# 93 / 14,875. Raised by the new tool's 122 alone, as §18 says each 7b step does (well
# under the plan's ~200 a tool): 2,394 to 2,516, 13,600 to 13,722, and `intents` alone
# 3,614 to 3,736. No other tool's schema changed. The instructions are unchanged at
# 3,988: the plan bullet already says to show `says` and pass it unchanged, once the
# person approves, to the act tool `next` offers, which is now either act tool.
# On merging 1.36.2 (P-UI1 on Claude Code 2.1.346), the far-reaching tool takes
# carry_out's one-row description, "summary: the `says` the person approved, as is.
# skip: item numbers" (66 characters; was 126 on two rows), and joins `exact.EXACT_TOOLS`
# (`additionalProperties: false`): 114. The fifteen are 2,490; default + intents
# 86 / 13,695; `intents` alone 24 / 3,694; all groups 93 / 14,850. Step 2's raise is now
# the tool's 114, not 122, from the ceilings before it: 2,394 to 2,508, 13,600 to
# 13,714, and `intents` alone 3,614 to 3,728.
# 7b-2 step 3a, schedule with people and on someone else's calendar: its description now
# says so ("on your calendar or a shared one", "people: addresses to invite" for "review
# only"), shortened elsewhere to fit: 215 from 214. The fifteen are 2,506; default +
# intents 86 / 13,712; `intents` alone 24 / 3,710; all groups 93 / 14,866. No raise; the
# instructions are unchanged.
# 7b-2 step 3b, `outlook_change_meeting` (§12.9): 272, a 291-character description and a
# 171 schema: eight actions and thirteen arguments, which the contract lists one by one
# and a model fills more reliably than a nested object. Schedule's description now names
# it ("any other: outlook_change_meeting" for "Other events can't move yet"): 216 from
# 215. The sixteen are 2,781; default + intents 87 / 13,986; `intents` alone 25 / 3,985;
# all groups 94 / 15,141. Raised by what the step adds, 274: 2,508 to 2,782, 13,714 to
# 13,988, and `intents` alone 3,728 to 4,002. The instructions are unchanged: the plan
# bullet covers it.
# 7b-2 step 4, `outlook_answer_invites` (§12.10): 205, a 312-character description (the
# three ways to choose, and that a stranger is never answered) and a 98 schema, eight
# arguments. The seventeen are 2,986; default + intents 88 / 14,191; `intents` alone
# 26 / 4,190; all groups 95 / 15,346. Raised by its 205 alone: 2,782 to 2,987, 13,988 to
# 14,193, and `intents` alone 4,002 to 4,207. The instructions are unchanged.
# `outlook_clear_time` (§12.11), the same step: 187, a 352-character description, which
# says what each `how` does to whose events, and a 72 schema, six arguments. The eighteen
# are 3,173; default + intents 89 / 14,379; `intents` alone 27 / 4,377; all groups
# 96 / 15,534. Raised by its 187 alone: 2,987 to 3,174, 14,193 to 14,380, and `intents`
# alone 4,207 to 4,394. The instructions are unchanged: the plan bullet covers both.
INTENT_TOOLS_CEILING = 3_174
INTENTS_SELECTION_CEILING = 14_380

# `intents` on its own (the contracts' template selection, §10.7): the intent tools,
# the follow-up core of seven classic tools their suggestions point to (§10.5) and
# the two account tools. Measured 14 / 2,162 with the core; 7 / 1,063 before it;
# 18 / 2,821 with the four private tools (raised with the intent tools' ceiling above);
# 20 / 3,177 with tidy and carry_out too; 22 / 3,474 with schedule and undo; 23 / 3,598
# with send (7b step 1), raised by its 104; 24 / 3,719 with carry_out_far_reaching (7b
# step 2), raised by its 122; 24 / 3,694 on merging 1.36.2 (send 93, carry_out 111 and
# carry_out_far_reaching 114, one-row descriptions), so step 2's raise is its 114;
# 25 / 3,985 with change_meeting (7b-2 step 3b), raised by that step's 274; 26 / 4,190
# with answer_invites (7b-2 step 4), raised by its 205; 27 / 4,377 with clear_time (the
# same step), raised by its 187.
INTENTS_ALONE_CEILING = 4_394


def test_the_intent_tools_fit_their_own_ceiling_and_leave_the_default_alone():
    default = _advertised_tools(_DEFAULT_GROUPS)
    enabled = _advertised_tools(_DEFAULT_GROUPS | {"intents"})
    intent_names = {n for n, g in toolsets.TOOL_GROUPS.items() if g == "intents"}
    intent_tools = [e for e in enabled if e["name"] in intent_names]
    assert len(default) == 71
    assert {e["name"] for e in intent_tools} == intent_names
    assert [e for e in enabled if e["name"] not in intent_names] == default
    assert _proxy_tokens(default) <= DEFAULT_SURFACE_CEILING
    # The read and plan tools are read-only, the private ones additive writes, and the
    # act tools destructive (§9.1).
    for e in intent_tools:
        reads = e["name"] in toolsets.READ_ONLY
        assert e["annotations"]["readOnlyHint"] is reads, e["name"]
        if e["name"] in ("outlook_carry_out", "outlook_carry_out_far_reaching", "outlook_send"):
            assert e["annotations"]["destructiveHint"] is True
        else:
            assert reads or e["annotations"]["destructiveHint"] is False, e["name"]
    assert _proxy_tokens(intent_tools) <= INTENT_TOOLS_CEILING, (
        f"The intent tools cost {_proxy_tokens(intent_tools)} proxy tokens, over their "
        f"{INTENT_TOOLS_CEILING} ceiling."
    )
    assert _proxy_tokens(enabled) <= INTENTS_SELECTION_CEILING
    # Each read tool's description is at most 450 characters (contracts §12).
    assert all(len(e["description"]) <= 450 for e in intent_tools)


def test_intents_alone_is_the_intent_tools_their_core_and_the_account_tools():
    alone = _advertised_tools({"intents"})
    names = {e["name"] for e in alone}
    intent_names = {n for n, g in toolsets.TOOL_GROUPS.items() if g == "intents"}
    assert names == intent_names | toolsets.FOLLOW_UP_CORE | {
        "outlook_auth_status",
        "outlook_whoami",
    }
    assert _proxy_tokens(alone) <= INTENTS_ALONE_CEILING, _proxy_tokens(alone)
