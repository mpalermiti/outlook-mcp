<!-- mcp-name: io.github.mpalermiti/outlook-mcp -->

# outlook-mcp

Let your AI assistant work in your Outlook: catch up on mail, find anything, draft and send replies, clear out folders, and keep your calendar, contacts and To Do up to date.

**For personal Microsoft accounts:** Outlook.com, Hotmail and Live. Work and school accounts aren't supported.

You decide what it may change. Sends, invitations, meeting changes, bulk cleanups and standing rules made with its intent tools wait until you approve a short summary of exactly what will happen. It runs on your own machine, with no telemetry, and talks only to Microsoft.

[![PyPI](https://img.shields.io/pypi/v/outlook-graph-mcp.svg)](https://pypi.org/project/outlook-graph-mcp/)
[![Python](https://img.shields.io/pypi/pyversions/outlook-graph-mcp.svg)](https://pypi.org/project/outlook-graph-mcp/)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![MCP Registry](https://img.shields.io/badge/MCP_Registry-listed-green)](https://registry.modelcontextprotocol.io/v0/servers?search=mpalermiti)

---

## What you can ask for

Ask in your own words. For example:

- "Summarize my unread mail from the last day and flag anything time-sensitive."
- "What's in Focused right now? Anything in Other that belongs up top?"
- "Any shipping updates? List what I'm waiting on and when it should arrive."
- "Which subscriptions renew in the next two weeks?"
- "I'm in Seattle next week. Find the itinerary on my calendar and make a packing list in To Do."
- "Draft a reply to my sister saying I'll call this weekend."
- "Move this week's newsletters to a Read Later folder."

The standard tools that do this load by default: mail, calendar, contacts, To Do, drafts, attachments and folders ([full list](#features)).

### The intent tools (opt-in preview)

The intent tools answer a whole request in one call, and every answer says whether it is complete. The ones that change things show you a plan first. They're off until you [turn them on](#turn-on-the-intent-tools).

| Ask | What happens |
|---|---|
| "What needs me since yesterday?" | `outlook_catch_up` sorts new mail into needs a reply, replies to you, follow-ups and the rest, next to flags due, open invitations and today's meetings. |
| "Who's waiting on me, and who owes me a reply?" | `outlook_open_loops` lists conversations waiting on you, and on others. |
| "What does my week look like?" | `outlook_agenda` gives each day's meetings, free time, overlaps, unanswered invitations and tasks due. |
| "Brief me on Dana before our call." | `outlook_brief` gives who Dana is, recent mail both ways, what's waiting on either of you, meetings with Dana and the files Dana sent. |
| "Find the lease Dana sent." | `outlook_find` returns ranked matches, why each matched, and warnings such as a lookalike address. |
| "Tell Sam Thursday works, and send it." | `outlook_compose` writes a draft. `outlook_send` sends it once you approve its summary. |
| "Archive mail from example.com older than a month, and keep doing it." | `outlook_tidy` plans it, up to 100 messages in one folder at a time. Once you approve, `outlook_carry_out_far_reaching` archives them and adds an inbox rule for new mail. |
| "Put the dentist on my calendar Tuesday at 3." | `outlook_schedule` plans the event. Once you approve, `outlook_carry_out` adds it. To invite people, it names each one first, and `outlook_carry_out_far_reaching` sends the invitations. |
| "Accept Sam's invitations, unless they clash." | `outlook_answer_invites` plans one answer to up to 20 invitations and says how many, to whom, and what it leaves out. Once you approve, `outlook_carry_out_far_reaching` answers them. |
| "Cancel everything on Friday afternoon." / "Move Thursday's meetings to next week." | `outlook_clear_time` plans what happens to each event in the window, counts everyone it emails and names the meetings it cancels or moves. Once you approve, `outlook_carry_out_far_reaching` does it. |
| "Move my dinner with Sam to Friday at 7." / "Say I can't make it." | `outlook_change_meeting` plans the one change and says how many people it emails. Once you approve, `outlook_carry_out_far_reaching` makes it. |
| "Undo that." | `outlook_undo` plans putting things back, for you to approve. |

**How a change happens.**

1. The assistant calls a plan tool. It changes nothing and returns the plan as a few plain lines.
2. To carry it out, the assistant sends those exact lines back. Your client's approval prompt shows them, and you say yes or no.
3. The server checks they match the plan it made, word for word, then does exactly that, once.
4. You get a receipt. Until the server restarts, `outlook_undo` can turn it into a plan to put things back.

A send works the same way. This is the summary you approve before `outlook_send` sends a message:

```text
Can't be undone: send this email now
Subject: «Thursday»
To: sam@example.com, dana@example.org (first time)
No files
Text «Hi Sam, Thursday at 10 works for me.…» check GVGivz6JMrm
```

This one declines several invitations at once:

```text
Can't be undone: decline 4 invitations
Each organizer is told
From: sam@example.com (2), host@example.com, kim@example.org
Between Thu 3 Dec and Mon 14 Dec 2026 (America/Los_Angeles)
Note: «Away until January»
Left out: 1 from strangers
```

A tidy that adds an inbox rule opens like this:

```text
From now on, without asking: archive new mail from 1 domain
The rule moves it to «Archive»
Senders containing: @example.com
```

---

## You stay in control

- **Plans change nothing until you approve.** With the intent tools, a cleanup, an event, a change to a meeting or a standing rule starts as a plan of at most 8 short lines. Only those exact lines, sent back within 15 minutes, carry it out; the server rebuilds the summary from the plan it stored and refuses any difference.
- **Sends name everyone.** `outlook_send` sends only a draft `outlook_compose` wrote, under a summary that lists every recipient by address, marks first-time and lookalike addresses, and shows the files and the start of the text. If the draft changes after that, the send is refused. The classic send tools send when called: your client can ask before each one, and `read_only`, or an `allow_categories` list without `mail_send`, turns them off.
- **So do invitations.** An event plan that invites people names every one by address, marks first-time and lookalike addresses, and starts "Can't be undone: invite …". Changing, cancelling or answering a meeting says how many people it emails, or whether the organizers are told. Only `outlook_carry_out_far_reaching` carries these out.
- **Strangers aren't answered.** An answer to an invitation tells its sender that your address reads its mail. An invitation from someone you have never written to is left out when several are answered at once. On its own, it is answered only without telling them.
- **Standing changes say so.** A plan that keeps acting on new mail, through an inbox rule or a Focused Inbox setting, starts "From now on, without asking: …". Only `outlook_carry_out_far_reaching` carries it out.
- **Undo.** Each change the intent tools make returns a receipt, and `outlook_undo` turns it into a plan to put things back, until the server restarts. What can't be undone, such as a sent message or a meeting change that emailed people, says so on the line you approve.
- **Limits you set.** `read_only: true` refuses every write. `allow_categories` permits only the kinds of change you list, out of eight; with a list set, sending mail, inviting people, changing or cancelling a meeting other people are in, telling an organizer your answer, a forwarding rule and writing into someone else's calendar or To Do list all need `mail_send`. Each tool also tells your client whether it only reads or can delete or send, so a client can run reads without asking and ask before the rest.
- **Files stay in one folder.** The attachment tools read and write only inside `attachments_dir`, so an email asking the assistant to send a file from elsewhere on your disk can't be obeyed.
- **Your own sign-in.** You register your own Azure app: no shared client ID, no admin consent. Your sign-in is kept encrypted by your operating system, never in a plain file unless you allow it.
- **No telemetry, nothing stored.** It talks only to Microsoft. Mail and calendar data aren't saved, except attachments you ask it to download; plans waiting for approval live in memory and are gone when the server stops.
- **Local by default.** It runs on your machine over stdio. HTTP is opt-in, and then every request needs a token.
- **Tested on real mailboxes.** Each release runs live tests against two dedicated test accounts first, and every push runs about 9,000 offline tests.

**In Claude Code, answer these approvals with "Yes", not "Yes, and don't ask again".** That option lets every later plan or send in the project go through without asking. [SECURITY.md](https://github.com/mpalermiti/outlook-mcp/blob/main/SECURITY.md#security-design) says how to take it back, or keep the prompt with an `ask` rule.

`read_only` and `allow_categories` limit this server's tools, not your Microsoft sign-in: [what that means](#what-read_only-does-and-does-not-do).

---

## Quick start

You need Python 3.10 or later and a personal Microsoft account.

### Install

```bash
uv tool install outlook-graph-mcp
# or: pipx install outlook-graph-mcp
# or: pip install outlook-graph-mcp
```

To read PDF and XLSX attachments as text, install the optional `documents` extra instead
(`uv tool install 'outlook-graph-mcp[documents]'`) and enable the opt-in `documents` group;
see [Attachments](#attachments).

From source: `git clone https://github.com/mpalermiti/outlook-mcp.git`, then `uv sync` in the checkout, and use `uv run outlook-mcp` wherever this README says `outlook-mcp`.

### Azure AD app registration

outlook-mcp signs in through an Azure app you register yourself, so no one else's app holds your sign-in. It's free and takes about five minutes. No client secret is needed: sign-in uses a device code.

1. **Create a free Azure account** at [azure.microsoft.com/free](https://azure.microsoft.com/free), signed up with your personal `@outlook.com` account. Microsoft no longer lets a personal account register apps without one. It asks for a credit card to verify who you are and **won't charge you**.

2. **Open [App registrations](https://go.microsoft.com/fwlink/?linkid=2083908)** and sign in with the same account.

3. **Click "+ New registration"** and fill in:
   - **Name:** anything without Microsoft-branded terms (`mp-outlook-mcp` works; names like "Outlook MCP" are rejected)
   - **Supported account types:** **"Personal Microsoft accounts only"**
   - **Redirect URI:** leave blank

   Click **Register**, then copy the **Application (client) ID** from the overview page.

4. **Allow public client flows.** Go to **Authentication (Preview)** → **Settings** tab → toggle **"Allow public client flows"** to **Yes** → **Save**.

5. Go to **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions** → add:
   - `Mail.ReadWrite`, `Mail.Send`
   - `Calendars.ReadWrite`
   - `Contacts.ReadWrite`, `Tasks.ReadWrite`
   - `MailboxSettings.Read`
   - `User.Read`, `offline_access`

### Configure

Create `~/.outlook-mcp/config.json`:

```json
{
  "client_id": "YOUR_APPLICATION_CLIENT_ID",
  "tenant_id": "consumers",
  "timezone": "America/Los_Angeles",
  "read_only": true,
  "attachments_dir": "~/.outlook-mcp/attachments"
}
```

Only `client_id` is required. Set `timezone` to where you are: it anchors every event you create. Start with `read_only: true`, then set it to `false`, or list what it may change in `allow_categories`, when you're comfortable. Every setting: [Configuration](#configuration).

### Sign in

Run this once, on the machine where the server will run:

```bash
outlook-mcp auth
```

You'll get a URL and a code. Open the URL in any browser, enter the code, and sign in with your Microsoft account. The server picks up the sign-in from your OS's encrypted store. `outlook-mcp status` confirms it.

The consent screen lists the full read-write set even with `read_only: true`; [Sign-in and consent](#sign-in-and-consent) says why. On a Mac, if `outlook-mcp status` says not authenticated after an upgrade, see [Troubleshooting](#not-authenticated-after-upgrading-macos).

### Add it to your client

**[Claude Code](https://claude.com/claude-code):**

```bash
claude mcp add outlook -- outlook-mcp
```

**[OpenClaw](https://openclaw.ai)** (also on [ClawHub](https://clawhub.ai/skills?q=outlook-mcp)): `openclaw mcp set` writes to `mcp.servers` in `~/.openclaw/openclaw.json` for you.

```bash
openclaw mcp set outlook '{"command":"outlook-mcp"}'
openclaw mcp list                  # check it's there
openclaw mcp show outlook --json
openclaw gateway restart
```

From a source checkout: `openclaw mcp set outlook '{"command":"uv","args":["--directory","/path/to/outlook-mcp","run","outlook-mcp"]}'`. The [OpenClaw MCP docs](https://docs.openclaw.ai/cli/mcp) cover SSE and HTTP variants.

**[Cursor](https://cursor.com) and any other MCP client**, in the client's MCP config:

```json
{
  "mcpServers": {
    "outlook": {
      "command": "outlook-mcp"
    }
  }
}
```

From a source checkout:

```json
{
  "mcpServers": {
    "outlook": {
      "command": "uv",
      "args": ["--directory", "/path/to/outlook-mcp", "run", "outlook-mcp"]
    }
  }
}
```

For a client that can't start a local process, see [Remote / HTTP transport](#remote--http-transport-optional--outlook_mcp_transport). outlook-mcp is listed on the [official MCP Registry](https://registry.modelcontextprotocol.io/v0/servers?search=mpalermiti) as `io.github.mpalermiti/outlook-mcp`.

Then ask your assistant something: "What came in today?"

### Turn on the intent tools

```bash
outlook-mcp toolsets classic,intents
```

Then restart your MCP client (OpenClaw: `openclaw gateway restart`). This keeps the standard tools and adds the intent tools. `outlook-mcp toolsets classic` turns them off again.

They are an **early preview**: off unless you turn them on, and the shape of their answers may still change. One kind of plan is shown for review only until a later version: an inbox rule that marks mail read or deletes it.

- **Sending** through `outlook_send`, and any meeting plan that emails someone, needs the `mail_send` category (a meeting plan needs `calendar_write` too). Both are allowed when `allow_categories` is unset and `read_only` is `false`.
- **Inbox rules** from `outlook_tidy` need the `mail_rules` category and `"mailbox_settings_write": true` in config.json. Then run `outlook-mcp auth` again and restart, so the sign-in can change rules.

More in [Intent tools](#intent-tools-early-preview--opt-in).

---

## What's new

**1.39.2**: a security update for reading PDF attachments; it changes nothing unless you installed the `documents` extra. It moves to pypdf 7.4.2, since a small crafted PDF could make older versions use a lot of memory; the reader's own limits already kept that to one failed read. The reader also never runs another program on a PDF now. A few unusual PDFs that used to be read are reported as not supported.

**1.39.1**: the link you get for a draft (`web_link`) opens it ready to edit. It used to open read-only on Outlook.com, and failed in new Outlook on a work account (from [@benjamin-di](https://github.com/benjamin-di)).

**1.39.0**

**Check this first if your `allow_categories` has `calendar_write` but not `mail_send`:** the calendar tools now refuse the calls that make Outlook email other people, such as deleting a meeting you organize. To allow them, add `mail_send` to `allow_categories` and restart your MCP client; that also lets the assistant send mail. Without `mail_send`, mail can't be put in Outbox any more either, since that may send it. Nothing changes if you don't use `allow_categories`, or if yours has `mail_send`.

With or without the intent tools:

- **Answer without telling the organizer.** `outlook_rsvp` takes `send_response=False`.
- **Rules can redirect mail.** `outlook_create_rule` takes `redirect_to`, and the original sender is kept (from [@benjamin-di](https://github.com/benjamin-di)). A rule that sends mail out now says so when your assistant looks for rules.
- **Invitations say what they are.** Mail that is a meeting invitation, an answer or a cancellation is marked, with whether it is for one meeting or a whole series.

In the intent tools (still an opt-in preview):

- `outlook_clear_time` moves an event to the free slot nearest its own time of day, so a lunch stays near noon.
- When mail it shows is an invitation to a series, your assistant is told to ask whether you mean one day or all.
- Long email addresses no longer stop an invitation or a send.

**1.38.0** (intent tools, still an opt-in preview): your assistant can work with meetings other people are in. Ask, for example:

- "Invite Sam and Dana to lunch on Thursday at noon."
- "Accept everything from people I know, unless it clashes."
- "Cancel everything on Friday afternoon and say I'm ill."

What you get:

- **Invite people.** `outlook_schedule` plans the event and names every new invitee by address.
- **Change one meeting.** `outlook_change_meeting` moves, renames or cancels a meeting of yours, skips one day of a series or ends it. For someone else's, it accepts, declines, answers tentative or proposes a new time.
- **Answer many at once.** `outlook_answer_invites` gives one answer to up to 20 invitations, and never to one from someone you have never written to.
- **Free a window.** `outlook_clear_time` declines, cancels or moves what is in it.
- **You approve each one first.** The summary starts with what can't be undone, and counts the people Outlook will email or says whether the organizers are told.

Know before you use it: accepting one day of a series nobody has answered, or marking it tentative, makes Outlook mark the rest of the series tentative. The summary says so. In one of three live runs, two of ten answers within one series were refused and reported as `failed`; the cause is open, so check the results. The [CHANGELOG](https://github.com/mpalermiti/outlook-mcp/blob/main/CHANGELOG.md) has the details.

Also new, with or without the intent tools: `outlook_read_message` returns a message's Message-ID. If your `allow_categories` has `calendar_write` but not `mail_send`, upgrade: the check meant to refuse changes on someone else's calendar was reading the wrong calendar, and is fixed.

**1.37.1** (intent tools, still an opt-in preview): `outlook_find` marks mail that came through a mailing list, so your agent can tell a promotion from personal mail. In our tests, "Delete promotional email older than 30 days" now gets done in 11 of 12 runs, up from 1 of 6. It still shows you the plan first.

**1.37.0** (intent tools, still an opt-in preview):

- **Send, once you approve.** `outlook_send` sends a draft `outlook_compose` wrote, after you approve a summary that names every recipient by address and shows the files and the start of the text. A draft changed since is refused.
- **Rules that keep working, once you approve.** A tidy plan can now add an inbox rule or a Focused Inbox setting that keeps acting on new mail. Its summary starts "From now on, without asking: …", and `outlook_carry_out_far_reaching` carries it out.
- **Undo takes the rule away.** `outlook_undo` deletes a rule a tidy made, if it's still as tidy made it, and still puts the messages back when you've already deleted the rule yourself.
- In Claude Code, answer these approvals with "Yes", not "Yes, and don't ask again" ([why](https://github.com/mpalermiti/outlook-mcp/blob/main/SECURITY.md#security-design)).

Every earlier change is in the [CHANGELOG](https://github.com/mpalermiti/outlook-mcp/blob/main/CHANGELOG.md).

---

## Features

**96 tools** across 15 categories. 71 load by default; the four rule tools,
document reader, MIME export, contact photo tool and the intent tools (an early
preview) are opt-in groups (see [Toolset selection](#toolset-selection-optional--outlook_mcp_toolsets)), and you can
load fewer, so the assistant carries only the tool schemas you need on each turn. Where Graph
behaves differently on a personal mailbox (inbox rules, online meetings, ids in search results),
the tools and these docs say so.

It isn't for you if you need work or school (Microsoft 365) accounts: Entra ID sign-in and admin
consent are out of scope. Nor if a mail-only reader would do: this has 96 tools.

- **Auth (1)** -- auth status check (login is via CLI)
- **Mail Read (8)** -- list inbox (with Focused Inbox and uncategorized filters), read message, opt-in original MIME export, bulk read by ID via `$batch`, search (KQL), list folders, delta-sync inbox changes, composed "since last call" digest across mail/events/contacts
- **Mail Write (3)** -- send, reply/reply-all, forward
- **Mail Triage (9)** -- move, delete (soft by default), flag, categorize, mark read/unread, reclassify (Focused Inbox), list/set/delete per-sender Focused Inbox overrides
- **Mail Rules (4)** -- list rules in execution order, create from sender/subject/body conditions, update (reads the rule first, so other actions survive a re-point), delete — opt-in toolset group
- **Calendar Read (4)** -- list events (with recurring expansion), get event details, find events by key, delta-sync event changes
- **Calendar Write (6)** -- create, update, delete, RSVP (accept/decline/tentative), attach and remove event files
- **Contacts (8)** -- list, search, get, create, update, delete, delta-sync changes, set a contact's photo (opt-in)
- **To Do (14)** -- task lists, tasks (list/get/create/update/complete/delete), checklist items (add/update/delete), task attachments (list/download/upload/delete)
- **Drafts (5)** -- list, create (new, or a reply, reply-all or forward in the message's thread), update, send, delete
- **Attachments (6)** -- list, download, read document text (opt-in), send-with-attachments, attach-to-draft, remove-draft-attachment
- **Folder Management (3)** -- create, rename, delete mail folders
- **Threading and Batch (3)** -- list thread, copy message, batch triage
- **User and Admin (4)** -- whoami, list calendars, list categories, mail tips
- **Intent Tools (preview) (18)** -- send a draft the intent tools wrote, once you approve its summary; plan a cleanup of a folder's oldest 100 matching messages (and an inbox rule or Focused Inbox setting that keeps doing it to new mail), an event, with the people to invite, a change to a meeting, an answer to one invitation or to many at once, a window of time to free, or undoing what these tools changed, for you to approve, then carry out exactly the plan you approved; what arrived and what needs you since your last call; find a person, message, thread, file, event, task, draft, rule or folder by name or words in one call, with reasons and warnings; your days in a window, with free blocks, overlaps, open invitations and tasks due; conversations waiting on you or on others; a brief on a person, a meeting or a topic; and four that write only in your own mailbox: a draft (sent only through `outlook_send`), tasks, a follow-up flag, a contact (opt-in `intents` group; see [Intent tools](#intent-tools-early-preview--opt-in))

**Design principles:**

- **BYOID** -- Bring Your Own ID. You register your own Azure AD app. No shared client ID.
- **Zero telemetry** -- no analytics, no local caching, no third-party calls (the narrow exceptions to caching are under [Privacy and Security](#privacy-and-security)).
- **Token storage** -- encrypted by the OS via `azure-identity` (macOS Keychain, DPAPI on Windows, Linux Secret Service).
- **Input validation** -- all inputs validated (email, Graph IDs, OData, KQL, datetimes) before any API call.
- **Read-only mode** -- set `read_only: true` in config to block all write operations. Note this limits the *tools*, not the *token* -- see [What `read_only` does and does not do](#what-read_only-does-and-does-not-do).
- **Soft delete** -- delete moves to Deleted Items by default. Hard delete requires explicit `permanent: true`.
- **Timezone-aware** -- calendar operations respect your configured IANA timezone.
- **Relative dates** -- every datetime parameter takes ISO 8601 or an offset: `7d` is seven days ago, `+7d` is seven days from now, `now` is this moment. Units: `m`, `h`, `d`, `w`.
- **Bounded attachments** -- attachment reads and writes are confined to `attachments_dir`, so a message that asks an agent to mail a file elsewhere on disk cannot be obeyed.
- **Bounded delta cursors** -- a `delta_token` is caller-held state, so it is untrusted input. Every URL that would carry a Graph bearer token is parsed and required to be https on `graph.microsoft.com`, which is what stops a poisoned cursor from redirecting your mailbox token to someone else. Its path must also be the delta endpoint of the tool it was handed to, so a cursor cannot point a delta tool at some other part of the mailbox.
- **Workflow prompts** -- `morning_brief`, `triage_folder` and `catch_up` ship as MCP prompts, so the common sequences do not have to be reconstructed call by call.

### Agent-friendly shape

Typed tool schemas, not output to parse, and fewer, cheaper calls:

- **Fewer round trips** — up to 20 messages read or triaged in one Graph `$batch` request, folders by name or path (`Inbox/Travel/Flights`), and delta cursors that return only what changed.

- **Concise mode** — pass `concise=True` to the six high-volume read tools (`outlook_list_inbox`, `outlook_read_message`, `outlook_read_messages`, `outlook_search_mail`, `outlook_list_events`, `outlook_list_thread`) to drop bulky fields: full message bodies, quoted prior-message text in threads, body previews and categories on inbox listings. On `outlook_list_events` the trade is different and smaller: `organizer`, `response_status`, `type`, `show_as` and `key` come off, `is_organizer` and `attendees_count` are added, and `is_online` is spelled `is_online_meeting`, so a concise scan cannot tell a recurring occurrence from a one-off. Default `concise=False` preserves the existing response shape — strict backward compat.

- **Structured Graph errors** — every tool turns msgraph SDK exceptions into a tool error whose text carries Graph's message and a recovery hint: re-auth on 401, a link to the repo's [ROADMAP dead-ends list](https://github.com/mpalermiti/outlook-mcp/blob/main/ROADMAP.md#investigated-and-not-viable) on 403/`ErrorAccessDenied`, re-list on 404/`ErrorItemNotFound`, back-off on 429, retry on 503 — except on the tools that can email someone (mail, invitations, event updates, RSVPs), where a 5xx says the write may already have gone through and where to check, because those writes are never re-sent after one. `OutlookMCPError` subclasses and validation errors pass through unchanged.

---

## Tool Reference

**Dates.** Every datetime parameter (`after`, `before`, `start`, `end`, `due`,
`deferred_send_datetime`) accepts ISO 8601 — `2026-10-22` or `2026-10-22T14:30:00Z` — or a
relative offset: `7d` is seven days **ago**, `+7d` is seven days **from now**, and `now` is
this moment. Units are `m`, `h`, `d`, `w`. Bare means *ago*, matching the usual CLI
convention, so a due date in the future needs the `+`. Zone-less input is interpreted in your
configured `timezone`; responses are UTC, except a To Do task's `due`, which comes with its zone
in `due_time_zone`: some accounts store a repeating task's due in the zone it was sent in, others
in UTC.

**Folders.** Every `folder` argument, `outlook_create_folder`'s `parent_folder` and
`outlook_batch_triage`'s move target take a well-known name (`inbox`, `junkemail`), a display
name (`Junk Email`), a Graph ID, or a path: `Inbox/Travel/Flights` is Flights under Travel under
Inbox. A `/` inside a folder's own name is written `//` (`Inbox/Q1//Q2`). A display name finds a
top-level folder of that name first; a name that several nested folders share is refused, and
the error lists their paths. `outlook_rename_folder` and `outlook_delete_folder` take an ID.

### Auth

| Tool | Description |
|------|-------------|
| `outlook_auth_status` | Check if authenticated and whether read-only mode is active. |

> **Note:** Authentication is handled via the CLI (`outlook-mcp auth`), not through MCP tools. See [Sign in](#sign-in) above.

### Mail Read

| Tool | Description |
|------|-------------|
| `outlook_list_inbox` | List messages in a folder. `folder` accepts display names, well-known names, paths (`Inbox/Travel/Flights`), or Graph IDs. Filter by read status, sender, date range, Focused Inbox classification, or no categories (`uncategorized_only`). Pagination via `cursor` (or `skip`). |
| `outlook_read_message` | Get full message by ID, or by its Message-ID header value (`<abc@example.com>`, matched exactly; the response's `id` is the Graph ID the other tools take, and its `internet_message_id` the Message-ID, which is the same in every mailbox the message reached). Format: `text` (Graph's plain-text rendering), `html`, or `full` — the stored body, usually HTML, in both `body` and `body_html`; read `text` for plain text. Pass `include_deferred_send=True` to also surface the draft's scheduled delivery time. Pass `include_sender_auth=True` to add `sender_authentication`, Microsoft's verdict on the From domain: `authenticated`, `from_domain`, the `dkim`, `dmarc` and `compauth` results, and a short `reason`. Only Microsoft's own topmost `Authentication-Results` header counts, and `authenticated` is true only for a pass aligned with the From domain. It vouches for `from_domain` only, never for the display name, and `false` means unverified, not spoofed. A meeting email also has `meeting`: `what` it is (`invitation`, `cancellation`, `accepted`, `tentative` or `declined`) and what it is `of` (`one_meeting`, `series` or `one_day_of_series`). |
| `outlook_read_messages` | Bulk read up to 20 messages by ID via Graph `$batch` in one round-trip. Per-message shape matches `outlook_read_message` byte-for-byte for the same `(format, concise, include_deferred_send, include_sender_auth)`. Partial-failure tolerant: 404s on some IDs surface in `failures[]` without failing the whole call. Use NOT N `outlook_read_message` calls. |
| `outlook_search_mail` | Search mail using KQL query. With no `folder`, Graph searches every folder but Junk Email and Deleted Items; pass one to search it by name, path or ID. A `cursor` continues the search in the folder it started in. Graph has been seen to end a search a little past 250 results without saying so (255–275 on Exchange Online; 275 also observed on Outlook.com), so a last page past 250 carries `incomplete`, a note that older matches may be missing and how to reach them. |
| `outlook_list_folders` | List mail folders with counts, `parent_id`, and `child_count`. Pass `recursive=true` to walk the full folder tree (subfolders included); each folder then carries its `path`, the form every `folder` argument accepts. |
| `outlook_list_inbox_delta` | List only inbox changes since the last call. `folder` (default `inbox`) takes a name, path or ID. First call returns a full snapshot plus a `delta_token`; subsequent calls (token passed back) return only added/updated/deleted items. Deletes come back as `{id, is_deleted: True}`. Cursor is stateless — agent persists and replays. |
| `outlook_changes_since` | One structured "since last call" digest composing mail/events/contacts deltas. Returns counts + `urgent_flagged` mail + top-5 `by_sender` + new/cancelled events. Each resource has an independent `delta_token`; stale-token recovery (HTTP 410) auto-resyncs that resource and surfaces `_meta.resync`. The first call covers the last `fallback_window_hours` (default 24): Mail requests Graph's received-time filter and enforces it client-side when ignored (`_meta.mail_window_fallback`); contacts are kept by last-modified time, and events by the calendar view (the window plus the next 7 days). Where Graph honours the mail filter, later calls keep it: mail received before the window reports only deletes, moves out of the inbox and read/unread changes, not new flags or categories. `has_more` names any resource the per-call cap stopped mid-sync; replace the stored `delta_tokens` dictionary with the returned one and pass it back; do not merge the dictionaries. It keeps `mail_bootstrap_from` while a mail bootstrap is unfinished, so continuation keeps the original bound and reports it in `window.from`. A reply with no new cursor hands back the token passed in. Designed for recurring agent loops. |
| `outlook_export_message` | **Opt-in** (`mime` group). Export original MIME by Graph message ID as a `message/rfc822` resource blob after JSON metadata (`size_bytes`, `sha256`); read-only, bounded to 10 MiB. |

Original MIME export uses the existing sign-in and needs no additional scope or package.
Enable it with `OUTLOOK_MCP_TOOLSETS=mail,mime` (plus any other groups you need) and restart.
It preserves the original bytes, including attachments; it does not parse or rewrite them.
The result contains a small JSON metadata block followed by an embedded resource with a
base64 blob, never decoded text. Messages larger than 10 MiB are refused while streaming.
A throttled request (HTTP 429) returns an error; bulk exporters must pace their calls and
handle throttling rather than relying on automatic retries.

### Mail Write

| Tool | Description |
|------|-------------|
| `outlook_send_message` | Send email. Supports TO/CC/BCC, HTML or Markdown body, importance level, `reply_to` and a read receipt (`request_read_receipt`). |
| `outlook_reply` | Reply or reply-all to a message, the text above the quoted original. Plain text keeps its paragraphs, line breaks and `- ` lists; a plain-text thread gets a plain-text reply. |
| `outlook_forward` | Forward a message to one or more recipients with optional comment, which keeps its line breaks like a reply's text. |

Bodies are plain text unless `is_html=True` (HTML, sent as written) or `is_markdown=True`. Markdown is converted to HTML for a safe subset: paragraphs, line breaks, `-`/`*`/`+` and numbered lists, `**bold**`, `*italic*`, `` `code` ``, and `[text](url)` links to `https:` and `mailto:` addresses only. An image, `![alt](url)`, becomes a link to it, never an embedded picture. Everything else, raw HTML included, is shown as written. `outlook_send_message`, `outlook_reply`, `outlook_forward` (its `comment`), `outlook_create_draft` and `outlook_update_draft` take it; on a plain-text thread a Markdown reply is sent as written, as plain text.

### Mail Triage

| Tool | Description |
|------|-------------|
| `outlook_move_message` | Move a message to a folder by name, path or ID. |
| `outlook_delete_message` | Delete a message. Soft delete (Deleted Items) by default. `permanent: true` for hard delete. |
| `outlook_flag_message` | Set follow-up flag: `flagged`, `complete`, or `notFlagged`. |
| `outlook_categorize_message` | Set categories on a message. |
| `outlook_mark_read` | Mark a message as read or unread. |
| `outlook_reclassify_message` | Move a message between Focused Inbox and Other (`focused` / `other`). |
| `outlook_list_inbox_overrides` | List Focused Inbox per-sender override rules. |
| `outlook_set_inbox_override` | Upsert a per-sender Focused Inbox override (`focused` / `other`). Case-insensitive sender matching; PATCH-if-exists, else POST. |
| `outlook_delete_inbox_override` | Delete a Focused Inbox override by ID. |

### Mail Rules

Server-side rules: they run whether or not any Outlook client is open. A rule is **durable, not a one-off** — create one and it keeps applying to all future mail long after the agent that made it has disconnected. That is what makes rules useful, and it is also why `outlook_create_rule` and `outlook_update_rule` are annotated destructive — re-enabling one resumes whatever it does — and why `forward_to` / `redirect_to`, and re-enabling a rule that forwards or redirects, additionally require the `mail_send` category: a forwarding rule keeps mailing a third party after the session ends, which is the standard way a compromised mailbox gets drained. Hard delete is not offered here — `delete` moves matching mail to Deleted Items, which is recoverable. The same `mail_send` gate covers the indirect routes to a forwarding rule starting work: reordering one, or disabling, reordering or deleting a `stop_processing_rules` or `permanentDelete` rule that was hiding it — `permanentDelete` removes the message before later rules see it. Repairing an errored forwarding rule needs `mail_send` too: the repair puts it back into service. And a listing that stopped early (`complete: false`) counts as "cannot tell", so it gates the same way rather than assuming nothing is hidden. A rule that never runs until the rule above it changes is still a rule that forwards mail.

| Tool | Description |
|------|-------------|
| `outlook_list_rules` | List inbox rules in execution order, with conditions, exceptions and actions, and whether Exchange reports an error applying the rule. |
| `outlook_create_rule` | Create a rule from sender/subject/body/attachment conditions and move, copy, mark-read, delete, forward, redirect, categorize or stop-processing actions. Returns who it forwards or redirects to. |
| `outlook_update_rule` | Change a rule's name, enabled state, sequence, target folder or mark-read action. Other actions are preserved; re-enabling a rule that forwards or redirects needs `mail_send`. |
| `outlook_delete_rule` | Delete a rule by ID. Irreversible. |

The three write tools are gated by the `mail_rules` permission category — add it to `allow_categories` (or leave `allow_categories` unset for a full read-write install).

The four rule tools are opt-in, off in a stock install: with `OUTLOOK_MCP_TOOLSETS` unset none of them is loaded — not even `outlook_list_rules` — and the surface every user pays for is unchanged. Name `rules` in `OUTLOOK_MCP_TOOLSETS` (or config.json's `toolsets`) to load them, or set `mailbox_settings_write: true`, which adds them only when no selection is made, or the selection is `classic` — an explicit selection is what you asked for, so it wins.

A rule hides as well as forwards, and the hiding needs no permission beyond `mail_rules`: a rule at sequence 1 that deletes, marks read and stops processing on "security", "sign-in" or "password" removes that mail before any later rule sees it. Read the rules of a mailbox you did not configure before trusting what it shows you.

**Not every personal mailbox allows rules.** One answered all four operations; another refused even a plain listing with 403, though its token reads categories under the same `MailboxSettings.Read` scope. A refused listing says it is either the consent or the mailbox. If a fresh sign-in does not change it, rules cannot be managed there.

**Order is Graph's to set.** On a live personal mailbox, `sequence` was ignored on both create and update: a rule created at sequence 500 and then patched to 500 stayed at the sequence Graph had assigned (128 of 127). The tools accept the field because Graph's schema does, and they return the sequence Graph actually stored — treat that returned value as authoritative, not the one you asked for. When the two differ, the reply also carries `sequence_requested`, so an ignored request is visible. The ordering and tie logic in the `mail_send` gate is defensive against a listing that reports equal or missing sequences, not something this API was observed to produce.

Creating, updating or deleting a rule also needs `MailboxSettings.ReadWrite` on the token. The default read-write consent set requests `MailboxSettings.Read` only, so the write tools answer `ErrorAccessDenied` until the token carries the scope. To enable the write tools:

1. **Ask for the write scope at sign-in.** Set `mailbox_settings_write: true` in your config. The default read-write consent asks for `MailboxSettings.Read` only, so without this every rule write answers `ErrorAccessDenied` no matter what the app registration allows.
2. **Re-run `outlook-mcp auth`.** Consent is granted per *requested* scope and an existing token keeps the scopes it was issued with, so the new scope only lands on a fresh consent.
3. **Restart the server.** Tools are chosen when the process starts, so the rule tools appear only after a restart — a config change mid-session does nothing to the surface, and the write scope alone does not add them.
4. **If your tenant restricts it**, add `MailboxSettings.ReadWrite` (delegated, Microsoft Graph) to the app registration in the Azure portal and grant admin consent before step 2. A personal account does not need this.

`outlook_mcp` cannot detect a half-configured setup: a token without the scope authenticates fine and reads keep working, and every rule write fails at Microsoft's end with `ErrorAccessDenied`. If rule writes fail while `outlook_list_rules` works, the scope is the cause.

### Calendar Read

| Tool | Description |
|------|-------------|
| `outlook_list_events` | List events in a date range. Expands recurring events. Each event carries `type` — `occurrence` or `exception` for an instance of a series, `singleInstance` for a one-off — so a listing tells recurring work apart without a second call. A `seriesMaster` never appears here: `calendarView` returns expanded instances, so use `outlook_get_event` to see a master. Each event also carries `show_as`, the free/busy status Outlook labels "Show as". Configurable via `days`, `after`, `before`. `calendar` selects which calendar to read: omit (or `"primary"`) for the default, otherwise a display name (case-insensitive; not-found and ambiguous errors name what exists) or an ID from `outlook_list_calendars`. A `cursor` continues the listing it came from, so later pages need neither `calendar` nor a second lookup. An event that has a `key` (see `outlook_create_event`) carries it; one without has no `key` field. `concise=True` omits `type`, `show_as` and `key`. |
| `outlook_get_event` | Get full event details: attendees, body, online meeting URL, recurrence, `type` (`singleInstance` / `seriesMaster` / `occurrence` / `exception`), `show_as`, `key` (`null` when the event has none), and `attachments` — `id`, `name`, `size`, `content_type` and `is_inline` of each file, never its bytes (`[]` when there are none; read with a second request only when Graph reports the event has attachments). Pass either `event_id` or an invitation's `message_id` to resolve the exact event in your calendar (never by subject). Returns current details and invitation staleness, plus nullable `is_organizer`, `allow_new_time_proposals`, `is_cancelled` and attendee `proposed_new_time` slots with their zones. Missing metadata stays null; organizer status is relative to the calendar owner. |
| `outlook_find_event_by_key` | Find the events whose `key` is the one given — the caller's own reference set by `outlook_create_event` or `outlook_update_event`. No date window: a booking months away is found as readily as tomorrow's. Searches the default calendar, or `calendar` (resolved as for `outlook_list_events`). Returns events in the default listing's shape, `key` included: single events and series masters, never occurrences, so the ID found is the one to update. Nothing matching returns an empty list; `has_more` is `true` when more than 25 events share the key. |
| `outlook_list_events_delta` | List only event changes inside a window since the last call. `start` and `end` (ISO 8601) required on the first call (Graph constraint — no whole-calendar sync). Each changed event carries every field the **default** `outlook_list_events` listing returns except `key`, `type` and `show_as` included, plus `is_deleted` (`concise=True` has its own narrower shape, which the delta tool does not mirror). Unlike the listing, this endpoint *does* return `seriesMaster` items, so a caller seeding from `outlook_list_events` should expect ids here that the seed never held. Deletes come back as `{id, is_deleted: True}` and nothing else. Cursor is stateless. |

### Calendar Write

| Tool | Description |
|------|-------------|
| `outlook_create_event` | Create event with location and attendees. `start`/`end` may be relative (`+2h`, `now`); the result then shows the time each became, in the event's zone. A `start`/`end` with a `Z` or offset is saved as that moment in the event's zone; if Graph would place a single event (not a series) elsewhere, it is saved as typed (filed in UTC) and the result's `note` says so; a gap no time zone rule explains is not changed, only reported in the `note`. `is_online=True` adds an online meeting; it may have no effect on some personal accounts, so the result carries `is_online` as Graph reported it (omitted if Graph's reply has no such field — read the event back). Pass `recurrence` to create a **series**: a shorthand (`daily`, `weekdays`, `weekly`, `monthly`, `yearly`, anchored on `start`) or a full [Graph recurrence object](https://learn.microsoft.com/graph/api/resources/patternedrecurrence) for anything else. `range.startDate` defaults to the event's start date. `timezone` (an IANA name such as `America/Los_Angeles`, never an abbreviation) is the zone the event is anchored in and a series is expanded in; omit it for the config `timezone`. `show_as` sets the free/busy status Outlook labels "Show as" — `free`, `tentative`, `busy`, `oof` (out of office), `workingElsewhere`, or `unknown`; omit it and Graph applies its own default of `busy`. `calendar` creates it in another calendar, resolved as `outlook_list_events` resolves it: omit (or `"primary"`) for the default, otherwise a display name or an ID from `outlook_list_calendars`. A calendar Graph lists as read-only (`canEdit: false`) is refused before anything is sent. The tools that take an event ID need no `calendar`: an ID reaches an event on any of your own calendars. `key` stores your own reference for the event (a booking number, say: 1–128 letters, digits and `. _ : @ -`) in a hidden extended property, so `outlook_find_event_by_key` can find the event again when a change to the same booking arrives. Nothing stops two events sharing a key; look it up before creating. |
| `outlook_update_event` | Update event fields (subject, time, location, body, attendees, all-day, `show_as`). Only patches changed fields. A relative `start`/`end` (`+2h`, `now`) is placed in the event's own zone and shown in the result. A `Z` or offset time is saved as that moment in the event's own zone, a Windows-named one (`Pacific Standard Time`) included, with the same `note` as on create if a single event cannot be. Pass `recurrence` to turn a single event into a series, or `remove_recurrence=True` to turn a series back into a single event. `attendees` **replaces** the whole guest list and emails invitations/cancellations; on an event that has attendees, Outlook emails them other changes too, such as a new time; `is_all_day` needs `start`+`end` in the same call, while `show_as` patches on its own. Patching a time keeps the zone the event is anchored in; `timezone` (with `start`+`end`) re-anchors it elsewhere, which is how a series created before zones existed gets repaired. On one occurrence of a series, the time given is booked but the occurrence keeps the series' zone. Moving a series' `start` to another day takes its repeat rule along, and the result's `note` says what it now reads: days it already repeats on are kept (weekdays started on a Wednesday stay weekdays), a one-day rule moves to the new day (a Monday series moved to a Tuesday becomes a Tuesday series), and an end date moves as far as the start. Several weekdays moved to a day they skip are refused, as is a rule with no exact equivalent there; pass `recurrence` with the days you want. A `start`, `end` or `recurrence` patch to a series with edited or deleted occurrences is refused, naming them — Graph would silently discard every one. Ending the series with `remove_recurrence=True` is not refused, with or without a new `start`/`end`: that discards them by request. `key` sets or replaces the event's key and patches on its own; there is no clearing one. `is_online=True` adds an online meeting and reports `is_online` as on create; `is_online=False` is refused, because Graph accepts it and keeps the meeting. |
| `outlook_delete_event` | Delete a calendar event. If you organize it, Outlook emails its attendees a cancellation, so with `mail_send` withheld the event is read first and refused if it has any, or if someone else organizes it. |
| `outlook_rsvp` | RSVP to an event: `accept`, `decline`, or `tentative`. Outlook emails the organizer the answer, with `message` if you give one. `send_response=False` records the answer without telling them, so it takes no message; with `mail_send` withheld it is the only way to answer. |
| `outlook_attach_to_event` | Attach files to an event — an e-ticket on a flight, say. `attachment_paths` resolve inside `attachments_dir`, as for `outlook_attach_to_draft`; a missing file, or one path outside it, attaches nothing. Files over 3 MB use an upload session; a chunk Graph refuses, or an upload it does not report complete, stops the call with an error rather than reporting the file attached. Returns the new attachment IDs (none yet for an upload-session file). Attendees are not sent the files when they are attached; they get them with the event's next update, so on an event with attendees this needs `mail_send` under a restricted `allow_categories`. |
| `outlook_remove_event_attachment` | Remove one attachment from an event, by the ID `outlook_attach_to_event` returned or `outlook_get_event` lists. |

### Contacts

| Tool | Description |
|------|-------------|
| `outlook_list_contacts` | List contacts with cursor pagination. Summaries carry `categories`; `outlook_search_contacts` omits the key because Graph's `$search` does not return it. |
| `outlook_search_contacts` | Search contacts by name or email. `phone`, instead of `query`, finds a number however it is written: with or without its country code, a leading `00` or trunk `0`, spaces or dashes, from at least its last seven digits. Graph's contact `$search` finds a number only as it is stored, and phone fields can't be filtered, so a phone search reads the contact listing (pages of 1,000, up to 10,000 contacts) and compares digits. `has_more` is true when there were more matches than `count`, or contacts past the 10,000th. |
| `outlook_get_contact` | Get full contact details by ID, including `middle_name`, `job_title`, `birthday`, home/business/other addresses, categories and personal notes. |
| `outlook_create_contact` | Create a new contact. `title` is the name prefix ("Dr.", "Ms."), which Outlook shows in the display name; the job goes in `job_title`. `phone_type` (`mobile`, the default, `business` or `home`) says which kind of number `phone` is. `birthday` is a date (`YYYY-MM-DD`), stored at 11:59 UTC so that it is the same date in every time zone from UTC−11 to UTC+12; `outlook_get_contact` returns that timestamp. `middle_name`, `personal_notes` and `categories` are set as given. |
| `outlook_update_contact` | Update contact fields, including `middle_name`, `company`, `title`, `job_title` and `personal_notes`. A text field passed as `""` is cleared. `categories` **replaces** the contact's whole list, as `outlook_categorize_message` does a message's, so `[]` removes every category; read the contact first to add one. `phone_type` works as on create; a `business` or `home` number **replaces** that list of numbers with the one given. `clear_phones` empties the types it names, so `phone_type="business", clear_phones=["mobile"]` moves a number saved as mobile to business in one update. `home_address`, `business_address` and `other_address` take the shape `outlook_get_contact` returns — any subset of `street`, `city`, `state`, `postal_code`, `country_or_region` — and **replace** that whole address, so pass back every part you want to keep. Omit one to leave it untouched. `birthday` sets or replaces the date, as on create. `email` **replaces** every address with the one given; `add_emails` and `remove_emails` change only the addresses they name, keeping the rest (a contact holds three at most). They are merged with what the contact holds now, and the update is pinned to that read with `If-Match`, so an edit made in between is never overwritten: a `412`, or a `404` from a contact created moments before, gets one more read, and the merge is rebuilt from it. Removing an address the contact doesn't have is refused. |
| `outlook_delete_contact` | Delete a contact. |
| `outlook_set_contact_photo` | **Opt-in** (`contact_photos` group). Set or replace a contact's photo from a JPEG, PNG or GIF file. `file_path` resolves inside `attachments_dir`, as for `outlook_attach_to_draft`. The type is read from the file's bytes, not its name. A file over this server's 20 MiB limit, an empty one or another format is refused before anything is sent. Outlook may re-encode the image (it kept PNG and GIF uploads as JPEG), and Graph's own size limit still applies. Returns `uploaded_bytes`. Needs `contacts_write`. |
| `outlook_list_contacts_delta` | List only contact changes since the last call. Deletes come back as `{id, is_deleted: True}`. Cursor is stateless. |

### To Do

| Tool | Description |
|------|-------------|
| `outlook_list_task_lists` | List To Do lists, with `is_owner` and `is_shared` so a list someone else owns is visible. |
| `outlook_list_tasks` | List tasks with status filter and pagination. |
| `outlook_get_task` | Get full task details: notes (`body`), checklist items (ordered unchecked-first), due and its zone, recurrence flag. |
| `outlook_create_task` | Create task with due date, importance, recurrence. |
| `outlook_update_task` | Update a task's title, due date, notes or importance. A repeating task's due date can't be changed here, because Microsoft would leave a duplicate task; change it in the To Do app. |
| `outlook_complete_task` | Mark task as completed. |
| `outlook_delete_task` | Delete a task. |
| `outlook_add_checklist_item` | Add a checklist item (sub-step) to a task. |
| `outlook_update_checklist_item` | Update a checklist item — mark done (`is_checked`) or rename (partial patch). |
| `outlook_delete_checklist_item` | Delete a checklist item from a task. |
| `outlook_list_task_attachments` | List attachments on a To Do task (id, name, size, content_type) with pagination. |
| `outlook_download_task_attachment` | Download a task attachment's content to a local file (confined to `attachments_dir`), or return it with `as_content=True`. Never replaces an existing file and never creates a hidden (dot) name or writes into a hidden folder; pick a new `save_path`. |
| `outlook_upload_task_attachment` | Attach a local file (from `attachments_dir`) to a task via inline base64 POST (1 byte – 20 MiB). |
| `outlook_delete_task_attachment` | Remove an attachment from a To Do task. |

### Drafts

| Tool | Description |
|------|-------------|
| `outlook_list_drafts` | List draft messages with pagination. |
| `outlook_create_draft` | Create a draft, with an HTML (`is_html=True`) or Markdown (`is_markdown=True`) body if wanted. With `reply_to_message_id` (`reply_all=True` for reply-all) or `forward_message_id`, the draft is created in that message's thread with the original quoted below, and nothing is sent; Graph fills a reply's recipients and subject, and a forward needs `to`. Creating a reply or forward draft marks the original message as read: Exchange does that as part of the create, and the draft does not put it back, so use `outlook_mark_read` with `is_read=False` if it should stay unread. Supports scheduled delivery via `deferred_send_datetime` (server-side, Outlook-desktop-compatible "Delay Delivery"). Returns the draft's `subject` (a reply's or forward's is the one Graph wrote) and `web_link` (opens the draft in Outlook on the web, ready to edit), each `null` when Graph gives none. |
| `outlook_update_draft` | Update draft fields. Accepts `is_html=True` for HTML bodies, `is_markdown=True` for Markdown ones, and `deferred_send_datetime` to set or clear the scheduled delivery time. Returns the draft's `subject` and `web_link` (opens the draft in Outlook on the web, ready to edit), each `null` when Graph gives none. |
| `outlook_send_draft` | Send an existing draft. |
| `outlook_delete_draft` | Delete a draft. |

### Attachments

> **Since 1.20.0, these tools only reach `attachments_dir`** (default `~/.outlook-mcp/attachments`).
> A bare filename resolves inside it; a path outside it is refused, including via a symlink.
> To email a file, move it there first — or widen `attachments_dir`, understanding that
> anything reachable from it can be sent. Before 1.20.0 these tools could read any file the
> server process could read, which meant an email asking an agent to attach one could be obeyed.
>
> The same fence covers the To Do attachment tools (`outlook_upload_task_attachment`,
> `outlook_download_task_attachment`): uploads read from `attachments_dir` and downloads
> write into it, so neither can sweep arbitrary files off disk. (Downloads are not
> `todo_write`-gated — they are reads, like `outlook_download_attachment`; the fence, not
> the category, is what confines them.)
>
> **A client that can't see the server's disk**, such as a remote or sandboxed one, can carry
> the bytes in the call instead, and then nothing is read from or written to disk.
> `as_content=True` on either download returns the attachment in the result, up to 10 MB:
> PNG, JPEG, GIF and WebP up to 5 MB as images, text up to 100,000 characters as text, and
> anything else, PDFs included, as an embedded resource holding the base64 bytes and their
> type. An image cut short (a PNG with no end chunk, say) comes back as that resource too.
> Text that carries control characters, or a lone surrogate its charset decoded to,
> also comes back as that resource, so it arrives unaltered. `attachments` on
> `outlook_send_with_attachments` and `outlook_attach_to_draft` takes inline files,
> `[{name, content_base64, content_type?}]`, up to 3 MB each (Graph's simple-attachment
> size). The fence still governs every path argument. An inline file is bytes the agent
> already holds and could already put in a message body, so it widens nothing.
> `outlook_attach_to_event`, `outlook_upload_task_attachment` and `outlook_set_contact_photo`
> take paths only.

| Tool | Description |
|------|-------------|
| `outlook_list_attachments` | List attachments on a message. |
| `outlook_download_attachment` | Download an attachment and save decoded bytes into `attachments_dir`, or return it with `as_content=True`. Never replaces an existing file and never creates a hidden (dot) name or writes into a hidden folder; pick a new `save_path`. |
| `outlook_read_attachment` | **Opt-in** (`documents` group, not loaded by default; see below). Read PDF pages, XLSX cells/formulas/saved results, or text in a standard text charset (UTF-8 when none is declared); `offset` / `max_chars` page the text, no file saved. |
| `outlook_send_with_attachments` | Send a message with attachments read from `attachments_dir` (auto upload session for >3MB) or passed inline in `attachments`. If a large upload fails, nothing is sent, and the error names the draft left in Drafts so it can be deleted or finished with `outlook_attach_to_draft` instead of sent twice. |
| `outlook_attach_to_draft` | Add attachments from `attachments_dir` (auto upload session for >3MB) or inline in `attachments` to an existing draft. A failed large upload is an error, never a file reported as attached. Returns the new attachment IDs (none yet for an upload-session file). |
| `outlook_remove_draft_attachment` | Remove a single attachment from a draft. |

For **readable document contents** rather than original bytes, use `outlook_read_attachment`.
The saved path from a download belongs to the server, so a remote client may not be able to open it.
`as_content=True` avoids that path and preserves the original file; the reading tool instead returns
extracted text for clients that cannot interpret the embedded binary resource. Existing downloads
and their defaults are unchanged.

PDF and XLSX parsing is optional: install `outlook-graph-mcp[documents]` (for example,
`uv tool install 'outlook-graph-mcp[documents]'`, `pipx install 'outlook-graph-mcp[documents]'`,
`pip install 'outlook-graph-mcp[documents]'`, or `uv sync --extra documents` in a source
checkout). Enable the opt-in `documents` group with
`OUTLOOK_MCP_TOOLSETS=mail,attachments,documents` (plus any other groups you need) and restart.
Naming groups loads only those, so list every group you want; see
[Toolset selection](#toolset-selection-optional--outlook_mcp_toolsets).
When enabled, a base install can read text in a standard text charset (UTF-8 when none is declared),
and returns an installation hint for PDF/XLSX. Parser dependencies have bounded versions
and are imported only in a short-lived worker; they add no requirement to the base install.

`outlook_read_attachment(message_id, attachment_id, offset=0, max_chars=20000)` returns `text`,
`next_offset` (null at the end), `total_chars`, file `bytes` / `sha256`, and `warnings`. Continue with
the same IDs and the returned offset until null. Each continuation downloads and parses the
whole file again, then returns the requested slice; there is no document cache. Use a larger
`max_chars` (up to 50000) to reduce repeated work. PDF output marks page numbers; a page without a
text layer is reported as blank or needing OCR. Extracted **PDF** text lines are prefixed with
`| `, so only the PDF reader can emit an unprefixed `[Page N]` structural marker in PDF output.
This guarantee is PDF-only: XLSX and text chunks can start mid-cell or mid-line, and apparent
cell addresses or page markers in their contents are untrusted text. No OCR is performed. XLSX output includes hidden
sheets, cell addresses, number formats, formulas and `saved_result` (Excel's stored value, null when
absent). Formulas are **not recalculated**, and charts/images are not extracted. All attachment
contents remain untrusted data.

Worksheet metadata (`sheets`) is returned only at offset 0, and only when its serialized list
plus at least one text character fits `max_chars`; otherwise the list is omitted and worksheet
names remain in the paged text. A workbook above 100 sheets is refused; displayed sheet names
are cut to Excel's 31-character limit, with `… [N]` marking a cut name and its one-based
worksheet position so shared prefixes remain distinguishable. Names within the limit are unchanged.
`max_chars` budgets text plus serialized worksheet metadata;
the fixed response envelope and bounded warnings are separate. A PDF slice starting mid-line
receives a `| ` presentation prefix when it fits. `continuation_prefix` identifies that prefix:
strip it before joining chunks to reconstruct the text. Offsets and `total_chars` count the
canonical text, excluding this presentation prefix.

Reading is limited to 10 MiB of file bytes, 200 PDF pages, 100,000 visited spreadsheet cells, one
million extracted characters and 50 MiB / 2,000 entries of expanded XLSX content. `max_chars`
has a ceiling of 50,000. Text is decoded in-process; all extracted text is cleaned of control
characters before paging. PDF/XLSX use a **subprocess for crash and resource containment,
not a sandbox**: server credential environment variables are absent,
but it runs as the same user with filesystem, network and Keychain access. A parent watchdog
polls RSS every 10 ms and kills a parser above 256 MiB on Linux, macOS and Windows; brief
overshoot between polls is possible. Only one parser runs at a time, with a 30-second wall timeout.
OS resource limits supplement these checks where supported.
A limit is an explicit error, never a silently partial document.

### Folder Management

| Tool | Description |
|------|-------------|
| `outlook_create_folder` | Create mail folder (top-level, or nested under `parent_folder`: a name, path or ID). |
| `outlook_rename_folder` | Rename a mail folder, by ID. |
| `outlook_delete_folder` | Delete a mail folder by ID (refuses well-known folders). |

### Threading and Batch

| Tool | Description |
|------|-------------|
| `outlook_list_thread` | Get all messages in a conversation thread. |
| `outlook_copy_message` | Copy a message to another folder (name, path or ID). |
| `outlook_batch_triage` | Batch move/flag/categorize/mark_read (max 20 per call). One Graph `/$batch` round-trip instead of one request per message; a message Graph throttles is re-sent after its `Retry-After` rather than reported as failed. `mark_read` takes `true`/`false` (or `read`/`unread`). |

### User and Admin

| Tool | Description |
|------|-------------|
| `outlook_whoami` | Get current user profile. |
| `outlook_list_calendars` | List available calendars, including `owner` (`name`, `address`) and `can_view_private_items`. Missing owner or private-item permission metadata is `null`; `false` means you cannot see private items on that calendar. Use the calendar ID when names repeat. |
| `outlook_list_categories` | List category definitions with colors. |
| `outlook_get_mail_tips` | Pre-send check (OOF, delivery restrictions). |

### Intent Tools (preview)

| Tool | Description |
|------|-------------|
| `outlook_find` | Resolve a name, search words, an exact id, an address or a Message-ID to people, messages, threads, files, events, tasks, drafts, rules or folders, with the reasons each matched and any warnings (a lookalike address, a failed sender check, mail from a mailing list, an invitation from a stranger). `single` only for an exact reference or someone you have sent mail to; otherwise ranked `candidates`. With no `words` it lists instead: mail newest first, in one folder or all mail, up to 25, with the `before` for the next page on its `coverage` line, or every Inbox rule. `tab` picks the Inbox's Focused or Other mail. Read-only. Opt-in `intents` group, early preview: see [Intent tools](#intent-tools-early-preview--opt-in). |
| `outlook_agenda` | Your days in a window (`today` by default, at most 31 days): each day's meetings, free blocks of at least `min_free` minutes between `day_start` and `day_end`, the minutes taken, meetings that overlap, invitations you have not answered, and To Do tasks due or overdue. Reads up to five of your calendars, the default first, and keeps a meeting that is on two of them once. `zone` shows the times in another place. Free blocks come from your own calendars only. Read-only. Opt-in `intents` group, early preview. |
| `outlook_open_loops` | Conversations waiting on you (the latest message is someone else's, to you) and on others (the latest is your letter to someone else), over a look-back `window` (14 days unless given, at most 90), plus flagged letters from before the window that nobody answered. `older_than` keeps only longer waits; `person` and `words` narrow to the conversations they are in. Mailing-list mail and what Focused Inbox puts in Other are left out. Candidates for you to judge, not verdicts. Read-only. Opt-in `intents` group, early preview. |
| `outlook_catch_up` | What arrived and what needs you. The first call reads a look-back `window` (`24h` unless given, at most 31 days); every answer returns a `cursor`, and the next call passes it back, replacing the old one, to hear only what arrived since. New Inbox mail lands in the first of `needs_reply`, `replies_to_you`, `follow_ups` (a reply on a flagged conversation) or `other_mail` (counted, with the top senders); alongside, flags due, open invitations, today's meetings, To Do tasks due and, with a cursor, what changed on your calendar. `focus` narrows to mail, calendar or tasks. Inbox and primary calendar only. Read-only. Opt-in `intents` group, early preview. |
| `outlook_brief` | What's going on with one `person` (a name or address), `meeting` (an event id or words) or `topic` (search words). A person: who they are (with a saved contact's details), recent mail both ways, conversations waiting on either side, upcoming meetings with them, files they sent, and tasks linked to that mail or naming them. A meeting: the event, who was invited and how each answered, recent mail among those people about it, and its files; notes or decisions show only if someone emailed them. A topic: matching mail, events, files and tasks. `window` is the mail look-back (`30d`, at most 365 days). Several people or meetings matching return `candidates`. Read-only. Opt-in `intents` group, early preview. |
| `outlook_compose` | Write a draft for you to review; it never sends, and nothing in it can. `mode` `new` takes `to` and `subject`; `reply` and `reply_all` take `message_id`, and Graph picks the recipients and subject unless you pass them; `forward` takes `message_id` and `to`. `to`, `cc` and `bcc` take addresses, or names of people you have written to: a name that matches two people, or someone you have never written to, returns `candidates` and writes nothing. The body is plain text or Markdown. Each recipient on the draft comes back with whether you have written to them and any warning: a first-time or lookalike address, or a name that looks like someone you write to at another address (a reply's recipient is Graph's pick, under the name its sender gave). It returns `ready_to_send`, the summary `outlook_send` accepts for this draft, and `send_at` sets a time the draft goes once sent. Needs `mail_drafts`. Opt-in `intents` group, early preview. |
| `outlook_capture_task` | Add 1 to 10 tasks to one of your own To Do lists: the default, or `task_list` by name or id. A list someone else owns is refused. `due` is a date or time (`2026-12-04`, `+2d`), not before today; `reminder` rings then, so it needs a time. `from_message_id` or `from_event_id` links each task back to that message or event. Needs `todo_write`. Opt-in `intents` group, early preview. |
| `outlook_follow_up` | Flag a message to follow up by a date or time (`by`: `2026-12-04`, `+3d`), with a start date of today, or `clear=True` to mark the flag done. `thread` (a conversation id) works on the conversation's marker: clearing completes every open flag in it (a reply arriving doesn't hide one), and flagging re-dates its open flag or, with none, flags its newest message outside Junk and Deleted Items, naming whose it is. Only you see a flag; `outlook_catch_up` and `outlook_open_loops` find it when it comes due, and it is counted once. Needs `mail_triage`. Opt-in `intents` group, early preview. |
| `outlook_save_contact` | Add a contact, or update the one with that address rather than add a second: `person` is an address or a contact id, or `from_message_id` saves that message's sender, under the name they gave if it passes the checks a lookalike or disguised name fails (such a name is left out and comes back as a warning; mail from you is refused). `fields` sets `given_name`, `surname`, `company`, `job_title`, `mobile_phone`, `business_phone`, `home_phone`, `birthday` (YYYY-MM-DD) and `notes`; an update changes only those and shows each before and after (one phone number replaces that list, and every number it replaces is shown). Two contacts with the address return `candidates`. Needs `contacts_write`. Opt-in `intents` group, early preview. |
| `outlook_tidy` | Plan a cleanup of the oldest 100 messages in one folder that match: archive, move, delete (to Deleted Items), mark read or unread, add a category, flag or clear a flag. Narrow by `sender` (addresses or domains), `older_than`, `newer_than` and `unread`. Changes nothing: it returns the plan's `says` lines for the person to approve, a `plan_id`, and the messages by number; it checks every message it lists against the selection itself, and leaves out (and counts) any that don't match. `from_now_on="rule"` adds an inbox rule that keeps doing it to new mail from those senders (addresses or domains, not both; a domain matches any sender address containing it, `@t.co` also `@t.com`, and the summary says "Senders containing"; archive, move or categorize: a rule that marks mail read or deletes it is shown for review only until a later version), and `from_now_on="other"` sends one sender's mail to Focused Inbox's Other. Either keeps acting, so the plan's first line reads "From now on, without asking: …", its summary is at most 8 lines, every sender it names and the folders it tidies and files into are shown whole (or the plan is refused, saying what to change), and `outlook_carry_out_far_reaching` carries it out; a rule needs `mail_rules` and `mailbox_settings_write`. Read-only. Opt-in `intents` group, early preview. |
| `outlook_schedule` | Plan an event: `title`, `start`, and `end` or `length`, with `place`, `body` (a note), `show_as`, `people` (addresses to invite) and `calendar` (another of yours, or a shared one you can edit) if you want them. `key` is your own booking reference, never an event id: the event booked with it is changed instead of a second one added; an event's id is refused (`outlook_change_meeting` changes any other event). Changes nothing: it returns the plan's `says` lines for the person to approve, a `plan_id`, and the events it overlaps (one that only touches it, back to back, doesn't). A plan that invites people, changes an event that has attendees, or writes to a calendar someone else owns says so on its first line ("Can't be undone: invite 2 people to «Lunch»") and names every new invitee by address, marked "(first time)" or "(lookalike)"; `outlook_carry_out_far_reaching` carries it out, and it needs `mail_send`. More people than 8 lines can name are refused, never counted as "and N more". All-day, repeating and online events are not built yet. Read-only. Opt-in `intents` group, early preview. |
| `outlook_change_meeting` | Plan one change to one event, named by its id (`meeting`, from `outlook_find` or `outlook_agenda`). For an event you organize, `do` is `update` (a new `start`, `end` or `length`, `title`, `place`, and people to `add` or `remove`, by address), `cancel`, `skip` (one occurrence) or `end_series` (`end_after`, its last date). For a meeting you're invited to: `accept`, `decline`, `tentative`, or `propose_time` with a new `start`. `scope: series` acts on every occurrence; `note` goes with a cancellation or an answer; `tell_organizer: false` answers without telling the organizer. Changes nothing: it returns the plan's `says` lines for the person to approve and a `plan_id`. The first line says what happens and to how many people ("Can't be undone: email this change to 4 people"), counting everyone Outlook could email, and whoever is added or removed is named by address. A plan that emails someone needs `mail_send` and `outlook_carry_out_far_reaching`. An invitation from someone you have never written to is answered only without telling them. When the organizer turned proposals off, a proposal is planned as a decline, and says so. Refused: an all-day or cancelled event, one on someone else's calendar, a new time for a whole series, and ending a series with edited or deleted occurrences (Outlook would restore them). Read-only. Opt-in `intents` group, early preview. |
| `outlook_undo` | Plan reversing a `receipt` this server run returned: messages moved back, read state, categories and flags put back, a draft moved to Deleted Items, a contact or event put back as it was, a task, contact or event a tool made deleted (that line starts "Can't be undone"), and an inbox rule `outlook_tidy` made deleted, while it is still switched on and as tidy made it (that plan keeps acting, so `outlook_carry_out_far_reaching` carries it out; a Focused Inbox setting is put back by hand). It reads every item first; anything changed since, an event that would email someone, unread mail that may ask for a read receipt (as `outlook_tidy`), mail whose folder is gone or now in Deleted Items or Junk Email, and anything it can't reverse are left out, each with what to do by hand. Changes nothing: it returns the plan's `says` lines for the person to approve and a `plan_id`. A receipt that was changed, or is from before the server restarted, is refused. Read-only. Opt-in `intents` group, early preview. |
| `outlook_carry_out` | Carry out a plan the person approved, passing its `says` lines unchanged as `summary`, with the `plan_id` and any item numbers to `skip`. The server recomputes the summary from the plan it stored and refuses any difference, refuses a plan that would reach anyone or keep acting, and checks each message is still in its folder before moving it. Before any request it also refuses arguments that aren't exactly as its schema types them (an extra argument, or `summary` or `skip` sent as text), and a `skip` too long for one row of the approval prompt (about 16 two-digit numbers). It returns each item's result and a receipt of what changed. Only changes your own mailbox, once. Opt-in `intents` group, early preview. |
| `outlook_answer_invites` | Plan one answer (`accept`, `decline` or `tentative`) to up to 20 invitations: those in `event_ids`, the unanswered ones of the next 30 days from one address (`from`), or from everyone you have written to (`all_known`). `unless_clash` leaves out what overlaps something you are busy with, or another invitation already in the plan, and any whole series, which can't be checked to its end; `note` goes with every answer; `tell_organizer: false` answers without telling anyone. Changes nothing: it returns the plan's `says` lines for the person to approve and a `plan_id`. They say how many invitations, whether the organizers are told, who they are, between which dates, and how many were left out and why ("Left out: 3 from strangers, 2 clashing"). An invitation from someone you have never written to is never answered here, told or not. A series still unanswered is answered once, for every occurrence, and the plan says so. All-day invitations and those on other calendars are left out, and one that has begun by the time the plan is carried out is left alone. A plan that tells the organizers needs `mail_send` and `outlook_carry_out_far_reaching`. Read-only. Opt-in `intents` group, early preview. |
| `outlook_clear_time` | Plan freeing a `window` of up to 14 days on the primary calendar, at most 20 events. `how` says what happens: `decline` or `tentative` answers the invitations and leaves your own events; `cancel` declines the invitations, cancels the meetings you organize (emailing everyone on them) and deletes your events nobody else is on; `move` puts your own events in free slots of `move_to`, inside your mailbox's working hours and as near their own time of day as there is room, and leaves the invitations. Other people's free time isn't checked. `note` goes with the cancellations and answers; `tell_organizer: false` answers invitations without telling anyone. Changes nothing: it returns the plan's `says` lines for the person to approve and a `plan_id`. They count each kind of effect and the people it emails, name the meetings it cancels, give each meeting it moves its new time, and count what was left out and why. An invitation from someone you have never written to is never answered; all-day events are left alone, and so are those already begun, when it is planned or when it is carried out. A plan that emails someone needs `mail_send` and `outlook_carry_out_far_reaching`. Read-only. Opt-in `intents` group, early preview. |
| `outlook_carry_out_far_reaching` | Carry out a plan the person approved that keeps acting after the call or reaches other people, passing its `says` lines unchanged as `summary`, with the `plan_id` and any message numbers to `skip`. In this version: an `outlook_tidy` plan that adds an inbox rule or a Focused Inbox setting, an `outlook_undo` plan that deletes a rule tidy made, an `outlook_schedule` plan that invites people, emails a change to a meeting or writes to someone else's calendar, and an `outlook_change_meeting`, `outlook_answer_invites` or `outlook_clear_time` plan that emails someone (each sent once: when Graph doesn't say whether it went, the answer says so and it is never sent again; one event that fails stops none of the others). The server recomputes the summary and refuses any difference, and a plan for `outlook_carry_out`; before any request it also refuses a call with an argument it doesn't take or one not of its type, and a `skip` too long for one row of the approval prompt. The messages are done first; the rule or setting last, and only when no message was left undone, asked to go after every existing rule, never stopping the rules after it or forwarding. A mailbox that refuses to list its rules is refused before anything moves. A rule that already does the same is left as it is; a Focused Inbox setting changed since the plan refuses it. It returns each item's result and a receipt (a rule may have acted on mail before it is undone). Needs the plan's categories (`mail_rules` and `mailbox_settings_write` for a rule; `calendar_write` and `mail_send` for an event). Opt-in `intents` group, early preview. |
| `outlook_send` | Send one draft `outlook_compose` made in this run of the server, exactly as its summary reads: `summary` is compose's `ready_to_send.summary`, unchanged, and `handle` its `ready_to_send.handle`, which stands for the draft for 15 minutes. The server reads the draft again and refuses any difference: every recipient by address, marked first time or lookalike, the subject, the files, a send time and a check of the text. It refuses a draft compose didn't make, one not in Drafts, one already being sent, one it can't show whole in eight lines, and, before any request, a call with an argument it doesn't take or one not of its type. A send can't be undone; a draft holding a send time is sent then, and until then you can still delete it in Outlook. Needs `mail_send`. Opt-in `intents` group, early preview. |

---

## Prompts

Three workflows ship as MCP prompts, so the common sequences do not have to be
reconstructed call by call. Any MCP client that supports prompts will list them; in most
clients they appear as slash commands or a prompt picker.

| Prompt | Arguments | What it does |
|--------|-----------|--------------|
| `morning_brief` | `folder` (default `inbox`) | Today's events, unread mail and tasks due, in the cheapest order — one scan each, `concise=True`, batched reads. |
| `triage_folder` | `folder` (default `inbox`), `count` (default 50) | One cheap scan of a folder, sorted into reply / archive / junk, applied with a single `outlook_batch_triage` call rather than one call per message. |
| `catch_up` | `since` (default `24h`) | What changed in mail, calendar and contacts, via the delta path — roughly ten times cheaper than re-scanning on a schedule. |

With the opt-in `intents` group loaded, `morning_brief` uses `outlook_agenda` then `outlook_catch_up` (no arguments), and `catch_up` uses `outlook_catch_up` and its cursor (same `since`); a prompt whose tools aren't loaded is not offered. See [Intent tools](#intent-tools-early-preview--opt-in).

They cost nothing until invoked: `prompts/list` carries only a name and one line each, and
the body is fetched on use.

---

## Configuration

Config lives at `~/.outlook-mcp/config.json` (created with `0600` permissions on macOS and Linux; see **Config permissions** below for Windows). It is read as UTF-8 on every platform, and a byte-order mark is accepted. Set the `OUTLOOK_MCP_CONFIG_DIR` environment variable to move that settings directory (config.json, auth record, and the attachments default move with it) — see [Two accounts, two instances](#two-accounts-two-instances-optional--outlook_mcp_config_dir) below.

| Field | Type | Default | Description |
|-------|------|---------|-------------|
| `client_id` | `string` | `null` | Azure AD application (client) ID. Required for auth. |
| `tenant_id` | `string` | `"consumers"` | Azure AD tenant. Use `"consumers"` for personal Microsoft accounts. |
| `expected_username` | `string` | `null` | Since 1.29: optional sign-in username for this instance. A saved sign-in for another username is refused before refreshing it; a new sign-in is checked before saving its record or using its credential. Case-insensitive; compares Microsoft's sign-in username literally, without resolving aliases. Unset keeps the existing behaviour. Older versions ignore this key with a warning and do not enforce the guard. |
| `timezone` | `string` | `"UTC"` | IANA timezone (e.g. `"America/New_York"`). Interprets zone-less dates, **and anchors every event you create** — a recurring event is expanded in this zone, so on the default `"UTC"` a 09:00 weekly meeting shifts an hour when the clocks change. To Do due dates, reminders and new recurrences are sent in this zone too, but To Do keeps only the date of a non-repeating task, not its hour, and some accounts store a repeating task's zone as UTC whatever is sent. Set it to where you are. |
| `read_only` | `bool` | `false` | When `true`, all write tools (send, reply, move, delete, create, update, RSVP) return an error. Gates the tools, not the Microsoft token -- see below. |
| `mailbox_settings_write` | `bool` | `false` | When `true`, `outlook-mcp auth` asks for `MailboxSettings.ReadWrite` instead of `MailboxSettings.Read`, which is what the inbox-rule write tools, and an `outlook_tidy` plan that adds a rule, need. Consent is per requested scope, so the Azure-portal permission alone does not put it in the token. It also loads the opt-in `rules` toolset group: asking for the scope is asking to manage rules, so the four rule tools come with it. Off by default: it widens the token to every mailbox setting, not only rules. Refused in combination with `read_only_consent`, which asks for the read scopes only — that pairing would silently never request the write scope. |
| `read_only_consent` | `bool` | `false` | When `true`, `outlook-mcp auth` asks Microsoft for the read permissions only, instead of the read-write set. For a second, read-only app registration -- see [What `read_only` does and does not do](#what-read_only-does-and-does-not-do). Requires `read_only: true`; the config is refused without it. |
| `attachments_dir` | `string` | `"~/.outlook-mcp/attachments"` | The only directory the attachment tools may read from or write to. Every path an agent supplies is resolved and must land inside it — a symlink out or a `..` is refused. Widen it only if you understand that anything reachable can be emailed, and that downloads can add new files there. It must be an absolute path (a leading `~` is expanded), and it cannot be your home folder, a folder that contains it, or a folder that contains the settings folder; a subfolder of any of them is fine. A config that breaks these rules fails to load: the server starts in its safe state and `outlook-mcp` prints a repair line. Fix it by choosing a folder of its own. |
| `allow_categories` | `list[string]` | `[]` | Optional. Restrict write tools to specific categories (see below). Empty list = all writes allowed when `read_only: false`. |
| `allow_unencrypted_token_cache` | `bool` | `false` | Permit the OAuth token cache to be written in cleartext when the platform has no encrypted store (Linux without libsecret). Off by default: authentication stops with an explanation rather than silently persisting a reusable Graph token in plaintext. macOS and Windows always encrypt and are unaffected. |
| `toolsets` | `string` | `null` | Which tool groups this server loads, as a comma-separated list such as `"mail,calendar"`, or `"classic"` for the default set. `OUTLOOK_MCP_TOOLSETS` overrides it when set and not blank. Unset loads the default set, as before. A value that is not a string is ignored with a warning. See [Toolset selection](#toolset-selection-optional--outlook_mcp_toolsets); `outlook-mcp toolsets` sets it for you. |
| `show_tips` | `bool` | `true` | Lets the server add one short tip, once per run, to a tool's result when a newer tool can do that job. While `intents` is not loaded, the first search, inbox, event-list or change-feed result, new draft, flag, task or contact names the intent tool for it and how to turn them on (`outlook-mcp toolsets classic,intents`). `false` turns it off. |

A `config.json` that repeats a key inside one object is refused, because the file would not say which value is meant.

### Commands

Prefix `uv run` from a source checkout:

```bash
outlook-mcp auth     # Sign in (device code); once per account, on the machine the server runs on
outlook-mcp status   # Check auth status, and which tool groups load
outlook-mcp logout   # Remove this instance's auth record (the OS token cache is left to age out)
outlook-mcp toolsets # Show which tool groups load; `outlook-mcp toolsets mail,calendar` sets them
outlook-mcp serve    # Start MCP server (default; stdio, or HTTP with OUTLOOK_MCP_TRANSPORT)
```

### Environment configuration (optional)

`auth`, `serve` and `status` share the same loader. It first loads and validates `config.json`
(or the existing defaults when no file exists), then reads these optional variables. A bad,
unreadable or symlinked config still refuses startup; environment values cannot bypass it.
No override is automatically written back to the file.

| Variable | Input | Relation to the file/default value |
|----------|-------|-----------------------------------|
| `OUTLOOK_MCP_CLIENT_ID` | Nonempty string | Supplies `client_id` only when the file has none; a different app registration is refused |
| `OUTLOOK_MCP_EXPECTED_USERNAME` | Nonempty string | Supplies `expected_username` only when the file has none; a different username is refused, as for `client_id` |
| `OUTLOOK_MCP_TENANT_ID` | Nonempty string | Overrides `tenant_id` |
| `OUTLOOK_MCP_TIMEZONE` | IANA timezone | Overrides `timezone` |
| `OUTLOOK_MCP_READ_ONLY` | `true` or `false` | May enable a restriction; cannot disable one |
| `OUTLOOK_MCP_READ_ONLY_CONSENT` | `true` or `false` | May enable read-only consent; requires effective `read_only: true` |
| `OUTLOOK_MCP_ALLOW_CATEGORIES` | JSON array of category names | May narrow the permitted categories; cannot widen them |
| `OUTLOOK_MCP_ATTACHMENTS_DIR` | Directory path | Must resolve to the configured directory or a descendant |
| `OUTLOOK_MCP_ALLOW_UNENCRYPTED_TOKEN_CACHE` | `true` or `false` | May prohibit plaintext storage; cannot enable it unless the file already permits it |
| `OUTLOOK_MCP_SHOW_TIPS` | `true`/`false` or `1`/`0` | Overrides `show_tips`, either way; blank counts as unset |

Unset variables do nothing. A supported variable set to an empty value refuses startup,
including an empty Compose `${VAR}` pass-through. The one exception is `OUTLOOK_MCP_SHOW_TIPS`,
which only decides whether a tip may appear, treats blank as unset and also takes `1`/`0`. Other booleans accept only `true`/`false`
(case-insensitive, surrounding whitespace allowed); list input must be JSON, for example
`["mail_drafts","contacts_write"]`.

An empty category list means **all categories**, so it cannot replace a restricted file list.
Each security setting is checked independently: enabling read-only mode does not excuse widening
another setting. Security permissions that require explicit consent in the file still require it.

Attachment roots are expanded and resolved without creating a directory. An override is kept as
the checked absolute path; `..`, sibling prefixes and symlinks cannot escape the configured root.
Every attachment path check rechecks that root, including when a directory becomes a symlink
after startup.
On Windows, a different drive/share or an unapproved UNC/device location is refused before
resolution can contact it.
Invalid inputs, misspelt security variables and attempts to loosen policy stop startup and name
the variable to fix in the launch environment. Existing `OUTLOOK_MCP_CONFIG_DIR`, toolset and
transport variables retain their meanings. With none of the new variables, file loading is unchanged.
These checks guard the supported setting variables, not the launch environment as a whole:
anyone who controls it can also retarget the settings file with `OUTLOOK_MCP_CONFIG_DIR` or `HOME`.

### Toolset selection (optional) — `OUTLOOK_MCP_TOOLSETS`

The 71 default tool schemas go into the client's context on every turn: about 11,200 tokens by the rough chars/4 estimate `test_tool_surface_budget.py` measures with (a different yardstick from the ~8.6k o200k figure in ROADMAP for the 62-tool surface). A client that only needs part of the surface can set the `OUTLOOK_MCP_TOOLSETS` environment variable to a comma-separated list of tool groups, and only those load. The `account` group (auth / identity) is always available.
Groups: `mail`, `drafts`, `attachments`, `calendar`, `contacts`, `todo`, `folders`, `digest`, `delta`, `admin`, `documents`, `rules`, `mime`, `contact_photos`, and `intents`. Unset loads every group except the opt-in ones — `documents`, `rules`, `mime`, `contact_photos`, and `intents` — so a stock install gets 71 of the 96 tools. Name `rules` here, or set `mailbox_settings_write: true` with no selection made (or `classic`), to get the four rule tools; that setting is itself the request for rule management. A selection here always wins: the flag does not add `rules` to a narrower list. For example, `OUTLOOK_MCP_TOOLSETS="mail,calendar,digest,delta"` loads 31 tools instead of 71, cutting the per-turn schema cost to about half the default.

Naming any group loads only the groups named, plus `account`, and a name that is not a group matches nothing. To add all opt-in groups to the default set, name the default groups and the opt-ins: `OUTLOOK_MCP_TOOLSETS=mail,drafts,attachments,calendar,contacts,todo,folders,digest,delta,admin,documents,rules,mime,contact_photos,intents`.

**In config.json instead.** The same list can live in config.json as `"toolsets": "mail,calendar"`. `OUTLOOK_MCP_TOOLSETS` wins when it is set and not blank; a blank value counts as unset, so the file's list applies. With neither, the default set loads, as before. Earlier releases never read this key, so if your config.json already has one, it takes effect when you upgrade; the server names it on stderr at every start (`Tool groups from config.json toolsets: ...`). `classic` names that default set: `"toolsets": "classic"` loads what an unset selection loads (with `rules` when `mailbox_settings_write` is on), and `classic,documents` adds the document reader to it.

- `outlook-mcp toolsets mail,calendar` writes the key for you and keeps every other key and value, rewriting the file as indented JSON; `outlook-mcp toolsets classic` goes back to the default. Restart your MCP client afterwards: tools are chosen at start.
- `outlook-mcp toolsets` on its own, and `outlook-mcp status`, show which groups load, where that choice came from, and the tool count.
- A name that is not a group loads nothing. The server says so on stderr at start, naming where the name came from, and `outlook-mcp toolsets` refuses to write it.
- Earlier releases ignore the config key (with a warning), and read `classic` in `OUTLOOK_MCP_TOOLSETS` as an unknown name that loads only the account tools. Upgrade before using either.
- These are your settings. An agent that thinks another group would help should tell you, not run the command.

The groups are not the headings of the Tool Reference. `mail` holds the mail read, write and triage tools, `outlook_list_thread`, `outlook_copy_message` and `outlook_batch_triage`, but `outlook_list_folders` is in `folders`; the Focused Inbox tools (`outlook_reclassify_message` and the three override tools) are in `admin`, with categories and mail tips; the three `*_delta` tools are in `delta` and `outlook_changes_since` in `digest`; `outlook_list_calendars` is in `calendar`; the two draft-attachment tools are in `drafts`, `outlook_read_attachment` in `documents`, and the four rule tools in `rules`, MIME export in `mime`, `outlook_set_contact_photo` in `contact_photos`, and the intent tools (`outlook_find`, `outlook_agenda`, `outlook_open_loops`, `outlook_catch_up`, `outlook_brief`, `outlook_compose`, `outlook_capture_task`, `outlook_follow_up`, `outlook_save_contact`, `outlook_tidy`, `outlook_schedule`, `outlook_change_meeting`, `outlook_answer_invites`, `outlook_clear_time`, `outlook_undo`, `outlook_carry_out`, `outlook_carry_out_far_reaching`, `outlook_send`) in `intents`; and `account` is `outlook_auth_status` and `outlook_whoami`.

#### Intent tools (early preview) — opt-in

The intent tools answer a request in one call instead of several. They are an **early preview**: off unless you turn them on, and their answers' shape may still change. So far there are eighteen: five that only read, `outlook_find`, `outlook_agenda`, `outlook_open_loops`, `outlook_catch_up` and `outlook_brief`; four that write only in your own mailbox and reach no one, `outlook_compose`, `outlook_capture_task`, `outlook_follow_up` and `outlook_save_contact`; six plan tools, `outlook_tidy`, `outlook_schedule`, `outlook_change_meeting`, `outlook_answer_invites`, `outlook_clear_time` and `outlook_undo`, with their act tools, `outlook_carry_out` for one-time changes to your own mailbox and `outlook_carry_out_far_reaching` for a plan that keeps acting (an inbox rule, a Focused Inbox setting) or reaches other people (an invitation, a change to a meeting, answers to invitations); and `outlook_send`, which sends a draft `outlook_compose` made, once you approve its summary.

- **Turn them on** with `outlook-mcp toolsets classic,intents` (the default set plus the intent tools), or `OUTLOOK_MCP_TOOLSETS=classic,intents`, then restart your MCP client. `intents` on its own loads the intent tools, the seven classic tools their suggestions lead to (`outlook_read_message`, `outlook_read_messages`, `outlook_list_thread`, `outlook_download_attachment`, `outlook_update_task`, `outlook_complete_task`, `outlook_list_drafts`) and the two account tools: 27 in all. `outlook-mcp toolsets classic` turns them off again.
- **The tip.** While `intents` is not loaded, the first result of a classic tool that an intent tool answers (a mail or contact search, the inbox, an event list, a delta feed, `outlook_changes_since`, a new draft, a flag, a task or a contact) carries one `server_tip` line, once per server run: it names the intent tool and says to run `outlook-mcp toolsets classic,intents`. It is addressed to you; the agent is told to leave the setting to you. `"show_tips": false` in config.json, or `OUTLOOK_MCP_SHOW_TIPS=false` (or `0`), turns it off. With `intents` loaded it never appears.
- **The four that write.** `outlook_compose`, `outlook_capture_task`, `outlook_follow_up` and `outlook_save_contact` each write once, in your own mailbox, and reach no one: a draft (compose never sends it; `outlook_send` can, once you approve), tasks in one of your own To Do lists, a follow-up flag, a contact. They are not marked destructive, so a client may run them without asking; each needs its own permission category (`mail_drafts`, `todo_write`, `mail_triage`, `contacts_write`), and `read_only` refuses them all before anything is sent. A name is used only when it is clear (a single person you have written to); otherwise they return `candidates` and write nothing. Each answer carries a `receipt` of what it wrote, sealed by the running server, for `outlook_undo`; it works only until the server restarts.
- **Change a meeting.** `outlook_change_meeting` plans one change to one event: yours to move, rename, cancel, skip once or end; someone else's to accept, decline, answer tentative, or propose a new time for. Its first line says how many people Outlook emails, everyone on the event counted, also when only its people change: never too few. The event is read again before the change, and one that was moved, renamed or given other attendees since is left alone. Each change or answer goes once and is never sent again when its outcome is unknown. Answering an invitation from someone you have never written to would tell them your address reads its mail, so that is only planned with `tell_organizer: false`. Only a change that emailed nobody can be undone. Accepting one occurrence of a series nobody has answered, or answering it tentative, makes Outlook mark the rest of the series tentative. The summary says so before you approve ("may mark" when the series couldn't be read), and says it of a proposed time too, where it hasn't been measured. Declining one occurrence changes no other.
- **Answer many invitations.** `outlook_answer_invites` plans one answer to up to 20 at once: those you name, or the unanswered ones from one address or from everyone you have written to. The summary counts them, names their organizers and says what it left out. Strangers' invitations are always left out, whether or not the organizer would be told. Each one is its own write: read again first, sent once, and never sent again when its outcome is unknown. One that was moved or handed to another organizer meanwhile is left alone, and one that fails stops none of the others: it is reported as `failed`, so check the results. Accepting one day of a series nobody has answered, or marking it tentative, makes Outlook mark the rest tentative, and the summary says so; each day named in the plan still gets its own answer. No answer can be undone.
- **Free a window of time.** `outlook_clear_time` plans what happens to everything in a window: decline or answer tentative, cancel, or move to another window. Each kind of effect is one line of the summary, with how many people it emails. Nothing moves to a slot that is taken, outside your working hours or on a day you don't work, and a slot taken before the plan is carried out leaves that event where it was. Events nobody else is on are done first, then those that email people, each its own write, as with invitations. An event of your own that moved can be moved back; a meeting that emailed people, and anything deleted, can't.
- **Schedule and undo.** `outlook_schedule` plans one event, a new one or, with `key` (your own booking reference, never an event id), a change to the event booked with it, and lists the events it would overlap. On your own calendar with nobody invited, it reaches no one. With `people`, the plan names every new invitee by address and Outlook emails the invitations once you approve; changing an event that has attendees emails them all, and the plan says how many; an event on a calendar someone else owns is seen by its owner. Those three open with "Can't be undone: …", need `mail_send`, and only `outlook_carry_out_far_reaching` carries them out. The event is read again before it is changed, and one edited since, or with other attendees, is left alone. All-day, repeating and online events are not built yet. `outlook_undo` plans reversing a `receipt` from this server run, from the four that write, `outlook_carry_out` or `outlook_carry_out_far_reaching`, and works only until the server restarts. It reads every item first and leaves out, each with what to do by hand, anything changed since the receipt, an event that would email someone, unread mail that may ask for a read receipt, mail whose folder is gone or now in a bin, and anything it can't reverse; the folder mail goes back to is read again before anything moves. Deleting something a tool made can't itself be undone, and its line says so. Both change nothing until you approve; `outlook_carry_out` does the rest, or `outlook_carry_out_far_reaching` for an event that reaches people and an undo that deletes a rule.
- **Sending.** `outlook_compose` returns `ready_to_send`: the summary `outlook_send` accepts, and a handle that stands for the draft for 15 minutes. `outlook_send` reads the draft again, refuses any difference from that summary, and sends it once. It never sends again by itself; after an error that says the message may have gone, check Sent Items before trying again. A send can't be undone. It needs `mail_send` and is marked destructive.
- **Standing changes.** `outlook_tidy` with `from_now_on="rule"` adds an inbox rule that keeps archiving, moving or categorizing new mail from the senders named (addresses or domains, not both); `from_now_on="other"` sends one sender's mail to Focused Inbox's Other. Either plan starts "From now on, without asking: …", and only `outlook_carry_out_far_reaching` carries it out: the messages first, then the rule or setting, only when no message was left undone. The rule is asked to go after every existing rule, never stops the rules after it, and never forwards. A rule needs `mail_rules` and `mailbox_settings_write`; one that marks mail read or deletes it is still shown for review only. `outlook_undo` deletes a rule tidy made while it is still on and as tidy made it; a Focused Inbox setting is put back by hand.
- **Measured before release.** In the project's eval, with writes kept dry, the 1.36 intent tools' answers held level with 1.35.1's, and after that release's fixes no request did harm or wrote anything it didn't ask for. For 1.38's calendar requests, run twice, the intent tools did what was asked in 28 of 32 runs and 1.34.0's classic tools in 22 (26 and 22 of 30 without the one request that couldn't be scored for the classic tools).
- **What the agent is told.** With `intents` loaded, the server's instructions and prompts name only tools that are loaded. A working rule about a tool that isn't loaded is left out, and rules for the intent tools are added: other people's words under `others_wrote`, the typed time forms, what `candidates` and `incomplete` mean, that an intent answer is not to be re-checked with classic tools, keeping only the latest `catch_up` cursor, and that a plan changes nothing until the person approves its `says`, which go back unchanged as `summary`, and a refusal is told to them before anything is planned again; and that an act result's `receipt` is kept for `outlook_undo`. The delta tools' polling rule is left out, since `outlook_catch_up` does that job. The `morning_brief` and `catch_up` prompts use the intent tools; `triage_folder` is offered only when its tools are loaded. Without `intents`, the instructions and prompts are exactly what they were.
- **The `coverage` line.** Every intent answer carries one, right after `outcome`: what it read (folders, calendars, task lists, the window and counts), whether that is complete, and the one call for anything it left out, such as a section cut at its cap or a message's full text. It says complete only when every read behind the answer is known to have reached its end and the answer lists everything it read. Anything else, such as a read that came back full, a section cut at its cap, mail counted but not listed, a check that failed or did not run, or a skipped gap, is said plainly with the next step (call again, narrow the call, or the tool that reaches the rest, or that none does). It claims only the reads that finished, and names only loaded tools. It is written by the server, never from mailbox text: fixed words, counts, times, tool names and, in a person brief's next step, the person's resolved address, a value the answer already carries outside `others_wrote`. Task items also name their To Do list, and a person `find` matched to a saved contact carries the contact's phones, both under `others_wrote`.
- **What `find` does.** Given a name, search words, an exact id, an address or a Message-ID, it returns matching people, messages, threads, files, events, tasks, drafts, rules or folders, ranked, with the reasons each matched. It only reads. A person can be found through mail you received, and a name there counts toward the match, but how much and how recently you write to them, and whether you saved them, come only from your sent mail and contacts. A match counts as `single` only when the request was an exact id or address, or when it is someone you have sent mail to, under a name from your own mail or contacts, whose latest message to you, if any, was checked and did not fail; otherwise you get `candidates`. Mail that claims your own address but isn't in Sent Items is checked like anyone else's. Lookalike names and addresses, a sender whose domain failed Microsoft's check, and an invitation from someone you have never written to come back as warnings, and they keep a match from being `single`. A search that ran out of time or requests, or reached a list's cap, says `incomplete` and what it left out, rather than that nothing matched. With no `words`, it lists what is there instead: for `kind="message"`, mail newest first, in one folder or all mail, narrowed by `sender`, `after`, `before` and `has_file`, up to 25 at a time (a search shows at most 10); for `kind="rule"`, every Inbox rule. A listing is an answer, not candidates to choose from, and when more remain its `coverage` line names the `before` that lists the next page. `tab` picks the Inbox's Focused or Other mail, in a listing or a search. Asking for mail in the Drafts folder is refused, pointing to `outlook_list_drafts`. Text other people wrote is kept under `others_wrote` in the answer.
- **What `agenda` does.** For a window of up to 31 days (`today` unless you say otherwise), one entry per day with its meetings, the free blocks between `day_start` and `day_end` (09:00 and 18:00 unless you say otherwise) and the minutes busy; then meetings that overlap, invitations you haven't answered, and To Do tasks due in the window, plus overdue ones when the window includes today. A meeting counts as busy unless it is cancelled, declined, or shown as free; an all-day event blocks its day only when it shows you as busy or away. Today's free time starts now. Free blocks come from your own calendars only: they say nothing about anyone else's time. It reads up to five calendars, the default first, says when there are more, and only reads. Each calendar is read in start order; if one has more events than are read, nothing after the last event read is called free, and the answer says `incomplete`. A long window keeps every day: when the answer would be too long, the last days drop their event lists first (`events_total` still counts them) and keep their free time. It reads no sent mail, so it can't say whether you know an invitation's organizer. An answer that ran out of time or requests, or lost a section to an error, says `incomplete` and which sections, rather than showing an empty day.
- **What `open_loops` does.** Over a look-back window (14 days unless you say otherwise, at most 90), it lists conversations whose latest message is someone else's, sent to you, and conversations whose latest message is your own letter to someone else; and flagged letters from before the window that nobody answered. A flagged letter counts as answered only by a reply from someone it went to, outside Junk and Deleted Items, whose sender Microsoft verified, and that isn't an automatic reply, a bounce or bulk mail; anything less leaves it open. Mail in Sent Items is yours; a message elsewhere that only claims your address can't end or start a wait. The waits shown first get a sender check, whoever they claim to be from, and a reply is suggested only where that check ran and didn't fail. Mailing-list and automatic mail, what Focused Inbox puts in Other, meeting messages (told by their type, never their subject) and letters only to yourself are left out. `older_than` keeps only longer waits; `person` (a name or address) and `words` narrow to the conversations they are in, and several people matching a name come back as `candidates` with nothing read. When a folder holds more mail in the window than is read, only conversations newer than what was read are judged, and the answer says `incomplete`. The window's lists cover Sent Items, the Inbox and the Archive, not rule-filed folders or Junk; the flag checks, the word search and the reads of searched conversations cover all folders. These are candidates for you or your agent to judge, not verdicts.
- **What `catch_up` does.** The first call reads a look-back window (`24h` unless you say otherwise; `+24h` would be the next day, so it is refused). Each answer carries a `cursor`: pass it back on the next call, replacing the one you had, and only what arrived since comes back. New mail in the Inbox that isn't from you goes into the first section it fits: a checked reply on a conversation you flagged (shown on the flag; it counts only when it is from someone the flagged mail waits on, outside Junk and Deleted Items, with a verified sender, and not an automatic reply or a bounce), a reply where you'd written before, mail to you on the To line that you haven't answered (not mailing-list or automatic mail, not what Focused Inbox puts in Other), or other mail, counted with its top senders. Mail that was only read, flagged, categorized or moved into the Inbox isn't new; a meeting message is told by its type, never its subject, so a letter whose subject starts "Cancelled:" is shown like any other. Alongside: flags due by the end of today (or the window's end, up to a week), invitations you haven't answered, today's remaining meetings, To Do tasks due, and, with a cursor, what changed on your calendar. A cursor Graph no longer accepts starts again from your last call, and says so; one older than 31 days says what it skipped. It covers the Inbox and your primary calendar only, and says so in every answer. The cursor holds Graph links and times, never anyone's words or addresses; a cursor whose mail link isn't the Inbox's, or whose times lie in the future, is refused. If more arrived than one call reads, or a scan could not reach back far enough, the answer says `incomplete`.
- **What `brief` does.** Pass exactly one of `person`, `meeting` or `topic`. A person is resolved as `find` resolves one; several matches come back as `candidates` and nothing else is read. Their brief has who they are (a saved contact's company, job title and phones under `others_wrote`), mail both ways within `window` (letters to them count only when they list the exact address; mail in Junk or Deleted Items isn't theirs to brief on, and a message the brief suggests opening or answering gets a sender check first), conversations waiting on you or on them, meetings with them in the next 30 days, files they sent, and To Do tasks linked to that mail or naming them. A meeting is an event id, or words matched against your events from 30 days back to 30 ahead; its brief has the event, each person invited with their answer and whether you've written to them, mail about it with at least one of them, and its files. A topic gives matching mail, events, files and tasks. Only what reached your mailbox is there: notes or decisions show up only if someone emailed them.
- **Ids.** With `intents` loaded, the server asks Microsoft Graph for immutable ids on every request: ids meant to stay the same when a message moves between folders. Whether Graph grants that on a personal account is read from each reply, and it is checked against a live test mailbox before release. A search on a personal account answers with regular ids whatever was asked, so `outlook_find`, `outlook_brief`, `outlook_search_mail` and `outlook_search_contacts` convert their search results' ids before handing them out (one extra request per search; `outlook_open_loops` hands out no id from its search). Without `intents`, none of this happens: searches send exactly what they did. Ids saved from a session without `intents` may not match ones from a session with it. Delta cursors (the `*_delta` tools and `outlook_changes_since`) are documented to work with either kind of id, but the ids they return can change kind once.

### Two accounts, two instances (optional) — `OUTLOOK_MCP_CONFIG_DIR`

One server process serves one mailbox. To work against two accounts, register **two client entries** and give each its own settings directory with `OUTLOOK_MCP_CONFIG_DIR` — pair it with `OUTLOOK_MCP_TOOLSETS` so each instance also only loads the tool groups it needs:

```json
{
  "mcpServers": {
    "outlook-net": {
      "command": "outlook-mcp",
      "env": {
        "OUTLOOK_MCP_TOOLSETS": "mail,calendar,contacts",
        "OUTLOOK_MCP_CONFIG_DIR": "~/.outlook-mcp-net"
      }
    },
    "outlook-neko": {
      "command": "outlook-mcp",
      "env": {
        "OUTLOOK_MCP_TOOLSETS": "todo",
        "OUTLOOK_MCP_CONFIG_DIR": "~/.outlook-mcp-neko"
      }
    }
  }
}
```

Then run `outlook-mcp auth` once per instance, with the same env set, to write each auth record in its own directory. Each instance reads its own `config.json` (own `client_id`, `timezone`, permissions) from its own directory.

**Only move the config directory — never `HOME`.** The token cache is not in it: it stays in the OS keyring, and on macOS every outlook-mcp instance shares one Keychain item (service `Microsoft.Developer.IdentityService`, account `outlook-mcp.nocae`), coordinated through a signal file of the same name, `~/.IdentityService/outlook-mcp.nocae` (azure-identity appends `.nocae` to the name of every non-CAE cache). Both processes must keep consulting that same signal file so their cache writes lock and merge into the one shared entry — which is exactly what moving the config directory preserves and redirecting `HOME` (or the cache location) would break: two signal files that each believe they own the Keychain item overwrite each other's token. `OUTLOOK_MCP_CONFIG_DIR` deliberately moves only where config.json, the auth record, and attachments live; unset or empty keeps the default `~/.outlook-mcp`.

Since 1.29, to require a particular sign-in for an instance, add
`"expected_username": "owner@example.com"` to that instance's `config.json`. Older versions ignore
this key with a warning and do not enforce the guard. This optional guard compares Microsoft's
saved sign-in username case-insensitively; it does not resolve email aliases. A cached mismatch is
refused before a credential is built or refreshed, and `outlook-mcp status` shows the refusal and
remedy without either username: sign in as the expected user, or correct `expected_username` if it
is wrong. A new sign-in is checked after Microsoft's interactive sign-in completes but before its
record is saved or credential used. A refused sign-in leaves the previous auth record unchanged,
but azure-identity may already have added that account's refresh token to the local shared OS token
cache. On macOS this is the same Keychain item, with the previous account's tokens still present.
Nothing in outlook-mcp, including `logout`, removes these cached tokens.
Unset/null preserves today's behavior. Blank values and misspellings such as `expected_usename`
stop startup instead of silently disabling the guard.

### Remote / HTTP transport (optional) — `OUTLOOK_MCP_TRANSPORT`

stdio is the default, and every client entry above uses it. For a server that runs on another machine or in a container, or a client that cannot spawn a local process, `OUTLOOK_MCP_TRANSPORT=streamable-http` serves MCP's streamable-HTTP transport at `/mcp` instead:

```bash
export OUTLOOK_MCP_TRANSPORT=streamable-http
export OUTLOOK_MCP_HTTP_HOST=127.0.0.1   # default 127.0.0.1
export OUTLOOK_MCP_HTTP_PORT=8000      # default 8000
export OUTLOOK_MCP_HTTP_TOKEN=...      # python -c "import secrets; print(secrets.token_urlsafe(32))"
outlook-mcp serve
```

The client then connects to `https://<your proxy>/mcp` and sends `Authorization: Bearer <token>`.

`OUTLOOK_MCP_TRANSPORT` takes `stdio` (the default, also when unset or empty) or `streamable-http`. Any other value, a port outside 1–65535, a malformed `OUTLOOK_MCP_HTTP_ALLOWED_HOSTS`, or a missing or malformed token stops the server at startup with the reason, before anything binds.

For a container, explicitly set `OUTLOOK_MCP_HTTP_HOST=0.0.0.0` and `OUTLOOK_MCP_HTTP_ALLOWED_HOSTS=mcp.example.com` for the public hostname your proxy forwards. Every public bind prints a plain-HTTP warning before it starts. A wildcard bind (`0.0.0.0` or `::`) without allowed hosts also warns that normal client Host headers will receive 421: the literal wildcard address is not the hostname or address clients use. The token protects against other OS users and browser pages; code running as your OS user can read the client configuration or launch the server itself. Forwarded headers are not trusted.

A secret file can replace the environment token: set `OUTLOOK_MCP_HTTP_TOKEN_FILE` to a regular file of at most 4096 bytes containing only the token (an ending newline is fine), and unset `OUTLOOK_MCP_HTTP_TOKEN`. Both set is refused. On POSIX the file must belong to the server user with no group or other permissions (`chmod 600`); symlinks are refused. On Windows, restrict the file ACL to the server account yourself; the server does not validate Windows ACLs. File contents and paths are never included in token-file errors.

**Container secret mounts need the same file protections.**

- **Kubernetes:** projected Secret keys are symlinks, so their usual volume paths are refused. A file mounted with `subPath` avoids that symlink, but must still belong to the server UID and have mode `0400` or `0600`; `subPath` alone does not fix ownership. For a non-root server, an init container can copy the projected key into a writable `emptyDir` as the server UID with mode `0400`, then the application mounts that prepared directory read-only. Recreate the Pod after rotation to refresh the copy or `subPath` mount; [subPath mounts do not receive Secret updates](https://kubernetes.io/docs/concepts/configuration/secret/#using-secrets-as-files-from-a-pod).
- **Docker:** [Swarm secrets](https://docs.docker.com/engine/swarm/secrets/) default to root-owned, world-readable files, which are refused. Set the secret's `uid` to the server UID, `gid` to its group and `mode` to `0400`. For [Compose secrets backed by a local file](https://docs.docker.com/reference/compose-file/services/#secrets), `uid`, `gid` and `mode` are ignored: prepare a regular host file with the matching container UID and mode `0400`, and mount it read-only. Set `OUTLOOK_MCP_HTTP_TOKEN_FILE` to the resulting in-container file path. Restart the server after replacing a token; it reads the file only at startup.

**This changes who can reach the mailbox.** Over stdio, only the process that started the server can. Over HTTP, one request to the port is enough for anything that holds a token, so the token is the whole of the access control:

- **A token is required on every bind, loopback included.** The server refuses to start without a token from `OUTLOOK_MCP_HTTP_TOKEN` or `OUTLOOK_MCP_HTTP_TOKEN_FILE`. On loopback, a port with no token would let other OS users or browser pages read the mailbox with one HTTP request. Every request must carry `Authorization: Bearer <token>` or gets `401`. The token is one value of at least 32 characters from `A–Z a–z 0–9 -._~+/`, at least 8 of them different (trailing `=` padding is allowed). This rejects obvious low-variety values, not every predictable token; use the generator above. To change it, restart the server with the new one.
- **Plain HTTP sends the token in the clear.** The server does not terminate TLS. On any bind other machines can reach, the token and everything the tools return cross the network readable by anything on the path, unless a reverse proxy in front of the server terminates TLS. Put it behind one, and let the proxy authenticate callers too if more than one client will reach it.
- **Host and Origin checks apply to every bind.** Loopback binds accept loopback hosts and origins. `OUTLOOK_MCP_HTTP_ALLOWED_HOSTS` optionally adds comma-separated hostnames or IPs, with an optional port (for example `mcp.example.com` or `mcp.example.com:8443`). On a public bind it selects the permitted hosts; unset permits only the literal bind address. Bare names and `:*` entries permit any port, including a bare Host on the default HTTP/HTTPS port. Invalid Host is refused with 421; a supplied Origin must match an allowed host over HTTP or HTTPS, or gets 403. Clients without Origin work. A same-host proxy can send `Host: 127.0.0.1:<port>`.
- **File paths are on the server.** Attach and send-with-attachments paths resolve inside the server’s `attachments_dir`; a remote client cannot hand over its own local path. A downloaded file and `saved_to` stay on the server, and a path refusal may name the server’s absolute attachments directory. Inline `attachments` and `as_content=True` carry the bytes in the call instead (see [Attachments](#attachments)).
- **It is stateless.** The server issues no `Mcp-Session-Id` and answers each request with JSON rather than an event stream. No tool sends anything to the client mid-call, so nothing is lost.
- **One process still serves one account.** Pair it with `OUTLOOK_MCP_CONFIG_DIR`, as for stdio (one process, one port and one settings directory per mailbox), and run `outlook-mcp auth` where the server runs, with the same environment. A container usually has no keyring; see [Token cache stored unencrypted (Linux)](#token-cache-stored-unencrypted-linux).
- No token, request URL or request line is logged.

### Sign-in and consent

The consent screen lists the full read-write set (`Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`, `Contacts.ReadWrite`, `Tasks.ReadWrite`, `MailboxSettings.Read`, `User.Read`) — with `mailbox_settings_write: true` the settings scope becomes `MailboxSettings.ReadWrite` — even when the config starts with `read_only: true`, because `read_only` gates the tools, not the token (see [What `read_only` does and does not do](#what-read_only-does-and-does-not-do)), and the scopes a first consent leaves out can never be granted later without logging in again. (The one exception is `read_only_consent: true`, which asks for the read permissions only; it exists for a separate read-only app, described under the same heading.) Every request afterwards — silent refresh and each Graph call — uses the `.default` scope, which on an already-consented account means exactly "the set you granted". That ordering is deliberate: on personal accounts a first consent asking only for `.default` can land a session with no delegated permissions, which then can't be redeemed (`AADSTS70000`) without logging in again ([#82](https://github.com/mpalermiti/outlook-mcp/issues/82)).

### What `read_only` does and does not do

`read_only: true` stops outlook-mcp's write tools from running. Ask it to send mail and it
refuses.

**It does not make your Microsoft credential read-only.** The first sign-in consents the full read-write set, even with `read_only: true` in the config — the scopes a first consent leaves out can never be added without logging in again (every refresh afterwards uses `.default` -- "everything this account has already consented" -- so a session granted only read scopes would fail every write with 403 no matter what the config says). The stored token can send mail whether `read_only` is on or off, and a session consented before you turned `read_only` on keeps its write scopes.

Two consequences worth understanding:

- `read_only` is a line in a text file. Anything able to edit `~/.outlook-mcp/config.json`
  turns it off and has write access immediately -- no re-authentication, no new consent
  prompt.
- The enforcement lives in this server's Python code. Any other process holding the cached
  token is unaffected by it.

So treat `read_only` as a guardrail against an agent doing something rash, **not as a
security boundary**. If you want a credential that genuinely cannot write, have Microsoft
enforce it rather than us:

1. Register a **second** Azure app and give it the read permissions only: `Mail.Read`,
   `Calendars.Read`, `Contacts.Read`, `Tasks.Read`, `MailboxSettings.Read`, `User.Read`. It has
   to be an app this account has never granted write access to. Microsoft remembers consent
   per app, and a refresh returns everything that app was ever granted.
2. Point `client_id` at it and set both keys:

   ```json
   { "client_id": "<the read-only app>", "read_only": true, "read_only_consent": true }
   ```

3. Run `outlook-mcp auth`. With `read_only_consent` the consent screen lists the read
   permissions only. Without it, sign-in would ask this app for the read-write set too.

`read_only_consent` is refused without `read_only: true`: a sign-in that asked only for read
access cannot write, so a server expecting writes would fail on every one. And a sign-in
belongs to the app it was made with. After `client_id` changes, the server will not use the
old one — `outlook-mcp status` and `outlook_auth_status` say so until you run
`outlook-mcp auth` again.

### Granular Write Permissions (optional)

By default, `read_only: false` allows **all** write tools. For finer control, set `allow_categories` to restrict write access to specific categories. Read tools (list, search, get) are always allowed — `allow_categories` only narrows the write surface.

**Available categories:**

| Category | Tools | Risk |
|---|---|---|
| `mail_drafts` | create/update/delete draft, attach to/remove from a draft; `outlook_compose` | Low — stages mail that you send yourself, so check the recipients before sending; draft results list every recipient (to, cc, bcc, reply-to) |
| `mail_triage` | move, delete (soft), flag (and `outlook_follow_up`), categorize, mark read, copy, batch, reclassify and set/delete Focused Inbox overrides | Moderate — reversible except hard delete. Putting mail in Outbox needs `mail_send` as well, since that may send it. Marking unread mail read, or deleting it, may send a read receipt if the sender asked for one and Outlook is set to always send them; these tools don't check |
| `mail_folders` | create/rename/delete folder | Moderate |
| `mail_rules` | create/update/delete inbox rule; a rule `outlook_tidy` plans (carried out by `outlook_carry_out_far_reaching`) and undoing one | **Dangerous** — rules run server-side, so one keeps moving, forwarding or deleting mail with every client closed. A rule that forwards or redirects mail needs `mail_send` as well, and so does making a rule that puts mail in Outbox or pointing one there |
| `mail_send` | send, reply, forward, send_draft, send_with_attachments; `outlook_send`; an `outlook_schedule` plan that invites people, changes a meeting or writes to someone else's calendar; an `outlook_change_meeting`, `outlook_answer_invites` or `outlook_clear_time` plan that emails someone; the parts of the calendar tools that email someone (next row) | **Dangerous** — sends email on your behalf |
| `calendar_write` | create/update/delete event, RSVP, attach/remove event files | Moderate — your own calendar, but `outlook_attach_to_event` reads local files from `attachments_dir` and pushes their bytes to Graph. What Outlook emails to other people needs `mail_send` as well, whether or not the agent wrote it: inviting attendees; changing the subject, body, location, time, recurrence, attendees or online meeting of an event that already has them; attaching a file to such an event (they get it with its next update); deleting a meeting you organize, which cancels it; and an RSVP, unless `send_response=False` keeps it from the organizer. So does deleting a meeting someone else organizes, because Microsoft doesn't say whether that tells them, and writing into a calendar someone else owns (events there are shown to its owner) |
| `contacts_write` | create/update/delete contact, set contact photo; `outlook_save_contact` | Moderate — your own contacts, but with the opt-in `contact_photos` group loaded, `outlook_set_contact_photo` reads a local image from `attachments_dir` and pushes its bytes to Graph |
| `todo_write` | create/update/complete/delete task, checklist items; upload/delete task attachments; `outlook_capture_task` (your own lists only) | Moderate — your own task list (writing into a list someone else owns also needs `mail_send`, like an invitation; `outlook_list_task_lists` shows `is_owner` and `is_shared`), but `outlook_upload_task_attachment` reads local files from `attachments_dir` and pushes their bytes to Graph, and task/checklist/attachment deletes are irreversible. Listing and downloading attachments are plain reads, gated like every other read (not at all) and fenced to `attachments_dir` |

The intent plan tools (`outlook_tidy`, `outlook_schedule`, `outlook_change_meeting`, `outlook_answer_invites`, `outlook_clear_time`, `outlook_undo`) only read, so planning needs no category. A plan whose category is withheld, or any plan under `read_only`, comes back for review only. `outlook_carry_out` needs the category of what the plan changes: `mail_triage` for a tidy, `calendar_write` for an event, and for an undo, the category of each thing it puts back. `outlook_carry_out_far_reaching` needs `mail_send` as well for an event that invites people, changes or answers a meeting, or is on someone else's calendar. Without `mail_send`, `outlook_change_meeting`, `outlook_answer_invites` and `outlook_clear_time` still plan answers to invitations, without telling the organizers, and the summary says so.

**Example policies:**

**Draft-only assistant** (agent can compose drafts, you review and send):

```json
{ "read_only": false, "allow_categories": ["mail_drafts", "mail_triage", "todo_write"] }
```

(Note that `todo_write` includes the *write-side* task-attachment tools — file reads
from `attachments_dir`, uploads to Graph, and irreversible deletes. Listing and
downloading task attachments are reads and are not write-gated, like the mail
attachment reads — see the table above.)

**Calendar-only** (agent can manage your own calendar):

```json
{ "read_only": false, "allow_categories": ["calendar_write"] }
```

(It cannot invite anyone, move, reword or cancel a meeting other people are in, or tell an organizer your answer:
Outlook emails people for each of these. Nor can it add or change an event in a calendar someone else owns, though it
can delete one there that nobody is invited to. It can still answer an invitation with `send_response=False`. Add `mail_send` if the agent should do these things, not just block out your own
time; that also lets it send mail.)

**Full write access** (agent can do everything):

```json
{ "read_only": false }
```

**Read-only** (safest default, no writes):

```json
{ "read_only": true }
```

When `allow_categories` is set, any tool in a non-allowed category returns a permission-denied error (`PermissionDeniedError`) naming the blocked category. When `allow_categories` is empty (or unset) and `read_only` is false, all write tools are permitted. `read_only: true` always takes precedence — if set, all writes are blocked regardless of `allow_categories`. Unknown category names are rejected at config load time with a validation error; only the eight names above are accepted.

---

## Privacy and Security

- **Zero telemetry.** No analytics, no tracking, no usage data collected.
- **Zero local caching.** Every call goes directly to Microsoft Graph. No local email/calendar storage. Three carve-outs:
  - The To Do default-list id is resolved once per process and kept for the session — an id, not content; see `outlook_list_tasks`.
  - With the opt-in intent tools, the plans they propose wait in the server's memory for you to approve them: at most 64, each usable for 15 minutes, holding what the plan needs (ids, addresses, times, the text the agent wrote, and the subjects and folder or category names shown for approval). They are never written to disk or logged, are never used to answer a read, and are gone when the server stops.
  - `outlook_compose`'s send handles: each maps a random 22-character handle to a draft's id and your signed-in address, in memory only, at most 64, for 15 minutes each, so `outlook_send` never needs the draft's long id in the approval prompt.
- **Intent tools that act** (opt-in). The four that write once stay in your own mailbox and reach no one. A plan changes nothing until `outlook_carry_out`, or `outlook_carry_out_far_reaching` for one that keeps acting or reaches other people, is passed its summary lines exactly as the server wrote them; any other text is refused. `outlook_send` sends only a draft `outlook_compose` made, under a summary naming every recipient, and refuses a draft changed since. In Claude Code, answer each plan's or send's approval with "Yes", not "Yes, and don't ask again": that choice ends the per-plan or per-send approval for the project ([SECURITY.md](SECURITY.md) says how to take it back, or keep the prompt with an `ask` rule). A plan that invites people names each one by address, or is refused. One that would add a rule that marks mail read or deletes it is still shown for review only. Plans and undo receipts are sealed with a key that lives only in the running process, so an undo works until the server restarts.
- **Zero third-party calls.** The server only talks to `graph.microsoft.com` and `login.microsoftonline.com`, plus, for an attachment over 3 MB, the upload address Graph gives it.
- **Token storage.** OAuth tokens are persisted via `azure-identity`'s `TokenCachePersistenceOptions`. On macOS the OS Keychain is used; on Windows, DPAPI; on Linux with PyGObject/libsecret available, gnome-keyring. On Linux *without* libsecret (e.g. the isolated venv created by `uv tool install`), the server refuses to persist tokens unless `allow_unencrypted_token_cache` is `true`; with it, they fall back to a `0600` plaintext file at `~/.IdentityService/` and the MCP logs a one-time warning at startup. For encrypted storage on Linux, install `python3-gi gnome-keyring libsecret-1-0` and re-create the venv with `--system-site-packages`.
- **No logging of sensitive data.** Message bodies, recipient addresses, and tokens are never logged.
- **Config permissions.** On macOS and Linux the config directory is created `0700` and the config file `0600`, and a loose mode on the file is repaired on load. On Windows those POSIX modes cannot be enforced — `os.chmod` there sets only the read-only attribute — so access is governed by the path's Windows ACL, including whatever it inherits from the directory it was created under, which this server neither applies nor verifies. Symlinked configs are rejected on every platform.
- **Input validation.** All user inputs (email addresses, Graph IDs, OData filters, KQL queries, datetimes) are validated and sanitized before reaching the Graph API.
- **HTTP transport (opt-in).** It changes who can reach the mailbox: a bearer token is required on every bind and checked on every request, and the server speaks plain HTTP, so TLS belongs to a proxy in front. The whole security story is in [Remote / HTTP transport](#remote--http-transport-optional--outlook_mcp_transport).

---

## Troubleshooting

### "Not authenticated" after upgrading (macOS)

**What happened.** outlook-mcp keeps your Microsoft sign-in in the Mac Keychain, through azure-identity, Microsoft's sign-in library. Version 1.27 of that library, released on Oct 26, 2026, saves sign-ins under a different Keychain entry. outlook-mcp 1.31.4 and earlier accepted any newer version of the library, so an install or upgrade from Oct 26 on picked up 1.27. It then looked in the new entry, found nothing, and reported "Not authenticated", although your sign-in was still in the Keychain.

**The fix.** 1.32.0 to 1.39.2 keep the library below 1.27, so they read the original entry. Later releases use 1.27 or newer and, the first time they start, copy your sign-in from the original entry to the new one. Only your own account's sign-in for your own app registration is copied, and the original entry is left as it was. Only Macs were affected.

**What to do.**

```bash
uv tool upgrade outlook-graph-mcp    # or: pipx upgrade outlook-graph-mcp
outlook-mcp status
```

If it says `authenticated`, you're done. If it says `not authenticated`, run `outlook-mcp auth` once. On 1.32.0 to 1.39.2 that happens when you signed in again after Oct 26, often to get past this problem: that sign-in went to the new entry, which those releases don't read. On a later release it happens when the sign-in could not be copied, for example because you answered "Deny" when macOS asked whether Python may read the Keychain entry; a copy that failed is tried again at the next start. It also happens when the sign-in that was copied has expired.

At that first start, if both entries hold a sign-in for the same account, the one saved last is used. Once the copy has been made, the original entry is not read again for that sign-in.

### `me-token-to-replace is invalid` on every call

You're on 1.22.0 installed after 2026-09-18. A fresh install of that version resolves `microsoft-kiota-*` 1.13 or later, which `msgraph-core` 1.5.1 doesn't handle, so every `/me` request reaches Graph as `/users/me-token-to-replace`. Fixed in 1.22.1, which caps kiota below 1.13 ([#80](https://github.com/mpalermiti/outlook-mcp/issues/80)). In 1.26.0 that cap is replaced by a `msgraph-core>=1.5.2` floor, which carries the fix and works with kiota 1.13+:

```bash
uv tool upgrade outlook-graph-mcp
# or: pipx upgrade outlook-graph-mcp
# or: pip install --upgrade outlook-graph-mcp
```

Your config and sign-in are untouched; no re-auth needed.

### `SSL: CERTIFICATE_VERIFY_FAILED` on Linux

If auth fails with `[SSL: CERTIFICATE_VERIFY_FAILED] certificate verify failed: unable to get local issuer certificate`, your Python environment can't find the system CA bundle. This is common on minimal/container Linux images and with the isolated venv from `uv tool install`.

Point Python at your system CA bundle. Set **both** variables — auth (via `azure-identity` → `requests`) reads `REQUESTS_CA_BUNDLE`, while the delta/`$batch` paths (via `httpx`) read `SSL_CERT_FILE`:

```bash
export SSL_CERT_FILE=/etc/ssl/certs/ca-certificates.crt      # httpx + Python ssl
export REQUESTS_CA_BUNDLE=/etc/ssl/certs/ca-certificates.crt  # azure-identity auth
```

The path varies by distro: Debian/Ubuntu use `/etc/ssl/certs/ca-certificates.crt`; RHEL/Fedora use `/etc/pki/tls/certs/ca-bundle.crt`. If the file is missing, install your distro's CA package (`ca-certificates`). Set these in the same environment your MCP client launches the server from so they apply at runtime, not just to the one-time `auth` command.

### Token cache stored unencrypted (Linux)

On Linux without an encrypted store (`libsecret`/PyGObject not importable, or no running Secret Service), `outlook-mcp auth` and the server refuse to write the token cache in cleartext, and every tool call says why. Install the system packages for an encrypted store — see [Privacy and Security](#privacy-and-security) — or set `allow_unencrypted_token_cache: true` to accept a plaintext cache file, after which the server logs a one-time warning at startup.

---

## Development

```bash
# Install dev dependencies and the documents extra, as CI does (without it the PDF/XLSX tests skip)
uv sync --all-extras

# Run tests
uv run pytest

# Lint
uv run ruff check src/ tests/ scripts/

# Format (CI fails if `ruff format --check` would change a file)
uv run ruff format src/ tests/ scripts/

# Run server locally (stdio)
uv run outlook-mcp
```

**Requirements:** Python 3.10+

**How it's tested.** CI runs the offline suite of about 9,000 tests on every push, on Linux with Python 3.10 to 3.13 and on Windows, once with the default tools and once with every group loaded. Before tagging, the release checklist runs live tests against two dedicated test accounts: query checks that only read, writes that never send, and sends only between the two.

**Work or school accounts.** The server is built and tested on personal accounts. Fixes that make a tool behave on a work account, without changing what a personal account sees, are welcome.

---

## Roadmap

- **Intent tools that reach other people** -- shipped as a preview: sending a draft you approve and standing rules (1.37), then inviting people, changing a meeting, answering invitations and clearing time (1.38). Still to come: a rule that marks mail read or deletes it (shown for review only until then). All-day, repeating and online events aren't built yet
- **Read-only that Microsoft enforces** -- `read_only_consent` shipped; a check that warns when `read_only` points at an app that was once granted write access is still open
- **Work/school-only tools** -- free/busy, meeting times, automatic replies, shared mailboxes: not planned for now (#133). If any are taken later, they come as an opt-in group that personal accounts never load

Committed direction, and what was investigated and ruled out (mailbox settings), is in [ROADMAP.md](ROADMAP.md).

---

## License

MIT. See [LICENSE](LICENSE).

Independent open-source project. Not affiliated with, endorsed by, or supported by Microsoft Corporation. "Outlook" and "Microsoft Graph" are trademarks of Microsoft.
