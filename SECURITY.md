# Security Policy

## Reporting a Vulnerability

If you discover a security vulnerability in outlook-mcp, please report it responsibly.

**Do NOT open a public GitHub issue for security vulnerabilities.**

### How to Report

Use [GitHub Security Advisories](https://github.com/mpalermiti/outlook-mcp/security/advisories/new) to privately report vulnerabilities.

### Response Timeline

- **Acknowledgment:** Within 48 hours
- **Initial assessment:** Within 7 days
- **Fix timeline:** Depends on severity, typically within 30 days

### Scope

The following are in scope for security reports:

- Token leakage or credential exposure
- Authentication bypass
- Input injection (OData, KQL, path traversal)
- Unauthorized file system access
- Supply chain vulnerabilities in dependencies
- Symlink attacks on config files

### Out of Scope

- Social engineering attacks
- Denial of service against Microsoft Graph API endpoints
- Issues in Microsoft Graph API itself
- Issues requiring physical access to the machine

### Security Design

outlook-mcp is designed with security in mind:

- **Tokens:** Stored in the OS keyring via azure-identity — macOS Keychain,
  Windows Credential Store, and libsecret/gnome-keyring on Linux. Where no
  encrypted store is available (Linux without libsecret), the server refuses to
  persist the cache rather than fall back to cleartext; set
  `allow_unencrypted_token_cache: true` in `~/.outlook-mcp/config.json` to
  accept plaintext storage instead. On macOS the cache is one Keychain item,
  service `Microsoft.Developer.IdentityService`, account `outlook-mcp.nocae`,
  shared by every outlook-mcp instance on the Mac. A sign-in saved under
  azure-identity 1.26 or earlier is in that service's `MSALCache` account,
  which every app using azure-identity shared. The first start copies it
  across: only the entries of the saved sign-in's own account and app
  registration, and never anything back. The shared item is not trusted: an
  entry is copied only under the key MSAL itself gives it, so it cannot
  replace another sign-in, and a refresh token only when it is later than
  every one outlook-mcp's own item already holds for that sign-in. The shared
  item is only read, so the earlier copy of the refresh token stays there
  until it expires. `logout` removes neither, and says how to remove
  outlook-mcp's own item by hand.
- **Delta cursors:** `delta_token` is caller-held state and is treated as
  untrusted input. Every URL that receives a Graph bearer token — the cursor and
  each `@odata.nextLink` — is parsed and required to be https on
  `graph.microsoft.com`, and its path must be the delta endpoint of the tool it
  was handed to: a mail cursor is only followed by the mail delta tool, and no
  delta tool will fetch any other Graph path.
- **Read-only mode is a tool gate, not a token scope.** `read_only: true` blocks this
  server's write tools. It does not narrow the OAuth token: sign-in consents the read-write
  scopes, and every refresh asks for `.default`, which carries whatever the Azure app was
  consented for. A `read_only` server still holds a write-capable Graph token, and the
  setting is a config-file value rather than anything Microsoft enforces. For a credential
  that genuinely cannot write, register a separate Azure app with the read permissions only
  and set `read_only_consent: true` beside `read_only: true`, which makes sign-in ask for
  the read scopes and nothing else. A saved sign-in is only used with the app registration
  it was made for.
- **Sender authentication:** `include_sender_auth=True` on the read tools reports
  Microsoft's verdict on a message's From domain. It is Microsoft's verdict, not a
  check this server makes, and it vouches for the From domain only, never for the
  display name; `false` means unverified, not spoofed. Only the topmost
  `Authentication-Results` header counts: a sender can write that header into a
  message, and Microsoft adds its own above everything the sender wrote. It is
  parsed as RFC 8601, a pass must be aligned with the From domain (DKIM alignment uses
  `header.d` only), and a header
  that names another service, fails DMARC or composite authentication, states
  either twice, or cannot be parsed authenticates nothing. The verdict is Microsoft's stamp
  on mail it received, so a message placed in the mailbox without passing through Microsoft's
  filtering (imported, or uploaded by another client) carries no trustworthy verdict.
- **Calendar changes that email people need `mail_send`.** Outlook emails the other people on a
  meeting when it is changed or cancelled, and the organizer when an invitation is answered,
  whether or not the agent wrote any of the text. With `allow_categories` set and `mail_send`
  absent, the calendar tools read the event first and refuse the call if it could email someone,
  or if that can't be told; `outlook_rsvp(send_response=False)` answers without telling the
  organizer. Not covered, because Microsoft doesn't say whether Outlook sends anything: a change
  to only an event's `show_as` or `key`, and removing a file from a meeting. A change
  `outlook_update_event` lets through is refused if the event changed after it was read. A delete
  isn't, because Outlook has no such check for one, and neither is attaching a file.
- **Putting mail in Outbox needs `mail_send`.** A draft moved there may be sent, so with `mail_send`
  absent the tools that move or copy mail, or make or change rules that do, refuse Outbox however
  it is named. A rule that already files into Outbox can still be switched back on: it acts on mail
  that arrives, never on a draft.
- **Not covered: read receipts.** If a sender asks for one and the mailbox is set to always send
  them, marking the message read, or deleting it unread, may send one. It carries nothing the agent
  wrote. `outlook_tidy` and `outlook_undo` leave such mail alone; the standard tools don't check.
- **Shared calendars and To Do lists need `mail_send`.** Writing into a calendar or list
  someone else owns (events and event files, tasks, checklist text, task attachments) is shown
  to its owner like an invitation, so it needs `mail_send` as well as the write category. An
  event the server can't find on a calendar of your own counts as someone else's.
  `outlook_list_task_lists` shows `is_owner` and `is_shared`. Drafts stage mail that the user
  sends, so `mail_drafts` is not "safe": check the recipients, which draft results list in full.
- **HTTP transport is opt-in, and never runs without a token.** With
  `OUTLOOK_MCP_TRANSPORT=streamable-http`, one request to the port reaches the mailbox, so the
  server refuses to start without a token on any bind, loopback included, and answers `401` to
  any request without it. The token comes from `OUTLOOK_MCP_HTTP_TOKEN`, or from
  `OUTLOOK_MCP_HTTP_TOKEN_FILE`, an owner-only file that is not a symlink. Host and Origin are
  checked against an allow-list on every bind (the loopback names on a loopback bind, otherwise
  the bind address or `OUTLOOK_MCP_HTTP_ALLOWED_HOSTS`), and no token or request line is
  logged. It speaks plain HTTP, so TLS belongs to a reverse proxy in front; the README's
  [Remote / HTTP transport](README.md#remote--http-transport-optional--outlook_mcp_transport)
  section has the rest.
- **Attachment paths are confined.** Every tool that reads or writes a file on the host —
  attaching to a message, draft or event, uploading to a task, saving a download — resolves
  the path inside `attachments_dir` (`resolve_attachment_path`) and refuses anything that lands
  outside it. Paths come from the model, which reads email, so confinement is by resolving
  (absolute paths, `..` and symlinks collapse first), never by comparing strings. On Windows a
  network or device path is refused before it is resolved, since resolving it would connect to
  the host. A download never replaces an existing file (a symlink at the name counts as
  taken) and never creates a hidden (dot) name or writes into a hidden folder below
  `attachments_dir`; the file is created exclusively and owner-only, so a symlink planted at
  the target cannot redirect the bytes.
- **`attachments_dir` is a folder of its own.** It must be an absolute path and cannot be the
  home folder, a folder that contains it, or a folder that contains the settings folder, since
  the attachment tools read and write everything under it. Other spellings of those folders
  count too (on macOS the Data volume and the folders above it; on Windows `\\?\C:\`-style
  device paths), and the check looks nothing up on another filesystem. A config that breaks
  the rule fails to load, so the server starts in its safe state; choose a subfolder. A
  `config.json` that repeats a key is refused for the same reason: it does not say which value
  is meant.
- **Attachments as content touch no disk.** `as_content=True` on the downloads returns the
  file in the tool result, 10 MiB at most, and inline uploads (`attachments`) are sent straight
  from the arguments. The name and type are the sender's, so the bytes decide how a file comes
  back: as an image only when it is a complete PNG, JPEG, GIF or WEBP of at most 5 MiB, as text
  only when it is a text type that decodes in a standard text charset with no control
  characters (a sender picks the declared charset, so others come back as raw bytes),
  and otherwise as an embedded resource holding the original bytes.
- **Upload URLs stay out of errors.** A file over 3 MB goes up through a Graph upload session,
  whose URL carries its own authorization. Every chunk's reply is checked, nothing is sent after
  a failed upload, and a refusal reaches the model as Graph's status and error body only, never
  the URL.
- **Document reading is opt-in and contained, not sandboxed.** `outlook_read_attachment` is in
  the `documents` group, which loads only when `OUTLOOK_MCP_TOOLSETS` names it, and its PDF and
  spreadsheet parsers come from the optional `documents` extra. Each PDF or XLSX is parsed in a
  short-lived worker process, one at a time, started with a clean environment so it inherits no
  credential variables; the server stops it past 256 MiB of memory, 30 seconds or 8 MiB of
  output. The worker still has the user's filesystem, network and credential-store access.
  It runs no other program on a file: pypdf would hand a PDF stream marked as JBIG2 to a
  `jbig2dec` program the host has installed, and the worker turns that off, so such a PDF is
  reported as using a feature the reader does not support.
  An attachment over 10 MiB is refused before it is downloaded, nothing is written to disk,
  there is no OCR, and formulas are never recalculated (Excel's saved result is reported).
  Results are marked `untrusted_external_content`: the text is the sender's.
- **MIME export is opt-in, read-only and bounded.** `outlook_export_message` is in the
  `mime` group, which loads only when `OUTLOOK_MCP_TOOLSETS` names it. It sends the token
  to one fixed `graph.microsoft.com` path built from a validated, percent-encoded message
  ID, follows no redirects, refuses a compressed body, and stops reading past 10 MiB. The
  bytes go back to the client as a resource blob and are never written to disk.
- **Intent tools act in the user's own mailbox, and reach other people only as the user approved**
  (opt-in `intents` group). The plan tools change nothing. `outlook_carry_out` acts only when
  given a plan's summary lines exactly as the server wrote them, and refuses a plan that
  would email anyone or keep acting after the call. Plans wait in the server's memory (at
  most 64, 15 minutes each), sealed with a key that exists only in the running process, and
  are never written to disk or logged. The four tools that write once stay in the user's own
  mailbox, and `read_only` and each write's category are checked before any request. The
  intent tool that sends (`outlook_send`, since 1.37.0) sends only a draft
  `outlook_compose` made in this run of the server, under the summary the user approved,
  recomputed from the draft at the send and compared line for line; it needs `mail_send`, as
  the classic sends do. A plan that keeps acting (an inbox rule or a Focused Inbox setting
  from `outlook_tidy`, or undoing such a rule; since 1.37.0) is carried out only by
  `outlook_carry_out_far_reaching`, under a summary whose first line reads "From now on,
  without asking: …". So is an `outlook_schedule` plan that invites people, emails a change
  to a meeting or writes to a calendar someone else owns (since 1.38.0): its first
  line reads "Can't be undone: …", every new invitee is named by address in full or the
  plan is refused, people already on the event are counted, it needs `mail_send`, the event
  and whose calendar it is are read again before the write, and an invitation whose outcome
  Graph didn't give is looked for, never sent again. So is an `outlook_change_meeting` plan
  that emails someone (since 1.38.0): a change to a meeting, its cancellation, or
  an answer to an invitation. Its first line says how many people it emails, counting
  everyone Outlook could, or whether the organizer is told; whoever is added or removed is named in full; the event is read
  again, and any material change since refuses the plan; one write goes out, once. An
  invitation from someone the user has never written to is only answered without telling
  them, since an answer confirms that the address reads its mail. And so are an
  `outlook_answer_invites` and an `outlook_clear_time` plan that email someone (since
  1.38.0), which act on up to 20 events: the summary counts each kind of effect and
  everyone it could email, names the organizers answered, the meetings cancelled and each
  moved meeting's new time, and counts what was left out. Organizers and cancelled meetings
  that don't fit are counted on the last line and listed in the answer. A stranger's invitation is never
  in one, told or not. Every event is read again before anything is written, any material
  change since refuses the plan, and each is read once more just before its own write: one
  that changed meanwhile is left alone, none is sent twice, and one that fails stops and
  hides none of the others. A rule needs `mail_rules` and
  `mailbox_settings_write`, never forwards, redirects or stops the rules after it, and one
  that would mark mail read or delete it is refused in this version. Each plan and each send is approved on its own. A
  summary is at most 8 lines of at most 62 columns as the prompt draws them; both carry-out
  tools refuse a `skip` too long for one row, and every act tool refuses any call whose
  arguments aren't exactly as its schema types them (an extra argument, a list or a number
  sent as text), since the prompt draws what was sent while the MCP SDK would act on a
  rewritten form. A plan that keeps acting shows every sender it names, the folder it
  tidies and the folder it files mail into whole and each folder's name as it is, or is refused (never cut), and
  every message a tidy plan acts on is checked by the server against the plan's selection
  (folder, sender, received time, read state), not taken on Graph's filter alone. So in Claude Code 2.1.346 on an 80x24
  terminal (or larger) every plan `outlook_carry_out` carries out had its whole summary on
  screen (measured 2026-12-11 with the longest plans each type makes, quotes in their
  slots, and the longest `skip` it takes; other clients and versions are not measured), so
  did every draft `outlook_send` sends (measured 2026-12-11 with its longest summary,
  quotes and backslashes in the subject), and so did every tidy and undo plan
  `outlook_carry_out_far_reaching` carries out (measured 2026-12-12 with a stub server in
  front of the tool's definition from the build at `a6a57fc`, with its one-row description: a tidy
  that adds a rule at 8 lines, the longest rule it carries out, an override at 8 lines and
  an undo of a rule, each with a row or more to spare). The plans
  that reach people (an event with invitees, a change to a meeting, answers to invitations, a
  window cleared) hold to the same 8 lines of 62 columns; their own longest summaries have not
  been measured on the prompt.
- **"Don't ask again" ends the per-plan or per-send approval** (intent tools). Claude Code
  2.1.346 offers "Yes, and don't ask again for this tool in this project" at
  `outlook_carry_out`'s, `outlook_carry_out_far_reaching`'s and `outlook_send`'s approval
  prompts (2.1.340 offered it at `outlook_send`'s, and only Yes and No at
  `outlook_carry_out`'s). Choosing it lets every later plan, or every later send, in that
  project go without a prompt, which removes the per-plan or per-send approval this design
  relies on: leave it unchosen. At `outlook_carry_out_far_reaching`'s prompt it lets every
  later plan that sets an inbox rule or a Focused Inbox setting, standing changes that act
  on new mail without asking, run with no prompt showing its "From now on" line, and every
  later plan that invites people, changes or cancels a meeting, or answers invitations run
  with no prompt saying who or how many are emailed. The server
  can't take the option away.
  - To take it back, remove the `mcp__outlook__outlook_carry_out`,
    `mcp__outlook__outlook_carry_out_far_reaching` or `mcp__outlook__outlook_send` rule
    (`outlook` is the server's name in the README's `claude mcp add outlook`; use yours) with
    Claude Code's `/permissions` command, or delete it from `.claude/settings.local.json` at
    the project's root, where Claude Code saves it.
  - To keep the prompt whatever is chosen, add an `ask` rule for each tool to your Claude
    Code settings: `"permissions": {"ask": ["mcp__outlook__outlook_carry_out",
    "mcp__outlook__outlook_carry_out_far_reaching", "mcp__outlook__outlook_send"]}`. An
    `ask` rule wins over an `allow` rule for the same tool (Claude Code's documented order;
    on 2.1.346 the prompt still came up with both set for `outlook_carry_out`).
- **Input validation:** All Graph IDs, emails, dates, KQL queries, folder names and event keys are validated before use
- **Atomic writes:** Config files are written atomically to prevent corruption
- **Symlink rejection:** Config loader refuses symlinked files
- **No telemetry:** Zero data sent to any third party
- **No caching:** Email and calendar data is never written to disk, except an attachment a
  download is asked to save in `attachments_dir`

## Supported Versions

| Version | Supported |
|---------|-----------|
| Latest  | Yes       |
| < Latest | Best effort |
