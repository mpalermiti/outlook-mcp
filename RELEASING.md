# Releasing outlook-mcp

Checklist for cutting a new release.

## 1. Live checks: in a container, against the test accounts

Steps 1 to 1e reach a real mailbox. They run against the project's two throwaway test accounts, a main account and its pair, and never against a maintainer's own mailbox. Each account is signed in once, inside Docker, and the sign-in lives only in that account's Docker volume. `scripts/live-tests.sh` builds an image from the working tree with every extra, mounts both volumes, and runs a tier inside the container:

```bash
export OUTLOOK_MCP_LIVE_ENV_FILE=/path/outside/the/repo/live-tests.env
scripts/live-tests.sh status        # both accounts signed in?
```

Nothing in this repository names the accounts. The runner reads their addresses and volume names from an env file kept outside the repository (`--env-file`, or `OUTLOOK_MCP_LIVE_ENV_FILE`), and refuses one inside it. Docker needs the Claude Code sandbox off. Never sign a test account in on the host.

Every live test refuses to start unless `/me` answers with one of the two accounts, and the saved sign-in record agrees (`tests/live_guard.py`). If `/me` fails, the test refuses; the record alone is never enough. The one exception is the optional own-mailbox `live` check in 1b. While a live test runs, every request it makes is held to its tier's rule before it leaves: `live` and `integration` may only read, `live_write` may change the mailbox but never send, and `live_send` sends only to the pair. That covers requests through the SDK, through a tool's own client, and raw `httpx` or `requests` calls. After a tier that writes, the runner lists any item a run left behind, marked contacts in Deleted Items included. `scripts/live-tests.sh clean` deletes those items, except any whose deletion would send mail; a contact is purged, wherever it is, since a delete only moves it to Deleted Items.

**Without the test accounts** (a contributor, or anyone who has not set up a pair):

- Run the offline suite, `uv run pytest` (step 2). With Docker you can also run it on any Python: `scripts/live-tests.sh --python 3.10 offline`. Neither needs an env file or an account.
- Optionally, run the read-only `live` tier against your own mailbox (1b, "Optional"). That is the only live run allowed outside the container.
- You can't run `preflight`, `integration`, `live_write` or `live_send`. The runner needs the env file and the accounts' volumes, and on the host those tiers refuse to start. Say in your PR that they were not run; a maintainer runs them before the release.

**Setting up a pair of test accounts** (once). Create two new Outlook.com accounts for this purpose only, never accounts anyone uses, and an Azure app registration for personal accounts (README, "Azure AD App Registration"). Then, for each account:

```bash
scripts/live-tests.sh --python 3.13 offline -- --co -q >/dev/null   # builds outlook-mcp-live:py3.13
docker volume create outlook-mcp-test-a
docker run --rm -i -v outlook-mcp-test-a:/config outlook-mcp-live:py3.13 sh -c 'cat > /config/config.json' <<'JSON'
{"client_id": "<your app's client id>", "tenant_id": "consumers", "allow_unencrypted_token_cache": true}
JSON
docker run --rm -it -v outlook-mcp-test-a:/config outlook-mcp-live:py3.13 outlook-mcp auth   # sign in as that account
```

Repeat for the pair with a second volume. Then write the env file outside the repository, with the keys the header of `scripts/live-tests.sh` lists, and check both accounts with `scripts/live-tests.sh status`. A new account cannot send until its owner verifies it on the web, and Outlook.com locks one that sends too much too soon. Leave `OUTLOOK_MCP_TEST_PAIR_CAN_SEND` unset until the pair can send.

If something else also uses the accounts and can tell when Microsoft locks one, or blocks its sending, have it write a stop file then, and name that file in the env file (`OUTLOOK_MCP_LIVE_STOP_FILE`, an absolute path). While the file exists, every tier but `offline` refuses to start, `status` included: each request to a locked account, a sign-in check too, is more of what locked it. Unlock the account at outlook.com in a browser (a phone number on it helps), then delete the file.

## 1a. Preflight: does every endpoint family answer?

```bash
scripts/live-tests.sh preflight
```

Hits every Graph endpoint family the tools depend on with the cached token. Flags any endpoint that returns 403 or 501 — the "not supported for this account type" signal that mocked unit tests can't catch.

Read-only. No writes, no sends, no mailbox state changes. It makes only GET requests, and it does not check which account it runs as. Run directly on a host (`uv run python scripts/preflight.py`), it reads whichever account is signed in there. That is allowed but not a release step: before tagging, run it through the runner, against the test account.

If the script reports failures, do not tag. Either fix the affected tools or remove them from the release. v1.7.0 shipped four tools backed by `/me/mailboxSettings/*` that Microsoft Graph does not support on personal accounts; v1.7.1 yanked them. This script would have caught it in 30 seconds.

When adding a new tool that hits a Graph endpoint family not yet covered, add a row to `ENDPOINTS` in `scripts/preflight.py`. A family that only exists under a real resource id (`.../tasks/{id}/...`) needs a row provisioned at run time, as `_todo_task_rows` and `_mime_export_probe` do; a made-up id 404s for the wrong reason.

## 1b. Live query-shape tests

```bash
scripts/live-tests.sh live
```

Preflight answers "does this endpoint exist and respond?" — it treats a 400 as a non-blocking SKIP. This tier answers the different question: **does Graph accept and correctly evaluate the queries we actually build?**

That gap shipped three bugs in 1.12.0, all under a fully green mock suite:

- `$orderby` + any non-date `$filter` → `400 InefficientFilter`, breaking `from_address` and `classification` on every call (#31)
- `list_thread` hit the same rule and 400'd unconditionally — it had never worked in a released version
- `sanitize_kql` stripped `:`, so every documented KQL property restriction returned `200` with **zero results** (#30)

The second failure mode is the dangerous one: a silent 200 with wrong data. Mocks assert what we *send*; only a live call sees what Graph *does*. These tests assert on returned data, not just absence of an exception.

Read-only, and mailbox-independent — they harvest their own fixtures and skip cleanly when the mailbox lacks the needed data.

If you change how any `$filter`, `$orderby` or `$search` string is built, run this before tagging.

**Optional: the same tier against your own mailbox.** The test mailbox is small. A real, lived-in mailbox has the volume and variety that some query shapes need, so this tier, and only this read-only one, can also run on the host against whichever account is signed in there. Opt in explicitly:

```bash
OUTLOOK_MCP_LIVE_OWN_MAILBOX=1 uv run pytest -m live -v
```

It is a smoke check, not a release step. It skips the account check, and nothing but reads can leave: any other request is refused before it is sent. The opt-in covers this tier alone. Without the opt-in, a live test on a host that names no test account refuses to start before it reads any sign-in. On macOS the token cache is a Keychain item, so an interpreter the item does not trust will ask for the Keychain password.

## 1c. Integration smoke tests

```bash
scripts/live-tests.sh integration
```

Response-shape checks for each tool family. Read-only.

> These skipped silently for their entire existence — the fixture called a non-existent `AuthManager.login()`, and the `except Exception` swallowed the `AttributeError`. Fixed in 1.13.0. If you see `skipped` here, confirm it's really a missing token and not a broken fixture.

## 1d. Write-tier guards (calendar, contacts, To Do, unsent drafts)

```bash
scripts/live-tests.sh live_write
```

It creates marked items on the main test account — short, bounded, attendee-free events (recurring ones included, with keys and attachments), contacts, tasks and drafts that are never sent — and deletes each one in a `finally`. Contacts are purged rather than deleted (`tests/live_mailbox.purge_test_contacts`), and the run's warnings say which way each purge went.

It exists because recurrence cannot be validated any other way: a `PatternedRecurrence` that is well-formed to the SDK still 400s with `ErrorInvalidRecurrenceRange` if the range disagrees with the series master's start. `outlook_create_event` accepted a `recurrence` argument and silently discarded it for fourteen minor versions (#41) under a fully green mock suite — mocks assert what we *build*.

Double-gated on purpose: the marker is deselected by default **and** the tier skips without `OUTLOOK_MCP_LIVE_WRITE=1`, which the runner sets for this tier alone. A cached token alone can never write to a calendar. Nothing in this tier, or in 1b or 1c, can send. Every request a test makes is checked before it leaves, and anything that would mail someone is refused: a send, reply, forward or RSVP; an invitation; a change to or deletion of a meeting with attendees (the guard reads an event's attendees before letting a change to it through); a forwarding rule; automatic replies; a calendar share. 1b and 1c are held to reads only. Run it if you changed a write path it covers: `tools/_recurrence.py`, `calendar_write.py`, `calendar_attachments.py`, `contacts.py`, `todo.py`, `todo_attachments.py` or `mail_drafts.py`. See the rules at the top of `tests/conftest.py` before adding to it.

`tests/test_live_intent_tidy.py`'s far-reaching tests (7b step 2) carry out, with `outlook_carry_out_far_reaching`, a tidy that adds an inbox rule and one that sets a Focused Inbox override, both for a made-up `example.com` sender no real mail comes from (the override posted, then changed in place), read each back, and remove them (the rule through `outlook_undo`): about 42 writes on the main account, none on the pair, nothing sent. Run them with `scripts/live-tests.sh live_write -- tests/test_live_intent_tidy.py -k far_reaching` if you changed `intents/inbox_rules.py`, tidy's rule or override, or undo's rule delete. Each test sweeps the live tests' rules or overrides before it starts and in its `finally`, and `leftovers` and `clean` list and remove what a killed run left: a rule only when it carries tidy's own name (`outlook-mcp tidy <date> <id>`) and matches mail from that made-up sender alone (`live_guard.LIVE_RULE_SENDER`), an override only for that sender. Nothing else is touched. An account that refuses its rules listing skips the rule test, and `leftovers` says the rules weren't listed.

`tests/test_live_intent_change_meeting_own.py` (7b-2 step 3) covers `outlook_change_meeting` on events nobody else is on: skipping one occurrence, ending a series, changing and deleting an event, and finding and changing an event and a series on a second calendar the test makes and removes. Nothing is sent. Run it if you changed `intents/change_meeting.py` or how `calendar_resolver.py` finds an event's calendar: `scripts/live-tests.sh live_write -- tests/test_live_intent_change_meeting_own.py`.

A create can succeed while its reply is lost (a dropped connection). The item then stays behind, because the test never learnt its id. The runner's check after the tier lists such items; run `scripts/live-tests.sh clean` to delete them.

That check also counts marked contacts in Deleted Items, where earlier clean-ups soft-deleted them. While any are there, `live_write` exits 1 after its tests even when they all pass: the first `live_write` after this check arrived does, on an account that holds old ones, until `clean` purges them. Run `clean` first to avoid it.

`clean` has a write cap per account, per run: the main account's is `--max-writes N`, else `OUTLOOK_MCP_LIVE_CLEAN_MAX_WRITES` from the env file, else 25; the pair's is `--pair-max-writes N`, else `OUTLOOK_MCP_LIVE_CLEAN_MAX_WRITES_PAIR`, else 20. Set each to that account's booked `clean` estimate: 30 for the main account and 20 for the pair in this project's traffic limits. A value that isn't a whole number of writes, 1 or more, is refused. Past an account's cap, `clean` stops before the next write, says so, and exits 1; run it again for the rest. A purged contact goes to Recoverable Items' Purges folder (`recoverableitemspurges`), where Graph keeps it readable by its id until retention removes it; `clean` counts it purged only when it is positively there, and a contact already there is left alone with nothing sent.

## 1e. Send tier (mail and invitations between the two accounts)

```bash
scripts/live-tests.sh live_send --sends 3
```

The only tier that sends. It sends real mail and an invitation from the main test account to its pair, and to nobody else. It finds each one in the pair's mailbox, then deletes everything it sent or received from both mailboxes. Every request its Graph client makes is checked before it leaves: each recipient of a message and each attendee of a meeting must be the pair. A draft's send names no one, so the guard first reads the draft's recipients and Reply-To and holds them to the same rule, and an answer to an invitation goes to its organizer, whom the guard reads first too, also when the answer asks to tell no one; any other send whose recipients the request does not name is refused.

`tests/test_live_intent_send.py` is `outlook_send`'s (7b step 1): six sends, P-S2 and P-F7, and two of its tests wait for a deferred send (about 8 and 15 minutes). Run it on its own with `scripts/live-tests.sh live_send --sends 6 -- tests/test_live_intent_send.py`, or in two runs of three, at least 15 minutes apart, within the day's send limit. `tests/test_live_intent_schedule_people.py` is `outlook_schedule`'s with people (7b-2 step 3): three sends, the invitation, a change that is emailed and the cancellation its clean-up causes. It also reads the invitation's copy in Sent Items, which must not count as a letter (P-SI1). Run it with `scripts/live-tests.sh live_send --sends 3 -- tests/test_live_intent_schedule_people.py`. `outlook_change_meeting` has two files (7b-2 step 3), 11 sends together, so run them on two days, or where the day's limit allows both. `tests/test_live_intent_change_meeting_attendee.py` (six sends at most, two of them the pair's, which invites the main account and cancels at the end, so it needs `OUTLOOK_MCP_TEST_PAIR_CAN_SEND=1`) checks that an answer asked to tell no one sends nothing, once each for tentative, accept and decline, and between them proposes a time and accepts with a note. It declines with a note only if the declined invitation is still on the calendar. It takes about 15 minutes, most of it waiting for nothing to arrive: `scripts/live-tests.sh live_send --sends 6 -- tests/test_live_intent_change_meeting_attendee.py`. `tests/test_live_intent_change_meeting.py` (five sends) invites the pair, moves the meeting, removes them, adds them back and cancels: `scripts/live-tests.sh live_send --sends 5 -- tests/test_live_intent_change_meeting.py`. `outlook_answer_invites` and `outlook_clear_time` (7b-2 step 4) have two files, to run on different days; both need `OUTLOOK_MCP_TEST_PAIR_CAN_SEND=1`. `tests/test_live_intent_many_events.py` (nine sends: the pair's two invitations, two answers that are told, an invitation, what clearing the time sends, a decline and a cancellation, and the pair's two cancellations) also checks that a plan asked to tell no one sends nothing; about 15 minutes: `scripts/live-tests.sh live_send --sends 9 -- tests/test_live_intent_many_events.py`. `tests/test_live_intent_answer_times.py` is P-LAT1's response half: the pair invites the account to one daily series of ten, and one plan answers the ten occurrences, each by its own id, timed, telling no one. Two sends, the invitation and its cancellation, and nothing left behind: `scripts/live-tests.sh live_send --sends 2 -- tests/test_live_intent_answer_times.py`. `tests/test_live_calendar_mail_gate.py` is the classic calendar tools' under a policy without `mail_send` (#279), two tests of two sends: that `outlook_rsvp(send_response=False)` tells no one, which needs `OUTLOOK_MCP_TEST_PAIR_CAN_SEND=1`, and that a guest invited to one day of a series holds back changes to the series: `scripts/live-tests.sh live_send --sends 4 -- tests/test_live_calendar_mail_gate.py`. `--sends N` is the run's budget, at most 10. Each test reserves the sends it needs before it makes any, and skips if the budget cannot cover them, so a test never stops halfway with an invitation it cannot cancel. The run ends by printing how many real sends it made.

Tests that need the pair to answer (a reply, an acceptance) skip until the env file sets `OUTLOOK_MCP_TEST_PAIR_CAN_SEND=1`: a new Outlook.com account cannot send until its owner verifies it. If the pair account cannot be reached at all, every test here skips and nothing is sent. New accounts have very low sending limits, and Outlook.com blocks an account that sends too much too soon, so keep budgets small. Run this tier if you changed a send or invitation path: `mail_write.py`, `send_draft` in `mail_drafts.py`, attendees, deletes and answers in `calendar_write.py`, or `intents/schedule.py`, `intents/change_meeting.py`, `intents/invitees.py`, `intents/many_events.py`, `intents/answer_invites.py` and `intents/clear_time.py`.

### Another Python

Any tier runs on another Python with `--python`, for example `scripts/live-tests.sh --python 3.10 live`. `scripts/live-tests.sh --python 3.10 offline` runs the offline suite in that Python, with no network and no account.

## 2. Tests + lint

```bash
uv sync --all-extras   # the `documents` parsers; without them their tests skip
uv run pytest --tb=no -q
OUTLOOK_MCP_TOOLSETS="$(uv run python -c 'from outlook_mcp import toolsets; print(",".join(sorted(set(toolsets.TOOL_GROUPS.values()))))')" \
  uv run pytest --tb=no -q   # every toolset loaded, the opt-in groups included, as CI runs it
uv run ruff check src/ tests/ scripts/
uv run ruff format --check src/ tests/ scripts/
```

The default run is the offline unit suite only — `addopts` deselects the `integration`, `live`, `live_write` and `live_send` markers, so this needs no network or token. Expect zero failures; the deselected count is those four tiers, and grows as they do.

## 3. Version bump

Update in lockstep:

- `pyproject.toml` — `version = "X.Y.Z"`
- `server.json` — both `version` fields + `description` (tool count if it changed)
- `uv.lock` — the `outlook-graph-mcp` package's own `version` line (`uv lock` rewrites it). CI runs `uv sync --locked`, which fails while it disagrees with `pyproject.toml`
- `.github/workflows/ci.yml` — both tool-count asserts. Both count every registered tool, opt-in groups included — not the default surface, which leaves the opt-in groups out. The fresh-install one pins the working tree's surface (a release that adds or removes a tool updates it in the same PR). The `published-install` one pins the count of the **PyPI-latest** release, so it is only correct until the next publish; leaving it stale turns the weekly canary permanently red the day the release lands
- `CHANGELOG.md` — new `## [X.Y.Z] — YYYY-MM-DD` entry
- `SKILL.md` — `## Tools (N)` heading + frontmatter `description` if count changed
- `README.md` — counts and tables if they changed
- `README.md` — the **What's new** list: add this release's user-facing changes in plain words, and drop entries older than about four releases (the CHANGELOG keeps everything)
- `ROADMAP.md` — move shipped items from Near-term to Done
- `CLAUDE.md` — the Architecture list if you added/removed a module, and the docstring count under Conventions if the default tool count changed

## 4. PR + merge

```bash
gh pr create --title "vX.Y.Z: <summary>" --body "<changelog excerpt>"
# wait for CI green
gh pr merge <num> --rebase --delete-branch
git checkout main && git pull --ff-only
```

## 5. Tag + GitHub release — this publishes everything

```bash
gh release create vX.Y.Z --target main --title "vX.Y.Z" --notes "<changelog body>"
```

Publishing the release triggers `.github/workflows/publish.yml`, which re-checks the version lockstep, runs tests and lint, builds, publishes to **PyPI**, waits for PyPI's index to catch up, then publishes to the **MCP registry**. Both authenticate through GitHub OIDC — no stored tokens, and no five-minute registry login to race by hand.

It runs as three jobs — `build` (checks, tests, build; no token), `pypi` (uploads the built files and nothing else) and `registry` — so the publishing token exists only in the two jobs that publish. `pypi` runs in the `pypi` GitHub environment, which accepts release tags only, so a run from a branch cannot upload (setup in the appendix). Every action in both workflows is pinned to a commit SHA; Dependabot (`.github/dependabot.yml`) opens PRs to move the pins, and a weekly one that moves `uv.lock` inside `pyproject.toml`'s bounds without editing them.

Watch it:

```bash
gh run watch
```

If it fails partway, re-run it on the release tag. Uploads already on PyPI are skipped, so a dispatch retries only what didn't finish:

```bash
gh workflow run publish.yml --ref vX.Y.Z
```

Name the tag: a dispatch without `--ref` runs on `main`, which the `pypi` environment refuses, and `registry` is then skipped. `gh run rerun <run-id> --failed` also works — it keeps the release's ref.

The MCP registry step uses a pinned, checksum-verified `mcp-publisher` (`scripts/install-mcp-publisher.sh`), because that job holds the publishing credential. If the registry ever refuses the pinned version, move the pin — the script says how — in a PR before tagging; CI's `mcp-publisher-pin` job checks the new pin.

> The workflow deliberately does **not** run the live tier — those need real credentials. Step 1 is still yours, and still the step that matters: a green offline suite is exactly what shipped 1.13.0 and 1.13.1 broken.

### Hotfix — when `main` isn't ready to ship

When a published release needs an urgent fix but `main` carries merged work that hasn't been through the live tier, cut the patch from the tag instead of from `main`. 1.22.1 was released this way, from `v1.22.0`:

```bash
git fetch origin --tags
git push origin "vX.Y.Z^{commit}:refs/heads/release/X.Y.x"   # release branch at the published tag
git switch -c hotfix/X.Y.Z+1 origin/release/X.Y.x
git cherry-pick <fix commit(s) from main>                    # then the §3 version bump, in its own commit
gh pr create --base release/X.Y.x                            # CI runs on it like any PR; merge when green
gh release create vX.Y.Z+1 --target release/X.Y.x --title "vX.Y.Z+1" --notes-file <notes>
```

Run steps 1–1e from the hotfix branch, not `main`. After publishing, open a PR against `main` that moves the fix's CHANGELOG entry out of `[Unreleased]` into a `## [X.Y.Z+1]` section. Leave `main`'s `pyproject.toml` and `server.json` versions alone; the next release from `main` bumps past both. ClawHub (§6) publishes from a checkout of the hotfix branch — mind §6b's `--slug`.

## 6. Publish to ClawHub (the one manual channel)

ClawHub has no OIDC equivalent, so it stays hand-run. Three steps, and the first and last are the ones that matter.

**6a. Check the CLI is current — nothing else will.**

```bash
clawhub --cli-version; npm view clawhub version   # must match
npm i -g clawhub@latest                            # it's npm-global under Homebrew's node, not a brew formula
```

Site discovery advertises `minCliVersion: "0.1.0"`, so an arbitrarily old client is accepted without a warning. On 2026-09-07 a v0.9.0 client (latest was v0.23.3) printed `✔ OK. Published outlook-mcp@1.15.0` for a submission that was actually pending security scans, and two releases were reported as published to users before anyone checked. Current clients print `pending security scans before it becomes public`, which is the truth.

**6b. Publish.**

```bash
clawhub publish "$(pwd)" --slug outlook-mcp --name outlook-mcp --version X.Y.Z --tags latest --changelog "<one-liner>" --dry-run
# must print: Would publish outlook-mcp@X.Y.Z — then run it again without --dry-run
```

**`--slug` and `--name` are not optional.** Without them the CLI names the skill after the folder. That's harmless from a clone called `outlook-mcp`, but 1.22.1, published from a worktree called `hotfix-1.22.1`, went out as a brand-new skill `hotfix-1-22-1` — and the CLI printed "Update submitted" exactly as it does for the real one. An owner can't delete a skill while its scan is pending, so the stray could only be removed after it went public. The dry run is the one place the slug is visible before it matters.

Expect it to take a minute or two and to say **pending security scans**. That is success. The scan has taken ~12 min to ~1 h in practice; the version is not public until it clears.

Note that ClawHub bundles the **whole repo** (everything not in `.gitignore` with a text extension — `tests/` included), not the wheel. Don't leave one-off scripts that touch real data lying in the tree at publish time.

**6c. Verify — the CLI's success message is not verification.**

```bash
curl -s -o /dev/null -w '%{http_code}\n' https://clawhub.ai/api/v1/skills/outlook-mcp/versions/X.Y.Z   # 200 once public
curl -s https://clawhub.ai/api/v1/skills/outlook-mcp | python3 -c "import json,sys; print(json.load(sys.stdin)['latestVersion']['version'])"
```

`404` immediately after publishing is normal (scan pending). `404` an hour later is not — and `clawhub publish` will then refuse the same version number as a duplicate, so don't burn versions probing it; ask on <https://github.com/openclaw/clawhub/issues> (see #3623 for the shape of this).

## 7. Update GitHub About

If tool count or categories changed:

```bash
gh repo edit mpalermiti/outlook-mcp --description "MCP server for Microsoft Outlook personal accounts via Microsoft Graph API. N tools across K categories — mail, calendar, contacts, tasks, drafts, attachments. Community project, not affiliated with Microsoft."
```

## 8. Verify

```bash
curl -s https://pypi.org/pypi/outlook-graph-mcp/X.Y.Z/json | python3 -c "import json,sys; print(json.load(sys.stdin)['info']['version'])"
```

Then install what a new user gets — the published package, into a clean venv, without the lock file — and send `/me` through it:

```bash
uv venv "$TMPDIR/pypi-check" && uv pip install --python "$TMPDIR/pypi-check/bin/python" --refresh outlook-graph-mcp==X.Y.Z
"$TMPDIR/pypi-check/bin/python" tests/test_me_rewrite_reaches_the_wire.py   # expect: OK: /me reaches the wire as /me
```

This is the step that proves the release. `uv.lock` keeps every CI job and developer install on tested versions, so only a lock-free install sees what dependency resolution hands a new user today — the five-week `mcp` outage (2026-07) and #80 (2026-09) both shipped under a fully green suite. `--refresh` matters: uv's index cache once made a just-published version look missing.

And confirm the MCP registry shows the new version as `(latest)`:

```bash
curl -s 'https://registry.modelcontextprotocol.io/v0/servers?search=mpalermiti&version=latest' | python3 -c "import json,sys; [print(s['server'].get('version'), '(latest)' if s.get('_meta',{}).get('io.modelcontextprotocol.registry/official',{}).get('isLatest') else '') for s in json.load(sys.stdin).get('servers', [])]"
```


## Appendix — one-time PyPI trusted publisher setup

Step 5 uploads to PyPI without a token by using PyPI's *trusted publishing*: PyPI verifies the workflow through GitHub OIDC rather than a stored API token. It has to be registered once in PyPI's web UI — it cannot be scripted:

1. Go to <https://pypi.org/manage/project/outlook-graph-mcp/settings/publishing/>
2. Add a **GitHub** publisher with exactly:

   | Field | Value |
   | --- | --- |
   | Owner | `mpalermiti` |
   | Repository | `outlook-mcp` |
   | Workflow name | `publish.yml` |
   | Environment | `pypi` |

Until this is saved, the workflow's PyPI step fails with an OIDC/trusted-publishing error. Once saved, `UV_PUBLISH_TOKEN` is no longer needed and can be dropped from the shell environment.

### The `pypi` environment

The `pypi` job names a GitHub environment, `pypi`. PyPI checks the environment claim only when its publisher entry names one; with the field blank it accepts a token from any job in `publish.yml`, including `registry`. Naming it on both sides means only the `pypi` job, running on a `v*` tag, can upload. The environment checks only the tag's *name*, and the workflow that runs is the file at that tag, so step 2 also limits who can create a `v*` tag; without it, anyone with write access could tag any commit and publish from it.

1. **GitHub environment:** Settings → Environments → `pypi` (GitHub creates it, unprotected, the first time a run uses it; create it ahead to protect that run too). Deployment branches and tags → **Selected branches and tags** → add a **tag** rule `v*`.
2. **Who can make a release tag:** Settings → Rules → Rulesets → New tag ruleset, targeting `v*`, with only **Restrict creations**, and **Repository admin** in its bypass list (with no bypass it also blocks your own `gh release create`). Keep it separate from "Protect release tags": a bypass applies to every rule in its ruleset, and moving or deleting a tag should stay blocked for everyone. Alternatively, make yourself a required reviewer on the `pypi` environment, which costs one approval click per release.
3. **PyPI:** constrain the publisher to the `pypi` environment — *after* one release has gone through with the workflow naming it. PyPI cannot edit a publisher: use the "constrain" link in the email PyPI sends after that release, or delete the publisher and add a new one with Environment `pypi`. Do not add a second publisher beside the blank one: PyPI falls back to a blank-environment entry for any job, so with both present nothing is locked and nothing shows it. A blank field on PyPI accepts any environment, so the workflow side can never break a release; the PyPI side, changed first, would refuse a run that names none.
