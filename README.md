# outlook-ews-mcp

<p align="right"><b>English</b> · <a href="README.ru.md">Русский</a></p>

![Python](https://img.shields.io/badge/python-3.12%2B-blue)
![MCP](https://img.shields.io/badge/MCP-server-7c3aed)
![Exchange](https://img.shields.io/badge/Microsoft%20Exchange-EWS-0a7ea4)
![Status](https://img.shields.io/badge/status-beta-orange)
![License](https://img.shields.io/badge/license-MIT-green)

`outlook-ews-mcp` is an [MCP](https://modelcontextprotocol.io) server for on-prem Microsoft
Exchange via EWS ([`exchangelib`](https://github.com/ecederstrand/exchangelib)). It gives
MCP-compatible clients (Claude Desktop, Claude Code, and any other MCP client) access to
email, calendar, contacts, folders, attachments, and availability data through a single,
testable Python service — no direct mailbox scripting required.

> **Renamed from `outlook-mcp`.** That name was already taken on PyPI by an unrelated
> project, so the distribution and CLI name are now `outlook-ews-mcp`. The Python import
> path is unchanged. The package is not published to PyPI: use the Docker image or install
> from this repository as shown below.

## Contents

- [Highlights](#highlights)
- [Tool catalog](#tool-catalog)
- [Typical use cases](#typical-use-cases)
- [Security notes](#security-notes)
- [Quick start](#quick-start)
- [Configuration](#configuration)
- [Reply drafts, Outlook mentions, and send confirmation](#reply-drafts-outlook-mentions-and-send-confirmation)
- [Request queue](#request-queue)
- [Claude Desktop / Claude Code example](#claude-desktop--claude-code-example)
- [Smoke check](#smoke-check)
- [Docker](#docker)
- [CI/CD](#cicd)
- [Development](#development)
- [Project notes](#project-notes)
- [Contributing](#contributing)
- [License](#license)

## Highlights

- **Email** — list, search (substring or Advanced Query Syntax), read, send, reply,
  forward, move, copy, delete, mark, categorize, bulk actions, raw MIME export,
  attachment add/delete
- **System** — Inbox Rules, Out-of-Office (automatic replies), read-only delegate listing
- **Calendar** — list, create, update, delete, respond to invites, find free slots, view a
  shared/delegate mailbox's calendar, Room Finder, bulk actions
- **Contacts** — search, read, create, update, delete
- **Folders & attachments** — folder CRUD and attachment download
- **Auth** — `NTLM` and `Basic` against on-prem Exchange
- **Transport** — `stdio`, Streamable HTTP and (deprecated) SSE; HTTP requires a bearer token
- **Architecture** — every tool is one `ExchangeBackend` method behind one registry
  that validates, retries and maps errors (see [Project notes](#project-notes))
- **Safety** — a privacy-safer smoke check by default (see [Smoke check](#smoke-check))
- **Ops** — Docker image plus GitHub and GitLab CI/CD pipelines included

## Tool catalog

Every tool below is registered in [`tool_specs.py`](src/outlook_mcp/tool_specs.py), the
single source of truth for its name, description, and schema. **Read-only** marks tools
that never modify the mailbox — they get more concurrency (see
[Request queue](#request-queue)) and are safe to call speculatively.

### System

| Tool | Description | Read-only |
| --- | --- | --- |
| `ping_exchange` | Check connectivity to Exchange | ✅ |
| `get_mailbox_info` | Get the mailbox address, display name, timezone and Exchange version | ✅ |
| `list_delegates` | List mailbox delegates and their folder permission levels — read-only because `exchangelib` has no delegate write support | ✅ |
| `list_inbox_rules` | List server-side inbox rules | ✅ |
| `create_inbox_rule` | Create a server-side rule. A successful response has `id: null`. Use `list_inbox_rules` to find the ID if needed. | |
| `update_inbox_rule` | Enable/disable a rule or change its priority (other fields aren't updatable here) | |
| `delete_inbox_rule` | Delete a server-side inbox rule by id | |
| `get_out_of_office` | Get the out-of-office (automatic reply) settings | ✅ |
| `set_out_of_office` | Turn automatic replies off, on, or schedule a start/end window | |

> ⚠️ `create_inbox_rule`, `update_inbox_rule` and `delete_inbox_rule` default to
> `remove_outlook_rule_blob=true`. This can delete rules created in desktop Outlook.
> With `false`, Exchange may reject the change.

### Email

| Tool | Description | Read-only |
| --- | --- | --- |
| `get_emails` | Read one or more email IDs in order, with per-item failures | ✅ |
| `get_email_mime` | Export a message's raw RFC 822 MIME content, base64-encoded | ✅ |
| `get_thread` | Get the messages of a conversation, oldest first, each with only its new text | ✅ |
| `search_emails` | List or search mail. Defaults to Inbox; use `folder: all` or `*` for all mail folders | ✅ |
| `send_email` | Send a new email; `from_mailbox` sends from a shared mailbox (needs Send As) | |
| `reply_email` | Reply and send immediately — to the sender, or to everyone with `reply_all` | |
| `forward_email` | Forward an email and send it immediately | |
| `move_emails` | Move one or more email IDs, with per-item results and new IDs | |
| `copy_emails` | Copy one or more email IDs, with per-item results | |
| `delete_emails` | Delete one or more email IDs, with per-item results (soft-deletes unless `hard_delete`) | |
| `mark_emails` | Set read state, importance or follow-up flag for one or more email IDs | |
| `categorize_emails` | Set, add or remove Outlook categories for one or more email IDs | |
| `list_categories` | List categories with counts and colours from the mailbox master category list; without one, counts categories on recent messages | ✅ |
| `list_folders` | List a tree (default `depth=2`) or pass `name` for all exact, case-insensitive matches (default `depth=10`). Both start at the mailbox root unless you set `parent`. Choose by path and use the ID for other tools. | ✅ |
| `create_folder` | Create a mailbox folder | |
| `rename_folder` | Rename a folder — refuses built-in folders (Inbox, Sent Items, Calendar, ...) | |
| `delete_folder` | Delete a folder and everything in it — refuses built-in folders | |
| `create_draft` | Save a new email to Drafts without sending it | |
| `create_reply_draft` | Create a reply-all draft in the original conversation, with additional recipients, mentions and attachments; does not send | |
| `update_draft` | Update a draft; omitted fields are left unchanged, `attachments` (if given) replaces the whole set | |
| `send_draft` | Submit a draft and confirm its copy in Sent Items | |
| `add_attachment` | Attach a local file to a message, typically a draft — the file must live under `EXCHANGE_ATTACHMENT_ROOT` | |
| `delete_attachment` | Remove one attachment from a message by id | |
| `get_attachment` | Download a file attachment: inline as base64 by default, or written under `EXCHANGE_ATTACHMENT_ROOT` with `save_path` | |

If only a subfolder is shared, use its EWS ID or a path such as `Inbox/Projects`.
Path lookup requires permission to list children at each step. `list_folders`
with `depth > 0` needs access to the mailbox hierarchy even when you specify
`parent="Inbox/Projects"`. Creating, renaming and deleting folders also require
hierarchy access.

For a short digest of mail addressed directly to the mailbox owner, start with
`search_emails` and `{"recipient_role": "to", "preview_chars": 0}`. Leave
`since` and `before` unset to cover any date. Use `preview_chars: 300–500` if
subjects are unclear, then call `get_emails(ids=[...], unique_body=True)` with
only the selected IDs. `recipient_role: "cc"` selects Cc-only mail. These
Exchange delivery flags apply to the mailbox owner and exclude distribution-list
delivery. Browse pages with `limit` and `offset`.

Use `query` for substring search or `aqs` for Advanced Query Syntax. Structured
filters include exact `category` membership, a case-insensitive substring in
the To display names (`to_name`), `importance`, `is_read`, and `flag_status`
(`flagged`, `complete`, or `none`). Use AQS without `query` or any active
structured filter.

Previews use the EWS `unique_body`, convert HTML to plain text, and fall back
to the full text if the unique body is unavailable. The page carries up to
12,000 preview characters. `get_emails` accepts up to 50 IDs and defaults to
plain text without headers. Opt in with `include_html` or `include_headers`.
Text and HTML share a 100,000-character batch budget in input order. Each
message's `truncated` flag indicates a cut by the batch or per-body limit.

`get_thread` returns each message's new text only (`unique_body`, plain text,
full text where the server has none) with no HTML: every reply quotes the ones
before it, and the thread already carries that history. Its bodies share the
same 100,000-character budget, spent newest first, so the oldest bodies are cut
first. Use `get_emails` for a message's full or HTML body.

#### Migrating email and calendar tools

| Previous tool | Replacement | Caller changes |
| --- | --- | --- |
| `list_emails` | `search_emails` | Omit `query` and `aqs`. Replace `include_preview: true` with `preview_chars: 200`. |
| `get_email` | `get_emails` | Pass `ids: [id]` and read `emails` and `failed`. Opt in to `include_html` if needed. |
| `move_email`, `copy_email`, `delete_email`, `mark_email`, `categorize_email` | `move_emails`, `copy_emails`, `delete_emails`, `mark_emails`, `categorize_emails` | Pass `ids: [id]` and read `succeeded` and `failed`. |
| `delete_event` | `delete_events` | Pass `ids: [id]` and read `succeeded` and `failed`. |
| `respond_to_invite` | `respond_to_invites` | Pass `ids: [id]` and read `succeeded` and `failed`. |

`search_emails` now defaults to Inbox. Pass `folder: "all"` for the previous
mailbox-wide scope, or `"*"` as an alias. Use `preview_chars` (0–500) in place
of `include_preview`. AQS cannot be combined with active structured filters.

### Calendar

| Tool | Description | Read-only |
| --- | --- | --- |
| `list_events` | List calendar events in a time range; pass `mailbox` for a colleague's or shared mailbox's default calendar (needs read access to that calendar, not combinable with `calendar_id`). If only free/busy is shared, falls back to the availability service: events then have an empty `id` and carry only time, status, subject and location | ✅ |
| `get_event` | Get a calendar event by id; pass `mailbox` for a colleague's calendar | ✅ |
| `create_event` | Create an event, optionally all-day or recurring; with attendees, invitations go out immediately | |
| `update_event` | Update an event; omitted fields stay unchanged, attendees notified per `send_updates` | |
| `find_free_slots` | Find non-overlapping meeting slots (free/busy checked in cells of up to 15 minutes); attendees without free/busy data are listed in `unknown_attendees` instead of blocking every slot; your own address is not added automatically | ✅ |
| `delete_events` | Delete one or more event IDs, with per-item results | |
| `respond_to_invites` | Respond to one or more invite IDs, with per-item results | |
| `get_my_availability` | Get free/busy slots in a time range, recurring meetings always included; pass `mailbox` for a colleague's calendar. A range with more than 1000 events fails with `response_too_large`: narrow it | ✅ |
| `list_calendars` | List your calendar folders; their ids work as `calendar_id` | ✅ |
| `list_room_lists` | List Room Finder room lists (groups of meeting rooms) | ✅ |
| `list_rooms` | List the meeting rooms in a Room Finder room list | ✅ |

### Contacts

| Tool | Description | Read-only |
| --- | --- | --- |
| `search_contacts` | Search personal contacts and/or the global address list (GAL) | ✅ |
| `get_contact` | Get a contact by id | ✅ |
| `create_contact` | Create a personal contact | |
| `update_contact` | Update a personal contact; omitted fields stay unchanged, `null` clears a field | |
| `delete_contact` | Delete a personal contact | |

## Typical use cases

- Connect Claude Desktop or another MCP client to on-prem Exchange
- Search inbox messages and fetch full email content
- Send or draft emails from AI workflows
- Inspect calendars and create meetings
- Check free/busy windows for scheduling
- Search personal contacts or the Global Address List
- Expose Exchange operations through a controlled MCP boundary instead of direct mailbox scripting

## Security notes

**What the current code does:**

| | |
| --- | --- |
| Scoped connectivity | Connects only to the Exchange/EWS endpoint configured in `EXCHANGE_SERVER` |
| No telemetry | Contains no telemetry, analytics, or third-party data export logic |
| Secrets stay local | Keeps secrets in environment variables / `.env`, ignored by `.gitignore` (`.env`, `.env.*`, while keeping `.env.example`) |
| Clean error payloads | Structured MCP error responses never include raw Exchange exception text, message bodies, attachment contents, or passwords; when Exchange rejected a request, `exchange_code` names the EWS response code (e.g. `ErrorInvalidIdMalformed`) instead; successful tools return only the mailbox data they were asked for |
| Clean logs | `LOG_LEVEL` only controls the app's own `outlook_mcp.*` loggers; `exchangelib`'s SOAP XML loggers — which would otherwise dump full request/response XML, even at `ERROR` level on transport errors — are always force-silenced |
| Clean Docker builds | `.dockerignore` excludes `.env`, tests, caches, and VCS metadata from the build context |

**What you should still be careful with:**

- `EXCHANGE_VERIFY_SSL=false` disables TLS certificate verification — trusted internal/self-signed
  environments only. Prefer `EXCHANGE_CA_BUNDLE`, which keeps verification on.
- `EXCHANGE_AUTH_TYPE=Basic` sends credentials in the clear, so the server refuses to
  start against an `http://` `EXCHANGE_SERVER`; only override with
  `EXCHANGE_ALLOW_INSECURE_BASIC_AUTH=true` for a local/test server you control.
- `get_attachment` with `save_path` writes files to disk, and `send_email`/`reply_email`/`forward_email`/
  `create_draft`/`create_reply_draft`/`update_draft`/`add_attachment` read local files and
  attach their contents to outgoing mail. Combined with untrusted email content, this is a
  plausible path for prompt-injected exfiltration of any file readable by the process.
  Local file access is **refused by default** and only works once
  `EXCHANGE_ATTACHMENT_ROOT` is set to an absolute directory, which then confines both
  attachment paths and `get_attachment`'s `save_path` to that directory tree. Without
  `save_path`, `get_attachment` returns the content inline and touches no local file. Relative paths are resolved
  against that directory, never the server's working directory; symlinks may not lead out
  of it.
- `outlook-ews-mcp-smoke` is privacy-safe by default and prints only masked mailbox info
  plus counts; set `OUTLOOK_MCP_SMOKE_INCLUDE_DATA=true` only if you explicitly want real
  inbox/event data in stdout.
- If you enable file logging with `LOG_FILE`, protect that file with OS permissions.
- If you publish Docker images from CI, protect GitLab/GitHub project access and
  registry permissions.

## Quick start

```bash
git clone https://github.com/viartemev/outlook-ews-mcp
cd outlook-ews-mcp
uv venv
source .venv/bin/activate
uv pip install -e '.[dev]'
cp .env.example .env
outlook-ews-mcp
```

By default the server runs in `stdio` mode. Set `MCP_TRANSPORT=streamable-http` (or the
deprecated `sse`, for clients that don't support Streamable HTTP yet) to start an HTTP
server instead; the endpoint is `/mcp` (`/sse` for SSE). HTTP mode requires
`MCP_HTTP_AUTH_TOKEN`, which clients send as `Authorization: Bearer <token>` — every
request without it gets `401`. The token is a static shared secret, not per-user auth:
anyone holding it gets full access to the mailbox (read, send, delete), so keep TLS
termination (and ideally an IP allowlist) in front of the server when it leaves loopback.

## Configuration

Minimal `.env` to get started — everything else below has a working default:

```dotenv
EXCHANGE_SERVER=https://mail.company.com/EWS/Exchange.asmx
EXCHANGE_USERNAME=DOMAIN\username
EXCHANGE_PASSWORD=secret
EXCHANGE_EMAIL_ADDRESS=user@company.com
EXCHANGE_AUTH_TYPE=NTLM
```

A fully commented copy of every variable lives in [`.env.example`](.env.example).

| Variable | Default | Description |
| --- | --- | --- |
| `EXCHANGE_SERVER` | *(required)* | EWS endpoint URL, e.g. `https://mail.company.com/EWS/Exchange.asmx` |
| `EXCHANGE_USERNAME` | *(required)* | `DOMAIN\username` or a UPN. Exactly one backslash — dotenv does not process escape sequences |
| `EXCHANGE_PASSWORD` | *(required)* | Account password |
| `EXCHANGE_EMAIL_ADDRESS` | unset | SMTP address; set when `EXCHANGE_USERNAME` isn't one |
| `EXCHANGE_AUTH_TYPE` | `NTLM` | `NTLM` or `Basic` |
| `EXCHANGE_ALLOW_INSECURE_BASIC_AUTH` | `false` | Allow `Basic` auth over `http://` — local/test servers only |
| `EXCHANGE_VERIFY_SSL` | `true` | Verify the server's TLS certificate; `false` only for trusted internal/self-signed setups |
| `EXCHANGE_CA_BUNDLE` | unset (OS trust store) | PEM file to verify the server certificate against instead of the OS trust store |
| `EXCHANGE_VERSION` | unset (auto-detected) | Exchange server version, e.g. `EXCHANGE_2016` |
| `EXCHANGE_TIMEZONE_FALLBACK` | `Europe/Moscow` | Used only when Exchange reports an unresolvable GUID timezone id; normal operations use the mailbox's own default timezone |
| `EXCHANGE_TIMEOUT` | `30` | Per-request timeout in seconds (1–300) |
| `EXCHANGE_MAX_RETRY_WAIT_SECONDS` | `90` | Wall-clock retry budget for **read-only** calls when Exchange reports itself busy, not a retry count; `0` disables retries. Writes are never auto-retried |
| `EXCHANGE_IMPERSONATE_AS` | unset | Mailbox to impersonate (requires Exchange impersonation permissions) |
| `EXCHANGE_ATTACHMENT_MAX_SIZE_MB` | `10` | Max size per attachment, enforced on both upload and `get_attachment` download, inline or to disk (1–100) |
| `EXCHANGE_ATTACHMENT_MAX_COUNT` | `10` | Max attachments on a single send/reply/forward/create_draft call (1–100) |
| `EXCHANGE_ATTACHMENT_MAX_TOTAL_SIZE_MB` | `25` | Max combined attachment size on a single call (1–500) |
| `EXCHANGE_ATTACHMENT_ROOT` | unset (disabled) | Directory that confines attachment paths. Unset **refuses** all local file access for `attachments`/`path`/`save_path`; set to an absolute directory to allow paths inside it (relative paths resolve against it) |
| `EXCHANGE_EMAIL_BODY_MAX_CHARS` | `200000` | Default per-body cap for `get_emails` and `get_thread` (1,000–5,000,000); both also apply a 100,000-character batch budget |
| `EXCHANGE_EMAIL_MIME_MAX_SIZE_MB` | `25` | Cap on raw MIME export size before base64 expansion (1–100) |
| `EXCHANGE_SIGNATURE_TEXT` | unset | Appended to outgoing text bodies and replies/forwards. No EWS signature API exists, so this is configuration, not the mailbox's Outlook signature |
| `EXCHANGE_SIGNATURE_HTML` | unset | Appended to outgoing HTML bodies. Same caveat as above; no cross-conversion between the two. Either can be skipped per call with `include_signature: false` |
| `MCP_TRANSPORT` | `stdio` | `stdio`, `streamable-http`, or the deprecated `sse` |
| `MCP_HTTP_HOST` | `127.0.0.1` | Bind host for the HTTP transports |
| `MCP_HTTP_PORT` | `8080` | Bind port for the HTTP transports |
| `MCP_HTTP_AUTH_TOKEN` | — | Required for the HTTP transports: bearer token clients must send (e.g. `openssl rand -hex 32`) |
| `MCP_MAX_CONCURRENCY` | `4` | Concurrent read-only tool calls (1–8); mutating calls always run exclusively. See [Request queue](#request-queue) |
| `MCP_MAX_QUEUE_SIZE` | `20` | Max calls admitted at once, running + waiting (1–1000); beyond that, calls get an immediate `server_busy` error |
| `LOG_LEVEL` | `INFO` | `DEBUG`, `INFO`, `WARNING`, or `ERROR` |
| `LOG_FILE` | unset (stderr) | Log file path (rotated at 10 MB, 3 backups; must not be a directory); protect it with OS permissions if set |

**Behavior notes that aren't tied to a single variable:**

- `list_events` and `find_free_slots` accept a bounded `limit` (default 200, maximum
  1000); event ranges are capped at 366 days and free-slot ranges at 31 days, so broad
  queries can't produce unbounded EWS or MCP responses.
- Listings stay lean by design: email summaries carry the sender but not recipient lists
  (`get_emails` has them), `list_events` returns events without bodies (`get_event` has
  them), and `get_emails` returns RFC-822 headers only with `include_headers: true`.
- Direct sends report `submitted`, not recipient delivery. `send_draft` looks up the
  sent copy and returns its new ID when confirmed; it never echoes the invalidated draft ID.
- Attachment metadata includes `downloadable`; embedded Exchange item attachments have
  `downloadable: false` and can't be downloaded by `get_attachment`.

## Reply drafts, Outlook mentions, and send confirmation

Use `create_reply_draft` to prepare an actual EWS reply for review. It defaults to
`reply_all: true`, keeps the source conversation and reply references, and accepts
`additional_to`, `additional_cc` and `attachments`. Call `send_draft` only after
review. `reply_email` still sends immediately; it also accepts HTML and mentions.

For `send_email`, `create_draft`, `reply_email`, `create_reply_draft` and
`update_draft`, use explicit mention tokens and metadata:

```json
{
  "id": "<source-message-id>",
  "reply_all": true,
  "body": "{{mention:owner}}, please prepare the equipment for collection.",
  "mentions": [
    {"key": "owner", "email": "owner@example.com", "display_name": "Equipment owner"}
  ],
  "additional_cc": ["logistics@example.com"],
  "attachments": ["/configured-attachment-root/collection.xlsx"]
}
```

Mention tokens must appear in body text, not HTML attributes, links, scripts or
styles. The server escapes plain text and display names, generates unique
`OWAAM...` HTML anchors, and writes the `X-Mentions` Internet header through an
EWS extended property. **Both the anchor and header are required** for Outlook's
mention indicator; a literal `@name` or a mailto link alone is insufficient.
Mentioned addresses absent from To/CC are added to To; existing CC recipients
stay in CC. Bodies with mentions use HTML and the configured HTML signature.
This is an Outlook client convention, verified with Exchange 2016 and Legacy
Outlook for Mac; other client/server combinations require their own validation.

For partial updates, omitted fields remain unchanged, explicit `null` clears
nullable fields, and `attachments: []` removes attachments. Supplying mentions
requires a replacement body. Replacing the body without mentions clears old
mention notification metadata. The MCP adapter preserves omission before request
validation, including for contacts and calendar updates.

`send_draft` stamps a unique `submission_id`, calls SendItem exactly once with
the copy destination explicitly set to this account's Sent Items, then polls for
the saved copy. `confirmation_timeout_seconds` defaults to 10, accepts 0–30,
and 0 skips polling. The budget limits polling; a final network request can still
take up to the configured Exchange request timeout.

- `sent_confirmed`: the non-draft copy was found; `id` is its new Exchange ID.
- `submitted`: Exchange accepted SendItem; confirmation was disabled.
- `submitted_unconfirmed`: Exchange accepted SendItem, but the read failed or
  the copy was not visible before the polling budget expired. Do not resend.
- `send_outcome_unknown` error: SendItem failed or its response was lost.
  Do not automatically retry; inspect Sent Items before another attempt.

Results include the actual `sent_copy_mailbox`, `sent_copy_folder` and, when
available, `datetime_sent`. A Sent Items copy confirms submission, not recipient
delivery or refresh of Outlook's local cache. Operators can correlate uncertain
sends using the named String property `OutlookMcpSubmissionId` in property set
`a8b318c0-6eae-4c97-91aa-5ef142043c2b`. Unit tests never send real mail.

## Request queue

Clients issue several tool calls in parallel. Exchange work is blocking, so the server
runs it in worker threads and admits calls through one shared FIFO queue.

- **`MCP_MAX_CONCURRENCY`** (default `4`) sets how many *read-only* calls run at once, so
  an agent asking for an email, the folder list, and the calendar pays the slowest round
  trip instead of the sum. Mutating calls always run exclusively — one at a time, never
  overlapping a read — so read/write races on shared account state can't happen. Callers
  beyond the limit wait their turn, served in arrival order; a waiting mutation blocks
  later reads from overtaking it.
- **`MCP_MAX_QUEUE_SIZE`** (default `20`) caps how many calls can be admitted at once,
  running or waiting. Once that many are already in, further calls get an immediate
  `server_busy` error instead of joining an unbounded queue.
- **The transport stays responsive while work is in flight.** Tools are awaited rather
  than run on the event loop thread, so finished responses go out immediately and pings
  are answered while a long call is still running.
- **There is no per-call timeout, deliberately.** A thread blocked on a socket read
  can't be killed from outside; the runtime can only stop *waiting* for it, which
  abandons the thread along with the EWS session it holds. `exchangelib`'s session pool
  has a hard maximum and hands out sessions in a loop with no give-up path, so leaked
  sessions eventually starve it and every later call blocks forever. A slow call is
  waited out instead, bounded by `EXCHANGE_TIMEOUT` plus
  `EXCHANGE_MAX_RETRY_WAIT_SECONDS`: the account's retry policy is fail-fast, so every
  EWS call raises on its first transient error rather than `exchangelib` retrying it
  forever internally, and the tool registry retries only read-only tools itself, bounded
  by that wall-clock budget. Writes are never auto-retried. Overruns past the expected
  budget are logged.

## Claude Desktop / Claude Code example

GUI clients don't see the virtualenv's `bin` directory, so use the absolute path to the
installed script:

```json
{
  "mcpServers": {
    "outlook": {
      "command": "/path/to/outlook-ews-mcp/.venv/bin/outlook-ews-mcp",
      "env": {
        "EXCHANGE_SERVER": "https://mail.company.com/EWS/Exchange.asmx",
        "EXCHANGE_USERNAME": "DOMAIN\\username",
        "EXCHANGE_PASSWORD": "secret",
        "EXCHANGE_EMAIL_ADDRESS": "user@company.com",
        "EXCHANGE_AUTH_TYPE": "NTLM"
      }
    }
  }
}
```

Claude Code (credentials are read from the repository's `.env`):

```bash
claude mcp add outlook -- sh -c 'cd /path/to/outlook-ews-mcp && exec .venv/bin/outlook-ews-mcp'
```

## Smoke check

After filling in `.env`, run:

```bash
outlook-ews-mcp-smoke
```

Default output is sanitized for safer verification. If you intentionally want sample
mailbox/event data in the output:

```bash
OUTLOOK_MCP_SMOKE_INCLUDE_DATA=true outlook-ews-mcp-smoke
```

## Docker

```bash
docker build -t outlook-ews-mcp .
docker run --rm --env-file .env outlook-ews-mcp
```

Images are published to `ghcr.io/viartemev/outlook-ews-mcp` (linux/amd64 and arm64), tagged `X.Y.Z`, `X.Y`, `X` and `latest` (the newest release), plus
`edge` for the current `main`. Pin an exact `X.Y.Z` in production.

The image runs the `stdio` transport by default. To serve HTTP from a container, bind to
all interfaces (the default `127.0.0.1` is unreachable through a published port) and set
the bearer token; put TLS in front of it:

```bash
docker run --rm --env-file .env \
  -e MCP_TRANSPORT=streamable-http -e MCP_HTTP_HOST=0.0.0.0 \
  -e MCP_HTTP_AUTH_TOKEN="$(openssl rand -hex 32)" \
  -p 127.0.0.1:8080:8080 outlook-ews-mcp
```

## CI/CD

GitHub Actions and GitLab CI both run lint, formatting, type checks, tests, dependency
audit, and package builds, using the `uv` version pinned in `pyproject.toml`.

| | |
| --- | --- |
| GitHub | Additionally pushes a multi-arch (amd64/arm64) Docker image to `ghcr.io/viartemev/outlook-ews-mcp` on `main` (`edge`) and on `vX.Y.Z` tags (`X.Y.Z`, `X.Y`, `X`, `latest`) using the built-in `GITHUB_TOKEN`. |
| GitLab | Additionally builds and pushes a Docker image to the GitLab Container Registry on the default branch and on tags, using the built-in `CI_REGISTRY` / `CI_REGISTRY_USER` / `CI_REGISTRY_PASSWORD` / `CI_REGISTRY_IMAGE` variables. |

Default image tagging behavior:

| Trigger | Tags pushed |
| --- | --- |
| Default branch | `:$CI_COMMIT_SHORT_SHA` and `:latest` |
| Git tag | `:$CI_COMMIT_TAG` |

## Development

```bash
uv sync --extra dev
uv run ruff check .
uv run pytest -q
```

## Project notes

- Each tool is a `ToolSpec` in `tool_specs.py` plus the `ExchangeBackend` method of the
  same name; `ToolRegistry` (`server.py`) is the one place that validates arguments,
  retries read-only calls and maps errors, so auth, transport, retries and error
  handling stay centralized.
- Errors are returned in a structured JSON form suitable for MCP `isError=true` handling.

## Contributing

Bug reports and PRs are welcome — see [CONTRIBUTING.md](CONTRIBUTING.md) for how to set
up a dev environment and run the test suite without a real Exchange server. For
vulnerability reports, see [SECURITY.md](SECURITY.md).

## License

MIT — see [LICENSE](LICENSE).
