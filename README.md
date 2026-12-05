# outlook-cli

A lightweight CLI wrapper for the **Microsoft Graph v1.0 Outlook Mail API** —
read, search, send, reply, forward, draft, organize, and handle attachments
from the shell or from an agent.

Built so an AI agent can do everything email-related through a Microsoft
account without a browser.

---

## Quick start

```bash
pnpm install && pnpm build

# one-time: register an Azure app and export its client id (see SETUP.md)
export GRAPH_CLIENT_ID=<application-client-id>

outlook auth login      # device-code sign-in, ~30 seconds
outlook me              # confirm which mailbox you are on
outlook list            # newest inbox messages
```

**First time?** Read [SETUP.md](./SETUP.md). The Azure app registration is the
only step that cannot be automated, and it takes about three minutes.

---

## Safety model

Email is irreversible and reaches other people. Six deliberate guardrails:

**1. `--dry-run` on every mutating command.** Prints the exact HTTP request that
would be issued, then exits without touching the network. The short-circuit
lives in one shared chokepoint (`guardMutation`), not in each command, so no
command can forget it.

```bash
outlook send --to a@example.com --subject "Test" --body "Hi" --dry-run
```
```
DRY RUN — nothing was sent. The request below is what would go out:

POST https://graph.microsoft.com/v1.0/me/sendMail
Content-Type: application/json

{
  "message": { "subject": "Test", ... },
  "saveToSentItems": true
}
```

**2. `delete` is recoverable; `purge` is not and is gated.** `outlook delete`
*moves* the message to Deleted Items, where you can get it back. Microsoft's
documentation never states whether a raw `DELETE` is recoverable, so that path
is exposed separately as `outlook purge` and refuses to run without `--yes`.

**3. Sends are never retried.** `sendMail`, `reply`, `replyAll`, `forward` and
draft-send carry no idempotency guarantee — an automatic retry after a network
timeout can deliver the message twice. The HTTP layer retries idempotent verbs
(GET/DELETE/PATCH) on throttling, and deliberately does not retry POST.

**4. Unknown flags are rejected, not ignored.** A misspelled flag is a hard
error before anything runs. This matters more than it sounds: with a
permissive parser, `--dryrun` is silently ignored, `dryRun` stays false, and
"show me what would be sent" becomes "send it now." Every command declares its
accepted flags in `src/flagSpec.ts`, and a test asserts no command can be
registered without an entry.

```bash
outlook send --to a@example.com --subject "Test" --body "Hi" --dryrun
```
```
Unknown flag for 'send': --dryrun
Did you mean --dry-run?
```

**5. Confirmation flags cannot be faked.** `--yes` accepts only explicit
boolean spellings. `--yes=false`, `--yes=0` and `--no-yes` all mean *no* — a
user typing `--yes=false` to decline a permanent delete gets a refusal, not a
deletion.

**6. Least privilege is available.** `outlook auth login --readonly` requests
`Mail.Read` instead of `Mail.ReadWrite` and drops `Mail.Send` entirely, so the
**access** token this session carries cannot send, delete, or modify mail. The
mode is recorded with the token and survives refreshes, and any mutating
command fails fast against a read-only session. Recommended whenever an agent
only needs to read.

It narrows the blast radius; it is not a substitute for protecting the token
file. The local read-only gate reads `mode` from that same file, and the cached
refresh token is only as narrow as the consent your tenant has already recorded
for this client — so someone holding the file can edit the mode back. Treat
`--readonly` as reducing what a leaked token is worth, not as sealing it.

```bash
outlook auth login --readonly
outlook send --to a@example.com --subject S --body B
# This session was signed in with --readonly, so it cannot POST .../sendMail.
```

Credentialed requests are additionally pinned to HTTPS on the Graph host, so a
malformed or hostile `@odata.nextLink` cannot redirect your bearer token to
another server. See [docs/security-review-2026-08-07.md](./docs/security-review-2026-08-07.md)
for the full audit and the two items deliberately left open.

---

## Restricted agent mode

An unattended agent that only files mail should not be able to send, edit
rules, or move messages anywhere it likes. Two opt-in controls narrow what the
CLI will do for it. With neither set, behavior is unchanged.

**1. A scoped token in its own cache.** `--scopes` requests exactly the listed
scopes (`offline_access` is added if missing) and records that set with the
token; `auth refresh` re-requests the same set rather than the default list, so
the grant never widens. `GRAPH_TOKEN_CACHE` keeps it apart from your main
login.

```bash
export GRAPH_TOKEN_CACHE=~/.afk/state/outlook/agent-token.json
outlook auth login --scopes Mail.ReadWrite
outlook auth status --json   # "grantScopes": ["offline_access", "Mail.ReadWrite"]
```

**2. A mutation policy.** `OUTLOOK_POLICY=<path>` points at a JSON file that
every mutating request is checked against, inside the same `guardMutation`
chokepoint that implements `--dry-run`. Reads are never affected.

```json
{
  "$comment": "mail-filing agent: two destinations, nothing else",
  "allowCommands": ["move", "mark-read"],
  "move": {
    "allowedDestinations": ["AAMkAGI2...ReviewFolderId", "archive"],
    "denySenders": {
      "file": "protected_senders.json",
      "maxAgeHours": 48,
      "destinations": ["AAMkAGI2...ReviewFolderId"]
    }
  }
}
```

| Key | Effect |
|---|---|
| `allowCommands` | Mutating commands that may run. `"draft create"` allows one subcommand; `"draft"` allows them all. Anything else (send, reply, rules create, purge) is refused. |
| `move.allowedDestinations` | Folder ids or well-known names a move (including `delete`, which moves to `deleteditems`) may target. Well-known names match case-insensitively; ids match exactly, so list the form the agent will pass. |
| `move.denySenders` | Before a move into one of `destinations`, the CLI fetches the message's `from` (`GET /me/messages/{id}?$select=from`) and refuses if that address is in `file` (relative to the policy file): a JSON array of addresses, or `{"addresses": [...], "built_at": "<ISO time>"}`. |

It fails closed. A missing, unparseable or misspelled policy file (unknown keys
are errors) refuses every mutation. A deny list that is missing, unparseable,
or older than `maxAgeHours` (by `built_at`, else file mtime) refuses moves to
its destinations. A message with no sender address is refused for those
destinations, and so is a message id that would change the request path
(`../`, `%2e%2e`, backslashes).

Refusals exit with code **4** and, under `--json`, print
`{"error": {"code": "PolicyRefused", "rule": "...", "message": "..."}}` to
stdout. `--dry-run` still prints the request without any network call and adds
the policy's verdict; the deny-list sender lookup is a network call, so a dry
run reports it as skipped.

```bash
export OUTLOOK_POLICY=~/.afk/config/agent-policy.json
outlook send --to a@example.com --subject S --body B
# Refused by mutation policy (allowCommands): 'send' is not in allowCommands   (exit 4)
outlook move <id> --folder inbox --dry-run
# ...request...
# Policy (/home/me/.afk/config/agent-policy.json): would REFUSE (move.allowedDestinations): ...
```

The policy is a guard inside the CLI, not an operating-system boundary. A
process that can run its own code as your user can read the token cache and
call Graph directly, or unset the variable. Pair it with a scoped token (a
`Mail.ReadWrite`-only token cannot send mail or edit inbox rules even outside
the CLI), and keep the policy and deny list files out of the agent's write
reach.

---

## Commands

### Auth
| Command | Purpose |
|---|---|
| `outlook auth login` | Device-code sign-in (`--readonly`, or `--scopes a,b` for an exact scope set) |
| `outlook auth status` | Signed-in identity and token expiry (token never printed) |
| `outlook auth refresh` | Force a token refresh |
| `outlook auth logout` | Delete the cached token |
| `outlook auth list` | Every account with a token cache, who it is signed in as, and which is active |

#### Multiple accounts

Each account has its own token cache, so you can sign in to a work and a
personal mailbox side by side and pick one per command with `--account`:

```bash
outlook auth login                     # the "default" account (existing installs)
outlook auth login --account work      # a second mailbox
outlook auth list
# * default  me@outlook.com  full
#   work     me@contoso.com  full

outlook list --account work            # read the work inbox
export OUTLOOK_ACCOUNT=work            # or make it this shell's default
```

Selection order: `--account`, then `OUTLOOK_ACCOUNT`, then `GRAPH_TOKEN_CACHE`,
then `default`. The `default` account is `~/.afk/state/outlook/token.json`, so a
single-account install keeps working with no migration; every other name is
stored at `~/.afk/state/outlook/accounts/<name>.json`. Names are 1-64
characters of letters, digits, `.`, `_`, `@` or `-` (an email address works),
case-insensitive. Every `auth` subcommand acts on the selected account and,
when one was chosen, names it in its output (`--json` always includes
`accountName`).

Naming an account while `GRAPH_TOKEN_CACHE` is also set is refused (exit 2):
both choose the cache file, and silently letting `--account` win would let a
process pinned to a narrow token (see "Restricted agent mode") step into a
full-grant one. All accounts share one Azure app registration; with
`GRAPH_TENANT_ID=common` it signs in both personal and work/school accounts.

A plain `outlook auth login` requests `offline_access`, `User.Read`,
`Mail.ReadWrite`, `Mail.Send`, `MailboxSettings.ReadWrite`, `Contacts.Read`,
`Calendars.Read`, `Files.Read.All` and `Sites.Read.All`. The last three are
read-only and let the same token read calendar events and search or download
OneDrive/SharePoint files through Graph. `Files.Read.All` and `Sites.Read.All`
are delegated permissions that need **admin consent** in the Azure app
registration on work/school tenants; `Calendars.Read` does not. See
[SETUP.md](./SETUP.md#admin-consent-for-filesreadall-and-sitesreadall).
`--readonly` keeps its smaller mail-only set.

### Reading
| Command | Purpose |
|---|---|
| `outlook me` | Your profile and primary address |
| `outlook list [--folder <name\|id>] [--unread] [--all] [--limit N]` | List messages |
| `outlook get <messageId> [--html]` | Full message, plain text by default |
| `outlook search <kql> [--folder <name\|id>] [--limit N]` | KQL search across the mailbox |
| `outlook folders list` | Mail folders with unread/total counts |
| `outlook attachments list <messageId>` | Attachments on a message |
| `outlook attachments download <messageId> <attachmentId> --out <path> [--force]` | Save an attachment |
| `outlook attachments export --out <dir> [--folder <name\|id>] [--skip-folder <a,b>] [--since <date>] [--before <date>] [--include-inline] [--max-messages N] [--max-consecutive-failures N]` | Export every attachment in the mailbox, resumably (see below) |

Folder arguments accept the well-known names — `inbox`, `drafts`, `sentitems`,
`deleteditems`, `archive`, `junkemail`, and others — or a raw folder id.

### Bulk attachment export

```bash
outlook attachments export --out D:\mail-attachments --skip-folder junkemail,deleteditems
```

One process walks every mail folder recursively (or only `--folder <name|id>`
and its descendants), pages through messages with `hasAttachments eq true`
(narrowed by `--since`/`--before`, ISO dates, `ge`/`lt` on `receivedDateTime`),
lists each message's attachment **metadata only** and streams each file from
`/attachments/{id}/$value` straight to disk with a SHA-256, never holding a
whole file in memory. Every Graph call is a GET, so it runs unchanged under an
`OUTLOOK_POLICY` of `{"allowCommands": []}` and with a `--readonly` sign-in.

- **Layout:** `<out>/<YYYY>/<YYYY-MM-DD>_L<key>/<name>`, where the date is the
  message's `receivedDateTime` in UTC (`<out>/undated/L<key>/` when missing)
  and `<key>` is the first 10 hex of sha256(message id). Names go through the
  same sanitizer as `download` (path traversal, `CON`/`NUL`, `:` and other
  Windows hazards; Unicode bidi controls such as U+202E are stripped so
  `invoice\u202Efdp.exe` cannot display as `invoiceexe.pdf`). Same-name attachments get ` (2)`, ` (3)` suffixes. Full
  paths are kept at or under 240 characters, and each file name at or under 255
  bytes of UTF-8 (the macOS/Linux limit; long CJK or emoji names), by shortening
  the name on a character boundary and keeping the extension; the original
  name is always in the manifest.
- **Kinds:** file attachments are saved; attached emails/events/contacts
  (`attached-item`) are saved as `.vcf` / `.ics` when the body starts with
  `BEGIN:VCARD` / `BEGIN:VCALENDAR`, else by the download's Content-Type, else
  `.eml`; cloud links (`link`) are recorded, never
  fetched; inline images (`inline-image`, e.g. signature logos) are skipped
  unless `--include-inline`. Inline non-images are saved.
- **Never overwrites** and has no `--force` (or `--all`): each file is written
  to a temp name in its directory and placed with a hard link (or, where links
  are unsupported, a same-directory rename after an existence check, under the
  run lock — never a copy, so no partial file ever appears at a final name),
  which fails rather than replace an existing file; an existing name gets the
  next free suffix. Before placing, the chosen final name is recorded in
  `.export-state/placements.jsonl`; the next run resolves any pending record
  first, adopting the file if it holds the bytes that run downloaded (by the
  recorded SHA-256, not by downloading again). An unrecorded byte-identical
  file that no attachment owns is still adopted instead of duplicated.
- **Mark-of-the-Web:** on Windows every saved file gets a `:Zone.Identifier`
  stream (`ZoneId=3`, Internet), so SmartScreen and Office Protected View
  treat it as downloaded. The tag is written on the temp file before it is
  placed (the hard link shares the stream, a rename carries it), so a file is
  never visible at its final name untagged, even after a kill. Best effort:
  silently skipped on volumes without alternate data streams (FAT32/exFAT,
  many network shares); a failure to tag never fails the attachment.
- **Run lock:** `<out>/.export-state/run.lock` holds pid, hostname, start
  time and a per-run token; its modification time is a heartbeat the holder
  refreshes every 60 s. A second run against the same `--out` while the first
  is alive aborts at once (exit 1, "another attachments export is already
  running") and touches nothing. A lock with no heartbeat for 10 minutes is
  stale and taken over automatically whatever its pid or host (so a reused pid
  or a vanished host cannot block restarts forever); a same-host lock whose
  pid is dead is taken over at once; an unreadable lock (antivirus) is only
  taken over once stale. A lock whose status cannot be read at all (stat
  fails with EACCES, EIO, ...) stops the run at once (exit 1, reason
  `local write failed (lock): cannot read the run lock's status (<code>)`
  with the lock path), since its age is unknown. Takeover is atomic (the stale lock is moved aside and
  checked before it is discarded), so at most one starter proceeds. Release
  removes the lock only if it still carries this run's token. A run that finds
  its lock removed or taken over stops (exit 1, reason "the run lock was taken
  over ..." / "was removed") instead of writing beside the new owner. A run
  suspended for over 10 minutes (laptop sleep) can lose its lock this way;
  rerun to resume.
- **One mailbox per `--out`:** after taking the lock each run reads the
  Inbox id (`GET /me/mailFolders/inbox?$select=id`). The first run records it
  with the account label in `<out>/.export-state/mailbox.json` (a state
  directory from before this record adopts the current mailbox); a later run
  whose Inbox id differs aborts before touching the manifest or downloading
  (exit 1, reason naming the recorded and current account and inbox id). A
  failed lookup aborts too (exit 3 on authentication, otherwise exit 1, "could
  not identify the mailbox"). `--dry-run` neither checks nor writes it.
- **Manifest:** `<out>/attachments-live.csv`, append-only, RFC 4180, header
  once. Columns: `folder,message_id,message_key,internet_message_id,received,from,subject,attachment_id,name,kind,content_type,size,sha256,path,status,error`.
  `status` is `saved`, `skipped-inline`, `skipped-link` or `failed`; `path` is
  relative to `<out>`; `size` is bytes written for saved rows, else Graph's
  reported size. A retried attachment gets a new row, so one attachment can
  appear as `failed` and later `saved`. **Formula neutralization:** subjects,
  senders and names are attacker-controlled and the file is meant for Excel,
  so any cell starting with `=`, `+`, `-`, `@`, tab or CR is prefixed with a
  single quote `'`. Strip it if you need the raw value.
- **Resume:** rerun the same command. State lives in `<out>/.export-state/`:
  messages whose attachments all ended `saved` or skipped are skipped with no
  attachment calls; a message with a failed attachment is retried, but its
  already-saved attachments are not downloaded again. Temp files left by a
  killed run are removed. Each attachment is recorded manifest row first, state
  record second; a `saved` row whose state record was lost to a kill is adopted
  on the next run (if its file exists), and a torn last line in the manifest or
  either state file is cut off before appending (the manifest is read as a
  stream, never whole, and accepts LF or
  CRLF record ends, and its repair also waits out an Excel lock). A rerun therefore converges
  to one file and one `saved` row per attachment. A rerun over a finished
  mailbox saves nothing and says "Nothing new to save." — printed only when
  the run is `complete`.
- **Failures:** one attachment failing to download (network, Graph 403/404/429
  after retries, a body cut off mid-stream) is recorded (`failed` + error) and
  the run continues; a folder that cannot be listed is reported. Aborts (summary
  printed, `aborted.reason` set): authentication failure (exit 3); any local
  filesystem error — manifest, state, directory, temp file, placement, disk
  full — at once (exit 1, reason `local write failed (...)`);
  `--max-consecutive-failures` (default 25) failures in a row (exit 1; any
  saved/skipped/already-saved attachment resets the streak; only failures new
  to this run count: an attachment that already has a `failed` row from an
  earlier run, or an attachment listing that fails for a message an earlier
  run already attempted, is still recorded and counted in `failed` but does
  not extend the streak, so the same failing attachments cannot abort every
  rerun at the same place); no folder readable
  at all (exit 1, `could not read any folder`); a `--skip-folder` entry that
  does not resolve (exit 1, before anything is exported); the run lock held,
  or lost mid-run (exit 1). `--skip-folder` or `--folder` with no value
  (including `--skip-folder=` or an empty variable) is a usage error (exit 2). If the manifest is locked by Excel (EBUSY / sharing violation) the
  run waits up to 10 minutes for it to be closed, then aborts. A file name the
  filesystem still rejects as too long (ENAMETOOLONG) fails only that
  attachment (`failed` row), not the run.
- **Exit codes:** 0 = finished (check `complete`), 1 = aborted, 2 = usage, 3 =
  authentication. A finished run with failed attachments, unreadable folders or
  a `--max-messages` cap still exits 0 but with `complete: false`.
- **Output:** on stderr, a progress line every 50 messages, one line per failed
  attachment (`export: failed attachment in message <key>: <error>`, no subject
  or file name) and one per unreadable folder. The summary on stdout (`--json`
  for machine use): `complete` (true only if nothing failed anywhere, not
  aborted and not capped), `capped`, folders walked/failed, messages seen/already
  done/processed, attachments saved/already saved/skipped/failed, bytes saved,
  `aborted`. An incomplete run prints `Incomplete: N attachment(s) failed, M
  folder(s) could not be read`.
- `--dry-run` walks the folders and prints how many messages with attachments
  each holds; it writes nothing, not even `--out`. Its summary carries
  `aborted` (null, or `{reason}` when it aborts — the summary is still printed
  before the non-zero exit). `--max-messages N` caps messages processed in one
  run, for test slices; messages an earlier run already attempted (they have a
  manifest row, e.g. a failed attachment) do not count toward N, so reruns
  always reach new messages.
- **Not visited:** Graph's `hasAttachments` is `false` for a message whose only
  attachments are inline, so such messages (typically just signature images)
  are never listed. `--include-inline` only affects inline images on messages
  that also carry a regular attachment. Hidden folders are not walked (the
  folder listing does not pass `includeHiddenFolders`).
- **Residual risks:** a dead run's lock (reused pid, other host) blocks
  restarts for up to 10 minutes after its last heartbeat; Mark-of-the-Web is
  skipped silently on non-NTFS targets; the file a placement record names is
  adopted only if it still holds the recorded bytes — one replaced in between
  is left alone and the attachment is saved again under a ` (2)` name;
  a `failed` row stays in the manifest after a later `saved` row for the same
  attachment.

### Sending
| Command | Purpose |
|---|---|
| `outlook send --to <addr> --subject <s> [--body <text> \| --body-file <path>] [--cc] [--bcc] [--html] [--attach <path>...] [--signature <path> \| --no-signature] [--no-save-sent]` | Send a message |
| `outlook reply <messageId> --body <text>` | Reply to the sender |
| `outlook reply-all <messageId> --body <text>` | Reply to everyone |
| `outlook forward <messageId> --to <addr> [--body <text>]` | Forward |

`--to`, `--cc`, `--bcc` and `--attach` are repeatable, and address flags also
accept comma-separated lists.

### Signatures

Microsoft Graph never adds your Outlook signature to mail sent through the API,
so the CLI appends one itself. Point it at a file once:

```bash
echo 'OUTLOOK_SIGNATURE_FILE=/Users/you/.config/outlook/signature.txt' >> ~/.afk/config/afk.env
echo 'OUTLOOK_SIGNATURE_HTML_FILE=/Users/you/.config/outlook/signature.html' >> ~/.afk/config/afk.env  # optional
```

- **On by default once configured** for `send`, `draft create`, `reply`,
  `reply-all` and `forward`. `--no-signature` skips it for one message;
  `--signature <path>` uses a different file (`.html`/`.htm` = HTML).
- **Plain-text bodies** get the RFC 3676 `-- ` delimiter and the text signature.
  **HTML bodies** (`--html`) get the HTML signature, or the text one escaped.
  An HTML-only setup with a plain-text body is an error, not a silent skip.
- **Replies and forwards** use Graph's one-shot `comment` when only a text signature is configured. With an HTML signature they create a draft reply, patch in your text and the signature above the quoted original, then send it (three Graph calls instead of one). If the patch or send step fails, the draft is deleted; if the delete also fails, the error message tells you to run `outlook draft list` to find and remove it. `--dry-run` shows all three requests, and on success `--json` includes `draftId`.
- **No `--body`:** a reply, reply-all or forward without `--body` still sends the signature on its own, as Outlook does when you sign an empty reply.
- **`draft update` never adds one** (it would duplicate the create-time copy).
- **Visible, never silent:** `--dry-run` shows the appended text and `--json`
  reports `signatureApplied`. An unreadable signature file is a hard error.
- `~/.afk/config/afk.env` is shared by every afk agent on the machine, so any
  agent sending through this CLI will sign as you. Export the variable per
  shell instead if that is not what you want.
- **HTML signature files are trusted and inserted verbatim** (no sanitisation).
  Treat them like the token cache: restrict write access to the file owner
  (`chmod 600 ~/sig.html`). Do not point the variable at world-writable paths.

### Drafts
| Command | Purpose |
|---|---|
| `outlook draft list` | List drafts |
| `outlook draft create --subject <s> [--to ...] [--body ...] [--attach ...]` | Create a draft |
| `outlook draft update <draftId> [--subject] [--body] [--to]` | Edit a draft |
| `outlook draft send <draftId>` | Send an existing draft |

Drafts are the safest way to send: compose, inspect, then send as a separate act.

### Organizing
| Command | Purpose |
|---|---|
| `outlook delete <messageId>` | Move to Deleted Items (**recoverable**) |
| `outlook purge <messageId> --yes` | Hard delete (**may be unrecoverable**) |
| `outlook move <messageId> --folder <name\|id>` | Move to a folder |
| `outlook mark-read <messageId>` / `mark-unread` | Set read state |
| `outlook flag <messageId>` / `unflag` | Set follow-up flag |
| `outlook folders create --name <text>` | Create a folder (Graph creates at root only) |

### Global flags
| Flag | Effect |
|---|---|
| `--account <name>` | Use this named account's token cache (see "Multiple accounts") |
| `--json` | Machine-readable output on every command |
| `--dry-run` | Render the request, send nothing (mutating commands) |
| `--help` / `-h` | Usage for the command |

Pagination flags are **not** global — each command declares its own flags and
rejects anything else (see "Unknown flags fail closed" above). `--all` is
accepted by `list`, `search`, `folders`, `draft`, and `attachments download`; `--limit N`
by `list`, `search`, and `draft`. The authoritative list is `COMMAND_FLAGS` in
[`src/flagSpec.ts`](./src/flagSpec.ts), and `outlook <command> --help` prints it.

---

## Notes and limits

- **Attachments are inline only, under 3 MB.** Larger files need a Graph upload
  session, which is not implemented; the CLI fails loudly with the actual file
  size rather than truncating.
- **Message ids change when a message moves between folders.** All reads send
  `Prefer: IdType="ImmutableId"` so stored ids stay stable, but an id captured
  before a `move` should not be reused after it.
- **`$search` and `$orderby` are not combined.** Microsoft's docs do not confirm
  that pairing for messages, so `search` omits ordering rather than emitting a
  request that may be rejected.
- **`$orderby` must agree with `$filter`.** Graph returns `InefficientFilter`
  when ordering references properties the filter does not; the CLI surfaces that
  with an explanation.

## Development

```bash
pnpm test          # file-size gate + vitest
pnpm typecheck     # tsc --noEmit
pnpm build         # tsup -> dist/cli.js
pnpm test:coverage
```

Tests never touch the network and never send mail: the HTTP layer is injected,
and command tests run against a real client whose `fetch` throws, so any
unguarded network call fails the suite instead of quietly passing.

**No source file may exceed 350 lines** — enforced by
`scripts/check-file-size.sh`, wired into `pnpm test`. At the ceiling, extract a
concern into a new file rather than compressing an existing one.

API reference notes gathered during the build live in `docs/`.
