# Design — claude-channel-teams (Phase 1)

> Reviewer-facing document. Read [`research-notes.md`](research-notes.md)
> first if the Telegram / Discord / channels-reference material isn't fresh.
> Open questions are collected in [Section F](#f-open-questions) — those
> are the ones requiring an explicit decision before Phase 2 begins.

---

## A. Architecture overview

### Components

```
              ┌──────────────────────────────────────────┐
              │      Microsoft Teams client (any)        │
              │     (mobile / desktop / web — DM bot)    │
              └──────────────────┬───────────────────────┘
                                 │ user types
                                 ▼
              ┌──────────────────────────────────────────┐
              │   Microsoft Teams service (Microsoft)    │
              │   Resolves @<bot-handle> → bot resource  │
              └──────────────────┬───────────────────────┘
                                 │ Activity payload
                                 ▼
              ┌──────────────────────────────────────────┐
              │       Azure Bot Service / Bot            │
              │       Framework Connector                │
              │  Signs payload with bearer JWT, POSTs    │
              │  to the configured messaging endpoint    │
              └──────────────────┬───────────────────────┘
                                 │ HTTPS POST  (Bearer JWT)
                                 ▼
              ┌──────────────────────────────────────────┐
              │   Operator's reverse proxy / tunnel      │
              │ (Caddy / nginx / Cloudflare Tunnel /     │
              │  Azure App Gateway — operator's choice)  │
              └──────────────────┬───────────────────────┘
                                 │ HTTP   (loopback only)
                                 ▼
              ┌──────────────────────────────────────────┐
              │      claude-channel-teams plugin         │
              │  ┌────────────────────────────────────┐  │
              │  │  Restify / Bun.serve on 127.0.0.1  │  │
              │  └────────────────┬───────────────────┘  │
              │                   ▼                      │
              │  ┌────────────────────────────────────┐  │
              │  │ CloudAdapter — JWT + tenant check  │  │
              │  └────────────────┬───────────────────┘  │
              │                   ▼                      │
              │  ┌────────────────────────────────────┐  │
              │  │ gate(): aadObjectId allowlist      │  │
              │  │   → drop / pair / deliver          │  │
              │  └────────────────┬───────────────────┘  │
              │                   ▼                      │
              │  ┌────────────────────────────────────┐  │
              │  │ MCP notification over stdio        │  │
              │  └────────────────┬───────────────────┘  │
              └───────────────────┼──────────────────────┘
                                  │ notifications/claude/channel
                                  ▼
              ┌──────────────────────────────────────────┐
              │            Claude Code session           │
              │   Reads <channel> tag, does the work,    │
              │   calls reply tool → back up the stack   │
              └──────────────────────────────────────────┘
```

### Process model

- Claude Code spawns the plugin as a subprocess (stdio MCP) when the user
  passes `--channels plugin:teams@<marketplace>`. Lifetime == Claude Code
  session.
- The plugin opens an HTTPS-bound listener on a local loopback port. It
  does **not** terminate TLS, manage certificates, or publish DNS. That is
  the operator's responsibility — see [`docs/azure-setup.md`](azure-setup.md)
  for the deployment shapes we document.
- Recommendation: a small persistent reverse proxy (Caddy is the simplest
  config) that terminates TLS using the operator's hostname and forwards to
  `127.0.0.1:3979`. For dev work, a tunnel (Cloudflare Tunnel, ngrok) is
  documented as an alternative.
- Why no built-in TLS listener: TLS termination drags in certificate
  lifecycle (ACME, renewal, file permissions on the private key). Out of
  scope for a per-user plugin. We do document the systemd unit for the
  reverse proxy as an example.

### Stdio split

- **stdout** → MCP transport. Nothing else writes there.
- **stderr** → audit log (delivered + dropped activities, errors, startup
  notice). Inherited from the parent — Claude Code surfaces it in
  `~/.claude/debug/<session-id>.txt`.

---

## B. Configuration model

### Environment variables

All loaded from `~/.claude/channels/teams/.env` at boot, with real
environment winning. `.env` is chmod-0600 on every load.

| Var | Required | Default | Notes |
| --- | --- | --- | --- |
| `TEAMS_BOT_APP_ID` | Yes | — | App (client) ID of the Entra ID app backing the bot. GUID. |
| `TEAMS_BOT_APP_PASSWORD` | Yes | — | Client secret. Treat as a high-value credential. |
| `TEAMS_BOT_APP_TYPE` | Yes | `SingleTenant` | One of `SingleTenant`, `MultiTenant`, `UserAssignedMSI`. |
| `TEAMS_BOT_TENANT_ID` | When SingleTenant | — | Tenant GUID. |
| `TEAMS_PLUGIN_BIND_HOST` | No | `127.0.0.1` | Loopback by default. |
| `TEAMS_PLUGIN_PORT` | No | `3979` | Standard Bot Framework default. |
| `TEAMS_BOT_ENDPOINT_URL` | No (recommended) | none | Public HTTPS URL on the Azure Bot resource. Diagnostics + status output, and the base of `send_file` download links (origin + `/files`); without it `send_file` is disabled. |
| `TEAMS_PROACTIVE_CHANNELS` | No | empty | Comma-separated channel ids (no `;messageid=`, no wildcard) where the `post_to_channel` tool may open a new top-level post. The route is learned from an allowlisted user's message in the channel and kept in `channel-refs.json` (0600) in the state dir. |
| `TEAMS_FILES_BASE_URL` | No | origin of `TEAMS_BOT_ENDPOINT_URL` + `/files` | Override for the `send_file` download-link base. https only. |
| `TEAMS_UNMENTIONED_CONVERSATIONS` | No | empty | Comma-separated shared conversation ids (without `;messageid=`) or `*`, where allowlisted senders' messages are delivered without an @mention. Non-allowlisted senders are not paired from unmentioned messages. |
| `TEAMS_CHANNEL_ATTACHMENTS` | No | off | `1` or `true` enables channel / group-chat shared-file downloads through Microsoft Graph — see [docs/azure-setup.md](azure-setup.md) for the permissions it needs. |
| `TEAMS_MEETING_EVENTS` | No | off | `1` or `true` delivers meeting start / end events — see [docs/meeting-events.md](meeting-events.md). |
| `TEAMS_MEETING_CONVERSATIONS` | No | empty | Comma-separated conversation ids (without `;messageid=`, no wildcard) whose meeting events are delivered. Empty delivers none. |
| `TEAMS_INBOUND_DEBOUNCE_MS` | No | `0` (off) | Inbound debounce window in milliseconds (recommended `1500`) — see [Inbound debounce (opt-in)](#inbound-debounce-opt-in). A whole number, capped at 10000; anything else turns debouncing off with one stderr line. |
| `TEAMS_PLUGIN_TZ` | No | host time zone | IANA zone for the received-files date folder and the HHMM time prefix. Before this setting it was always `Europe/London`; set that to keep the old filing. An unknown zone logs one stderr line and uses the host zone. |
| `TEAMS_UNMENTIONED_FILTER_CMD` | No | none | Absolute path of an executable that decides, for each unmentioned message that would be delivered, whether it is for the bot. It gets one JSON line on stdin (`text`, `fromName`, `conversationId`, `conversationType`, `botName`); exit 0 delivers, exit 1 holds the message back, anything else (or the timeout) delivers and logs the reason. A held message is not delivered: the next delivered message in the same conversation carries it as context, oldest first. Held messages live in memory only; a restart drops them. A relative path is logged and the filter stays off. The filter runs with a minimal environment (`PATH`, `HOME`, `LANG`, `TMPDIR`, plus `TEAMS_UNMENTIONED_FILTER_ENV`), never the plugin's own, which holds the bot password. |
| `TEAMS_UNMENTIONED_FILTER_ENV` | No | none | Comma-separated names of further variables the filter gets from the plugin's environment, for example the key of the model it asks. Only the named ones pass; everything else in `.env` stays out. |
| `TEAMS_UNMENTIONED_FILTER_TIMEOUT_MS` | No | `10000` | How long the filter may take per message; then the filter process is killed (only that process: a filter that starts other processes should `exec` the last one or clean up after itself) and the message is delivered. Positive integer, at most 2147483647. |
| `TEAMS_UNMENTIONED_HISTORY_LIMIT` | No | `20` | Held messages kept per conversation (the oldest drops out). At most 200 conversations and 1000 characters per message are kept. Positive integer. |
| `TEAMS_STATE_DIR` | No | `~/.claude/channels/teams` | For multi-instance setups. |
| `TEAMS_ACCESS_MODE` | No | — | `static` pins access at boot, disables pairing. |

### User-data directory

```
~/.claude/channels/teams/
├── .env                      # credentials (mode 0600)
├── access.json               # allowlist + pending pairings (mode 0600)
├── approved/                 # drop dir — terminal-side approvals land here
│   └── <aadObjectId>         #   file contents = serialised ConversationReference
└── inbox/                    # downloaded attachments, if/when implemented
```

Location matches the official channels' convention
(`~/.claude/channels/<name>/`). The plugin discovers this by reading
`HOME` — Claude Code itself doesn't pass a "plugin data dir" through the
MCP wire. Telegram's source confirms this: `homedir()` + path join, no
helper from the SDK.

Conversation references are kept in `<state dir>/conversation-refs.json`
(mode 0600) so replies, the permission relay and proactive posts survive a
restart. They are re-checked against the allowlist on load, entries whose
service host is not the Teams one (`smba.*.trafficmanager.net` over https) are
dropped, and at most 1000 are kept (most recently seen).

### `~/.claude/settings.json` snippet (operator-side)

```jsonc
{
  // Master switch. Required on Team/Enterprise plans (admins set it).
  // Pro/Max users without an org skip this check entirely.
  "channelsEnabled": true,

  // Optional: limit which plugins can act as channels. Omit to use the
  // Anthropic default allowlist (which this plugin isn't on, yet).
  "allowedChannelPlugins": [
    { "marketplace": "<your-marketplace>", "plugin": "teams" }
  ]
}
```

Until this plugin is on Anthropic's approved allowlist, individual
operators on Pro/Max launch with
`--dangerously-load-development-channels plugin:teams@<marketplace>`. See
[`docs/installation.md`](installation.md).

---

## C. Pairing flow

Mirrors the Telegram model. Differences are noted inline.

The permission prompt goes only to the most recent 1:1 chat with an allowlisted sender, never to a team channel or group
chat. An unknown sender in a shared conversation gets no pairing code there, only a one-time hint to message the bot 1:1;
pairing happens in the 1:1 chat.

With `TEAMS_TARGETED_MESSAGES=1` the plugin uses Teams targeted messages (visible only to one member of a channel or group chat): the permission prompt may go to the shared conversation the operator used last, shown only to that operator (reply with an @mention of the bot), and an unknown sender in a shared conversation gets the pairing code as a targeted message there. If a targeted message fails, the prompt falls back to the operator's most recent 1:1 chat (none: not sent) and pairing falls back to the 1:1 hint. A shared conversation never gets the prompt or a code as a plain message. Off by default: the behaviour depends on Teams honouring targeted messages and has not been measured live. With the switch on, an unknown member who @mentions the bot in a shared conversation gets a pending pairing entry. The pending list is capped at 16 (`MAX_PENDING`), and an entry never expires: only the operator's approve or deny removes it. Sixteen such mentions in a busy channel therefore leave a new 1:1 sender with no code ("pending cap reached") until the operator clears the list.

**Targeted (private) messages and slash commands.** A message in a channel or group chat that only the bot and the sender see (Teams slash commands arrive this way) has `recipient.isTargeted` set. In a shared conversation it counts as addressed to the bot (like an @mention; the allowlist is not relaxed) and reaches Claude with `targeted="true"`; in a 1:1 chat the flag is ignored. The plugin remembers such messages in memory only (24 hours, bounded). `reply` with `targeted_message_id` answers privately: one targeted POST to the sender, re-checking the allowlist for that message's sender, with no fallback to a public post. Like the other targeted sends it needs `TEAMS_TARGETED_MESSAGES=1`: with the switch off the reply is refused and nothing is sent (the inbound side still marks the message private). While the latest addressed message of a conversation (an @mention or a targeted one; unaddressed messages in a conversation opted in with `TEAMS_UNMENTIONED_CONVERSATIONS` do not count) was targeted, `reply` and `send_file` without `targeted_message_id` refuse unless `public: true`, and a targeted reply cannot be edited with `edit_message`.

### Step by step

1. **Operator adds the bot to Teams.** Either by installing the bot app
   package (manifest .zip) into their Teams client, or by sideloading
   through "Apps → Manage your apps → Upload an app". The bot is `personal`
   scope only in v1.
2. **Operator DMs the bot** for the first time.
3. **CloudAdapter validates the inbound JWT.** Failure = 401 returned to
   the Bot Connector, activity dropped.
4. **gate() examines `activity.from.aadObjectId`.** Not in `allowFrom`,
   `dmPolicy === 'pairing'`. The gate:
   - Caps `pending` at 3.
   - Generates `randomBytes(3).toString('hex')` — 6 hex chars.
   - Persists the ConversationReference (returned by the SDK's
     `TurnContext.getConversationReference`). Used later to send the
     "paired" confirmation proactively.
   - Sends a single reply: *"Pairing required — run in Claude Code:
     `/teams:access pair <code>`"*.
   - Drops the message itself.
5. **Operator approves in their terminal**: `/teams:access pair <code>`.
   The skill (terminal-side, not channel-side):
   - Reads `access.json`.
   - Looks up `pending[<code>]`. If expired or missing, refuses.
   - Adds `aadObjectId` to `allowFrom`, deletes the `pending` entry.
   - Writes a file at `approved/<aadObjectId>` containing the serialised
     ConversationReference.
6. **Plugin polls `approved/` every 5s.** For each file:
   - Restore the ConversationReference.
   - `adapter.continueConversation(ref, ctx => ctx.sendActivity('Paired. Say hi to Claude.'))`.
   - `rm` the file regardless of send outcome.
7. **Subsequent DMs flow.**

### Allowlist storage

JSON file, atomic write via `<file>.tmp` + `rename`. Schema in
[`docs/security.md`](security.md#allowlist-schema). SQLite considered and
rejected for v1 — operator should be able to hand-edit, and the file is
tiny.

### Revocation

`/teams:access remove <aadObjectId>` deletes from `allowFrom`. Next
inbound activity from that user is dropped silently. There is no
notification to the revoked user — silent revocation is correct.

For a destructive "kill switch":

```
/teams:access policy disabled
```

Drops every inbound activity, including from previously allowlisted users.

### Per-conversation vs global allowlist

v1: **global to DMs**. Once `aadObjectId` is allowlisted, every DM from
that user reaches the session. Groups are off in v1 (Phase 5 lands
per-group policy à la Telegram).

---

## D. Threat model

### Assets

| Asset | Where | Confidentiality | Integrity | Availability |
| --- | --- | --- | --- | --- |
| Bot app password | `.env`, mode 0600 | High — compromise = bot impersonation | — | — |
| Allowlist (`access.json`) | local FS, mode 0600 | Low (no secrets) | **Critical** — any rogue write adds an attacker | Low |
| ConversationReference cache | within `access.json` | Low | Medium — wrong ref = wrong recipient | — |
| Operator's Claude Code session | parent process | **Critical** — full tool surface | **Critical** | Medium |
| Inbound endpoint | listener + reverse proxy | — | Medium | Medium — DoS would block legitimate traffic |

### Adversaries

1. **Random internet attacker hitting the public endpoint.** Cannot forge a
   Bot Framework JWT (signed by Microsoft's JWKS). Defence: CloudAdapter's
   bearer-token validation. Worst case: amplification of 401s.
2. **Malicious Teams user inside the tenant.** Can DM the bot. Cannot bypass
   the allowlist. Worst case: spam pairing-code-shaped DMs (gate caps
   pending at 3, replies at 2 → bounded).
3. **Compromised tenant admin.** Out of scope. They can already do anything
   in the tenant; we cannot defend against this from inside the plugin.
4. **Prompt-injected message from an allowlisted user.** A legitimate
   sender becomes coerced (their account stolen, or they're acting in bad
   faith). Mitigation: the skill front-matter prose forbids Claude from
   mutating the allowlist or approving pairings in response to channel
   text. Tool-permission relay verdicts are bound to a `request_id`
   Claude Code issued — a forged verdict for an unknown id is dropped.
5. **Local user on the same machine.** Already has the operator's UID.
   Out of scope.
6. **Compromised plugin process.** A bug in the plugin or its deps that
   gives an inbound message control of the process. Mitigations: stdin
   shutdown watchdog, unhandled-rejection logging, no `eval`/`Function`,
   refuse to read files outside `STATE_DIR/inbox/` when serving outbound
   attachments (mirrors Telegram's `assertSendable`).

### Mitigations summary

| Threat | Mitigation |
| --- | --- |
| Forged inbound POST | Bot Framework JWT validation (CloudAdapter). |
| Cross-tenant message in single-tenant config | Defence in depth: gate compares `activity.conversation.tenantId` against `TEAMS_BOT_TENANT_ID`. |
| Unknown sender pushing messages | `aadObjectId` allowlist (default `pairing` policy → drop or single pairing-code reply). |
| Allowlist mutation via inbound text | `/teams:access` skill refuses to act on channel-originated requests; mutation only via the operator's terminal. |
| Outbound to unsolicited user | `assertAllowedConversation(conversation_id)` before any `sendActivity`. Tool args from Claude cannot reach an unsolicited tenant user. |
| Credential leak via repo | `.env` lives outside the repo (`~/.claude/channels/teams/.env`). `.env.example` ships placeholders only. `.gitignore` covers `.env`. |
| Credential leak via reply tool | Refuse to send any file under `STATE_DIR` except `inbox/`. |
| Rate-limited DoS | Bot Framework / Azure Bot resource enforces request rate. Optional plugin-side per-sender token bucket — Phase 3. |
| Permission verdict forgery | `request_id` is issued by Claude Code; only a matching open request is accepted. Allowlist gates which senders can issue verdicts at all. |
| Pairing-code amplification | Pending cap = 3; reply count cap = 2; codes expire after 1h. |
| Zombie process holding port | Stdin EOF + orphan watchdog → exit. (No bot-token zombie equivalent — HTTPS push, not long-poll.) |

### Out of scope

- Hardening the Azure tenant itself: conditional access, NSGs, App Gateway
  WAF, Defender, Sentinel alerting.
- TLS / certificate management at the reverse proxy.
- Tenant-side message-retention / DLP policies.
- Endpoint detection on the host running Claude Code.

We point at Microsoft's documentation for these in
[`docs/security.md`](security.md) and stay in our lane.

---

## E. Message flow

### Inbound (Teams → Claude)

1. Teams client sends activity to Microsoft.
2. Bot Connector signs and POSTs to `<TEAMS_BOT_ENDPOINT_URL>/api/messages`.
3. Operator's reverse proxy forwards to `127.0.0.1:<TEAMS_PLUGIN_PORT>`.
4. CloudAdapter handles JWT validation. Failure → 401 / drop.
5. Plugin's turn handler reads `{ from.aadObjectId, conversation.id,
   conversation.tenantId, text, attachments, id, timestamp }`.
6. Defence-in-depth tenant check: if `TEAMS_BOT_APP_TYPE === 'SingleTenant'`
   and `conversation.tenantId !== TEAMS_BOT_TENANT_ID`, drop and log.
7. `gate({ aadObjectId, conversation })` evaluates:
   - `drop`: silent (log to stderr with reason).
   - `pair`: send pairing-code reply, persist `pending` entry.
   - `deliver`: continue.
8. Build the channel notification:
   - `content` = `activity.text` (or `(image)`-style placeholder when only
     attachments — Phase 2 detail).
   - `meta`:
     - `conversation_id` (snake_case — meta keys must be `[A-Za-z0-9_]+`).
     - `message_id` (activity.id).
     - `user` (sanitised `activity.from.name`).
     - `aad_object_id`.
     - `ts` (ISO-8601 from `activity.timestamp`).
     - `is_group` (`true` / `false`), and in a team channel or group chat, when Teams sends them, `team_id`, `team_name`,
       `channel_id`, `channel_name` (`channelData.team` / `channelData.channel`), `thread_id` (the `;messageid=` root of a
       channel thread), `reply_to_id` and `mentions` (display names of the other people @mentioned, comma-separated, whole
       names up to 200 characters in all). Names are untrusted: double quotes, angle brackets, control characters and bidi
       controls are replaced and each value is capped at 200 characters.
9. Permission-reply intercept: if the text matches the
   `^\s*(y|yes|n|no)\s+([a-km-z]{5})\s*$` regex, emit
   `notifications/claude/channel/permission` with the parsed verdict —
   never forward as chat. (Sender is already gate-approved; allowlist
   members are trusted with permission verdicts.)
10. Otherwise emit `notifications/claude/channel`.

**Edit / delete / restore events.** `messageUpdate` (`editMessage`, `undeleteMessage`) and `messageDelete` (`softDeleteMessage`) activities are forwarded as channel events with `message_event="edited" | "restored" | "deleted"` and the id of the affected message. The delivered-message rule: the plugin keeps a bounded in-memory record (500 ids per conversation, 1000 conversations) of messages it delivered, with their sender. An update is forwarded only if that record has the message (keeps the @mention gate meaningful), the sender is the original sender and is still allowlisted. Anything else is dropped; these events never pair and never send anything to Teams. With TEAMS_CHANNEL_EVENTS, channel created / renamed / deleted / restored events are delivered too; see docs/channel-events.md.

With TEAMS_MEETING_EVENTS, meeting start and end events are delivered too, for the conversations listed in TEAMS_MEETING_CONVERSATIONS; see [docs/meeting-events.md](meeting-events.md).

**Repeated deliveries.** Teams may deliver the same activity again (for example when a turn takes longer than 15 seconds). A message whose id was already received in the same conversation is dropped before anything else happens. The id is noted on arrival, so a repeat that comes while the first is still being processed is dropped too, and it is forgotten again if the turn fails, so a retry that arrives after the failure still goes through (at most 500 ids per conversation and 1000 conversations). Edit, delete and restore events are not filtered.

**Slow turns.** A message turn that is still running after 5 seconds (for example while large attachments download) gets its HTTP request answered and goes on in the background, so Teams does not need to send it again; a failure after that point is logged. Messages of one conversation are handed to the turn handler one after another, in the order in which botbuilder passes them on; other conversations do not wait. Other activities (edit and delete events, conversation updates) are not changed.

### Outbound (Claude → Teams)

1. Claude calls `reply` tool with `{ conversation_id, text, reply_to? }`.
2. `assertAllowedConversation(conversation_id)` — refuse if it's not in
   `allowFrom` (DMs) or `groups` (Phase 5).
3. Restore the ConversationReference (recorded on first allowlisted
   inbound; persisted in `access.json` keyed by `aadObjectId`).
4. `adapter.continueConversation(ref, async ctx => { ... })`.
5. Inside the turn, `await ctx.sendActivity({ type: 'message', text })` —
   optionally with `replyToId` when `reply_to` is set.
6. Return the activity ID to Claude as the tool result.

**Retries.** The Bot Framework SDK already retries 408 and 5xx answers (except 501 and 505), and 429 answers that
carry a usable Retry-After header. The plugin retries only what the SDK does not: 412, and 429 without a usable
Retry-After, for the reply, its edit, send_file and the pairing / permission messages (not the typing indicator). At
most 3 attempts, exponential backoff with jitter (0.5-1 s, then 1-2 s), and no new attempt more than 10 s after the
first (src/teams/sendRetry.ts).

**Shutdown.** When the plugin shuts down (stdin closed, a signal, or the orphan watchdog), it waits up to 5 seconds
for sends that are still in progress, including their retries, before it exits; with no send in progress it does not
wait. The token request that precedes a send is not counted. A send still retrying after the 5 seconds is cut off, and
the exit line says how many were; a second signal during the wait does not end it sooner.

`reply` returns the sent message's id (`message_id`) so Claude can pass it to
`edit_message`. It can also carry an Adaptive Card (version 1.0–1.5, at most
28000 characters as JSON, https-only URLs and images), which is checked before
anything is sent. A click on an Action.Submit or Action.Execute button comes back as a channel event marked card_action (with action_verb),
whose text starts with [Card action] and carries the button's title, verb and data; it is never matched as a permission
reply, and an Action.Execute click gets a short invoke response. msteams imBack / messageBack / signin actions are still
refused anywhere in the card: they would post text in the name of the user who clicks it, and so is a
card refresh, whose Action.Execute fires without a click (an automatic invoke is answered and ignored). Every
Action.Execute invoke gets an invoke response, also when it is dropped. A card can also carry a people picker; see
docs/people-picker.md. Known limit: a click is not checked
against a record of the cards this bot sent; the event's message_id is the card's message id (the activity's
replyToId) when Teams sends one, which can be compared with the message_id that reply returned.

In 1:1 chats Claude can also show a status line while it works (`status_update`, opt-in); see docs/status-updates.md.
With TEAMS_ACK_TEXT set, a reply can overwrite an acknowledgement the plugin
sent while Claude was working; see docs/ack-placeholder.md.
`reply` can also give some people their own card (`user_cards`), using the card's `refresh` property; see docs/user-views.md.
That refresh is the one the plugin adds itself, with a reserved verb: its invoke is answered with a card instead of
being ignored, and a card from Claude may not use that verb.
Replies can also carry thumbs up / down buttons (`TEAMS_FEEDBACK`, opt-in); see docs/feedback.md.

A click on a Marveen approval card (verb `marveen-approval`) is forwarded to the Marveen dashboard and never reaches the session (`MARVEEN_APPROVAL_URL`); see docs/approval-cards.md.

`reply` can also mark a message as AI-generated (`ai_generated`) and attach
numbered source citations (`citations`, at most 20; name ≤ 80, abstract ≤ 160
characters, optional http(s) url, ≤ 3 keywords of ≤ 28 characters, optional
unique position). Both go into one root-level `https://schema.org/Message`
entity (`additionalType: ["AIGeneratedContent"]`, `citation: [...]`); the text
refers to a citation as `[1]`, `[2]`. Citations are validated before anything is
sent and nothing is truncated.

`dm_member` sends a 1:1 message to a person instead of a conversation: Claude
passes an Entra object id (the `aad_object_id` from `list_access` or an inbound
message) and only allowlisted ids are accepted. When the bot already has a 1:1
chat with that user it is reused through the normal `reply` path; otherwise the
plugin asks the Bot Connector to open one, using the Entra object id as the
member (that works in personal scope only) on the service URL of the most
recently seen reference. The app must already be installed for that user: a 403
is translated into an explanatory error that distinguishes a blocked or removed
bot from a missing personal install. The new chat is stored in the conversation
ref store before the first send, so `reply` works right away and the user's
first answer updates the stored reference. The plugin never installs the app
proactively: that would need `TeamsAppInstallation.ReadWriteSelfForUser.All`
with admin consent and an app published to the catalog, so the user is asked to
open the bot in Teams once instead.

The `react` tool adds or removes the bot's own emoji reaction through the same
gate: a PUT (or DELETE with `remove: true`) on
`/v3/conversations/{id}/activities/{id}/reactions/{type}`, sent through the
bot's connector client (about 2 changes per second). Inbound, a user's
`messageReaction` from an allowlisted sender is forwarded as a `[Reaction]
added: …` / `[Reaction] removed: …` channel event for the reacted-to message,
marked `message_event="reaction"` like the edit / delete / restore events.

The `reply` tool (and `edit_message`) also take an optional `format` parameter: `'extendedmarkdown'` for tables, task lists and quotes; default `'markdown'`.
`reply` can also @mention people and team tags (`mentions`); see docs/mentions.md.

### Error paths

| Condition | Behaviour |
| --- | --- |
| Unauthorised sender (not allowlisted, not pairing) | Silent drop, stderr line. |
| CloudAdapter token verification failure | 401 returned to Bot Connector, no notification, stderr line. |
| Cross-tenant activity in single-tenant config | Silent drop, stderr line. |
| `reply` tool called with non-allowlisted `conversation_id` | Tool returns `isError: true` with reason. No outbound. |
| `reply` to a conversation the bot no longer has access to (user uninstalled) | Bot Framework returns 403 / 404 → tool returns `isError: true` with the framework's message. |
| Claude Code not connected | Notifications are dropped by Claude Code with no error to us (docs explicit). No retry; we don't queue. |
| Plugin process killed | Stdin shutdown handler runs → exit. Any outbound activities mid-flight are dropped. |
| Permission verdict for unknown / closed `request_id` | Notification emitted; Claude Code silently drops. |

---

## F. Open questions

The following decisions are unresolved. The operator picks before Phase 2 starts.

### F.1 — Multi-tenant support in v1?

**Default**: single-tenant only, with `allowedTenantId` enforced in the
gate. Multi-tenant is harder to reason about (any tenant could DM, and
the JWT path treats them as legitimate). The Telegram analogue ships with
no tenant model at all, so we'd be ahead either way.

**Alternative**: support `TEAMS_BOT_APP_TYPE=MultiTenant` from v1 for users
who run a cross-tenant bot. Phase 1 docs would need a clearer warning
about the broader threat surface.

**Recommendation**: single-tenant only in v1. Multi-tenant as a Phase 4
config-only flag once the security review has approved single-tenant.

### F.2 — Entra group allowlist?

**Default**: allowlist is a flat list of `aadObjectId` values.

**Alternative**: allowlist entries can be either an Object ID or an Entra
group ID. The gate resolves group membership via Microsoft Graph
(`GET /groups/{id}/members`). Cached locally with a TTL. More
enterprise-friendly (HR-managed groups), but adds Graph API perms
(`GroupMember.Read.All`) to the app registration — a meaningful step up in
the principal's privileges.

**Recommendation**: defer to Phase 4. Ship flat list in v1; add group
resolution as an opt-in feature once we've validated the threat surface
of the broader Graph permission.

### F.3 — Pairing UX: self-service DM vs terminal-confirm

Both Telegram and Discord settled on "DM bot → code → operator types
`/<channel>:access pair <code>`". This document specifies the same.

**Alternative considered**: bot replies with an Adaptive Card "request
access" button, the click POSTs to the plugin, which forwards a
yes/no-style permission relay to Claude. Tighter UX but introduces a
button-based mutation path — exactly the surface the prompt-injection
fence is designed to keep out of the channel.

**Recommendation**: stick with the Telegram pattern. The friction is the
feature — the only mutation path runs through the operator's terminal.

### F.4 — Adaptive Cards in v1?

Teams' first-class structured reply primitive. Two questions:

- **Inbound cards**: low value in v1 — DMs are predominantly text.
  Attachment-style cards (form submissions) carry their own auth model.
  Skip.
- **Outbound cards**: Claude could return a card for richer responses
  (code blocks, links, expand-collapse). Genuine value, but the schema is
  large and easy to get wrong. Adds surface.

**Recommendation**: v1 ships plain text only. `reply` tool stays simple.
Phase 5 adds an opt-in `format: 'card'` mode.

### F.5 — Per-conversation vs global allowlist

For DMs this is a non-question — a DM is between one user and the bot,
and the conversation is uniquely keyed by `aadObjectId`. For groups
(Phase 5) the choice matters: do we allowlist whole conversations, or
each member within a group?

**Recommendation**: defer to Phase 5. Use Telegram's pattern — per-group
config (`requireMention`, `allowFrom: aadObjectId[]`).

### F.6 — Webhook hosting in the plugin vs operator-provided reverse proxy

This document says the operator provides the reverse proxy. Alternative:
the plugin embeds an HTTPS listener and the operator provides only a
certificate path. We'd avoid the deployment-shape doc but pull in TLS
lifecycle.

**Recommendation**: keep TLS outside the plugin. Document the reverse
proxy / tunnel options. The Bot Framework SDK's expected deployment
pattern is also "listener behind something" — App Service does the TLS,
not the bot code.

### F.7 — Permission relay verdict via card buttons vs text?

Telegram uses inline buttons (callback queries). The channels reference
text-reply path (`yes <id>` / `no <id>`) is universally supported.

**Recommendation**: ship the text-reply path in v1, add a card-button
variant in Phase 5 alongside Adaptive Card support. Phase 2 must
*authenticate the replier* before declaring the `claude/channel/permission`
capability — covered by the allowlist gate.

### F.8 — Single-shot pairing-code reply vs follow-up reminders

Telegram chases up to 2 times (initial + one reminder). The same
behaviour is reasonable here.

**Recommendation**: match Telegram. `replies: 1` on creation, capped at 2.

---

## G. Phased delivery plan

### Phase 1 — Research & design *(this deliverable)*

- ✅ Repo scaffold (`/home/ccuser/workspace/claude-channel-teams/`)
- ✅ Reference reading + write-up ([`research-notes.md`](research-notes.md))
- ✅ Design doc (this file) + threat model
- ✅ Stubs that compile, no behaviour
- ☐ Operator reviews and answers the open questions

### Phase 2 — Core wire

- `config.ts` — env loader, validator, `.env` permissions hardening
- `teams/auth.ts` — CloudAdapter, tenant pinning, defence-in-depth check
- `teams/adapter.ts` — listener + JWT-validated turn handler
- `pairing/allowlist.ts` — `access.json` r/w, atomic save, prune
- `pairing/pair.ts` — gate logic, code generation, approval polling
- `teams/reply.ts` — `reply` tool, outbound gate, ConversationReference
  restore
- `server.ts` — wire MCP capabilities to tool + notification handlers
- Manual test against a real Azure Bot resource. Exit:
  one full round trip: DM → pair → DM → response → reply lands in Teams.

### Phase 3 — Hardening + pairing UX polish

- Permission relay (`claude/channel/permission`)
- `/teams:configure` skill (writes `.env`, drives lockdown nudge)
- `/teams:access` skill (pair/deny/allow/remove/policy)
- Pairing rate-limit caps (pending=3, replies=2, code TTL=1h)
- Tenant ID defence-in-depth audit log
- `STATIC` access mode
- Attachment handling for inbound (download to `inbox/`, `image_path` meta)
- Outbound file attachments via `reply`'s `files` arg
- Audit-log lines for every gate decision

### Phase 4 — Docs & marketplace submission

- Polished install guide for a fresh Azure tenant
- Architecture diagram (replace ASCII with real SVG)
- Security review checklist for Anthropic submission
- Conformance check against Telegram / Discord / iMessage published patterns
- CI: typecheck + lint + minimal integration test
- Submit to `claude-plugins-official` marketplace

### Phase 5 — Stretch

- Adaptive Card support (inbound + outbound)
- Group / channel-scope bot (Teams `team` and `groupChat` scopes)
- `mentionPatterns` for groups (mirrors Telegram)
- Entra group-membership allowlist (resolved via Graph, cached)
- Reactions (`react` tool — Teams' six standard reactions)
- Message editing (`edit_message` tool — useful for "working…" progress
  updates)
- Multi-instance / multi-tenant config

---

## H. Conformance checklist (for marketplace submission)

For reference — Phase 4 will work through this against the actual
submission process. Drawn from the channels reference and the official
plugins' patterns:

- [ ] `experimental['claude/channel']: {}` declared on the MCP server.
- [ ] `tools` capability declared (two-way channel).
- [ ] `instructions` string warns against prompt-injection-driven access
      mutation.
- [ ] `instructions` documents the `<channel>` tag attributes and how to
      route replies back.
- [ ] Sender allowlist enforced before any `mcp.notification()` call.
- [ ] Allowlist mutation possible only via terminal-side skill.
- [ ] `claude/channel/permission` declared only after the sender check is
      verified.
- [ ] Permission-reply regex matches the canonical
      `^\s*(y|yes|n|no)\s+([a-km-z]{5})\s*$` shape.
- [ ] No stdout writes outside the MCP transport.
- [ ] Credentials read from `.env` in the plugin's state dir, mode 0600.
- [ ] Atomic writes for `access.json`.
- [ ] Graceful shutdown on stdin EOF + SIGTERM/INT/HUP.
- [ ] Orphan watchdog (`process.ppid` change / stdin destroyed).
- [ ] Outbound gate (`assertAllowedConversation`) mirrors inbound gate.
- [ ] Attachment sending refuses paths inside the plugin's state dir.
- [ ] No third-party telemetry / phone-home.
- [ ] License: MIT or Apache 2.0.
- [ ] Generalised docs — no hard-coded tenant IDs, bot names, hostnames.

## Planner tasks (`create_planner_task`)

An opt-in MCP tool that creates a Microsoft Planner task through Graph with the
bot's app-only token. It is off unless `TEAMS_PLANNER_PLAN_IDS` lists the plans
it may write to, because the required `Tasks.ReadWrite.All` permission covers
every plan in the tenant. Arguments are validated before any network call.
See [planner.md](planner.md).

With TEAMS_CHANNEL_CREATE_TEAMS set, Claude can also create a standard channel in an allowed team (`create_channel`); see docs/create-channel.md.

## Inbound debounce (opt-in)

People on a phone often send one request as two or three quick messages ("look
at this" + a link + "urgent"). Delivered straight away, the first fragment alone
starts a full agent turn on half a request. Claude Code already batches messages
that arrive WHILE the agent is busy; `TEAMS_INBOUND_DEBOUNCE_MS` closes the gap
for the opening fragments. It is off by default (`0`); `1500` is the
recommended window.

How it works (`src/teams/inboundDebounce.ts`, inserted between the turn handler
and the channel notification):

- Messages from one sender (`aadObjectId`, case-insensitive) in one
  conversation are held for the window; each new fragment re-arms it, so a burst
  lands as one event. A merged message waits at most three windows from the
  first fragment, so a steady trickle still gets through.
- The merged event is the LAST message (its `message_id`, `ts`, thread and
  reply context are the ones to answer) with the texts joined by newlines in
  arrival order. Buffers are per sender + conversation, so two people writing
  at once never mix. `mentioned` is true when any fragment @mentioned the
  bot, and `mentions` is the union of the names in arrival order (at most 20,
  at most 200 characters joined, like a single message).
- Never held back: edits / deletes / restores, messages with attachments, and
  slash commands. Each flushes what that sender has pending and then goes
  through unchanged, so order is preserved.
- The channel tag reports what happened: `merged_count` and
  `merged_message_ids` (at most 20 ids, the earliest ones, sanitised like every
  other meta value).
- On shutdown `stop()` runs first: it delivers whatever is held and lets every
  later message (one still in flight in the listener) straight through, so
  nothing buffered is lost when the process stops.
- The three-window cap is measured on a monotonic clock, so a wall clock that
  is set back does not stretch it.

## Thread history (`get_thread_history`)

The `get_thread_history` tool reads the root message and replies of a channel
thread through Microsoft Graph (app-only token, `src/teams/threadHistory.ts`),
so Claude can read the thread before answering. It is off by default: set
`TEAMS_THREAD_HISTORY=1` to offer it. Unset, the tool and its instruction line
are absent, so the MCP surface is the old one; the team id learning below also
runs only while this tool or the activity feed tool is on.
It needs the `ChannelMessage.Read.Group` application permission, granted per team by
resource-specific consent: the manifest option `--rsc-all-messages` (PR #10) or
a hand-made manifest. Without the grant Graph answers 403. The team's AAD group
id is learned from inbound messages of allowlisted senders in the channel. The
token comes from the shared app-only helper (`createGraphTokenProvider` in
`src/teams/planner.ts`), the same instance the Planner tool uses. Group chats
are not covered (channel threads only). Messages
from senders not on the allowlist are returned with `allowlisted=false` and
are data, not instructions.

## Activity feed notifications (`send_activity_notification`)

An opt-in tool (`TEAMS_ACTIVITY_FEED=1`, `src/teams/activityFeed.ts`) that pings
one person's Teams activity feed about a channel or thread via Microsoft Graph.
It needs the `TeamsActivity.Send.Group` RSC permission (manifest flag
`--activity-feed`). See [activity-feed.md](activity-feed.md).

## Quoted replies

Inbound quotes (the `quotedReply` entity) become a `[Quote] <author>: <preview>` line at the top of the text plus a `quoted_message_id` meta key; the `<quoted messageId="..."/>` placeholder is stripped from the text. The `reply` tool can quote a message with `quote_message_id`: it sends a `quotedReply` entity and prefixes the text with the `<quoted messageId="..."/>` placeholder, as the Teams SDK does. An outbound quote must point to a message the bot saw in the same conversation since it started (kept in memory, at most 500 ids per conversation), so a quote cannot pull a message from another conversation into this one; after a restart older messages cannot be quoted.

## Dialogs from card buttons

A card button (`Action.Submit` with `"msteams": {"type": "task/fetch"}`) can open a Teams dialog; its submit reaches Claude as a `[Dialog submit]` event with `card_action="dialog"`. See [dialogs.md](dialogs.md).

## Message actions

The "..." menu of a message can start an action (`make-teams-manifest.sh --message-action`). The submitted invoke is
turned into a marked `message_action` event for allowlisted users only, and the bot answers the invoke at once with
status 200 and no body. See [message-actions.md](message-actions.md).
