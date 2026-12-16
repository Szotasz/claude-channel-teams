/**
 * Environment / config loader for the Teams channel plugin.
 *
 * Phase 2: real implementation.
 *
 * Responsibilities:
 *   1. Resolve the state directory:
 *      - explicit env (`TEAMS_PLUGIN_STATE_DIR`, or legacy `TEAMS_STATE_DIR`),
 *      - then XDG_DATA_HOME (`$XDG_DATA_HOME/claude/channels/teams`),
 *      - then `~/.local/share/claude/channels/teams` on Linux,
 *      - then `~/.claude/channels/teams` as the fallback / Telegram-aligned default.
 *   2. Load `<stateDir>/.env` into process.env, real env winning.
 *   3. `chmod 0600` the .env so credentials are owner-only (no-op on Windows).
 *   4. Validate required keys.
 *   5. Return a frozen Config object.
 *
 * Failure to load a required key writes a helpful diagnostic to stderr and
 * the caller is expected to exit non-zero. We don't call process.exit here so
 * the function stays testable.
 */

import { chmodSync, mkdirSync, readFileSync } from 'fs'
import { homedir } from 'os'
import { isAbsolute, join } from 'path'
import { parseMentionTags } from './teams/mentions.js'

/** True only when TEAMS_MESSAGE_ACTIONS is '1' or 'true' (case-insensitive, trimmed). */
export function messageActionsEnabled(env: NodeJS.ProcessEnv): boolean {
  const v = env.TEAMS_MESSAGE_ACTIONS?.trim().toLowerCase()
  return v === '1' || v === 'true'
}

/** A comma-separated id list from an env var: trimmed, empty entries dropped. */
export function parseIdList(raw: string | undefined): ReadonlySet<string> {
  return new Set((raw ?? '').split(',').map(s => s.trim()).filter(s => s.length > 0))
}

export function parseAckText(raw: string | undefined): string | undefined | null {
  const text = raw?.trim() ?? ''
  if (text === '') return undefined
  if (text.length > 200 || /[\u0000-\u001f\u007f-\u009f]/.test(text)) return null
  return text
}

/**
 * TEAMS_WELCOME_TEXT, by the rule of TEAMS_ACK_TEXT: outer whitespace trimmed, quotes kept as written, no escaping,
 * interpolation or markdown conversion. undefined = unset (empty or whitespace), so DEFAULT_WELCOME_TEXT is used;
 * null = more than 200 UTF-16 code units, or a C0 / C1 control character left after the trim.
 */
export function parseWelcomeText(raw: string | undefined): string | undefined | null {
  return parseAckText(raw)
}

/** The welcome text when TEAMS_WELCOME_TEXT is unset, empty or invalid. */
export const DEFAULT_WELCOME_TEXT =
  'I am a coding assistant bot. Send me a personal message to start pairing, then ask the operator to approve access with /teams:access.'

export function parseAckDelayMs(raw: string | undefined): number | null {
  const text = raw?.trim() ?? ''
  if (text === '') return 3000
  if (!/^\d+$/.test(text)) return null
  const n = Number(text)
  return n <= 10000 ? n : null
}

/**
 * Planner plan ids from an env var (comma-separated, like parseIdList). Every
 * entry must look like a Graph plan id; one bad entry makes the whole list
 * invalid (null) so a typo cannot silently widen or shrink the allow-list.
 */
export function parsePlannerPlanIds(raw: string | undefined): ReadonlySet<string> | null {
  const ids = parseIdList(raw)
  for (const id of ids) {
    if (!/^[A-Za-z0-9_-]{1,64}$/.test(id)) return null
  }
  return ids
}

/** TEAMS_PROACTIVE_CHANNELS: explicit channel ids only; a '*' is dropped with a warning. */
export function proactiveChannelsFrom(raw: string | undefined): ReadonlySet<string> {
  const ids = parseIdList(raw)
  if (ids.has('*')) {
    process.stderr.write("teams channel: TEAMS_PROACTIVE_CHANNELS does not take '*' -- list channel ids; ignoring it\n")
  }
  return new Set([...ids].filter(id => id !== '*'))
}

/** Ceiling for TEAMS_INBOUND_DEBOUNCE_MS — a typo must not swallow a minute of traffic. */
export const MAX_INBOUND_DEBOUNCE_MS = 10000

/** TEAMS_BACKFILL_* — the Graph poll that picks up channel messages Teams never delivered. All off by default. */
export const BACKFILL_INTERVAL_DEFAULT_S = 180
export const BACKFILL_INTERVAL_MIN_S = 60
export const BACKFILL_INTERVAL_MAX_S = 3600
export const BACKFILL_GRACE_DEFAULT_S = 90
export const BACKFILL_GRACE_MIN_S = 30
export const BACKFILL_GRACE_MAX_S = 900
export const BACKFILL_MAX_AGE_DEFAULT_S = 7200
export const BACKFILL_MAX_AGE_MIN_S = 600
export const BACKFILL_MAX_AGE_MAX_S = 86400
export const DECISION_LOG_MAX_BYTES_DEFAULT = 1048576
export const DECISION_LOG_MAX_BYTES_MIN = 65536
export const DECISION_LOG_MAX_BYTES_MAX = 16777216

/** A whole number of seconds with a valid range; unset/empty is the default, anything else warns once and falls
 *  back to it (the poll stays on, with sane timing, rather than guessing what was meant). */
function parseSeconds(
  raw: string | undefined,
  name: string,
  fallback: number,
  min: number,
  max: number,
  warn: (m: string) => void,
): number {
  const value = raw?.trim() ?? ''
  if (value.length === 0) return fallback
  const n = Number(value)
  if (!/^\d+$/.test(value) || !Number.isFinite(n) || n < min || n > max) {
    warn(`teams channel: ${name} must be a whole number of seconds from ${min} to ${max}; using ${fallback}`)
    return fallback
  }
  return n
}

/** TEAMS_BACKFILL_INTERVAL_S: seconds between two Graph polls (default 180, 60..3600). */
export function parseBackfillIntervalMs(
  raw: string | undefined,
  warn: (m: string) => void = m => process.stderr.write(`${m}\n`),
): number {
  return parseSeconds(raw, 'TEAMS_BACKFILL_INTERVAL_S', BACKFILL_INTERVAL_DEFAULT_S, BACKFILL_INTERVAL_MIN_S, BACKFILL_INTERVAL_MAX_S, warn) * 1000
}

/** TEAMS_BACKFILL_GRACE_S: a Graph message younger than this is left to the live path (default 90, 30..900). */
export function parseBackfillGraceMs(
  raw: string | undefined,
  warn: (m: string) => void = m => process.stderr.write(`${m}\n`),
): number {
  return parseSeconds(raw, 'TEAMS_BACKFILL_GRACE_S', BACKFILL_GRACE_DEFAULT_S, BACKFILL_GRACE_MIN_S, BACKFILL_GRACE_MAX_S, warn) * 1000
}

/** TEAMS_BACKFILL_MAX_AGE_S: a Graph message older than this is never delivered (default 7200, 600..86400). */
export function parseBackfillMaxAgeMs(
  raw: string | undefined,
  warn: (m: string) => void = m => process.stderr.write(`${m}\n`),
): number {
  return parseSeconds(raw, 'TEAMS_BACKFILL_MAX_AGE_S', BACKFILL_MAX_AGE_DEFAULT_S, BACKFILL_MAX_AGE_MIN_S, BACKFILL_MAX_AGE_MAX_S, warn) * 1000
}

/**
 * The three TEAMS_BACKFILL_* timings together. A cycle starts the interval after the previous one ENDED, so the max age
 * must reach back at least twice the interval plus the grace, or the messages between two cycles are never looked at.
 * A smaller max age is raised to that, with one warning.
 */
export function backfillTiming(
  env: NodeJS.ProcessEnv,
  warn: (m: string) => void = m => process.stderr.write(`${m}\n`),
): { backfillIntervalMs: number; backfillGraceMs: number; backfillMaxAgeMs: number } {
  const backfillIntervalMs = parseBackfillIntervalMs(env.TEAMS_BACKFILL_INTERVAL_S, warn)
  const backfillGraceMs = parseBackfillGraceMs(env.TEAMS_BACKFILL_GRACE_S, warn)
  const maxAgeMs = parseBackfillMaxAgeMs(env.TEAMS_BACKFILL_MAX_AGE_S, warn)
  const floorMs = 2 * backfillIntervalMs + backfillGraceMs
  if (maxAgeMs >= floorMs) return { backfillIntervalMs, backfillGraceMs, backfillMaxAgeMs: maxAgeMs }
  warn(
    `teams channel: TEAMS_BACKFILL_MAX_AGE_S must be at least twice TEAMS_BACKFILL_INTERVAL_S plus TEAMS_BACKFILL_GRACE_S ` +
      `(${floorMs / 1000} here), or messages between two cycles are never looked at; using ${floorMs / 1000}`,
  )
  return { backfillIntervalMs, backfillGraceMs, backfillMaxAgeMs: floorMs }
}

/** TEAMS_DECISION_LOG_MAX_BYTES: size at which decisions.log is rotated (default 1 MiB, 65536..16777216). */
export function parseDecisionLogMaxBytes(
  raw: string | undefined,
  warn: (m: string) => void = m => process.stderr.write(`${m}\n`),
): number {
  const value = raw?.trim() ?? ''
  if (value.length === 0) return DECISION_LOG_MAX_BYTES_DEFAULT
  const n = Number(value)
  if (!/^\d+$/.test(value) || !Number.isFinite(n) || n < DECISION_LOG_MAX_BYTES_MIN || n > DECISION_LOG_MAX_BYTES_MAX) {
    warn(
      `teams channel: TEAMS_DECISION_LOG_MAX_BYTES must be a whole number of bytes from ${DECISION_LOG_MAX_BYTES_MIN} to ${DECISION_LOG_MAX_BYTES_MAX}; using ${DECISION_LOG_MAX_BYTES_DEFAULT}`,
    )
    return DECISION_LOG_MAX_BYTES_DEFAULT
  }
  return n
}

/**
 * TEAMS_INBOUND_DEBOUNCE_MS — how long the inbound debouncer
 * (src/teams/inboundDebounce.ts) holds a message while more fragments from the
 * same sender may arrive. Unset / empty / invalid → 0, i.e. debouncing off and
 * every message delivered as its own event. A whole number of milliseconds is
 * capped at MAX_INBOUND_DEBOUNCE_MS; anything else draws one warning line and
 * turns the feature off rather than guessing.
 */
export function parseInboundDebounceMs(
  raw: string | undefined,
  warn: (m: string) => void = m => process.stderr.write(`${m}\n`),
): number {
  const value = raw?.trim() ?? ''
  if (value.length === 0) return 0
  if (!/^\d+$/.test(value)) {
    warn('teams channel: TEAMS_INBOUND_DEBOUNCE_MS must be a whole number of milliseconds; debouncing is off')
    return 0
  }
  return Math.min(Number.parseInt(value, 10), MAX_INBOUND_DEBOUNCE_MS)
}

/** True only when TEAMS_TARGETED_MESSAGES is '1' or 'true' (case-insensitive, trimmed). */
export function targetedMessagesEnabled(env: NodeJS.ProcessEnv): boolean {
  const v = env.TEAMS_TARGETED_MESSAGES?.trim().toLowerCase()
  return v === '1' || v === 'true'
}

/** A boolean env flag: true only for '1' or 'true' (trimmed, case-insensitive). */
export function parseFlag(raw: string | undefined): boolean {
  const v = (raw ?? '').trim().toLowerCase()
  return v === '1' || v === 'true'
}

/**
 * Team ids (Microsoft 365 group ids, GUIDs) from an env var (comma-separated,
 * like parseIdList), lower-cased. One bad entry makes the whole list invalid
 * (null) so a typo cannot silently widen or shrink the allow-list.
 */
export function parseTeamIds(raw: string | undefined): ReadonlySet<string> | null {
  const ids = parseIdList(raw)
  const out = new Set<string>()
  for (const id of ids) {
    if (!/^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/.test(id)) return null
    out.add(id.toLowerCase())
  }
  return out
}

/** The one startup warning about the channel-event settings, or undefined when there is nothing to say. */
export function channelEventsWarning(c: {
  channelEvents?: boolean
  channelEventTeams?: ReadonlySet<string>
}): string | undefined {
  if (!c.channelEvents) return undefined
  if (c.channelEventTeams?.has('*')) {
    return "teams channel: TEAMS_CHANNEL_EVENT_TEAMS takes no wildcard; '*' matches no team"
  }
  if (c.channelEventTeams === undefined || c.channelEventTeams.size === 0) {
    return 'teams channel: TEAMS_CHANNEL_EVENTS is on but TEAMS_CHANNEL_EVENT_TEAMS is empty; no channel event will be delivered'
  }
  return undefined
}

export interface Config {
  /**
   * Deliver message actions (the "..." menu, `composeExtension/submitAction`). Off by default; env
   * `TEAMS_MESSAGE_ACTIONS=1`. The manifest option --message-action declares them in Teams; this switch decides
   * whether the server delivers them, so turning them off needs no new app package.
   */
  messageActions: boolean
  /**
   * Shared conversations (channel or group chat) in which an allowlisted
   * sender's message is delivered without an @mention of the bot. Entries are
   * conversation ids without any ';messageid=...' suffix; '*' means every
   * shared conversation. Empty (the default) keeps the mention requirement
   * everywhere. From TEAMS_UNMENTIONED_CONVERSATIONS (comma-separated).
   */
  unmentionedConversations?: ReadonlySet<string>
  /**
   * Channel ids (the conversation id without ';messageid=...') where the
   * post_to_channel tool may start a new top-level post. Empty (the default)
   * disables the tool. From TEAMS_PROACTIVE_CHANNELS (comma-separated; no
   * wildcard).
   */
  proactiveChannels?: ReadonlySet<string>
  /**
   * Absolute path of an executable that decides, for each unmentioned message that
   * would be delivered, whether it is for the bot (exit 0) or not (exit 1); see
   * src/teams/unmentionedFilter.ts. From TEAMS_UNMENTIONED_FILTER_CMD. Unset = no filter.
   */
  unmentionedFilterCmd?: string
  /**
   * Extra variable names the filter gets on top of PATH, HOME, LANG and TMPDIR. From
   * TEAMS_UNMENTIONED_FILTER_ENV (comma-separated). Unset = only those four.
   */
  unmentionedFilterEnv?: readonly string[]
  /** From TEAMS_UNMENTIONED_FILTER_TIMEOUT_MS (default 10000). */
  unmentionedFilterTimeoutMs?: number
  /** Held messages kept per conversation. From TEAMS_UNMENTIONED_HISTORY_LIMIT (default 20). */
  unmentionedHistoryLimit?: number
  /** Persistent state dir — credentials, allowlist, future inbox. Mode 0700. */
  stateDir: string
  /** Path to `<stateDir>/allowlist.json`. */
  allowlistFile: string
  /** Path to `<stateDir>/pending.json` — pending pairings (Phase 3). */
  pendingFile: string
  /** Bot app (client) ID GUID. */
  appId: string
  /** Bot app client secret. */
  appPassword: string
  /** Always SingleTenant in v1 (design decision F.1). */
  appType: 'SingleTenant'
  /** Tenant GUID — required because we ship single-tenant only. */
  tenantId: string
  /** Address to bind the local HTTP listener (loopback by default). */
  bindHost: string
  /**
   * Use Teams targeted messages for the permission prompt and the pairing code
   * in shared conversations. Off by default; env `TEAMS_TARGETED_MESSAGES=1`.
   */
  targetedMessages: boolean
  /** Port for the local HTTP listener. */
  port: number
  /**
   * Inbound debounce window in milliseconds (see src/teams/inboundDebounce.ts):
   * quick successive messages from one sender are merged into one event.
   * 0 (the default) delivers every message immediately. From
   * TEAMS_INBOUND_DEBOUNCE_MS, capped at 10000.
   */
  inboundDebounceMs: number
  /**
   * Where downloaded Teams attachments are saved. Configurable via the
   * `RECEIVED_FILES_DIR` env var. Defaults to `<stateDir>/files/received-files`
   * (under the sendable root so received attachments can be re-sent).
   */
  receivedFilesDir: string
  /**
   * Where outbound files are staged before being downloaded by Teams.
   * Wiped on plugin start so orphans from a previous boot don't accumulate.
   * Configurable via `OUTBOX_DIR`. Must be a child of `sendableFilesRoot`.
   */
  outboxDir: string
  /** TTL for outbound download tokens, in seconds. Default 1800 (30 min). */
  outboxTtlSeconds: number
  /**
   * Root directory under which `send_file` is allowed to source files from.
   * A path argument outside this root is refused — defence against a
   * prompt-injected Claude being talked into exfiltrating system files.
   * Configurable via `SENDABLE_FILES_ROOT`. Default `<stateDir>/files` (a SUBDIR,
   * so the state-dir secrets .env/access.json stay outside the send boundary).
   */
  sendableFilesRoot: string
  /**
   * Public base URL the `send_file` download links are built on, e.g.
   * `https://<host>.<tailnet>.ts.net/files`. The token gets appended.
   *
   * Derived from THIS install's own public endpoint so the link reaches the
   * plugin's `/files/<token>` route through the same tunnel Azure already
   * uses: `TEAMS_FILES_BASE_URL` when set, else the origin of
   * `TEAMS_BOT_ENDPOINT_URL` (which setup-azure-bot.sh writes) + `/files`.
   * `null` when neither yields an https URL; `send_file` then refuses
   * instead of minting a token behind a link that cannot work.
   */
  filesBaseUrl: string | null
  /**
   * Planner plans the `create_planner_task` tool may write to. Empty (the
   * default) keeps the tool off. From TEAMS_PLANNER_PLAN_IDS (comma-separated);
   * see docs/planner.md.
   */
  plannerPlanIds: ReadonlySet<string>
  /**
   * Whether the status_update tool is offered (1:1 chats only). From
   * TEAMS_STATUS_UPDATES ('1' or 'true'); see docs/status-updates.md.
   */
  statusUpdates: boolean
  /**
   * Whether the get_thread_history tool is offered, and the team ids it needs are learned from inbound
   * channel messages. From TEAMS_THREAD_HISTORY ('1' or 'true'); unset = off, the old tool surface.
   */
  threadHistory: boolean
  /**
   * Text of the acknowledgement sent when Claude has not replied within
   * ackDelayMs; the next reply overwrites it. From TEAMS_ACK_TEXT; unset = off.
   * See docs/ack-placeholder.md.
   */
  ackText: string | undefined
  /** From TEAMS_ACK_DELAY_MS (0-10000, default 3000). */
  ackDelayMs: number
  /**
   * Whether a welcome message is sent when the bot is installed for a person (an installation update, or a
   * conversation update that adds the bot). Off by default; env `TEAMS_WELCOME` ('1' or 'true'). Welcoming grants
   * no access: nothing is added to the allowlist and no pairing code is created.
   * See the README section "Welcome on installation (opt-in)".
   */
  welcome: boolean
  /**
   * Also welcome in team channels and group chats, where everyone in the conversation reads it. Off by default; env
   * `TEAMS_WELCOME_TEAM` ('1' or 'true'). It counts only while TEAMS_WELCOME is on: with the welcome off there is
   * no welcome anywhere, whatever this says.
   */
  welcomeTeam: boolean
  /** From TEAMS_WELCOME_TEXT (1-200 characters without control characters); DEFAULT_WELCOME_TEXT when unset or invalid. */
  welcomeText: string
  /**
   * Whether meeting start / end events are delivered to Claude.
   * From TEAMS_MEETING_EVENTS ('1' or 'true'); see docs/meeting-events.md.
   */
  meetingEvents: boolean
  /**
   * Conversations (ids without ';messageid=') whose meeting start / end events are delivered. Empty (the
   * default) delivers none, even with TEAMS_MEETING_EVENTS on. No wildcard: '*' matches no conversation.
   * From TEAMS_MEETING_CONVERSATIONS (comma-separated); see docs/meeting-events.md.
   */
  meetingConversations?: ReadonlySet<string>
  /**
   * Whether Claude can read meeting transcripts (get_meeting_transcript). From TEAMS_MEETING_TRANSCRIPTS ('1' or 'true');
   * it works only together with TEAMS_MEETING_EVENTS. See docs/meeting-transcripts.md.
   */
  meetingTranscripts: boolean
  /**
   * Teams (Microsoft 365 group ids) the `create_channel` tool may create
   * channels in. Empty (the default) keeps the tool off. From
   * TEAMS_CHANNEL_CREATE_TEAMS (comma-separated); see docs/create-channel.md.
   */
  channelCreateTeams: ReadonlySet<string>
  /**
   * Opt-in SharePoint target for send_file in team channels and group chats (TEAMS_SHAREPOINT_SITE_ID, TEAMS_SHAREPOINT_FOLDER); null = off. See docs/sharepoint.md.
   */
  sharePoint: { siteId: string; folder: string } | null
  /**
   * IANA time zone for the received-files folder and time prefix (TEAMS_PLUGIN_TZ).
   * undefined = the host's time zone.
   */
  timeZone: string | undefined
  /**
   * Opt-in `send_activity_notification` tool (Teams activity feed pings via
   * Microsoft Graph). True only when `TEAMS_ACTIVITY_FEED` is exactly `1`.
   * See docs/activity-feed.md.
   */
  activityFeed: boolean
  /**
   * Whether replies carry Teams' thumbs up / down buttons and clicks are
   * delivered. From TEAMS_FEEDBACK ('1' or 'true'); see docs/feedback.md.
   */
  feedback: boolean
  /**
   * Whether channel created / renamed / deleted / restored events are delivered to Claude.
   * From TEAMS_CHANNEL_EVENTS ('1' or 'true'); see docs/channel-events.md.
   */
  channelEvents: boolean
  /**
   * Enables shared-file downloads in channels and group chats. Default OFF.
   * From TEAMS_CHANNEL_ATTACHMENTS ('1' or 'true'); see docs/azure-setup.md.
   */
  channelAttachments: boolean
  /**
   * Teams (team ids, as in channelData.team.id) whose channel events are delivered. Empty (the default) delivers
   * none, even with TEAMS_CHANNEL_EVENTS on. No wildcard: '*' matches no team.
   * From TEAMS_CHANNEL_EVENT_TEAMS (comma-separated); see docs/channel-events.md.
   */
  channelEventTeams?: ReadonlySet<string>
  /**
   * Team tags reply may mention, name -> tag id. Empty (the default) keeps tag
   * mentions off. From TEAMS_MENTION_TAGS (Name=id, comma-separated); see
   * docs/mentions.md.
   */
  mentionTags: ReadonlyMap<string, string>
  /**
   * Opt-in periodic Graph poll that finds channel messages Teams never delivered to the bot and feeds them
   * through the same inbound handler as a live message (needs the ChannelMessage.Read.Group RSC grant).
   * From TEAMS_BACKFILL ('1' or 'true'); unset = off. See the README section on backfill.
   */
  backfill: boolean
  /** Seconds between two backfill polls (TEAMS_BACKFILL_INTERVAL_S, default 180), in milliseconds. */
  backfillIntervalMs: number
  /** A Graph message younger than this is left to the live path (TEAMS_BACKFILL_GRACE_S, default 90), in ms. */
  backfillGraceMs: number
  /** A Graph message older than this is never backfilled (TEAMS_BACKFILL_MAX_AGE_S, default 7200, at least twice the interval plus the grace), in ms. */
  backfillMaxAgeMs: number
  /**
   * Opt-in text-free decision log (`<stateDir>/decisions.log`, one JSON object per line, rotated by size): what
   * happened to every inbound message, so a lost one can be traced without keeping message content.
   * From TEAMS_DECISION_LOG ('1' or 'true'); unset = off.
   */
  decisionLog: boolean
  /** Size in bytes at which decisions.log is rotated (TEAMS_DECISION_LOG_MAX_BYTES, default 1 MiB). */
  decisionLogMaxBytes: number
}

/** The one startup warning about the meeting-event settings, or undefined when there is nothing to say. */
export function meetingEventsWarning(c: {
  meetingEvents: boolean
  meetingConversations?: ReadonlySet<string>
}): string | undefined {
  if (!c.meetingEvents) return undefined
  if (c.meetingConversations?.has('*')) {
    return "teams channel: TEAMS_MEETING_CONVERSATIONS takes no wildcard; '*' matches no conversation"
  }
  if (c.meetingConversations === undefined || c.meetingConversations.size === 0) {
    return 'teams channel: TEAMS_MEETING_EVENTS is on but TEAMS_MEETING_CONVERSATIONS is empty; no meeting event will be delivered'
  }
  return undefined
}

/**
 * Resolve where state lives. We prefer the explicit env var; otherwise fall
 * back to the same path the official Telegram plugin uses (~/.claude/channels/<name>)
 * so operators familiar with that layout get it for free.
 *
 * Documented in docs/installation.md.
 */
export function resolveStateDir(env: NodeJS.ProcessEnv = process.env): string {
  if (env.TEAMS_PLUGIN_STATE_DIR) return env.TEAMS_PLUGIN_STATE_DIR
  // Legacy alias, mirrors design.md naming.
  if (env.TEAMS_STATE_DIR) return env.TEAMS_STATE_DIR
  // Anthropic-published channel plugins (Telegram, Discord, iMessage) all
  // resolve to ~/.claude/channels/<name>. Stay consistent.
  return join(homedir(), '.claude', 'channels', 'teams')
}

/**
 * Read `<stateDir>/.env` and merge it into process.env. Real env wins so
 * operators can override per-launch.
 *
 * Security: the `.env` is forced to mode 0600 on every load. A loose mode
 * would mean any other user on the host can read the bot's client secret —
 * a credential equivalent to bot-impersonation.
 */
function loadEnvFile(envFile: string): void {
  let raw: string
  try {
    // Force owner-only perms before reading.
    // No-op on Windows (would need ACLs); harmless if file doesn't exist (we
    // skip via the catch below).
    chmodSync(envFile, 0o600)
    raw = readFileSync(envFile, 'utf8')
  } catch (err) {
    // Missing file is fine — operator may have set everything via real env.
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') return
    process.stderr.write(
      `teams channel: failed to read ${envFile}: ${(err as Error).message}\n`,
    )
    return
  }
  for (const line of raw.split('\n')) {
    // Empty lines and `# comments` are ignored; KEY=VALUE only. We don't
    // unquote — operators should write raw values.
    const m = line.match(/^([A-Z_][A-Z0-9_]*)=(.*)$/)
    if (!m) continue
    const [, key, value] = m
    if (key && value !== undefined && process.env[key] === undefined) {
      process.env[key] = value
    }
  }
}

/**
 * Resolve the public base URL for outbound file downloads (see
 * `Config.filesBaseUrl`). Never falls back to a fixed host: a link to any
 * host other than this install's own would send the download token (and,
 * through Microsoft's link prefetch, the request itself) to a third party.
 * Returns `null` and writes one stderr line when nothing usable is set.
 */
export function resolveFilesBaseUrl(env: NodeJS.ProcessEnv): string | null {
  const explicit = env.TEAMS_FILES_BASE_URL?.trim()
  if (explicit) {
    const url = parseHttpsUrl(explicit)
    if (url) return `${url.origin}${url.pathname.replace(/\/+$/, '')}`
    process.stderr.write(
      `teams channel: TEAMS_FILES_BASE_URL is not an https URL (got ${explicit}); send_file disabled\n`,
    )
    return null
  }
  const endpoint = env.TEAMS_BOT_ENDPOINT_URL?.trim()
  if (endpoint) {
    const url = parseHttpsUrl(endpoint)
    if (url) return `${url.origin}/files`
    process.stderr.write(
      `teams channel: TEAMS_BOT_ENDPOINT_URL is not an https URL (got ${endpoint}); send_file disabled\n`,
    )
    return null
  }
  process.stderr.write(
    'teams channel: no TEAMS_BOT_ENDPOINT_URL or TEAMS_FILES_BASE_URL set; send_file disabled\n',
  )
  return null
}

export function resolveSharePoint(
  env: NodeJS.ProcessEnv,
): { siteId: string; folder: string } | null {
  const siteId = env.TEAMS_SHAREPOINT_SITE_ID?.trim()
  if (!siteId) return null
  // A Graph site id: hostname,site-guid,web-guid.
  const guid = '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}'
  const label = '[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?'
  if (!new RegExp(`^${label}(?:\\.${label})+,${guid},${guid}$`).test(siteId) || (siteId.split(',')[0] ?? '').length > 253) {
    process.stderr.write(
      'teams channel: TEAMS_SHAREPOINT_SITE_ID is not a Graph site id; SharePoint upload stays off\n',
    )
    return null
  }
  const rawFolder = env.TEAMS_SHAREPOINT_FOLDER?.trim() || 'Teams bot files'
  const segments = rawFolder.split('/').filter(seg => seg !== '')
  const bad = (seg: string) =>
    seg === '.' || seg === '..' || /[\\:*?"<>|\x00-\x1f\x7f]/.test(seg)
  if (segments.length === 0 || segments.some(bad)) {
    process.stderr.write(
      'teams channel: TEAMS_SHAREPOINT_FOLDER is not a plain folder path; SharePoint upload stays off\n',
    )
    return null
  }
  return { siteId, folder: segments.join('/') }
}

export function resolveTimeZone(env: NodeJS.ProcessEnv): string | undefined {
  const value = env.TEAMS_PLUGIN_TZ?.trim()
  if (!value) return undefined
  try {
    new Intl.DateTimeFormat('en-CA', { timeZone: value })
    return value
  } catch {
    const shown = value.slice(0, 64).replace(/[^A-Za-z0-9_+\-/]/g, '?')
    process.stderr.write(
      `teams channel: TEAMS_PLUGIN_TZ "${shown}" is not a known time zone; using the host time zone\n`,
    )
    return undefined
  }
}

function parseHttpsUrl(raw: string): URL | null {
  try {
    const url = new URL(raw)
    return url.protocol === 'https:' && url.hostname ? url : null
  } catch {
    return null
  }
}

function required(env: NodeJS.ProcessEnv, key: string): string {
  const v = env[key]
  if (!v || v.trim() === '') {
    throw new Error(`teams channel: ${key} is required (set in env or <stateDir>/.env)`)
  }
  return v.trim()
}

/** An optional positive integer; digits only, so '10abc' or '1e3' is an error, not 10 or 1. */
function positiveInt(env: NodeJS.ProcessEnv, key: string, fallback: number, max = Number.MAX_SAFE_INTEGER): number {
  const raw = env[key]?.trim()
  if (!raw) return fallback
  if (!/^[1-9][0-9]*$/.test(raw) || !Number.isSafeInteger(Number(raw)) || Number(raw) > max) {
    throw new Error(`teams channel: ${key} must be a positive integer up to ${max} (got ${raw})`)
  }
  return Number(raw)
}

/**
 * Load and validate the plugin config. Throws on any required-key miss.
 *
 * The function is intentionally side-effect-light: it makes the state dir if
 * absent (mode 0700 — only the operator should be able to read pending state
 * and conversation references) and chmods .env, but does not start any
 * servers or write the allowlist. Callers do that.
 */
export function loadConfig(env: NodeJS.ProcessEnv = process.env): Config {
  const stateDir = resolveStateDir(env)
  // Make state dir owner-only — same hardening Telegram does.
  mkdirSync(stateDir, { recursive: true, mode: 0o700 })

  const envFile = join(stateDir, '.env')
  loadEnvFile(envFile)
  // Re-read after the file load — process.env is now fully populated.
  env = process.env

  const appId = required(env, 'TEAMS_BOT_APP_ID')
  const appPassword = required(env, 'TEAMS_BOT_APP_PASSWORD')
  const tenantId = required(env, 'TEAMS_BOT_TENANT_ID')

  const bindHost = env.TEAMS_PLUGIN_BIND_HOST?.trim() || '127.0.0.1'
  const portStr = env.TEAMS_PLUGIN_PORT?.trim() || '3979'
  const port = Number.parseInt(portStr, 10)
  if (!Number.isFinite(port) || port < 1 || port > 65535) {
    throw new Error(`teams channel: TEAMS_PLUGIN_PORT must be 1..65535 (got ${portStr})`)
  }

  // File dirs default UNDER the state dir, not the upstream
  // '/home/ccuser/workspace/...' hardcode (the cand1 author's path) -- that
  // crashes (ENOTSUP mkdir /home/ccuser) on every host where the user is not
  // 'ccuser' (i.e. all of them). The sendable root is a SUBDIR ('files'), so the
  // secrets in the state-dir root (.env, access.json, pending.json) stay OUTSIDE
  // the send boundary and cannot be exfiltrated; received + outbox live under it
  // so they remain re-sendable.
  const filesRoot = join(stateDir, 'files')
  const sendableFilesRoot =
    env.SENDABLE_FILES_ROOT?.trim() || filesRoot
  const receivedFilesDir =
    env.RECEIVED_FILES_DIR?.trim() || join(filesRoot, 'received-files')
  const outboxDir =
    env.OUTBOX_DIR?.trim() || join(filesRoot, 'outbox')

  const outboxTtlStr = env.OUTBOX_TTL_SECONDS?.trim() || '1800'
  const outboxTtlSeconds = Number.parseInt(outboxTtlStr, 10)
  if (!Number.isFinite(outboxTtlSeconds) || outboxTtlSeconds < 1) {
    throw new Error(
      `teams channel: OUTBOX_TTL_SECONDS must be a positive integer (got ${outboxTtlStr})`,
    )
  }

  let unmentionedFilterCmd = env.TEAMS_UNMENTIONED_FILTER_CMD?.trim() || undefined
  if (unmentionedFilterCmd !== undefined && !isAbsolute(unmentionedFilterCmd)) {
    process.stderr.write(
      'teams channel: TEAMS_UNMENTIONED_FILTER_CMD must be an absolute path; the unmentioned filter stays off\n',
    )
    unmentionedFilterCmd = undefined
  }
  const unmentionedFilterEnv = [...parseIdList(env.TEAMS_UNMENTIONED_FILTER_ENV)]
  // A longer timer delay overflows and fires at once, so cap at the max signed 32-bit int.
  const unmentionedFilterTimeoutMs = positiveInt(env, 'TEAMS_UNMENTIONED_FILTER_TIMEOUT_MS', 10000, 2147483647)
  const unmentionedHistoryLimit = positiveInt(env, 'TEAMS_UNMENTIONED_HISTORY_LIMIT', 20)

  let plannerPlanIds = parsePlannerPlanIds(env.TEAMS_PLANNER_PLAN_IDS)
  if (plannerPlanIds === null) {
    process.stderr.write(
      'teams channel: TEAMS_PLANNER_PLAN_IDS has an invalid plan id; create_planner_task stays off\n',
    )
    plannerPlanIds = new Set()
  }

  let ackText = parseAckText(env.TEAMS_ACK_TEXT)
  if (ackText === null) {
    process.stderr.write(
      'teams channel: TEAMS_ACK_TEXT must be 1-200 characters without control characters; the acknowledgement stays off\n',
    )
    ackText = undefined
  }
  let ackDelayMs = parseAckDelayMs(env.TEAMS_ACK_DELAY_MS)
  if (ackDelayMs === null) {
    process.stderr.write('teams channel: TEAMS_ACK_DELAY_MS must be an integer from 0 to 10000; using 3000\n')
    ackDelayMs = 3000
  }
  // The welcome stays on with a text that cannot be used: the built-in one is sent, with one line saying so.
  const welcome = parseFlag(env.TEAMS_WELCOME)
  let welcomeText = parseWelcomeText(env.TEAMS_WELCOME_TEXT)
  if (welcomeText === null) {
    process.stderr.write(
      'teams channel: TEAMS_WELCOME_TEXT must be 1-200 characters without control characters; using the default welcome\n',
    )
    welcomeText = undefined
  }
  let channelCreateTeams = parseTeamIds(env.TEAMS_CHANNEL_CREATE_TEAMS)
  if (channelCreateTeams === null) {
    process.stderr.write('teams channel: TEAMS_CHANNEL_CREATE_TEAMS has an invalid team id; create_channel stays off\n')
    channelCreateTeams = new Set()
  }

  let mentionTags = parseMentionTags(env.TEAMS_MENTION_TAGS)
  if (mentionTags === null) {
    process.stderr.write('teams channel: TEAMS_MENTION_TAGS has an invalid entry; tag mentions stay off\n')
    mentionTags = new Map()
  }

  return Object.freeze({
    unmentionedConversations: parseIdList(env.TEAMS_UNMENTIONED_CONVERSATIONS),
    ...(unmentionedFilterCmd !== undefined ? { unmentionedFilterCmd } : {}),
    ...(unmentionedFilterEnv.length > 0 ? { unmentionedFilterEnv } : {}),
    unmentionedFilterTimeoutMs,
    unmentionedHistoryLimit,
    messageActions: messageActionsEnabled(env),
    stateDir,
    proactiveChannels: proactiveChannelsFrom(env.TEAMS_PROACTIVE_CHANNELS),
    allowlistFile: join(stateDir, 'allowlist.json'),
    pendingFile: join(stateDir, 'pending.json'),
    appId,
    appPassword,
    appType: 'SingleTenant' as const,
    tenantId,
    bindHost,
    targetedMessages: targetedMessagesEnabled(env),
    port,
    inboundDebounceMs: parseInboundDebounceMs(env.TEAMS_INBOUND_DEBOUNCE_MS),
    receivedFilesDir,
    outboxDir,
    outboxTtlSeconds,
    sendableFilesRoot,
    filesBaseUrl: resolveFilesBaseUrl(env),
    plannerPlanIds,
    statusUpdates: parseFlag(env.TEAMS_STATUS_UPDATES),
    threadHistory: parseFlag(env.TEAMS_THREAD_HISTORY),
    ackText,
    ackDelayMs,
    welcome,
    welcomeTeam: welcome && parseFlag(env.TEAMS_WELCOME_TEAM),
    welcomeText: welcomeText ?? DEFAULT_WELCOME_TEXT,
    meetingEvents: parseFlag(env.TEAMS_MEETING_EVENTS),
    meetingConversations: parseIdList(env.TEAMS_MEETING_CONVERSATIONS),
    meetingTranscripts: parseFlag(env.TEAMS_MEETING_TRANSCRIPTS),
    channelCreateTeams,
    sharePoint: resolveSharePoint(env),
    timeZone: resolveTimeZone(env),
    activityFeed: env.TEAMS_ACTIVITY_FEED === '1',
    feedback: parseFlag(env.TEAMS_FEEDBACK),
    channelEvents: parseFlag(env.TEAMS_CHANNEL_EVENTS),
    channelAttachments: parseFlag(env.TEAMS_CHANNEL_ATTACHMENTS),
    channelEventTeams: parseIdList(env.TEAMS_CHANNEL_EVENT_TEAMS),
    mentionTags,
    backfill: parseFlag(env.TEAMS_BACKFILL),
    ...backfillTiming(env),
    decisionLog: parseFlag(env.TEAMS_DECISION_LOG),
    decisionLogMaxBytes: parseDecisionLogMaxBytes(env.TEAMS_DECISION_LOG_MAX_BYTES),
  })
}
