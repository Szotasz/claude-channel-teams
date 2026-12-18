/**
 * Bot Framework HTTP listener — the inbound side.
 *
 * Phase 2 implementation:
 *
 *   - Spins up a `Bun.serve` listener on TEAMS_PLUGIN_BIND_HOST:TEAMS_PLUGIN_PORT
 *     (loopback by default).
 *   - Routes POST /api/messages through CloudAdapter.process so the SDK's JWT
 *     validator runs before anything else. Failure → 401.
 *   - For each authenticated message activity:
 *       1. Pull `aadObjectId`, `conversation.id`, `text`, `from.name`,
 *          `conversation.tenantId`.
 *       2. Allowlist check — drop silently if not allowed (with one stderr
 *          line per unique rejected ID, matching the Telegram pattern).
 *       3. Tenant defence-in-depth: compare conversation.tenantId against the
 *          configured tenant. Drop mismatches.
 *       4. Capture the conversation reference so the outbound side can find
 *          its way back.
 *       5. Hand the payload to the channel-event sink.
 *   - Also exposes GET /health — unauthenticated, returns 200, lets the
 *     reverse proxy / Caddy / monitoring confirm reachability without an
 *     activity round-trip.
 *
 * We deliberately use `Bun.serve` instead of restify here. CloudAdapter's
 * `Request` and `Response` interfaces are minimal (see node_modules/botbuilder/
 * lib/interfaces/) — we adapt a Bun Request to that shape with a few-line shim.
 * Dropping restify saves two transitive trees and removes a dep we don't need.
 * Documented in docs/dependencies.md.
 */

import {
  CloudAdapter,
  TeamsInfo,
  TurnContext,
  asActivity,
  getConversationReference,
  removeRecipientMention,
  type Activity,
  type Attachment,
  type ConversationReference,
} from './sdk.js'
import { isFeedbackInvoke, parseFeedback, feedbackEventText } from './feedback.js'
import { createSendTracker, errorStatus, withSendRetry } from './sendRetry.js'

// The team-details lookup below runs in the background and is never awaited. It keeps the retry, but on its own
// tracker: the module-level one counts the sends that shutdown waits for, and a lookup is not one (a lookup that
// never answers held that count up, and with it shutdown, for its full wait).
const backgroundLookups = createSendTracker()
import { DEFAULT_WELCOME_TEXT, type Config } from '../config.js'
import type { Allowlist } from '../pairing/allowlist.js'
import type { PendingStore } from '../pairing/pair.js'
import type { PermissionRelay } from '../permission/relay.js'
import { PERMISSION_REPLY_RE } from '../permission/relay.js'
import { isPersonalReference, type ConversationRefStore } from './conversationRefs.js'
import type { ChannelRefStore } from './channelRefs.js'
import { channelEventFrom, channelEventText } from './channelEvents.js'
import { createWelcomeStore, WelcomeStateError, type WelcomeStore } from './welcomeStore.js'
import { join } from 'node:path'
import type { TypingPump } from './typingPump.js'
import type { Outbox } from './outbox.js'
import type { SeenMessages } from './seenMessages.js'
import { QUOTE_ID_RE } from './reply.js'
import { handleFilesRequest } from './filesRoute.js'
import type { DeliveredMessages } from './deliveredMessages.js'
import type { InboundIds } from './inboundIds.js'
import { invisibleMeta, stripInvisible } from './invisibleChars.js'
import { makeEarlyAckTurn, type ActivityTurn } from './earlyAck.js'
import { buildDialogTask, cardActionFrom, cardActionText, dialogInvokeFrom, dialogSubmitText } from './cardAction.js'
import { ADAPTIVE_CARD_CONTENT_TYPE } from './cards.js'
import { userViewInvokeFrom } from './userViews.js'
import { pollCard, pollVoteFrom, type Poll, type PollStore } from './poll.js'
import { meetingEventFrom, meetingEventText } from './meetingEvents.js'
import { meetingFromInfo, type MeetingStore } from './meetingTranscripts.js'
import { withHeldContext, type FilterDecision, type HeldMessages, type UnmentionedFilter } from './unmentionedFilter.js'
import { messageActionFrom } from './messageAction.js'
import type { ChannelTokenVerifier } from './channelToken.js'
import { isApprovalCardInvoke, isApprovalCardSubmit, type ApprovalForwarder } from './approvalCard.js'
import { attachmentSummary, emptyMessageNote } from './attachments.js'
import type { Decision, DecisionLog } from './decisionLog.js'
import type { TargetedInbound } from './targetedInbound.js'
import { attachmentRefIds, needsSharedFileLookup, type SharedFileLookup } from './sharedFiles.js'

/**
 * Optional pluggable attachment handler. The server wires the production
 * implementation (using `processAttachments` from ./attachments). Tests can
 * pass a fake to assert composition without touching the filesystem.
 */
export type AttachmentHandler = (
  attachments: Attachment[],
  fromName: string,
  messageText?: string,
) => Promise<{ annotations: string[] }>

export interface InboundQuote { messageId: string; senderName?: string; preview?: string; deleted: boolean }

function cleanQuoteField(v: unknown, max: number): string | undefined {
  if (typeof v !== 'string') return undefined
  const c = v.replace(/[\u0000-\u001F\u007F-\u009F]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max)
  return c.length > 0 ? c : undefined
}

/** The first quotedReply entity of an activity, cleaned; undefined when there is none or its messageId is invalid. */
export function inboundQuote(entities: unknown): InboundQuote | undefined {
  if (!Array.isArray(entities)) return undefined
  const e = entities.find(
    x => x && typeof x === 'object' && (x as any).type === 'quotedReply' &&
      (x as any).quotedReply && typeof (x as any).quotedReply === 'object',
  ) as { quotedReply: Record<string, unknown> } | undefined
  if (!e) return undefined
  const q = e.quotedReply
  if (typeof q.messageId !== 'string' || !QUOTE_ID_RE.test(q.messageId)) return undefined
  return {
    messageId: q.messageId,
    senderName: cleanQuoteField(q.senderName, 100),
    preview: cleanQuoteField(q.preview, 300),
    deleted: q.isReplyDeleted === true,
  }
}

/** The text with every <quoted messageId="..."/> placeholder removed and the result trimmed. */
export function stripQuotePlaceholders(text: string): string {
  return text.replace(/<quoted\s+messageId="[^"]*"\s*\/>/g, '').trim()
}

/**
 * Sink type — what the adapter pushes when an inbound message clears the gate.
 * The server wires this to `mcp.notification(...)`. Keeping the interface
 * narrow means we can unit-test the adapter without spinning up MCP.
 */
export type ChannelEventSink = (event: {
  text: string
  conversationId: string
  aadObjectId: string
  tenantId: string
  fromName: string
  messageId?: string
  quotedMessageId?: string
  ts?: string
  /** Group context only: whether the bot was @mentioned. Undefined in 1:1 chats. */
  mentioned?: boolean
  /** Set when the event is about an earlier message: an edit / restore / delete, or a user's reaction to it. */
  messageEvent?: 'edited' | 'restored' | 'deleted' | 'reaction'
  /** true for a team channel or a group chat (the same isGroupContext the mention gate uses). */
  isGroup?: boolean
  teamId?: string
  teamName?: string
  /** The Teams channel (channelData.channel), not the Bot Framework channelId 'msteams'. */
  teamsChannelId?: string
  teamsChannelName?: string
  /** The root message id of a channel thread (the `;messageid=` part of the conversation id). */
  threadId?: string
  replyToId?: string
  /** Display names of the people @mentioned in the message, the bot itself excluded. */
  mentions?: string[]
  /** Set by withInvisibleStripped when invisible characters were removed from `text`. */
  invisible?: { tag: number; zwsp: number; bidi: number; bom: number }
  /** True when the inbound activity carried attachments (their notes are already in `text`). */
  hasAttachments?: boolean
  /** Set by the inbound debouncer when several quick messages were merged into this one. */
  merged?: { count: number; messageIds: string[] }
  cardAction?: { kind: 'execute' | 'submit' | 'dialog'; verb?: string }
  /** Set when the event is a Teams meeting start or end (not a message). Values are already cleaned. */
  meetingEvent?: { kind: 'started' | 'ended'; title?: string; meetingType?: string; meetingId?: string; time?: string }
  /** Set when the event is a message action submitted from a message's "..." menu (the cleaned command id). */
  messageAction?: string
  /** Set when the event is a feedback click on an earlier bot message (message_id). */
  feedback?: 'like' | 'dislike'
  /** Set when the event is a channel change in a team (not a message). */
  channelEvent?: { kind: 'created' | 'renamed' | 'deleted' | 'restored'; channelId: string; channelName?: string; teamId?: string }
  /** True when the message was recovered by the Graph backfill, not delivered live by Teams. */
  backfilled?: boolean
  /** Shared conversation only: the message was a targeted (private) one. */
  targeted?: boolean
  /** Set when the event is the final result of a poll this bot created (closed by its time limit). */
  pollClosed?: string
}) => void

// The most mention names one event carries.
export const MAX_MENTION_NAMES = 20
// The most characters the mention names take, joined with ', '.
export const MAX_MENTIONS_CHARS = 200

// Meta values end up as attributes of the <channel> tag. Team, channel and user names are set by people
// in the tenant, so they are untrusted: no double quotes, angle brackets, control characters (C0, C1) or
// bidi controls, tag characters (except the three RGI flags), zero-width spaces, word joiners and BOM, bounded length.
export function metaText(value: unknown, max = 200): string | undefined {
  if (typeof value !== 'string') return undefined
  const bounded = stripInvisible(value.replace(/[\u0000-\u001f\u007f-\u009f\u202a-\u202e\u2066-\u2069"<>]/g, ' '))
    .text
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, max)
    .replace(/[\ud800-\udbff]$/, '')
  // The bound counts UTF-16 units and can cut a kept RGI flag: strip again, so no partial tag run survives.
  const cleaned = stripInvisible(bounded).text.trim()
  return cleaned === '' ? undefined : cleaned
}

function isPlainObject(v: unknown): v is Record<string, unknown> { return typeof v === 'object' && v !== null && !Array.isArray(v) }

export function threadIdFromConversationId(conversationId: string): string | undefined {
  const marker = ';messageid='
  const i = conversationId.indexOf(marker)
  if (i < 0) return undefined
  const rest = conversationId.slice(i + marker.length)
  const end = rest.indexOf(';')
  return metaText(end < 0 ? rest : rest.slice(0, end))
}

/** merged_count, and merged_message_ids built from the ids that survive metaText one by one (an id that sanitises
 *  to nothing is left out, and the key is omitted when none is left), whole ids only, at most 1000 characters. */
function mergedMeta(merged: { count: number; messageIds: string[] }): Record<string, string> {
  const ids = merged.messageIds.map(id => metaText(id, 200)).filter((id): id is string => id !== undefined)
  // Whole ids only: the next id goes in only if the joined value stays within 1000 characters.
  let joined = ''
  for (const id of ids) {
    const next = joined === '' ? id : `${joined},${id}`
    if (next.length > 1000) break
    joined = next
  }
  return { merged_count: String(merged.count), ...(joined !== '' ? { merged_message_ids: joined } : {}) }
}

/** The meta of the channel notification for one event. Keys are snake_case: Claude Code drops a key that is not [A-Za-z0-9_]+. */
export function channelEventMeta(event: Parameters<ChannelEventSink>[0]): Record<string, string> {
  return {
    aad_object_id: event.aadObjectId,
    conversation_id: event.conversationId,
    tenant_id: event.tenantId,
    from_name: stripInvisible(event.fromName).text,
    ...(event.messageId ? { message_id: event.messageId } : {}),
    ...(event.quotedMessageId ? { quoted_message_id: event.quotedMessageId } : {}),
    ...(event.ts ? { ts: event.ts } : {}),
    ...(event.messageEvent ? { message_event: event.messageEvent } : {}),
    ...(event.messageAction ? { message_action: event.messageAction } : {}),
    ...(event.feedback ? { feedback: event.feedback } : {}),
    ...(event.mentioned !== undefined ? { mentioned: event.mentioned ? 'true' : 'false' } : {}),
    ...(event.targeted ? { targeted: 'true' } : {}),
    ...(event.pollClosed ? { poll_closed: event.pollClosed } : {}),
    ...(event.cardAction ? { card_action: event.cardAction.kind, ...(event.cardAction.verb ? { action_verb: event.cardAction.verb } : {}) } : {}),
    ...(event.isGroup !== undefined ? { is_group: String(event.isGroup) } : {}),
    ...(event.teamId !== undefined ? { team_id: event.teamId } : {}),
    ...(event.teamName !== undefined ? { team_name: event.teamName } : {}),
    ...(event.teamsChannelId !== undefined ? { channel_id: event.teamsChannelId } : {}),
    ...(event.teamsChannelName !== undefined ? { channel_name: event.teamsChannelName } : {}),
    ...(event.channelEvent
      ? {
          channel_event: event.channelEvent.kind,
          channel_id: event.channelEvent.channelId,
          ...(event.channelEvent.channelName ? { channel_name: event.channelEvent.channelName } : {}),
          ...(event.channelEvent.teamId ? { team_id: event.channelEvent.teamId } : {}),
        }
      : {}),
    ...(event.threadId !== undefined ? { thread_id: event.threadId } : {}),
    ...(event.replyToId !== undefined ? { reply_to_id: event.replyToId } : {}),
    ...(event.mentions !== undefined ? { mentions: event.mentions.join(', ') } : {}),
    ...(event.merged ? mergedMeta(event.merged) : {}),
    ...(event.backfilled ? { backfilled: 'true' } : {}),
    ...(event.invisible ? invisibleMeta(event.invisible) : {}),
    ...(event.meetingEvent
      ? {
          meeting_event: event.meetingEvent.kind,
          ...(event.meetingEvent.title !== undefined ? { meeting_title: event.meetingEvent.title } : {}),
          ...(event.meetingEvent.meetingType !== undefined ? { meeting_type: event.meetingEvent.meetingType } : {}),
          ...(event.meetingEvent.meetingId !== undefined ? { meeting_id: event.meetingEvent.meetingId } : {}),
          ...(event.meetingEvent.time !== undefined ? { meeting_time: event.meetingEvent.time } : {}),
        }
      : {}),
  }
}

/** Hook the adapter calls when an unknown sender needs the pairing DM sent. */
export type PairingDmSender = (
  conversationReference: Partial<ConversationReference>,
  text: string,
) => Promise<void>

function pairingText(decision: {
  action: string
  entry: { code: string }
}): string {
  const lead = decision.action === 'send_reminder' ? 'Still pending' : 'Hi'
  return (
    `${lead} — this bot is gated. Ask the operator to run ` +
    `/teams:access pair ${decision.entry.code} in their terminal. ` +
    `Show this code: ${decision.entry.code}.`
  )
}

export interface AdapterDeps {
  /** Whether feedback clicks are delivered (TEAMS_FEEDBACK). Optional so existing tests still wire. */
  feedback?: boolean
  config: Config
  /** Whether channel events are delivered (TEAMS_CHANNEL_EVENTS). Optional so existing tests still wire. */
  channelEvents?: boolean
  adapter: CloudAdapter
  allowlist: Allowlist
  refs: ConversationRefStore
  onEvent: ChannelEventSink
  /** Phase 3 — pending pairings store. Optional so existing tests still wire. */
  pending?: PendingStore
  /** Phase 3 — permission relay. Optional so existing tests still wire. */
  permission?: PermissionRelay
  /** Phase 3 — send a pairing DM through CloudAdapter. Optional for tests. */
  sendPairingDm?: PairingDmSender
  /**
   * Send the pairing code as a targeted message to the sender inside a shared
   * conversation. Undefined = targeted messages off.
   */
  sendPairingTargeted?: PairingDmSender
  /**
   * Attachment handler. When set, attachments on inbound messages are
   * downloaded and an annotation per file is appended to the text. Optional
   * so existing gate tests don't need to wire it; production server always
   * sets it.
   */
  attachments?: AttachmentHandler
  /** Downloads files shared in a channel or group chat (Graph). Injectable for tests. */
  sharedFiles?: (lookup: SharedFileLookup, fromName: string) => Promise<{ annotations: string[] }>
  /** Persisted per-channel references for post_to_channel. Optional. */
  channelRefs?: ChannelRefStore
  /** Optional typing-indicator pump. Started after the gate passes so the
   *  Teams user sees "is typing…" while Claude works. Optional so existing
   *  tests still wire. */
  typingPump?: TypingPump
  /** Outbox for outbound file downloads. When set, the listener serves
   *  `GET /files/<token>` from this store. Optional so existing tests still
   *  wire. */
  outbox?: Outbox
  /** Messages already delivered to Claude; edit/delete/restore events are only
   *  forwarded for these. Optional so existing tests still wire. */
  deliveredMessages?: DeliveredMessages
  /** Ids of inbound messages already received; a repeated delivery of the same message is dropped. Optional so
   *  existing tests still wire. */
  inboundIds?: InboundIds
  /** Person -> user MRI, filled from allowlisted inbound activities. Optional so existing tests still wire. */
  knownUsers?: { set(aadObjectId: string, mri: string): void }
  /** User-specific views; a refresh invoke with the reserved verb is answered from here. Optional for tests. */
  userViews?: { cardFor(viewId: string, aadObjectId: string): Record<string, unknown> | undefined }
  /** Poll votes; a click on a poll card button is recorded here, never sent to Claude. A vote counts only in the conversation the poll was posted to. Optional for tests. */
  polls?: Pick<PollStore, 'vote' | 'get'>
  /** Called after a recorded poll vote, with the updated poll. Not awaited: the SDK writes an invoke's HTTP answer only after the whole turn, so the card update for everyone runs outside the turn. Optional for tests. */
  onPollVote?: (poll: Poll) => void
  /** Whether meeting start / end events are delivered (TEAMS_MEETING_EVENTS). Optional so existing
   *  tests still wire. */
  meetingEvents?: boolean
  /** Meetings this channel saw an event for, so get_meeting_transcript can find their transcript. Optional so existing
   *  tests still wire. */
  meetingStore?: MeetingStore
  /** Looks up a meeting's Graph id and organizer; defaults to TeamsInfo.getMeetingInfo. Injectable for tests. */
  getMeetingInfo?: (ctx: TurnContext, meetingId: string) => Promise<unknown>
  /** How long the meeting-info lookup after a meeting event may take, in milliseconds (default 5000).
   *  A lookup that takes longer is given up on. Injectable so tests can use a short one. */
  meetingInfoTimeoutMs?: number
  /** Remembers the team AAD group id per channel (for thread history). Optional. */
  teamGroups?: { set(channelId: string, groupId: string): void; get(channelId: string): string | undefined }
  /** Records the ids of delivered messages per conversation, for outbound quote checks. A quoted message's id is
   *  not recorded: nothing proves it belongs to this conversation. */
  seenMessages?: SeenMessages
  /** Optional filter for unmentioned messages (TEAMS_UNMENTIONED_FILTER_CMD). Only used
   *  together with heldMessages; without them every unmentioned message that passes the
   *  gates is delivered, as before. */
  unmentionedFilter?: UnmentionedFilter
  /** Where the messages the filter holds back wait for the next delivered message in the
   *  same conversation. */
  heldMessages?: HeldMessages
  /** Optional text-free decision log (TEAMS_DECISION_LOG): one line per gate outcome of a message turn. */
  decisions?: DecisionLog
  /** The same live channel -> team map as `teamGroups`, passed by the server when only TEAMS_BACKFILL is on (the
   *  Graph poll resolves a channel to its team through it, and no tool needs the lookup then). */
  backfillTeamGroups?: { set(channelId: string, groupId: string): void; get(channelId: string): string | undefined }
  /** Memory of inbound targeted messages. Optional so existing tests still wire. */
  targetedInbound?: TargetedInbound
}

/** Set of AAD IDs we've already logged a "rejected" line for. */
const rejectedSeen = new Set<string>()
/** Senders already told (once) to pair in a 1:1 chat instead of a shared one. */
const groupPairingHinted = new Set<string>()

const REACTION_TYPE_RE = /^[a-z0-9_]{1,40}$/

function reactionTypes(list: unknown): string[] {
  if (!Array.isArray(list)) return []
  const out: string[] = []
  for (const el of list) {
    if (!el || typeof el !== 'object') continue
    const t = (el as { type?: unknown }).type
    if (typeof t === 'string' && REACTION_TYPE_RE.test(t)) out.push(t)
    if (out.length >= 10) break
  }
  return out
}

/** Text for an inbound user reaction, or undefined when nothing valid remains. */
export function reactionEventText(activity: {
  reactionsAdded?: unknown
  reactionsRemoved?: unknown
}): string | undefined {
  const added = reactionTypes(activity.reactionsAdded)
  const removed = reactionTypes(activity.reactionsRemoved)
  const lines: string[] = []
  if (added.length > 0) lines.push(`[Reaction] added: ${added.join(', ')}`)
  if (removed.length > 0) lines.push(`[Reaction] removed: ${removed.join(', ')}`)
  return lines.length > 0 ? lines.join('\n') : undefined
}

/**
 * Adapt a Bun-native fetch-style Request to the minimal `Request` interface
 * CloudAdapter expects. The SDK only reads `body`, `headers`, and `method`.
 * `body` must be the parsed JSON (the SDK throws if it gets a stream).
 */
class MalformedBodyError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'MalformedBodyError'
  }
}

async function toBotRequest(req: Request): Promise<{ body: unknown; headers: Record<string, string>; method: string }> {
  // Lowercase all headers so the SDK finds 'authorization' regardless of how
  // the upstream proxy capitalised it.
  const headers: Record<string, string> = {}
  req.headers.forEach((v, k) => {
    headers[k.toLowerCase()] = v
  })
  const raw = await req.text()
  if (raw.length === 0) {
    throw new MalformedBodyError('empty request body')
  }
  let body: unknown
  try {
    body = JSON.parse(raw)
  } catch {
    throw new MalformedBodyError('request body is not valid JSON')
  }
  if (!body || typeof body !== 'object') {
    throw new MalformedBodyError('request body must be a JSON object')
  }
  // CloudAdapter requires `type` on the activity; without it the framework
  // throws a stack-trace-style 500. Fail at the door with a 400 so random
  // scanners don't pollute the audit log.
  if (typeof (body as { type?: unknown }).type !== 'string') {
    throw new MalformedBodyError('request body is missing required activity.type')
  }
  return { body, headers, method: req.method }
}

/**
 * Build the minimal `Response` shape CloudAdapter requires, accumulating the
 * outcome so we can return a Bun-native `Response` once `end()` is called.
 *
 * The SDK calls `.status(n)`, `.header(name, val)`, `.send(body)`, `.end()`
 * in that order. We resolve a single promise on `.end()` so the caller can
 * await the response.
 */
function makeResponseSink(): {
  res: {
    socket: unknown
    status: (code: number) => unknown
    header: (name: string, value: unknown) => unknown
    setHeader: (name: string, value: unknown) => unknown
    send: (...args: unknown[]) => unknown
    end: (...args: unknown[]) => unknown
    readonly headersSent: boolean
    readonly writableEnded: boolean
  }
  done: Promise<Response>
} {
  let statusCode = 200
  const headers = new Headers()
  let body: BodyInit | undefined
  let ended = false
  let resolve!: (r: Response) => void
  const done = new Promise<Response>(r => (resolve = r))
  const res = {
    // CloudAdapter never uses `socket` for non-WS POSTs but the type
    // demands it exists.
    socket: undefined,
    status(code: number) {
      statusCode = code
      return res
    },
    header(name: string, value: unknown) {
      headers.set(name, String(value))
      return res
    },
    // The Agents SDK (TEAMSSDK1126) writes through setHeader and checks headersSent / writableEnded before writing.
    setHeader(name: string, value: unknown) {
      headers.set(name, String(value))
      return res
    },
    get headersSent() {
      return ended
    },
    get writableEnded() {
      return ended
    },
    send(...args: unknown[]) {
      if (args.length === 0) return res
      const v = args[0]
      if (v === undefined || v === null) return res
      if (typeof v === 'string') {
        body = v
      } else if (v instanceof Uint8Array || v instanceof ArrayBuffer) {
        body = v as BodyInit
      } else {
        if (!headers.has('content-type')) headers.set('content-type', 'application/json')
        body = JSON.stringify(v)
      }
      return res
    },
    end(...args: unknown[]) {
      // Some callers pass the body to .end() directly.
      if (args.length > 0 && args[0] !== undefined && body === undefined) {
        res.send(...args)
      }
      ended = true
      resolve(new Response(body ?? null, { status: statusCode, headers }))
      return res
    },
  }
  return { res, done }
}

/** The channel / chat part of a conversation id (drops ';messageid=...'). */
export function baseConversationId(conversationId: string): string {
  const i = conversationId.indexOf(';')
  return i === -1 ? conversationId : conversationId.slice(0, i)
}

/**
 * What a turn gets. A message turn gets only the activity, because makeEarlyAckTurn may run it after botbuilder
 * revoked the context; an invoke turn (a card Action.Execute) is never queued there and keeps the whole context,
 * because its answer goes back through it.
 */
export type InboundTurn = Pick<TurnContext, 'activity'> | TurnContext

/** Whether this turn's invoke was answered, and the context it is answered through (none for an activity-only turn). */
type InvokeState = { answered: boolean; ctx: TurnContext | undefined }

/** The context an invoke is answered through; a turn that carries only its activity has none. */
function invokeContext(ctx: InboundTurn): TurnContext | undefined {
  return ctx.activity.type === 'invoke' && 'sendActivity' in ctx ? ctx : undefined
}

async function respondToCardInvoke(ctx: TurnContext, message: string) {
  await ctx.sendActivity(asActivity({
    type: 'invokeResponse',
    value: { status: 200, body: { statusCode: 200, type: 'application/vnd.microsoft.activity.message', value: message } },
  }))
}

async function respondWithCard(ctx: TurnContext, card: Record<string, unknown>) {
  await ctx.sendActivity(asActivity({
    type: 'invokeResponse',
    value: { status: 200, body: { statusCode: 200, type: ADAPTIVE_CARD_CONTENT_TYPE, value: card } },
  }))
}

async function respondToTaskInvoke(ctx: TurnContext, body: unknown) {
  await ctx.sendActivity(asActivity({ type: 'invokeResponse', value: { status: 200, body } }))
}

/**
 * Build the turn handler that bridges the SDK's TurnContext to our gate + sink.
 *
 * Exported so the unit tests can call it directly with a synthesised
 * TurnContext — bypassing the JWT validator (which requires Microsoft-signed
 * tokens, impractical to produce in tests).
 */
export function makeTurnHandler(deps: AdapterDeps): (ctx: InboundTurn) => Promise<void> {
  // The team-id map the listener fills: `teamGroups` (thread history / activity feed) or, when only the backfill
  // poll needs it, the same map the server passes as `backfillTeamGroups`.
  const teamGroups = deps.teamGroups ?? deps.backfillTeamGroups
  // Per conversation: the filter decision still running for the latest unmentioned message.
  // A later message in that conversation waits for it, so a held message is always in the
  // context of the message that follows it.
  const filterTails = new Map<string, Promise<FilterDecision>>()
  // The optional decision log (TEAMS_DECISION_LOG): one text-free line per gate outcome of a MESSAGE turn, so a
  // lost message can be traced without keeping message content on disk. No-op when the operator did not opt in,
  // and silent for everything that is not a message activity (reactions, card clicks, meeting / channel events).
  const note = (decision: Decision, reason: string, a: Activity): void => {
    if (!deps.decisions || a.type !== 'message') return
    deps.decisions.record({
      decision,
      reason,
      source: isPlainObject(a.channelData) && (a.channelData as { backfilled?: unknown }).backfilled === true ? 'backfill' : 'live',
      messageId: typeof a.id === 'string' && a.id.length > 0 ? a.id : undefined,
      conversationId: a.conversation?.id,
    })
  }
  // An Action.Execute invoke must always be answered (no answer = HTTP 501): every path of turn() that does not answer
  // it, the early drops and a throw included, gets 'Not allowed.' here.
  const handle = async function answeredTurn(ctx: InboundTurn) {
    const invoke = { answered: false, ctx: invokeContext(ctx) }
    const later: Promise<void>[] = []
    try {
      await turn(ctx, invoke, later)
    } finally {
      // The welcome is awaited before the turn ends, while the turn's context is still live.
      await Promise.allSettled(later)
      const card = cardActionFrom(ctx.activity)
      if (card && card.kind !== 'submit' && !invoke.answered) await answer(invoke, c => respondToCardInvoke(c, 'Not allowed.'))
      // Any task/* invoke, also one this code does not know, gets a task-format answer.
      const taskInvoke = ctx.activity.type === 'invoke' && typeof ctx.activity.name === 'string' && ctx.activity.name.startsWith('task/')
      if (taskInvoke && !invoke.answered) {
        await answer(invoke, c => respondToTaskInvoke(c, { task: { type: 'message', value: 'Not allowed.' } }))
      }
      // A composeExtension invoke must be answered within five seconds; "no response" is status 200 without a body.
      if (!invoke.answered && ctx.activity.type === 'invoke' && ctx.activity.name?.startsWith('composeExtension/')) {
        await answer(invoke, respondEmptyInvoke)
      }
    }
  }

  async function answer(invoke: InvokeState, respond: (ctx: TurnContext) => Promise<void>) {
    invoke.answered = true
    if (invoke.ctx) await respond(invoke.ctx)
    else process.stderr.write('teams channel: card action without an invoke context, not answered\n')
  }

  async function respondEmptyInvoke(ctx: TurnContext) {
    try {
      await ctx.sendActivity(asActivity({ type: 'invokeResponse', value: { status: 200 } }))
    } catch (err) {
      process.stderr.write(`teams channel: invoke response failed: ${err}\n`)
    }
  }

  // The welcome state (TEAMS_WELCOME), `<stateDir>/welcome-state.json`. Made on the first turn that is eligible for
  // a welcome: with the feature off, or while nobody installs the bot, that file is never touched.
  let welcomeStore: WelcomeStore | undefined

  /**
   * The welcome message on installation (TEAMS_WELCOME). It runs for an installation update or a conversation
   * update only, and before any sender check: an installation has no sender to allowlist. It only sends: no event,
   * no conversation reference, no allowlist or pairing change. The claim is made once per conversation and its one
   * send is retried on transient errors by withSendRetry; a retry after a timeout whose message did arrive can show
   * the welcome twice, and a send that still fails, or a crash after the claim, means no welcome. A broken state
   * file is logged by its WelcomeStateError message, which carries no input (no path, id or file content).
   * It never rejects.
   */
  async function welcome(a: Activity, ctx: InboundTurn): Promise<void> {
    const config = deps.config
    // Opt-in, and only by exactly true: a config without the field (older test configs) is off.
    if (config.welcome !== true || a.channelId !== 'msteams') return
    // A: the bot was installed, or an existing installation was upgraded in place. Any other action (remove,
    // remove-upgrade) is not an installation; the comparison is exact.
    const installed = a.type === 'installationUpdate' && (a.action === 'add' || a.action === 'add-upgrade')
    // B: a conversation update that adds the bot itself: a member whose id is exactly the recipient's. People being
    // added, and a malformed list, are not an installation.
    const recipientId: unknown = a.recipient?.id
    const members: unknown = a.membersAdded
    const botAdded = a.type === 'conversationUpdate' && typeof recipientId === 'string' && recipientId !== ''
      && Array.isArray(members) && members.some(member => isPlainObject(member) && member.id === recipientId)
    if (!installed && !botAdded) return
    // The key is the whole conversation id as it arrived: a thread of a channel is a conversation of its own, and
    // nothing is cut off, lower-cased or otherwise normalised.
    const conversationId = a.conversation?.id
    if (typeof conversationId !== 'string' || conversationId.trim() === '') return
    // Where this is comes from conversation.conversationType alone. A 1:1 chat needs the welcome; a channel or a
    // group chat needs the team flag as well. A missing or unknown type gets nothing: isGroup and the id shape do
    // not make a conversation a shared one here.
    const conversationType: unknown = a.conversation?.conversationType
    const shared = conversationType === 'channel' || conversationType === 'groupChat'
    if (conversationType !== 'personal' && !shared) return
    if (shared && !(config.welcome === true && config.welcomeTeam === true)) return
    // The tenant rule of channel and meeting events: only a non-empty string counts, in either place, and one that
    // disagrees with the pinned tenant means no welcome. Both absent is allowed.
    const rawConvTenant: unknown = a.conversation?.tenantId
    const convTenant = typeof rawConvTenant === 'string' && rawConvTenant !== '' ? rawConvTenant : undefined
    const dataTenant = isPlainObject(a.channelData) && isPlainObject(a.channelData.tenant)
      && typeof a.channelData.tenant.id === 'string' && a.channelData.tenant.id !== '' ? a.channelData.tenant.id : undefined
    const pinned = config.tenantId ? config.tenantId.toLowerCase() : undefined
    if (pinned && [convTenant, dataTenant].some(t => t !== undefined && t.toLowerCase() !== pinned)) return
    // makeEarlyAckTurn queues message turns only, so this turn keeps its live context. One that carries nothing but
    // the activity has nowhere to send from, and claims nothing.
    if (!('sendActivity' in ctx) || typeof ctx.sendActivity !== 'function') return
    // Claimed once, before the first attempt, and kept whatever the send does: the welcome is never resent by a
    // later turn; only withSendRetry repeats the one send on a transient error.
    let claimed = false
    try {
      welcomeStore ??= createWelcomeStore(join(config.stateDir, 'welcome-state.json'))
      claimed = welcomeStore.claim(conversationId)
    } catch (err) {
      process.stderr.write(`teams channel: welcome failed: ${err instanceof WelcomeStateError ? err.message : 'unexpected state error'}\n`)
      return
    }
    if (!claimed) return
    try {
      const text = config.welcomeText ?? DEFAULT_WELCOME_TEXT
      await withSendRetry('welcome', () => ctx.sendActivity(asActivity({ type: 'message', text, textFormat: 'plain' })))
    } catch (err) {
      const status = errorStatus(err)
      process.stderr.write(`teams channel: welcome failed: send error${typeof status === 'number' ? ` (HTTP ${status})` : ''}\n`)
    }
  }

  async function turn(ctx: InboundTurn, invoke: InvokeState, later: Promise<void>[]) {
    const a = ctx.activity
    // Diagnostic: log every inbound so we know what arrived.
    process.stderr.write(
      `teams channel: inbound type=${a.type} from=${a.from?.aadObjectId ?? '<none>'} convId=${a.conversation?.id?.slice(0, 20) ?? '<none>'} text=${JSON.stringify((a.text ?? '').slice(0, 60))}\n`,
    )
    if (a.type === 'message') {
      // Count and content types only: no URL, token or file name (TEAMSIMGEMPTY1120).
      const { count, types } = attachmentSummary(a.attachments)
      process.stderr.write(`teams channel: inbound attachments count=${count} types=${types.length > 0 ? types.join(',') : 'none'}\n`)
    }
    const card = cardActionFrom(a)
    const dialog = dialogInvokeFrom(a)
    // We only care about message activities in v1. Conversation update,
    // typing, etc. are ignored — they don't carry a payload Claude needs.
    const eventType = (a.channelData as { eventType?: unknown } | undefined)?.eventType
    const messageEvent: 'edited' | 'restored' | 'deleted' | undefined =
      a.type === 'messageUpdate' && eventType === 'editMessage' ? 'edited'
      : a.type === 'messageUpdate' && eventType === 'undeleteMessage' ? 'restored'
      : a.type === 'messageDelete' && eventType === 'softDeleteMessage' ? 'deleted'
      : undefined
    // Meeting start / end (an 'event' activity, delivered only with the RSC
    // meeting permissions and TEAMS_MEETING_EVENTS). Runs before the message
    // path: there is no sender to allowlist (the conversation must be on
    // TEAMS_MEETING_CONVERSATIONS) and no mention to strip.
    const meeting = meetingEventFrom(a)
    if (meeting !== undefined) {
      if (!deps.meetingEvents) return
      if (meeting === null) {
        process.stderr.write('teams channel: drop — meeting event without a value object\n')
        return
      }
      // Both places can name the tenant. Only a non-empty string counts, and any one of them that disagrees with the
      // pinned tenant drops the event (an empty conversation.tenantId must not hide a foreign channelData tenant).
      const rawConvTenant: unknown = a.conversation?.tenantId
      const convTenant = typeof rawConvTenant === 'string' && rawConvTenant !== '' ? rawConvTenant : undefined
      const dataTenant = isPlainObject(a.channelData) && isPlainObject(a.channelData.tenant)
        && typeof a.channelData.tenant.id === 'string' && a.channelData.tenant.id !== '' ? a.channelData.tenant.id : undefined
      const pinned = deps.config.tenantId ? deps.config.tenantId.toLowerCase() : undefined
      if (pinned && [convTenant, dataTenant].some(t => t !== undefined && t.toLowerCase() !== pinned)) {
        process.stderr.write('teams channel: drop — meeting event from another tenant\n')
        return
      }
      const evTenant = convTenant ?? dataTenant
      const rawConversation: unknown = a.conversation?.id
      if (typeof rawConversation !== 'string' || rawConversation === '') {
        process.stderr.write('teams channel: drop — meeting event without conversation.id\n')
        return
      }
      const evConversation = rawConversation
      // No sender to allowlist: the conversation itself must be opted in (TEAMS_MEETING_CONVERSATIONS, no wildcard).
      // A '*' entry matches nothing, not even a conversation whose id is literally '*'.
      const evBase = baseConversationId(evConversation)
      if (evBase === '*' || deps.config.meetingConversations?.has(evBase) !== true) {
        process.stderr.write('teams channel: drop — meeting event from a conversation not in TEAMS_MEETING_CONVERSATIONS\n')
        return
      }
      const title = metaText(meeting.title)
      const meetingType = metaText(meeting.meetingType, 40)
      const meetingId = metaText(meeting.meetingId, 300)
      // A malformed timestamp must not throw in the turn handler: the event is delivered without ts.
      const when = a.timestamp ? new Date(a.timestamp) : undefined
      deps.onEvent({
        text: meetingEventText({ kind: meeting.kind, title }),
        conversationId: evConversation,
        // Empty on purpose: elsewhere aad_object_id is an allowlisted sender, and a meeting event has none.
        aadObjectId: '',
        tenantId: evTenant ?? deps.config.tenantId,
        fromName: '',
        ts: when && !Number.isNaN(when.getTime()) ? when.toISOString() : undefined,
        meetingEvent: {
          kind: meeting.kind,
          ...(title !== undefined ? { title } : {}),
          ...(meetingType !== undefined ? { meetingType } : {}),
          ...(meetingId !== undefined ? { meetingId } : {}),
          ...(meeting.time !== undefined ? { time: meeting.time } : {}),
        },
      })
      // Remember the meeting's Graph id and organizer so get_meeting_transcript can find its transcript later. A failed
      // lookup must not affect the delivered event, and a hanging one must not hold the turn open.
      // makeEarlyAckTurn queues only message turns, so a meeting event keeps its whole context; this narrows the type.
      const fullCtx = 'sendActivity' in ctx ? ctx : undefined
      if (deps.meetingStore && meetingId !== undefined && meeting.meetingId !== undefined && fullCtx) {
        let timedOut = false
        let stopTimer = (): void => {}
        try {
          // Inside the try, so a lookup that throws synchronously is a failed lookup too.
          const lookup = (deps.getMeetingInfo ?? ((c: TurnContext, id: string) => TeamsInfo.getMeetingInfo(c, id)))(fullCtx, meeting.meetingId)
          const info = await new Promise<unknown>((resolve, reject) => {
            const timer = setTimeout(() => {
              timedOut = true
              process.stderr.write('teams channel: meeting info lookup timed out\n')
              resolve(undefined)
            }, deps.meetingInfoTimeoutMs ?? 5000)
            stopTimer = () => clearTimeout(timer)
            lookup.then(resolve, reject)
          })
          stopTimer()
          // A result (or a rejection) that arrives after the timeout is ignored.
          if (!timedOut) {
            const m = meetingFromInfo(info)
            if (m) deps.meetingStore.put(meetingId, { ...m, conversationId: evConversation, ...(evTenant ? { tenantId: evTenant } : {}) })
            else process.stderr.write('teams channel: meeting info without a usable Graph id or organizer\n')
          }
        } catch {
          stopTimer()
          process.stderr.write('teams channel: meeting info lookup failed\n')
        }
      }
      return
    }
    if (isFeedbackInvoke(a)) {
      // Teams waits for an answer to every feedback click, also one we do not deliver.
      const reply = invokeContext(ctx)
      if (reply) await reply.sendActivity(asActivity({ type: 'invokeResponse', value: { status: 200 } }))
      else process.stderr.write('teams channel: feedback click without an invoke context, not answered\n')
      if (!deps.feedback) return
      const fbAad = a.from?.aadObjectId?.toLowerCase()
      const fbTenant = a.conversation?.tenantId
      const fbConversation = a.conversation?.id
      // A click is about one bot message: without it there is nothing to rate.
      const fbMessageId = typeof a.replyToId === 'string' && a.replyToId ? a.replyToId : undefined
      if (!fbAad || !fbConversation || !fbMessageId) return
      if (deps.config.tenantId && fbTenant && fbTenant.toLowerCase() !== deps.config.tenantId.toLowerCase()) return
      if (!deps.allowlist.isAllowed(fbAad)) {
        process.stderr.write(`teams channel: drop feedback from a sender not on the allowlist (${fbAad})\n`)
        return
      }
      const parsed = parseFeedback(a.value)
      if (!parsed) return
      deps.onEvent({
        text: feedbackEventText(parsed),
        conversationId: fbConversation,
        aadObjectId: fbAad,
        tenantId: fbTenant ?? deps.config.tenantId,
        fromName: a.from?.name ?? '',
        messageId: fbMessageId,
        ts: a.timestamp ? new Date(a.timestamp).toISOString() : undefined,
        feedback: parsed.reaction,
      })
      return
    }
    const action = messageActionFrom(a)
    if (action && !deps.config.messageActions) {
      process.stderr.write('teams channel: drop message action: TEAMS_MESSAGE_ACTIONS is not on\n')
      await answer(invoke, respondEmptyInvoke)
      return
    }
    // Welcome on installation, before the channel-event detection and the drop of other non-message activities.
    // The welcome runs beside the rest of the turn (answeredTurn awaits it before the turn ends): a channel event on
    // the same update is delivered without waiting for the send, and whatever the welcome does, the turn goes on.
    if (a.type === 'installationUpdate' || a.type === 'conversationUpdate') later.push(welcome(a, ctx))
    const channelEvent = channelEventFrom(a)
    if (channelEvent) {
      if (!deps.channelEvents) return
      // As for meeting events: only a non-empty string counts, and either place that disagrees drops the event.
      const rawConvTenant: unknown = a.conversation?.tenantId
      const convTenant = typeof rawConvTenant === 'string' && rawConvTenant !== '' ? rawConvTenant : undefined
      const dataTenant = isPlainObject(a.channelData) && isPlainObject(a.channelData.tenant)
        && typeof a.channelData.tenant.id === 'string' && a.channelData.tenant.id !== '' ? a.channelData.tenant.id : undefined
      const pinned = deps.config.tenantId ? deps.config.tenantId.toLowerCase() : undefined
      if (pinned && [convTenant, dataTenant].some(t => t !== undefined && t.toLowerCase() !== pinned)) return
      const evTenant = convTenant ?? dataTenant
      const evConversation = a.conversation?.id
      if (!evConversation) return
      // No sender to allowlist: the team itself must be opted in (TEAMS_CHANNEL_EVENT_TEAMS, no wildcard).
      // A '*' entry matches nothing, not even a team whose id is literally '*'; an event without a team id is dropped.
      const evTeam = channelEvent.teamId
      if (evTeam === undefined || evTeam === '*' || deps.config.channelEventTeams?.has(evTeam) !== true) {
        process.stderr.write('teams channel: drop — channel event from a team not in TEAMS_CHANNEL_EVENT_TEAMS\n')
        return
      }
      // Anyone who can edit the team's channels sets these names, so they pass the same cleaner as every other untrusted meta value.
      const channelName = metaText(channelEvent.channelName)
      const teamName = metaText(channelEvent.teamName)
      deps.onEvent({
        text: channelEventText({ kind: channelEvent.kind, channelId: channelEvent.channelId, ...(channelName ? { channelName } : {}), ...(teamName ? { teamName } : {}) }),
        conversationId: evConversation,
        // Empty on purpose: elsewhere aad_object_id is an allowlisted sender, and whoever changed the channel is not checked.
        aadObjectId: '',
        tenantId: evTenant ?? deps.config.tenantId,
        fromName: '',
        ts: a.timestamp ? new Date(a.timestamp).toISOString() : undefined,
        channelEvent: {
          kind: channelEvent.kind,
          channelId: channelEvent.channelId,
          ...(channelName ? { channelName } : {}),
          ...(channelEvent.teamId ? { teamId: channelEvent.teamId } : {}),
        },
      })
      return
    }
    if (a.type !== 'message' && a.type !== 'messageReaction' && !messageEvent && !card && !dialog && !action) return
    const answerInvoke = (message: string) => answer(invoke, c => respondToCardInvoke(c, message))

    const aadObjectIdRaw = a.from?.aadObjectId
    if (!aadObjectIdRaw) {
      // Activities without an AAD Object ID can't be authenticated against
      // the tenant allowlist. Drop. Could be a Web Chat test message.
      process.stderr.write('teams channel: drop — no aadObjectId on activity\n')
      note('drop', 'no_aad_object_id', a)
      return
    }
    const aadObjectId = aadObjectIdRaw.toLowerCase()
    const tenantId = a.conversation?.tenantId

    // Defence-in-depth tenant check: even though the SDK already validates
    // the JWT against the configured tenant, we compare the conversation
    // tenant against the pinned tenant. Belt and braces — protects against
    // a hypothetical SDK bug or future config drift that lets a wider
    // audience through.
    if (deps.config.tenantId && tenantId && tenantId.toLowerCase() !== deps.config.tenantId.toLowerCase()) {
      process.stderr.write(
        `teams channel: drop — tenant mismatch (got ${tenantId}, expected pinned tenant)\n`,
      )
      note('drop', 'tenant_mismatch', a)
      return
    }

    const conversationId = a.conversation?.id
    if (!conversationId) {
      // Shouldn't happen for a message activity, but defend anyway.
      process.stderr.write('teams channel: drop — no conversation.id\n')
      note('drop', 'no_conversation_id', a)
      return
    }
    const fromName = a.from?.name ?? ''

    // User reactions: allowlisted senders only, no pairing, no @mention needed.
    if (a.type === 'messageReaction') {
      if (!deps.allowlist.isAllowed(aadObjectId)) {
        if (!rejectedSeen.has(aadObjectId)) {
          rejectedSeen.add(aadObjectId)
          process.stderr.write(
            `teams channel: drop reaction from a sender not on the allowlist (${aadObjectId})\n`,
          )
        }
        return
      }
      const reactionText = reactionEventText(a as any)
      if (reactionText === undefined) return
      deps.onEvent({
        text: reactionText,
        conversationId,
        aadObjectId,
        tenantId: tenantId ?? deps.config.tenantId,
        fromName,
        messageId: typeof a.replyToId === 'string' && a.replyToId.length > 0 ? a.replyToId : a.id,
        ts: a.timestamp ? new Date(a.timestamp).toISOString() : undefined,
        messageEvent: 'reaction',
      })
      return
    }

    // A dialog (task module) opened from a card button, or its submit.
    if (dialog) {
      const answerTask = (body: unknown) => answer(invoke, c => respondToTaskInvoke(c, body))
      if (!deps.allowlist.isAllowed(aadObjectId)) {
        process.stderr.write(`teams channel: drop dialog invoke from a sender not on the allowlist (${aadObjectId})\n`)
        await answerTask({ task: { type: 'message', value: 'Not allowed.' } })
        return
      }
      if (dialog.kind === 'fetch') {
        const t = buildDialogTask(dialog.dialog)
        await answerTask(
          t.ok
            ? { task: { type: 'continue', value: t.task } }
            : { task: { type: 'message', value: 'This dialog cannot be opened.' } },
        )
        return
      }
      const ref = getConversationReference(a)
      deps.refs.put(conversationId, ref, aadObjectId)
      deps.onEvent({
        text: dialogSubmitText(dialog.dataJson),
        conversationId,
        aadObjectId,
        tenantId: tenantId ?? deps.config.tenantId,
        fromName,
        messageId: typeof a.replyToId === 'string' && a.replyToId ? a.replyToId : a.id,
        ts: a.timestamp ? new Date(a.timestamp).toISOString() : undefined,
        cardAction: { kind: 'dialog' },
      })
      await answerTask({ task: { type: 'message', value: 'Sent.' } })
      return
    }

    // A click on a card button: no @mention is needed, no pairing, never a permission reply.
    if (card) {
      const view = userViewInvokeFrom(a)
      if (view) {
        // A user-specific view refresh: answered from the store, never an event to Claude.
        // A caller no longer on the allowlist gets the base card, not their own (revocation, as reply re-checks).
        const viewer = deps.allowlist.isAllowed(aadObjectId) ? aadObjectId : ''
        const shown = view.viewId && deps.userViews ? deps.userViews.cardFor(view.viewId, viewer) : undefined
        if (shown) {
          await answer(invoke, c => respondWithCard(c, shown))
        } else {
          process.stderr.write('teams channel: user view refresh for an unknown view (restart or evicted)\n')
          await answerInvoke('Ignored.')
        }
        return
      }
      const vote = pollVoteFrom(a)
      if (vote !== undefined) {
        if (!deps.allowlist.isAllowed(aadObjectId)) {
          process.stderr.write(`teams channel: drop poll vote from a sender not on the allowlist (${aadObjectId})\n`)
          await answerInvoke('Not allowed.')
          return
        }
        if (vote === null) {
          await answerInvoke('Ignored.')
          return
        }
        if (!deps.polls) {
          await answerInvoke('This poll is no longer available.')
          return
        }
        let result: ReturnType<Pick<PollStore, 'vote'>['vote']>
        try {
          // A vote counts only in the conversation the poll was posted to: a copy of the card elsewhere is not that poll.
          const known = deps.polls.get(vote.pollId)
          result = known && baseConversationId(known.conversationId) !== baseConversationId(conversationId)
            ? undefined
            : deps.polls.vote(vote.pollId, aadObjectId, vote.option, metaText(a.from?.name, 100) ?? '', new Date())
        } catch {
          process.stderr.write('teams channel: poll vote not recorded\n')
          await answerInvoke('Not recorded.')
          return
        }
        if (!result) {
          await answerInvoke('This poll is no longer available.')
          return
        }
        // Past its closing time the poll is closed for the clicker even before the sweep closes it.
        const expired = !result.poll.closed && result.poll.closesAt !== undefined && Date.parse(result.poll.closesAt) <= Date.now()
        const shown = pollCard(expired ? { ...result.poll, closed: true } : result.poll)
        await answer(invoke, c => respondWithCard(c, shown))
        if (result.recorded && deps.onPollVote) {
          try {
            deps.onPollVote(result.poll)
          } catch {
            process.stderr.write('teams channel: poll card update failed\n')
          }
        }
        return
      }
      if (card.kind === 'automatic') {
        // A refresh the client fired by itself: not a click, so no event.
        process.stderr.write('teams channel: ignore automatic card refresh invoke\n')
        await answerInvoke('Ignored.')
        return
      }
      if (!deps.allowlist.isAllowed(aadObjectId)) {
        process.stderr.write(`teams channel: drop card action from a sender not on the allowlist (${aadObjectId})\n`)
        if (card.kind === 'execute') await answerInvoke('Not allowed.')
        return
      }
      const ref = getConversationReference(a)
      deps.refs.put(conversationId, ref, aadObjectId)
      if (typeof a.from?.id === 'string' && a.from.id) deps.knownUsers?.set(aadObjectId, a.from.id)
      deps.onEvent({
        text: cardActionText(card),
        conversationId,
        aadObjectId,
        tenantId: tenantId ?? deps.config.tenantId,
        fromName,
        messageId: typeof a.replyToId === 'string' && a.replyToId ? a.replyToId : a.id,
        ts: a.timestamp ? new Date(a.timestamp).toISOString() : undefined,
        cardAction: { kind: card.kind, ...(card.verb ? { verb: card.verb } : {}) },
      })
      if (card.kind === 'execute') await answerInvoke('Received.')
      return
    }

    if (action) {
      // Message action from a message's "..." menu: allowlisted senders only, never pairs, answered with no body.
      if (!deps.allowlist.isAllowed(aadObjectId)) {
        process.stderr.write(`teams channel: drop message action from a sender not on the allowlist (${aadObjectId})\n`)
        await answer(invoke, respondEmptyInvoke)
        return
      }
      // Answer first (Teams allows five seconds), then hand the event over; a failing hand-over is logged, the
      // invoke is already answered.
      await answer(invoke, respondEmptyInvoke)
      try {
        deps.refs.put(conversationId, getConversationReference(a), aadObjectId)
        const payloadId = (a.value as { messagePayload?: { id?: unknown } } | undefined)?.messagePayload?.id
        deps.onEvent({
          text: action.text,
          conversationId,
          aadObjectId,
          tenantId: tenantId ?? deps.config.tenantId,
          fromName,
          messageId: typeof payloadId === 'string' && payloadId.length > 0 ? payloadId : a.id,
          ts: a.timestamp ? new Date(a.timestamp).toISOString() : undefined,
          messageAction: action.command,
        })
      } catch (err) {
        process.stderr.write(`teams channel: message action event failed: ${err instanceof Error ? err.message : 'error'}\n`)
      }
      return
    }

    // Channel / group-chat scope (manifest scopes 'team' + 'groupChat'). In a
    // SHARED conversation the bot must act ONLY when explicitly @mentioned --
    // otherwise it would react to every message (noise) and widen interaction
    // beyond intent. 1:1 ('personal') conversations are unaffected: no mention
    // is required and the text is used verbatim below, so the existing DM path
    // cannot regress. NOTE: this gates WHICH messages are considered; WHO may
    // interact is still the per-user aadObjectId allowlist below (unchanged) --
    // a channel member is not implicitly allowed just because the bot is in the
    // channel; each sender still pairs individually.
    // Robust shared-conversation detection. `conversationType` ('channel' /
    // 'groupChat') is the documented signal, but Teams does not always populate
    // it the way we expect (observed live 2026-06-29: a real channel message --
    // conversation id `19:...@thread.tacv2` -- arrived with conversationType not
    // equal to 'channel', so the old single-signal check fell through to the
    // personal path: surfaced verbatim, no @mention gate, no mention strip). So
    // we OR in two reliable signals: `conversation.isGroup` (true for any shared
    // conversation, false/undefined for a 1:1) and the `@thread.tacv2` team-channel
    // conversation-id shape. 1:1-SAFE by construction: a personal chat has
    // conversationType='personal' (not in the set), isGroup falsey, and a conv-id
    // that is NOT `@thread.tacv2` (that suffix is channel-specific). We deliberately
    // do NOT pattern-match `@thread.v2`/`@thread.skype` -- those are not needed
    // (group chats set isGroup) and matching them risks a false-positive on a 1:1.
    const conversationType = a.conversation?.conversationType
    const isGroupConv = (a.conversation as { isGroup?: boolean } | undefined)?.isGroup === true
    const threadConv = /@thread\.tacv2/.test(conversationId)
    const isGroupContext =
      conversationType === 'channel' ||
      conversationType === 'groupChat' ||
      isGroupConv ||
      threadConv
    if (messageEvent) {
      // Update of an earlier message. Runs before the @mention gate, pairing and
      // everything else: only a message we delivered, from the same still-allowed
      // sender, is forwarded. Never pairs, never sends anything to Teams.
      const targetId = a.id
      if (typeof targetId !== 'string' || targetId.length === 0) {
        process.stderr.write(`teams channel: drop — ${messageEvent} event without activity id\n`)
        return
      }
      const entry = deps.deliveredMessages?.get(baseConversationId(conversationId), targetId)
      if (!entry) {
        process.stderr.write(`teams channel: drop — ${messageEvent} event for a message that was not delivered\n`)
        return
      }
      if (entry.aadObjectId !== aadObjectId) {
        process.stderr.write(`teams channel: drop — ${messageEvent} event from a different sender than the original\n`)
        return
      }
      if (!deps.allowlist.isAllowed(aadObjectId)) {
        process.stderr.write(`teams channel: drop — ${messageEvent} event from a sender no longer in allowlist\n`)
        return
      }
      let eventText: string
      if (messageEvent === 'deleted') {
        eventText = '[Message deleted]'
      } else {
        const body = isGroupContext
          ? (removeRecipientMention(a) ?? '').trim()
          : (typeof a.text === 'string' ? a.text.trim() : '')
        const label = messageEvent === 'edited' ? '[Message edited]' : '[Message restored]'
        eventText = `${label} ${body.length > 0 ? body : '(the new text was not included)'}`
      }
      deps.onEvent({
        text: eventText,
        conversationId,
        aadObjectId,
        tenantId: tenantId ?? deps.config.tenantId,
        fromName,
        messageId: targetId,
        ts: a.timestamp ? new Date(a.timestamp).toISOString() : undefined,
        messageEvent,
      })
      return
    }
    // Diagnostic: the context signals on every inbound -- cheap, and the only way
    // to tell a mis-detected channel from a 1:1 after the fact (no other log has it).
    const mentionIds = (a.entities ?? [])
      .filter((e) => (e as { type?: string }).type === 'mention')
      .map((e) => (e as { mentioned?: { id?: string } }).mentioned?.id)
    process.stderr.write(
      `teams channel: ctx convType=${conversationType ?? '<none>'} isGroup=${isGroupConv} thread=${threadConv} -> group=${isGroupContext} recipient=${a.recipient?.id ?? '<none>'} mentions=${JSON.stringify(mentionIds)} convId=${conversationId.slice(0, 32)}\n`,
    )
    // One allowlist decision per turn: the unmentioned path and the gate below
    // must not disagree because the allowlist changed between two reads.
    const senderAllowed = deps.allowlist.isAllowed(aadObjectId)
    let mentioned: boolean | undefined
    // A targeted message (only the bot and the sender see it) is addressed to the bot. 1:1: flag ignored.
    const targeted = isGroupContext && (a.recipient as { isTargeted?: boolean } | undefined)?.isTargeted === true
    if (isGroupContext) {
      const botId = a.recipient?.id
      mentioned = targeted
        ? true
        : botId
        ? (a.entities ?? []).some(
            (e) =>
              (e as { type?: string }).type === 'mention' &&
              (e as { mentioned?: { id?: string } }).mentioned?.id === botId,
          )
        : false
      if (mentioned && deps.unmentionedFilter && deps.heldMessages) {
        const pendingDecision = filterTails.get(conversationId)
        if (pendingDecision) await pendingDecision
      }
      if (!mentioned) {
        const optOut = deps.config.unmentionedConversations
        const unmentionedOk = optOut !== undefined && (optOut.has('*') || optOut.has(baseConversationId(conversationId)))
        if (!unmentionedOk) {
          process.stderr.write(
            `teams channel: ignore: ${conversationType} message without bot @mention (convId=${conversationId.slice(0, 20)})\n`,
          )
          note('ignore', 'not_mentioned', a)
          return
        }
        // Delivered without a mention: allowlisted senders only. A non-allowlisted
        // sender's unmentioned message never starts the pairing flow -- otherwise
        // every channel member who writes anything would get a pairing DM.
        if (!senderAllowed) {
          process.stderr.write(
            `teams channel: ignore: unmentioned ${conversationType ?? 'group'} message from a non-allowlisted sender (convId=${conversationId.slice(0, 20)})\n`,
          )
          note('ignore', 'unmentioned_sender_not_allowed', a)
          return
        }
        if (deps.unmentionedFilter && deps.heldMessages) {
          const filter = deps.unmentionedFilter
          const unmentionedText = typeof a.text === 'string' ? a.text.trim() : ''
          const previous = filterTails.get(conversationId) ?? Promise.resolve<FilterDecision>({ verdict: 'deliver' })
          const mine = previous
            .then(() =>
              filter({ text: unmentionedText, fromName, conversationId, conversationType, botName: a.recipient?.name }),
            )
            .catch((err): FilterDecision => ({
              verdict: 'deliver',
              reason: `filter threw: ${err instanceof Error ? err.message : String(err)}`,
            }))
          filterTails.set(conversationId, mine)
          let decision: FilterDecision
          try {
            decision = await mine
          } finally {
            if (filterTails.get(conversationId) === mine) filterTails.delete(conversationId)
          }
          if (decision.reason) {
            process.stderr.write(`teams channel: unmentioned filter failed (${decision.reason}); delivering\n`)
          }
          if (decision.verdict === 'hold') {
            const attachmentCount = Array.isArray(a.attachments) ? a.attachments.length : 0
            deps.heldMessages.hold(conversationId, fromName, unmentionedText, attachmentCount)
            process.stderr.write(
              `teams channel: held: the filter judged an unmentioned message not for the bot (convId=${conversationId.slice(0, 20)})\n`,
            )
            note('held', 'filter_held', a)
            return
          }
        }
      }
    }

    // Messages held after this point arrived after this one; they wait for the next message.
    const heldUpTo = deps.heldMessages?.mark()

    // Allowlist gate — the single most important application-level check.
    // A non-allowlisted sender enters the pairing path (Phase 3) if a
    // pending store is wired; otherwise it's dropped silently.
    if (!senderAllowed) {
      note('drop', 'sender_not_allowed', a)
      if (deps.pending && deps.sendPairingDm) {
        const ref = getConversationReference(a)
        // Shared by the adapter's own detection, or by the relay's rule (isPersonalReference: an untyped
        // '@thread.' id is a group chat). An explicit 'personal' type stays 1:1. The @mention gate is not changed.
        if (isGroupContext || !isPersonalReference(ref)) {
          const sendHint = () => {
            // Never put a pairing code in a conversation other people read.
            if (!groupPairingHinted.has(aadObjectId)) {
              groupPairingHinted.add(aadObjectId)
              process.stderr.write(
                `teams channel: pairing not offered in a shared conversation (aad=${aadObjectId})\n`,
              )
              deps.sendPairingDm!(
                ref,
                'This bot is gated. To pair, send me a direct (1:1) message.',
              ).catch(err => {
                process.stderr.write(
                  `teams channel: pairing DM send failed: ${err}\n`,
                )
              })
            }
          }
          if (deps.sendPairingTargeted) {
            const decision = deps.pending.recordIncoming({
              aadObjectId,
              tenantId: tenantId ?? deps.config.tenantId,
              fromName,
              conversationId,
            })
            if (decision.action === 'suppress') {
              if (!rejectedSeen.has(aadObjectId)) {
                rejectedSeen.add(aadObjectId)
                process.stderr.write(
                  `teams channel: pairing suppressed for ${aadObjectId} (${decision.reason})\n`,
                )
              }
              return
            }
            process.stderr.write(
              `teams channel: pairing ${decision.action} (targeted) pair_id=${decision.entry.pair_id} aad=${aadObjectId}\n`,
            )
            deps.sendPairingTargeted(ref, pairingText(decision)).catch(err => {
              process.stderr.write(
                `teams channel: targeted pairing message failed: ${err}\n`,
              )
              // Forget the entry so the sender's next 1:1 message starts a fresh pairing, unless it changed
              // since (a reminder while this send hung may have delivered the code elsewhere).
              const current = deps.pending!.findByPairId(decision.entry.pair_id)
              if (decision.action === 'send_initial' && current?.reply_count === decision.entry.reply_count) {
                deps.pending!.remove(decision.entry.pair_id)
              }
              sendHint()
            })
            return
          }
          sendHint()
          return
        }
        const decision = deps.pending.recordIncoming({
          aadObjectId,
          tenantId: tenantId ?? deps.config.tenantId,
          fromName,
          conversationId,
        })
        if (decision.action === 'suppress') {
          // Hit the per-sender reply cap or the global pending cap — drop
          // silently. Log once per AAD ID so the operator sees an attempted
          // amplification but the line doesn't repeat.
          if (!rejectedSeen.has(aadObjectId)) {
            rejectedSeen.add(aadObjectId)
            process.stderr.write(
              `teams channel: pairing suppressed for ${aadObjectId} (${decision.reason})\n`,
            )
          }
          return
        }
        const text = pairingText(decision)
        process.stderr.write(
          `teams channel: pairing ${decision.action} pair_id=${decision.entry.pair_id} aad=${aadObjectId}\n`,
        )
        deps.sendPairingDm(ref, text).catch(err => {
          process.stderr.write(
            `teams channel: pairing DM send failed: ${err}\n`,
          )
        })
        return
      }
      if (!rejectedSeen.has(aadObjectId)) {
        rejectedSeen.add(aadObjectId)
        process.stderr.write(
          `teams channel: drop — sender not in allowlist (aad_object_id=${aadObjectId})\n`,
        )
      }
      return
    }

    // Capture the conversation reference for the outbound side. We do this
    // before pushing to Claude so a fast reply can always find its way back.
    const ref = getConversationReference(a)
    deps.refs.put(conversationId, ref, aadObjectId)
    // Remember one reference per proactive-enabled channel (persisted), so the
    // post_to_channel tool can open a new post there later, even after a restart.
    if (isGroupContext && deps.channelRefs) {
      const channelId = conversationId.split(';')[0]!
      if (deps.config.proactiveChannels?.has(channelId)) deps.channelRefs.put(channelId, ref, aadObjectId)
    }
    if (typeof a.from?.id === 'string' && a.from.id) deps.knownUsers?.set(aadObjectId, a.from.id)
    if (targeted && a.id) {
      deps.targetedInbound?.remember(conversationId, a.id, ref, aadObjectId, Date.now())
    }

    // Learn the team's AAD group id for this channel (thread history tool).
    // Best effort and never awaited: a slow or failing lookup must not delay
    // or fail the delivery below.
    if (teamGroups && (conversationType === 'channel' || threadConv)) {
      const groups = teamGroups
      const channelKey = baseConversationId(conversationId)
      try {
        const team = (a.channelData as { team?: { aadGroupId?: unknown; id?: unknown } } | undefined)?.team
        if (typeof team?.aadGroupId === 'string' && team.aadGroupId) {
          groups.set(channelKey, team.aadGroupId)
        } else if (typeof team?.id === 'string' && team.id && !groups.get(channelKey)) {
          // A queued message turn carries only its activity (makeEarlyAckTurn), so the lookup goes through a
          // proactive context, like every send outside the turn.
          const teamId = team.id
          const lookup = new Promise<Awaited<ReturnType<typeof TeamsInfo.getTeamDetails>>>((resolve, reject) => {
            deps.adapter
              .continueConversation(deps.config.appId, ref, async c => resolve(await withSendRetry('team_details', () => TeamsInfo.getTeamDetails(c, teamId), { tracker: backgroundLookups })))
              .catch(reject)
          })
          lookup.then(
            details => {
              // An id that arrived directly in the meantime wins over this late answer.
              if (typeof details?.aadGroupId === 'string' && details.aadGroupId && !groups.get(channelKey)) {
                groups.set(channelKey, details.aadGroupId)
              }
            },
            err => {
              process.stderr.write(`teams channel: team details lookup failed: ${err instanceof Error ? err.message : 'error'}\n`)
            },
          )
        }
      } catch (err) {
        process.stderr.write(`teams channel: team group store failed: ${err instanceof Error ? err.message : 'error'}\n`)
      }
    }

    // Start the typing-indicator pump as early as possible — the user sees
    // "is typing…" while attachments are processed and Claude is notified.
    // The reply tool stops it when the response lands.
    deps.typingPump?.start(conversationId, ref)

    // In a channel/group, strip the bot's own <at>…</at> mention so Claude sees
    // the actual instruction ("@Bot summarize this" -> "summarize this"). For
    // personal chats there is no recipient mention, so use the text verbatim.
    const rawText = isGroupContext
      ? (removeRecipientMention(a) ?? '').trim()
      : (typeof a.text === 'string' ? a.text : '')
    const messageId = a.id
    const ts = a.timestamp ? new Date(a.timestamp).toISOString() : undefined

    // Attachment handling — runs only for allowlisted senders (we're below
    // the allowlist gate). Failures degrade to annotation lines so the
    // message still gets through. We deliberately await here: Hermes needs
    // file paths in the inbound MCP event, not a follow-up notification.
    const quote = inboundQuote(a.entities)
    let text = stripQuotePlaceholders(rawText)
    if (quote) {
      const line = `[Quote] ${quote.senderName ?? 'someone'}: ${quote.deleted ? '(deleted message)' : (quote.preview ?? '')}`
      text = text.length > 0 ? `${line}\n${text}` : line
    }
    const rawAttachments = Array.isArray(a.attachments) ? (a.attachments as Attachment[]) : []
    if (deps.attachments && rawAttachments.length > 0) {
      try {
        const { annotations } = await deps.attachments(rawAttachments, fromName, rawText)
        if (annotations.length > 0) {
          text = text.length > 0 ? `${text}\n\n${annotations.join('\n')}` : annotations.join('\n')
        }
      } catch (err) {
        // Defensive: a thrown error inside the handler must not drop the
        // message. Annotate so Hermes can apologise to the user.
        process.stderr.write(
          `teams channel: attachment handler threw: ${err}\n`,
        )
        const note = `[Attachment handling failed: ${err instanceof Error ? err.message : String(err)}]`
        text = text.length > 0 ? `${text}\n\n${note}` : note
      }
    }

    // Files shared in a channel or a group chat. Teams does not attach them to
    // the activity there (only an <attachment id="…"> placeholder in an HTML
    // part), so they have to be read back through Microsoft Graph. Same
    // composition rules as above; needsSharedFileLookup keeps the 1:1 path
    // (where Teams does attach the file) out of this branch entirely.
    if (
      deps.sharedFiles &&
      typeof messageId === 'string' &&
      messageId.length > 0 &&
      needsSharedFileLookup(rawAttachments, isGroupContext)
    ) {
      const cdx: any = a.channelData
      const teamId = cdx?.team?.id
      const chanId = cdx?.channel?.id
      // A team channel needs its team + channel ids to be addressable through
      // Graph; conversationType is the documented signal but the thread id is
      // the reliable one, so either counts. A channel without both ids is not
      // addressable at all (no lookup), and everything else shared is a chat.
      const isChannel = threadConv || conversationType === 'channel'
      const lookup: SharedFileLookup | undefined =
        isChannel && typeof teamId === 'string' && teamId.length > 0 && typeof chanId === 'string' && chanId.length > 0
          ? {
              kind: 'channel',
              teamThreadId: teamId,
              channelId: chanId,
              messageId,
              threadRootId: threadIdFromConversationId(conversationId),
              serviceUrl: typeof a.serviceUrl === 'string' ? a.serviceUrl : undefined,
              aadGroupId: typeof cdx?.team?.aadGroupId === 'string' ? cdx.team.aadGroupId : undefined,
              refIds: attachmentRefIds(rawAttachments),
            }
          : !isChannel && (conversationType === 'groupChat' || isGroupConv)
            ? {
                kind: 'chat',
                chatId: baseConversationId(conversationId),
                messageId,
                senderAadObjectId: aadObjectId,
                refIds: attachmentRefIds(rawAttachments),
              }
            : undefined
      if (lookup !== undefined) {
        try {
          const { annotations } = await deps.sharedFiles(lookup, fromName)
          if (annotations.length > 0) {
            text = text.length > 0 ? `${text}\n\n${annotations.join('\n')}` : annotations.join('\n')
          }
        } catch (err) {
          process.stderr.write(`teams channel: shared file handler threw: ${err}\n`)
          const note = `[Attachment handling failed: ${err instanceof Error ? err.message : String(err)}]`
          text = text.length > 0 ? `${text}\n\n${note}` : note
        }
      }
    }

    // Permission-reply intercept — the sender is already allowlisted, so we
    // trust them with verdicts. Strict regex (see permission/relay.ts) means
    // a bare "yes" or chatty prefix falls through to the regular channel
    // event. If the id doesn't match a pending request, treat the text as a
    // normal message — better than swallowing it silently.
    // A tool-approval verdict must be addressed to the bot: in a shared
    // conversation an unmentioned "yes <id>" is overheard text, not an answer.
    if (deps.permission && mentioned !== false) {
      // Match against the raw text — annotations appended for attachments
      // would otherwise break the anchored regex.
      const match = PERMISSION_REPLY_RE.exec(rawText)
      if (match) {
        const verdict = match[1]!.toLowerCase().startsWith('y') ? 'allow' : 'deny'
        const id = match[2]!.toLowerCase()
        const handled = deps.permission.resolve(id, verdict)
        if (handled) {
          process.stderr.write(
            `teams channel: permission verdict ${verdict} for ${id}\n`,
          )
          return
        }
        // Fall through — unknown id may be a coincidence (operator typing
        // about a different request). Forward as chat.
      }
    }

    if (typeof messageId === 'string' && messageId.length > 0) {
      deps.deliveredMessages?.remember(baseConversationId(conversationId), messageId, aadObjectId)
    }
    // A private message must not be quotable in a public reply.
    if (typeof messageId === 'string' && messageId.length > 0 && !targeted) deps.seenMessages?.remember(conversationId, messageId)
    // Only an addressed message (an @mention or a targeted one) moves the private marker: unaddressed chatter in a
    // conversation opted in with TEAMS_UNMENTIONED_CONVERSATIONS must not clear it.
    if (isGroupContext && mentioned === true) deps.targetedInbound?.noteDelivered(conversationId, targeted, Date.now())
    // Team, channel, thread, reply and mention context only in a team channel or group chat.
    const cd: any = isGroupContext ? a.channelData : undefined
    const obj = (v: unknown): any => (v !== null && typeof v === 'object' ? v : undefined)
    const team = obj(obj(cd)?.team)
    const chan = obj(obj(cd)?.channel)
    const mentionNames: string[] = []
    // At most 20 names, and the joined value (", ") stays within 200 characters: whole names only.
    let mentionsLen = 0
    for (const e of isGroupContext ? (a.entities ?? []) : []) {
      if ((e as { type?: string }).type !== 'mention') continue
      const m = obj((e as { mentioned?: unknown }).mentioned)
      if (!m || m.id === a.recipient?.id) continue
      const n = metaText(m.name) ?? metaText(m.id)
      if (n === undefined || mentionNames.includes(n)) continue
      const len = mentionNames.length === 0 ? n.length : mentionsLen + 2 + n.length
      if (len > MAX_MENTIONS_CHARS) break
      mentionNames.push(n)
      mentionsLen = len
      if (mentionNames.length >= MAX_MENTION_NAMES) break
    }

    // Never a 0-character event: say what arrived, so the agent can tell the sender (TEAMSIMGEMPTY1120).
    if (text.length === 0) text = emptyMessageNote(rawAttachments)
    if (deps.heldMessages) text = withHeldContext(text, deps.heldMessages.take(conversationId, heldUpTo))
    const backfilled = isPlainObject(a.channelData) && (a.channelData as { backfilled?: unknown }).backfilled === true
    note('deliver', 'ok', a)
    deps.onEvent({
      text,
      conversationId,
      aadObjectId,
      tenantId: tenantId ?? deps.config.tenantId,
      fromName,
      messageId,
      ...(quote ? { quotedMessageId: quote.messageId } : {}),
      ts,
      ...(rawAttachments.length > 0 ? { hasAttachments: true } : {}),
      ...(mentioned !== undefined ? { mentioned } : {}),
      isGroup: isGroupContext,
      teamId: metaText(team?.id),
      teamName: metaText(team?.name),
      teamsChannelId: metaText(chan?.id),
      teamsChannelName: metaText(chan?.name),
      threadId: isGroupContext ? threadIdFromConversationId(conversationId) : undefined,
      replyToId: isGroupContext ? metaText(a.replyToId) : undefined,
      mentions: mentionNames.length > 0 ? mentionNames : undefined,
      ...(backfilled ? { backfilled: true } : {}),
      ...(targeted ? { targeted: true } : {}),
    })
  }

  return async function dedupedTurn(ctx: Pick<TurnContext, 'activity'>) {
    const a = ctx.activity
    const conversation = a.conversation?.id
    const id = a.id
    const seen =
      deps.inboundIds && a.type === 'message' && typeof conversation === 'string' && conversation.length > 0 && typeof id === 'string' && id.length > 0
        ? { store: deps.inboundIds, key: baseConversationId(conversation), id }
        : undefined
    if (seen && !seen.store.firstSeen(seen.key, seen.id)) {
      process.stderr.write(`teams channel: drop — repeated delivery of message id=${seen.id.slice(0, 24)} conv=${seen.key.slice(0, 20)}\n`)
      note('drop', 'duplicate', a)
      return
    }
    try {
      await handle(ctx)
    } catch (err) {
      if (seen) seen.store.forget(seen.key, seen.id)
      throw err
    }
  }
}

/**
 * POST /api/messages (TEAMSEMUTOKEN1118): the body is parsed, then the Bot Framework token is checked by the
 * channel-token-only verifier (channelToken.ts) BEFORE CloudAdapter sees it, so an emulator- or skill-shaped token
 * never reaches the SDK's own branch selection. A refusal is a 401 and goes nowhere else: no turn, no agent event.
 */
export async function handleMessagesPost(
  req: Request,
  deps: { adapter: CloudAdapter; inboundAuth: ChannelTokenVerifier; approvalCard: ApprovalForwarder },
  turn: ActivityTurn,
): Promise<Response> {
  const { adapter } = deps
  // Parse the body first so we can distinguish a malformed payload
  // from a real downstream error. Random scanners poking the public
  // endpoint shouldn't produce 500-stack-traces in the audit log.
  let botReq: { body: unknown; headers: Record<string, string>; method: string }
  try {
    botReq = await toBotRequest(req)
  } catch (err) {
    if (err instanceof MalformedBodyError) {
      // Info-level log only — these are noise, not incidents.
      process.stderr.write(
        `teams channel: 400 malformed /api/messages — ${err.message}\n`,
      )
      return new Response(err.message, {
        status: 400,
        headers: { 'content-type': 'text/plain' },
      })
    }
    process.stderr.write(`teams channel: body read failed: ${err}\n`)
    return new Response('bad request', { status: 400 })
  }
  const auth = await deps.inboundAuth(botReq.headers['authorization'], botReq.body)
  if (!auth.ok) {
    process.stderr.write(`teams channel: 401 inbound request refused before the SDK (${auth.reason})\n`)
    return new Response('unauthorized', { status: 401, headers: { 'content-type': 'text/plain' } })
  }
  // TEAMSAPPROVECARD1118: a click on a Marveen approval card is the dashboard's to decide, never the agent's. It is
  // taken here, after the channel-token check and before CloudAdapter and the turn handler (so before onEvent), and
  // answered with the card the dashboard returns (approvalCard.ts). The invoke response body is what the SDK would
  // write for an invokeResponse: { statusCode, type, value }.
  if (isApprovalCardInvoke(botReq.body)) {
    const card = await deps.approvalCard(botReq.headers['authorization'], botReq.body)
    return new Response(JSON.stringify({ statusCode: 200, type: ADAPTIVE_CARD_CONTENT_TYPE, value: card }), {
      status: 200,
      headers: { 'content-type': 'application/json' },
    })
  }
  if (isApprovalCardSubmit(botReq.body)) {
    process.stderr.write('teams channel: an approval-card button sent as a message was dropped (it would carry the nonce to the session)\n')
    return new Response(null, { status: 200 })
  }
  const { res, done } = makeResponseSink()
  // Hand the request to CloudAdapter. The JWT was checked above (the channel-token verifier, TEAMSSDK1126: the SDK's
  // own middleware is not used); the SDK validates the activity's shape and the serviceurl claim, and calls our turn
  // handler. A malformed activity is a 400 below; if the turn handler throws, it's surfaced as a 500.
  try {
    // The SDK's Request type is structurally compatible with botReq.
    // Cast at the boundary so the type-check stays honest elsewhere.
    // TEAMSSDK1126: the Agents SDK takes the caller's identity from request.user (its own authorizeJWT would set it).
    // The claims are the ones the channel-token verifier above checked; without them the SDK runs the turn as anonymous.
    await adapter.process({ ...botReq, user: auth.claims } as never, res as never, turn)
  } catch (err) {
    // TEAMSSDK1126: the Agents SDK validates the activity's shape (Activity.fromObject, zod) inside process. A
    // malformed activity is a 400, like the ones refused at the door above: a 500 would make the connector retry it.
    if ((err as { name?: unknown } | null)?.name === 'ZodError') {
      process.stderr.write('teams channel: 400 an activity the SDK refused as malformed\n')
      return new Response('malformed activity', { status: 400, headers: { 'content-type': 'text/plain' } })
    }
    process.stderr.write(`teams channel: adapter.process threw: ${err}\n`)
    // adapter.process already wrote its own response on most errors;
    // if not, give the connector a 500 so it retries.
    // (The done promise hasn't resolved yet → we resolve manually.)
    res.status(500)
    res.end('internal error')
  }
  return done
}

export interface RunningListener {
  port: number
  url: string
  stop(): Promise<void>
  /**
   * Runs the SAME turn handler the HTTP path uses on an activity-only turn (no CloudAdapter, no JWT: the caller
   * built the activity from a source it trusts, i.e. Microsoft Graph). No gate is skipped — this is the entry
   * point of the backfill poll, and it goes through dedupedTurn like a live message.
   */
  submitActivity(activity: Activity): Promise<void>
}

/**
 * Start the HTTP listener and return a handle the caller can stop later.
 * Mounts:
 *
 *   POST /api/messages — Bot Framework messaging endpoint. The reverse proxy
 *                         (Caddy / nginx / Cloudflare Tunnel) forwards here.
 *   GET  /health        — Unauthenticated liveness. Returns "ok".
 */
export function startListener(deps: AdapterDeps & { inboundAuth: ChannelTokenVerifier; approvalCard: ApprovalForwarder }): RunningListener {
  const { config, adapter } = deps
  // One handler for both entry points: the HTTP path below (wrapped for the early ack) and submitActivity, which
  // the Graph backfill uses. Every gate, the dedup store included, is in the handler, so a backfilled message is
  // indistinguishable from a live one as far as the checks are concerned.
  const handler = makeTurnHandler(deps)
  const turn = makeEarlyAckTurn(handler)

  const server = Bun.serve({
    hostname: config.bindHost,
    port: config.port,
    development: false,
    // Fail loudly with EADDRINUSE if another instance is already listening.
    // Without this, Bun defaults to SO_REUSEPORT and lets multiple processes
    // share the port — Linux then distributes inbound connections round-robin,
    // which means a stray plugin invocation in another shell silently steals
    // half the Teams traffic. Confirmed during the 2026-05-18 cutover.
    reusePort: false,
    async fetch(req): Promise<Response> {
      const url = new URL(req.url)
      // GET /health — lets the reverse proxy + monitoring poke us without
      // a JWT. No state leak; just "process is alive".
      if (req.method === 'GET' && url.pathname === '/health') {
        return new Response('ok', { status: 200, headers: { 'content-type': 'text/plain' } })
      }
      // /files/<token> — outbound file download. No JWT here; the token IS
      // the secret. See docs/specs/2026-05-19-outbound-file-transfers.md.
      if (url.pathname.startsWith('/files/')) {
        if (!deps.outbox) {
          return new Response('not found', { status: 404 })
        }
        return handleFilesRequest(req, deps.outbox)
      }
      if (url.pathname === '/api/messages') {
        if (req.method !== 'POST') {
          return new Response('method not allowed', { status: 405 })
        }
        return handleMessagesPost(req, deps, turn)
      }
      return new Response('not found', { status: 404 })
    },
    error(err) {
      process.stderr.write(`teams channel: server error: ${err.message ?? err}\n`)
      return new Response('internal error', { status: 500 })
    },
  })

  // Note the listener URL — used by tests and logged on startup.
  const port = Number(server.port)
  const url = `http://${config.bindHost}:${port}`
  process.stderr.write(`teams channel: listening on ${url} (tenant pinned to ${config.tenantId.slice(0, 8)}…)\n`)

  return {
    port,
    url,
    async stop() {
      await server.stop(true)
    },
    submitActivity(activity) {
      return handler({ activity })
    },
  }
}
