/**
 * Polls: the store that keeps them and the Adaptive Card that shows one.
 *
 * `<stateDir>/polls.json` (the caller picks the file) holds exactly `{"version":1,"polls":[...]}`. Every method reads
 * the file afresh and does its read-modify-write synchronously in one call, so two handlers in one process (or a
 * store created twice) see each other's changes. Every write puts the whole state in a temporary file beside the
 * file (random suffix, mode 0600), fsyncs it and renames it over the file.
 *
 * A file that cannot be read as this state (unreadable, not JSON, another version, a poll with a wrong field) throws a
 * PollStateError and is never replaced with an empty store. The error message is fixed text, at most followed by an
 * error code in parentheses: it never carries input (no path, question, name or file content).
 *
 * Several plugin processes sharing one state directory are not supported: there is no cross-process lock.
 */

import { randomBytes } from 'crypto'
// The default export, every function looked up when it runs, so a test can stand in for one function.
import fs from 'node:fs'

export const POLL_VERB = 'teams-plugin-poll'
export const MAX_POLLS = 200
export const MAX_OPTIONS = 10
export const MIN_OPTIONS = 2
/** In UTF-16 units. */
export const MAX_QUESTION = 300
export const MAX_OPTION = 100
export const MAX_NAME = 100

export interface PollVote {
  option: number
  name: string
}

export interface Poll {
  /** 16 lowercase hex characters. */
  id: string
  conversationId: string
  /** Set after the card was sent (setMessageId). */
  messageId?: string
  question: string
  options: string[]
  /** ISO time. */
  createdAt: string
  /** ISO time. */
  closesAt?: string
  closed: boolean
  /** Key: aadObjectId, lower-case. */
  votes: Record<string, PollVote>
}

/** A poll state that cannot be read or written. The message is fixed text, optionally with an error code. */
export class PollStateError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'PollStateError'
  }
}

export interface PollStore {
  create(input: { conversationId: string; question: string; options: string[]; closesAt?: string }, now: Date): Poll
  setMessageId(pollId: string, messageId: string): Poll
  get(pollId: string): Poll | undefined
  /**
   * A poll whose closesAt is not after now counts as closed (the sweep may not have closed it yet).
   */
  vote(pollId: string, aadObjectId: string, option: number, name: string, now?: Date): { poll: Poll; recorded: boolean } | undefined
  /** Idempotent: closing a closed poll returns it unchanged. */
  close(pollId: string): Poll | undefined
  /** Open polls whose closesAt is not after now. */
  due(now: Date): Poll[]
}

/** The error's code when it looks like a Node error code (EISDIR, EXDEV, ...); never any other text from it. */
function codeOf(err: unknown): string {
  const code = (err as { code?: unknown } | undefined | null)?.code
  return typeof code === 'string' && /^[A-Z][A-Z0-9_]{0,31}$/.test(code) ? code : 'unknown error'
}

function isObject(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v)
}

const ID_RE = /^[0-9a-f]{16}$/
const BAD_POLL = 'poll state file holds an entry that is not a poll'

function isIsoTime(v: unknown): v is string {
  return typeof v === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(v) && !Number.isNaN(Date.parse(v))
}

/** A copy of the votes that treats every key, `__proto__` too, as plain data. */
function setOwn(target: Record<string, PollVote>, key: string, value: PollVote): void {
  Object.defineProperty(target, key, { value, enumerable: true, writable: true, configurable: true })
}

/** The poll when `raw` is exactly a poll as this module writes it; undefined otherwise. */
function parsePoll(raw: unknown): Poll | undefined {
  if (!isObject(raw)) return undefined
  if (typeof raw.id !== 'string' || !ID_RE.test(raw.id)) return undefined
  if (typeof raw.conversationId !== 'string') return undefined
  if (raw.messageId !== undefined && typeof raw.messageId !== 'string') return undefined
  if (typeof raw.question !== 'string') return undefined
  if (!Array.isArray(raw.options) || !raw.options.every((o: unknown) => typeof o === 'string')) return undefined
  if (!isIsoTime(raw.createdAt)) return undefined
  if (raw.closesAt !== undefined && !isIsoTime(raw.closesAt)) return undefined
  if (typeof raw.closed !== 'boolean') return undefined
  if (!isObject(raw.votes)) return undefined
  const options = raw.options as string[]
  const votes: Record<string, PollVote> = {}
  for (const [key, v] of Object.entries(raw.votes)) {
    if (!isObject(v) || typeof v.name !== 'string') return undefined
    if (typeof v.option !== 'number' || !Number.isInteger(v.option) || v.option < 0 || v.option >= options.length) return undefined
    setOwn(votes, key, { option: v.option, name: v.name })
  }
  const poll: Poll = {
    id: raw.id,
    conversationId: raw.conversationId,
    question: raw.question,
    options: [...options],
    createdAt: raw.createdAt,
    closed: raw.closed,
    votes,
  }
  if (raw.messageId !== undefined) poll.messageId = raw.messageId
  if (raw.closesAt !== undefined) poll.closesAt = raw.closesAt
  return poll
}

/** The stored polls. A missing file is an empty store; anything else that is not exactly this state throws. */
function readPolls(path: string): Poll[] {
  let text: string
  try {
    text = fs.readFileSync(path, 'utf8')
  } catch (err) {
    if ((err as { code?: unknown } | undefined | null)?.code !== 'ENOENT') throw new PollStateError(`poll state file cannot be read (${codeOf(err)})`)
    // A link whose target is gone reads as ENOENT too, but the name is there: not an empty store.
    let entry = true
    try {
      fs.lstatSync(path)
    } catch (lerr) {
      if ((lerr as { code?: unknown } | undefined | null)?.code !== 'ENOENT') throw new PollStateError(`poll state file cannot be read (${codeOf(lerr)})`)
      entry = false
    }
    if (entry) throw new PollStateError('poll state file is a link to a missing file')
    return []
  }
  let parsed: unknown
  try {
    parsed = JSON.parse(text)
  } catch {
    throw new PollStateError('poll state file is not valid JSON')
  }
  if (!isObject(parsed) || parsed.version !== 1 || !Array.isArray(parsed.polls)) {
    throw new PollStateError('poll state file does not hold version 1 and a list of polls')
  }
  const polls: Poll[] = []
  const seen = new Set<string>()
  for (const raw of parsed.polls) {
    const poll = parsePoll(raw)
    if (!poll || seen.has(poll.id)) throw new PollStateError(BAD_POLL)
    seen.add(poll.id)
    polls.push(poll)
  }
  return polls
}

/** A unique temporary file beside the destination, fsynced, then renamed over it. A failure leaves the destination as it was. */
function save(path: string, polls: Poll[]): void {
  const body = { version: 1, polls }
  const tmp = `${path}.${process.pid}.${randomBytes(8).toString('hex')}.tmp`
  let created = false
  try {
    // 'wx' = O_CREAT | O_EXCL: fails on any existing name, a symlink too
    const fd = fs.openSync(tmp, 'wx', 0o600)
    created = true
    try {
      fs.writeFileSync(fd, JSON.stringify(body, null, 2))
      fs.fchmodSync(fd, 0o600)
      fs.fsyncSync(fd)
    } finally {
      fs.closeSync(fd)
    }
    fs.renameSync(tmp, path)
    created = false
  } finally {
    if (created) {
      try {
        fs.unlinkSync(tmp)
      } catch {}
    }
  }
}

function write(path: string, polls: Poll[]): void {
  try {
    save(path, polls)
  } catch (err) {
    throw new PollStateError(`poll state file cannot be written (${codeOf(err)})`)
  }
}

const foldKey = (s: string) => s.trim().toLowerCase()

export function createPollStore(file: string): PollStore {
  return {
    create(input, now) {
      if (typeof input?.conversationId !== 'string' || input.conversationId === '') throw new Error('conversationId must be a non-empty string')
      if (typeof input.question !== 'string' || input.question.trim() === '') throw new Error('question must not be empty')
      const question = input.question.trim()
      if (question.length > MAX_QUESTION) throw new Error('question is too long')
      if (!Array.isArray(input.options) || input.options.length < MIN_OPTIONS || input.options.length > MAX_OPTIONS) {
        throw new Error('a poll needs a list of options within the allowed count')
      }
      const options: string[] = []
      const folded = new Set<string>()
      for (const o of input.options as unknown[]) {
        if (typeof o !== 'string' || o.trim() === '') throw new Error('every option must be a non-empty string')
        if (o.trim().length > MAX_OPTION) throw new Error('an option is too long')
        const key = foldKey(o)
        if (folded.has(key)) throw new Error('options must be different from each other')
        folded.add(key)
        options.push(o.trim())
      }
      let closesAt: string | undefined
      if (input.closesAt !== undefined) {
        if (!isIsoTime(input.closesAt)) throw new Error('closesAt must be an ISO time')
        if (!(Date.parse(input.closesAt) > now.getTime())) throw new Error('closesAt must be in the future')
        closesAt = input.closesAt
      }

      let polls = readPolls(file)
      if (polls.length >= MAX_POLLS) {
        let oldest = -1
        for (let i = 0; i < polls.length; i++) {
          if (!polls[i]!.closed) continue
          if (oldest < 0 || Date.parse(polls[i]!.createdAt) < Date.parse(polls[oldest]!.createdAt)) oldest = i
        }
        if (oldest < 0) throw new Error('too many open polls')
        polls = polls.filter((_, i) => i !== oldest)
      }
      let id = randomBytes(8).toString('hex')
      while (polls.some(p => p.id === id)) id = randomBytes(8).toString('hex')
      const poll: Poll = {
        id,
        conversationId: input.conversationId,
        question,
        options,
        createdAt: now.toISOString(),
        closed: false,
        votes: {},
      }
      if (closesAt !== undefined) poll.closesAt = closesAt
      polls.push(poll)
      write(file, polls)
      return poll
    },

    setMessageId(pollId, messageId) {
      if (typeof messageId !== 'string' || messageId === '') throw new Error('messageId must be a non-empty string')
      const polls = readPolls(file)
      const poll = polls.find(p => p.id === pollId)
      if (!poll) throw new Error('unknown poll')
      poll.messageId = messageId
      write(file, polls)
      return poll
    },

    get(pollId) {
      return readPolls(file).find(p => p.id === pollId)
    },

    vote(pollId, aadObjectId, option, name, now) {
      const polls = readPolls(file)
      const poll = polls.find(p => p.id === pollId)
      if (!poll) return undefined
      if (typeof aadObjectId !== 'string' || aadObjectId.trim() === '') throw new Error('invalid voter')
      if (!Number.isInteger(option) || option < 0 || option >= poll.options.length) throw new Error('invalid option')
      if (poll.closed || (now !== undefined && poll.closesAt !== undefined && Date.parse(poll.closesAt) <= now.getTime())) return { poll, recorded: false }
      const key = aadObjectId.toLowerCase()
      const cleanName = (typeof name === 'string' ? name : '').trim().slice(0, MAX_NAME)
      const current = Object.prototype.hasOwnProperty.call(poll.votes, key) ? poll.votes[key] : undefined
      if (current && current.option === option && current.name === cleanName) return { poll, recorded: false }
      setOwn(poll.votes, key, { option, name: cleanName })
      write(file, polls)
      return { poll, recorded: true }
    },

    close(pollId) {
      const polls = readPolls(file)
      const poll = polls.find(p => p.id === pollId)
      if (!poll) return undefined
      if (poll.closed) return poll
      poll.closed = true
      write(file, polls)
      return poll
    },

    due(now) {
      return readPolls(file).filter(p => !p.closed && p.closesAt !== undefined && Date.parse(p.closesAt) <= now.getTime())
    },
  }
}

// ---- card ----

export function tally(poll: Poll): { option: string; count: number; names: string[] }[] {
  const rows = poll.options.map(option => ({ option, count: 0, voters: [] as { id: string; name: string }[] }))
  for (const [id, v] of Object.entries(poll.votes)) {
    const row = rows[v.option]
    if (!row) continue
    row.count++
    row.voters.push({ id, name: v.name })
  }
  const cmp = (a: string, b: string) => (a < b ? -1 : a > b ? 1 : 0)
  return rows.map(r => ({
    option: r.option,
    count: r.count,
    names: r.voters.sort((a, b) => cmp(a.name, b.name) || cmp(a.id, b.id)).map(x => x.name),
  }))
}

export function pollCard(poll: Poll): Record<string, unknown> {
  const body: Record<string, unknown>[] = [{ type: 'TextBlock', text: poll.question, weight: 'bolder', wrap: true }]
  for (const row of tally(poll)) {
    body.push({ type: 'TextBlock', text: `${row.option}: ${row.count}`, wrap: true })
    if (row.count > 0) {
      body.push({
        type: 'TextBlock',
        text: row.names.map(n => (n === '' ? 'unnamed' : n)).join(', '),
        isSubtle: true,
        wrap: true,
        spacing: 'none',
      })
    }
  }
  if (poll.closed) {
    body.push({ type: 'TextBlock', text: 'Poll closed', weight: 'bolder' })
  } else if (poll.closesAt !== undefined) {
    body.push({ type: 'TextBlock', text: `Closes at ${poll.closesAt}`, isSubtle: true })
  }
  const card: Record<string, unknown> = {
    type: 'AdaptiveCard',
    $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
    version: '1.5',
    body,
  }
  if (!poll.closed) {
    card.actions = poll.options.map((option, index) => ({
      type: 'Action.Execute',
      title: option,
      verb: POLL_VERB,
      data: { pollId: poll.id, option: index },
    }))
  }
  return card
}

export function pollResultText(poll: Poll): string {
  const lines = [`Poll ${poll.id} "${poll.question}"`]
  for (const row of tally(poll)) {
    lines.push(`- ${row.option}: ${row.count}${row.count > 0 ? ` (${row.names.map(n => (n === '' ? 'unnamed' : n)).join(', ')})` : ''}`)
  }
  lines.push(poll.closed ? 'closed' : 'open')
  return lines.join('\n')
}

/** A poll button click: undefined when the activity is not an Action.Execute invoke with POLL_VERB;
 *  null when it is, but its data is not {pollId: string, option: integer >= 0} or it was fired automatically
 *  (value.trigger === 'automatic'); otherwise the vote. */
export function pollVoteFrom(activity: { type?: string; name?: string; value?: unknown }): { pollId: string; option: number } | null | undefined {
  if (activity.type !== 'invoke' || activity.name !== 'adaptiveCard/action') return undefined
  if (!isObject(activity.value)) return undefined
  const action = activity.value.action
  if (!isObject(action) || action.type !== 'Action.Execute' || action.verb !== POLL_VERB) return undefined
  if (activity.value.trigger === 'automatic') return null
  const data = action.data
  if (!isObject(data)) return null
  const { pollId, option } = data
  if (typeof pollId !== 'string' || pollId.length < 1 || pollId.length > 64) return null
  if (typeof option !== 'number' || !Number.isSafeInteger(option) || option < 0) return null
  return { pollId, option }
}
