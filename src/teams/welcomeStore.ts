/**
 * The conversations that already had their welcome message (TEAMS_WELCOME).
 *
 * `<stateDir>/welcome-state.json` holds exactly `{"version":1,"conversations":[...]}`: the conversation ids that
 * were welcomed, as they arrived (case, punctuation and thread suffix kept), and nothing else: no timestamp,
 * identity, reference or text. Nothing is pruned: a conversation is welcomed once, and a reinstall, a restart or a
 * changed TEAMS_WELCOME_TEXT does not make it eligible again.
 *
 * claim() is synchronous and reads the file afresh every time, so two handlers in one plugin process (or a store
 * created twice) see each other's claims, with no asynchronous read-modify-write race between them. The claim is
 * taken BEFORE the message is sent and kept whatever the send does: a failed send, or a process that dies in
 * between, leaves the conversation claimed and the welcome is never resent. An atomic file and a remote send cannot
 * be one transaction: the claim is made once per conversation and its one send is retried on transient errors by
 * withSendRetry (sendRetry.ts). A retry after a timeout whose message did arrive can show the welcome twice, and a
 * send that still fails, or a crash after the claim, means no welcome.
 *
 * A file that cannot be read as this state (unreadable, not JSON, another shape) throws: it is never replaced with
 * an empty store, which would welcome every conversation again. The caller sends nothing then. Every failure to
 * read or write the state throws a WelcomeStateError whose message is fixed text, at most followed by an error code
 * in parentheses: it never carries input (no path, conversation id or file content), so it can be logged as is.
 *
 * The file only grows, one id per welcomed conversation, and is rewritten whole on each new claim, which is fine at
 * the scale of real installations.
 *
 * Several plugin processes sharing one state directory are not supported: there is no cross-process lock.
 */

import { randomBytes } from 'crypto'
// The default export, and every function looked up when it runs: a named import is bound once, so a test could not
// stand in for one function (renameSync) without replacing the module for every other test.
import fs from 'node:fs'

export interface WelcomeStore {
  /** Records the conversation and returns true when this caller is the first to claim it; false when it is already recorded. */
  claim(conversationId: string): boolean
}

/** A welcome state that cannot be read or written. The message is fixed text, optionally with an error code. */
export class WelcomeStateError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'WelcomeStateError'
  }
}

/** The error's code when it looks like a Node error code (EISDIR, EXDEV, ...); never any other text from it. */
function codeOf(err: unknown): string {
  const code = (err as { code?: unknown } | undefined | null)?.code
  return typeof code === 'string' && /^[A-Z][A-Z0-9_]{0,31}$/.test(code) ? code : 'unknown error'
}

type FileShape = { version: 1; conversations: string[] }

function isObject(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v)
}

/** A stored conversation id: any non-blank string. It is compared exactly, never trimmed. */
function isConversationId(v: unknown): v is string {
  return typeof v === 'string' && v.trim() !== ''
}

/**
 * The stored conversation ids, each once, in first-occurrence order. A missing file is an empty store; anything
 * else that is not exactly this state throws.
 */
function readConversations(path: string): string[] {
  let text: string
  try {
    text = fs.readFileSync(path, 'utf8')
  } catch (err) {
    if ((err as { code?: unknown } | undefined | null)?.code !== 'ENOENT') throw new WelcomeStateError(`welcome state file cannot be read (${codeOf(err)})`)
    // A link whose target is gone (a moved or unmounted state file) reads as ENOENT too, but the name is there:
    // taking it for an empty store would replace the link and welcome every conversation again.
    let entry = true
    try {
      fs.lstatSync(path)
    } catch (lerr) {
      if ((lerr as { code?: unknown } | undefined | null)?.code !== 'ENOENT') throw new WelcomeStateError(`welcome state file cannot be read (${codeOf(lerr)})`)
      entry = false
    }
    if (entry) throw new WelcomeStateError('welcome state file is a link to a missing file')
    return []
  }
  let parsed: unknown
  try {
    parsed = JSON.parse(text)
  } catch {
    throw new WelcomeStateError('welcome state file is not valid JSON')
  }
  if (!isObject(parsed) || parsed.version !== 1 || !Array.isArray(parsed.conversations)) {
    throw new WelcomeStateError('welcome state file does not hold version 1 and a list of conversation ids')
  }
  const conversations: unknown[] = parsed.conversations
  // One bad entry invalidates the whole file: dropping it could welcome that conversation a second time.
  if (!conversations.every(isConversationId)) {
    throw new WelcomeStateError('welcome state file holds an entry that is not a conversation id')
  }
  const out: string[] = []
  const seen = new Set<string>()
  for (const id of conversations) {
    if (!seen.has(id)) {
      seen.add(id)
      out.push(id)
    }
  }
  return out
}

/**
 * Written like the store in meetingTranscripts.ts: a unique temporary file beside the destination, then renamed
 * over it. A failure leaves the destination as it was and throws.
 */
function save(path: string, conversations: string[]): void {
  const body: FileShape = { version: 1, conversations }
  const tmp = `${path}.${process.pid}.${randomBytes(8).toString('hex')}.tmp`
  let created = false
  try {
    // 'wx' = O_CREAT | O_EXCL: fails on any existing name, a symlink too
    const fd = fs.openSync(tmp, 'wx', 0o600)
    created = true
    try {
      fs.writeFileSync(fd, JSON.stringify(body, null, 2))
      fs.fchmodSync(fd, 0o600)
    } finally {
      fs.closeSync(fd)
    }
    fs.renameSync(tmp, path)
    created = false
  } finally {
    // A temporary file this save created and did not rename is removed; a name it did not create is never touched.
    // A process killed between the open and the rename leaves its own temp file behind; it is never read or reused.
    if (created) {
      try {
        fs.unlinkSync(tmp)
      } catch {}
    }
  }
}

/**
 * The factory does no I/O: the directory is the caller's to have made, and nothing is written before the first
 * claim that adds a conversation.
 */
export function createWelcomeStore(file: string): WelcomeStore {
  return {
    claim(conversationId) {
      if (!isConversationId(conversationId)) {
        throw new TypeError('a welcome can only be claimed for a non-blank conversation id')
      }
      const conversations = readConversations(file)
      if (conversations.includes(conversationId)) return false
      try {
        save(file, [...conversations, conversationId])
      } catch (err) {
        throw new WelcomeStateError(`welcome state file cannot be written (${codeOf(err)})`)
      }
      return true
    },
  }
}
