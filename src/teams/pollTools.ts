/** The create_poll / close_poll tools and the expiry sweep. All logic here; src/server.ts only wires it. */

import type { ChannelEventSink } from './adapter.js'
import { pollCard, pollResultText, type Poll, type PollStore } from './poll.js'

export const MIN_CLOSE_MINUTES = 5
export const MAX_CLOSE_MINUTES = 10080

export interface PollToolDeps {
  store: PollStore
  sender: {
    sendPollCard(conversationId: string, card: Record<string, unknown>, isPublic?: boolean): Promise<string | undefined>
    updatePollCard(conversationId: string, messageId: string, card: Record<string, unknown>): Promise<void>
  }
  onEvent: (event: Parameters<ChannelEventSink>[0]) => void
  tenantId: string
  now?: () => Date
}

export function createPollTools(deps: PollToolDeps) {
  const now = () => (deps.now ?? (() => new Date()))()

  async function createPoll(args: Record<string, unknown>): Promise<string> {
    const conversationId = args.conversation_id
    if (typeof conversationId !== 'string' || conversationId.length === 0) {
      throw new Error('create_poll requires a non-empty conversation_id string')
    }
    const options = args.options
    if (!Array.isArray(options) || !options.every(o => typeof o === 'string')) {
      throw new Error('options must be an array of strings')
    }
    const minutes = args.closes_in_minutes ?? undefined
    if (minutes !== undefined && (typeof minutes !== 'number' || !Number.isInteger(minutes) || minutes < MIN_CLOSE_MINUTES || minutes > MAX_CLOSE_MINUTES)) {
      throw new Error('closes_in_minutes must be an integer from 5 to 10080')
    }
    const isPublic = args.public ?? undefined
    if (isPublic !== undefined && typeof isPublic !== 'boolean') throw new Error('public must be a boolean')

    const at = now()
    const poll = deps.store.create(
      {
        conversationId,
        question: args.question as string,
        options: options as string[],
        ...(minutes !== undefined ? { closesAt: new Date(at.getTime() + (minutes as number) * 60_000).toISOString() } : {}),
      },
      at,
    )
    let messageId: string | undefined
    try {
      messageId = await deps.sender.sendPollCard(conversationId, pollCard(poll), isPublic)
    } catch (err) {
      try {
        deps.store.close(poll.id)
      } catch {}
      throw err
    }
    if (messageId) deps.store.setMessageId(poll.id, messageId)
    return `poll created (poll_id=${poll.id}, conv=${conversationId}${messageId ? `, message_id=${messageId}` : ''})`
  }

  async function closePoll(args: Record<string, unknown>): Promise<string> {
    const id = args.poll_id
    if (typeof id !== 'string' || id.length === 0) throw new Error('close_poll requires a non-empty poll_id string')
    const poll = deps.store.get(id)
    if (!poll) throw new Error('unknown poll_id')
    if (poll.closed) return `${pollResultText(poll)}\n(already closed)`
    const closed = deps.store.close(id)
    if (!closed) throw new Error('unknown poll_id')
    let note = ''
    if (closed.messageId) {
      try {
        await deps.sender.updatePollCard(closed.conversationId, closed.messageId, pollCard(closed))
      } catch {
        note = '\n(the card could not be updated)'
      }
    }
    return pollResultText(closed) + note
  }

  async function expireDue(): Promise<number> {
    let count = 0
    try {
      for (const due of deps.store.due(now())) {
        const closed = deps.store.close(due.id)
        if (!closed) continue
        count++
        if (closed.messageId) {
          try {
            await deps.sender.updatePollCard(closed.conversationId, closed.messageId, pollCard(closed))
          } catch {
            process.stderr.write('teams channel: poll card update failed\n')
          }
        }
        deps.onEvent({
          text: '[Poll closed]\n' + pollResultText(closed),
          conversationId: closed.conversationId,
          aadObjectId: '',
          tenantId: deps.tenantId,
          fromName: '',
          ...(closed.messageId ? { messageId: closed.messageId } : {}),
          pollClosed: closed.id,
        })
      }
    } catch {
      process.stderr.write('teams channel: poll expiry skipped (state unreadable)\n')
    }
    return count
  }

  /** A vote was recorded: update the card for everyone, outside the inbound turn. Never throws, sends no event. */
  function voteRecorded(poll: Poll): void {
    if (!poll.messageId) return
    try {
      deps.sender
        .updatePollCard(poll.conversationId, poll.messageId, pollCard(poll))
        .catch(() => {
          process.stderr.write('teams channel: poll card update failed\n')
        })
    } catch {
      process.stderr.write('teams channel: poll card update failed\n')
    }
  }

  return { createPoll, closePoll, expireDue, voteRecorded }
}
