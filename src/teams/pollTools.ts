/** The create_poll / close_poll tools and the expiry sweep. All logic here; src/server.ts only wires it. */

import type { ChannelEventSink } from './adapter.js'
import { pollCard, pollResultText, type Poll, type PollStore } from './poll.js'

export const MIN_CLOSE_MINUTES = 5
export const MAX_CLOSE_MINUTES = 10080

export interface PollToolDeps {
  store: PollStore
  sender: {
    /** The reply tool's check: throws when the conversation is unknown or its stored sender is no longer allowlisted. */
    assertAllowedConversation(conversationId: string): unknown
    /** The reply tool's check: throws for a public post right after a private (targeted) inbound unless isPublic. */
    assertPublicAllowed(conversationId: string, isPublic: boolean | undefined): void
    sendPollCard(conversationId: string, card: Record<string, unknown>, isPublic?: boolean): Promise<string | undefined>
    updatePollCard(conversationId: string, messageId: string, card: Record<string, unknown>): Promise<void>
  }
  onEvent: (event: Parameters<ChannelEventSink>[0]) => void
  tenantId: string
  now?: () => Date
}

type CardUpdate = 'updated' | 'nothing' | 'failed'

export function createPollTools(deps: PollToolDeps) {
  const now = () => (deps.now ?? (() => new Date()))()

  /** Card updates, per poll id, one after the other. */
  const chains = new Map<string, Promise<CardUpdate>>()
  let sweeping = false

  /**
   * Update the poll's card to the poll's CURRENT stored state, after every earlier update of the same poll has
   * finished. The last update therefore always shows the latest state: a slow vote-time update cannot overwrite a
   * newer tally or the closed card. 'nothing' when there is nothing to update (unknown poll, no message id yet);
   * 'failed' on a store or send error. Never rejects.
   */
  function refreshCard(pollId: string): Promise<CardUpdate> {
    const previous = chains.get(pollId) ?? Promise.resolve<CardUpdate>('nothing')
    const next = previous
      .then(async (): Promise<CardUpdate> => {
        const poll = deps.store.get(pollId)
        if (!poll?.messageId) return 'nothing'
        await deps.sender.updatePollCard(poll.conversationId, poll.messageId, pollCard(poll))
        return 'updated'
      })
      .catch((): CardUpdate => 'failed')
    chains.set(pollId, next)
    void next.then(() => {
      if (chains.get(pollId) === next) chains.delete(pollId)
    })
    return next
  }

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

    // The reply tool's outbound checks before anything is stored: a refused conversation leaves no poll behind and
    // evicts no closed one.
    deps.sender.assertPublicAllowed(conversationId, isPublic as boolean | undefined)
    deps.sender.assertAllowedConversation(conversationId)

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
    if (messageId) {
      let stored: Poll
      try {
        stored = deps.store.setMessageId(poll.id, messageId)
      } catch {
        // The card is out: report success, so the tool is not called again for a second card.
        return `poll created (poll_id=${poll.id}, conv=${conversationId}, message_id=${messageId})\n(the message id could not be stored: the card will not update for everyone)`
      }
      // A vote that arrived between the send and setMessageId could not update the card for everyone yet.
      if (Object.keys(stored.votes).length > 0) voteRecorded(stored)
    }
    return `poll created (poll_id=${poll.id}, conv=${conversationId}${messageId ? `, message_id=${messageId}` : ''})`
  }

  async function closePoll(args: Record<string, unknown>): Promise<string> {
    const id = args.poll_id
    if (typeof id !== 'string' || id.length === 0) throw new Error('close_poll requires a non-empty poll_id string')
    const poll = deps.store.get(id)
    if (!poll) throw new Error('unknown poll_id')
    if (poll.closed) {
      // A card update that failed at the first close gets another try.
      const again = poll.messageId ? await refreshCard(id) : 'nothing'
      return `${pollResultText(poll)}\n(already closed)` + (again === 'failed' ? '\n(the card could not be updated)' : '')
    }
    const closed = deps.store.close(id)
    if (!closed) throw new Error('unknown poll_id')
    const update = closed.messageId ? await refreshCard(id) : 'nothing'
    return pollResultText(closed) + (update === 'failed' ? '\n(the card could not be updated)' : '')
  }

  async function expireDue(): Promise<number> {
    // One sweep at a time: a sweep can outlast the one-minute timer while card updates retry.
    if (sweeping) return 0
    sweeping = true
    let count = 0
    try {
      for (const due of deps.store.due(now())) {
        // Read again: close_poll (or this sweep's earlier awaits) may have closed it since due() ran. get and close
        // are synchronous with nothing awaited in between, so no other close can slip in.
        const current = deps.store.get(due.id)
        if (!current || current.closed) continue
        const closed = deps.store.close(due.id)
        if (!closed) continue
        count++
        if (closed.messageId && (await refreshCard(closed.id)) === 'failed') {
          process.stderr.write('teams channel: poll card update failed\n')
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
    } finally {
      sweeping = false
    }
    return count
  }

  /** A vote was recorded: update the card for everyone, outside the inbound turn, with the poll's current state.
   *  Never throws, sends no event. */
  function voteRecorded(poll: Poll): void {
    void refreshCard(poll.id).then(update => {
      if (update === 'failed') process.stderr.write('teams channel: poll card update failed\n')
    })
  }

  return { createPoll, closePoll, expireDue, voteRecorded }
}
