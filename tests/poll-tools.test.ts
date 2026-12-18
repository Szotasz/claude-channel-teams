import { afterEach, beforeEach, describe, expect, test } from 'bun:test'
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { createPollStore, pollCard, type PollStore } from '../src/teams/poll.js'
import { createPollTools } from '../src/teams/pollTools.js'

let dir: string
let file: string
let store: PollStore
let cardCalls: { conv: string; card: Record<string, any>; isPublic?: boolean }[]
let updates: { conv: string; id: string; card: Record<string, any> }[]
let events: any[]
let sendError: Error | undefined
let updateError: Error | undefined
let allowedError: Error | undefined
let publicError: Error | undefined
let sentId: string | undefined
let holdUpdates = false
let held: (() => void)[] = []
let onSend: ((card: Record<string, any>) => void) | undefined
let clock: Date

const sender = {
  async sendPollCard(conv: string, card: Record<string, unknown>, isPublic?: boolean) {
    if (sendError) throw sendError
    onSend?.(card)
    cardCalls.push({ conv, card, isPublic })
    return sentId
  },
  async updatePollCard(conv: string, id: string, card: Record<string, unknown>) {
    if (updateError) throw updateError
    if (holdUpdates) await new Promise<void>(r => held.push(r))
    updates.push({ conv, id, card })
  },
  assertAllowedConversation(conv: string) {
    if (allowedError) throw allowedError
    return { conv }
  },
  assertPublicAllowed(_conv: string, _isPublic: boolean | undefined) {
    if (publicError) throw publicError
  },
}

const tools = () => createPollTools({ store, sender, onEvent: e => events.push(e), tenantId: 'tenant-1', now: () => clock })
const base = { conversation_id: 'c1', question: 'Lunch?', options: ['Pizza', 'Sushi'] }
const idOf = (text: string) => /poll_id=([0-9a-f]{16})/.exec(text)![1]!

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'poll-tools-'))
  file = join(dir, 'polls.json')
  store = createPollStore(file)
  cardCalls = []
  updates = []
  events = []
  sendError = undefined
  updateError = undefined
  allowedError = undefined
  publicError = undefined
  holdUpdates = false
  held = []
  onSend = undefined
  sentId = 'm1'
  clock = new Date('2026-01-01T10:00:00.000Z')
})
afterEach(() => rmSync(dir, { recursive: true, force: true }))

describe('createPoll', () => {
  test('sends one open card and stores the message id', async () => {
    const out = await tools().createPoll(base)
    const id = idOf(out)
    expect(out).toBe(`poll created (poll_id=${id}, conv=c1, message_id=m1)`)
    expect(cardCalls).toHaveLength(1)
    const poll = store.get(id)!
    expect(poll.messageId).toBe('m1')
    expect(cardCalls[0]!.card).toEqual(pollCard({ ...poll, messageId: undefined } as any))
    for (const a of cardCalls[0]!.card.actions) expect(a.data.pollId).toBe(id)
  })

  test('public is passed on to the sender, absent when not given', async () => {
    await tools().createPoll({ ...base, public: true })
    await tools().createPoll(base)
    expect(cardCalls.map(c => c.isPublic)).toEqual([true, undefined])
  })

  test('without a sent id the message is omitted', async () => {
    sentId = undefined
    const out = await tools().createPoll(base)
    expect(out).toBe(`poll created (poll_id=${idOf(out)}, conv=c1)`)
  })

  test('closes_in_minutes sets closesAt; null optional fields are absent', async () => {
    const out = await tools().createPoll({ ...base, closes_in_minutes: 10, public: null })
    expect(store.get(idOf(out))!.closesAt).toBe('2026-01-01T10:10:00.000Z')
    const out2 = await tools().createPoll({ ...base, closes_in_minutes: null })
    expect(store.get(idOf(out2))!.closesAt).toBeUndefined()
  })

  test('argument errors', async () => {
    const t = tools()
    await expect(t.createPoll({ ...base, conversation_id: '' })).rejects.toThrow('create_poll requires a non-empty conversation_id string')
    await expect(t.createPoll({ ...base, options: 'a' })).rejects.toThrow('options must be an array of strings')
    await expect(t.createPoll({ ...base, options: ['a', 1] })).rejects.toThrow('options must be an array of strings')
    for (const m of [4, 10081, 5.5, '10']) {
      await expect(t.createPoll({ ...base, closes_in_minutes: m })).rejects.toThrow('closes_in_minutes must be an integer from 5 to 10080')
    }
    await expect(t.createPoll({ ...base, public: 'yes' })).rejects.toThrow('public must be a boolean')
    expect(cardCalls).toHaveLength(0)
  })

  test('a failing send closes the poll and rethrows the same error', async () => {
    sendError = new Error('boom')
    let caught: unknown
    try {
      await tools().createPoll(base)
    } catch (e) {
      caught = e
    }
    expect(caught).toBe(sendError)
    const file2 = JSON.parse(await Bun.file(file).text())
    expect(file2.polls).toHaveLength(1)
    expect(file2.polls[0].closed).toBe(true)
  })
})

describe('closePoll', () => {
  test('returns the result, updates the card once with the closed card, sends no event', async () => {
    const id = idOf(await tools().createPoll(base))
    const out = await tools().closePoll({ poll_id: id })
    expect(out).toContain('Lunch?')
    expect(out.endsWith('closed')).toBe(true)
    expect(updates).toHaveLength(1)
    expect(updates[0]!.id).toBe('m1')
    expect(updates[0]!.conv).toBe('c1')
    expect(updates[0]!.card).toEqual(pollCard(store.get(id)!))
    expect(updates[0]!.card.actions).toBeUndefined()
    expect(events).toHaveLength(0)
  })

  test('closing twice says already closed and sends the same closed card again', async () => {
    const id = idOf(await tools().createPoll(base))
    await tools().closePoll({ poll_id: id })
    const out = await tools().closePoll({ poll_id: id })
    expect(out.endsWith('\n(already closed)')).toBe(true)
    expect(updates).toHaveLength(2)
    expect(updates[1]!.card).toEqual(updates[0]!.card)
    expect(events).toHaveLength(0)
  })

  test('a failed update keeps the poll closed and says so', async () => {
    const id = idOf(await tools().createPoll(base))
    updateError = new Error('nope')
    const out = await tools().closePoll({ poll_id: id })
    expect(out.endsWith('\n(the card could not be updated)')).toBe(true)
    expect(store.get(id)!.closed).toBe(true)
  })

  test('argument errors', async () => {
    await expect(tools().closePoll({})).rejects.toThrow('close_poll requires a non-empty poll_id string')
    await expect(tools().closePoll({ poll_id: 'ffffffffffffffff' })).rejects.toThrow('unknown poll_id')
  })
})

describe('expireDue', () => {
  test('closes only due polls, updates the card, emits one event, and never repeats', async () => {
    const dueId = idOf(await tools().createPoll({ ...base, closes_in_minutes: 5 }))
    const laterId = idOf(await tools().createPoll({ ...base, closes_in_minutes: 60 }))
    const openId = idOf(await tools().createPoll(base))
    clock = new Date('2026-01-01T10:06:00.000Z')
    expect(await tools().expireDue()).toBe(1)
    expect(store.get(dueId)!.closed).toBe(true)
    expect(store.get(laterId)!.closed).toBe(false)
    expect(store.get(openId)!.closed).toBe(false)
    expect(updates).toHaveLength(1)
    expect(events).toHaveLength(1)
    expect(events[0].pollClosed).toBe(dueId)
    expect(events[0].text.startsWith('[Poll closed]\nPoll ')).toBe(true)
    expect(events[0]).toMatchObject({ conversationId: 'c1', aadObjectId: '', tenantId: 'tenant-1', fromName: '', messageId: 'm1' })
    expect(await tools().expireDue()).toBe(0)
    expect(events).toHaveLength(1)
  })

  test('a failed card update is ignored and the event is still sent', async () => {
    await tools().createPoll({ ...base, closes_in_minutes: 5 })
    clock = new Date('2026-01-01T11:00:00.000Z')
    updateError = new Error('nope')
    expect(await tools().expireDue()).toBe(1)
    expect(events).toHaveLength(1)
  })

  test('a corrupt state file returns 0, emits nothing and does not throw', async () => {
    writeFileSync(file, '{not json')
    expect(await tools().expireDue()).toBe(0)
    expect(events).toHaveLength(0)
  })

  test('a poll without a message id expires with an event and no update', async () => {
    sentId = undefined
    await tools().createPoll({ ...base, closes_in_minutes: 5 })
    clock = new Date('2026-01-01T11:00:00.000Z')
    expect(await tools().expireDue()).toBe(1)
    expect(updates).toHaveLength(0)
    expect(events).toHaveLength(1)
    expect('messageId' in events[0]).toBe(false)
  })
})

describe('voteRecorded', () => {
  const mk = (messageId?: string) => {
    const poll = store.create({ conversationId: 'c1', question: 'Lunch?', options: ['Pizza', 'Sushi'] }, clock)
    if (messageId) store.setMessageId(poll.id, messageId)
    return store.get(poll.id)!
  }
  async function capture(f: () => Promise<void> | void): Promise<string> {
    const orig = process.stderr.write
    let out = ''
    process.stderr.write = ((c: any) => {
      out += String(c)
      return true
    }) as any
    try {
      await f()
    } finally {
      process.stderr.write = orig
    }
    return out
  }

  test('with a message id: one card update, no event', async () => {
    const poll = mk('m9')
    tools().voteRecorded(poll)
    await new Promise(r => setTimeout(r, 0))
    expect(updates).toEqual([{ conv: 'c1', id: 'm9', card: pollCard(poll) }])
    expect(events).toEqual([])
  })

  test('without a message id: nothing', async () => {
    tools().voteRecorded(mk())
    await new Promise(r => setTimeout(r, 0))
    expect(updates).toEqual([])
    expect(events).toEqual([])
  })

  test('a rejecting update is logged and not unhandled', async () => {
    const poll = mk('m9')
    updateError = new Error('boom secret')
    const unhandled: unknown[] = []
    const h = (e: unknown) => unhandled.push(e)
    process.on('unhandledRejection', h)
    const err = await capture(async () => {
      expect(() => tools().voteRecorded(poll)).not.toThrow()
      await new Promise(r => setTimeout(r, 0))
    })
    process.off('unhandledRejection', h)
    expect(err).toContain('teams channel: poll card update failed')
    expect(err).not.toContain('secret')
    expect(unhandled).toEqual([])
  })

  test('the update carries the store current state, not the snapshot', async () => {
    const poll = mk('m9')
    store.vote(poll.id, 'aad-9', 1, 'Bob')
    const t = createPollTools({ store, sender, onEvent: e => events.push(e), tenantId: 'tenant-1' })
    // A stale snapshot: the update must still show the store's current state.
    t.voteRecorded(poll)
    await new Promise(r => setTimeout(r, 0))
    expect(updates.length).toBe(1)
    expect(updates[0]!.id).toBe('m9')
    expect(updates[0]!.card).toEqual(pollCard(store.get(poll.id)!))
  })
})

describe('review round 1', () => {
  const tick = () => new Promise(r => setTimeout(r, 0))
  async function releaseAll(): Promise<void> {
    while (held.length) {
      held.shift()!()
      await tick()
    }
  }

  test('close_poll during an expiry sweep sends no event for that poll', async () => {
    const t = tools()
    const p = idOf(await t.createPoll({ ...base, closes_in_minutes: 5 }))
    const q = idOf(await t.createPoll({ ...base, closes_in_minutes: 5 }))
    clock = new Date('2026-01-01T10:06:00.000Z')
    holdUpdates = true
    const sweep = t.expireDue()
    await tick()
    const closing = t.closePoll({ poll_id: q })
    await tick()
    for (let i = 0; i < 5; i++) {
      await releaseAll()
      await tick()
    }
    await closing
    await sweep
    expect(events.map(e => e.pollClosed)).toEqual([p])
  })

  test('overlapping sweeps send one event per poll', async () => {
    const t = tools()
    const p = idOf(await t.createPoll({ ...base, closes_in_minutes: 5 }))
    const q = idOf(await t.createPoll({ ...base, closes_in_minutes: 5 }))
    clock = new Date('2026-01-01T10:06:00.000Z')
    holdUpdates = true
    const s1 = t.expireDue()
    await tick()
    const s2 = await t.expireDue()
    expect(s2).toBe(0)
    for (let i = 0; i < 5; i++) {
      await releaseAll()
      await tick()
    }
    expect(await s1).toBe(2)
    expect(events.map(e => e.pollClosed).sort()).toEqual([p, q].sort())
  })

  test('a slow vote update cannot overwrite the closed card', async () => {
    const t = tools()
    const id = idOf(await t.createPoll(base))
    store.vote(id, 'aad-1', 0, 'Ann')
    holdUpdates = true
    t.voteRecorded(store.get(id)!)
    await tick()
    const closing = t.closePoll({ poll_id: id })
    await tick()
    // Newest held update first: the vote's update is the slow one and finishes last if it was already sent.
    for (let i = 0; i < 5; i++) {
      while (held.length) {
        held.pop()!()
        await tick()
      }
      await tick()
    }
    await closing
    expect(updates).toHaveLength(2)
    expect(updates[1]!.card).toEqual(pollCard(store.get(id)!))
    expect(store.get(id)!.closed).toBe(true)
    expect(updates[1]!.card.actions).toBeUndefined()
  })

  test('a vote update sends the current state, not the snapshot', async () => {
    const t = tools()
    const id = idOf(await t.createPoll(base))
    const first = store.vote(id, 'aad-1', 0, 'Ann')!.poll
    store.vote(id, 'aad-2', 1, 'Bob')
    t.voteRecorded(first)
    await tick()
    await tick()
    expect(updates).toHaveLength(1)
    expect(updates[0]!.card).toEqual(pollCard(store.get(id)!))
  })

  test('a refused conversation stores no poll', async () => {
    allowedError = new Error('Unknown conversation')
    await expect(tools().createPoll(base)).rejects.toThrow('Unknown conversation')
    expect(cardCalls).toHaveLength(0)
    expect(existsSync(file)).toBe(false)
  })

  test('a refused public post stores no poll', async () => {
    publicError = new Error('Public post not allowed')
    await expect(tools().createPoll({ ...base, public: true })).rejects.toThrow('Public post not allowed')
    expect(cardCalls).toHaveLength(0)
    expect(existsSync(file)).toBe(false)
  })

  test('a failed setMessageId still reports the card as created', async () => {
    const t = createPollTools({
      store: { ...store, setMessageId: () => {
        throw new Error('disk')
      } },
      sender,
      onEvent: e => events.push(e),
      tenantId: 'tenant-1',
      now: () => clock,
    })
    const out = await t.createPoll(base)
    expect(out).toContain('poll created (poll_id=')
    expect(out).toContain('message_id=m1')
    expect(out).toContain('(the message id could not be stored')
    expect(cardCalls).toHaveLength(1)
  })

  test('a vote during the send updates the card once the message id is stored', async () => {
    const t = tools()
    onSend = card => {
      store.vote(card.actions[0].data.pollId, 'aad-1', 0, 'Ann')
    }
    const out = await t.createPoll(base)
    const id = idOf(out)
    await tick()
    await tick()
    expect(updates).toHaveLength(1)
    expect(updates[0]!.id).toBe('m1')
    expect(updates[0]!.card).toEqual(pollCard(store.get(id)!))
    expect(Object.keys(store.get(id)!.votes)).toHaveLength(1)
  })

  test('no extra update when nobody voted during the send', async () => {
    await tools().createPoll(base)
    await tick()
    await tick()
    expect(updates).toHaveLength(0)
  })

  test('a later sweep runs after an earlier one finished', async () => {
    const t = tools()
    const p = idOf(await t.createPoll({ ...base, closes_in_minutes: 5 }))
    const q = idOf(await t.createPoll({ ...base, closes_in_minutes: 10 }))
    clock = new Date('2026-01-01T10:06:00.000Z')
    expect(await t.expireDue()).toBe(1)
    clock = new Date('2026-01-01T10:11:00.000Z')
    expect(await t.expireDue()).toBe(1)
    expect(events.map(e => e.pollClosed)).toEqual([p, q])
  })

  test('closing a poll without a message id adds no update note', async () => {
    sentId = undefined
    const id = idOf(await tools().createPoll(base))
    const out = await tools().closePoll({ poll_id: id })
    expect(out).not.toContain('(the card could not be updated)')
    expect(updates).toHaveLength(0)
  })

  test('closing an already closed poll tries the card update again', async () => {
    const t = tools()
    const id = idOf(await t.createPoll(base))
    updateError = new Error('down')
    const first = await t.closePoll({ poll_id: id })
    expect(first).toContain('(the card could not be updated)')
    expect(store.get(id)!.closed).toBe(true)
    updateError = undefined
    const second = await t.closePoll({ poll_id: id })
    expect(second).toContain('(already closed)')
    expect(second).not.toContain('(the card could not be updated)')
    expect(updates).toHaveLength(1)
    expect(updates[0]!.card).toEqual(pollCard(store.get(id)!))
  })

  test('the expiry event is sent even when the card update fails', async () => {
    const t = tools()
    await t.createPoll({ ...base, closes_in_minutes: 5 })
    const id = (store.due(new Date('2026-01-01T10:06:00.000Z'))[0]!).id
    updateError = new Error('not allowed')
    clock = new Date('2026-01-01T10:06:00.000Z')
    expect(await t.expireDue()).toBe(1)
    expect(events).toHaveLength(1)
    expect(events[0].pollClosed).toBe(id)
  })

  test('a failed update after a vote during the send is logged', async () => {
    const t = tools()
    onSend = card => {
      store.vote(card.actions[0].data.pollId, 'aad-1', 0, 'Ann')
    }
    updateError = new Error('down')
    const realWrite = process.stderr.write
    let text = ''
    try {
      process.stderr.write = ((chunk: any) => {
        text += typeof chunk === 'string' ? chunk : String(chunk)
        return true
      }) as any
      await t.createPoll(base)
      await new Promise(r => setTimeout(r, 0))
      await new Promise(r => setTimeout(r, 0))
    } finally {
      process.stderr.write = realWrite
    }
    expect(text).toContain('teams channel: poll card update failed')
  })

  test('closing a closed poll without a message id adds no update note', async () => {
    sentId = undefined
    const t = tools()
    const id = idOf(await t.createPoll(base))
    await t.closePoll({ poll_id: id })
    const out = await t.closePoll({ poll_id: id })
    expect(out).toContain('(already closed)')
    expect(out).not.toContain('(the card could not be updated)')
    expect(updates).toHaveLength(0)
  })
})
