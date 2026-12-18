import { afterEach, beforeEach, describe, expect, test } from 'bun:test'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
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
let sentId: string | undefined
let clock: Date

const sender = {
  async sendPollCard(conv: string, card: Record<string, unknown>, isPublic?: boolean) {
    if (sendError) throw sendError
    cardCalls.push({ conv, card, isPublic })
    return sentId
  },
  async updatePollCard(conv: string, id: string, card: Record<string, unknown>) {
    if (updateError) throw updateError
    updates.push({ conv, id, card })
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

  test('closing twice says already closed and does not update again', async () => {
    const id = idOf(await tools().createPoll(base))
    await tools().closePoll({ poll_id: id })
    const out = await tools().closePoll({ poll_id: id })
    expect(out.endsWith('\n(already closed)')).toBe(true)
    expect(updates).toHaveLength(1)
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

  test('does not read the store', async () => {
    const poll = mk('m9')
    const t = createPollTools({
      store: new Proxy({}, { get() { throw new Error('store used') } }) as any,
      sender,
      onEvent: e => events.push(e),
      tenantId: 'tenant-1',
    })
    expect(() => t.voteRecorded(poll)).not.toThrow()
    await new Promise(r => setTimeout(r, 0))
    expect(updates.length).toBe(1)
  })
})
