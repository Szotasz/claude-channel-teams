import { afterEach, describe, expect, test } from 'bun:test'
import { mkdtempSync, rmSync } from 'fs'
import { tmpdir } from 'os'
import { join } from 'path'
import { BotAdapter, TurnContext, type Activity } from './helpers/sdk'

import { makeTurnHandler } from '../src/teams/adapter'
import { createReplySender } from '../src/teams/reply'
import { createAllowlist } from '../src/pairing/allowlist'
import { createPendingStore } from '../src/pairing/pair'
import { createConversationRefStore } from '../src/teams/conversationRefs'
import { POLL_VERB, createPollStore, pollCard, pollVoteFrom, type Poll, type PollStore } from '../src/teams/poll'
import { USER_VIEW_VERB, createKnownUsers, createUserViewStore } from '../src/teams/userViews'

const SENDER = '00000000-0000-4000-8000-000000000001'
const OTHER = '00000000-0000-4000-8000-000000000003'
const TENANT = '00000000-0000-4000-8000-000000000002'
const CT = 'application/vnd.microsoft.card.adaptive'

const tmpDirs: string[] = []
afterEach(() => {
  for (const d of tmpDirs.splice(0)) rmSync(d, { recursive: true, force: true })
})
function tempDir(prefix: string): string {
  const dir = mkdtempSync(join(tmpdir(), prefix))
  tmpDirs.push(dir)
  return dir
}

class RecordingAdapter extends BotAdapter {
  sent: any[] = []
  updated: any[] = []
  async sendActivities(_ctx: any, activities: any[]): Promise<any> {
    this.sent.push(...activities)
    return activities.map(() => ({ id: 'x' }))
  }
  async updateActivity(_ctx: any, activity: any): Promise<void> {
    this.updated.push(activity)
  }
  async deleteActivity(): Promise<void> {}
  async continueConversation(): Promise<void> {}
}

function act(overrides: Record<string, unknown> = {}): Activity {
  return {
    type: 'invoke',
    name: 'adaptiveCard/action',
    id: 'inv-1',
    replyToId: 'card-msg-1',
    timestamp: new Date('2026-05-18T19:43:00Z'),
    from: { id: 'user-1', name: 'Test User', aadObjectId: SENDER },
    conversation: { id: 'conv-abc', tenantId: TENANT },
    recipient: { id: 'bot-1', name: 'Bot' },
    channelId: 'msteams',
    serviceUrl: 'https://smba.trafficmanager.net/uk/',
    value: { action: { type: 'Action.Execute', title: 'Go', verb: 'go', data: { tender: 'T-1' } } },
    ...overrides,
  } as unknown as Activity
}

const click = (pollId: string, data: Record<string, unknown> = {}, over: Record<string, unknown> = {}, value: Record<string, unknown> = {}) =>
  act({
    value: { ...value, action: { type: 'Action.Execute', verb: POLL_VERB, data: { pollId, option: 0, ...data } } },
    ...over,
  })

function setup(opts: { polls?: 'real' | 'none' | Pick<PollStore, 'vote' | 'get'>; onPollVote?: (p: Poll) => void } = {}) {
  const voted: Poll[] = []
  const dir = tempDir('cct-poll-')
  const allowlist = createAllowlist(join(dir, 'allowlist.json'))
  allowlist.addEntry(SENDER)
  const pending = createPendingStore(join(dir, 'pending.json'))
  const events: any[] = []
  const bot = new RecordingAdapter()
  const store = createPollStore(join(dir, 'polls.json'))
  const poll = store.create({ conversationId: 'conv-abc', question: 'Ship it?', options: ['Go', 'No-go'] }, new Date())
  store.setMessageId(poll.id, 'card-msg-1')
  const polls = opts.polls === 'none' ? undefined : opts.polls === undefined || opts.polls === 'real' ? store : opts.polls
  const turn = makeTurnHandler({
    config: {
      stateDir: '/tmp/unused', allowlistFile: '/tmp/unused', appId: 'a', appPassword: 'p', appType: 'SingleTenant',
      tenantId: TENANT, bindHost: '127.0.0.1', port: 0, receivedFilesDir: '/tmp/unused',
    } as any,
    adapter: {} as any,
    allowlist,
    refs: createConversationRefStore(),
    onEvent: e => events.push(e),
    pending,
    ...(polls ? { polls } : {}),
    onPollVote: opts.onPollVote ?? (p => voted.push(p)),
  })
  const run = (a: Activity) => turn(new TurnContext(bot as any, a))
  return { run, events, bot, store, voted, id: poll.id }
}

/** Captures what the handler writes to stderr while f runs. */
async function captureStderr(f: () => Promise<void>): Promise<string> {
  const orig = process.stderr.write
  let out = ''
  process.stderr.write = ((chunk: any) => {
    out += String(chunk)
    return true
  }) as any
  try {
    await f()
  } finally {
    process.stderr.write = orig
  }
  return out
}

const answerBody = (t: { bot: RecordingAdapter }) => {
  expect(t.bot.sent.length).toBe(1)
  expect(t.bot.sent[0].type).toBe('invokeResponse')
  return t.bot.sent[0].value.body
}
const counts = (store: PollStore, id: string) => store.get(id)!.options.map((_, i) => Object.values(store.get(id)!.votes).filter(v => v.option === i).length)

describe('adapter: poll votes', () => {
  test('an allowlisted click records the vote, answers the card and calls onPollVote without updating in the turn', async () => {
    const t = setup()
    await t.run(click(t.id, { option: 0 }))
    const poll = t.store.get(t.id)!
    expect(poll.votes[SENDER]).toEqual({ option: 0, name: 'Test User' })
    const body = answerBody(t)
    expect(body.type).toBe(CT)
    expect(body.value).toEqual(pollCard(poll))
    expect(t.events).toEqual([])
    expect(t.voted.length).toBe(1)
    expect(t.voted[0]!.votes[SENDER]).toEqual({ option: 0, name: 'Test User' })
    expect(t.bot.updated).toEqual([])
  })

  test('a changed vote replaces the old one; a repeat gives no call', async () => {
    const t = setup()
    await t.run(click(t.id, { option: 0 }))
    await t.run(click(t.id, { option: 1 }))
    expect(counts(t.store, t.id)).toEqual([0, 1])
    expect(t.voted.length).toBe(2)
    expect(t.voted[1]!.votes[SENDER]!.option).toBe(1)
    t.bot.sent.length = 0
    await t.run(click(t.id, { option: 1 }))
    expect(counts(t.store, t.id)).toEqual([0, 1])
    expect(answerBody(t).type).toBe(CT)
    expect(t.voted.length).toBe(2)
    expect(t.bot.updated).toEqual([])
    expect(t.events).toEqual([])
  })

  test('a sender not on the allowlist is refused', async () => {
    const t = setup()
    const err = await captureStderr(() => t.run(click(t.id, {}, { from: { id: 'user-2', name: 'X', aadObjectId: OTHER } })))
    expect(err).toContain('drop poll vote from a sender not on the allowlist')
    expect(answerBody(t).value).toBe('Not allowed.')
    expect(t.store.get(t.id)!.votes).toEqual({})
    expect(t.events).toEqual([])
    expect(t.voted).toEqual([])
    expect(t.bot.updated).toEqual([])
  })

  const bad: [string, Record<string, unknown>, Record<string, unknown>][] = [
    ['option as a string', { option: '1' }, {}],
    ['fractional option', { option: 1.5 }, {}],
    ['negative option', { option: -1 }, {}],
    ['missing pollId', { pollId: undefined }, {}],
    ['pollId of 65 characters', { pollId: 'a'.repeat(65) }, {}],
    ['automatic trigger', {}, { trigger: 'automatic' }],
  ]
  for (const [name, data, value] of bad) {
    test(`malformed: ${name}`, async () => {
      const t = setup()
      await t.run(click(t.id, data, {}, value))
      expect(answerBody(t).value).toBe('Ignored.')
      expect(t.store.get(t.id)!.votes).toEqual({})
      expect(t.events).toEqual([])
      expect(t.voted).toEqual([])
      expect(t.bot.updated).toEqual([])
    })
  }

  test('unknown poll', async () => {
    const t = setup()
    await t.run(click('0123456789abcdef'))
    expect(answerBody(t).value).toBe('This poll is no longer available.')
    expect(t.voted).toEqual([])
    expect(t.bot.updated).toEqual([])
  })

  test('no polls dependency', async () => {
    const t = setup({ polls: 'none' })
    await t.run(click(t.id))
    expect(answerBody(t).value).toBe('This poll is no longer available.')
    expect(t.events).toEqual([])
  })

  test('a vote from another conversation is refused', async () => {
    const t = setup()
    await t.run(click(t.id, { option: 0 }, { conversation: { id: 'conv-other', tenantId: TENANT } }))
    const body = answerBody(t)
    expect(body.type).toBe('application/vnd.microsoft.activity.message')
    expect(body.value).toBe('This poll is no longer available.')
    expect(Object.values(t.store.get(t.id)!.votes)).toEqual([])
    expect(t.voted).toEqual([])
    expect(t.events).toEqual([])
  })

  test('a vote from a thread of the same channel counts', async () => {
    const t = setup()
    await t.run(click(t.id, { option: 0 }, { conversation: { id: 'conv-abc;messageid=123', tenantId: TENANT } }))
    const poll = t.store.get(t.id)!
    expect(poll.votes[SENDER]).toEqual({ option: 0, name: 'Test User' })
    expect(t.voted.length).toBe(1)
    const body = answerBody(t)
    expect(body.type).toBe(CT)
    expect(body.value).toEqual(pollCard(poll))
  })

  test('an option out of range is not recorded', async () => {
    const t = setup()
    await t.run(click(t.id, { option: 5 }))
    // The store throws on an out-of-range option and the handler catches it: 'Not recorded.'
    const body = answerBody(t)
    expect(body.type).toBe('application/vnd.microsoft.activity.message')
    expect(body.value).toBe('Not recorded.')
    expect(Object.values(t.store.get(t.id)!.votes)).toEqual([])
    expect(t.voted).toEqual([])
  })

  test('a sender not on the allowlist is refused before the payload is checked', async () => {
    const t = setup()
    const other = act({
      from: { id: 'user-3', name: 'Other', aadObjectId: OTHER },
      value: { action: { type: 'Action.Execute', verb: POLL_VERB, data: { pollId: t.id, option: 'x' } } },
    })
    await t.run(other)
    const body = answerBody(t)
    expect(body.type).toBe('application/vnd.microsoft.activity.message')
    expect(body.value).toBe('Not allowed.')
    expect(Object.values(t.store.get(t.id)!.votes)).toEqual([])
    expect(t.voted).toEqual([])
  })

  test('a closed poll answers the closed card and records nothing', async () => {
    const t = setup()
    t.store.close(t.id)
    await t.run(click(t.id))
    const body = answerBody(t)
    expect(body.type).toBe(CT)
    expect(body.value).toEqual(pollCard(t.store.get(t.id)!))
    expect('actions' in body.value).toBe(false)
    expect(t.store.get(t.id)!.votes).toEqual({})
    expect(t.voted).toEqual([])
    expect(t.bot.updated).toEqual([])
  })

  test('a store that throws gives Not recorded. and a fixed log line', async () => {
    let id = ''
    let called = false
    const t = setup({
      polls: {
        get: () => undefined,
        vote() {
          called = true
          throw new Error(`secret failure for poll ${id}`)
        },
      },
    })
    id = t.id
    const err = await captureStderr(() => t.run(click(t.id)))
    expect(answerBody(t).value).toBe('Not recorded.')
    expect(err).toContain('teams channel: poll vote not recorded')
    expect(err).not.toContain(t.id)
    expect(err).not.toContain('secret')
    expect(t.voted).toEqual([])
    expect(t.events).toEqual([])
    expect(called).toBe(true)
  })

  test('a store whose get throws gives Not recorded.', async () => {
    const t = setup({
      polls: {
        get() {
          throw new Error('secret get failure')
        },
        vote() {
          throw new Error('vote must not run')
        },
      },
    })
    const err = await captureStderr(() => t.run(click(t.id)))
    expect(answerBody(t).value).toBe('Not recorded.')
    expect(err).toContain('teams channel: poll vote not recorded')
    expect(err).not.toContain('secret')
    expect(t.voted).toEqual([])
  })

  test('a click after the closing time is not recorded and shows the closed card', async () => {
    const t = setup()
    const late = t.store.create(
      { conversationId: 'conv-abc', question: 'Late?', options: ['Go', 'No-go'], closesAt: '2026-01-01T10:05:00.000Z' },
      new Date('2026-01-01T10:00:00.000Z'),
    )
    t.store.setMessageId(late.id, 'late-msg-1')
    await t.run(click(late.id, { option: 0 }))
    expect(t.store.get(late.id)!.votes).toEqual({})
    expect(t.voted).toEqual([])
    const body = answerBody(t)
    expect(body.type).toBe(CT)
    expect(body.value).toEqual(pollCard({ ...t.store.get(late.id)!, closed: true }))
  })

  test('a throwing onPollVote is logged and does not fail the turn', async () => {
    const t = setup({
      onPollVote: () => {
        throw new Error('boom')
      },
    })
    const err = await captureStderr(() => t.run(click(t.id)))
    expect(err).toContain('teams channel: poll card update failed')
    expect(err).not.toContain('boom')
    expect(answerBody(t).type).toBe(CT)
  })

  test('an ordinary card action is still an event', async () => {
    const t = setup()
    await t.run(act())
    expect(t.events.length).toBe(1)
    expect(t.events[0].cardAction).toEqual({ kind: 'execute', verb: 'go' })
    expect(answerBody(t).value).toBe('Received.')
  })

  test('the voter name is cleaned', async () => {
    const t = setup()
    await t.run(click(t.id, {}, { from: { id: 'user-1', name: 'Ann "the\nboss"', aadObjectId: SENDER } }))
    const name = t.store.get(t.id)!.votes[SENDER]!.name
    expect(name).not.toContain('"')
    expect(name).not.toContain('\n')
    expect(name).toContain('Ann')
  })
})

describe('reply: reserved poll verb', () => {
  function rsetup() {
    const dir = tempDir('cct-pollreply-')
    const allowlist = createAllowlist(join(dir, 'allowlist.json'))
    allowlist.addEntry(SENDER)
    const refs = createConversationRefStore()
    refs.put('conv-abc', { conversation: { id: 'conv-abc' } } as any, SENDER)
    const state = { calls: 0 }
    const adapter = {
      async continueConversation(_a: string, _r: any, logic: any) {
        state.calls++
        await logic({ async sendActivity() { return { id: 'm1' } } })
      },
    } as any
    const knownUsers = createKnownUsers()
    knownUsers.set(SENDER, '29:mri-a')
    const userViews = createUserViewStore(500, () => 'view-9')
    const config = {
      stateDir: '/tmp/unused', allowlistFile: '/tmp/unused', appId: 'a', appPassword: 'p', appType: 'SingleTenant' as const,
      tenantId: TENANT, bindHost: '127.0.0.1', port: 0,
    }
    return { ...createReplySender({ config, adapter, allowlist, refs, knownUsers, userViews } as any), state }
  }
  const C = (t: string) => ({ type: 'AdaptiveCard', version: '1.5', body: [{ type: 'TextBlock', text: t }] })
  const withVerb = (verb: string) => ({
    ...C('x'),
    body: [{ type: 'ActionSet', actions: [{ type: 'Action.Execute', verb }] }],
  })

  test('a card with the poll verb is refused', async () => {
    const s = rsetup()
    await expect(s.sendReply('conv-abc', 'hi', withVerb(POLL_VERB))).rejects.toThrow(`card uses the reserved verb ${POLL_VERB}`)
    expect(s.state.calls).toBe(0)
  })

  test('a user_cards entry with the poll verb is refused', async () => {
    const s = rsetup()
    await expect(
      s.sendReply('conv-abc', 'hi', C('base'), { userCards: [{ aad_object_id: SENDER, card: withVerb(POLL_VERB) }] as any }),
    ).rejects.toThrow(`user_cards[0].card uses the reserved verb ${POLL_VERB}`)
    expect(s.state.calls).toBe(0)
  })

  test('the user view verb keeps its message', async () => {
    const s = rsetup()
    await expect(s.sendReply('conv-abc', 'hi', withVerb(USER_VIEW_VERB))).rejects.toThrow(
      'card uses the reserved verb teams-plugin-user-view',
    )
  })
})

describe('pollVoteFrom', () => {
  const action = { type: 'Action.Execute', verb: POLL_VERB, data: { pollId: 'p', option: 2, extra: true } }
  test('a vote', () => {
    expect(pollVoteFrom({ type: 'invoke', name: 'adaptiveCard/action', value: { action } })).toEqual({ pollId: 'p', option: 2 })
  })
  test('not a poll click', () => {
    expect(pollVoteFrom({ type: 'message', name: 'adaptiveCard/action', value: { action } })).toBeUndefined()
    expect(pollVoteFrom({ type: 'invoke', name: 'adaptiveCard/action', value: { action: { ...action, verb: 'go' } } })).toBeUndefined()
    expect(pollVoteFrom({ type: 'invoke', name: 'task/fetch', value: { action } })).toBeUndefined()
  })
})
