import { afterAll, describe, expect, test } from 'bun:test'
import { mkdtempSync, rmSync } from 'fs'
import { tmpdir } from 'os'
import { join } from 'path'

import { createReplySender, LATEST_PRIVATE_MESSAGE } from '../src/teams/reply'
import { createAllowlist } from '../src/pairing/allowlist'
import { createConversationRefStore } from '../src/teams/conversationRefs'
import { createTargetedInbound } from '../src/teams/targetedInbound'
import { POLL_VERB } from '../src/teams/poll'

const tmpDirs: string[] = []
afterAll(() => {
  for (const d of tmpDirs) rmSync(d, { recursive: true, force: true })
})

const SENDER = '00000000-0000-4000-8000-000000000001'
const TENANT = '00000000-0000-4000-8000-000000000002'
const CT = 'application/vnd.microsoft.card.adaptive'
const NOW = 1_000_000
const CARD = {
  type: 'AdaptiveCard',
  version: '1.5',
  body: [{ type: 'TextBlock', text: 'Lunch?' }],
  actions: [{ type: 'Action.Execute', title: 'Pizza', verb: POLL_VERB, data: { poll: 'p1', option: 0 } }],
}

function setup(opts: { sendResult?: unknown; acks?: any } = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'cct-replypoll-'))
  tmpDirs.push(dir)
  const allowlist = createAllowlist(join(dir, 'allowlist.json'))
  allowlist.addEntry(SENDER)
  const refs = createConversationRefStore()
  refs.put('conv-abc', { conversation: { id: 'conv-abc' } } as any, SENDER)
  const targetedInbound = createTargetedInbound()
  const state = { calls: 0, sent: [] as any[], updated: [] as any[] }
  const adapter = {
    async continueConversation(_a: string, _r: any, logic: any) {
      state.calls++
      await logic({
        async sendActivity(act: any) {
          state.sent.push(act)
          return 'sendResult' in opts ? opts.sendResult : { id: 'm1' }
        },
        async updateActivity(act: any) {
          state.updated.push(act)
          return { id: 'ignored' }
        },
      })
    },
  } as any
  const config = {
    stateDir: '/tmp/unused', allowlistFile: '/tmp/unused', appId: 'a', appPassword: 'p', appType: 'SingleTenant' as const,
    tenantId: TENANT, bindHost: '127.0.0.1', port: 0,
  }
  const sender = createReplySender({ config, adapter, allowlist, refs, targetedInbound, acks: opts.acks, now: () => NOW } as any)
  return { ...sender, state, allowlist, targetedInbound }
}

const attachment = { contentType: CT, content: CARD }

describe('reply: sendPollCard', () => {
  test('sends one card message and returns its id', async () => {
    const s = setup()
    expect(await s.sendPollCard('conv-abc', CARD)).toBe('m1')
    expect(s.state.sent).toHaveLength(1)
    const act = s.state.sent[0]
    expect(act.type).toBe('message')
    expect(act.text).toBeUndefined()
    expect(act.attachments).toHaveLength(1)
    expect(act.attachments[0]).toEqual(attachment)
  })

  test('a card with the reserved poll verb is sent', async () => {
    const s = setup()
    expect(JSON.stringify(CARD)).toContain(POLL_VERB)
    await s.sendPollCard('conv-abc', CARD)
    expect(s.state.sent[0].attachments[0].content.actions[0].verb).toBe(POLL_VERB)
  })

  test.each([[undefined], [{ id: '' }]])('no id from the SDK (%p) returns undefined', async res => {
    const s = setup({ sendResult: res })
    expect(await s.sendPollCard('conv-abc', CARD)).toBeUndefined()
    expect(s.state.sent).toHaveLength(1)
  })

  test('unknown conversation rejects without calling the adapter', async () => {
    const s = setup()
    await expect(s.sendPollCard('conv-nope', CARD)).rejects.toThrow('unknown conversation_id: conv-nope')
    expect(s.state.calls).toBe(0)
  })

  test('sender removed from the allowlist rejects, nothing sent', async () => {
    const s = setup()
    s.allowlist.removeEntry(SENDER)
    await expect(s.sendPollCard('conv-abc', CARD)).rejects.toThrow('is not allowlisted')
    expect(s.state.calls).toBe(0)
    expect(s.state.sent).toHaveLength(0)
  })

  test('a poll card cancels the acknowledgement placeholder', async () => {
    const cancelled: string[] = []
    const acks = { cancel: (c: string) => cancelled.push(c), arm() {}, take: async () => undefined, stopAll() {} }
    const s = setup({ acks })
    expect(await s.sendPollCard('conv-abc', CARD)).toBe('m1')
    expect(cancelled).toEqual(['conv-abc'])
    // A refused send cancels nothing: it fails before the acknowledgement is touched.
    await expect(s.sendPollCard('conv-nope', CARD)).rejects.toThrow('unknown conversation_id: conv-nope')
    expect(cancelled).toEqual(['conv-abc'])
  })

  test('latest inbound targeted: refused with the sendReply text unless public', async () => {
    const s = setup()
    s.targetedInbound.noteDelivered('conv-abc', true, NOW)
    await expect(s.sendPollCard('conv-abc', CARD)).rejects.toThrow(LATEST_PRIVATE_MESSAGE)
    await expect(s.sendPollCard('conv-abc', CARD, false)).rejects.toThrow(LATEST_PRIVATE_MESSAGE)
    // the same error text sendReply gives
    await expect(s.sendReply('conv-abc', 'hi')).rejects.toThrow(LATEST_PRIVATE_MESSAGE)
    expect(s.state.calls).toBe(0)
    expect(await s.sendPollCard('conv-abc', CARD, true)).toBe('m1')
    expect(s.state.sent).toHaveLength(1)
  })
})

describe('reply: updatePollCard', () => {
  test('updates the message in place', async () => {
    const s = setup()
    await s.updatePollCard('conv-abc', 'msg-7', CARD)
    expect(s.state.sent).toHaveLength(0)
    expect(s.state.updated).toHaveLength(1)
    expect(s.state.updated[0]).toEqual({ type: 'message', id: 'msg-7', attachments: [attachment] })
  })

  test('unknown conversation rejects', async () => {
    const s = setup()
    await expect(s.updatePollCard('conv-nope', 'msg-7', CARD)).rejects.toThrow('unknown conversation_id: conv-nope')
    expect(s.state.updated).toHaveLength(0)
    expect(s.state.calls).toBe(0)
  })

  test('sender removed from the allowlist rejects', async () => {
    const s = setup()
    s.allowlist.removeEntry(SENDER)
    await expect(s.updatePollCard('conv-abc', 'msg-7', CARD)).rejects.toThrow('is not allowlisted')
    expect(s.state.updated).toHaveLength(0)
    expect(s.state.calls).toBe(0)
  })

  test('not refused when the latest inbound was targeted', async () => {
    const s = setup()
    s.targetedInbound.noteDelivered('conv-abc', true, NOW)
    await s.updatePollCard('conv-abc', 'msg-7', CARD)
    expect(s.state.updated).toHaveLength(1)
    expect(s.state.updated[0].id).toBe('msg-7')
  })
})
