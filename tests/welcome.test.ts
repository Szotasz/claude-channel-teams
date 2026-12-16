/**
 * The welcome message on installation (TEAMS_WELCOME) in the turn handler.
 *
 * The handler is exercised directly with a synthetic activity in a TurnContext, as tests/channel-events.test.ts
 * does: the JWT validator needs a Microsoft-signed token. The adapter is a local NoopAdapter that records what the
 * handler sends. Every temporary directory is removed after its test.
 *
 * This file uses nothing the base lacks: the built-in welcome text is written out below and the config is built by
 * hand, so the same file also loads against code without the feature and fails there (the red control).
 */

import { afterEach, describe, expect, test } from 'bun:test'
import { existsSync, lstatSync, mkdirSync, mkdtempSync, readFileSync, readlinkSync, rmSync, statSync, symlinkSync, writeFileSync } from 'fs'
import { tmpdir } from 'os'
import { join } from 'path'
import { BotAdapter, TurnContext, type Activity } from './helpers/sdk'

import { makeTurnHandler, type ChannelEventSink } from '../src/teams/adapter'
import { createAllowlist } from '../src/pairing/allowlist'
import { createConversationRefStore } from '../src/teams/conversationRefs'

/** The built-in welcome text of src/config.ts, written out exactly. */
const DEFAULT_TEXT =
  'I am a coding assistant bot. Send me a personal message to start pairing, then ask the operator to approve access with /teams:access.'

/** One event as the handler hands it to the session. */
type SinkEvent = Parameters<ChannelEventSink>[0]

/** The start of the one line a failed welcome writes; the cause follows it. */
const FAILED = 'teams channel: welcome failed: '

const TENANT_ID = '00000000-0000-4000-8000-000000000002'
const FOREIGN_TENANT = 'ffffffff-0000-4000-8000-000000000009'
const LETTERED_TENANT = 'abcdef00-0000-4000-8000-00000000000a'
/** A sender on the allowlist. */
const USER = '00000000-0000-4000-8000-000000000001'
/** A sender that is not. */
const UNKNOWN = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'
/** The bot's own id, as the recipient of everything Teams sends it. */
const BOT = 'bot-1'
const TEAM = '19:t@thread.tacv2'
const PERSONAL = 'a:p1'
const CHANNEL = '19:c@thread.tacv2'
const GROUP = '19:g@thread.v2'
const SERVICE_URL = 'https://smba.trafficmanager.net/uk/'

// Every temp dir of the current test, removed after it.
const tmpDirs: string[] = []
function tempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'cct-welcome-'))
  tmpDirs.push(dir)
  return dir
}

afterEach(() => {
  for (const d of tmpDirs.splice(0)) rmSync(d, { recursive: true, force: true })
})

/**
 * Records what the handler sends and answers each activity with one synthetic resource response. The other adapter
 * methods do nothing; continueConversation only records that it was asked for.
 */
class NoopAdapter extends BotAdapter {
  /** Every outbound activity handed to the adapter, whether the send then goes through or not. */
  readonly sent: Activity[] = []
  readonly continued: unknown[][] = []

  /** Runs once a send is recorded and before it is answered: reject to fail the send, or wait to hold it. */
  constructor(private readonly onSend: () => Promise<void> = async () => {}) {
    super()
  }

  async sendActivities(_context: unknown, activities: Activity[]): Promise<unknown> {
    const first = this.sent.length + 1
    this.sent.push(...activities)
    await this.onSend()
    return activities.map((_, i) => ({ id: `sent-${first + i}` }))
  }

  async updateActivity(): Promise<void> {}
  async deleteActivity(): Promise<void> {}
  async continueConversation(...args: unknown[]): Promise<void> {
    this.continued.push(args)
  }
}

/** A fresh activity for one turn (the TurnContext helper gives it the Activity prototype): by default a personal installation add. */
function act(o: Record<string, unknown> = {}): Activity {
  return {
    type: 'installationUpdate',
    action: 'add',
    id: 'install-1',
    timestamp: new Date('2026-11-29T10:00:00Z'),
    channelId: 'msteams',
    serviceUrl: SERVICE_URL,
    // An installer is on record, but with no AAD id: the ordinary sender gate could never pass this activity.
    from: { id: '29:installer' },
    recipient: { id: BOT, name: 'Bot' },
    conversation: { id: PERSONAL, tenantId: TENANT_ID, conversationType: 'personal' },
    channelData: { tenant: { id: TENANT_ID } },
    ...o,
  } as unknown as Activity
}

/** A conversation update that adds the bot itself to the default conversation. */
const botAdded = (o: Record<string, unknown> = {}): Activity =>
  act({ type: 'conversationUpdate', action: undefined, membersAdded: [{ id: BOT }], ...o })

/** A personal message in the default conversation, from an allowlisted sender. */
const message = (o: Record<string, unknown> = {}): Activity =>
  act({
    type: 'message',
    action: undefined,
    id: 'msg-1',
    text: 'hello from teams',
    from: { id: '29:user', name: 'Test User', aadObjectId: USER },
    channelData: undefined,
    ...o,
  })

/** A conversation update that adds the bot to a channel Teams has just created: a welcome and a channel event in one activity. */
const channelCreated = (): Activity =>
  act({
    type: 'conversationUpdate',
    action: undefined,
    conversation: { id: CHANNEL, tenantId: TENANT_ID, conversationType: 'channel' },
    membersAdded: [{ id: BOT }],
    channelData: {
      eventType: 'channelCreated',
      channel: { id: CHANNEL, name: 'Project X' },
      team: { id: TEAM, name: 'Example Team' },
      tenant: { id: TENANT_ID },
    },
  })

/** Runs one turn with process.stderr.write tapped: what the handler writes is still written, and is returned. */
async function tapStderr(turn: () => Promise<void>): Promise<string> {
  const original = process.stderr.write.bind(process.stderr)
  let out = ''
  process.stderr.write = ((chunk: unknown) => { out += String(chunk); return original(chunk as string) }) as typeof process.stderr.write
  try {
    await turn()
  } finally {
    process.stderr.write = original
  }
  return out
}

/** How many welcome failure lines the handler wrote. */
const failures = (err: string): number => err.split('\n').filter(line => line.startsWith(FAILED)).length

/** The welcome failure lines the handler wrote, each with its line break. */
const failureLines = (err: string): string[] =>
  err.split('\n').filter(line => line.startsWith(FAILED)).map(line => `${line}\n`)

interface SetupOptions {
  /** An existing state directory, to share the welcome state with another handler. A fresh one by default. */
  stateDir?: string
  welcome?: boolean
  welcomeTeam?: boolean
  welcomeText?: string
  tenantId?: string
  channelEvents?: boolean
  channelEventTeams?: ReadonlySet<string>
  /** Handed to the adapter: reject to fail the welcome send, or wait to hold it. */
  onSend?: () => Promise<void>
}

function setup(opts: SetupOptions = {}) {
  const dir = opts.stateDir ?? tempDir()
  const allowlist = createAllowlist(join(dir, 'allowlist.json'))
  const refs = createConversationRefStore()
  const adapter = new NoopAdapter(opts.onSend)
  /** Sink events: what the handler handed to the session. */
  const events: SinkEvent[] = []
  /** Pairing messages asked for: 'dm' or 'targeted', and the text. */
  const pairing: Array<[string, string]> = []
  /** Every call on a helper a welcome must leave alone, by name. */
  const calls: string[] = []
  const call =
    (name: string) =>
    (): void => {
      calls.push(name)
    }
  const config = {
    stateDir: dir,
    allowlistFile: join(dir, 'allowlist.json'),
    receivedFilesDir: join(dir, 'files', 'received-files'),
    appId: 'a',
    appPassword: 'p',
    appType: 'SingleTenant',
    tenantId: opts.tenantId ?? TENANT_ID,
    bindHost: '127.0.0.1',
    port: 0,
    // Left out unless given: a config without the welcome settings is the default, off.
    ...(opts.welcome === undefined ? {} : { welcome: opts.welcome }),
    ...(opts.welcomeTeam === undefined ? {} : { welcomeTeam: opts.welcomeTeam }),
    ...(opts.welcomeText === undefined ? {} : { welcomeText: opts.welcomeText }),
    ...(opts.channelEventTeams === undefined ? {} : { channelEventTeams: opts.channelEventTeams }),
  }
  const turn = makeTurnHandler({
    config: config as any,
    adapter,
    allowlist,
    refs,
    channelRefs: { put: call('channelRefs.put'), get: () => undefined },
    onEvent: (e: SinkEvent): void => {
      events.push(e)
    },
    pending: {
      recordIncoming: () => {
        calls.push('pending.recordIncoming')
        return { action: 'suppress', reason: 'not offered' }
      },
    } as any,
    sendPairingDm: async (_ref: unknown, text: string) => {
      pairing.push(['dm', text])
    },
    sendPairingTargeted: async (_ref: unknown, text: string) => {
      pairing.push(['targeted', text])
    },
    knownUsers: { set: call('knownUsers.set') },
    typingPump: { start: call('typingPump.start'), stop() {}, stopAll() {} },
    inboundIds: {
      firstSeen: () => {
        calls.push('inboundIds.firstSeen')
        return true
      },
      forget: call('inboundIds.forget'),
    },
    deliveredMessages: { remember: call('deliveredMessages.remember'), get: () => undefined },
    seenMessages: { remember: call('seenMessages.remember') },
    decisions: { record: call('decisions.record') },
    teamGroups: { set: call('teamGroups.set'), get: () => undefined },
    heldMessages: { hold: call('heldMessages.hold'), mark: call('heldMessages.mark'), take: () => [] },
    ...(opts.channelEvents === undefined ? {} : { channelEvents: opts.channelEvents }),
  } as any)
  /** One turn through a full TurnContext; resolves to what the handler wrote to stderr. */
  const run = (a: Activity, handler = turn): Promise<string> =>
    tapStderr(() => handler(new TurnContext(adapter as any, a)))
  return { dir, stateFile: join(dir, 'welcome-state.json'), turn, run, adapter, events, calls, pairing, allowlist, refs }
}

type Fixture = ReturnType<typeof setup>

/** The one activity the adapter was asked to send; fails the test unless there is exactly one. */
function single(activities: Activity[]): Activity {
  expect(activities.length).toBe(1)
  return activities[0]!
}

/** The conversation an outbound activity is addressed to. */
const conversationId = (a: Activity): unknown => a.conversation?.id

/** The welcome state file, parsed. */
const stored = (s: Fixture) => JSON.parse(readFileSync(s.stateFile, 'utf8'))

/** No welcome state was claimed: there is no file at all. */
const noState = (s: Fixture): void => {
  expect(existsSync(s.stateFile)).toBe(false)
}

/** Nothing happened besides the welcome, if one was sent: no sink event, no stored reference, no pairing message, no call on any other helper, no proactive conversation. */
function expectNothingElse(s: Fixture): void {
  expect(s.events).toEqual([])
  expect(s.refs.size()).toBe(0)
  expect(s.pairing).toEqual([])
  expect(s.calls).toEqual([])
  expect(s.adapter.continued).toEqual([])
}

describe('welcome on installation', () => {
  test('welcome off by default', async () => {
    const s = setup()
    await s.run(act())
    expect(s.adapter.sent).toEqual([])
    noState(s)
    expectNothingElse(s)
  })

  test('personal installation add sends default welcome', async () => {
    const s = setup({ welcome: true })
    await s.run(act())
    const hello = single(s.adapter.sent)
    expect(hello.type).toBe('message')
    expect(hello.text).toBe(DEFAULT_TEXT)
    expect(hello.textFormat).toBe('plain')
    // Addressed to the conversation the installation arrived in.
    expect(conversationId(hello)).toBe(PERSONAL)
    expect(hello.serviceUrl).toBe(SERVICE_URL)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
    expect(s.allowlist.listEntries()).toEqual([])
    expectNothingElse(s)
  })

  test('repeated add is deduplicated', async () => {
    const s = setup({ welcome: true })
    await s.run(act())
    await s.run(act())
    expect(s.adapter.sent.length).toBe(1)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
    expectNothingElse(s)
  })

  test('add-upgrade after add is deduplicated', async () => {
    const s = setup({ welcome: true })
    await s.run(act())
    await s.run(act({ action: 'add-upgrade' }))
    expect(s.adapter.sent.length).toBe(1)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
  })

  test('add-upgrade can be the first welcome', async () => {
    const s = setup({ welcome: true })
    await s.run(act({ action: 'add-upgrade' }))
    expect(single(s.adapter.sent).text).toBe(DEFAULT_TEXT)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
    expectNothingElse(s)
  })

  test('bot membersAdded after install is deduplicated', async () => {
    const s = setup({ welcome: true })
    await s.run(act())
    await s.run(botAdded())
    expect(s.adapter.sent.length).toBe(1)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
  })

  test('bot membersAdded can be the first welcome', async () => {
    const s = setup({ welcome: true })
    await s.run(botAdded())
    expect(single(s.adapter.sent).text).toBe(DEFAULT_TEXT)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
    expectNothingElse(s)
  })

  test('membersAdded without bot is ignored', async () => {
    const s = setup({ welcome: true })
    await s.run(botAdded({ membersAdded: [{ id: '29:someone-else' }, { id: '28:another' }] }))
    expect(s.adapter.sent).toEqual([])
    noState(s)
    expectNothingElse(s)
  })

  test('malformed membership is ignored', async () => {
    const s = setup({ welcome: true })
    const cases: Record<string, unknown>[] = [
      // No recipient, or none with an id.
      { recipient: undefined },
      { recipient: {} },
      { recipient: { id: '' } },
      { recipient: { id: 5 } },
      // No list of added members, or something that is not a list.
      { membersAdded: undefined },
      { membersAdded: 'bot-1' },
      { membersAdded: {} },
      { membersAdded: [] },
      // Entries that are null, not objects, or do not carry the bot's exact id.
      { membersAdded: [null, 'bot-1', 5, {}, { id: 'BOT-1' }, [{ id: BOT }]] },
    ]
    for (const c of cases) {
      await s.run(act({ type: 'conversationUpdate', action: undefined, ...c }))
    }
    expect(s.adapter.sent).toEqual([])
    noState(s)
    expectNothingElse(s)
  })

  test('team scope needs both flags', async () => {
    const scopes: Array<[string, string]> = [['channel', CHANNEL], ['groupChat', GROUP]]
    for (const [conversationType, id] of scopes) {
      for (const welcomeTeam of [false, undefined]) {
        const s = setup({ welcome: true, welcomeTeam })
        await s.run(act({ conversation: { id, tenantId: TENANT_ID, conversationType } }))
        expect(s.adapter.sent).toEqual([])
        noState(s)
        expectNothingElse(s)
      }
    }
  })

  test('team scope with both flags sends', async () => {
    const scopes: Array<[string, string]> = [['channel', CHANNEL], ['groupChat', GROUP]]
    for (const [conversationType, id] of scopes) {
      // No channelEvents dep and no TEAMS_CHANNEL_EVENT_TEAMS entry: the welcome needs neither.
      const s = setup({ welcome: true, welcomeTeam: true })
      await s.run(act({ conversation: { id, tenantId: TENANT_ID, conversationType } }))
      const hello = single(s.adapter.sent)
      expect(hello.type).toBe('message')
      expect(hello.text).toBe(DEFAULT_TEXT)
      expect(hello.textFormat).toBe('plain')
      expect(conversationId(hello)).toBe(id)
      expect(stored(s)).toEqual({ version: 1, conversations: [id] })
      expectNothingElse(s)
    }
  })

  test('team flag alone is ineffective', async () => {
    const scopes: Array<[string, string]> = [['personal', PERSONAL], ['channel', CHANNEL], ['groupChat', GROUP]]
    // Off by 'false', and off because the setting is missing.
    for (const welcome of [false, undefined]) {
      for (const [conversationType, id] of scopes) {
        const s = setup({ welcome, welcomeTeam: true })
        await s.run(act({ conversation: { id, tenantId: TENANT_ID, conversationType } }))
        expect(s.adapter.sent).toEqual([])
        noState(s)
        expectNothingElse(s)
      }
    }
  })

  test('custom text is sent', async () => {
    const text = 'Welcome! Write to me here, and I will ask the operator for access.'
    const s = setup({ welcome: true, welcomeText: text })
    await s.run(act())
    const hello = single(s.adapter.sent)
    expect(hello.type).toBe('message')
    expect(hello.text).toBe(text)
    expect(hello.textFormat).toBe('plain')
    expectNothingElse(s)
  })

  test('dedupe survives new handler instance', async () => {
    const dir = tempDir()
    const first = setup({ stateDir: dir, welcome: true })
    await first.run(act())
    // Everything new over the same state directory: allowlist, references, handler, and with it the welcome state.
    const second = setup({ stateDir: dir, welcome: true })
    await second.run(act())
    expect(first.adapter.sent.length).toBe(1)
    expect(second.adapter.sent).toEqual([])
    expect(stored(second)).toEqual({ version: 1, conversations: [PERSONAL] })
    expectNothingElse(second)
  })

  test('concurrent handlers deduplicate', async () => {
    const dir = tempDir()
    let release!: () => void
    const held = new Promise<void>(resolve => {
      release = resolve
    })
    let arrived!: () => void
    const sending = new Promise<void>(resolve => {
      arrived = resolve
    })
    const first = setup({ stateDir: dir, welcome: true, onSend: () => { arrived(); return held } })
    const second = setup({ stateDir: dir, welcome: true })
    const both = Promise.all([first.run(act()), second.run(act())])
    await sending
    // The first welcome sits in its send. The second handler has been through the same turn already and sent nothing.
    expect(first.adapter.sent.length).toBe(1)
    expect(second.adapter.sent).toEqual([])
    release()
    await both
    expect(first.adapter.sent.length + second.adapter.sent.length).toBe(1)
    expect(stored(second)).toEqual({ version: 1, conversations: [PERSONAL] })
    expectNothingElse(first)
    expectNothingElse(second)
  })

  test('distinct conversations each get a welcome', async () => {
    const s = setup({ welcome: true })
    await s.run(act())
    await s.run(act({ conversation: { id: 'a:p2', tenantId: TENANT_ID, conversationType: 'personal' } }))
    expect(s.adapter.sent.length).toBe(2)
    expect(s.adapter.sent.map(conversationId)).toEqual(['a:p1', 'a:p2'])
    expect(stored(s)).toEqual({ version: 1, conversations: ['a:p1', 'a:p2'] })
  })

  test('conversation IDs are exact', async () => {
    const s = setup({ welcome: true, welcomeTeam: true })
    // The same channel: once plain, once as one of its threads, once with one letter in another case.
    const ids = [CHANNEL, `${CHANNEL};messageid=1700000000001`, '19:C@thread.tacv2']
    for (const id of ids) {
      const conversation = { id, tenantId: TENANT_ID, conversationType: 'channel' }
      await s.run(act({ conversation }))
      // A second installation in the same conversation, whatever its form, is still that conversation.
      await s.run(act({ conversation }))
    }
    expect(s.adapter.sent.map(conversationId)).toEqual(ids)
    expect(stored(s)).toEqual({ version: 1, conversations: ids })
    expectNothingElse(s)
  })

  test('remove and unrelated activities are ignored', async () => {
    const s = setup({ welcome: true, welcomeTeam: true })
    const ignored = [
      act({ action: 'remove' }),
      act({ action: 'remove-upgrade' }),
      act({ action: 'upgrade' }),
      // The two actions are compared exactly.
      act({ action: 'Add' }),
      act({ action: 'add ' }),
      act({ action: '' }),
      act({ action: undefined }),
      act({ type: 'typing', action: undefined }),
      act({ type: 'event', action: undefined, name: 'application/vnd.microsoft.someEvent' }),
      act({ type: 'conversationUpdate', action: undefined }),
      act({ type: 'conversationUpdate', action: 'add', membersAdded: [{ id: '29:someone-else' }] }),
    ]
    for (const a of ignored) {
      await s.run(a)
    }
    expect(s.adapter.sent).toEqual([])
    noState(s)
    expectNothingElse(s)
  })

  test('unknown scope and malformed conversation are ignored', async () => {
    const s = setup({ welcome: true, welcomeTeam: true })
    const conv = (conversation: unknown) => act({ conversation })
    const personal = { tenantId: TENANT_ID, conversationType: 'personal' }
    const ignored = [
      // The scope is conversation.conversationType, exactly: missing, unknown, not a string, or nearly right.
      conv({ id: PERSONAL, tenantId: TENANT_ID }),
      conv({ id: PERSONAL, tenantId: TENANT_ID, conversationType: 'thread' }),
      conv({ id: PERSONAL, tenantId: TENANT_ID, conversationType: 5 }),
      conv({ id: PERSONAL, tenantId: TENANT_ID, conversationType: 'Personal' }),
      conv({ id: PERSONAL, tenantId: TENANT_ID, conversationType: 'channel ' }),
      // isGroup and the look of the id do not stand in for a missing type.
      conv({ id: CHANNEL, tenantId: TENANT_ID, isGroup: true }),
      // No conversation object, or one without a usable id.
      conv(undefined),
      conv(null),
      conv(PERSONAL),
      conv(personal),
      conv({ id: '', ...personal }),
      conv({ id: '   ', ...personal }),
      // A number or an object as the id throws in the handler's own inbound log line, before this block (as for meeting
      // events); null and an array get as far as the welcome.
      conv({ id: null, ...personal }),
      conv({ id: [PERSONAL], ...personal }),
      // Another channel.
      act({ channelId: 'webchat' }),
      act({ channelId: undefined }),
    ]
    for (const a of ignored) {
      await s.run(a)
    }
    expect(s.adapter.sent).toEqual([])
    noState(s)
    expectNothingElse(s)
  })

  test('foreign tenant welcome is blocked', async () => {
    const s = setup({ welcome: true, welcomeTeam: true })
    const conv = (tenantId: unknown) => ({ id: PERSONAL, tenantId, conversationType: 'personal' })
    const data = (id: unknown) => ({ tenant: { id } })
    const blocked: Array<[unknown, unknown]> = [
      // Either place alone disagrees with the pinned tenant.
      [FOREIGN_TENANT, TENANT_ID],
      [TENANT_ID, FOREIGN_TENANT],
      [TENANT_ID, FOREIGN_TENANT.toLowerCase()],
      [FOREIGN_TENANT, undefined],
      // An empty or malformed value in one place counts as absent, so the other one decides.
      ['', FOREIGN_TENANT],
      [FOREIGN_TENANT, ''],
      [5, FOREIGN_TENANT],
      // The comparison ignores case, so a foreign tenant in upper case is foreign all the same.
      [FOREIGN_TENANT.toUpperCase(), TENANT_ID],
    ]
    for (const [conversationTenant, dataTenant] of blocked) {
      await s.run(act({ conversation: conv(conversationTenant), channelData: data(dataTenant) }))
    }
    expect(s.adapter.sent).toEqual([])
    noState(s)
    expectNothingElse(s)
  })

  test('matching and absent tenants are accepted', async () => {
    const s = setup({ welcome: true, tenantId: LETTERED_TENANT })
    const conv = (id: string, tenantId?: string) => ({ id, conversationType: 'personal', ...(tenantId === undefined ? {} : { tenantId }) })
    const welcomed = async (id: string, conversation: unknown, channelData: unknown): Promise<void> => {
      await s.run(act({ conversation, channelData }))
      expect(conversationId(single(s.adapter.sent.slice(-1)))).toBe(id)
    }
    // The pinned tenant in upper case, in both places.
    await welcomed('a:t1', conv('a:t1', LETTERED_TENANT.toUpperCase()), { tenant: { id: LETTERED_TENANT.toUpperCase() } })
    // Only channelData names the tenant.
    await welcomed('a:t2', conv('a:t2'), { tenant: { id: LETTERED_TENANT } })
    await welcomed('a:t3', conv('a:t3', ''), { tenant: { id: LETTERED_TENANT } })
    // Neither place does.
    await welcomed('a:t4', conv('a:t4'), { tenant: { id: '' } })
    await welcomed('a:t5', conv('a:t5'), undefined)
    expect(stored(s)).toEqual({ version: 1, conversations: ['a:t1', 'a:t2', 'a:t3', 'a:t4', 'a:t5'] })
    expectNothingElse(s)
    // Nothing pinned: there is nothing to compare the tenant with.
    const unpinned = setup({ welcome: true, tenantId: '' })
    await unpinned.run(act({ conversation: conv('a:u1', FOREIGN_TENANT), channelData: { tenant: { id: FOREIGN_TENANT } } }))
    expect(single(unpinned.adapter.sent).text).toBe(DEFAULT_TEXT)
    expect(stored(unpinned)).toEqual({ version: 1, conversations: ['a:u1'] })
  })

  test('activity-only welcome does not claim', async () => {
    const s = setup({ welcome: true })
    // Only the activity, as a queued message turn gets it: no context to send from, so nothing is claimed.
    await s.turn({ activity: act() })
    expect(s.adapter.sent).toEqual([])
    noState(s)
    await s.run(act())
    expect(single(s.adapter.sent).text).toBe(DEFAULT_TEXT)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
    expectNothingElse(s)
  })

  test('send failure consumes claim', async () => {
    const dir = tempDir()
    const failing = setup({ stateDir: dir, welcome: true, onSend: () => Promise.reject(new Error('the connector refused')) })
    expect(failureLines(await failing.run(act()))).toEqual(['teams channel: welcome failed: send error\n'])
    // A repeated installation, on the same handler and then on a new one over the same directory: no second attempt.
    expect(failures(await failing.run(act()))).toBe(0)
    const later = setup({ stateDir: dir, welcome: true })
    expect(failures(await later.run(act()))).toBe(0)
    expect(failing.adapter.sent.length).toBe(1)
    expect(later.adapter.sent).toEqual([])
    expect(stored(later)).toEqual({ version: 1, conversations: [PERSONAL] })
    expectNothingElse(later)
  })

  test('state failure prevents send', async () => {
    // A file that is not this state.
    const corrupt = setup({ welcome: true })
    writeFileSync(corrupt.stateFile, '{"version":1,"conversations":[')
    expect(failureLines(await corrupt.run(act()))).toEqual([
      'teams channel: welcome failed: welcome state file is not valid JSON\n',
    ])
    expect(corrupt.adapter.sent).toEqual([])
    expect(readFileSync(corrupt.stateFile, 'utf8')).toBe('{"version":1,"conversations":[')
    // A directory where the file should be.
    const dir = setup({ welcome: true })
    mkdirSync(dir.stateFile)
    expect(failureLines(await dir.run(act()))).toEqual([
      'teams channel: welcome failed: welcome state file cannot be read (EISDIR)\n',
    ])
    expect(dir.adapter.sent).toEqual([])
    expect(statSync(dir.stateFile).isDirectory()).toBe(true)
    expectNothingElse(corrupt)
    expectNothingElse(dir)
  })

  test('each broken state names its cause', async () => {
    const cases: Array<[string, string]> = [
      ['{"version":2,"conversations":[]}', 'welcome state file does not hold version 1 and a list of conversation ids'],
      ['{"version":1,"conversations":[""]}', 'welcome state file holds an entry that is not a conversation id'],
    ]
    for (const [body, cause] of cases) {
      const s = setup({ welcome: true })
      writeFileSync(s.stateFile, body)
      const err = await s.run(act())
      expect(failureLines(err)).toEqual([`${FAILED}${cause}\n`])
      expect(failureLines(err).some(line => line.includes(s.dir))).toBe(false)
      expect(s.adapter.sent).toEqual([])
      expect(readFileSync(s.stateFile, 'utf8')).toBe(body)
      expectNothingElse(s)
    }
    // A link whose target is missing.
    const link = setup({ welcome: true })
    const target = join(link.dir, 'moved-away.json')
    symlinkSync(target, link.stateFile)
    const err = await link.run(act())
    expect(failureLines(err)).toEqual([`${FAILED}welcome state file is a link to a missing file\n`])
    expect(failureLines(err).some(line => line.includes(link.dir))).toBe(false)
    expect(link.adapter.sent).toEqual([])
    expect(lstatSync(link.stateFile).isSymbolicLink()).toBe(true)
    expect(readlinkSync(link.stateFile)).toBe(target)
    expect(existsSync(target)).toBe(false)
    expectNothingElse(link)
  })

  test('a transient send error is retried once', async () => {
    const dir = tempDir()
    let calls = 0
    const s = setup({
      stateDir: dir,
      welcome: true,
      onSend: () => (++calls === 1 ? Promise.reject(Object.assign(new Error('busy'), { status: 503 })) : Promise.resolve()),
    })
    const err = await s.run(act())
    // Both attempts reached the adapter; the second went through.
    expect(s.adapter.sent.length).toBe(2)
    expect(s.adapter.sent.every(a => a.text === DEFAULT_TEXT)).toBe(true)
    expect(err).toContain('teams channel: welcome got HTTP 503, attempt 2/3')
    expect(failures(err)).toBe(0)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
    // A repeated installation afterwards sends nothing more.
    expect(failures(await s.run(act()))).toBe(0)
    expect(s.adapter.sent.length).toBe(2)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
    expectNothingElse(s)
  })

  test('a non-retryable send error is not retried', async () => {
    const s = setup({ welcome: true, onSend: () => Promise.reject(Object.assign(new Error('forbidden'), { status: 403 })) })
    const err = await s.run(act())
    expect(s.adapter.sent.length).toBe(1)
    expect(failureLines(err)).toEqual(['teams channel: welcome failed: send error (HTTP 403)\n'])
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
    expectNothingElse(s)
  })

  test('normal message after install still flows', async () => {
    const s = setup({ welcome: true })
    s.allowlist.addEntry(USER)
    await s.run(act())
    expect(s.refs.size()).toBe(0)
    await s.run(message())
    // One welcome in all. The message was delivered once, and it is the message that stored the reference.
    expect(s.adapter.sent.length).toBe(1)
    expect(s.events.map(e => [e.text, e.aadObjectId, e.conversationId])).toEqual([['hello from teams', USER, PERSONAL]])
    expect(s.refs.size()).toBe(1)
    expect(s.refs.get(PERSONAL)?.aadObjectId).toBe(USER)
    expect(stored(s)).toEqual({ version: 1, conversations: [PERSONAL] })
    expect(s.pairing).toEqual([])
    expect(s.calls).not.toContain('pending.recordIncoming')
  })

  test('unknown message after install stays gated', async () => {
    const s = setup({ welcome: true })
    await s.run(act())
    expect(s.calls).toEqual([])
    await s.run(message({ from: { id: '29:unknown', name: 'Stranger', aadObjectId: UNKNOWN } }))
    // Still the one welcome. The message produced no event and no reference.
    expect(s.adapter.sent.length).toBe(1)
    expect(s.events).toEqual([])
    expect(s.refs.size()).toBe(0)
    // The pairing path was asked once, as for any unknown sender, and said to suppress.
    expect(s.calls.filter(c => c === 'pending.recordIncoming')).toEqual(['pending.recordIncoming'])
    expect(s.pairing).toEqual([])
  })

  test('channel event still flows with welcome', async () => {
    const settings = { welcomeTeam: true, channelEvents: true, channelEventTeams: new Set([TEAM]) }
    const on = setup({ ...settings, welcome: true })
    await on.run(channelCreated())
    const hello = single(on.adapter.sent)
    expect(hello.type).toBe('message')
    expect(hello.text).toBe(DEFAULT_TEXT)
    expect(conversationId(hello)).toBe(CHANNEL)
    // The channel event is delivered as without the welcome, and stores no reference.
    expect(on.events).toEqual([
      {
        text: '[Channel created] Project X (team Example Team)',
        conversationId: CHANNEL,
        aadObjectId: '',
        tenantId: TENANT_ID,
        fromName: '',
        ts: '2026-11-29T10:00:00.000Z',
        channelEvent: { kind: 'created', channelId: CHANNEL, channelName: 'Project X', teamId: TEAM },
      },
    ])
    expect(on.refs.size()).toBe(0)
    expect(on.pairing).toEqual([])
    expect(on.calls).toEqual([])
    // The same activity with the welcome off: the same event, and no send at all.
    const off = setup({ ...settings, welcome: false })
    await off.run(channelCreated())
    expect(off.adapter.sent).toEqual([])
    noState(off)
    expect(off.events).toEqual(on.events)
    expect(off.refs.size()).toBe(0)
    expect(off.calls).toEqual([])
  })

  test('the channel event does not wait for the welcome send', async () => {
    let release!: () => void
    const held = new Promise<void>(resolve => {
      release = resolve
    })
    const settings = { welcomeTeam: true, channelEvents: true, channelEventTeams: new Set([TEAM]) }
    const on = setup({ ...settings, welcome: true, onSend: () => held })
    const expected: SinkEvent[] = [
      {
        text: '[Channel created] Project X (team Example Team)',
        conversationId: CHANNEL,
        aadObjectId: '',
        tenantId: TENANT_ID,
        fromName: '',
        ts: '2026-11-29T10:00:00.000Z',
        channelEvent: { kind: 'created', channelId: CHANNEL, channelName: 'Project X', teamId: TEAM },
      },
    ]
    let finished = false
    const done = on.run(channelCreated())
    done.then(() => {
      finished = true
    })
    for (let i = 0; i < 200 && on.adapter.sent.length !== 1; i++) await Bun.sleep(5)
    expect(on.adapter.sent.length).toBe(1)
    // The send can reach the adapter inside on.run() itself, before any microtask ran: let the event loop turn, so a
    // handler that does not wait for the held send has ended by the check below.
    await Bun.sleep(20)
    // The send is held, and the channel event is already delivered; the turn itself has not ended.
    expect(on.events).toEqual(expected)
    expect(finished).toBe(false)
    release()
    await done
    expect(finished).toBe(true)
    expect(on.events).toEqual(expected)
    expect(on.adapter.sent.length).toBe(1)
  })
})
