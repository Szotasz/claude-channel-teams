/**
 * The poll store and card (src/teams/poll.ts). Hermetic: every file lives in a fresh temporary directory, removed
 * after its test.
 */

import { afterEach, describe, expect, test } from 'bun:test'
import { symlinkSync } from 'fs'
import { mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'fs'
import fs from 'node:fs'
import { tmpdir } from 'os'
import { basename, dirname, join } from 'path'

import {
  createPollStore,
  MAX_NAME,
  MAX_OPTION,
  MAX_POLLS,
  MAX_QUESTION,
  pollCard,
  PollStateError,
  pollResultText,
  POLL_VERB,
  tally,
  type Poll,
} from '../src/teams/poll'

const tmpDirs: string[] = []
function stateFile(): string {
  const dir = mkdtempSync(join(tmpdir(), 'cct-poll-'))
  tmpDirs.push(dir)
  return join(dir, 'polls.json')
}
const stored = (file: string): any => JSON.parse(readFileSync(file, 'utf8'))

afterEach(() => {
  for (const d of tmpDirs.splice(0)) rmSync(d, { recursive: true, force: true })
})

const NOW = new Date('2026-01-01T00:00:00.000Z')
const input = (extra: Record<string, unknown> = {}) => ({ conversationId: 'c1', question: 'Lunch?', options: ['Pizza', 'Sushi'], ...extra })
const A = '11111111-1111-1111-1111-111111111111'
const B = '22222222-2222-2222-2222-222222222222'

describe('create', () => {
  test('returns a 16-hex id and persists', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input({ question: '  Lunch?  ', options: [' Pizza ', 'Sushi'] }), NOW)
    expect(poll.id).toMatch(/^[0-9a-f]{16}$/)
    expect(poll.question).toBe('Lunch?')
    expect(poll.options).toEqual(['Pizza', 'Sushi'])
    expect(poll.closed).toBe(false)
    expect(poll.createdAt).toBe(NOW.toISOString())
    expect(poll.votes).toEqual({})
    const onDisk = stored(file)
    expect(Object.keys(onDisk).sort()).toEqual(['polls', 'version'])
    expect(onDisk.version).toBe(1)
    expect(onDisk.polls).toEqual([poll])
    expect(createPollStore(file).get(poll.id)).toEqual(poll)
  })

  test('validation errors, nothing written', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const future = '2026-06-01T00:00:00Z'
    const bad: Array<Record<string, unknown>> = [
      { conversationId: '' },
      { conversationId: 5 },
      { question: '' },
      { question: '   ' },
      { question: 'x'.repeat(MAX_QUESTION + 1) },
      { options: ['only one'] },
      { options: Array.from({ length: 11 }, (_, i) => `o${i}`) },
      { options: 'Pizza' },
      { options: ['Pizza', ''] },
      { options: ['Pizza', '   '] },
      { options: ['Pizza', 5] },
      { options: ['Pizza', 'x'.repeat(MAX_OPTION + 1)] },
      { options: ['Pizza', 'pizza'] },
      { options: ['Pizza', ' PIZZA '] },
      { closesAt: 'tomorrow' },
      { closesAt: '2025-12-31T00:00:00Z' },
      { closesAt: NOW.toISOString() },
    ]
    for (const b of bad) {
      let err: unknown
      try {
        store.create(input(b), NOW)
      } catch (e) {
        err = e
      }
      expect(err).toBeInstanceOf(Error)
      expect((err as Error).message).not.toContain('Pizza')
      expect((err as Error).message).not.toContain('tomorrow')
    }
    expect(readdirSync(dirname(file))).toEqual([])
    // Boundaries are accepted.
    expect(() => store.create(input({ question: 'x'.repeat(MAX_QUESTION), options: ['a', 'x'.repeat(MAX_OPTION)], closesAt: future }), NOW)).not.toThrow()
    expect(() => store.create(input({ options: Array.from({ length: 10 }, (_, i) => `o${i}`) }), NOW)).not.toThrow()
  })

  test('bound: drops the oldest closed poll', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const polls: Poll[] = []
    for (let i = 0; i < MAX_POLLS; i++) {
      polls.push(store.create(input(), new Date(NOW.getTime() + i * 1000)))
    }
    expect(() => store.create(input(), NOW)).toThrow('too many open polls')
    expect(stored(file).polls.length).toBe(MAX_POLLS)
    store.close(polls[7]!.id)
    store.close(polls[3]!.id)
    const fresh = store.create(input(), new Date(NOW.getTime() + 999999))
    const ids = stored(file).polls.map((p: Poll) => p.id)
    expect(ids.length).toBe(MAX_POLLS)
    expect(ids).not.toContain(polls[3]!.id)
    expect(ids).toContain(polls[7]!.id)
    expect(ids).toContain(fresh.id)
  })

  test('200 open polls: create throws and the file is unchanged', () => {
    const file = stateFile()
    const store = createPollStore(file)
    for (let i = 0; i < MAX_POLLS; i++) store.create(input(), NOW)
    const bytes = readFileSync(file)
    expect(() => store.create(input(), NOW)).toThrow('too many open polls')
    expect(readFileSync(file)).toEqual(bytes)
  })
})

describe('setMessageId / get', () => {
  test('sets the message id', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input(), NOW)
    expect(store.setMessageId(poll.id, 'm1').messageId).toBe('m1')
    expect(store.get(poll.id)?.messageId).toBe('m1')
    expect(store.get('0000000000000000')).toBeUndefined()
    expect(() => store.setMessageId('0000000000000000', 'm')).toThrow()
  })
})

describe('vote', () => {
  test('records, replaces, and an equal vote is not recorded', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input(), NOW)
    const first = store.vote(poll.id, A, 0, 'Ann')
    expect(first?.recorded).toBe(true)
    expect(first?.poll.votes[A]).toEqual({ option: 0, name: 'Ann' })
    expect(store.vote(poll.id, A, 1, 'Ann')?.recorded).toBe(true)
    expect(stored(file).polls[0].votes).toEqual({ [A]: { option: 1, name: 'Ann' } })
    const bytes = readFileSync(file)
    const again = store.vote(poll.id, A, 1, 'Ann')
    expect(again?.recorded).toBe(false)
    expect(readFileSync(file)).toEqual(bytes)
  })

  test('unknown poll returns undefined and writes nothing', () => {
    const file = stateFile()
    expect(createPollStore(file).vote('0000000000000000', A, 0, 'Ann')).toBeUndefined()
    expect(readdirSync(dirname(file))).toEqual([])
  })

  test('closed poll: recorded false, nothing changes', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input(), NOW)
    store.close(poll.id)
    const bytes = readFileSync(file)
    const r = store.vote(poll.id, A, 0, 'Ann')
    expect(r?.recorded).toBe(false)
    expect(r?.poll.closed).toBe(true)
    expect(readFileSync(file)).toEqual(bytes)
  })

  test('option out of range throws', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input(), NOW)
    const bytes = readFileSync(file)
    for (const o of [-1, 2, 0.5, NaN, 1e9]) expect(() => store.vote(poll.id, A, o, 'Ann')).toThrow('invalid option')
    expect(readFileSync(file)).toEqual(bytes)
  })

  test('aadObjectId is lower-cased', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input(), NOW)
    store.vote(poll.id, 'ABCDEF00-0000-0000-0000-000000000000', 0, 'Ann')
    const r = store.vote(poll.id, 'abcdef00-0000-0000-0000-000000000000', 1, 'Ann')
    expect(r?.recorded).toBe(true)
    expect(Object.keys(r!.poll.votes)).toEqual(['abcdef00-0000-0000-0000-000000000000'])
    expect(store.vote(poll.id, 'AbCdEf00-0000-0000-0000-000000000000', 1, 'Ann')?.recorded).toBe(false)
  })

  test('a vote at or after closesAt is not recorded when now is given', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input({ closesAt: '2026-01-01T10:05:00.000Z' }), new Date('2026-01-01T10:00:00.000Z'))
    // One millisecond before the closing time it still counts.
    expect(store.vote(poll.id, A, 0, 'Ann', new Date('2026-01-01T10:04:59.999Z'))?.recorded).toBe(true)
    // Exactly at it, another voter is not recorded: the poll is closed for a late click.
    const late = store.vote(poll.id, B, 1, 'Bob', new Date('2026-01-01T10:05:00.000Z'))
    expect(late?.recorded).toBe(false)
    expect(Object.keys(store.get(poll.id)!.votes)).not.toContain(B)
    // Old callers pass no now: the vote is recorded as before.
    const C = '33333333-3333-3333-3333-333333333333'
    expect(store.vote(poll.id, C, 0, 'Cat')?.recorded).toBe(true)
  })

  test('a name-only change is recorded', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input(), NOW)
    expect(store.vote(poll.id, A, 0, 'Ann')?.recorded).toBe(true)
    const second = store.vote(poll.id, A, 0, 'Ann B')
    expect(second?.recorded).toBe(true)
    expect(second?.poll.votes[A]).toEqual({ option: 0, name: 'Ann B' })
  })

  test('a voter id __proto__ is stored as plain data', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input(), NOW)
    expect(store.vote(poll.id, '__proto__', 0, 'Ann')?.recorded).toBe(true)
    expect(Object.keys(createPollStore(file).get(poll.id)!.votes)).toContain('__proto__')
    expect(({} as any).option).toBeUndefined()
  })

  test('name is trimmed and cut to MAX_NAME; empty allowed', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input(), NOW)
    store.vote(poll.id, A, 0, '  ' + 'n'.repeat(MAX_NAME + 50))
    expect(store.get(poll.id)!.votes[A]!.name).toBe('n'.repeat(MAX_NAME))
    store.vote(poll.id, B, 0, '   ')
    expect(store.get(poll.id)!.votes[B]!.name).toBe('')
  })
})

describe('close / due', () => {
  test('close is idempotent', () => {
    const file = stateFile()
    const store = createPollStore(file)
    const poll = store.create(input(), NOW)
    expect(store.close(poll.id)?.closed).toBe(true)
    const bytes = readFileSync(file)
    expect(store.close(poll.id)?.closed).toBe(true)
    expect(readFileSync(file)).toEqual(bytes)
    expect(store.close('0000000000000000')).toBeUndefined()
  })

  test('due returns only open polls past closesAt', () => {
    const store = createPollStore(stateFile())
    const soon = store.create(input({ closesAt: '2026-01-01T01:00:00Z' }), NOW)
    const later = store.create(input({ closesAt: '2026-01-02T00:00:00Z' }), NOW)
    const never = store.create(input(), NOW)
    const done = store.create(input({ closesAt: '2026-01-01T00:30:00Z' }), NOW)
    store.close(done.id)
    expect(store.due(new Date('2026-01-01T00:59:59Z'))).toEqual([])
    expect(store.due(new Date('2026-01-01T01:00:00Z')).map(p => p.id)).toEqual([soon.id])
    expect(
      store
        .due(new Date('2027-01-01T00:00:00Z'))
        .map(p => p.id)
        .sort(),
    ).toEqual([soon.id, later.id].sort())
    expect(never.closesAt).toBeUndefined()
  })
})

describe('state file', () => {
  test('corrupt files throw PollStateError and are left unchanged', () => {
    const good = {
      id: '0123456789abcdef',
      conversationId: 'c',
      question: 'q',
      options: ['a', 'b'],
      createdAt: NOW.toISOString(),
      closed: false,
      votes: {},
    }
    const texts = [
      '{not json',
      '',
      'null',
      '{"version":2,"polls":[]}',
      '{"version":1}',
      JSON.stringify({ version: 1, polls: [{ ...good, closed: 'no' }] }),
      JSON.stringify({ version: 1, polls: [{ ...good, id: 'XYZ' }] }),
      JSON.stringify({ version: 1, polls: [{ ...good, options: 'a' }] }),
      JSON.stringify({ version: 1, polls: [{ ...good, votes: { x: { option: 9, name: '' } } }] }),
      JSON.stringify({ version: 1, polls: [{ ...good, votes: { x: { option: 0 } } }] }),
      JSON.stringify({ version: 1, polls: [{ ...good, createdAt: 5 }] }),
      JSON.stringify({ version: 1, polls: [good, good] }),
    ]
    for (const text of texts) {
      const file = stateFile()
      writeFileSync(file, text)
      const store = createPollStore(file)
      const calls: Array<() => unknown> = [
        () => store.create(input(), NOW),
        () => store.get(good.id),
        () => store.vote(good.id, A, 0, 'x'),
        () => store.close(good.id),
        () => store.due(NOW),
      ]
      for (const call of calls) {
        let err: unknown
        try {
          call()
        } catch (e) {
          err = e
        }
        expect(err).toBeInstanceOf(PollStateError)
        expect((err as Error).message).not.toContain(tmpdir())
      }
      expect(readFileSync(file, 'utf8')).toBe(text)
      expect(readdirSync(dirname(file))).toEqual([basename(file)])
    }
  })

  test('missing file is an empty store; no temp file left; mode 0600', () => {
    const file = stateFile()
    const store = createPollStore(file)
    expect(store.get('0123456789abcdef')).toBeUndefined()
    expect(store.due(NOW)).toEqual([])
    const umask = process.umask(0o000)
    try {
      store.create(input(), NOW)
    } finally {
      process.umask(umask)
    }
    expect(readdirSync(dirname(file))).toEqual([basename(file)])
    if (process.platform !== 'win32') expect(statSync(file).mode & 0o777).toBe(0o600)
  })

  test('mode 0600 also under a umask that removes the owner write bit', () => {
    const file = stateFile()
    const umask = process.umask(0o277)
    try {
      createPollStore(file).create(input(), NOW)
    } finally {
      process.umask(umask)
    }
    if (process.platform !== 'win32') expect(statSync(file).mode & 0o777).toBe(0o600)
  })

  test('a fresh store sees what another wrote', () => {
    const file = stateFile()
    const poll = createPollStore(file).create(input(), NOW)
    createPollStore(file).vote(poll.id, A, 1, 'Ann')
    expect(createPollStore(file).get(poll.id)!.votes[A]!.option).toBe(1)
  })

  test('a link to a missing file throws PollStateError', () => {
    if (process.platform === 'win32') return
    const dir = mkdtempSync(join(tmpdir(), 'cct-poll-'))
    tmpDirs.push(dir)
    const file = join(dir, 'polls.json')
    symlinkSync(join(dirname(file), 'nowhere.json'), file)
    let err: unknown
    try {
      createPollStore(file).get('0123456789abcdef')
    } catch (e) {
      err = e
    }
    expect(err).toBeInstanceOf(PollStateError)
    expect((err as PollStateError).message).toContain('link to a missing file')
  })

  test('a failed rename throws PollStateError and keeps the old file', () => {
    const file = stateFile()
    const store = createPollStore(file)
    store.create(input(), NOW)
    const bytes = readFileSync(file)
    const realRename = fs.renameSync
    let err: unknown
    try {
      fs.renameSync = (() => {
        throw Object.assign(new Error('EIO'), { code: 'EIO' })
      }) as any
      store.create(input(), NOW)
    } catch (e) {
      err = e
    } finally {
      fs.renameSync = realRename
    }
    expect(err).toBeInstanceOf(PollStateError)
    expect((err as PollStateError).message).toContain('EIO')
    expect(readFileSync(file)).toEqual(bytes)
    expect(readdirSync(dirname(file))).toEqual([basename(file)])
  })
})

describe('card', () => {
  const base = (extra: Partial<Poll> = {}): Poll => ({
    id: '0123456789abcdef',
    conversationId: 'c',
    question: 'Lunch?',
    options: ['Pizza', 'Sushi'],
    createdAt: NOW.toISOString(),
    closed: false,
    votes: {},
    ...extra,
  })

  test('open card has one Action.Execute per option', () => {
    const card = pollCard(base({ closesAt: '2026-02-01T00:00:00Z' })) as any
    expect(card.type).toBe('AdaptiveCard')
    expect(card.$schema).toBe('http://adaptivecards.io/schemas/adaptive-card.json')
    expect(card.version).toBe('1.5')
    expect(card.body[0]).toEqual({ type: 'TextBlock', text: 'Lunch?', weight: 'bolder', wrap: true })
    expect(card.body.map((b: any) => b.text)).toEqual(['Lunch?', 'Pizza: 0', 'Sushi: 0', 'Closes at 2026-02-01T00:00:00Z'])
    expect(card.actions).toEqual([
      { type: 'Action.Execute', title: 'Pizza', verb: POLL_VERB, data: { pollId: '0123456789abcdef', option: 0 } },
      { type: 'Action.Execute', title: 'Sushi', verb: 'teams-plugin-poll', data: { pollId: '0123456789abcdef', option: 1 } },
    ])
  })

  test('closed card has no actions key and says Poll closed', () => {
    const card = pollCard(base({ closed: true, closesAt: '2026-02-01T00:00:00Z' })) as any
    expect('actions' in card).toBe(false)
    const texts = card.body.map((b: any) => b.text)
    expect(texts[texts.length - 1]).toBe('Poll closed')
    expect(texts.some((t: string) => t.startsWith('Closes at'))).toBe(false)
  })

  test('voter names appear under options with votes', () => {
    const card = pollCard(base({ votes: { [A]: { option: 1, name: 'Zed' }, [B]: { option: 1, name: '' } } })) as any
    expect(card.body.map((b: any) => b.text)).toEqual(['Lunch?', 'Pizza: 0', 'Sushi: 2', 'unnamed, Zed'])
    expect(card.body[3]).toMatchObject({ isSubtle: true, wrap: true, spacing: 'none' })
  })

  test('tally counts and sorts names by name then id', () => {
    const c = '33333333-3333-3333-3333-333333333333'
    const poll = base({
      votes: {
        [c]: { option: 0, name: 'Bob' },
        [B]: { option: 0, name: 'Bob' },
        [A]: { option: 0, name: 'Amy' },
      },
    })
    expect(tally(poll)).toEqual([
      { option: 'Pizza', count: 3, names: ['Amy', 'Bob', 'Bob'] },
      { option: 'Sushi', count: 0, names: [] },
    ])
  })

  test('pollResultText format', () => {
    const poll = base({ votes: { [A]: { option: 0, name: 'Amy' }, [B]: { option: 0, name: 'Bob' } } })
    expect(pollResultText(poll)).toBe('Poll 0123456789abcdef "Lunch?"\n- Pizza: 2 (Amy, Bob)\n- Sushi: 0\nopen')
    expect(pollResultText({ ...poll, closed: true }).endsWith('\nclosed')).toBe(true)
  })

  test('the result text names an unnamed voter', () => {
    const poll = base({ votes: { [A]: { option: 0, name: '' } } })
    expect(pollResultText(poll)).toContain('(unnamed)')
  })
})
