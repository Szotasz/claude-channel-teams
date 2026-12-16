/**
 * createWelcomeStore (src/teams/welcomeStore.ts): the file that remembers which conversations already had their
 * welcome message. Hermetic: every file lives in a fresh temporary directory, removed after its test.
 */

// The fs module object itself: the one test that stands in for renameSync replaces the function on it.
import fs from 'node:fs'
import { afterEach, describe, expect, test } from 'bun:test'
import {
  chmodSync,
  lstatSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  readlinkSync,
  rmSync,
  statSync,
  symlinkSync,
  writeFileSync,
} from 'fs'
import { tmpdir } from 'os'
import { basename, dirname, join } from 'path'

import { createWelcomeStore, WelcomeStateError } from '../src/teams/welcomeStore'

// Every temp dir of the current test, removed after it.
const tmpDirs: string[] = []
/** A welcome-state.json in a fresh temporary directory. */
function stateFile(): string {
  const dir = mkdtempSync(join(tmpdir(), 'cct-welcome-store-'))
  tmpDirs.push(dir)
  return join(dir, 'welcome-state.json')
}
const stored = (file: string): unknown => JSON.parse(readFileSync(file, 'utf8'))

/** Runs fn, which must throw a WelcomeStateError; returns its message, checked to hold no temp directory path. */
function stateError(fn: () => unknown): string {
  let caught: unknown
  try {
    fn()
  } catch (err) {
    caught = err
  }
  expect(caught).toBeInstanceOf(WelcomeStateError)
  const err = caught as WelcomeStateError
  expect(err.name).toBe('WelcomeStateError')
  expect(err.message).not.toContain(tmpdir())
  return err.message
}

const NOT_JSON = 'welcome state file is not valid JSON'
const WRONG_SHAPE = 'welcome state file does not hold version 1 and a list of conversation ids'
const BAD_ENTRY = 'welcome state file holds an entry that is not a conversation id'

afterEach(() => {
  for (const d of tmpDirs.splice(0)) rmSync(d, { recursive: true, force: true })
})

describe('createWelcomeStore', () => {
  test('factory does not touch disk', () => {
    const dir = mkdtempSync(join(tmpdir(), 'cct-welcome-store-'))
    tmpDirs.push(dir)
    expect(() => createWelcomeStore(join(dir, 'welcome-state.json'))).not.toThrow()
    expect(readdirSync(dir)).toEqual([])
    // Nor is a missing directory made: the caller supplies an existing state directory.
    expect(() => createWelcomeStore(join(dir, 'no-such-dir', 'welcome-state.json'))).not.toThrow()
    expect(readdirSync(dir)).toEqual([])
  })

  test('claim writes versioned owner-only state', () => {
    const file = stateFile()
    // A umask that would take the owner's write bit and everything else away: the store sets the mode itself.
    const umask = process.umask(0o377)
    let claimed: boolean | undefined
    try {
      claimed = createWelcomeStore(file).claim('a:p1')
    } finally {
      process.umask(umask)
    }
    expect(claimed).toBe(true)
    expect(stored(file)).toEqual({ version: 1, conversations: ['a:p1'] })
    // Owner-only: read and write for the user, nothing for group or others (a POSIX mode; Windows has none).
    if (process.platform !== 'win32') expect(statSync(file).mode & 0o777).toBe(0o600)
    // Only the state file is there: no temporary file was left beside it.
    expect(readdirSync(dirname(file))).toEqual([basename(file)])
  })

  test('repeat claim does not rewrite', () => {
    const file = stateFile()
    const store = createWelcomeStore(file)
    expect(store.claim('a:p1')).toBe(true)
    const bytes = readFileSync(file)
    const mtime = statSync(file).mtimeMs
    expect(store.claim('a:p1')).toBe(false)
    expect(readFileSync(file)).toEqual(bytes)
    expect(statSync(file).mtimeMs).toBe(mtime)
  })

  test('fresh stores preserve all claims', () => {
    const file = stateFile()
    expect(createWelcomeStore(file).claim('a:p1')).toBe(true)
    expect(createWelcomeStore(file).claim('a:p2')).toBe(true)
    expect(createWelcomeStore(file).claim('a:p1')).toBe(false)
    expect(stored(file)).toEqual({ version: 1, conversations: ['a:p1', 'a:p2'] })
  })

  test('special IDs are ordinary data', () => {
    const file = stateFile()
    const store = createWelcomeStore(file)
    for (const id of ['__proto__', 'constructor', 'toString']) expect(store.claim(id)).toBe(true)
    for (const id of ['__proto__', 'constructor', 'toString']) expect(store.claim(id)).toBe(false)
    expect(stored(file)).toEqual({ version: 1, conversations: ['__proto__', 'constructor', 'toString'] })
  })

  test('invalid input does not touch state', () => {
    const file = stateFile()
    const store = createWelcomeStore(file)
    store.claim('a:p1')
    const bytes = readFileSync(file)
    // A non-breaking space is blank like any other whitespace. undefined, null, a number, an object and an array
    // are no id at all: the store takes a string, so they are cast for the runtime check.
    for (const bad of ['', '   ', '\t\n', '\u00a0', undefined, null, 5, {}, ['a:p1']]) {
      expect(() => store.claim(bad as string)).toThrow()
    }
    expect(readFileSync(file)).toEqual(bytes)
    // An invalid claim creates no file either.
    const missing = stateFile()
    expect(() => createWelcomeStore(missing).claim('' as string)).toThrow()
    expect(readdirSync(dirname(missing))).toEqual([])
  })

  test('invalid state is preserved', () => {
    const files: Array<[string, string]> = [
      ['{not json', NOT_JSON],
      ['', NOT_JSON],
      ['null', WRONG_SHAPE],
      ['{"version":2,"conversations":[]}', WRONG_SHAPE],
      ['{"version":"1","conversations":[]}', WRONG_SHAPE],
      ['[]', WRONG_SHAPE],
      ['{"conversations":[]}', WRONG_SHAPE],
      ['{"version":1,"conversations":{}}', WRONG_SHAPE],
      ['{"version":1,"conversations":["a:p1",""]}', BAD_ENTRY],
      ['{"version":1,"conversations":["a:p1",5]}', BAD_ENTRY],
      ['{"version":1,"conversations":[null]}', BAD_ENTRY],
      ['{"version":1,"conversations":["a:p1","   "]}', BAD_ENTRY],
    ]
    for (const [text, message] of files) {
      const file = stateFile()
      writeFileSync(file, text)
      expect(stateError(() => createWelcomeStore(file).claim('a:p1'))).toBe(message)
      expect(readFileSync(file, 'utf8')).toBe(text)
      expect(readdirSync(dirname(file))).toEqual([basename(file)])
    }
    // Only a missing file is an empty store. A file that is there and cannot be read throws too, and is never
    // written over, which would forget every conversation it lists. (Root reads any file, so not as root.)
    if (process.getuid?.() !== 0) {
      const file = stateFile()
      const store = createWelcomeStore(file)
      store.claim('a:p1')
      const bytes = readFileSync(file)
      chmodSync(file, 0o000)
      try {
        expect(stateError(() => store.claim('a:p2'))).toBe('welcome state file cannot be read (EACCES)')
        expect(statSync(file).mode & 0o777).toBe(0o000)
        expect(readdirSync(dirname(file))).toEqual([basename(file)])
      } finally {
        chmodSync(file, 0o600)
      }
      expect(readFileSync(file)).toEqual(bytes)
    }
  })

  test('missing state starts empty', () => {
    const file = stateFile()
    // A leftover at a fixed temporary name is not state. It is not reused as a temporary file either: the claim
    // writes its own uniquely named one and leaves the leftover alone.
    const leftover = `${file}.tmp`
    writeFileSync(leftover, 'left over')
    expect(createWelcomeStore(file).claim('a:p1')).toBe(true)
    expect(stored(file)).toEqual({ version: 1, conversations: ['a:p1'] })
    expect(readdirSync(dirname(file)).sort()).toEqual(['welcome-state.json', 'welcome-state.json.tmp'])
    expect(readFileSync(leftover, 'utf8')).toBe('left over')
  })

  test('a link to a missing file is not missing state', () => {
    // Reading through a link whose target is gone (a moved or unmounted state file) fails with ENOENT too. The name
    // is there, so it is not an empty store: the claim throws, and the link is left as it was, not replaced.
    const file = stateFile()
    const target = join(dirname(file), 'moved-state.json')
    symlinkSync(target, file)
    expect(stateError(() => createWelcomeStore(file).claim('a:p1'))).toBe('welcome state file is a link to a missing file')
    expect(lstatSync(file).isSymbolicLink()).toBe(true)
    expect(readlinkSync(file)).toBe(target)
    expect(readdirSync(dirname(file))).toEqual([basename(file)])
  })

  test('write failure does not authorize send', () => {
    // A directory in place of the file: it cannot even be read, so nothing is claimed.
    const file = stateFile()
    mkdirSync(file)
    expect(stateError(() => createWelcomeStore(file).claim('a:p1'))).toBe('welcome state file cannot be read (EISDIR)')
    expect(readdirSync(dirname(file))).toEqual([basename(file)])
    expect(statSync(file).isDirectory()).toBe(true)
    // A directory that is not there: the state reads as empty, and the write of the claim fails.
    const inMissingDir = join(dirname(stateFile()), 'no-such-dir', 'welcome-state.json')
    const message = stateError(() => createWelcomeStore(inMissingDir).claim('a:p1'))
    expect(message.startsWith('welcome state file cannot be written (')).toBe(true)
    expect(message).toBe('welcome state file cannot be written (ENOENT)')
    expect(readdirSync(dirname(dirname(inMissingDir)))).toEqual([])
  })

  test('rename failure preserves original state', () => {
    const file = stateFile()
    createWelcomeStore(file).claim('a:p1')
    const before = readFileSync(file, 'utf8')
    // A stand-in for this one destination only; every other rename still reaches the real function, and no module is
    // replaced for the other test files (which is what a global mock.module would do).
    const realRename = fs.renameSync
    const renamed: string[] = []
    fs.renameSync = ((from: fs.PathLike, to: fs.PathLike) => {
      renamed.push(String(to))
      if (to === file) throw Object.assign(new Error('x'), { code: 'EXDEV' })
      return realRename(from, to)
    }) as typeof fs.renameSync
    try {
      const message = stateError(() => createWelcomeStore(file).claim('a:p2'))
      expect(message.startsWith('welcome state file cannot be written (')).toBe(true)
      expect(message).toBe('welcome state file cannot be written (EXDEV)')
    } finally {
      fs.renameSync = realRename
    }
    expect(renamed).toEqual([file])
    expect(readFileSync(file, 'utf8')).toBe(before)
    expect(readdirSync(dirname(file))).toEqual([basename(file)])
    // A stand-in error without a code: the message says so, and carries nothing from the error itself.
    fs.renameSync = ((from: fs.PathLike, to: fs.PathLike) => {
      if (to === file) throw new Error(`rename refused for ${file}`)
      return realRename(from, to)
    }) as typeof fs.renameSync
    try {
      expect(stateError(() => createWelcomeStore(file).claim('a:p2'))).toBe('welcome state file cannot be written (unknown error)')
    } finally {
      fs.renameSync = realRename
    }
    expect(readFileSync(file, 'utf8')).toBe(before)
    expect(readdirSync(dirname(file))).toEqual([basename(file)])
  })

  test('a missing file whose entry cannot be checked is a read error', () => {
    const file = stateFile()
    // The read finds nothing (ENOENT); the check for a dangling link then fails with another code.
    const realLstat = fs.lstatSync
    fs.lstatSync = ((p: fs.PathLike, ...rest: unknown[]) => {
      if (p === file) throw Object.assign(new Error(`lstat refused for ${file}`), { code: 'EIO' })
      return (realLstat as (...a: unknown[]) => unknown)(p, ...rest)
    }) as typeof fs.lstatSync
    try {
      expect(stateError(() => createWelcomeStore(file).claim('a:p1'))).toBe('welcome state file cannot be read (EIO)')
    } finally {
      fs.lstatSync = realLstat
    }
    expect(fs.existsSync(file)).toBe(false)
  })

  test('existing duplicates normalize on next addition', () => {
    const file = stateFile()
    const text = JSON.stringify({ version: 1, conversations: ['a:p2', 'a:p1', 'a:p2'], extra: 'kept until the next addition' })
    writeFileSync(file, text)
    const store = createWelcomeStore(file)
    // Already recorded: nothing to add, so the file is not rewritten either.
    expect(store.claim('a:p1')).toBe(false)
    expect(readFileSync(file, 'utf8')).toBe(text)
    expect(store.claim('a:p3')).toBe(true)
    expect(stored(file)).toEqual({ version: 1, conversations: ['a:p2', 'a:p1', 'a:p3'] })
  })
})
