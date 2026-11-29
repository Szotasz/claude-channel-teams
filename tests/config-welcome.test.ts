/**
 * TEAMS_WELCOME, TEAMS_WELCOME_TEAM and TEAMS_WELCOME_TEXT in src/config.ts: the defaults, parseFlag behind both
 * switches, and parseWelcomeText (the parseAckText rule). The parsers are pure and take the raw value; loadConfig
 * runs with a fresh temporary state directory per case, never the real one, and every process.env key a case
 * touches is saved and restored in a finally.
 */

import { afterEach, describe, expect, test } from 'bun:test'
import { mkdtempSync, readdirSync, rmSync, writeFileSync } from 'fs'
import { tmpdir } from 'os'
import { join } from 'path'

import { DEFAULT_WELCOME_TEXT, loadConfig, parseAckText, parseFlag, parseWelcomeText } from '../src/config'

/** The built-in text written out, so the exported constant is pinned to its exact characters. */
const BUILT_IN =
  'I am a coding assistant bot. Send me a personal message to start pairing, then ask the operator to approve access with /teams:access.'

const WARNING =
  'teams channel: TEAMS_WELCOME_TEXT must be 1-200 characters without control characters; using the default welcome\n'

const WELCOME_KEYS = ['TEAMS_WELCOME', 'TEAMS_WELCOME_TEAM', 'TEAMS_WELCOME_TEXT'] as const

/** Synthetic values for the keys loadConfig requires. */
const REQUIRED: Record<string, string> = {
  TEAMS_BOT_APP_ID: 'app-1',
  TEAMS_BOT_APP_PASSWORD: 'secret-1',
  TEAMS_BOT_TENANT_ID: 'tenant-1',
}

/** Every key this file can change (loadEnvFile copies a synthetic .env into process.env too), saved before any test. */
const TOUCHED = [...Object.keys(REQUIRED), 'TEAMS_PLUGIN_STATE_DIR', 'TEAMS_STATE_DIR', ...WELCOME_KEYS]
const SAVED = Object.fromEntries(TOUCHED.map(k => [k, process.env[k]]))
const set = (k: string, v: string | undefined): void => {
  if (v === undefined) delete process.env[k]
  else process.env[k] = v
}

// Every temp dir of the current test, removed after it.
const tmpDirs: string[] = []

afterEach(() => {
  for (const d of tmpDirs.splice(0)) rmSync(d, { recursive: true, force: true })
  // Nothing a case set (or its .env let loadEnvFile set) stays in the environment.
  for (const k of TOUCHED) expect({ key: k, value: process.env[k] }).toEqual({ key: k, value: SAVED[k] })
})

/**
 * loadConfig with a fresh temporary state directory, the synthetic required keys, and the three welcome keys
 * cleared, then set from `vars`. Returns the config and every stderr chunk the load wrote.
 */
function load(
  vars: Record<string, string | undefined> = {},
  prepare?: (dir: string) => void,
): { config: ReturnType<typeof loadConfig>; dir: string; err: string[] } {
  const dir = mkdtempSync(join(tmpdir(), 'cct-welcome-cfg-'))
  tmpDirs.push(dir)
  const keys = [...TOUCHED, ...Object.keys(vars)]
  const saved = Object.fromEntries(keys.map(k => [k, process.env[k]]))
  const err: string[] = []
  const write = process.stderr.write
  try {
    for (const [k, v] of Object.entries(REQUIRED)) set(k, v)
    // TEAMS_PLUGIN_STATE_DIR wins over the legacy TEAMS_STATE_DIR: the legacy one points somewhere else.
    set('TEAMS_PLUGIN_STATE_DIR', dir)
    set('TEAMS_STATE_DIR', join(dir, 'legacy'))
    for (const k of WELCOME_KEYS) set(k, undefined)
    for (const [k, v] of Object.entries(vars)) set(k, v)
    prepare?.(dir)
    process.stderr.write = ((chunk: unknown) => { err.push(String(chunk)); return true }) as typeof process.stderr.write
    return { config: loadConfig(), dir, err }
  } finally {
    process.stderr.write = write
    for (const [k, v] of Object.entries(saved)) set(k, v)
  }
}

/** How often the load said the welcome text is invalid: it is exactly one line per load, never more. */
const warnings = (err: string[]): string[] => err.filter(chunk => chunk === WARNING)

describe('TEAMS_WELCOME configuration', () => {
  test('welcome defaults are off', () => {
    const { config, dir, err } = load()
    expect(config.welcome).toBe(false)
    expect(config.welcomeTeam).toBe(false)
    expect(config.welcomeText).toBe(BUILT_IN)
    expect(DEFAULT_WELCOME_TEXT).toBe(BUILT_IN)
    expect(warnings(err)).toEqual([])
    // Only the directory of the plugin variable is used, and loading the config writes nothing into it.
    expect(config.stateDir).toBe(dir)
    expect(readdirSync(dir)).toEqual([])
  })

  test('welcome flags follow parseFlag', () => {
    const values: Array<[string | undefined, boolean]> = [
      ['1', true],
      ['true', true],
      ['  TrUe ', true],
      ['0', false],
      ['yes', false],
      ['', false],
      [undefined, false],
    ]
    for (const [raw, expected] of values) {
      expect(parseFlag(raw)).toBe(expected)
      // The master switch.
      expect(load({ TEAMS_WELCOME: raw }).config.welcome).toBe(expected)
      // The dependent switch is read with the same rule, while the master switch is on.
      expect(load({ TEAMS_WELCOME: '1', TEAMS_WELCOME_TEAM: raw }).config.welcomeTeam).toBe(expected)
      // The dependent switch follows the master switch: with TEAMS_WELCOME_TEAM=1 it is on exactly when that is on,
      // so a master that is off (0, yes, empty, unset) turns it off too.
      const team = load({ TEAMS_WELCOME: raw, TEAMS_WELCOME_TEAM: '1' }).config
      expect(team.welcome).toBe(expected)
      expect(team.welcomeTeam).toBe(expected)
    }
  })

  test('custom welcome trims but does not unquote', () => {
    const padded = load({ TEAMS_WELCOME: '1', TEAMS_WELCOME_TEXT: '  Hello there.  ' })
    expect(padded.config.welcomeText).toBe('Hello there.')
    expect(warnings(padded.err)).toEqual([])
    // Quotes are ordinary characters: the outer whitespace around them goes, the quotes themselves stay.
    for (const quoted of ['"Hello there."', "'Hello there.'"]) {
      const r = load({ TEAMS_WELCOME_TEXT: `  ${quoted}\n` })
      expect(r.config.welcomeText).toBe(quoted)
      expect(warnings(r.err)).toEqual([])
    }
  })

  test('empty welcome uses default', () => {
    for (const raw of [undefined, '', '   ']) {
      const { config, err } = load({ TEAMS_WELCOME: '1', TEAMS_WELCOME_TEXT: raw })
      expect(config.welcomeText).toBe(BUILT_IN)
      expect(warnings(err)).toEqual([])
    }
  })

  test('invalid welcome uses default and warns', () => {
    const invalid = [
      'x'.repeat(201),
      'x'.repeat(199) + '\u0085',
      'a\u0001b',
      'a\u007fb',
      'line one\nline two',
    ]
    for (const raw of invalid) {
      const { config, err } = load({ TEAMS_WELCOME: '1', TEAMS_WELCOME_TEAM: '1', TEAMS_WELCOME_TEXT: raw })
      expect(config.welcomeText).toBe(BUILT_IN)
      expect(warnings(err)).toEqual([WARNING])
      // The text is the built-in one; both switches stay as they were set.
      expect(config.welcome).toBe(true)
      expect(config.welcomeTeam).toBe(true)
    }
  })

  test('welcome text boundary follows ack parser', () => {
    const cases = [
      undefined,
      '',
      '   ',
      'x'.repeat(200),
      'x'.repeat(201),
      `  ${'x'.repeat(200)}  `,
      `  ${'x'.repeat(201)}  `,
      'x'.repeat(199) + '\u0085',
      'a\tb',
      '\ta\t',
      'a\u007fb',
      '\u00a0a\u00a0',
      '\u{1F600}'.repeat(100),
      '\u{1F600}'.repeat(100) + 'a',
    ]
    for (const raw of cases) expect(parseWelcomeText(raw)).toBe(parseAckText(raw))
    // The length counts UTF-16 code units (an emoji is two), after the trim.
    expect(parseWelcomeText('x'.repeat(200))).toBe('x'.repeat(200))
    expect(parseWelcomeText('x'.repeat(201))).toBeNull()
    expect(parseWelcomeText('\u{1F600}'.repeat(100))).toBe('\u{1F600}'.repeat(100))
    expect(parseWelcomeText('\u{1F600}'.repeat(100) + 'a')).toBeNull()
    // A control character the trim removes is not left; one inside the text refuses it.
    expect(parseWelcomeText('\ta\t')).toBe('a')
    expect(parseWelcomeText('a\tb')).toBeNull()
    expect(parseWelcomeText('a\u0085b')).toBeNull()
    // loadConfig takes the same boundary: 200 code units are the text, 201 fall back with the one line.
    const ok = load({ TEAMS_WELCOME_TEXT: 'x'.repeat(200) })
    expect(ok.config.welcomeText).toBe('x'.repeat(200))
    expect(warnings(ok.err)).toEqual([])
    const tooLong = load({ TEAMS_WELCOME_TEXT: 'x'.repeat(201) })
    expect(tooLong.config.welcomeText).toBe(BUILT_IN)
    expect(warnings(tooLong.err)).toEqual([WARNING])
  })

  test('custom text alone does not enable welcome', () => {
    const { config, err } = load({ TEAMS_WELCOME_TEXT: 'Hello there.' })
    expect(config.welcome).toBe(false)
    expect(config.welcomeTeam).toBe(false)
    expect(config.welcomeText).toBe('Hello there.')
    expect(warnings(err)).toEqual([])
  })

  test('single-line env values stay literal', () => {
    // One raw KEY=VALUE per physical line. The quotes are part of the value: the file loader does not unquote.
    const envFile = [
      'TEAMS_WELCOME=1',
      'TEAMS_WELCOME_TEAM=1',
      'TEAMS_WELCOME_TEXT="Hello from the env file"',
      '',
    ].join('\n')
    const fromFile = load({}, dir => writeFileSync(join(dir, '.env'), envFile, { mode: 0o600 }))
    expect(fromFile.config.welcome).toBe(true)
    expect(fromFile.config.welcomeTeam).toBe(true)
    expect(fromFile.config.welcomeText).toBe('"Hello from the env file"')
    expect(warnings(fromFile.err)).toEqual([])
    // A value that is really in the environment wins over the file's; the rest still comes from the file.
    const fromEnv = load(
      { TEAMS_WELCOME_TEXT: 'From the real environment' },
      dir => writeFileSync(join(dir, '.env'), envFile, { mode: 0o600 }),
    )
    expect(fromEnv.config.welcome).toBe(true)
    expect(fromEnv.config.welcomeTeam).toBe(true)
    expect(fromEnv.config.welcomeText).toBe('From the real environment')
    // A value does not continue on the next physical line: that line is no KEY=VALUE, so it is ignored.
    const twoLines = load({}, dir => writeFileSync(join(dir, '.env'), 'TEAMS_WELCOME_TEXT=first line\nstill the value\n', { mode: 0o600 }))
    expect(twoLines.config.welcomeText).toBe('first line')
    expect(twoLines.config.welcome).toBe(false)
  })
})
