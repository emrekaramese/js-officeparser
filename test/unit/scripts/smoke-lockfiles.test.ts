// test/unit/scripts/smoke-lockfiles.test.ts
// scripts/smoke-lockfiles.mjs copied into a scratch repository with four smoke projects and a folder without a
// lockfile. PATH holds only a stand-in npm that logs "<project>: <args>": nothing is downloaded.
import { spawnSync } from 'node:child_process'
import { chmodSync, cpSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const REPO = fileURLToPath(new URL('../../../', import.meta.url))
const PROJECTS = ['cjs', 'esm', 'jest-cjs', 'types']
const LOCK = '{"lockfileVersion":3,"packages":{"":{"name":"p"}}}\n'
// Logs its call, fails in the project FAKE_NPM_FAIL names and writes the package under test into the lockfile of the
// project FAKE_NPM_WRITE names. Shell builtins only, as PATH holds nothing else.
const NPM = `#!/bin/sh
printf '%s: %s\\n' "\${PWD##*/}" "$*" >> "$FAKE_NPM_LOG"
if [ "\${PWD##*/}" = "$FAKE_NPM_FAIL" ]; then exit 1; fi
if [ "\${PWD##*/}" = "$FAKE_NPM_WRITE" ]; then
  printf '%s\\n' '{"lockfileVersion":3,"packages":{"node_modules/js-officeparser":{"version":"0.0.0"}}}' > package-lock.json
fi
`
let dir: string
let root: string
let log: string

beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), 'js-officeparser-lockfiles-'))
  log = join(dir, 'calls.log')
  mkdirSync(join(dir, 'bin'))
  writeFileSync(join(dir, 'bin', 'npm'), NPM)
  chmodSync(join(dir, 'bin', 'npm'), 0o755)
  root = join(dir, 'repo')
  mkdirSync(join(root, 'scripts'), { recursive: true })
  cpSync(join(REPO, 'scripts', 'smoke-lockfiles.mjs'), join(root, 'scripts', 'smoke-lockfiles.mjs'))
  mkdirSync(join(root, 'test', 'smoke', 'no-lockfile'), { recursive: true }) // not a project: it has no lockfile
})
afterAll(() => rmSync(dir, { recursive: true, force: true }))

/** Runs the copied script, every project with a fresh lockfile. */
function run(
  args: string[],
  env: Record<string, string> = {},
): { status: number | null; stdout: string; calls: string[] } {
  for (const p of PROJECTS) {
    mkdirSync(join(root, 'test', 'smoke', p), { recursive: true })
    writeFileSync(join(root, 'test', 'smoke', p, 'package-lock.json'), LOCK)
  }
  writeFileSync(log, '')
  const r = spawnSync(process.execPath, [join(root, 'scripts', 'smoke-lockfiles.mjs'), ...args], {
    encoding: 'utf8',
    env: { PATH: join(dir, 'bin'), FAKE_NPM_LOG: log, ...env },
  })
  return { status: r.status, stdout: r.stdout, calls: readFileSync(log, 'utf8').split('\n').filter(Boolean) }
}

describe.skipIf(process.platform === 'win32')('scripts/smoke-lockfiles.mjs with a stand-in npm', () => {
  it('refreshes every smoke lockfile with the date a week ago, in name order', { timeout: 60_000 }, () => {
    const call = 'install --package-lock-only --ignore-scripts --before=2026-12-04'
    const r = run([], { SMOKE_LOCKFILES_NOW: '2026-12-11' })
    expect([r.status, r.calls]).toEqual([0, PROJECTS.map((p) => `${p}: ${call}`)])
    expect(r.stdout).toBe(
      [
        ...PROJECTS.map((p) => `test/smoke/${p}: npm ${call}`),
        'smoke lockfiles: 4 projects refreshed with --before=2026-12-04',
        '',
      ].join('\n'),
    )
  })
  it('takes --before as given and refuses an invalid date', { timeout: 60_000 }, () => {
    expect(run(['--before=2026-11-30']).calls[0]).toBe(
      'cjs: install --package-lock-only --ignore-scripts --before=2026-11-30',
    )
    for (const v of ['2026-13-01', '2026-02-30', '2026-1-05']) {
      const bad = run([`--before=${v}`])
      expect([bad.status, bad.stdout, bad.calls]).toEqual([2, `invalid --before date: ${v}\n`, []])
    }
    expect(run(['--before', '2026-11-30'])).toEqual({
      status: 2,
      stdout: 'usage: node scripts/smoke-lockfiles.mjs [--before=YYYY-MM-DD]\n',
      calls: [],
    })
  })
  it('stops at the first failing project', { timeout: 60_000 }, () => {
    const r = run([], { FAKE_NPM_FAIL: 'esm' })
    expect([r.status, r.calls.length, r.stdout.trimEnd().split('\n').at(-1)]).toEqual([
      1,
      2,
      'npm failed in test/smoke/esm (exit 1)',
    ])
  })
  it('refuses a lockfile that holds js-officeparser', { timeout: 60_000 }, () => {
    const r = run([], { FAKE_NPM_WRITE: 'types' })
    expect([r.status, r.stdout.trimEnd().split('\n').at(-1)]).toEqual([
      1,
      'test/smoke/types/package-lock.json must not hold js-officeparser',
    ])
  })
})
