// scripts/smoke.mjs --pack runs in a scratch copy of the repository layout against stand-in pnpm and npm: PATH holds
// only shell stubs that log their arguments, so no package is downloaded or installed. Its pinned tools run beside
// the dist/ that the release workflow publishes, so the install must come from the committed lockfiles.
import { spawnSync } from 'node:child_process'
import {
  chmodSync,
  cpSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const REPO = fileURLToPath(new URL('../../../', import.meta.url))
const PROJECTS = ['esm', 'cjs', 'jest-cjs', 'types']

// The npm stub records the install of the package under test the way npm does, in node_modules/.package-lock.json,
// adding a package no lockfile holds when FAKE_UNLOCKED is set. It writes files with node, as shell builtins cannot
// make a directory.
const STUBS: Record<string, string> = {
  pnpm: `printf 'pnpm %s\\n' "$*" >> "$FAKE_LOG"
case "$1" in
  pack) exit 0 ;;
  *) echo "unexpected pnpm call: $*" >&2; exit 99 ;;
esac
`,
  npm: `printf '%s npm %s\\n' "\${PWD##*/}" "$*" >> "$FAKE_LOG"
case "$1" in
  ci) exit 0 ;;
  install) exec "$FAKE_NODE" "$FAKE_HIDDEN_LOCK" ;;
  *) echo "unexpected npm call: $*" >&2; exit 99 ;;
esac
`,
}
const HIDDEN_LOCK = `const fs = require('node:fs')
const packages = { 'node_modules/js-officeparser': { version: '0.0.0', resolved: 'file:../js-officeparser.tgz' } }
if (process.env.FAKE_UNLOCKED) packages['node_modules/left-pad'] = { version: '1.3.0', integrity: 'sha512-x' }
fs.mkdirSync('node_modules', { recursive: true })
fs.writeFileSync('node_modules/.package-lock.json', JSON.stringify({ lockfileVersion: 3, packages }))
`

let dir: string
let root: string
let log: string

beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), 'js-officeparser-smoke-'))
  log = join(dir, 'calls.log')
  const bin = join(dir, 'bin')
  mkdirSync(bin)
  for (const [name, body] of Object.entries(STUBS)) {
    writeFileSync(join(bin, name), `#!/bin/sh\n${body}`)
    chmodSync(join(bin, name), 0o755)
  }
  writeFileSync(join(dir, 'hidden-lock.cjs'), HIDDEN_LOCK)
  // The repository layout smoke.mjs expects: itself in scripts/, a built dist/, the smoke projects, and fflate.
  root = join(dir, 'repo')
  mkdirSync(join(root, 'scripts'), { recursive: true })
  cpSync(join(REPO, 'scripts', 'smoke.mjs'), join(root, 'scripts', 'smoke.mjs'))
  mkdirSync(join(root, 'dist'))
  writeFileSync(join(root, 'dist', 'index.js'), 'export {}\n')
  cpSync(join(REPO, 'test', 'smoke'), join(root, 'test', 'smoke'), { recursive: true })
  symlinkSync(join(REPO, 'node_modules'), join(root, 'node_modules'), 'dir')
})

afterAll(() => rmSync(dir, { recursive: true, force: true }))

function pack(fake: Record<string, string> = {}): { status: number | null; stderr: string; calls: string[] } {
  writeFileSync(log, '')
  const r = spawnSync(process.execPath, [join(root, 'scripts', 'smoke.mjs'), '--pack'], {
    encoding: 'utf8',
    env: {
      PATH: join(dir, 'bin'),
      FAKE_LOG: log,
      FAKE_NODE: process.execPath,
      FAKE_HIDDEN_LOCK: join(dir, 'hidden-lock.cjs'),
      ...fake,
    },
  })
  const calls = readFileSync(log, 'utf8').split('\n').filter(Boolean)
  return { status: r.status, stderr: r.stderr, calls }
}

describe.skipIf(process.platform === 'win32')('scripts/smoke.mjs --pack with stand-in pnpm and npm', () => {
  it('installs each project from its lockfile with npm ci, then the tarball without saving it', () => {
    const r = pack()
    expect(r.stderr).toBe('')
    expect(r.status).toBe(0)
    const flags = '--ignore-scripts --no-audit --no-fund'
    expect(r.calls).toEqual([
      expect.stringMatching(/^pnpm pack --out \S+\/\.tmp\/smoke\/js-officeparser\.tgz$/),
      ...PROJECTS.flatMap((p) => [
        `${p} npm ci ${flags}`,
        `${p} npm install --no-save ${flags} ../js-officeparser.tgz`,
      ]),
    ])
    // The copy lists the tarball, as a consumer's manifest lists its dependencies; the committed manifest does not.
    for (const p of PROJECTS) {
      const copy = JSON.parse(readFileSync(join(root, '.tmp', 'smoke', p, 'package.json'), 'utf8'))
      expect(copy.dependencies, p).toMatchObject({ 'js-officeparser': 'file:../js-officeparser.tgz' })
    }
  })

  it('stops when npm installs a package the project lockfile does not lock', () => {
    const r = pack({ FAKE_UNLOCKED: '1' })
    expect(r.status).toBe(1)
    expect(r.stderr).toMatch(
      /^smoke: npm installed packages that esm\/package-lock\.json does not lock: node_modules\/left-pad@1\.3\.0\n/,
    )
    expect(r.calls.at(-1)).toMatch(/^esm npm install --no-save /)
  })
})

describe('the committed smoke projects', () => {
  const projects = readdirSync(join(REPO, 'test', 'smoke'))
  it.each(PROJECTS)('%s has a lockfile that matches its manifest and leaves js-officeparser out', (p) => {
    expect(projects).toContain(p)
    const manifest = JSON.parse(readFileSync(join(REPO, 'test', 'smoke', p, 'package.json'), 'utf8'))
    const lock = JSON.parse(readFileSync(join(REPO, 'test', 'smoke', p, 'package-lock.json'), 'utf8'))
    const { dependencies, devDependencies } = manifest
    expect({ ...dependencies, ...devDependencies }).not.toHaveProperty('js-officeparser')
    for (const version of Object.values<string>({ ...dependencies, ...devDependencies }))
      expect(version).toMatch(/^\d+\.\d+\.\d+$/)
    expect(lock.lockfileVersion).toBe(3)
    expect(lock.packages['']).toEqual({ name: manifest.name, dependencies, devDependencies })
    for (const [path, pkg] of Object.entries<{ resolved?: string; integrity?: string }>(lock.packages)) {
      if (path === '') continue
      expect(pkg.resolved, path).toMatch(/^https:\/\/registry\.npmjs\.org\//)
      expect(pkg.integrity, path).toMatch(/^sha512-/)
    }
  })
})
