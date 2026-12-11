// scripts/release.mjs runs against stand-in git, pnpm and npm: PATH holds only a scratch directory of shell stubs
// that log their arguments and answer from FAKE_* variables, so the real git, pnpm and npm can never be reached.
import { spawnSync } from 'node:child_process'
import { chmodSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const SCRIPT = fileURLToPath(new URL('../../../scripts/release.mjs', import.meta.url))

// Shell builtins only, because PATH holds nothing but the stubs.
const STUBS: Record<string, string> = {
  git: `printf 'git %s\\n' "$*" >> "$FAKE_LOG"
case "$*" in
  'status --porcelain') printf '%s' "$FAKE_STATUS" ;;
  'rev-parse --abbrev-ref HEAD') printf '%s\\n' "\${FAKE_BRANCH-main}" ;;
  'rev-parse --abbrev-ref --symbolic-full-name @{u}')
    if [ -n "$FAKE_NO_UPSTREAM" ]; then echo "fatal: no upstream configured for branch 'main'" >&2; exit 128; fi
    printf '%s\\n' 'origin/main' ;;
  fetch) exit "\${FAKE_FETCH_EXIT-0}" ;;
  'rev-list --count @{u}..HEAD') printf '%s\\n' "\${FAKE_AHEAD-0}" ;;
  'rev-list --count HEAD..@{u}') printf '%s\\n' "\${FAKE_BEHIND-0}" ;;
  'tag --list '*) printf '%s' "$FAKE_LOCAL_TAG" ;;
  'ls-remote --tags') printf '%s' "$FAKE_REMOTE_TAGS" ;;
  *) echo "unexpected git call: $*" >&2; exit 99 ;;
esac
`,
  pnpm: `printf 'pnpm %s\\n' "$*" >> "$FAKE_LOG"
case "$1" in
  verify) exit "\${FAKE_VERIFY_EXIT-0}" ;;
  exec) exit 0 ;;
  *) echo "unexpected pnpm call: $*" >&2; exit 99 ;;
esac
`,
  npm: `printf 'npm %s\\n' "$*" >> "$FAKE_LOG"
case "$1" in
  whoami)
    if [ -n "$FAKE_NO_NPM_USER" ]; then echo 'npm error code ENEEDAUTH' >&2; exit 1; fi
    printf 'someone\\n' ;;
  publish) exit 0 ;;
  view) printf '%s\\n' "\${2#js-officeparser@}" ;;
  *) echo "unexpected npm call: $*" >&2; exit 99 ;;
esac
`,
}

// Two tags the remote already has: neither is v2.0.0-alpha.0, though one starts with it.
const OTHER_REMOTE_TAGS = 'a1\trefs/tags/v1.0.0\nb2\trefs/tags/v2.0.0-alpha.0.1\nb3\trefs/tags/v2.0.0-alpha.0.1^{}\n'

const PREFLIGHT = (version: string): string[] => [
  'git status --porcelain',
  'git rev-parse --abbrev-ref HEAD',
  'git rev-parse --abbrev-ref --symbolic-full-name @{u}',
  'git fetch',
  'git rev-list --count @{u}..HEAD',
  'git rev-list --count HEAD..@{u}',
  `git tag --list v${version}`,
  'git ls-remote --tags',
  'npm whoami',
]

// The stubs and the call log live in one scratch directory, which is all of PATH.
let dir: string
let log: string

beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), 'js-officeparser-release-'))
  log = join(dir, 'calls.log')
  for (const [name, body] of Object.entries(STUBS)) {
    const path = join(dir, name)
    writeFileSync(path, `#!/bin/sh\n${body}`)
    chmodSync(path, 0o755)
  }
})

afterAll(() => rmSync(dir, { recursive: true, force: true }))

function release(
  version: string,
  fake: Record<string, string> = {},
): { status: number | null; stderr: string; calls: string[] } {
  writeFileSync(log, '')
  const r = spawnSync(process.execPath, [SCRIPT, version], {
    encoding: 'utf8',
    env: { PATH: dir, FAKE_LOG: log, FAKE_REMOTE_TAGS: OTHER_REMOTE_TAGS, ...fake },
  })
  const calls = readFileSync(log, 'utf8').split('\n').filter(Boolean)
  return { status: r.status, stderr: r.stderr, calls }
}

describe.skipIf(process.platform === 'win32')('scripts/release.mjs with stand-in git, pnpm and npm', () => {
  it('runs the preflight, verify, bumpp, publish and the registry check, in that order', () => {
    const r = release('2.0.0-alpha.0')
    expect(r.stderr).toBe('')
    expect(r.status).toBe(0)
    expect(r.calls).toEqual([
      ...PREFLIGHT('2.0.0-alpha.0'),
      'pnpm verify',
      'pnpm exec bumpp 2.0.0-alpha.0 --commit release: v%s --tag v%s --push --yes',
      'npm publish --tag latest',
      'npm view js-officeparser@2.0.0-alpha.0 version',
    ])
  })

  it('publishes a prerelease after 2.0.0 under the next tag', () => {
    const r = release('2.1.0-beta.0')
    expect(r.status).toBe(0)
    expect(r.calls).toContain('npm publish --tag next')
  })

  it.each(['patch', '2.0.0+build.1'])('refuses %j before calling anything (usage error)', (version) => {
    const r = release(version)
    expect(r.status).toBe(2)
    expect(r.calls).toEqual([])
  })

  // Each refusal: a clear message, exit 1, and the preflight stops where it found the problem, so neither
  // pnpm verify nor bumpp (nor publish) runs.
  it.each<[string, Record<string, string>, RegExp, string]>([
    [
      'a dirty working tree',
      { FAKE_STATUS: ' M README.md\n' },
      /the working tree is not clean/,
      'git status --porcelain',
    ],
    [
      'a branch other than main',
      { FAKE_BRANCH: 'feat/plan-1-core-pptx' },
      /releases are made from main, but feat\/plan-1-core-pptx is checked out/,
      'git rev-parse --abbrev-ref HEAD',
    ],
    [
      'a detached HEAD',
      { FAKE_BRANCH: 'HEAD' },
      /releases are made from main, but HEAD is checked out/,
      'git rev-parse --abbrev-ref HEAD',
    ],
    [
      'no upstream branch',
      { FAKE_NO_UPSTREAM: '1' },
      /main has no upstream branch/,
      'git rev-parse --abbrev-ref --symbolic-full-name @{u}',
    ],
    ['a failing git fetch', { FAKE_FETCH_EXIT: '1' }, /git fetch failed/, 'git fetch'],
    [
      'local commits not on the upstream',
      { FAKE_AHEAD: '2' },
      /main is not in sync with origin\/main: 2 commit\(s\) ahead, 0 behind/,
      'git rev-list --count HEAD..@{u}',
    ],
    [
      'upstream commits not yet pulled',
      { FAKE_BEHIND: '3' },
      /main is not in sync with origin\/main: 0 commit\(s\) ahead, 3 behind/,
      'git rev-list --count HEAD..@{u}',
    ],
    [
      'the tag already existing locally',
      { FAKE_LOCAL_TAG: 'v2.0.0-alpha.0\n' },
      /the tag v2\.0\.0-alpha\.0 already exists locally/,
      'git tag --list v2.0.0-alpha.0',
    ],
    [
      'the tag already on the remote (lightweight)',
      { FAKE_REMOTE_TAGS: `${OTHER_REMOTE_TAGS}c3\trefs/tags/v2.0.0-alpha.0\n` },
      /the tag v2\.0\.0-alpha\.0 already exists on the remote/,
      'git ls-remote --tags',
    ],
    [
      'the tag already on the remote (annotated)',
      { FAKE_REMOTE_TAGS: `d4\trefs/tags/v2.0.0-alpha.0\nd5\trefs/tags/v2.0.0-alpha.0^{}\n` },
      /the tag v2\.0\.0-alpha\.0 already exists on the remote/,
      'git ls-remote --tags',
    ],
    [
      'no logged-in npm user',
      { FAKE_NO_NPM_USER: '1' },
      /npm has no logged-in user; run npm login first/,
      'npm whoami',
    ],
  ])('refuses %s before pnpm verify and bumpp', (_case, fake, message, lastCall) => {
    const r = release('2.0.0-alpha.0', fake)
    expect(r.status).toBe(1)
    expect(r.stderr).toMatch(message)
    const preflight = PREFLIGHT('2.0.0-alpha.0')
    expect(r.calls).toEqual(preflight.slice(0, preflight.indexOf(lastCall) + 1))
    expect(r.calls.some((c) => c.startsWith('pnpm') || c.startsWith('npm publish'))).toBe(false)
  })
})
