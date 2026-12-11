// scripts/release.mjs runs against stand-in git, pnpm and npm: PATH holds only a scratch directory of shell stubs
// that log their arguments and answer from FAKE_* variables, so the real git, pnpm and npm can never be reached. The
// script runs from a copy in a scratch repository root, so the stand-in `pnpm build` writes dist/ there, and other
// stand-in steps can change dist/ or the working tree afterwards (FAKE_TAMPER, FAKE_ADD_FILE, FAKE_DIRTY).
import { spawnSync } from 'node:child_process'
import { chmodSync, cpSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const SCRIPTS = fileURLToPath(new URL('../../../scripts/', import.meta.url))
const PACKAGE_JSON = JSON.parse(readFileSync(new URL('../../../package.json', import.meta.url), 'utf8'))

/** The checks of `pnpm verify`, which the release runs one by one. */
const VERIFY = ['lint', 'typecheck', 'test', 'build', 'check:pkg', 'size', 'smoke']

// Shell builtins only, because PATH holds nothing but the stubs. The working tree is dirty once a stand-in step has
// left the file `dirty` in the repository root.
const STUBS: Record<string, string> = {
  git: `printf 'git %s\\n' "$*" >> "$FAKE_LOG"
case "$*" in
  'status --porcelain') if [ -f dirty ]; then printf ' M README.md\\n'; else printf '%s' "$FAKE_STATUS"; fi ;;
  'rev-parse --abbrev-ref HEAD') printf '%s\\n' "\${FAKE_BRANCH-main}" ;;
  'rev-parse --abbrev-ref --symbolic-full-name @{u}')
    if [ -n "$FAKE_NO_UPSTREAM" ]; then echo "fatal: no upstream configured for branch 'main'" >&2; exit 128; fi
    printf '%s\\n' 'origin/main' ;;
  fetch) exit "\${FAKE_FETCH_EXIT-0}" ;;
  'rev-list --count @{u}..HEAD') printf '%s\\n' "\${FAKE_AHEAD-0}" ;;
  'rev-list --count HEAD..@{u}') printf '%s\\n' "\${FAKE_BEHIND-0}" ;;
  'for-each-ref --format=%(objectname) %(refname) refs/tags') printf '%s' "$FAKE_LOCAL_TAGS" ;;
  'ls-remote --tags') printf '%s' "$FAKE_REMOTE_TAGS" ;;
  *) echo "unexpected git call: $*" >&2; exit 99 ;;
esac
`,
  // Each verify step, and bumpp (pnpm exec bumpp), can fail (FAKE_FAIL), change a file of dist/ (FAKE_TAMPER), add
  // one (FAKE_ADD_FILE) or change a tracked file (FAKE_DIRTY), each set to the step's name.
  pnpm: `printf 'pnpm %s\\n' "$*" >> "$FAKE_LOG"
case "$1" in
  lint|typecheck|test|build|check:pkg|size|smoke) step="$1" ;;
  exec) step=bumpp ;;
  *) echo "unexpected pnpm call: $*" >&2; exit 99 ;;
esac
if [ "$step" = build ]; then printf 'export {}\\n' > dist/index.js; fi
if [ "$step" = "$FAKE_TAMPER" ]; then printf 'tampered\\n' >> dist/index.js; fi
if [ "$step" = "$FAKE_ADD_FILE" ]; then printf 'added\\n' > dist/added.js; fi
if [ "$step" = "$FAKE_DIRTY" ]; then : > dirty; fi
if [ "$step" = "$FAKE_FAIL" ]; then exit 1; fi
exit 0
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

// Two tags the remote already has: neither is v2.0.0-alpha.0, though one starts with it. The local repository has
// both, at the same objects (git for-each-ref lists an annotated tag by its tag object, as ls-remote does).
const OTHER_REMOTE_TAGS = 'a1\trefs/tags/v1.0.0\nb2\trefs/tags/v2.0.0-alpha.0.1\nb3\trefs/tags/v2.0.0-alpha.0.1^{}\n'
const OTHER_LOCAL_TAGS = 'a1 refs/tags/v1.0.0\nb2 refs/tags/v2.0.0-alpha.0.1\n'

const PREFLIGHT = [
  'git status --porcelain',
  'git rev-parse --abbrev-ref HEAD',
  'git rev-parse --abbrev-ref --symbolic-full-name @{u}',
  'git fetch',
  'git rev-list --count @{u}..HEAD',
  'git rev-list --count HEAD..@{u}',
  'git for-each-ref --format=%(objectname) %(refname) refs/tags',
  'git ls-remote --tags',
  'npm whoami',
]
const CHECKS = VERIFY.map((step) => `pnpm ${step}`)
const BUMPP = 'pnpm exec bumpp 2.0.0-alpha.0 --commit release: v%s --tag v%s --push --yes'

// The stubs and the call log live in one scratch directory, which is all of PATH; the repository root beside it.
let dir: string
let root: string
let log: string

beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), 'js-officeparser-release-'))
  log = join(dir, 'calls.log')
  const bin = join(dir, 'bin')
  mkdirSync(bin)
  for (const [name, body] of Object.entries(STUBS)) {
    writeFileSync(join(bin, name), `#!/bin/sh\n${body}`)
    chmodSync(join(bin, name), 0o755)
  }
  root = join(dir, 'repo')
  for (const script of ['release.mjs', 'dist-tag.mjs'])
    cpSync(join(SCRIPTS, script), join(root, 'scripts', script), { recursive: true })
})

afterAll(() => rmSync(dir, { recursive: true, force: true }))

function release(
  version: string,
  fake: Record<string, string> = {},
): { status: number | null; stdout: string; stderr: string; calls: string[] } {
  writeFileSync(log, '')
  // A fresh repository root: an empty dist/ that the stand-in build fills, and a clean working tree.
  rmSync(join(root, 'dist'), { recursive: true, force: true })
  rmSync(join(root, 'dirty'), { force: true })
  mkdirSync(join(root, 'dist'))
  const r = spawnSync(process.execPath, [join(root, 'scripts', 'release.mjs'), version], {
    encoding: 'utf8',
    env: {
      PATH: join(dir, 'bin'),
      FAKE_LOG: log,
      FAKE_REMOTE_TAGS: OTHER_REMOTE_TAGS,
      FAKE_LOCAL_TAGS: OTHER_LOCAL_TAGS,
      ...fake,
    },
  })
  const calls = readFileSync(log, 'utf8').split('\n').filter(Boolean)
  return { status: r.status, stdout: r.stdout, stderr: r.stderr, calls }
}

it('runs the same checks, in the same order, as pnpm verify', () => {
  expect(PACKAGE_JSON.scripts.verify).toBe(
    ['node scripts/require-node24.mjs', ...VERIFY.map((step) => `pnpm ${step}`)].join(' && '),
  )
})

describe.skipIf(process.platform === 'win32')('scripts/release.mjs with stand-in git, pnpm and npm', () => {
  it('runs the preflight, the checks, bumpp, publish and the registry check, in that order', () => {
    const r = release('2.0.0-alpha.0')
    expect(r.stderr).toBe('')
    expect(r.status).toBe(0)
    expect(r.calls).toEqual([
      ...PREFLIGHT,
      ...CHECKS,
      'git status --porcelain',
      BUMPP,
      'git status --porcelain',
      'npm publish --tag latest',
      'npm view js-officeparser@2.0.0-alpha.0 version',
    ])
    // The hash recorded right after the build, of the one file the stand-in build writes.
    expect(r.stdout).toMatch(/\bdist\/ sha256 [0-9a-f]{64}\b/)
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
      { FAKE_LOCAL_TAGS: `${OTHER_LOCAL_TAGS}c3 refs/tags/v2.0.0-alpha.0\n` },
      /the tag v2\.0\.0-alpha\.0 already exists locally/,
      'git for-each-ref --format=%(objectname) %(refname) refs/tags',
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
      'a local tag the remote lacks (bumpp pushes every local tag)',
      { FAKE_LOCAL_TAGS: `${OTHER_LOCAL_TAGS}e5 refs/tags/experiment\nf6 refs/tags/v1.0.0-rc.1\n` },
      /local tags that are not on the remote as they are here: experiment, v1\.0\.0-rc\.1; bumpp pushes every local tag/,
      'git ls-remote --tags',
    ],
    [
      'a local tag at another object than on the remote',
      { FAKE_LOCAL_TAGS: 'a9 refs/tags/v1.0.0\nb2 refs/tags/v2.0.0-alpha.0.1\n' },
      /local tags that are not on the remote as they are here: v1\.0\.0;/,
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
    expect(r.calls).toEqual(PREFLIGHT.slice(0, PREFLIGHT.indexOf(lastCall) + 1))
    expect(r.calls.some((c) => c.startsWith('pnpm') || c.startsWith('npm publish'))).toBe(false)
  })

  it.each(VERIFY)('stops when pnpm %s fails: no bumpp, no publish', (step) => {
    const r = release('2.0.0-alpha.0', { FAKE_FAIL: step })
    expect(r.status).toBe(1)
    expect(r.stderr).toMatch(new RegExp(`pnpm ${step} failed; nothing was released`))
    expect(r.calls).toEqual([...PREFLIGHT, ...CHECKS.slice(0, VERIFY.indexOf(step) + 1)])
  })

  it('stops when bumpp fails: no publish', () => {
    const r = release('2.0.0-alpha.0', { FAKE_FAIL: 'bumpp' })
    expect(r.status).toBe(1)
    expect(r.stderr).toMatch(/bumpp failed/)
    expect(r.calls).toEqual([...PREFLIGHT, ...CHECKS, 'git status --porcelain', BUMPP])
  })

  // The checks after the build run third-party code (the smoke tests run Jest and its dependencies), so the release
  // refuses when dist/ no longer matches the hash taken right after the build, or a tracked file changed.
  it.each<[string, Record<string, string>]>([
    ['a file of dist/ changed by a later check', { FAKE_TAMPER: 'smoke' }],
    ['a file added to dist/ by a later check', { FAKE_ADD_FILE: 'size' }],
  ])('refuses before bumpp on %s', (_case, fake) => {
    const r = release('2.0.0-alpha.0', fake)
    expect(r.status).toBe(1)
    expect(r.stderr).toMatch(
      /dist\/ changed after pnpm build \(sha256 [0-9a-f]{64} → [0-9a-f]{64}\); nothing was released/,
    )
    expect(r.calls).toEqual([...PREFLIGHT, ...CHECKS])
  })

  it('refuses before bumpp when a check changed a tracked file', () => {
    const r = release('2.0.0-alpha.0', { FAKE_DIRTY: 'smoke' })
    expect(r.status).toBe(1)
    expect(r.stderr).toMatch(
      /the working tree changed while the checks ran:\n M README\.md\n[\s\S]*nothing was released/,
    )
    expect(r.calls).toEqual([...PREFLIGHT, ...CHECKS, 'git status --porcelain'])
  })

  it.each<[string, Record<string, string>, RegExp, string[]]>([
    ['dist/ changed', { FAKE_TAMPER: 'bumpp' }, /dist\/ changed after pnpm build/, []],
    ['a tracked file changed', { FAKE_DIRTY: 'bumpp' }, /the working tree changed/, ['git status --porcelain']],
  ])('refuses to publish when %s after the checks', (_case, fake, message, last) => {
    const r = release('2.0.0-alpha.0', fake)
    expect(r.status).toBe(1)
    expect(r.stderr).toMatch(message)
    expect(r.stderr).toMatch(/v2\.0\.0-alpha\.0 is already committed, tagged and pushed, but nothing was published/)
    expect(r.calls).toEqual([...PREFLIGHT, ...CHECKS, 'git status --porcelain', BUMPP, ...last])
  })
})
