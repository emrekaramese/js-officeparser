// scripts/corpus-fetch.mjs against a scratch repository layout and an archive laid out as GitHub's source archives
// are (<repository>-<commit>/<root>/…). Nothing is downloaded. The tests of the describe block run in order.
import { spawnSync } from 'node:child_process'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  formatManifest,
  gitBlobSha1,
  type Manifest,
  main,
  treeDigest,
  verifyTree,
} from '../../../scripts/corpus-fetch.mjs'
import { enc } from '../../helpers/common.ts'

const COMMIT = '0123456789abcdef0123456789abcdef01234567'
const LONG = `${'n'.repeat(120)}.ppt` // longer than the 100 bytes a tar header holds for a name
const EMPTY_BLOB = 'e69de29bb2d1d6434b8b29ae775ad8c2e48c5391'
const HELLO_BLOB = 'ce013625030ba8dba906f756967f9e9ca394464a'
const VERIFIED = 'corpus poi: 3 files, 10 bytes, verified'

it('gives a file the object id git gives it, and a tree one digest whatever the order', () => {
  expect([gitBlobSha1(new Uint8Array(0)), gitBlobSha1(enc('hello\n'))]).toEqual([EMPTY_BLOB, HELLO_BLOB])
  const digest = 'f5171f45a8ddb8a1286b10c6b0c572d3e258e0c1558df96ba21f6fa2e4bea647'
  expect(
    treeDigest([
      ['b.txt', 6, HELLO_BLOB],
      ['a/empty', 0, EMPTY_BLOB],
    ]),
  ).toBe(digest)
  expect(
    treeDigest([
      ['a/empty', 0, EMPTY_BLOB],
      ['b.txt', 6, HELLO_BLOB],
    ]),
  ).toBe(digest)
})

describe.skipIf(process.platform === 'win32')('scripts/corpus-fetch.mjs with a local archive', () => {
  let tmp: string
  let root: string
  let archive: string
  let dir: string
  const lines: string[] = []
  const run = (...args: string[]): Promise<number> => {
    lines.length = 0
    return main(['--root', root, ...args], (line) => lines.push(line))
  }
  const manifestPath = (): string => join(root, 'test/corpus/poi.manifest.json')
  const manifest = (): Manifest => JSON.parse(readFileSync(manifestPath(), 'utf8'))

  beforeAll(() => {
    tmp = mkdtempSync(join(tmpdir(), 'js-officeparser-fetch-'))
    const top = join(tmp, 'src', `poi-${COMMIT}`)
    mkdirSync(join(top, 'test-data', 'a b'), { recursive: true })
    mkdirSync(join(top, 'other'))
    writeFileSync(join(top, 'test-data', 'b.txt'), 'hello\n')
    writeFileSync(join(top, 'test-data', 'a b', 'empty'), '')
    writeFileSync(join(top, 'test-data', LONG), 'long')
    writeFileSync(join(top, 'other', 'README'), 'not test data')
    archive = join(tmp, 'poi.tar.gz')
    expect(spawnSync('tar', ['-czf', archive, '-C', join(tmp, 'src'), `poi-${COMMIT}`]).status).toBe(0)
    root = join(tmp, 'repo')
    dir = join(root, 'test/corpus/files/poi')
    mkdirSync(join(root, 'test/corpus'), { recursive: true })
  })
  afterAll(() => rmSync(tmp, { recursive: true, force: true }))

  it('refuses to fetch without a manifest', { timeout: 60_000 }, async () => {
    expect([await run('--archive', archive), lines]).toEqual([2, ['test/corpus/poi.manifest.json is missing']])
  })
  it('--write-manifest unpacks only the root folder and records every file on a line of its own', {
    timeout: 60_000,
  }, async () => {
    expect(await run('--archive', archive, '--write-manifest', '--commit', COMMIT)).toBe(0)
    expect(lines).toEqual([
      'manifest: 3 files, 10 bytes, tree digest cbb8f3f10dcc79c48207018d0d41cecfb6c054ff59078622d0c35f0355c340eb',
      VERIFIED,
    ])
    expect(manifest()).toEqual({
      schema: 1,
      name: 'poi',
      source: 'https://github.com/apache/poi',
      license: 'Apache-2.0',
      commit: COMMIT,
      root: 'test-data',
      archive: `https://codeload.github.com/apache/poi/tar.gz/${COMMIT}`,
      treeDigest: 'cbb8f3f10dcc79c48207018d0d41cecfb6c054ff59078622d0c35f0355c340eb',
      totalBytes: 10,
      files: [
        ['a b/empty', 0, 'e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855'],
        ['b.txt', 6, '5891b5b522d5df086d0ff0b110fbd9d21bb4fc7163af34d08286a2e846f6be03'],
        [LONG, 4, 'fc66f021c67d064c1490a12b5a4d4d2f5167ca692a16ca12f1f3a4cda29a6fa9'],
      ],
    })
    const text = readFileSync(manifestPath(), 'utf8')
    expect(text).toBe(formatManifest(manifest()))
    expect(text.split('\n').filter((line) => line.startsWith('    ['))).toHaveLength(3)
    expect(existsSync(join(dir, 'other'))).toBe(false)
    expect(readFileSync(join(dir, 'b.txt'), 'utf8')).toBe('hello\n')
    expect(existsSync(archive)).toBe(true) // an archive that was given is kept
  })
  it('says verified, without an archive, when the folder holds exactly the files of the manifest', {
    timeout: 60_000,
  }, async () => {
    expect([await run(), lines]).toEqual([0, [VERIFIED]])
  })
  it('names every way a folder differs from the manifest, then fetches it again', { timeout: 60_000 }, async () => {
    writeFileSync(join(dir, 'b.txt'), 'HELLO\n')
    writeFileSync(join(dir, 'extra.bin'), 'x')
    rmSync(join(dir, 'a b', 'empty'))
    writeFileSync(join(dir, LONG), 'longer')
    symlinkSync('b.txt', join(dir, 'link'))
    const problems = [
      'missing: a b/empty',
      'not a regular file: link',
      'not in the manifest: extra.bin',
      'sha256: b.txt',
      `size: ${LONG} (6, manifest 4)`,
    ]
    expect(verifyTree(dir, manifest())).toEqual(problems)
    expect(await run('--archive', archive)).toBe(0)
    expect(lines).toEqual([...problems, '5 problem(s) in test/corpus/files/poi; fetching it again', VERIFIED])
    expect(verifyTree(dir, manifest())).toEqual([])
  })
  it('refuses an archive that does not hold the files of the manifest, and leaves no folder behind', {
    timeout: 60_000,
  }, async () => {
    const m = manifest()
    const other: Manifest = { ...m, files: m.files.map((f) => (f[0] === 'b.txt' ? ['b.txt', 6, '0'.repeat(64)] : f)) }
    writeFileSync(manifestPath(), formatManifest(other))
    expect(await run('--archive', archive)).toBe(1)
    expect(lines.slice(-2)).toEqual([
      'sha256: b.txt',
      '1 problem(s): the archive does not hold the files of the manifest',
    ])
    expect([existsSync(dir), existsSync(`${dir}.incoming`)]).toEqual([false, false])
  })
  it('reports a broken archive in one line', { timeout: 60_000 }, async () => {
    const broken = join(tmp, 'broken.tar.gz')
    writeFileSync(broken, 'not an archive')
    expect(await run('--archive', broken)).toBe(1)
    expect(lines.at(-1)).toMatch(/^corpus-fetch: tar failed \(exit \d+\): /)
  })
  it('exits 2 on a wrong call', async () => {
    expect([await run('--bogus'), lines[0]]).toEqual([
      2,
      'usage: node scripts/corpus-fetch.mjs [--archive <file.tar.gz>] [--write-manifest --commit <sha>] [--root <dir>]',
    ])
    expect([await run('--write-manifest'), lines[0]]).toEqual([2, '--write-manifest needs --commit <40 hex digits>'])
    expect(await run('--write-manifest', '--commit', 'abc')).toBe(2)
  })
})
