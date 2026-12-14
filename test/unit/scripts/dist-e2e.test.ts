// test/unit/scripts/dist-e2e.test.ts
// scripts/dist-e2e.mjs against a scratch repository layout with a stand-in dist/: entries whose extract returns the
// text of the file. A text that starts with "b" is a workbook, one that starts with "s" an XLSB.
import { spawnSync } from 'node:child_process'
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { shape } from '../../../scripts/dist-e2e.mjs'

const BODY = `
const read = (bytes, twist) => {
  const text = new TextDecoder().decode(bytes) + twist
  const format = text.startsWith('b') || text.startsWith('s') ? 'xlsx' : 'docx'
  return { status: 'ok', format, inputFormat: text.startsWith('s') ? 'xlsb' : format, text, blocks: [], warnings: [], hidden: {} }
}`
const COUNTS = 'dist e2e: 3 files; esm index 3, esm docx 1, esm xlsx 1, cjs index 3, cjs docx 1, cjs xlsx 1'
const MATCH = 'all results match their snapshots'
let tmp: string
beforeAll(() => {
  tmp = mkdtempSync(join(tmpdir(), 'js-officeparser-e2e-'))
})
afterAll(() => rmSync(tmp, { recursive: true, force: true }))

/** A new repository layout. `twists`: what an entry adds to the text it reads, by its file name in dist/. */
function scratchRoot(twists: Record<string, string> = {}): string {
  const root = mkdtempSync(join(tmp, 'root-'))
  for (const d of ['dist', 'test/e2e/__snapshots__', 'test/fixtures/real'])
    mkdirSync(join(root, d), { recursive: true })
  writeFileSync(join(root, 'package.json'), '{"type":"module"}')
  for (const name of ['index', 'docx', 'xlsx']) {
    const twist = (file: string): string => JSON.stringify(twists[file] ?? '')
    writeFileSync(
      join(root, 'dist', `${name}.js`),
      `${BODY}\nexport const extract = async (bytes) => read(bytes, ${twist(`${name}.js`)})\n`,
    )
    writeFileSync(
      join(root, 'dist', `${name}.cjs`),
      `${BODY}\nexports.extract = async (bytes) => read(bytes, ${twist(`${name}.cjs`)})\n`,
    )
  }
  for (const [name, text] of [
    ['a.docx', 'alpha'],
    ['b.xlsx', 'beta'],
    ['s.xlsb', 'sheet'],
  ] as const) {
    writeFileSync(join(root, 'test/fixtures/real', name), text)
    writeFileSync(
      join(root, 'test/e2e/__snapshots__', `${name}.json`),
      shape({ status: 'ok', text, blocks: [], warnings: [], hidden: {} }),
    )
  }
  writeFileSync(join(root, 'test/e2e/__snapshots__', 'MANIFEST.json'), '{}')
  return root
}
const run = (root: string, ...args: string[]): [number | null, string[]] => {
  const r = spawnSync(process.execPath, ['scripts/dist-e2e.mjs', '--root', root, ...args], { encoding: 'utf8' })
  return [r.status, r.stdout.trimEnd().split('\n')]
}

it('writes a result the way the snapshots hold it', () => {
  const result = {
    status: 'ok',
    format: 'docx',
    text: 'a',
    blocks: [{ kind: 'paragraph', text: 'a' }],
    warnings: [],
    hidden: { found: false },
    metadata: { title: 'left out' },
    version: 2,
  }
  expect(shape(result)).toBe(
    '{\n  "status": "ok",\n  "text": "a",\n  "blocks": [\n    {\n      "kind": "paragraph",\n      "text": "a"\n    }\n  ],\n  "warnings": [],\n  "hidden": {\n    "found": false\n  }\n}',
  )
})
describe.skipIf(process.platform === 'win32')('the command', () => {
  it('reads every fixture through the root entry and the entry of its family, as ES modules and as CommonJS', {
    timeout: 60_000,
  }, () => {
    expect(run(scratchRoot())).toEqual([0, [COUNTS, MATCH]])
    expect(run(scratchRoot(), '--esm-only')).toEqual([
      0,
      ['dist e2e: 3 files; esm index 3, esm docx 1, esm xlsx 1', MATCH],
    ])
  })
  it('names the file, the module format and the entry that differ from a snapshot', { timeout: 60_000 }, () => {
    expect(run(scratchRoot({ 'xlsx.cjs': '!' }))).toEqual([1, [COUNTS, 'FAILED:', 'b.xlsx: cjs xlsx']])
    expect(run(scratchRoot({ 'index.js': '!' }))).toEqual([
      1,
      [COUNTS, 'FAILED:', 'a.docx: esm index', 'b.xlsx: esm index', 's.xlsb: esm index'],
    ])
    expect(run(scratchRoot({ 'xlsx.cjs': '!' }), '--esm-only')[0]).toBe(0)
  })
  it('exits 2 without a build or on a wrong call', { timeout: 60_000 }, () => {
    const root = scratchRoot()
    rmSync(join(root, 'dist'), { recursive: true })
    expect(run(root)).toEqual([2, ['dist/index.js is missing; run pnpm build first']])
    expect(run(scratchRoot(), '--bogus')).toEqual([2, ['usage: node scripts/dist-e2e.mjs [--esm-only] [--root <dir>]']])
  })
})
