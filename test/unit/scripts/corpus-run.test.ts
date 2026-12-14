// scripts/corpus-run.mjs with a stand-in for dist/index.js: what a file says decides what extract does with it.
import { spawnSync } from 'node:child_process'
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { type Report, type RunOptions, runAll, runOne, summarize } from '../../../scripts/corpus-run.mjs'

const SCRIPT = 'scripts/corpus-run.mjs'
const FAKE_LIBRARY = `
export const EXTRACTOR_VERSION = 7
export const EDGE_LIMITS = { edge: true }
export async function extract(bytes, options = {}) {
  const say = new TextDecoder().decode(bytes).trim()
  const base = { format: 'docx', inputFormat: 'docx', warnings: [], blocks: [], text: '' }
  if (say === 'hang') for (;;);
  if (say === 'oom') { const held = []; for (;;) held.push(new Array(100000).fill(String(Math.random()))) }
  if (say === 'throw') throw new TypeError('programmer error')
  if (say === 'exit') process.exit(7)
  if (say === 'linger') setInterval(() => {}, 1000)
  if (say === 'internal') return { ...base, status: 'error', error: { code: 'INTERNAL', message: 'x'.repeat(400) } }
  if (say === 'corrupt') return { ...base, format: 'zip', inputFormat: undefined, status: 'error', error: { code: 'CORRUPT', message: 'Not a ZIP' } }
  if (say === 'partial') return { ...base, status: 'partial', text: 'abc', blocks: [{}], warnings: [{ code: 'PART_SKIPPED' }, { code: 'UNSUPPORTED_CONTENT', count: 3 }, { code: 'PART_SKIPPED', count: 2 }] }
  if (say === 'edge?') return { ...base, status: options.limits?.edge === true ? 'ok' : 'empty', text: 'e' }
  if (say === 'all?') return { ...base, status: options.include?.hidden === true && options.include?.comments === true ? 'ok' : 'empty', text: 'h' }
  return { ...base, status: 'ok', text: say, blocks: [{}, {}] }
}
`
let tmp: string
let library: string
let o: RunOptions
/** A new folder holding one file per entry: name → what the file says. */
const corpus = (files: Record<string, string>): string => {
  const dir = mkdtempSync(join(tmp, 'corpus-'))
  for (const [name, say] of Object.entries(files)) {
    mkdirSync(join(dir, name, '..'), { recursive: true })
    writeFileSync(join(dir, name), say)
  }
  return dir
}
const one = (say: string, change: Partial<RunOptions> = {}) =>
  runOne(join(corpus({ 'f.docx': say }), 'f.docx'), { ...o, ...change })

beforeAll(() => {
  tmp = mkdtempSync(join(tmpdir(), 'js-officeparser-run-'))
  library = join(tmp, 'fake.mjs')
  writeFileSync(library, FAKE_LIBRARY)
  o = { library, limits: 'default', include: 'default', heapMb: 64, timeoutMs: 20_000 }
})
afterAll(() => rmSync(tmp, { recursive: true, force: true }))

describe.skipIf(process.platform === 'win32')('one file in a process of its own', () => {
  it('names what extract returned, with its time, memory and warning counts', { timeout: 60_000 }, async () => {
    const ok = await one('hello world')
    expect(ok).toMatchObject({ outcome: 'ok', format: 'docx', inputFormat: 'docx', chars: 11, blocks: 2, warnings: {} })
    expect([typeof ok.ms, (ok.peakRssKb ?? 0) > 10_000]).toEqual(['number', true])
    expect((await one('partial')).warnings).toEqual({ PART_SKIPPED: 3, UNSUPPORTED_CONTENT: 3 })
    const corrupt = await one('corrupt')
    expect([corrupt.outcome, corrupt.format, 'inputFormat' in corrupt, corrupt.message]).toEqual([
      'error:CORRUPT',
      'zip',
      false,
      'Not a ZIP',
    ])
    const internal = await one('internal')
    expect([internal.outcome, internal.message?.length]).toEqual(['error:INTERNAL', 300])
  })
  it('passes the limits and the include choice on', { timeout: 60_000 }, async () => {
    expect([(await one('edge?')).outcome, (await one('edge?', { limits: 'edge' })).outcome]).toEqual(['empty', 'ok'])
    expect([(await one('all?')).outcome, (await one('all?', { include: 'all' })).outcome]).toEqual(['empty', 'ok'])
  })
  it('a rejection is threw, a run past the time limit a hang, a process that dies a crash', {
    timeout: 60_000,
  }, async () => {
    expect(await one('throw')).toMatchObject({ outcome: 'threw', message: 'programmer error' })
    const hang = await one('hang', { timeoutMs: 400 })
    expect([hang.outcome, Object.keys(hang), (hang.ms ?? 0) >= 400]).toEqual(['hang', ['outcome', 'ms'], true])
    expect(await one('oom', { heapMb: 32 })).toMatchObject({ outcome: 'crash', exitCode: null, signal: 'SIGABRT' })
    expect(await one('exit')).toMatchObject({ outcome: 'crash', exitCode: 7, signal: null })
  })
  it('a worker that prints its result but never exits is a hang', { timeout: 60_000 }, async () => {
    expect((await one('linger', { timeoutMs: 600 })).outcome).toBe('hang')
  })
  it('reads files whose names start with a dash or hold spaces and Turkish letters', { timeout: 60_000 }, async () => {
    const dir = corpus({ '-rf.docx': 'dash', 'alt klasör/Gizli Rapor ğüş.docx': 'türkçe', '--help': 'option' })
    const all = await runAll(dir, { ...o, jobs: 2 })
    expect(all.map((f) => [f.file, f.outcome, f.chars])).toEqual([
      ['--help', 'ok', 6],
      ['-rf.docx', 'ok', 4],
      ['alt klasör/Gizli Rapor ğüş.docx', 'ok', 6],
    ])
  })
  it('reads a folder in the order of its paths, whatever finishes first', { timeout: 60_000 }, async () => {
    const dir = corpus({ 'a.docx': 'hello world', 'b.xlsx': 'partial', 'c.bin': 'corrupt', 'sub/d.docx': 'internal' })
    const seen: number[] = []
    const all = await runAll(dir, { ...o, jobs: 3 }, (done, total) => seen.push(done, total))
    expect(all.map((f) => [f.file, f.bytes, f.outcome])).toEqual([
      ['a.docx', 11, 'ok'],
      ['b.xlsx', 7, 'partial'],
      ['c.bin', 7, 'error:CORRUPT'],
      ['sub/d.docx', 8, 'error:INTERNAL'],
    ])
    expect(seen).toEqual([1, 4, 2, 4, 3, 4, 4, 4])
  })
  it('the command writes the report and prints the summary', { timeout: 60_000 }, () => {
    const dir = corpus({ 'a.docx': 'hello world', 'b.xlsx': 'partial', 'c.bin': 'corrupt', 'sub/d.docx': 'internal' })
    const out = join(tmp, 'report.json')
    const r = spawnSync(process.execPath, [SCRIPT, '--dir', dir, '--lib', library, '--out', out, '--jobs', '2'], {
      encoding: 'utf8',
    })
    expect([r.status, r.stderr]).toEqual([0, ''])
    const lines = r.stdout.trimEnd().split('\n')
    expect([lines[0], lines[1], lines[3]]).toEqual([
      '4/4',
      '4 files: error:CORRUPT 1, error:INTERNAL 1, ok 1, partial 1',
      'fatal: 1',
    ])
    expect(lines[2]).toMatch(/^time: total \d+ ms, p95 [\d.]+ ms, max [\d.]+ ms; peak RSS: p95 \d+ kB, max \d+ kB$/)
    const report: Report = JSON.parse(readFileSync(out, 'utf8'))
    const pkg = JSON.parse(readFileSync('package.json', 'utf8'))
    expect(report).toMatchObject({
      schema: 1,
      corpus: 'dir',
      package: { version: pkg.version, extractorVersion: 7 },
      node: process.version,
      platform: `${process.platform}-${process.arch}`,
      options: { limits: 'default', include: 'default', heapMb: 512, timeoutMs: 60_000, jobs: 2 },
    })
    expect('commit' in report).toBe(false)
    expect(report.files.map((f) => f.file)).toEqual(['a.docx', 'b.xlsx', 'c.bin', 'sub/d.docx'])
    expect(report.summary.outcomes).toEqual({ 'error:CORRUPT': 1, 'error:INTERNAL': 1, ok: 1, partial: 1 })
  })
  it.each([
    [['--dir', '/nonexistent/corpus'], 'the corpus folder does not exist'],
    [['--lib', '/nonexistent/lib.mjs', '--dir', '.'], 'dist/index.js is missing; run pnpm build first'],
    [
      ['--heap-mb', '0'],
      'usage: node scripts/corpus-run.mjs [--dir <folder> | --private] [--limits default|edge] [--include default|all] [--heap-mb <n>] [--timeout-ms <n>] [--jobs <n>] [--out <file>] [--lib <module>]',
    ],
    [
      ['--limits', 'huge'],
      'usage: node scripts/corpus-run.mjs [--dir <folder> | --private] [--limits default|edge] [--include default|all] [--heap-mb <n>] [--timeout-ms <n>] [--jobs <n>] [--out <file>] [--lib <module>]',
    ],
  ])('exits 2 for %j', (args, message) => {
    const r = spawnSync(process.execPath, [SCRIPT, ...args], { encoding: 'utf8' })
    expect([r.status, r.stdout]).toEqual([2, `${message}\n`])
  })
})

it('summarizes outcomes, extensions, warnings, time and memory', () => {
  expect(
    summarize([
      { file: 'a.docx', bytes: 1, outcome: 'ok', ms: 10, peakRssKb: 100, warnings: { PART_SKIPPED: 1 } },
      {
        file: 'b.docx',
        bytes: 1,
        outcome: 'ok',
        ms: 30,
        peakRssKb: 300,
        warnings: { PART_SKIPPED: 2, OUTPUT_TRUNCATED: 1 },
      },
      { file: 'c.xls', bytes: 1, outcome: 'error:UNSUPPORTED_FORMAT', ms: 1, peakRssKb: 90 },
      { file: 'd.xlsx', bytes: 1, outcome: 'hang', ms: 60_000 },
      { file: 'noext', bytes: 1, outcome: 'crash', exitCode: null, signal: 'SIGABRT' },
    ]),
  ).toEqual({
    files: 5,
    fatal: 2,
    outcomes: { crash: 1, 'error:UNSUPPORTED_FORMAT': 1, hang: 1, ok: 2 },
    byExtension: { '(none)': { crash: 1 }, docx: { ok: 2 }, xls: { 'error:UNSUPPORTED_FORMAT': 1 }, xlsx: { hang: 1 } },
    warnings: { OUTPUT_TRUNCATED: 1, PART_SKIPPED: 3 },
    ms: { total: 60_041, p50: 10, p95: 60_000, max: 60_000, maxFile: 'd.xlsx' },
    peakRssKb: { p50: 100, p95: 300, max: 300, maxFile: 'b.docx' },
    slow: [{ file: 'd.xlsx', ms: 60_000 }],
  })
})
