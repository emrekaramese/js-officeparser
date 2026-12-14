// scripts/corpus-gate.mjs: its rules on hand-made reports, then the command in a scratch repository.
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  baselineOf,
  checkExpectations,
  type Expectation,
  type Expectations,
  fatalOnly,
  gate,
  invalidExpectation,
  main,
  needsExpectation,
  propose,
} from '../../../scripts/corpus-gate.mjs'
import type { Report } from '../../../scripts/corpus-run.mjs'

const COMMIT = 'c'.repeat(40)
const OPTIONS = { limits: 'default', include: 'default', heapMb: 512, timeoutMs: 60_000, jobs: 4 }
const report = (files: Array<[file: string, outcome: string, inputFormat?: string]>, extra: object = {}): Report =>
  ({
    schema: 1,
    corpus: 'poi',
    commit: COMMIT,
    package: { version: '2.4.1', extractorVersion: 2 },
    node: 'v24.22.0',
    platform: 'linux-x64',
    options: OPTIONS,
    summary: { ms: { total: 900, p95: 20, max: 300 }, peakRssKb: { p95: 70_000, max: 90_000 } },
    files: files.map(([file, outcome, inputFormat]) => ({
      file,
      outcome,
      ...(inputFormat === undefined ? {} : { inputFormat }),
    })),
    ...extra,
  }) as unknown as Report
const FILES: Array<[string, string, string?]> = [
  ['a.docx', 'ok'],
  ['b.xls', 'error:UNSUPPORTED_FORMAT', 'xls'],
  ['c.xlsx', 'error:CORRUPT'],
  ['d.docx', 'error:ENCRYPTED'],
  ['e.pptx', 'hang'],
  ['f.doc', 'crash'],
  ['g.bin', 'error:CORRUPT', 'docx'],
  ['h.msg', 'error:CORRUPT'],
]
const R = report(FILES)
const M = { commit: COMMIT, files: FILES.map(([file]) => [file, 1, 'h'] as [string, number, string]) }
const BROKEN: Expectation = { outcome: 'error:CORRUPT', class: 'broken', reason: 'A fuzzer wrote it.' }
const HANG: Expectation = {
  outcome: 'hang',
  class: 'deferred',
  id: 'KOR-1',
  plan: '15a',
  reason: 'Loops in the slide list.',
}
const X: Expectations = {
  'c.xlsx': BROKEN,
  'd.docx': { outcome: 'error:ENCRYPTED', class: 'encrypted', reason: 'Encrypted.' },
  'e.pptx': HANG,
  'f.doc': { outcome: 'crash', class: 'deferred', id: 'KOR-2', plan: '15a', reason: 'Heap limit.' },
  'g.bin': {
    outcome: 'error:CORRUPT',
    class: 'finding',
    id: 'KOR-3',
    plan: '15b',
    reason: 'LibreOffice reads 12 words from it.',
  },
}
const B = baselineOf(R)

it('asks for an expectation for a fatal outcome anywhere and for an error on a natively read file', () => {
  expect(R.files.map(needsExpectation)).toEqual([false, false, true, true, true, true, true, false])
})
it('says why an expectation is not valid', () => {
  const DEFERRED = 'the class deferred is for INTERNAL, hang, crash and threw, and only for them'
  expect(invalidExpectation(BROKEN)).toBeUndefined()
  expect(invalidExpectation({ outcome: 'hang', class: 'broken', reason: 'r' })).toBe(DEFERRED)
  expect(
    invalidExpectation({ outcome: 'error:CORRUPT', class: 'deferred', id: 'KOR-1', plan: '15a', reason: 'r' }),
  ).toBe(DEFERRED)
  expect(invalidExpectation({ outcome: 'error:CORRUPT', class: 'encrypted', reason: 'r' })).toBe(
    'the class encrypted is for error:ENCRYPTED',
  )
  expect(
    invalidExpectation({ outcome: 'error:CORRUPT', class: 'finding', id: 'KOR-0', plan: '15b', reason: 'r' }),
  ).toBe('no id (KOR-<n>)')
  expect(invalidExpectation({ outcome: 'error:CORRUPT', class: 'finding', id: 'KOR-4', plan: ' ', reason: 'r' })).toBe(
    'no plan',
  )
  expect(invalidExpectation({ outcome: 'error:CORRUPT', class: 'broken', reason: '  ' })).toBe('no reason')
  expect(invalidExpectation({ outcome: 'error:CORRUPT', class: 'odd' as never, reason: 'r' })).toBe(
    'unknown class "odd"',
  )
})
it('passes when every outcome is explained and equals the baseline; a release allows nothing deferred', () => {
  expect(gate(R, M, B, X, { release: false })).toEqual([])
  expect(gate(R, M, B, X, { release: true })).toEqual([
    'fatal, deferred as KOR-1 and not allowed in a release: e.pptx: hang',
    'fatal, deferred as KOR-2 and not allowed in a release: f.doc: crash',
  ])
})
it('names fatal and unexplained outcomes, and expectations that are stale, mismatched or share an id', () => {
  expect(checkExpectations(R, {}, { release: false })).toEqual([
    'fatal: e.pptx: hang',
    'fatal: f.doc: crash',
    'unexplained: c.xlsx: error:CORRUPT',
    'unexplained: d.docx: error:ENCRYPTED',
    'unexplained: g.bin: error:CORRUPT',
  ])
  const odd: Expectations = {
    ...X,
    'a.docx': { outcome: 'error:CORRUPT', class: 'broken', reason: 'r' },
    'gone.docx': { outcome: 'error:CORRUPT', class: 'broken', reason: 'r' },
    'c.xlsx': { outcome: 'error:LIMIT_EXCEEDED', class: 'broken', reason: 'r' },
    'g.bin': { outcome: 'error:CORRUPT', class: 'finding', id: 'KOR-1', plan: '15b', reason: 'r' },
  }
  expect(checkExpectations(R, odd, { release: false })).toEqual([
    'expectation does not match: c.xlsx: expected error:LIMIT_EXCEEDED, got error:CORRUPT',
    'invalid expectation: g.bin: KOR-1 is also the id of e.pptx',
    'stale expectation: a.docx: ok needs none',
    'stale expectation: gone.docx: not in the report',
  ])
})
it('fails on any difference from the baseline and from the manifest, an improvement too', () => {
  const now = report([['a.docx', 'partial'], ...FILES.slice(1, 7), ['new.docx', 'ok']])
  expect(gate(now, M, B, X, { release: false })).toEqual([
    'changed: a.docx: ok -> partial',
    'not in the baseline: new.docx: ok',
    'not in the manifest: new.docx',
    'not in the report: h.msg',
    'only in the baseline: h.msg',
  ])
  const other = 'd'.repeat(40)
  expect(gate(report(FILES, { commit: other }), M, B, X, { release: false }).slice(0, 2)).toEqual([
    `the baseline is of another commit (${COMMIT}, report ${other})`,
    `the report is of another commit (${other}, manifest ${COMMIT})`,
  ])
})
it('refuses a report of another corpus or made with other options', () => {
  expect(gate(report(FILES, { corpus: 'dir' }), M, B, X, { release: false })).toEqual([
    'the report is not of the POI corpus (corpus: dir)',
  ])
  for (const change of [{ limits: 'edge' }, { include: 'all' }, { heapMb: 256 }, { timeoutMs: 1000 }])
    expect(gate(report(FILES, { options: { ...OPTIONS, ...change } }), M, B, X, { release: false })).toEqual([
      "the report was not made with the gate's options (limits default, include default, heap 512 MB, timeout 60000 ms)",
    ])
})
it('lists the fatal outcomes of any report', () => {
  expect(fatalOnly(R)).toEqual(['fatal: e.pptx: hang', 'fatal: f.doc: crash'])
  expect(
    fatalOnly(
      report(
        [
          ['a.docx', 'ok'],
          ['b.docx', 'error:INTERNAL'],
          ['c.docx', 'threw'],
        ],
        { corpus: 'dir' },
      ),
    ),
  ).toEqual(['fatal: b.docx: error:INTERNAL', 'fatal: c.docx: threw'])
})
it('records a report as a baseline', () => {
  expect(B).toEqual({
    schema: 1,
    corpus: 'poi',
    commit: COMMIT,
    extractorVersion: 2,
    reference: {
      node: 'v24.22.0',
      platform: 'linux-x64',
      totalMs: 900,
      p95Ms: 20,
      maxMs: 300,
      p95PeakRssKb: 70_000,
      maxPeakRssKb: 90_000,
    },
    outcomes: Object.fromEntries(FILES.map(([file, outcome]) => [file, outcome])),
  })
})
it('drafts an expectation for every file that needs one and has none', () => {
  const second = { 'c.xlsx': { status: 'failed', words: 0 }, 'g.bin': { status: 'ok', words: 12 } }
  expect(propose(R, { 'e.pptx': HANG }, second)).toEqual({
    'c.xlsx': {
      outcome: 'error:CORRUPT',
      class: 'broken',
      reason: 'LibreOffice gives no text for it either (failed).',
    },
    'd.docx': {
      outcome: 'error:ENCRYPTED',
      class: 'encrypted',
      reason: 'The file is encrypted; no reader decrypts it.',
    },
    'f.doc': { outcome: 'crash', class: 'deferred', id: '', plan: '', reason: '' },
    'g.bin': {
      outcome: 'error:CORRUPT',
      class: 'finding',
      id: '',
      plan: '',
      reason: 'LibreOffice reads 12 words from it.',
    },
  })
  expect(propose(report([['z.xlsx', 'error:CORRUPT']]), {}, {})).toEqual({
    'z.xlsx': { outcome: 'error:CORRUPT', class: '', reason: '' },
  })
})

describe('the command, in a scratch repository', () => {
  let root: string
  const put = (name: string, value: unknown): void =>
    writeFileSync(join(root, 'test/corpus', name), JSON.stringify(value))
  const run = (...args: string[]): [number, string[]] => {
    const lines: string[] = []
    return [main(args, (line) => lines.push(line), root), lines]
  }
  beforeAll(() => {
    root = mkdtempSync(join(tmpdir(), 'js-officeparser-gate-'))
    mkdirSync(join(root, 'test/corpus'), { recursive: true })
  })
  afterAll(() => rmSync(root, { recursive: true, force: true }))

  it('walks from no report to a passing gate', () => {
    expect(run()).toEqual([2, ['no report; run pnpm corpus:run first']])
    put('report.json', R)
    expect(run()).toEqual([2, ['test/corpus/poi.manifest.json is missing']])
    put('poi.manifest.json', M)
    expect(run('--write-baseline')[0]).toBe(1) // unexplained outcomes: no baseline is written
    expect(JSON.parse(run('--propose')[1].join('\n'))).toHaveProperty(['c.xlsx', 'class'], '')
    put('expectations.json', X)
    expect(run()).toEqual([2, ['test/corpus/baseline.json is missing; write it with pnpm corpus:baseline']])
    expect(run('--write-baseline')).toEqual([0, ['test/corpus/baseline.json: 8 outcomes written']])
    expect(readFileSync(join(root, 'test/corpus/baseline.json'), 'utf8')).toBe(`${JSON.stringify(B, null, 1)}\n`)
    expect(run()).toEqual([
      0,
      [
        'time: total 900 ms (baseline 900 ms, x1.00); peak RSS: max 90000 kB (baseline 90000 kB, x1.00)',
        'corpus gate: 8 files, passed (deferred 2, findings 1)',
      ],
    ])
    expect(JSON.parse(run('--propose')[1].join('\n'))).toEqual({})
  })
  it('fails a release while anything is deferred, and checks any report for fatal outcomes alone', () => {
    const [code, lines] = run('--release')
    expect([code, lines.at(-1)]).toEqual([1, 'corpus gate: FAILED, 2 problem(s)'])
    expect(run('--fatal-only')).toEqual([
      1,
      ['fatal: e.pptx: hang', 'fatal: f.doc: crash', 'corpus gate: FAILED, 2 problem(s)'],
    ])
    put('clean.json', report([['a.docx', 'ok']], { corpus: 'dir' }))
    expect(run('--report', join(root, 'test/corpus/clean.json'), '--fatal-only')).toEqual([
      0,
      ['corpus gate: 1 files, no INTERNAL, hang or crash'],
    ])
  })
  it('exits 2 on a wrong call', () => {
    expect(run('--bogus')).toEqual([
      2,
      [
        'usage: node scripts/corpus-gate.mjs [--report <file>] [--release | --fatal-only | --write-baseline | --propose]',
      ],
    ])
    expect(run('--release', '--fatal-only')[0]).toBe(2)
  })
  it('says how to record intended changes when outcomes differ from the baseline', () => {
    put('report.json', report([['a.docx', 'partial'], ...FILES.slice(1)]))
    expect(run()).toEqual([
      1,
      [
        'time: total 900 ms (baseline 900 ms, x1.00); peak RSS: max 90000 kB (baseline 90000 kB, x1.00)',
        'changed: a.docx: ok -> partial',
        'corpus gate: FAILED, 1 problem(s)',
        'the outcomes differ from test/corpus/baseline.json: when every change is intended, record them with pnpm corpus:baseline and review the diff',
      ],
    ])
  })
})
