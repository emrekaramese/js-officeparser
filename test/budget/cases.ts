import { DEFAULT_LIMITS, EDGE_LIMITS } from '../../src/api/limits.ts'
import type { ExtractResult } from '../../src/api/types.ts'
import { HELD } from '../../src/core/budget.ts'
import * as adv from '../helpers/adversarial.ts'
import { memoryOf, timingOf } from '../helpers/budget.ts'
import { asFailure, asSuccess } from '../helpers/common.ts'
import { MiB } from '../helpers/heap.ts'

/** The last task of Plan 15a that is done: the suites run the cases of the tasks up to it. */
export const DONE = 18

export type Preset = 'default' | 'edge'
/** What a case ends as: a status (and the limit of its OUTPUT_TRUNCATED warning), or LIMIT_EXCEEDED. */
export type Expected =
  | { readonly status: 'ok' | 'partial' | 'empty'; readonly truncatedAt?: string }
  | { readonly code: 'LIMIT_EXCEEDED'; readonly limit: string; readonly part?: string }

export interface Case {
  readonly name: string
  /** The task of Plan 15a that makes the case pass. */
  readonly task: number
  readonly build: () => Uint8Array
  /** The decompressed megabytes the reader goes through, for the time bound. */
  readonly mib: number
  readonly expect: Expected
  /** False: the gap is measured without a signal. Default true. */
  readonly signal?: boolean
  /** A tighter bound on the live memory than the suite's, in MiB. */
  readonly liveMiB?: number
  /** A tighter bound on the time than 400 ms per MiB + 2 s, in ms. */
  readonly maxMs?: number
}

/** Live memory (heap and external, after a garbage collection) a case may hold, in MiB. */
export const LIVE_MIB: Readonly<Record<Preset, number>> = { default: 416, edge: 96 }
/** The longest gap between two turns of the event loop, in ms: twice the target of the reference machine. */
export const GAP_MS: Readonly<Record<Preset, number>> = { default: 500, edge: 200 }

const cut = (truncatedAt: string): Expected => ({ status: 'partial', truncatedAt })
const over = (limit: string, part?: string): Expected =>
  part === undefined ? { code: 'LIMIT_EXCEEDED', limit } : { code: 'LIMIT_EXCEEDED', limit, part }

export const DEFAULT_CASES: readonly Case[] = [
  { name: 'xlsx-inline', task: 2, build: () => adv.inlineXlsx(150_000), mib: 60, expect: cut('maxOutputChars') },
  { name: 'docx-paras', task: 2, build: () => adv.parasDocx(1_200_000), mib: 57, expect: cut('maxBlocks') },
  { name: 'docx-deep', task: 2, build: () => adv.deepDocx(1_000_000), mib: 48, expect: cut('maxBlocks') },
  { name: 'xlsx-merges', task: 2, build: () => adv.mergesXlsx(5_000_000), mib: 115, expect: { status: 'ok' } },
  {
    name: 'docx-stored-no-signal',
    task: 3,
    build: () => adv.storedDocx(90),
    mib: 90,
    signal: false,
    expect: cut('maxOutputChars'),
  },
  { name: 'xlsx-dense', task: 7, build: () => adv.denseXlsx(490_000), mib: 75, expect: { status: 'ok' } },
  { name: 'xlsb-dense', task: 7, build: () => adv.denseXlsb(490_000), mib: 75, expect: { status: 'ok' } },
  {
    name: 'xlsx-sst',
    task: 10,
    build: () => adv.sstXlsx(7_400_000),
    mib: 120,
    expect: over('maxHeldBytes', 'xl/sharedStrings.xml'),
  },
  {
    name: 'xlsb-sst',
    task: 10,
    build: () => adv.sstXlsb(13_981_013),
    mib: 120,
    expect: over('maxHeldBytes', 'xl/sharedStrings.bin'),
  },
  // Shared strings up to nine tenths of the budget beside a dense sheet.
  {
    name: 'xlsx-mix',
    task: 10,
    build: () => adv.sstXlsx(Math.floor((0.9 * DEFAULT_LIMITS.maxHeldBytes) / (HELD.sharedString + 2)), 490_000),
    mib: 105,
    expect: { status: 'ok' },
  },
  {
    name: 'xlsx-xf',
    task: 11,
    build: () => adv.xfXlsx(21_000_000),
    mib: 100,
    expect: over('maxHeldBytes', 'xl/styles.xml'),
  },
  {
    name: 'xlsb-xf',
    task: 11,
    build: () => adv.xfXlsb(20_971_520),
    mib: 120,
    expect: over('maxHeldBytes', 'xl/styles.bin'),
  },
  {
    name: 'pptx-smartart',
    task: 12,
    build: () => adv.smartArtPptx(1_900_000),
    mib: 124,
    expect: over('maxHeldBytes', 'ppt/diagrams/data1.xml'),
  },
  {
    name: 'docx-styles',
    task: 13,
    build: () => adv.stylesDocx(2_500_000),
    mib: 118,
    expect: over('maxHeldBytes', 'word/styles.xml'),
  },
  {
    name: 'docx-numbering',
    task: 13,
    build: () => adv.numberingDocx(2_000_000),
    mib: 115,
    expect: over('maxHeldBytes', 'word/numbering.xml'),
  },
  {
    name: 'docx-mix',
    task: 13,
    build: () => adv.mixDocx(Math.floor((0.9 * DEFAULT_LIMITS.maxHeldBytes) / HELD.wordStyle), 1_000_000),
    mib: 57,
    expect: cut('maxBlocks'),
  },
  {
    name: 'docx-attr',
    task: 14,
    build: () => adv.attrDocx(120 * MiB),
    mib: 120,
    expect: over('maxHeldBytes', 'word/document.xml'),
  },
  {
    name: 'docx-content-types',
    task: 15,
    build: () => adv.contentTypesDocx(2_400_000),
    mib: 125,
    liveMiB: 32,
    expect: { status: 'ok' },
  },
  { name: 'xlsx-rows1', task: 18, build: () => adv.rowsXlsx(5, 1_048_576), mib: 52, expect: cut('maxRows') },
  // Plan 16 (review of tasks 4-5): the merges of rows that keep two columns 16,383 apart, once pointers for each column.
  { name: 'xlsx-wide-merges', task: 18, build: () => adv.wideMergesXlsx(120_000), mib: 8, expect: { status: 'ok' } },
]

export const EDGE_CASES: readonly Case[] = [
  { name: 'xlsx-dense-edge', task: 2, build: () => adv.denseXlsx(104_000), mib: 16, expect: cut('maxCells') },
  { name: 'docx-paras', task: 2, build: () => adv.parasDocx(1_200_000), mib: 5, expect: cut('maxBlocks') },
  { name: 'docx-deep', task: 2, build: () => adv.deepDocx(1_000_000), mib: 5, expect: cut('maxBlocks') },
  { name: 'docx-stored', task: 2, build: () => adv.storedDocx(20), mib: 1, expect: over('maxInputBytes') },
  {
    name: 'xlsx-sst-edge',
    task: 10,
    build: () => adv.sstXlsx(900_000),
    mib: 16,
    expect: over('maxHeldBytes', 'xl/sharedStrings.xml'),
  },
  {
    name: 'xlsx-mix-edge',
    task: 10,
    build: () => adv.sstXlsx(Math.floor((0.9 * EDGE_LIMITS.maxHeldBytes) / (HELD.sharedString + 2)), 100_000),
    mib: 20,
    expect: cut('maxCells'),
  },
  {
    name: 'pptx-smartart-edge',
    task: 12,
    build: () => adv.smartArtPptx(240_000),
    mib: 16,
    expect: over('maxHeldBytes', 'ppt/diagrams/data1.xml'),
  },
  {
    name: 'docx-styles-edge',
    task: 13,
    build: () => adv.stylesDocx(330_000),
    mib: 16,
    expect: over('maxHeldBytes', 'word/styles.xml'),
  },
  {
    name: 'docx-numbering-edge',
    task: 13,
    build: () => adv.numberingDocx(280_000),
    mib: 16,
    expect: over('maxHeldBytes', 'word/numbering.xml'),
  },
  {
    name: 'docx-attr-edge',
    task: 14,
    build: () => adv.attrDocx(15 * MiB),
    mib: 16,
    expect: over('maxHeldBytes', 'word/document.xml'),
  },
  {
    name: 'docx-content-types-edge',
    task: 15,
    build: () => adv.contentTypesDocx(290_000),
    mib: 16,
    liveMiB: 16,
    expect: { status: 'ok' },
  },
  {
    name: 'xlsx-dense',
    task: 16,
    build: () => adv.denseXlsx(490_000),
    mib: 1,
    maxMs: 500,
    expect: over('maxEntryBytes', 'xl/worksheets/sheet1.xml'),
  },
  { name: 'xlsx-rows1-edge', task: 18, build: () => adv.rowsXlsx(3, 600_000), mib: 16, expect: cut('maxRows') },
  {
    name: 'xlsx-wide-merges-edge',
    task: 18,
    build: () => adv.wideMergesXlsx(60_000),
    mib: 4,
    expect: { status: 'ok' },
  },
]

export function expectResult(r: ExtractResult, expected: Expected): void {
  if ('code' in expected) {
    const { code, limit, part } = expected
    expect(asFailure(r).error).toMatchObject(part === undefined ? { code, limit } : { code, limit, part })
    return
  }
  const ok = asSuccess(r)
  expect(ok.status).toBe(expected.status)
  expect(ok.warnings.find((w) => w.code === 'OUTPUT_TRUNCATED')?.limit).toBe(expected.truncatedAt)
}

const maxMs = (c: Case): number => c.maxMs ?? 400 * c.mib + 2000

export async function runCase(c: Case, preset: Preset): Promise<void> {
  const bytes = c.build()
  const options = preset === 'edge' ? { limits: EDGE_LIMITS } : {}
  const memory = await memoryOf(bytes, options)
  expectResult(memory.r, c.expect)
  const live = (c.liveMiB ?? LIVE_MIB[preset]) * MiB
  expect(memory.held, 'held').toBeLessThanOrEqual(live)
  expect(memory.peak, 'peak').toBeLessThanOrEqual(live)
  // The best of three runs: a shared machine adds pauses the reader does not make.
  let gap = Number.POSITIVE_INFINITY
  let ms = Number.POSITIVE_INFINITY
  for (let i = 0; i < 3 && (gap > GAP_MS[preset] || ms > maxMs(c)); i++) {
    const t = await timingOf(bytes, options, c.signal !== false)
    expectResult(t.r, c.expect)
    gap = Math.min(gap, t.maxGapMs)
    ms = Math.min(ms, t.ms)
  }
  expect(gap, 'longest gap, ms').toBeLessThanOrEqual(GAP_MS[preset])
  expect(ms, 'time, ms').toBeLessThanOrEqual(maxMs(c))
}
