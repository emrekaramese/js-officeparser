// Fuzzing of the XLSB reader (roadmap §9.5, spec §9), structure-aware: the records of one part of a sound workbook are
// mutated where recordLayout puts their headers, payloads and boundaries, so that most runs get past the record
// reader to the readers of the workbook, the strings, the styles and above all the sheet.
import fc from 'fast-check'
import { concat } from '../helpers/common.ts'
import {
  buildXlsb,
  cellSt,
  rec,
  recordLayout,
  rowHdr,
  sheetBin,
  type XlsbSpec,
  type XSheet,
  xlsbFiles,
} from '../helpers/xlsb.ts'
import { check, FUZZ } from './_check.ts'

/** Every cell type in its long record, and the types that have one in their short record. */
const SHEET: XSheet = {
  name: 'S',
  hiddenCols: [[3, 3]],
  merges: [[4, 1, 4, 2]],
  rows: [
    {
      r: 1,
      cells: [
        { c: 1, t: 'blank' },
        { c: 2, t: 'rk', v: 42 },
        { c: 3, t: 'error', v: 0x07 },
        { c: 4, t: 'bool', v: 1 },
        { c: 5, t: 'real', v: 0.25, s: 2 },
        { c: 6, t: 'st', v: 'metin' },
        { c: 7, t: 'isst', v: 1 },
        { c: 8, t: 'fmlaString', v: 'formül' },
        { c: 9, t: 'fmlaNum', v: 45306, s: 1 },
        { c: 10, t: 'fmlaBool', v: 0 },
        { c: 11, t: 'fmlaError', v: 0x2a },
        { c: 12, t: 'rstring', v: 'zengin' },
      ],
    },
    { r: 2, hidden: true, cells: [{ c: 1, t: 'st', v: 'gizli satır' }] },
    {
      r: 3,
      short: true,
      cells: [
        { c: 1, t: 'blank' },
        { c: 2, t: 'rk', v: -7 },
        { c: 3, t: 'error', v: 0x0f },
        { c: 4, t: 'bool', v: 0 },
        { c: 5, t: 'real', v: 3.5 },
        { c: 6, t: 'st', v: 'kısa' },
        { c: 7, t: 'isst', v: 0 },
      ],
    },
    {
      r: 4,
      cells: [
        { c: 1, t: 'st', v: 'birleşik' },
        { c: 2, t: 'st', v: 'altında' },
      ],
    },
  ],
}

/** SHEET's part with an AC block (a row and a cell that never reach the sheet reader) right after BrtBeginSheetData. */
const sheetPart = (): Uint8Array => {
  const bin = sheetBin(SHEET)
  const { headers } = recordLayout(bin)
  // BrtBeginSheetData (145) is written as 0x91 0x01 and an empty payload.
  const at = headers.find((h) => bin[h] === 0x91 && bin[h + 1] === 0x01 && bin[h + 2] === 0x00)
  if (at === undefined) throw new Error('No BrtBeginSheetData in the sheet part')
  const ac = concat(rec(37), rowHdr(9), cellSt(0, 'AC içi'), rec(38))
  return concat(bin.subarray(0, at + 3), ac, bin.subarray(at + 3))
}

const SPEC: XlsbSpec = {
  sst: ['paylaşılan', 'ikinci'],
  numFmts: [[164, '0.0%']],
  xfs: [0, 14, 164],
  sheets: [{ ...SHEET, bin: sheetPart() }],
}
const FILES = xlsbFiles(SPEC)

/** The parts mutated: the sheet three times as often as each other part. */
const SHEET_PART = 'xl/worksheets/sheet1.bin'
const TARGETS = [SHEET_PART, SHEET_PART, SHEET_PART, 'xl/workbook.bin', 'xl/sharedStrings.bin', 'xl/styles.bin']
/** The record types the readers know and the AC block's: an inserted record has one of them half the time. */
const KNOWN = [...Array.from({ length: 20 }, (_, i) => i), 37, 38, 60, 62, 145, 146, 176, 550]

type Mutation =
  | { readonly kind: 'set'; readonly at: number; readonly value: number }
  | { readonly kind: 'insert'; readonly at: number; readonly record: Uint8Array }
  | { readonly kind: 'cut'; readonly at: number }

/** The mutations of the part `bytes`, by where its records lie. */
function mutationOf(bytes: Uint8Array): fc.Arbitrary<Mutation> {
  const { headers, payloads } = recordLayout(bytes)
  const headerBytes = headers.flatMap((h, k) =>
    Array.from({ length: (payloads[k] as [number, number])[0] - h }, (_, i) => h + i),
  )
  const payloadBytes = payloads.flatMap(([start, end]) => Array.from({ length: end - start }, (_, i) => start + i))
  const byte = fc.integer({ min: 0, max: 255 })
  const type = fc.oneof(fc.constantFrom(...KNOWN), fc.integer({ min: 0, max: 2 ** 14 - 1 }))
  const record = fc.tuple(type, fc.uint8Array({ maxLength: 64 })).map(([t, payload]) => rec(t, payload))
  return fc.oneof(
    { weight: 3, arbitrary: fc.record({ kind: fc.constant('set'), at: fc.constantFrom(...headerBytes), value: byte }) },
    {
      weight: 3,
      arbitrary: fc.record({ kind: fc.constant('set'), at: fc.constantFrom(...payloadBytes), value: byte }),
    },
    {
      weight: 2,
      arbitrary: fc.record({ kind: fc.constant('insert'), at: fc.constantFrom(...headers, bytes.length), record }),
    },
    { weight: 1, arbitrary: fc.record({ kind: fc.constant('cut'), at: fc.nat(bytes.length - 1) }) },
  ) as fc.Arbitrary<Mutation>
}

/**
 * `bytes` mutated: the bytes set first, at the offsets of `bytes`; then the records inserted, from the last boundary
 * back, so that each lands where its boundary was; then the cut, at most at the end.
 */
function mutate(bytes: Uint8Array, mutations: readonly Mutation[]): Uint8Array {
  let b: Uint8Array = bytes.slice()
  for (const m of mutations) if (m.kind === 'set') b[m.at] = m.value
  const inserts = mutations.flatMap((m) => (m.kind === 'insert' ? [m] : [])).sort((x, y) => y.at - x.at)
  for (const m of inserts) b = concat(b.subarray(0, m.at), m.record, b.subarray(m.at))
  for (const m of mutations) if (m.kind === 'cut') b = b.subarray(0, m.at)
  return b
}

const MUTATIONS = Object.fromEntries(
  [...new Set(TARGETS)].map((part) => [part, mutationOf(FILES[part] as Uint8Array)]),
) as Record<string, fc.Arbitrary<Mutation>>

it('A4: never throws, hangs or escapes limits on workbooks whose records are mutated', async () => {
  // The workbook before any mutation: every sheet record but those of the AC block is read.
  const base = await check(buildXlsb({ ...SPEC, level: 0 }))
  expect([base.status, base.text.includes('metin'), base.text.includes('AC içi')]).toEqual(['ok', true, false])
  let sheetRuns = 0
  let reached = 0
  const run = fc
    .constantFrom(...TARGETS)
    .chain((part) =>
      fc.tuple(fc.constant(part), fc.array(MUTATIONS[part] as fc.Arbitrary<Mutation>, { minLength: 1, maxLength: 2 })),
    )
  await fc.assert(
    fc.asyncProperty(run, async ([part, mutations]) => {
      const b = buildXlsb({ ...SPEC, level: 0, extra: { [part]: mutate(FILES[part] as Uint8Array, mutations) } })
      const r = await check(b)
      if (part !== SHEET_PART) return
      sheetRuns++
      if (
        r.status !== 'error' &&
        r.blocks.some((x) => x.kind === 'table' && x.source.format === 'xlsx' && x.source.sheet === 'S')
      )
        reached++
    }),
    FUZZ,
  )
  // At least 30% of the mutated sheets are still read: the runs test the sheet reader, not only the record reader.
  expect(reached / sheetRuns).toBeGreaterThanOrEqual(0.3)
})
