// Fuzzing of the XLSX reader (roadmap §9.5, spec §9): workbooks generated as structures, so that most runs reach the
// sheet reader; the number-format helpers; and archives mutated at their ZIP structure (zipLayout).
import fc from 'fast-check'
import type { TableBlock } from '../../src/api/types.ts'
import { classifyNumFmt, numberText, serialToIso } from '../../src/formats/sheet/numfmt.ts'
import { extract } from '../../src/index.ts'
import { buildXlsx, type CellInput, type XlsxSpec } from '../helpers/xlsx.ts'
import { check, FUZZ, zipLayout } from './_check.ts'

const word = fc.stringMatching(/^[a-zA-Z0-9 çğıöşü]{0,8}$/)
const cell: fc.Arbitrary<CellInput> = fc.oneof(
  word,
  fc.double({ noNaN: true, noDefaultInfinity: true }),
  fc.boolean(),
  fc.constant(null),
  word.map((v) => ({ t: 'inlineStr', is: `<t xml:space="preserve">${v}</t>` })),
  fc.record({ t: fc.constantFrom('str', 'e', 'd', 'b', 'zz'), v: word }),
  fc.constant({ f: '1+1' }),
  fc.record({ v: fc.integer({ min: 0, max: 3_000_000 }).map(String), s: fc.integer({ min: 0, max: 4 }) }),
)
const sheet = fc.record({
  name: word,
  state: fc.constantFrom('visible' as const, 'hidden' as const, 'veryHidden' as const),
  rows: fc.array(
    // requiredKeys: r and hidden are left out rather than set to undefined (exactOptionalPropertyTypes).
    fc.record(
      {
        r: fc.integer({ min: 1, max: 1_048_576 }),
        hidden: fc.constant('1' as const),
        cells: fc.array(cell, { maxLength: 6 }),
      },
      { requiredKeys: ['cells'] },
    ),
    { maxLength: 8 },
  ),
  cols: fc.array(
    fc.record({
      min: fc.integer({ min: 1, max: 8 }),
      max: fc.integer({ min: 1, max: 16384 }),
      hidden: fc.constant('1' as const),
    }),
    { maxLength: 2 },
  ),
  merges: fc.array(fc.constantFrom('A1:B2', 'B2:A1', 'A1:XFD1048576', 'C3', 'Z1:A9', 'A1:A1'), { maxLength: 3 }),
})
const book: fc.Arbitrary<XlsxSpec> = fc.record({
  sheets: fc.array(sheet, { minLength: 1, maxLength: 3 }),
  date1904: fc.constantFrom('0' as const, '1' as const),
  styles: fc.constant({
    numFmts: [
      [164, 'yyyy-mm-dd'],
      [165, '0.0%'],
      [166, '[h]:mm'],
    ] as Array<[number, string]>,
    xfs: [0, 14, 164, 165, 166],
  }),
})

it('structured workbooks: never throws; every table is rectangular with ascending row and column numbers', async () => {
  let runs = 0
  let withTable = 0
  await fc.assert(
    fc.asyncProperty(book, async (spec) => {
      const bytes = buildXlsx(spec)
      await check(bytes)
      const r = await extract(bytes, { include: { hidden: true } })
      expect(r.status).not.toBe('error')
      if (r.status === 'error') return
      runs++
      const tables = r.blocks.filter((b): b is TableBlock => b.kind === 'table')
      if (tables.length > 0) withTable++
      for (const t of tables) {
        expect(t.rows.length).toBe(t.rowNumbers?.length)
        for (const row of t.rows) expect(row.length).toBe(t.columnNumbers?.length)
        for (const list of [t.rowNumbers ?? [], t.columnNumbers ?? []])
          for (let i = 1; i < list.length; i++) expect(list[i]).toBeGreaterThan(list[i - 1] as number)
      }
      expect(r.text).toBe(r.blocks.map((b) => b.text).join('\n\n'))
    }),
    FUZZ,
  )
  expect(withTable / runs).toBeGreaterThanOrEqual(0.3)
})

it('number formats: classification and dates stay in range; number text round-trips to 15 digits', () => {
  fc.assert(
    fc.property(
      fc.integer({ min: 0, max: 1000 }),
      fc.option(fc.string({ maxLength: 40 }), { nil: undefined }),
      (id, code) => {
        const f = classifyNumFmt(id, code)
        expect(['number', 'percent', 'date', 'time', 'duration']).toContain(f.kind)
        expect(f.decimals >= 0 && f.decimals <= 30 && Number.isInteger(f.decimals)).toBe(true)
      },
    ),
    { ...FUZZ, numRuns: Math.max(1000, FUZZ.numRuns) },
  )
  fc.assert(
    fc.property(fc.double(), fc.boolean(), fc.constantFrom('date' as const, 'time' as const), (n, date1904, kind) => {
      const s = serialToIso(n, date1904, kind)
      if (s !== undefined)
        expect(s).toMatch(kind === 'time' ? /^\d{2}:\d{2}:\d{2}$/ : /^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}:\d{2})?$/)
    }),
    { ...FUZZ, numRuns: Math.max(1000, FUZZ.numRuns) },
  )
  fc.assert(
    fc.property(fc.double({ noNaN: true, noDefaultInfinity: true }), (n) => {
      const back = Number(numberText(n))
      expect(n === 0 ? back === 0 : Math.abs(back - n) <= Math.abs(n) * 1e-14).toBe(true)
    }),
    { ...FUZZ, numRuns: Math.max(1000, FUZZ.numRuns) },
  )
})

it('A4: never throws, hangs or escapes limits on mutated workbooks', async () => {
  const base = buildXlsx({
    styles: { xfs: [0, 14] },
    sheets: [
      {
        name: 'S',
        rows: [
          ['a', 1, { v: '45306', s: 1 }],
          [{ t: 'inlineStr', is: '<t>b</t>' }, { f: 'X()' }],
        ],
        merges: ['A1:B1'],
      },
    ],
  })
  const { fields, data } = zipLayout(base)
  const inData = fc.constantFrom(...data).chain(([start, end]) => fc.integer({ min: start, max: end - 1 }))
  const offset = fc.oneof(
    { weight: 3, arbitrary: fc.constantFrom(...fields) },
    { weight: 2, arbitrary: inData },
    { weight: 1, arbitrary: fc.nat(base.length - 1) },
  )
  await fc.assert(
    fc.asyncProperty(
      fc.array(fc.tuple(offset, fc.integer({ min: 0, max: 255 })), { minLength: 1, maxLength: 20 }),
      async (flips) => {
        const b = base.slice()
        for (const [i, v] of flips) b[i] = v
        await check(b)
      },
    ),
    FUZZ,
  )
})
