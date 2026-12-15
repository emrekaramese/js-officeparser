// The adversarial set of Plan 5 (roadmap §8.2, XLSB row; spec §9), through the root entry point, which reads XLSB
// natively since 2.4.0.
import { extract } from '../../src/index.ts'
import { asSuccess, concat } from '../helpers/common.ts'
import { heldWhileReading, MiB } from '../helpers/heap.ts'
import {
  brt,
  buildXlsb,
  cellSt,
  expectParity,
  firstTable,
  join,
  rec,
  rowHdr,
  type XlsbSpec,
  type XSheet,
} from '../helpers/xlsb.ts'

const raw = (...n: number[]) => Uint8Array.of(...n)
/** A workbook whose workbook.bin is BrtBeginBook, `records`, BrtEndBook: no sheet list. */
const wbWith = (...records: Uint8Array[]) =>
  buildXlsb({ sheets: [], extra: { 'xl/workbook.bin': concat(rec(131), ...records, rec(132)) } })
/** Sheet 'S2', sound: A1 'b'. */
const S2: XSheet = { name: 'S2', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'b' }] }] }
/** A sheet part whose SheetData holds only `data`, followed by `after` (BrtBeginSheet … BrtEndSheet). */
const sheetPart = (data: readonly Uint8Array[], after: readonly Uint8Array[] = []) =>
  concat(rec(129), rec(145), ...data, rec(146), ...after, rec(130))
/** Two sheets: 'S', whose SheetData holds only `records`, and 'S2' (A1 'b'). */
const sheetWith = (...records: Uint8Array[]) => buildXlsb({ sheets: [{ name: 'S', bin: sheetPart(records) }, S2] })
const corrupt = (message: string, part = 'xl/workbook.bin') => ({
  status: 'error',
  format: 'xlsb',
  inputFormat: 'xlsb',
  error: { code: 'CORRUPT', message, part },
})
const SKIPPED = 'The part could not be read and was skipped: '

it('a record type longer than 2 bytes', async () =>
  expect(await extract(wbWith(raw(0x80, 0x80, 0x01, 0x00)))).toMatchObject(
    corrupt('A BIFF12 record type is longer than 2 bytes'),
  ))

it('a record size longer than 4 bytes, in the workbook and in a sheet', async () => {
  expect(await extract(wbWith(raw(0x01, 0x80, 0x80, 0x80, 0x80, 0x01)))).toMatchObject(
    corrupt('A BIFF12 record size is longer than 4 bytes'),
  )
  const r = asSuccess(await extract(sheetWith(raw(0x01, 0x80, 0x80, 0x80, 0x80, 0x01))))
  expect(r).toMatchObject({
    status: 'partial',
    text: 'S2\n\nb',
    warnings: [{ code: 'PART_SKIPPED', part: 'xl/worksheets/sheet1.bin' }],
  })
})

it('a record that runs past the end of the part', async () =>
  expect(await extract(wbWith(raw(0x01, 100, 1, 2, 3)))).toMatchObject(
    corrupt('A BIFF12 record runs past the end of the part'),
  ))

it('cch × 2 beyond the record: the sheet is skipped, the string table fails the document', async () => {
  const r = asSuccess(await extract(sheetWith(rowHdr(0), rec(6, brt.u32(0), brt.u32(0), brt.u32(0x7fffffff)))))
  expect(r.warnings).toEqual([
    expect.objectContaining({
      code: 'PART_SKIPPED',
      part: 'xl/worksheets/sheet1.bin',
      message: `${SKIPPED}A BIFF12 string runs past the end of its record`,
    }),
  ])
  expect([r.status, r.text]).toEqual(['partial', 'S2\n\nb'])
  // BrtBeginSst, then a BrtSSTItem whose RichStr (flags 0) declares 0x40000000 characters in a 5-byte record.
  const sst = concat(rec(159, brt.u32(1), brt.u32(1)), rec(19, brt.u8(0), brt.u32(0x40000000)), rec(160))
  expect(await extract(buildXlsb({ sst: ['x'], sheets: [S2], extra: { 'xl/sharedStrings.bin': sst } }))).toMatchObject(
    corrupt('A BIFF12 string runs past the end of its record', 'xl/sharedStrings.bin'),
  )
})

it('mismatched begin and end records, and AC depth', async () => {
  expect(await extract(wbWith(rec(38)))).toMatchObject(corrupt('A BIFF12 AC block end has no matching begin'))
  expect(await extract(wbWith(rec(37)))).toMatchObject(corrupt('The part ends inside a BIFF12 AC block'))
  expect(await extract(wbWith(rec(144)))).toMatchObject(corrupt('A BIFF12 end record has no matching begin record'))
  const deep = wbWith(...Array(600).fill(rec(37)), ...Array(600).fill(rec(38)))
  expect(await extract(deep)).toMatchObject({
    status: 'error',
    error: { code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth', part: 'xl/workbook.bin' },
  })
  expect((await extract(deep, { limits: { maxXmlDepth: 600 } })).status).toBe('empty')
})

it('records inside AC blocks are skipped', async () => {
  // The cell inside the block gives nothing and does not move the column: the short cell after the block (BrtShortSt,
  // the column after the cell record before it) lands in B, next to A1.
  const r = asSuccess(
    await extract(
      sheetWith(
        rowHdr(0),
        cellSt(0, 'görünür'),
        rec(37),
        cellSt(1, 'gizli AC'),
        rec(38),
        rec(17, brt.u32(0), brt.wide('sonra')),
      ),
    ),
  )
  expect([r.status, r.warnings, firstTable(r).rows, firstTable(r).columnNumbers]).toEqual([
    'ok',
    [],
    [['görünür', 'sonra']],
    [1, 2],
  ])
  expect(r.text).toBe('S\n\ngörünür | sonra\n\nS2\n\nb')
  expect(r.text).not.toContain('gizli AC')
})

it('RK bit patterns that are not finite write no cell', async () => {
  const r = asSuccess(
    await extract(
      sheetWith(
        rowHdr(0),
        cellSt(0, 'a'),
        rec(2, brt.u32(1), brt.u32(0), brt.u32(0x7ff00000)),
        rec(13, brt.u32(0), brt.u32(0x7ff80001)),
      ),
    ),
  )
  expect([r.status, firstTable(r).rows]).toEqual(['ok', [['a']]])
  expect(r.text).not.toMatch(/Infinity|NaN/)
})

it('a far cell: A1 and XFD1048576', async () => {
  const b = sheetWith(rowHdr(0), cellSt(0, 'a'), rowHdr(1048575), cellSt(16383, 'z'))
  const r = asSuccess(await extract(b))
  const t = firstTable(r) // sheet 'S' comes first
  expect([
    r.status,
    t.rowNumbers,
    t.columnNumbers?.[0],
    t.columnNumbers?.at(-1),
    t.rows[0]?.[0],
    t.rows.at(-1)?.at(-1),
  ]).toEqual(['ok', [1, 1048576], 1, 16384, 'a', 'z'])
  const cut = asSuccess(await extract(b, { limits: { maxCells: 1 } }))
  expect(cut.status).toBe('partial')
  expect(cut.warnings).toContainEqual(expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' }))
})

it('a shared string index past the table', async () => {
  // B1 names entry 0xFFFFFFFF of a one-entry table: no cell, as XLSX's t="s" v="4294967295", with a warning.
  const spec: XlsbSpec = {
    sst: ['a'],
    sheets: [
      {
        name: 'S',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'isst', v: 0 },
              { c: 2, t: 'isst', v: 0xffffffff },
            ],
          },
        ],
      },
      S2,
    ],
  }
  const r = asSuccess(await extract(buildXlsb(spec)))
  expect([r.status, r.warnings.map((w) => [w.code, w.kind, w.part, w.count]), r.text, firstTable(r).rows]).toEqual([
    'partial',
    [['CONTENT_SKIPPED', 'shared-string', 'xl/worksheets/sheet1.bin', 1]],
    'S\n\na\n\nS2\n\nb',
    [['a']],
  ])
  await expectParity(spec)
})

it('declared counts and huge merges are not trusted', async () => {
  // Counts of 0xFFFFFFFF in BrtBeginSst (cstTotal, cstUnique), BrtBeginFmts, BrtBeginCellXfs and BrtBeginMergeCells,
  // each before one item: nothing is allocated by them, and each block is read as it is.
  const n = brt.u32(0xffffffff)
  const sst = concat(rec(159, n, n), rec(19, brt.u8(0), brt.wide('x')), rec(160))
  const styles = concat(
    rec(278),
    rec(615, n),
    rec(44, brt.u16(164), brt.wide('0.0%')),
    rec(616),
    rec(617, n),
    rec(47, brt.u16(0), brt.u16(164), new Uint8Array(12)),
    rec(618),
    rec(279),
  )
  const counted = buildXlsb({
    sst: ['?'],
    xfs: [0],
    sheets: [
      {
        name: 'S',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'isst', v: 0 },
              { c: 2, t: 'real', v: 0.25 },
            ],
          },
        ],
      },
    ],
    extra: { 'xl/sharedStrings.bin': sst, 'xl/styles.bin': styles },
  })
  const r = asSuccess(await extract(counted))
  expect([r.status, r.warnings, firstTable(r).rows]).toEqual(['ok', [], [['x', 0.25]]])
  expect(firstTable(r).text).toBe('x | 25.0%')

  // A BrtMergeCell with rwLast and colLast 0xFFFFFFFF is past the sheet: ignored, as XLSX's parseRef ignores a ref
  // outside it (decision 38). A merge applied empties every cell of its range but the top-left one, as A1:B1 does.
  const merged = (rwFirst: number, rwLast: number, colFirst: number, colLast: number) =>
    buildXlsb({
      sheets: [
        {
          name: 'S',
          bin: sheetPart(
            [rowHdr(0), cellSt(0, 'a'), cellSt(1, 'c')],
            [rec(177, n), rec(176, brt.u32(rwFirst), brt.u32(rwLast), brt.u32(colFirst), brt.u32(colLast)), rec(178)],
          ),
        },
      ],
    })
  const huge = asSuccess(await extract(merged(0, 0xffffffff, 0, 0xffffffff)))
  expect([huge.status, huge.warnings, firstTable(huge).rows[0]?.[0], firstTable(huge).rows]).toEqual([
    'ok',
    [],
    'a',
    [['a', 'c']],
  ])
  expect(firstTable(asSuccess(await extract(merged(0, 0, 0, 1)))).rows).toEqual([['a']])
})

describe('a large XLSB sheet is read with memory proportional to the output (Plan 3 X6 for XLSB)', () => {
  // 200,000 rows of a shared string, two numbers, a date and an inline string, as in X6: about 24 MB of records.
  const bigSheet = (rows: number) => {
    const out: Uint8Array[] = [rec(145)]
    for (let i = 1; i <= rows; i++)
      out.push(
        rowHdr(i - 1),
        rec(7, brt.u32(0), brt.u32(0), brt.u32(i % 1000)),
        rec(2, brt.u32(1), brt.u32(0), brt.u32((i << 2) | 2)),
        rec(5, brt.u32(2), brt.u32(0), brt.f64(i / 7)),
        rec(5, brt.u32(3), brt.u32(1), brt.f64(45000 + (i % 3000))),
        rec(6, brt.u32(4), brt.u32(0), brt.wide(`satır ${i}`)),
      )
    out.push(rec(146))
    // join, not concat: 1.2 million records are too many to spread into a call.
    return join(out)
  }
  // Built on first use, so that running another test of the file does not build and compress 24 MB.
  let cached: Uint8Array | undefined
  const bytes = (): Uint8Array =>
    (cached ??= buildXlsb({
      xfs: [0, 14],
      sst: Array.from({ length: 1000 }, (_, k) => `metin ${k}`),
      sheets: [{ name: 'Büyük', bin: bigSheet(200_000) }],
    }))
  // As in X6: heldWhileReading gets the archive already built, and `held` is sampled at every 64th check of the signal
  // (one per chunk and per 1,024 records); the check count keeps a reader that rarely checks from passing with
  // held ≈ 0.

  it('under the default limits: held under three times what the result keeps, plus 32 MiB', {
    timeout: 60_000,
  }, async () => {
    const { held, kept, checks, r } = await heldWhileReading(bytes())
    expect([r.status, firstTable(r).rows.length, firstTable(r).rows[199_999]?.[4]]).toEqual([
      'ok',
      200_000,
      'satır 200000',
    ])
    expect(checks).toBeGreaterThan(64 * 10)
    expect(held).toBeLessThan(3 * kept + 32 * MiB)
  })

  it('with maxCells 50,000: held under 16 MiB, cut at a row', { timeout: 60_000 }, async () => {
    const { held, checks, r } = await heldWhileReading(bytes(), { limits: { maxCells: 50_000 } })
    expect([r.status, firstTable(r).rows.length, firstTable(r).source]).toMatchObject([
      'partial',
      10_000,
      { lastRow: 10_000 },
    ])
    expect(checks).toBeGreaterThan(64 * 10)
    expect(held).toBeLessThan(16 * MiB)
  })
})
