import { describe, expect, it } from 'vitest'
import { ResultBuilder } from '../../../src/core/result.ts'
import { SheetBuilder } from '../../../src/formats/sheet/builder.ts'
import { serialToIso } from '../../../src/formats/sheet/numfmt.ts'
import { readSheet } from '../../../src/formats/xlsb/sheet.ts'
import { GENERAL_STYLES } from '../../../src/formats/xlsb/styles.ts'
import { detectFormat, extract, extractText } from '../../../src/index.ts'
import { asSuccess, concat, minimalXlsb, tt } from '../../helpers/common.ts'
import { CORE } from '../../helpers/pptx.ts'
import {
  brt,
  buildXlsb,
  cellSt,
  expectParity,
  firstTable,
  pkgOf,
  readXlsbFile,
  rec,
  rowHdr,
  type XlsbSpec,
} from '../../helpers/xlsb.ts'

const t = firstTable
const date = (n: number, d1904 = false) => serialToIso(n, d1904, 'date')
const one = (bin: Uint8Array) => buildXlsb({ sheets: [{ name: 'S', bin }] })
const ALL: XlsbSpec = {
  sst: ['paylaşılan', 'ikinci'],
  numFmts: [[164, 'yyyy-mm-dd']],
  xfs: [0, 14, 10, 164],
  core: CORE('Kitap', 'Yazar'),
  sheets: [
    {
      name: 'Sayfa1',
      rows: [
        {
          r: 1,
          cells: [
            { c: 1, t: 'isst', v: 0 },
            { c: 2, t: 'st', v: '  boşluklu  ' },
            { c: 3, t: 'rk', v: 5 },
            { c: 4, t: 'real', v: 1.5 },
            { c: 5, t: 'bool', v: 1 },
            { c: 6, t: 'error', v: 0x07 },
            { c: 7, t: 'rstring', v: 'zengin' },
            { c: 8, t: 'blank' },
          ],
        },
        {
          r: 2,
          cells: [
            { c: 1, t: 'fmlaString', v: 'formül' },
            { c: 2, t: 'fmlaNum', v: 2 },
            { c: 3, t: 'fmlaBool', v: 0 },
            { c: 4, t: 'fmlaError', v: 0x2a },
          ],
        },
        {
          r: 3,
          cells: [
            { c: 1, t: 'real', v: 45000, s: 1 },
            { c: 2, t: 'real', v: 0.1234, s: 2 },
            { c: 3, t: 'real', v: 1, s: 3 },
          ],
        },
        {
          r: 4,
          short: true,
          cells: [
            { c: 1, t: 'isst', v: 1 },
            { c: 2, t: 'rk', v: -7 },
            { c: 3, t: 'real', v: -0.5 },
            { c: 4, t: 'st', v: 'kısa' },
            { c: 5, t: 'bool', v: 0 },
            { c: 6, t: 'error', v: 0x0f },
            { c: 7, t: 'blank' },
          ],
        },
        // =IF(…;"";…) caches ''
        {
          r: 5,
          cells: [
            { c: 1, t: 'st', v: 'x' },
            { c: 2, t: 'fmlaString', v: '' },
            { c: 3, t: 'fmlaNum', v: 0 },
          ],
        },
      ],
    },
  ],
}

it('reads every long and short cell record', async () => {
  const r = asSuccess(await readXlsbFile(buildXlsb(ALL)))
  expect(r).toMatchObject({
    status: 'ok',
    format: 'xlsx',
    inputFormat: 'xlsb',
    stats: { sheets: 1 },
    metadata: { title: 'Kitap', author: 'Yazar' },
  })
  expect(t(r).rows).toEqual([
    ['paylaşılan', '  boşluklu  ', 5, 1.5, true, '#DIV/0!', 'zengin'],
    ['formül', 2, false, '#N/A', null, null, null],
    [date(45000), 0.1234, date(1), null, null, null, null],
    ['ikinci', -7, -0.5, 'kısa', false, '#VALUE!', null],
    ['x', null, 0, null, null, null, null],
  ])
  expect(date(45000)).toBe('2023-03-15')
  expect([t(r).rowNumbers, t(r).columnNumbers]).toEqual([
    [1, 2, 3, 4, 5],
    [1, 2, 3, 4, 5, 6, 7],
  ])
  expect(r.text).toContain('12.34%')
  // XLSB formulas always carry their value: no FORMULA_RESULT_MISSING.
  expect(r.warnings).toEqual([])
})

it('reads the cells of the spec above exactly as the XLSX reader reads the same workbook', () => expectParity(ALL))

it('decodes raw RK forms in cells', async () => {
  const r = asSuccess(
    await readXlsbFile(
      one(
        concat(
          rec(145),
          rowHdr(0),
          rec(2, brt.u32(0), brt.u32(0), brt.u32(0x3ff00001)),
          rec(2, brt.u32(1), brt.u32(0), brt.u32(((12345 << 2) | 3) >>> 0)),
          rec(146),
        ),
      ),
    ),
  )
  expect(t(r).rows).toEqual([[0.01, 123.45]])
})

it('reads dates of the 1904 system', async () => {
  const spec: XlsbSpec = {
    date1904: true,
    xfs: [0, 14],
    sheets: [
      {
        name: 'S',
        rows: [
          { r: 1, cells: [{ c: 1, t: 'real', v: 0, s: 1 }] },
          // Short records: the style comes first.
          {
            r: 2,
            short: true,
            cells: [
              { c: 1, t: 'rk', v: 1, s: 1 },
              { c: 2, t: 'real', v: 2, s: 1 },
            ],
          },
        ],
      },
    ],
  }
  expect(t(asSuccess(await readXlsbFile(buildXlsb(spec)))).rows).toEqual([
    [date(0, true), null],
    [date(1, true), date(2, true)],
  ])
  expect(date(0, true)).toBe('1904-01-01')
  await expectParity(spec)
})

it('a custom format under an id of the built-in range is read by its code, as in XLSX', async () => {
  const spec: XlsbSpec = {
    numFmts: [
      [60, 'yyyy-mm-dd'],
      [67, '0.000'],
      [71, '#,##0'],
    ],
    xfs: [0, 60, 67, 71],
    sheets: [
      {
        name: 'S',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'real', v: 42803, s: 1 },
              { c: 2, t: 'real', v: 45.0005, s: 2 },
              { c: 3, t: 'real', v: 45000, s: 3 },
            ],
          },
        ],
      },
    ],
  }
  expect(t(asSuccess(await readXlsbFile(buildXlsb(spec)))).rows).toEqual([['2017-03-09', 45.0005, 45000]])
  await expectParity(spec)
})

it('a date format written as two ACFMT blocks makes its cells dates (XLSB-1)', async () => {
  const fmtRec = (code: string) => concat(rec(37), rec(44, brt.u16(164), brt.wide(code)), rec(38))
  const xfRec = (id: number) => rec(47, brt.u16(0), brt.u16(id), new Uint8Array(12))
  const styles = concat(
    rec(278),
    rec(615, brt.u32(1)),
    fmtRec('[$-411]ggge"年"m"月"d"日";@'),
    fmtRec('[$-ja-JP-x-gannen]ggge"年"m"月"d"日";@'),
    rec(616),
    rec(617, brt.u32(2)),
    xfRec(0),
    xfRec(164),
    rec(618),
    rec(279),
  )
  const r = asSuccess(
    await readXlsbFile(
      buildXlsb({
        xfs: [0, 164],
        sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'real', v: 42803, s: 1 }] }] }],
        extra: { 'xl/styles.bin': styles },
      }),
    ),
  )
  expect([r.status, t(r).rows, r.warnings]).toEqual(['ok', [['2017-03-09']], []])
})

it('drops cells whose double is not finite, RK forms too', async () => {
  const cell = (type: number, col: number, value: Uint8Array) => rec(type, brt.u32(col), brt.u32(0), value)
  const r = asSuccess(
    await readXlsbFile(
      one(
        concat(
          rec(145),
          rowHdr(0),
          cellSt(0, 'a'),
          cell(5, 1, brt.f64(Number.NaN)),
          cell(5, 2, brt.f64(Infinity)),
          rec(9, brt.u32(3), brt.u32(0), brt.f64(-Infinity), brt.u16(0), brt.u32(0), brt.u32(0)),
          cell(2, 4, brt.u32(0x7ff00000)),
          rec(13, brt.u32(0), brt.u32(0xfff00000)),
          cell(2, 6, brt.u32(0x7ff80001)),
          rec(146),
        ),
      ),
    ),
  )
  expect([r.status, r.text, t(r).rows]).toEqual(['ok', 'S\n\na', [['a']]])
})

it('drops cells outside SheetData, before any row header and past the sheet edge', async () => {
  const r = asSuccess(
    await readXlsbFile(
      one(
        concat(
          rowHdr(0),
          cellSt(0, 'dışında'),
          rec(145),
          cellSt(0, 'önce'),
          rowHdr(0),
          cellSt(0, 'a'),
          cellSt(16384, 'dışarı'),
          rowHdr(1048576),
          cellSt(0, 'aşağı'),
          rec(146),
        ),
      ),
    ),
  )
  expect(r.text).toBe('S\n\na')
  expect([r.status, r.warnings, t(r).rows, t(r).rowNumbers, t(r).columnNumbers]).toEqual(['ok', [], [['a']], [1], [1]])
})

it('an empty string cell is no cell: its row is not made and its column does not widen the table', async () => {
  const r = asSuccess(
    await readXlsbFile(
      one(concat(rec(145), rowHdr(0), cellSt(0, ''), cellSt(3, ''), rowHdr(1), cellSt(0, 'a'), rec(146))),
    ),
  )
  expect([t(r).rows, t(r).rowNumbers, t(r).columnNumbers]).toEqual([[['a']], [2], [1]])
  const only = asSuccess(await readXlsbFile(one(concat(rec(145), rowHdr(0), cellSt(0, ''), rec(146)))))
  expect(only.blocks.filter((b) => b.kind === 'table')).toEqual([])
})

it('keeps the last cells of the sheet: row 1,048,576 and column XFD', async () => {
  const r = asSuccess(
    await readXlsbFile(
      one(concat(rec(145), rowHdr(1048575), cellSt(16383, 'son'), rec(17, brt.u32(0), brt.wide('x')), rec(146))),
    ),
  )
  // The short cell after XFD would be in column 16,385: outside the sheet.
  expect([t(r).rows, t(r).rowNumbers, t(r).columnNumbers]).toEqual([[['son']], [1048576], [16384]])
})

it('a short cell right after a row header lands in column A; short records outside SheetData are not cells', async () => {
  const r = asSuccess(
    await readXlsbFile(
      one(
        concat(
          rec(16, brt.u32(0), brt.f64(9)),
          rec(145),
          rowHdr(0),
          rec(17, brt.u32(0), brt.wide('ilk')),
          rec(146),
          rec(16, brt.u32(0), brt.f64(8)),
        ),
      ),
    ),
  )
  expect([t(r).rows, t(r).columnNumbers]).toEqual([[['ilk']], [1]])
})

it('a short cell follows the column of the cell record before it, written or not', async () => {
  // A blank, an out-of-range shared string and a NaN give no cell but still move the column.
  const r = asSuccess(
    await readXlsbFile(
      one(
        concat(
          rec(145),
          rowHdr(0),
          rec(1, brt.u32(2), brt.u32(0)),
          rec(17, brt.u32(0), brt.wide('d')),
          rec(7, brt.u32(5), brt.u32(0), brt.u32(9)),
          rec(17, brt.u32(0), brt.wide('g')),
          rec(16, brt.u32(0), brt.f64(Number.NaN)),
          rec(17, brt.u32(0), brt.wide('i')),
          rec(146),
        ),
      ),
    ),
  )
  // Columns 5, 6 and 8 hold no cell: they are left out.
  expect([t(r).rows, t(r).columnNumbers]).toEqual([[['d', 'g', 'i']], [4, 7, 9]])
})

it('keeps _xHHHH_ sequences of XLSB strings literally and turns CRLF into LF', async () => {
  const spec: XlsbSpec = {
    sst: ['_x0041_'],
    sheets: [
      {
        name: 'S',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'isst', v: 0 },
              { c: 2, t: 'st', v: '_x0041_ ve a\r\nb' },
            ],
          },
        ],
      },
    ],
  }
  expect(t(asSuccess(await readXlsbFile(buildXlsb(spec)))).rows).toEqual([['_x0041_', '_x0041_ ve a\nb']])
  await expectParity(spec)
})

it('turns characters XML does not allow into U+FFFD, in shared and inline strings, as the XLSX reader does', async () => {
  // A vertical tab would be a blank to normalizeText: it becomes U+FFFD first, as in XLSX.
  const spec: XlsbSpec = {
    sst: ['a\u0001b', 'v\u000bt', '\u0000'],
    sheets: [
      {
        name: 'S',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'isst', v: 0 },
              { c: 2, t: 'isst', v: 1 },
              { c: 3, t: 'isst', v: 2 },
              { c: 4, t: 'st', v: 'c\u0001d\r\n' },
              { c: 5, t: 'rstring', v: '￾￿' },
              { c: 6, t: 'fmlaString', v: 'f\u001f' },
            ],
          },
        ],
      },
    ],
  }
  expect(t(asSuccess(await readXlsbFile(buildXlsb(spec)))).rows).toEqual([['a�b', 'v�t', '�', 'c�d\n', '��', 'f�']])
  await expectParity(spec)
})

it('a string cell longer than maxOutputChars + 1 stops the table at its row, as in XLSX: never in rows squeezed (decision 19)', async () => {
  const opts = { limits: { maxOutputChars: 100 } }
  const one = (t: 'st' | 'fmlaString' | 'rstring', v: string): XlsbSpec => ({
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t, v }] }] }],
  })
  // 'S\n\na b' is 6 characters and the value holds n - 1 more past its line: it fits while n <= 95. From n = 100 on it
  // was held with its blanks as one space and gave 'a b' in rows, status ok.
  for (const n of [95, 96, 97, 99, 100, 150, 10_000]) {
    const v = `a${' '.repeat(n)}b`
    for (const type of ['st', 'fmlaString', 'rstring'] as const) {
      const r = asSuccess(await readXlsbFile(buildXlsb(one(type, v)), opts))
      const values = r.blocks.flatMap((b) => (b.kind === 'table' ? b.rows.flat() : []))
      expect([r.status, r.warnings.map((w) => [w.code, w.limit]), values], `${type} ${n}`).toEqual(
        n <= 95 ? ['ok', [], [v]] : ['partial', [['OUTPUT_TRUNCATED', 'maxOutputChars']], []],
      )
      await expectParity(one(type, v), opts)
    }
  }
  // The length that counts is the text's once each CRLF is one LF: 102 code units, 85 once decoded, read whole (as
  // XLSX reads the same text). The 85 were held with their blanks squeezed: 'a b\na b…' in rows.
  const crlf = 'a  b\r\n'.repeat(17)
  const r = asSuccess(await readXlsbFile(buildXlsb(one('st', crlf)), opts))
  expect([r.status, t(r).rows]).toEqual(['ok', [['a  b\n'.repeat(17)]]])
  await expectParity(one('st', crlf), opts)
  // Below 64 characters of maxOutputChars, both readers hold 65 as written (MIN_HELD_TEXT): the same cut either way.
  for (const v of ['x'.repeat(30), 'x'.repeat(66)]) {
    const small = { limits: { maxOutputChars: 10 } }
    expect(asSuccess(await readXlsbFile(buildXlsb(one('st', v)), small)).status, String(v.length)).toBe('partial')
    await expectParity(one('st', v), small)
  }
})

it('reads the base text of a rich string cell', async () => {
  const r = asSuccess(
    await readXlsbFile(
      one(
        concat(
          rec(145),
          rowHdr(0),
          rec(62, brt.u32(0), brt.u32(0), brt.u8(0x01), brt.wide('zengin'), brt.u32(1), brt.u16(0), brt.u16(1)),
          rec(146),
        ),
      ),
    ),
  )
  expect(t(r).rows).toEqual([['zengin']])
})

it('passes out-of-order rows and cells to SheetBuilder as they come, as the XLSX reader does', async () => {
  const spec: XlsbSpec = {
    sheets: [
      {
        name: 'S',
        rows: [
          {
            r: 6,
            cells: [
              { c: 1, t: 'st', v: 'a6' },
              { c: 1, t: 'st', v: 'tekrar' },
            ],
          },
          { r: 3, cells: [{ c: 1, t: 'st', v: 'a3' }] },
        ],
      },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect([t(r).rows, t(r).rowNumbers]).toEqual([[['a6']], [6]])
  await expectParity(spec)
})

it('ignores the records Excel writes between cells and the ColInfos/MergeCells wrappers', async () => {
  const r = asSuccess(
    await readXlsbFile(
      one(
        concat(
          rec(129),
          rec(390),
          rec(60, brt.u32(0), brt.u32(0), brt.u32(2304), brt.u32(0), brt.u16(0)),
          rec(391),
          rec(145),
          rowHdr(0),
          rec(49, brt.u32(0)),
          rec(9, brt.u32(0), brt.u32(0), brt.f64(1), brt.u16(0), brt.u32(0), brt.u32(0)),
          rec(426, new Uint8Array(20)),
          rec(427, new Uint8Array(20)),
          rec(35, new Uint8Array(8)),
          rec(2100),
          rec(36),
          rec(37),
          rec(2101, new Uint8Array(4)),
          rec(38),
          rec(17, brt.u32(0), brt.wide('b')),
          rec(146),
          rec(177),
          rec(176, brt.u32(0), brt.u32(0), brt.u32(5), brt.u32(5)),
          rec(178),
          rec(130),
        ),
      ),
    ),
  )
  expect([r.status, r.warnings, t(r).rows, t(r).columnNumbers]).toEqual(['ok', [], [[1, 'b']], [1, 2]])
})

it('the records of an FRT block are not cells: neither a cell nor a row header in it counts (XLSB-10)', async () => {
  const r = asSuccess(
    await readXlsbFile(
      one(
        concat(
          rec(129),
          rec(145),
          rowHdr(0),
          cellSt(0, 'A1'),
          rec(35, new Uint8Array(8)),
          cellSt(1, 'FRT içinde'),
          rowHdr(5),
          rec(36),
          cellSt(3, 'D1'),
          rec(146),
          rec(130),
        ),
      ),
    ),
  )
  expect([r.status, t(r).rows, t(r).rowNumbers, t(r).columnNumbers]).toEqual(['ok', [['A1', 'D1']], [1], [1, 4]])
})

it('formatted but empty ranges add no cells and do not count against maxCells', async () => {
  const blankRows = Array.from({ length: 4999 }, (_, k) =>
    concat(rowHdr(k + 1), ...Array.from({ length: 10 }, () => rec(12, brt.u32(1)))),
  )
  const bin = concat(
    rec(129),
    rec(390),
    rec(60, brt.u32(0), brt.u32(16383), brt.u32(2304), brt.u32(1), brt.u16(0)),
    rec(391),
    rec(145),
    rowHdr(0),
    cellSt(0, 'a'),
    ...blankRows,
    rec(146),
    rec(130),
  )
  const r = asSuccess(await readXlsbFile(one(bin), { limits: { maxCells: 1 } }))
  expect([r.status, r.warnings, t(r).rows, t(r).rowNumbers, t(r).columnNumbers, r.hidden.columns]).toEqual([
    'ok',
    [],
    [['a']],
    [1],
    [1],
    0,
  ])
})

it("reads a workbook declared with Excel's content types", async () => {
  const r = await readXlsbFile(
    buildXlsb({ contentTypes: 'excel', sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] }] }),
  )
  expect(r).toMatchObject({ status: 'ok', format: 'xlsx', inputFormat: 'xlsb', text: 'S\n\na' })
})

it('a workbook as Excel declares it is still read when the package holds an undeclared word/document.xml', async () => {
  const bytes = buildXlsb({
    contentTypes: 'excel',
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'kitap' }] }] }],
    extra: {
      'word/document.xml':
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>TUZAK</w:t></w:r></w:p></w:body></w:document>',
    },
  })
  expect(await detectFormat(bytes)).toBe('xlsb')
  const r = asSuccess(await extract(bytes))
  expect([r.format, r.inputFormat, r.text]).toEqual(['xlsx', 'xlsb', 'S\n\nkitap'])
})

it('numbers sheets in tab order, other sheet kinds counted, and reads empty workbooks as empty', async () => {
  const cellOf = (v: string) => [{ r: 1, cells: [{ c: 1, t: 'st' as const, v }] }]
  const spec: XlsbSpec = {
    sheets: [
      { name: 'A', rows: cellOf('x') },
      { name: 'D', kind: 'dialogsheet' },
      { name: 'M', kind: 'macrosheet' },
      { name: 'I', kind: 'intlMacrosheet' },
      { name: 'B', rows: cellOf('y') },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect(r.blocks.filter((b) => b.kind === 'table').map((b) => b.source)).toEqual([
    expect.objectContaining({ sheet: 'A', sheetNumber: 1 }),
    expect.objectContaining({ sheet: 'B', sheetNumber: 5 }),
  ])
  expect([r.text, r.stats.sheets, r.warnings]).toEqual(['A\n\nx\n\nB\n\ny', 2, []])
  // XLSX has no international macro sheet of its own: a macro sheet holds its place.
  await expectParity({
    sheets: spec.sheets.map((s) => (s.kind === 'intlMacrosheet' ? { ...s, kind: 'macrosheet' as const } : s)),
  })
  expect(await readXlsbFile(minimalXlsb())).toMatchObject({
    status: 'empty',
    format: 'xlsx',
    inputFormat: 'xlsb',
    blocks: [],
  })
})

describe('readSheet', () => {
  /** readSheet of a part `s.bin` holding `bin`, as an excluded hidden sheet when `hidden` (include.hidden is off). */
  const read = async (bin: Uint8Array, hidden: boolean) => {
    const pkg = await pkgOf({ 's.bin': bin })
    const out = new ResultBuilder('xlsx', pkg.ctx.opts)
    const sb = new SheetBuilder(out, { name: 'S', number: 1, hidden })
    return readSheet(pkg, 's.bin', sb, { out, sst: [], styles: GENERAL_STYLES, date1904: false }, hidden)
  }

  it('stops at the first filled cell of an excluded hidden sheet and says so; the rest of the part is not read', async () => {
    // A cut record and an unclosed SheetData after the cell: neither is reached.
    const bin = concat(rec(145), rowHdr(0), rec(1, brt.u32(0), brt.u32(0)), cellSt(1, 'h'), Uint8Array.of(0x01, 0x64))
    expect(await read(bin, true)).toEqual({ drawingRelId: undefined, probeFound: true, richValues: 0 })
    await expect(read(bin, false)).rejects.toMatchObject({
      code: 'CORRUPT',
      message: 'A BIFF12 record runs past the end of the part',
      part: 's.bin',
    })
  })

  it('reads a sheet whose cells are all empty to its end, and checks its SheetData block', async () => {
    const empty = concat(rec(145), rowHdr(0), rec(1, brt.u32(0), brt.u32(0)), rec(146))
    expect(await read(empty, true)).toEqual({ drawingRelId: undefined, probeFound: false, richValues: 0 })
    for (const [records, message] of [
      [[rec(145)], 'The part ends inside a BIFF12 block'],
      [[rec(145), rec(146), rec(145), rec(146)], 'A BIFF12 block is opened twice'],
      [[rec(146)], 'A BIFF12 end record has no matching begin record'],
    ] as const)
      await expect(read(concat(...records), false)).rejects.toMatchObject({ code: 'CORRUPT', message, part: 's.bin' })
  })
})

it('the root entry point reads XLSB natively; detectFormat still says xlsb', async () => {
  const b = buildXlsb({
    sheets: [
      {
        name: 'Sayfa1',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'st', v: 'Merhaba' },
              { c: 2, t: 'rk', v: 42 },
            ],
          },
        ],
      },
    ],
  })
  expect(await extract(b)).toMatchObject({
    status: 'ok',
    format: 'xlsx',
    inputFormat: 'xlsb',
    text: tt('Sayfa1\n\nMerhaba | 42'),
  })
  expect(await extractText(b)).toBe(tt('Sayfa1\n\nMerhaba | 42'))
  expect(await detectFormat(b)).toBe('xlsb')
})

it('rows written out of order are left out with the same warning as XLSX (XP-18)', async () => {
  const spec: XlsbSpec = {
    sheets: [
      {
        name: 'S',
        rows: [
          { r: 3, cells: [{ c: 1, t: 'st', v: 'üçüncü' }] },
          { r: 1, cells: [{ c: 1, t: 'st', v: 'birinci' }] },
        ],
      },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect([r.status, t(r).rows, r.warnings.map((w) => [w.code, w.kind, w.part, w.count])]).toEqual([
    'partial',
    [['üçüncü']],
    [['CONTENT_SKIPPED', 'cell-order', 'xl/worksheets/sheet1.bin', 1]],
  ])
  await expectParity(spec)
})

it('keeps only the columns that hold a cell, as XLSX does: a far cell costs one column, no row (XP-1, XP-2)', async () => {
  // 400 rows × 16,384 columns would pass maxCells (305 rows were kept); 400 rows × 3 used columns do not.
  const spec: XlsbSpec = {
    sheets: [
      {
        name: 'S',
        rows: Array.from({ length: 400 }, (_, k) => ({
          r: k + 1,
          cells: [
            { c: 1, t: 'rk' as const, v: k + 1 },
            { c: 3, t: 'rk' as const, v: 7 },
            ...(k === 0 ? [{ c: 16384, t: 'rk' as const, v: 9 }] : []),
          ],
        })),
      },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect([r.status, r.warnings, t(r).rows.length, t(r).columnNumbers, t(r).rows[0], t(r).rows[1]]).toEqual([
    'ok',
    [],
    400,
    [1, 3, 16384],
    [1, 7, 9],
    [2, 7, null],
  ])
  await expectParity(spec)
})
it('a shared string index past the table is left empty with the same warning as XLSX (XLSB-7)', async () => {
  const spec: XlsbSpec = {
    sst: ['yalnız bir'],
    sheets: [
      {
        name: 'S',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'isst', v: 0 },
              { c: 2, t: 'isst', v: 7 },
              { c: 3, t: 'rk', v: 42 },
            ],
          },
        ],
      },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  // Column 2, left empty, holds no filled cell: it is left out.
  expect([r.status, t(r).rows, t(r).columnNumbers, r.warnings.map((w) => [w.code, w.kind, w.part, w.count])]).toEqual([
    'partial',
    [['yalnız bir', 42]],
    [1, 3],
    [['CONTENT_SKIPPED', 'shared-string', 'xl/worksheets/sheet1.bin', 1]],
  ])
  await expectParity(spec)
})
it('a row cut in its middle gives no shared-string count, as XLSX', async () => {
  const spec: XlsbSpec = {
    sst: ['a'],
    sheets: [
      {
        name: 'S',
        rows: [
          { r: 1, cells: [{ c: 1, t: 'isst', v: 0 }] },
          {
            r: 2,
            cells: [
              { c: 1, t: 'isst', v: 9 },
              { c: 2, t: 'rk', v: 42 },
            ],
          },
        ],
      },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec), { limits: { maxCells: 1 } }))
  expect([r.status, r.warnings.map((w) => [w.code, w.kind ?? w.limit])]).toEqual([
    'partial',
    [['OUTPUT_TRUNCATED', 'maxCells']],
  ])
  await expectParity(spec, { limits: { maxCells: 1 } })
})
it('counts all that a raw value holds past its line towards maxOutputChars, all sheets together, as XLSX', async () => {
  const limit = { limits: { maxOutputChars: 100 } }
  const spaces = `a${' '.repeat(90)}b`
  const tabs = `c${'\t'.repeat(90)}d`
  const sheet = (name: string, first: string, second: string) => ({
    name,
    rows: [
      { r: 1, cells: [{ c: 1, t: 'st' as const, v: first }] },
      { r: 2, cells: [{ c: 1, t: 'st' as const, v: second }] },
    ],
  })
  const spec: XlsbSpec = { sheets: Array.from({ length: 10 }, (_, i) => sheet(`S${i}`, spaces, tabs)) }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec), limit))
  const chars = r.blocks.reduce(
    (n, b) => n + (b.kind === 'table' ? b.rows.flat().reduce<number>((m, c) => m + String(c ?? '').length, 0) : 0),
    0,
  )
  expect([r.status, r.text, r.warnings.map((w) => [w.code, w.limit]), chars]).toEqual([
    'partial',
    'S0\n\na b',
    [['OUTPUT_TRUNCATED', 'maxOutputChars']],
    92,
  ])
  await expectParity(spec, limit)
  for (const second of [`c${' '.repeat(60)}d`, `e${'\u200b'.repeat(60)}f`]) {
    const one: XlsbSpec = { sheets: [sheet('S', `a${' '.repeat(60)}b`, second)] }
    const cut = asSuccess(await readXlsbFile(buildXlsb(one), limit))
    expect([cut.status, cut.text, cut.warnings.map((w) => w.limit)], second).toEqual([
      'partial',
      'S\n\na b',
      ['maxOutputChars'],
    ])
    await expectParity(one, limit)
  }
  const whole = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect([whole.status, whole.blocks.filter((b) => b.kind === 'table').length]).toEqual(['ok', 10])
})

it('writes numbers by their number format, as the XLSX reader does', async () => {
  const spec: XlsbSpec = {
    numFmts: [
      [164, '#,##0.00\\ "TL"'],
      [165, '00000'],
    ],
    xfs: [0, 164, 165, 3],
    sheets: [
      {
        name: 'S',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'real', v: 1234.5, s: 1 },
              { c: 2, t: 'rk', v: 501, s: 2 },
              { c: 3, t: 'real', v: 1234.5, s: 3 },
            ],
          },
        ],
      },
    ],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec), { tableText: 'tab' }))
  expect([t(r).text, t(r).rows]).toEqual(['1,234.50 TL\t00501\t1,235', [[1234.5, 501, 1234.5]]])
  await expectParity(spec)
})

it('writes the same number text as XLSX for sections, quoted ";", brackets and characters XML does not allow', async () => {
  const codes = [
    '#,##0.00;(#,##0.00);"zero"',
    '0" a;b"',
    '[$€-407] #,##0.00',
    '[Red]0.00;[Blue]-0.00',
    '0"\u0001"',
    '0"x\ry"',
  ]
  const values = [-1234.5, 5, 1234.5, -2, 5, 5]
  const spec: XlsbSpec = {
    numFmts: codes.map((code, i) => [164 + i, code] as const),
    xfs: [0, ...codes.map((_, i) => 164 + i)],
    sheets: [{ name: 'S', rows: [{ r: 1, cells: values.map((v, i) => ({ c: i + 1, t: 'real', v, s: i + 1 })) }] }],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec), { tableText: 'tab' }))
  expect(t(r).text.split('\t')).toEqual(['(1,234.50)', '5 a;b', '€ 1,234.50', '-2.00', '5�', '5x y'])
  await expectParity(spec)
})

it('writes a minus before a negative number whose section shows its sign only by color, as XLSX does', async () => {
  const codes = ['0.00;[Red]0.00', '"$"#,##0.00;[Red]"$"#,##0.00', '0.00;0.00', '#,##0;(#,##0)', '0;-0']
  const values = [-1234.1, -5, -1, -1234, -5]
  const spec: XlsbSpec = {
    numFmts: codes.map((code, i) => [164 + i, code] as const),
    xfs: [0, ...codes.map((_, i) => 164 + i)],
    sheets: [{ name: 'S', rows: [{ r: 1, cells: values.map((v, i) => ({ c: i + 1, t: 'real', v, s: i + 1 })) }] }],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec), { tableText: 'tab' }))
  expect([t(r).text.split('\t'), t(r).rows]).toEqual([['-1234.10', '-$5.00', '-1.00', '(1,234)', '-5'], [values]])
  await expectParity(spec)
})
it('counts a dash of any kind, parentheses around the number and CR or DR as the sign of a negative section, as XLSX does', async () => {
  // Plan 16 decisions 22 and 27.
  const codes = [
    '0;"\u2212"0',
    '0;0" CR"',
    '#,##0;#,##0" dr"',
    '0;"$"(0)',
    '0;0" (approx.)"',
    '0;0" CRATES"',
    '0;_-0',
    '0;"(USD) "0" (approx.)"',
    '0;"(a)"0',
    '0;(0)',
    '0;"(a) "0")"',
    '0;(0" (n)"',
    '0;")("0")"',
  ]
  const values = codes.map(() => -5)
  const spec: XlsbSpec = {
    numFmts: codes.map((code, i) => [164 + i, code] as const),
    xfs: [0, ...codes.map((_, i) => 164 + i)],
    sheets: [{ name: 'S', rows: [{ r: 1, cells: values.map((v, i) => ({ c: i + 1, t: 'real', v, s: i + 1 })) }] }],
  }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec), { tableText: 'tab' }))
  expect([t(r).text.split('\t'), t(r).rows]).toEqual([
    [
      ...['\u22125', '5 CR', '5 dr', '$(5)', '-5 (approx.)', '-5 CRATES', '-5'],
      ...['-(USD) 5 (approx.)', '-(a)5', '(5)', '-(a) 5)', '-(5 (n)', ')(5)'],
    ],
    [values],
  ])
  await expectParity(spec)
})
