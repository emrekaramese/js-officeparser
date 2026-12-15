import { describe, expect, it } from 'vitest'
import { serialToIso } from '../../../../src/formats/sheet/numfmt.ts'
import { asSuccess, concat, XLSB_MAIN } from '../../../helpers/common.ts'
import { CORE, relsXml } from '../../../helpers/pptx.ts'
import {
  asXlsx,
  brt,
  buildXlsb,
  cellSt,
  firstTable,
  header,
  pkgOf,
  REL,
  rec,
  recordLayout,
  rowHdr,
  sheetBin,
  toXlsxSpec,
  type XCell,
  type XlsbSpec,
  xlsbFiles,
  xlsxName,
} from '../../../helpers/xlsb.ts'
import { readBook, xlsxFiles } from '../../../helpers/xlsx.ts'

// helper.test.ts — pins the helper's bytes to MS-XLSB, independently of the reader

it('encodes headers and records byte for byte as MS-XLSB lays them out', () => {
  expect(header(550, 200)).toEqual(Uint8Array.of(0xa6, 0x04, 0xc8, 0x01))
  expect(rec(156, brt.u32(1), brt.u32(1), brt.nullableWide('rId1'), brt.wide('A'))).toEqual(
    Uint8Array.of(
      0x9c,
      0x01,
      0x1a,
      1,
      0,
      0,
      0,
      1,
      0,
      0,
      0,
      4,
      0,
      0,
      0,
      0x72,
      0,
      0x49,
      0,
      0x64,
      0,
      0x31,
      0,
      1,
      0,
      0,
      0,
      0x41,
      0,
    ),
  )
  expect(brt.nullableWide(undefined)).toEqual(Uint8Array.of(0xff, 0xff, 0xff, 0xff))
  expect(rowHdr(0, true)).toEqual(Uint8Array.of(0x00, 0x11, 0, 0, 0, 0, 0, 0, 0, 0, 0x2c, 0x01, 0, 0x10, 0, 0, 0, 0, 0))
})

it('names XLSB parts as the XLSX package names them', () => {
  expect(
    ['xl/_rels/workbook.bin.rels', 'xl/worksheets/sheet1.bin', 'xl/binary.bin.x', 'xl/drawings/drawing1.xml'].map(
      xlsxName,
    ),
  ).toEqual(['xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml', 'xl/binary.bin.x', 'xl/drawings/drawing1.xml'])
})

/** The type of each record of `bin`, read from the header offsets recordLayout gives. */
const types = (bin: Uint8Array): number[] =>
  recordLayout(bin).headers.map((at) => {
    const b = bin[at] as number
    return b & 0x80 ? (b & 0x7f) | ((bin[at + 1] as number) << 7) : b
  })

describe('header, rec and brt', () => {
  it('writes the shortest header for each size and type width', () => {
    expect([header(0, 0), header(127, 127), header(128, 128), header(16383, 16383)]).toEqual([
      Uint8Array.of(0, 0),
      Uint8Array.of(0x7f, 0x7f),
      Uint8Array.of(0x80, 0x01, 0x80, 0x01),
      Uint8Array.of(0xff, 0x7f, 0xff, 0x7f),
    ])
    expect(header(1, 2 ** 21)).toEqual(Uint8Array.of(1, 0x80, 0x80, 0x80, 0x01))
    expect(header(1, 2 ** 28 - 1)).toEqual(Uint8Array.of(1, 0xff, 0xff, 0xff, 0x7f))
    for (const [type, size] of [
      [16384, 0],
      [-1, 0],
      [1, 2 ** 28],
      [1.5, 0],
    ])
      expect(() => header(type as number, size as number)).toThrow(RangeError)
  })

  it('writes little-endian fields and UTF-16LE strings', () => {
    expect([brt.u8(0xab), brt.u16(0x1234), brt.u32(0xfedcba98), brt.f64(1)]).toEqual([
      Uint8Array.of(0xab),
      Uint8Array.of(0x34, 0x12),
      Uint8Array.of(0x98, 0xba, 0xdc, 0xfe),
      Uint8Array.of(0, 0, 0, 0, 0, 0, 0xf0, 0x3f),
    ])
    expect(brt.wide('ğ😀')).toEqual(Uint8Array.of(3, 0, 0, 0, 0x1f, 0x01, 0x3d, 0xd8, 0x00, 0xde))
    expect([brt.wide(''), brt.nullableWide('')]).toEqual([Uint8Array.of(0, 0, 0, 0), Uint8Array.of(0, 0, 0, 0)])
    expect(rec(1)).toEqual(Uint8Array.of(1, 0))
    expect(cellSt(3, 'a')).toEqual(rec(6, brt.u32(3), brt.u32(0), brt.wide('a')))
    expect(rowHdr(1048575)).toEqual(
      concat(Uint8Array.of(0, 17), brt.u32(1048575), brt.u32(0), brt.u16(300), Uint8Array.of(0, 0, 0), brt.u32(0)),
    )
  })
})

describe('recordLayout', () => {
  it('gives the offset of each header and the range of each payload', () => {
    expect(recordLayout(concat(rec(1), rec(550, new Uint8Array(200)), rec(2, brt.u8(5))))).toEqual({
      headers: [0, 2, 206],
      payloads: [
        [2, 2],
        [6, 206],
        [208, 209],
      ],
    })
    expect(recordLayout(new Uint8Array(0))).toEqual({ headers: [], payloads: [] })
  })

  it('throws for a record cut short; ignores the high bit of the last header byte allowed, as the reader does', () => {
    for (const bin of [Uint8Array.of(1, 2, 0), Uint8Array.of(0x81), Uint8Array.of(1, 0x80, 0x80, 0x80, 0x80, 0)])
      expect(() => recordLayout(bin)).toThrow()
    expect(recordLayout(Uint8Array.of(0xb4, 0x90, 0x83, 0x80, 0x80, 0x80, 1, 2, 3))).toEqual({
      headers: [0],
      payloads: [[6, 9]],
    })
  })
})

describe('sheetBin', () => {
  const all: XCell[] = [
    { c: 1, t: 'blank' },
    { c: 2, t: 'rk', v: 1 },
    { c: 3, t: 'error', v: 7 },
    { c: 4, t: 'bool', v: 1 },
    { c: 5, t: 'real', v: 1.5 },
    { c: 6, t: 'st', v: 's' },
    { c: 7, t: 'isst', v: 0 },
    { c: 8, t: 'fmlaString', v: 'f' },
    { c: 9, t: 'fmlaNum', v: 2 },
    { c: 10, t: 'fmlaBool', v: 0 },
    { c: 11, t: 'fmlaError', v: 42 },
    { c: 12, t: 'rstring', v: 'r' },
    { c: 13, t: 'st', v: 'sonra' },
  ]

  it('writes each cell type as its long record, or as its short one in a short row when the column follows', () => {
    const long = sheetBin({ name: 'S', rows: [{ r: 1, cells: all }] })
    expect(types(long)).toEqual([129, 145, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 62, 6, 146, 130])
    const short = sheetBin({ name: 'S', rows: [{ r: 1, short: true, cells: all }] })
    // Formulas and rich strings have no short form; the cell after one still follows it.
    expect(types(short)).toEqual([129, 145, 0, 12, 13, 14, 15, 16, 17, 18, 8, 9, 10, 11, 62, 17, 146, 130])
    const gap = sheetBin({
      name: 'S',
      rows: [
        {
          r: 1,
          short: true,
          cells: [
            { c: 2, t: 'st', v: 'b' },
            { c: 3, t: 'st', v: 'c' },
          ],
        },
      ],
    })
    // The first cell of a row follows column 0 only when it is in column A.
    expect(types(gap)).toEqual([129, 145, 0, 6, 17, 146, 130])
  })

  it('lays out cell payloads as MS-XLSB does', () => {
    const bin = sheetBin({
      name: 'S',
      rows: [
        {
          r: 2,
          short: true,
          cells: [
            { c: 1, t: 'rk', v: -7, s: 3 },
            { c: 2, t: 'st', v: 'a' },
            { c: 4, t: 'bool', v: 1, s: 3 },
            { c: 5, t: 'fmlaNum', v: 1.5, richValue: true },
            { c: 6, t: 'rstring', v: 'z' },
            { c: 7, t: 'isst', v: 2, s: 0x1234567 },
          ],
        },
        {
          r: 3,
          cells: [
            { c: 1, t: 'fmlaString', v: '' },
            { c: 2, t: 'error', v: 0x2a },
            { c: 3, t: 'blank', s: 5 },
          ],
        },
      ],
    })
    const tail = concat(brt.u16(0), brt.u32(0), brt.u32(0))
    expect(bin).toEqual(
      concat(
        rec(129),
        rec(145),
        rowHdr(1),
        rec(13, brt.u32(3), brt.u32(((-7 << 2) | 2) >>> 0)),
        rec(17, brt.u32(0), brt.wide('a')),
        rec(4, brt.u32(3), brt.u32(3), brt.u8(1)),
        rec(50, brt.u32(0)),
        rec(9, brt.u32(4), brt.u32(0), brt.f64(1.5), tail),
        rec(62, brt.u32(5), brt.u32(0), brt.u8(0), brt.wide('z')),
        rec(18, brt.u32(0x234567), brt.u32(2)),
        rowHdr(2),
        rec(8, brt.u32(0), brt.u32(0), brt.wide(''), tail),
        rec(3, brt.u32(1), brt.u32(0), brt.u8(0x2a)),
        rec(1, brt.u32(2), brt.u32(5)),
        rec(146),
        rec(130),
      ),
    )
    expect(() => sheetBin({ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'rk', v: 2 ** 29 }] }] })).toThrow()
    expect(() => sheetBin({ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 1 }] }] })).toThrow()
  })

  it('writes hidden columns, hidden rows, merges and the drawing in sheet order', () => {
    const bin = sheetBin({
      name: 'S',
      hiddenCols: [[2, 3]],
      rows: [{ r: 1, hidden: true, cells: [{ c: 1, t: 'st', v: 'a' }] }],
      merges: [[1, 1, 2, 3]],
      drawing: '<x/>',
    })
    expect(bin).toEqual(
      concat(
        rec(129),
        rec(390),
        rec(60, brt.u32(1), brt.u32(2), brt.u32(2304), brt.u32(0), brt.u16(1)),
        rec(391),
        rec(145),
        rowHdr(0, true),
        cellSt(0, 'a'),
        rec(146),
        rec(177, brt.u32(1)),
        rec(176, brt.u32(0), brt.u32(1), brt.u32(0), brt.u32(2)),
        rec(178),
        rec(550, brt.nullableWide('rIdDr1')),
        rec(130),
      ),
    )
    expect(sheetBin({ name: 'S' })).toEqual(concat(rec(129), rec(145), rec(146), rec(130)))
  })
})

describe('buildXlsb', () => {
  const SPEC: XlsbSpec = {
    date1904: true,
    sst: ['a', 'b'],
    numFmts: [[164, 'x']],
    xfs: [0, 164],
    sheets: [
      { name: 'A' },
      { name: 'C', kind: 'chartsheet', state: 1 },
      { name: 'M', kind: 'macrosheet' },
      { name: 'I', kind: 'intlMacrosheet', relId: null },
      { name: 'D', kind: 'dialogsheet', drawing: '<x/>' },
      { name: 'W', drawing: '<y/>', bin: Uint8Array.of(1, 0) },
    ],
  }

  it('writes the parts of MS-XLSB, each record as specified', () => {
    const files = xlsbFiles(SPEC)
    expect(Object.keys(files)).toEqual([
      '[Content_Types].xml',
      '_rels/.rels',
      'docProps/core.xml',
      'xl/workbook.bin',
      'xl/_rels/workbook.bin.rels',
      'xl/worksheets/sheet1.bin',
      'xl/chartsheets/sheet2.bin',
      'xl/macrosheets/sheet3.bin',
      'xl/macrosheets/sheet4.bin',
      'xl/dialogsheets/sheet5.bin',
      'xl/dialogsheets/_rels/sheet5.bin.rels',
      'xl/drawings/drawing5.xml',
      'xl/worksheets/sheet6.bin',
      'xl/worksheets/_rels/sheet6.bin.rels',
      'xl/drawings/drawing6.xml',
      'xl/sharedStrings.bin',
      'xl/styles.bin',
    ])
    const sh = (state: number, i: number, id: string | undefined, name: string) =>
      rec(156, brt.u32(state), brt.u32(i), brt.nullableWide(id), brt.wide(name))
    expect(files['xl/workbook.bin']).toEqual(
      concat(
        rec(131),
        rec(153, brt.u32(1)),
        rec(143),
        sh(0, 1, 'rId1', 'A'),
        sh(1, 2, 'rId2', 'C'),
        sh(0, 3, 'rId3', 'M'),
        sh(0, 4, undefined, 'I'),
        sh(0, 5, 'rId5', 'D'),
        sh(0, 6, 'rId6', 'W'),
        rec(144),
        rec(132),
      ),
    )
    expect(files['xl/sharedStrings.bin']).toEqual(
      concat(
        rec(159, brt.u32(2), brt.u32(2)),
        rec(19, brt.u8(0), brt.wide('a')),
        rec(19, brt.u8(0), brt.wide('b')),
        rec(160),
      ),
    )
    const zeros = new Uint8Array(12)
    expect(files['xl/styles.bin']).toEqual(
      concat(
        rec(278),
        rec(615, brt.u32(1)),
        rec(44, brt.u16(164), brt.wide('x')),
        rec(616),
        rec(617, brt.u32(2)),
        rec(47, brt.u16(0), brt.u16(0), zeros),
        rec(47, brt.u16(0), brt.u16(164), zeros),
        rec(618),
        rec(279),
      ),
    )
    expect(files['xl/worksheets/sheet1.bin']).toEqual(sheetBin({ name: 'A' }))
    expect(files['xl/worksheets/sheet6.bin']).toEqual(Uint8Array.of(1, 0))
    expect(files['docProps/core.xml']).toBe(CORE('Book', 'Tester'))
    expect(xlsbFiles({ sheets: [], xfs: [] })['xl/styles.bin']).toEqual(
      concat(rec(278), rec(615, brt.u32(0)), rec(616), rec(617, brt.u32(0)), rec(618), rec(279)),
    )
  })

  it('declares the parts and relationships the reader follows, the main part either way', async () => {
    for (const contentTypes of ['override', 'excel'] as const) {
      const pkg = await pkgOf(xlsbFiles({ ...SPEC, contentTypes }))
      expect(pkg.contentType('xl/workbook.bin')).toBe(XLSB_MAIN)
      expect(pkg.overrides.has('xl/workbook.bin')).toBe(contentTypes === 'override')
      expect(['xl/worksheets/sheet1.bin', 'xl/sharedStrings.bin', 'xl/styles.bin'].map(pkg.contentType, pkg)).toEqual([
        'application/vnd.ms-excel.worksheet',
        'application/vnd.ms-excel.sharedStrings',
        'application/vnd.ms-excel.styles',
      ])
      expect(pkg.contentType('xl/drawings/drawing5.xml')).toBe(
        'application/vnd.openxmlformats-officedocument.drawing+xml',
      )
      const root = await pkg.rels('')
      expect([root.first('officeDocument')?.target, root.first('core-properties')?.target]).toEqual([
        'xl/workbook.bin',
        'docProps/core.xml',
      ])
      const rels = await pkg.rels('xl/workbook.bin')
      expect(['rId1', 'rId2', 'rId3', 'rId4', 'rId5', 'rIdSst', 'rIdStyles'].map((id) => rels.get(id))).toEqual([
        { id: 'rId1', kind: 'worksheet', target: 'xl/worksheets/sheet1.bin' },
        { id: 'rId2', kind: 'chartsheet', target: 'xl/chartsheets/sheet2.bin' },
        { id: 'rId3', kind: 'xlMacrosheet', target: 'xl/macrosheets/sheet3.bin' },
        { id: 'rId4', kind: 'xlIntlMacrosheet', target: 'xl/macrosheets/sheet4.bin' },
        { id: 'rId5', kind: 'dialogsheet', target: 'xl/dialogsheets/sheet5.bin' },
        { id: 'rIdSst', kind: 'sharedStrings', target: 'xl/sharedStrings.bin' },
        { id: 'rIdStyles', kind: 'styles', target: 'xl/styles.bin' },
      ])
      expect((await pkg.rels('xl/worksheets/sheet6.bin')).get('rIdDr1')).toEqual({
        id: 'rIdDr1',
        kind: 'drawing',
        target: 'xl/drawings/drawing6.xml',
      })
    }
  })

  it('writes the drawing parts as the XLSX helper does, byte for byte', () => {
    const spec: XlsbSpec = { sheets: [{ name: 'A' }, { name: 'D', drawing: '<x/>' }] }
    const drawing = xlsbFiles(spec)['xl/drawings/drawing2.xml']
    expect(drawing).toBe(xlsxFiles(toXlsxSpec(spec))['xl/drawings/drawing2.xml'])
    expect(drawing).toContain('<x/></xdr:wsDr>')
  })

  it('applies rels, omit, extra and the level last', async () => {
    const spec: XlsbSpec = {
      sheets: [{ name: 'A', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] }],
      sst: ['s'],
      rels: [
        { id: 'rId1', type: `${REL}worksheet`, target: 'worksheets/sheet1.bin' },
        { id: 'rId2', type: `${REL}styles`, target: 'https://example.com/s.bin', external: true },
      ],
      omit: ['xl/sharedStrings.bin', 'docProps/core.xml'],
      extra: { 'xl/x.bin': Uint8Array.of(1), 'xl/_rels/workbook.bin.rels': '<Relationships' },
    }
    const files = xlsbFiles(spec)
    expect(['xl/sharedStrings.bin', 'docProps/core.xml', 'xl/x.bin'].map((n) => n in files)).toEqual([
      false,
      false,
      true,
    ])
    expect(files['xl/_rels/workbook.bin.rels']).toBe('<Relationships')
    expect(xlsbFiles({ ...spec, extra: {} })['xl/_rels/workbook.bin.rels']).toBe(relsXml(spec.rels ?? []))
    const stored = buildXlsb({ ...spec, level: 0 })
    expect(stored.length).toBeGreaterThan(buildXlsb(spec).length)
    expect(new TextDecoder().decode(stored)).toContain('<Relationships')
  })
})

describe('toXlsxSpec and asXlsx', () => {
  const date = (n: number) => serialToIso(n, false, 'date')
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

  it('builds the XLSX workbook the XLSX reader reads as the XLSB reader must read the XLSB one', async () => {
    const r = asSuccess(await readBook(asXlsx(ALL)))
    expect(r).toMatchObject({
      status: 'ok',
      format: 'xlsx',
      stats: { sheets: 1 },
      metadata: { title: 'Kitap', author: 'Yazar' },
    })
    expect(firstTable(r).rows).toEqual([
      ['paylaşılan', '  boşluklu  ', 5, 1.5, true, '#DIV/0!', 'zengin'],
      ['formül', 2, false, '#N/A', null, null, null],
      [date(45000), 0.1234, date(1), null, null, null, null],
      ['ikinci', -7, -0.5, 'kısa', false, '#VALUE!', null],
      ['x', null, 0, null, null, null, null],
    ])
    expect(date(45000)).toBe('2023-03-15')
    expect(r.text).toContain('12.34%')
  })

  it('writes XLSB text so that the XLSX reader gives it back literally, CRLF as LF', async () => {
    const spec: XlsbSpec = {
      sst: ['_x0041_ <&>'],
      sheets: [
        {
          name: 'S',
          rows: [
            {
              r: 1,
              cells: [
                { c: 1, t: 'isst', v: 0 },
                { c: 2, t: 'st', v: '_x0041_ ve a\r\nb\rc' },
                { c: 3, t: 'fmlaString', v: '_x005F_<&>' },
                { c: 4, t: 'rstring', v: '_X0041_ _x00' },
              ],
            },
          ],
        },
      ],
    }
    expect(firstTable(asSuccess(await readBook(asXlsx(spec)))).rows).toEqual([
      ['_x0041_ <&>', '_x0041_ ve a\nb\nc', '_x005F_<&>', '_X0041_ _x00'],
    ])
  })

  it('maps each field of a sheet and of the workbook', () => {
    const rels = [
      { id: 'rId1', type: `${REL}worksheet`, target: 'worksheets/sheet1.bin' },
      { id: 'rId2', type: `${REL}worksheet`, target: 'https://example.com/x.bin', external: true },
    ]
    expect(
      toXlsxSpec({
        date1904: true,
        rels,
        omit: ['xl/sharedStrings.bin', 'xl/_rels/workbook.bin.rels'],
        extra: { 'xl/styles.bin': '<styleSheet/>' },
        contentTypes: 'excel',
        sheets: [
          {
            name: 'A',
            state: 2,
            kind: 'macrosheet',
            relId: null,
            hiddenCols: [[2, 3]],
            merges: [[1, 1, 2, 28]],
            drawing: '<x/>',
            rows: [
              {
                r: 4,
                hidden: true,
                cells: [
                  { c: 28, t: 'blank', s: 2 },
                  { c: 29, t: 'rk', v: 3, richValue: true },
                  { c: 30, t: 'fmlaError', v: 0x99 },
                ],
              },
            ],
          },
          { name: 'B', state: 0, relId: 'rId7' },
          { name: 'C', state: 1, kind: 'dialogsheet' },
        ],
      }),
    ).toEqual({
      sheets: [
        {
          name: 'A',
          state: 'veryHidden',
          kind: 'xlMacrosheet',
          relId: '',
          relsId: 'rId1',
          cols: [{ min: 2, max: 3, hidden: '1' }],
          merges: ['A1:AB2'],
          drawing: '<x/>',
          rows: [
            {
              r: 4,
              hidden: '1',
              cells: [
                { r: 'AB4', s: 2 },
                { r: 'AC4', s: 0, vm: 1, v: '3' },
                { r: 'AD4', s: 0, t: 'e', f: '1', v: '#N/A' },
              ],
            },
          ],
        },
        { name: 'B', state: 'visible', relId: 'rId7', relsId: 'rId2' },
        { name: 'C', state: 'hidden', kind: 'dialogsheet', relId: 'rId3', relsId: 'rId3' },
      ],
      styles: null,
      date1904: '1',
      core: CORE('Book', 'Tester'),
      extra: {
        'xl/_rels/workbook.xml.rels': null,
        'xl/sharedStrings.xml': null,
        'xl/styles.xml': '<styleSheet/>',
      },
    })
    const sst = toXlsxSpec({ sst: ['a<', ''], numFmts: [[164, 'x']], xfs: [0, 164], sheets: [] })
    expect([sst.sst, sst.styles, sst.date1904]).toEqual([
      '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<si><t xml:space="preserve">a&lt;</t></si><si><t xml:space="preserve"></t></si></sst>',
      { numFmts: [[164, 'x']], xfs: [0, 164] },
      undefined,
    ])
    expect(toXlsxSpec({ rels, sheets: [] }).extra).toEqual({
      'xl/_rels/workbook.xml.rels': relsXml([
        { id: 'rId1', type: `${REL}worksheet`, target: 'worksheets/sheet1.xml' },
        { id: 'rId2', type: `${REL}worksheet`, target: 'https://example.com/x.bin', external: true },
      ]),
    })
  })

  it('throws for what XLSX cannot express', () => {
    expect(() => toXlsxSpec({ sheets: [{ name: 'S', bin: Uint8Array.of(1, 0) }] })).toThrow('asXlsx cannot express bin')
    expect(() => toXlsxSpec({ sheets: [{ name: 'S', kind: 'intlMacrosheet' }] })).toThrow(
      'asXlsx cannot express intlMacrosheet',
    )
    expect(() => asXlsx({ sheets: [], extra: { 'xl/a.bin': Uint8Array.of(1) } })).toThrow(
      "asXlsx cannot express extra['xl/a.bin'] as bytes",
    )
  })
})

it('firstTable gives the first table block and throws when there is none', async () => {
  const r = asSuccess(
    await readBook(
      asXlsx({
        sheets: [{ name: 'Boş' }, { name: 'S', rows: [{ r: 2, cells: [{ c: 2, t: 'st', v: 'b' }] }] }],
      }),
    ),
  )
  expect(firstTable(r)).toMatchObject({ kind: 'table', rows: [['b']], source: { sheet: 'S', sheetNumber: 2 } })
  expect(() => firstTable({ ...r, blocks: r.blocks.filter((b) => b.kind !== 'table') })).toThrow()
  const empty = asSuccess(await readBook(asXlsx({ sheets: [] })))
  expect(() => firstTable(empty)).toThrow()
})
