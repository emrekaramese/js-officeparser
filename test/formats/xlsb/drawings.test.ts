import { describe, expect, it } from 'vitest'
import type { ExtractSuccess } from '../../../src/api/types.ts'
import { ResultBuilder } from '../../../src/core/result.ts'
import { SheetBuilder } from '../../../src/formats/sheet/builder.ts'
import { readSheet } from '../../../src/formats/xlsb/sheet.ts'
import { GENERAL_STYLES } from '../../../src/formats/xlsb/styles.ts'
import { asSuccess, concat, tt } from '../../helpers/common.ts'
import {
  brt,
  buildXlsb,
  cellSt,
  expectParity,
  firstTable,
  pkgOf,
  REL,
  readXlsbFile,
  rec,
  rowHdr,
  sheetBin,
  toXlsxSpec,
  type XlsbSpec,
  type XSheet,
  xlsxName,
} from '../../helpers/xlsb.ts'
import { buildXlsx, xdr, xlsxFiles } from '../../helpers/xlsx.ts'

const t = firstTable
/** A text box that says 'kutu metni' and a chart frame (c:chart), each in its own two-cell anchor. */
const shapeXml = xdr.textBox(['kutu metni']) + xdr.chart()
/** The source of each table block of `r`. */
const tables = (r: ExtractSuccess) =>
  r.blocks.flatMap((b) => (b.kind === 'table' && b.source.format === 'xlsx' ? [b.source] : []))
const cellOf = (v: string) => [{ r: 1, cells: [{ c: 1, t: 'st' as const, v }] }]
/** A cut record: its header declares 100 bytes the part does not have. */
const CUT = Uint8Array.of(0x01, 0x64)

describe('sheet drawings', () => {
  it('reads a text box inside a wrapper of an unknown namespace, as the XLSX reader does (D02)', async () => {
    const spec: XlsbSpec = {
      sheets: [
        {
          name: 'S',
          rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }],
          drawing: `<x:w xmlns:x="urn:example:x">${xdr.textBox(['sarılı kutu'])}</x:w>`,
        },
      ],
    }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
    expect([r.status, r.text, r.warnings]).toEqual(['ok', 'S\n\na\n\nsarılı kutu', []])
    await expectParity(spec)
  })
  it('reads text boxes of sheet drawings after the table, as the XLSX reader does', async () => {
    const spec: XlsbSpec = {
      sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }], drawing: shapeXml }],
    }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
    expect(r.text).toBe('S\n\na\n\nkutu metni')
    expect(r.blocks.at(-1)).toMatchObject({ kind: 'paragraph', source: { sheet: 'S', part: 'drawing' } })
    expect(r.warnings).toEqual([
      {
        code: 'UNSUPPORTED_CONTENT',
        message: 'Charts are not extracted',
        part: 'xl/drawings/drawing1.xml',
        kind: 'chart',
        count: 1,
      },
    ])
    await expectParity(spec)
  })

  it('reads the drawing of a sheet without cells, and of a hidden sheet only with include.hidden', async () => {
    const spec: XlsbSpec = {
      sheets: [
        { name: 'Boş', drawing: xdr.textBox(['yalnız şekil']) },
        { name: 'Gizli', state: 1, rows: cellOf('g'), drawing: xdr.textBox(['gizli şekil']) },
      ],
    }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
    expect([r.text, r.stats.sheets, r.hidden.sheets]).toEqual(['Boş\n\nyalnız şekil', 1, 1])
    const all = asSuccess(await readXlsbFile(buildXlsb(spec), { include: { hidden: true } }))
    expect(all.text).toBe('Boş\n\nyalnız şekil\n\nGizli\n\ng\n\ngizli şekil')
    await expectParity(spec)
    await expectParity(spec, { include: { hidden: true } })
  })

  it('reads no drawing of an excluded hidden sheet that a cell counted, nor of a sheet that could not be read', async () => {
    // Either drawing part, if it were read, would be skipped with PART_SKIPPED.
    const counted: XlsbSpec = {
      sheets: [{ name: 'H', state: 1, rows: cellOf('h'), drawing: xdr.textBox(['x']) }],
      extra: { 'xl/drawings/drawing1.xml': '<broken' },
    }
    expect(asSuccess(await readXlsbFile(buildXlsb(counted)))).toMatchObject({ warnings: [], hidden: { sheets: 1 } })
    await expectParity(counted)
    const rows = cellOf('a')
    const skipped: XlsbSpec = {
      // The sheet part breaks off after its BrtDrawing.
      sheets: [{ name: 'S', drawing: shapeXml, bin: concat(sheetBin({ name: 'S', rows, drawing: shapeXml }), CUT) }],
    }
    expect(asSuccess(await readXlsbFile(buildXlsb(skipped))).warnings).toEqual([
      expect.objectContaining({ code: 'PART_SKIPPED', part: 'xl/worksheets/sheet1.bin' }),
    ])
  })

  it('claims a drawing part as the XLSX reader does: a probe of an excluded hidden sheet keeps no later read from it', async () => {
    // Both sheets name drawing1.xml.
    const spec: XlsbSpec = {
      sheets: [
        { name: 'Gizli', state: 1, drawing: xdr.textBox(['ortak şekil']) },
        { name: 'G', rows: cellOf('g'), drawing: xdr.textBox(['kendi şekli']) },
        { name: 'G2', rows: cellOf('g2'), drawing: xdr.textBox(['üçüncü']) },
      ],
      extra: {
        'xl/worksheets/_rels/sheet2.bin.rels': rels(`${REL}drawing`, '../drawings/drawing1.xml'),
        'xl/worksheets/_rels/sheet3.bin.rels': rels(`${REL}drawing`, '../drawings/drawing1.xml'),
      },
    }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
    // The hidden sheet's read was a probe: G reads the part into the output, which keeps G2 from reading it again.
    expect([r.text, r.hidden.sheets]).toEqual(['G\n\ng\n\nortak şekil\n\nG2\n\ng2', 1])
    const all = asSuccess(await readXlsbFile(buildXlsb(spec), { include: { hidden: true } }))
    expect(all.text).toBe('Gizli\n\nortak şekil\n\nG\n\ng\n\nG2\n\ng2')
    await expectParity(spec)
    await expectParity(spec, { include: { hidden: true } })
  })

  const SHEET_RELS = 'xl/worksheets/_rels/sheet1.bin.rels'
  // Only a rels part that cannot be read is reported.
  it.each<[string, Pick<XlsbSpec, 'omit' | 'extra'>, string[][]]>([
    ['missing', { omit: [SHEET_RELS] }, []],
    ['not a drawing', { extra: { [SHEET_RELS]: rels(`${REL}image`, '../media/a.png') } }, []],
    ['external', { extra: { [SHEET_RELS]: rels(`${REL}drawing`, 'http://x/d.xml', true) } }, []],
    ['unreadable', { extra: { [SHEET_RELS]: '<broken' } }, [['PART_SKIPPED', SHEET_RELS]]],
  ])(
    'reads no drawing when the relationship is %s, and keeps the table, as the XLSX reader does',
    async (_, parts, warnings) => {
      const spec: XlsbSpec = { sheets: [{ name: 'S', rows: cellOf('a'), drawing: shapeXml }], ...parts }
      const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
      expect([r.text, r.warnings.map((w) => [w.code, w.part])]).toEqual(['S\n\na', warnings])
      await expectParity(spec)
    },
  )
})

describe('rich-value cells', () => {
  it('warns about rich-value cells once per sheet, counting the cells it shows, and keeps their cached value', async () => {
    const spec: XlsbSpec = {
      sheets: [
        {
          name: 'S',
          rows: [
            {
              r: 1,
              cells: [
                { c: 1, t: 'error', v: 0x0f, richValue: true },
                { c: 2, t: 'error', v: 0x0f, richValue: true },
              ],
            },
            { r: 2, hidden: true, cells: [{ c: 1, t: 'error', v: 0x0f, richValue: true }] },
          ],
        },
      ],
    }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
    expect(t(r).rows).toEqual([['#VALUE!', '#VALUE!']])
    expect(r.warnings).toEqual([
      expect.objectContaining({
        code: 'UNSUPPORTED_CONTENT',
        kind: 'richvalue',
        part: 'xl/worksheets/sheet1.bin',
        count: 2,
      }),
    ])
    const all = asSuccess(await readXlsbFile(buildXlsb(spec), { include: { hidden: true } }))
    expect(all.warnings).toEqual([expect.objectContaining({ kind: 'richvalue', count: 3 })])
    await expectParity(spec)
    await expectParity(spec, { include: { hidden: true } })
  })

  it('marks only the next cell record, never across a row header, and spends a mark on a cell past XFD', async () => {
    const valueMeta = rec(50, brt.u32(0))
    const bin = concat(
      rec(129),
      valueMeta,
      rec(145),
      rowHdr(0),
      cellSt(0, 'a'),
      valueMeta,
      cellSt(1, 'b'),
      cellSt(2, 'c'),
      valueMeta,
      rowHdr(1),
      cellSt(0, 'd'),
      // A mark on a cell past XFD is spent with it.
      valueMeta,
      cellSt(16384, 'far'),
      rowHdr(2),
      cellSt(0, 'e'),
      valueMeta,
      rec(146),
      rec(130),
    )
    const r = asSuccess(await readXlsbFile(buildXlsb({ sheets: [{ name: 'S', bin }] })))
    expect([t(r).rows, r.warnings]).toEqual([
      [
        ['a', 'b', 'c'],
        ['d', null, null],
        ['e', null, null],
      ],
      [expect.objectContaining({ kind: 'richvalue', part: 'xl/worksheets/sheet1.bin', count: 1 })],
    ])
  })

  it('counts empty rich-value cells too, none outside the sheet, and those of hidden columns only with include.hidden', async () => {
    const spec: XlsbSpec = {
      sheets: [
        {
          name: 'S',
          hiddenCols: [[3, 3]],
          rows: [
            {
              r: 1,
              cells: [
                { c: 1, t: 'st', v: 'a' },
                { c: 2, t: 'blank', richValue: true },
                { c: 3, t: 'error', v: 0x0f, richValue: true },
                { c: 16385, t: 'error', v: 0x0f, richValue: true },
              ],
            },
            { r: 1048577, cells: [{ c: 1, t: 'error', v: 0x0f, richValue: true }] },
          ],
        },
      ],
    }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
    expect([r.text, r.warnings]).toEqual(['S\n\na', [expect.objectContaining({ kind: 'richvalue', count: 1 })]])
    const all = asSuccess(await readXlsbFile(buildXlsb(spec), { include: { hidden: true } }))
    expect(all.warnings).toEqual([expect.objectContaining({ kind: 'richvalue', count: 2 })])
    await expectParity(spec)
    await expectParity(spec, { include: { hidden: true } })
  })

  it('an excluded hidden sheet gives no rich-value warning; an included one does, as the XLSX reader does', async () => {
    // The excluded sheet's first filled cell counts it and ends its reading, its row never committed.
    const spec: XlsbSpec = {
      sheets: [
        {
          name: 'G',
          state: 1,
          rows: [
            {
              r: 1,
              cells: [
                { c: 1, t: 'blank', richValue: true },
                { c: 2, t: 'error', v: 0x0f, richValue: true },
                { c: 3, t: 'blank', richValue: true },
              ],
            },
          ],
        },
      ],
    }
    const excluded = asSuccess(await readXlsbFile(buildXlsb(spec)))
    expect([excluded.warnings, excluded.hidden.sheets]).toEqual([[], 1])
    const included = asSuccess(await readXlsbFile(buildXlsb(spec), { include: { hidden: true } }))
    expect(included.warnings).toEqual([expect.objectContaining({ kind: 'richvalue', count: 3 })])
    await expectParity(spec)
    await expectParity(spec, { include: { hidden: true } })
  })

  it('a row cut in its middle gives no warning for its rich-value cells read before the cut, as the XLSX reader does', async () => {
    // 'g' widens the table past maxCells for the rows held: it cuts the sheet, and row 3, half read, is dropped whole.
    const spec: XlsbSpec = {
      sheets: [
        {
          name: 'S',
          rows: [
            { r: 1, cells: [st(1, 'a'), st(2, 'b')] },
            { r: 2, cells: [st(1, 'c'), st(2, 'd')] },
            {
              r: 3,
              cells: [
                { c: 1, t: 'blank', richValue: true },
                { ...st(2, 'e'), richValue: true },
                st(3, 'f'),
                st(4, 'g'),
              ],
            },
          ],
        },
      ],
    }
    const opts = { limits: { maxCells: 6 } }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec), opts))
    expect([r.status, r.text, r.warnings.map((w) => w.code)]).toEqual([
      'partial',
      tt('S\n\na | b\nc | d'),
      ['OUTPUT_TRUNCATED'],
    ])
    await expectParity(spec, opts)
  })

  it('a row held past maxCells, dropped when the sheet is cut later, still gives its warning, before end() gives its own', async () => {
    const spec: XlsbSpec = {
      sheets: [
        {
          name: 'S',
          rows: [
            { r: 1, cells: [st(1, 'a'), st(2, 'b')] },
            { r: 2, cells: [st(1, 'c'), st(2, 'd')] },
            { r: 3, cells: [st(1, 'e'), { ...st(2, 'f'), richValue: true }] },
            { r: 4, cells: [{ ...st(1, 'g'), richValue: true }] },
          ],
        },
      ],
    }
    const opts = { limits: { maxCells: 4 } }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec), opts))
    expect([r.status, r.text, r.warnings.map((w) => [w.code, w.count ?? w.limit])]).toEqual([
      'partial',
      tt('S\n\na | b\nc | d'),
      [
        ['UNSUPPORTED_CONTENT', 1],
        ['OUTPUT_TRUNCATED', 'maxCells'],
      ],
    ])
    await expectParity(spec, opts)
  })

  it('a sheet that fails after its rich-value cells gives PART_SKIPPED and no rich-value warning, as the XLSX reader does', async () => {
    // Rows 1 and 2 are committed before the part breaks off: their count is given only once the part is read.
    const rows = [
      { r: 1, cells: [{ c: 1, t: 'error' as const, v: 0x0f, richValue: true }] },
      { r: 2, cells: [{ c: 1, t: 'blank' as const, richValue: true }] },
    ]
    const spec: XlsbSpec = {
      sheets: [
        { name: 'S', rows },
        { name: 'T', rows: cellOf('t') },
      ],
    }
    const sheet = spec.sheets[0] as XSheet
    const xlsb = buildXlsb({ sheets: [{ name: 'S', bin: concat(sheetBin(sheet), CUT) }, spec.sheets[1] as XSheet] })
    const xlsxSpec = toXlsxSpec(spec)
    const xml = xlsxFiles(xlsxSpec)['xl/worksheets/sheet1.xml'] as string
    // The XLSX part breaks off after its rows too.
    const broken = { ...xlsxSpec.sheets[0], name: 'S', xml: xml.replace('</worksheet>', '<') }
    const xlsx = buildXlsx({ ...xlsxSpec, sheets: [broken, ...xlsxSpec.sheets.slice(1)] })
    const b = asSuccess(await readXlsbFile(xlsb))
    expect([b.status, b.text, b.warnings]).toEqual([
      'partial',
      'T\n\nt',
      [
        {
          code: 'PART_SKIPPED',
          message: 'The part could not be read and was skipped: A BIFF12 record runs past the end of the part',
          part: 'xl/worksheets/sheet1.bin',
        },
      ],
    ])
    // The same result as the XLSX reader's, but for the message, which names each format's own fault.
    expect(comparable(b)).toEqual(comparable(asSuccess(await readXlsbFile(xlsx))))
  })
})

describe('chart sheets', () => {
  it('treats chart sheets as the XLSX reader does: a warning, never opened, counted in the numbering', async () => {
    const spec: XlsbSpec = {
      sheets: [
        { name: 'A', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'x' }] }] },
        { name: 'Grafik', kind: 'chartsheet', bin: Uint8Array.of(0x01) },
        { name: 'B', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'y' }] }] },
        { name: 'Gizli grafik', kind: 'chartsheet', state: 1 },
      ],
    }
    const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
    expect(tables(r).map((s) => s.sheetNumber)).toEqual([1, 3])
    expect(r.warnings).toEqual([
      {
        code: 'UNSUPPORTED_CONTENT',
        message: 'Charts are not extracted',
        part: 'xl/chartsheets/sheet2.bin',
        kind: 'chart',
        count: 1,
      },
    ])
    // The cut part above proves the part is never opened.
    const { bin: _, ...plain } = spec.sheets[1] as XSheet
    const opened = { sheets: spec.sheets.map((s, i) => (i === 1 ? plain : s)) }
    await expectParity(opened)
    // An included hidden chart sheet is reported too.
    const all = asSuccess(await readXlsbFile(buildXlsb(spec), { include: { hidden: true } }))
    expect(all.warnings.map((w) => [w.kind, w.part])).toEqual([
      ['chart', 'xl/chartsheets/sheet2.bin'],
      ['chart', 'xl/chartsheets/sheet4.bin'],
    ])
    await expectParity(opened, { include: { hidden: true } })
  })

  it('warns once for a chart sheet part named twice, a probe of an excluded hidden sheet not counting', async () => {
    const chart = { type: `${REL}chartsheet`, target: 'chartsheets/sheet1.bin' }
    const spec: XlsbSpec = {
      sheets: [
        { name: 'Gizli', kind: 'chartsheet', state: 1 },
        { name: 'G1', kind: 'chartsheet' },
        { name: 'G2', kind: 'chartsheet' },
      ],
      rels: [
        { id: 'rId1', ...chart },
        { id: 'rId2', ...chart },
        { id: 'rId3', ...chart },
      ],
    }
    for (const include of [false, true]) {
      const r = asSuccess(await readXlsbFile(buildXlsb(spec), { include: { hidden: include } }))
      expect(r.warnings).toEqual([
        expect.objectContaining({ kind: 'chart', part: 'xl/chartsheets/sheet1.bin', count: 1 }),
      ])
      await expectParity(spec, { include: { hidden: include } })
    }
  })
})

describe('readSheet', () => {
  /** readSheet of a part `s.bin` holding `bin`, a visible sheet. */
  const read = async (bin: Uint8Array) => {
    const pkg = await pkgOf({ 's.bin': bin })
    const out = new ResultBuilder('xlsx', pkg.ctx.opts)
    const sb = new SheetBuilder(out, { name: 'S', number: 1, hidden: false })
    return readSheet(pkg, 's.bin', sb, { out, sst: [], styles: GENERAL_STYLES, date1904: false }, false)
  }
  const drawing = (id: string | undefined) => rec(550, brt.nullableWide(id))

  it('gives the relationship id of the first BrtDrawing after SheetData that has one', async () => {
    const bin = concat(
      rec(129),
      drawing('rIdBefore'),
      rec(145),
      rowHdr(0),
      drawing('rIdInside'),
      rec(146),
      drawing(undefined),
      drawing('rIdDr1'),
      drawing('rIdDr2'),
      rec(130),
    )
    expect(await read(bin)).toEqual({ drawingRelId: 'rIdDr1', probeFound: false, richValues: 0 })
    expect(await read(concat(rec(145), rec(146), drawing('')))).toEqual({
      drawingRelId: '',
      probeFound: false,
      richValues: 0,
    })
  })

  it('counts the rich-value cells of the rows committed, at the next row header and at the end of SheetData', async () => {
    const valueMeta = rec(50, brt.u32(0))
    const bin = concat(rec(145), rowHdr(0), valueMeta, cellSt(0, 'a'), rowHdr(1), valueMeta, cellSt(0, 'b'), rec(146))
    expect(await read(bin)).toEqual({ drawingRelId: undefined, probeFound: false, richValues: 2 })
  })
})

/** The relationships part of a sheet whose rIdDr1 is of `type` and leads to `target`. */
function rels(type: string, target: string, external = false): string {
  const mode = external ? ' TargetMode="External"' : ''
  return (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rIdDr1" Type="${type}" Target="${target}"${mode}/></Relationships>`
  )
}

/** A string cell in the 1-based column `c`. */
function st(c: number, v: string) {
  return { c, t: 'st' as const, v }
}

/**
 * `r` without its inputFormat, each warning's part named as the XLSX package names it (xlsxName), and the message of a
 * PART_SKIPPED warning left out.
 */
function comparable({ inputFormat: _, ...r }: ExtractSuccess) {
  return {
    ...r,
    warnings: r.warnings.map(({ message, ...w }) => ({
      ...w,
      ...(w.code === 'PART_SKIPPED' ? {} : { message }),
      ...(w.part === undefined ? {} : { part: xlsxName(w.part) }),
    })),
  }
}

it('a workbook of pictures only is partial and counts them on the drawing part, as XLSX', async () => {
  const spec: XlsbSpec = { sheets: [{ name: 'S', drawing: xdr.picture() + xdr.chart() + xdr.picture() }] }
  const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
  expect([r.status, r.text, r.warnings.map((w) => [w.code, w.kind, w.part, w.count])]).toEqual([
    'partial',
    '',
    [
      ['UNSUPPORTED_CONTENT', 'chart', 'xl/drawings/drawing1.xml', 1],
      ['UNSUPPORTED_CONTENT', 'image', 'xl/drawings/drawing1.xml', 2],
    ],
  ])
  await expectParity(spec)
})
