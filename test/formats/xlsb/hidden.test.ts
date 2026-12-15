import { describe, expect, it } from 'vitest'
import { asSuccess, concat } from '../../helpers/common.ts'
import {
  brt,
  buildXlsb,
  cellSt,
  expectParity,
  firstTable,
  readXlsbFile,
  rec,
  rowHdr,
  type XlsbSpec,
} from '../../helpers/xlsb.ts'

const t = firstTable
const three: XlsbSpec = {
  sheets: [
    { name: 'Görünür', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'g' }] }] },
    {
      name: 'Gizli',
      state: 1,
      rows: [
        { r: 1, cells: [{ c: 1, t: 'st', v: 'h' }] },
        { r: 2, hidden: true, cells: [{ c: 1, t: 'st', v: 'hr' }] },
      ],
    },
    { name: 'Çok gizli', state: 2, rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'v' }] }] },
  ],
}
const rowsCols: XlsbSpec = {
  sheets: [
    {
      name: 'S',
      hiddenCols: [
        [2, 2],
        [5, 16384],
      ],
      rows: [
        {
          r: 1,
          cells: [
            { c: 1, t: 'st', v: 'a' },
            { c: 2, t: 'st', v: 'gizli sütun' },
            { c: 3, t: 'st', v: 'c' },
          ],
        },
        { r: 2, hidden: true, cells: [{ c: 1, t: 'st', v: 'gizli satır' }] },
        { r: 3, cells: [{ c: 1, t: 'st', v: 'd' }] },
        { r: 4, hidden: true, cells: [] },
      ],
    },
  ],
}
const merged: XlsbSpec = {
  sheets: [
    {
      name: 'S',
      merges: [[1, 1, 2, 2]],
      rows: [
        {
          r: 1,
          cells: [
            { c: 1, t: 'st', v: 'birleşik' },
            { c: 2, t: 'st', v: 'x' },
            { c: 3, t: 'st', v: 'c' },
          ],
        },
        {
          r: 2,
          cells: [
            { c: 1, t: 'st', v: 'y' },
            { c: 3, t: 'st', v: 'd' },
          ],
        },
      ],
    },
  ],
}

const cellsAbc: XlsbSpec['sheets'][number]['rows'] = [
  {
    r: 1,
    cells: [
      { c: 1, t: 'st', v: 'a' },
      { c: 2, t: 'st', v: 'b' },
      { c: 3, t: 'st', v: 'c' },
      { c: 4, t: 'st', v: 'd' },
      { c: 5, t: 'st', v: 'e' },
    ],
  },
  {
    r: 2,
    cells: [
      { c: 1, t: 'st', v: 'f' },
      { c: 2, t: 'st', v: 'g' },
    ],
  },
]
const withCols = (hiddenCols: Array<[number, number]>): XlsbSpec => ({
  sheets: [{ name: 'S', hiddenCols, rows: cellsAbc }],
})
const withMerges = (merges: Array<[number, number, number, number]>): XlsbSpec => ({
  sheets: [{ name: 'S', merges, rows: cellsAbc }],
})

describe('hidden content and merged cells', () => {
  it('leaves hidden and very hidden sheets out by default and counts each once', async () => {
    const r = asSuccess(await readXlsbFile(buildXlsb(three)))
    expect(r.text).toBe('Görünür\n\ng')
    expect(r.hidden).toMatchObject({ found: true, included: false, sheets: 2, rows: 0, columns: 0 })
  })

  it('includes them with include.hidden, marked hidden', async () => {
    const r = asSuccess(await readXlsbFile(buildXlsb(three), { include: { hidden: true } }))
    const sources = r.blocks.flatMap((b) => (b.kind === 'table' && b.source.format === 'xlsx' ? [b.source] : []))
    expect(sources.map((s) => [s.sheet, s.hidden])).toEqual([
      ['Görünür', false],
      ['Gizli', true],
      ['Çok gizli', true],
    ])
  })

  it('stops reading an excluded hidden sheet at its first filled cell', async () => {
    const spec: XlsbSpec = {
      sheets: [
        { name: 'V', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'v' }] }] },
        // A cut record after the cell.
        { name: 'H', state: 1, bin: concat(rec(145), rowHdr(0), cellSt(0, 'h'), Uint8Array.of(0x01, 0x64)) },
      ],
    }
    expect(await readXlsbFile(buildXlsb(spec))).toMatchObject({
      status: 'ok',
      text: 'V\n\nv',
      hidden: { sheets: 1 },
      warnings: [],
    })
    expect(await readXlsbFile(buildXlsb(spec), { include: { hidden: true } })).toMatchObject({
      status: 'partial',
      warnings: [{ code: 'PART_SKIPPED', part: 'xl/worksheets/sheet2.bin' }],
    })
  })

  it('hides rows and columns; empty hidden ranges count nothing', async () => {
    const r = asSuccess(await readXlsbFile(buildXlsb(rowsCols)))
    expect([t(r).rowNumbers, t(r).columnNumbers]).toEqual([
      [1, 3],
      [1, 3],
    ])
    expect(r.hidden).toMatchObject({ rows: 1, columns: 1, sheets: 0 })
    const all = asSuccess(await readXlsbFile(buildXlsb(rowsCols), { include: { hidden: true } }))
    expect([t(all).hiddenRows, t(all).hiddenColumns]).toEqual([[2], [2]])
  })

  it('ignores column info after the sheet data', async () => {
    const bin = concat(
      rec(145),
      rowHdr(0),
      cellSt(0, 'a'),
      cellSt(1, 'b'),
      rec(146),
      rec(60, brt.u32(0), brt.u32(0), brt.u32(2304), brt.u32(0), brt.u16(1)),
    )
    const r = asSuccess(await readXlsbFile(buildXlsb({ sheets: [{ name: 'S', bin }] })))
    expect([r.status, t(r).rows, r.hidden.columns]).toEqual(['ok', [['a', 'b']], 0])
  })

  it('keeps a merged value in the top-left cell only', async () => {
    const r = asSuccess(await readXlsbFile(buildXlsb(merged)))
    // Column 2 holds no filled cell once the merge empties it: it is left out.
    expect([t(r).rows, t(r).columnNumbers]).toEqual([
      [
        ['birleşik', 'c'],
        [null, 'd'],
      ],
      [1, 3],
    ])
    await expectParity(merged)
  })

  it.each([
    [three, {}],
    [three, { include: { hidden: true } }],
    [rowsCols, {}],
    [rowsCols, { include: { hidden: true } }],
  ])('agrees with the XLSX reader on hidden content (%#)', (spec, opts) => expectParity(spec, opts))

  it('ignores column info that sits inside the sheet data, before the first cell', async () => {
    const bin = concat(
      rec(145),
      rec(60, brt.u32(0), brt.u32(0), brt.u32(2304), brt.u32(0), brt.u16(1)),
      rowHdr(0),
      cellSt(0, 'a'),
      cellSt(1, 'b'),
      rec(146),
    )
    const r = asSuccess(await readXlsbFile(buildXlsb({ sheets: [{ name: 'S', bin }] })))
    expect([r.status, t(r).rows, r.hidden.columns]).toEqual(['ok', [['a', 'b']], 0])
  })

  it('merges a reversed range as XLSX does (the builder swaps the corners)', async () => {
    const spec = withMerges([[2, 2, 1, 1]])
    // Column 2 holds no filled cell once the merge empties it: it is left out.
    const r = t(asSuccess(await readXlsbFile(buildXlsb(spec))))
    expect([r.rows, r.columnNumbers]).toEqual([[['a', 'c', 'd', 'e']], [1, 3, 4, 5]])
    await expectParity(spec)
  })

  it('ignores a merge that reaches past the sheet, as XLSX does', async () => {
    for (const merges of [[[1, 1, 1048577, 2]], [[1, 1, 2, 16385]]] as Array<Array<[number, number, number, number]>>) {
      const spec = withMerges(merges)
      expect(t(asSuccess(await readXlsbFile(buildXlsb(spec)))).rows).toEqual([
        ['a', 'b', 'c', 'd', 'e'],
        ['f', 'g', null, null, null],
      ])
      await expectParity(spec)
    }
  })

  it.each([
    ['reversed', [[5, 2]], [1]],
    ['colLast past XFD', [[4, 16385]], [1, 2, 3]],
    ['colFirst past XFD', [[16385, 16386]], [1, 2, 3, 4, 5]],
  ] as Array<[string, Array<[number, number]>, number[]]>)(
    'column info %s agrees with XLSX',
    async (_name, cols, kept) => {
      const spec = withCols(cols)
      const r = asSuccess(await readXlsbFile(buildXlsb(spec)))
      expect(t(r).columnNumbers).toEqual(kept)
      await expectParity(spec)
      await expectParity(spec, { include: { hidden: true } })
    },
  )
})
