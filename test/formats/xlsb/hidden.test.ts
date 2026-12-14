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
    expect(t(r).rows).toEqual([
      ['birleşik', null, 'c'],
      [null, null, 'd'],
    ])
    await expectParity(merged)
  })

  it.each([
    [three, {}],
    [three, { include: { hidden: true } }],
    [rowsCols, {}],
    [rowsCols, { include: { hidden: true } }],
  ])('agrees with the XLSX reader on hidden content (%#)', (spec, opts) => expectParity(spec, opts))
})
