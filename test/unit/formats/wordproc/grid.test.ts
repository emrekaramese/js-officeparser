import { resolveOptions } from '../../../../src/api/options.ts'
import { ResultBuilder } from '../../../../src/core/result.ts'
import { TableGrid } from '../../../../src/formats/wordproc/grid.ts'

const row = (g: TableGrid, ...cells: Array<[string | null, number]>) => {
  g.beginRow()
  for (const [v, n] of cells) g.cell(v, n)
  g.endRow()
}

it('puts a value top-left and null over the rest of its span; covered and skipped positions are null', () => {
  const g = new TableGrid(3, 100)
  row(g, ['a', 1], ['b', 2])
  g.beginRow()
  g.covered(1)
  g.cell('c', 1)
  g.endRow()
  g.beginRow()
  g.skip(1)
  g.cell('x', 1)
  g.endRow()
  expect(g.rows()).toEqual([
    ['a', 'b', null],
    [null, 'c', null],
    [null, 'x', null],
  ])
  expect(g.cut).toBe(false)
})
it('caps a span to the known columns left in the row', () => {
  const g = new TableGrid(2, 100)
  row(g, ['a', 1_000_000_000])
  row(g, ['b', 1], ['c', 5])
  expect(g.rows()).toEqual([
    ['a', null],
    ['b', 'c'],
  ])
})
it('keeps a cell past the known columns', () => {
  const g = new TableGrid(2, 100)
  row(g, ['a', 1], ['b', 1], ['c', 1])
  expect(g.rows()).toEqual([['a', 'b', 'c']])
})
it('without known columns the widest row sets the width, and a span is at most 1024', () => {
  const g = new TableGrid(undefined, 1e7)
  row(g, ['a', 1])
  row(g, ['b', 1], ['c', 1])
  expect(g.rows()).toEqual([
    ['a', null],
    ['b', 'c'],
  ])
  const h = new TableGrid(undefined, 1e7)
  row(h, ['x', 1e9])
  expect(h.rows()[0]).toHaveLength(1024)
})
it('reads a span below 1 or not finite as 1', () => {
  const g = new TableGrid(3, 100)
  row(g, ['a', 0], ['b', -2], ['c', Number.NaN])
  expect(g.rows()).toEqual([['a', 'b', 'c']])
})
it('holds the rows addTable can output and the first it cannot', () => {
  const g = new TableGrid(2, 5)
  for (let i = 0; i < 10; i++) row(g, [`r${i}`, 1], ['x', 1])
  expect(g.rows()).toEqual([
    ['r0', 'x'],
    ['r1', 'x'],
    ['r2', 'x'],
  ])
  expect(g.cut).toBe(true)
})
it('adds one internal row for text found only past the returned rows, so the table is cut, not dropped', () => {
  const g = new TableGrid(2, 3)
  for (let i = 0; i < 6; i++) row(g, [i === 5 ? 'z' : '', 1], [null, 1])
  expect(g.rows()).toEqual([
    ['', null],
    ['', null],
    ['z', null],
  ])
  const out = new ResultBuilder('docx', resolveOptions({ limits: { maxCells: 3 } }))
  expect(out.addTable({ rows: g.rows(), path: [], source: { format: 'docx', part: 'body' } })).toBe('stopped')
  expect(out.finish({}).warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' })])
})
it('stores no more rows however long the table is', () => {
  const g = new TableGrid(3, 10)
  for (let i = 0; i < 100_000; i++) row(g, ['a', 1], ['b', 1], ['c', 1])
  expect(g.rows()).toHaveLength(4)
})
it('clamps a skip like a span; text past the positions a row can hold makes an internal row (gridBefore=2147483647)', () => {
  const known = new TableGrid(3, 100)
  known.beginRow()
  known.skip(2_147_483_647)
  known.cell('x', 1)
  known.endRow()
  expect([known.rows(), known.cut]).toEqual([[[null, null, null, 'x']], false])
  const unknown = new TableGrid(undefined, 100)
  unknown.beginRow()
  unknown.skip(2_147_483_647)
  unknown.cell('x', 1)
  unknown.endRow()
  expect(unknown.rows()).toEqual([Array(101).fill(null), ['x', ...Array(100).fill(null)]])
  expect(unknown.cut).toBe(true)
})
it('a row with no cells has no width, is not stored and does not divide by zero', () => {
  const g = new TableGrid(undefined, 100)
  for (let i = 0; i < 1_000_000; i++) {
    g.beginRow()
    g.endRow()
  }
  expect([g.rows(), g.cut]).toEqual([[], false])
  row(g, ['son', 1])
  expect(g.rows()).toEqual([['son']])
})
