// Node only (test/helpers/heap.ts): the run store holds a sheet's rows and runs in flat chunked lists.
import { RunStore } from '../../../../src/formats/sheet/store.ts'
import { MiB, retainedBytes } from '../../../helpers/heap.ts'

it('holds rows and their runs in reading order', () => {
  const s = new RunStore()
  s.addRow(2, false)
  s.addRun(2, 1, 'Ürün', 'Ürün')
  s.addRun(4, 3, 7, '7')
  s.addRow(5, true)
  s.addRun(1, 1, true, 'TRUE')
  expect([s.rows, s.runs]).toEqual([2, 3])
  expect([s.rowNumber(0), s.rowHidden(0), s.runFrom(0), s.runTo(0)]).toEqual([2, false, 0, 2])
  expect([s.rowNumber(1), s.rowHidden(1), s.runFrom(1), s.runTo(1)]).toEqual([5, true, 2, 3])
  expect([s.column(1), s.count(1), s.value(1), s.display(1)]).toEqual([4, 3, 7, '7'])
  expect(s.row(0)).toEqual({
    row: 2,
    hidden: false,
    runs: [
      { column: 2, count: 1, value: 'Ürün', display: 'Ürün' },
      { column: 4, count: 3, value: 7, display: '7' },
    ],
  })
})
it('a repeated row shares the runs of the row before it until it gets a run of its own', () => {
  const s = new RunStore()
  s.addRow(1, true)
  s.addRun(1, 2, 'a', 'a')
  s.repeatRow(2)
  s.repeatRow(3)
  expect([s.runs, s.runFrom(1), s.runFrom(2), s.runTo(2), s.rowHidden(2)]).toEqual([1, 0, 0, 1, true])
  s.addRun(5, 1, 'b', 'b')
  expect([s.runs, s.runFrom(1), s.runTo(1), s.runFrom(2), s.runTo(2)]).toEqual([3, 0, 1, 1, 3])
  expect(s.row(2).runs).toEqual([
    { column: 1, count: 2, value: 'a', display: 'a' },
    { column: 5, count: 1, value: 'b', display: 'b' },
  ])
  expect(s.row(1).runs).toEqual([{ column: 1, count: 2, value: 'a', display: 'a' }])
})
it('packs the last column and the widest run', () => {
  const s = new RunStore()
  s.addRow(1, false)
  s.addRun(1, 16_384, 1, '1')
  s.addRow(2, false)
  s.addRun(16_384, 1, 2, '2')
  expect([s.column(0), s.count(0), s.column(1), s.count(1)]).toEqual([1, 16_384, 16_384, 1])
})
it('setRuns points a row at new runs and leaves the other rows alone; clearDisplay forgets a text', () => {
  const s = new RunStore()
  s.addRow(1, false)
  s.addRun(1, 3, 'a', 'a')
  s.repeatRow(2)
  s.setRuns(0, [{ column: 1, count: 1, value: 'a', display: 'a' }])
  s.setRuns(1, [])
  expect([s.row(0).runs, s.runFrom(1) === s.runTo(1)]).toEqual([
    [{ column: 1, count: 1, value: 'a', display: 'a' }],
    true,
  ])
  s.clearDisplay(s.runFrom(0))
  expect(s.display(s.runFrom(0))).toBe('')
})
it('a million one-cell rows are held in under 40 MiB', () => {
  const before = retainedBytes()
  const s = new RunStore()
  for (let r = 1; r <= 1_000_000; r++) {
    s.addRow(r, false)
    s.addRun(1, 1, 7, '7')
  }
  expect(retainedBytes() - before).toBeLessThan(40 * MiB)
  expect(s.rows).toBe(1_000_000)
})
