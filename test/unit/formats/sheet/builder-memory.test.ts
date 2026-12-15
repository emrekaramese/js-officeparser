// Node only (test/helpers/heap.ts): what a sheet holds while it is read is about 21 bytes a cell and 12 a row.
import { resolveOptions } from '../../../../src/api/options.ts'
import { ResultBuilder } from '../../../../src/core/result.ts'
import { SheetBuilder } from '../../../../src/formats/sheet/builder.ts'
import { MiB, retainedBytes } from '../../../helpers/heap.ts'

const sheet = () =>
  new SheetBuilder(new ResultBuilder('xlsx', resolveOptions({})), { name: 'S', number: 1, hidden: false })

it('holds a million filled cells, ten a row, in under 32 MiB', () => {
  const before = retainedBytes()
  const sb = sheet()
  let taken = 0
  for (let r = 1; r <= 100_000; r++) for (let c = 1; c <= 10; c++) if (sb.cells(r, c, 1, 7, '7')) taken++
  expect(retainedBytes() - before).toBeLessThan(32 * MiB)
  // Used after the measure, so that the builder is still reachable when it is taken.
  expect([taken, sb.cells(100_001, 1, 1, 7, '7')]).toEqual([1_000_000, true])
})
it('holds 300,000 one-cell rows in under 16 MiB', () => {
  const before = retainedBytes()
  const sb = sheet()
  let taken = 0
  for (let r = 1; r <= 300_000; r++) if (sb.cells(r, 1, 1, 7, '7')) taken++
  expect(retainedBytes() - before).toBeLessThan(16 * MiB)
  expect([taken, sb.cells(300_001, 1, 1, 7, '7')]).toEqual([300_000, true])
})
