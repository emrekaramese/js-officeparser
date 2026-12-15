// Node only (test/helpers/heap.ts): a chunked list holds about what it is given, in chunks it never copies.
import { ChunkedInt32, ChunkedList } from '../../../src/core/chunked.ts'
import { MiB, retainedBytes } from '../../helpers/heap.ts'

it('keeps what is pushed across chunk borders', () => {
  const ints = new ChunkedInt32()
  const list = new ChunkedList<string>()
  for (let i = 0; i < 200_000; i++) {
    ints.push(i * 3 - 7)
    list.push(`v${i}`)
  }
  expect([ints.length, ints.at(0), ints.at(65_535), ints.at(65_536), ints.at(199_999)]).toEqual([
    200_000, -7, 196_598, 196_601, 599_990,
  ])
  expect([list.length, list.at(65_536), list.at(199_999)]).toEqual([200_000, 'v65536', 'v199999'])
  ints.set(65_536, 5)
  list.set(0, 'x')
  expect([ints.at(65_536), list.at(0)]).toEqual([5, 'x'])
})
it('an empty list holds nothing, and a million integers about four megabytes', () => {
  const before = retainedBytes()
  const empty = Array.from({ length: 1000 }, () => new ChunkedInt32())
  expect(retainedBytes() - before).toBeLessThan(MiB)
  const ints = new ChunkedInt32()
  for (let i = 0; i < 1_000_000; i++) ints.push(i)
  expect(retainedBytes() - before).toBeLessThan(6 * MiB)
  expect([empty.length, ints.length]).toEqual([1000, 1_000_000])
})
