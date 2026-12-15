import fc from 'fast-check'
import { MAX_COLUMNS } from '../../../../src/formats/sheet/builder.ts'
import { ColumnSet } from '../../../../src/formats/sheet/columns.ts'

it('adds ranges, counts what each adds, and gives the members and their ranks as a plain set does', () => {
  const range = fc
    .tuple(fc.integer({ min: 1, max: MAX_COLUMNS }), fc.integer({ min: 0, max: 100 }))
    .map(([first, length]) => [first, Math.min(MAX_COLUMNS, first + length)] as const)
  const edge = fc.constantFrom(
    [1, 1],
    [31, 33],
    [32, 32],
    [MAX_COLUMNS, MAX_COLUMNS],
    [1, MAX_COLUMNS],
  ) as fc.Arbitrary<readonly [number, number]>
  fc.assert(
    fc.property(fc.array(fc.oneof(range, edge), { maxLength: 12 }), (ranges) => {
      const set = new ColumnSet(MAX_COLUMNS)
      const plain = new Set<number>()
      for (const [first, last] of ranges) {
        let added = 0
        for (let c = first; c <= last; c++)
          if (!plain.has(c)) {
            plain.add(c)
            added++
          }
        expect(set.add(first, last)).toBe(added)
      }
      const members = [...plain].sort((a, b) => a - b)
      expect([set.size, set.columns()]).toEqual([members.length, members])
      expect(members.map((c) => set.rank(c))).toEqual(members.map((_, i) => i))
      for (const c of [1, 2, 31, 32, 33, 64, 8191, 8192, MAX_COLUMNS, MAX_COLUMNS + 1])
        expect(set.rank(c), `rank(${c})`).toBe(members.filter((m) => m < c).length)
    }),
    { numRuns: 300 },
  )
})

it('ranks again after a change', () => {
  const set = new ColumnSet(MAX_COLUMNS)
  set.add(10, 12)
  expect(set.rank(MAX_COLUMNS + 1)).toBe(3)
  expect(set.add(5, 5)).toBe(1)
  expect([set.rank(10), set.rank(MAX_COLUMNS + 1), set.columns()]).toEqual([1, 4, [5, 10, 11, 12]])
})
