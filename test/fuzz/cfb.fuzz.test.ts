import fc from 'fast-check'
import { cfb, fib } from '../helpers/cfb.ts'
import { check, FUZZ } from './_check.ts'

// Weighs the header fields: the sector shifts (0x1E, 0x20) and the FAT, directory, MiniFAT and DIFAT fields
// (0x2C–0x4C).
it('A4: never throws on mutated CFB containers', async () => {
  const base = cfb({ WordDocument: fib(false), big: new Uint8Array(6000).fill(1), small: new Uint8Array(100) })
  const hot = [0x1e, 0x1f, 0x20, 0x21, ...Array.from({ length: 0x4c - 0x2c + 1 }, (_, i) => 0x2c + i)]
  const offset = fc.oneof(
    { weight: 3, arbitrary: fc.constantFrom(...hot) },
    { weight: 1, arbitrary: fc.nat(base.length - 1) },
  )
  await fc.assert(
    fc.asyncProperty(
      fc.array(fc.tuple(offset, fc.integer({ min: 0, max: 255 })), { minLength: 1, maxLength: 12 }),
      async (flips) => {
        const b = base.slice()
        for (const [i, v] of flips) b[i] = v
        await check(b)
      },
    ),
    FUZZ,
  )
})
