import { detach } from '../../../src/core/strings.ts'
import { bigString, MiB, retainedBytes } from '../../helpers/heap.ts'

it('returns a string equal to its argument', () => {
  for (const s of ['', 'a', 'twelve chars', 'thirteen char', bigString(0, 100).slice(3, 90), `${'x'.repeat(20)}é𝄞`])
    expect(detach(s)).toBe(s)
})

it('keeps no larger parent string alive (Node)', () => {
  /** Keeps a 20-character slice of each of 64 strings of 1 MiB, passed through `keep`; returns the memory retained. */
  const retained = (keep: (s: string) => string): number => {
    const before = retainedBytes()
    const kept: string[] = []
    for (let i = 0; i < 64; i++) kept.push(keep(bigString(i).slice(1000, 1020)))
    const grown = retainedBytes() - before
    expect(kept.every((s, i) => s === String.fromCharCode(97 + (i % 26)).repeat(20))).toBe(true)
    return grown
  }
  // The control shows that this engine keeps the parent of a plain slice alive, so the test can see the difference.
  expect(retained((s) => s)).toBeGreaterThanOrEqual(48 * MiB)
  expect(retained(detach)).toBeLessThan(16 * MiB)
})
