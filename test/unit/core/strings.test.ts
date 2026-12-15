import { detach, StringJoiner, tidy } from '../../../src/core/strings.ts'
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

describe('StringJoiner', () => {
  it('joins the appended pieces in order and starts again empty after take', () => {
    for (const n of [0, 1, 2, 1023, 1024, 1025, 2048, 5000]) {
      const joiner = new StringJoiner()
      let expected = ''
      for (let i = 0; i < n; i++) {
        const piece = i % 7 === 3 ? '' : `${i}é𝄞,`
        joiner.append(piece)
        expected += piece
      }
      expect(joiner.length, `${n} pieces`).toBe(expected.length)
      expect(joiner.take(), `${n} pieces`).toBe(expected)
      expect(joiner.length).toBe(0)
      expect(joiner.take()).toBe('')
    }
  })
  it('returns a lone piece as it was given', () => {
    const joiner = new StringJoiner()
    const piece = bigString(0, 100).slice(3, 90)
    joiner.append('')
    joiner.append(piece)
    expect(joiner.take()).toBe(piece)
  })
  it('holds about the length of the text however small the pieces are (Node)', () => {
    const PIECES = 1 << 20
    /** The memory retained while `join` holds PIECES one-character pieces, and by its result. */
    const retained = (join: (pieces: number) => { held: () => void; result: () => string }) => {
      const base = retainedBytes()
      const run = join(PIECES)
      const held = retainedBytes() - base
      const text = run.result()
      const kept = retainedBytes() - base
      expect(text).toHaveLength(PIECES)
      run.held()
      return { held, kept }
    }
    // The control shows that `+=` costs a 32-byte string node per piece here, so the test can see the difference.
    const rope = retained((n) => {
      let s = 'x'.repeat(16)
      for (let i = 16; i < n; i++) s += '<'
      return { held: () => s.length, result: () => s }
    })
    expect(rope.held).toBeGreaterThanOrEqual(24 * MiB)
    const joined = retained((n) => {
      const joiner = new StringJoiner()
      for (let i = 0; i < n; i++) joiner.append('<')
      return { held: () => joiner.length, result: () => joiner.take() }
    })
    expect(joined.held).toBeLessThan(4 * MiB)
    expect(joined.kept).toBeLessThan(4 * MiB)
  })
})

it('tidy turns control characters into spaces and cuts a long text', () => {
  expect(tidy('a\nb\u001b[2Jc\u0085d')).toBe('a b [2Jc d')
  expect(tidy('kısa metin')).toBe('kısa metin')
  const long = tidy('x'.repeat(5000))
  expect([long.length, long.endsWith('…')]).toEqual([1025, true])
  expect(tidy('abcdef', 3)).toBe('abc…')
})
