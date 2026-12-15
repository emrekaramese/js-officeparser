// A set of the columns of a sheet as bits (SheetBuilder): which columns a held cell uses, and the position of a column
// among them.

/** The number of bits set in the 32-bit integer `x`. */
function popcount(x: number): number {
  let n = x - ((x >>> 1) & 0x55555555)
  n = (n & 0x33333333) + ((n >>> 2) & 0x33333333)
  n = (n + (n >>> 4)) & 0x0f0f0f0f
  return Math.imul(n, 0x01010101) >>> 24
}

/**
 * A set of the columns 1…`max` of a sheet, one bit each: `max` / 8 bytes, made zeroed, so a sheet that uses few columns
 * costs no pass over all of them. Adding a range costs a step per 32 columns it covers, whatever it adds.
 */
export class ColumnSet {
  readonly #words: Uint32Array
  #size = 0
  /** The members in the words before each word: made by rank, dropped by a change. */
  #before: Int32Array | undefined = undefined

  constructor(max: number) {
    // Column max + 1 has a bit too, never set, so that rank(max + 1) reads a word.
    this.#words = new Uint32Array(((max + 1) >>> 5) + 1)
  }

  /** The number of members. */
  get size(): number {
    return this.#size
  }

  /** Adds columns `first`…`last` (integers, 1 ≤ first ≤ last ≤ max); returns how many of them were not members. */
  add(first: number, last: number): number {
    const words = this.#words
    const firstWord = first >>> 5
    const lastWord = last >>> 5
    let added = 0
    for (let w = firstWord; w <= lastWord; w++) {
      const low = w === firstWord ? first & 31 : 0
      const high = w === lastWord ? last & 31 : 31
      const old = words[w] as number
      const fresh = (0xffffffff >>> (31 - high)) & (0xffffffff << low) & ~old
      if (fresh === 0) continue
      words[w] = old | fresh
      added += popcount(fresh)
    }
    if (added > 0) {
      this.#size += added
      this.#before = undefined
    }
    return added
  }

  /**
   * The members below `column` (an integer, 1 ≤ column ≤ max + 1): for a member, its position in columns(). Constant
   * time once the counts of the words are made (a pass over the words after each change).
   */
  rank(column: number): number {
    const words = this.#words
    let before = this.#before
    if (before === undefined) {
      before = new Int32Array(words.length)
      for (let w = 0, n = 0; w < words.length; w++) {
        before[w] = n
        n += popcount(words[w] as number)
      }
      this.#before = before
    }
    const w = column >>> 5
    const bit = column & 31
    const below = bit === 0 ? 0 : popcount((words[w] as number) & (0xffffffff >>> (32 - bit)))
    return (before[w] as number) + below
  }

  /** The members, ascending. */
  columns(): number[] {
    const words = this.#words
    const out: number[] = []
    for (let w = 0; w < words.length; w++)
      for (let x = (words[w] as number) | 0; x !== 0; x &= x - 1) out.push((w << 5) + 31 - Math.clz32(x & -x))
    return out
  }
}
