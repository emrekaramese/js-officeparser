// Lists that grow without copying: their items sit in fixed chunks of CHUNK items, each made at the first write to
// it. An empty list holds no chunk, and growing never moves what is held, so a list costs about its items however it
// grew (a doubled array costs up to three times its items while it grows, and keeps up to twice).

/** log2 of the items of a chunk. */
const SHIFT = 16

/** The items of a chunk: 65,536. */
const CHUNK = 1 << SHIFT

/** The place of an item in its chunk. */
const MASK = CHUNK - 1

/** A list of 32-bit integers in chunks of 65,536 (an Int32Array each, 256 KiB). */
export class ChunkedInt32 {
  readonly #chunks: Int32Array[] = []
  #length = 0

  get length(): number {
    return this.#length
  }

  push(value: number): void {
    const index = this.#length
    let chunk = this.#chunks[index >>> SHIFT]
    if (chunk === undefined) {
      chunk = new Int32Array(CHUNK)
      this.#chunks.push(chunk)
    }
    chunk[index & MASK] = value
    this.#length = index + 1
  }

  /** The integer at `index`, which is below `length`. */
  at(index: number): number {
    return (this.#chunks[index >>> SHIFT] as Int32Array)[index & MASK] as number
  }

  /** Sets the integer at `index`, which is below `length`. */
  set(index: number, value: number): void {
    const chunk = this.#chunks[index >>> SHIFT] as Int32Array
    chunk[index & MASK] = value
  }
}

/** A list of values in chunks of 65,536 (an array each, made at its full length). */
export class ChunkedList<T> {
  readonly #chunks: T[][] = []
  #length = 0

  get length(): number {
    return this.#length
  }

  push(value: T): void {
    const index = this.#length
    let chunk = this.#chunks[index >>> SHIFT]
    if (chunk === undefined) {
      chunk = new Array<T>(CHUNK)
      this.#chunks.push(chunk)
    }
    chunk[index & MASK] = value
    this.#length = index + 1
  }

  /** The value at `index`, which is below `length`. */
  at(index: number): T {
    return (this.#chunks[index >>> SHIFT] as T[])[index & MASK] as T
  }

  /** Sets the value at `index`, which is below `length`. */
  set(index: number, value: T): void {
    const chunk = this.#chunks[index >>> SHIFT] as T[]
    chunk[index & MASK] = value
  }
}
