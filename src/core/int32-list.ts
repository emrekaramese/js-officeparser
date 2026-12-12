/** A list of 32-bit integers that grows as they are pushed: one typed array, doubled when full. */
export class Int32List {
  #items = new Int32Array(16)
  #length = 0

  get length(): number {
    return this.#length
  }

  push(value: number): void {
    if (this.#length === this.#items.length) {
      const grown = new Int32Array(2 * this.#length)
      grown.set(this.#items)
      this.#items = grown
    }
    this.#items[this.#length++] = value
  }

  /** The integer at `index`, which is below `length`. */
  at(index: number): number {
    return this.#items[index] as number
  }

  /** The integers pushed, in order, in an array of their own of exactly that length. */
  toArray(): Int32Array {
    return this.#items.slice(0, this.#length)
  }
}
