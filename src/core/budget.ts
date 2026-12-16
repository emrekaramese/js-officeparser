import { DocError } from '../api/errors'
import type { Limits } from '../api/types'

/**
 * Counts the decompressed bytes of one extraction against `maxEntryBytes` (one part) and `maxTotalBytes` (all parts
 * together). The work done grows with the bytes charged.
 */
export class ByteBudget {
  readonly #maxEntryBytes: number
  readonly #maxTotalBytes: number
  #totalBytes: number

  /** A budget of `limits` with `totalBytes` charged already (another budget's total at some point, say). */
  constructor(limits: Limits, totalBytes = 0) {
    this.#maxEntryBytes = limits.maxEntryBytes
    this.#maxTotalBytes = limits.maxTotalBytes
    this.#totalBytes = totalBytes
  }

  /** Decompressed bytes charged so far, across all parts. */
  get totalBytes(): number {
    return this.#totalBytes
  }

  /**
   * Charges `delta` newly decompressed bytes of `part`, whose decompressed size so far is `entryBytes` (`delta`
   * included). Throws DocError LIMIT_EXCEEDED with `part` set: `limit: 'maxEntryBytes'` when the part is larger
   * than maxEntryBytes, otherwise `limit: 'maxTotalBytes'` when the total is larger than maxTotalBytes.
   */
  charge(part: string, entryBytes: number, delta: number): void {
    this.#totalBytes += delta
    if (entryBytes > this.#maxEntryBytes)
      throw new DocError(
        'LIMIT_EXCEEDED',
        `Part "${part}" is larger than maxEntryBytes (${this.#maxEntryBytes} bytes) when decompressed`,
        { part, limit: 'maxEntryBytes' },
      )
    if (this.#totalBytes > this.#maxTotalBytes)
      throw new DocError(
        'LIMIT_EXCEEDED',
        `The decompressed parts are larger than maxTotalBytes (${this.#maxTotalBytes} bytes) in total; the limit was reached in part "${part}"`,
        { part, limit: 'maxTotalBytes' },
      )
  }
}

/**
 * What a reader is charged for each item it holds while it reads, in bytes (see HeldBudget): an estimate of the memory
 * the item keeps alive, measured on V8. A value is only ever raised: counting too much is safe.
 */
export const HELD: Readonly<{
  /** A shared string: 32, plus 2 per UTF-16 code unit of its text. */
  sharedString: number
  /** A cell format: an XLSX `x:cellXfs/x:xf`, an XLSB BrtXF of the CellXFs block. */
  cellFormat: number
  /** A custom number format, once per id. */
  numberFormat: number
  /** The pattern of a custom number format (XP-3): 448, plus 2 per UTF-16 code unit of its texts (patternBytes). */
  numberPattern: number
  /** A point of a SmartArt data model. */
  diagramPoint: number
  /** A connection of a SmartArt data model. */
  diagramConnection: number
  /** A Word style. */
  wordStyle: number
  /** A Word numbering definition: a `w:num` or a `w:abstractNum`. */
  wordNum: number
  /** A level of a Word numbering definition. */
  wordLevel: number
  /** A character of an XML tag held across the chunks of a part. */
  tagChar: number
}> = Object.freeze({
  sharedString: 32,
  cellFormat: 24,
  numberFormat: 64,
  numberPattern: 448,
  diagramPoint: 192,
  diagramConnection: 144,
  wordStyle: 320,
  wordNum: 288,
  wordLevel: 96,
  tagChar: 3,
})

/**
 * Counts what the readers of one extraction hold in memory besides the output against `maxHeldBytes`, each item at
 * its HELD cost. An item held for the whole document is charged once; one held for a part of the document is given
 * back (release) when that part is done or skipped. `Infinity` is unlimited.
 */
export class HeldBudget {
  readonly #maxHeldBytes: number
  #bytes = 0

  constructor(limits: Limits) {
    this.#maxHeldBytes = limits.maxHeldBytes
  }

  /** Bytes charged now. */
  get bytes(): number {
    return this.#bytes
  }

  /**
   * Adds `bytes`, then throws DocError LIMIT_EXCEEDED `{ part, limit: 'maxHeldBytes' }` when more than maxHeldBytes
   * are charged.
   */
  charge(part: string, bytes: number): void {
    this.#bytes += bytes
    if (this.#bytes > this.#maxHeldBytes)
      throw new DocError(
        'LIMIT_EXCEEDED',
        `The document makes the reader hold more than maxHeldBytes (${this.#maxHeldBytes} bytes); the limit was reached in part "${part}"`,
        { part, limit: 'maxHeldBytes' },
      )
  }

  /** Gives back `bytes`; never below 0. */
  release(bytes: number): void {
    this.#bytes = Math.max(0, this.#bytes - bytes)
  }
}
