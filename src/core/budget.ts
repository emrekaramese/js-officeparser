import { DocError } from '../api/errors'
import type { Limits } from '../api/types'

/**
 * Counts the decompressed bytes of one extraction against `maxEntryBytes` (one part) and `maxTotalBytes` (all
 * parts together). `maxTotalBytes` is also the bound on the work done (spec §5.2).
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
