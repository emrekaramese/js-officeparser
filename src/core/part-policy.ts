import { DocError } from '../api/errors'
import { type ResultBuilder, StopReading } from './result'

/**
 * Whether `err` only makes the part being read unreadable, so a part that may be skipped is skipped (spec §5.3): a
 * DocError CORRUPT or ENCRYPTED that is not a structural ZIP problem (`format: 'zip'`). Security limits
 * (LIMIT_EXCEEDED), structural ZIP problems, aborts, input read errors and every other error are never skipped.
 */
export function isSkippable(err: unknown): err is DocError {
  return err instanceof DocError && (err.code === 'CORRUPT' || err.code === 'ENCRYPTED') && err.format !== 'zip'
}

/**
 * Reads a part that may be skipped (spec §5.3) with `fn`, which writes its blocks to `out`. Resolves to true when the
 * part was read, or read as far as the output budget allows (StopReading); to false when it could not be read for a
 * skippable reason (see isSkippable): the blocks it added are rolled back and a PART_SKIPPED warning is added. Once
 * the output has stopped no part is read (spec §9): `fn` is not called and the result is true.
 *
 * Rejects with `signal.reason` when `fn` fails after the signal was aborted, and with every error that is not
 * skippable (a structural ZIP problem, LIMIT_EXCEEDED, an input read error, a bug) as it is.
 */
export async function readSecondary(out: ResultBuilder, part: string, fn: () => Promise<void>): Promise<boolean> {
  if (out.stopped) return true
  const mark = out.mark()
  try {
    await fn()
    return true
  } catch (err) {
    if (out.signal?.aborted) throw out.signal.reason
    if (err instanceof StopReading) return true
    if (!isSkippable(err)) throw err
    // No half-read part stays in the output.
    out.rollback(mark)
    out.skipPart(part, err.message)
    return false
  }
}
