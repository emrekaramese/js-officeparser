import { DocError } from '../api/errors'
import type { OpcPackage } from '../opc/package'
import { relsPartFor } from '../opc/part-name'
import type { Relationship } from '../opc/rels'
import { clip } from '../xml/tokenizer'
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
 * `part` as a warning names it. A part the package holds is named as it is; one it does not hold is only a
 * relationship's target, as long as the document makes it, so it is clipped like any document text a message quotes
 * (spec §9: a small file cannot produce a huge result).
 */
export function shownPart(pkg: OpcPackage, part: string): string {
  return pkg.has(part) ? part : clip(part)
}

/**
 * Reads a part that may be skipped (spec §5.3) with `fn`, which writes its blocks to `out`. Resolves to true when the
 * part was read, or read as far as the output budget allows (StopReading); to false when it could not be read for a
 * skippable reason (see isSkippable): the blocks it added are rolled back and a PART_SKIPPED warning names `part`
 * (which a caller passes through shownPart when it comes from a relationship). Once
 * the output has stopped no part is read (spec §9): `fn` is not called and the result is true. The one exception is
 * `afterStop`: a part read for a place that precedes the cut (a SmartArt frame's, see ResultBuilder.fill) is read
 * even then.
 *
 * Rejects with `signal.reason` when `fn` fails after the signal was aborted, and with every error that is not
 * skippable (a structural ZIP problem, LIMIT_EXCEEDED, an input read error, a bug) as it is.
 */
export async function readSecondary(
  out: ResultBuilder,
  part: string,
  fn: () => Promise<void>,
  afterStop = false,
): Promise<boolean> {
  if (out.stopped && !afterStop) return true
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

/**
 * The relationships of `part`, read as a part that may be skipped (see readSecondary): [] when its rels part cannot
 * be read for a skippable reason, with one PART_SKIPPED warning naming the rels part, so only what the relationships
 * lead to is lost and `part` itself is still read (spec §5.3). Also [] when `part` has no rels part, and once the
 * output has stopped unless `afterStop` (see readSecondary). Rejects like readSecondary otherwise.
 */
export async function readRelsOrSkip(
  pkg: OpcPackage,
  out: ResultBuilder,
  part: string,
  afterStop = false,
): Promise<readonly Relationship[]> {
  let rels: readonly Relationship[] = []
  const ok = await readSecondary(
    out,
    relsPartFor(part),
    async () => {
      rels = await pkg.rels(part)
    },
    afterStop,
  )
  return ok ? rels : []
}
