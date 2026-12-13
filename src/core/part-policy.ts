import { DocError } from '../api/errors'
import type { OpcPackage } from '../opc/package'
import { partKey, relsPartFor } from '../opc/part-name'
import { Rels } from '../opc/rels'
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
 * What reading a part that may be skipped uses of the output: a ResultBuilder, or an adapter of one that names the
 * parts it skips otherwise (the parts of an embedded document, see src/formats/docx/altchunk.ts).
 */
export type PartOutput = Pick<ResultBuilder, 'stopped' | 'signal' | 'mark' | 'rollback' | 'skipPart'>

/**
 * Reads a part that may be skipped (spec §5.3) with `fn`, which writes its blocks to `out`. Resolves to true when the
 * part was read, or read as far as the output budget allows (StopReading); to false when it could not be read for a
 * skippable reason (see isSkippable): the blocks it added are rolled back and a PART_SKIPPED warning names `part`
 * (see ResultBuilder.skipPart). Once the output has stopped no part is read (spec §9): `fn` is not called and the
 * result is true. The one exception is
 * `afterStop`: a part read for a place that precedes the cut (a SmartArt frame's, see ResultBuilder.fill) is read
 * even then.
 *
 * Rejects with `signal.reason` when `fn` fails after the signal was aborted, and with every error that is not
 * skippable (a structural ZIP problem, LIMIT_EXCEEDED, an input read error, a bug) as it is.
 */
export async function readSecondary(
  out: PartOutput,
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
 * Whether the part `name` of `pkg` is still to be read, as a part is read once whatever names it again (spec §9): its
 * key (partKey) is in neither `seen` nor `probed`. Then it is claimed, in `probed` when that is given (a read whose
 * text is not output, which only keeps later probes from reading the part again), else in `seen`; but only when the
 * archive has the part or its rels part.
 *
 * A part with neither is never read, so it need not be claimed: every attempt fails at once with 'Part not found'
 * (OpcPackage.parse), finds no relationships of it (there are none to read), and so adds nothing; its PART_SKIPPED
 * warning, given at the first attempt, is not given again (ResultBuilder.skipPart keeps one per part key, or says once
 * that it names no more). Attempting it again thus changes nothing, and what the sets hold is bounded by the archive's
 * entries, not by the relationships that name missing parts (spec §5.2). A part whose rels part is in the archive is
 * claimed even when it is missing, as reading it may read those relationships (a slide's notes, a story's diagrams).
 *
 * The test is made on `name`, not on its key, and the two differ in one case: names that share a key may have rels
 * parts that do not, as toLowerCase maps a capital sigma by its context. `…/slideΣ` and `…/slideς` share a key, while
 * `…/_rels/slideΣ.rels` (key `…σ.rels`) and `…/_rels/slideς.rels` do not. A missing part named both ways, whose rels
 * part is in the archive under one of the two spellings only, is thus not claimed by the other spelling, and is read
 * when that one comes: its relationships are read whichever spelling comes first, where before the first one decided.
 */
export function claim(pkg: OpcPackage, name: string, seen: Set<string>, probed?: Set<string>): boolean {
  const key = partKey(name)
  if (seen.has(key) || probed?.has(key)) return false
  if (pkg.has(name) || pkg.has(relsPartFor(name))) (probed ?? seen).add(key)
  return true
}

/**
 * The relationships of `part`, read as a part that may be skipped (see readSecondary): Rels.EMPTY when its rels part
 * cannot be read for a skippable reason, with one PART_SKIPPED warning naming the rels part, so only what the
 * relationships lead to is lost and `part` itself is still read (spec §5.3). Also Rels.EMPTY when `part` has no rels
 * part, and once the output has stopped unless `afterStop` (see readSecondary). Rejects like readSecondary otherwise.
 */
export async function readRelsOrSkip(pkg: OpcPackage, out: PartOutput, part: string, afterStop = false): Promise<Rels> {
  let rels = Rels.EMPTY
  const ok = await readSecondary(
    out,
    relsPartFor(part),
    async () => {
      rels = await pkg.rels(part)
    },
    afterStop,
  )
  return ok ? rels : Rels.EMPTY
}
