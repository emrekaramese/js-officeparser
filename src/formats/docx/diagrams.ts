import type { PartOutput } from '../../core/part-policy'
import type { OpcPackage } from '../../opc/package'
import type { Rels } from '../../opc/rels'
import { readSmartArt } from '../drawingml/smartart'

/**
 * The texts of the SmartArt diagrams of the story part `part` (DOCX-36), read before the part is parsed, by the Id of
 * each internal `diagramData` relationship of `rels` (the part's relationships; of an Id written twice, the first, as
 * Rels.get finds): what readSmartArt gives for it. `seen` holds the parts read so far in the document: each is
 * read once, so a second relationship to a part read gives []. What is held comes from the parts read, so
 * limits.maxTotalBytes bounds it (each diagram's texts are bounded by the output limit too, see readSmartArt); the
 * texts are normalized strings, which own their memory. Errors pass as readSmartArt passes them. Used for each story
 * part of a document (read.ts) and for the body of an embedded one (altchunk.ts), with the `seen` of its own package.
 */
export async function readDiagrams(
  pkg: OpcPackage,
  part: string,
  rels: Rels,
  out: PartOutput,
  seen: Set<string>,
): Promise<Map<string, readonly string[]>> {
  const diagrams = new Map<string, readonly string[]>()
  // By index: only the Id is used (readSmartArt looks it up), so no target is resolved here.
  for (let i = 0; i < rels.length; i++) {
    if (rels.kindAt(i) !== 'diagramData') continue
    const id = rels.idAt(i)
    if (!diagrams.has(id)) diagrams.set(id, await readSmartArt(pkg, part, id, out, seen))
  }
  return diagrams
}
