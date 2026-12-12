import type { ResultBuilder } from '../../core/result'
import type { OpcPackage } from '../../opc/package'
import type { Relationship } from '../../opc/rels'
import { readSmartArt } from '../drawingml/smartart'

/**
 * The texts of the SmartArt diagrams of the story part `part` (DOCX-36), read before the part is parsed, by the Id of
 * each internal `diagramData` relationship of `rels` (the part's relationships; of an Id written twice, the first, as
 * OpcPackage.rel finds): what readSmartArt gives for it. `seen` holds the parts read so far in the document: each is
 * read once, so a second relationship to a part read gives []. What is held comes from the parts read, so
 * limits.maxTotalBytes bounds it (each diagram's texts are bounded by the output limit too, see readSmartArt); the
 * texts are normalized strings, which own their memory. Errors pass as readSmartArt passes them. Used for each story
 * part of a document (read.ts) and for the body of an embedded one (altchunk.ts), with the `seen` of its own package.
 */
export async function readDiagrams(
  pkg: OpcPackage,
  part: string,
  rels: readonly Relationship[],
  out: ResultBuilder,
  seen: Set<string>,
): Promise<Map<string, readonly string[]>> {
  const diagrams = new Map<string, readonly string[]>()
  for (const rel of rels)
    if (!rel.external && rel.kind === 'diagramData' && !diagrams.has(rel.id))
      diagrams.set(rel.id, await readSmartArt(pkg, part, rel.id, out, seen))
  return diagrams
}
