import type { PartOutput } from '../../core/part-policy'
import type { OpcPackage } from '../../opc/package'
import type { Rels } from '../../opc/rels'
import { readSmartArt } from '../drawingml/smartart'

/** The texts of a story part's SmartArt diagrams by relationship Id (see readDiagrams). */
export type Diagrams = Pick<ReadonlyMap<string, readonly string[]>, 'get'>

/**
 * The texts of the SmartArt diagrams of the story part `part` (DOCX-36), read before the part is parsed, by the Id of
 * each internal `diagramData` relationship of `rels` (the part's relationships), in relationship order: what
 * readSmartArt gives for the Id (it follows the first relationship with the Id, as Rels.get finds), [] included, for a
 * frame whose diagram has no text still opens a text box (see StoryReader). An Id that no `diagramData` relationship
 * has gives undefined. `seen` holds the parts read so far in the document: each is read once, so a second relationship
 * to a part read gives [] (see claim). Errors pass as readSmartArt passes them. Used for each story part of a document
 * (read.ts) and for the body of an embedded one (altchunk.ts), with the `seen` of its own package.
 *
 * What is held follows the parts read, not the relationships (spec §5.2): one byte per relationship of `rels`, by the
 * key of its Id (Rels.idKey), says whether a `diagramData` relationship has that Id, and only the texts that are not
 * empty are kept, by that key. They come from the parts read, so limits.maxTotalBytes bounds them (each diagram's
 * texts are bounded by the output limit too, see readSmartArt); they are normalized strings, which own their memory.
 * Many relationships to missing parts, each [] with one warning at most, thus hold no more than the relationships.
 */
export async function readDiagrams(
  pkg: OpcPackage,
  part: string,
  rels: Rels,
  out: PartOutput,
  seen: Set<string>,
): Promise<Diagrams> {
  const named = new Uint8Array(rels.length)
  const texts = new Map<number, readonly string[]>()
  // By index: only the Id is used (readSmartArt looks it up), so no target is resolved here.
  for (let i = 0; i < rels.length; i++) {
    if (rels.kindAt(i) !== 'diagramData') continue
    const id = rels.idAt(i)
    const key = rels.idKey(id)
    if (named[key]) continue
    named[key] = 1
    const found = await readSmartArt(pkg, part, id, out, seen)
    if (found.length > 0) texts.set(key, found)
  }
  return {
    get(id) {
      const key = rels.idKey(id)
      // undefined at -1, an Id no relationship has.
      return named[key] ? (texts.get(key) ?? []) : undefined
    },
  }
}
