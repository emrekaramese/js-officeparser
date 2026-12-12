import type { WarningKind } from '../../api/types'
import { readRelsOrSkip, readSecondary } from '../../core/part-policy'
import type { ResultBuilder } from '../../core/result'
import type { FormatReader } from '../../core/run'
import type { OpcPackage } from '../../opc/package'
import type { Relationship } from '../../opc/rels'
import { readSmartArt } from '../drawingml/smartart'
import { WordprocBuilder } from '../wordproc/builder'
import { Numbering, readNumbering } from './numbering'
import { StoryReader } from './story'
import { readStyles, StyleSheet } from './styles'

/**
 * Reads a Word document (docx, docm, dotx, dotm; spec §8.3): the body of the main part `mainPart`, which the runner
 * found through `_rels/.rels` or at the standard path, as the `body` story. The main part is the document: when it
 * cannot be read (it is missing or not well-formed, say) or its root element is not `w:document`, the document is
 * CORRUPT; its other errors (limits, aborts) pass through too.
 *
 * The main part's relationships are read first, once, as a part that may be skipped (readRelsOrSkip: without them
 * the body is read without its side parts), then its styles and its numbering definitions (see sidePart), and the
 * texts of its SmartArt diagrams (see readDiagrams), before the body. Content of the body that is not extracted
 * (charts, OLE objects) is reported for the main part.
 */
export const readDocx: FormatReader = async (pkg, mainPart, out) => {
  const rels = await readRelsOrSkip(pkg, out, mainPart)
  const styles = await sidePart(pkg, rels, out, 'styles', StyleSheet.EMPTY, readStyles)
  const numbering = await sidePart(pkg, rels, out, 'numbering', Numbering.EMPTY, readNumbering)
  // The diagram parts read so far, shared by the document's story parts: each is read once (spec §9).
  const seen = new Set<string>()
  const smartArt = await readDiagrams(pkg, mainPart, rels, out, seen)
  const sink = new WordprocBuilder(out)
  const { maxOutputChars: maxChars, maxXmlDepth: maxDepth } = pkg.ctx.limits
  sink.beginStory('body')
  const includeHidden = out.includeHidden
  const warn = (kind: WarningKind): void => out.warnUnsupported(mainPart, kind)
  const env = {
    part: mainPart,
    root: 'document',
    maxChars,
    maxDepth,
    styles,
    numbering,
    includeHidden,
    smartArt,
    warn,
  } as const
  await pkg.parse(mainPart, new StoryReader(sink, env))
  sink.endStory()
}

/**
 * The texts of the SmartArt diagrams of the story part `part` (DOCX-36), read before the part is parsed, by the Id of
 * each internal `diagramData` relationship of `rels` (the part's relationships; of an Id written twice, the first, as
 * OpcPackage.rel finds): what readSmartArt gives for it. `seen` holds the diagram parts read so far in the document:
 * each is read once, so a second relationship to a part read gives []. What is held comes from the parts read, so
 * limits.maxTotalBytes bounds it (each diagram's texts are bounded by the output limit too, see readSmartArt); the
 * texts are normalized strings, which own their memory. Errors pass as readSmartArt passes them.
 */
async function readDiagrams(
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

/**
 * What `read` gives of the target of the main part's first internal relationship of kind `kind` (`styles` or
 * `numbering`; DOCX-39): `empty` when there is none, or when the part cannot be read or its root element is not the
 * one `read` reads (readSecondary: PART_SKIPPED). Its other errors (a style chain longer than maxXmlDepth, say) pass
 * through.
 */
async function sidePart<T>(
  pkg: OpcPackage,
  rels: readonly Relationship[],
  out: ResultBuilder,
  kind: string,
  empty: T,
  read: (pkg: OpcPackage, part: string) => Promise<T>,
): Promise<T> {
  const rel = rels.find((r) => !r.external && r.kind === kind)
  let value = empty
  if (rel !== undefined)
    await readSecondary(out, rel.target, async () => {
      value = await read(pkg, rel.target)
    })
  return value
}
