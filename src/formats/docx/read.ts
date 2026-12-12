import { readRelsOrSkip, readSecondary } from '../../core/part-policy'
import type { ResultBuilder } from '../../core/result'
import type { FormatReader } from '../../core/run'
import type { OpcPackage } from '../../opc/package'
import type { Relationship } from '../../opc/rels'
import { WordprocBuilder } from '../wordproc/builder'
import { StoryReader } from './story'
import { readStyles, StyleSheet } from './styles'

/**
 * Reads a Word document (docx, docm, dotx, dotm; spec §8.3): the body of the main part `mainPart`, which the runner
 * found through `_rels/.rels` or at the standard path, as the `body` story. The main part is the document: when it
 * cannot be read (it is missing or not well-formed, say) or its root element is not `w:document`, the document is
 * CORRUPT; its other errors (limits, aborts) pass through too.
 *
 * The main part's relationships are read first, as a part that may be skipped (readRelsOrSkip: without them the body
 * is read without its side parts), then its styles (see stylesOf), before the body.
 */
export const readDocx: FormatReader = async (pkg, mainPart, out) => {
  const rels = await readRelsOrSkip(pkg, out, mainPart)
  const styles = await stylesOf(pkg, rels, out)
  const sink = new WordprocBuilder(out)
  const maxChars = pkg.ctx.limits.maxOutputChars
  sink.beginStory('body')
  await pkg.parse(mainPart, new StoryReader(sink, { part: mainPart, root: 'document', maxChars, styles }))
  sink.endStory()
}

/**
 * The styles of the target of the main part's first internal relationship of kind `styles` (DOCX-39): EMPTY when
 * there is none, or when the part cannot be read or its root element is not `w:styles` (readSecondary: PART_SKIPPED).
 * Its other errors (a style chain longer than maxXmlDepth, say) pass through.
 */
async function stylesOf(pkg: OpcPackage, rels: readonly Relationship[], out: ResultBuilder): Promise<StyleSheet> {
  const rel = rels.find((r) => !r.external && r.kind === 'styles')
  let styles = StyleSheet.EMPTY
  if (rel !== undefined)
    await readSecondary(out, rel.target, async () => {
      styles = await readStyles(pkg, rel.target)
    })
  return styles
}
