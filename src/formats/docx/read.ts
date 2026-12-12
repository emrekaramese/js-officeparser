import type { FormatReader } from '../../core/run'
import { WordprocBuilder } from '../wordproc/builder'
import { StoryReader } from './story'

/**
 * Reads a Word document (docx, docm, dotx, dotm; spec §8.3): the body of the main part `mainPart`, which the runner
 * found through `_rels/.rels` or at the standard path, as the `body` story. The main part is the document: when it
 * cannot be read (it is missing or not well-formed, say) or its root element is not `w:document`, the document is
 * CORRUPT; its other errors (limits, aborts) pass through too.
 */
export const readDocx: FormatReader = async (pkg, mainPart, out) => {
  const sink = new WordprocBuilder(out)
  const maxChars = pkg.ctx.limits.maxOutputChars
  sink.beginStory('body')
  await pkg.parse(mainPart, new StoryReader(sink, { part: mainPart, root: 'document', maxChars }))
  sink.endStory()
}
