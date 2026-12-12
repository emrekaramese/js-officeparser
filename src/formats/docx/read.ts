import type { WarningKind } from '../../api/types'
import { isSkippable, readRelsOrSkip, readSecondary } from '../../core/part-policy'
import { type OutputLimit, type ResultBuilder, StopReading } from '../../core/result'
import type { FormatReader } from '../../core/run'
import type { OpcPackage } from '../../opc/package'
import { partKey, relsPartFor } from '../../opc/part-name'
import type { Relationship } from '../../opc/rels'
import type { RecordBudget } from '../../xml/recorder'
import { clip } from '../../xml/tokenizer'
import { type StoryPart, WordprocBuilder } from '../wordproc/builder'
import { readChunks } from './altchunk'
import { readDiagrams } from './diagrams'
import { Numbering, readNumbering } from './numbering'
import { type SectionRef, type StoryEnv, StoryReader, TYPE_ORDER } from './story'
import { readStyles, StyleSheet } from './styles'

/** What every story part of a document is read with (see readDocx). */
interface Reading {
  readonly pkg: OpcPackage
  readonly out: ResultBuilder
  readonly sink: WordprocBuilder
  /**
   * The keys (see partKey) of the parts read so far: the main part, the story parts and the diagram parts. Each is
   * read once (spec §8.3, §9), whatever relationship names it again.
   */
  readonly seen: Set<string>
  /** What the recordings of the document's altChunks may hold, all of them together (see readChunks). */
  readonly budget: RecordBudget
  /** What the story readers of the document share. */
  readonly env: Pick<StoryEnv, 'maxChars' | 'maxDepth' | 'styles' | 'numbering' | 'includeHidden' | 'stop'>
}

/** The section parts of a story part whose sections are not read (StoryEnv.sectionParts): none. */
const NO_SECTION_PARTS: ReadonlyMap<string, Relationship> = new Map()

/**
 * Reads a Word document (docx, docm, dotx, dotm; spec §8.3): the body of the main part `mainPart`, which the runner
 * found through `_rels/.rels` or at the standard path, as the `body` story, then its other stories (DOCX-16). The
 * main part is the document: when it cannot be read (it is missing or not well-formed, say) or its root element is
 * not `w:document`, the document is CORRUPT; its other errors (limits, aborts) pass through too.
 *
 * The main part's relationships are read first, once, as a part that may be skipped (readRelsOrSkip: without them
 * the body is read without its side parts, with one warning), then its styles and its numbering definitions (see
 * sidePart), before the body. Each story part's SmartArt and altChunks are read before it (see storyEnv); the
 * altChunks of all the parts share one RecordBudget, and a cut one stops the output where it plays (StoryEnv.stop).
 * After the body come, each part a story of its own read with readStoryPart:
 * - with include.footnotes, the target of each internal `footnotes` relationship of the main part, then of each
 *   `endnotes` one, in relationship order (`footnote`, `endnote`);
 * - with include.comments, of each `comments` one (`comment`);
 * - with include.headersFooters, the headers, then the footers, the body's sections name (see readSectionParts).
 * The main part's other relationships are not followed: the glossary document of a template (its building blocks and
 * AutoText) is never read. A part that is not read is not counted either (its hidden text included). Once the output
 * has stopped no more parts are read (spec §9).
 */
export const readDocx: FormatReader = async (pkg, mainPart, out) => {
  const rels = await readRelsOrSkip(pkg, out, mainPart)
  const styles = await sidePart(pkg, rels, out, 'styles', StyleSheet.EMPTY, readStyles)
  const numbering = await sidePart(pkg, rels, out, 'numbering', Numbering.EMPTY, readNumbering)
  const { maxOutputChars: maxChars, maxXmlDepth: maxDepth, maxBlocks, maxCells } = pkg.ctx.limits
  const stop = (limit: OutputLimit): never => {
    out.stop(limit)
    throw new StopReading()
  }
  const doc: Reading = {
    pkg,
    out,
    sink: new WordprocBuilder(out),
    seen: new Set([partKey(mainPart)]),
    budget: { chars: maxChars, events: maxBlocks + maxCells, blocks: maxBlocks, entries: pkg.zip.entries.length },
    env: { maxChars, maxDepth, styles, numbering, includeHidden: out.includeHidden, stop },
  }
  const parts = sectionParts(rels)
  const body = new StoryReader(doc.sink, await storyEnv(doc, mainPart, 'document', rels, parts))
  doc.sink.beginStory('body')
  await pkg.parse(mainPart, body)
  doc.sink.endStory()

  const { include } = pkg.ctx.opts
  if (include.footnotes) {
    await readNotes(doc, rels, 'footnotes', 'footnote')
    await readNotes(doc, rels, 'endnotes', 'endnote')
  }
  if (include.comments) await readNotes(doc, rels, 'comments', 'comment')
  if (include.headersFooters) {
    await readSectionParts(doc, mainPart, parts, body.sections, 'header')
    await readSectionParts(doc, mainPart, parts, body.sections, 'footer')
  }
}

/**
 * The environment of the story part `part`, whose root element is `w:<root>`, whose relationships are `rels` and the
 * parts whose sections may name `sectionParts` (the main part's; none for the other parts): the texts of its SmartArt
 * diagrams (see readDiagrams), then its altChunks (readChunks, with the document's budget), are read now, before the
 * part is parsed, and its content that is not extracted (charts, OLE objects, altChunks in other formats) is reported
 * for it.
 */
async function storyEnv(
  doc: Reading,
  part: string,
  root: StoryEnv['root'],
  rels: readonly Relationship[],
  sectionParts: ReadonlyMap<string, Relationship> = NO_SECTION_PARTS,
): Promise<StoryEnv> {
  const smartArt = await readDiagrams(doc.pkg, part, rels, doc.out, doc.seen)
  const chunks = await readChunks(doc.pkg, part, doc.out, doc.budget)
  const warn = (kind: WarningKind): void => doc.out.warnUnsupported(part, kind)
  return { ...doc.env, part, root, sectionParts, smartArt, chunks, warn }
}

/**
 * The header and footer parts the body's sections may name (DOCX-17): of `rels`, the main part's relationships, each
 * internal `header` or `footer` one, by its Id. Of an Id written twice the first counts, as OpcPackage.rel finds it,
 * so an Id whose first relationship is external or of another kind names none; nor does the Id ''.
 */
function sectionParts(rels: readonly Relationship[]): Map<string, Relationship> {
  const parts = new Map<string, Relationship>()
  const ids = new Set<string>()
  for (const rel of rels) {
    if (ids.has(rel.id)) continue
    ids.add(rel.id)
    if (rel.id !== '' && !rel.external && (rel.kind === 'header' || rel.kind === 'footer')) parts.set(rel.id, rel)
  }
  return parts
}

/**
 * Reads each notes or comments part of the main part (DOCX-16): the target of each internal relationship of `kind` in
 * `rels` (the main part's), in relationship order, as a story of `story` whose root element is `w:<kind>`.
 */
async function readNotes(
  doc: Reading,
  rels: readonly Relationship[],
  kind: 'footnotes' | 'endnotes' | 'comments',
  story: 'footnote' | 'endnote' | 'comment',
): Promise<void> {
  for (const rel of rels) {
    if (doc.out.stopped) return
    if (!rel.external && rel.kind === kind) await readStoryPart(doc, rel.target, story, kind)
  }
}

/**
 * Reads the header (or footer) parts the sections of the body name (DOCX-17, DOCX-18): of `sections`, the references
 * of `kind`, by section, and within a section `first`, `default`, then `even`, in document order for a type written
 * twice. Each is looked up in `parts`, the main part's header and footer relationships (see sectionParts): one that
 * names none of `kind`, and one without an `r:id`, is skipped with a PART_SKIPPED warning on the main part's rels part
 * (one per part, see ResultBuilder.skipPart, so a rels part that could not be read warns once; StoryReader holds only
 * the first such reference of each kind in this order, the one that warns). The target of any other is read as a story
 * of `kind` whose root element is `w:hdr` (`w:ftr`), see readStoryPart.
 */
async function readSectionParts(
  doc: Reading,
  mainPart: string,
  parts: ReadonlyMap<string, Relationship>,
  sections: readonly SectionRef[],
  kind: 'header' | 'footer',
): Promise<void> {
  const refs = sections
    .filter((ref) => ref.kind === kind)
    // Stable: references of one section and type keep their document order.
    .sort((a, b) => a.section - b.section || TYPE_ORDER[a.type] - TYPE_ORDER[b.type])
  if (refs.length === 0) return
  const relsPart = relsPartFor(mainPart)
  const root = kind === 'header' ? 'hdr' : 'ftr'
  for (const ref of refs) {
    if (doc.out.stopped) return
    // Many references may name parts read already, which read nothing, so nothing else would yield or check the signal.
    await doc.pkg.ctx.scheduler.tick()
    const rel = parts.get(ref.relId)
    if (rel === undefined || rel.kind !== kind) {
      const reason =
        ref.relId === ''
          ? `A ${kind} reference has no relationship id`
          : `Relationship ${clip(ref.relId)} not found or not a ${kind}`
      doc.out.skipPart(relsPart, reason)
      continue
    }
    await readStoryPart(doc, rel.target, kind, root)
  }
}

/**
 * Reads the story part `part` as one story of `story` (DOCX-39), unless it was read already (doc.seen; it is claimed
 * now) or the output has stopped. Its relationships are read first (readRelsOrSkip: they may be skipped, and then the
 * part is read without its diagrams), and the texts of its SmartArt diagrams through them (see storyEnv). A part that
 * cannot be read, or whose root element is not `w:<root>`, is skipped (readSecondary: PART_SKIPPED), what it added
 * taken back: its story is abandoned where it broke, however deep in tables and text boxes (WordprocBuilder.abortStory),
 * so the builder is ready for the next story and nothing of the broken one counts as kept for the repeats of headers
 * and footers. Other errors pass through; when the output stops while the part is read (StopReading), what it added
 * so far stays and nothing more is read.
 */
async function readStoryPart(doc: Reading, part: string, story: StoryPart, root: StoryEnv['root']): Promise<void> {
  const { pkg, out, sink, seen } = doc
  const key = partKey(part)
  if (out.stopped || seen.has(key)) return
  seen.add(key)
  const env = await storyEnv(doc, part, root, await readRelsOrSkip(pkg, out, part))
  await readSecondary(out, part, async () => {
    sink.beginStory(story)
    try {
      await pkg.parse(part, new StoryReader(sink, env))
    } catch (err) {
      // Not endStory(): it would add what the story holds, and it throws inside a table or text box.
      if (isSkippable(err)) sink.abortStory()
      throw err
    }
    sink.endStory()
  })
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
