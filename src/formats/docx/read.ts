import type { WarningKind } from '../../api/types'
import { isSkippable, readRelsOrSkip, readSecondary } from '../../core/part-policy'
import { type OutputLimit, type ResultBuilder, StopReading } from '../../core/result'
import type { FormatReader } from '../../core/run'
import type { OpcPackage } from '../../opc/package'
import { partKey, relsPartFor } from '../../opc/part-name'
import type { Relationship } from '../../opc/rels'
import type { RecordBudget } from '../../xml/recorder'
import { clip } from '../../xml/tokenizer'
import { readSmartArt } from '../drawingml/smartart'
import { type StoryPart, WordprocBuilder } from '../wordproc/builder'
import { readChunks } from './altchunk'
import { Numbering, readNumbering } from './numbering'
import { type SectionRef, type StoryEnv, StoryReader } from './story'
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

/** The `w:type`s of header and footer references, in the order they are read within a section (DOCX-17). */
const TYPE_ORDER: Readonly<Record<SectionRef['type'], number>> = { first: 0, default: 1, even: 2 }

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
    budget: { chars: maxChars, events: maxBlocks + maxCells, entries: pkg.zip.entries.length },
    env: { maxChars, maxDepth, styles, numbering, includeHidden: out.includeHidden, stop },
  }
  const body = new StoryReader(doc.sink, await storyEnv(doc, mainPart, 'document', rels))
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
    await readSectionParts(doc, mainPart, rels, body.sections, 'header')
    await readSectionParts(doc, mainPart, rels, body.sections, 'footer')
  }
}

/**
 * The environment of the story part `part`, whose root element is `w:<root>` and whose relationships are `rels`: the
 * texts of its SmartArt diagrams (see readDiagrams), then its altChunks (readChunks, with the document's budget), are
 * read now, before the part is parsed, and its content that is not extracted (charts, OLE objects, altChunks in other
 * formats) is reported for it.
 */
async function storyEnv(
  doc: Reading,
  part: string,
  root: StoryEnv['root'],
  rels: readonly Relationship[],
): Promise<StoryEnv> {
  const smartArt = await readDiagrams(doc.pkg, part, rels, doc.out, doc.seen)
  const chunks = await readChunks(doc.pkg, part, doc.out, doc.budget)
  const warn = (kind: WarningKind): void => doc.out.warnUnsupported(part, kind)
  return { ...doc.env, part, root, smartArt, chunks, warn }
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
 * twice. Each is looked up among `rels`, the main part's relationships (of an Id written twice, the first, as
 * OpcPackage.rel finds): one that is missing, external or not of `kind`, and one without an `r:id`, is skipped with a
 * PART_SKIPPED warning on the main part's rels part (one per part, see ResultBuilder.skipPart, so a rels part that
 * could not be read warns once). The target of any other is read as a story of `kind` whose root element is `w:hdr`
 * (`w:ftr`), see readStoryPart.
 */
async function readSectionParts(
  doc: Reading,
  mainPart: string,
  rels: readonly Relationship[],
  sections: readonly SectionRef[],
  kind: 'header' | 'footer',
): Promise<void> {
  const refs = sections
    .filter((ref) => ref.kind === kind)
    // Stable: references of one section and type keep their document order.
    .sort((a, b) => a.section - b.section || TYPE_ORDER[a.type] - TYPE_ORDER[b.type])
  if (refs.length === 0) return
  const byId = new Map<string, Relationship>()
  for (const rel of rels) if (!byId.has(rel.id)) byId.set(rel.id, rel)
  const relsPart = relsPartFor(mainPart)
  const root = kind === 'header' ? 'hdr' : 'ftr'
  for (const ref of refs) {
    if (doc.out.stopped) return
    // Many references that lead nowhere read no part, so nothing else would yield or check the signal.
    await doc.pkg.ctx.scheduler.tick()
    const rel = ref.relId === '' ? undefined : byId.get(ref.relId)
    if (rel === undefined || rel.external || rel.kind !== kind) {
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
 * The texts of the SmartArt diagrams of the story part `part` (DOCX-36), read before the part is parsed, by the Id of
 * each internal `diagramData` relationship of `rels` (the part's relationships; of an Id written twice, the first, as
 * OpcPackage.rel finds): what readSmartArt gives for it. `seen` holds the parts read so far in the document: each is
 * read once, so a second relationship to a part read gives []. What is held comes from the parts read, so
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
