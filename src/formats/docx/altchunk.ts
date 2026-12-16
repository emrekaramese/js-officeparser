import { DocError } from '../../api/errors'
import type { Limits } from '../../api/types'
import { type PartOutput, readRelsOrSkip, readSecondary } from '../../core/part-policy'
import { type OutputLimit, type ResultBuilder, StopReading } from '../../core/result'
import { toSource } from '../../io/source'
import type { OpcPackage } from '../../opc/package'
import { partKey } from '../../opc/part-name'
import type { Relationship, RelKind, Rels } from '../../opc/rels'
import { detect } from '../../sniff/detect'
import { TextBuffer } from '../../text/normalize'
import { type RecordBudget, Recorder, type Recording } from '../../xml/recorder'
import type { ZipEntry } from '../../zip/archive'
import { inflateEntry, readEntryBytes } from '../../zip/inflate'
import type { ParaKind } from '../wordproc/builder'
import { readDiagrams } from './diagrams'
import { Numbering, readNumbering } from './numbering'
import { NO_SECTION_KIND, type StoryEnv, StoryReader } from './story'
import { readStyles, StyleSheet } from './styles'

/**
 * What an altChunk (`w:altChunk`, DOCX-20…DOCX-22) of a story part plays where it stands (see StoryReader): the events
 * of the embedded content, recorded before the part is parsed (`cut`: the limit its recording was cut at, when it was);
 * content in a format that is not read; or nothing, its part having been skipped with a warning.
 */
export type ChunkContent =
  | { readonly kind: 'events'; readonly events: Recording; readonly cut: OutputLimit | undefined }
  | { readonly kind: 'unsupported' }
  | { readonly kind: 'skipped' }

const UNSUPPORTED: ChunkContent = { kind: 'unsupported' }
const SKIPPED: ChunkContent = { kind: 'skipped' }
/** What a second relationship to a part already read plays: nothing (see readChunks). */
const EMPTY: ChunkContent = { kind: 'events', events: [], cut: undefined }

/**
 * The content types of an embedded Word document, lower-cased (content types are compared ignoring case, as in
 * detect): the four main part types and the package types of docx and docm.
 */
const WORD_TYPES: ReadonlySet<string> = new Set([
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
  'application/vnd.ms-word.document.macroenabled.main+xml',
  'application/vnd.ms-word.template.macroenabledtemplate.main+xml',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  'application/vnd.ms-word.document.macroenabled.12',
])

const TEXT_PLAIN = 'text/plain'

const PARAGRAPH: ParaKind = { kind: 'paragraph' }

const CR = 0x0d
const LF = 0x0a

/** The bytes BomDecoder needs to see before it picks an encoding: the longest byte order mark (UTF-8's). */
const BOM_BYTES = 3

const NO_BYTES = new Uint8Array(0)

/**
 * The parts of each package read as altChunks so far, by partKey: a package is one document's (an embedded document is
 * a package of its own, whose altChunks are never read), so a part is read once in the document, whichever story part
 * names it (spec §8.3, §9), as readDocx's `seen` does for story parts. Weak: it goes with the package.
 */
const READ = new WeakMap<OpcPackage, Set<string>>()

/**
 * Reads the altChunks of the story part `part` before it is parsed (DOCX-20…DOCX-22, spec §8.3, §9): the content of
 * the target of each internal `aFChunk` relationship of `part`, in relationship order, by relationship Id (of two such
 * relationships with one Id, the first). The relationships are the ones readDocx read for the part: the package keeps
 * them (OpcPackage.rels), so they are read once, and a rels part that cannot be read gives none, with its one
 * PART_SKIPPED warning (readRelsOrSkip). A relationship to a part read already, by this story part or an earlier one
 * of the document (partKey, see READ), gets an empty recording, so the part plays once.
 *
 * A target that is not in the package is skipped (PART_SKIPPED, 'Part not found'). Else its content type, compared
 * ignoring case and parameters, decides:
 * - a Word document (WORD_TYPES): an embedded document, read into a Recorder (see readEmbedded);
 * - `text/plain`: plain text, read into a Recorder (see readText);
 * - any other (HTML, XHTML, MHT, RTF, none): `unsupported`.
 * A part that cannot be read, or whose content is broken, is skipped (readSecondary: PART_SKIPPED naming it, the
 * reason being what broke): its recording is dropped and what that spent of `budget` (characters and events, not the
 * entries) is given back. Errors that are not skippable (limits, aborts) pass through.
 *
 * `budget` is the document's (one per document, shared by all its altChunks, see RecordBudget), so what all the
 * recordings hold together is bounded by the output limits.
 */
export async function readChunks(
  pkg: OpcPackage,
  part: string,
  out: ResultBuilder,
  budget: RecordBudget,
): Promise<Map<string, ChunkContent>> {
  const chunks = new Map<string, ChunkContent>()
  let read = READ.get(pkg)
  if (read === undefined) {
    read = new Set()
    READ.set(pkg, read)
  }
  for (const rel of (await readRelsOrSkip(pkg, out, part)).of('aFChunk')) {
    if (chunks.has(rel.id)) continue
    const key = partKey(rel.target)
    if (read.has(key)) {
      chunks.set(rel.id, EMPTY)
      continue
    }
    read.add(key)
    chunks.set(rel.id, await readChunk(pkg, rel, out, budget))
  }
  return chunks
}

/** What the target of the `aFChunk` relationship `rel` plays (see readChunks). */
async function readChunk(
  pkg: OpcPackage,
  rel: Relationship,
  out: ResultBuilder,
  budget: RecordBudget,
): Promise<ChunkContent> {
  const part = rel.target
  const entry = pkg.zip.get(part)
  if (entry === undefined) {
    out.skipPart(part, 'Part not found')
    return SKIPPED
  }
  const type = mediaType(pkg.contentType(part))
  const text = type === TEXT_PLAIN
  if (!text && !WORD_TYPES.has(type)) return UNSUPPORTED
  const recorder = new StoppingRecorder(budget)
  const { chars, events, blocks } = budget
  const ok = await readSecondary(out, part, async () => {
    try {
      await (text ? readText(pkg, entry, recorder) : readEmbedded(pkg, part, entry, out, budget, recorder))
    } catch (err) {
      // The recording was cut: the rest of the part is not read (see StoppingRecorder).
      if (!(err instanceof RecordingCut)) throw err
    }
  })
  if (ok) return { kind: 'events', events: recorder.events, cut: recorder.cut }
  // The recording is dropped, so what it spent is free again. The entries stay counted: that archive was opened.
  budget.chars = chars
  budget.events = events
  budget.blocks = blocks
  return SKIPPED
}

/** Thrown by a StoppingRecorder once it is cut. */
class RecordingCut extends Error {}

/**
 * A Recorder that throws RecordingCut once it is cut: what is read into it, an embedded document or plain text, is
 * read no further, as nothing more would be recorded. So no CPU is spent on it, the rest of a plain text part is never
 * inflated, and a security limit that the rest of an embedded document would pass (maxXmlDepth, maxTotalBytes) does
 * not fail the document for content the output would never show. readChunk catches it.
 */
class StoppingRecorder extends Recorder {
  protected override cutAt(limit: OutputLimit): void {
    super.cutAt(limit)
    throw new RecordingCut()
  }
}

/** The media type of `contentType`, lower-cased and without its parameters; '' when there is none. */
function mediaType(contentType: string | undefined): string {
  if (contentType === undefined) return ''
  const semicolon = contentType.indexOf(';')
  return (semicolon === -1 ? contentType : contentType.slice(0, semicolon)).trim().toLowerCase()
}

/**
 * Reads the embedded document of the part `part` (its ZIP entry `entry`) into `recorder` (DOCX-20): its bytes (counted
 * to the document's byte budget, pkg.ctx, as every part read is: maxEntryBytes, maxTotalBytes) are opened as a file of
 * their own (detect), which must be a DOCX file and not encrypted, else the part is broken. Before any of its parts is
 * read past what detect reads, its ZIP entries are added to `budget.entries`: when that total, the outer archive's
 * entries and those of every embedded archive opened so far, is more than maxEntries, the document fails
 * (LIMIT_EXCEEDED). Then only its body is read (see readBody), with its own styles and numbering definitions. What its
 * XML parts could not decode is reported as `part` (DecodeLog.under).
 *
 * Every DocError of the embedded document is the part's: rethrown naming `part`, and no format, so a broken embedded
 * document (CORRUPT, ENCRYPTED, a structural problem of its archive included) skips the part (ruling F5), and a limit
 * it passes fails the document as a DOCX file (see embeddedError).
 */
async function readEmbedded(
  pkg: OpcPackage,
  part: string,
  entry: ZipEntry,
  out: ResultBuilder,
  budget: RecordBudget,
  recorder: Recorder,
): Promise<void> {
  const { ctx } = pkg
  const bytes = await readEntryBytes(pkg.zip, entry, ctx)
  try {
    // maxEntryBytes and maxTotalBytes have bounded the bytes as they were read; maxInputBytes is the input's.
    // What its parts could not decode is reported as this part (CEK-8).
    const inner = await detect(
      await toSource(bytes, Number.POSITIVE_INFINITY, ctx.opts.signal),
      { ...ctx, decoding: ctx.decoding.under(part) },
      true,
    )
    if (inner.encrypted) throw new DocError('CORRUPT', 'The embedded document is encrypted')
    if (inner.format !== 'docx' || inner.pkg === undefined || inner.mainPart === undefined)
      throw new DocError('CORRUPT', 'The embedded file is not a DOCX document')
    const { maxEntries } = ctx.limits
    budget.entries += inner.pkg.zip.entries.length
    if (budget.entries > maxEntries)
      throw new DocError(
        'LIMIT_EXCEEDED',
        `The document and the documents embedded in it hold more than maxEntries (${maxEntries}) ZIP entries`,
        { limit: 'maxEntries', part },
      )
    await readBody(inner.pkg, inner.mainPart, part, out, recorder)
  } catch (err) {
    throw embeddedError(err, part)
  }
}

/**
 * The error `err`, thrown while the embedded document of `part` was read, as the outer document reports it: a DocError
 * rethrown with its code, message and limit, naming `part` and no format (its own part names an entry of the embedded
 * archive, its format may be the embedded archive's 'zip'); any other error as it is.
 */
function embeddedError(err: unknown, part: string): unknown {
  if (!(err instanceof DocError)) return err
  const details: { part: string; limit?: keyof Limits; cause: unknown } = { part, cause: err }
  if (err.limit !== undefined) details.limit = err.limit
  return new DocError(err.code, err.message, details)
}

/**
 * Reads the body of the embedded document `pkg`, whose main part is `mainPart`, into `recorder`, as a body story: with
 * the styles and numbering definitions its main part's first internal `styles` and `numbering` relationships name,
 * and the texts of the SmartArt diagrams its main part's relationships name (readDiagrams, as for the story parts of
 * the outer document, with the embedded document's own `seen`). Its other parts (notes, comments, headers and
 * footers) are not read. Its altChunks are unsupported, so an embedded document never reads another; its warnings
 * (UNSUPPORTED_CONTENT) and errors name `part`, the outer document's part it is in, as do the outer warnings of what
 * it plays. Every error passes through: a relationships, styles or numbering part that cannot be read breaks the
 * embedded document, which is skipped whole. A SmartArt part that cannot be read is skipped as readSmartArt skips it,
 * with a PART_SKIPPED that names it by its path through `part` (see within).
 */
async function readBody(
  pkg: OpcPackage,
  mainPart: string,
  part: string,
  out: ResultBuilder,
  recorder: Recorder,
): Promise<void> {
  const rels = await pkg.rels(mainPart)
  const styles = await firstOf(pkg, rels, 'styles', StyleSheet.EMPTY, readStyles)
  const numbering = await firstOf(pkg, rels, 'numbering', Numbering.EMPTY, readNumbering)
  const smartArt = await readDiagrams(pkg, mainPart, rels, within(out, part), new Set([partKey(mainPart)]))
  const { maxOutputChars: maxChars, maxXmlDepth: maxDepth, maxCells } = pkg.ctx.limits
  const env: StoryEnv = {
    part,
    root: 'document',
    maxChars,
    maxDepth,
    maxCells,
    styles,
    numbering,
    includeHidden: out.includeHidden,
    // Its headers and footers are not read: its section references lead nowhere, so one of each kind is held at most.
    sectionKind: NO_SECTION_KIND,
    smartArt,
    warn: (kind) => out.warnUnsupported(part, kind),
    skipped: (kind, count) => out.warnSkipped(part, kind, count),
    chunks: 'unsupported',
    stop: (limit) => {
      out.stop(limit)
      throw new StopReading()
    },
  }
  await pkg.parse(mainPart, new StoryReader(recorder, env))
}

/**
 * `out` for reading the parts of the embedded document of the outer part `part`: a part it skips is named
 * `<part>!/<its name in the embedded archive>` (word/afchunk.docx!/word/diagrams/data1.xml), so the warning neither
 * names an outer part of the same name, which may have been read, nor is merged with the warning of one that was
 * skipped too (skipPart gives one warning per name). A skip of the whole chunk is still named `part` (readChunk), and
 * the warnings given before it stay, as warnings do on rollback.
 */
function within(out: ResultBuilder, part: string): PartOutput {
  return {
    get stopped() {
      return out.stopped
    },
    signal: out.signal,
    mark: () => out.mark(),
    rollback: (mark) => out.rollback(mark),
    skipPart: (name, reason) => out.skipPart(`${part}!/${name}`, reason),
  }
}

/** What `read` gives of the target of the first internal relationship of kind `kind` of `rels`; `empty` without one. */
async function firstOf<T>(
  pkg: OpcPackage,
  rels: Rels,
  kind: RelKind,
  empty: T,
  read: (pkg: OpcPackage, part: string) => Promise<T>,
): Promise<T> {
  const rel = rels.first(kind)
  return rel === undefined ? empty : read(pkg, rel.target)
}

/**
 * Reads the plain text of the entry `entry` into `recorder` (DOCX-21) as it is inflated: its byte order mark picks
 * UTF-8, UTF-16LE or UTF-16BE, else it is UTF-8 (BomDecoder). Each line (see Lines) that has text is a plain
 * paragraph. Once `recorder` is cut, it throws (StoppingRecorder): leaving the loop closes the inflater, so the rest of
 * the entry is never inflated.
 */
async function readText(pkg: OpcPackage, entry: ZipEntry, recorder: Recorder): Promise<void> {
  const lines = new Lines(pkg.ctx.limits.maxOutputChars, recorder)
  const decoder = new BomDecoder(entry.name)
  for await (const chunk of inflateEntry(pkg.zip, entry, pkg.ctx)) lines.feed(decoder.decode(chunk, false))
  lines.feed(decoder.decode(NO_BYTES, true))
  lines.end()
}

/**
 * Splits plain text into lines as it comes: a CR or a LF ends a line, and so does the end of the text. Each line is
 * held in a TextBuffer of the output limit (`block`), so it holds no more than an output could show; a line with a
 * character the output keeps (its output length is not 0) is recorded as a plain paragraph, a line of white space only
 * is not. So a CRLF needs no care, even split between two pieces: the empty line between its CR and its LF gives
 * nothing. When the buffer is full the line is recorded at once: it is longer than the output limit, so the recorder
 * is cut by it (the budget's characters are at most that limit), and throws (StoppingRecorder).
 */
class Lines {
  readonly #line: TextBuffer
  readonly #recorder: Recorder

  constructor(max: number, recorder: Recorder) {
    this.#line = new TextBuffer(max, 'block')
    this.#recorder = recorder
  }

  /** Reads `text`, the next piece of the text. */
  feed(text: string): void {
    let start = 0
    for (let i = 0; i < text.length; i++) {
      const c = text.charCodeAt(i)
      if (c !== CR && c !== LF) continue
      if (i > start) this.#append(text.slice(start, i))
      this.#end()
      start = i + 1
    }
    if (start < text.length) this.#append(text.slice(start))
  }

  /** The text has ended: so does its last line. */
  end(): void {
    this.#end()
  }

  /** Appends `piece` to the line; when that fills it, records it at once. */
  #append(piece: string): void {
    this.#line.append(piece)
    if (this.#line.full) this.#end()
  }

  /** The line has ended: recorded when it has text (see the class). */
  #end(): void {
    const kept = this.#line.length > 0
    const text = this.#line.take()
    if (kept) this.#recorder.paragraph(text, PARAGRAPH)
  }
}

/**
 * Decodes plain text as it comes, by its byte order mark: EF BB BF is UTF-8, FF FE UTF-16LE, FE FF UTF-16BE; without
 * one, UTF-8. Up to BOM_BYTES bytes are held back until the encoding is known; the mark is not part of the text, and
 * invalid bytes become U+FFFD. A runtime without the decoder the text needs throws DocError UNSUPPORTED_RUNTIME with
 * the part.
 */
class BomDecoder {
  readonly #part: string
  // Not `TextDecoder`: @types/node (tests, CLI) declares only the value, not a global interface.
  #decoder: InstanceType<typeof TextDecoder> | undefined = undefined
  #head: Uint8Array = NO_BYTES

  /** `part`: the text part, for the error of a runtime without the decoder it needs. */
  constructor(part: string) {
    this.#part = part
  }

  /** Decodes the next chunk; `last`: it is the final one, which flushes what is held. */
  decode(chunk: Uint8Array, last: boolean): string {
    if (this.#decoder !== undefined) return this.#decoder.decode(chunk, { stream: !last })
    const bytes = this.#head.length === 0 ? chunk : concat(this.#head, chunk)
    if (bytes.length < BOM_BYTES && !last) {
      // Copied: a chunk may be a view of the input, or of a buffer reused once this call returns.
      this.#head = bytes === chunk ? chunk.slice() : bytes
      return ''
    }
    this.#head = NO_BYTES
    const label = bomEncoding(bytes)
    try {
      this.#decoder = new TextDecoder(label)
    } catch (err) {
      // A TextDecoder that knows no UTF-16, as some polyfills (CEK-12).
      throw new DocError(
        'UNSUPPORTED_RUNTIME',
        `This runtime's TextDecoder has no ${label} decoder, which the part needs`,
        {
          part: this.#part,
          cause: err,
        },
      )
    }
    return this.#decoder.decode(bytes, { stream: !last })
  }
}

function bomEncoding(b: Uint8Array): 'utf-8' | 'utf-16le' | 'utf-16be' {
  if (b[0] === 0xff && b[1] === 0xfe) return 'utf-16le'
  if (b[0] === 0xfe && b[1] === 0xff) return 'utf-16be'
  return 'utf-8'
}

function concat(a: Uint8Array, b: Uint8Array): Uint8Array {
  const out = new Uint8Array(a.length + b.length)
  out.set(a)
  out.set(b, a.length)
  return out
}
