import { DocError } from '../api/errors'
import { HELD } from '../core/budget'
import type { Ctx } from '../core/context'
import { detach, StringJoiner } from '../core/strings'
import { createXmlDecoder } from './decoder'
import { canonicalNs, isKnownNs, NS, XML_NAMESPACE, XMLNS_NAMESPACE } from './namespaces'
import { clip, type RawAttr, type TagBudget, type TokenSink, XmlSyntaxError, XmlTokenizer } from './tokenizer'

/** An element or attribute name: `ns` is a canonical key ('p', 'a', …), an unknown namespace URI, or '' for none. */
export interface XmlName {
  readonly ns: string
  readonly local: string
}

/** The attributes of an element, looked up by local name and namespace key (default '': unprefixed). */
export interface XmlAttrs {
  get(local: string, ns?: string): string | undefined
}

/** Receives a part's elements and text after namespace resolution and markup-compatibility processing. */
export interface XmlHandler {
  start(name: XmlName, attrs: XmlAttrs): void
  end(name: XmlName): void
  /**
   * Text between two element events. A text of more than MAX_PENDING_TEXT (16 Ki) UTF-16 code units may come as
   * consecutive calls, split between code points; the handler joins them.
   */
  text(text: string): void
}

const EMPTY_CHUNK = new Uint8Array(0)

/**
 * While performance.now() stands still during CPU work (Scheduler.clockStill), as in Cloudflare Workers, the most bytes
 * of a chunk that are decoded and tokenized between two scheduler ticks, so that the ticks follow the work of parsing
 * rather than the size of the chunks that come in (a stored part comes in slices of 64 KiB, a DecompressionStream in
 * what sizes it gives). There the scheduler yields only every FROZEN_CLOCK_TICKS ticks; at this size a DOCX or XLSX
 * part then yields about as often as a PPTX deck or an XLSB sheet (Plan 16 decision 21). With a running clock a chunk
 * is parsed whole: the time slice decides the yields there, and slicing would only slow parsing.
 */
export const PARSE_SLICE: number = 6 * 1024

/**
 * Parses an XML part streamed in `chunks` and reports it to `handler` (spec §5.2). The part is decoded and tokenized
 * chunk by chunk (in slices of at most PARSE_SLICE bytes while the clock stands still), with a scheduler tick after
 * each, and never held whole; only the start of the first `mc:Choice` of an `mc:AlternateContent` is held, until it is
 * known whether that branch produces anything, and only up to a small bound (`MAX_HELD_BYTES`). Every string given to
 * `handler` or kept past the current chunk owns its memory (`detach`), so none keeps a decoded input chunk alive.
 *
 * Names are resolved by namespace URI to canonical keys, so Strict and Transitional documents read alike.
 * Markup compatibility: elements in `mc:Ignorable` namespaces that are not known are skipped with their subtree and
 * their attributes dropped, but for those `mc:ProcessContent` names, whose content is read without them, and for an
 * `a14:m` (an equation of a DrawingML text), which is sent as it would be if not ignorable (XP-25); of an
 * `mc:AlternateContent`, the first `mc:Choice` that is understood (one whose `Requires` names no namespace outside
 * Office, see PartReader.understood) is sent when it has non-whitespace text or an `a:graphicData` element, when it
 * outgrows the bound on what may be held, or when there is no `mc:Fallback`; the `mc:Fallback` is sent otherwise. The
 * mc elements themselves are not sent. Adjacent text is sent as one event, or as consecutive events of about 16 Ki
 * code units when it is longer (see XmlHandler.text).
 *
 * Malformed XML, including an undeclared prefix, throws `DocError` CORRUPT with `part`; nesting deeper than
 * `maxXmlDepth` throws `DocError` LIMIT_EXCEEDED with `part`. A tag carried across chunks is charged to `ctx.held`
 * (HELD.tagChar a character, where each chunk ends inside it; not where a slice does) until it ends, so one longer
 * than about a third of `maxHeldBytes` throws `DocError` LIMIT_EXCEEDED (`maxHeldBytes`) with `part`. A runtime whose
 * TextDecoder lacks the decoder the part needs (UTF-16, see createXmlDecoder) throws `DocError` UNSUPPORTED_RUNTIME
 * with `part`. Errors from `handler`, `chunks` and the scheduler (such as the signal's reason) pass through unchanged.
 *
 * What the decoder could not decode (a declared encoding the runtime lacks, bytes replaced with U+FFFD; see
 * createXmlDecoder) is reported to `ctx.decoding` as `part` when the parse ends, also when it fails.
 */
export async function parseXml(
  chunks: AsyncIterable<Uint8Array>,
  handler: XmlHandler,
  ctx: Ctx,
  part: string,
): Promise<void> {
  const decoder = createXmlDecoder()
  const reader = new PartReader(handler)
  // What the tag carried across chunks is charged to maxHeldBytes; given back when it ends or the part does. What it
  // grows by within a chunk is charged only if the chunk ends inside it (chargeTag), as when a chunk was one write: the
  // slices change no limit outcome.
  let tagHeld = 0
  let tagGrown = 0
  const tag: TagBudget = {
    grow: (chars) => {
      tagGrown += HELD.tagChar * chars
    },
    done: () => {
      ctx.held.release(tagHeld)
      tagHeld = 0
      tagGrown = 0
    },
  }
  const chargeTag = (): void => {
    if (tagGrown === 0) return
    const bytes = tagGrown
    tagGrown = 0
    tagHeld += bytes
    ctx.held.charge(part, bytes)
  }
  const tokenizer = new XmlTokenizer(
    reader,
    ctx.limits.maxXmlDepth,
    () => reader.external(() => ctx.scheduler.check()),
    tag,
  )
  const run = (step: () => void): void => {
    try {
      step()
    } catch (err) {
      throw reader.inExternal ? err : withPart(err, part)
    }
  }
  try {
    for await (const chunk of chunks) {
      // While the clock stands still, in slices of PARSE_SLICE bytes, each decoded and tokenized, then followed by a
      // tick; otherwise the whole chunk, then a tick (slicing costs time: text-heavy parts parsed up to twice as slowly
      // on V8). One tick for an empty chunk too. The decoder and the tokenizer take their input split anywhere, so the
      // elements and the text are the same (a long text may come in other pieces, see XmlHandler.text). The bytes are
      // sliced rather than the text, so that the tokenizer reads flat strings, not views of a larger one.
      let at = 0
      do {
        const end = ctx.scheduler.clockStill() ? Math.min(at + PARSE_SLICE, chunk.length) : chunk.length
        const bytes = at === 0 && end === chunk.length ? chunk : chunk.subarray(at, end)
        run(() => tokenizer.write(decoder.decode(bytes, false)))
        at = end
        if (at === chunk.length) chargeTag()
        await ctx.scheduler.tick()
      } while (at < chunk.length)
    }
    run(() => tokenizer.write(decoder.decode(EMPTY_CHUNK, true)))
    chargeTag()
    run(() => tokenizer.end())
  } finally {
    // A part that ends in an error inside a tag leaves nothing of it charged.
    ctx.held.release(tagHeld)
    // What could not be decoded is reported even when the part fails or is left before its end.
    const problem = decoder.problem
    if (problem !== undefined) ctx.decoding.report(part, problem.encoding, problem.replaced)
  }
}

/**
 * The CORRUPT error a handler throws when the root element `name` of `part` is not the one it reads. The element is
 * named `ns:local` for a known namespace, `{uri}local` for another and `local` for none.
 */
export function unexpectedRoot(name: XmlName, part: string): DocError {
  const local = clip(name.local)
  const shown = name.ns === '' ? local : isKnownNs(name.ns) ? `${name.ns}:${local}` : `{${clip(name.ns)}}${local}`
  return new DocError('CORRUPT', `Unexpected root element <${shown}>`, { part })
}

/** Turns an error of the tokenizer, of namespace resolution or of the decoder into a DocError that names the part. */
function withPart(err: unknown, part: string): unknown {
  if (err instanceof XmlSyntaxError)
    return new DocError('CORRUPT', `Malformed XML in ${part}: ${err.message}`, { part })
  // The tokenizer's depth error keeps its code and limit.
  if (err instanceof DocError && err.limit !== undefined && err.part === undefined)
    return new DocError(err.code, err.message, { part, limit: err.limit })
  // The decoder's: a runtime without the decoder the part needs.
  if (err instanceof DocError && err.code === 'UNSUPPORTED_RUNTIME' && err.part === undefined)
    return new DocError(err.code, err.message, { part, cause: err.cause })
  return err
}

/** What an open element does with its events. */
const EMIT = 0 // sent on
const SKIP = 1 // dropped with its subtree
// PASS: not sent, but its content is: a chosen mc:Fallback, a stray mc:Choice or mc:Fallback, an ignored element that
// mc:ProcessContent names.
const PASS = 2
const ALTERNATES = 3 // an mc:AlternateContent: only its chosen branch is sent
const CHOICE = 4 // the first mc:Choice of an mc:AlternateContent that is understood (see PartReader.understood)
type Role = typeof EMIT | typeof SKIP | typeof PASS | typeof ALTERNATES | typeof CHOICE

/** What the namespaces an Office program understands start with: a Choice that requires another one is not read. */
const OFFICE_NAMESPACES: readonly string[] = [
  'http://schemas.microsoft.com/',
  'http://schemas.openxmlformats.org/',
  'http://purl.oclc.org/ooxml/',
  'urn:schemas-microsoft-com:',
]

/** The namespace of a14:m, the element PowerPoint and Word wrap an Office Math equation of a DrawingML text in. */
const A14_NAMESPACE = 'http://schemas.microsoft.com/office/drawing/2010/main'

/**
 * The most names of one mc:ProcessContent that are read (see PartReader.addProcessContent): the rest of the value is
 * not read, so what is held is bounded by the open elements times this.
 */
const MAX_PROCESS_CONTENT = 64

/** The first mc:Choice of an mc:AlternateContent that is understood. */
interface Branch {
  /** Where its events start in the held log. */
  readonly start: number
  /** The estimated size of the held log where its events start. */
  readonly startBytes: number
  /**
   * It has non-whitespace text or an `a:graphicData` element, or outgrew the bound on what may be held, so it is
   * sent and the mc:Fallback is not.
   */
  productive: boolean
}

/** The choice made so far in an mc:AlternateContent. */
interface Alternates {
  /** A branch has been chosen: later ones are skipped. */
  done: boolean
  /**
   * The first mc:Choice, once it has ended without proving productive. Its events wait at the end of the held log:
   * an mc:Fallback drops them, otherwise they are the chosen branch.
   */
  waiting: Branch | undefined
}

interface Frame {
  readonly name: XmlName
  readonly role: Role
  /** The prefix bindings this element's declarations replaced, to restore when it ends. */
  readonly saved: readonly Binding[] | undefined
  /** The namespaces this element's mc:Ignorable counted as ignorable, each once, to count down when it ends. */
  readonly ignored: ReadonlySet<string> | undefined
  /**
   * The names this element's mc:ProcessContent added (see PartReader.processContent), by namespace, each once, to count
   * down when it ends.
   */
  readonly processed: ReadonlyMap<string, ReadonlySet<string>> | undefined
  /** ALTERNATES: its state. CHOICE: the state of its mc:AlternateContent. */
  readonly alternates: Alternates | undefined
  /** CHOICE: its branch. */
  readonly branch: Branch | undefined
}

interface Binding {
  readonly prefix: string
  readonly uri: string | undefined
}

interface Attr {
  readonly ns: string
  readonly uri: string
  readonly local: string
  readonly value: string
}

/** A held text event joins consecutive text of one branch; `pieces` counts the strings joined since it was flat. */
type HeldEvent =
  | { readonly kind: 'start'; readonly name: XmlName; readonly attrs: XmlAttrs }
  | { readonly kind: 'end'; readonly name: XmlName }
  | { readonly kind: 'text'; text: string; pieces: number }

/** A start tag with more attributes than this checks collisions with a Set rather than a scan, to stay linear. */
const COLLISION_SET_THRESHOLD = 8
const COLON = 0x3a
const NON_WHITESPACE = /\S/
const NO_ATTRS: XmlAttrs = { get: () => undefined }
/**
 * Text waiting to be sent is sent once it reaches this many UTF-16 code units, so the parser never holds a long text
 * whole (spec §5.2 memory model); the handler receives it in consecutive pieces of about this size and joins them.
 * The tokenizer gives long plain text in pieces of at most a slice (PARSE_SLICE bytes), which are joined up to this
 * size. Larger joined pieces measured worse on V8: with 64 Ki, one text of 100M characters needed about 16 MB more
 * heap.
 */
const MAX_PENDING_TEXT = 16 * 1024

/**
 * The bound on what undecided mc:Choice branches may hold (spec §5.2 memory model, Annex A3): the estimated heap size,
 * in bytes, of the held events. Their strings own their memory (`detach`), so this is all the log keeps alive. Only
 * what is held counts (not comments, skipped elements or a Choice its Fallback replaced), and the estimate does not
 * depend on how the input is split into chunks, so neither does the outcome.
 *
 * When an event takes the log past the bound, the open undecided branches count as productive: the log is sent, they
 * stream from then on and their mc:Fallback is dropped. This is a deliberate exception to the brief's markup
 * compatibility rule (a first Choice without text or `a:graphicData` yields to its Fallback), made by controller
 * ruling for the bound that spec A3 / §5.2 require: a Choice that large is content, not a placeholder for a small
 * legacy Fallback.
 */
const MAX_HELD_BYTES = 1024 * 1024
/*
 * Estimated heap bytes of held objects, besides their strings, rounded up from measurements on 64-bit V8: a held
 * event (its log entry, its object, its name); an element's attribute list (its object and its array, which keeps
 * spare room when grown); one attribute; one piece of a joined text, until the text is flattened.
 */
const HELD_EVENT_BYTES = 100
const HELD_ATTR_LIST_BYTES = 240
const HELD_ATTR_BYTES = 96
const HELD_PIECE_BYTES = 64

/**
 * The tokenizer's sink for one part: resolves namespaces, applies markup compatibility and sends the result to the
 * handler's output. Every step is linear in the input: scopes are undone element by element, and a held event is
 * logged once and then either sent or dropped once.
 */
class PartReader implements TokenSink {
  private readonly output: HandlerOutput
  /** The open elements, outermost first. */
  private readonly frames: Frame[] = []
  /** Prefix to namespace URI; '' is the default namespace ('' when there is none). */
  private readonly bindings = new Map<string, string>([['xml', XML_NAMESPACE]])
  /** The unknown namespaces (by canonical key, their URI) ignorable here, with the number of open elements saying so. */
  private readonly ignorable = new Map<string, number>()
  /**
   * The ignored elements whose content is read here (mc:ProcessContent; CEK-16): by namespace, the local names (`*` for
   * every element of it) with the number of open elements saying so. The namespace is its canonical key, the string
   * the bindings hold, never a copy: the URI of an unknown namespace may be long, and neither is it held again for each
   * name nor hashed again for each element looked up.
   */
  private readonly processContent = new Map<string, Map<string, number>>()
  /** The number of open SKIP elements. */
  private skipping = 0
  /**
   * The open mc:Choice branches not yet proved productive, outermost first. While there are any, events are held in
   * `log` instead of being sent. Each is nested in the ones before it, so an event that proves the innermost
   * productive proves them all.
   */
  private readonly undecided: Branch[] = []
  /** The held events in document order; empty unless a branch is undecided or waiting. */
  private log: HeldEvent[] = []
  /** The estimated heap size of `log`, in bytes. */
  private logBytes = 0

  constructor(handler: XmlHandler) {
    this.output = new HandlerOutput(handler)
  }

  /** True after code outside the parser (the handler or the scheduler) threw: its error is not the document's. */
  get inExternal(): boolean {
    return this.output.inExternal
  }

  external(fn: () => void): void {
    this.output.external(fn)
  }

  open(qname: string, raw: RawAttr[]): void {
    const saved = this.declare(raw)
    const colon = colonOf(qname)
    const uri = colon === -1 ? (this.bindings.get('') ?? '') : this.lookup(qname.slice(0, colon), qname)
    const name: XmlName = { ns: canonicalNs(uri), local: detach(colon === -1 ? qname : qname.slice(colon + 1)) }
    let attrs = this.attributes(qname, raw)
    const declared = attrs.find((a) => a.ns === NS.mc && a.local === 'Ignorable')
    const ignored = declared === undefined ? undefined : this.addIgnorable(declared.value)
    const processing = attrs.find((a) => a.ns === NS.mc && a.local === 'ProcessContent')
    const processed = processing === undefined ? undefined : this.addProcessContent(processing.value)
    const ignorable = this.ignorable
    if (ignorable.size > 0) attrs = attrs.filter((a) => !ignorable.has(a.ns))

    const parent = this.frames.at(-1)
    let role: Role = EMIT
    let alternates: Alternates | undefined
    let branch: Branch | undefined
    if (this.skipping > 0) {
      role = SKIP
    } else if (parent?.role === ALTERNATES && parent.alternates !== undefined) {
      const state = parent.alternates
      if (isMc(name, 'Choice') && !state.done && state.waiting === undefined && this.understood(attrs)) {
        role = CHOICE
        alternates = state
        branch = { start: this.log.length, startBytes: this.logBytes, productive: false }
        this.undecided.push(branch)
      } else if (isMc(name, 'Fallback') && !state.done) {
        // The first mc:Choice produced nothing (or there was none yet): the Fallback replaces it.
        if (state.waiting !== undefined) {
          this.log.length = state.waiting.start
          this.logBytes = state.waiting.startBytes
        }
        state.waiting = undefined
        state.done = true
        role = PASS
      } else {
        // A later mc:Choice, or one not understood: the next one, or the mc:Fallback, may still be chosen.
        role = SKIP
      }
    } else if (parent !== undefined && ignorable.has(name.ns) && !(name.ns === A14_NAMESPACE && name.local === 'm')) {
      // Never the root: a root skipped as ignorable would read as an empty part, and the readers' root checks would not run.
      // One that mc:ProcessContent names is left out, but its content is read (ECMA-376 Part 3 §10.1.2). An a14:m is
      // never skipped (XP-25): it is sent as an unknown wrapper, so the equation in it is read.
      role = this.processes(name) ? PASS : SKIP
    } else if (isMc(name, 'AlternateContent')) {
      role = ALTERNATES
      alternates = { done: false, waiting: undefined }
    } else if (isMc(name, 'Choice') || isMc(name, 'Fallback')) {
      role = PASS
    }
    if (role === SKIP) this.skipping++
    else if (role === EMIT) this.start(name, attrs)
    this.frames.push({ name, role, saved, ignored, processed, alternates, branch })
  }

  close(): void {
    // The tokenizer only closes the element it opened last.
    const frame = this.frames.pop() as Frame
    if (frame.saved !== undefined) {
      for (const { prefix, uri } of frame.saved) {
        if (uri === undefined) this.bindings.delete(prefix)
        else this.bindings.set(prefix, uri)
      }
    }
    if (frame.ignored !== undefined) countDown(this.ignorable, frame.ignored)
    if (frame.processed !== undefined) {
      for (const [ns, locals] of frame.processed) {
        const names = this.processContent.get(ns) as Map<string, number>
        countDown(names, locals)
        if (names.size === 0) this.processContent.delete(ns)
      }
    }
    switch (frame.role) {
      case EMIT:
        this.end(frame.name)
        break
      case SKIP:
        this.skipping--
        break
      case CHOICE: {
        const branch = frame.branch as Branch
        const alternates = frame.alternates as Alternates
        if (branch.productive) {
          alternates.done = true
        } else {
          // Still undecided, so it is the innermost undecided branch.
          this.undecided.pop()
          alternates.waiting = branch
        }
        break
      }
      case ALTERNATES:
        // A Choice that produced nothing and found no Fallback is still the chosen branch (spec §5.2). Inside an
        // undecided branch its events are already in place in the log; otherwise they are the whole log.
        if (frame.alternates?.waiting !== undefined && this.undecided.length === 0) this.sendLog()
        break
    }
  }

  text(s: string): void {
    if (this.skipping > 0) return
    // Text directly inside mc:AlternateContent belongs to no branch.
    if (this.frames.at(-1)?.role === ALTERNATES) return
    const text = detach(s)
    if (this.undecided.length === 0) this.output.text(text)
    else this.holdText(text)
  }

  private start(name: XmlName, attrs: readonly Attr[]): void {
    const list = attrs.length === 0 ? NO_ATTRS : new Attrs(attrs)
    if (this.undecided.length === 0) {
      this.output.start(name, list)
      return
    }
    // Namespace strings are not counted: they are shared with the bindings, one per declaration.
    let bytes = HELD_EVENT_BYTES + name.local.length + (attrs.length === 0 ? 0 : HELD_ATTR_LIST_BYTES)
    for (const a of attrs) bytes += HELD_ATTR_BYTES + a.local.length + a.value.length
    this.hold({ kind: 'start', name, attrs: list }, bytes, name.ns === NS.a && name.local === 'graphicData')
  }

  private end(name: XmlName): void {
    if (this.undecided.length === 0) this.output.end(name)
    else this.hold({ kind: 'end', name }, HELD_EVENT_BYTES, false)
  }

  /**
   * Logs text of the undecided branches. Text that follows held text of the innermost undecided branch joins it, so a
   * text event is held, and counted, once however the tokenizer split the text (at chunk boundaries, comments,
   * references, skipped elements); text never joins an event from before that branch began, which its mc:Fallback
   * may still drop.
   */
  private holdText(s: string): void {
    const proves = NON_WHITESPACE.test(s)
    const last = this.log.at(-1)
    if (last?.kind !== 'text' || this.log.length <= (this.undecided.at(-1) as Branch).start) {
      this.hold({ kind: 'text', text: s, pieces: 1 }, HELD_EVENT_BYTES + s.length, proves)
      return
    }
    last.text += s
    // Each joined piece costs a string node until the text is flattened. Flattening once the pieces would cost more
    // than the event's estimate keeps them within it, at a total cost linear in the text's length.
    if (++last.pieces * HELD_PIECE_BYTES > HELD_EVENT_BYTES + last.text.length) {
      last.text = detach(last.text)
      last.pieces = 1
    }
    this.count(s.length, proves)
  }

  /**
   * Logs an event of the undecided branches, `bytes` its estimated size. When it `proves` them productive, or takes
   * the log past its bound, they are proved.
   *
   * Proving here is always safe: no event is logged while a branch is waiting for its mc:Fallback (only the Fallback,
   * skipped elements and dropped text can follow it inside its mc:AlternateContent), so a waiting branch is never sent
   * before it is decided.
   */
  private hold(event: HeldEvent, bytes: number, proves: boolean): void {
    this.log.push(event)
    this.count(bytes, proves)
  }

  /** Adds `bytes` to the estimated size of the log, then proves the undecided branches if needed (see `hold`). */
  private count(bytes: number, proves: boolean): void {
    this.logBytes += bytes
    if (proves || this.logBytes > MAX_HELD_BYTES) this.prove()
  }

  /**
   * The event just logged is in every undecided branch and proves them productive, or takes the log past its bound:
   * they are all sent.
   */
  private prove(): void {
    for (const branch of this.undecided) branch.productive = true
    this.undecided.length = 0
    this.sendLog()
  }

  /** Sends the held events; there are few, as `hold` bounds them. */
  private sendLog(): void {
    const log = this.log
    this.log = []
    this.logBytes = 0
    for (const e of log) {
      if (e.kind === 'start') this.output.start(e.name, e.attrs)
      else if (e.kind === 'end') this.output.end(e.name)
      else this.output.text(e.text)
    }
  }

  /** Applies the namespace declarations among `raw`; returns the bindings they replaced. */
  private declare(raw: RawAttr[]): Binding[] | undefined {
    let saved: Binding[] | undefined
    for (const { qname, value } of raw) {
      if (!isDeclaration(qname)) continue
      const prefix = qname.length === 5 ? '' : detach(qname.slice(colonOf(qname) + 1))
      checkDeclaration(prefix, value)
      saved ??= []
      saved.push({ prefix, uri: this.bindings.get(prefix) })
      this.bindings.set(prefix, detach(value))
    }
    return saved
  }

  /** Resolves the attributes of `raw` that are not declarations; throws when two resolve to the same name. */
  private attributes(qname: string, raw: RawAttr[]): Attr[] {
    const attrs: Attr[] = []
    let prefixed = 0
    for (const { qname: name, value } of raw) {
      if (isDeclaration(name)) continue
      const colon = colonOf(name)
      if (colon === -1) {
        attrs.push({ ns: '', uri: '', local: detach(name), value: detach(value) })
      } else {
        const uri = this.lookup(name.slice(0, colon), name)
        attrs.push({ ns: canonicalNs(uri), uri, local: detach(name.slice(colon + 1)), value: detach(value) })
        prefixed++
      }
    }
    // The tokenizer rejected equal qualified names; two prefixes bound to one URI can still collide (Namespaces §6.3).
    if (prefixed > 1) checkCollisions(attrs, qname)
    return attrs
  }

  private lookup(prefix: string, qname: string): string {
    const uri = this.bindings.get(prefix)
    if (uri === undefined) throw new XmlSyntaxError(`Undeclared namespace prefix in "${clip(qname)}"`)
    return uri
  }

  /**
   * Counts as ignorable the namespaces an mc:Ignorable `value` names, resolving its prefixes in the current scope; each
   * namespace is counted once, however many times the value names it. Prefixes that are unbound or name a known
   * namespace are left out; they never make the part corrupt.
   *
   * The value is read prefix by prefix, so the memory used is bounded by the namespaces in scope, not by the number of
   * prefixes listed: a long value repeating one prefix compresses very well (spec §5.2 memory model, Annex A3).
   */
  private addIgnorable(value: string): Set<string> | undefined {
    let added: Set<string> | undefined
    const end = value.length
    let i = 0
    for (;;) {
      while (i < end && isXmlSpace(value.charCodeAt(i))) i++
      if (i === end) break
      const start = i
      while (i < end && !isXmlSpace(value.charCodeAt(i))) i++
      const uri = this.bindings.get(value.slice(start, i))
      if (uri === undefined) continue
      const key = canonicalNs(uri)
      if (isKnownNs(key) || added?.has(key)) continue
      this.ignorable.set(key, (this.ignorable.get(key) ?? 0) + 1)
      added ??= new Set()
      added.add(key)
    }
    return added
  }

  /**
   * Adds the names an mc:ProcessContent `value` lists (`prefix:local`, or `prefix:*` for every element of a namespace),
   * resolving their prefixes in the current scope; each name is counted once, however many times the value names it.
   * A name without a prefix, with an unbound prefix or in a known namespace is left out; none makes the part corrupt.
   * Of one value at most MAX_PROCESS_CONTENT names are taken, and the rest is not read. What is held is at most the
   * local names the value spells, and the work is linear in the value's length.
   */
  private addProcessContent(value: string): Map<string, Set<string>> | undefined {
    let added: Map<string, Set<string>> | undefined
    let taken = 0
    const end = value.length
    let i = 0
    while (taken < MAX_PROCESS_CONTENT) {
      while (i < end && isXmlSpace(value.charCodeAt(i))) i++
      if (i === end) break
      const start = i
      // The first colon of the name, found as it is read: a search past the name would make the work quadratic.
      let colon = -1
      for (; i < end; i++) {
        const c = value.charCodeAt(i)
        if (isXmlSpace(c)) break
        if (c === COLON && colon === -1) colon = i
      }
      if (colon <= start) continue
      const uri = this.bindings.get(value.slice(start, colon))
      if (uri === undefined) continue
      // The bindings' own string: canonicalNs gives an unknown namespace's URI as it is.
      const ns = canonicalNs(uri)
      if (isKnownNs(ns)) continue
      const local = value.slice(colon + 1, i)
      const mine = added?.get(ns)
      if (mine?.has(local)) continue
      // Owned: a slice of the value would keep all of it alive while the element is open.
      const owned = detach(local)
      let names = this.processContent.get(ns)
      if (names === undefined) {
        names = new Map()
        this.processContent.set(ns, names)
      }
      names.set(owned, (names.get(owned) ?? 0) + 1)
      added ??= new Map()
      if (mine === undefined) added.set(ns, new Set([owned]))
      else mine.add(owned)
      taken++
    }
    return added
  }

  /** Whether mc:ProcessContent names the ignored element `name` here, by name or by its namespace. */
  private processes(name: XmlName): boolean {
    const names = this.processContent.get(name.ns)
    return names !== undefined && (names.has(name.local) || names.has('*'))
  }

  /**
   * Whether an mc:Choice whose attributes are `attrs` is understood (DOCX-23, CEK-16): true without a `Requires`
   * attribute (of no namespace); with one, false when a prefix it names is bound, in the current scope, to a
   * namespace that is neither known (isKnownNs) nor an Office one (OFFICE_NAMESPACES). An unbound prefix is left out,
   * as in mc:Ignorable. The value is read prefix by prefix, without an array: the work is linear in its length.
   */
  private understood(attrs: readonly Attr[]): boolean {
    const requires = attrs.find((a) => a.ns === '' && a.local === 'Requires')
    if (requires === undefined) return true
    const value = requires.value
    const end = value.length
    let i = 0
    for (;;) {
      while (i < end && isXmlSpace(value.charCodeAt(i))) i++
      if (i === end) return true
      const start = i
      while (i < end && !isXmlSpace(value.charCodeAt(i))) i++
      const uri = this.bindings.get(value.slice(start, i))
      if (uri === undefined || isKnownNs(canonicalNs(uri))) continue
      if (!OFFICE_NAMESPACES.some((office) => uri.startsWith(office))) return false
    }
  }
}

/** Counts down, in `counts`, each of `keys`: a key whose count reaches 0 is removed. */
function countDown(counts: Map<string, number>, keys: ReadonlySet<string>): void {
  for (const key of keys) {
    const count = (counts.get(key) ?? 1) - 1
    if (count === 0) counts.delete(key)
    else counts.set(key, count)
  }
}

/**
 * Sends events to the handler, joining consecutive text pieces into flat strings (`StringJoiner`): into one text event,
 * or, once the text waiting to be sent reaches MAX_PENDING_TEXT, into consecutive events of about that size, so a long
 * text is never held whole (spec §5.2 memory model).
 */
class HandlerOutput implements XmlHandler {
  private readonly handler: XmlHandler
  /** The text not sent yet, from pieces that own their memory, so it keeps no input chunk alive. */
  private readonly pending = new StringJoiner()
  /** Set while code outside the parser runs; still set after it throws. */
  inExternal = false

  constructor(handler: XmlHandler) {
    this.handler = handler
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    this.flush()
    this.inExternal = true
    this.handler.start(name, attrs)
    this.inExternal = false
  }

  end(name: XmlName): void {
    this.flush()
    this.inExternal = true
    this.handler.end(name)
    this.inExternal = false
  }

  text(text: string): void {
    this.pending.append(text)
    if (this.pending.length >= MAX_PENDING_TEXT) this.flush()
  }

  external(fn: () => void): void {
    this.inExternal = true
    fn()
    this.inExternal = false
  }

  private flush(): void {
    if (this.pending.length === 0) return
    const text = this.pending.take()
    this.inExternal = true
    this.handler.text(text)
    this.inExternal = false
  }
}

class Attrs implements XmlAttrs {
  private readonly list: readonly Attr[]

  constructor(list: readonly Attr[]) {
    this.list = list
  }

  /** The first attribute wins when two namespace URIs share a canonical key (Strict and Transitional). */
  get(local: string, ns = ''): string | undefined {
    for (const a of this.list) if (a.local === local && a.ns === ns) return a.value
    return undefined
  }
}

function isMc(name: XmlName, local: string): boolean {
  return name.ns === NS.mc && name.local === local
}

/** XML 1.0 §2.3 white space: the separator of the prefixes in mc:Ignorable (an xsd:list). */
function isXmlSpace(c: number): boolean {
  return c === 0x20 || c === 0x09 || c === 0x0a || c === 0x0d
}

function isDeclaration(qname: string): boolean {
  return qname.startsWith('xmlns') && (qname.length === 5 || qname.charCodeAt(5) === COLON)
}

/**
 * The offset of the colon in a qualified name, or -1 when it has no prefix. Throws unless the name is a QName
 * (Namespaces in XML 1.0 §4): a non-empty prefix and local part, one colon, and a local part that may start a name.
 */
function colonOf(qname: string): number {
  const colon = qname.indexOf(':')
  if (colon === -1) return -1
  if (colon === 0 || colon === qname.length - 1 || qname.includes(':', colon + 1) || !canStartName(qname, colon + 1))
    throw new XmlSyntaxError(`"${clip(qname)}" is not a valid qualified name`)
  return colon
}

/**
 * Whether the character at `i` of a name the tokenizer accepted may also start a name: it is not one of the
 * characters XML 1.0 §2.3 allows only after the first (`-`, `.`, digits, U+00B7, U+0300–U+036F, U+203F–U+2040).
 */
function canStartName(s: string, i: number): boolean {
  const c = s.charCodeAt(i)
  return !(
    c === 0x2d ||
    c === 0x2e ||
    (c >= 0x30 && c <= 0x39) ||
    c === 0xb7 ||
    (c >= 0x300 && c <= 0x36f) ||
    c === 0x203f ||
    c === 0x2040
  )
}

/** Namespaces in XML 1.0 §3: the reserved prefixes and namespaces, and no empty namespace for a prefix. */
function checkDeclaration(prefix: string, uri: string): void {
  if (prefix === 'xmlns') throw new XmlSyntaxError('The xmlns prefix cannot be declared')
  if ((prefix === 'xml') !== (uri === XML_NAMESPACE))
    throw new XmlSyntaxError(`Only the xml prefix may be bound to ${XML_NAMESPACE}, and only to it`)
  if (uri === XMLNS_NAMESPACE) throw new XmlSyntaxError(`No prefix may be bound to ${XMLNS_NAMESPACE}`)
  if (prefix !== '' && uri === '') throw new XmlSyntaxError(`Prefix "${clip(prefix)}" is bound to an empty namespace`)
}

function checkCollisions(attrs: readonly Attr[], qname: string): void {
  let duplicate = false
  if (attrs.length <= COLLISION_SET_THRESHOLD) {
    for (let i = 1; i < attrs.length && !duplicate; i++) {
      const a = attrs[i] as Attr
      for (let j = 0; j < i && !duplicate; j++) {
        const b = attrs[j] as Attr
        duplicate = a.local === b.local && a.uri === b.uri
      }
    }
  } else {
    // A local name has no space, so the space separates it from the URI unambiguously.
    const seen = new Set<string>()
    for (const a of attrs) {
      const key = `${a.local} ${a.uri}`
      if (seen.has(key)) {
        duplicate = true
        break
      }
      seen.add(key)
    }
  }
  if (duplicate) throw new XmlSyntaxError(`Two attributes of <${clip(qname)}> have the same namespace and local name`)
}
