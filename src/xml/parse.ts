import { DocError } from '../api/errors'
import type { Ctx } from '../core/context'
import { createXmlDecoder } from './decoder'
import { canonicalNs, isKnownNs, NS, XML_NAMESPACE, XMLNS_NAMESPACE } from './namespaces'
import { clip, type RawAttr, type TokenSink, XmlSyntaxError, XmlTokenizer } from './tokenizer'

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
  /** The text between two element events, in one piece. */
  text(text: string): void
}

const EMPTY_CHUNK = new Uint8Array(0)

/**
 * Parses an XML part streamed in `chunks` and reports it to `handler` (spec §5.2). The part is decoded and tokenized
 * chunk by chunk and never held whole; only the start of the first `mc:Choice` of an `mc:AlternateContent` is held,
 * until it is known whether that branch produces anything.
 *
 * Names are resolved by namespace URI to canonical keys, so Strict and Transitional documents read alike.
 * Markup compatibility: elements in `mc:Ignorable` namespaces that are not known are skipped with their subtree and
 * their attributes dropped; of an `mc:AlternateContent`, the first `mc:Choice` is sent when it has non-whitespace
 * text or an `a:graphicData` element (or when there is no `mc:Fallback`), the `mc:Fallback` otherwise. The mc
 * elements themselves are not sent. Adjacent text is sent as one event.
 *
 * Malformed XML, including an undeclared prefix, throws `DocError` CORRUPT with `part`; nesting deeper than
 * `maxXmlDepth` throws `DocError` LIMIT_EXCEEDED with `part`. Errors from `handler`, `chunks` and the scheduler
 * (such as the signal's reason) pass through unchanged.
 */
export async function parseXml(
  chunks: AsyncIterable<Uint8Array>,
  handler: XmlHandler,
  ctx: Ctx,
  part: string,
): Promise<void> {
  const decoder = createXmlDecoder()
  const reader = new PartReader(handler)
  const tokenizer = new XmlTokenizer(reader, ctx.limits.maxXmlDepth, () => reader.external(() => ctx.scheduler.check()))
  const run = (step: () => void): void => {
    try {
      step()
    } catch (err) {
      throw reader.inExternal ? err : withPart(err, part)
    }
  }
  for await (const chunk of chunks) {
    const text = decoder.decode(chunk, false)
    run(() => tokenizer.write(text))
    await ctx.scheduler.tick()
  }
  const rest = decoder.decode(EMPTY_CHUNK, true)
  run(() => {
    tokenizer.write(rest)
    tokenizer.end()
  })
}

/** Turns an error of the tokenizer or of namespace resolution into a DocError that names the part. */
function withPart(err: unknown, part: string): unknown {
  if (err instanceof XmlSyntaxError)
    return new DocError('CORRUPT', `Malformed XML in ${part}: ${err.message}`, { part })
  // The tokenizer's depth error keeps its code and limit.
  if (err instanceof DocError && err.limit !== undefined && err.part === undefined)
    return new DocError(err.code, err.message, { part, limit: err.limit })
  return err
}

/** What an open element does with its events. */
const EMIT = 0 // sent on
const SKIP = 1 // dropped with its subtree
const PASS = 2 // not sent, but its content is: a chosen mc:Fallback, a stray mc:Choice or mc:Fallback
const ALTERNATES = 3 // an mc:AlternateContent: only its chosen branch is sent
const CHOICE = 4 // the first mc:Choice of an mc:AlternateContent
type Role = typeof EMIT | typeof SKIP | typeof PASS | typeof ALTERNATES | typeof CHOICE

/** The first mc:Choice of an mc:AlternateContent. */
interface Branch {
  /** Where its events start in the held log. */
  readonly start: number
  /** It has non-whitespace text or an `a:graphicData` element, so it is sent and the mc:Fallback is not. */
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
  /** The namespaces this element's mc:Ignorable counted as ignorable, to count down when it ends. */
  readonly ignored: readonly string[] | undefined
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

type HeldEvent =
  | { readonly kind: 'start'; readonly name: XmlName; readonly attrs: XmlAttrs }
  | { readonly kind: 'end'; readonly name: XmlName }
  | { readonly kind: 'text'; readonly text: string }

/** A start tag with more attributes than this checks collisions with a Set rather than a scan, to stay linear. */
const COLLISION_SET_THRESHOLD = 8
const COLON = 0x3a
const IGNORABLE_SEPARATOR = /[\t\n\r ]+/
const NON_WHITESPACE = /\S/
const NO_ATTRS: XmlAttrs = { get: () => undefined }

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
    const name: XmlName = { ns: canonicalNs(uri), local: colon === -1 ? qname : qname.slice(colon + 1) }
    let attrs = this.attributes(qname, raw)
    const declared = attrs.find((a) => a.ns === NS.mc && a.local === 'Ignorable')
    const ignored = declared === undefined ? undefined : this.addIgnorable(declared.value)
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
      if (isMc(name, 'Choice') && !state.done && state.waiting === undefined) {
        role = CHOICE
        alternates = state
        branch = { start: this.log.length, productive: false }
        this.undecided.push(branch)
      } else if (isMc(name, 'Fallback') && !state.done) {
        // The first mc:Choice produced nothing (or there was none yet): the Fallback replaces it.
        if (state.waiting !== undefined) this.log.length = state.waiting.start
        state.waiting = undefined
        state.done = true
        role = PASS
      } else {
        role = SKIP
      }
    } else if (ignorable.has(name.ns)) {
      role = SKIP
    } else if (isMc(name, 'AlternateContent')) {
      role = ALTERNATES
      alternates = { done: false, waiting: undefined }
    } else if (isMc(name, 'Choice') || isMc(name, 'Fallback')) {
      role = PASS
    }
    if (role === SKIP) this.skipping++
    else if (role === EMIT) this.start(name, attrs.length === 0 ? NO_ATTRS : new Attrs(attrs))
    this.frames.push({ name, role, saved, ignored, alternates, branch })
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
    if (frame.ignored !== undefined) {
      for (const key of frame.ignored) {
        const count = (this.ignorable.get(key) ?? 1) - 1
        if (count === 0) this.ignorable.delete(key)
        else this.ignorable.set(key, count)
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
    if (this.undecided.length === 0) {
      this.output.text(s)
    } else {
      this.log.push({ kind: 'text', text: s })
      if (NON_WHITESPACE.test(s)) this.prove()
    }
  }

  private start(name: XmlName, attrs: XmlAttrs): void {
    if (this.undecided.length === 0) {
      this.output.start(name, attrs)
    } else {
      this.log.push({ kind: 'start', name, attrs })
      if (name.ns === NS.a && name.local === 'graphicData') this.prove()
    }
  }

  private end(name: XmlName): void {
    if (this.undecided.length === 0) this.output.end(name)
    else this.log.push({ kind: 'end', name })
  }

  /** The event just logged is in every undecided branch and makes them productive: they are all sent. */
  private prove(): void {
    for (const branch of this.undecided) branch.productive = true
    this.undecided.length = 0
    this.sendLog()
  }

  private sendLog(): void {
    const log = this.log
    this.log = []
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
      const prefix = qname.length === 5 ? '' : qname.slice(colonOf(qname) + 1)
      checkDeclaration(prefix, value)
      saved ??= []
      saved.push({ prefix, uri: this.bindings.get(prefix) })
      this.bindings.set(prefix, value)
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
        attrs.push({ ns: '', uri: '', local: name, value })
      } else {
        const uri = this.lookup(name.slice(0, colon), name)
        attrs.push({ ns: canonicalNs(uri), uri, local: name.slice(colon + 1), value })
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
   * Counts as ignorable the namespaces an mc:Ignorable `value` names, resolving its prefixes in the current scope.
   * Prefixes that are unbound or name a known namespace are left out; they never make the part corrupt.
   */
  private addIgnorable(value: string): string[] | undefined {
    let added: string[] | undefined
    for (const prefix of value.split(IGNORABLE_SEPARATOR)) {
      const uri = prefix === '' ? undefined : this.bindings.get(prefix)
      if (uri === undefined) continue
      const key = canonicalNs(uri)
      if (isKnownNs(key)) continue
      this.ignorable.set(key, (this.ignorable.get(key) ?? 0) + 1)
      added ??= []
      added.push(key)
    }
    return added
  }
}

/** Sends events to the handler, joining consecutive text into one event. */
class HandlerOutput implements XmlHandler {
  private readonly handler: XmlHandler
  private pending = ''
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
    this.pending += text
  }

  external(fn: () => void): void {
    this.inExternal = true
    fn()
    this.inExternal = false
  }

  private flush(): void {
    if (this.pending === '') return
    const text = this.pending
    this.pending = ''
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
