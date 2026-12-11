import { StringJoiner } from '../core/strings'
import { TextBuffer, type TextKind } from '../text/normalize'
import { NS } from '../xml/namespaces'
import type { XmlAttrs, XmlHandler, XmlName } from '../xml/parse'

// Office Math (OMML) as simple, readable linear text (spec §8.3): (a)/(b), x^(2), x_(i), √(x), ∑_(i=1)^(n) k,
// delimiters as written; the parts of any other structure are joined with a space so digits never run together.

/** How an element's linear text is made. */
const SEQUENCE = 0 // the equation, an argument (m:e, m:num, …) or a run: its children's texts concatenated
const TEXT = 1 // m:t: its text
const PROPERTY = 2 // a property element and everything in it, or a child no structure is built from: no text
const JOIN = 3 // any other element: its children's non-empty texts joined with one space
const STRUCTURE = 4 // m:f, m:sSup, m:sSub, m:sSubSup, m:rad, m:nary, m:d: built from its arguments by name
type Kind = typeof SEQUENCE | typeof TEXT | typeof PROPERTY | typeof JOIN | typeof STRUCTURE

/** The math elements whose content is a sequence of math elements, written one after another. */
const SEQUENCES: ReadonlySet<string> = new Set(['r', 'e', 'num', 'den', 'sub', 'sup', 'deg', 'fName', 'lim', 'oMath'])
/** The math structures with a linear form of their own, and the arguments each is built from (see textOf). */
const STRUCTURES: ReadonlyMap<string, readonly string[]> = new Map([
  ['f', ['num', 'den']],
  ['sSup', ['e', 'sup']],
  ['sSub', ['e', 'sub']],
  ['sSubSup', ['e', 'sub', 'sup']],
  ['rad', ['deg', 'e']],
  ['nary', ['sub', 'sup', 'e']],
  ['d', ['e']],
])

const DEFAULT_NARY_CHR = '∫'
const DEFAULT_BEG_CHR = '('
const DEFAULT_END_CHR = ')'
const DEFAULT_SEP_CHR = '|'

// The markers of the separators of an m:d, which its last m:dPr sets (see resolve): control characters that no
// document text holds (XML 1.0 does not allow them, and the tokenizer replaces them). An m:d's text starts with
// BEGIN, its separator and BEGIN again, and ends with END; SEP stands for each separator in between.
const SEP = '\x01'
const BEGIN = '\x02'
const END = '\x03'

/**
 * How many characters more than the output limit the texts held may grow by past what settle leaves before it runs
 * again: it walks the open elements, so it runs at most once per `maxChars` + this many characters read, however
 * small the limit.
 */
const SETTLE_SLACK = 4096

/** An open element. */
interface Frame {
  readonly kind: Kind
  /** Its local name in the math namespace; '' for elements of other namespaces. */
  readonly local: string
  /** SEQUENCE, JOIN and TEXT: its text so far, once it has any. */
  text: TextBuffer | undefined
  /** STRUCTURE: the non-empty text of each argument it is built from, by local name. */
  readonly args: Map<string, TextBuffer> | undefined
  /** JOIN: a child has given text; m:d: an item (m:e) has ended. */
  more: boolean
  /** m:d: an item has text; a separator marker was written (see give). */
  content: boolean
  marked: boolean
  /** m:nary: m:naryPr/m:chr; m:d: m:dPr/m:begChr, m:sepChr, m:endChr. Undefined: the default. */
  chr: string | undefined
  begChr: string | undefined
  sepChr: string | undefined
  endChr: string | undefined
}

/**
 * Turns one Office Math equation into linear text (spec §8.3). It receives the events inside one `m:oMath`
 * (the `m:oMath` element itself excluded); `text()` then gives the equation's text.
 *
 * - `m:r` → its `m:t` texts; `m:f` → `(num)/(den)`; `m:sSup` → `e^(sup)`; `m:sSub` → `e_(sub)`;
 *   `m:sSubSup` → `e_(sub)^(sup)`; `m:rad` → `√(e)`, or `√[deg](e)` when the degree has text;
 *   `m:nary` → `chr_(sub)^(sup) e` (`chr` from `m:naryPr/m:chr`, default `∫`);
 *   `m:d` → `begChr` + its `m:e` texts joined by `sepChr` + `endChr` (defaults `(`, `|`, `)`; '' is no character).
 *   Each of these characters is the first character of its `m:val` (ST_Char allows one); the last one an `m:dPr` or
 *   `m:naryPr` sets is the one of the whole structure (CT_D puts `m:dPr` first; a later one counts all the same).
 *   An empty sub- or superscript, degree or n-ary operand is left out with its marker.
 * - An argument (`m:e`, `m:num`, `m:sup`, …) is its elements' texts written one after another.
 * - Any other element (`m:func`, `m:acc`, `m:limLow`, `m:eqArr`, `m:m`, …): its children's non-empty texts joined with
 *   one space.
 * - Property elements (`m:*Pr`, `m:ctrlPr`, `w:rPr`, `a:rPr`), the children a structure is not built from, and text
 *   outside `m:t` give no text.
 *
 * Nesting is tracked with an explicit stack, so the depth of the equation never deepens the call stack. Each text is
 * held in a TextBuffer of the output limit `maxChars` and the `kind` of the text the equation is in, and passed to the
 * parent element's buffer without being read again (TextBuffer.absorb), so a text costs one pass however deep it is.
 *
 * The text is the one the whole equation gives, whatever order its elements come in (a schema-invalid equation may
 * give a structure's arguments out of order or twice, or an m:dPr after the items): a structure's arguments are held
 * apart and built in order once it ends, and an m:d's separators are written as markers that are replaced by the
 * separator it ends with (resolve). What is held is bounded by the output (spec §5.2, §9): every text held has a place
 * in the equation's text, after at least the output length of the texts the elements hold before it (settle). One
 * placed past `maxChars` is dropped (TextBuffer.drop): no output can show it, nor what comes after it. Once nothing
 * still to come can be placed within `maxChars`, nothing more is read; the elements still open are closed with what
 * they hold, which gives a text no output can show past where it is cut either.
 */
export class OmmlLinearizer implements XmlHandler {
  /** The open elements; the first is the equation itself and is never closed. */
  private readonly stack: Frame[] = [frame(SEQUENCE, '')]
  private readonly maxChars: number
  private readonly kind: TextKind
  /** The sum of the output lengths of the texts the open elements hold (see the class). */
  private held = 0
  /** The sum `held` may grow to before settle runs. */
  private limit: number
  /** Nothing still to come can be shown: nothing more is read (see settle). */
  private stopped = false
  /** A separator marker was written: the text is resolved. */
  private marked = false

  constructor(maxChars: number, kind: TextKind) {
    this.maxChars = maxChars
    this.kind = kind
    this.limit = maxChars
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const parent = this.stack.at(-1) as Frame
    const local = name.ns === NS.m ? name.local : ''
    const kind =
      parent.kind === PROPERTY ||
      this.stopped ||
      (parent.kind === STRUCTURE && !STRUCTURES.get(parent.local)?.includes(local))
        ? PROPERTY
        : kindOf(name)
    if (kind === PROPERTY && local !== '') this.readCharacter(local, attrs)
    this.stack.push(frame(kind, local))
  }

  end(_name: XmlName): void {
    // The equation itself stays open; events are balanced, so this only guards against a stray end.
    if (this.stack.length < 2) return
    const child = this.stack.pop() as Frame
    const parent = this.stack.at(-1) as Frame
    this.held -= heldBy(child)
    if (child.kind !== PROPERTY) this.give(parent, child.local, this.textOf(child))
  }

  /** Receives the text between two element events (XmlHandler): only the text of `m:t` counts. */
  text(text: string): void
  /** The linear text of the equation, once all its events have been received. */
  text(): string
  text(text?: string): string | undefined {
    if (text === undefined) {
      const t = (this.stack[0] as Frame).text?.take() ?? ''
      return this.marked ? resolve(t) : t
    }
    const current = this.stack.at(-1) as Frame
    if (current.kind !== TEXT || this.stopped) return undefined
    current.text ??= new TextBuffer(this.maxChars, this.kind)
    const held = current.text
    const before = held.length
    held.append(text)
    this.grow(held.length - before)
    return undefined
  }

  /** The texts held grew by `n`: past the limit, they are settled. */
  private grow(n: number): void {
    this.held += n
    if (this.held > this.limit && !this.stopped) this.settle()
  }

  /**
   * Places each text the open elements hold in the equation's text (see the class): after the texts held before it in
   * the order the text is built in, the arguments of a structure in its own order, and the open child at the end of
   * its argument or of its parent's text. A text's place is at least the sum of their output lengths, and an element's
   * text at least the sum of those of the texts it and the elements open in it hold. A text placed past `maxChars` is
   * dropped. What is still to come goes at the end of an open element's text, or of one of a structure's arguments:
   * once the first of these places is past `maxChars` too, nothing more is read.
   */
  private settle(): void {
    const { stack, maxChars } = this
    /** Places `t` at `at`, dropping it past `maxChars`, and returns where what follows it is placed. */
    const place = (t: TextBuffer | undefined, at: number): number => {
      if (t === undefined) return at
      const length = t.length
      if (at > maxChars) {
        this.held -= length
        t.drop()
      }
      return at + length
    }
    let at = 0
    let next = Number.POSITIVE_INFINITY
    /** What the elements open from the current one on hold: all the texts held, at first. */
    let inner = this.held
    for (let i = 0; i < stack.length; i++) {
      const f = stack[i] as Frame
      if (f.kind === PROPERTY) break
      // Now what the elements open in it hold.
      inner -= heldBy(f)
      const args = f.args
      if (args === undefined) {
        at = place(f.text, at)
        next = Math.min(next, at + inner)
        continue
      }
      const child = stack[i + 1]
      let start = at
      const names = STRUCTURES.get(f.local) as readonly string[]
      for (let k = 0; k < names.length; k++) {
        const name = names[k] as string
        at = place(args.get(name), at)
        if (child !== undefined && child.local === name) {
          start = at
          at += inner
        }
        if (k === 0) next = Math.min(next, at)
      }
      at = start
    }
    if (next > maxChars) this.stopped = true
    this.limit = this.held + maxChars + SETTLE_SLACK
  }

  /**
   * Gives the text `t` of a closed child named `local` to its open parent: to its text, or to the argument `local` of
   * a structure. A JOIN writes a space between two non-empty texts, an `m:d` its separator between two items.
   */
  private give(parent: Frame, local: string, t: TextBuffer | undefined): void {
    const empty = t === undefined || t.empty
    let glue = ''
    /** An m:d's separator, written as a marker: the m:d's last m:dPr sets it (see textOf). */
    let separator = false
    if (parent.kind === JOIN) {
      if (empty) return
      if (parent.more) glue = ' '
      parent.more = true
    } else if (parent.local === 'd' && parent.kind === STRUCTURE) {
      // Every item counts, empty or not.
      if (!empty) parent.content = true
      separator = parent.more
      parent.more = true
    }
    if (empty && glue === '' && !separator) return
    const { args } = parent
    let into = args === undefined ? parent.text : args.get(local)
    const before = into?.length ?? 0
    if (into === undefined && glue === '' && !separator) into = t
    else {
      into ??= new TextBuffer(this.maxChars, this.kind)
      if (separator) {
        into.appendMarker(SEP)
        parent.marked = true
      } else into.append(glue)
      if (t !== undefined) into.absorb(t)
    }
    if (args === undefined) parent.text = into
    else args.set(local, into as TextBuffer)
    this.grow((into?.length ?? 0) - before)
  }

  /** The linear text of the closed element `f`, built from the texts it holds; undefined when it has none. */
  private textOf(f: Frame): TextBuffer | undefined {
    const args = f.args
    if (args === undefined) return f.text
    const t = new TextBuffer(this.maxChars, this.kind)
    const put = (s: string): void => t.append(s)
    /** The argument `local`; with a `marker`, in parentheses after it, unless it is empty. */
    const arg = (local: string, marker?: string): void => {
      const a = args.get(local)
      if (a === undefined) return
      if (marker !== undefined) put(`${marker}(`)
      t.absorb(a)
      if (marker !== undefined) put(')')
    }
    switch (f.local) {
      case 'f':
        put('(')
        arg('num')
        put(')/(')
        arg('den')
        put(')')
        break
      case 'sSup':
      case 'sSub':
      case 'sSubSup':
        arg('e')
        if (f.local !== 'sSup') arg('sub', '_')
        if (f.local !== 'sSub') arg('sup', '^')
        break
      case 'rad':
        put(args.has('deg') ? '√[' : '√(')
        if (args.has('deg')) {
          arg('deg')
          put('](')
        }
        arg('e')
        put(')')
        break
      case 'nary':
        put(f.chr ?? DEFAULT_NARY_CHR)
        arg('sub', '_')
        arg('sup', '^')
        if (args.has('e')) put(' ')
        arg('e')
        break
      case 'd': {
        if (f.marked) {
          const sep = f.sepChr ?? DEFAULT_SEP_CHR
          // No character at all: the text is empty, as the m:d's is.
          if (sep === '' && !f.content && f.begChr === '' && f.endChr === '') return undefined
          t.appendMarker(`${BEGIN}${sep}${BEGIN}`)
          this.marked = true
        }
        put(f.begChr ?? DEFAULT_BEG_CHR)
        arg('e')
        put(f.endChr ?? DEFAULT_END_CHR)
        if (f.marked) t.appendMarker(END)
        break
      }
    }
    return t
  }

  /** Records a character an `m:naryPr` or `m:dPr` child sets on its structure. */
  private readCharacter(local: string, attrs: XmlAttrs): void {
    const owner = this.stack.at(-1) as Frame
    const structure = this.stack.at(-2)
    if (structure?.kind !== STRUCTURE) return
    const raw = attrs.get('val', NS.m)
    if (raw === undefined) return
    const value = firstCharacter(raw)
    if (structure.local === 'nary' && owner.local === 'naryPr' && local === 'chr') structure.chr = value
    else if (structure.local === 'd' && owner.local === 'dPr') {
      if (local === 'begChr') structure.begChr = value
      else if (local === 'sepChr') structure.sepChr = value
      else if (local === 'endChr') structure.endChr = value
    }
  }
}

/**
 * The text `text` with each m:d's separator markers replaced by its separator (see SEP): BEGIN and the separator up to
 * the next BEGIN open an m:d, END closes it, SEP is the separator of the innermost m:d open. A text cut short ends
 * with m:ds still open.
 */
function resolve(text: string): string {
  const out = new StringJoiner()
  const separators: string[] = []
  let from = 0
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i)
    if (c > 3 || c === 0) continue
    if (i > from) out.append(text.slice(from, i))
    if (c === 1) out.append(separators.at(-1) ?? '')
    else if (c === 2) {
      const end = text.indexOf(BEGIN, i + 1)
      separators.push(text.slice(i + 1, end === -1 ? text.length : end))
      i = end === -1 ? text.length : end
    } else separators.pop()
    from = i + 1
  }
  if (from < text.length) out.append(text.slice(from))
  return out.take()
}

/**
 * The first character (code point) of an `m:val` of type ST_Char, which allows one character; '' stays '' (no
 * character). An `m:d` writes its `sepChr` between every two items, so a longer value would let a small part build a
 * text of `len(sepChr) × count(m:e)` characters before any output limit can act.
 */
function firstCharacter(value: string): string {
  // Destructuring takes one step of the string iterator; it never walks the rest of the value.
  const [c = ''] = value
  return c
}

/** The sum of the output lengths of the texts the open element `f` holds itself. */
function heldBy(f: Frame): number {
  let n = f.text?.length ?? 0
  if (f.args !== undefined) for (const a of f.args.values()) n += a.length
  return n
}

function frame(kind: Kind, local: string): Frame {
  return {
    kind,
    local,
    text: undefined,
    args: kind === STRUCTURE ? new Map() : undefined,
    more: false,
    content: false,
    marked: false,
    chr: undefined,
    begChr: undefined,
    sepChr: undefined,
    endChr: undefined,
  }
}

function kindOf(name: XmlName): Kind {
  if (name.ns === NS.m) {
    if (name.local === 't') return TEXT
    if (SEQUENCES.has(name.local)) return SEQUENCE
    if (STRUCTURES.has(name.local)) return STRUCTURE
    // m:rPr, m:fPr, m:naryPr, m:ctrlPr, m:oMathParaPr, …
    if (name.local.endsWith('Pr')) return PROPERTY
    return JOIN
  }
  if ((name.ns === NS.w || name.ns === NS.a) && name.local === 'rPr') return PROPERTY
  return JOIN
}
