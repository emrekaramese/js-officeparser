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
 *   Each of these characters is the first character of its `m:val` (ST_Char allows one). A separator is the one set
 *   when the item after it ends: `m:dPr` comes before the items (CT_D), so that is the one of the whole `m:d`.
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
 * What is held is bounded by the output (spec §5.2, §9): every text held is part of the equation's text, and their
 * output lengths add up to at most the equation's, so once their sum is over `maxChars` no output can show the
 * equation. From then on nothing more is read; the elements still open are closed with what they hold, which gives a
 * text that no output can show either.
 */
export class OmmlLinearizer implements XmlHandler {
  /** The open elements; the first is the equation itself and is never closed. */
  private readonly stack: Frame[] = [frame(SEQUENCE, '')]
  private readonly maxChars: number
  private readonly kind: TextKind
  /** The sum of the output lengths of the texts the open elements hold (see the class). */
  private held = 0

  constructor(maxChars: number, kind: TextKind) {
    this.maxChars = maxChars
    this.kind = kind
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const parent = this.stack.at(-1) as Frame
    const local = name.ns === NS.m ? name.local : ''
    const kind =
      parent.kind === PROPERTY ||
      this.held > this.maxChars ||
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
    this.held -= child.text?.length ?? 0
    if (child.args !== undefined) for (const arg of child.args.values()) this.held -= arg.length
    if (child.kind !== PROPERTY) this.give(parent, child.local, this.textOf(child))
  }

  /** Receives the text between two element events (XmlHandler): only the text of `m:t` counts. */
  text(text: string): void
  /** The linear text of the equation, once all its events have been received. */
  text(): string
  text(text?: string): string | undefined {
    if (text === undefined) return (this.stack[0] as Frame).text?.take() ?? ''
    const current = this.stack.at(-1) as Frame
    if (current.kind !== TEXT || this.held > this.maxChars) return undefined
    current.text ??= new TextBuffer(this.maxChars, this.kind)
    const held = current.text
    const before = held.length
    held.append(text)
    this.held += held.length - before
    return undefined
  }

  /**
   * Gives the text `t` of a closed child named `local` to its open parent: to its text, or to the argument `local` of
   * a structure. A JOIN writes a space between two non-empty texts, an `m:d` its separator between two items.
   */
  private give(parent: Frame, local: string, t: TextBuffer | undefined): void {
    const empty = t === undefined || t.empty
    let glue = ''
    if (parent.kind === JOIN) {
      if (empty) return
      if (parent.more) glue = ' '
      parent.more = true
    } else if (parent.local === 'd' && parent.kind === STRUCTURE) {
      // Every item counts, empty or not.
      if (parent.more) glue = parent.sepChr ?? DEFAULT_SEP_CHR
      parent.more = true
    }
    if (empty && glue === '') return
    const { args } = parent
    let into = args === undefined ? parent.text : args.get(local)
    const before = into?.length ?? 0
    if (into === undefined && glue === '') into = t
    else {
      into ??= new TextBuffer(this.maxChars, this.kind)
      into.append(glue)
      if (t !== undefined) into.absorb(t)
    }
    if (args === undefined) parent.text = into
    else args.set(local, into as TextBuffer)
    this.held += (into?.length ?? 0) - before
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
      case 'd':
        put(f.begChr ?? DEFAULT_BEG_CHR)
        arg('e')
        put(f.endChr ?? DEFAULT_END_CHR)
        break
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
 * The first character (code point) of an `m:val` of type ST_Char, which allows one character; '' stays '' (no
 * character). An `m:d` writes its `sepChr` between every two items, so a longer value would let a small part build a
 * text of `len(sepChr) × count(m:e)` characters before any output limit can act.
 */
function firstCharacter(value: string): string {
  // Destructuring takes one step of the string iterator; it never walks the rest of the value.
  const [c = ''] = value
  return c
}

function frame(kind: Kind, local: string): Frame {
  return {
    kind,
    local,
    text: undefined,
    args: kind === STRUCTURE ? new Map() : undefined,
    more: false,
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
