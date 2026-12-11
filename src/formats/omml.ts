import { TextBuffer, type TextKind } from '../text/normalize'
import { NS } from '../xml/namespaces'
import type { XmlAttrs, XmlHandler, XmlName } from '../xml/parse'

// Office Math (OMML) as simple, readable linear text (spec §8.3): (a)/(b), x^(2), x_(i), √(x), ∑_(i=1)^(n) k,
// delimiters as written; the parts of any other structure are joined with a space so digits never run together.

/** How an element's linear text is made. */
const SEQUENCE = 0 // the equation, an argument (m:e, m:num, …) or a run: its children's texts concatenated
const TEXT = 1 // m:t: its text
const PROPERTY = 2 // a property element and everything in it: no text
const JOIN = 3 // any other element: its children's non-empty texts joined with one space
const STRUCTURE = 4 // m:f, m:sSup, m:sSub, m:sSubSup, m:rad, m:nary, m:d: built from its arguments by name
type Kind = typeof SEQUENCE | typeof TEXT | typeof PROPERTY | typeof JOIN | typeof STRUCTURE

/** The math elements whose content is a sequence of math elements, written one after another. */
const SEQUENCES: ReadonlySet<string> = new Set(['r', 'e', 'num', 'den', 'sub', 'sup', 'deg', 'fName', 'lim', 'oMath'])
/** The math structures with a linear form of their own. */
const STRUCTURES: ReadonlySet<string> = new Set(['f', 'sSup', 'sSub', 'sSubSup', 'rad', 'nary', 'd'])

const DEFAULT_NARY_CHR = '∫'
const DEFAULT_BEG_CHR = '('
const DEFAULT_END_CHR = ')'
const DEFAULT_SEP_CHR = '|'

/** An open element. */
interface Frame {
  readonly kind: Kind
  /** Its local name in the math namespace; '' for elements of other namespaces. */
  readonly local: string
  /** SEQUENCE and JOIN: its text so far. */
  text: string
  /** TEXT: its text so far, once it has any (see OmmlLinearizer). */
  held: TextBuffer | undefined
  /** STRUCTURE: the texts of its math children, by local name, in order. */
  readonly args: Arg[] | undefined
  /** m:nary: m:naryPr/m:chr; m:d: m:dPr/m:begChr, m:sepChr, m:endChr. Undefined: the default. */
  chr: string | undefined
  begChr: string | undefined
  sepChr: string | undefined
  endChr: string | undefined
}

interface Arg {
  readonly local: string
  readonly text: string
}

/**
 * Turns one Office Math equation into linear text (spec §8.3). It receives the events inside one `m:oMath`
 * (the `m:oMath` element itself excluded); `text()` then gives the equation's text.
 *
 * - `m:r` → its `m:t` texts; `m:f` → `(num)/(den)`; `m:sSup` → `e^(sup)`; `m:sSub` → `e_(sub)`;
 *   `m:sSubSup` → `e_(sub)^(sup)`; `m:rad` → `√(e)`, or `√[deg](e)` when the degree has text;
 *   `m:nary` → `chr_(sub)^(sup) e` (`chr` from `m:naryPr/m:chr`, default `∫`);
 *   `m:d` → `begChr` + its `m:e` texts joined by `sepChr` + `endChr` (defaults `(`, `|`, `)`; '' is no character).
 *   Each of these characters is the first character of its `m:val` (ST_Char allows one).
 *   An empty sub- or superscript, degree or n-ary operand is left out with its marker.
 * - An argument (`m:e`, `m:num`, `m:sup`, …) is its elements' texts written one after another.
 * - Any other element (`m:func`, `m:acc`, `m:limLow`, `m:eqArr`, `m:m`, …): its children's non-empty texts joined with
 *   one space.
 * - Property elements (`m:*Pr`, `m:ctrlPr`, `w:rPr`, `a:rPr`) and text outside `m:t` give no text.
 *
 * Nesting is tracked with an explicit stack, so the depth of the equation never deepens the call stack. The text of
 * each `m:t` is held in a TextBuffer of the output limit `maxChars` and the `kind` of the text the equation is in, so a
 * single long `m:t` is held only as far as an output could show it (spec §5.2, §9).
 */
export class OmmlLinearizer implements XmlHandler {
  /** The open elements; the first is the equation itself and is never closed. */
  private readonly stack: Frame[] = [frame(SEQUENCE, '')]
  private readonly maxChars: number
  private readonly kind: TextKind

  constructor(maxChars: number, kind: TextKind) {
    this.maxChars = maxChars
    this.kind = kind
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const parent = this.stack.at(-1) as Frame
    const kind = parent.kind === PROPERTY ? PROPERTY : kindOf(name)
    const local = name.ns === NS.m ? name.local : ''
    if (kind === PROPERTY && local !== '') this.readCharacter(local, attrs)
    this.stack.push(frame(kind, local))
  }

  end(_name: XmlName): void {
    // The equation itself stays open; events are balanced, so this only guards against a stray end.
    if (this.stack.length < 2) return
    const child = this.stack.pop() as Frame
    const parent = this.stack.at(-1) as Frame
    const text = textOf(child)
    switch (parent.kind) {
      case SEQUENCE:
        parent.text += text
        break
      case TEXT:
        this.held(parent).append(text)
        break
      case JOIN:
        if (text !== '') parent.text = parent.text === '' ? text : `${parent.text} ${text}`
        break
      case STRUCTURE:
        if (child.local !== '') parent.args?.push({ local: child.local, text })
        break
    }
  }

  /** Receives the text between two element events (XmlHandler): only the text of `m:t` counts. */
  text(text: string): void
  /** The linear text of the equation, once all its events have been received. */
  text(): string
  text(text?: string): string | undefined {
    if (text === undefined) return (this.stack[0] as Frame).text
    const current = this.stack.at(-1) as Frame
    if (current.kind === TEXT) this.held(current).append(text)
    return undefined
  }

  /** The text of the `m:t` frame `f`. */
  private held(f: Frame): TextBuffer {
    f.held ??= new TextBuffer(this.maxChars, this.kind)
    return f.held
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
    text: '',
    held: undefined,
    args: kind === STRUCTURE ? [] : undefined,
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

/** The linear text of a closed element. */
function textOf(f: Frame): string {
  if (f.kind === PROPERTY) return ''
  if (f.kind === TEXT) return f.held?.take() ?? ''
  if (f.kind !== STRUCTURE) return f.text
  const args = f.args as Arg[]
  const e = argText(args, 'e')
  switch (f.local) {
    case 'f':
      return `(${argText(args, 'num')})/(${argText(args, 'den')})`
    case 'sSup':
      return e + script('^', argText(args, 'sup'))
    case 'sSub':
      return e + script('_', argText(args, 'sub'))
    case 'sSubSup':
      return e + script('_', argText(args, 'sub')) + script('^', argText(args, 'sup'))
    case 'rad': {
      const deg = argText(args, 'deg')
      return deg === '' ? `√(${e})` : `√[${deg}](${e})`
    }
    case 'nary': {
      const chr = f.chr ?? DEFAULT_NARY_CHR
      const operand = e === '' ? '' : ` ${e}`
      return chr + script('_', argText(args, 'sub')) + script('^', argText(args, 'sup')) + operand
    }
    case 'd': {
      // Built with `+=`, like the other structures, so the engine can keep it as a rope: a join would copy the whole
      // inner text again at every level of nested delimiters.
      const sep = f.sepChr ?? DEFAULT_SEP_CHR
      let text = f.begChr ?? DEFAULT_BEG_CHR
      let first = true
      for (const a of args) {
        if (a.local !== 'e') continue
        if (!first) text += sep
        text += a.text
        first = false
      }
      text += f.endChr ?? DEFAULT_END_CHR
      return text
    }
    default:
      // Every name in STRUCTURES has a case above; a structure added without one keeps its own (empty) text.
      return f.text
  }
}

/** The texts of the arguments named `local`, one after another (a well-formed structure has at most one). */
function argText(args: readonly Arg[], local: string): string {
  let text = ''
  for (const a of args) if (a.local === local) text += a.text
  return text
}

/** A sub- or superscript with its marker, or nothing when it is empty. */
function script(marker: string, text: string): string {
  return text === '' ? '' : `${marker}(${text})`
}
