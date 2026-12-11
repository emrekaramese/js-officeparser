import { NS } from '../../xml/namespaces'
import type { XmlAttrs, XmlHandler, XmlName } from '../../xml/parse'
import { OmmlLinearizer } from '../omml'

/** One DrawingML paragraph (`a:p`) as read: raw text (normalized later by the result builder), level and bullet. */
export interface DmlParagraph {
  text: string
  /** `a:pPr@lvl`, clamped to 0–8; 0 when absent or not an integer. */
  level: number
  /** The bullet `a:pPr` sets: `a:buNone`, `a:buChar`, `a:buAutoNum`; undefined when it sets none of them. */
  bullet: 'none' | 'char' | 'autonum' | undefined
}

const MAX_LEVEL = 8
const INTEGER = /^[+-]?\d+$/

/** Elements whose subtree gives no text: run and end-of-paragraph properties, extension lists. */
const SKIPPED: ReadonlySet<string> = new Set(['rPr', 'endParaRPr', 'extLst'])
const BULLETS: ReadonlyMap<string, DmlParagraph['bullet']> = new Map([
  ['buNone', 'none'],
  ['buChar', 'char'],
  ['buAutoNum', 'autonum'],
])

/**
 * Reads the paragraphs of one DrawingML text body. It receives the events inside a `*:txBody` (or `dgm:t`) element,
 * the element itself excluded: the handler above it tracks the depth and forwards them. Each `a:p` is reported to
 * `onParagraph` as soon as it ends, so the output budget acts at once and no paragraph is kept.
 *
 * - Text: the `a:t` text of runs and fields, `\n` for `a:br`, and each Office Math equation (`m:oMath`, such as
 *   PowerPoint writes in `a14:m`) as linear text (spec §8.3); the equations of one `m:oMathPara` are joined with a
 *   space. Text inside `a:rPr`, `a:endParaRPr` and `a:extLst` is not read.
 * - Level and bullet come from the paragraph's own `a:pPr` (see DmlParagraph).
 *
 * A state machine over the element depth: it keeps only the open paragraph's text, never recurses over nesting, and
 * cuts no strings (the parser's strings already own their memory).
 */
export class TextBodyReader implements XmlHandler {
  private readonly onParagraph: (p: DmlParagraph) => void
  /** The number of open elements inside the text body. */
  private depth = 0
  /** The depth of the outermost open element whose subtree gives no text; 0 when there is none. */
  private skipDepth = 0
  /** The depth of the open `a:p`; 0 between paragraphs. */
  private paragraphDepth = 0
  /** The depth of the paragraph's own open `a:pPr`; 0 when there is none. */
  private pPrDepth = 0
  /** The depth of the open `a:t`; 0 when there is none. */
  private tDepth = 0
  /** The open equation and its depth. */
  private math: OmmlLinearizer | undefined
  private mathDepth = 0
  /** The depth of the open `m:oMathPara`, and whether one of its equations has given text yet. */
  private mathParaDepth = 0
  private mathParaHasText = false
  /** The open paragraph. */
  private paragraphText = ''
  private level = 0
  private bullet: DmlParagraph['bullet']

  constructor(onParagraph: (p: DmlParagraph) => void) {
    this.onParagraph = onParagraph
  }

  start(name: XmlName, attrs: XmlAttrs): void {
    const depth = ++this.depth
    if (this.skipDepth !== 0) return
    if (this.math !== undefined) {
      this.math.start(name, attrs)
      return
    }
    if (name.ns === NS.a) {
      if (SKIPPED.has(name.local)) this.skipDepth = depth
      else if (this.paragraphDepth === 0) {
        if (name.local === 'p') this.startParagraph(depth)
      } else this.startInParagraph(name.local, attrs, depth)
    } else if (name.ns === NS.m && this.paragraphDepth !== 0) {
      if (name.local === 'oMath') {
        this.math = new OmmlLinearizer()
        this.mathDepth = depth
      } else if (name.local === 'oMathPara' && this.mathParaDepth === 0) {
        this.mathParaDepth = depth
        this.mathParaHasText = false
      }
    }
  }

  end(name: XmlName): void {
    const depth = this.depth--
    if (this.skipDepth !== 0) {
      if (depth === this.skipDepth) this.skipDepth = 0
      return
    }
    if (this.math !== undefined) {
      if (depth === this.mathDepth) this.endEquation(this.math)
      else this.math.end(name)
      return
    }
    if (depth === this.paragraphDepth) this.endParagraph()
    else if (depth === this.tDepth) this.tDepth = 0
    else if (depth === this.pPrDepth) this.pPrDepth = 0
    else if (depth === this.mathParaDepth) this.mathParaDepth = 0
  }

  text(text: string): void {
    if (this.skipDepth !== 0) return
    if (this.math !== undefined) this.math.text(text)
    else if (this.tDepth !== 0 && this.depth === this.tDepth) this.paragraphText += text
  }

  private startParagraph(depth: number): void {
    this.paragraphDepth = depth
    this.paragraphText = ''
    this.level = 0
    this.bullet = undefined
  }

  private startInParagraph(local: string, attrs: XmlAttrs, depth: number): void {
    if (local === 't') {
      this.tDepth = depth
    } else if (local === 'br') {
      this.paragraphText += '\n'
    } else if (local === 'pPr' && depth === this.paragraphDepth + 1) {
      // The paragraph's own properties; a field's a:pPr (a:fld/a:pPr) is one level deeper and does not count.
      this.pPrDepth = depth
      this.level = parseLevel(attrs.get('lvl'))
    } else if (this.pPrDepth !== 0 && depth === this.pPrDepth + 1) {
      const bullet = BULLETS.get(local)
      if (bullet !== undefined) this.bullet = bullet
    }
  }

  private endEquation(math: OmmlLinearizer): void {
    this.math = undefined
    this.mathDepth = 0
    const text = math.text()
    if (text === '') return
    if (this.mathParaDepth !== 0) {
      if (this.mathParaHasText) this.paragraphText += ' '
      this.mathParaHasText = true
    }
    this.paragraphText += text
  }

  private endParagraph(): void {
    const paragraph: DmlParagraph = { text: this.paragraphText, level: this.level, bullet: this.bullet }
    this.paragraphDepth = 0
    this.pPrDepth = 0
    this.tDepth = 0
    this.mathParaDepth = 0
    this.paragraphText = ''
    this.onParagraph(paragraph)
  }
}

/** `a:pPr@lvl` as a level: an integer clamped to 0–8, else 0. */
function parseLevel(value: string | undefined): number {
  const s = value?.trim()
  if (s === undefined || !INTEGER.test(s)) return 0
  return Math.min(MAX_LEVEL, Math.max(0, Number(s)))
}
