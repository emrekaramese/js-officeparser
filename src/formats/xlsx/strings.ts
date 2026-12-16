import { HELD, type HeldBudget } from '../../core/budget'
import { detach, StringJoiner } from '../../core/strings'
import { normalizeText, TextBuffer } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlHandler, type XmlName } from '../../xml/parse'

// The text of spreadsheet cells (spec §8.4): the shared-string table and the raw text of one cell.

const TAB = 0x09
const LF = 0x0a
const CR = 0x0d
const UNDERSCORE = 0x5f
const LOWER_X = 0x78

/** What a character XML does not allow becomes in a cell's text (see CellDecoder; XLSB's lf too). */
export const REPLACEMENT_CHARACTER: string = String.fromCharCode(0xfffd)

/** The length of an escape `_xHHHH_`. */
const ESCAPE_LENGTH = 7

/** What escapeAt gives when the text ends before it is known whether an escape starts there. */
const INCOMPLETE = -2

/** Where decoded text goes: a StringJoiner or a TextBuffer. */
interface TextSink {
  append(text: string): void
}

/**
 * XLSX-02, XLSX-15: the text of a cell as written in the part, decoded (see CellDecoder): `_xHHHH_` escapes become the
 * code unit they name, each CRLF and lone CR a LF, and characters XML does not allow U+FFFD. One pass over the code
 * units: decoded text is not scanned again, so `_x005F_x0041_` (an escaped `_` before `x0041_`) is `_x0041_`. No
 * regular expression runs over the text (spec §5.2 memory model). The result owns its memory (detach).
 */
export function decodeCellText(raw: string): string {
  const out = new StringJoiner()
  const decoder = new CellDecoder(false)
  decoder.write(raw, out)
  decoder.end(out)
  const text = out.take()
  // Unchanged, the text is `raw` itself; changed, it is joined from pieces or a lone replacement, a new string.
  return text === raw ? detach(raw) : text
}

/**
 * Decodes the text of a cell as it comes, in pieces (text events, runs), and writes it to a sink; the pieces of one
 * text are joined before they are decoded, so an escape split between two of them is decoded. One pass over the code
 * units, with no regular expression; decoded text is never scanned again.
 *
 * - An escape `_xHHHH_` (ECMA-376 ST_Xstring: a lowercase `x` and exactly four hexadecimal digits, of either case)
 *   becomes the UTF-16 code unit it names. Up to six code units at the end of a piece that may start one are carried
 *   to the next piece.
 * - Each CR, written or decoded, becomes a LF, and a LF right after it, written or decoded, is dropped: a CRLF is one
 *   line break, also when `_x000D_` is followed by a written line feed.
 * - Characters XML does not allow (spec §5.2) become U+FFFD: C0 controls other than tab, LF and CR (NUL included),
 *   U+FFFE, U+FFFF, and a surrogate that is not half of a pair. A high surrogate followed by a low one, each written
 *   or decoded, stays a pair. Text from the XML tokenizer has no such characters written, so only decoded ones change.
 *
 * `end` writes what is carried and starts again. With `owned`, every piece written owns its memory (detach): a sink
 * that keeps pieces as they are (a TextBuffer) must not keep a larger text alive through them.
 */
class CellDecoder {
  readonly #owned: boolean
  /** The end of the last piece, which may start an escape (at most six code units, written). */
  #carry = ''
  /** The last character written is a CR, written as LF: a LF right after it is dropped. */
  #afterCr = false
  /** A high surrogate that waits for the next code unit, which decides whether it is half of a pair; -1 when none. */
  #high = -1

  constructor(owned: boolean) {
    this.#owned = owned
  }

  write(text: string, sink: TextSink): void {
    this.#decode(text, sink, false)
  }

  /** Writes what is carried, as the end of the text, and starts again. */
  end(sink: TextSink): void {
    this.#decode('', sink, true)
  }

  #decode(text: string, sink: TextSink, last: boolean): void {
    const s = this.#carry === '' ? text : this.#carry + text
    this.#carry = ''
    let afterCr = this.#afterCr
    let high = this.#high
    /** Where the current run of characters written as they are starts. */
    let run = 0
    let end = s.length
    let i = 0
    while (i < end) {
      let c = s.charCodeAt(i)
      let next = i + 1
      let decoded = false
      if (c === UNDERSCORE) {
        const code = escapeAt(s, i)
        if (code >= 0) {
          c = code
          next = i + ESCAPE_LENGTH
          decoded = true
        } else if (code === INCOMPLETE && !last) {
          // The next piece decides; at the end of the text it is written as it is.
          this.#carry = s.slice(i)
          end = i
          break
        }
      }
      if (!decoded && high === -1) {
        if (isPlain(c) && !(c === LF && afterCr)) {
          afterCr = false
          i = next
          continue
        }
        if (isHigh(c) && i + 1 < end && isLow(s.charCodeAt(i + 1))) {
          afterCr = false
          i += 2
          continue
        }
      }
      if (run < i) sink.append(this.#piece(s, run, i))
      run = next
      i = next
      if (high !== -1) {
        // The high surrogate cleared afterCr.
        const pair = isLow(c)
        sink.append(pair ? String.fromCharCode(high, c) : REPLACEMENT_CHARACTER)
        high = -1
        if (pair) continue
      }
      const wasCr = afterCr
      afterCr = c === CR
      if (c === CR || (c === LF && !wasCr)) sink.append('\n')
      else if (isHigh(c)) high = c
      else if (c !== LF) sink.append(isPlain(c) ? String.fromCharCode(c) : REPLACEMENT_CHARACTER)
    }
    if (run < end) sink.append(this.#piece(s, run, end))
    if (last) {
      if (high !== -1) sink.append(REPLACEMENT_CHARACTER)
      high = -1
      afterCr = false
    }
    this.#afterCr = afterCr
    this.#high = high
  }

  /** s[from, to), written as it is. */
  #piece(s: string, from: number, to: number): string {
    if (from === 0 && to === s.length) return s
    const piece = s.slice(from, to)
    return this.#owned ? detach(piece) : piece
  }
}

/**
 * The code unit the escape `_xHHHH_` at `s[i]` (an underscore) names; -1 when no escape starts there, INCOMPLETE when
 * `s` ends before that is known.
 */
function escapeAt(s: string, i: number): number {
  const length = s.length
  if (i + 1 === length) return INCOMPLETE
  if (s.charCodeAt(i + 1) !== LOWER_X) return -1
  let code = 0
  for (let k = i + 2; k < i + ESCAPE_LENGTH - 1; k++) {
    if (k === length) return INCOMPLETE
    const digit = hexDigit(s.charCodeAt(k))
    if (digit === -1) return -1
    code = code * 16 + digit
  }
  if (i + ESCAPE_LENGTH - 1 === length) return INCOMPLETE
  return s.charCodeAt(i + ESCAPE_LENGTH - 1) === UNDERSCORE ? code : -1
}

/** The value of the hexadecimal digit `c` (0-9, A-F, a-f), or -1 when it is not one. */
function hexDigit(c: number): number {
  if (c >= 0x30 && c <= 0x39) return c - 0x30
  const lower = c | 0x20
  return lower >= 0x61 && lower <= 0x66 ? lower - 0x61 + 10 : -1
}

/**
 * Whether the code unit `c` is written as it is: an XML character on its own (XML 1.0 §2.2) other than CR, so not a
 * surrogate, U+FFFE, U+FFFF or a C0 control other than tab and LF. XLSB's lf uses it too, so that both formats give
 * the same text.
 */
export function isPlain(c: number): boolean {
  return c >= 0x20 ? c < 0xd800 || (c >= 0xe000 && c <= 0xfffd) : c === TAB || c === LF
}

export function isHigh(c: number): boolean {
  return c >= 0xd800 && c <= 0xdbff
}

export function isLow(c: number): boolean {
  return c >= 0xdc00 && c <= 0xdfff
}

/**
 * Joins the text of one cell as it is read, in pieces (its text events), holding no more of it than `maxChars + 1`
 * code units as it is, so that a text that fits the output keeps every character for `rows` (XLSX-15):
 *
 * - The raw text is held as it is (StringJoiner) up to `maxChars + 1` code units, and decoded by `take`.
 * - Past that, the text is decoded as it comes (CellDecoder), and the decoded text is held as it is up to `maxChars + 1`
 *   code units: escapes such as `_x000D_` make a text shorter once decoded, and a text that fits the output once
 *   decoded is whole too.
 * - Past that too, no output can show the text (its value in `rows` alone is longer than maxOutputChars). The rest goes
 *   on, decoded, into a TextBuffer of `maxChars` (kind 'cell'), which holds runs of blanks as one space and stops where
 *   no output can show the text: what is held stays bounded. `take` then gives that held form and `long` is true. The
 *   held form tells a number, a shared-string index, a Boolean or a date written with blanks around it, and whether the
 *   cell is filled; a text value it gives is not the cell's text, and the reader does not put it in `rows` (see
 *   SheetBuilder.tooLong, decision 19).
 */
export class CellText {
  readonly #maxChars: number
  readonly #raw = new StringJoiner()
  /** The text decoded as it comes, once it is longer than `maxChars + 1` as written (see the class). */
  readonly #decoded = new StringJoiner()
  /** Where the decoded text goes once it is longer than `maxChars + 1` too. */
  readonly #buffer: TextBuffer
  readonly #decoder = new CellDecoder(true)
  /** Where #decoder writes: #decoded, then #buffer (see #write). */
  readonly #sink: TextSink = { append: (piece) => this.#write(piece) }
  /** Where the text since the last `take` is: 'raw' (#raw), 'decoded' (#decoded) or 'long' (#buffer). */
  #stage: 'raw' | 'decoded' | 'long' = 'raw'
  #empty = true
  #long = false

  constructor(maxChars: number) {
    this.#maxChars = maxChars
    this.#buffer = new TextBuffer(maxChars, 'cell')
  }

  /** Whether nothing (or only '') was appended since the last `take`. */
  get empty(): boolean {
    return this.#empty
  }

  /**
   * Whether the text the last `take` gave is the held form of a text longer than `maxChars + 1` code units once
   * decoded, not the text itself (see the class).
   */
  get long(): boolean {
    return this.#long
  }

  append(text: string): void {
    if (text === '') return
    this.#empty = false
    if (this.#stage !== 'raw') {
      this.#decoder.write(text, this.#sink)
      return
    }
    if (this.#raw.length + text.length <= this.#maxChars + 1) {
      this.#raw.append(text)
      return
    }
    this.#stage = 'decoded'
    this.#decoder.write(this.#raw.take(), this.#sink)
    this.#decoder.write(text, this.#sink)
  }

  /**
   * Returns the text appended since the last `take`, decoded (see CellDecoder), or its held form when it is longer than
   * `maxChars + 1` code units decoded (see long), and starts again empty.
   */
  take(): string {
    this.#empty = true
    if (this.#stage === 'raw') {
      this.#long = false
      return decodeCellText(this.#raw.take())
    }
    // What the decoder carries can take the text past maxChars + 1.
    this.#decoder.end(this.#sink)
    this.#long = this.#stage === 'long'
    this.#stage = 'raw'
    return this.#long ? this.#buffer.take() : this.#decoded.take()
  }

  /** A piece of decoded text: held as it is while the decoded text is at most `maxChars + 1` long, then in #buffer. */
  #write(piece: string): void {
    if (this.#stage === 'decoded') {
      if (this.#decoded.length + piece.length <= this.#maxChars + 1) {
        this.#decoded.append(piece)
        return
      }
      this.#stage = 'long'
      this.#buffer.append(this.#decoded.take())
    }
    this.#buffer.append(piece)
  }
}

/**
 * Elements of a rich text (`x:si`, and an inline string's `x:is`: both CT_Rst) whose subtree gives no text: phonetic
 * runs and properties, and run properties.
 */
export const TEXTLESS: ReadonlySet<string> = new Set(['rPh', 'phoneticPr', 'rPr'])

/**
 * Reads a shared-string table (`x:sst`, XLSX-02). Each `x:si` child of the root is one entry, in order, an empty one
 * included; `count` and `uniqueCount` are not read and nothing is allocated ahead. The text of an entry is the text of
 * its `x:t` elements in order: `x:si/x:t`, the runs' `x:si/x:r/x:t`, and those of elements it does not know (spec §5.2:
 * unknown elements are descended into), but none inside `x:rPh`, `x:phoneticPr` or `x:rPr`.
 *
 * `[Plan kararı]` An entry is stored normalized (normalizeText of the decoded text), as only inline text keeps its raw
 * form in `rows` (XLSX-15): its text is decoded as it comes (CellDecoder, so an escape split between runs is decoded)
 * into a TextBuffer of `maxChars`, so what an entry holds is bounded and cut only where no output can show it, and a
 * whitespace-only entry is stored as '', which costs a cell that refers to it nothing to test for text. Each entry is
 * charged to `held` (HELD.sharedString, plus 2 bytes a character) before it is stored. A state machine over the
 * element depth, holding no stack.
 */
export class SharedStringsReader implements XmlHandler {
  readonly strings: string[] = []
  readonly #part: string
  readonly #text: TextBuffer
  readonly #held: HeldBudget
  readonly #decoder = new CellDecoder(true)
  #depth = 0
  /** Whether an `x:si` child of the root (depth 2) is open. */
  #inEntry = false
  /** The depth of the outermost open element of the entry whose subtree gives no text; 0 when there is none. */
  #skipDepth = 0
  /** The depth of the open `x:t` whose text is read; 0 when there is none. */
  #tDepth = 0

  constructor(part: string, maxChars: number, held: HeldBudget) {
    this.#part = part
    this.#text = new TextBuffer(maxChars, 'cell')
    this.#held = held
  }

  start(name: XmlName): void {
    const depth = ++this.#depth
    if (depth === 1) {
      if (name.ns !== NS.x || name.local !== 'sst') throw unexpectedRoot(name, this.#part)
      return
    }
    if (!this.#inEntry) {
      if (depth === 2 && name.ns === NS.x && name.local === 'si') this.#inEntry = true
      return
    }
    if (this.#skipDepth !== 0 || this.#tDepth !== 0 || name.ns !== NS.x) return
    if (name.local === 't') this.#tDepth = depth
    else if (TEXTLESS.has(name.local)) this.#skipDepth = depth
  }

  end(): void {
    const depth = this.#depth--
    if (depth === this.#skipDepth) this.#skipDepth = 0
    else if (depth === this.#tDepth) this.#tDepth = 0
    else if (depth === 2 && this.#inEntry) {
      this.#decoder.end(this.#text)
      // normalizeText returns a flat string that owns its memory.
      const text = normalizeText(this.#text.take())
      this.#held.charge(this.#part, HELD.sharedString + 2 * text.length)
      this.strings.push(text)
      this.#inEntry = false
    }
  }

  text(text: string): void {
    if (this.#tDepth !== 0 && this.#depth === this.#tDepth) this.#decoder.write(text, this.#text)
  }
}
