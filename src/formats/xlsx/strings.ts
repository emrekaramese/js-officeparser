import { detach, StringJoiner } from '../../core/strings'
import { normalizeText, TextBuffer } from '../../text/normalize'
import { NS } from '../../xml/namespaces'
import { unexpectedRoot, type XmlHandler, type XmlName } from '../../xml/parse'

// The text of spreadsheet cells (spec §8.4): the shared-string table and the raw text of one cell.

const LF = 0x0a
const CR = 0x0d
const UNDERSCORE = 0x5f
const LOWER_X = 0x78

/** The length of an escape `_xHHHH_`. */
const ESCAPE_LENGTH = 7

/**
 * XLSX-02, XLSX-15: the text of a cell as written in the part, with its `_xHHHH_` escapes (ECMA-376 ST_Xstring: a
 * lowercase `x` and exactly four hexadecimal digits, of either case) decoded to the UTF-16 code unit they name, then
 * each CRLF and lone CR made a LF. One pass over the code units: decoded text is not scanned again, so `_x005F_x0041_`
 * (an escaped `_` before `x0041_`) is `_x0041_`, and a CR decoded from `_x000D_` makes one line break with a LF right
 * after it, written or decoded. No regular expression runs over the text (spec §5.2 memory model). The result owns
 * its memory (detach).
 */
export function decodeCellText(raw: string): string {
  const out = new StringJoiner()
  let pieces = 0
  /** Where the current run of characters copied as they are starts; 0 until a character is changed. */
  let run = 0
  /** The last character written is a CR, written as LF: a LF right after it is dropped. */
  let afterCr = false
  const length = raw.length
  let i = 0
  while (i < length) {
    let c = raw.charCodeAt(i)
    let next = i + 1
    let escaped = false
    if (c === UNDERSCORE) {
      const code = escapeAt(raw, i)
      if (code !== -1) {
        c = code
        next = i + ESCAPE_LENGTH
        escaped = true
      }
    }
    /** What the character becomes when it is not copied as it is: '' dropped, undefined copied. */
    let replacement: string | undefined
    if (c === CR) replacement = '\n'
    else if (c === LF && afterCr) replacement = ''
    else if (escaped) replacement = String.fromCharCode(c)
    afterCr = c === CR
    if (replacement !== undefined) {
      if (run < i) {
        out.append(raw.slice(run, i))
        pieces++
      }
      if (replacement !== '') {
        out.append(replacement)
        pieces++
      }
      run = next
    }
    i = next
  }
  if (run === 0) return detach(raw)
  if (run < length) {
    out.append(raw.slice(run))
    pieces++
  }
  const text = out.take()
  // A lone piece may be a view of `raw`; anything joined is a new flat string.
  return pieces === 1 ? detach(text) : text
}

/** The code unit the escape `_xHHHH_` at `raw[i]` names, or -1 when there is no escape there. */
function escapeAt(raw: string, i: number): number {
  if (i + ESCAPE_LENGTH > raw.length) return -1
  if (raw.charCodeAt(i + 1) !== LOWER_X || raw.charCodeAt(i + ESCAPE_LENGTH - 1) !== UNDERSCORE) return -1
  let code = 0
  for (let k = i + 2; k < i + ESCAPE_LENGTH - 1; k++) {
    const digit = hexDigit(raw.charCodeAt(k))
    if (digit === -1) return -1
    code = code * 16 + digit
  }
  return code
}

/** The value of the hexadecimal digit `c` (0-9, A-F, a-f), or -1 when it is not one. */
function hexDigit(c: number): number {
  if (c >= 0x30 && c <= 0x39) return c - 0x30
  const lower = c | 0x20
  return lower >= 0x61 && lower <= 0x66 ? lower - 0x61 + 10 : -1
}

/**
 * Joins the text of one cell as it is read, in pieces (its text events). The raw text is held as it is (StringJoiner)
 * up to `maxChars + 1` code units, so a text that fits the output keeps every character for `rows` (XLSX-15). Past
 * that, the whole text moves into a TextBuffer of `maxChars` (kind 'cell') and goes on there, so what is held stays
 * bounded: its normalized text is the raw text's up to where no output can show it (TextBuffer counts an escape at
 * its written length), and `rows` gets that held form, as a text that long rarely fits an output.
 */
export class CellText {
  readonly #maxChars: number
  readonly #raw = new StringJoiner()
  /** Where the text goes once it is longer than `maxChars + 1`. */
  readonly #buffer: TextBuffer
  /** Whether the text since the last `take` is in #buffer. */
  #buffered = false
  #empty = true

  constructor(maxChars: number) {
    this.#maxChars = maxChars
    this.#buffer = new TextBuffer(maxChars, 'cell')
  }

  /** Whether nothing (or only '') was appended since the last `take`. */
  get empty(): boolean {
    return this.#empty
  }

  append(text: string): void {
    if (text === '') return
    this.#empty = false
    if (this.#buffered) {
      this.#buffer.append(text)
      return
    }
    if (this.#raw.length + text.length <= this.#maxChars + 1) {
      this.#raw.append(text)
      return
    }
    this.#buffered = true
    this.#buffer.append(this.#raw.take())
    this.#buffer.append(text)
  }

  /** Returns the text appended since the last `take`, decoded (decodeCellText), and starts again empty. */
  take(): string {
    const raw = this.#buffered ? this.#buffer.take() : this.#raw.take()
    this.#buffered = false
    this.#empty = true
    return decodeCellText(raw)
  }
}

/** Children of an `x:si` whose subtree gives no text: phonetic runs and properties, and run properties. */
const SKIPPED: ReadonlySet<string> = new Set(['rPh', 'phoneticPr', 'rPr'])

/**
 * Reads a shared-string table (`x:sst`, XLSX-02). Each `x:si` child of the root is one entry, in order, an empty one
 * included; `count` and `uniqueCount` are not read and nothing is allocated ahead. The text of an entry is the text of
 * its `x:t` elements in order: `x:si/x:t`, the runs' `x:si/x:r/x:t`, and those of elements it does not know (spec §5.2:
 * unknown elements are descended into), but none inside `x:rPh`, `x:phoneticPr` or `x:rPr`.
 *
 * `[Plan kararı]` An entry is stored normalized (normalizeText of the decoded text), as only inline text keeps its raw
 * form in `rows` (XLSX-15): its text is held in a TextBuffer of `maxChars` while it is read, so what an entry holds is
 * bounded, and a whitespace-only entry is stored as '', which costs a cell that refers to it nothing to test for text.
 * A state machine over the element depth, holding no stack.
 */
export class SharedStringsReader implements XmlHandler {
  readonly strings: string[] = []
  readonly #part: string
  readonly #text: TextBuffer
  #depth = 0
  /** Whether an `x:si` child of the root (depth 2) is open. */
  #inEntry = false
  /** The depth of the outermost open element of the entry whose subtree gives no text; 0 when there is none. */
  #skipDepth = 0
  /** The depth of the open `x:t` whose text is read; 0 when there is none. */
  #tDepth = 0

  constructor(part: string, maxChars: number) {
    this.#part = part
    this.#text = new TextBuffer(maxChars, 'cell')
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
    else if (SKIPPED.has(name.local)) this.#skipDepth = depth
  }

  end(): void {
    const depth = this.#depth--
    if (depth === this.#skipDepth) this.#skipDepth = 0
    else if (depth === this.#tDepth) this.#tDepth = 0
    else if (depth === 2 && this.#inEntry) {
      // normalizeText returns a flat string that owns its memory.
      this.strings.push(normalizeText(decodeCellText(this.#text.take())))
      this.#inEntry = false
    }
  }

  text(text: string): void {
    if (this.#tDepth !== 0 && this.#depth === this.#tDepth) this.#text.append(text)
  }
}
