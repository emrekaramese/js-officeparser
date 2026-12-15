import type { TableTextFormat } from '../api/types'
import { detach, StringJoiner } from '../core/strings'

const TAB = 0x09
const LF = 0x0a
const VT = 0x0b
const FF = 0x0c
const CR = 0x0d
const SPACE = 0x20
const NEL = 0x85
const NBSP = 0xa0
const LS = 0x2028
const PS = 0x2029

/**
 * Whether the UTF-16 code unit `c` is a blank: tab, vertical tab, form feed or a Unicode space separator (\p{Zs}:
 * U+0020, NBSP, U+1680, U+2000–U+200A, U+202F, U+205F, U+3000). `\n` is not a blank.
 */
function isBlank(c: number): boolean {
  return (
    c === SPACE ||
    c === TAB ||
    c === VT ||
    c === FF ||
    c === NBSP ||
    c === 0x1680 ||
    (c >= 0x2000 && c <= 0x200a) ||
    c === 0x202f ||
    c === 0x205f ||
    c === 0x3000
  )
}

/**
 * Whether the UTF-16 code unit `c` is deleted: NUL, soft hyphen (U+00AD), zero-width space (U+200B), word joiner
 * (U+2060) or the zero-width no-break space / BOM (U+FEFF). ZWNJ (U+200C) and ZWJ (U+200D) are kept: deleting them
 * breaks emoji sequences (a family emoji would become three separate people) and Persian or Indic words.
 */
function isDeleted(c: number): boolean {
  return c === 0 || c === 0xad || c === 0x200b || c === 0x2060 || c === 0xfeff
}

/**
 * Whether the UTF-16 code unit `c` is a line break that stands alone: LF, NEL (U+0085), LINE SEPARATOR (U+2028) or
 * PARAGRAPH SEPARATOR (U+2029). CR, the other line break, makes one line break with a LF right after it.
 */
function isLineBreak(c: number): boolean {
  return c === LF || c === NEL || c === LS || c === PS
}

/** Whether the UTF-16 code unit `c` is kept as it is: not a line break, a blank or a deleted character. */
function isKept(c: number): boolean {
  // The fast path: no character from '!' to U+0084 is a line break, a blank or deleted.
  if (c > SPACE && c < NEL) return true
  return c !== CR && !isLineBreak(c) && !isBlank(c) && !isDeleted(c)
}

/**
 * Applies the plain-text rules of spec §8.1 to the raw text of a block or a cell: CRLF, CR, NEL (U+0085), LINE
 * SEPARATOR (U+2028) and PARAGRAPH SEPARATOR (U+2029) become `\n` (a CR before a NEL makes two); NUL, the soft
 * hyphen and the zero-width characters above are deleted; runs of tabs, form feeds and Unicode spaces (NBSP included)
 * become one space; each line is trimmed, then the whole text. `\n` is kept. Idempotent.
 *
 * One pass over the code units, with no regular expression: the memory used while it runs is about the size of the
 * text and of the result, however many characters it changes (spec §5.2 memory model; whole-text global replaces kept
 * a record per match, about 30 times the text for a tab-dense paragraph). The result is always a flat string that owns
 * its memory (context.md, string ownership), so the output holds memory proportional to its length, even for raw text
 * joined from many runs or a result cut from a much longer text.
 */
export function normalizeText(raw: string): string {
  return normalize(raw, false)
}

/**
 * normalizeText(raw) for a cell's value in `rows`: the line breaks before its first kept character stay too (a CRLF
 * counting as one), so that its lines stay aligned with those of the cells beside it (a cell that starts with an empty
 * paragraph). Those after its last kept character go, as with normalizeText; a cell with no kept character is ''.
 */
export function normalizeCellText(raw: string): string {
  let breaks = 0
  for (let i = 0; i < raw.length; i++) {
    const c = raw.charCodeAt(i)
    if (isKept(c)) return breaks === 0 ? normalizeText(raw) : `${'\n'.repeat(breaks)}${normalizeText(raw)}`
    if (isLineBreak(c)) breaks++
    else if (c === CR) {
      breaks++
      if (raw.charCodeAt(i + 1) === LF) i++
    }
  }
  return ''
}

/**
 * The line breaks of a cell's value in `rows` that its line in the table text (cellLine) does not show: all of them, a
 * CRLF counting as one, but one in each run between two kept characters, which cellLine makes the one space the text
 * has. For a value normalizeCellText gives, that is its length less that of its line: the line breaks before its first
 * kept character, and k - 1 for each run of k line breaks after it. A raw value (TableInput.rawStrings) has those after
 * its last kept character too, which `rows` keeps. ResultBuilder.addTable counts them towards maxOutputChars with the
 * text. One pass over the code units.
 */
export function extraBreaks(cell: string): number {
  let breaks = 0
  /** A kept character has come; a line break has come since the last one. */
  let started = false
  let run = false
  for (let i = 0; i < cell.length; i++) {
    const c = cell.charCodeAt(i)
    if (isKept(c)) {
      // cellLine makes a run between two kept characters the one space the text counts.
      if (started && run) breaks--
      started = true
      run = false
    } else if (c === CR || isLineBreak(c)) {
      breaks++
      run = true
      if (c === CR && cell.charCodeAt(i + 1) === LF) i++
    }
  }
  return breaks
}

/**
 * Whether normalizeText(raw) is not empty: whether `raw` has a character that is kept (not a line break, a blank or a
 * deleted character). It stops at the first such character.
 */
export function hasText(raw: string): boolean {
  for (let i = 0; i < raw.length; i++) if (isKept(raw.charCodeAt(i))) return true
  return false
}

/** The separator between two cells of a table line in each table text format (ExtractOptions.tableText). */
export const CELL_SEPARATORS: Readonly<Record<TableTextFormat, string>> = Object.freeze({
  tab: '\t',
  pipe: ' | ',
  csv: ',',
})

/**
 * The separator between two cells of a table flattened into text (a table in a DOCX cell or text box), whatever the
 * table text format: that text is a cell's value in `rows`, which does not depend on the format, and a tab would be a
 * blank there, one space once normalized.
 */
export const NESTED_SEPARATOR = ' | '

/** The one-line text of a table cell: normalized, its line breaks (with the spaces around them) one space. */
export function cellLine(cell: string): string {
  return normalize(cell, true)
}

/**
 * The text line of one table row (spec §8.1) in table text format `format`: each cell becomes its line (cellLine;
 * `rows` keep its line breaks), trailing empty cells are dropped, and the rest are written as the format needs and
 * joined with CELL_SEPARATORS[format]. 'tab' writes a cell as it is: its line holds no tab. 'pipe' writes each '|' of a
 * cell as '\|'. 'csv' puts a cell that holds ',' or '"' in double quotes, each '"' in it doubled. An empty cell is ''
 * in every format, and a row of empty cells gives ''. Flat and owned like normalizeText's result (`join` returns a lone
 * element as it is, so each element is flat: an escaped cell is joined by a StringJoiner from at least two pieces).
 */
export function tableLine(cells: readonly string[], format: TableTextFormat): string {
  const texts = cells.map(cellLine)
  let n = texts.length
  while (n > 0 && texts[n - 1] === '') n--
  texts.length = n
  if (format === 'pipe') for (let i = 0; i < n; i++) texts[i] = escapePipes(texts[i] as string)
  else if (format === 'csv') for (let i = 0; i < n; i++) texts[i] = quoteCsv(texts[i] as string)
  return texts.join(CELL_SEPARATORS[format])
}

/**
 * `text` with each '|' written '\|'; `text` itself when it has none. Joined with a StringJoiner, not replaceAll, whose
 * result is a rope of a node per match in V8: a cell of many '|' would hold several times its length.
 */
function escapePipes(text: string): string {
  let at = text.indexOf('|')
  if (at < 0) return text
  const out = new StringJoiner()
  let from = 0
  for (; at >= 0; at = text.indexOf('|', from)) {
    out.append(text.slice(from, at))
    out.append('\\|')
    from = at + 1
  }
  out.append(text.slice(from))
  return out.take()
}

/**
 * `text` as a CSV field: in double quotes, each '"' doubled, when it holds ',' or '"'; else `text` itself. Joined like
 * escapePipes.
 */
function quoteCsv(text: string): string {
  if (!text.includes(',') && !text.includes('"')) return text
  const out = new StringJoiner()
  out.append('"')
  let from = 0
  for (let at = text.indexOf('"'); at >= 0; at = text.indexOf('"', from)) {
    out.append(text.slice(from, at + 1))
    out.append('"')
    from = at + 1
  }
  out.append(text.slice(from))
  out.append('"')
  return out.take()
}

/**
 * normalizeText, or with `oneLine` the text of a table cell, whose line breaks (with the spaces around them, which
 * normalizing removes) become one space: what normalizing and then replacing each run of `\n` with a space gives.
 *
 * Between two kept characters, the characters in between become the line breaks among them (CRLF counting as one),
 * else one space when there is a blank among them, else nothing (only deleted characters); before the first kept
 * character and after the last they are dropped. The runs of kept characters, a lone space between two of them
 * included, are copied as slices and joined once (StringJoiner).
 */
function normalize(raw: string, oneLine: boolean): string {
  const out = new StringJoiner()
  let pieces = 0
  /** Where the current run of kept characters starts, or -1 outside one. */
  let run = -1
  /** A character has been kept: what comes before the next kept character becomes a separator. */
  let started = false
  /** Line breaks since the last kept character. */
  let breaks = 0
  /** A blank since the last kept character. */
  let blank = false
  const length = raw.length
  for (let i = 0; i < length; i++) {
    const c = raw.charCodeAt(i)
    if (isKept(c)) {
      if (run !== -1) continue
      if (started && (breaks > 0 || blank)) {
        out.append(oneLine || breaks === 0 ? ' ' : '\n'.repeat(breaks))
        pieces++
      }
      run = i
      started = true
      breaks = 0
      blank = false
      continue
    }
    // A lone space between two kept characters stays as it is, inside the run.
    if (c === SPACE && run !== -1 && i + 1 < length && isKept(raw.charCodeAt(i + 1))) continue
    if (run !== -1) {
      out.append(raw.slice(run, i))
      pieces++
      run = -1
    }
    if (isLineBreak(c)) {
      breaks++
    } else if (c === CR) {
      breaks++
      if (raw.charCodeAt(i + 1) === LF) i++
    } else if (!isDeleted(c)) {
      blank = true
    }
  }
  if (run !== -1) {
    out.append(raw.slice(run))
    pieces++
  }
  const text = out.take()
  // A lone piece is a slice of `raw`, which may be a view of it or `raw` itself; anything joined is a new flat string.
  return pieces === 1 ? detach(text) : text
}

const SOFT_HYPHEN = String.fromCharCode(0xad)

/**
 * What a TextBuffer holds, which sets how its line breaks count towards the output: 'block', the text of a block,
 * where normalizeText keeps each line break between two characters; 'cell', the text of a table cell, whose line in
 * the table text makes those line breaks one space (cellLine) while its value in `rows` keeps them all (the output
 * limit counts those its line does not show where the table is added: extraBreaks); 'line', the text of a cell that is
 * only ever shown as its line (a cell of a table flattened into text), which holds each run of line breaks between two
 * characters as the one space it becomes.
 */
export type TextKind = 'block' | 'cell' | 'line'

/**
 * Joins the raw text of a block or a table cell as it is read, holding no more of it than an output could show (spec
 * §5.2 memory model, §9): at most about three times the output limit `max`, however long the text is in the document
 * (a cell's line breaks excepted: `rows` keeps them all). A cell's output length here is that of its line, the lower
 * bound a reader knows while it holds the cell: the text of a cell can end up in a table flattened into one line, so
 * counting its line breaks here would cut text an output can show. ResultBuilder.addTable counts the line breaks its
 * line does not show (extraBreaks) towards the output limit when the table is added; what is held of them while the
 * cell is read is bounded by the input. normalizeText and cellLine give the same result for the text it holds as for
 * the text appended, also when it is joined with other text before or after it, so texts joined from paragraphs (a
 * title, a cell) are held the same way, unless no output could show the result:
 *
 * - Characters normalizeText keeps (isKept) are held as they are.
 * - The other characters between two kept ones are held as normalizeText writes them: their line breaks (a CRLF
 *   counting as one) as '\n', else one space when there is a blank among them, else nothing. A 'line' holds those
 *   line breaks as the one space cellLine makes of them.
 * - Those before the first kept character and after the last are held as as many line breaks, else one space, else
 *   (deleted characters only) one soft hyphen; a LF stays first and a CR last, so that joined after a CR or before a
 *   LF they make one line break with it exactly when they did.
 * - The text is full once its output length (normalizeText's result for a block, its line for a cell, both counted
 *   from the first kept character to the last) is over `max`. No output can show it, nor a text it is joined into,
 *   so nothing more is held. For the same reason a block's run of more than `max + 1` line breaks is held as
 *   `max + 1` of them: between two kept characters they are already too many.
 *
 * Its text is joined from pieces that own their memory (StringJoiner), so text appended in many small pieces (runs,
 * line breaks) costs no more than its length. What it holds before its first kept character and after its last is
 * kept as counts until `take`, so a run of line breaks there costs nothing however long it is.
 *
 * A buffer can take in another (absorb, absorbLine) without reading its text again: a text joined from buffers nested
 * to any depth (OMML structures, tables in tables) costs one pass over its characters.
 */
export class TextBuffer {
  readonly #max: number
  readonly #kind: TextKind
  /** The text held from the first kept character on (see #leadSpace). */
  readonly #out = new StringJoiner()
  /**
   * What is held before the first kept character, once one is: a space when it starts with one, then #leadBreaks line
   * breaks (see #separate).
   */
  #leadSpace = false
  #leadBreaks = 0
  /** The output length (see the class) of the text held, up to its last kept character. */
  #length = 0
  #full = false
  /** Whether a kept character is held. */
  #started = false
  // The characters appended since the last kept character, or since the start, which are not held yet:
  /** Whether there are any. */
  #pending = false
  /** Whether the first of them is a LF, which ends one line break with a CR just before it. */
  #firstLf = false
  /** The line breaks among them, a CRLF counting as one. */
  #breaks = 0
  /** Whether there is a blank among them. */
  #blank = false
  /** Whether the last of them is a CR, which ends one line break with a LF just after it. */
  #cr = false

  constructor(max: number, kind: TextKind) {
    this.#max = max
    this.#kind = kind
  }

  /** What it holds (see TextKind). */
  get kind(): TextKind {
    return this.#kind
  }

  /** Whether no output can show the text any more, so nothing more is held (see the class). */
  get full(): boolean {
    return this.#full
  }

  /** The output length of the text held (see the class): what it adds to the output it is in, past its edges. */
  get length(): number {
    return this.#length
  }

  /** Whether nothing (or only '') was appended since the last `take`. */
  get empty(): boolean {
    return !this.#started && !this.#pending
  }

  append(raw: string): void {
    if (this.#full) return
    const length = raw.length
    /** Where the current run of kept characters starts in `raw`, or -1 outside one. */
    let run = -1
    for (let i = 0; i < length; i++) {
      const c = raw.charCodeAt(i)
      if (!isKept(c)) {
        if (run !== -1) {
          this.#hold(raw, run, i)
          run = -1
        }
        this.#skip(c)
        continue
      }
      if (run === -1) {
        this.#separate()
        run = i
      }
      if (++this.#length > this.#max) {
        // No output can show the text: it is held up to this character (a whole surrogate pair), and no further.
        const end = c >= 0xd800 && c <= 0xdbff && isLowSurrogate(raw.charCodeAt(i + 1)) ? i + 2 : i + 1
        this.#hold(raw, run, end)
        this.#full = true
        return
      }
    }
    if (run !== -1) this.#hold(raw, run, length)
  }

  /**
   * Appends the text `b` holds as appending the text appended to `b` would, without reading it again: only the counts
   * at its edges are joined with this buffer's. Once that is past `max`, this buffer is full, with all of `b`'s text
   * held. A full `b` gives the text it holds, as `append(b.take())` would: this buffer is full only once its own
   * length is past its own `max`, which may leave more room than `b` had. `b` is not to be used again.
   */
  absorb(b: TextBuffer): void {
    if (this.#full) return
    if (b.#started) {
      if (b.#leadSpace || b.#leadBreaks > 0) this.#join(!b.#leadSpace, b.#leadBreaks, b.#leadSpace, false)
      this.#separate()
      this.#out.absorb(b.#out)
      this.#length += b.#length
      if (this.#length > this.#max) {
        this.#full = true
        return
      }
    }
    if (b.#pending) this.#join(b.#firstLf, b.#breaks, b.#blank, b.#cr)
  }

  /**
   * Appends the line of the cell text `b` holds, a buffer of kind 'line', as `append(cellLine(b.take()))` would,
   * without reading it again: its text from its first kept character to its last, and nothing of what it holds before
   * and after them (a line is trimmed). A `b` without a kept character adds nothing. Full as in absorb. `b` is not to
   * be used again.
   */
  absorbLine(b: TextBuffer): void {
    if (this.#full || !b.#started) return
    this.#separate()
    this.#out.absorb(b.#out)
    this.#length += b.#length
    if (this.#length > this.#max) this.#full = true
  }

  /** Returns the text held (see the class) and starts again empty. */
  take(): string {
    if (!this.#full) this.#out.append(this.#edge())
    const text = `${this.#leadSpace ? ' ' : ''}${'\n'.repeat(this.#leadBreaks)}${this.#out.take()}`
    this.#leadSpace = false
    this.#leadBreaks = 0
    this.#length = 0
    this.#full = false
    this.#started = false
    this.#clear()
    return text
  }

  /** Holds `raw` from `start` to `end`, a run of kept characters, as a string that owns its memory. */
  #hold(raw: string, start: number, end: number): void {
    this.#out.append(start === 0 && end === raw.length ? raw : detach(raw.slice(start, end)))
  }

  /**
   * A run of characters that are not kept joins those not held yet, as #skip would join them one by one: `firstLf`,
   * `breaks`, `blank` and `cr` are what #skip makes of the run alone.
   */
  #join(firstLf: boolean, breaks: number, blank: boolean, cr: boolean): void {
    if (!this.#pending) {
      this.#pending = true
      this.#firstLf = firstLf
    } else if (this.#cr && firstLf) {
      // A CR before it and the LF it starts with are one line break, which the CR counted.
      breaks--
    }
    this.#breaks += breaks
    if (blank) this.#blank = true
    this.#cr = cr
  }

  /** `c`, which is not kept, joins the characters not held yet. */
  #skip(c: number): void {
    if (!this.#pending) {
      this.#pending = true
      this.#firstLf = c === LF
    }
    if (c === LF) {
      // After a CR, the LF of a CRLF: the CR counted the line break.
      if (this.#cr) this.#cr = false
      else this.#breaks++
    } else if (c === CR) {
      this.#breaks++
      this.#cr = true
    } else if (isLineBreak(c)) {
      // NEL, LS or PS: a line break of its own, also after a CR.
      this.#breaks++
      this.#cr = false
    } else {
      if (isBlank(c)) this.#blank = true
      this.#cr = false
    }
  }

  /** A kept character comes: the characters not held yet are held before it (see the class). */
  #separate(): void {
    if (this.#pending) {
      const breaks = this.#heldBreaks()
      if (!this.#started) {
        // The edge before the first kept character, which is not counted: an edge is trimmed. A LF stays first.
        this.#leadSpace = breaks > 0 ? !this.#firstLf : this.#blank
        this.#leadBreaks = breaks
      } else if (breaks > 0) {
        // In a line they are the one space cellLine makes of them.
        this.#out.append(this.#kind === 'line' ? ' ' : '\n'.repeat(breaks))
        this.#length += this.#kind === 'block' ? breaks : 1
      } else if (this.#blank) {
        this.#out.append(' ')
        this.#length++
      }
      this.#clear()
    }
    this.#started = true
  }

  /** The characters not held yet, once nothing follows them (see the class): a CR stays last, a LF first. */
  #edge(): string {
    if (!this.#pending) return ''
    const breaks = this.#heldBreaks()
    if (breaks === 0) return this.#blank ? ' ' : SOFT_HYPHEN
    const first = this.#started || this.#firstLf ? '' : ' '
    return `${first}${'\n'.repeat(breaks - 1)}${this.#cr ? '\r' : '\n'}`
  }

  /** The line breaks not held yet, as many as are held for them (see the class). */
  #heldBreaks(): number {
    return this.#kind === 'block' ? Math.min(this.#breaks, this.#max + 1) : this.#breaks
  }

  #clear(): void {
    this.#pending = false
    this.#firstLf = false
    this.#breaks = 0
    this.#blank = false
    this.#cr = false
  }
}

function isLowSurrogate(c: number): boolean {
  return c >= 0xdc00 && c <= 0xdfff
}
