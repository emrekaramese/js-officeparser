import { detach, StringJoiner } from '../core/strings'

const TAB = 0x09
const LF = 0x0a
const VT = 0x0b
const FF = 0x0c
const CR = 0x0d
const SPACE = 0x20
const NBSP = 0xa0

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

/** Whether the UTF-16 code unit `c` is kept as it is: not a line break, a blank or a deleted character. */
function isKept(c: number): boolean {
  // The fast path: no character from '!' to U+009F is a line break, a blank or deleted.
  if (c > SPACE && c < NBSP) return true
  return c !== LF && c !== CR && !isBlank(c) && !isDeleted(c)
}

/**
 * Applies the plain-text rules of spec §8.1 to the raw text of a block or a cell: CRLF and CR become `\n`; NUL, the
 * soft hyphen and the zero-width characters above are deleted; runs of tabs, form feeds and Unicode spaces (NBSP
 * included) become one space; each line is trimmed, then the whole text. `\n` is kept. Idempotent.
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
 * The text line of one table row (spec §8.1): each cell is normalized and its line breaks become a space (`rows`
 * keep them), trailing empty cells are dropped, and the rest are joined with `' | '`. A row of empty cells gives ''.
 * Flat and owned like normalizeText's result (`join` returns a lone element as it is, so each element is flat).
 */
export function tableLine(cells: readonly string[]): string {
  const texts = cells.map((cell) => normalize(cell, true))
  let n = texts.length
  while (n > 0 && texts[n - 1] === '') n--
  texts.length = n
  return texts.join(' | ')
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
    if (c === LF) {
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
 * the table text makes those line breaks one space (tableLine) while its value in `rows` keeps them all.
 */
export type TextKind = 'block' | 'cell'

/**
 * Joins the raw text of a block or a table cell as it is read, holding no more of it than an output could show (spec
 * §5.2 memory model, §9): at most about three times the output limit `max`, however long the text is in the document
 * (a cell's line breaks excepted: `rows` keeps them). normalizeText and tableLine give the same result for the text it
 * holds as for the text appended, also when it is joined with other text before or after it, so texts joined from
 * paragraphs (a title, a cell) are held the same way, unless no output could show the result:
 *
 * - Characters normalizeText keeps (isKept) are held as they are.
 * - The other characters between two kept ones are held as normalizeText writes them: their line breaks (a CRLF
 *   counting as one) as '\n', else one space when there is a blank among them, else nothing.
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
 * A buffer can take in another (absorb) without reading its text again: a text joined from buffers nested to any
 * depth (OMML structures) costs one pass over its characters.
 *
 * A marker (appendMarker) is a string of characters no document text holds, that the owner of the text replaces once
 * it is taken (an OMML separator, which a later property can change). It counts for nothing, and the characters not
 * kept next to it are held as they would be at an edge, uncounted, so that whatever replaces it joins them as it
 * would have joined the raw text. The output length is then a lower bound: a text is full only when no output can show
 * it, and it holds at most its markers and the characters around them more than the bound above.
 */
export class TextBuffer {
  readonly #max: number
  readonly #cell: boolean
  /** The text held from the first kept character or marker on (see #lead). */
  readonly #out = new StringJoiner()
  /**
   * The characters not kept before the first kept character or marker, once one is held and there are any: what #skip
   * made of them (see the pending characters below, the arguments of #join), their line breaks as many as are held.
   */
  #lead: [lf: boolean, breaks: number, blank: boolean, cr: boolean] | undefined = undefined
  /** Whether what was held first is a marker, and whether what was held last is (see appendMarker). */
  #firstMarker = false
  #lastMarker = false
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
    this.#cell = kind === 'cell'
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
   * Appends the marker `marker` (see the class), which counts for nothing: the characters not kept before it and
   * after it are held as at an edge.
   */
  appendMarker(marker: string): void {
    if (this.#full) return
    this.#separate(true)
    this.#out.append(marker)
  }

  /**
   * Drops the text held, which no output can show where it is: the buffer is full and holds nothing, so that a buffer
   * taking it in (absorb) is full too.
   */
  drop(): void {
    this.take()
    this.#started = true
    this.#full = true
  }

  /**
   * Appends the text `b` holds as appending the text appended to `b` would, without reading it again: only the counts
   * at its edges are joined with this buffer's. Once that is past `max` (or `b` is full), this buffer is full, with all
   * of `b`'s text held. `b` is not to be used again.
   */
  absorb(b: TextBuffer): void {
    if (this.#full) return
    if (b.#started) {
      if (b.#lead) this.#join(...b.#lead)
      this.#separate(b.#firstMarker)
      this.#out.absorb(b.#out)
      this.#length += b.#length
      this.#lastMarker = b.#lastMarker
      if (b.#full || this.#length > this.#max) {
        this.#full = true
        return
      }
    }
    if (b.#pending) this.#join(b.#firstLf, b.#breaks, b.#blank, b.#cr)
  }

  /** Returns the text held (see the class) and starts again empty. */
  take(): string {
    if (!this.#full) this.#out.append(this.#edge())
    let lead = ''
    if (this.#lead) {
      const [lf, breaks, blank] = this.#lead
      // Before a marker, held as at an edge; before a kept character, a LF stays first and the rest is trimmed.
      if (this.#firstMarker) lead = edge(...this.#lead)
      else lead = `${(breaks > 0 ? !lf : blank) ? ' ' : ''}${'\n'.repeat(breaks)}`
    }
    const text = `${lead}${this.#out.take()}`
    this.#lead = undefined
    this.#firstMarker = false
    this.#lastMarker = false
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
    } else {
      if (isBlank(c)) this.#blank = true
      this.#cr = false
    }
  }

  /** A kept character comes, or a marker: the characters not held yet are held before it (see the class). */
  #separate(marker = false): void {
    if (this.#pending) {
      const breaks = this.#heldBreaks()
      if (!this.#started) {
        // The edge before the first kept character or marker, which is not counted: an edge is trimmed (see take).
        this.#lead = [this.#firstLf, breaks, this.#blank, this.#cr]
      } else if (marker || this.#lastMarker) {
        this.#out.append(edge(this.#firstLf, breaks, this.#blank, this.#cr))
      } else if (breaks > 0) {
        this.#out.append('\n'.repeat(breaks))
        this.#length += this.#cell ? 1 : breaks
      } else if (this.#blank) {
        this.#out.append(' ')
        this.#length++
      }
      this.#clear()
    }
    if (!this.#started) this.#firstMarker = marker
    this.#started = true
    this.#lastMarker = marker
  }

  /** The characters not held yet, once nothing follows them (see the class): a CR stays last, a LF first. */
  #edge(): string {
    if (!this.#pending) return ''
    // After a kept character no LF can join a CR before them; after a marker one can.
    const lf = this.#firstLf || (this.#started && !this.#lastMarker)
    return edge(lf, this.#heldBreaks(), this.#blank, this.#cr)
  }

  /** The line breaks not held yet, as many as are held for them (see the class). */
  #heldBreaks(): number {
    return this.#cell ? this.#breaks : Math.min(this.#breaks, this.#max + 1)
  }

  #clear(): void {
    this.#pending = false
    this.#firstLf = false
    this.#breaks = 0
    this.#blank = false
    this.#cr = false
  }
}

/**
 * A run of characters that are not kept, held as at an edge of a text (see TextBuffer): its `breaks` line breaks, the
 * last a CR when `cr`, after a space unless `lf` (it starts with a LF, or nothing it is joined after can end with a
 * CR); with none, one space when `blank`, else one soft hyphen, which normalizing deletes but which keeps a CR before
 * it and a LF after it two line breaks.
 */
function edge(lf: boolean, breaks: number, blank: boolean, cr: boolean): string {
  if (breaks === 0) return blank ? ' ' : SOFT_HYPHEN
  return `${lf ? '' : ' '}${'\n'.repeat(breaks - 1)}${cr ? '\r' : '\n'}`
}

function isLowSurrogate(c: number): boolean {
  return c >= 0xdc00 && c <= 0xdfff
}
