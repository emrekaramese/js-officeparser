/**
 * Strings shorter than this are copied when sliced, so they never keep a larger string alive (V8's minimum length of
 * a sliced string). Longer slices may be views into the string they were cut from.
 */
const MIN_VIEW_LENGTH = 13

/**
 * Returns a string equal to `s` that owns its memory: it does not keep a larger parent string alive, as a slice of a
 * decoded input chunk would (spec §5.2 memory model). Costs one copy of `s`; strings shorter than 13 characters are
 * returned unchanged, as engines copy those already.
 */
export function detach(s: string): string {
  // Slicing the concatenation flattens it into a new string of s.length + 1 characters; the result is a view of that.
  return s.length < MIN_VIEW_LENGTH ? s : ` ${s}`.slice(1)
}

// The C0 and C1 control characters and DEL: U+0000–U+001F and U+007F–U+009F.
// biome-ignore lint/suspicious/noControlCharactersInRegex: control characters are exactly what this matches
const CONTROL_CHARACTERS = /[\u0000-\u001f\u007f-\u009f]/g

/**
 * `text` for an error or warning message: every control character (U+0000–U+001F, U+007F–U+009F) becomes a space, and
 * a text longer than `max` characters is cut to its first `max` and `…`. A name taken from the archive can then neither
 * forge a line of a log nor make a message tens of kilobytes long. A short text without control characters is returned
 * as it is.
 */
export function tidy(text: string, max = 1024): string {
  const out = text.replace(CONTROL_CHARACTERS, ' ')
  return out.length > max ? detach(`${out.slice(0, max)}…`) : out
}

/** The number of pieces a StringJoiner joins into one string at a time. */
const JOIN_BATCH = 1024

/**
 * Builds one string from many appended pieces without the rope that `+=` makes: V8 allocates a 32-byte node for each
 * concatenation of 13 or more characters, so a text joined from many tiny pieces (a reference or a run of text between
 * comments each) would hold several times its length (spec §5.2 memory model). The pieces are kept in an array and
 * joined into one flat string every 1,024 pieces; `take` joins those once. The memory held is about the text's length,
 * however small the pieces are.
 */
export class StringJoiner {
  /** The pieces appended since the last batch was joined. */
  private pieces: string[] = []
  /** The earlier pieces, joined 1,024 at a time, in order. */
  private batches: string[] = []
  private size = 0

  /** The number of UTF-16 code units appended since the last `take`. */
  get length(): number {
    return this.size
  }

  append(s: string): void {
    if (s === '') return
    this.size += s.length
    const pieces = this.pieces
    pieces.push(s)
    if (pieces.length === JOIN_BATCH) {
      this.batches.push(pieces.join(''))
      this.pieces = []
    }
  }

  /**
   * Appends the text `other` holds, in order, and empties `other`. Its batches are moved as they are, so a long text
   * passed on through many joiners (nested OMML structures, say) is not copied at each of them.
   */
  absorb(other: StringJoiner): void {
    if (other.batches.length > 0) {
      // The pieces appended here so far come first.
      if (this.pieces.length > 0) this.batches.push(this.pieces.join(''))
      this.pieces = []
      for (const batch of other.batches) {
        this.batches.push(batch)
        this.size += batch.length
      }
    }
    for (const piece of other.pieces) this.append(piece)
    other.pieces = []
    other.batches = []
    other.size = 0
  }

  /**
   * Returns the text appended since the last `take` and starts again empty. The text is a new flat string, except
   * when there was a single piece: that piece is returned as it was given.
   */
  take(): string {
    const { pieces, batches } = this
    this.pieces = []
    this.batches = []
    this.size = 0
    if (batches.length === 0) return pieces.join('')
    if (pieces.length > 0) batches.push(pieces.join(''))
    return batches.join('')
  }
}

/**
 * A 64-bit hash of the UTF-16 code units of `s`, in base 36: a flat one-byte string of at most 15 characters. It tells
 * long names apart by a short key of their own (ResultBuilder.skipPart, the stand-in of a long relationship target).
 */
export function hash(s: string): string {
  // Two 32-bit lanes: FNV-1a, and a multiply-xorshift hash of other constants.
  let h = 0x811c9dc5
  let g = 0x9e3779b9
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    h = Math.imul(h ^ c, 0x01000193)
    g = Math.imul(g ^ c, 0x5bd1e995)
    g ^= g >>> 15
  }
  return `${(h >>> 0).toString(36)}:${(g >>> 0).toString(36)}`
}
