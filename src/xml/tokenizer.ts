import { DocError } from '../api/errors'
import { detach } from '../core/strings'

/** An attribute as written in a start tag: its qualified name and its value with references expanded. */
export interface RawAttr {
  qname: string
  value: string
}

/** Receives the tokens of a document in document order. */
export interface TokenSink {
  /** A start tag, or an empty-element tag (`selfClosing`), which is followed by `close` at once. */
  open(qname: string, attrs: RawAttr[], selfClosing: boolean): void
  close(qname: string): void
  /** Character data with references expanded. Consecutive calls are not merged; the consumer joins them. */
  text(s: string): void
}

/** The input is not well-formed XML, or uses something the tokenizer refuses (DOCTYPE, entities beyond the 5). */
export class XmlSyntaxError extends Error {
  override readonly name: 'XmlSyntaxError' = 'XmlSyntaxError'
}

const MODE_TEXT = 0
const MODE_TAG = 1
const MODE_COMMENT = 2
const MODE_PI = 3
const MODE_CDATA = 4
type Mode = typeof MODE_TEXT | typeof MODE_TAG | typeof MODE_COMMENT | typeof MODE_PI | typeof MODE_CDATA

/** Where the input ended, by mode, for the error `end` throws. */
const UNEXPECTED_END = [
  'in an incomplete reference, tag or character',
  'inside a tag',
  'inside a comment',
  'inside a processing instruction',
  'inside a CDATA section',
] as const

const TAB = 0x09
const LF = 0x0a
const CR = 0x0d
const SPACE = 0x20
const BANG = 0x21
const QUOT = 0x22
const HASH = 0x23
const APOS = 0x27
const SLASH = 0x2f
const SEMICOLON = 0x3b
const LT = 0x3c
const EQUALS = 0x3d
const GT = 0x3e
const QUESTION = 0x3f
const LOWER_X = 0x78

const COMMENT_OPEN = '<!--'
const COMMENT_CLOSE = '-->'
const PI_CLOSE = '?>'
const CDATA_OPEN = '<![CDATA['
const CDATA_CLOSE = ']]>'

/** `onProgress` runs once per this many tokens (spec §5.2: cancellation is checked about every 64K tokens). */
const PROGRESS_INTERVAL = 65_536
/** The longest reference accepted: `&#x`, 8 hex digits and `;`. A longer one is an error, never an overflow. */
const MAX_REFERENCE_LENGTH = 12
/** A start tag with this many attributes checks duplicates with a Set rather than a scan, to stay linear. */
const DUPLICATE_SET_THRESHOLD = 8
const MAX_CODE_POINT = 0x10ffff
const REPLACEMENT_CHARACTER = String.fromCharCode(0xfffd)
/** The longest piece of the document quoted in an error message. */
const MAX_QUOTED = 40

// Characters XML 1.0 forbids (§2.2) plus NUL. With the u flag the surrogate range matches lone surrogates only.
// biome-ignore lint/suspicious/noControlCharactersInRegex: control characters are exactly what this matches
const INVALID_CHARS = /[\0-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]/gu
// The same set plus the tab, line feed and carriage return that attribute value normalization turns into spaces.
// biome-ignore lint/suspicious/noControlCharactersInRegex: control characters are exactly what this matches
const ATTRIBUTE_CHARS = /[\0-\x1F\uD800-\uDFFF\uFFFE\uFFFF]/gu
const DECIMAL_DIGITS = /^[0-9]{1,8}$/
const HEX_DIGITS = /^[0-9A-Fa-f]{1,8}$/

// XML 1.0 (fifth edition) §2.3 NameStartChar and NameChar, for names with non-ASCII characters.
const NAME_START_CHARS =
  ':A-Z_a-z\\xC0-\\xD6\\xD8-\\xF6\\xF8-\\u02FF\\u0370-\\u037D\\u037F-\\u1FFF\\u200C\\u200D\\u2070-\\u218F' +
  '\\u2C00-\\u2FEF\\u3001-\\uD7FF\\uF900-\\uFDCF\\uFDF0-\\uFFFD\\u{10000}-\\u{EFFFF}'
const NAME = new RegExp(`^[${NAME_START_CHARS}][${NAME_START_CHARS}.0-9\\xB7\\u0300-\\u036F\\u203F\\u2040-]*$`, 'u')

// The same classes for ASCII, as a lookup table: the fast path for the names Office writes.
const NAME_CHAR = 1
const NAME_START = 2
const ASCII_NAME = asciiNameTable()

/**
 * A strict, streaming XML 1.0 tokenizer (spec §5.2). Text is fed in chunks with `write`, split anywhere (inside a tag,
 * a reference or a surrogate pair), and `end` closes the input; the tokens reach the sink as they complete.
 *
 * - The XML declaration, other processing instructions and comments are skipped; CDATA sections become text.
 * - Only the entities `amp`, `lt`, `gt`, `quot`, `apos` and character references are expanded. DOCTYPE (and any
 *   other markup declaration), an unknown entity, or a malformed or out-of-range character reference throws.
 * - Attribute values may use either quote, with whitespace around `=`; a literal tab, line feed or carriage return
 *   in a value becomes a space. A duplicate attribute or a `<` in a value throws.
 * - Characters XML 1.0 forbids and lone surrogates become U+FFFD; NUL is dropped, also outside the root element.
 * - Mismatched or unclosed elements, a missing or second root element, and non-whitespace text or references outside
 *   the root element throw.
 *
 * Problems throw XmlSyntaxError; nesting deeper than `maxDepth` throws DocError LIMIT_EXCEEDED (`maxXmlDepth`).
 * The work is iterative and linear in the input: an unfinished token is resumed, never rescanned, on the next
 * write. Tags (whose attributes are delivered together) and references are kept until they end; comments and
 * processing instructions are skipped and CDATA text is passed on as it arrives, so only a few characters of them
 * are carried over. `onProgress` runs once every 65,536 tokens; an error it throws stops tokenizing.
 */
export class XmlTokenizer {
  private readonly sink: TokenSink
  private readonly maxDepth: number
  private readonly onProgress: (() => void) | undefined
  /** Qualified names of the open elements, outermost first; each owns its memory (`detach`). */
  private readonly stack: string[] = []
  private rootSeen = false
  private mode: Mode = MODE_TEXT
  /** The unfinished end of the previous write, processed again in front of the next one (a few characters). */
  private carry = ''
  /** The pieces, from its `<`, of a tag that previous writes did not finish. */
  private tagParts: string[] = []
  /** Offset of the current tag's `<` in this write's text (0 when the tag began in an earlier write). */
  private tagStart = 0
  /** The quote character of the attribute value the tag scan is inside, or 0. */
  private quote = 0
  /** Offsets of the next `<` and `&` in this write's text (its length when there is none); -1 when unknown. */
  private nextLt = -1
  private nextAmp = -1
  private tokens = 0

  constructor(sink: TokenSink, maxDepth: number, onProgress?: () => void) {
    this.sink = sink
    this.maxDepth = maxDepth
    this.onProgress = onProgress
  }

  write(chunk: string): void {
    const s = this.carry + chunk
    this.carry = ''
    this.nextLt = -1
    this.nextAmp = -1
    let i = 0
    while (i < s.length) {
      switch (this.mode) {
        case MODE_TEXT:
          i = this.readText(s, i)
          break
        case MODE_TAG:
          i = this.readTag(s, i)
          break
        case MODE_COMMENT:
          i = this.skipPast(s, i, COMMENT_CLOSE)
          break
        case MODE_PI:
          i = this.skipPast(s, i, PI_CLOSE)
          break
        case MODE_CDATA:
          i = this.readCdata(s, i)
          break
      }
    }
  }

  /** Ends the input: throws unless it ended after a complete document. */
  end(): void {
    if (this.mode !== MODE_TEXT || this.carry !== '')
      throw new XmlSyntaxError(`Unexpected end of input ${UNEXPECTED_END[this.mode]}`)
    const open = this.stack.at(-1)
    if (open !== undefined) throw new XmlSyntaxError(`Element <${clip(open)}> is not closed`)
    if (!this.rootSeen) throw new XmlSyntaxError('The document has no root element')
  }

  /** Character data up to the next `<` or `&`, or the markup or reference at `i`. */
  private readText(s: string, i: number): number {
    if (this.nextLt < i) this.nextLt = indexOrLength(s, '<', i)
    if (this.nextAmp < i) this.nextAmp = indexOrLength(s, '&', i)
    const stop = Math.min(this.nextLt, this.nextAmp)
    if (stop === i) return s.charCodeAt(i) === LT ? this.readMarkup(s, i) : this.readReference(s, i)
    let end = stop
    // Inside the root, a high surrogate that ends the input waits for the code unit that may complete it.
    if (end === s.length && this.stack.length > 0 && isHighSurrogate(s.charCodeAt(end - 1))) {
      end--
      this.carry = s.slice(end)
    }
    if (end > i) this.characters(s, i, end)
    return stop
  }

  private characters(s: string, from: number, to: number): void {
    if (this.stack.length > 0) {
      this.emit(s.slice(from, to))
    } else {
      for (let j = from; j < to; j++) {
        const c = s.charCodeAt(j)
        if (!isSpace(c) && c !== 0)
          throw new XmlSyntaxError(`Text ${this.rootSeen ? 'after' : 'before'} the root element`)
      }
    }
    this.tick()
  }

  private readMarkup(s: string, i: number): number {
    if (i + 1 === s.length) return this.keep(s, i)
    const next = s.charCodeAt(i + 1)
    if (next === BANG) {
      if (s.startsWith(COMMENT_OPEN, i)) {
        this.mode = MODE_COMMENT
        return i + COMMENT_OPEN.length
      }
      if (s.startsWith(CDATA_OPEN, i)) {
        if (this.stack.length === 0) throw new XmlSyntaxError('CDATA section outside the root element')
        this.mode = MODE_CDATA
        return i + CDATA_OPEN.length
      }
      const head = s.slice(i, i + CDATA_OPEN.length)
      if (head.length < CDATA_OPEN.length && (COMMENT_OPEN.startsWith(head) || CDATA_OPEN.startsWith(head)))
        return this.keep(s, i)
      throw new XmlSyntaxError('DOCTYPE and other markup declarations are not allowed')
    }
    if (next === QUESTION) {
      this.mode = MODE_PI
      return i + 2
    }
    this.mode = MODE_TAG
    this.tagStart = i
    this.quote = 0
    return i + 1
  }

  /** Scans for the `>` that ends the current tag; parses the tag once it is complete. */
  private readTag(s: string, from: number): number {
    const end = this.scanTag(s, from)
    if (end === -1) {
      // Kept past this write: a piece cut from the end of the input must not keep the rest of it alive.
      this.tagParts.push(this.tagStart === 0 ? s : detach(s.slice(this.tagStart)))
      this.tagStart = 0
      return s.length
    }
    this.mode = MODE_TEXT
    if (this.tagParts.length === 0) {
      this.parseTag(s, this.tagStart, end)
    } else {
      this.tagParts.push(s.slice(0, end + 1))
      const tag = this.tagParts.join('')
      this.tagParts = []
      this.parseTag(tag, 0, tag.length - 1)
    }
    this.tick()
    return end + 1
  }

  /** Returns the offset of the `>` that ends the current tag, or -1 when `s` ends first. */
  private scanTag(s: string, from: number): number {
    let quote = this.quote
    for (let j = from; j < s.length; j++) {
      const c = s.charCodeAt(j)
      if (c === LT) throw new XmlSyntaxError('"<" is not allowed inside a tag or an attribute value')
      if (quote !== 0) {
        if (c === quote) quote = 0
      } else if (c === GT) {
        this.quote = 0
        return j
      } else if (c === QUOT || c === APOS) {
        quote = c
      }
    }
    this.quote = quote
    return -1
  }

  /** Parses the complete tag `t[start..end]`, from its `<` to its `>`. */
  private parseTag(t: string, start: number, end: number): void {
    if (t.charCodeAt(start + 1) === SLASH) this.closeTag(t, start + 2, end)
    else this.openTag(t, start + 1, end)
  }

  private openTag(t: string, from: number, end: number): void {
    const nameEnd = scanName(t, from, end)
    const qname = t.slice(from, nameEnd)
    if (this.stack.length === 0) {
      if (this.rootSeen) throw new XmlSyntaxError(`Element <${clip(qname)}> after the root element`)
      this.rootSeen = true
    }
    if (this.stack.length >= this.maxDepth)
      throw new DocError('LIMIT_EXCEEDED', `XML elements are nested deeper than maxXmlDepth (${this.maxDepth})`, {
        limit: 'maxXmlDepth',
      })

    const attrs: RawAttr[] = []
    let names: Set<string> | undefined
    let selfClosing = false
    let p = nameEnd
    for (;;) {
      const afterPrevious = p
      p = skipSpace(t, p, end)
      if (p === end) break
      if (t.charCodeAt(p) === SLASH) {
        if (p + 1 !== end) throw new XmlSyntaxError(`Malformed empty-element tag <${clip(qname)}>`)
        selfClosing = true
        break
      }
      if (p === afterPrevious) throw new XmlSyntaxError(`Missing whitespace before an attribute in <${clip(qname)}>`)
      const attrNameEnd = scanName(t, p, end)
      const name = t.slice(p, attrNameEnd)
      p = skipSpace(t, attrNameEnd, end)
      if (t.charCodeAt(p) !== EQUALS)
        throw new XmlSyntaxError(`Attribute "${clip(name)}" in <${clip(qname)}> has no value`)
      p = skipSpace(t, p + 1, end)
      const q = t.charCodeAt(p)
      // The tag scan saw this quote open a value, so its partner lies before `end`.
      const close = q === QUOT || q === APOS ? t.indexOf(String.fromCharCode(q), p + 1) : -1
      if (close === -1 || close > end)
        throw new XmlSyntaxError(`Attribute "${clip(name)}" in <${clip(qname)}> has an unquoted value`)
      if (names === undefined && attrs.length >= DUPLICATE_SET_THRESHOLD) names = new Set(attrs.map((a) => a.qname))
      if (names !== undefined ? names.has(name) : attrs.some((a) => a.qname === name))
        throw new XmlSyntaxError(`Duplicate attribute "${clip(name)}" in <${clip(qname)}>`)
      names?.add(name)
      attrs.push({ qname: name, value: attributeValue(t.slice(p + 1, close)) })
      p = close + 1
    }

    this.sink.open(qname, attrs, selfClosing)
    if (selfClosing) this.sink.close(qname)
    // Kept until the element ends, so it must not keep the input it was cut from alive.
    else this.stack.push(detach(qname))
  }

  private closeTag(t: string, from: number, end: number): void {
    const nameEnd = scanName(t, from, end)
    const qname = t.slice(from, nameEnd)
    if (skipSpace(t, nameEnd, end) !== end) throw new XmlSyntaxError(`Malformed end tag </${clip(qname)}>`)
    const open = this.stack.pop()
    if (open === undefined) throw new XmlSyntaxError(`End tag </${clip(qname)}> has no start tag`)
    if (open !== qname) throw new XmlSyntaxError(`End tag </${clip(qname)}> does not match <${clip(open)}>`)
    this.sink.close(qname)
  }

  /** Expands the reference that starts at `i` (its `&`). */
  private readReference(s: string, i: number): number {
    if (this.stack.length === 0) throw new XmlSyntaxError('Reference outside the root element')
    const semicolon = findSemicolon(s, i)
    if (semicolon === -1) {
      if (s.length - i < MAX_REFERENCE_LENGTH) return this.keep(s, i)
      throw malformedReference(s, i)
    }
    const text = decodeReference(s.slice(i + 1, semicolon))
    if (text !== '') this.sink.text(text)
    this.tick()
    return semicolon + 1
  }

  /** Skips the rest of a comment or processing instruction, up to and including `terminator`. */
  private skipPast(s: string, i: number, terminator: string): number {
    const at = s.indexOf(terminator, i)
    if (at === -1) return this.keep(s, s.length - partialTerminator(s, i, terminator))
    this.mode = MODE_TEXT
    this.tick()
    return at + terminator.length
  }

  /** Passes CDATA text on up to `]]>`, keeping back what the next write may complete (`]`, `]]`, a surrogate). */
  private readCdata(s: string, i: number): number {
    const at = s.indexOf(CDATA_CLOSE, i)
    if (at !== -1) {
      this.mode = MODE_TEXT
      if (at > i) this.emit(s.slice(i, at))
      this.tick()
      return at + CDATA_CLOSE.length
    }
    let end = s.length - partialTerminator(s, i, CDATA_CLOSE)
    if (end === s.length && isHighSurrogate(s.charCodeAt(end - 1))) end--
    if (end > i) this.emit(s.slice(i, end))
    return this.keep(s, end)
  }

  private emit(raw: string): void {
    const text = raw.replace(INVALID_CHARS, replaceInvalid)
    if (text !== '') this.sink.text(text)
  }

  /** Keeps `s` from `i` for the next write; returns `s.length`, where the current write stops. */
  private keep(s: string, i: number): number {
    this.carry = s.slice(i)
    return s.length
  }

  private tick(): void {
    if (++this.tokens === PROGRESS_INTERVAL) {
      this.tokens = 0
      this.onProgress?.()
    }
  }
}

/** Expands the references in an attribute value and normalizes its literal whitespace (XML 1.0 §3.3.3). */
function attributeValue(raw: string): string {
  let amp = raw.indexOf('&')
  if (amp === -1) return raw.replace(ATTRIBUTE_CHARS, replaceAttributeChar)
  let out = ''
  let from = 0
  while (amp !== -1) {
    out += raw.slice(from, amp).replace(ATTRIBUTE_CHARS, replaceAttributeChar)
    const semicolon = findSemicolon(raw, amp)
    if (semicolon === -1) throw malformedReference(raw, amp)
    // A character reference adds its character as is: `&#10;` stays a line feed.
    out += decodeReference(raw.slice(amp + 1, semicolon))
    from = semicolon + 1
    amp = raw.indexOf('&', from)
  }
  return out + raw.slice(from).replace(ATTRIBUTE_CHARS, replaceAttributeChar)
}

/** The text of the reference `&name;`: '' for NUL, U+FFFD for a character XML 1.0 forbids. */
function decodeReference(name: string): string {
  if (name.charCodeAt(0) === HASH) {
    const hex = name.charCodeAt(1) === LOWER_X
    const digits = name.slice(hex ? 2 : 1)
    if (!(hex ? HEX_DIGITS : DECIMAL_DIGITS).test(digits))
      throw new XmlSyntaxError(`Malformed character reference "&${clip(name)};"`)
    const code = Number.parseInt(digits, hex ? 16 : 10)
    if (code > MAX_CODE_POINT) throw new XmlSyntaxError(`Character reference "&${name};" is beyond U+10FFFF`)
    if (code === 0) return ''
    return isXmlChar(code) ? String.fromCodePoint(code) : REPLACEMENT_CHARACTER
  }
  switch (name) {
    case 'amp':
      return '&'
    case 'lt':
      return '<'
    case 'gt':
      return '>'
    case 'quot':
      return '"'
    case 'apos':
      return "'"
  }
  throw new XmlSyntaxError(`Unknown entity "&${clip(name)};"`)
}

/** The offset of the `;` that ends the reference starting at `amp`, or -1 when it is not within reach. */
function findSemicolon(s: string, amp: number): number {
  const limit = Math.min(s.length, amp + MAX_REFERENCE_LENGTH)
  for (let j = amp + 1; j < limit; j++) if (s.charCodeAt(j) === SEMICOLON) return j
  return -1
}

function malformedReference(s: string, amp: number): XmlSyntaxError {
  return new XmlSyntaxError(`Malformed reference "${clip(s.slice(amp, amp + MAX_REFERENCE_LENGTH))}"`)
}

/** Returns the end of the XML name that starts at `from`; throws when there is no valid name there. */
function scanName(t: string, from: number, end: number): number {
  let p = from
  let ascii = true
  for (; p < end; p++) {
    const c = t.charCodeAt(p)
    if (c >= 0x80) ascii = false
    else if (((ASCII_NAME[c] ?? 0) & NAME_CHAR) === 0) break
  }
  if (p === from) throw new XmlSyntaxError('Expected a name')
  const valid = ascii ? ((ASCII_NAME[t.charCodeAt(from)] ?? 0) & NAME_START) !== 0 : NAME.test(t.slice(from, p))
  if (!valid) throw new XmlSyntaxError(`Invalid name "${clip(t.slice(from, p))}"`)
  return p
}

function skipSpace(t: string, p: number, end: number): number {
  while (p < end && isSpace(t.charCodeAt(p))) p++
  return p
}

/** The length of the longest end of `s` (from `from`) that may be the start of `terminator`. */
function partialTerminator(s: string, from: number, terminator: string): number {
  for (let k = Math.min(terminator.length - 1, s.length - from); k > 0; k--)
    if (s.endsWith(terminator.slice(0, k))) return k
  return 0
}

function indexOrLength(s: string, search: string, from: number): number {
  const at = s.indexOf(search, from)
  return at === -1 ? s.length : at
}

function isSpace(c: number): boolean {
  return c === SPACE || c === LF || c === TAB || c === CR
}

function isHighSurrogate(c: number): boolean {
  return c >= 0xd800 && c <= 0xdbff
}

/** XML 1.0 §2.2 Char, for a code point at most U+10FFFF. */
function isXmlChar(c: number): boolean {
  return (
    (c >= SPACE && c <= 0xd7ff) || c === TAB || c === LF || c === CR || (c >= 0xe000 && c <= 0xfffd) || c >= 0x10000
  )
}

function replaceInvalid(c: string): string {
  return c === '\0' ? '' : REPLACEMENT_CHARACTER
}

function replaceAttributeChar(c: string): string {
  if (c === '\t' || c === '\n' || c === '\r') return ' '
  return replaceInvalid(c)
}

/** `s`, shortened for quoting in an error message. */
export function clip(s: string): string {
  return s.length > MAX_QUOTED ? `${s.slice(0, MAX_QUOTED)}…` : s
}

function asciiNameTable(): Uint8Array {
  const table = new Uint8Array(0x80)
  const mark = (first: string, last: string, kind: number) => {
    for (let c = first.charCodeAt(0); c <= last.charCodeAt(0); c++) table[c] = kind
  }
  mark('A', 'Z', NAME_START | NAME_CHAR)
  mark('a', 'z', NAME_START | NAME_CHAR)
  mark('_', '_', NAME_START | NAME_CHAR)
  mark(':', ':', NAME_START | NAME_CHAR)
  mark('0', '9', NAME_CHAR)
  mark('-', '.', NAME_CHAR)
  return table
}
