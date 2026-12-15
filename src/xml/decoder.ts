import { DocError } from '../api/errors'

/** What a decoder could not do for its part: undefined while it has decoded cleanly. */
export interface DecodeProblem {
  /** The encoding the part declares, as written, when the runtime has no decoder for it (the part is read as UTF-8). */
  readonly encoding: string | undefined
  /** How many U+FFFD the decoder wrote for bytes that are not valid in the part's encoding. */
  readonly replaced: number
}

/** Streaming bytes-to-text decoder for an XML part. */
export interface XmlDecoder {
  /**
   * Decodes the next chunk of the part. A character split between chunks is completed by a later call; pass
   * `last: true` with the final chunk (which may be empty) to flush it. Invalid bytes become U+FFFD.
   */
  decode(chunk: Uint8Array, last: boolean): string
  /** What the decoder could not do so far; undefined while it has decoded cleanly. */
  readonly problem: DecodeProblem | undefined
}

/** Bytes needed to tell UTF-8 from UTF-16 when there is no byte order mark (`<?` in UTF-16). */
const SNIFF_BYTES = 4
/** The end of an XML declaration (`?>`) is looked for in this many bytes; fewer are held back meanwhile. */
const DECLARATION_BYTES = 256
/** `<?xml` */
const XML_DECL = [0x3c, 0x3f, 0x78, 0x6d, 0x6c]
/** The encoding of an XML declaration (XML 1.0 §4.3.3: EncName), read from the bytes before its `?>`. */
const ENCODING_DECL = /^<\?xml[ \t\r\n][^?]*?\bencoding[ \t\r\n]*=[ \t\r\n]*(["'])([A-Za-z][A-Za-z0-9._-]*)\1/
/** windows-1252 bytes 0x80–0x9F as Unicode (WHATWG index-windows-1252.txt). */
const CP1252_C1 = '€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008DŽ\u008F' + '\u0090‘’“”•–—˜™š›œ\u009DžŸ'
const C1 = /[\u0080-\u009f]/g
const EMPTY = new Uint8Array(0)

/** How the U+FFFD a decoder writes are counted: not at all (UTF-16), every one, or those the part does not hold (UTF-8). */
type Count = 'none' | 'all' | 'utf-8'

/**
 * Creates a decoder that detects the encoding of an XML part (spec §5.2, CEK-8). A byte order mark (UTF-8, UTF-16LE,
 * UTF-16BE) wins; without one, a part starting with `<?` in UTF-16 (`3C 00 3F 00` or `00 3C 00 3F`) is UTF-16. A part
 * starting with an XML declaration is read in the encoding the declaration names when the runtime has a decoder for
 * it; a declared UTF-16 is read as UTF-8 (the declaration could be read byte by byte), and a label the runtime does
 * not know is read as UTF-8 and reported (`problem.encoding`). Anything else is UTF-8. windows-1252 bytes 0x80–0x9F
 * get their WHATWG characters whatever the runtime decoder does with them. Until the encoding is known, fewer than
 * 256 bytes are held back: the end of the declaration is looked for in the first 256. The byte order mark is not part
 * of the output. The caller's chunks are never modified.
 *
 * `problem.replaced` counts the U+FFFD written for bytes that are not valid in the part's encoding. In UTF-8 a U+FFFD
 * the part holds itself (`EF BF BD`) is text and is not counted; in UTF-16 nothing is counted.
 */
export function createXmlDecoder(): XmlDecoder {
  // Not `TextDecoder`: @types/node (tests, CLI) declares only the value, not a global interface.
  let decoder: InstanceType<typeof TextDecoder> | undefined
  let head: Uint8Array = EMPTY
  let count: Count = 'none'
  let cp1252 = false
  let declared: string | undefined
  let replaced = 0
  // The last two bytes given to a UTF-8 decoder: a U+FFFD the part holds may be split between calls.
  let b0 = -1
  let b1 = -1

  /** The decoder for a part that starts with `bytes`; undefined while more bytes are needed to choose it. */
  const open = (bytes: Uint8Array, last: boolean): InstanceType<typeof TextDecoder> | undefined => {
    if (bytes.length < SNIFF_BYTES && !last) return undefined
    const sniffed = sniffEncoding(bytes)
    if (sniffed !== undefined) {
      count = sniffed === 'utf-8' ? 'utf-8' : 'none'
      return platformDecoder(sniffed)
    }
    const label = declaredEncoding(bytes, last)
    if (label === undefined) return undefined
    let named: InstanceType<typeof TextDecoder> | undefined
    if (label !== null) {
      try {
        named = new TextDecoder(label.toLowerCase(), { fatal: false })
      } catch {
        declared = label
      }
    }
    if (named === undefined || named.encoding === 'utf-8' || named.encoding.startsWith('utf-16')) {
      count = 'utf-8'
      return platformDecoder('utf-8')
    }
    count = 'all'
    cp1252 = named.encoding === 'windows-1252'
    return named
  }

  return {
    decode(chunk: Uint8Array, last: boolean): string {
      let bytes = chunk
      if (decoder === undefined) {
        bytes = head.length === 0 ? chunk : concat(head, chunk)
        const opened = open(bytes, last)
        if (opened === undefined) {
          // Copied: the caller may reuse the chunk's buffer once this call returns.
          head = bytes === chunk ? chunk.slice() : bytes
          return ''
        }
        head = EMPTY
        decoder = opened
      }
      let text = decoder.decode(bytes, { stream: !last })
      if (count !== 'none') {
        let n = replacements(text)
        // A code point is written in the call that gives its last byte, so the difference is exact for this call.
        if (n > 0 && count === 'utf-8') n -= literalReplacements(b0, b1, bytes)
        replaced += n
        if (bytes.length >= 2) {
          b0 = bytes[bytes.length - 2] ?? -1
          b1 = bytes[bytes.length - 1] ?? -1
        } else if (bytes.length === 1) {
          b0 = b1
          b1 = bytes[0] ?? -1
        }
      }
      if (cp1252) text = text.replace(C1, (c) => CP1252_C1.charAt(c.charCodeAt(0) - 0x80))
      return text
    },
    get problem(): DecodeProblem | undefined {
      return declared !== undefined || replaced > 0 ? { encoding: declared, replaced } : undefined
    },
  }
}

/**
 * The runtime's decoder for `label`, an encoding chosen by a byte order mark or a pattern, or the UTF-8 the rest is
 * read as. A runtime without it (a TextDecoder that knows no UTF-16, as some polyfills) throws DocError
 * UNSUPPORTED_RUNTIME without a part; parseXml names the part.
 */
function platformDecoder(label: 'utf-8' | 'utf-16le' | 'utf-16be'): InstanceType<typeof TextDecoder> {
  try {
    return new TextDecoder(label, { fatal: false })
  } catch (err) {
    throw new DocError(
      'UNSUPPORTED_RUNTIME',
      `This runtime's TextDecoder has no ${label} decoder, which the part needs`,
      {
        cause: err,
      },
    )
  }
}

/** The encoding a byte order mark or `<?` in UTF-16 gives; undefined when there is neither. */
function sniffEncoding(b: Uint8Array): 'utf-8' | 'utf-16le' | 'utf-16be' | undefined {
  if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return 'utf-8'
  if (b[0] === 0xff && b[1] === 0xfe) return 'utf-16le'
  if (b[0] === 0xfe && b[1] === 0xff) return 'utf-16be'
  if (b[0] === 0x3c && b[1] === 0x00 && b[2] === 0x3f && b[3] === 0x00) return 'utf-16le'
  if (b[0] === 0x00 && b[1] === 0x3c && b[2] === 0x00 && b[3] === 0x3f) return 'utf-16be'
  return undefined
}

/**
 * The encoding label of the XML declaration `b` starts with, as written: null when there is none (UTF-8), undefined
 * while more bytes are needed to tell.
 */
function declaredEncoding(b: Uint8Array, last: boolean): string | null | undefined {
  const n = Math.min(b.length, XML_DECL.length)
  for (let i = 0; i < n; i++) if (b[i] !== XML_DECL[i]) return null
  if (b.length < XML_DECL.length) return last ? null : undefined
  const end = Math.min(b.length, DECLARATION_BYTES)
  for (let i = XML_DECL.length; i + 1 < end; i++)
    if (b[i] === 0x3f && b[i + 1] === 0x3e)
      return ENCODING_DECL.exec(String.fromCharCode(...b.subarray(0, i)))?.[2] ?? null
  return !last && b.length < DECLARATION_BYTES ? undefined : null
}

/** How many U+FFFD `text` holds. */
function replacements(text: string): number {
  let n = 0
  for (let i = text.indexOf('�'); i !== -1; i = text.indexOf('�', i + 1)) n++
  return n
}

/** How many `EF BF BD` (a U+FFFD the part itself holds) end in `chunk`, whose two bytes before it are `b0` and `b1`. */
function literalReplacements(b0: number, b1: number, chunk: Uint8Array): number {
  let n = 0
  if (chunk.length >= 1 && b0 === 0xef && b1 === 0xbf && chunk[0] === 0xbd) n++
  if (chunk.length >= 2 && b1 === 0xef && chunk[0] === 0xbf && chunk[1] === 0xbd) n++
  for (let i = chunk.indexOf(0xef); i !== -1 && i + 2 < chunk.length; i = chunk.indexOf(0xef, i + 1))
    if (chunk[i + 1] === 0xbf && chunk[i + 2] === 0xbd) n++
  return n
}

function concat(a: Uint8Array, b: Uint8Array): Uint8Array {
  const out = new Uint8Array(a.length + b.length)
  out.set(a)
  out.set(b, a.length)
  return out
}
