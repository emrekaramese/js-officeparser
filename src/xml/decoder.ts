/** Streaming bytes-to-text decoder for an XML part. */
export interface XmlDecoder {
  /**
   * Decodes the next chunk of the part. A character split between chunks is completed by a later call; pass
   * `last: true` with the final chunk (which may be empty) to flush it. Invalid bytes become U+FFFD.
   */
  decode(chunk: Uint8Array, last: boolean): string
}

/** Bytes needed to tell UTF-8 from UTF-16 when there is no byte order mark (`<?` in UTF-16). */
const SNIFF_BYTES = 4

/**
 * Creates a decoder that detects the encoding of an XML part (spec §5.2): a byte order mark (UTF-8, UTF-16LE,
 * UTF-16BE) wins; without one, a part starting with `<?` in UTF-16 (`3C 00 3F 00` or `00 3C 00 3F`) is UTF-16 and
 * anything else is UTF-8. Up to four bytes are held back until the encoding is known. The byte order mark is not part
 * of the output. The caller's chunks are never modified.
 */
export function createXmlDecoder(): XmlDecoder {
  // Not `TextDecoder`: @types/node (tests, CLI) declares only the value, not a global interface.
  let decoder: InstanceType<typeof TextDecoder> | undefined
  let head: Uint8Array = new Uint8Array(0)
  return {
    decode(chunk: Uint8Array, last: boolean): string {
      if (decoder !== undefined) return decoder.decode(chunk, { stream: !last })
      const bytes = head.length === 0 ? chunk : concat(head, chunk)
      if (bytes.length < SNIFF_BYTES && !last) {
        // Copied: the caller may reuse the chunk's buffer once this call returns.
        head = bytes === chunk ? chunk.slice() : bytes
        return ''
      }
      head = new Uint8Array(0)
      decoder = new TextDecoder(sniffEncoding(bytes), { fatal: false })
      return decoder.decode(bytes, { stream: !last })
    },
  }
}

function sniffEncoding(b: Uint8Array): 'utf-8' | 'utf-16le' | 'utf-16be' {
  if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return 'utf-8'
  if (b[0] === 0xff && b[1] === 0xfe) return 'utf-16le'
  if (b[0] === 0xfe && b[1] === 0xff) return 'utf-16be'
  if (b[0] === 0x3c && b[1] === 0x00 && b[2] === 0x3f && b[3] === 0x00) return 'utf-16le'
  if (b[0] === 0x00 && b[1] === 0x3c && b[2] === 0x00 && b[3] === 0x3f) return 'utf-16be'
  return 'utf-8'
}

function concat(a: Uint8Array, b: Uint8Array): Uint8Array {
  const out = new Uint8Array(a.length + b.length)
  out.set(a)
  out.set(b, a.length)
  return out
}
