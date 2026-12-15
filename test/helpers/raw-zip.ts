import { deflateSync } from 'fflate'

/** One entry of a hand-built archive. Every header field can be set, so tests can build malformed archives. */
export interface RawEntry {
  name: string
  /** Uncompressed content. */
  data: Uint8Array
  /** Compression method written to both headers; default 0 (stored). With 8 the data is deflated, else written as is. */
  method?: number
  /** Appended to the (deflated or stored) data, inside the compressed size: bytes after the end of a deflate stream. */
  trailingCompressed?: Uint8Array
  /**
   * Written as the compressed data, as is, instead of `data` (which then only sets the CRC-32 and the default
   * declared size).
   */
  rawCompressed?: Uint8Array
  /** General purpose bit flags written to both headers; default 0. */
  flags?: number
  /** Name written to the local header instead of `name`. */
  localName?: string
  /** Method written to the local header instead of `method`. */
  localMethod?: number
  /** Extra field of the local header only. */
  localExtra?: Uint8Array
  /** Uncompressed size written to both headers instead of `data.length`. */
  declaredSize?: number
  /** Local header offset written to the central directory instead of the real one. */
  cdOffset?: number
  /** CRC-32 written to both headers instead of that of `data`. */
  crc?: number
  /**
   * Writes the sizes (and, in the central directory, the local header offset) as 0xFFFFFFFF and the real values in
   * a ZIP64 extended information extra field (0x0001).
   */
  zip64Extra?: boolean
}

export interface RawZipOptions {
  /** Bytes written before the archive; the offsets in the archive count them. */
  prefix?: Uint8Array
  /** Bytes written after the end of central directory record. */
  suffix?: Uint8Array
  /**
   * Writes a ZIP64 end of central directory record and locator. The classic record then holds 0xFFFF / 0xFFFFFFFF in
   * its entry counts, central directory size and offset; its disk numbers stay 0.
   */
  zip64?: boolean
  /** Length of the archive comment, which is written as zero bytes; default 0. */
  commentLength?: number
  /** A stored local entry missing from the central directory, written after the first entry. */
  hiddenLocal?: { name: string; data: Uint8Array }
  /** Overrides the offset of the ZIP64 end of central directory record that the ZIP64 locator points to. */
  zip64EocdOffset?: number
}

const U16_MAX = 0xffff
const U32_MAX = 0xffffffff
const DOS_TIME = 0
const DOS_DATE = (20 << 9) | (1 << 5) | 1 // 2000-01-01

/** Builds a ZIP archive field by field. Unlike the zip() helper it writes sizes and CRC-32 in the local headers. */
export function rawZip(entries: RawEntry[], opts: RawZipOptions = {}): Uint8Array {
  const out = new ByteWriter()
  if (opts.prefix) out.bytes(opts.prefix)
  const central = new ByteWriter()
  entries.forEach((e, i) => {
    const offset = out.length
    const cdOffset = e.cdOffset ?? offset
    const method = e.method ?? 0
    const localMethod = e.localMethod ?? method
    const flags = e.flags ?? 0
    const data =
      e.rawCompressed ??
      concat([method === 8 ? deflateSync(e.data) : e.data, e.trailingCompressed ?? new Uint8Array(0)])
    const size = e.declaredSize ?? e.data.length
    const crc = e.crc ?? crc32(e.data)
    const zip64 = e.zip64Extra === true
    const version = zip64 ? 45 : 20
    const sizeField = zip64 ? U32_MAX : size
    const compressedField = zip64 ? U32_MAX : data.length
    const offsetField = zip64 ? U32_MAX : cdOffset
    const localName = utf8(e.localName ?? e.name)
    const localExtra = concat([
      zip64 ? zip64ExtraField([size, data.length]) : new Uint8Array(0),
      e.localExtra ?? new Uint8Array(0),
    ])
    const name = utf8(e.name)
    const extra = zip64 ? zip64ExtraField([size, data.length, cdOffset]) : new Uint8Array(0)

    out.u32(0x04034b50).u16(version).u16(flags).u16(localMethod).u16(DOS_TIME).u16(DOS_DATE)
    out.u32(crc).u32(compressedField).u32(sizeField).u16(localName.length).u16(localExtra.length)
    out.bytes(localName).bytes(localExtra).bytes(data)

    central.u32(0x02014b50).u16(version).u16(version).u16(flags).u16(method).u16(DOS_TIME).u16(DOS_DATE)
    central.u32(crc).u32(compressedField).u32(sizeField).u16(name.length).u16(extra.length)
    // Comment length, disk number, internal and external attributes.
    central.u16(0).u16(0).u16(0).u32(0).u32(offsetField).bytes(name).bytes(extra)

    if (i === 0 && opts.hiddenLocal) writeHiddenLocal(out, opts.hiddenLocal)
  })
  if (entries.length === 0 && opts.hiddenLocal) writeHiddenLocal(out, opts.hiddenLocal)

  const cdOffset = out.length
  const cd = central.finish()
  out.bytes(cd)
  const count = entries.length
  if (opts.zip64) {
    const recordOffset = out.length
    const locatedOffset = opts.zip64EocdOffset ?? recordOffset
    out.u32(0x06064b50).u64(44).u16(45).u16(45).u32(0).u32(0).u64(count).u64(count).u64(cd.length).u64(cdOffset)
    out.u32(0x07064b50).u32(0).u64(locatedOffset).u32(1)
  }
  const countField = opts.zip64 ? U16_MAX : count
  const cdSizeField = opts.zip64 ? U32_MAX : cd.length
  const cdOffsetField = opts.zip64 ? U32_MAX : cdOffset
  const commentLength = opts.commentLength ?? 0
  out.u32(0x06054b50).u16(0).u16(0).u16(countField).u16(countField).u32(cdSizeField).u32(cdOffsetField)
  out.u16(commentLength).bytes(new Uint8Array(commentLength))
  if (opts.suffix) out.bytes(opts.suffix)
  return out.finish()
}

function writeHiddenLocal(out: ByteWriter, entry: { name: string; data: Uint8Array }): void {
  const name = utf8(entry.name)
  out.u32(0x04034b50).u16(20).u16(0).u16(0).u16(DOS_TIME).u16(DOS_DATE)
  out.u32(crc32(entry.data)).u32(entry.data.length).u32(entry.data.length)
  out.u16(name.length).u16(0).bytes(name).bytes(entry.data)
}

/** A ZIP64 extended information extra field holding the given 8-byte values. */
function zip64ExtraField(values: number[]): Uint8Array {
  const w = new ByteWriter().u16(0x0001).u16(values.length * 8)
  for (const v of values) w.u64(v)
  return w.finish()
}

class ByteWriter {
  readonly #parts: Uint8Array[] = []
  length = 0

  u16(value: number): this {
    return this.#int(2, (v) => v.setUint16(0, value, true))
  }

  u32(value: number): this {
    return this.#int(4, (v) => v.setUint32(0, value, true))
  }

  u64(value: number): this {
    return this.#int(8, (v) => {
      v.setUint32(0, value % 2 ** 32, true)
      v.setUint32(4, Math.floor(value / 2 ** 32), true)
    })
  }

  bytes(bytes: Uint8Array): this {
    this.#parts.push(bytes)
    this.length += bytes.length
    return this
  }

  finish(): Uint8Array {
    return concat(this.#parts)
  }

  #int(size: number, write: (view: DataView) => void): this {
    const bytes = new Uint8Array(size)
    write(new DataView(bytes.buffer))
    return this.bytes(bytes)
  }
}

function concat(parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const p of parts) {
    out.set(p, at)
    at += p.length
  }
  return out
}

function utf8(text: string): Uint8Array {
  return new TextEncoder().encode(text)
}

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
  return c >>> 0
})

/** The CRC-32 of `data`, as ZIP headers hold it (for RawEntry.crc). */
export function crc32(data: Uint8Array): number {
  let c = U32_MAX
  for (const byte of data) c = (CRC_TABLE[(c ^ byte) & 0xff] as number) ^ (c >>> 8)
  return (c ^ U32_MAX) >>> 0
}
