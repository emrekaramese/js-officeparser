import { DocError } from '../../api/errors'
import type { Ctx } from '../../core/context'
import type { OpcPackage } from '../../opc/package'
import { inflateEntry } from '../../zip/inflate'

/**
 * The largest record payload that is read, in bytes. A larger record reaches `onRecord` without its payload and its
 * bytes are skipped; every accessor of its RecordData throws (see readRecords).
 */
export const MAX_RECORD_BYTES: number = 1 << 20

/**
 * The BIFF12 record types the XLSB reader uses, from [MS-XLSB] 2.3.2. The short cell records (SHORT_*, 12–18) are not
 * in it: they are undocumented, written by other tools, and read here as cells in the column after the cell record
 * before them.
 */
export const BRT = {
  ROW_HDR: 0,
  CELL_BLANK: 1,
  CELL_RK: 2,
  CELL_ERROR: 3,
  CELL_BOOL: 4,
  CELL_REAL: 5,
  CELL_ST: 6,
  CELL_ISST: 7,
  FMLA_STRING: 8,
  FMLA_NUM: 9,
  FMLA_BOOL: 10,
  FMLA_ERROR: 11,
  SHORT_BLANK: 12,
  SHORT_RK: 13,
  SHORT_ERROR: 14,
  SHORT_BOOL: 15,
  SHORT_REAL: 16,
  SHORT_ST: 17,
  SHORT_ISST: 18,
  SST_ITEM: 19,
  FRT_BEGIN: 35,
  FRT_END: 36,
  AC_BEGIN: 37,
  AC_END: 38,
  FMT: 44,
  XF: 47,
  VALUE_META: 50,
  COL_INFO: 60,
  CELL_RSTRING: 62,
  BEGIN_BUNDLE_SHS: 143,
  END_BUNDLE_SHS: 144,
  BEGIN_SHEET_DATA: 145,
  END_SHEET_DATA: 146,
  WB_PROP: 153,
  BUNDLE_SH: 156,
  BEGIN_SST: 159,
  END_SST: 160,
  MERGE_CELL: 176,
  DRAWING: 550,
  BEGIN_FMTS: 615,
  END_FMTS: 616,
  BEGIN_CELL_XFS: 617,
  END_CELL_XFS: 618,
} as const

/** A string read from a record, and the offset right after it. */
export interface WideString {
  readonly text: string
  readonly end: number
}

/** A string that may be absent (`cch` 0xFFFFFFFF), and the offset right after it. */
export interface NullableWideString {
  readonly text: string | undefined
  readonly end: number
}

/** Returns false to stop the walk. */
export type OnRecord = (type: number, data: RecordData) => boolean

/** A record header is at most 2 type bytes and 4 size bytes. */
const MAX_HEADER_BYTES = 6
/**
 * Records between two scheduler ticks, records inside AC blocks included: about the work of a slice of parsed XML
 * (PARSE_SLICE). Where performance.now() stands still during CPU work, as in Cloudflare Workers, the scheduler yields
 * only every FROZEN_CLOCK_TICKS ticks; at this count an XLSB file then yields about as often as a DOCX, XLSX or PPTX
 * file (Plan 16 decision 21).
 */
export const RECORDS_PER_TICK = 512
/** The smallest capacity of the buffer that collects a record split across chunks (see readRecords). */
const MIN_COLLECT_BYTES = 65536
const NULL_CCH = 0xffffffff
/** Returned by the record step when onRecord stopped the walk. */
const STOP = -1

/** For f64: the eight bytes are copied here and read in one call, without a DataView per record. */
const f64Bytes = new Uint8Array(8)
const f64View = new DataView(f64Bytes.buffer)
/**
 * Created on the first string read, never when the module loads, so importing the package cannot throw on a runtime
 * without the UTF-16 decoder; such a runtime gets DocError UNSUPPORTED_RUNTIME there. `ignoreBOM` keeps a leading
 * U+FEFF as text.
 */
let utf16: InstanceType<typeof TextDecoder> | undefined

/**
 * The payload of one record, read with bounds-checked accessors. Every DocError names the part. Offsets are relative
 * to the start of the payload. A RecordData may view a decompressed chunk: keep the values read from it, not the
 * object, past the onRecord call.
 */
export class RecordData {
  /** The payload size the header declares. */
  readonly size: number
  /** Undefined for a record larger than MAX_RECORD_BYTES, whose payload is not read. */
  readonly #bytes: Uint8Array | undefined
  readonly #part: string

  /** `bytes` holds exactly `size` bytes; undefined for a record too large to read. */
  constructor(bytes: Uint8Array | undefined, size: number, part: string) {
    this.#bytes = bytes
    this.size = size
    this.#part = part
  }

  u8(at: number): number {
    const b = this.#field(at, 1)
    return b[at] as number
  }

  u16(at: number): number {
    const b = this.#field(at, 2)
    return (b[at] as number) | ((b[at + 1] as number) << 8)
  }

  u32(at: number): number {
    const b = this.#field(at, 4)
    const low = (b[at] as number) | ((b[at + 1] as number) << 8) | ((b[at + 2] as number) << 16)
    // Multiplied, not shifted, so the result stays unsigned.
    return low + (b[at + 3] as number) * 0x1000000
  }

  f64(at: number): number {
    const b = this.#field(at, 8)
    for (let i = 0; i < 8; i++) f64Bytes[i] = b[at + i] as number
    return f64View.getFloat64(0, true)
  }

  /** An XLWideString at `at`: u32 `cch`, then `cch` UTF-16LE code units. `_xHHHH_` escapes are kept as written. */
  wideString(at: number): WideString {
    const cch = this.u32(at)
    return { text: this.#chars(at + 4, cch), end: at + 4 + 2 * cch }
  }

  /** As wideString, but `cch` 0xFFFFFFFF stands for no string. */
  nullableWideString(at: number): NullableWideString {
    const cch = this.u32(at)
    if (cch === NULL_CCH) return { text: undefined, end: at + 4 }
    return { text: this.#chars(at + 4, cch), end: at + 4 + 2 * cch }
  }

  /** The payload, once `n` bytes at `at` are known to lie inside it. */
  #field(at: number, n: number): Uint8Array {
    const bytes = this.#bytes
    if (bytes === undefined) throw corrupt('A BIFF12 record is too large to read', this.#part)
    // Written so that a NaN offset fails too.
    if (!(at >= 0 && at + n <= this.size))
      throw corrupt('A BIFF12 record field runs past the end of its record', this.#part)
    return bytes
  }

  /** `cch` code units at `at`; the caller has read the u32 right before `at`, so `at` lies inside the payload. */
  #chars(at: number, cch: number): string {
    // Compared with a division, so `cch` never overflows and never becomes an allocation size before it is checked.
    if (cch > (this.size - at) / 2) throw corrupt('A BIFF12 string runs past the end of its record', this.#part)
    if (utf16 === undefined) {
      try {
        utf16 = new TextDecoder('utf-16le', { ignoreBOM: true })
      } catch (err) {
        throw new DocError(
          'UNSUPPORTED_RUNTIME',
          "This runtime's TextDecoder has no utf-16le decoder, which XLSB files need",
          { part: this.#part, cause: err },
        )
      }
    }
    // A decoded string is new and owns its memory (at most half a record), so it is not detached.
    return utf16.decode((this.#bytes as Uint8Array).subarray(at, at + 2 * cch))
  }
}

/**
 * Walks the BIFF12 records of `part`, streamed in `chunks` ([MS-XLSB] 2.1.4), and gives each one to `onRecord` with
 * its type and payload. The part is never held whole: a record that lies within one chunk is a view of it (no copy);
 * a record split across chunks is collected in one buffer that grows with the bytes that arrive (never past the
 * record's size); only the bytes of a header cut by a chunk boundary (at most 6) are copied forward. The chunks are
 * never written to.
 *
 * A record larger than MAX_RECORD_BYTES is not collected: it reaches `onRecord` with its declared size and no payload
 * (every accessor throws CORRUPT 'A BIFF12 record is too large to read'), then its bytes are skipped. AC blocks
 * (BrtACBegin … BrtACEnd) never reach onRecord: what they hold goes to inAc when it is given (as onRecord gets a
 * record), and is skipped without being collected otherwise; nesting them deeper than `maxXmlDepth` throws DocError
 * LIMIT_EXCEEDED with `part`. The records between BrtFRTBegin and BrtFRTEnd (future records, [MS-XLSB] 2.1.6) reach
 * neither handler; nesting them deeper than maxXmlDepth throws LIMIT_EXCEEDED. The walk stops as soon as `onRecord` or
 * `inAc` returns false, without the end-of-part checks. `ctx.scheduler.tick()` runs once every RECORDS_PER_TICK records
 * (AC and FRT records included), so an abort stops a long walk.
 *
 * Throws DocError CORRUPT with part for a record, an AC block or an FRT block that the part ends inside, or an AC block
 * end without a begin. Errors from `chunks`, `onRecord`, `inAc` and the scheduler pass through.
 */
export async function readRecords(
  chunks: AsyncIterable<Uint8Array>,
  part: string,
  ctx: Ctx,
  onRecord: OnRecord,
  inAc?: OnRecord,
): Promise<void> {
  const maxDepth = ctx.limits.maxXmlDepth
  // The bytes of a header that the last chunk cut; headLength 0 when there is none.
  const head = new Uint8Array(MAX_HEADER_BYTES)
  let headLength = 0
  // The record being collected across chunks: `collecting` from its header until its last byte arrives. The buffer
  // is only allocated once bytes arrive.
  let collecting = false
  let body: Uint8Array | undefined
  let filled = 0
  let bodyType = 0
  let bodySize = 0
  let bodyHandler: OnRecord = onRecord // the handler of the record being collected
  // Bytes of a large or AC record still to skip.
  let skip = 0
  let depth = 0
  // How deep the FRT blocks around the next record are.
  let frt = 0
  let count = 0

  // Adds the bytes of the record being collected from `chunk` at `at`; returns the offset after them, or STOP.
  const collect = (chunk: Uint8Array, at: number): number => {
    const n = Math.min(bodySize - filled, chunk.length - at)
    const needed = filled + n
    if (needed > (body?.length ?? 0)) {
      // Doubling keeps the copying linear; the capacity is bounded by the bytes that arrived and by the size.
      const grown = new Uint8Array(Math.min(bodySize, Math.max(MIN_COLLECT_BYTES, 2 * needed)))
      if (body !== undefined) grown.set(body.subarray(0, filled))
      body = grown
    }
    if (body !== undefined) body.set(chunk.subarray(at, at + n), filled)
    filled = needed
    if (filled < bodySize) return at + n
    const data = (body as Uint8Array).subarray(0, bodySize)
    collecting = false
    body = undefined
    return bodyHandler(bodyType, new RecordData(data, bodySize, part)) ? at + n : STOP
  }

  // Handles the record whose payload starts at `start` in `chunk`; returns where the next record starts, or STOP.
  const take = (type: number, size: number, chunk: Uint8Array, start: number): number => {
    // Who gets the record: onRecord outside AC blocks, inAc inside them, nobody for the records that open and close one.
    let handler: OnRecord | undefined = depth === 0 ? onRecord : inAc
    if (type === BRT.AC_BEGIN) {
      if (++depth > maxDepth)
        throw new DocError('LIMIT_EXCEEDED', `BIFF12 AC blocks are nested deeper than maxXmlDepth (${maxDepth})`, {
          limit: 'maxXmlDepth',
          part,
        })
      handler = undefined
    } else if (type === BRT.AC_END) {
      if (depth === 0) throw corrupt('A BIFF12 AC block end has no matching begin', part)
      depth--
      handler = undefined
    }
    if (type === BRT.FRT_BEGIN) {
      if (++frt > maxDepth)
        throw new DocError('LIMIT_EXCEEDED', `BIFF12 FRT blocks are nested deeper than maxXmlDepth (${maxDepth})`, {
          limit: 'maxXmlDepth',
          part,
        })
      handler = undefined
    } else if (type === BRT.FRT_END) {
      // One without a begin is a record nobody reads.
      if (frt > 0) frt--
      handler = undefined
    } else if (frt > 0) handler = undefined
    if (handler === undefined || size > MAX_RECORD_BYTES) {
      if (handler !== undefined && !handler(type, new RecordData(undefined, size, part))) return STOP
      const n = Math.min(size, chunk.length - start)
      skip = size - n
      return start + n
    }
    const end = start + size
    if (end <= chunk.length) return handler(type, new RecordData(chunk.subarray(start, end), size, part)) ? end : STOP
    collecting = true
    filled = 0
    bodyType = type
    bodySize = size
    bodyHandler = handler
    return collect(chunk, start)
  }

  for await (const chunk of chunks) {
    let at = 0
    if (skip > 0) {
      at = Math.min(skip, chunk.length)
      skip -= at
    } else if (collecting) {
      at = collect(chunk, 0)
      if (at === STOP) return
    } else if (headLength > 0) {
      // Six bytes always complete a header, so `undefined` means the chunk was used up.
      const n = Math.min(MAX_HEADER_BYTES - headLength, chunk.length)
      head.set(chunk.subarray(0, n), headLength)
      const h = header(head.subarray(0, headLength + n), 0)
      if (h === undefined) {
        headLength += n
        continue
      }
      const start = h.start - headLength
      headLength = 0
      if (++count % RECORDS_PER_TICK === 0) await ctx.scheduler.tick()
      at = take(h.type, h.size, chunk, start)
      if (at === STOP) return
    }
    while (at < chunk.length) {
      const h = header(chunk, at)
      if (h === undefined) {
        // At most 5 bytes: a sixth would have completed the header.
        head.set(chunk.subarray(at), 0)
        headLength = chunk.length - at
        break
      }
      if (++count % RECORDS_PER_TICK === 0) await ctx.scheduler.tick()
      at = take(h.type, h.size, chunk, h.start)
      if (at === STOP) return
    }
  }
  if (headLength > 0 || collecting || skip > 0) throw corrupt('A BIFF12 record runs past the end of the part', part)
  if (depth > 0) throw corrupt('The part ends inside a BIFF12 AC block', part)
  if (frt > 0) throw corrupt('The part ends inside a BIFF12 FRT block', part)
}

/** The states of a RecordBlock. */
const NOT_OPENED = 0
const OPEN = 1
const CLOSED = 2

/**
 * A begin/end block whose records a reader reads (BundleShs, SST, Fmts, CellXFs, SheetData): opened at most once in its
 * part, closed once after that, never opened again (decisions 10 and 15). Give it the type of every record of the part
 * (`step`), read the block's records only while it is `open`, and call `finish` once the walk ended without a stop.
 * Each block of a part is tracked on its own.
 */
export class RecordBlock {
  readonly #begin: number
  readonly #end: number
  readonly #part: string
  #state = NOT_OPENED

  /** `begin` and `end` are the record types that open and close the block; `part` names it in errors. */
  constructor(begin: number, end: number, part: string) {
    this.#begin = begin
    this.#end = end
    this.#part = part
  }

  /** Whether the block is open: its records are read only then. */
  get open(): boolean {
    return this.#state === OPEN
  }

  /**
   * Opens or closes the block when `type` is its begin or end record, and returns whether it was one. Throws DocError
   * CORRUPT 'A BIFF12 block is opened twice' for a begin record once the block was opened (open or closed), and 'A
   * BIFF12 end record has no matching begin record' for an end record while it is not open.
   */
  step(type: number): boolean {
    if (type === this.#begin) {
      if (this.#state !== NOT_OPENED) throw corrupt('A BIFF12 block is opened twice', this.#part)
      this.#state = OPEN
      return true
    }
    if (type === this.#end) {
      if (this.#state !== OPEN) throw corrupt('A BIFF12 end record has no matching begin record', this.#part)
      this.#state = CLOSED
      return true
    }
    return false
  }

  /** Throws DocError CORRUPT 'The part ends inside a BIFF12 block' when the block is open. */
  finish(): void {
    if (this.#state === OPEN) throw corrupt('The part ends inside a BIFF12 block', this.#part)
  }
}

/**
 * Walks the records of the ZIP entry `part` with readRecords, as OpcPackage.parse does for XML. Rejects with DocError
 * CORRUPT ('Part not found') when the archive has no such entry, and otherwise with the errors of inflateEntry and
 * readRecords, which name the entry as stored. `whole`: the caller always reads the part to its end, so its declared
 * size is checked against the byte limits before it is read (see inflateEntry). `inAc`: the records inside AC blocks,
 * as readRecords gives them.
 */
export async function readBinPart(
  pkg: OpcPackage,
  part: string,
  onRecord: OnRecord,
  whole = false,
  inAc?: OnRecord,
): Promise<void> {
  const entry = pkg.zip.get(part)
  if (entry === undefined) throw new DocError('CORRUPT', 'Part not found', { part })
  await readRecords(inflateEntry(pkg.zip, entry, pkg.ctx, whole), entry.name, pkg.ctx, onRecord, inAc)
}

/**
 * Decodes the record header at `at` ([MS-XLSB] 2.1.4): a type of 1–2 bytes and a size of 1–4 bytes, 7 bits a byte,
 * low bits first, bit 7 set while more bytes follow; on the last byte allowed (the second of a type, the fourth of a
 * size) it is ignored ([MS-XLSB] 2.1.4). Padded (overlong) encodings are valid. Returns undefined when the header does
 * not end within `buf`.
 */
function header(buf: Uint8Array, at: number): { type: number; size: number; start: number } | undefined {
  let i = at
  if (i >= buf.length) return undefined
  let b = buf[i++] as number
  let type = b & 0x7f
  if (b & 0x80) {
    if (i >= buf.length) return undefined
    b = buf[i++] as number
    type |= (b & 0x7f) << 7
  }
  let size = 0
  for (let n = 0; ; n++) {
    if (i >= buf.length) return undefined
    b = buf[i++] as number
    size |= (b & 0x7f) << (7 * n) // n ≤ 3: below 2^28, never negative
    if (!(b & 0x80) || n === 3) return { type, size, start: i }
  }
}

function corrupt(message: string, part: string): DocError {
  return new DocError('CORRUPT', message, { part })
}
