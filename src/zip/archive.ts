import { DocError } from '../api/errors'
import type { Limits } from '../api/types'
import type { Ctx } from '../core/context'
import type { ByteSource } from '../io/source'

/** One entry of the central directory. */
export interface ZipEntry {
  /** Normalized name (see normalizeZipName); case as stored. */
  readonly name: string
  readonly method: number
  readonly flags: number
  readonly compressedSize: number
  readonly uncompressedSize: number
  /** The CRC-32 of the uncompressed data, from the central directory. */
  readonly crc32: number
  readonly localHeaderOffset: number
  /**
   * The entry's local header and data must end at or before this offset: the local header offset of the next entry
   * in offset order, or the start of the central directory for the last one.
   */
  readonly dataLimit: number
}

/** A ZIP archive whose entry list comes from its central directory. */
export interface ZipArchive {
  readonly source: ByteSource
  /** In central directory order. */
  readonly entries: readonly ZipEntry[]
  /**
   * Looks an entry up by name, case-insensitively; the name is normalized first. Throws DocError CORRUPT (format
   * 'zip') when more than one entry has that name: a part that could be either of two entries is never read.
   */
  get(name: string): ZipEntry | undefined
}

const LOCAL_HEADER_SIG = 0x04034b50
const CENTRAL_HEADER_SIG = 0x02014b50
const EOCD_SIG = 0x06054b50
const ZIP64_EOCD_SIG = 0x06064b50
const ZIP64_LOCATOR_SIG = 0x07064b50
const LOCAL_HEADER_SIZE = 30
const CENTRAL_HEADER_SIZE = 46
const EOCD_SIZE = 22
const ZIP64_EOCD_SIZE = 56
const ZIP64_LOCATOR_SIZE = 20
const MAX_COMMENT_LENGTH = 0xffff
const ZIP64_EXTRA_ID = 0x0001
const U32_MAX = 0xffffffff

// Office writes ASCII or UTF-8 names; invalid bytes become U+FFFD.
const nameDecoder = new TextDecoder()

/** Converts `\` separators to `/` and removes leading slashes. */
export function normalizeZipName(name: string): string {
  return name.replaceAll('\\', '/').replace(/^\/+/, '')
}

/** Decodes a name field of a central or local header (always as UTF-8) and normalizes it. */
export function decodeZipName(bytes: Uint8Array): string {
  return normalizeZipName(nameDecoder.decode(bytes))
}

/**
 * Reads the entry list from the central directory (spec §5.2). The archive must start with a local file header at
 * byte 0; bytes after its end of central directory record are ignored when the record is within the last 65,557 bytes
 * of the file; ZIP64 is supported, multi-disk archives are not.
 * Rejects with DocError LIMIT_EXCEEDED (`maxEntries`) when the archive declares more entries than allowed, and with
 * DocError CORRUPT for any structural problem: entries whose local header and data cannot fit before the next entry,
 * or a central directory outside the file. Every DocError carries `format: 'zip'`. Compression methods and flags are
 * checked only when an entry is read. Two entries may share a name (ignoring case); such a name is refused when it is
 * looked up (see ZipArchive.get).
 */
export async function readZip(source: ByteSource, ctx: Ctx): Promise<ZipArchive> {
  if (source.size < EOCD_SIZE) throw corrupt('The file is too small to be a ZIP archive')
  const head = await readAt(source, 0, 4, 'The first local file header')
  if (view(head).getUint32(0, true) !== LOCAL_HEADER_SIG)
    throw corrupt('The file does not start with a ZIP local file header; data before the archive is not allowed')

  const dir = await locateCentralDirectory(source)
  if (dir.count > ctx.limits.maxEntries)
    throw new DocError(
      'LIMIT_EXCEEDED',
      `The archive has ${dir.count} entries, more than maxEntries (${ctx.limits.maxEntries})`,
      { limit: 'maxEntries', format: 'zip' },
    )
  if (dir.offset + dir.size > dir.limit) throw corrupt('The central directory lies outside the file')
  if (dir.count * CENTRAL_HEADER_SIZE > dir.size)
    throw corrupt(`The central directory is too small for ${dir.count} entries`)

  const records = parseCentralDirectory(await readAt(source, dir.offset, dir.size, 'The central directory'), dir.count)
  const entries = withDataLimits(records, dir.offset)
  // The first entry of each name; the names more than one entry has (at most one per entry).
  const byName = new Map<string, ZipEntry>()
  const ambiguous = new Set<string>()
  for (const entry of entries) {
    const key = entry.name.toLowerCase()
    if (byName.has(key)) ambiguous.add(key)
    else byName.set(key, entry)
  }
  return {
    source,
    entries,
    get: (name) => {
      const key = normalizeZipName(name).toLowerCase()
      const entry = byName.get(key)
      if (entry !== undefined && ambiguous.has(key))
        throw corrupt(`The entry name "${entry.name}" occurs more than once (ignoring case)`)
      return entry
    },
  }
}

interface CentralDirectoryLocation {
  readonly count: number
  readonly size: number
  readonly offset: number
  /** The central directory must end at or before this offset (the record that follows it). */
  readonly limit: number
}

/** Finds the end of central directory record (and the ZIP64 one, if any) and returns where the directory is. */
async function locateCentralDirectory(source: ByteSource): Promise<CentralDirectoryLocation> {
  const tailLength = Math.min(source.size, EOCD_SIZE + MAX_COMMENT_LENGTH)
  const tailStart = source.size - tailLength
  const tail = view(await readAt(source, tailStart, tailLength, 'The end of the archive'))
  const at = findEnd(tail)
  if (at < 0)
    throw corrupt(
      'The end of central directory record was not found; the file is truncated or has data after the archive',
    )
  const eocdOffset = tailStart + at
  let disk = tail.getUint16(at + 4, true)
  let directoryDisk = tail.getUint16(at + 6, true)
  let countOnDisk = tail.getUint16(at + 8, true)
  let location: CentralDirectoryLocation = {
    count: tail.getUint16(at + 10, true),
    size: tail.getUint32(at + 12, true),
    offset: tail.getUint32(at + 16, true),
    limit: eocdOffset,
  }

  const locatorOffset = eocdOffset - ZIP64_LOCATOR_SIZE
  const locator =
    locatorOffset >= 0
      ? view(await readAt(source, locatorOffset, ZIP64_LOCATOR_SIZE, 'The ZIP64 end of central directory locator'))
      : undefined
  if (locator?.getUint32(0, true) === ZIP64_LOCATOR_SIG) {
    const recordDisk = locator.getUint32(4, true)
    const recordOffset = u64(locator, 8)
    const diskCount = locator.getUint32(16, true)
    if (recordDisk !== 0 || diskCount > 1) throw multiDisk()
    // The record must lie before its locator.
    if (recordOffset + ZIP64_EOCD_SIZE > locatorOffset)
      throw corrupt('The ZIP64 end of central directory locator points outside the archive')
    const record = view(
      await readAt(source, recordOffset, ZIP64_EOCD_SIZE, 'The ZIP64 end of central directory record'),
    )
    if (record.getUint32(0, true) !== ZIP64_EOCD_SIG)
      throw corrupt(
        'The ZIP64 end of central directory locator does not point to a ZIP64 end of central directory record',
      )
    disk = record.getUint32(16, true)
    directoryDisk = record.getUint32(20, true)
    countOnDisk = u64(record, 24)
    location = { count: u64(record, 32), size: u64(record, 40), offset: u64(record, 48), limit: recordOffset }
  }
  if (disk !== 0 || directoryDisk !== 0 || countOnDisk !== location.count) throw multiDisk()
  return location
}

/**
 * Searches the tail of the file backwards for an end of central directory record: one whose comment ends exactly at
 * the end of the file, else the last one that lies inside the file with its comment, so bytes after the archive (a
 * line end, padding) are ignored. A signature inside the comment of an exact record is skipped. Returns its offset in
 * tail, or -1.
 */
function findEnd(tail: DataView): number {
  let last = -1
  for (let at = tail.byteLength - EOCD_SIZE; at >= 0; at--) {
    if (tail.getUint32(at, true) !== EOCD_SIG) continue
    const end = at + EOCD_SIZE + tail.getUint16(at + 20, true)
    if (end === tail.byteLength) return at
    // Scanning backwards: the first one found that fits is the last one in the file.
    if (last < 0 && end < tail.byteLength) last = at
  }
  return last
}

interface CentralRecord {
  readonly name: string
  readonly nameLength: number
  readonly method: number
  readonly flags: number
  readonly compressedSize: number
  readonly uncompressedSize: number
  readonly crc32: number
  readonly localHeaderOffset: number
}

/** Parses exactly `count` central directory headers, which must fill the directory. */
function parseCentralDirectory(bytes: Uint8Array, count: number): CentralRecord[] {
  const dir = view(bytes)
  const records: CentralRecord[] = []
  let at = 0
  for (let i = 0; i < count; i++) {
    if (at + CENTRAL_HEADER_SIZE > bytes.length || dir.getUint32(at, true) !== CENTRAL_HEADER_SIG)
      throw corrupt(`Central directory header ${i + 1} of ${count} is missing or malformed`)
    const nameLength = dir.getUint16(at + 28, true)
    const extraLength = dir.getUint16(at + 30, true)
    const commentLength = dir.getUint16(at + 32, true)
    const nameStart = at + CENTRAL_HEADER_SIZE
    const extraStart = nameStart + nameLength
    const next = extraStart + extraLength + commentLength
    if (next > bytes.length) throw corrupt(`Central directory header ${i + 1} of ${count} runs past the directory`)
    const name = decodeZipName(bytes.subarray(nameStart, extraStart))
    let compressedSize = dir.getUint32(at + 20, true)
    let uncompressedSize = dir.getUint32(at + 24, true)
    let localHeaderOffset = dir.getUint32(at + 42, true)
    if (compressedSize === U32_MAX || uncompressedSize === U32_MAX || localHeaderOffset === U32_MAX) {
      // The ZIP64 extra field holds, in this order, only the values whose header field is 0xFFFFFFFF.
      const extra = findExtraField(dir, extraStart, extraLength, ZIP64_EXTRA_ID)
      let field = extra?.start ?? 0
      const take = (): number => {
        if (extra === undefined || field + 8 > extra.end)
          throw corrupt(`The entry "${name}" lacks the ZIP64 extra field its header refers to`)
        field += 8
        return u64(dir, field - 8)
      }
      if (uncompressedSize === U32_MAX) uncompressedSize = take()
      if (compressedSize === U32_MAX) compressedSize = take()
      if (localHeaderOffset === U32_MAX) localHeaderOffset = take()
    }
    records.push({
      name,
      nameLength,
      method: dir.getUint16(at + 10, true),
      flags: dir.getUint16(at + 8, true),
      compressedSize,
      uncompressedSize,
      // The local header's CRC-32 is not read: with a data descriptor it is 0.
      crc32: dir.getUint32(at + 16, true),
      localHeaderOffset,
    })
    at = next
  }
  if (at !== bytes.length) throw corrupt('The central directory size does not match its headers')
  return records
}

/** Returns the bounds of the data of the first extra field with this id, or undefined. */
function findExtraField(
  dir: DataView,
  start: number,
  length: number,
  id: number,
): { start: number; end: number } | undefined {
  const end = start + length
  for (let at = start; at + 4 <= end; ) {
    const size = dir.getUint16(at + 2, true)
    if (at + 4 + size > end) return undefined
    if (dir.getUint16(at, true) === id) return { start: at + 4, end: at + 4 + size }
    at += 4 + size
  }
  return undefined
}

/**
 * Sets each entry's dataLimit and rejects overlapping entries. This eager check counts the central directory's name
 * length but not the local extra field, which is only known when the entry is read (inflate.ts checks it exactly).
 */
function withDataLimits(records: readonly CentralRecord[], directoryOffset: number): ZipEntry[] {
  const byOffset = [...records].sort((a, b) => a.localHeaderOffset - b.localHeaderOffset)
  const limits = new Map<CentralRecord, number>()
  byOffset.forEach((record, i) => {
    const next = byOffset[i + 1]
    if (next !== undefined && next.localHeaderOffset === record.localHeaderOffset)
      throw corrupt(`The entries "${record.name}" and "${next.name}" start at the same offset`)
    const dataLimit = next?.localHeaderOffset ?? directoryOffset
    if (record.localHeaderOffset + LOCAL_HEADER_SIZE + record.nameLength + record.compressedSize > dataLimit)
      throw corrupt(`The entry "${record.name}" overlaps the next entry or the central directory`)
    limits.set(record, dataLimit)
  })
  return records.map((r) => ({
    name: r.name,
    method: r.method,
    flags: r.flags,
    compressedSize: r.compressedSize,
    uncompressedSize: r.uncompressedSize,
    crc32: r.crc32,
    localHeaderOffset: r.localHeaderOffset,
    dataLimit: limits.get(r) as number,
  }))
}

/**
 * Reads a range of the archive after checking it against the size of the source. A range outside the file and a
 * DocError from the source are structural problems of the archive, so they are thrown as DocError with
 * `format: 'zip'`, and with `part` when the range belongs to that entry; other failures (I/O) pass through unchanged.
 */
export async function readAt(
  source: ByteSource,
  offset: number,
  length: number,
  what: string,
  part?: string,
): Promise<Uint8Array> {
  const details: { part?: string; limit?: keyof Limits; format: 'zip' } = { format: 'zip' }
  if (part !== undefined) details.part = part
  if (!(offset >= 0 && length >= 0 && offset + length <= source.size))
    throw new DocError('CORRUPT', `${what} lies outside the file`, details)
  try {
    return await source.read(offset, length)
  } catch (err) {
    if (!(err instanceof DocError)) throw err
    if (details.part === undefined && err.part !== undefined) details.part = err.part
    if (err.limit !== undefined) details.limit = err.limit
    throw new DocError(err.code, err.message, details)
  }
}

function view(bytes: Uint8Array): DataView {
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
}

/** Reads a little-endian 64-bit value; larger than Number.MAX_SAFE_INTEGER is CORRUPT. */
function u64(dir: DataView, at: number): number {
  const value = dir.getUint32(at + 4, true) * 2 ** 32 + dir.getUint32(at, true)
  if (value > Number.MAX_SAFE_INTEGER) throw corrupt('A ZIP64 size or offset is too large')
  return value
}

function corrupt(message: string): DocError {
  return new DocError('CORRUPT', message, { format: 'zip' })
}

function multiDisk(): DocError {
  return corrupt('Multi-disk ZIP archives are not supported')
}
