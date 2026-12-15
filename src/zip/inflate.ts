import { DocError } from '../api/errors'
import { isUint8Array } from '../api/options'
import type { InflateRaw } from '../api/types'
import type { Ctx } from '../core/context'
import { later } from '../core/scheduler'
import type { ByteSource } from '../io/source'
import { decodeZipName, readAt, type ZipArchive, type ZipEntry } from './archive'
import { crc32Update } from './crc32'

const LOCAL_HEADER_SIG = 0x04034b50
const LOCAL_HEADER_SIZE = 30
const METHOD_STORED = 0
const METHOD_DEFLATE = 8
const FLAG_ENCRYPTED = 0x0001
/**
 * Compressed bytes written to the DecompressionStream at a time. A stream inflates each written chunk completely
 * before the reader asks for more, so small slices bound the output waiting in its queue (about 1032 times the slice
 * for deflate) and let the byte budget stop a zip bomb early.
 */
const DEFLATE_SLICE = 4096
/**
 * Bytes handed on at a time when no stream paces the output: read from the source for a stored entry, or cut from the
 * result of `inflateRaw`. inflateEntry ticks after each slice, so a large part is parsed between yields (spec §5.2).
 */
const PART_SLICE = 64 * 1024

/** The message of the UNSUPPORTED_RUNTIME error of a compressed part read without DecompressionStream. */
export const UNSUPPORTED_RUNTIME_MESSAGE: string =
  "This runtime has no DecompressionStream('deflate-raw'); pass options.inflateRaw to read compressed parts."

/**
 * Yields the decompressed bytes of an entry, chunk by chunk (spec §5.2). Every chunk is charged to `ctx.bytes`, so a
 * zip bomb fails with DocError LIMIT_EXCEEDED, and is followed by a `ctx.scheduler.tick()`, so an aborted signal
 * fails with `signal.reason` itself. The chunks may be views of the input: they are read-only.
 *
 * Throws DocError CORRUPT with `part` and `format: 'zip'` (a structural problem: the whole document fails) when the
 * local header is malformed, disagrees with the central directory on the name or the compression method, or makes the
 * data run into the next entry. Data problems carry `part` and no `format` (a secondary part is skipped): ENCRYPTED
 * for an encrypted entry, CORRUPT for an unsupported compression method, invalid deflate data, decompressed data
 * whose size differs from the declared size, or data that does not match its CRC-32 (checked when the entry is read to
 * its end). An error thrown by the `inflateRaw` option is passed through unchanged.
 * A deflated entry read without `inflateRaw` in a runtime without DecompressionStream('deflate-raw') throws DocError
 * UNSUPPORTED_RUNTIME with `part`.
 *
 * `whole`: the caller reads the part to its end, so a declared size over `maxEntryBytes` or over what is left of
 * `maxTotalBytes` throws DocError LIMIT_EXCEEDED at once, before any byte of the entry is read (see checkDeclaredSize).
 * Otherwise the decompressed bytes decide, as they come: a caller that stops early reads the head of a large part.
 */
export async function* inflateEntry(
  zip: ZipArchive,
  entry: ZipEntry,
  ctx: Ctx,
  whole = false,
): AsyncGenerator<Uint8Array> {
  const part = entry.name
  if (whole) checkDeclaredSize(entry, ctx)
  const dataOffset = await openEntry(zip.source, entry)
  if (entry.flags & FLAG_ENCRYPTED) throw new DocError('ENCRYPTED', `Part "${part}" is encrypted`, { part })
  let chunks: AsyncGenerator<Uint8Array>
  if (entry.method === METHOD_STORED) {
    chunks = readStored(zip.source, dataOffset, entry)
  } else if (entry.method === METHOD_DEFLATE) {
    const compressed = await readAt(zip.source, dataOffset, entry.compressedSize, `The data of "${part}"`, part)
    const inflateRaw = ctx.opts.inflateRaw
    chunks =
      inflateRaw === undefined
        ? inflateStream(compressed, entry, ctx.opts.signal)
        : inflateWith(inflateRaw, compressed, entry, ctx)
  } else {
    throw new DocError('CORRUPT', `Unsupported compression method ${entry.method} in part "${part}"`, { part })
  }

  let total = 0
  let crc = 0xffffffff
  for await (const chunk of chunks) {
    total += chunk.length
    ctx.bytes.charge(part, total, chunk.length)
    if (total > entry.uncompressedSize)
      throw new DocError(
        'CORRUPT',
        `The decompressed data of part "${part}" exceeds its declared size (${entry.uncompressedSize} bytes)`,
        { part },
      )
    crc = crc32Update(crc, chunk)
    await ctx.scheduler.tick()
    yield chunk
  }
  if (total !== entry.uncompressedSize) throw sizeMismatch(entry, total)
  // A reader that stops early never gets here: only data read to its end is checked.
  if ((crc ^ 0xffffffff) >>> 0 !== entry.crc32)
    throw new DocError('CORRUPT', `The data of part "${part}" does not match its CRC-32`, { part })
}

/**
 * Reads a whole entry into one fresh buffer, with the checks of inflateEntry. Meant for small parts (relationships,
 * content types); XML parts are streamed instead.
 */
export async function readEntryBytes(zip: ZipArchive, entry: ZipEntry, ctx: Ctx): Promise<Uint8Array> {
  const chunks: Uint8Array[] = []
  let total = 0
  for await (const chunk of inflateEntry(zip, entry, ctx)) {
    chunks.push(chunk)
    total += chunk.length
  }
  const out = new Uint8Array(total)
  let at = 0
  for (const chunk of chunks) {
    out.set(chunk, at)
    at += chunk.length
  }
  return out
}

/**
 * Checks the local header against the central directory and returns the offset of the entry's data. The sizes always
 * come from the central directory: a local header may leave them 0 and use a data descriptor (flag bit 3).
 */
async function openEntry(source: ByteSource, entry: ZipEntry): Promise<number> {
  const name = entry.name
  const header = await readAt(source, entry.localHeaderOffset, LOCAL_HEADER_SIZE, `The local header of "${name}"`, name)
  const fields = new DataView(header.buffer, header.byteOffset, header.byteLength)
  if (fields.getUint32(0, true) !== LOCAL_HEADER_SIG)
    throw structural(`The local header of "${name}" is missing or malformed`, name)
  const nameLength = fields.getUint16(26, true)
  const extraLength = fields.getUint16(28, true)
  const dataOffset = entry.localHeaderOffset + LOCAL_HEADER_SIZE + nameLength + extraLength
  // Checked before the local name is read: the local extra field is only known here (archive.ts checks the rest).
  if (dataOffset + entry.compressedSize > entry.dataLimit)
    throw structural(`The entry "${name}" overlaps the next entry or the central directory`, name)
  const localName = decodeZipName(
    await readAt(
      source,
      entry.localHeaderOffset + LOCAL_HEADER_SIZE,
      nameLength,
      `The local header of "${name}"`,
      name,
    ),
  )
  if (localName.toLowerCase() !== name.toLowerCase())
    throw structural(`The local header of "${name}" names a different entry ("${localName}")`, name)
  const localMethod = fields.getUint16(8, true)
  if (localMethod !== entry.method)
    throw structural(
      `The local header of "${name}" gives compression method ${localMethod}, the central directory ${entry.method}`,
      name,
    )
  return dataOffset
}

async function* readStored(source: ByteSource, offset: number, entry: ZipEntry): AsyncGenerator<Uint8Array> {
  const size = entry.compressedSize
  for (let at = 0; at < size; at += PART_SLICE)
    yield await readAt(source, offset + at, Math.min(PART_SLICE, size - at), `The data of "${entry.name}"`, entry.name)
}

/**
 * Inflates with the platform's DecompressionStream. The writer runs on its own and is paced by the reader: the next
 * slice is only processed once the output is read. Its rejection is always handled, so neither side can hang or leave
 * an unhandled rejection; only `signal.reason` or a DocError ever comes out. A runtime without
 * DecompressionStream('deflate-raw') gets DocError UNSUPPORTED_RUNTIME, which no part policy skips.
 */
async function* inflateStream(
  data: Uint8Array,
  entry: ZipEntry,
  signal: AbortSignal | undefined,
): AsyncGenerator<Uint8Array> {
  const part = entry.name
  if (typeof DecompressionStream !== 'function')
    throw new DocError('UNSUPPORTED_RUNTIME', UNSUPPORTED_RUNTIME_MESSAGE, { part })
  let stream: DecompressionStream
  try {
    stream = new DecompressionStream('deflate-raw')
  } catch (err) {
    throw new DocError('UNSUPPORTED_RUNTIME', UNSUPPORTED_RUNTIME_MESSAGE, { part, cause: err })
  }
  const writer = stream.writable.getWriter()
  const reader = stream.readable.getReader()
  // Uint8Array views of `data`, never copies; never ArrayBuffers, on which the stream hangs in Node 22.
  const writing = (async () => {
    for (let i = 0; i < data.length; i += DEFLATE_SLICE) await writer.write(data.subarray(i, i + DEFLATE_SLICE))
    await writer.close()
  })()
  // Cancelling the reader rejects the pending write; that rejection is expected.
  writing.catch(() => {})
  let produced = 0
  // Set once the stream has ended or failed, when cancelling it has nothing left to stop.
  let ended = false
  // Throws the error to report for a failed stream, or returns when the failure can be ignored.
  const failed = (err: unknown): void => {
    if (signal?.aborted) throw signal.reason
    if (produced < entry.uncompressedSize)
      throw new DocError('CORRUPT', `The compressed data of part "${entry.name}" is invalid or truncated`, {
        part: entry.name,
        cause: err,
      })
    // All declared bytes arrived, so the failure is about bytes after the end of the deflate stream: Node 24 rejects
    // them, Node 22 ignores them. Accepting the entry gives the same result on every runtime.
  }
  try {
    for (;;) {
      let chunk: Uint8Array
      try {
        const result = await reader.read()
        if (result.done) {
          ended = true
          break
        }
        chunk = result.value
      } catch (err) {
        ended = true
        failed(err)
        // Ignored after all declared bytes arrived; the writer then rejects with the same error, so it is not awaited.
        return
      }
      produced += chunk.length
      yield chunk
    }
    await writing.catch(failed)
  } finally {
    // An early exit (limit, abort, size check, or a consumer that stops) cancels the stream and so ends the writer.
    // A later macrotask first lets a read's pending resume of Node's zlib stream run: cancelled with one pending,
    // Node 22 throws an uncaught ERR_INVALID_STATE from inside the stream (nodejs/node#64529).
    if (!ended) await new Promise<void>((resolve) => later(() => resolve()))
    await reader.cancel().catch(() => {})
  }
}

/**
 * Inflates with the `inflateRaw` option, which decompresses the whole entry at once. The declared size is checked
 * against the byte limits first, so the function is never asked for more than `maxBytes`. A call cannot be
 * interrupted, so the scheduler ticks right before and right after it; the result is then handed on in views of
 * PART_SLICE bytes (no copies), so that a timeout can fire within a large part too (spec §5.2).
 */
async function* inflateWith(
  inflateRaw: InflateRaw,
  compressed: Uint8Array,
  entry: ZipEntry,
  ctx: Ctx,
): AsyncGenerator<Uint8Array> {
  // An abort while the part was opened (a Blob read, say) never starts a decompression that may take long.
  await ctx.scheduler.tick()
  checkDeclaredSize(entry, ctx)
  const maxBytes = Math.min(ctx.limits.maxEntryBytes, ctx.limits.maxTotalBytes - ctx.bytes.totalBytes)
  // Errors of inflateRaw itself pass through unchanged.
  const out: unknown = await inflateRaw(compressed, entry.uncompressedSize, maxBytes)
  // An abort during the call is noticed before anything is handed on, even for an empty part (no slice, no tick).
  await ctx.scheduler.tick()
  if (!isUint8Array(out)) throw new TypeError('The inflateRaw option must return a Uint8Array')
  if (out.length > maxBytes || out.length !== entry.uncompressedSize) throw sizeMismatch(entry, out.length)
  for (let at = 0; at < out.length; at += PART_SLICE) yield out.subarray(at, at + PART_SLICE)
}

/**
 * Throws DocError LIMIT_EXCEEDED with `part` when the declared decompressed size of `entry` is over `maxEntryBytes`
 * (`limit: 'maxEntryBytes'`) or over what is left of `maxTotalBytes` (`limit: 'maxTotalBytes'`).
 */
function checkDeclaredSize(entry: ZipEntry, ctx: Ctx): void {
  const part = entry.name
  const { maxEntryBytes, maxTotalBytes } = ctx.limits
  if (entry.uncompressedSize > maxEntryBytes)
    throw new DocError(
      'LIMIT_EXCEEDED',
      `Part "${part}" is larger than maxEntryBytes (${maxEntryBytes} bytes) when decompressed`,
      { part, limit: 'maxEntryBytes' },
    )
  if (entry.uncompressedSize > maxTotalBytes - ctx.bytes.totalBytes)
    throw new DocError(
      'LIMIT_EXCEEDED',
      `The decompressed parts would be larger than maxTotalBytes (${maxTotalBytes} bytes) in total; the limit was reached in part "${part}"`,
      { part, limit: 'maxTotalBytes' },
    )
}

function sizeMismatch(entry: ZipEntry, size: number): DocError {
  return new DocError(
    'CORRUPT',
    `The decompressed data of part "${entry.name}" is ${size} bytes, but its declared size is ${entry.uncompressedSize} bytes`,
    { part: entry.name },
  )
}

/** A structural problem of the archive, found in an entry: the whole document fails (spec §5.3). */
function structural(message: string, part: string): DocError {
  return new DocError('CORRUPT', message, { part, format: 'zip' })
}
