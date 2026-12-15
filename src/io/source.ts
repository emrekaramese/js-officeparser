import { DocError, InputReadError } from '../api/errors'
import { isArrayBuffer, isBlobLike, isUint8Array, typeName } from '../api/options'
import type { Input } from '../api/types'
import { later } from '../core/scheduler'

/** Random access to the input bytes. Named ByteSource so it is not confused with the public `Source` type. */
export interface ByteSource {
  /** Length of the input in bytes. */
  readonly size: number
  /**
   * Resolves to exactly `length` bytes starting at `offset`. The bytes may be a view of the caller's buffer, so
   * they are read-only. A range outside the input rejects with DocError CORRUPT.
   */
  read(offset: number, length: number): Promise<Uint8Array>
}

/**
 * Gives random access to any accepted input kind.
 * - Uint8Array and ArrayBuffer are read in place: never copied, changed or detached. The exception is a Uint8Array
 *   over a SharedArrayBuffer, which is copied once: DecompressionStream and TextDecoder reject views of shared memory,
 *   and another thread could change it during the read.
 * - A Blob is read lazily; each read slices only the requested range.
 * - A ReadableStream is buffered in memory, because reading a ZIP starts at its end. Chunks of 64 KiB or more are
 *   kept, not copied; the producer must not change them after enqueueing them.
 *
 * Rejects with `signal.reason` when the signal is already aborted (a stream also checks it after every chunk),
 * with DocError LIMIT_EXCEEDED when the input is larger than `maxInputBytes`, and with InputReadError when the
 * stream or Blob fails to deliver its bytes.
 */
export async function toSource(input: Input, maxInputBytes: number, signal?: AbortSignal): Promise<ByteSource> {
  if (signal?.aborted) throw signal.reason
  if (isUint8Array(input)) {
    checkSize(input.byteLength, maxInputBytes)
    const buffer = input.buffer
    // Shared memory (anything but an ArrayBuffer) is copied into memory of its own.
    if (!isArrayBuffer(buffer)) return bytesSource(new Uint8Array(input))
    // A plain view of the same memory: a Buffer or a Uint8Array from another realm becomes an ordinary Uint8Array.
    return bytesSource(new Uint8Array(buffer, input.byteOffset, input.byteLength))
  }
  if (isArrayBuffer(input)) {
    checkSize(input.byteLength, maxInputBytes)
    return bytesSource(new Uint8Array(input))
  }
  if (isBlobLike(input)) {
    checkSize(input.size, maxInputBytes)
    return blobSource(input)
  }
  return bufferStream(input, maxInputBytes, signal)
}

/** A stream chunk smaller than this is copied into a slab rather than kept: countless small chunks are not held. */
const KEEP_MIN = 65_536
/** The size of a slab that the stream chunks which are not kept are copied into. */
const SLAB = 1 << 20

function checkSize(size: number, maxInputBytes: number): void {
  if (size > maxInputBytes) throw tooLarge(maxInputBytes)
}

function tooLarge(maxInputBytes: number): DocError {
  return new DocError('LIMIT_EXCEEDED', `The input is larger than maxInputBytes (${maxInputBytes} bytes)`, {
    limit: 'maxInputBytes',
    format: 'unknown',
  })
}

function checkRange(offset: number, length: number, size: number): void {
  // Written as a negation so that NaN fails the check.
  if (!(offset >= 0 && length >= 0 && offset + length <= size))
    throw new DocError('CORRUPT', `Read of ${length} bytes at offset ${offset} is outside the input (${size} bytes)`, {
      format: 'unknown',
    })
}

function bytesSource(bytes: Uint8Array): ByteSource {
  return {
    size: bytes.length,
    read: async (offset, length) => {
      checkRange(offset, length, bytes.length)
      return bytes.subarray(offset, offset + length)
    },
  }
}

function blobSource(blob: Blob): ByteSource {
  const size = blob.size
  return {
    size,
    read: async (offset, length) => {
      checkRange(offset, length, size)
      let bytes: Uint8Array
      try {
        bytes = new Uint8Array(await blob.slice(offset, offset + length).arrayBuffer())
      } catch (err) {
        throw new InputReadError(err)
      }
      if (bytes.length !== length)
        throw new InputReadError(new Error(`Blob slice returned ${bytes.length} bytes instead of ${length}`))
      return bytes
    },
  }
}

/**
 * Random access to `size` bytes held in consecutive chunks. A read inside one chunk is a view of it; a read across
 * chunks is a copy of its bytes.
 */
export function chunkedSource(chunks: readonly Uint8Array[], size: number): ByteSource {
  const starts: number[] = []
  let at = 0
  for (const chunk of chunks) {
    starts.push(at)
    at += chunk.byteLength
  }
  return {
    size,
    read: async (offset, length) => {
      checkRange(offset, length, size)
      if (length === 0) return new Uint8Array(0)
      // The last chunk that starts at or before `offset`: the one that holds it.
      let low = 0
      let high = starts.length - 1
      while (low < high) {
        const mid = (low + high + 1) >>> 1
        if ((starts[mid] as number) <= offset) low = mid
        else high = mid - 1
      }
      const first = chunks[low] as Uint8Array
      const from = offset - (starts[low] as number)
      if (from + length <= first.byteLength) return first.subarray(from, from + length)
      const out = new Uint8Array(length)
      let written = 0
      for (let i = low; written < length; i++) {
        const chunk = chunks[i] as Uint8Array
        const start = i === low ? from : 0
        const n = Math.min(chunk.byteLength - start, length - written)
        out.set(chunk.subarray(start, start + n), written)
        written += n
      }
      return out
    },
  }
}

/**
 * Reads a stream to its end into a chunkedSource, without joining its chunks. A chunk of KEEP_MIN bytes or more over
 * an ArrayBuffer at most twice its length is kept as it came. Any other chunk is copied into slabs of SLAB bytes,
 * filled in turn: so are countless small chunks, shared memory that another thread could change, and a small view
 * that would keep a large buffer alive.
 */
async function bufferStream(
  stream: ReadableStream<Uint8Array>,
  maxInputBytes: number,
  signal: AbortSignal | undefined,
): Promise<ByteSource> {
  let reader: ReadableStreamDefaultReader<Uint8Array>
  try {
    reader = stream.getReader()
  } catch (err) {
    throw new InputReadError(err) // e.g. the stream is already locked
  }
  // Cancelling settles a pending read as done, so an abort is noticed even while the stream is stalled.
  const onAbort = (): void => cancelQuietly(reader, signal?.reason)
  signal?.addEventListener('abort', onAbort, { once: true })
  const chunks: Uint8Array[] = []
  let slab: Uint8Array | undefined
  let filled = 0
  // The open slab, cut to what it holds, joins the chunks.
  const closeSlab = (): void => {
    if (slab !== undefined && filled > 0) chunks.push(slab.subarray(0, filled))
    slab = undefined
    filled = 0
  }
  let total = 0
  try {
    for (;;) {
      const result = await nextChunk(reader, signal)
      if (signal?.aborted) throw signal.reason
      if (result.done) break
      const chunk: unknown = result.value
      if (!isUint8Array(chunk))
        throw new InputReadError(new TypeError(`ReadableStream chunks must be Uint8Array, got ${typeName(chunk)}`))
      total += chunk.byteLength
      if (total > maxInputBytes) throw tooLarge(maxInputBytes)
      const length = chunk.byteLength
      if (length === 0) continue
      const buffer = chunk.buffer
      if (length >= KEEP_MIN && isArrayBuffer(buffer) && buffer.byteLength <= 2 * length) {
        closeSlab()
        // A plain view of the same memory: a Buffer or a Uint8Array from another realm becomes an ordinary Uint8Array.
        chunks.push(new Uint8Array(buffer, chunk.byteOffset, length))
        continue
      }
      for (let at = 0; at < length; ) {
        slab ??= new Uint8Array(SLAB)
        const n = Math.min(SLAB - filled, length - at)
        slab.set(chunk.subarray(at, at + n), filled)
        filled += n
        at += n
        if (filled === SLAB) closeSlab()
      }
    }
  } catch (err) {
    cancelQuietly(reader, err)
    throw err
  } finally {
    signal?.removeEventListener('abort', onAbort)
  }
  closeSlab()
  return chunkedSource(chunks, total)
}

async function nextChunk(reader: ReadableStreamDefaultReader<Uint8Array>, signal: AbortSignal | undefined) {
  try {
    return await reader.read()
  } catch (err) {
    // Once the signal is aborted, any failure is reported as the abort itself.
    throw signal?.aborted ? signal.reason : new InputReadError(err)
  }
}

function cancelQuietly(reader: ReadableStreamDefaultReader<Uint8Array>, reason: unknown): void {
  // Not awaited: a source whose cancel rejects or never settles must not change or delay the outcome. In a later
  // macrotask, so that a read's pending resume of a Node stream (Readable.toWeb) runs first: cancelled with one
  // pending, Node 22 throws an uncaught ERR_INVALID_STATE from inside the stream (nodejs/node#64529).
  later(() => {
    try {
      Promise.resolve(reader.cancel(reason)).catch(() => undefined)
    } catch {
      // A reader that cannot be cancelled is left as it is.
    }
  })
}
