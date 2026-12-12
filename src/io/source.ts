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
 * - A ReadableStream is buffered in memory, because reading a ZIP starts at its end.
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
  return bytesSource(await bufferStream(input, maxInputBytes, signal))
}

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

async function bufferStream(
  stream: ReadableStream<Uint8Array>,
  maxInputBytes: number,
  signal: AbortSignal | undefined,
): Promise<Uint8Array> {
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
      chunks.push(chunk)
    }
  } catch (err) {
    cancelQuietly(reader, err)
    throw err
  } finally {
    signal?.removeEventListener('abort', onAbort)
  }
  const out = new Uint8Array(total)
  let at = 0
  for (const chunk of chunks) {
    out.set(chunk, at)
    at += chunk.byteLength
  }
  return out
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
