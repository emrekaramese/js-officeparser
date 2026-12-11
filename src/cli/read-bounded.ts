import { DEFAULT_LIMITS } from '../index'

/**
 * Reads `chunks` (a Node stream is an async iterable of its chunks) to their end, but stops one chunk past `maxBytes`:
 * extract rejects a larger input with LIMIT_EXCEEDED, so a huge file or an endless pipe is never held whole in memory.
 * The bytes returned are the input, or a prefix of it longer than `maxBytes`. Stopping early closes the iterable.
 */
export async function readBounded(
  chunks: AsyncIterable<Uint8Array>,
  maxBytes: number = DEFAULT_LIMITS.maxInputBytes,
): Promise<Uint8Array> {
  const read: Uint8Array[] = []
  let size = 0
  for await (const chunk of chunks) {
    read.push(chunk)
    size += chunk.length
    if (size > maxBytes) break
  }
  const bytes = new Uint8Array(size)
  let offset = 0
  for (const chunk of read) {
    bytes.set(chunk, offset)
    offset += chunk.length
  }
  return bytes
}
