import { GCProfiler, setFlagsFromString } from 'node:v8'
import { runInNewContext } from 'node:vm'

// Node only: makes the garbage collector callable in-process (a new context gets `gc` once the flag is set).
setFlagsFromString('--expose-gc')
const gc = runInNewContext('gc') as () => void

export const MiB = 1024 * 1024

/**
 * The memory still reachable after a full garbage collection: the JS heap plus external memory, because Node's
 * TextDecoder may store a large decoded string outside the heap.
 */
export function retainedBytes(): number {
  gc()
  gc()
  const { heapUsed, external } = process.memoryUsage()
  return heapUsed + external
}

/**
 * The most JS heap still in use after a garbage collection while `fn` runs, or after the full one right after it,
 * above what was in use after a full collection before it: about what a heap limit must hold for `fn` (memory that a
 * collection could not free). Garbage that the collections free, such as the many small strings a parser drops, does
 * not count, so the measure does not depend on when they happen to run.
 */
export function peakBytes(fn: () => void): number {
  const stop = startPeak()
  fn()
  return stop()
}

/** As peakBytes, for an `fn` that runs until the promise it returns settles: the measure, and what it resolved to. */
export async function peakBytesAsync<T>(fn: () => Promise<T>): Promise<{ peak: number; value: T }> {
  const stop = startPeak()
  const value = await fn()
  return { peak: stop(), value }
}

/** Starts the measure of peakBytes; the function it returns ends it and gives it. */
function startPeak(): () => number {
  retainedBytes()
  const base = process.memoryUsage().heapUsed
  const profiler = new GCProfiler()
  profiler.start()
  return () => {
    retainedBytes()
    let peak = base
    for (const { afterGC } of profiler.stop().statistics) peak = Math.max(peak, afterGC.heapStatistics.usedHeapSize)
    return peak - base
  }
}

/** A new, flat string of `length` copies of one ASCII letter picked by `i`. */
export function bigString(i: number, length: number = MiB): string {
  const s = String.fromCharCode(97 + (i % 26)).repeat(length)
  s.indexOf('!') // flattens it
  return s
}
