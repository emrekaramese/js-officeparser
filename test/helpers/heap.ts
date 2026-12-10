import { setFlagsFromString } from 'node:v8'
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

/** A new, flat string of `length` copies of one ASCII letter picked by `i`. */
export function bigString(i: number, length: number = MiB): string {
  const s = String.fromCharCode(97 + (i % 26)).repeat(length)
  s.indexOf('!') // flattens it
  return s
}
