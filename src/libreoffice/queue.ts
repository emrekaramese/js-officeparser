// The converter's bounded queue: a few conversions at once, a bounded number waiting, and nothing kept behind.
import { queueFull } from './messages'

/** Runs `task` when a slot is free; rejects with signal.reason if the signal aborts before it starts. */
export type Enqueue = <T>(task: () => Promise<T>, signal: AbortSignal | undefined) => Promise<T>

/**
 * At most `concurrency` tasks run at once; the others wait and start in arrival order. A task that arrives while
 * `maxQueue` tasks wait is rejected at once with Error(queueFull). A task whose signal aborts before it starts leaves
 * the queue (its place and its abort listener with it) and is rejected with signal.reason; it never runs. Every task
 * gives its slot back however it ends, a synchronous throw included.
 */
export function createQueue(concurrency: number, maxQueue: number): Enqueue {
  let running = 0
  // Insertion order is arrival order; delete is O(1) for a waiting task that aborts.
  const waiting = new Set<() => void>()

  const release = (): void => {
    running--
    const next = waiting.values().next()
    if (next.done === true) return
    waiting.delete(next.value)
    next.value()
  }

  // Async, so that a task that throws instead of returning a promise rejects and still releases its slot. The slot is
  // taken synchronously: the next enqueue call sees it at once.
  const run = async <T>(task: () => Promise<T>): Promise<T> => {
    running++
    try {
      return await task()
    } finally {
      release()
    }
  }

  return <T>(task: () => Promise<T>, signal: AbortSignal | undefined): Promise<T> => {
    if (signal?.aborted) return Promise.reject(signal.reason)
    // A task waits only while every slot is taken, so a free slot means nobody is waiting: the order holds.
    if (running < concurrency) return run(task)
    if (waiting.size >= maxQueue) return Promise.reject(new Error(queueFull(maxQueue)))
    return new Promise<T>((resolve, reject) => {
      const onAbort = (): void => {
        waiting.delete(start)
        reject(signal?.reason)
      }
      const start = (): void => {
        // From here the task itself answers to the signal; a long-lived signal keeps no listener of ours.
        signal?.removeEventListener('abort', onAbort)
        run(task).then(resolve, reject)
      }
      waiting.add(start)
      signal?.addEventListener('abort', onAbort, { once: true })
    })
  }
}
