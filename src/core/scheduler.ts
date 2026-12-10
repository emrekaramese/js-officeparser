/** Cancellation checks and cooperative yielding for one extraction (spec §5.2). */
export interface Scheduler {
  /** Throws `signal.reason` when the signal has been aborted; otherwise does nothing. */
  check(): void
  /**
   * Calls check(). When a signal was given and more than the time slice has passed since the last yield, yields
   * to a macrotask so that timers such as `AbortSignal.timeout` can fire, then checks the signal again.
   */
  tick(): Promise<void>
}

const DEFAULT_SLICE_MS = 50

/**
 * Creates the scheduler of one extraction. Without a signal nothing can cancel the work, so tick() never yields
 * and only costs a microtask.
 */
export function createScheduler(signal?: AbortSignal, sliceMs: number = DEFAULT_SLICE_MS): Scheduler {
  let lastYield = performance.now()
  const check = (): void => {
    if (signal?.aborted) throw signal.reason
  }
  return {
    check,
    async tick(): Promise<void> {
      check()
      if (signal !== undefined && performance.now() - lastYield > sliceMs) {
        await yieldToMacrotask()
        // The time spent waiting for the timer does not count towards the next slice.
        lastYield = performance.now()
        check()
      }
    },
  }
}

function yieldToMacrotask(): Promise<void> {
  return new Promise((resolve) => {
    setTimeout(() => resolve(), 0)
  })
}
