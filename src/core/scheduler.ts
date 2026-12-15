/** Cancellation checks and cooperative yielding for one extraction (spec §5.2). */
export interface Scheduler {
  /** Throws `signal.reason` when the signal has been aborted; otherwise does nothing. */
  check(): void
  /**
   * Calls check(). When more than the time slice has passed since the last yield, yields to a macrotask, with or
   * without a signal, so that timers and other callers get a turn; then checks the signal again. While
   * performance.now() stands still, as in Cloudflare Workers during CPU-only work, it also yields after every
   * FROZEN_CLOCK_TICKS ticks.
   */
  tick(): Promise<void>
}

const DEFAULT_SLICE_MS = 50

/** Ticks with an unchanged performance.now() after which tick() yields anyway (workerd's frozen clock). */
export const FROZEN_CLOCK_TICKS = 1024

const immediate = (globalThis as { setImmediate?: (callback: () => void) => unknown }).setImmediate
const timeout = setTimeout

/**
 * Runs `callback` in a later macrotask, after every pending process.nextTick and microtask: with setImmediate where
 * the runtime has it (no 1 ms timer clamp), otherwise with a timer. Both are taken when the module loads, so fake
 * timers installed later (vi.useFakeTimers, say) cannot keep a read from finishing.
 */
export function later(callback: () => void): void {
  if (typeof immediate === 'function') immediate(callback)
  else timeout(callback, 0)
}

/**
 * Creates the scheduler of one extraction. Its tick() calls check(); when more than the time slice has passed since
 * the last yield, it yields to a macrotask, with or without a signal, so that timers and other callers get a turn;
 * then checks the signal again.
 */
export function createScheduler(signal?: AbortSignal, sliceMs: number = DEFAULT_SLICE_MS): Scheduler {
  let lastYield = performance.now()
  // The last reading of the clock, and how many ticks in a row read it unchanged.
  let lastNow = lastYield
  let frozen = 0
  const check = (): void => {
    if (signal?.aborted) throw signal.reason
  }
  return {
    check,
    async tick(): Promise<void> {
      check()
      const now = performance.now()
      if (now === lastNow) frozen++
      else {
        lastNow = now
        frozen = 0
      }
      if (now - lastYield > sliceMs || frozen >= FROZEN_CLOCK_TICKS) {
        await yieldToMacrotask()
        // The time spent waiting for the timer does not count towards the next slice.
        lastYield = performance.now()
        lastNow = lastYield
        frozen = 0
        check()
      }
    },
  }
}

/** Resolves in a later macrotask, through the timer taken when the module loaded (see later). */
function yieldToMacrotask(): Promise<void> {
  return new Promise((resolve) => {
    timeout(() => resolve(), 0)
  })
}
