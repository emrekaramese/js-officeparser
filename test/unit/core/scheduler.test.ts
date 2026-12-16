import { createScheduler, FROZEN_CLOCK_TICKS, type Scheduler } from '../../../src/core/scheduler.ts'

/** Returns what `fn` throws (fails the test when it does not throw). */
function thrown(fn: () => void): unknown {
  try {
    fn()
  } catch (err) {
    return err
  }
  throw new Error('expected the call to throw')
}

/** True when `run` let a macrotask run: a timer queued just before it has fired by the time it settles. */
async function yieldsDuring(run: () => Promise<void>): Promise<boolean> {
  let fired = false
  const timer = setTimeout(() => {
    fired = true
  }, 0)
  await run()
  clearTimeout(timer)
  return fired
}

/** Runs `n` ticks of `s` in turn. */
const ticks = (s: Scheduler, n: number) => async (): Promise<void> => {
  for (let i = 0; i < n; i++) await s.tick()
}

it('yields every FROZEN_CLOCK_TICKS ticks while the clock stands still, with or without a signal', async () => {
  expect(FROZEN_CLOCK_TICKS).toBe(1024) // first: a missing export imports as undefined and would make the loops empty
  const now = vi.spyOn(performance, 'now').mockReturnValue(1000)
  try {
    for (const signal of [undefined, new AbortController().signal]) {
      const s = createScheduler(signal)
      expect(await yieldsDuring(ticks(s, FROZEN_CLOCK_TICKS - 1))).toBe(false)
      expect(await yieldsDuring(ticks(s, 1))).toBe(true)
      expect(await yieldsDuring(ticks(s, FROZEN_CLOCK_TICKS - 1))).toBe(false)
      expect(await yieldsDuring(ticks(s, 1))).toBe(true)
    }
  } finally {
    now.mockRestore()
  }
})
it('does not count ticks while the clock moves, however little', async () => {
  expect(FROZEN_CLOCK_TICKS).toBe(1024)
  let t = 0
  // A tick reads the clock once: 2,048 ticks take about 10 ms of it, less than the 50 ms slice.
  const now = vi.spyOn(performance, 'now').mockImplementation(() => (t += 0.005))
  try {
    const s = createScheduler(new AbortController().signal)
    expect(await yieldsDuring(ticks(s, 2 * FROZEN_CLOCK_TICKS))).toBe(false)
  } finally {
    now.mockRestore()
  }
})

it('check throws the abort reason', () => {
  const c = new AbortController()
  const s = createScheduler(c.signal)
  c.abort(new Error('stop'))
  expect(() => s.check()).toThrow('stop')
})
it('tick yields a macrotask after the time slice when a signal is given', async () => {
  const c = new AbortController()
  const s = createScheduler(c.signal, 0)
  let timerRan = false
  setTimeout(() => {
    timerRan = true
  }, 0)
  await s.tick()
  await s.tick()
  expect(timerRan).toBe(true)
})

it('check passes until the signal aborts and then throws the reason itself, whatever it is', () => {
  expect(() => createScheduler().check()).not.toThrow()
  const c = new AbortController()
  const s = createScheduler(c.signal)
  expect(() => s.check()).not.toThrow()
  c.abort('not an Error')
  expect(thrown(() => s.check())).toBe('not an Error')
  const d = new AbortController()
  const t = createScheduler(d.signal)
  d.abort() // the default reason is an AbortError DOMException
  expect(thrown(() => t.check())).toBe(d.signal.reason)
})

it('tick rejects with the abort reason before yielding', async () => {
  const c = new AbortController()
  const reason = new Error('stop')
  c.abort(reason)
  const s = createScheduler(c.signal, 0)
  let rejection: unknown
  const tickAndCatch = async (): Promise<void> => {
    try {
      await s.tick()
    } catch (err) {
      rejection = err
    }
  }
  expect(await yieldsDuring(tickAndCatch)).toBe(false)
  expect(rejection).toBe(reason)
})

it('tick yields after the time slice without a signal too', async () => {
  const s = createScheduler(undefined, 0)
  let timerRan = false
  setTimeout(() => {
    timerRan = true
  }, 0)
  await s.tick()
  await s.tick()
  expect(timerRan).toBe(true)
})
it('tick does not yield before the time slice has passed, with or without a signal', async () => {
  for (const signal of [undefined, new AbortController().signal]) {
    const s = createScheduler(signal, 60_000)
    expect(
      await yieldsDuring(async () => {
        for (let i = 0; i < 10; i++) await s.tick()
      }),
    ).toBe(false)
  }
})
it('tick yields under fake timers installed after loading', async () => {
  // A negative slice: every tick yields. performance stays real, so the slice is measured.
  const s = createScheduler(new AbortController().signal, -1)
  vi.useFakeTimers({
    toFake: ['setTimeout', 'clearTimeout', 'setImmediate', 'clearImmediate', 'setInterval', 'clearInterval'],
  })
  try {
    await s.tick()
    await s.tick()
  } finally {
    vi.useRealTimers()
  }
}, 2000)

it('clockStill says whether the last tick read the clock unchanged, and a yield leaves it as it was', async () => {
  const now = vi.spyOn(performance, 'now').mockReturnValue(0)
  try {
    const s = createScheduler()
    expect(s.clockStill()).toBe(false) // no tick has read the clock yet
    await s.tick()
    expect(s.clockStill()).toBe(true)
    now.mockReturnValue(1)
    await s.tick()
    expect(s.clockStill()).toBe(false)
    await s.tick()
    expect(s.clockStill()).toBe(true)
    // The tick that yields after FROZEN_CLOCK_TICKS unchanged readings keeps it true.
    await ticks(s, FROZEN_CLOCK_TICKS)()
    expect(s.clockStill()).toBe(true)
  } finally {
    now.mockRestore()
  }
})

it('tick yields once per 50 ms slice by default, counting from the last yield', async () => {
  const now = vi.spyOn(performance, 'now').mockReturnValue(0)
  try {
    const s = createScheduler(new AbortController().signal)
    now.mockReturnValue(40)
    expect(await yieldsDuring(() => s.tick())).toBe(false)
    now.mockReturnValue(60)
    expect(await yieldsDuring(() => s.tick())).toBe(true)
    now.mockReturnValue(100) // 40 ms after the last yield
    expect(await yieldsDuring(() => s.tick())).toBe(false)
    now.mockReturnValue(111)
    expect(await yieldsDuring(() => s.tick())).toBe(true)
  } finally {
    now.mockRestore()
  }
})

it('tick rejects when the signal aborts while it yields', async () => {
  const now = vi.spyOn(performance, 'now').mockReturnValue(0)
  try {
    const c = new AbortController()
    const s = createScheduler(c.signal, 10)
    const reason = new Error('timed out')
    // Queued before the yield, so it fires during it, as AbortSignal.timeout would.
    setTimeout(() => c.abort(reason), 0)
    now.mockReturnValue(20)
    await expect(s.tick()).rejects.toBe(reason)
  } finally {
    now.mockRestore()
  }
})
