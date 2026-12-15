import { type ExtractOptions, type ExtractResult, extract } from '../../src/index.ts'
import { heldWhileExtracting } from './heap.ts'

/** The live memory of one extraction (see heldWhileExtracting); a failed result is returned too. */
export async function memoryOf(
  bytes: Uint8Array,
  options: ExtractOptions = {},
): Promise<{ r: ExtractResult; held: number; peak: number; checks: number }> {
  const { r, held, peak, checks } = await heldWhileExtracting(bytes, options)
  return { r, held, peak, checks }
}

/**
 * Extracts `bytes` while a 2 ms interval timer runs: the time it took, the turns the timer got and the longest gap
 * between two of them (the end of the extraction counts as a turn). `withSignal` false gives no signal.
 */
export async function timingOf(
  bytes: Uint8Array,
  options: ExtractOptions = {},
  withSignal = true,
): Promise<{ r: ExtractResult; ms: number; maxGapMs: number; turns: number }> {
  let last = performance.now()
  let maxGapMs = 0
  let turns = 0
  const timer = setInterval(() => {
    const now = performance.now()
    maxGapMs = Math.max(maxGapMs, now - last)
    last = now
    turns++
  }, 2)
  const started = performance.now()
  try {
    const r = await extract(bytes, withSignal ? { ...options, signal: new AbortController().signal } : options)
    const ended = performance.now()
    return { r, ms: ended - started, maxGapMs: Math.max(maxGapMs, ended - last), turns }
  } finally {
    clearInterval(timer)
  }
}
