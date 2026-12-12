import { detectFormat, EDGE_LIMITS, type ExtractResult, extract } from '../../src/index.ts'

/** The short per-PR run (spec §9): a run whose predicate takes over 2 s (a hang) fails the property. */
export const FUZZ = { numRuns: 300, timeout: 2000 }

/**
 * The fuzz rule (spec §9, Ek A A4): extract resolves (never rejects) to a result of a known status, never INTERNAL;
 * detectFormat resolves to a format. Both under EDGE_LIMITS. Resolves to extract's result.
 */
export async function check(b: Uint8Array): Promise<ExtractResult> {
  const r = await extract(b, { limits: EDGE_LIMITS })
  expect(['ok', 'partial', 'empty', 'error']).toContain(r.status)
  if (r.status === 'error') expect(r.error.code).not.toBe('INTERNAL')
  expect(typeof (await detectFormat(b, { limits: EDGE_LIMITS }))).toBe('string')
  return r
}
