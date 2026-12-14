import { mkdirSync, rmSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { detectFormat, EDGE_LIMITS, type ExtractResult, extract } from '../../src/index.ts'

/**
 * How many runs each fuzz property makes: 300 (the short per-PR run, spec §9), or JS_OFFICEPARSER_FUZZ_RUNS when set
 * (the nightly job uses 20,000). Empty or unset means 300; anything but a positive integer throws.
 */
export function fuzzRuns(env: Record<string, string | undefined>): number {
  const v = env.JS_OFFICEPARSER_FUZZ_RUNS
  if (v === undefined || v === '') return 300
  if (!/^[1-9]\d*$/.test(v)) throw new RangeError(`JS_OFFICEPARSER_FUZZ_RUNS must be a positive integer, got "${v}"`)
  return Number(v)
}

/** The fast-check options of every fuzz property: a run whose predicate takes over 2 s (a hang) fails the property. */
export const FUZZ = { numRuns: fuzzRuns(process.env), timeout: 2000 }

/** How long one extract or detectFormat call of a fuzz run may take, measured by the call itself: longer is a hang. */
export const HANG_MS = 2000

/**
 * The fixed seed of a property for the short run, none for the long one (JS_OFFICEPARSER_FUZZ_RUNS set): the short run
 * stays deterministic and the nightly run tries other inputs every night.
 */
export function fuzzSeed(env: Record<string, string | undefined>, fixed: number): { seed?: number } {
  const v = env.JS_OFFICEPARSER_FUZZ_RUNS
  return v === undefined || v === '' ? { seed: fixed } : {}
}

/**
 * Awaits `fn` and fails when it took longer than `limitMs`. The timeout of fast-check is a timer, and a timer cannot
 * fire while a synchronous loop keeps the event loop busy; the time measured here sees such a run.
 */
export async function within<T>(limitMs: number, what: string, fn: () => Promise<T>): Promise<T> {
  const start = performance.now()
  const result = await fn()
  const took = performance.now() - start
  if (took > limitMs)
    throw new Error(`${what} took ${Math.round(took)} ms, over the ${limitMs} ms limit: a run that long is a hang`)
  return result
}

/**
 * Where the input of the run in progress is kept: <repo>/.tmp/fuzz/last-input-<pid>.bin. When a run hangs or the
 * process dies, the file holds the input it was on; a test file that ends normally leaves nothing behind.
 */
export const LAST_INPUT: string = `${fileURLToPath(new URL('../../.tmp/fuzz/', import.meta.url))}last-input-${process.pid}.bin`
let lastInputDir = false

/** Writes `bytes` to LAST_INPUT, making its folder on the first call. */
export function record(bytes: Uint8Array): void {
  if (!lastInputDir) {
    mkdirSync(fileURLToPath(new URL('../../.tmp/fuzz/', import.meta.url)), { recursive: true })
    lastInputDir = true
  }
  writeFileSync(LAST_INPUT, bytes)
}

afterAll(() => rmSync(LAST_INPUT, { force: true }))

/**
 * The fuzz rule (spec §9, Ek A A4): extract resolves (never rejects) to a result of a known status, never INTERNAL;
 * detectFormat resolves to a format. Both under EDGE_LIMITS, and each within HANG_MS. The input is recorded first.
 * Resolves to extract's result.
 */
export async function check(b: Uint8Array): Promise<ExtractResult> {
  record(b)
  const r = await within(HANG_MS, 'extract', () => extract(b, { limits: EDGE_LIMITS }))
  expect(['ok', 'partial', 'empty', 'error']).toContain(r.status)
  if (r.status === 'error') expect(r.error.code).not.toBe('INTERNAL')
  expect(typeof (await within(HANG_MS, 'detectFormat', () => detectFormat(b, { limits: EDGE_LIMITS })))).toBe('string')
  return r
}

/**
 * Where the ZIP structure of `zip` lies (an archive of the zip helper: no archive comment, no ZIP64): `fields`, the
 * offsets of the fixed fields of every local file header (PK\x03\x04, 30 bytes), every central directory header
 * (PK\x01\x02, 46 bytes: method, sizes, name, extra and comment lengths, local header offset, …) and of the end of
 * central directory record (PK\x05\x06, 22 bytes); `data`, the compressed data range [start, end) of every entry.
 */
export function zipLayout(zip: Uint8Array): { fields: number[]; data: [number, number][] } {
  const at = new DataView(zip.buffer, zip.byteOffset, zip.byteLength)
  const span = (start: number, length: number): number[] => Array.from({ length }, (_, i) => start + i)
  const eocd = zip.length - 22
  expect(at.getUint32(eocd, true)).toBe(0x06054b50)
  const fields = span(eocd, 22)
  const data: [number, number][] = []
  let header = at.getUint32(eocd + 16, true)
  for (let n = at.getUint16(eocd + 10, true); n > 0; n--) {
    const local = at.getUint32(header + 42, true)
    expect([at.getUint32(header, true), at.getUint32(local, true)]).toEqual([0x02014b50, 0x04034b50])
    const start = local + 30 + at.getUint16(local + 26, true) + at.getUint16(local + 28, true)
    fields.push(...span(header, 46), ...span(local, 30))
    data.push([start, start + at.getUint32(header + 20, true)])
    header += 46 + at.getUint16(header + 28, true) + at.getUint16(header + 30, true) + at.getUint16(header + 32, true)
  }
  return { fields, data }
}
