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
