// @ts-check
// One adversarial input, one process: extracts the file with the built package (dist/index.js), with a signal and
// the preset's limits, and writes one line of JSON to stdout: { status, code, limit, part, ms, rssGrowthMiB }. For a
// failure code, limit and part come from its error; for a success limit is the one of its OUTPUT_TRUNCATED warning.
// A field the result does not have is null. scripts/budget-gate.mjs runs it under a heap limit.
//
//   node scripts/budget-probe.mjs <file> <default|edge>
import { readFileSync } from 'node:fs'

const USAGE = 'usage: node scripts/budget-probe.mjs <file> <default|edge>'
const MiB = 1024 * 1024

// Imported at run time: dist/ does not exist where only the tests run, and a static import would fail the typecheck.
const { extract, EDGE_LIMITS } = /** @type {typeof import('../src/index.ts')} */ (
  await import(new URL('../dist/index.js', import.meta.url).href)
)

const [file, preset, ...rest] = process.argv.slice(2)
if (file === undefined || (preset !== 'default' && preset !== 'edge') || rest.length > 0) throw new Error(USAGE)

const read = readFileSync(file)
const bytes = new Uint8Array(read.buffer, read.byteOffset, read.byteLength)
const rssBefore = process.memoryUsage().rss
const started = performance.now()
const r = await extract(bytes, {
  signal: new AbortController().signal,
  ...(preset === 'edge' ? { limits: EDGE_LIMITS } : {}),
})
const ms = Math.round(performance.now() - started)
// The most the resident set grew while the file was read (maxRSS is in KiB).
const rssGrowthMiB = Math.round((process.resourceUsage().maxRSS * 1024 - rssBefore) / MiB)

const failure = r.status === 'error' ? r.error : undefined
const truncated = r.warnings.find((w) => w.code === 'OUTPUT_TRUNCATED')
process.stdout.write(
  `${JSON.stringify({
    status: r.status,
    code: failure?.code ?? null,
    limit: (failure === undefined ? truncated?.limit : failure.limit) ?? null,
    part: failure?.part ?? null,
    ms,
    rssGrowthMiB,
  })}\n`,
)
