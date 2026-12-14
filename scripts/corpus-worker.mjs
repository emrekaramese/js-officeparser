// @ts-check
// One corpus file, one process: reads the file with the library and writes one line of JSON, the result of
// scripts/corpus-run.mjs's runOne. No signal is given to extract, so the default way of calling it is measured.
//
//   node scripts/corpus-worker.mjs <library> <file> <default|edge> <default|all>
//
// The worker neither calls process.exit nor sets process.exitCode: it writes its line and ends when the event loop is
// empty. A timer or handle the library leaves open keeps the process alive, and the runner then counts a hang.
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { pathToFileURL } from 'node:url'

const USAGE = 'usage: node scripts/corpus-worker.mjs <library> <file> <default|edge> <default|all>'
/** How many characters of an error message the line keeps. */
const MESSAGE_CHARS = 300

/**
 * The count of each warning code: a warning's `count` when it has one, 1 otherwise; keys in code unit order.
 *
 * @param {ReadonlyArray<{ code: string, count?: number }>} warnings
 * @returns {Record<string, number>}
 */
function countWarnings(warnings) {
  /** @type {Map<string, number>} */
  const counts = new Map()
  for (const w of warnings) counts.set(w.code, (counts.get(w.code) ?? 0) + (typeof w.count === 'number' ? w.count : 1))
  return Object.fromEntries([...counts].sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)))
}

/** @param {number} ms @returns {number} */
const tenths = (ms) => Math.round(ms * 10) / 10

const [library, file, limits, include, ...rest] = process.argv.slice(2)
if (
  library === undefined ||
  file === undefined ||
  (limits !== 'default' && limits !== 'edge') ||
  (include !== 'default' && include !== 'all') ||
  rest.length > 0
)
  throw new Error(USAGE)

const lib = await import(pathToFileURL(resolve(library)).href)
const bytes = new Uint8Array(readFileSync(resolve(file)))
/** @type {Record<string, unknown>} */
const options = {}
if (limits === 'edge') options.limits = lib.EDGE_LIMITS
if (include === 'all') options.include = { hidden: true, comments: true }

/** @type {any} */
let result
/** @type {{ error: unknown } | undefined} */
let rejected
const start = performance.now()
try {
  result = await lib.extract(bytes, options)
} catch (error) {
  rejected = { error }
}
const ms = tenths(performance.now() - start)

/** @type {Record<string, unknown>} */
let line
if (rejected !== undefined) {
  const { error } = rejected
  line = {
    outcome: 'threw',
    ms,
    peakRssKb: process.resourceUsage().maxRSS,
    message: (error instanceof Error ? error.message : String(error)).slice(0, MESSAGE_CHARS),
  }
} else {
  const failed = result.status === 'error'
  line = { outcome: failed ? `error:${result.error.code}` : result.status, format: result.format }
  if (result.inputFormat !== undefined) line.inputFormat = result.inputFormat
  line.ms = ms
  line.peakRssKb = process.resourceUsage().maxRSS
  line.chars = result.text.length
  line.blocks = result.blocks.length
  line.warnings = countWarnings(result.warnings)
  if (failed) line.message = String(result.error.message).slice(0, MESSAGE_CHARS)
}
process.stdout.write(`${JSON.stringify(line)}\n`)
