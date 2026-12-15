// @ts-check
// The process-level budget gate (Plan 15a): runs each enabled adversarial input that test/budget/dump.test.ts wrote
// into <folder> in its own process under a heap limit (512 MB for the default limits, 128 MB for EDGE_LIMITS), with
// scripts/budget-probe.mjs. An input passes when the process exits with 0, the last line of its stdout is JSON and
// that JSON matches the input's expected result as test/budget/cases.ts's expectResult does. Writes one line per
// input (ok, FAIL or skip) and exits with 1 when one failed.
//
//   node scripts/budget-gate.mjs <folder>
import { spawnSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const USAGE = 'usage: node scripts/budget-gate.mjs <folder>'
const PROBE = fileURLToPath(new URL('./budget-probe.mjs', import.meta.url))
/** The heap limit of each preset, in MB. */
const HEAP_MB = { default: 512, edge: 128 }
/** How long one input may take, in ms. */
const TIMEOUT_MS = 300_000

/**
 * @typedef {{ status: 'ok' | 'partial' | 'empty', truncatedAt?: string } | { code: 'LIMIT_EXCEEDED', limit: string, part?: string }} Expected
 * @typedef {{ file: string, preset: 'default' | 'edge', name: string, enabled: boolean, expect: Expected }} Entry
 * @typedef {{ status: string, code: string | null, limit: string | null, part: string | null, ms: number, rssGrowthMiB: number }} Probe
 */

/**
 * Whether the probe's line matches `expected`: the code, the limit and (when expected) the part of a failure, or the
 * status of a success and the limit of its OUTPUT_TRUNCATED warning (none when none is expected).
 *
 * @param {Probe} probe
 * @param {Expected} expected
 * @returns {boolean}
 */
function matches(probe, expected) {
  if ('code' in expected)
    return (
      probe.status === 'error' &&
      probe.code === expected.code &&
      probe.limit === expected.limit &&
      (expected.part === undefined || probe.part === expected.part)
    )
  return probe.status === expected.status && (probe.limit ?? undefined) === expected.truncatedAt
}

/**
 * The JSON of the last line of `stdout`, or undefined when it is not JSON.
 *
 * @param {string} stdout
 * @returns {Probe | undefined}
 */
function lastLine(stdout) {
  const line = stdout.trimEnd().split('\n').at(-1)
  if (line === undefined || line === '') return undefined
  try {
    return JSON.parse(line)
  } catch {
    return undefined
  }
}

const [folder, ...rest] = process.argv.slice(2)
if (folder === undefined || rest.length > 0) throw new Error(USAGE)

/** @type {Entry[]} */
const entries = JSON.parse(readFileSync(join(folder, 'cases.json'), 'utf8'))
let failed = 0
for (const e of entries) {
  if (!e.enabled) {
    console.log(`skip ${e.name} ${e.preset}`)
    continue
  }
  const run = spawnSync(
    process.execPath,
    [`--max-old-space-size=${HEAP_MB[e.preset]}`, PROBE, join(folder, e.file), e.preset],
    {
      encoding: 'utf8',
      timeout: TIMEOUT_MS,
    },
  )
  const probe = lastLine(run.stdout ?? '')
  const passed = run.status === 0 && probe !== undefined && matches(probe, e.expect)
  if (!passed) failed++
  const status = probe === undefined ? '-' : probe.status === 'error' ? `${probe.code}/${probe.limit}` : probe.status
  const exit = run.status === 0 ? '' : ` exit=${run.status ?? run.signal}${run.error ? ` (${run.error.message})` : ''}`
  console.log(
    `${passed ? 'ok' : 'FAIL'} ${e.name} ${e.preset} ${status} ms=${probe?.ms ?? '-'} rssGrowthMiB=${probe?.rssGrowthMiB ?? '-'}${exit}`,
  )
  if (!passed && run.status !== 0)
    process.stderr.write(`${(run.stderr ?? '').trimEnd().split('\n').slice(-20).join('\n')}\n`)
}
process.exitCode = failed > 0 ? 1 : 0
