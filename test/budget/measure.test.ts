// Measures every case of both lists, whatever DONE says, and asserts nothing: one line per case in the file
// JS_OFFICEPARSER_MEASURE_OUT (default .tmp/budget-measure.txt). Runs only with JS_OFFICEPARSER_MEASURE=1
// (pnpm budget:measure).
import { appendFileSync, mkdirSync, writeFileSync } from 'node:fs'
import { dirname } from 'node:path'
import { EDGE_LIMITS } from '../../src/api/limits.ts'
import type { ExtractResult } from '../../src/api/types.ts'
import { memoryOf, timingOf } from '../helpers/budget.ts'
import { MiB } from '../helpers/heap.ts'
import { type Case, DEFAULT_CASES, EDGE_CASES, type Preset } from './cases.ts'

const out = process.env.JS_OFFICEPARSER_MEASURE_OUT ?? '.tmp/budget-measure.txt'

/** The status of a success, or the code and the limit of a failure. */
const statusOf = (r: ExtractResult): string =>
  r.status !== 'error' ? r.status : r.error.limit === undefined ? r.error.code : `${r.error.code}/${r.error.limit}`

const LISTS: ReadonlyArray<readonly [Preset, readonly Case[]]> = [
  ['default', DEFAULT_CASES],
  ['edge', EDGE_CASES],
]

describe.skipIf(process.env.JS_OFFICEPARSER_MEASURE !== '1')('budget measures', () => {
  beforeAll(() => {
    mkdirSync(dirname(out), { recursive: true })
    writeFileSync(out, '')
  })
  for (const [preset, cases] of LISTS)
    for (const c of cases)
      it(`${preset} ${c.name}`, async () => {
        const bytes = c.build()
        const options = preset === 'edge' ? { limits: EDGE_LIMITS } : {}
        const m = await memoryOf(bytes, options)
        const t = await timingOf(bytes, options, c.signal !== false)
        const line =
          `${preset} ${c.name} status=${statusOf(t.r)} ms=${Math.round(t.ms)} msPerMiB=${Math.round(t.ms / c.mib)} ` +
          `heldMiB=${Math.round(m.held / MiB)} peakMiB=${Math.round(m.peak / MiB)} gapMs=${Math.round(t.maxGapMs)}`
        appendFileSync(out, `${line}\n`)
      })
})
