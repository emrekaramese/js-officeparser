// Writes every case of both lists into the folder JS_OFFICEPARSER_DUMP as <preset>-<name>.bin, with cases.json, the
// list scripts/budget-gate.mjs reads: [{ file, preset, name, enabled, expect }]. Runs only when the variable is set
// (pnpm budget:gate).
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { type Case, DEFAULT_CASES, DONE, EDGE_CASES, type Expected, type Preset } from './cases.ts'

const dir = process.env.JS_OFFICEPARSER_DUMP

const LISTS: ReadonlyArray<readonly [Preset, readonly Case[]]> = [
  ['default', DEFAULT_CASES],
  ['edge', EDGE_CASES],
]

describe.skipIf(dir === undefined)('budget dump', () => {
  const folder = dir as string
  const written: Array<{ file: string; preset: Preset; name: string; enabled: boolean; expect: Expected }> = []
  beforeAll(() => {
    mkdirSync(folder, { recursive: true })
  })
  for (const [preset, cases] of LISTS)
    for (const c of cases)
      it(`${preset} ${c.name}`, () => {
        const file = `${preset}-${c.name}.bin`
        writeFileSync(join(folder, file), c.build())
        written.push({ file, preset, name: c.name, enabled: c.task <= DONE, expect: c.expect })
      })
  it('cases.json', () => {
    writeFileSync(join(folder, 'cases.json'), `${JSON.stringify(written, null, 2)}\n`)
  })
})
