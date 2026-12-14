// Real-world files (test/fixtures/SOURCES.md) through the root entry point with the default options. Each result is
// kept as a file snapshot under __snapshots__/, so a change in what a real file yields shows up as a reviewable diff.
import { readdirSync, readFileSync } from 'node:fs'
import { extract } from '../../src/index.ts'
import { asSuccess } from '../helpers/common.ts'

const REAL = new URL('../fixtures/real/', import.meta.url)
const files = readdirSync(REAL)
  .filter((f) => /\.(docx|docm|dotx|dotm|pptx|pptm|ppsx|ppsm|potx|potm|xlsx|xlsm|xltx|xltm|xlsb)$/.test(f))
  .sort()

for (const f of files)
  it(f, async () => {
    const r = asSuccess(await extract(readFileSync(new URL(f, REAL)))) // a failed result fails the test
    const snapshot = { status: r.status, text: r.text, blocks: r.blocks, warnings: r.warnings, hidden: r.hidden }
    await expect(JSON.stringify(snapshot, null, 2)).toMatchFileSnapshot(`__snapshots__/${f}.json`)
  })
