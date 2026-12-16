import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { longDocument, SAMPLE_FORMATS } from '../../helpers/samples.ts'

/** Set by pnpm smoke:workerd: the folder that scripts/workerd-smoke.mjs --long reads. */
const out = process.env.JS_OFFICEPARSER_LONG_OUT

it.skipIf(out === undefined)(
  'writes a long document of each sample format for the workerd smoke test',
  { timeout: 120_000 },
  async () => {
    const dir = out as string
    mkdirSync(dir, { recursive: true })
    // At least 400 ms in Node: in workerd only the scheduler's turns let a 10 ms timeout fire before the end.
    for (const f of SAMPLE_FORMATS) writeFileSync(join(dir, `${f}.bin`), await longDocument(f, 400))
  },
)
