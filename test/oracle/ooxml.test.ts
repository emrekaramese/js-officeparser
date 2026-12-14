// Gated (JS_OFFICEPARSER_ORACLE=1, `pnpm test:oracle`): every OOXML fixture is re-saved by LibreOffice in its own
// format, and the native text must hold every word of the re-saved file's text, apart from the allowlist (roadmap §9.6).
import { readdirSync, readFileSync } from 'node:fs'
import { allowedWords, oracleGap, oracleSoffice } from '../helpers/oracle.ts'

const soffice = await oracleSoffice()
const REAL = new URL('../fixtures/real/', import.meta.url)
const files = readdirSync(REAL)
  .filter((f) => /\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|pptx|pptm|ppsx|ppsm|potx|potm)$/.test(f))
  .sort()

// POSIX only, like every test that starts a process.
describe.runIf(soffice !== undefined && process.platform !== 'win32')(
  'oracle: OOXML files re-saved by LibreOffice',
  () => {
    for (const f of files)
      it(f, { timeout: 180_000 }, async () => {
        const gap = await oracleGap(readFileSync(new URL(f, REAL)), f, soffice as string)
        expect(gap.filter((w) => !allowedWords(f).includes(w))).toEqual([])
      })
  },
)
