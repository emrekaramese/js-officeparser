// Gated (JS_OFFICEPARSER_ORACLE=1, `pnpm test:oracle`): every XLSB fixture is read natively, and LibreOffice's own
// reading of it (converted to XLSX, then read by the native XLSX reader) must not hold a word the native text lacks,
// apart from the allowlist. XLSB is the one format here that LibreOffice reads but cannot write, so this is the check
// of the native binary reader against an independent implementation (roadmap §9.6).
import { readdirSync, readFileSync } from 'node:fs'
import { allowedWords, oracleGap, oracleSoffice } from '../helpers/oracle.ts'

const soffice = await oracleSoffice()
const REAL = new URL('../fixtures/real/', import.meta.url)
const files = readdirSync(REAL)
  .filter((f) => f.endsWith('.xlsb'))
  .sort()

// POSIX only, like every test that starts a process.
describe.runIf(soffice !== undefined && process.platform !== 'win32')(
  'oracle: XLSB read natively against LibreOffice',
  () => {
    for (const f of files)
      it(f, { timeout: 180_000 }, async () => {
        const gap = await oracleGap(readFileSync(new URL(f, REAL)), f, soffice as string)
        expect(gap.filter((w) => !allowedWords(f).includes(w))).toEqual([])
      })
  },
)
