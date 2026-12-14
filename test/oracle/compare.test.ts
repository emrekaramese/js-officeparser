// Gated (JS_OFFICEPARSER_ORACLE=1, `pnpm test:oracle`) and only with a built dist/: scripts/corpus-compare.mjs end to
// end, with the real readers, on the real-file fixtures.
import { spawnSync } from 'node:child_process'
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { scratchDir } from '../helpers/libreoffice.ts'
import { oracleSoffice } from '../helpers/oracle.ts'

const soffice = await oracleSoffice()
const built = existsSync('dist/index.js') && existsSync('dist/libreoffice.js')
// In CI a missing build must not skip the test silently, as a missing LibreOffice does not.
if (soffice !== undefined && !built && process.env.CI === 'true')
  throw new Error('JS_OFFICEPARSER_ORACLE=1 in CI, but dist/ is not built')

describe.runIf(soffice !== undefined && built && process.platform !== 'win32')(
  'corpus comparison with the real readers',
  () => {
    it('finds no word that both LibreOffice lines have and the package lacks, in the real-file fixtures', {
      timeout: 600_000,
    }, () => {
      const out = join(scratchDir(), 'compare.json')
      const args = [
        'scripts/corpus-compare.mjs',
        '--dir',
        'test/fixtures/real',
        '--ext',
        'docx,dotx,xlsx,xlsm,xltx,xlsb,pptx',
        '--out',
        out,
      ]
      const r = spawnSync(process.execPath, args, {
        encoding: 'utf8',
        env: { ...process.env, JS_OFFICEPARSER_SOFFICE: soffice as string },
      })
      expect(r.status, r.stdout + r.stderr).toBe(0)
      const { summary, files } = JSON.parse(readFileSync(out, 'utf8'))
      // The numbers depend on the LibreOffice version: a failure shows what this one read.
      const seen = JSON.stringify({ readers: summary.readers, top: summary.top })
      expect(summary.files, seen).toBe(21)
      expect([summary.readers['lo-bridge'].ok, summary.readers['lo-direct'].ok], seen).toEqual([21, 12])
      expect(summary.agreedMissing, seen).toBe(0)
      expect(summary.readers['lo-bridge'].missing, seen).toBeLessThanOrEqual(1)
      expect(summary.readers['lo-direct'].missing, seen).toBeLessThanOrEqual(1)
      expect(files['present1.pptx'].readers['lo-direct'].status).toBe('unsupported')
    })
  },
)
