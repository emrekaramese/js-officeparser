// Gated (JS_OFFICEPARSER_ORACLE=1, `pnpm test:oracle`): the second line of the oracle (roadmap v2 §7.3). The native
// text of every Writer and Calc fixture must hold every word of LibreOffice's own text or CSV export of the file, once
// the known differences of that export are taken out (scripts/words.mjs) and apart from direct-allowlist.json.
import { spawnSync } from 'node:child_process'
import { readdirSync, readFileSync } from 'node:fs'
import { zipSync } from 'fflate'
import { familyOf, loDirectText, trackedDeletions } from '../../scripts/lo-export.mjs'
import { directGap, without } from '../../scripts/words.mjs'
import { extract } from '../../src/index.ts'
import { asSuccess, enc } from '../helpers/common.ts'
import { docxFiles, w } from '../helpers/docx.ts'
import { scratchDir } from '../helpers/libreoffice.ts'
import { oracleSoffice } from '../helpers/oracle.ts'

const soffice = await oracleSoffice()

/**
 * A DOCX that LibreOffice opens. buildDocx's streamed ZIP flags a data descriptor in each local header but not in the
 * central directory, and LibreOffice refuses such a package ("source file could not be loaded") before it reaches the
 * body; zipSync writes the two headers alike.
 */
const openableDocx = (body: string): Uint8Array =>
  zipSync(
    Object.fromEntries(
      Object.entries(docxFiles({ body })).map(([name, value]) => [
        name,
        typeof value === 'string' ? enc(value) : value,
      ]),
    ),
  )
const REAL = new URL('../fixtures/real/', import.meta.url)
const ALLOWED = JSON.parse(readFileSync(new URL('direct-allowlist.json', import.meta.url), 'utf8')) as Record<
  string,
  { words: string[] }
>
const files = readdirSync(REAL)
  .filter((f) => /\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|xlsb)$/.test(f))
  .sort()

// POSIX only, like every test that starts a process.
describe.runIf(soffice !== undefined && process.platform !== 'win32')(
  "oracle: native text against LibreOffice's own export",
  () => {
    for (const f of files)
      it(f, { timeout: 180_000 }, async () => {
        const bytes = readFileSync(new URL(f, REAL))
        const extension = f.slice(f.lastIndexOf('.') + 1)
        const direct = await loDirectText(bytes, extension, { soffice: soffice as string })
        expect(direct.status).toBe('ok')
        const native = asSuccess(await extract(bytes, { include: { hidden: true } }))
        const gap = directGap(native.text, direct.text, {
          family: familyOf(extension) as 'writer' | 'calc',
          deleted: trackedDeletions(bytes),
        })
        expect(without(gap, ALLOWED[f]?.words ?? [])).toEqual([])
      })
    it('gives up on a document that ends with a table and leaves nothing behind', { timeout: 180_000 }, async () => {
      const t = scratchDir()
      const cell = (text: string): string => w.tc(w.para(text))
      const bytes = openableDocx(w.para('önce') + w.tbl(w.tr(cell('a') + cell('b')) + w.tr(cell('c') + cell('d')), 2))
      const r = await loDirectText(bytes, 'docx', { soffice: soffice as string, timeoutMs: 60_000, tempDir: t })
      // LibreOffice 26.2 writes its temporary file up to the size limit and dies; a version without that defect exports.
      expect(['failed', 'ok']).toContain(r.status)
      expect(readdirSync(t)).toEqual([])
      expect(spawnSync('pgrep', ['-f', t]).status).toBe(1) // no soffice from this folder is left
    })
  },
)
