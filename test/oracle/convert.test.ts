// Gated (JS_OFFICEPARSER_ORACLE=1, `pnpm test:oracle`): the legacy and OpenDocument fixtures through a real LibreOffice
// conversion, and the negative cases of spec §11 that need one.
import { spawnSync } from 'node:child_process'
import { existsSync, mkdirSync, readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import type { HiddenSummary } from '../../src/api/types.ts'
import { detectFormat, extract } from '../../src/index.ts'
import { convertWithLibreOffice, libreOffice } from '../../src/libreoffice.ts'
import { cfb, fib } from '../helpers/cfb.ts'
import { asFailure, asSuccess, concat, enc } from '../helpers/common.ts'
import { scratchDir } from '../helpers/libreoffice.ts'
import { missingWords, oracleSoffice } from '../helpers/oracle.ts'

const soffice = await oracleSoffice()
const REAL = new URL('../fixtures/real/', import.meta.url)

/** The legacy-* fixtures whose extension is in `exts`, sorted. */
function fixtures(exts: readonly string[]): string[] {
  return readdirSync(REAL)
    .filter((f) => f.startsWith('legacy-') && exts.includes(f.slice(f.lastIndexOf('.') + 1)))
    .sort()
}

const MARKERS: Record<string, string> = {
  'legacy-word': 'Legacy Word Heading zebra quartz Çağrı ışık öğün şemsiye alpha beta gamma delta kiwi mango',
  'legacy-calc': 'Name Amount Apple 42 Banana 7.5',
  'legacy-impress': 'Legacy Impress Title Body lime plum',
}
// Spec §8.6: the hidden part of each fixture, its count, and a word only it holds.
const HIDDEN: Record<string, { summary: Partial<HiddenSummary>; word: string }> = {
  'legacy-word': { summary: { paragraphs: 1 }, word: 'walnut' },
  'legacy-calc': { summary: { sheets: 1 }, word: 'pecan' },
  'legacy-impress': { summary: { slides: 1 }, word: 'fig' },
}
const TITLE: Record<string, string> = {
  'legacy-word': 'Legacy Word fixture',
  'legacy-calc': 'Legacy Calc fixture',
  'legacy-impress': 'Legacy Impress fixture',
}
const HOOK = ['doc', 'dot', 'rtf', 'odt', 'xls', 'xlt', 'ods', 'ppt', 'pps', 'pot', 'odp'] // the hook sees these
// .ott/.ots/.otp are detected as 'zip' until native ODF lands (roadmap §2: 2.8.0 for ODT/ODS, 2.9.0 for ODP);
// they are converted here by calling convertWithLibreOffice directly
const TWO_STEP = ['ott', 'ots', 'otp']

// POSIX only, like every test that starts a process.
describe.runIf(soffice !== undefined && process.platform !== 'win32')(
  'oracle: legacy and OpenDocument files through LibreOffice',
  () => {
    const convert = libreOffice({ path: soffice as string })
    for (const f of fixtures(HOOK))
      it(`${f} through the convert hook, hidden content left out until asked for`, { timeout: 360_000 }, async () => {
        const base = f.replace(/\.\w+$/, '')
        const bytes = readFileSync(new URL(f, REAL))
        const r = asSuccess(await extract(bytes, { convert }))
        expect(r.conversion?.from).toBe(await detectFormat(bytes))
        expect(missingWords(r.text, MARKERS[base] as string)).toEqual([])
        expect(r.metadata.title).toBe(TITLE[base])
        const { summary, word } = HIDDEN[base] as (typeof HIDDEN)[string]
        expect(r.hidden).toMatchObject({ found: true, ...summary })
        expect(missingWords(r.text, word)).toEqual([word])
        expect(
          missingWords(asSuccess(await extract(bytes, { convert, include: { hidden: true } })).text, word),
        ).toEqual([])
      })
    for (const f of fixtures(TWO_STEP))
      it(`${f} in two steps with convertWithLibreOffice`, { timeout: 180_000 }, async () => {
        const bytes = readFileSync(new URL(f, REAL))
        expect(asFailure(await extract(bytes, { convert })).error.code).toBe('UNSUPPORTED_FORMAT')
        const to = f.endsWith('ott') ? 'docx' : f.endsWith('ots') ? 'xlsx' : 'pptx'
        const r = asSuccess(
          await extract(await convertWithLibreOffice(bytes, { path: soffice as string, to, extension: f.slice(-3) })),
        )
        expect(missingWords(r.text, MARKERS[f.replace(/\.\w+$/, '')] as string)).toEqual([])
      })
    it('the two-step recipe reads files the hook never sees: a CSV file and an HTML table named .xls', {
      timeout: 180_000,
    }, async () => {
      const csv = enc('Name,Amount\nApple,42\nBanana,7.5\n')
      const html = enc(
        '<html><body><table><tr><td>Name</td><td>Amount</td></tr><tr><td>Apple</td><td>42</td></tr></table></body></html>',
      )
      for (const [bytes, extension, words] of [
        [csv, 'csv', 'Name Amount Apple 42 Banana 7.5'],
        [html, 'xls', 'Name Amount Apple 42'],
      ] as const) {
        expect(asFailure(await extract(bytes, { convert })).error.code).toBe('UNSUPPORTED_FORMAT')
        const xlsx = await convertWithLibreOffice(bytes, { path: soffice as string, to: 'xlsx', extension })
        expect(missingWords(asSuccess(await extract(xlsx)).text, words)).toEqual([])
      }
    })
    // Developer decision: empty, not CONVERSION_FAILED. The hook's first filter, MS Word 97, accepts the stream, writes a
    // DOCX with one empty paragraph and exits 0, as it does for a genuinely blank .doc; the two cannot be told apart.
    // Spec §11's intent holds: no garbage text reaches the caller.
    it('a DOC whose WordDocument stream is garbage never gives text (spec §11: empty, not garbage)', {
      timeout: 180_000,
    }, async () => {
      const garbage = Uint8Array.from({ length: 6000 }, (_, i) => (i * 7919) & 0xff)
      const r = await extract(cfb({ WordDocument: concat(fib(false), garbage) }), { convert })
      expect(r.status).toBe('empty')
      expect(r.text).toBe('')
    })
    it('a DOC cut in half never gives an ok result (spec §11)', { timeout: 180_000 }, async () => {
      const doc = readFileSync(new URL('legacy-word.doc', REAL))
      expect((await extract(doc.subarray(0, doc.length >> 1), { convert })).status).toBe('error')
    })
    it('converts in a tempDir with spaces and Turkish letters, and leaves nothing behind (Review Focus 3)', {
      timeout: 180_000,
    }, async () => {
      const t = join(scratchDir(), 'Çalışma Dosyaları ğüşöç')
      mkdirSync(t)
      const doc = readFileSync(new URL('legacy-word.doc', REAL))
      const docx = await convertWithLibreOffice(doc, {
        path: soffice as string,
        to: 'docx',
        extension: 'doc',
        tempDir: t,
      })
      expect(missingWords(asSuccess(await extract(docx)).text, MARKERS['legacy-word'] as string)).toEqual([])
      expect(readdirSync(t)).toEqual([])
      expect(spawnSync('pgrep', ['-f', t]).status).toBe(1) // no soffice.bin from this folder is left (Review Focus 2)
    })
    const xlsb = new URL('testVarious.xlsb', REAL)
    it.runIf(existsSync(xlsb))(
      'XLSB through the convert hook with convertFirst',
      {
        timeout: 180_000,
      },
      async () => {
        const r = asSuccess(await extract(readFileSync(xlsb), { convert, convertFirst: true }))
        expect(r.conversion).toEqual({ from: 'xlsb', to: 'xlsx' })
        expect(r.text.length).toBeGreaterThan(0)
      },
    )
  },
)
