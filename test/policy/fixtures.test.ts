import { createHash } from 'node:crypto'
import { readdirSync, readFileSync } from 'node:fs'
import { strFromU8, unzipSync } from 'fflate'

const SOURCES = readFileSync('test/fixtures/SOURCES.md', 'utf8')
const REAL = 'test/fixtures/real'
const rows = new Map(
  [...SOURCES.matchAll(/^\| `([^`]+)` \|(.*)$/gm)].map(([, file, rest]) => [file as string, rest as string] as const),
)

it('lists every real file in SOURCES.md with its SHA-256', () => {
  for (const f of readdirSync(REAL)) {
    const sha = createHash('sha256')
      .update(readFileSync(`${REAL}/${f}`))
      .digest('hex')
    expect(rows.get(f), f).toContain(`\`${sha}\``)
  }
})
// Every zip-based format gen-fixtures writes: OOXML (templates and macro-enabled files too) and ODF.
const ZIPPED = /\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|pptx|pptm|ppsx|potx|odt|ott|ods|ots|odp|otp)$/
it('D25: files LibreOffice generated carry the en-US locale, never a Turkish region', () => {
  const generated = [...rows].filter(([f, rest]) => rest.includes('Generated locally by LibreOffice') && ZIPPED.test(f))
  expect(generated.length).toBeGreaterThan(0)
  for (const [f] of generated) {
    const parts = unzipSync(readFileSync(`${REAL}/${f}`))
    for (const [name, data] of Object.entries(parts))
      if (name.endsWith('.xml')) expect(strFromU8(data), `${f}:${name}`).not.toMatch(/en-TR|fo:country="TR"/)
    const meta = parts['docProps/core.xml'] ?? parts['meta.xml']
    const language = meta && /<dc:language>([^<]*)<\/dc:language>/.exec(strFromU8(meta))?.[1]
    if (language !== undefined) expect(language, f).toBe('en-US')
  }
})
it('regenerated templates and macro-enabled workbooks keep their content types', () => {
  const MAIN: Record<string, string> = {
    dotx: 'wordprocessingml.template.main+xml',
    xltx: 'spreadsheetml.template.main+xml',
    xlsm: 'ms-excel.sheet.macroEnabled.main+xml',
  }
  for (const f of readdirSync(REAL)) {
    const main = MAIN[f.slice(f.lastIndexOf('.') + 1)]
    if (main !== undefined)
      expect(strFromU8(unzipSync(readFileSync(`${REAL}/${f}`))['[Content_Types].xml'] as Uint8Array), f).toContain(main)
  }
})
it('pins line endings, so that the hashes hold on every machine (TEST-16)', () => {
  const lines = readFileSync('.gitattributes', 'utf8').split('\n')
  for (const line of [
    '* text=auto eol=lf',
    'test/fixtures/real/** -text',
    'test/fixtures/src/** text eol=lf',
    'test/e2e/__snapshots__/** text eol=lf',
    'test/corpus/*.json text eol=lf',
  ])
    expect(lines).toContain(line)
})
