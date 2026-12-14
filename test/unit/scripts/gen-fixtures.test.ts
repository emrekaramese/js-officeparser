import { existsSync } from 'node:fs'
import { extname } from 'node:path'
import { sofficeVersion, TABLE, updateSourcesRow } from '../../../scripts/gen-fixtures.mjs'

it('converts every source under test/fixtures/src to a same-named target, once per extension', () => {
  for (const { source, target } of TABLE) {
    expect(existsSync(new URL(`../../fixtures/src/${source}`, import.meta.url)), source).toBe(true)
    expect(target.slice(0, -extname(target).length)).toBe(source.slice(0, -extname(source).length))
  }
  expect(new Set(TABLE.map((r) => r.target)).size).toBe(TABLE.length)
})
it('picks the filter that matches each target: templates, macro-enabled and AutoPlay files', () => {
  for (const r of TABLE)
    if (/\.(dotx|xltx|potx|ott|ots|otp|dot|xlt|pot)$/.test(r.target))
      expect(r.filter, r.target).toMatch(/Template|Vorlage|_template/)
  for (const r of TABLE.filter((r) => r.target.endsWith('.xlsm'))) expect(r.filter).toBe('Calc MS Excel 2007 VBA XML')
  for (const r of TABLE.filter((r) => r.target.endsWith('.pps'))) expect(r.filter).toBe('MS PowerPoint 97 AutoPlay')
})
it('rewrites the SHA-256 and the LibreOffice version of a file row, and fails on a missing row', () => {
  const old = 'a'.repeat(64)
  const md = `| \`x.doc\` | Generated locally by LibreOffice 7.0.1 from \`src/x.fodt\` | MIT | \`${old}\` | covers |\n`
  const sha = 'b'.repeat(64)
  expect(updateSourcesRow(md, 'x.doc', sha, '26.8.2.2')).toBe(
    `| \`x.doc\` | Generated locally by LibreOffice 26.8.2.2 from \`src/x.fodt\` | MIT | \`${sha}\` | covers |\n`,
  )
  expect(() => updateSourcesRow(md, 'y.doc', sha)).toThrow('SOURCES.md has no row for y.doc')
  // The three-column "Other files" rows of the sources.
  const other = `| \`src/x.fodt\` | The hand-written source | \`${old}\` |\n`
  expect(updateSourcesRow(other, 'src/x.fodt', sha)).toBe(`| \`src/x.fodt\` | The hand-written source | \`${sha}\` |\n`)
})
it('reads the version from soffice --version', () => {
  expect(sofficeVersion('LibreOffice 26.8.2.2 7f3a1b (X86_64)\n')).toBe('26.8.2.2')
})
