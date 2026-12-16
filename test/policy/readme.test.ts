// Invariants of the README and of docs/. What a page shows is checked by running it (docs.test.ts), not by pinning
// its sentences.
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { resolveOptions } from '../../src/api/options.ts'
import { detectFormat, extract } from '../../src/index.ts'
import { codeBlock, section, tableRows } from '../helpers/markdown.ts'
import { buildXlsx } from '../helpers/xlsx.ts'

const DOCS = new URL('../../docs/', import.meta.url)
const README = readFileSync(new URL('../../README.md', import.meta.url), 'utf8')
const pkg = JSON.parse(readFileSync(new URL('../../package.json', import.meta.url), 'utf8'))
const pages = (): Array<[name: string, dir: URL, text: string]> => [
  ['README.md', new URL('../../', import.meta.url), README],
  ...readdirSync(DOCS)
    .filter((f) => f.endsWith('.md'))
    .map((f): [string, URL, string] => [`docs/${f}`, DOCS, readFileSync(new URL(f, DOCS), 'utf8')]),
]

/**
 * The one version of this package the docs may name (Plan 16 decision 23): the major version in the jsDelivr address
 * of the single-file build in docs/environments.md, which a page loads as it is. It changes with the major version.
 */
const PINNED_CDN = 'https://cdn.jsdelivr.net/npm/js-officeparser@2/dist/js-officeparser.min.js'
/** The page PINNED_CDN may stand in. */
const PINNED_PAGE = 'docs/environments.md'
/** PINNED_CDN as a whole address: not followed by more of one (`.map`, `?v=2`, `/x`). */
const PINNED_ALONE = new RegExp(`${PINNED_CDN.replaceAll('.', '\\.')}(?![\\w./?#%-])`)

it('the README and the docs speak in the present tense and promise no release', () => {
  const future =
    /\bplanned\b|\bbeing added\b|\bcoming (soon|in)\b|\bnot available yet\b|\bin a (future|later) release\b|\broadmap\b|\bwill\b|\bsoon\b|\bnot yet\b|\bupcoming\b|\bnext release\b/i
  // A version of this package (2.x.y or 3.x.y, not part of a longer number such as LibreOffice's 26.2.7.3), or a
  // sentence dated by one.
  const version = /(?<![\w.])[23]\.\d+\.\d+(?!\w|\.\d)|\b(?:in|since|from|until|as of|before|after) v?[23]\.\d+\b/i
  // A version of this package pinned after its name, in an address or an install command (@2, @2.6, @^2, @v3, @'^2',
  // @%5E2), or given to it in a package.json dependency: only PINNED_CDN, the whole address, may do that, and only on
  // PINNED_PAGE.
  const pinned = /(?<![\w-])js-officeparser@['"]?(?:%[0-9a-f]{2})*[v^~<>=]*\d|"js-officeparser"\s*:\s*"[^"]*\d/i
  const unpinned = (text: string): string => text.split(PINNED_ALONE).join('')
  expect(PINNED_CDN).toContain(`/js-officeparser@${String(pkg.version).split('.')[0]}/`)
  for (const [name, , text] of pages()) {
    expect(text, name).not.toMatch(future)
    // No sentence dates itself by a version of this package: the changelog does that.
    expect(text, name).not.toMatch(version)
    expect(name === PINNED_PAGE ? unpinned(text) : text, name).not.toMatch(pinned)
  }
  expect(pages().find(([name]) => name === PINNED_PAGE)?.[2]).toMatch(PINNED_ALONE)
  // The pin: the whole address passes, any other one is caught, and so is the address with more after it.
  expect(unpinned(`import { extract } from '${PINNED_CDN}'`)).not.toMatch(pinned)
  for (const said of [
    'https://cdn.jsdelivr.net/npm/js-officeparser@3/dist/js-officeparser.min.js',
    'https://cdn.jsdelivr.net/npm/js-officeparser@2/dist/index.js',
    'https://cdn.jsdelivr.net/npm/js-officeparser@2.6/dist/js-officeparser.min.js',
    'https://unpkg.com/js-officeparser@2/dist/js-officeparser.min.js',
    `${PINNED_CDN}.map`,
    `${PINNED_CDN}?v=2`,
    'npm install js-officeparser@^2',
    'npm install js-officeparser@v2',
    "npm install js-officeparser@'^2'",
    'npm install js-officeparser@"~2.6"',
    'https://cdn.jsdelivr.net/npm/js-officeparser@%5E2/dist/js-officeparser.min.js',
    '"dependencies": { "js-officeparser": "^2" }',
  ])
    expect(unpinned(said), said).toMatch(pinned)
  // Another package whose name ends the same is not this one.
  expect('npm install my-js-officeparser@1').not.toMatch(pinned)
  // The patterns themselves: what they catch, and the version numbers of other software they let through.
  for (const said of [
    'XLS files will be read natively.',
    'Not yet supported: XLS.',
    'Since 2.6.0, tables use tabs.',
    'Added in version 2.6.0.',
    'until 3.0',
  ])
    expect(future.test(said) || version.test(said), said).toBe(true)
  for (const said of ['LibreOffice 26.2.7.3', 'Word 2.0 files', 'Node.js 22.12 or later', 'officeparser 8.9.0'])
    expect(future.test(said) || version.test(said), said).toBe(false)
})

it('every #anchor of a link names a heading of the page it points to', () => {
  // GitHub's anchor for a heading: lower case, without punctuation, a hyphen for each space.
  const slug = (heading: string): string =>
    heading
      .trim()
      .toLowerCase()
      .replace(/[^\p{L}\p{N}\s_-]/gu, '')
      .replace(/\s/g, '-')
  const anchors = (text: string): Set<string> =>
    new Set([...text.replace(/^```[\s\S]*?^```$/gm, '').matchAll(/^#{1,6} (.+)$/gm)].map((m) => slug(m[1] ?? '')))
  let checked = 0
  for (const [name, dir, text] of pages()) {
    for (const [, link = '', anchor = ''] of text.matchAll(/\]\((?!https?:|mailto:)([^)#\s]*)#([^)\s]+)\)/g)) {
      const target = link === '' ? text : readFileSync(new URL(link, dir), 'utf8')
      expect(anchors(target).has(anchor), `${name} → ${link}#${anchor}`).toBe(true)
      checked++
    }
  }
  expect(checked).toBeGreaterThan(0)
  expect(slug('Runtimes without DecompressionStream: `inflateRaw`')).toBe(
    'runtimes-without-decompressionstream-inflateraw',
  )
})

it('links only to files the package ships', () => {
  expect(pkg.files).toEqual(expect.arrayContaining(['dist', 'docs', 'CHANGELOG.md', 'SECURITY.md']))
  for (const [name, dir, text] of pages()) {
    for (const [, link = ''] of text.matchAll(/\]\((?!https?:|#|mailto:)([^)#\s]+)(?:#[^)]*)?\)/g)) {
      const target = new URL(link, dir)
      expect(existsSync(target), `${name} → ${link}`).toBe(true)
      const path = target.pathname.slice(new URL('../../', import.meta.url).pathname.length)
      const shipped =
        ['README.md', 'LICENSE', 'package.json'].includes(path) ||
        (pkg.files as string[]).some((f) => path === f || path.startsWith(`${f}/`))
      expect(shipped, `${name} → ${link}`).toBe(true)
    }
  }
})

const real = (name: string): Uint8Array => readFileSync(new URL(`../fixtures/real/${name}`, import.meta.url))

it('stays a first screen: at most 300 lines, and LibreOffice is not named in the first 60', () => {
  const lines = README.split('\n')
  expect(lines.length).toBeLessThanOrEqual(300)
  expect(lines.slice(0, 60).join('\n')).not.toMatch(/libreoffice/i)
})
it('the first example prints what the README shows', async () => {
  const workbook = buildXlsx({
    styles: { numFmts: [[164, '#,##0.00" EUR"']], xfs: [0, 164, 9] },
    sheets: [
      {
        name: 'Sales',
        rows: [
          ['Region', 'Revenue', 'Share'],
          ['North', { v: '1250.5', s: 1 }, { v: '0.56', s: 2 }],
          ['South', { v: '980', s: 1 }, { v: '0.44', s: 2 }],
        ],
      },
    ],
  })
  const result = await extract(workbook)
  expect(codeBlock(README, 'text')).toBe(`${result.status}\n${result.text}\n`)
  expect(result.text).toBe('Sales\n\nRegion\tRevenue\tShare\nNorth\t1,250.50 EUR\t56%\nSouth\t980.00 EUR\t44%')
})
it('the table of what it reads says what extract does', async () => {
  const samples: Record<string, string> = {
    DOCX: 'sample.docx',
    DOTX: 'libreoffice-features.dotx',
    XLSX: 'libreoffice-features.xlsx',
    XLSM: 'libreoffice-features.xlsm',
    XLTX: 'libreoffice-features.xltx',
    XLSB: 'testVarious.xlsb',
    PPTX: 'sample.pptx',
    DOC: 'legacy-word.doc',
    XLS: 'legacy-calc.xls',
    PPT: 'legacy-impress.ppt',
    ODT: 'legacy-word.odt',
    ODS: 'legacy-calc.ods',
    ODP: 'legacy-impress.odp',
    RTF: 'legacy-word.rtf',
  }
  const rows = tableRows(section(README, 'What it reads'))
  const how = (name: string): string => rows.find(([files]) => files?.split(', ').includes(name))?.[1] ?? ''
  for (const [name, file] of Object.entries(samples)) {
    const result = await extract(real(file))
    if (result.status !== 'error') expect(how(name), name).toMatch(/^natively/)
    else {
      expect(result.error.code, name).toBe('UNSUPPORTED_FORMAT')
      expect(how(name), name).toMatch(/^through a converter/)
    }
  }
  expect(how('PDF')).toMatch(/^not read/)
  expect((await extract(new TextEncoder().encode('%PDF-1.4\n'))).status).toBe('error')
})
it('the table of format, inputFormat and detectFormat matches what they give', async () => {
  const rows = tableRows(section(README, 'The result'))
  for (const [name, file] of [
    ['DOCX', 'sample.docx'],
    ['DOTX', 'libreoffice-features.dotx'],
    ['XLSM', 'libreoffice-features.xlsm'],
    ['XLSB', 'testVarious.xlsb'],
    ['PPTX', 'sample.pptx'],
  ] as const) {
    const result = await extract(real(file))
    const row = rows.find(([files]) => files?.split(', ').includes(name))
    expect(row?.[1], name).toBe(`\`'${result.format}'\``)
    expect(row?.[2], name).toContain(`\`'${result.inputFormat}'\``)
    expect(row?.[3], name).toBe(`\`'${await detectFormat(real(file))}'\``)
  }
})
it('the options table has a row for every option', () => {
  // Whole names, each in its own code span: `convert` is not found inside `convertFirst`.
  const named = tableRows(section(README, 'Options')).flatMap(([option = '']) =>
    [...option.matchAll(/`([^`]+)`/g)].map((m) => m[1] as string),
  )
  const resolved = resolveOptions(undefined)
  const options = Object.keys(resolved).flatMap((key) =>
    key === 'include' ? Object.keys(resolved.include).map((sub) => `include.${sub}`) : [key],
  )
  for (const option of options) expect(named, option).toContain(option)
  for (const name of named) expect(options, name).toContain(name)
})
it('the size table lists every import of size-limit within its limit, and says how it is measured', () => {
  const install = section(README, 'Install and size')
  expect(install).toMatch(/minified and\s+gzipped/)
  expect(install).toMatch(/\b\d+(\.\d+)? kB unpacked,\s+in\s+\d+\s+files\b/)
  const rows = tableRows(install)
  for (const entry of pkg['size-limit'] as Array<{ path: string; limit: string }>) {
    if (entry.path === 'dist/cli.js') continue
    const name =
      entry.path === 'dist/index.js'
        ? 'js-officeparser'
        : entry.path === 'dist/js-officeparser.min.js'
          ? entry.path
          : `js-officeparser/${entry.path.slice('dist/'.length, -'.js'.length)}`
    const row = rows.find(([cell]) => cell === `\`${name}\``)
    expect(row, name).toBeDefined()
    expect(Number.parseFloat(row?.[1] ?? ''), name).toBeLessThanOrEqual(Number.parseFloat(entry.limit))
  }
})
it("the comparison is dated, names the other package's version and how an import is measured", () => {
  const compare = section(README, 'How it compares')
  expect(compare).toMatch(/Measured on \d{4}-\d{2}-\d{2}\s+against\s+officeparser\s+\d+\.\d+\.\d+\./)
  expect(compare).toMatch(/minified and\s+gzipped/)
  const rows = tableRows(compare)
  expect(rows.find(([label]) => label === 'Runtime dependencies')?.[1]).toBe(
    String(Object.keys(pkg.dependencies ?? {}).length),
  )
  // The Root import row is there when Bundlephobia answered.
  const root = rows.find(([label]) => label === 'Root import')
  if (root !== undefined)
    expect(root[1]).toBe(
      tableRows(section(README, 'Install and size')).find(([cell]) => cell === '`js-officeparser`')?.[1],
    )
  // The Node.js row is there when the other package states its engines.
  const node = rows.find(([label]) => label === 'Node.js')
  if (node !== undefined) expect(node[1]).toBe(`\`${pkg.engines.node}\``)
  // The installed size is the unpacked size that "Install and size" gives in kB, in MB.
  const unpacked = section(README, 'Install and size').match(/([\d,]+(?:\.\d+)?) kB unpacked/)?.[1] ?? ''
  expect(rows.find(([label]) => label === 'Installed size')?.[1]).toBe(
    `${(Number(unpacked.replaceAll(',', '')) / 1000).toFixed(1)} MB`,
  )
  expect(compare).toMatch(/differ in scope/)
})
