// The examples and tables of docs/ that can be checked are run or compared against the code, so a page that goes stale
// fails here.
import { readFileSync } from 'node:fs'
import { inflateSync } from 'fflate'
import { DEFAULT_LIMITS, EDGE_LIMITS, SECURITY_LIMIT_KEYS } from '../../src/api/limits.ts'
import { DEFAULT_TABLE_TEXT } from '../../src/api/options.ts'
import { runCli } from '../../src/cli/run.ts'
import { NATURAL_TARGET } from '../../src/core/run.ts'
import { classifyNumFmt, numberCell, patternBudget } from '../../src/formats/sheet/numfmt.ts'
import type { ExtractOptions, ExtractResult } from '../../src/index.ts'
import { detectFormat, extract } from '../../src/index.ts'
import { resolveLibreOfficeOptions } from '../../src/libreoffice/options.ts'
import { asSuccess, enc, minimalDocx } from '../helpers/common.ts'
import { codeBlock, section, tableRows } from '../helpers/markdown.ts'
import { buildFiles, shape } from '../helpers/pptx.ts'
import { rawZip } from '../helpers/raw-zip.ts'
import { buildXlsx, xdr } from '../helpers/xlsx.ts'

const DOCS = new URL('../../docs/', import.meta.url)
const page = (name: string): string => readFileSync(new URL(`${name}.md`, DOCS), 'utf8')

/**
 * The fflate recipe of docs/environments.md for runtimes without DecompressionStream: the function its example passes
 * as `inflateRaw`, evaluated as written, with fflate's inflateSync in scope.
 */
function recipeInflateRaw(): NonNullable<ExtractOptions['inflateRaw']> {
  const code = codeBlock(section(page('environments'), 'Runtimes without DecompressionStream: `inflateRaw`'), 'js')
  expect(code).toContain("import { inflateSync } from 'fflate'")
  const expression = code.match(/^\s*inflateRaw: (.+),$/m)?.[1]
  if (expression === undefined) throw new Error('the recipe passes no inflateRaw')
  return new Function('inflateSync', `return (${expression})`)(inflateSync)
}

const SLIDE = 'ppt/slides/slide1.xml'

/** `result` without its warning messages, which word the same size problem differently on the two paths. */
function outcome(result: ExtractResult) {
  return { ...result, warnings: result.warnings.map(({ message: _, ...warning }) => warning) }
}

/**
 * A one-slide "Hello" deck, every part deflated, whose slide part inflates to `extra` more bytes than its headers
 * declare (a trailing XML comment), or fewer when `extra` is negative (the declared size is larger).
 */
function deckWithSlideSizeOff(extra: number): Uint8Array {
  const files = buildFiles({ slides: [{ shapes: shape.textBox(['Hello']) }] })
  const entries = Object.entries(files).map(([name, content]) => {
    const data = typeof content === 'string' ? enc(content) : content
    if (name !== SLIDE || extra === 0) return { name, data, method: 8 }
    if (extra < 0) return { name, data, method: 8, declaredSize: data.length - extra }
    const padded = enc(`${new TextDecoder().decode(data)}<!--${'z'.repeat(extra - 7)}-->`)
    return { name, data: padded, method: 8, declaredSize: data.length }
  })
  return rawZip(entries)
}

describe('docs/environments.md: the fflate inflateRaw recipe', () => {
  it('reads a sound deck as DecompressionStream does', async () => {
    const deck = deckWithSlideSizeOff(0)
    const viaStream = asSuccess(await extract(deck))
    expect(viaStream).toMatchObject({ status: 'ok', text: 'Hello' })
    expect(await extract(deck, { inflateRaw: recipeInflateRaw() })).toEqual(viaStream)
  })

  it.each([
    ['longer', 500],
    ['shorter', -1],
  ])('marks a part that inflates %s than its declared size corrupt, as DecompressionStream does', async (_, extra) => {
    const deck = deckWithSlideSizeOff(extra)
    const viaStream = asSuccess(await extract(deck))
    expect(viaStream.status).toBe('partial')
    expect(viaStream.warnings).toEqual([expect.objectContaining({ code: 'PART_SKIPPED', part: SLIDE })])
    expect(outcome(await extract(deck, { inflateRaw: recipeInflateRaw() }))).toEqual(outcome(viaStream))
  })
})

it('gives the result of the example workbook as extract returns it, and what include.hidden adds', async () => {
  const json = page('result')
    .match(/^```json\n[\s\S]*?^```$/gm)
    ?.find((block) => block.includes('"format": "xlsx"'))
  if (json === undefined) throw new Error('no XLSX example in docs/result.md')
  const core =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties ' +
    'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Q3 sales</dc:title><dc:creator>Jane Doe</dc:creator>' +
    '</cp:coreProperties>'
  // Styles: 1 is a date (numFmtId 14), 2 a percentage (numFmtId 9).
  const workbook = buildXlsx({
    core,
    styles: { xfs: [0, 14, 9] },
    sheets: [
      {
        name: 'Sales',
        cols: [{ min: 3, max: 3, hidden: '1' }],
        rows: [
          ['Region', 'Revenue', 'Owner', 'Updated', 'Share'],
          ['North', 1250.5, 'Ana', { v: '45306', s: 1 }, { v: '0.56', s: 2 }],
          { r: 4, cells: ['South', 980, 'Ben', { v: '45337', s: 1 }, { v: '0.44', s: 2 }] },
        ],
        drawing: xdr.textBox(['Figures in EUR']),
      },
      { name: 'Draft', state: 'hidden', rows: [['wip']] },
    ],
  })
  expect(await extract(workbook)).toEqual(JSON.parse(json.slice('```json\n'.length, -'```'.length)))
  const all = asSuccess(await extract(workbook, { include: { hidden: true } }))
  expect(all.blocks[1]).toMatchObject({ columnNumbers: [1, 2, 3, 4, 5], hiddenColumns: [3], hiddenRows: [] })
  expect(all.blocks.slice(3).map((b) => [b.kind, b.source])).toEqual([
    ['heading', expect.objectContaining({ sheet: 'Draft', hidden: true, part: 'sheet-name' })],
    ['table', expect.objectContaining({ sheet: 'Draft', hidden: true, part: 'table' })],
  ])
})

it('docs/tables.md shows the same table in each table text format as extract writes it', async () => {
  const workbook = buildXlsx({
    sheets: [
      {
        name: 'Sales',
        rows: [
          ['Region', 'Note', 'Revenue'],
          ['North', 'a | b', 1250.5],
          ['South', 'x, y', 980],
        ],
      },
    ],
  })
  const tables = page('tables')
  for (const tableText of ['tab', 'pipe', 'csv'] as const) {
    const shown = codeBlock(tables.slice(tables.indexOf(`### ${tableText}\n`)), 'text')
    expect(shown, tableText).toBe(`${asSuccess(await extract(workbook, { tableText })).text}\n`)
  }
})

it('docs/tables.md shows each number as its format code writes it', () => {
  const rows = tableRows(section(page('tables'), 'Numbers'))
  expect(rows.length).toBeGreaterThanOrEqual(9)
  for (const [code = '', n = '', text = ''] of rows)
    expect(numberCell(Number(n), classifyNumFmt(164, code.slice(1, -1), patternBudget()), false).display, code).toBe(
      text.slice(1, -1),
    )
})

it('the options table of the README gives the default of tableText', () => {
  const readme = readFileSync(new URL('../../README.md', import.meta.url), 'utf8')
  const row = tableRows(readme.slice(readme.indexOf('### Options'))).find(([option]) => option === '`tableText`')
  expect(row?.[1]).toBe(`\`'${DEFAULT_TABLE_TEXT}'\``)
})

it('gives the synopsis of --help, with a row for each of its options', async () => {
  let help = ''
  const fail = async (): Promise<never> => {
    throw new Error('not read for --help')
  }
  const stdout = (s: string) => {
    help += s
  }
  const io = { stdout, stderr: () => {}, readFile: fail, readStdin: fail, readVersion: fail }
  expect(await runCli(['--help'], io)).toBe(0)
  const synopsis = help.split('\n', 2).map((l) => l.replace(/^(Usage: | {7})/, ''))
  const cli = page('cli')
  expect(codeBlock(cli, 'text')).toBe(`${synopsis.join('\n')}\n`)
  const options = synopsis[0]?.match(/--[a-z-]+(?:=error|\[=path\])?/g) ?? []
  expect(options).toContain('--no-footnotes')
  expect(options).toContain('--libreoffice[=path]')
  // `[=path]` must match itself, not a character class.
  const literal = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  for (const option of options) expect(cli).toMatch(new RegExp(`^\\| \`${literal(option)}\` +\\| `, 'm'))
})

describe('docs/libreoffice.md', () => {
  it('documents exactly the options of LibreOfficeOptions', () => {
    const names = [...page('libreoffice').matchAll(/^\| `(\w+)` +\|/gm)].map((m) => m[1])
    expect(names).toEqual(Object.keys(resolveLibreOfficeOptions(undefined)))
  })
  it('imports the converter from js-officeparser/libreoffice in its example', () => {
    const code = codeBlock(page('libreoffice'), 'js')
    expect(code).toContain("import { libreOffice } from 'js-officeparser/libreoffice'")
    // `.*`, not `[^)]*`: the example's first argument, await readFile('report.doc'), holds parentheses.
    expect(code).toMatch(/extract\(.*, \{ convert \}\)/)
  })
})

it('the limits table gives the values of DEFAULT_LIMITS and EDGE_LIMITS', () => {
  const rows = tableRows(page('limits'))
  const shown = (key: string, n: number): string =>
    key.endsWith('Bytes') ? `${n / (1024 * 1024)} MiB` : n.toLocaleString('en-US').replaceAll(',', ' ')
  for (const key of Object.keys(DEFAULT_LIMITS) as Array<keyof typeof DEFAULT_LIMITS>) {
    const row = rows.find(([limit]) => limit?.startsWith(`\`${key}\``))
    expect(row?.slice(-2), key).toEqual([shown(key, DEFAULT_LIMITS[key]), shown(key, EDGE_LIMITS[key])])
  }
})

it('the limits table has one row for each limit, with its kind', () => {
  const rows = tableRows(page('limits'))
  const keys = rows.map(([limit]) => limit?.match(/^`(\w+)`/)?.[1])
  expect([...keys].sort()).toEqual(Object.keys(DEFAULT_LIMITS).sort())
  const security: readonly string[] = SECURITY_LIMIT_KEYS
  for (const [i, key] of keys.entries())
    expect(rows[i]?.[1], key).toBe(security.includes(key ?? '') ? 'security' : 'output')
})

it('the convert hook takes the formats of NATURAL_TARGET, each to its target', () => {
  const when = page('convert')
    .match(/^- \*\*When it is called\.\*\*([\s\S]*?)\n- /m)?.[1]
    ?.replace(/\s+/g, ' ')
  const listed = [...(when?.match(/convertible \(([^)]*)\)/)?.[1] ?? '').matchAll(/`(\w+)`/g)].map((m) => m[1])
  expect(listed).toEqual(Object.keys(NATURAL_TARGET))
  const targets = [...(when ?? '').matchAll(/\b([a-z]+(?:\/[a-z]+)*) → ([a-z]+)\b/g)].flatMap(([, from = '', to]) =>
    from.split('/').map((f) => [f, to]),
  )
  expect(Object.fromEntries(targets)).toEqual(NATURAL_TARGET)
})

it('the install line of docs/libreoffice.md is the one CI runs before the oracle', () => {
  const shown = codeBlock(section(page('libreoffice'), 'Speed and concurrency'), 'sh').match(/libreoffice-[\w-]+/g)
  const ci = readFileSync('.github/workflows/ci.yml', 'utf8')
    .split(/^ {2}(?=\S)/m)
    .find((s) => s.includes('pnpm test:oracle'))
  expect(shown?.length).toBeGreaterThan(0)
  expect(ci?.match(/apt-get install[^\n]*/)?.[0].match(/libreoffice-[\w-]+/g)).toEqual(shown)
})

it('the PDF recipe sends a PDF to the engine it is given and everything else to extract', async () => {
  const code = codeBlock(page('pdf'), 'js')
  expect(code).toContain("import { detectFormat, extract } from 'js-officeparser'")
  const body = code.replace(/^import .*$/m, '').replace('export async function', 'async function')
  const textOf = new Function('detectFormat', 'extract', `${body}\nreturn textOf`)(detectFormat, extract) as (
    bytes: Uint8Array,
    pdfText: (bytes: Uint8Array) => Promise<string>,
  ) => Promise<string>
  const engine = vi.fn(async () => 'pdf text')
  expect(await textOf(enc('%PDF-1.4\n'), engine)).toBe('pdf text')
  expect(await textOf(minimalDocx(), engine)).toBe(asSuccess(await extract(minimalDocx())).text)
  expect(engine).toHaveBeenCalledTimes(1)
  await expect(textOf(enc('not a document'), engine)).rejects.toThrow(/^UNSUPPORTED_FORMAT: /)
})
