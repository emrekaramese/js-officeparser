import { readFileSync } from 'node:fs'
import { inflateSync } from 'fflate'
import { runCli } from '../../src/cli/run.ts'
import { NATIVE_PLANNED, NATURAL_TARGET } from '../../src/core/run.ts'
import type { ExtractOptions, ExtractResult, ExtractSuccess, TableBlock } from '../../src/index.ts'
import { extract } from '../../src/index.ts'
import { resolveLibreOfficeOptions } from '../../src/libreoffice/options.ts'
import { asSuccess, enc } from '../helpers/common.ts'
import { buildFiles, shape } from '../helpers/pptx.ts'
import { rawZip } from '../helpers/raw-zip.ts'
import { buildXlsx, xdr } from '../helpers/xlsx.ts'

const README = readFileSync(new URL('../../README.md', import.meta.url), 'utf8')
const CHANGELOG = readFileSync(new URL('../../CHANGELOG.md', import.meta.url), 'utf8')
const TYPES = readFileSync(new URL('../../src/api/types.ts', import.meta.url), 'utf8')

/** The README section headed `heading`, up to the next `## ` heading. */
function section(heading: string): string {
  const found = README.split(/^## /m).find((s) => s.startsWith(`${heading}\n`))
  if (found === undefined) throw new Error(`no "## ${heading}" section`)
  return found
}

/** `s` with each run of whitespace as one space: prose is wrapped. */
const flat = (s: string): string => s.replace(/\s+/g, ' ')

/** The JSDoc comment right before `declaration` in src/api/types.ts, without the ` * ` that starts each line. */
function jsdoc(declaration: string): string {
  const at = TYPES.indexOf(declaration)
  const start = TYPES.lastIndexOf('/**', at)
  if (at < 0 || start < 0) throw new Error(`no JSDoc before ${declaration}`)
  return TYPES.slice(start, at).replace(/\n\s*\* ?/g, ' ')
}

/** The name of the convertible format `f` as a word: `XLS` is not part of `XLSX` or `XLSB`. */
const word = (f: string): RegExp => new RegExp(`\\b${f.toUpperCase()}\\b`)

/** The convertible formats `l` names, in the order of NATURAL_TARGET. */
const named = (l: string) => Object.keys(NATURAL_TARGET).filter((f) => word(f).test(l))

/** The convertible formats `l` names, in the order `l` first names them. */
const inOrder = (l: string) => named(l).sort((a, b) => l.search(word(a)) - l.search(word(b)))

/** The first ```js block of the README section headed `heading`. */
function codeBlock(heading: string): string {
  const block = section(heading).match(/^```js\n([\s\S]*?)^```$/m)?.[1]
  if (block === undefined) throw new Error(`no js code block under "## ${heading}"`)
  return block
}

/**
 * The README's fflate recipe for runtimes without DecompressionStream: the function its example passes as
 * `inflateRaw`, evaluated as written, with fflate's inflateSync in scope.
 */
function readmeInflateRaw(): NonNullable<ExtractOptions['inflateRaw']> {
  const code = codeBlock('Runtimes without DecompressionStream: `inflateRaw`')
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

describe('README: the fflate inflateRaw recipe', () => {
  it('reads a sound deck as DecompressionStream does', async () => {
    const deck = deckWithSlideSizeOff(0)
    const viaStream = asSuccess(await extract(deck))
    expect(viaStream).toMatchObject({ status: 'ok', text: 'Hello' })
    expect(await extract(deck, { inflateRaw: readmeInflateRaw() })).toEqual(viaStream)
  })

  it.each([
    ['longer', 500],
    ['shorter', -1],
  ])('marks a part that inflates %s than its declared size corrupt, as DecompressionStream does', async (_, extra) => {
    const deck = deckWithSlideSizeOff(extra)
    const viaStream = asSuccess(await extract(deck))
    expect(viaStream.status).toBe('partial')
    expect(viaStream.warnings).toEqual([expect.objectContaining({ code: 'PART_SKIPPED', part: SLIDE })])
    expect(outcome(await extract(deck, { inflateRaw: readmeInflateRaw() }))).toEqual(outcome(viaStream))
  })
})

describe('README and types: the order of the blocks', () => {
  // A slide's shapes come in the order of its shape tree (z-order, back to front), not in visual reading order
  // (spec §8.2): the Result section and the IntelliSense tooltip must not promise reading order.
  it('says document order, which on a slide is the z-order of the shape tree', () => {
    const bullet = README.match(/^- \*\*`blocks`\*\*: ([\s\S]*?)\n {2}-/m)?.[1]
    expect(bullet).toMatch(/^a flat list in document order: .*\bz-order\b/s)
    expect(bullet).toMatch(/not always the visual reading order/)
    const types = readFileSync(new URL('../../src/api/types.ts', import.meta.url), 'utf8')
    const doc = types.match(/\/\*\*((?:(?!\*\/)[\s\S])*)\*\/\s*blocks: Block\[\]/)?.[1]
    expect(doc).toMatch(/document order[\s\S]*\bz-order\b/)
    expect(doc).not.toMatch(/in reading order/)
  })
})

describe('README and types: XLSX in 2.2.0', () => {
  it('names XLSX as supported and plans only what is still to come', () => {
    expect(README).not.toMatch(/planned for 2\.[12]\.0/i)
    const formats = section('Supported formats')
    expect(formats).toMatch(/^\| DOCX +\| Supported: documents and templates \(docx, docm, dotx, dotm\) +\|$/m)
    expect(formats).toMatch(/^\| XLSX +\| Supported: workbooks and templates \(xlsx, xlsm, xltx, xltm\) +\|$/m)
    expect(formats).toMatch(/^\| PPTX +\| Supported +\|$/m)
    expect(flat(section('Known limitations'))).not.toMatch(/\bXLSX\b[^.]*\bUNSUPPORTED_FORMAT\b/)
    expect(flat(section('Versioning and changelog'))).toContain(
      '- **Planned:** native reading of XLS (2.5.0), DOC (2.6.0), PPT (2.7.0), ODS (2.8.0), ODT and ODP (2.9.0) and ' +
        'RTF (2.10.0).',
    )
  })

  it('the convert hook takes all eight convertible formats, in the order of NATURAL_TARGET, wherever they are listed', () => {
    const eight = ['doc', 'rtf', 'odt', 'xls', 'xlsb', 'ods', 'ppt', 'odp']
    expect(Object.keys(NATURAL_TARGET)).toEqual(eight)
    const lines = [
      section('Supported formats').match(/^\| DOC, [^\n]*/m)?.[0],
      section('Quick start').match(/^\| `convert` [^\n]*/m)?.[0],
      flat(section('Convert hook')).match(/this way: ([^.]*)\./)?.[1],
      flat(jsdoc('convert?: Converter')).match(/files \(([^)]*)\)/)?.[1],
    ]
    for (const l of lines) expect(inOrder(l ?? '')).toEqual(eight)
    expect(section('Supported formats')).toMatch(
      /^\| DOC, RTF, ODT, XLS, XLSB, ODS, PPT, ODP +\| [^\n]*\bto DOCX, XLSX or PPTX\b/m,
    )
  })

  it('gives the order, path and source of the blocks of a DOCX file and how a part of an embedded document is named', () => {
    const blocks = flat(section('Result shape').match(/^- \*\*`blocks`\*\*: [\s\S]*?\n {2}-/m)?.[0] ?? '')
    expect(blocks).toContain(
      'In a DOCX file: the body first, then the footnotes, endnotes, comments, headers and footers, with ' +
        "`source.part` naming each (`'body'`, `'footnote'`, …).",
    )
    expect(blocks).toContain(
      'The `path` of a body block is the headings above it; blocks outside the body have `path: []`.',
    )
    expect(flat(jsdoc('blocks: Block[]'))).toContain(
      'In a DOCX file: the body, then the footnotes, endnotes, comments (with include.comments), headers and footers; ' +
        '`source.part` names each.',
    )
    // A DOCX source has no slide, and a DOCX result no stats.slides.
    expect(flat(section('Result shape'))).toContain(
      '- `source` names the `format` and the `part`; in a PPTX file also the `slide` (from 1) and whether that slide is ' +
        '`hidden`.',
    )
    expect(flat(section('Result shape'))).toContain(
      '`chars`, the length of `text`; in a PPTX file also `slides`, how many slides made it into the output, and in an ' +
        'XLSX file `sheets`, how many sheets did.',
    )
    const example = '`word/afchunk.docx!/word/diagrams/data1.xml`'
    expect(flat(section('Result shape'))).toContain(example)
    expect(flat(jsdoc('part?: string\n  /** UNSUPPORTED_CONTENT only. */'))).toContain(example)
  })

  it('gives the blocks of an XLSX file, the fields of its tables and sources, and the per-sheet recipe', () => {
    const resultShape = section('Result shape')
    expect(flat(resultShape)).toContain('In an XLSX file: sheet by sheet, in tab order.')
    for (const field of ['sheet', 'sheetNumber', 'firstRow', 'lastRow', 'firstColumn', 'lastColumn']) {
      expect(resultShape).toContain(`\`${field}\``)
    }
    for (const field of ['rowNumbers', 'columnNumbers', 'hiddenRows', 'hiddenColumns', "part: 'sheet-name'"]) {
      expect(resultShape).toContain(`\`${field}`)
    }
    // Cells outside Excel's grid are dropped, and every sheet keeps its number, whatever its kind.
    expect(flat(resultShape)).toContain(
      'Cells and merged ranges past row 1,048,576 or column XFD (16,384), which Excel cannot write, are dropped.',
    )
    expect(flat(jsdoc('rows: Cell[][]'))).toContain('past row 1,048,576 or column XFD (16,384)')
    expect(flat(resultShape)).toContain('hidden, chart, dialog and macro sheets have one too')
    expect(flat(jsdoc('blocks: Block[]'))).toContain(
      "In an XLSX file: sheet by sheet in tab order, each sheet's name as a heading, then its one table, then its " +
        'drawing text.',
    )
    expect(codeBlock('Per-sheet text')).toContain(
      "if (block.kind === 'table' && block.source.format === 'xlsx') console.log(block.source.sheet, block.rows)",
    )
    const hidden = flat(section('Hidden content'))
    expect(hidden).toContain('hidden text, slides, sheets, rows, columns and shapes are left out')
    expect(hidden).toContain('hidden rows (rows a filter hides included)')
    for (const count of ['sheets', 'rows', 'columns', 'shapes']) expect(hidden).toContain(`\`hidden.${count}\``)
    const limits = flat(section('Known limitations'))
    for (const fact of ['FORMULA_RESULT_MISSING', '`IMAGE()`', "`kind: 'richvalue'`", 'pivot table', 'durations']) {
      expect(limits).toContain(fact)
    }
  })

  it('says a merged range with a hidden top-left cell shows no value, as extract behaves, and what merges hold', async () => {
    expect(flat(section('Hidden content'))).toContain(
      'A merged range whose top-left cell is in a hidden row or column shows no value: the value is in that cell, ' +
        "which is left out, and the range's other cells are empty. `include: { hidden: true }` gives the value back, " +
        'and as the cell is filled, `hidden.rows` or `hidden.columns` counts its row or column.',
    )
    // Rows a, b, c; A1:A2 merged, row 1 hidden.
    const workbook = buildXlsx({
      sheets: [{ name: 'S', rows: [{ hidden: '1', cells: ['a'] }, ['b'], ['c']], merges: ['A1:A2'] }],
    })
    const off = asSuccess(await extract(workbook))
    const on = asSuccess(await extract(workbook, { include: { hidden: true } }))
    const rows = (r: ExtractSuccess) => r.blocks.find((b): b is TableBlock => b.kind === 'table')?.rows
    expect([rows(off), off.hidden.rows, rows(on)]).toEqual([[['c']], 1, [['a'], ['c']]])
    expect(flat(section('Limits and untrusted input'))).toContain(
      "An XLSX sheet's merged ranges are held until the sheet ends, 16 bytes each, at most `maxCells` + 16,384 of them",
    )
    expect(flat(section('Limits and untrusted input'))).toContain(
      'holds up to about 134 MB at the default limits (briefly up to about 200 MB while the list grows)',
    )
  })

  it('gives the result of the example workbook as extract returns it, and what include.hidden adds', async () => {
    const json = section('Result shape')
      .match(/^```json\n[\s\S]*?^```$/gm)
      ?.find((block) => block.includes('"format": "xlsx"'))
    if (json === undefined) throw new Error('no XLSX example under "## Result shape"')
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
    const note = flat(section('Result shape'))
    expect(note).toContain(
      '(`"columnNumbers": [1, 2, 3, 4, 5]`) and lists it in `"hiddenColumns": [3]`, next to `"hiddenRows": []`',
    )
  })
})

describe('README: CLI', () => {
  it('gives the synopsis of --help, with a row for each of its options, and a DOCX and an XLSX example', async () => {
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
    const cli = section('CLI')
    expect(cli.match(/^```text\n([\s\S]*?)\n```$/m)?.[1]).toBe(synopsis.join('\n'))
    const options = synopsis[0]?.match(/--[a-z-]+(?:=error|\[=path\])?/g) ?? []
    expect(options).toContain('--no-footnotes')
    expect(options).toContain('--libreoffice[=path]')
    // `[=path]` must match itself, not a character class.
    const literal = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    for (const option of options) expect(cli).toMatch(new RegExp(`^\\| \`${literal(option)}\` +\\| `, 'm'))
    expect(cli).toContain('\nnpx js-officeparser report.docx\n')
    expect(cli).toContain('\nnpx js-officeparser sales.xlsx\n')
  })
})

describe('README: Install', () => {
  // Spec §13: the README gives the install size. npm pack reports it (unpacked size and file count); size-limit gives
  // what a bundle adds. The changelog the README points to ships in the package.
  it('states the install size, the bundle sizes and links the changelog, which the package ships', () => {
    const install = README.split(/^## /m).find((s) => s.startsWith('Install\n'))
    expect(install).toMatch(/\b\d+(\.\d+)? kB unpacked, in \d+ files\b/)
    expect(install).toMatch(/\| `js-officeparser` +\| \d+\.\d\d kB \|/)
    expect(install).toMatch(/\| `js-officeparser\/pptx` +\| \d+\.\d\d kB \|/)
    expect(install).toMatch(/\| `js-officeparser\/docx` +\| \d+\.\d\d kB \|/)
    expect(install).toMatch(/\| `js-officeparser\/xlsx` +\| \d+\.\d\d kB \|/)
    expect(install).toMatch(/\| `js-officeparser\/libreoffice` +\| \d+\.\d\d kB +\|/)
    expect(README).toMatch(/\[changelog\]\(CHANGELOG\.md\)/)
    const pkg = JSON.parse(readFileSync(new URL('../../package.json', import.meta.url), 'utf8'))
    expect(pkg.files).toEqual(['dist', 'CHANGELOG.md'])
  })
})

describe('CHANGELOG', () => {
  const line = (release: string, needle: string): string => {
    const section = CHANGELOG.split(/^## /m).find((s) => s.startsWith(`${release}\n`))
    const found = section?.split('\n').find((l) => l.includes(needle))
    if (found === undefined) throw new Error(`no line with ${needle} under ## ${release}`)
    return found
  }
  it('keeps the formats each past release claimed (fixed history)', () => {
    expect(named(line('2.0.0-alpha.0', '`convert` hook'))).toEqual(['ppt', 'odp'])
    expect(line('2.0.0', 'message for a PDF')).toContain('(PPTX in 2.0)')
  })
  it('names XLS, XLSB and ODS on the convert hook line of 2.2.0', () => {
    const sections = CHANGELOG.split(/^## /m)
    const section = sections.find((s) => s.startsWith('2.2.0\n')) ?? sections.find((s) => s.startsWith('Unreleased\n'))
    const convertLine = section?.split('\n').find((l) => l.includes('convert'))
    expect(convertLine).toMatch(/\bXLS\b.*\bXLSB\b.*\bODS\b/)
  })
})

describe('2.3.0 messages', () => {
  it('README shows the 2.3.0 message and no longer plans the converter', () => {
    expect(README).toContain(
      'Pass options.convert to read it, for example with the LibreOffice converter from js-officeparser/libreoffice.',
    )
    expect(README).not.toMatch(/planned for 2\.3\.0/)
  })
  it('the changelog lists the message change under 2.3.0 (Unreleased until the release)', () => {
    const sections = CHANGELOG.split(/^## /m)
    const section = sections.find((s) => s.startsWith('2.3.0\n')) ?? sections.find((s) => s.startsWith('Unreleased\n'))
    expect(section).toMatch(/^- (?:.|\n {2})*?`UNSUPPORTED_FORMAT`(?:.|\n {2})*?js-officeparser\/libreoffice/m)
  })
})

describe('README: LibreOffice converter', () => {
  const converter = README.split(/^## /m).find((s) => s.startsWith('LibreOffice converter\n')) ?? ''
  it('says where it runs and where it does not', () => {
    for (const phrase of [
      'installed on the machine',
      'Node.js',
      'browsers',
      'edge runtimes',
      'Windows',
      'snap',
      'sandbox',
    ])
      expect(converter, phrase).toContain(phrase)
  })
  it('lists every format the converter reads for files without a native reader', () => {
    for (const f of ['DOC', 'DOT', 'RTF', 'ODT', 'OTT', 'XLS', 'XLT', 'ODS', 'OTS', 'PPT', 'PPS', 'POT', 'ODP', 'OTP'])
      expect(converter).toMatch(new RegExp(`\\b${f}\\b`))
  })
  it('does not plan the native reading of XLSB any more', () => {
    expect(README).not.toMatch(/Native reading is planned:[^\n]*\bXLSB\b/)
    expect(converter).toContain('Files that need LibreOffice:')
  })
  it('documents exactly the options of LibreOfficeOptions', () => {
    const names = [...converter.matchAll(/^\| `(\w+)` +\|/gm)].map((m) => m[1])
    expect(names).toEqual(Object.keys(resolveLibreOfficeOptions(undefined)))
  })
  it('imports the converter from js-officeparser/libreoffice in its example', () => {
    const code = codeBlock('LibreOffice converter')
    expect(code).toContain("import { libreOffice } from 'js-officeparser/libreoffice'")
    // `.*`, not `[^)]*`: the example's first argument, await readFile('report.doc'), holds parentheses.
    expect(code).toMatch(/extract\(.*, \{ convert \}\)/)
  })
  it('is in the contents, and the known limitations say encrypted files never reach the converter', () => {
    expect(README).toContain('- [Convert hook](#convert-hook)\n- [LibreOffice converter](#libreoffice-converter)\n')
    const limits = README.split(/^## /m).find((s) => s.startsWith('Known limitations\n')) ?? ''
    expect(limits).toContain('are never passed to the converter')
  })
})

it('the changelog lists the converter and the CLI flag for 2.3.0', () => {
  const sections = CHANGELOG.split(/^## /m)
  const found =
    sections.find((s) => s.startsWith('2.3.0\n')) ?? sections.find((s) => s.startsWith('Unreleased\n')) ?? ''
  expect(found).toContain('`js-officeparser/libreoffice`')
  expect(found).toContain('`--libreoffice[=path]`')
})

describe('2.4.0: XLSB', () => {
  it('the native/convert table matches NATIVE_PLANNED', () => {
    const section = README.split(/^### /m).find((s) => s.startsWith('Native reading and the convert hook')) ?? ''
    expect(section.replace(/ +/g, ' ')).toContain('| XLSB | native | `/xlsx`: through `options.convert` |')
    for (const [f, v] of Object.entries(NATIVE_PLANNED)) {
      const row = section
        .split('\n')
        .find((l) => l.startsWith('| ') && new RegExp(`\\b${f.toUpperCase()}\\b`).test(l.split('|')[1] ?? ''))
      expect(row, f).toContain(`native reading planned for ${v}`)
    }
  })
  it('the changelog names the native XLSB reading', () => {
    const sections = CHANGELOG.split(/^## /m)
    const found =
      sections.find((s) => s.startsWith('2.4.0\n')) ?? sections.find((s) => s.startsWith('Unreleased\n')) ?? ''
    expect(found).toMatch(/^- (?:.|\n {2})*?XLSB(?:.|\n {2})*?natively/m)
    expect(found).toContain('`inputFormat`')
    expect(found).toContain('`native`')
  })
  it('the README documents inputFormat for XLSB', () => {
    expect(section('Supported formats')).toContain("inputFormat: 'xlsb'")
  })
})

it('says which environments are tested without promising tests', () => {
  const env = README.split(/^## /m).find((s) => s.startsWith('Supported environments\n')) ?? ''
  expect(env).toMatch(/^\| Chromium +\| Tested in CI: the built ES module in headless Chrome/m)
  expect(env).toMatch(/^\| Cloudflare Workers \(workerd\) +\| Tested in CI: the built ES module in workerd/m)
  expect(env).not.toMatch(/tests are planned/)
})
