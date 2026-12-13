import { readFileSync } from 'node:fs'
import { packageVersion } from '../../../src/cli/package-version.ts'
import { runCli } from '../../../src/cli/run.ts'
import { EXTRACTOR_VERSION, extract } from '../../../src/index.ts'
import { enc } from '../../helpers/common.ts'
import { buildDocx, w } from '../../helpers/docx.ts'
import { buildPptx, REL, shape } from '../../helpers/pptx.ts'
import { buildXlsx } from '../../helpers/xlsx.ts'

/** The bin's URL here, as src/cli.ts passes import.meta.url; once built it is dist/cli.js, one level below package.json too. */
const CLI_ENTRY = new URL('../../../src/cli.ts', import.meta.url)
/** The `version` of this repository's package.json, read independently of the code under test. */
const PACKAGE_VERSION: string = JSON.parse(
  readFileSync(new URL('../../../package.json', import.meta.url), 'utf8'),
).version

const io = (files: Record<string, Uint8Array> = {}) => {
  const out = { stdout: '', stderr: '' }
  return {
    out,
    io: {
      stdout: (s: string) => {
        out.stdout += s
      },
      stderr: (s: string) => {
        out.stderr += s
      },
      readFile: async (p: string) => {
        if (!files[p]) throw Object.assign(new Error('ENOENT'), { code: 'ENOENT' })
        return files[p]
      },
      readStdin: async () => {
        if (!files['-']) throw new Error('no stdin in this test')
        return files['-']
      },
      readVersion: () => packageVersion(CLI_ENTRY),
    },
  }
}
const deck = buildPptx({ slides: [{ shapes: shape.title('Merhaba') }, { shapes: shape.title('gizli'), show: '0' }] })
it('prints text and a hidden-content note', async () => {
  const { out, io: x } = io({ 'a.pptx': deck })
  expect(await runCli(['a.pptx'], x)).toBe(0)
  expect(out.stdout).toBe('Merhaba\n')
  expect(out.stderr).toContain('note: 1 hidden slide skipped; use --hidden\n')
})
it('--hidden and --json', async () => {
  const { out, io: x } = io({ '-': deck })
  expect(await runCli(['-', '--json', '--hidden'], x)).toBe(0)
  expect(JSON.parse(out.stdout)).toMatchObject({ status: 'ok', text: 'Merhaba\n\ngizli', hidden: { included: true } })
})
it.each([
  [[], 2],
  [['missing.pptx'], 2],
  [['a.pptx', '--bogus'], 2],
])('exit code for %j is %i', async (argv, code) => {
  const { io: x } = io({ 'a.pptx': deck })
  expect(await runCli(argv, x)).toBe(code)
})
it('document errors exit 1; --json still prints the result', async () => {
  const { out, io: x } = io({ 'a.pdf': enc('%PDF-1.4') })
  expect(await runCli(['a.pdf'], x)).toBe(1)
  expect(out.stderr).toContain('error: UNSUPPORTED_FORMAT:')
  const j = io({ 'a.pdf': enc('%PDF-1.4') })
  expect(await runCli(['a.pdf', '--json'], j.io)).toBe(1)
  expect(JSON.parse(j.out.stdout).status).toBe('error')
})
it('--no-notes and --no-headers-footers drop notes and footers; --comments is accepted', async () => {
  const d = buildPptx({ slides: [{ shapes: shape.title('A') + shape.ph('ftr', 'F'), notes: shape.ph('body', 'n') }] })
  const a = io({ 'a.pptx': d })
  expect(await runCli(['a.pptx'], a.io)).toBe(0)
  expect(a.out.stdout).toBe('A\n\nn\n\nF\n')
  const b = io({ 'a.pptx': d })
  expect(await runCli(['a.pptx', '--no-notes', '--no-headers-footers', '--comments'], b.io)).toBe(0)
  expect(b.out.stdout).toBe('A\n')
})
it('--on-output-limit=error exits 1 with LIMIT_EXCEEDED', async () => {
  const x = io({ 'a.pptx': buildPptx({ slides: [{ shapes: shape.textBox(['a', 'b', 'c']) }] }) })
  expect(await runCli(['a.pptx', '--on-output-limit=error'], x.io, { limits: { maxBlocks: 2 } })).toBe(1)
  expect(x.out.stderr).toContain('error: LIMIT_EXCEEDED:')
})
it('prints one line per warning', async () => {
  const x = io({ 'a.pptx': buildPptx({ slides: [{ shapes: shape.title('A'), notes: '<broken' }] }) })
  expect(await runCli(['a.pptx'], x.io)).toBe(0)
  expect(x.out.stderr).toMatch(/^warning: PART_SKIPPED ppt\/notesSlides\/\S+ /m)
})
it('A1: the file name never decides the format', async () => {
  const x = io({ 'deck.docx': deck })
  expect(await runCli(['deck.docx'], x.io)).toBe(0)
  expect(x.out.stdout).toBe('Merhaba\n')
})

// Beyond the brief: the exact stderr of each failure kind, stdout kept clean, and the one-line guarantee.

/** The usage text, as --help prints it. */
async function usage(): Promise<string> {
  const x = io()
  await runCli(['--help'], x.io)
  return x.out.stdout
}

it('a usage error prints the reason and the usage on stderr, nothing on stdout', async () => {
  const text = await usage()
  for (const argv of [[], ['a.pptx', '--bogus'], ['a.pptx', 'b.pptx'], ['--on-output-limit=truncate', 'a.pptx']]) {
    const x = io({ 'a.pptx': deck, 'b.pptx': deck })
    expect(await runCli(argv, x.io), JSON.stringify(argv)).toBe(2)
    expect(x.out.stdout).toBe('')
    expect(x.out.stderr).toMatch(/^error: [^\n]+\nUsage: js-officeparser <file\|-> /)
    expect(x.out.stderr.slice(x.out.stderr.indexOf('\n') + 1)).toBe(text)
  }
})
it('--on-output-limit with a value other than error names the option and the value it accepts', async () => {
  const text = await usage()
  for (const value of ['truncate', 'ERROR', '']) {
    const x = io({ 'a.pptx': deck })
    expect(await runCli(['a.pptx', `--on-output-limit=${value}`], x.io), value).toBe(2)
    expect(x.out).toEqual({
      stdout: '',
      stderr: `error: --on-output-limit accepts only "error" (got "${value}")\n${text}`,
    })
  }
})
/** The 2.2.0 usage text (roadmap §7, Plans 2 and 3), line by line. */
const USAGE_2_2 =
  'Usage: js-officeparser <file|-> [--json] [--hidden] [--comments] [--no-footnotes] [--no-notes] [--no-headers-footers] [--on-output-limit=error]\n' +
  '       js-officeparser --help | --version\n' +
  '\n' +
  'Prints the text of a DOCX, XLSX or PPTX file. "-" reads the file from stdin.\n' +
  '\n' +
  '  --json                   print the whole result as JSON\n' +
  '  --hidden                 include hidden text, slides and shapes (XLSX: sheets, rows, columns)\n' +
  '  --comments               Word documents: include comments\n' +
  '  --no-footnotes           leave out DOCX footnotes and endnotes\n' +
  '  --no-notes               leave out PPTX speaker notes\n' +
  '  --no-headers-footers     leave out DOCX headers and footers and PPTX slide footers\n' +
  '  --on-output-limit=error  fail instead of truncating when an output limit is reached\n' +
  '  -h, --help               print this help\n' +
  '  --version                print the package version\n' +
  '\n' +
  'Exit codes: 0 success, 1 document error, 2 usage or I/O error.\n'
it('the usage is the 2.2.0 text', async () => {
  expect(await usage()).toBe(USAGE_2_2)
})
const book = buildXlsx({
  sheets: [
    { name: 'S', rows: [['a', 1], { hidden: '1', cells: ['g'] }, [{ f: 'X()' }]] },
    { name: 'H', state: 'hidden', rows: [['h']] },
  ],
})
it('prints the text of an XLSX file, its warnings and its hidden-content note', async () => {
  const { out, io: x } = io({ 'b.xlsx': book })
  expect(await runCli(['b.xlsx'], x)).toBe(0)
  expect(out.stdout).toBe('S\n\na | 1\n')
  expect(out.stderr).toBe(
    'warning: FORMULA_RESULT_MISSING xl/worksheets/sheet1.xml Formulas without a cached result are left empty; formulas are not evaluated\n' +
      'note: 1 hidden sheet, 1 hidden row skipped; use --hidden\n',
  )
})
it('--hidden adds the hidden sheet and row of an XLSX file', async () => {
  const { out, io: x } = io({ 'b.xlsx': book })
  expect(await runCli(['b.xlsx', '--hidden'], x)).toBe(0)
  expect(out.stdout).toBe('S\n\na | 1\ng\n\nH\n\nh\n')
})
it('the usage names the three formats it reads', async () => {
  expect(await usage()).toContain('\nPrints the text of a DOCX, XLSX or PPTX file. "-" reads the file from stdin.\n')
  expect(await usage()).not.toMatch(/2\.2\.0/)
})
it('--comments adds DOCX comments; --no-footnotes leaves out footnotes and endnotes', async () => {
  const doc = buildDocx({
    body: w.para('Gövde'),
    footnotes: '<w:footnote w:id="1"><w:p><w:r><w:t>Dipnot</w:t></w:r></w:p></w:footnote>',
    endnotes: '<w:endnote w:id="1"><w:p><w:r><w:t>Sonnot</w:t></w:r></w:p></w:endnote>',
    comments: '<w:comment w:id="0" w:author="A"><w:p><w:r><w:t>Yorum</w:t></w:r></w:p></w:comment>',
  })
  for (const [args, stdout] of [
    [[], 'Gövde\n\nDipnot\n\nSonnot\n'],
    [['--comments'], 'Gövde\n\nDipnot\n\nSonnot\n\nYorum\n'],
    [['--no-footnotes'], 'Gövde\n'],
  ] as const) {
    const x = io({ 'a.docx': doc })
    expect(await runCli(['a.docx', ...args], x.io)).toBe(0)
    expect(x.out).toEqual({ stdout, stderr: '' })
  }
})
it('--help and -h print the usage on stdout and exit 0, with or without a file', async () => {
  const text = await usage()
  expect(text).toMatch(
    /^Usage: js-officeparser <file\|-> [\s\S]*\nExit codes: 0 success, 1 document error, 2 usage or I\/O error\.\n$/,
  )
  for (const argv of [['--help'], ['-h'], ['a.pptx', '--help'], ['-h', '--json'], ['--version', '-h']]) {
    const x = io({ 'a.pptx': deck })
    expect(await runCli(argv, x.io), JSON.stringify(argv)).toBe(0)
    expect(x.out).toEqual({ stdout: text, stderr: '' })
  }
})
it('--version prints the package.json version, not EXTRACTOR_VERSION, and exits 0, with or without a file', async () => {
  expect(PACKAGE_VERSION).toMatch(/^\d+\.\d+\.\d+/)
  const json = io({ 'a.pptx': deck })
  expect(await runCli(['a.pptx', '--json'], json.io)).toBe(0)
  expect(JSON.parse(json.out.stdout).version).toBe(EXTRACTOR_VERSION)
  expect(PACKAGE_VERSION).not.toBe(String(EXTRACTOR_VERSION))
  for (const argv of [['--version'], ['a.pptx', '--version'], ['--json', '--version']]) {
    const x = io({ 'a.pptx': deck })
    expect(await runCli(argv, x.io), JSON.stringify(argv)).toBe(0)
    expect(x.out).toEqual({ stdout: `${PACKAGE_VERSION}\n`, stderr: '' })
  }
})
it('packageVersion reads the package.json one level above the bin: dist/cli.js in the tarball, src/cli.ts here', async () => {
  expect(await packageVersion(new URL('../../../dist/cli.js', import.meta.url))).toBe(PACKAGE_VERSION)
  expect(await packageVersion(CLI_ENTRY)).toBe(PACKAGE_VERSION)
  expect(await packageVersion(CLI_ENTRY.href)).toBe(PACKAGE_VERSION)
  // Relative to the bin, not to the working directory: another package's dist/ gives that package's version.
  const vitest = new URL('../../../node_modules/vitest/', import.meta.url)
  const vitestVersion = JSON.parse(readFileSync(new URL('package.json', vitest), 'utf8')).version
  expect(vitestVersion).not.toBe(PACKAGE_VERSION)
  expect(await packageVersion(new URL('dist/cli.js', vitest))).toBe(vitestVersion)
})
it('--version exits 2 with one error line when package.json cannot be read', async () => {
  const x = io()
  x.io.readVersion = () => packageVersion(new URL('no-such-package/dist/cli.js', import.meta.url))
  expect(await runCli(['--version'], x.io)).toBe(2)
  expect(x.out.stdout).toBe('')
  expect(x.out.stderr).toMatch(
    /^error: cannot read the version: ENOENT[^\n]*no-such-package[^\n]*package\.json[^\n]*\n$/,
  )
})
it('an invalid argument wins over --help and --version', async () => {
  const text = await usage()
  for (const argv of [
    ['--help', '--bogus'],
    ['--bogus', '-h'],
    ['a.pptx', '--version', '--bogus'],
    ['--help', 'a.pptx', 'b.pptx'],
    ['-h', '--on-output-limit=truncate'],
  ]) {
    const x = io({ 'a.pptx': deck, 'b.pptx': deck })
    expect(await runCli(argv, x.io), JSON.stringify(argv)).toBe(2)
    expect(x.out.stdout).toBe('')
    expect(x.out.stderr).toMatch(/^error: [^\n]+\nUsage: /)
    expect(x.out.stderr.slice(x.out.stderr.indexOf('\n') + 1)).toBe(text)
  }
})
it('an unreadable input exits 2 with one error line naming it', async () => {
  const x = io()
  expect(await runCli(['missing.pptx', '--json'], x.io)).toBe(2)
  expect(x.out).toEqual({ stdout: '', stderr: 'error: cannot read missing.pptx: ENOENT\n' })
  const s = io()
  s.io.readStdin = async () => {
    throw new Error('EIO: i/o error, read')
  }
  expect(await runCli(['-'], s.io)).toBe(2)
  expect(s.out.stderr).toBe('error: cannot read stdin: EIO: i/o error, read\n')
})
it('a document error prints one error line and nothing on stdout', async () => {
  const x = io({ 'a.pdf': enc('%PDF-1.4') })
  expect(await runCli(['a.pdf'], x.io)).toBe(1)
  expect(x.out.stdout).toBe('')
  expect(x.out.stderr).toBe(
    'error: UNSUPPORTED_FORMAT: PDF is not supported. js-officeparser reads DOCX, XLSX and PPTX files.\n',
  )
})
it('--json prints the whole result and leaves stderr empty', async () => {
  const x = io({
    'a.pptx': buildPptx({
      slides: [
        { shapes: shape.title('A'), notes: '<broken' },
        { shapes: shape.title('B'), show: '0' },
      ],
    }),
  })
  expect(await runCli(['a.pptx', '--json'], x.io)).toBe(0)
  expect(x.out.stderr).toBe('')
  expect(x.out.stdout.endsWith('}\n')).toBe(true)
  const result = JSON.parse(x.out.stdout)
  expect(result).toMatchObject({ status: 'partial', text: 'A', hidden: { found: true, included: false, slides: 1 } })
  expect(result.warnings).toHaveLength(1)
})
it('the hidden note counts each kind in order, singular and plural', async () => {
  const d = buildPptx({
    slides: [
      { shapes: shape.title('A') + shape.textBox(['x'], { hidden: '1' }) + shape.textBox(['y'], { hidden: '1' }) },
      { shapes: shape.title('B'), show: '0' },
    ],
  })
  const x = io({ 'a.pptx': d })
  expect(await runCli(['a.pptx'], x.io)).toBe(0)
  expect(x.out.stdout).toBe('A\n')
  expect(x.out.stderr).toBe('note: 1 hidden slide, 2 hidden shapes skipped; use --hidden\n')
})
it('after truncation the hidden note gives each count as a lower bound', async () => {
  const d = buildPptx({
    slides: [
      { shapes: shape.title('B'), show: '0' },
      { shapes: shape.textBox(['x'], { hidden: '1' }) + shape.textBox(['a', 'b', 'c']) },
    ],
  })
  // hidden.complete is true: the counts are exact and the wording is unchanged.
  const whole = io({ 'a.pptx': d })
  expect(await runCli(['a.pptx'], whole.io)).toBe(0)
  expect(whole.out.stdout).toBe('a\n\nb\n\nc\n')
  expect(whole.out.stderr).toBe('note: 1 hidden slide, 1 hidden shape skipped; use --hidden\n')
  // hidden.complete is false: the output stopped after one block, so the rest of the file was not scanned.
  const cut = io({ 'a.pptx': d })
  expect(await runCli(['a.pptx'], cut.io, { limits: { maxBlocks: 1 } })).toBe(0)
  expect(cut.out.stdout).toBe('a\n')
  expect(cut.out.stderr).toMatch(
    /^warning: OUTPUT_TRUNCATED [^\n]+\nnote: at least 1 hidden slide, at least 1 hidden shape skipped; use --hidden\n$/,
  )
  const json = io({ 'a.pptx': d })
  await runCli(['a.pptx', '--json'], json.io, { limits: { maxBlocks: 1 } })
  expect(JSON.parse(json.out.stdout).hidden).toMatchObject({ complete: false, slides: 1, shapes: 1 })
})
it('an empty document prints an empty line', async () => {
  const x = io({ 'a.pptx': buildPptx({ slides: [{ shapes: '' }] }) })
  expect(await runCli(['a.pptx'], x.io)).toBe(0)
  expect(x.out).toEqual({ stdout: '\n', stderr: '' })
})
it('control characters in a stderr line become spaces, so each warning stays on one line', async () => {
  // A percent-encoded relationship target names a part whose name holds an escape sequence and a line break.
  const d = buildPptx({
    slides: [
      {
        shapes: shape.title('A'),
        rels: [{ id: 'rIdX', type: REL.notesSlide, target: '../notesSlides/n%1B%5B2J%0Ax.xml' }],
      },
    ],
    extra: { 'ppt/notesSlides/n\u001b[2J\nx.xml': '<broken' },
  })
  const x = io({ 'a.pptx': d })
  expect(await runCli(['a.pptx'], x.io)).toBe(0)
  expect(x.out.stderr).toBe(
    'warning: PART_SKIPPED ppt/notesSlides/n [2J x.xml The part could not be read and was skipped: ' +
      'Malformed XML in ppt/notesSlides/n [2J x.xml: Unexpected end of input inside a tag\n',
  )
})

// --json is written piece by piece (one block per write) and waits while stdout is backed up; the bytes are exactly
// those of JSON.stringify(result, null, 2) plus a line break.

/** Every write runCli makes to stdout, in order. */
function recordingIo(files: Record<string, Uint8Array>) {
  const x = io(files)
  const writes: string[] = []
  x.io.stdout = (s: string) => {
    writes.push(s)
  }
  return { ...x, writes }
}

it('--json prints exactly JSON.stringify(result, null, 2) and a line break, for each kind of result', async () => {
  const decks: Array<[string, Uint8Array, Parameters<typeof runCli>[2]?]> = [
    ['ok', deck],
    ['partial', buildPptx({ slides: [{ shapes: shape.title('A'), notes: '<broken' }] })],
    ['empty', buildPptx({ slides: [{ shapes: '' }] })],
    ['error', enc('%PDF-1.4')],
    ['truncated', buildPptx({ slides: [{ shapes: shape.textBox(['a', 'b', 'c']) }] }), { limits: { maxBlocks: 1 } }],
    [
      'table',
      buildPptx({
        slides: [
          {
            shapes:
              shape.title('T') +
              shape.table([
                ['a', 'b'],
                ['c', 'd'],
              ]),
          },
        ],
      }),
    ],
  ]
  for (const [name, bytes, base] of decks) {
    const x = recordingIo({ 'a.pptx': bytes })
    await runCli(['a.pptx', '--json'], x.io, base)
    const expected = await extract(bytes, base)
    expect(x.writes.join(''), name).toBe(`${JSON.stringify(expected, null, 2)}\n`)
  }
})

it('--json writes one block at a time, never the whole result at once', async () => {
  const paragraphs = Array.from({ length: 3000 }, (_, i) => `paragraph ${i + 1}`)
  const bytes = buildPptx({ slides: [{ shapes: shape.title('"Quoted" title') + shape.textBox(paragraphs) }] })
  const x = recordingIo({ 'a.pptx': bytes })
  expect(await runCli(['a.pptx', '--json'], x.io)).toBe(0)
  const result = await extract(bytes)
  expect(result.blocks).toHaveLength(3001)
  expect(x.writes.join('')).toBe(`${JSON.stringify(result, null, 2)}\n`)
  // One write per block, plus a few for the other fields: no write holds more than one block.
  expect(x.writes.length).toBeGreaterThan(3001)
  expect(Math.max(...x.writes.map((w) => w.split('"kind": ').length - 1))).toBe(1)
})

it('--json waits while stdout is backed up, and resolves only once the last write has drained', async () => {
  const paragraphs = Array.from({ length: 50 }, (_, i) => `p${i}`)
  const x = io({ 'a.pptx': buildPptx({ slides: [{ shapes: shape.textBox(paragraphs) }] }) })
  let writes = 0
  let backedUp = false
  let overlapping = 0
  let drained = 0
  // Every write fills the buffer; it drains a macrotask later.
  x.io.stdout = (s: string) => {
    x.out.stdout += s
    writes++
    if (backedUp) overlapping++
    backedUp = true
    return new Promise<void>((resolve) =>
      setImmediate(() => {
        backedUp = false
        drained++
        resolve()
      }),
    )
  }
  expect(await runCli(['a.pptx', '--json'], x.io)).toBe(0)
  expect(writes).toBeGreaterThan(50)
  expect(overlapping).toBe(0)
  expect(drained).toBe(writes)
  expect(JSON.parse(x.out.stdout).blocks).toHaveLength(50)
})

it('text mode and --help also wait for a backed-up stdout to drain', async () => {
  for (const argv of [['a.pptx'], ['--help'], ['--version']]) {
    const x = io({ 'a.pptx': deck })
    let drained = false
    x.io.stdout = (s: string) => {
      x.out.stdout += s
      return new Promise<void>((resolve) =>
        setImmediate(() => {
          drained = true
          resolve()
        }),
      )
    }
    expect(await runCli(argv, x.io), JSON.stringify(argv)).toBe(0)
    expect(drained, JSON.stringify(argv)).toBe(true)
  }
})
