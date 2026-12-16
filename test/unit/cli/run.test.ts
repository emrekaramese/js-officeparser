import { getEventListeners } from 'node:events'
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { resolveOptions } from '../../../src/api/options.ts'
import { packageVersion } from '../../../src/cli/package-version.ts'
import { type CliIo, jsonSafe, runCli, terminalSafe } from '../../../src/cli/run.ts'
import { DEFAULT_LIMITS, EDGE_LIMITS, EXTRACTOR_VERSION, extract } from '../../../src/index.ts'
import { enc, minimalDocx, tt } from '../../helpers/common.ts'
import { buildDocx, w } from '../../helpers/docx.ts'
import {
  alive,
  b64,
  FAKE_SOFFICE,
  fakeDoc,
  fakeLine,
  readPids,
  scratchDir,
  waitUntil,
} from '../../helpers/libreoffice.ts'
import { buildPptx, REL, shape } from '../../helpers/pptx.ts'
import { buildXlsb, rec } from '../../helpers/xlsb.ts'
import { buildXlsx } from '../../helpers/xlsx.ts'

/** The bin's URL here, as src/cli.ts passes import.meta.url; once built it is dist/cli.js, one level below package.json too. */
const CLI_ENTRY = new URL('../../../src/cli.ts', import.meta.url)
/** The `version` of this repository's package.json, read independently of the code under test. */
const PACKAGE_VERSION: string = JSON.parse(
  readFileSync(new URL('../../../package.json', import.meta.url), 'utf8'),
).version

const io = (
  files: Record<string, Uint8Array> = {},
  locate: NonNullable<CliIo['locateLibreOffice']> | null = async () => undefined,
) => {
  const out = { stdout: '', stderr: '' }
  return {
    out,
    io: {
      // null: an io without the member at all.
      ...(locate === null ? {} : { locateLibreOffice: locate }),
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

// Several files, the output formats, the limits and the timeout.

const sheet = buildXlsx({
  sheets: [
    {
      name: 'S',
      rows: [
        ['a', 1],
        ['b | c', 2],
      ],
    },
  ],
})
const HINT = 'Run "js-officeparser --help" for the options.\n'

it('reads several files in order, each under a header line', async () => {
  const x = io({ 'a.pptx': deck, 'b.xlsx': sheet })
  expect(await runCli(['a.pptx', 'b.xlsx'], x.io)).toBe(0)
  expect(x.out.stdout).toBe('==> a.pptx <==\nMerhaba\n\n==> b.xlsx <==\nS\n\na\t1\nb | c\t2\n')
  expect(x.out.stderr).toBe('note: a.pptx: 1 hidden slide skipped; use --hidden\n')
})
it('--table-text chooses how table cells are joined, and the usage names the default', async () => {
  const text = async (...flags: string[]) => {
    const x = io({ 'b.xlsx': sheet })
    expect(await runCli(['b.xlsx', ...flags], x.io)).toBe(0)
    return x.out.stdout
  }
  expect(await text()).toBe('S\n\na\t1\nb | c\t2\n')
  expect(await text('--table-text=tab')).toBe('S\n\na\t1\nb | c\t2\n')
  expect(await text('--table-text=pipe')).toBe('S\n\na | 1\nb \\| c | 2\n')
  expect(await text('--table-text=csv')).toBe('S\n\na,1\nb | c,2\n')
  expect(await usage()).toContain(`(default: ${resolveOptions(undefined).tableText})`)
})
it('--format=jsonl prints one line per file: the file and its result', async () => {
  const x = io({ 'a.pptx': deck, 'bad.bin': enc('nope') })
  expect(await runCli(['--format=jsonl', 'a.pptx', 'bad.bin'], x.io)).toBe(1)
  expect(x.out.stdout).toBe(
    `${JSON.stringify({ file: 'a.pptx', result: await extract(deck) })}\n` +
      `${JSON.stringify({ file: 'bad.bin', result: await extract(enc('nope')) })}\n`,
  )
  expect(x.out.stderr).toBe('')
})
it('--format=json is --json, and takes one file', async () => {
  const a = io({ 'a.pptx': deck })
  const b = io({ 'a.pptx': deck })
  expect([await runCli(['--format=json', 'a.pptx'], a.io), await runCli(['a.pptx', '--json'], b.io)]).toEqual([0, 0])
  expect(a.out.stdout).toBe(`${JSON.stringify(await extract(deck), null, 2)}\n`)
  expect(b.out.stdout).toBe(a.out.stdout)
  const two = io({ 'a.pptx': deck, 'b.xlsx': sheet })
  expect(await runCli(['--format=json', 'a.pptx', 'b.xlsx'], two.io)).toBe(2)
  expect(two.out).toEqual({
    stdout: '',
    stderr: `error: --format=json takes one file; use --format=jsonl for several\n${HINT}`,
  })
})
it.each([
  ['--format=xml', '--format accepts text, json or jsonl (got "xml")'],
  ['--table-text=tsv', '--table-text accepts tab, pipe or csv (got "tsv")'],
  ['--limits=small', '--limits accepts default, edge or none (got "small")'],
  ['--timeout=0', '--timeout needs a whole number of milliseconds from 1 to 2147483647 (got "0")'],
  ['--timeout=1.5', '--timeout needs a whole number of milliseconds from 1 to 2147483647 (got "1.5")'],
  ['--timeout=', '--timeout needs a whole number of milliseconds from 1 to 2147483647 (got "")'],
  // Past the largest delay a timer takes: the message names the range, not only its lower end.
  ['--timeout=2147483648', '--timeout needs a whole number of milliseconds from 1 to 2147483647 (got "2147483648")'],
  ['--format', 'unknown option --format'],
])('%s is a usage error that names what the option takes', async (arg, reason) => {
  const x = io({ 'a.pptx': deck })
  expect(await runCli(['a.pptx', arg], x.io)).toBe(2)
  expect(x.out).toEqual({ stdout: '', stderr: `error: ${reason}\n${HINT}` })
})
it('--limits sets the limits of every file, and how much of a file is read', async () => {
  for (const [flag, max] of [
    [undefined, DEFAULT_LIMITS.maxInputBytes],
    ['--limits=default', DEFAULT_LIMITS.maxInputBytes],
    ['--limits=edge', EDGE_LIMITS.maxInputBytes],
    ['--limits=none', Number.POSITIVE_INFINITY],
  ] as const) {
    const x = io({ 'a.pptx': deck })
    const readFile = vi.fn(x.io.readFile)
    expect(await runCli(flag === undefined ? ['a.pptx'] : ['a.pptx', flag], { ...x.io, readFile })).toBe(0)
    expect(readFile).toHaveBeenCalledWith('a.pptx', max)
  }
  // The limits reach extract: 40 paragraphs of 60,000 characters pass the 2,000,000 characters of EDGE_LIMITS.
  const big = buildPptx({ slides: [{ shapes: shape.textBox(Array.from({ length: 40 }, () => 'x'.repeat(60_000))) }] })
  const edge = io({ 'big.pptx': big })
  expect(await runCli(['big.pptx', '--limits=edge', '--strict'], edge.io)).toBe(3)
  expect(edge.out.stderr).toContain('warning: OUTPUT_TRUNCATED ')
  const none = io({ 'big.pptx': big })
  expect(await runCli(['big.pptx', '--limits=none', '--strict'], none.io)).toBe(0)
})
it('--timeout gives up on a file that takes too long and goes on with the next', async () => {
  const x = io({ 'a.pptx': deck, 'b.pptx': deck })
  let calls = 0
  const timeout = vi.fn((_ms: number) =>
    calls++ === 0 ? AbortSignal.abort(new DOMException('timed out', 'TimeoutError')) : new AbortController().signal,
  )
  expect(await runCli(['--timeout=50', 'a.pptx', 'b.pptx'], { ...x.io, timeout })).toBe(1)
  expect(timeout.mock.calls).toEqual([[50], [50]])
  expect(x.out.stdout).toBe('==> b.pptx <==\nMerhaba\n')
  expect(x.out.stderr).toBe(
    'error: a.pptx: timed out after 50 ms\nnote: b.pptx: 1 hidden slide skipped; use --hidden\n',
  )
})
it('--timeout takes the largest delay a timer takes', async () => {
  const x = io({ 'a.pptx': deck })
  const timeout = vi.fn((_ms: number) => new AbortController().signal)
  expect(await runCli(['--timeout=2147483647', 'a.pptx'], { ...x.io, timeout })).toBe(0)
  expect(timeout.mock.calls).toEqual([[2147483647]])
})
it('--strict exits 3 for a partial result; with several files 2 wins over 1, and 1 over 3', async () => {
  const three = buildPptx({ slides: [{ shapes: shape.textBox(['a', 'b', 'c']) }] })
  const files = { 'ok.pptx': deck, 'part.pptx': three, 'bad.bin': enc('nope') }
  const run = async (...argv: string[]) => runCli(argv, io(files).io, { limits: { maxBlocks: 2 } })
  expect(await run('part.pptx')).toBe(0)
  expect(await run('part.pptx', '--strict')).toBe(3)
  expect(await run('--strict', 'ok.pptx', 'part.pptx')).toBe(3)
  expect(await run('--strict', 'part.pptx', 'bad.bin')).toBe(1)
  expect(await run('--strict', 'part.pptx', 'bad.bin', 'missing.pptx')).toBe(2)
})
// Review Focus 5
it('-- ends the options: a file whose name starts with a dash, and the same file twice', async () => {
  const x = io({ '-n.pptx': deck })
  expect(await runCli(['--hidden', '--', '-n.pptx', '-n.pptx'], x.io)).toBe(0)
  expect(x.out.stdout).toBe('==> -n.pptx <==\nMerhaba\n\ngizli\n\n==> -n.pptx <==\nMerhaba\n\ngizli\n')
  const y = io({ '-n.pptx': deck })
  expect(await runCli(['-n.pptx'], y.io)).toBe(2)
  expect(y.out.stderr).toBe(`error: unknown option -n.pptx\n${HINT}`)
})
it('a file that cannot be read does not stop the files after it', async () => {
  const x = io({ 'a.pptx': deck, 'b.xlsx': sheet })
  expect(await runCli(['a.pptx', 'missing.pptx', 'b.xlsx'], x.io)).toBe(2)
  expect(x.out.stdout).toBe('==> a.pptx <==\nMerhaba\n\n==> b.xlsx <==\nS\n\na\t1\nb | c\t2\n')
  expect(x.out.stderr).toBe(
    'note: a.pptx: 1 hidden slide skipped; use --hidden\nerror: cannot read missing.pptx: ENOENT\n',
  )
})
it('with several files each stderr line names its file: errors and warnings too', async () => {
  const notes = buildPptx({ slides: [{ shapes: shape.title('A'), notes: '<broken' }] })
  const x = io({ 'a.pptx': notes, 'bad.bin': enc('nope') })
  expect(await runCli(['a.pptx', 'bad.bin'], x.io)).toBe(1)
  expect(x.out.stdout).toBe('==> a.pptx <==\nA\n')
  expect(x.out.stderr).toMatch(
    /^warning: a\.pptx: PART_SKIPPED ppt\/notesSlides\/\S+ [^\n]+\nerror: bad\.bin: UNSUPPORTED_FORMAT: Unrecognized file\. This command reads DOCX, XLSX, XLSB and PPTX files\.\n$/,
  )
})
it('once stdout has failed no more files are read', async () => {
  const x = io({ 'a.pptx': deck, 'b.pptx': deck })
  const readFile = vi.fn(x.io.readFile)
  const stdout = vi.fn((_s: string) => false)
  expect(await runCli(['a.pptx', 'b.pptx'], { ...x.io, readFile, stdout })).toBe(0)
  expect([readFile.mock.calls.map(([path]) => path), stdout.mock.calls.length]).toEqual([['a.pptx'], 1])
})
it('reads stdin once among the files', async () => {
  const x = io({ '-': deck, 'b.xlsx': sheet })
  expect(await runCli(['-', 'b.xlsx'], x.io)).toBe(0)
  expect(x.out.stdout).toBe('==> stdin <==\nMerhaba\n\n==> b.xlsx <==\nS\n\na\t1\nb | c\t2\n')
  const twice = io({ '-': deck })
  expect(await runCli(['-', '-'], twice.io)).toBe(2)
  expect(twice.out.stderr).toBe(`error: "-" (stdin) can be given only once\n${HINT}`)
})

// D09
it('terminalSafe writes every control character but tab and line feed as U+FFFD; jsonSafe escapes U+007F to U+009F', () => {
  expect(terminalSafe('a\tb\nc\u0000d\u0008e\u000bf\u000dg\u001bh\u007fi\u0080j\u009fk l')).toBe(
    'a\tb\nc\ufffdd\ufffde\ufffdf\ufffdg\ufffdh\ufffdi\ufffdj\ufffdk l',
  )
  const json = JSON.stringify({ text: 'x\u0001y\u007fz\u0085w\u009fv ' })
  expect(jsonSafe(json)).toBe('{"text":"x\\u0001y\\u007fz\\u0085w\\u009fv "}')
  expect(JSON.parse(jsonSafe(json))).toEqual(JSON.parse(json))
})
it('a document with control characters prints U+FFFD in text mode and escapes them in JSON and JSON lines (D09)', async () => {
  // XML 1.0 allows U+007F to U+009F; the reader keeps them in the text.
  const doc = buildDocx({ body: w.p('<w:r><w:t>a&#x9B;b&#x7F;c</w:t></w:r>') })
  const text = io({ 'c.docx': doc })
  expect(await runCli(['c.docx'], text.io)).toBe(0)
  expect(text.out).toEqual({ stdout: 'a\ufffdb\ufffdc\n', stderr: '' })
  for (const format of ['json', 'jsonl'] as const) {
    const x = io({ 'c.docx': doc })
    expect(await runCli([`--format=${format}`, 'c.docx'], x.io), format).toBe(0)
    expect(x.out.stdout, format).not.toMatch(/[\u007f-\u009f]/)
    expect(x.out.stdout, format).toContain('a\\u009bb\\u007fc')
    const parsed = JSON.parse(x.out.stdout)
    expect((format === 'json' ? parsed : parsed.result).text, format).toBe('a\u009bb\u007fc')
  }
})

// Beyond the brief: the exact stderr of each failure kind, stdout kept clean, and the one-line guarantee.

/** The usage text, as --help prints it. */
async function usage(): Promise<string> {
  const x = io()
  await runCli(['--help'], x.io)
  return x.out.stdout
}

it('a usage error prints the reason and a pointer to --help, nothing on stdout', async () => {
  for (const argv of [[], ['a.pptx', '--bogus'], ['--on-output-limit=truncate', 'a.pptx']]) {
    const x = io({ 'a.pptx': deck, 'b.pptx': deck })
    expect(await runCli(argv, x.io), JSON.stringify(argv)).toBe(2)
    expect(x.out.stdout).toBe('')
    expect(x.out.stderr).toMatch(/^error: [^\n]+\nRun "js-officeparser --help" for the options\.\n$/)
  }
})
it('--on-output-limit with a value other than error names the option and the value it accepts', async () => {
  for (const value of ['truncate', 'ERROR', '']) {
    const x = io({ 'a.pptx': deck })
    expect(await runCli(['a.pptx', `--on-output-limit=${value}`], x.io), value).toBe(2)
    expect(x.out).toEqual({
      stdout: '',
      stderr: `error: --on-output-limit accepts only "error" (got "${value}")\n${HINT}`,
    })
  }
})
/** The usage text (Plan 16, Görev 10), line by line. */
const USAGE =
  'Usage: js-officeparser [options] <file|->...\n' +
  '       js-officeparser --help | --version\n' +
  '\n' +
  'Prints the text of DOCX, XLSX, XLSB and PPTX files. "-" reads one file from stdin.\n' +
  '\n' +
  '  --format=text|json|jsonl    text (default); json: the whole result of one file; jsonl: one JSON line per file\n' +
  '  --json                      the same as --format=json\n' +
  '  --table-text=tab|pipe|csv   how the cells of a table row are joined in the text (default: tab)\n' +
  '  --hidden                    include hidden text, slides and shapes (XLSX, XLSB: sheets, rows, columns)\n' +
  '  --comments                  Word documents: include comments\n' +
  '  --no-footnotes              leave out DOCX footnotes and endnotes\n' +
  '  --no-notes                  leave out PPTX speaker notes\n' +
  '  --no-headers-footers        leave out DOCX headers and footers and PPTX slide footers\n' +
  '  --limits=default|edge|none  the limits of each file: the default ones, the lower EDGE_LIMITS, or none\n' +
  '  --timeout=<ms>              give up on a file after this many milliseconds; it counts as a document error\n' +
  '  --on-output-limit=error     fail instead of truncating when an output limit is reached\n' +
  '  --strict                    exit 3 when a file was read only in part (status "partial")\n' +
  '  --libreoffice[=path]        convert legacy and OpenDocument files with LibreOffice: those without a native reader, and those the native reader finds corrupt (needs LibreOffice installed)\n' +
  '  --                          treat every argument after it as a file\n' +
  '  -h, --help                  print this help\n' +
  '  --version                   print the package version\n' +
  '\n' +
  'Exit codes: 0 success, 1 document error or timeout, 2 usage or I/O error, 3 partial result with --strict.\n' +
  'With several files: 2 if any had a usage or I/O error, else 1 if any had a document error, else 3 or 0.\n'
it('the usage is the text below', async () => {
  expect(await usage()).toBe(USAGE)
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
  expect(out.stdout).toBe(tt('S\n\na | 1\n'))
  expect(out.stderr).toBe(
    'warning: FORMULA_RESULT_MISSING xl/worksheets/sheet1.xml Formulas without a cached result are left empty; formulas are not evaluated\n' +
      'note: 1 hidden sheet, 1 hidden row skipped; use --hidden\n',
  )
})
it('--hidden adds the hidden sheet and row of an XLSX file', async () => {
  const { out, io: x } = io({ 'b.xlsx': book })
  expect(await runCli(['b.xlsx', '--hidden'], x)).toBe(0)
  expect(out.stdout).toBe(tt('S\n\na | 1\ng\n\nH\n\nh\n'))
})
it('the usage names the three formats it reads', async () => {
  expect(await usage()).toContain(
    '\nPrints the text of DOCX, XLSX, XLSB and PPTX files. "-" reads one file from stdin.\n',
  )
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
    /^Usage: js-officeparser \[options\] <file\|->\.\.\.\n[\s\S]*\nExit codes: 0 success, [^\n]+\n[^\n]+\n$/,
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
  for (const argv of [
    ['--help', '--bogus'],
    ['--bogus', '-h'],
    ['a.pptx', '--version', '--bogus'],
    ['-h', '--on-output-limit=truncate'],
    ['--help', '--libreoffice='],
  ]) {
    const x = io({ 'a.pptx': deck, 'b.pptx': deck })
    expect(await runCli(argv, x.io), JSON.stringify(argv)).toBe(2)
    expect(x.out.stdout).toBe('')
    expect(x.out.stderr).toMatch(/^error: [^\n]+\n/)
    expect(x.out.stderr.slice(x.out.stderr.indexOf('\n') + 1)).toBe(HINT)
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
    'error: UNSUPPORTED_FORMAT: PDF files are not read. Extract their text with a PDF engine; docs/pdf.md in this package shows how to combine one with js-officeparser.\n',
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

/**
 * An XLSB whose string table is one BrtBeginSst record: the part ends inside its block, so the native reader finds it
 * corrupt. The FAKE line is stored, so the fake soffice finds it.
 */
const broken = (command: string) =>
  buildXlsb({
    sst: ['a'],
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'isst', v: 0 }] }] }],
    extra: { 'xl/sharedStrings.bin': rec(159), 'fake.txt': fakeLine(command) },
    level: 0,
  })

describe.skipIf(process.platform === 'win32')('--libreoffice', () => {
  const doc = () => fakeDoc(`ok ${b64(minimalDocx())}`)
  it('converts a legacy file with the LibreOffice it finds', async () => {
    const locate = vi.fn(async () => FAKE_SOFFICE)
    const { out, io: x } = io({ 'a.doc': doc() }, locate)
    expect(await runCli(['a.doc', '--libreoffice'], x)).toBe(0)
    expect(out.stdout).toBe('Hello\n')
    expect(locate).toHaveBeenCalledWith(undefined)
  })
  it('passes the given path to the lookup', async () => {
    const locate = vi.fn(async () => FAKE_SOFFICE)
    const { io: x } = io({ 'a.doc': doc() }, locate)
    expect(await runCli(['a.doc', '--libreoffice=/opt/lo/soffice'], x)).toBe(0)
    expect(locate).toHaveBeenCalledWith('/opt/lo/soffice')
  })
  it('exits 2 with one error line when LibreOffice is not found', async () => {
    const a = io({ 'a.doc': doc() })
    expect(await runCli(['a.doc', '--libreoffice'], a.io)).toBe(2)
    expect(a.out).toEqual({
      stdout: '',
      stderr: 'error: LibreOffice was not found; install it or give its path with --libreoffice=<path>\n',
    })
    const b = io({ 'a.doc': doc() })
    expect(await runCli(['a.doc', '--libreoffice=/x/soffice'], b.io)).toBe(2)
    expect(b.out.stderr).toBe('error: LibreOffice was not found at /x/soffice\n')
  })
  it('a failed conversion is a document error', async () => {
    const { out, io: x } = io({ 'a.doc': fakeDoc('exit 1') }, async () => FAKE_SOFFICE)
    expect(await runCli(['a.doc', '--libreoffice'], x)).toBe(1)
    expect(out.stderr).toMatch(
      /^error: CONVERSION_FAILED: [^\n]* Cause: LibreOffice exited with code 1\. \(x{296}TAIL\)\n$/,
    )
  })
  it('never looks for LibreOffice without the flag', async () => {
    const locate = vi.fn(async () => FAKE_SOFFICE)
    const { io: x } = io({ 'a.pptx': deck }, locate)
    expect(await runCli(['a.pptx'], x)).toBe(0)
    expect(locate).not.toHaveBeenCalled()
  })
  it('--libreoffice= with an empty path is a usage error', async () => {
    const { out, io: x } = io({ 'a.doc': doc() })
    expect(await runCli(['a.doc', '--libreoffice='], x)).toBe(2)
    expect(out.stderr).toBe(`error: --libreoffice= needs a path\n${HINT}`)
  })
  it('treats an io without locateLibreOffice as LibreOffice not found', async () => {
    const { out, io: x } = io({ 'a.doc': doc() }, null)
    expect(await runCli(['a.doc', '--libreoffice'], x)).toBe(2)
    expect(out.stderr).toBe('error: LibreOffice was not found; install it or give its path with --libreoffice=<path>\n')
  })
  it('an interrupt stops LibreOffice, removes its folder and exits 130', async () => {
    const tmp = scratchDir()
    // Before TMPDIR changes: scratchDir() makes its folder in os.tmpdir(), and tmp must hold only the conversion's.
    const pids = join(scratchDir(), 'pids')
    vi.stubEnv('TMPDIR', tmp) // os.tmpdir() reads TMPDIR at each call
    const c = new AbortController()
    const { out, io: x } = io({ 'a.doc': fakeDoc(`hang ${pids}`) }, async () => FAKE_SOFFICE)
    const code = runCli(['a.doc', '--libreoffice'], x, { signal: c.signal })
    await waitUntil(() => existsSync(pids))
    // The fake soffice writes its pids after the conversion folder is made: the emptiness checked below means something.
    expect(readdirSync(tmp)).toEqual([expect.stringMatching(/^js-officeparser-/)])
    c.abort(new Error('interrupted by SIGINT'))
    expect(await code).toBe(130)
    expect(out).toEqual({ stdout: '', stderr: '' })
    await waitUntil(() => readPids(pids).every((p) => !alive(p)) && readdirSync(tmp).length === 0)
  })

  // Beyond the brief: the other moments an interrupt can come, the lookup's input, and no listener left behind.

  it('an interrupt while stdin is read exits 130 without an error line', async () => {
    const c = new AbortController()
    const x = io({}, async () => FAKE_SOFFICE)
    // src/cli.ts destroys stdin on an interrupt, so the read fails (Node: "Premature close").
    x.io.readStdin = () =>
      new Promise((_, reject) => {
        c.signal.addEventListener('abort', () => reject(new Error('Premature close')), { once: true })
      })
    const code = runCli(['-', '--libreoffice'], x.io, { signal: c.signal })
    c.abort(new Error('interrupted by SIGINT'))
    expect(await code).toBe(130)
    expect(x.out).toEqual({ stdout: '', stderr: '' })
  })
  it('an interrupt during the lookup exits 130, whether or not LibreOffice was found', async () => {
    for (const found of [undefined, FAKE_SOFFICE]) {
      const c = new AbortController()
      const x = io({ 'a.doc': doc() }, async () => {
        c.abort(new Error('interrupted by SIGTERM'))
        return found
      })
      expect(await runCli(['a.doc', '--libreoffice'], x.io, { signal: c.signal }), String(found)).toBe(130)
      expect(x.out, String(found)).toEqual({ stdout: '', stderr: '' })
    }
  })
  it('a signal that never aborts changes nothing, and runCli leaves no listener on it', async () => {
    const c = new AbortController()
    for (const [name, bytes, argv] of [
      ['a.doc', doc(), ['--libreoffice']],
      ['b.doc', fakeDoc('exit 1'), ['--libreoffice']],
      ['a.pptx', deck, []],
    ] as const) {
      const x = io({ [name]: bytes }, async () => FAKE_SOFFICE)
      expect(await runCli([name, ...argv], x.io, { signal: c.signal }), name).toBe(name === 'b.doc' ? 1 : 0)
    }
    expect(getEventListeners(c.signal, 'abort')).toEqual([])
  })
  it('the path not found is named on one line', async () => {
    const { out, io: x } = io({ 'a.doc': doc() })
    expect(await runCli(['a.doc', '--libreoffice=/x\n\u001b[2Jsoffice'], x)).toBe(2)
    expect(out).toEqual({ stdout: '', stderr: 'error: LibreOffice was not found at /x  [2Jsoffice\n' })
  })
  it('looks LibreOffice up only when a file needs the converter, and the last --libreoffice wins', async () => {
    const locate = vi.fn(async () => FAKE_SOFFICE)
    const missing = io({}, locate)
    expect(await runCli(['missing.doc', '--libreoffice'], missing.io)).toBe(2)
    expect(missing.out.stderr).toBe('error: cannot read missing.doc: ENOENT\n')
    expect(locate).not.toHaveBeenCalled()
    const x = io({ 'a.doc': doc() }, locate)
    expect(await runCli(['--libreoffice=/a/soffice', 'a.doc', '--libreoffice'], x.io)).toBe(0)
    expect(locate.mock.calls).toEqual([[undefined]])
  })
  it('an interrupt while stdout is backed up ends the run at once, with nothing more written', async () => {
    for (const argv of [
      ['a.pptx', '--libreoffice', '--json'],
      ['a.pptx', '--libreoffice'],
    ]) {
      const c = new AbortController()
      const x = io({ 'a.pptx': deck }, async () => FAKE_SOFFICE)
      const writes: string[] = []
      // A reader that stopped reading: stdout never drains.
      x.io.stdout = (s: string) => {
        writes.push(s)
        if (writes.length === 1) setImmediate(() => c.abort(new Error('interrupted by SIGINT')))
        return new Promise<void>(() => {})
      }
      expect(await runCli(argv, x.io, { signal: c.signal }), argv.join(' ')).toBe(130)
      expect(writes, argv.join(' ')).toHaveLength(1)
      // Text mode: the hidden-content note does not follow either.
      expect(x.out.stderr, argv.join(' ')).toBe('')
      expect(getEventListeners(c.signal, 'abort')).toEqual([])
    }
  })
  it('a file read natively never looks for LibreOffice', async () => {
    const locate = vi.fn(async () => undefined)
    const { out, io: x } = io({ 'a.pptx': deck }, locate)
    expect(await runCli(['a.pptx', '--libreoffice=/nope/soffice'], x)).toBe(0)
    expect(out.stdout).toBe('Merhaba\n')
    expect(locate).not.toHaveBeenCalled()
  })
  it('several files share one LibreOffice lookup', async () => {
    const locate = vi.fn(async () => FAKE_SOFFICE)
    const { out, io: x } = io({ 'a.doc': doc(), 'b.doc': doc() }, locate)
    expect(await runCli(['a.doc', 'b.doc', '--libreoffice'], x)).toBe(0)
    expect(locate).toHaveBeenCalledTimes(1)
    expect(out.stdout).toBe('==> a.doc <==\nHello\n\n==> b.doc <==\nHello\n')
  })
  it('LibreOffice not found fails only the files that need it', async () => {
    const { out, io: x } = io({ 'a.pptx': deck, 'b.doc': doc(), 'c.doc': doc() })
    expect(await runCli(['a.pptx', 'b.doc', 'c.doc', '--libreoffice'], x)).toBe(2)
    expect(out.stdout).toBe('==> a.pptx <==\nMerhaba\n')
    expect(out.stderr).toBe(
      'note: a.pptx: 1 hidden slide skipped; use --hidden\n' +
        'error: b.doc: LibreOffice was not found; install it or give its path with --libreoffice=<path>\n' +
        'error: c.doc: LibreOffice was not found; install it or give its path with --libreoffice=<path>\n',
    )
  })
  it('a legacy file without --libreoffice is told how to be read', async () => {
    const { out, io: x } = io({ 'a.doc': doc() })
    expect(await runCli(['a.doc'], x)).toBe(1)
    expect(out.stderr).toBe(
      'error: UNSUPPORTED_FORMAT: DOC files have no native reader. Convert the file to DOCX first, or run the command again with --libreoffice (needs LibreOffice installed).\n',
    )
  })
  it('the JSON formats name the cause of a failed conversion on stderr', async () => {
    for (const format of ['json', 'jsonl']) {
      const { out, io: x } = io({ 'a.doc': fakeDoc('exit 1') }, async () => FAKE_SOFFICE)
      expect(await runCli([`--format=${format}`, 'a.doc', '--libreoffice'], x), format).toBe(1)
      expect(out.stderr, format).toMatch(
        /^error: CONVERSION_FAILED: The converter failed to convert the DOC file\. Cause: LibreOffice exited with code 1\. \(x{296}TAIL\)\n$/,
      )
      const parsed = JSON.parse(out.stdout)
      expect((format === 'json' ? parsed : parsed.result).error.code, format).toBe('CONVERSION_FAILED')
    }
  })
  it('--timeout is also the time LibreOffice gets for a file', async () => {
    const { out, io: x } = io({ 'a.doc': fakeDoc('stall 5000') }, async () => FAKE_SOFFICE)
    // A signal that never aborts: only the converter's own timeout can end the conversion.
    const timeout = (_ms: number) => new AbortController().signal
    expect(await runCli(['a.doc', '--libreoffice', '--timeout=300'], { ...x, timeout })).toBe(1)
    expect(out.stderr).toBe(
      'error: CONVERSION_FAILED: The converter failed to convert the DOC file. Cause: LibreOffice did not finish within 300 ms; the process tree was killed.\n',
    )
  })
  it('a LibreOffice lookup that ends after its file timed out is not counted for the next file', async () => {
    let release = (): void => {}
    const gate = new Promise<void>((resolve) => {
      release = resolve
    })
    const first = new AbortController()
    // The lookup outlives the timeout of a.doc and ends while b.pdf is read.
    const locate = vi.fn(async () => {
      first.abort(new DOMException('timed out', 'TimeoutError'))
      await gate
      return undefined
    })
    const x = io({ 'a.doc': doc(), 'b.pdf': enc('%PDF-1.4') }, locate)
    let calls = 0
    const timeout = (_ms: number) => {
      if (calls++ === 0) return first.signal
      release()
      return new AbortController().signal
    }
    expect(await runCli(['--libreoffice', '--timeout=100', 'a.doc', 'b.pdf'], { ...x.io, timeout })).toBe(1)
    expect(x.out.stderr).toBe(
      'error: a.doc: timed out after 100 ms\n' +
        'error: b.pdf: UNSUPPORTED_FORMAT: PDF files are not read. Extract their text with a PDF engine; docs/pdf.md in this package shows how to combine one with js-officeparser.\n',
    )
  })
  it('a corrupt XLSB keeps its own error when LibreOffice is not found', async () => {
    const x = io({ 'a.xlsb': broken('exit 1') }, async () => undefined)
    expect(await runCli(['a.xlsb', '--libreoffice'], x.io)).toBe(1)
    expect(x.out).toEqual({
      stdout: '',
      stderr:
        'error: CORRUPT: The part ends inside a BIFF12 block\nwarning: CONVERSION_SKIPPED The converter returned no file.\n',
    })
  })
})

it('prints the text of an XLSB file and notes a hidden sheet', async () => {
  const b = buildXlsb({
    sheets: [
      {
        name: 'Sayfa1',
        rows: [
          {
            r: 1,
            cells: [
              { c: 1, t: 'st', v: 'Merhaba' },
              { c: 2, t: 'rk', v: 42 },
            ],
          },
        ],
      },
      { name: 'Gizli', state: 1, rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'x' }] }] },
    ],
  })
  const { out, io: x } = io({ 'a.xlsb': b })
  expect(await runCli(['a.xlsb'], x)).toBe(0)
  expect(out.stdout).toBe(tt('Sayfa1\n\nMerhaba | 42\n'))
  expect(out.stderr).toContain('note: 1 hidden sheet skipped; use --hidden\n')
})

describe.skipIf(process.platform === 'win32')('--libreoffice with XLSB', () => {
  it('leaves XLSB to the native reader', async () => {
    const b = buildXlsb({ sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'st', v: 'a' }] }] }] })
    const locate = vi.fn(async () => FAKE_SOFFICE)
    const { out, io: x } = io({ 'a.xlsb': b }, locate)
    expect(await runCli(['a.xlsb', '--json', '--libreoffice'], x)).toBe(0)
    const json = JSON.parse(out.stdout)
    expect([json.inputFormat, json.text, 'conversion' in json]).toEqual(['xlsb', 'S\n\na', false])
  })
  it('falls back to LibreOffice for an XLSB the native reader finds corrupt, and says so', async () => {
    const xlsx = buildXlsx({ sheets: [{ name: 'S', rows: [['kurtarıldı']] }] })
    const rescued = io({ 'a.xlsb': broken(`ok ${b64(xlsx)}`) }, async () => FAKE_SOFFICE)
    expect(await runCli(['a.xlsb', '--libreoffice'], rescued.io)).toBe(0)
    expect(rescued.out).toEqual({
      stdout: 'S\n\nkurtarıldı\n',
      stderr:
        'warning: PART_SKIPPED xl/sharedStrings.bin The file could not be read natively (The part ends inside a BIFF12 block); it was read through options.convert instead, so content may be missing\n',
    })
    const failed = io({ 'a.xlsb': broken('exit 1') }, async () => FAKE_SOFFICE)
    expect(await runCli(['a.xlsb', '--libreoffice'], failed.io)).toBe(1)
    expect(failed.out).toEqual({
      stdout: '',
      stderr:
        'error: CORRUPT: The part ends inside a BIFF12 block\nwarning: CONVERSION_SKIPPED The converter failed: LibreOffice exited with code 1.\n',
    })
  })
})
