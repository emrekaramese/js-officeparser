import { runCli } from '../../../src/cli/run.ts'
import { enc } from '../../helpers/common.ts'
import { buildPptx, REL, shape } from '../../helpers/pptx.ts'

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

it('a usage error prints the reason and the usage on stderr, nothing on stdout', async () => {
  for (const argv of [[], ['a.pptx', '--bogus'], ['a.pptx', 'b.pptx'], ['--on-output-limit=truncate', 'a.pptx']]) {
    const x = io({ 'a.pptx': deck, 'b.pptx': deck })
    expect(await runCli(argv, x.io), JSON.stringify(argv)).toBe(2)
    expect(x.out.stdout).toBe('')
    expect(x.out.stderr).toMatch(/^error: .+\nUsage: js-officeparser <file\|-> /)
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
