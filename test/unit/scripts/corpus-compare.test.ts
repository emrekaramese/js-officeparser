// The corpus comparison (scripts/corpus-compare.mjs) with a stand-in for the readers: no dist and no LibreOffice.
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { compareOne, entryOf, main, read, summarizeCompare } from '../../../scripts/corpus-compare.mjs'
import { enc } from '../../helpers/common.ts'

it('compares one reference with our text, by the rules of the reader and of the family', () => {
  const o = { reader: 'lo-bridge', extension: 'docx', deleted: '' }
  expect(compareOne('alpha beta', 'alpha beta gamma', o)).toEqual({ words: 3, missing: ['gamma'], extra: [] })
  expect(compareOne('First step', '1. First step', o)).toEqual({ words: 3, missing: ['1'], extra: [] })
  // a spreadsheet: only the words with a letter, for every reader
  expect(compareOne('alpha beta 7', 'alpha 42', { ...o, extension: 'xlsx' })).toEqual({
    words: 1,
    missing: [],
    extra: ['beta'],
  })
  // the direct export: labels, anchors and tracked deletions are taken out
  expect(
    compareOne('First step', '\uFEFF  1. First step1 gone', {
      reader: 'lo-direct',
      extension: 'docx',
      deleted: 'gone',
    }),
  ).toEqual({ words: 3, missing: [], extra: ['step'] })
  // the direct rules need a family: a presentation falls back to the plain comparison
  expect(compareOne('a', 'a b', { reader: 'lo-direct', extension: 'pptx', deleted: '' })).toEqual({
    words: 2,
    missing: ['b'],
    extra: [],
  })
})

const X = entryOf(
  'x.docx',
  enc('not a zip'),
  { status: 'ok', text: 'one two' },
  {
    r1: { status: 'ok', text: 'one two three four' },
    r2: { status: 'ok', text: 'one three three' },
    r3: { status: 'timeout', text: '' },
  },
)
it('builds the entry of a file: each reader, and what at least two of them have that we lack', () => {
  expect(X).toEqual({
    ours: { status: 'ok', words: 2 },
    readers: {
      r1: { status: 'ok', words: 4, missing: 2, extra: 0, missingSample: ['three', 'four'], extraSample: [] },
      r2: { status: 'ok', words: 3, missing: 2, extra: 1, missingSample: ['three', 'three'], extraSample: ['two'] },
      r3: { status: 'timeout', words: 0, missing: 0, extra: 0, missingSample: [], extraSample: [] },
    },
    agreedMissing: 1,
    agreedSample: ['three'],
  })
})
it('summarizes per reader and lists the files to look at first', () => {
  const Y = entryOf(
    'y.docx',
    enc(''),
    { status: 'failed', text: '' },
    { r1: { status: 'ok', text: 'p q' }, r2: { status: 'failed', text: '' } },
  )
  expect(summarizeCompare({ 'x.docx': X, 'y.docx': Y })).toEqual({
    files: 2,
    agreedMissing: 1,
    readers: {
      r1: { files: 2, ok: 2, words: 6, missing: 4, extra: 0, recall: 0.3333 },
      r2: { files: 2, ok: 1, words: 3, missing: 2, extra: 1, recall: 0.3333 },
      r3: { files: 1, ok: 0, words: 0, missing: 0, extra: 0, recall: 1 },
    },
    top: [
      { file: 'x.docx', agreedMissing: 1, missing: 2 },
      { file: 'y.docx', agreedMissing: 0, missing: 2 },
    ],
  })
})

// A stand-in for scripts/corpus-readers.mjs: plain JavaScript, so that it also runs on the lowest supported Node.
const FAKE_READERS = `
import { readFileSync } from 'node:fs'
const [reader, file] = process.argv.slice(2)
const say = readFileSync(file, 'utf8').trim()
if (reader === 'slow') for (;;);
if (reader === 'dies') process.exit(3)
if (reader === 'garbage') { process.stdout.write('not json\\n'); process.exit(0) }
const unreadable = say === 'unreadable' && reader === 'ours'
const text = reader === 'ours' ? say : reader === 'echo' ? say + ' extra' : 'other words extra'
process.stdout.write(JSON.stringify({ status: unreadable ? 'failed' : 'ok', text: unreadable ? '' : text }) + '\\n')
`
describe.skipIf(process.platform === 'win32')('readers in processes of their own', () => {
  let tmp: string
  let script: string
  let dir: string
  beforeAll(() => {
    tmp = mkdtempSync(join(tmpdir(), 'js-officeparser-compare-'))
    script = join(tmp, 'readers.mjs')
    writeFileSync(script, FAKE_READERS)
    dir = join(tmp, 'corpus')
    mkdirSync(dir)
    writeFileSync(join(dir, 'a.docx'), 'alpha beta')
    writeFileSync(join(dir, 'b.xlsx'), 'unreadable')
    writeFileSync(join(dir, 'c.txt'), 'left out by --ext')
  })
  afterAll(() => rmSync(tmp, { recursive: true, force: true }))

  it('a reader that dies, prints no result or runs past its time limit has failed or timed out', {
    timeout: 60_000,
  }, async () => {
    const file = join(dir, 'a.docx')
    expect(await read(script, 'echo', file, 10_000)).toEqual({ status: 'ok', text: 'alpha beta extra' })
    expect(await read(script, 'dies', file, 10_000)).toEqual({ status: 'failed', text: '' })
    expect(await read(script, 'garbage', file, 10_000)).toEqual({ status: 'failed', text: '' })
    expect(await read(script, 'slow', file, 300)).toEqual({ status: 'timeout', text: '' })
  })
  it('the command compares every file of the chosen extensions and writes compare.json', {
    timeout: 60_000,
  }, async () => {
    const out = join(tmp, 'compare.json')
    const lines: string[] = []
    const args = [
      '--dir',
      dir,
      '--ext',
      'docx,xlsx',
      '--readers',
      'echo,other',
      '--readers-script',
      script,
      '--out',
      out,
      '--jobs',
      '2',
    ]
    expect(await main(args, (line) => lines.push(line))).toBe(0)
    expect(lines).toEqual([
      '2/2',
      'echo: 2/2 files read, 5 words, 3 missing here, 0 only here, recall 0.4',
      'other: 2/2 files read, 6 words, 6 missing here, 2 only here, recall 0',
      'missing against at least two readers: 2',
    ])
    const compare = JSON.parse(readFileSync(out, 'utf8'))
    expect([compare.schema, compare.readers, Object.keys(compare.files)]).toEqual([
      1,
      ['echo', 'other'],
      ['a.docx', 'b.xlsx'],
    ])
    expect(compare.files['a.docx']).toEqual({
      ours: { status: 'ok', words: 2 },
      readers: {
        echo: { status: 'ok', words: 3, missing: 1, extra: 0, missingSample: ['extra'], extraSample: [] },
        other: {
          status: 'ok',
          words: 3,
          missing: 3,
          extra: 2,
          missingSample: ['other', 'words', 'extra'],
          extraSample: ['alpha', 'beta'],
        },
      },
      agreedMissing: 1,
      agreedSample: ['extra'],
    })
    expect(compare.files['b.xlsx'].ours).toEqual({ status: 'failed', words: 0 })
  })
  it('exits 2 on a wrong call', async () => {
    const lines: string[] = []
    expect(await main(['--bogus'], (line) => lines.push(line))).toBe(2)
    expect(lines[0]).toBe(
      'usage: node scripts/corpus-compare.mjs [--dir <folder>] [--ext <a,b,…>] [--unexplained] [--readers <r1,r2,…>] [--jobs <n>] [--out <file>] [--readers-script <file>]',
    )
    expect(await main(['--dir', join(tmp, 'none')], (line) => lines.push(line))).toBe(2)
    expect(lines.at(-1)).toBe('the corpus folder does not exist')
  })
})
