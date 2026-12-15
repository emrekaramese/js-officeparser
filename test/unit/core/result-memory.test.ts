// Node only (test/helpers/heap.ts exposes the garbage collector): the output holds memory proportional to its length.
import { resolveOptions } from '../../../src/api/options.ts'
import { ResultBuilder } from '../../../src/core/result.ts'
import { cellLine, normalizeText, tableLine } from '../../../src/text/normalize.ts'
import { MiB, peakBytes, retainedBytes } from '../../helpers/heap.ts'

const src = { format: 'pptx' as const, slide: 1, hidden: false, part: 'slide' as const }
const SHY = String.fromCharCode(0xad) // soft hyphen, named as the formatter would write its escape literally

/** The memory retained by keeping what `make` returns for `n` values of `i`. */
function retained(make: (i: number) => unknown, n = 64): number {
  const before = retainedBytes()
  const kept: unknown[] = []
  for (let i = 0; i < n; i++) kept.push(make(i))
  const grown = retainedBytes() - before
  expect(kept).toHaveLength(n)
  return grown
}

/** About 1 MiB of text that normalizes to a 24-character string; `i % 4` picks how. */
function shrinking(i: number): string {
  const tail = `tail of the paragraph ${i % 10}`
  switch (i % 4) {
    case 0:
      return `${'\n'.repeat(MiB)}${tail}`
    case 1:
      return `${SHY.repeat(MiB)}${tail}`
    case 2:
      return `${' \t'.repeat(MiB / 2)}${tail}`
    default:
      return `${tail}${'\r\n'.repeat(MiB / 2)}`
  }
}

/** About 1 MiB of text that normalizes to about 1 MiB through many small replacements, or joined from runs. */
function rope(i: number): string {
  switch (i % 3) {
    case 0:
      return `${i}${'word\t'.repeat(MiB / 5)}`
    case 1:
      return `${i}${'line\r\n'.repeat(MiB / 6)}`
    default: {
      let s = `${i}`
      for (let k = 0; k < MiB / 4; k++) s += 'runs'
      return s
    }
  }
}

it('normalizeText keeps nothing of a large input that normalizes to a short string', () => {
  // The control shows that this engine keeps the parent of a plain trim alive, so the test can see the difference.
  expect(retained((i) => shrinking(i * 4).trim())).toBeGreaterThanOrEqual(48 * MiB)
  for (let shape = 0; shape < 4; shape++)
    expect(retained((i) => normalizeText(shrinking(i * 4 + shape)))).toBeLessThan(16 * MiB)
})

it('normalizeText and tableLine return flat strings, not ropes many times their length', () => {
  // The control shows that a replace result costs many times its 1 MiB here, so the test can see the difference.
  expect(retained((i) => rope(i * 3).replace(/\t/g, ' '), 16)).toBeGreaterThanOrEqual(64 * MiB)
  for (let shape = 0; shape < 3; shape++)
    expect(retained((i) => normalizeText(rope(i * 3 + shape)), 16)).toBeLessThan(32 * MiB)
  expect(retained((i) => cellLine(`${i}${'cell\n'.repeat(MiB / 5)}`), 16)).toBeLessThan(32 * MiB)
  // A cell of many '|' or '"' is escaped into a flat string too: replaceAll would make a rope of a node per match.
  expect(retained((i) => tableLine([`${i}${'cell|'.repeat(MiB / 5)}`, 'x'], 'pipe'), 16)).toBeLessThan(32 * MiB)
  expect(retained((i) => tableLine([`${i}${'cell|'.repeat(MiB / 5)}`], 'pipe'), 16)).toBeLessThan(32 * MiB)
  expect(retained((i) => tableLine([`${i}${'cell"'.repeat(MiB / 5)}`], 'csv'), 16)).toBeLessThan(32 * MiB)
})

it('the builder holds memory proportional to its output: texts, capped paths and cut tables', () => {
  const one = new ResultBuilder('pptx', resolveOptions({}))
  const big = (i: number) => `${'p'.repeat(MiB)}${i}`
  expect(retained((i) => one.add({ kind: 'paragraph', text: shrinking(i), path: [big(i)], source: src }))).toBeLessThan(
    16 * MiB,
  )
  expect(retained((i) => one.add({ kind: 'paragraph', text: rope(i), path: [], source: src }), 16)).toBeLessThan(
    32 * MiB,
  )
  expect(one.finish({}).blocks).toHaveLength(80)

  const cut = resolveOptions({ limits: { maxOutputChars: 100 } })
  expect(
    retained(() => {
      const b = new ResultBuilder('pptx', cut)
      b.addTable({ rows: [['a short first row'], ['y'.repeat(MiB)]], path: [], source: src })
      return b
    }),
  ).toBeLessThan(16 * MiB)
})

it('normalizeText and tableLine use about the size of their input and output while they run', () => {
  // 4 Mi characters with a tab every other one, and a cell with a line break every other one: one pass over the text,
  // joined from pieces, costs about the 4 MiB result twice; whole-text global replaces kept over 100 MiB live here.
  const tabs = 'a\tb\t'.repeat(MiB)
  const lines = 'a\nb\n'.repeat(MiB)
  let text = ''
  expect(peakBytes(() => (text = normalizeText(tabs)))).toBeLessThan(24 * MiB)
  expect(text === `${'a b '.repeat(MiB - 1)}a b`).toBe(true)
  expect(peakBytes(() => (text = tableLine([lines, 'x'], 'pipe')))).toBeLessThan(24 * MiB)
  expect(text === `${'a b '.repeat(MiB - 1)}a b | x`).toBe(true)
})

it('a skipped part named by megabytes of characters is remembered and shown in about a kilobyte', () => {
  // 32 names of 1 MiB that differ only at their end: 32 warnings. Kept whole, their keys held 32 MiB.
  const names = Array.from({ length: 32 }, (_, i) => `${'x'.repeat(MiB)}${i}`)
  for (const name of names) name.indexOf('!') // flattens it
  const b = new ResultBuilder('pptx', resolveOptions({}))
  const grown = retained(() => {
    for (const name of names) b.skipPart(name, 'Part not found')
    for (const name of names) b.skipPart(name, 'Part not found')
    return b
  }, 1)
  const r = b.finish({})
  expect(r.warnings.map((w) => w.part)).toEqual(names.map((name) => `${name.slice(0, 1024)}…`))
  expect(grown).toBeLessThan(2 * MiB)
})

it('handOver copies no block: handing 200,000 blocks over costs about their text', () => {
  const b = new ResultBuilder('pptx', resolveOptions({}))
  for (let i = 0; i < 200_000; i++)
    b.add({ kind: 'paragraph', text: `paragraph number ${i % 10}`, path: [], source: src })
  let r: unknown
  expect(
    peakBytes(() => {
      r = b.handOver({})
    }),
  ).toBeLessThan(10 * MiB)
  expect(r).toBeDefined()
})

it('thousands of distinct skipped parts with long names: the first 1,000 are named, in bounded memory', () => {
  // 5,000 missing parts named by 1,100 characters that differ only at their end. Each name was shown in two-byte
  // characters (its ellipsis) and remembered by a key of as many: about 4 KiB each, 21 MiB in all.
  const names = Array.from({ length: 5000 }, (_, i) => `ppt/diagrams/${'x'.repeat(1100)}${i}.xml`)
  for (const name of names) name.indexOf('!') // flattens it
  const b = new ResultBuilder('pptx', resolveOptions({}))
  const grown = retained(() => {
    for (const name of names) b.skipPart(name, 'Part not found')
    for (const name of names) b.skipPart(name.toUpperCase(), 'Part not found')
    return b
  }, 1)
  expect(grown).toBeLessThan(3 * MiB)
  const r = b.finish({})
  expect(r.status).toBe('partial')
  expect(r.warnings.slice(0, 1000).map((w) => w.part)).toEqual(names.slice(0, 1000).map((n) => `${n.slice(0, 1024)}…`))
  expect(r.warnings.slice(1000)).toEqual([
    { code: 'PART_SKIPPED', message: 'More parts could not be read and were skipped; only the first 1,000 are named' },
  ])
})
