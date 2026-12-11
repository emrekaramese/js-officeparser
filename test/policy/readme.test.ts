import { readFileSync } from 'node:fs'
import { inflateSync } from 'fflate'
import { NATURAL_TARGET } from '../../src/core/run.ts'
import type { ExtractOptions, ExtractResult } from '../../src/index.ts'
import { extract } from '../../src/index.ts'
import { asSuccess, enc, minimalDocx, minimalXlsx } from '../helpers/common.ts'
import { buildFiles, buildPptx, shape } from '../helpers/pptx.ts'
import { rawZip } from '../helpers/raw-zip.ts'

const README = readFileSync(new URL('../../README.md', import.meta.url), 'utf8')
const CHANGELOG = readFileSync(new URL('../../CHANGELOG.md', import.meta.url), 'utf8')

/** The first ```js block of the README section headed `heading`. */
function codeBlock(heading: string): string {
  const section = README.split(/^## /m).find((s) => s.startsWith(heading))
  const block = section?.match(/^```js\n([\s\S]*?)^```$/m)?.[1]
  if (block === undefined) throw new Error(`no js code block under "## ${heading}"`)
  return block
}

/**
 * The README's fflate recipe for runtimes without DecompressionStream: the function its example passes as
 * `inflateRaw`, evaluated as written, with fflate's inflateSync in scope.
 */
function readmeInflateRaw(): NonNullable<ExtractOptions['inflateRaw']> {
  const code = codeBlock('Runtimes without DecompressionStream')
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

describe('README: Install', () => {
  // Spec §13: the README gives the install size. npm pack reports it (unpacked size and file count); size-limit gives
  // what a bundle adds. The changelog the README points to ships in the package.
  it('states the install size, the bundle sizes and links the changelog, which the package ships', () => {
    const install = README.split(/^## /m).find((s) => s.startsWith('Install\n'))
    expect(install).toMatch(/\b\d+(\.\d+)? kB unpacked, in \d+ files\b/)
    expect(install).toMatch(/\| `js-officeparser` +\| \d+\.\d\d kB \|/)
    expect(install).toMatch(/\| `js-officeparser\/pptx` +\| \d+\.\d\d kB \|/)
    expect(README).toMatch(/\[changelog\]\(CHANGELOG\.md\)/)
    const pkg = JSON.parse(readFileSync(new URL('../../package.json', import.meta.url), 'utf8'))
    expect(pkg.files).toEqual(['dist', 'CHANGELOG.md'])
  })
})

describe('CHANGELOG', () => {
  it('claims the convert hook only for the formats whose converted file the root entry reads', async () => {
    const targets: Array<[string, Uint8Array]> = [
      ['docx', minimalDocx()],
      ['xlsx', minimalXlsx()],
      ['pptx', buildPptx({ slides: [] })],
    ]
    const read = new Set<string>()
    for (const [format, file] of targets) {
      const result = await extract(file)
      if (result.status !== 'error' || result.error.code !== 'UNSUPPORTED_FORMAT') read.add(format)
    }
    const converted = Object.entries(NATURAL_TARGET).filter(([, to]) => read.has(to))
    expect(converted.map(([from]) => from)).toEqual(['ppt', 'odp'])

    const release = CHANGELOG.split(/^## /m).find((s) => s.startsWith('2.0.0-alpha.0\n'))
    const line = release?.split('\n').find((l) => l.includes('`convert` hook'))
    if (line === undefined) throw new Error('no line on the convert hook under ## 2.0.0-alpha.0')
    const named = Object.keys(NATURAL_TARGET).filter((f) => new RegExp(`\\b${f.toUpperCase()}\\b`).test(line))
    expect(named, line).toEqual(converted.map(([from]) => from))
  })
})
