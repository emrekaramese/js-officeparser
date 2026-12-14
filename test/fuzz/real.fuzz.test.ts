// Fuzzing from real files (roadmap v2 §5, K4): one part of a real OOXML or XLSB file is mutated at its element
// boundaries (a binary part: a few bytes), the archive is rebuilt, and the fuzz rule of check() must hold. How many
// runs are still read, and how many read something else than the file holds, is measured: the runs must reach the readers.
import { readdirSync, readFileSync } from 'node:fs'
import fc from 'fast-check'
import { strFromU8, unzipSync } from 'fflate'
import { EDGE_LIMITS, extract } from '../../src/index.ts'
import { mutateXml, xmlMutation } from '../helpers/mutate.ts'
import { zip } from '../helpers/zip.ts'
import { check, FUZZ, fuzzSeed } from './_check.ts'

const REAL = new URL('../fixtures/real/', import.meta.url)
const FILES = readdirSync(REAL)
  .filter((f) => /\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|xlsb|pptx|pptm|ppsx|ppsm|potx|potm)$/.test(f))
  .sort()
/** The parts a reader takes its text and structure from: mutated three times as often as the other XML parts. */
const CONTENT =
  /^(word\/(document|footnotes|endnotes|header\d*|footer\d*|comments|numbering|styles)\.xml|xl\/(workbook|sharedStrings|styles)\.xml|xl\/worksheets\/[^/]+\.xml|xl\/drawings\/[^/]+\.xml|ppt\/(presentation\.xml|slides\/[^/]+\.xml|notesSlides\/[^/]+\.xml|diagrams\/[^/]+\.xml))$/
const flip = fc.tuple(fc.nat(1_000_000), fc.integer({ min: 0, max: 255 }))

interface Tally {
  runs: number
  read: number
  changed: number
}

async function fuzzFile(name: string, seed: number): Promise<Tally> {
  const bytes = readFileSync(new URL(name, REAL))
  const parts = unzipSync(bytes)
  const names = Object.keys(parts).sort()
  const xml = names.filter((n) => /\.(xml|rels)$/.test(n))
  const content = xml.filter((n) => CONTENT.test(n))
  const binary = names.filter((n) => n.endsWith('.bin') && !/vbaProject|printerSettings/.test(n))
  const targets = [...content, ...content, ...content, ...xml, ...binary, ...binary, ...binary]
  const base = (await extract(bytes, { limits: EDGE_LIMITS })).text
  const tally: Tally = { runs: 0, read: 0, changed: 0 }
  await fc.assert(
    fc.asyncProperty(
      fc.constantFrom(...targets),
      fc.array(xmlMutation, { minLength: 1, maxLength: 3 }),
      fc.array(flip, { minLength: 1, maxLength: 4 }),
      fc.constantFrom(0 as const, 6 as const),
      async (target, mutations, flips, level) => {
        const next: Record<string, string | Uint8Array> = { ...parts }
        const part = parts[target] as Uint8Array
        if (target.endsWith('.bin')) {
          const b = part.slice()
          for (const [at, value] of flips) if (b.length > 0) b[at % b.length] = value
          next[target] = b
        } else next[target] = mutations.reduce(mutateXml, strFromU8(part))
        const r = await check(zip(next, { level }))
        tally.runs++
        if (r.status === 'error') return
        tally.read++
        if (r.text !== base) tally.changed++
      },
    ),
    { ...FUZZ, ...fuzzSeed(process.env, seed) },
  )
  return tally
}

describe('real files with one part mutated at its element boundaries', () => {
  it.each(FILES)('%s: never fails, and most runs are still read', async (name) => {
    const t = await fuzzFile(name, 2_014_001)
    expect(t.read / t.runs).toBeGreaterThanOrEqual(0.8)
  })
  it('the mutations change what is read, so the runs reach the readers', async () => {
    const t = await fuzzFile('libreoffice-features.docx', 2_014_002)
    expect(t.changed / t.runs).toBeGreaterThanOrEqual(0.1)
  })
})
