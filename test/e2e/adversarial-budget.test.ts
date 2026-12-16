// The same pattern in every reader: what a reader holds is charged to maxHeldBytes (roadmap v2 §6.9).
import { HELD } from '../../src/core/budget.ts'
import { MAX_PATTERNS, parsePattern, patternBytes } from '../../src/formats/sheet/numfmt.ts'
import { extract } from '../../src/index.ts'
import { contentTypesDocx } from '../helpers/adversarial.ts'
import { asFailure, asSuccess } from '../helpers/common.ts'
import { buildDocx, w } from '../helpers/docx.ts'
import { buildPptx, dataModelXml, REL, SMARTART_REL_ID, shape, smartArtDeck } from '../helpers/pptx.ts'
import { buildXlsb, xlsbFiles } from '../helpers/xlsb.ts'
import { buildXlsx, smartArtParts, xdr } from '../helpers/xlsx.ts'
import { zip } from '../helpers/zip.ts'

const KiB = 1024
const LIMIT = 256 * KiB
const opts = { limits: { maxHeldBytes: LIMIT } }
/** Items of `cost` bytes that go over LIMIT, and that fit in half of it. */
const over = (cost: number): number => Math.ceil(LIMIT / cost) + 64
const fits = (cost: number): number => Math.floor(LIMIT / 2 / cost)
const exceeded = (part: string) => ({
  code: 'LIMIT_EXCEEDED',
  message: `The document makes the reader hold more than maxHeldBytes (${LIMIT} bytes); the limit was reached in part "${part}"`,
  part,
  limit: 'maxHeldBytes',
})

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

describe('shared strings are charged in both workbook formats', () => {
  const xlsx = (n: number) =>
    buildXlsx({
      sst: `<sst xmlns="${NS}">${'<si><t>a</t></si>'.repeat(n)}</sst>`,
      sheets: [{ name: 'S', rows: [[{ t: 's', v: '0' }]] }],
    })
  const xlsb = (n: number) =>
    buildXlsb({
      sst: Array.from({ length: n }, () => 'a'),
      sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'isst', v: 0 }] }] }],
    })
  it.each([
    ['xlsx', xlsx, 'xl/sharedStrings.xml'],
    ['xlsb', xlsb, 'xl/sharedStrings.bin'],
  ] as const)('%s', async (_format, build, part) => {
    const cost = HELD.sharedString + 2
    expect(asSuccess(await extract(build(fits(cost)), opts)).text).toBe('S\n\na')
    expect(asFailure(await extract(build(over(cost)), opts)).error).toEqual(exceeded(part))
  })
  it('a longer string costs more: two bytes a character', async () => {
    const long = 'x'.repeat(1000)
    const n = Math.ceil(LIMIT / (HELD.sharedString + 2000)) + 4
    const sst = `<sst xmlns="${NS}">${`<si><t>${long}</t></si>`.repeat(n)}</sst>`
    const r = await extract(buildXlsx({ sst, sheets: [{ name: 'S', rows: [[{ t: 's', v: '0' }]] }] }), opts)
    expect(asFailure(r).error).toEqual(exceeded('xl/sharedStrings.xml'))
  })
})

describe('cell formats are charged in both workbook formats', () => {
  const xlsx = (n: number) =>
    buildXlsx({
      styles: `<styleSheet xmlns="${NS}"><cellXfs>${'<xf/>'.repeat(n)}</cellXfs></styleSheet>`,
      sheets: [{ name: 'S', rows: [[1]] }],
    })
  const xlsb = (n: number) =>
    buildXlsb({
      xfs: Array.from({ length: n }, () => 0),
      sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'rk', v: 1 }] }] }],
    })
  it.each([
    ['xlsx', xlsx, 'xl/styles.xml'],
    ['xlsb', xlsb, 'xl/styles.bin'],
  ] as const)('%s', async (_format, build, part) => {
    expect(asSuccess(await extract(build(fits(HELD.cellFormat)), opts)).text).toBe('S\n\n1')
    expect(asFailure(await extract(build(over(HELD.cellFormat)), opts)).error).toEqual(exceeded(part))
  })
  it('custom number formats are charged too', async () => {
    const n = over(HELD.numberFormat)
    const numFmts = Array.from({ length: n }, (_, i) => `<numFmt numFmtId="${200 + i}" formatCode="0"/>`).join('')
    const styles = `<styleSheet xmlns="${NS}"><numFmts>${numFmts}</numFmts><cellXfs><xf/></cellXfs></styleSheet>`
    const r = await extract(buildXlsx({ styles, sheets: [{ name: 'S', rows: [[1]] }] }), opts)
    expect(asFailure(r).error).toEqual(exceeded('xl/styles.xml'))
  })
})

describe('the patterns of number formats are charged in both workbook formats (XP-3)', () => {
  // A section with as much as a pattern holds: 64 characters of text on each side, 64 integer placeholders, 30 decimals.
  const side = `"${'é'.repeat(64)}"`
  const section = `${side}${'0'.repeat(64)}.${'0'.repeat(30)}${side}`
  const code = `${section};${section};${section}`
  const cost = HELD.numberFormat + patternBytes(parsePattern(code) ?? expect.unreachable())
  const xlsx = (n: number) =>
    buildXlsx({
      styles: {
        numFmts: Array.from({ length: n }, (_, i): [number, string] => [200 + i, code]),
        xfs: [0, 200],
      },
      sheets: [{ name: 'S', rows: [[{ v: '1', s: 1 }]] }],
    })
  const xlsb = (n: number) =>
    buildXlsb({
      numFmts: Array.from({ length: n }, (_, i) => [200 + i, code] as const),
      xfs: [0, 200],
      sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'rk', v: 1, s: 1 }] }] }],
    })
  it.each([
    ['xlsx', xlsx, 'xl/styles.xml'],
    ['xlsb', xlsb, 'xl/styles.bin'],
  ] as const)('%s', async (_format, build, part) => {
    // MAX_PATTERNS such patterns go over the limit; their 64 bytes a format alone would not.
    expect([fits(cost) < MAX_PATTERNS, MAX_PATTERNS * HELD.numberFormat < LIMIT]).toEqual([true, true])
    const text = asSuccess(await extract(build(fits(cost)), opts)).text
    expect(text).toBe(`S\n\n${'é'.repeat(64)}${'0'.repeat(63)}1.${'0'.repeat(30)}${'é'.repeat(64)}`)
    expect(asFailure(await extract(build(MAX_PATTERNS), opts)).error).toEqual(exceeded(part))
  })
})

describe('a SmartArt data model is charged wherever the diagram lives', () => {
  const cost = HELD.diagramPoint + HELD.diagramConnection
  /** A model of one doc point and `n` nodes with text, each a child of the doc point. */
  const model = (n: number) =>
    dataModelXml({
      data: [{ type: 'doc' }, ...Array.from({ length: n }, (_, i) => ({ text: `m${i}` }))],
      cxn: Array.from({ length: n }, (_, i) => ({ src: 0, dest: i + 1 })),
    })
  const pptx = (n: number) => buildPptx(smartArtDeck({ rawData: model(n) }))
  const xlsx = (n: number) => {
    const sa = smartArtParts({ rawData: model(n) })
    return buildXlsx({
      sheets: [{ name: 'S', rows: [['a']], drawing: xdr.smartArt(), drawingRels: sa.rels }],
      extra: sa.files,
    })
  }
  const docx = (n: number) => buildDocx({ body: w.para('gövde'), smartArt: { rawData: model(n) } })
  it.each([
    ['pptx', pptx, 'ppt/diagrams/data1.xml'],
    ['xlsx', xlsx, 'xl/diagrams/data1.xml'],
    ['docx', docx, 'word/diagrams/data1.xml'],
  ] as const)('%s', async (_format, build, part) => {
    expect(asSuccess(await extract(build(fits(cost)), opts)).status).toBe('ok')
    expect(asFailure(await extract(build(over(cost)), opts)).error).toEqual(exceeded(part))
  })
  it('gives the charge back once a diagram is read: two diagrams of two thirds of the limit each are read', async () => {
    const n = Math.floor(((2 / 3) * LIMIT) / cost)
    const deck = smartArtDeck({ rawData: model(n) })
    const second = {
      shapes: shape.smartArt(),
      rels: [{ id: SMARTART_REL_ID.dm, type: REL.diagramData, target: '../diagrams/data2.xml' }],
    }
    const bytes = buildPptx({
      slides: [...deck.slides, second],
      extra: { ...deck.extra, 'ppt/diagrams/data2.xml': model(n) },
    })
    const r = asSuccess(await extract(bytes, opts))
    expect([r.status, r.blocks.length]).toEqual(['ok', 2 * n])
  })
})

describe('Word styles and numbering definitions are charged', () => {
  const styles = (n: number) =>
    Array.from({ length: n }, (_, i) => `<w:style w:type="paragraph" w:styleId="s${i}"/>`).join('')
  const nums = (n: number) =>
    Array.from({ length: n }, (_, i) => `<w:num w:numId="${i + 1}"><w:abstractNumId w:val="0"/></w:num>`).join('')
  const abstracts = (n: number) =>
    Array.from(
      { length: n },
      (_, i) =>
        `<w:abstractNum w:abstractNumId="${i}"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>`,
    ).join('')
  const doc = (spec: { styles?: string; numbering?: string }) => buildDocx({ body: w.para('metin'), ...spec })
  it.each([
    ['styles', (n: number) => doc({ styles: styles(n) }), HELD.wordStyle, 'word/styles.xml'],
    ['numbering instances', (n: number) => doc({ numbering: nums(n) }), HELD.wordNum, 'word/numbering.xml'],
    [
      'abstract numberings and their levels',
      (n: number) => doc({ numbering: abstracts(n) }),
      HELD.wordNum + HELD.wordLevel,
      'word/numbering.xml',
    ],
  ] as const)('%s', async (_what, build, cost, part) => {
    expect(asSuccess(await extract(build(fits(cost)), opts)).text).toBe('metin')
    expect(asFailure(await extract(build(over(cost)), opts)).error).toEqual(exceeded(part))
  })
  it('a skipped styles part gives back what it charged', async () => {
    const eight = (cost: number) => Math.floor((0.8 * LIMIT) / cost)
    const r = asSuccess(
      await extract(
        doc({ styles: `${styles(eight(HELD.wordStyle))}<w:style`, numbering: nums(eight(HELD.wordNum)) }),
        opts,
      ),
    )
    expect([r.status, r.text, r.warnings.map((x) => [x.code, x.part])]).toEqual([
      'partial',
      'metin',
      [['PART_SKIPPED', 'word/styles.xml']],
    ])
  })
})

describe('a single XML tag carried across chunks is charged', () => {
  const MiB = 1024 * KiB
  const doc = (chars: number) => buildDocx({ body: w.para('metin'), documentAttrs: `data-x="${'a'.repeat(chars)}"` })
  it('a tag of a million characters fits 8 MiB and not 1 MiB', async () => {
    expect(asSuccess(await extract(doc(1_000_000), { limits: { maxHeldBytes: 8 * MiB } })).text).toBe('metin')
    expect(asFailure(await extract(doc(1_000_000), { limits: { maxHeldBytes: MiB } })).error).toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxHeldBytes',
      part: 'word/document.xml',
    })
  })
  it('a tag charged in a part that is then skipped is given back', async () => {
    // The styles part is one unfinished tag of 600,000 characters: CORRUPT, skipped. The body's tag needs the budget.
    const r = asSuccess(
      await extract(
        buildDocx({
          body: w.para('metin'),
          styles: `<w:style w:x="${'a'.repeat(600_000)}`,
          documentAttrs: `data-x="${'a'.repeat(600_000)}"`,
        }),
        {
          limits: { maxHeldBytes: 3 * MiB },
        },
      ),
    )
    expect([r.text, r.warnings.map((x) => [x.code, x.part])]).toEqual(['metin', [['PART_SKIPPED', 'word/styles.xml']]])
  })
})

it('twenty thousand junk content type declarations change nothing', async () => {
  const r = asSuccess(await extract(contentTypesDocx(20_000)))
  expect([r.status, r.format, r.text]).toEqual(['ok', 'docx', 'metin'])
})

it('counts the rows of a DOCX table too', async () => {
  const body = w.tbl([1, 2, 3, 4, 5].map((i) => w.tr(w.tc(w.para(`r${i}`)))).join(''), 1)
  const r = asSuccess(await extract(buildDocx({ body }), { limits: { maxRows: 3 } }))
  const table = r.blocks.find((b) => b.kind === 'table')
  expect([r.status, table?.rows, r.warnings.map((x) => x.limit)]).toEqual([
    'partial',
    [['r1'], ['r2'], ['r3']],
    ['maxRows'],
  ])
})

it('the converted file is read with a fresh held budget', async () => {
  const n = Math.floor((0.9 * LIMIT) / (HELD.sharedString + 2))
  const spec = {
    sst: Array.from({ length: n }, () => 'a'),
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'isst', v: 0 }] }] }],
  } as const
  const files = xlsbFiles(spec)
  // The last byte of the string table is cut: every entry is charged before the part fails as corrupt.
  files['xl/sharedStrings.bin'] = (files['xl/sharedStrings.bin'] as Uint8Array).subarray(0, -1)
  const converted = buildXlsx({
    sst: `<sst xmlns="${NS}">${'<si><t>a</t></si>'.repeat(n)}</sst>`,
    sheets: [{ name: 'S', rows: [[{ t: 's', v: '0' }]] }],
  })
  const r = asSuccess(await extract(zip(files), { ...opts, convert: async () => converted }))
  expect([r.status, r.text, r.conversion, r.warnings.map((x) => [x.code, x.part])]).toEqual([
    'partial',
    'S\n\na',
    { from: 'xlsb', to: 'xlsx' },
    [['PART_SKIPPED', 'xl/sharedStrings.bin']],
  ])
})
