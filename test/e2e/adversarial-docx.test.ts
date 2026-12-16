// The adversarial set of Plan 2 (roadmap §8.2, DOCX row), through the public entry point.
import { EDGE_LIMITS } from '../../src/api/limits.ts'
import { extract } from '../../src/index.ts'
import { TextBuffer } from '../../src/text/normalize.ts'
import { asFailure, asSuccess } from '../helpers/common.ts'
import { buildDocx, DOCX_REL, type DocxSpec, w } from '../helpers/docx.ts'
import { heldWhileReading, MiB } from '../helpers/heap.ts'

const DOCX_PACKAGE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const run = (spec: DocxSpec, limits = {}) => extract(buildDocx(spec), { limits })
const fld = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`

it.each([
  ['nested tables', `${'<w:tbl><w:tr><w:tc>'.repeat(200)}${'</w:tc></w:tr></w:tbl>'.repeat(200)}`],
  ['nested content controls', `${'<w:sdt><w:sdtContent>'.repeat(300)}${'</w:sdtContent></w:sdt>'.repeat(300)}`],
])('%s deeper than maxXmlDepth are LIMIT_EXCEEDED', async (_, body) => {
  expect(asFailure(await run({ body })).error).toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxXmlDepth',
    part: 'word/document.xml',
  })
})
it('fields nested deeper than maxXmlDepth are LIMIT_EXCEEDED; one field that never ends hides the rest of its story and says so', async () => {
  expect(asFailure(await run({ body: w.p(fld('begin').repeat(600)) })).error).toMatchObject({
    code: 'LIMIT_EXCEEDED',
    limit: 'maxXmlDepth',
  })
  expect(await run({ body: w.para('önce') + w.p(fld('begin') + w.r('sonra')) })).toMatchObject({
    status: 'partial',
    text: 'önce',
    warnings: [{ code: 'CONTENT_SKIPPED', kind: 'field', part: 'word/document.xml', count: 5 }],
  })
})
it('a giant gridSpan is cut to the columns; a table over maxCells is cut', async () => {
  const wide = asSuccess(await run({ body: w.tbl(w.tr(w.tc(w.para('a'), '<w:gridSpan w:val="2147483647"/>')), 3) }))
  expect(wide.blocks[0]?.kind === 'table' && wide.blocks[0].rows).toEqual([['a', null, null]])
  const rows = Array.from({ length: 10_000 }, (_, i) =>
    w.tr(w.tc(w.para(`r${i}`)) + w.tc(w.para('x')) + w.tc(w.para('y'))),
  ).join('')
  const long = asSuccess(await run({ body: w.tbl(rows, 3) }, { maxCells: 1000 }))
  expect(long).toMatchObject({ status: 'partial', warnings: [{ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' }] })
  expect(long.blocks[0]?.kind === 'table' && long.blocks[0].rows.length).toBe(333)
})
it('basedOn and numStyleLink cycles end; ids such as __proto__ are only keys', async () => {
  const styles =
    w.style('paragraph', 'Kendi', '<w:name w:val="Kendi"/><w:basedOn w:val="Kendi"/>') +
    w.style('numbering', '__proto__', '<w:pPr><w:numPr><w:numId w:val="__proto__"/></w:numPr></w:pPr>')
  const numbering =
    '<w:abstractNum w:abstractNumId="__proto__"><w:numStyleLink w:val="__proto__"/></w:abstractNum><w:num w:numId="__proto__"><w:abstractNumId w:val="__proto__"/></w:num>'
  const body =
    w.para('a', '<w:pStyle w:val="Kendi"/>') +
    w.para('b', '<w:numPr><w:numId w:val="__proto__"/></w:numPr>') +
    w.p(`<w:hyperlink r:id="__proto__">${w.r('c')}</w:hyperlink>`)
  expect(asSuccess(await run({ styles, numbering, body })).blocks.map((b) => [b.kind, b.text])).toEqual([
    ['paragraph', 'a'],
    ['paragraph', 'b'],
    ['paragraph', 'c'],
  ])
  expect(Object.prototype).not.toHaveProperty('numId')
})
const chunkSpec = (inner: Uint8Array | string, type = DOCX_PACKAGE): DocxSpec => ({
  body: '<w:altChunk r:id="rIdC"/>',
  rels: [{ id: 'rIdC', type: DOCX_REL.aFChunk, target: 'c.docx' }],
  parts: { 'word/c.docx': inner },
  overrides: { 'word/c.docx': type },
})
it('an altChunk bomb shares the outer maxTotalBytes: each document fits alone, together they do not; a second-level altChunk is UNSUPPORTED_CONTENT', async () => {
  const limits = { maxTotalBytes: 8 << 20 }
  const pad = ' '.repeat(5 << 20) // 5 MiB of whitespace between paragraphs deflates to a few KiB
  const inner = buildDocx({ body: w.para('iç') + pad })
  expect(asSuccess(await extract(inner, { limits })).text).toBe('iç')
  expect(asSuccess(await run({ body: w.para('dış') + pad }, limits)).text).toBe('dış')
  const both = { ...chunkSpec(inner), body: `${w.para('dış')}${pad}<w:altChunk r:id="rIdC"/>` }
  expect(asFailure(await run(both, limits)).error).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxTotalBytes' })
  const nested = buildDocx({
    ...chunkSpec(buildDocx({ body: w.para('derin') })),
    body: `${w.para('iç')}<w:altChunk r:id="rIdC"/>`,
  })
  expect(asSuccess(await run(chunkSpec(nested)))).toMatchObject({
    text: 'iç',
    warnings: [{ code: 'UNSUPPORTED_CONTENT', kind: 'altchunk', part: 'word/c.docx' }],
  })
})
it('a plain-text altChunk of one 100M-character line is held only as far as the output could show it', async () => {
  // Decoded whole, the line alone held about 100 MiB; the TextBuffer stops at maxOutputChars + 1 and decoding stops.
  const spec = { ...chunkSpec('a'.repeat(1e8), 'text/plain'), body: `<w:altChunk r:id="rIdC"/>${w.para('sonra')}` }
  const { held, checks, r } = await heldWhileReading(buildDocx(spec))
  expect(checks).toBeGreaterThan(64 * 2) // about one check per inflated 64 KiB slice: 20 MB give some 300
  expect(held).toBeLessThan(48 * MiB)
  expect(r).toMatchObject({
    status: 'partial',
    text: '',
    warnings: [{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }],
  })
})
it('a million rows without cells are not stored and give no table', async () => {
  const { held, checks, r } = await heldWhileReading(
    buildDocx({ body: w.tbl('<w:tr></w:tr>'.repeat(1_000_000)) + w.para('son') }),
  )
  expect(checks).toBeGreaterThan(64 * 20) // checked per inflated chunk and per 64K tokens: some 1,600 here
  expect(held).toBeLessThan(16 * MiB)
  expect([r.status, r.text]).toEqual(['ok', 'son'])
})
it('gridBefore=2147483647 in a table without a grid is cut at maxCells, never allocated', async () => {
  const body = w.tbl(w.tr(w.tc(w.para('x')), '<w:gridBefore w:val="2147483647"/>')) + w.para('sonra')
  expect(asSuccess(await run({ body }, { maxCells: 100 }))).toMatchObject({
    status: 'partial',
    warnings: [{ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' }],
  })
})
it('vertical merges far to the right are followed for the cells read, not for the positions they reach', async () => {
  // 20 rows of 10,000 vMerge cells, each spanning 1,024 positions of a table without a grid: positions up to some ten
  // million. A row follows its merges in a set of the positions its cells start at, as many as it has cells.
  const cell = w.tc(w.para('x'), '<w:gridSpan w:val="1024"/><w:vMerge/>')
  const body = w.tbl(w.tr(cell.repeat(10_000)).repeat(20))
  const started = performance.now()
  const { held, r } = await heldWhileReading(buildDocx({ body }), { limits: { maxCells: 1000 } })
  expect(performance.now() - started).toBeLessThan(10_000)
  expect(held).toBeLessThan(8 * MiB)
  expect([r.status, r.warnings.map((x) => [x.code, x.limit])]).toEqual(['partial', [['OUTPUT_TRUNCATED', 'maxCells']]])
})
it('the vertical merges of a row of 300,000 cells are held as one number each', async () => {
  // Two rows of 300,000 empty cells that open a vertical merge, in a file of some 100 kB, in a table inside a cell:
  // flattened into its text, it is not cut by maxCells, so at the default limits every position is followed. The
  // merges of the row above and of the row being read are each a list of their positions. As sets of numbers they
  // held some 22 MiB.
  const cell = '<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr></w:tc>'
  const inner = w.tbl(w.tr(cell.repeat(300_000)).repeat(2))
  const body = w.tbl(w.tr(w.tc(inner + w.para('')))) + w.para('son')
  const { held, r } = await heldWhileReading(buildDocx({ body }))
  expect(held).toBeLessThan(12 * MiB)
  expect([r.status, r.text]).toEqual(['ok', 'son'])
})
it('with a small maxCells, a row follows the vertical merges of its first 1,024 positions only, as PPTX does', async () => {
  // The same two rows as a table of its own at maxCells 1,000: a row with a cell past position 1,000 could never be
  // output, so the merges are not followed past position 1,023 (mergedColumns). Following all 300,000 positions of each
  // row held some 7.7 MiB here; now about 1.9 MiB.
  const cell = '<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr></w:tc>'
  const body = w.tbl(w.tr(cell.repeat(300_000)).repeat(2)) + w.para('son')
  const { held, r } = await heldWhileReading(buildDocx({ body }), { limits: { maxCells: 1000 } })
  expect(held).toBeLessThan(4 * MiB)
  expect([r.status, r.text]).toEqual(['ok', 'son'])
})
it('a header referenced by hundreds of sections is read once', async () => {
  const sect = '<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr>'
  const body = Array.from({ length: 500 }, (_, i) => w.p(w.r(`b${i}`), sect)).join('')
  const r = asSuccess(await run({ body, headers: { rIdH: w.para('Üst bilgi') } }))
  expect(r.blocks.filter((b) => b.source.part === 'header').map((b) => b.text)).toEqual(['Üst bilgi'])
})
it('100k header references that lead nowhere are not held while the body is read; one warning names the first', async () => {
  // Held one each until the headers were read (about 220 B), they took some 22 MiB here, from a file of 0.25 MiB; a
  // 16 MiB body can write some 300k of them. Now only the first in reading order is held: it gives the warning.
  const refs = Array.from({ length: 100_000 }, (_, i) => `<w:headerReference w:type="default" r:id="rIdX${i}"/>`)
  const doc = buildDocx({ body: `${w.para('x')}<w:sectPr>${refs.join('')}</w:sectPr>` })
  const { held, kept, r } = await heldWhileReading(doc, { limits: EDGE_LIMITS })
  expect(Math.max(held, kept)).toBeLessThan(8 * MiB)
  expect([r.status, r.text, r.warnings]).toEqual([
    'partial',
    'x',
    [
      {
        code: 'PART_SKIPPED',
        part: 'word/_rels/document.xml.rels',
        message: 'The part could not be read and was skipped: Relationship rIdX0 not found or not a header',
      },
    ],
  ])
})
it('50k footer relationships that no section names are held compactly while the document is read, under EDGE_LIMITS', async () => {
  // Held as one object and one Map entry each for the whole reading, and again in a map of the section parts, they took
  // some 14 MiB here, from a file of 0.25 MiB. Now only the Id, the kind and the target as written are held (see Rels).
  // The relationships are a temporary: garbage once the file is built, so the measure does not see them freed.
  const doc = buildDocx({
    body: w.para('x'),
    rels: Array.from({ length: 50_000 }, (_, k) => ({
      id: `rId${k + 1}`,
      type: DOCX_REL.footer,
      target: `footer${k + 1}.xml`,
    })),
  })
  // Not measured, so that what the measure sees does not depend on which test runs first: run alone, the test would
  // also count the code compiled while it reads.
  await extract(doc, { limits: EDGE_LIMITS })
  const { held, kept, checks, r } = await heldWhileReading(doc, { limits: EDGE_LIMITS })
  expect(checks).toBeGreaterThan(64 * 4) // measured while the relationships were parsed
  expect(Math.max(held, kept)).toBeLessThan(8 * MiB)
  expect([r.status, r.text, r.warnings]).toEqual(['ok', 'x', []])
})
it('50k diagram relationships to missing parts are held compactly while the document is read, under EDGE_LIMITS', async () => {
  // Each held as a seen part and a map entry of its Id for the whole reading, they took some 10 MiB here, from a file
  // of 0.25 MiB, though each gives one warning at most and only the first 1,000 are named. Now a part the archive lacks
  // is not held as seen (see claim), and the diagrams are held as one byte per relationship and the texts that are not
  // empty (see readDiagrams).
  const doc = buildDocx({
    body: w.para('x'),
    rels: Array.from({ length: 50_000 }, (_, k) => ({
      id: `rId${k + 1}`,
      type: DOCX_REL.diagramData,
      target: `diagrams/data${k + 1}.xml`,
    })),
  })
  // Not measured, so that what the measure sees does not depend on which test runs first (see above).
  await extract(doc, { limits: EDGE_LIMITS })
  const { held, kept, r } = await heldWhileReading(doc, { limits: EDGE_LIMITS })
  expect(Math.max(held, kept)).toBeLessThan(4 * MiB)
  expect([r.status, r.text, r.warnings.length]).toEqual(['partial', 'x', 1001])
  expect(r.warnings[0]).toEqual({
    code: 'PART_SKIPPED',
    part: 'word/diagrams/data1.xml',
    message: 'The part could not be read and was skipped: Part not found',
  })
  expect(r.warnings[999]?.part).toBe('word/diagrams/data1000.xml')
  expect(r.warnings[1000]).toEqual({
    code: 'PART_SKIPPED',
    message: 'More parts could not be read and were skipped; only the first 1,000 are named',
  })
}, 120_000) // some 50k checks of the signal, each 64th with a full garbage collection
it('50k footnotes relationships to missing parts are held compactly while the document is read, under EDGE_LIMITS', async () => {
  // Each missing part was held as seen, and its failed read left a range of voided marks in the builder, for the whole
  // reading: some 7.7 MiB (8M bytes) here, from a file of 0.25 MiB. Now a story part the archive lacks, along with its
  // rels part, is skipped without being held or attempted (see readStoryPart).
  const doc = buildDocx({
    body: w.para('x'),
    rels: Array.from({ length: 50_000 }, (_, k) => ({
      id: `rId${k + 1}`,
      type: DOCX_REL.footnotes,
      target: `footnotes${k + 1}.xml`,
    })),
  })
  // Not measured, so that what the measure sees does not depend on which test runs first (see above).
  await extract(doc, { limits: EDGE_LIMITS })
  const { held, kept, r } = await heldWhileReading(doc, { limits: EDGE_LIMITS })
  expect(Math.max(held, kept)).toBeLessThan(4 * MiB)
  expect([r.status, r.text, r.warnings.length]).toEqual(['partial', 'x', 1001])
  expect(r.warnings[0]).toEqual({
    code: 'PART_SKIPPED',
    part: 'word/footnotes1.xml',
    message: 'The part could not be read and was skipped: Part not found',
  })
  expect(r.warnings[999]?.part).toBe('word/footnotes1000.xml')
  expect(r.warnings[1000]).toEqual({
    code: 'PART_SKIPPED',
    message: 'More parts could not be read and were skipped; only the first 1,000 are named',
  })
}, 120_000) // some 50k checks of the signal, each 64th with a full garbage collection
it('a header part named by 500 relationships is read once: its bytes count once toward maxTotalBytes', async () => {
  // 1 MiB of whitespace in the part: read once per relationship, its reads would pass maxTotalBytes by the fourth. Each
  // section names its own relationship, so only the parts read (not the references) can be deduplicated here.
  const ids = Array.from({ length: 500 }, (_, i) => `rIdH${i}`)
  const body = ids
    .map((id, i) => w.p(w.r(`b${i}`), `<w:sectPr><w:headerReference w:type="default" r:id="${id}"/></w:sectPr>`))
    .join('')
  const rels = ids.slice(1).map((id) => ({ id, type: DOCX_REL.header, target: 'header-rIdH0.xml' }))
  const r = asSuccess(
    await run(
      { body, rels, headers: { rIdH0: w.para('Üst bilgi') + ' '.repeat(1 << 20) } },
      { maxTotalBytes: 4 << 20 },
    ),
  )
  expect(r.status).toBe('ok')
  expect(r.blocks.filter((b) => b.source.part === 'header').map((b) => b.text)).toEqual(['Üst bilgi'])
})
it('relationships that point out of the package lead to a missing part', async () => {
  const r = asSuccess(
    await run({
      body: `${w.para('x')}<w:altChunk r:id="rIdC"/><w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr>`,
      rels: [
        { id: 'rIdH', type: DOCX_REL.header, target: '../../../../etc/passwd' },
        { id: 'rIdC', type: DOCX_REL.aFChunk, target: '../../outside.docx' },
      ],
    }),
  )
  expect(r).toMatchObject({ status: 'partial', text: 'x' })
  expect(r.warnings.map((x) => [x.code, x.part])).toEqual([
    ['PART_SKIPPED', 'outside.docx'],
    ['PART_SKIPPED', 'etc/passwd'],
  ])
})
it('reads D05 and D07 characters in Word text', async () => {
  expect(
    asSuccess(
      await run({ body: w.p('<w:r><w:t>a\u2028b\u0085c</w:t><w:t xml:space="preserve">d\r\ne\rf</w:t></w:r>') }),
    ).text,
  ).toBe('a\nb\ncd\ne\nf')
})
it('a body longer than maxOutputChars is cut at a block within the limit; in error mode it is LIMIT_EXCEEDED', async () => {
  const doc = buildDocx({ body: Array.from({ length: 10 }, (_, i) => w.para(`paragraf${i}`)).join('') })
  const limits = { maxOutputChars: 40 }
  expect(await extract(doc, { limits })).toMatchObject({
    status: 'partial',
    text: 'paragraf0\n\nparagraf1\n\nparagraf2',
    stats: { blocks: 3, chars: 31 },
    warnings: [{ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' }],
  })
  expect(asFailure(await extract(doc, { limits, onOutputLimit: 'error' })).error).toEqual({
    code: 'LIMIT_EXCEEDED',
    message: 'The extracted output is larger than maxOutputChars (40 characters)',
    limit: 'maxOutputChars',
  })
})
it('styles and numbering relationships whose parts are missing are PART_SKIPPED; the body is read without them', async () => {
  const r = await run({
    body:
      w.para('a', '<w:pStyle w:val="B1"/>') + w.para('b', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
    rels: [
      { id: 'rIdS', type: DOCX_REL.styles, target: 'styles.xml' },
      { id: 'rIdN', type: DOCX_REL.numbering, target: 'numbering.xml' },
    ],
  })
  const skipped = (part: string) => ({
    code: 'PART_SKIPPED',
    part,
    message: 'The part could not be read and was skipped: Part not found',
  })
  expect(asSuccess(r)).toMatchObject({
    status: 'partial',
    blocks: [
      { kind: 'paragraph', text: 'a' },
      { kind: 'paragraph', text: 'b' },
    ],
    warnings: [skipped('word/styles.xml'), skipped('word/numbering.xml')],
  })
})
it('style chains resolve in bounded time: 50k styles whose chains are maxXmlDepth long, in a line or a cycle', async () => {
  const style = (id: string, name: string, basedOn?: string) =>
    w.style(
      'paragraph',
      id,
      `<w:name w:val="${name}"/>${basedOn === undefined ? '' : `<w:basedOn w:val="${basedOn}"/>`}`,
    )
  // S0 'heading 2' … S<n-1>, each based on the one before; S0 is based on the last one in a cycle.
  const chain = (n: number, cyclic: boolean) =>
    Array.from({ length: n }, (_, i) =>
      style(`S${i}`, i === 0 ? 'heading 2' : `s${i}`, i > 0 ? `S${i - 1}` : cyclic ? `S${n - 1}` : undefined),
    ).join('')
  /** The time `extract` takes for S0…S<n-1> and 50k leaf styles based on `base`, all of whose paragraphs are h2. */
  const timed = async (n: number, cyclic: boolean, base: string): Promise<number> => {
    const leaves = Array.from({ length: 50_000 }, (_, i) => style(`L${i}`, `l${i}`, base)).join('')
    const body =
      w.para('zincir', `<w:pStyle w:val="S${n - 1}"/>`) +
      Array.from({ length: 1000 }, (_, i) => w.para(`yaprak${i}`, `<w:pStyle w:val="L${i * 49}"/>`)).join('')
    const doc = buildDocx({ styles: chain(n, cyclic) + leaves, body })
    const started = performance.now()
    const r = asSuccess(await extract(doc))
    const ms = performance.now() - started
    expect([r.status, r.blocks.length, r.blocks.every((b) => b.kind === 'heading' && b.level === 2)]).toEqual([
      'ok',
      1001,
      true,
    ])
    return ms
  }
  // The baseline: leaves based on S0 of the line, whose chains are 2 styles long; the same document otherwise.
  const baseline = await timed(512, false, 'S0')
  // Leaves based on S510: each chain is 512 styles long (the default maxXmlDepth) in the line of 512, and in the cycle
  // of 511 (the leaf, then the whole cycle). Walked whole for each leaf, that is 26M steps, some 25 times the baseline.
  for (const [n, cyclic] of [
    [512, false],
    [511, true],
  ] as const)
    expect(await timed(n, cyclic, 'S510')).toBeLessThan(3 * baseline + 300)
})

describe('tables nested in tables (DOCX-24)', () => {
  const nested = (depth: number, inner: string) =>
    `${'<w:tbl><w:tr><w:tc>'.repeat(depth)}${inner}${'</w:tc></w:tr></w:tbl>'.repeat(depth)}`
  const words = (chars: number) => 'kelime '.repeat(Math.ceil(chars / 7)).slice(0, chars)

  it('150 nested tables around 200,000 characters read them as often as one table does', async () => {
    /** The characters given to TextBuffer.append while the document is read. */
    const read = async (depth: number): Promise<number> => {
      const doc = buildDocx({ body: nested(depth, w.para(words(200_000))) })
      const append = vi.spyOn(TextBuffer.prototype, 'append')
      const r = asSuccess(await extract(doc))
      const chars = append.mock.calls.reduce((n, [raw]) => n + raw.length, 0)
      append.mockRestore()
      expect([r.status, r.text.length, r.warnings]).toEqual(['ok', 200_000, []])
      return chars
    }
    // Twice: as the paragraph is read, and as it is written into its cell. 2.4.0 read it 300 times at depth 150.
    expect([await read(1), await read(150)]).toEqual([400_000, 400_000])
  })
  it('150 nested tables around 2M characters take no longer than five tables around them', {
    timeout: 60_000,
  }, async () => {
    const timed = async (depth: number) => {
      const doc = buildDocx({ body: nested(depth, w.para(words(2_000_000))) })
      const started = performance.now()
      const r = asSuccess(await extract(doc))
      return { ms: performance.now() - started, chars: r.stats.chars }
    }
    await timed(5) // compiles the path first
    const baseline = await timed(5)
    const probe = await timed(150)
    expect(probe.chars).toBe(baseline.chars)
    // 2.4.0 took some 40 ms for each level here: 6 seconds, in one piece that no signal could stop.
    expect(probe.ms).toBeLessThan(5 * baseline.ms + 500)
  })
})
it('a symbol font name of 100,000 characters is lowered once for its run, not once for each text of it (DOCX-8)', async () => {
  const font = `Wingdings${'x'.repeat(100_000)}`
  const lower = vi.spyOn(String.prototype, 'toLowerCase')
  try {
    const texts = `<w:r><w:rPr><w:rFonts w:ascii="${font}"/></w:rPr>${'<w:t>J</w:t>'.repeat(1000)}</w:r>`
    // A Wingdings font without a table: each character leaves U+FFFD.
    expect(asSuccess(await run({ body: w.p(texts) })).text).toBe('�'.repeat(1000))
    expect(lower.mock.contexts.filter((s) => String(s).length === font.length)).toHaveLength(1)
  } finally {
    lower.mockRestore()
  }
})
it('a High ANSI symbol font name of 100,000 characters is lowered once for its run too (DOCX-8)', async () => {
  const font = `Wingdings${'x'.repeat(100_000)}`
  const lower = vi.spyOn(String.prototype, 'toLowerCase')
  try {
    const texts = `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="${font}"/></w:rPr>${'<w:t>\uF04AJ</w:t>'.repeat(1000)}</w:r>`
    // U+F04A takes the w:hAnsi font, a Wingdings font without a table: U+FFFD; J takes Arial and stays.
    expect(asSuccess(await run({ body: w.p(texts) })).text).toBe('�J'.repeat(1000))
    expect(lower.mock.contexts.filter((s) => String(s).length === font.length)).toHaveLength(1)
  } finally {
    lower.mockRestore()
  }
})
