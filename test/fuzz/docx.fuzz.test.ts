// Structure-aware fuzzing of the DOCX reader (roadmap §9.5, decision 51). The first two properties build well-formed
// documents, so that most runs get past the XML parser into the reader; how many do is measured with a fixed seed.
import fc from 'fast-check'
import { buildDocx, DOCX_REL, type DocxSpec, docxFiles, w } from '../helpers/docx.ts'
import { zip } from '../helpers/zip.ts'
import { check, FUZZ, fuzzSeed } from './_check.ts'

/** Boundary values for the attributes the reader interprets: numbers at and past the limits, booleans, junk. */
const VALUE = fc.constantFrom(
  '',
  '0',
  '1',
  '-1',
  '2',
  '9',
  'on',
  'off',
  'false',
  'continue',
  'restart',
  '2147483647',
  '2147483648',
  '1e309',
  'NaN',
  '__proto__',
  'F0B3',
  'x'.repeat(300),
)
const TEXT = fc.constantFrom('metin', 'ç', ' ', '\t', 'a&b<c', '\u2028', '\r\n', '😀')
const fld = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`

/** Well-formed bodies from a small grammar of Word structures; a table nests in a table at most once, so a run stays small. */
const { block } = fc.letrec<{
  run: string
  inline: string
  para: string
  cell: string
  row: string
  table: string
  block: string
}>((tie) => ({
  run: fc.oneof(
    fc
      .tuple(TEXT, fc.constantFrom('', '<w:vanish/>', '<w:specVanish/>', '<w:b/>', '<w:rStyle w:val="Yok"/>'))
      .map(([t, rPr]) => w.r(t, rPr)),
    fc.constantFrom('begin', 'separate', 'end', 'tuhaf').map(fld),
    fc.constantFrom(' PAGE ', ' REF x ', ' MERGEFIELD Ad ').map((t) => `<w:r><w:instrText>${t}</w:instrText></w:r>`),
    VALUE.map(
      (v) => `<w:r><w:sym w:font="Symbol" w:char="${v}"/><w:br w:type="${v}"/><w:tab/><w:lastRenderedPageBreak/></w:r>`,
    ),
  ),
  inline: fc.oneof(
    { maxDepth: 3 },
    tie('run'),
    fc.array(tie('run'), { maxLength: 3 }).map((rs) => `<w:ins w:id="1" w:author="a">${rs.join('')}</w:ins>`),
    fc.array(tie('run'), { maxLength: 3 }).map((rs) => `<w:del w:id="2" w:author="a">${rs.join('')}</w:del>`),
    fc.array(tie('inline'), { maxLength: 3 }).map((xs) => `<w:hyperlink r:id="rIdYok">${xs.join('')}</w:hyperlink>`),
    fc.constantFrom(
      '<m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>',
      '<m:oMath><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e></m:sSup></m:oMath>',
    ),
    fc
      .tuple(
        fc.constantFrom('', '<w:showingPlcHdr/>', '<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>'),
        fc.array(tie('inline'), { maxLength: 3 }),
      )
      .map(([pr, xs]) => `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent>${xs.join('')}</w:sdtContent></w:sdt>`),
  ),
  para: fc
    .tuple(
      fc.array(tie('inline'), { maxLength: 5 }),
      fc.constantFrom(
        '',
        '<w:rPr><w:vanish/><w:specVanish/></w:rPr>',
        '<w:framePr w:dropCap="drop"/>',
        '<w:pStyle w:val="Yok"/>',
      ),
      VALUE,
    )
    .map(([xs, pPr, v]) =>
      w.p(w.r('metin') + xs.join(''), `${pPr}<w:numPr><w:ilvl w:val="${v}"/><w:numId w:val="${v}"/></w:numPr>`),
    ),
  cell: fc
    .tuple(
      fc.array(tie('block'), { maxLength: 2 }),
      VALUE,
      fc.constantFrom('', '<w:vMerge/>', '<w:vMerge w:val="restart"/>', '<w:hMerge/>', '<w:hMerge w:val="continue"/>'),
    )
    .map(([bs, v, merge]) => w.tc(bs.join(''), `<w:gridSpan w:val="${v}"/>${merge}`)),
  row: fc.tuple(fc.array(tie('cell'), { maxLength: 3 }), VALUE, fc.boolean()).map(([cs, v, wrap]) => {
    const row = w.tr(cs.join(''), `<w:gridBefore w:val="${v}"/><w:gridAfter w:val="${v}"/>`)
    return wrap ? `<w:sdt><w:sdtContent>${row}</w:sdtContent></w:sdt>` : row
  }),
  table: fc
    .tuple(fc.array(tie('row'), { maxLength: 3 }), fc.option(fc.integer({ min: 0, max: 4 }), { nil: undefined }))
    .map(([rs, cols]) => w.tbl(rs.join(''), cols)),
  block: fc.oneof(
    { maxDepth: 2 },
    tie('para'),
    tie('table'),
    fc.constantFrom('<w:altChunk r:id="rIdC"/>', '<w:altChunk r:id="rIdYok"/>'),
    fc
      .array(tie('block'), { maxLength: 3 })
      .map(
        (bs) =>
          `<w:sdt><w:sdtPr><w:showingPlcHdr w:val="0"/></w:sdtPr><w:sdtContent>${bs.join('')}</w:sdtContent></w:sdt>`,
      ),
    fc
      .array(tie('block'), { maxLength: 2 })
      .map((bs) =>
        w.p(
          `${w.r('çapa')}<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${bs.join('')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`,
        ),
      ),
    fc
      .constantFrom('default', 'first', 'even', 'tuhaf')
      .map(
        (t) =>
          `${w.para('bölüm')}<w:p><w:pPr><w:sectPr><w:headerReference w:type="${t}" r:id="rIdH"/></w:sectPr></w:pPr></w:p>`,
      ),
  ),
}))
const fromGrammar = (blocks: string[]): DocxSpec => ({
  body: blocks.join(''),
  headers: { rIdH: w.para('Üst bilgi') },
  rels: [{ id: 'rIdC', type: DOCX_REL.aFChunk, target: 'c.txt' }],
  parts: { 'word/c.txt': 'gömülü\nmetin' },
  overrides: { 'word/c.txt': 'text/plain' },
})

it('never fails on well-formed documents from a grammar of Word structures; most of them are read (spec §9)', async () => {
  let reached = 0
  await fc.assert(
    fc.asyncProperty(fc.array(block, { minLength: 1, maxLength: 6 }), async (blocks) => {
      if ((await check(buildDocx(fromGrammar(blocks)))).status !== 'error') reached++
    }),
    { ...FUZZ, ...fuzzSeed(process.env, 2_002_001) },
  )
  expect(reached / FUZZ.numRuns).toBeGreaterThanOrEqual(0.5)
})

/** A valid document using every attribute the reader interprets; `v` replaces the values of some of them. */
const ATTRS = {
  outlineLvl: '2',
  ilvl: '0',
  numId: '1',
  fldBegin: 'begin',
  fldEnd: 'end',
  symChar: 'F0B3',
  brType: 'page',
  vanish: 'on',
  dropCap: 'none',
  showingPlcHdr: '0',
  checked: '1',
  gridSpan: '2',
  vMerge: 'restart',
  vMergeNext: 'continue',
  hMerge: 'continue',
  gridBefore: '0',
  gridAfter: '0',
  headerType: 'default',
  headerId: 'rIdH',
  altChunkId: 'rIdC',
} as const
type Attr = keyof typeof ATTRS
const withAttrs = (changes: readonly (readonly [Attr, string])[]): DocxSpec => {
  const v: Record<Attr, string> = { ...ATTRS }
  for (const [name, value] of changes) v[name] = value
  return {
    ...fromGrammar([]),
    styles: w.style(
      'paragraph',
      'B',
      `<w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="${v.outlineLvl}"/></w:pPr>`,
    ),
    numbering:
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
    body:
      w.para('Başlık', '<w:pStyle w:val="B"/>') +
      w.para('madde', `<w:numPr><w:ilvl w:val="${v.ilvl}"/><w:numId w:val="${v.numId}"/></w:numPr>`) +
      w.p(
        `${fld(v.fldBegin)}<w:r><w:instrText> PAGE </w:instrText></w:r>${fld('separate')}${w.r('1')}${fld(v.fldEnd)}` +
          `<w:r><w:sym w:font="Symbol" w:char="${v.symChar}"/><w:br w:type="${v.brType}"/></w:r>${w.r('gizli', `<w:vanish w:val="${v.vanish}"/>`)}`,
        `<w:framePr w:dropCap="${v.dropCap}"/>`,
      ) +
      `<w:sdt><w:sdtPr><w:showingPlcHdr w:val="${v.showingPlcHdr}"/><w14:checkbox><w14:checked w14:val="${v.checked}"/></w14:checkbox></w:sdtPr><w:sdtContent>${w.para('denetim')}</w:sdtContent></w:sdt>` +
      w.tbl(
        w.tr(
          w.tc(w.para('a'), `<w:gridSpan w:val="${v.gridSpan}"/><w:vMerge w:val="${v.vMerge}"/>`),
          `<w:gridBefore w:val="${v.gridBefore}"/><w:gridAfter w:val="${v.gridAfter}"/>`,
        ) +
          w.tr(w.tc(w.para('b'), `<w:gridSpan w:val="${v.gridSpan}"/><w:vMerge w:val="${v.vMergeNext}"/>`)) +
          w.tr(w.tc(w.para('c'), '<w:hMerge w:val="restart"/>') + w.tc(w.para('d'), `<w:hMerge w:val="${v.hMerge}"/>`)),
        2,
      ) +
      `<w:altChunk r:id="${v.altChunkId}"/>` +
      `<w:p><w:pPr><w:sectPr><w:headerReference w:type="${v.headerType}" r:id="${v.headerId}"/></w:sectPr></w:pPr></w:p>`,
  }
}

it('never fails when the attributes the reader interprets take boundary values; most runs are read', async () => {
  const names = Object.keys(ATTRS) as Attr[]
  let reached = 0
  await fc.assert(
    fc.asyncProperty(
      fc.array(fc.tuple(fc.constantFrom(...names), VALUE), { minLength: 1, maxLength: 4 }),
      async (changes) => {
        if ((await check(buildDocx(withAttrs(changes)))).status !== 'error') reached++
      },
    ),
    { ...FUZZ, ...fuzzSeed(process.env, 2_002_002) },
  )
  expect(reached / FUZZ.numRuns).toBeGreaterThanOrEqual(0.5)
})

const SOUP = [
  w.para('metin'),
  fld('begin'),
  fld('separate'),
  fld('end'),
  '<w:tbl><w:tr><w:tc>',
  '</w:tc></w:tr></w:tbl>',
  '<w:sdt><w:sdtContent>',
  '</w:sdtContent></w:sdt>',
  '<w:txbxContent>',
  '</w:txbxContent>',
  '<w:del w:id="1" w:author="a">',
  '</w:del>',
  '<m:oMath><m:f><m:num>',
  '</m:num></m:f></m:oMath>',
  '<w:tc><w:tcPr><w:vMerge/><w:gridSpan w:val="99999"/></w:tcPr><w:p/></w:tc>',
  '<w:altChunk r:id="rIdYok"/>',
]
it('never fails on a few Word fragments, balanced or not', async () => {
  await fc.assert(
    fc.asyncProperty(fc.array(fc.constantFrom(...SOUP), { maxLength: 8 }), async (parts) => {
      await check(buildDocx({ body: parts.join('') }))
    }),
    FUZZ,
  )
})

it('never fails on a valid document with flipped bytes in its stored body XML', async () => {
  // Stored (level 0), so that a flipped byte lands in the XML the reader parses, not in deflate data.
  const doc = zip(docxFiles(withAttrs([])), { level: 0 })
  const latin1 = new TextDecoder('latin1').decode(doc)
  const start = latin1.indexOf('<w:body>')
  const end = latin1.indexOf('</w:body>')
  expect(start).toBeGreaterThan(0)
  await fc.assert(
    fc.asyncProperty(
      fc.array(fc.tuple(fc.integer({ min: start, max: end }), fc.integer({ min: 0, max: 255 })), {
        minLength: 1,
        maxLength: 8,
      }),
      async (flips) => {
        const b = doc.slice()
        for (const [at, v] of flips) b[at] = v
        await check(b)
      },
    ),
    FUZZ,
  )
})
