import type { ExtractOptions } from '../../../src/api/types.ts'
import { asFailure, asSuccess } from '../../helpers/common.ts'
import { type DocxSpec, w } from '../../helpers/docx.ts'
import { readDocument } from '../../helpers/read.ts'

const read = async (spec: DocxSpec, opts?: ExtractOptions) => asSuccess(await readDocument(spec, opts))

const STYLES =
  w.style('character', 'GizliK', '<w:name w:val="Gizli Karakter"/><w:rPr><w:vanish/></w:rPr>') +
  w.style(
    'character',
    'AcikK',
    '<w:name w:val="Açık"/><w:basedOn w:val="GizliK"/><w:rPr><w:vanish w:val="0"/></w:rPr>',
  ) +
  w.style('character', 'MirasK', '<w:name w:val="Miras"/><w:basedOn w:val="GizliK"/>') +
  w.style('paragraph', 'GizliP', '<w:name w:val="Gizli Paragraf"/><w:rPr><w:vanish/></w:rPr>')
const rStyle = (id: string) => `<w:rStyle w:val="${id}"/>`
// Invisible characters are named, as the formatter would write their escapes literally.
const char = (code: number): string => String.fromCharCode(code)
const NBSP = char(0xa0)
const SHY = char(0xad) // soft hyphen
const ZWSP = char(0x200b)
const IDSP = char(0x3000) // ideographic space
const ZWJ = char(0x200d)

it.each([
  ['own vanish', '<w:vanish/>', '', 'A', 1],
  ['own vanish off beats the paragraph style', '<w:vanish w:val="false"/>', 'GizliP', 'B', 1],
  ['character style', rStyle('GizliK'), '', 'A', 1],
  ['nearest in the chain turns it off', rStyle('AcikK'), '', 'AB', 0],
  ['inherited through basedOn', rStyle('MirasK'), '', 'A', 1],
  ['character XOR paragraph style', rStyle('GizliK'), 'GizliP', 'B', 1],
  ['paragraph style', '', 'GizliP', '', 1],
  ['specVanish', '<w:specVanish/>', '', 'A', 1],
  ['webHidden is not hidden', '<w:webHidden/>', '', 'AB', 0],
  [
    'old properties in rPrChange',
    '<w:rPrChange w:id="1" w:author="a"><w:rPr><w:vanish/></w:rPr></w:rPrChange>',
    '',
    'AB',
    0,
  ],
] as const)('%s (DOCX-27, DOCX-29)', async (_, rPr, pStyle, text, hidden) => {
  const r = await read({
    styles: STYLES,
    body: w.p(w.r('A') + w.r('B', rPr), pStyle === '' ? undefined : `<w:pStyle w:val="${pStyle}"/>`),
  })
  expect([r.text, r.hidden.paragraphs]).toEqual([text, hidden])
})

it('docDefaults apply only when no style chain sets the value', async () => {
  const styles = `<w:docDefaults><w:rPrDefault><w:rPr><w:vanish/></w:rPr></w:rPrDefault></w:docDefaults>${STYLES}`
  const r = await read({ styles, body: w.p(w.r('A', rStyle('AcikK')) + w.r('B')) })
  expect([r.text, r.hidden.paragraphs]).toEqual(['A', 1])
})
it('includes hidden text with include.hidden; the counts stay the same (spec §8.6)', async () => {
  const r = await read(
    { body: w.p(w.r('A') + w.r('B', '<w:vanish/>')) + w.p(w.r('  ', '<w:vanish/>')) },
    { include: { hidden: true } },
  )
  expect(r).toMatchObject({ text: 'AB', hidden: { found: true, included: true, paragraphs: 1 } })
})
it('a document whose only text is hidden is empty and reports it (Review Focus 5)', async () => {
  const body =
    w.p(w.r('gizli', '<w:vanish/>')) +
    w.p(w.r('ikinci', '<w:vanish/>'), '<w:rPr><w:vanish/></w:rPr>') +
    w.p(w.r('   ', '<w:vanish/>'))
  expect(await read({ body })).toMatchObject({
    status: 'empty',
    text: '',
    hidden: { found: true, included: false, paragraphs: 2 },
  })
  expect(await read({ body }, { include: { hidden: true } })).toMatchObject({
    text: 'gizli\n\nikinci',
    hidden: { paragraphs: 2 },
  })
})
it('a hidden paragraph mark joins the paragraph to the next; a deleted mark always does (DOCX-28)', async () => {
  const body =
    w.p(w.r('Bir '), '<w:rPr><w:vanish/></w:rPr>') +
    w.para('cümle') +
    w.p(w.r('Bir'), '<w:rPr><w:del w:id="1" w:author="a"/></w:rPr>') +
    w.para('leşti')
  const r = await read({ body })
  expect([r.blocks.map((b) => b.text), r.hidden.paragraphs]).toEqual([['Bir cümle', 'Birleşti'], 0])
  expect((await read({ body }, { include: { hidden: true } })).blocks.map((b) => b.text)).toEqual([
    'Bir',
    'cümle',
    'Birleşti',
  ])
})
it('a paragraph deleted or hidden whole, its mark too, leaves the next paragraph its own kind (accepted view)', async () => {
  const H1 = '<w:outlineLvl w:val="0"/>'
  const body =
    w.p(
      '<w:del w:id="2" w:author="a"><w:r><w:delText>Silinen başlık</w:delText></w:r></w:del>',
      `${H1}<w:rPr><w:del w:id="1" w:author="a"/></w:rPr>`,
    ) +
    w.para('ilk') +
    w.p(w.r('Gizli başlık', '<w:vanish/>'), `${H1}<w:rPr><w:vanish/></w:rPr>`) +
    w.para('ikinci')
  const r = await read({ body })
  expect([r.blocks.map((b) => [b.kind, b.text, b.path]), r.hidden.paragraphs]).toEqual([
    [
      ['paragraph', 'ilk', []],
      ['paragraph', 'ikinci', []],
    ],
    1,
  ])
  expect((await read({ body }, { include: { hidden: true } })).blocks.map((b) => [b.kind, b.text, b.path])).toEqual([
    ['paragraph', 'ilk', []],
    ['heading', 'Gizli başlık', []],
    ['paragraph', 'ikinci', ['Gizli başlık']],
  ])
})
it('a specVanish paragraph mark (style separator) joins the paragraphs even with include.hidden (ECMA-376 §17.3.2.36)', async () => {
  const body = w.p(w.r('Başlık'), '<w:rPr><w:vanish/><w:specVanish/></w:rPr>') + w.para(' ve metni')
  for (const include of [{ hidden: false }, { hidden: true }]) {
    const r = await read({ body }, { include })
    expect([r.blocks.map((b) => b.text), r.hidden.paragraphs]).toEqual([['Başlık ve metni'], 0])
  }
})
it('a heading whose paragraph mark is hidden (a style separator) stays a block of its own (DOCX-6)', async () => {
  const styles = w.style('paragraph', 'B3', '<w:name w:val="heading 3"/>')
  const separator = '<w:pStyle w:val="B3"/><w:rPr><w:vanish/><w:specVanish/></w:rPr>'
  const body =
    w.p(w.r('2.3 Hizmet. '), separator) +
    w.para('İşbu maddede geçen terimler aşağıdaki anlamları taşır.') +
    w.para('Sonraki paragraf.')
  for (const include of [{ hidden: false }, { hidden: true }]) {
    const r = await read({ styles, body }, { include })
    expect(r.blocks.map((b) => [b.kind, b.text, b.path])).toEqual([
      ['heading', '2.3 Hizmet.', []],
      ['paragraph', 'İşbu maddede geçen terimler aşağıdaki anlamları taşır.', ['2.3 Hizmet.']],
      ['paragraph', 'Sonraki paragraf.', ['2.3 Hizmet.']],
    ])
  }
  // A mark hidden by w:vanish alone does not join a heading either.
  const vanish = await read({
    styles,
    body: w.p(w.r('Başlık'), '<w:pStyle w:val="B3"/><w:rPr><w:vanish/></w:rPr>') + w.para('metin'),
  })
  expect(vanish.blocks.map((b) => [b.kind, b.text])).toEqual([
    ['heading', 'Başlık'],
    ['paragraph', 'metin'],
  ])
  // What is not a heading still joins, a heading after it too; so does a heading whose mark is deleted.
  const plain = await read({
    styles,
    body:
      w.p(w.r('Gövde '), '<w:rPr><w:vanish/><w:specVanish/></w:rPr>') + w.p(w.r('başlık'), '<w:pStyle w:val="B3"/>'),
  })
  expect(plain.blocks.map((b) => [b.kind, b.text])).toEqual([['paragraph', 'Gövde başlık']])
  const deleted = await read({
    styles,
    body: w.p(w.r('Başlık '), '<w:pStyle w:val="B3"/><w:rPr><w:del w:id="1" w:author="a"/></w:rPr>') + w.para('devamı'),
  })
  expect(deleted.blocks.map((b) => [b.kind, b.text])).toEqual([['heading', 'Başlık devamı']])
})
it('counts only hidden text that include.hidden would add (spec §8.6)', async () => {
  const fld = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
  const inField = w.p(
    fld('begin') +
      '<w:r><w:instrText> REF x </w:instrText></w:r>' +
      w.r('kod', '<w:vanish/>') +
      fld('separate') +
      w.r('sonuç') +
      fld('end'),
  )
  const placeholder = `<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent>${w.p(w.r('yer tutucu', '<w:vanish/>'))}</w:sdtContent></w:sdt>`
  const deleted = w.p(
    `${w.r('kalan')}<w:del w:id="1" w:author="a"><w:r><w:rPr><w:vanish/></w:rPr><w:delText>silinen</w:delText></w:r></w:del>`,
  )
  for (const include of [{ hidden: false }, { hidden: true }]) {
    const r = await read({ body: inField + placeholder + deleted }, { include })
    expect([r.text, r.hidden.paragraphs]).toEqual(['sonuç\n\nkalan', 0])
  }
})
it('a drop cap joins the next paragraph (DOCX-31)', async () => {
  const body =
    w.p(w.r('B'), '<w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>') +
    w.para('ugün') +
    w.p(w.r('X'), '<w:framePr w:dropCap="none"/>') +
    w.para('ayrı')
  expect((await read({ body })).blocks.map((b) => b.text)).toEqual(['Bugün', 'X', 'ayrı'])
})

describe('choices the rules leave open', () => {
  const vanish = '<w:vanish/>'
  const both = async (spec: DocxSpec) =>
    Promise.all(
      [false, true].map(async (hidden) => {
        const r = await read(spec, { include: { hidden } })
        return [r.blocks.map((b) => b.text), r.hidden.paragraphs]
      }),
    )

  it('a character style chains only through character styles; an unknown rStyle gives no chain', async () => {
    const styles =
      STYLES +
      w.style('paragraph', 'Normal', '<w:name w:val="Normal"/><w:rPr><w:vanish/></w:rPr>', true) +
      w.style('character', 'PdenK', '<w:name w:val="P den"/><w:basedOn w:val="GizliP"/>')
    // In a paragraph of the default style (hidden): an unknown rStyle and a paragraph style's id give no character
    // chain, so the paragraph chain hides the run; a character style based on a paragraph style id has an empty chain
    // that writes nothing either; a hidden character style XOR the hidden paragraph style shows it.
    const body = w.p(
      w.r('a', rStyle('Yok')) + w.r('b', rStyle('GizliP')) + w.r('c', rStyle('PdenK')) + w.r('d', rStyle('GizliK')),
    )
    expect(await both({ styles, body })).toEqual([
      [['d'], 1],
      [['abcd'], 1],
    ])
  })
  it('an unknown pStyle is the default paragraph style, as for headings', async () => {
    const styles = w.style('paragraph', 'Normal', '<w:name w:val="Normal"/><w:rPr><w:vanish/></w:rPr>', true)
    const body = w.para('gizli', '<w:pStyle w:val="Yok"/>') + w.para('normal', '<w:pStyle w:val="Normal"/>')
    expect(await both({ styles, body })).toEqual([
      [[], 2],
      [['gizli', 'normal'], 2],
    ])
  })
  it('of the run properties, the paragraph mark, a style and docDefaults, the first vanish, specVanish, rStyle and pStyle count', async () => {
    const styles =
      '<w:docDefaults><w:rPrDefault><w:rPr><w:vanish w:val="0"/><w:vanish/></w:rPr></w:rPrDefault></w:docDefaults>' +
      w.style('character', 'K', '<w:rPr><w:vanish w:val="off"/><w:vanish/></w:rPr>') +
      w.style('character', 'H', `<w:rPr>${vanish}</w:rPr>`) +
      w.style('paragraph', 'P', '<w:rPr><w:specVanish w:val="0"/><w:specVanish/></w:rPr>') +
      w.style('paragraph', 'Q', `<w:rPr>${vanish}</w:rPr>`)
    const body =
      w.p(w.r('a', '<w:vanish w:val="0"/><w:vanish/>') + w.r('b', rStyle('K')) + w.r('c')) +
      w.p(w.r('d', `${rStyle('K')}${rStyle('H')}`), '<w:pStyle w:val="P"/><w:pStyle w:val="Q"/>') +
      w.p(w.r('e'), '<w:rPr><w:vanish w:val="0"/><w:vanish/></w:rPr>') +
      w.para('f')
    expect(await both({ styles, body })).toEqual([
      [['abc', 'd', 'e', 'f'], 0],
      [['abc', 'd', 'e', 'f'], 0],
    ])
  })
  it('the paragraph mark is resolved by its own toggles, the paragraph chain and docDefaults only, not by its own rStyle', async () => {
    const styles =
      w.style('character', 'GizliK', `<w:rPr>${vanish}</w:rPr>`) +
      w.style('paragraph', 'P', '<w:rPr><w:specVanish/></w:rPr>') +
      w.style('paragraph', 'Q', `<w:rPr>${vanish}</w:rPr>`)
    // The runs turn the style off for themselves: only the marks are hidden here.
    const body =
      w.p(w.r('a'), `<w:rPr>${rStyle('GizliK')}</w:rPr>`) +
      w.para('b') +
      w.p(w.r('c', '<w:specVanish w:val="0"/>'), '<w:pStyle w:val="P"/>') +
      w.para('d') +
      w.p(w.r('e', '<w:vanish w:val="0"/>'), '<w:pStyle w:val="Q"/><w:rPr><w:vanish w:val="0"/></w:rPr>') +
      w.para('f')
    expect(await both({ styles, body })).toEqual([
      [['a', 'b', 'cd', 'e', 'f'], 0],
      [['a', 'b', 'cd', 'e', 'f'], 0],
    ])
  })
  it('a drop cap is drop or margin as written, from the first w:framePr that has one; a mark is deleted by w:moveFrom too', async () => {
    const frame = (attrs: string) => `<w:framePr${attrs}/>`
    const body =
      w.p(w.r('A'), frame(' w:dropCap="margin"')) +
      w.para('1') +
      w.p(w.r('B'), frame(' w:dropCap="Drop"')) +
      w.para('2') +
      w.p(w.r('C'), frame(' w:wrap="around"') + frame(' w:dropCap="drop"')) +
      w.para('3') +
      w.p(w.r('D'), '<w:rPr><w:moveFrom w:id="1" w:author="a"/></w:rPr>') +
      w.para('4') +
      w.p(w.r('E'), '<w:rPr><w:x><w:del w:id="1" w:author="a"/></w:x></w:rPr>') +
      w.para('5')
    expect((await read({ body })).blocks.map((b) => b.text)).toEqual(['A1', 'B', '2', 'C3', 'D4', 'E', '5'])
  })
  it('the old properties of a tracked paragraph change neither join nor hide', async () => {
    const change = (pPr: string) => `<w:pPrChange w:id="1" w:author="a"><w:pPr>${pPr}</w:pPr></w:pPrChange>`
    const oldMark =
      '<w:rPr><w:rPrChange w:id="2" w:author="a"><w:rPr><w:vanish/><w:del w:id="3" w:author="a"/></w:rPr></w:rPrChange></w:rPr>'
    const body =
      w.p(w.r('a'), change('<w:framePr w:dropCap="drop"/><w:pStyle w:val="Q"/>')) +
      w.para('b') +
      w.p(w.r('c'), oldMark) +
      w.para('d')
    const styles = w.style('paragraph', 'Q', '<w:rPr><w:vanish/></w:rPr>')
    expect(await both({ styles, body })).toEqual([
      [['a', 'b', 'c', 'd'], 0],
      [['a', 'b', 'c', 'd'], 0],
    ])
  })
  it('hidden text counts when it has a character the output keeps: not tabs, breaks, NBSP, soft hyphens, ZWSP', async () => {
    const run = (content: string) => `<w:r><w:rPr><w:vanish/></w:rPr>${content}</w:r>`
    const body =
      w.p(w.r('a') + run(`<w:tab/><w:br/><w:cr/><w:ptab/><w:t>${NBSP}${SHY}${ZWSP}${IDSP}</w:t>`)) +
      w.p(w.r('b') + run('<w:sym w:font="Symbol" w:char="F0B7"/>')) +
      w.p(w.r('c') + run('<w:noBreakHyphen/>')) +
      w.p(w.r('d') + run(`<w:t>${ZWJ}</w:t>`))
    const [hidden] = await both({ body })
    expect(hidden).toEqual([['a', 'b', 'c', 'd'], 3])
  })
  it('a run inside a hidden run (a ruby base) is hidden with it; inside a shown run, its own properties decide', async () => {
    const ruby = (outer: string, inner: string) =>
      `<w:r><w:rPr>${outer}</w:rPr><w:ruby><w:rt>${w.r('かん')}</w:rt><w:rubyBase>${w.r('漢', inner)}</w:rubyBase></w:ruby></w:r>`
    const off = '<w:vanish w:val="0"/>'
    const body =
      w.p(w.r('a') + ruby(vanish, '')) +
      w.p(w.r('b') + ruby('', vanish)) +
      // Word hides a run's whole content: the base's own w:vanish off does not show it.
      w.p(w.r('c') + ruby(vanish, off)) +
      w.p(w.r('d') + ruby(off, ''))
    expect(await both({ body })).toEqual([
      [['a', 'b', 'c', 'd漢'], 3],
      [['a漢', 'b漢', 'c漢', 'd漢'], 3],
    ])
  })
  it("a checkbox's glyph is hidden as the last run of its content, else as its w:sdtPr/w:rPr says", async () => {
    const box = (rPr: string | undefined, content: string) =>
      `<w:sdt><w:sdtPr>${rPr === undefined ? '' : `<w:rPr>${rPr}</w:rPr>`}<w14:checkbox/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
    const off = '<w:vanish w:val="0"/>'
    const styles = w.style('paragraph', 'GizliP', `<w:rPr>${vanish}</w:rPr>`)
    const body =
      // The content run decides, not the w:sdtPr/w:rPr (formatting for text typed later, ECMA-376 §17.5.2.27).
      w.p(w.r('a') + box(off, w.r('☒', vanish))) +
      w.p(w.r('b') + box(vanish, w.r('☒', off))) +
      // A run without properties is hidden by its paragraph's style.
      w.p(w.r('c', off) + box(off, w.r('☒')), '<w:pStyle w:val="GizliP"/><w:rPr><w:vanish w:val="0"/></w:rPr>') +
      // Of several runs, the last one decides.
      w.p(w.r('d') + box(undefined, w.r('☒', vanish) + w.r('', off))) +
      w.p(w.r('e') + box(undefined, w.r('☒', off) + w.r('', vanish))) +
      // Without a content run, the w:sdtPr/w:rPr are the glyph's own properties, in the paragraph's chain.
      w.p(w.r('f') + box(vanish, '')) +
      w.p(w.r('g', off) + box(off, ''), '<w:pStyle w:val="GizliP"/><w:rPr><w:vanish w:val="0"/></w:rPr>') +
      w.p(w.r('h', off) + box(undefined, ''), '<w:pStyle w:val="GizliP"/><w:rPr><w:vanish w:val="0"/></w:rPr>')
    expect(await both({ styles, body })).toEqual([
      [['a', 'b☐', 'c', 'd☐', 'e', 'f', 'g☐', 'h'], 5],
      [['a☐', 'b☐', 'c☐', 'd☐', 'e☐', 'f☐', 'g☐', 'h☐'], 5],
    ])
  })
  it("a block checkbox's glyph is hidden as the last run of its content, in that run's paragraph", async () => {
    const defaults = '<w:docDefaults><w:rPrDefault><w:rPr><w:vanish/></w:rPr></w:rPrDefault></w:docDefaults>'
    const block = (content: string) =>
      `<w:sdt><w:sdtPr><w14:checkbox/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
    const body =
      block(w.para('☒')) +
      block(w.p(w.r('☒', '<w:vanish w:val="0"/>'))) +
      block('') +
      w.para('metin', '<w:rPr><w:vanish w:val="0"/></w:rPr>')
    // docDefaults hide the first glyph's run, the third glyph (no run, no w:sdtPr/w:rPr) and the text run of 'metin'.
    expect(await both({ styles: defaults, body })).toEqual([
      [['☐'], 3],
      [['☐', '☐', '☐', 'metin'], 3],
    ])
  })
  it('a checkbox hidden by direct formatting is left out with its paragraph, whose hidden mark joins the next', async () => {
    const box = `<w:sdt><w:sdtPr><w:rPr>${vanish}</w:rPr><w14:checkbox/></w:sdtPr><w:sdtContent>${w.r('☐', vanish)}</w:sdtContent></w:sdt>`
    const body = w.p(box + w.r(' gizli seçenek', vanish), `<w:rPr>${vanish}</w:rPr>`) + w.para('görünür')
    expect(await both({ body })).toEqual([
      [['görünür'], 1],
      [['☐ gizli seçenek', 'görünür'], 1],
    ])
  })
  it("a form field's value is hidden by the run of its end", async () => {
    const fld = (type: string, rPr = '') =>
      `<w:r><w:rPr>${rPr}</w:rPr><w:fldChar w:fldCharType="${type}">${type === 'begin' ? '<w:ffData><w:checkBox><w:checked/></w:checkBox></w:ffData>' : ''}</w:fldChar></w:r>`
    const box = (begin: string, end: string) =>
      `${fld('begin', begin)}<w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r>${fld('end', end)}`
    const body = w.p(w.r('a') + box(vanish, '')) + w.p(w.r('b') + box('', vanish))
    expect(await both({ body })).toEqual([
      [['a☒', 'b'], 1],
      [['a☒', 'b☒'], 1],
    ])
  })
  it('each paragraph counts its own hidden text: a paragraph in a text box apart from the one around it', async () => {
    const box = (inner: string) =>
      `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    const outer = w.p(w.r('dış', vanish) + box(w.p(w.r('iç', vanish))) + w.r('son'))
    expect((await read({ body: outer })).hidden.paragraphs).toBe(2)
  })
  it('character style chains longer than maxXmlDepth fail the document like paragraph ones', async () => {
    const chain = (n: number) =>
      Array.from({ length: n }, (_, i) =>
        w.style('character', `K${i}`, i === 0 ? '' : `<w:basedOn w:val="K${i - 1}"/>`),
      ).join('')
    expect((await read({ styles: chain(8), body: w.para('x') }, { limits: { maxXmlDepth: 8 } })).text).toBe('x')
    expect(
      asFailure(await readDocument({ styles: chain(9), body: w.para('x') }, { limits: { maxXmlDepth: 8 } })).error,
    ).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxXmlDepth', part: 'word/styles.xml' })
  })
})
