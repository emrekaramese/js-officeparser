import type { ExtractOptions } from '../../../src/api/types.ts'
import { StyleSheet } from '../../../src/formats/docx/styles.ts'
import { asFailure, asSuccess } from '../../helpers/common.ts'
import { DOCX_REL, type DocxSpec, w } from '../../helpers/docx.ts'
import { readDocument } from '../../helpers/read.ts'

const read = async (spec: DocxSpec, opts?: ExtractOptions) => asSuccess(await readDocument(spec, opts))

const NUMBERING =
  '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl><w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>' +
  '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl><w:lvl w:ilvl="1"><w:numFmt w:val="lowerLetter"/></w:lvl>' +
  '<w:lvl w:ilvl="2"><w:numFmt w:val="none"/></w:lvl><w:lvl w:ilvl="8"><w:numFmt w:val="upperRoman"/></w:lvl></w:abstractNum>' +
  '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
  '<w:num w:numId="3"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:lvlOverride></w:num>'
const numPr = (numId: string, ilvl?: string) =>
  `<w:numPr>${ilvl === undefined ? '' : `<w:ilvl w:val="${ilvl}"/>`}<w:numId w:val="${numId}"/></w:numPr>`
const items = async (spec: DocxSpec, opts?: ExtractOptions) =>
  (await read(spec, opts)).blocks.map((b) => (b.kind === 'list-item' ? [b.text, b.level, b.ordered] : [b.text, b.kind]))

it('resolves numId → abstractNum → level → numFmt, lvlOverride first (DOCX-10)', async () => {
  const body =
    w.para('madde', numPr('1')) +
    w.para('alt madde', numPr('1', '1')) +
    w.para('bir', numPr('2')) +
    w.para('a', numPr('2', '1')) +
    w.para('numarasız', numPr('2', '2')) +
    w.para('override', numPr('3'))
  expect(await items({ numbering: NUMBERING, body })).toEqual([
    ['madde', 0, false],
    ['alt madde', 1, false],
    ['bir', 0, true],
    ['a', 1, true],
    ['numarasız', 'paragraph'],
    ['override', 0, false],
  ])
})
it('numId 0 removes the numbering; a numbered heading stays a heading (DOCX-12, DOCX-13, D2)', async () => {
  const styles =
    w.style('paragraph', 'Liste', `<w:name w:val="List Paragraph"/><w:pPr>${numPr('2')}</w:pPr>`) +
    w.style('paragraph', 'B1', '<w:name w:val="heading 1"/>')
  const body =
    w.para('stilden', '<w:pStyle w:val="Liste"/>') +
    w.para('kaldırıldı', `<w:pStyle w:val="Liste"/>${numPr('0')}`) +
    w.para('Başlık', `<w:pStyle w:val="B1"/>${numPr('2')}`)
  expect(await items({ styles, numbering: NUMBERING, body })).toEqual([
    ['stilden', 0, true],
    ['kaldırıldı', 'paragraph'],
    ['Başlık', 'heading'],
  ])
})
it('takes numId from the style chain and ilvl from the paragraph (DOCX-11)', async () => {
  const styles =
    w.style('paragraph', 'Ana', `<w:name w:val="Ana"/><w:pPr>${numPr('1')}</w:pPr>`) +
    w.style('paragraph', 'Alt', '<w:name w:val="Alt"/><w:basedOn w:val="Ana"/>')
  const body = w.para('x', '<w:pStyle w:val="Alt"/><w:numPr><w:ilvl w:val="1"/></w:numPr>')
  expect(await items({ styles, numbering: NUMBERING, body })).toEqual([['x', 1, false]])
})
it('follows numStyleLink to the numbering style (DOCX-11, D3)', async () => {
  const numbering =
    NUMBERING +
    '<w:abstractNum w:abstractNumId="7"><w:numStyleLink w:val="MaddeStili"/></w:abstractNum>' +
    '<w:abstractNum w:abstractNumId="8"><w:styleLink w:val="MaddeStili"/><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>' +
    '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num><w:num w:numId="8"><w:abstractNumId w:val="8"/></w:num>'
  const styles = w.style('numbering', 'MaddeStili', `<w:name w:val="Madde Stili"/><w:pPr>${numPr('8')}</w:pPr>`)
  expect(await items({ styles, numbering, body: w.para('bağlı', numPr('7')) })).toEqual([['bağlı', 0, false]])
})
it('a cyclic or broken link, an unknown numId and an undefined level give paragraphs', async () => {
  const numbering =
    NUMBERING +
    '<w:abstractNum w:abstractNumId="9"><w:numStyleLink w:val="Dongu"/></w:abstractNum><w:num w:numId="9"><w:abstractNumId w:val="9"/></w:num>' +
    '<w:abstractNum w:abstractNumId="10"><w:numStyleLink w:val="Yok"/></w:abstractNum><w:num w:numId="10"><w:abstractNumId w:val="10"/></w:num>'
  const styles = w.style('numbering', 'Dongu', `<w:pPr>${numPr('9')}</w:pPr>`)
  const body =
    w.para('döngü', numPr('9')) +
    w.para('yok', numPr('10')) +
    w.para('bilinmeyen', numPr('42')) +
    w.para('tanımsız', numPr('1', '5'))
  expect(await items({ styles, numbering, body })).toEqual([
    ['döngü', 'paragraph'],
    ['yok', 'paragraph'],
    ['bilinmeyen', 'paragraph'],
    ['tanımsız', 'paragraph'],
  ])
})
it('reads an ilvl that is not a number as 0 and one above 8 as 8', async () => {
  expect(
    await items({ numbering: NUMBERING, body: w.para('a', numPr('2', 'x')) + w.para('b', numPr('2', '12')) }),
  ).toEqual([
    ['a', 0, true],
    ['b', 8, true],
  ])
})
it('a numbering part that cannot be read is skipped; its items become paragraphs (DOCX-39)', async () => {
  const r = await readDocument({
    numbering: NUMBERING,
    parts: { 'word/numbering.xml': '<w:numbering' },
    body: w.para('x', numPr('1')),
  })
  expect(r).toMatchObject({
    status: 'partial',
    blocks: [{ kind: 'paragraph', text: 'x' }],
    warnings: [{ code: 'PART_SKIPPED', part: 'word/numbering.xml' }],
  })
})

describe('choices the rules leave open', () => {
  const numberingXml = (inner: string) =>
    `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${inner}</w:numbering>`
  const list = (format: string) =>
    `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="${format}"/></w:lvl></w:abstractNum>` +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
  // abstractNum i (w:num i + 1) links to style L<i>, whose numId i + 2 names abstractNum i + 1; the last is a bullet list.
  const chain = (n: number) => {
    let numbering = ''
    let styles = ''
    for (let i = 0; i < n; i++) {
      const last = i === n - 1
      const inner = last ? '<w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl>' : `<w:numStyleLink w:val="L${i}"/>`
      numbering += `<w:abstractNum w:abstractNumId="${i}">${inner}</w:abstractNum><w:num w:numId="${i + 1}"><w:abstractNumId w:val="${i}"/></w:num>`
      if (!last) styles += w.style('numbering', `L${i}`, `<w:pPr>${numPr(String(i + 2))}</w:pPr>`)
    }
    return { numbering, styles }
  }

  it('ilvl is the nearest of the style chain on its own, whichever style gives the numId', async () => {
    const styles =
      w.style('paragraph', 'Ana', `<w:name w:val="Ana"/><w:pPr>${numPr('2', '2')}</w:pPr>`) +
      w.style(
        'paragraph',
        'Orta',
        '<w:name w:val="Orta"/><w:basedOn w:val="Ana"/><w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr>',
      ) +
      w.style('paragraph', 'Duzey', `<w:name w:val="Duzey"/><w:pPr>${numPr('1', '1')}</w:pPr>`)
    const body = w.para('orta', '<w:pStyle w:val="Orta"/>') + w.para('kendi', `<w:pStyle w:val="Duzey"/>${numPr('2')}`)
    expect(await items({ styles, numbering: NUMBERING, body })).toEqual([
      ['orta', 1, true],
      ['kendi', 1, true],
    ])
  })
  it('the first ilvl with a value counts, in a paragraph and in a style; one that is not an integer is 0', async () => {
    const styles =
      w.style('paragraph', 'Bir', `<w:name w:val="Bir"/><w:pPr>${numPr('2', '1')}</w:pPr>`) +
      w.style(
        'paragraph',
        'X',
        '<w:name w:val="X"/><w:basedOn w:val="Bir"/><w:pPr><w:numPr><w:ilvl w:val="x"/></w:numPr></w:pPr>',
      )
    const own = (ilvls: string) => `<w:pStyle w:val="Bir"/><w:numPr>${ilvls}</w:numPr>`
    const body =
      w.para('a', own('<w:ilvl w:val="1.5"/><w:ilvl w:val="1"/>')) +
      w.para('b', own('<w:ilvl/><w:ilvl w:val=" -3 "/>')) +
      w.para('c', own('<w:ilvl/>')) +
      w.para('d', '<w:pStyle w:val="X"/>') +
      w.para('e', numPr('2', ' +01 '))
    expect(await items({ styles, numbering: NUMBERING, body })).toEqual([
      ['a', 0, true],
      ['b', 0, true],
      ['c', 1, true],
      ['d', 0, true],
      ['e', 1, true],
    ])
  })
  it('numId and abstractNumId are integers (white space, sign and leading zeros allowed); 0 never names a w:num', async () => {
    const numbering =
      NUMBERING +
      '<w:num w:numId=" 04 "><w:abstractNumId w:val=" +1 "/></w:num>' +
      '<w:num w:numId="0"><w:abstractNumId w:val="0"/></w:num>' +
      '<w:abstractNum w:abstractNumId="5"><w:numStyleLink w:val="Sifir"/></w:abstractNum>' +
      '<w:num w:numId="5"><w:abstractNumId w:val="5"/></w:num>'
    const styles =
      w.style('numbering', 'Sifir', `<w:pPr>${numPr('00')}</w:pPr>`) +
      w.style('paragraph', 'Liste', `<w:name w:val="Liste"/><w:pPr>${numPr('2')}</w:pPr>`)
    const body =
      w.para('a', numPr(' 2 ')) +
      w.para('b', numPr('4', '1')) +
      w.para('c', numPr('-0')) +
      w.para('d', numPr('0')) +
      w.para('e', numPr('5')) +
      w.para('f', numPr('2.0')) +
      w.para('g', `<w:pStyle w:val="Liste"/>${numPr('x')}`) +
      w.para('h', '<w:pStyle w:val="Liste"/><w:numPr><w:numId/></w:numPr>')
    expect(await items({ styles, numbering, body })).toEqual([
      ['a', 0, true],
      ['b', 1, true],
      ['c', 'paragraph'],
      ['d', 'paragraph'],
      ['e', 'paragraph'],
      ['f', 'paragraph'],
      ['g', 'paragraph'],
      ['h', 0, true],
    ])
  })
  it('the first w:num, abstractNum and lvl of an id count, and of each the first valid value', async () => {
    const numbering =
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt/><w:numFmt w:val="bullet"/><w:numFmt w:val="decimal"/></w:lvl>' +
      '<w:lvl w:ilvl="0"><w:numFmt w:val="none"/></w:lvl></w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="2"><w:numStyleLink/><w:numStyleLink w:val="Madde"/><w:numStyleLink w:val="Yok"/></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="x"/><w:abstractNumId w:val="0"/><w:abstractNumId w:val="1"/></w:num>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>' +
      '<w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>'
    const styles = w.style('numbering', 'Madde', `<w:pPr>${numPr('1')}</w:pPr>`)
    const body = w.para('a', numPr('1')) + w.para('b', numPr('1', '1')) + w.para('c', numPr('2'))
    expect(await items({ styles, numbering, body })).toEqual([
      ['a', 0, false],
      ['b', 'paragraph'],
      ['c', 0, false],
    ])
  })
  it('a level is defined by its lvlOverride or its abstractNum; an override without numFmt takes the abstractNum one', async () => {
    const numbering =
      NUMBERING +
      '<w:num w:numId="20"><w:abstractNumId w:val="0"/>' +
      '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride>' +
      '<w:lvlOverride w:ilvl="1"><w:lvl w:ilvl="1"><w:start w:val="1"/></w:lvl></w:lvlOverride>' +
      '<w:lvlOverride w:ilvl="3"><w:lvl w:ilvl="3"/></w:lvlOverride>' +
      '<w:lvlOverride w:ilvl="4"><w:lvl w:ilvl="0"><w:numFmt w:val="upperLetter"/></w:lvl></w:lvlOverride></w:num>' +
      '<w:num w:numId="21"><w:abstractNumId w:val="99"/>' +
      '<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:lvlOverride></w:num>'
    const body =
      ['0', '1', '3', '4'].map((l) => w.para(`l${l}`, numPr('20', l))).join('') + w.para('kayıp', numPr('21'))
    expect(await items({ numbering, body })).toEqual([
      ['l0', 0, false],
      ['l1', 1, false],
      ['l3', 3, true],
      ['l4', 4, true],
      ['kayıp', 'paragraph'],
    ])
  })
  it("through numStyleLink: the paragraph's w:num gives the overrides, its ilvl the level; the link's own levels do not count", async () => {
    const numbering =
      NUMBERING +
      '<w:abstractNum w:abstractNumId="7"><w:numStyleLink w:val="Stil"/><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="8"><w:styleLink w:val="Stil"/><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl>' +
      '<w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="7"><w:abstractNumId w:val="7"/>' +
      '<w:lvlOverride w:ilvl="1"><w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/></w:lvl></w:lvlOverride></w:num>' +
      '<w:num w:numId="8"><w:abstractNumId w:val="8"/>' +
      '<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:lvlOverride></w:num>'
    const styles = w.style('numbering', 'Stil', `<w:pPr>${numPr('8', '1')}</w:pPr>`)
    expect(await items({ styles, numbering, body: w.para('a', numPr('7')) + w.para('b', numPr('7', '1')) })).toEqual([
      ['a', 0, false],
      ['b', 1, true],
    ])
  })
  it('a numStyleLink chain of maxXmlDepth abstract numberings is read; a longer one is LIMIT_EXCEEDED once used', async () => {
    const opts = { limits: { maxXmlDepth: 32 } }
    expect(await items({ ...chain(32), body: w.para('x', numPr('1')) }, opts)).toEqual([['x', 0, false]])
    expect(await items({ ...chain(33), body: w.para('x', numPr('2')) }, opts)).toEqual([['x', 0, false]])
    // The second paragraph's chain is the first one's (known by then) and one more abstract numbering.
    for (const body of [w.para('x', numPr('1')), w.para('x', numPr('2')) + w.para('y', numPr('1'))])
      expect(asFailure(await readDocument({ ...chain(33), body }, opts)).error).toMatchObject({
        code: 'LIMIT_EXCEEDED',
        message: 'Numbering style links are longer than maxXmlDepth (32)',
        limit: 'maxXmlDepth',
        part: 'word/numbering.xml',
      })
  })
  it('resolves each numStyleLink once per document, however many paragraphs use its chain', async () => {
    const spy = vi.spyOn(StyleSheet.prototype, 'styleNumbering')
    try {
      const spec = chain(6)
      expect(await items({ ...spec, body: w.para('x', numPr('1')) })).toEqual([['x', 0, false]])
      const one = spy.mock.calls.length
      spy.mockClear()
      const body = Array.from({ length: 300 }, (_, i) => w.p('', numPr(String((i % 6) + 1)))).join('')
      expect(await items({ ...spec, body: body + w.para('son', numPr('3')) })).toEqual([['son', 0, false]])
      expect([one, spy.mock.calls.length]).toEqual([5, 5])
    } finally {
      spy.mockRestore()
    }
  })
  it('an id beyond the safe integers (2^53 - 1) is not an id; a level that large is still above 8', async () => {
    const numbering =
      NUMBERING +
      '<w:num w:numId="9007199254740993"><w:abstractNumId w:val="0"/></w:num>' +
      '<w:num w:numId="9007199254740992"><w:abstractNumId w:val="1"/></w:num>' +
      '<w:num w:numId="9007199254740991"><w:abstractNumId w:val="1"/></w:num>' +
      '<w:abstractNum w:abstractNumId="9007199254740993"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="30"><w:abstractNumId w:val="9007199254740992"/></w:num>'
    const body =
      w.para('a', numPr('9007199254740992')) +
      w.para('b', numPr('9007199254740993')) +
      w.para('c', numPr('9007199254740991')) +
      w.para('d', numPr('30')) +
      w.para('e', numPr('2', '99999999999999999999'))
    expect(await items({ numbering, body })).toEqual([
      ['a', 'paragraph'],
      ['b', 'paragraph'],
      ['c', 0, true],
      ['d', 'paragraph'],
      ['e', 8, true],
    ])
  })
  it("reads numPr only from the paragraph's own w:pPr: not from old properties or a text box's paragraphs", async () => {
    const box = `<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${w.para('kutu') + w.para('kutu madde', numPr('1'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    const body =
      w.para('eski', `<w:pPrChange w:id="1" w:author="a"><w:pPr>${numPr('1')}</w:pPr></w:pPrChange>`) +
      w.p(box + w.r('metin'), numPr('2'))
    expect(await items({ numbering: NUMBERING, body })).toEqual([
      ['eski', 'paragraph'],
      ['kutu', 'paragraph'],
      ['kutu madde', 0, false],
      ['metin', 0, true],
    ])
  })
  it('numFmt is compared as written; one in mc:AlternateContent (Word 2010 custom formats) is read from the Fallback', async () => {
    // Word writes `custom` in the Choice; `none` there tells the branches apart (the Choice would give a paragraph).
    const custom =
      '<mc:AlternateContent><mc:Choice Requires="w14"><w:numFmt w:val="none" w:format="001, 002, 003, ..."/></mc:Choice>' +
      '<mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>'
    const numbering =
      '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="Bullet"/></w:lvl>' +
      `<w:lvl w:ilvl="1"><w:numFmt w:val=" none "/></w:lvl><w:lvl w:ilvl="2"><w:start w:val="1"/>${custom}</w:lvl></w:abstractNum>` +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    const body = w.para('a', numPr('1', '0')) + w.para('b', numPr('1', '1')) + w.para('c', numPr('1', '2'))
    expect(await items({ numbering, body })).toEqual([
      ['a', 0, true],
      ['b', 1, true],
      ['c', 2, true],
    ])
  })
  it('without a numbering part numbered paragraphs are paragraphs, with no warning', async () => {
    expect(await read({ body: w.para('x', numPr('1')) })).toMatchObject({
      status: 'ok',
      blocks: [{ kind: 'paragraph', text: 'x' }],
      warnings: [],
    })
  })
  it('the numbering part is the target of the first internal relationship of type numbering', async () => {
    const rels = [
      { id: 'rIdX', type: DOCX_REL.numbering, target: 'https://example.com/numbering.xml', external: true },
      { id: 'rIdA', type: DOCX_REL.numbering, target: 'num-a.xml' },
      { id: 'rIdB', type: DOCX_REL.numbering, target: 'num-b.xml' },
    ]
    const parts = { 'word/num-a.xml': numberingXml(list('bullet')), 'word/num-b.xml': numberingXml(list('decimal')) }
    expect(await items({ rels, parts, body: w.para('x', numPr('1')) })).toEqual([['x', 0, false]])
  })
  it('a numbering part whose root is not w:numbering is skipped; unreadable relationships warn once', async () => {
    const wrongRoot = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
    const body = w.para('x', numPr('1'))
    expect(await readDocument({ numbering: '', parts: { 'word/numbering.xml': wrongRoot }, body })).toMatchObject({
      status: 'partial',
      blocks: [{ kind: 'paragraph', text: 'x' }],
      warnings: [
        {
          code: 'PART_SKIPPED',
          part: 'word/numbering.xml',
          message: 'The part could not be read and was skipped: Unexpected root element <w:styles>',
        },
      ],
    })
    const rels = { 'word/_rels/document.xml.rels': '<Relationships' }
    expect(await readDocument({ styles: '', numbering: NUMBERING, parts: rels, body })).toMatchObject({
      status: 'partial',
      blocks: [{ kind: 'paragraph', text: 'x' }],
      warnings: [{ code: 'PART_SKIPPED', part: 'word/_rels/document.xml.rels' }],
    })
  })
})
