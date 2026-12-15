import type { ExtractResult, ExtractSuccess } from '../../../src/api/types.ts'
import { asSuccess } from '../../helpers/common.ts'
import { book, buildXlsx, readBook, smartArtParts, type XlsxSpec, xdr, xlsxFiles } from '../../helpers/xlsx.ts'
import { zip } from '../../helpers/zip.ts'

const D = 'xl/drawings/drawing1.xml'
const para = (text: string, sheet = 'S', hidden = false) => ({
  kind: 'paragraph',
  text,
  path: [sheet],
  source: { format: 'xlsx', sheet, sheetNumber: 1, hidden, part: 'drawing' },
})
const texts = (r: { blocks: readonly { kind: string; text: string; source: { part: string } }[] }) =>
  r.blocks.filter((b) => b.source.part === 'drawing').map((b) => b.text)
const sa = smartArtParts({
  data: [{ type: 'doc' }, { text: 'Bir' }, { text: 'İki' }],
  cxn: [
    { src: 0, dest: 1 },
    { src: 0, dest: 2 },
  ],
})

it('adds text box paragraphs and list items after the table (XLSX-12)', async () => {
  const r = await book({
    sheets: [
      {
        name: 'S',
        rows: [['a']],
        drawing: xdr.textBox([
          'Not 1',
          { text: 'Madde', bullet: 'char', lvl: 1 },
          { text: 'Sıra', bullet: 'autonum' },
          { text: 'Düz', bullet: 'none' },
        ]),
      },
    ],
  })
  expect(r.blocks.slice(2)).toEqual([
    para('Not 1'),
    { ...para('Madde'), kind: 'list-item', level: 1, ordered: false },
    { ...para('Sıra'), kind: 'list-item', level: 0, ordered: true },
    para('Düz'),
  ])
})

it('drawing text of a sheet without cells gets the heading and counts the sheet', async () => {
  const r = await book({ sheets: [{ name: 'S', drawing: xdr.textBox(['Yalnız şekil']) }] })
  expect([r.blocks.map((b) => b.kind), r.stats.sheets]).toEqual([['heading', 'paragraph'], 1])
})

it('reads groups and all three anchors in document order', async () => {
  const drawing =
    xdr.group([xdr.sp(['g1']), xdr.sp(['g2'])]) +
    xdr.textBox(['tek'], { anchor: 'oneCell' }) +
    xdr.textBox(['mutlak'], { anchor: 'absolute' }) +
    xdr.picture()
  expect(texts(await book({ sheets: [{ name: 'S', drawing }] }))).toEqual(['g1', 'g2', 'tek', 'mutlak'])
})

it('hidden shapes are left out and counted once at the outermost hidden level (XLSX-36)', async () => {
  const drawing =
    xdr.textBox(['gizli kutu'], { hidden: '1' }) +
    xdr.group([xdr.sp(['a']), xdr.sp(['b'], { hidden: 'true' })], { hidden: '1' }) +
    xdr.textBox(['görünür']) +
    xdr.textBox([' '], { hidden: '1' })
  const spec: XlsxSpec = { sheets: [{ name: 'S', drawing }] }
  const off = await book(spec)
  expect([texts(off), off.hidden.shapes]).toEqual([['görünür'], 2])
  const on = await book(spec, { include: { hidden: true } })
  expect([texts(on), on.hidden.shapes]).toEqual([['gizli kutu', 'a', 'b', 'görünür'], 2])
})

it('warns on charts and chartex frames; the chartex fallback text never leaks (XLSX-13)', async () => {
  const spec: XlsxSpec = {
    sheets: [{ name: 'S', rows: [['a']], drawing: xdr.chart() + xdr.chart({ ex: true }) + xdr.chart({ hidden: '1' }) }],
  }
  const off = await book(spec)
  expect([off.text, off.warnings]).toEqual([
    'S\n\na',
    [{ code: 'UNSUPPORTED_CONTENT', message: 'Charts are not extracted', part: D, kind: 'chart', count: 2 }],
  ])
  expect((await book(spec, { include: { hidden: true } })).warnings.map((w) => w.count)).toEqual([3])
})

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
const ANCHOR_AT =
  '<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
  '<xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'

it('a slicer gives no text and no warning; its fallback text never leaks', async () => {
  const slicer =
    `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15">` +
    `<xdr:twoCellAnchor editAs="oneCell">${ANCHOR_AT}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Şehir"/>` +
    '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer">' +
    '<sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="Şehir"/></a:graphicData></a:graphic>' +
    '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></mc:Choice>' +
    `<mc:Fallback><xdr:twoCellAnchor editAs="oneCell">${ANCHOR_AT}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/>` +
    '<xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r>' +
    '<a:t>This shape represents a table slicer.</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>' +
    '</mc:Fallback></mc:AlternateContent>'
  const r = await book({ sheets: [{ name: 'S', rows: [['a']], drawing: slicer }] })
  expect([texts(r), r.warnings]).toEqual([[], []])
})

it('a form control stand-in (a hidden xdr:sp that names its VML control) is visible text (spec §8.6)', async () => {
  const spec: XlsxSpec = { sheets: [{ name: 'S', rows: [['a']], drawing: xdr.checkBox('Check Box 1') }] }
  for (const include of [{}, { include: { hidden: true } }]) {
    const r = await book(spec, include)
    expect([r.blocks.slice(2), r.hidden.found, r.hidden.shapes]).toEqual([[para('Check Box 1')], false, 0])
  }
})

it('adds SmartArt text after the table through the shared reader (XLSX-12)', async () => {
  const r = await book({
    sheets: [{ name: 'S', rows: [['a']], drawing: xdr.smartArt(), drawingRels: sa.rels }],
    extra: sa.files,
  })
  expect(r.blocks.slice(2)).toEqual([para('Bir'), para('İki')])
})

it('a hidden sheet with only drawing or SmartArt text is counted; with include.hidden it is output as hidden', async () => {
  const spec: XlsxSpec = {
    sheets: [
      { name: 'V', rows: [['v']] },
      { name: 'H', state: 'hidden', drawing: xdr.textBox(['gizli not']) + xdr.smartArt(), drawingRels: sa.rels },
    ],
    extra: sa.files,
  }
  const off = await book(spec)
  expect([off.text, off.hidden.sheets, off.hidden.shapes]).toEqual(['V\n\nv', 1, 0])
  const on = await book(spec, { include: { hidden: true } })
  expect([texts(on), on.blocks.filter((b) => b.source.format === 'xlsx' && b.source.hidden).length]).toEqual([
    ['gizli not', 'Bir', 'İki'],
    4,
  ])
})

describe('part policy of drawings (XLSX-35)', () => {
  const base = { name: 'S', rows: [['a']], drawing: xdr.textBox(['t']) }
  it('a drawing that cannot be read is skipped; the table stays', async () => {
    for (const patch of [{ [D]: '<xdr:wsDr' }, { [D]: null }]) {
      const r = await book({ sheets: [base], extra: patch })
      expect([r.text, r.status, r.warnings.map((w) => [w.code, w.part])]).toEqual([
        'S\n\na',
        'partial',
        [['PART_SKIPPED', D]],
      ])
    }
  })
  it('a sheet rels part that cannot be read is skipped on its name; a drawing rel of another kind is ignored', async () => {
    const bad = await book({ sheets: [base], extra: { 'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships' } })
    expect(bad.warnings.map((w) => w.part)).toEqual(['xl/worksheets/_rels/sheet1.xml.rels'])
    const other = await book({
      sheets: [{ name: 'S', rows: [['a']] }],
      extra: {
        'xl/worksheets/sheet1.xml': `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c></row></sheetData><drawing r:id="rIdYok"/></worksheet>`,
      },
    })
    expect([other.text, other.warnings]).toEqual(['S\n\na', []])
  })
  it('reads Strict drawings alike', async () => {
    expect((await book({ sheets: [base], strict: true })).blocks).toEqual((await book({ sheets: [base] })).blocks)
  })
})

const DRAWING_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing'
const wsDr = (inner: string) =>
  '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"' +
  ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
  ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${inner}</xdr:wsDr>`
/** A sheet that names the drawing of sheet 1 (`xl/drawings/drawing1.xml`) through a relationship of its own. */
const sharing = (name: string, extra: Partial<XlsxSpec['sheets'][number]> = {}) => ({
  name,
  rels: [{ id: 'rIdD', type: DRAWING_REL, target: '../drawings/drawing1.xml' }],
  after: '<drawing r:id="rIdD"/>',
  ...extra,
})
const plain = (r: ExtractResult) => JSON.parse(JSON.stringify(r)) as unknown
const parts = (r: { warnings: readonly { code: string; part?: string }[] }) => r.warnings.map((w) => [w.code, w.part])
/** A SmartArt frame without its anchor, for groups. */
const smartArtFrame = (() => {
  const anchored = xdr.smartArt()
  return anchored.slice(anchored.indexOf('<xdr:graphicFrame'), anchored.indexOf('<xdr:clientData/>'))
})()
const BROKEN_DATA = { ...sa.files, 'xl/diagrams/data1.xml': '<dgm:dataModel' }

describe('the drawing step of the workbook reader (F7, F8)', () => {
  it('a drawing shared by sheets is read once; a hidden sheet that probes it first leaves it to a later sheet', async () => {
    const spec: XlsxSpec = {
      sheets: [
        { name: 'H', state: 'hidden', drawing: xdr.textBox(['ortak']) + xdr.smartArt(), drawingRels: sa.rels },
        sharing('V', { rows: [['v']] }),
        sharing('W'),
      ],
      extra: sa.files,
    }
    const sheetsOf = (r: ExtractSuccess) => r.blocks.map((b) => (b.source.format === 'xlsx' ? b.source.sheet : ''))
    const off = await book(spec)
    expect([texts(off), sheetsOf(off), off.hidden.sheets]).toEqual([
      ['ortak', 'Bir', 'İki'],
      ['V', 'V', 'V', 'V', 'V'],
      1,
    ])
    const on = await book(spec, { include: { hidden: true } })
    expect([texts(on), sheetsOf(on)]).toEqual([
      ['ortak', 'Bir', 'İki'],
      ['H', 'H', 'H', 'H', 'V', 'V'],
    ])
  })

  it('an excluded hidden sheet counted by SmartArt text probes its parts; a later sheet still reads them', async () => {
    const spec: XlsxSpec = {
      sheets: [{ name: 'H', state: 'hidden', drawing: xdr.smartArt(), drawingRels: sa.rels }, sharing('V')],
      extra: sa.files,
    }
    const off = await book(spec)
    expect([off.text, off.hidden.sheets, off.hidden.shapes]).toEqual(['V\n\nBir\n\nİki', 1, 0])
  })

  it('a hidden sheet counted by a cell reads no drawing (probeFound); one without cells reads it to count it', async () => {
    const withCell: XlsxSpec = {
      sheets: [
        { name: 'V', rows: [['v']] },
        { name: 'H', state: 'hidden', rows: [['h']], drawing: xdr.textBox(['t']) },
      ],
      extra: { 'xl/drawings/drawing2.xml': '<xdr:wsDr' },
    }
    const off = await book(withCell)
    expect([off.warnings, off.hidden.sheets]).toEqual([[], 1])
    expect(parts(await book(withCell, { include: { hidden: true } }))).toEqual([
      ['PART_SKIPPED', 'xl/drawings/drawing2.xml'],
    ])
    const withoutCell = {
      ...withCell,
      sheets: [
        { name: 'V', rows: [['v']] },
        { name: 'H', state: 'hidden' as const, drawing: xdr.textBox(['t']) },
      ],
    }
    const counted = await book(withoutCell)
    expect([parts(counted), counted.hidden.sheets]).toEqual([[['PART_SKIPPED', 'xl/drawings/drawing2.xml']], 0])
    // Even when its x:drawing comes before the cell (out of the schema's order).
    const first =
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
      ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><drawing r:id="rIdDr1"/>' +
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>h</t></is></c></row></sheetData></worksheet>'
    const drawingFirst = {
      ...withCell,
      sheets: [
        { name: 'V', rows: [['v']] },
        { name: 'H', state: 'hidden' as const, xml: first, drawing: xdr.textBox(['t']) },
      ],
    }
    const early = await book(drawingFirst)
    expect([early.warnings, early.hidden.sheets]).toEqual([[], 1])
    expect(parts(await book(drawingFirst, { include: { hidden: true } }))).toEqual([
      ['PART_SKIPPED', 'xl/drawings/drawing2.xml'],
    ])
  })

  it('an excluded hidden sheet stops at its first text: its SmartArt frames are then not read', async () => {
    const spec: XlsxSpec = {
      sheets: [
        { name: 'V', rows: [['v']] },
        { name: 'H', state: 'hidden', drawing: xdr.smartArt() + xdr.textBox(['t']), drawingRels: sa.rels },
      ],
      extra: BROKEN_DATA,
    }
    const off = await book(spec)
    expect([off.warnings, off.hidden.sheets]).toEqual([[], 1])
    const on = await book(spec, { include: { hidden: true } })
    expect([texts(on), parts(on)]).toEqual([['t'], [['PART_SKIPPED', 'xl/diagrams/data1.xml']]])
  })

  it('an excluded hidden sheet reads its SmartArt frames only until one has text', async () => {
    const second = xdr.smartArt().replace(`r:dm="rId2"`, `r:dm="rIdX"`)
    const rels = [...sa.rels, { id: 'rIdX', type: sa.rels[0]?.type as string, target: '../diagrams/other.xml' }]
    const spec: XlsxSpec = {
      sheets: [
        { name: 'V', rows: [['v']] },
        { name: 'H', state: 'hidden', drawing: xdr.smartArt() + second, drawingRels: rels },
      ],
      extra: { ...sa.files, 'xl/diagrams/other.xml': '<dgm:dataModel' },
    }
    const off = await book(spec)
    expect([off.warnings, off.hidden.sheets]).toEqual([[], 1])
    expect(parts(await book(spec, { include: { hidden: true } }))).toEqual([['PART_SKIPPED', 'xl/diagrams/other.xml']])
  })

  it('reads the drawing after the table: a sheet the output stopped in reads none (spec §9)', async () => {
    const spec: XlsxSpec = { sheets: [{ name: 'S', rows: [['a'], ['b']], drawing: xdr.chart() + xdr.textBox(['t']) }] }
    expect([texts(await book(spec)), (await book(spec)).warnings.map((w) => w.code)]).toEqual([
      ['t'],
      ['UNSUPPORTED_CONTENT'],
    ])
    for (const limits of [{ maxCells: 1 }, { maxOutputChars: 4 }]) {
      const r = await book(spec, { limits })
      expect([r.text, r.warnings.map((w) => w.code)]).toEqual(['S\n\na', ['OUTPUT_TRUNCATED']])
    }
  })

  it('reads a drawing alike when the sheet list is long and the workbook is parsed again (F8)', async () => {
    const files = xlsxFiles({
      sheets: [
        {
          name: 'S',
          rows: [['a']],
          drawing: xdr.textBox(['t']) + xdr.chart() + xdr.smartArt() + xdr.textBox(['gizli'], { hidden: '1' }),
          drawingRels: sa.rels,
        },
        { name: 'H', state: 'hidden', drawing: xdr.textBox(['h']) },
      ],
      extra: sa.files,
    })
    const padding = '<sheet name="P" sheetId="999" r:id="rIdS1"/>'.repeat(1100)
    const long = {
      ...files,
      'xl/workbook.xml': (files['xl/workbook.xml'] as string).replace('</sheets>', `${padding}</sheets>`),
    }
    for (const include of [{}, { include: { hidden: true } }]) {
      const held = await readBook(zip(files), include)
      expect(texts(asSuccess(held)).length).toBeGreaterThan(2)
      expect(plain(await readBook(zip(long), include))).toEqual(plain(held))
    }
  })

  it('follows the first x:drawing of the worksheet with an r:id, through an internal drawing relationship only', async () => {
    const two = {
      'xl/drawings/drawing1.xml': wsDr(xdr.textBox(['bir'])),
      'xl/drawings/drawing2.xml': wsDr(xdr.textBox(['iki'])),
    }
    const rels = [
      { id: 'rIdA', type: DRAWING_REL, target: '../drawings/drawing1.xml' },
      { id: 'rIdB', type: DRAWING_REL, target: '../drawings/drawing2.xml' },
      {
        id: 'rIdS',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
        target: '../drawings/drawing1.xml',
      },
      { id: 'rIdE', type: DRAWING_REL, target: 'http://example.com/drawing1.xml', external: true },
    ]
    const read = async (after: string) => {
      const r = await book({ sheets: [{ name: 'S', rows: [['a']], rels, after }], extra: two })
      return [after, texts(r), r.warnings]
    }
    const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    for (const [after, expected] of [
      ['<drawing/><drawing r:id="rIdA"/><drawing r:id="rIdB"/>', ['bir']],
      ['<drawing r:id="rIdB"/><drawing r:id="rIdA"/>', ['iki']],
      ['<drawing r:id="rIdS"/>', []],
      ['<drawing r:id="rIdE"/>', []],
      ['<drawing id="rIdA"/>', []],
      [`<foo><drawing r:id="rIdA"/></foo>`, []],
      [`<x2:drawing xmlns:x2="urn:other" ${R} r:id="rIdA"/>`, []],
    ] as const)
      expect(await read(after)).toEqual([after, expected, []])
  })
})

describe('how a drawing part is read (decisions)', () => {
  it('reads only the shapes of anchors and groups: no other element gives text or hides', async () => {
    const shape = xdr.sp(['şekil'])
    const hiddenProps = '<xdr:nvGrpSpPr><xdr:cNvPr id="9" name="G" hidden="1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
    const anchor = (inner: string) =>
      `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/>${inner}<xdr:clientData/></xdr:absoluteAnchor>`
    // The hidden shapes each case counts are 0 unless it says another number.
    const cases: Array<[string, string[], number?]> = [
      [shape, []],
      // D02: an element of no namespace, like one of an unknown namespace, is read through.
      [anchor(`<foo>${shape}</foo>`), ['şekil']],
      [`<xdr:foo>${anchor(shape)}</xdr:foo>`, []],
      [`<xdr:foo>${shape}</xdr:foo>`, []],
      [anchor(shape.replace('<xdr:sp ', '<xdr:cxnSp ').replace('</xdr:sp>', '</xdr:cxnSp>')), []],
      [
        anchor(
          shape.replace('<xdr:txBody>', '<xdr:spPr><xdr:txBody>').replace('</xdr:txBody>', '</xdr:txBody></xdr:spPr>'),
        ),
        [],
      ],
      [anchor(hiddenProps + shape), ['şekil']],
      [anchor(shape.replace('<xdr:cNvPr ', '<foo/><xdr:cNvSpPr hidden="1"/><xdr:cNvPr ')), ['şekil']],
      // D02: the xdr:cNvPr in a wrapper is the shape's own, and hides it.
      [anchor(shape.replace(/<xdr:cNvPr ([^>]*)\/>/, '<foo><xdr:cNvPr hidden="1" $1/></foo>')), [], 1],
      // An anchor in an anchor is no shape of it.
      [anchor(xdr.textBox(['şekil'])), []],
    ]
    for (const [drawing, expected, hidden = 0] of cases) {
      const r = await book({ sheets: [{ name: 'S', rows: [['a']], drawing }] })
      expect([drawing, texts(r), r.hidden.shapes, r.warnings]).toEqual([drawing, expected, hidden, []])
    }
  })

  it('a SmartArt frame whose text is left out counts its scope; it is not read once its scope has text', async () => {
    const alone: XlsxSpec = {
      sheets: [{ name: 'S', drawing: xdr.smartArt({ hidden: '1' }), drawingRels: sa.rels }],
      extra: sa.files,
    }
    const off = await book(alone)
    expect([texts(off), off.hidden.shapes]).toEqual([[], 1])
    const on = await book(alone, { include: { hidden: true } })
    expect([texts(on), on.hidden.shapes]).toEqual([['Bir', 'İki'], 1])
    for (const children of [
      [xdr.sp(['g']), smartArtFrame],
      [smartArtFrame, xdr.sp(['g'])],
    ]) {
      const group = xdr.group(children, { hidden: '1' })
      const broken: XlsxSpec = { sheets: [{ name: 'S', drawing: group, drawingRels: sa.rels }], extra: BROKEN_DATA }
      const left = await book(broken)
      expect([left.warnings, left.hidden.shapes]).toEqual([[], 1])
      const included = await book(broken, { include: { hidden: true } })
      expect([texts(included), parts(included), included.hidden.shapes]).toEqual([
        ['g'],
        [['PART_SKIPPED', 'xl/diagrams/data1.xml']],
        1,
      ])
    }
    // A left-out frame is not read once a frame before it in its scope had text.
    const second = smartArtFrame.replace('r:dm="rId2"', 'r:dm="rIdX"')
    const twoFrames: XlsxSpec = {
      sheets: [
        {
          name: 'S',
          drawing: xdr.group([smartArtFrame, second], { hidden: '1' }),
          drawingRels: [...sa.rels, { id: 'rIdX', type: sa.rels[0]?.type as string, target: '../diagrams/other.xml' }],
        },
      ],
      extra: { ...sa.files, 'xl/diagrams/other.xml': '<dgm:dataModel' },
    }
    const counted = await book(twoFrames)
    expect([counted.warnings, counted.hidden.shapes]).toEqual([[], 1])
    expect(parts(await book(twoFrames, { include: { hidden: true } }))).toEqual([
      ['PART_SKIPPED', 'xl/diagrams/other.xml'],
    ])
    const both = await book(
      {
        sheets: [
          { name: 'S', drawing: xdr.group([smartArtFrame, xdr.sp(['g'])], { hidden: '1' }), drawingRels: sa.rels },
        ],
        extra: sa.files,
      },
      { include: { hidden: true } },
    )
    expect([texts(both), both.hidden.shapes]).toEqual([['Bir', 'İki', 'g'], 1])
  })

  it('only an a14:compatExt in a:extLst/a:ext of the xdr:cNvPr of a hidden xdr:sp makes it a stand-in', async () => {
    const compatExt = (local = 'compatExt', ns = A14) => `<a14:${local} xmlns:a14="${ns}" spid="_x0000_s1025"/>`
    const extLst = (inner: string) =>
      `<a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}">${inner}</a:ext></a:extLst>`
    const inCNvPr = (shape: string, inner: string) =>
      shape.replace(/<xdr:cNvPr ([^>]*)\/>/, `<xdr:cNvPr $1>${inner}</xdr:cNvPr>`)
    const box = xdr.textBox(['x'], { hidden: '1' })
    const visible: [string[], number] = [['x'], 0]
    const hidden: [string[], number] = [[], 1]
    const cases: Array<[string, string, [string[], number]]> = [
      ['an ordinary hidden text box', box, hidden],
      ['the stand-in', inCNvPr(box, extLst(compatExt())), visible],
      ['with other extensions first', inCNvPr(box, `<foo/>${extLst(`<bar/>${compatExt()}`)}`), visible],
      ['as Excel writes it', xdr.checkBox('x'), visible],
      ['each shape for itself', xdr.checkBox('x') + xdr.textBox(['y'], { hidden: '1' }), [['x'], 1]],
      ['not in a:ext', inCNvPr(box, `<a:extLst>${compatExt()}</a:extLst>`), hidden],
      ['not in a:extLst', inCNvPr(box, compatExt()), hidden],
      ['in a:foo/a:ext', inCNvPr(box, `<a:foo><a:ext>${compatExt()}</a:ext></a:foo>`), hidden],
      ['in a:extLst/a:foo', inCNvPr(box, `<a:extLst><a:foo>${compatExt()}</a:foo></a:extLst>`), hidden],
      ['in o:extLst/o:ext', inCNvPr(box, `<o:extLst xmlns:o="urn:o"><o:ext>${compatExt()}</o:ext></o:extLst>`), hidden],
      ['deeper', inCNvPr(box, extLst(`<foo>${compatExt()}</foo>`)), hidden],
      ['of another namespace', inCNvPr(box, extLst(compatExt('compatExt', 'urn:other'))), hidden],
      ['of another name', inCNvPr(box, extLst(compatExt('hiddenFill'))), hidden],
      [
        'in xdr:cNvSpPr',
        box.replace('<xdr:cNvSpPr txBox="1"/>', `<xdr:cNvSpPr>${extLst(compatExt())}</xdr:cNvSpPr>`),
        hidden,
      ],
      [
        'in a group around it',
        xdr
          .group([inCNvPr(xdr.sp(['x']), '')], { hidden: '1' })
          .replace(/(<xdr:cNvPr id="5" name="Group 4" hidden="1")\/>/, `$1>${extLst(compatExt())}</xdr:cNvPr>`),
        hidden,
      ],
      ['in a hidden group', xdr.group([xdr.checkBox('x', { bare: true })], { hidden: '1' }), hidden],
    ]
    for (const [what, drawing, expected] of cases) {
      const r = await book({ sheets: [{ name: 'S', rows: [['a']], drawing }] })
      expect([what, texts(r), r.hidden.shapes]).toEqual([what, ...expected])
    }
    // A frame is no stand-in: a hidden SmartArt frame with one is still left out.
    const frame = inCNvPr(xdr.smartArt({ hidden: '1' }), extLst(compatExt()))
    const r = await book({ sheets: [{ name: 'S', drawing: frame, drawingRels: sa.rels }], extra: sa.files })
    expect([texts(r), r.hidden.shapes]).toEqual([[], 1])
    // a14 is not a known namespace (as in 2.1.2, for every format): an mc:Ignorable that names it skips the
    // a14:compatExt, so the shape is an ordinary hidden text box. Excel declares a14 on the mc:Choice instead.
    const ignorable: XlsxSpec = {
      sheets: [{ name: 'S', drawing: '' }],
      extra: {
        [D]:
          '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"' +
          ` xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a14="${A14}"` +
          ` xmlns:mc="${MC}" mc:Ignorable="a14">${inCNvPr(box, extLst('<a14:compatExt spid="_x0000_s1025"/>'))}</xdr:wsDr>`,
      },
    }
    const off = await book(ignorable)
    const on = await book(ignorable, { include: { hidden: true } })
    expect([texts(off), off.hidden.found, off.hidden.shapes, texts(on)]).toEqual([[], true, 1, ['x']])
  })

  it('counts no shape on a hidden sheet, included or not', async () => {
    const spec: XlsxSpec = {
      sheets: [
        { name: 'V', rows: [['v']] },
        {
          name: 'H',
          state: 'hidden',
          drawing: xdr.textBox(['x'], { hidden: '1' }) + xdr.smartArt({ hidden: '1' }),
          drawingRels: sa.rels,
        },
      ],
      extra: sa.files,
    }
    const off = await book(spec)
    expect([off.hidden.sheets, off.hidden.shapes]).toEqual([1, 0])
    const on = await book(spec, { include: { hidden: true } })
    expect([texts(on), on.hidden.sheets, on.hidden.shapes]).toEqual([['x', 'Bir', 'İki'], 1, 0])
  })

  it('bounds the texts it keeps by the output limits; no text is lost without a warning', async () => {
    const truncated = (r: ExtractSuccess, limit: string) =>
      expect([r.status, r.warnings.map((w) => [w.code, w.limit])]).toEqual(['partial', [['OUTPUT_TRUNCATED', limit]]])
    // A blank sheet name has no heading: the texts kept fit the output, and only the reader knows of the next one.
    const blank: XlsxSpec = {
      sheets: [
        { name: ' ', drawing: xdr.textBox(['12345', '6']) + xdr.smartArt() + xdr.chart(), drawingRels: sa.rels },
      ],
      extra: sa.files,
    }
    const chars = await book(blank, { limits: { maxOutputChars: 5 } })
    expect(chars.text).toBe('12345')
    truncated(chars, 'maxOutputChars')
    const blocks = await book(
      { sheets: [{ name: ' ', drawing: xdr.textBox(['a', 'b', 'c']) }] },
      { limits: { maxBlocks: 2 } },
    )
    expect(blocks.text).toBe('a\n\nb')
    truncated(blocks, 'maxBlocks')
    // The output stops by itself where the table took its room.
    const table = await book(
      { sheets: [{ name: 'S', rows: [['a']], drawing: xdr.textBox(['12345', '67890']) }] },
      {
        limits: { maxOutputChars: 12 },
      },
    )
    expect(table.text).toBe('S\n\na\n\n12345')
    truncated(table, 'maxOutputChars')
    // The parse stops there: the rest of the part is not read (spec §9), so a part cut off after it is no error.
    for (const [paras, limits, text] of [
      [['12345', '6'], { maxOutputChars: 5 }, '12345'],
      [['a', 'b', 'c'], { maxBlocks: 2 }, 'a\n\nb'],
    ] as const) {
      const whole = wsDr(xdr.textBox([...paras]) + xdr.smartArt() + xdr.chart())
      const cutOff = whole.slice(0, whole.lastIndexOf('</a:p>') + '</a:p>'.length)
      const spec: XlsxSpec = {
        sheets: [{ name: ' ', drawing: '', drawingRels: sa.rels }],
        extra: { ...BROKEN_DATA, 'xl/drawings/drawing1.xml': cutOff },
      }
      const r = await book(spec, { limits })
      expect(r.text).toBe(text)
      truncated(r, Object.keys(limits)[0] as string)
    }
    const error = await readBook(buildXlsx(blank), { limits: { maxOutputChars: 5 }, onOutputLimit: 'error' })
    expect(error.status === 'error' && [error.error.code, error.error.limit]).toEqual([
      'LIMIT_EXCEEDED',
      'maxOutputChars',
    ])
  })

  it('reads Strict drawings with charts, SmartArt and hidden shapes alike (XLSX-39)', async () => {
    const mixed: XlsxSpec = {
      sheets: [
        {
          name: 'S',
          rows: [['a']],
          drawing:
            xdr.group([xdr.sp([{ text: 'm', bullet: 'char' }]), xdr.sp(['g'], { hidden: '1' })]) +
            xdr.chart() +
            xdr.smartArt() +
            xdr.textBox(['gizli'], { hidden: 'true' }),
          drawingRels: sa.rels,
        },
      ],
      extra: sa.files,
    }
    for (const [include, expected] of [
      [{}, ['m', 'Bir', 'İki']],
      [{ include: { hidden: true } }, ['m', 'g', 'Bir', 'İki', 'gizli']],
    ] as const) {
      const transitional = await book(mixed, include)
      expect([texts(transitional), transitional.warnings.map((w) => w.kind)]).toEqual([expected, ['chart']])
      expect(plain(await book({ ...mixed, strict: true }, include))).toEqual(plain(transitional))
    }
  })
})

it('a workbook of pictures only is partial and counts them on the drawing part', async () => {
  const r = await book({ sheets: [{ name: 'S', drawing: xdr.picture() + xdr.picture() }] })
  expect([r.status, r.text, r.warnings.map((x) => [x.code, x.kind, x.part, x.count])]).toEqual([
    'partial',
    '',
    [['UNSUPPORTED_CONTENT', 'image', D, 2]],
  ])
})
it('a picture in a hidden group or on an excluded hidden sheet is not counted; with include.hidden it is', async () => {
  const bare =
    '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="9" name="Picture 8"/><xdr:cNvPicPr/></xdr:nvPicPr>' +
    '<xdr:blipFill><a:blip r:embed="rIdImage1"/></xdr:blipFill><xdr:spPr/></xdr:pic>'
  const grouped = { sheets: [{ name: 'S', drawing: xdr.group([bare], { hidden: '1' }) }] }
  expect((await book(grouped)).warnings).toEqual([])
  expect((await book(grouped, { include: { hidden: true } })).warnings.map((x) => [x.kind, x.count])).toEqual([
    ['image', 1],
  ])
  const hiddenSheet = { sheets: [{ name: 'S', state: 'hidden' as const, drawing: xdr.picture() }] }
  expect((await book(hiddenSheet)).warnings).toEqual([])
})
it('reads anchors and shapes inside wrappers of unknown namespaces; a wrapped check box is still a stand-in (D02)', async () => {
  const X = 'xmlns:x="urn:example:x"'
  /** `anchored` with its xdr:sp inside a wrapper, in the anchor. */
  const wrapShape = (anchored: string) =>
    anchored.replace('<xdr:sp ', `<x:w ${X}><xdr:sp `).replace('</xdr:sp>', '</xdr:sp></x:w>')
  const drawing =
    `<x:w ${X}>${xdr.textBox(['sarılı çapa'])}</x:w>` +
    wrapShape(xdr.textBox(['sarılı şekil'])) +
    xdr.group([`<x:w ${X}>${xdr.sp(['grupta sarılı'])}</x:w>`]) +
    `<x:w ${X}>${xdr.checkBox('onay')}</x:w>` +
    `<x:w ${X}>${xdr.textBox(['gizli'], { hidden: '1' })}</x:w>`
  const r = await book({ sheets: [{ name: 'S', rows: [['a']], drawing }] })
  expect([r.status, texts(r), r.hidden.shapes, r.warnings]).toEqual([
    'ok',
    ['sarılı çapa', 'sarılı şekil', 'grupta sarılı', 'onay'],
    1,
    [],
  ])
})
it('reads the paragraphs and runs of a text body inside wrappers of unknown namespaces (D02)', async () => {
  const X = 'xmlns:x="urn:example:x"'
  const drawing = xdr.textBox(['sarılı paragraf']).replace('<a:p>', `<x:w ${X}><a:p>`).replace('</a:p>', '</a:p></x:w>')
  const r = await book({ sheets: [{ name: 'S', rows: [['a']], drawing }] })
  expect([drawing.includes('<x:w '), texts(r), r.warnings]).toEqual([true, ['sarılı paragraf'], []])
})
