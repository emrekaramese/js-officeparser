import type { TableBlock } from '../../../src/api/types.ts'
import { tt } from '../../helpers/common.ts'
import { book, buildXlsx, type CellInput, readBook, type XlsxSpec } from '../../helpers/xlsx.ts'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const FORMULA_MESSAGE = 'Formulas without a cached result are left empty; formulas are not evaluated'
const table = async (spec: XlsxSpec) => {
  const r = await book(spec)
  const t = r.blocks.find((b): b is TableBlock => b.kind === 'table')
  return { r, t }
}

it('reads every cell type (XLSX-03, -22, -29)', async () => {
  const { t } = await table({
    sheets: [
      {
        name: 'T',
        rows: [
          [
            { t: 'b', v: '1' },
            { t: 'b', v: 'false' },
            { t: 'b', v: 'evet' },
            { t: 'e', v: '#N/A' },
            { t: 'str', v: '  boşluklu  ' },
            { t: 'inlineStr', is: '<t xml:space="preserve"> satır içi </t>' },
            { t: 'd', v: '2024-01-15T00:00:00' },
            { t: 'd', v: '2024-01-15T13:45:30.5Z' },
            { t: 'd', v: 'dün' },
            { t: 'n', v: ' 1.5E3 ' },
            { v: 'INF' },
            { t: 'zz', v: 'tuhaf' },
            { v: '' },
            { t: 's', v: '99' },
          ],
        ],
      },
    ],
  })
  // Column 3 ('evet', not a boolean) holds no filled cell: it is left out, as are the empty cells after column 12.
  expect([t?.rows, t?.columnNumbers?.length, t?.text]).toEqual([
    [
      [
        true,
        false,
        '#N/A',
        '  boşluklu  ',
        ' satır içi ',
        '2024-01-15',
        '2024-01-15T13:45:30',
        'dün',
        1500,
        'INF',
        'tuhaf',
      ],
    ],
    11,
    tt('TRUE | FALSE | #N/A | boşluklu | satır içi | 2024-01-15 | 2024-01-15T13:45:30 | dün | 1500 | INF | tuhaf'),
  ])
})

it('writes dates, times, percents and other formats by the cell style (XLSX-04…06, -30…-32, X5)', async () => {
  const { t } = await table({
    styles: {
      numFmts: [
        [164, 'dd.mm.yyyy'],
        [165, '[h]:mm'],
        [166, '0.0%'],
        [167, '#,##0.00 "₺"'],
      ],
      xfs: [0, 14, 22, 21, 164, 165, 166, 9, 167, 31],
    },
    sheets: [
      {
        name: 'F',
        rows: [
          [
            { v: '45306', s: 1 },
            { v: '45306.5', s: 2 },
            { v: '0.75', s: 3 },
            { v: '45306', s: 4 },
            { v: '1.5', s: 5 },
            { v: '0.1234', s: 6 },
            { v: '0.19', s: 7 },
            { v: '1234.5', s: 8 },
            { v: '45306', s: 9 },
            { v: '45306', s: 99 },
            { v: '45306', s: 'x' },
          ],
        ],
      },
    ],
  })
  expect([t?.rows, t?.text]).toEqual([
    [
      [
        '2024-01-15',
        '2024-01-15T12:00:00',
        '18:00:00',
        '2024-01-15',
        1.5,
        0.1234,
        0.19,
        1234.5,
        '2024-01-15',
        45306,
        45306,
      ],
    ],
    tt(
      '2024-01-15 | 2024-01-15T12:00:00 | 18:00:00 | 2024-01-15 | 1.5 | 12.3% | 19% | 1,234.50 ₺ | 2024-01-15 | 45306 | 45306',
    ),
  ])
})

it('a custom format under an id of the built-in range is read by its code (SheetJS ids 60–62, 67–81)', async () => {
  const { t } = await table({
    styles: {
      numFmts: [
        [60, 'yyyy-mm-dd'],
        [67, '0.000'],
        [71, '#,##0'],
        [44, '#,##0.00\\ [$₺-41F]'],
      ],
      xfs: [0, 60, 67, 71, 44, 14],
    },
    sheets: [
      {
        name: 'S',
        rows: [
          [
            { s: 1, v: '42803' },
            { s: 2, v: '45.0005' },
            { s: 3, v: '45000' },
            { s: 4, v: '1234.5' },
            { s: 5, v: '42803' },
          ],
        ],
      },
    ],
  })
  expect([t?.rows, t?.text]).toEqual([
    [['2017-03-09', 45.0005, 45000, 1234.5, '2017-03-09']],
    tt('2017-03-09 | 45.001 | 45,000 | 1,234.50 ₺ | 2017-03-09'),
  ])
})

it('uses the 1904 date system of the workbook; serial 60 is 1900-02-29 (XLSX-30)', async () => {
  const cells = [
    { v: '43830', s: 1 },
    { v: '60', s: 1 },
  ]
  const styles = { xfs: [0, 14] }
  expect((await table({ styles, date1904: '1', sheets: [{ name: 'M', rows: [cells] }] })).t?.rows).toEqual([
    ['2024-01-01', '1904-03-01'],
  ])
  // LibreOffice writes the boolean as "true".
  expect((await table({ styles, date1904: 'true', sheets: [{ name: 'L', rows: [cells] }] })).t?.rows).toEqual([
    ['2024-01-01', '1904-03-01'],
  ])
  expect((await table({ styles, sheets: [{ name: 'W', rows: [cells] }] })).t?.rows).toEqual([
    ['2019-12-31', '1900-02-29'],
  ])
})

it('shared strings are normalized; inline strings keep their spaces, CDATA and line breaks (XLSX-02, -15, -33)', async () => {
  const { t } = await table({
    sst: `<sst xmlns="${NS}"><si><t xml:space="preserve">  paylaşılan  </t></si><si><t>a_x000D_b</t></si></sst>`,
    sheets: [
      {
        name: 'M',
        rows: [
          [
            { t: 's', v: '0' },
            { t: 's', v: '1' },
            { t: 'inlineStr', is: '<t><![CDATA[<b>kalın</b>]]></t>' },
            { t: 'inlineStr', is: '<t xml:space="preserve">x&#13;\ny</t>' },
            {
              t: 'inlineStr',
              is: '<r><t>a</t></r><r><t xml:space="preserve"> b</t></r><rPh sb="0" eb="1"><t>fon</t></rPh>',
            },
            { t: 'str', v: '_x0041_ ' },
          ],
        ],
      },
    ],
  })
  expect([t?.rows, t?.text]).toEqual([
    [['paylaşılan', 'a\nb', '<b>kalın</b>', 'x\ny', 'a b', 'A ']],
    tt('paylaşılan | a b | <b>kalın</b> | x y | a b | A'),
  ])
})

it('leaves formulas without a cached result empty with one warning per sheet (XLSX-16, D11)', async () => {
  const { r, t } = await table({
    sheets: [
      {
        name: 'F',
        rows: [
          [{ f: 'SUM(B1:C1)' }, 2, 3, { f: 'B1*2', v: '4' }],
          [
            { f: '1/0', t: 'e', v: '#DIV/0!' },
            { t: 'str', f: '""', v: '' },
            { f: 'NOW()' },
            { f: 'A1', t: 'str' },
            { xml: '<c r="E2"><f t="shared" si="0"/></c>' },
          ],
        ],
      },
    ],
  })
  expect([t?.rows, t?.text]).toEqual([
    [
      [null, 2, 3, 4],
      ['#DIV/0!', null, null, null],
    ],
    tt(' | 2 | 3 | 4\n#DIV/0!'),
  ])
  expect([r.status, r.warnings]).toEqual([
    'ok',
    [{ code: 'FORMULA_RESULT_MISSING', message: FORMULA_MESSAGE, part: 'xl/worksheets/sheet1.xml', count: 4 }],
  ])
})

it('a shared formula gives the cached values of its master and its followers, with no warning (Appendix A, XLSX-16)', async () => {
  const { r, t } = await table({
    sheets: [
      {
        name: 'P',
        rows: [
          [1, { xml: '<c r="B1"><f t="shared" ref="B1:B2" si="0">A1*2</f><v>2</v></c>' }],
          [2, { xml: '<c r="B2"><f t="shared" si="0"/><v>4</v></c>' }],
        ],
      },
    ],
  })
  expect([t?.rows, t?.columnNumbers, t?.text, r.warnings]).toEqual([
    [
      [1, 2],
      [2, 4],
    ],
    [1, 2],
    tt('1 | 2\n2 | 4'),
    [],
  ])
})

it('reads a worksheet as Excel 365 writes it: only the cells', async () => {
  // Ignorable revision attributes, a dynamic-array cell (cm, not vm), data validation, protection, a header and an
  // extLst whose x14 data validation holds formula text: none of it is a cell, none of it warns.
  const xml =
    `<worksheet xmlns="${NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"` +
    ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac xr xr2 xr3"' +
    ' xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"' +
    ' xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"' +
    ' xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"' +
    ' xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" xr:uid="{00000000-0001-0000-0000-000000000000}">' +
    '<dimension ref="A1:B3"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/><sheetData>' +
    '<row r="1" spans="1:2" x14ac:dyDescent="0.25"><c r="A1" cm="1"><f t="array" ref="A1:A3">SEQUENCE(3)</f><v>1</v></c>' +
    '<c r="B1" t="inlineStr"><is><t>evet</t></is></c></row>' +
    '<row r="2" spans="1:2" x14ac:dyDescent="0.25"><c r="A2"><v>2</v></c></row>' +
    '<row r="3" spans="1:2" x14ac:dyDescent="0.25"><c r="A3"><v>3</v></c></row></sheetData>' +
    '<sheetProtection algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="dHV6" spinCount="100000" sheet="1"/>' +
    '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" sqref="B1">' +
    '<formula1>"evet,hayır"</formula1></dataValidation></dataValidations>' +
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
    '<headerFooter><oddHeader>&amp;C&amp;"Calibri"Gizli başlık</oddHeader><oddFooter>Sayfa &amp;P</oddFooter></headerFooter>' +
    '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
    '<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
    '<x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Liste!$A$1:$A$3</xm:f></x14:formula1>' +
    '<xm:sqref>B2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>'
  const { r, t } = await table({ sheets: [{ name: 'E', xml }] })
  expect([t?.rows, r.warnings]).toEqual([
    [
      [1, 'evet'],
      [2, null],
      [3, null],
    ],
    [],
  ])
})

it('warns once per sheet on rich-value cells and still writes their cached value (XLSX-13)', async () => {
  const { r, t } = await table({
    sheets: [{ name: 'R', rows: [[{ t: 'e', vm: 1, v: '#VALUE!' }, { vm: 2, v: '5' }, 'x']] }],
  })
  expect([t?.rows, r.warnings]).toEqual([
    [['#VALUE!', 5, 'x']],
    [
      {
        code: 'UNSUPPORTED_CONTENT',
        message: 'Rich-value cells are not extracted',
        part: 'xl/worksheets/sheet1.xml',
        kind: 'richvalue',
        count: 2,
      },
    ],
  ])
})

it('a worksheet that fails after its rich-value and formula cells gives PART_SKIPPED and no other warning', async () => {
  // Rows 1 and 2 end before the part breaks off: their counts are given only once the part is parsed.
  const xml =
    `<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1" vm="1"><v>1</v></c><c r="B1"><f>X()</f></c></row>` +
    '<row r="2"><c r="A2" vm="2" t="e"><v>#VALUE!</v></c></row><row r="3"><c'
  const r = await book({
    sheets: [
      { name: 'S', xml },
      { name: 'T', rows: [['t']] },
    ],
  })
  expect([r.text, r.warnings.map((w) => [w.code, w.part])]).toEqual([
    'T\n\nt',
    [['PART_SKIPPED', 'xl/worksheets/sheet1.xml']],
  ])
})

it('keeps emoji ZWJ sequences, ZWNJ, right-to-left and CJK text exactly (Review Focus 5)', async () => {
  const ZWJ = String.fromCharCode(0x200d)
  const ZWNJ = String.fromCharCode(0x200c)
  const family = `👩${ZWJ}👩${ZWJ}👧`
  const persian = `می${ZWNJ}خواهم`
  const { t } = await table({
    sheets: [{ name: 'U', rows: [[family, { t: 'inlineStr', is: `<t>${persian}</t>` }, 'مرحبا بالعالم', '東京都']] }],
  })
  expect([t?.rows, t?.text]).toEqual([
    [[family, persian, 'مرحبا بالعالم', '東京都']],
    tt(`${family} | ${persian} | مرحبا بالعالم | 東京都`),
  ])
})

it('never reads comments, threaded comments or notes, even with include.comments (XLSX-14)', async () => {
  // Linked as Excel links them: from the sheet rels, the note's VML named by <legacyDrawing>.
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
  const comments =
    `<comments xmlns="${NS}"><authors><author>Yazar</author></authors><commentList>` +
    '<comment ref="A1" authorId="0"><text><r><t>yorum metni</t></r></text></comment></commentList></comments>'
  const threaded =
    '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">' +
    '<threadedComment ref="A1" dT="2024-01-15T10:00:00.00" personId="{00000000-0000-0000-0000-000000000001}" id="{00000000-0000-0000-0000-000000000002}">' +
    '<text>zincir yorumu</text></threadedComment></ThreadedComments>'
  const vml =
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    '<v:shape id="_x0000_s1025" type="#_x0000_t202"><v:textbox><div>not metni</div></v:textbox>' +
    '<x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>'
  const r = await book(
    {
      sheets: [
        {
          name: 'C',
          rows: [['a']],
          after: '<legacyDrawing r:id="rIdVml"/>',
          rels: [
            { id: 'rIdCm', type: `${REL}comments`, target: '../comments1.xml' },
            {
              id: 'rIdTc',
              type: 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment',
              target: '../threadedComments/threadedComment1.xml',
            },
            { id: 'rIdVml', type: `${REL}vmlDrawing`, target: '../drawings/vmlDrawing1.vml' },
          ],
        },
      ],
      extra: {
        'xl/comments1.xml': comments,
        'xl/threadedComments/threadedComment1.xml': threaded,
        'xl/drawings/vmlDrawing1.vml': vml,
      },
    },
    { include: { comments: true } },
  )
  expect([r.text, r.warnings]).toEqual(['C\n\na', []])
})

it('reads prefixed SpreadsheetML with single-quoted attributes (XLSX-40)', async () => {
  const xml =
    `<x:worksheet xmlns:x='${NS}'><x:sheetData><x:row r='1'><x:c r='A1' t='inlineStr'><x:is><x:t>önekli</x:t></x:is></x:c>` +
    "<x:c r='B1'><x:v>7</x:v></x:c></x:row></x:sheetData></x:worksheet>"
  expect((await table({ sheets: [{ name: 'P', xml }] })).t?.rows).toEqual([['önekli', 7]])
})

it('reads a workbook as openpyxl writes it: inline strings, formulas without values, no styles part', async () => {
  const { r, t } = await table({
    styles: null,
    sheets: [
      {
        name: 'O',
        rows: [
          [
            { t: 'inlineStr', is: '<t>Ad</t>' },
            { t: 'inlineStr', is: '<t>Toplam</t>' },
          ],
          [{ t: 'inlineStr', is: '<t>A</t>' }, { f: 'SUM(1,2)' }],
        ],
      },
    ],
  })
  expect([t?.rows, r.status, r.warnings.map((w) => [w.code, w.count])]).toEqual([
    [
      ['Ad', 'Toplam'],
      ['A', null],
    ],
    'ok',
    [['FORMULA_RESULT_MISSING', 1]],
  ])
})

describe('cell values and warnings: the rules the brief leaves open', () => {
  const sheet = (cells: string) =>
    `<worksheet xmlns="${NS}"><sheetData><row r="1">${cells}</row></sheetData></worksheet>`
  const one = async (cells: string, opts?: Parameters<typeof book>[1]) => {
    const r = await book({ sheets: [{ name: 'S', xml: sheet(cells) }] }, opts)
    return { r, t: r.blocks.find((b): b is TableBlock => b.kind === 'table') }
  }
  const formulaCount = (r: { warnings: readonly { code: string; count?: number }[] }) =>
    r.warnings.find((w) => w.code === 'FORMULA_RESULT_MISSING')?.count ?? 0

  it('a date cell: midnight and a missing time give the date, the seconds default to 00; anything else stays as written', async () => {
    const values = [
      ' 2024-01-15 ',
      '2024-01-15T13:45',
      '2024-01-15T00:00:00.9',
      '2024-01-15+03:00',
      '2024-01-15T13:45:30-05:00',
      '2024-13-45',
      '2024-1-5',
      '2024-01-15T13',
      '2024-01-15 13:45:30',
      `2024-01-15T13:45:30.${'5'.repeat(45)}`,
      `2024-01-15T13:45:30.${'5'.repeat(44)}`,
    ]
    const { t } = await one(values.map((v) => `<c t="d" s="1"><v>${v}</v></c>`).join(''))
    expect(t?.rows).toEqual([
      [
        '2024-01-15',
        '2024-01-15T13:45:00',
        '2024-01-15',
        '2024-01-15',
        '2024-01-15T13:45:30',
        // The digits are not checked against the calendar.
        '2024-13-45',
        '2024-1-5',
        '2024-01-15T13',
        '2024-01-15 13:45:30',
        // 65 characters: longer than a value read as a date.
        `2024-01-15T13:45:30.${'5'.repeat(45)}`,
        '2024-01-15T13:45:30',
      ],
    ])
  })

  it('a boolean is xsd:boolean, trimmed and case-sensitive; an error is trimmed; a type is trimmed and case-sensitive', async () => {
    const cells = [
      '<c t="b"><v> 1 </v></c>',
      '<c t="b"><v> true </v></c>',
      '<c t="b"><v>TRUE</v></c>',
      '<c t="b"><v>2</v></c>',
      '<c t=" b "><v>0</v></c>',
      '<c t="B"><v>1</v></c>',
      '<c t="e"><v> #REF! </v></c>',
      '<c t="zz"><v> a </v></c>',
      '<c t="d"><v> dün </v></c>',
    ]
    const { t } = await one(cells.join(''))
    // Columns 3 and 4 hold no filled cell: they are left out.
    expect([t?.rows, t?.columnNumbers, t?.text]).toEqual([
      [[true, true, false, '1', '#REF!', ' a ', ' dün ']],
      [1, 2, 5, 6, 7, 8, 9],
      tt('TRUE | TRUE | FALSE | 1 | #REF! | a | dün'),
    ])
  })

  it('an inline string is the text of its x:is, of its x:v without one; x:is gives no other type text', async () => {
    const cells = [
      // x:v before and after x:is: only x:is counts.
      '<c t="inlineStr"><v>önce</v><is><t>iç</t></is><v>sonra</v></c>',
      '<c t="inlineStr"><v>yalnız v</v></c>',
      // Two x:is are joined, as two x:v are.
      '<c t="inlineStr"><is><t>a</t></is><is><t>b</t></is></c>',
      // Text in x:is of another type is not read; the x:is is still a cached value: no formula warning.
      '<c t="str"><f>A1</f><is><t>yok</t></is></c>',
      '<c><is><t>yok</t></is></c>',
      // As in shared strings: an unknown wrapper is descended into; run and phonetic properties and nested x:t give
      // no text; a t of another namespace is not x:t.
      `<c t="inlineStr"><is><foo><t>x</t></foo><r><rPr><t>R</t></rPr><t>y</t></r><phoneticPr><t>P</t></phoneticPr><t>z<t>N</t></t><o:t xmlns:o="urn:o">O</o:t></is></c>`,
      // Only x:v and x:is themselves: not another child of the cell after them.
      '<c><v>1</v><foo>9</foo></c>',
      '<c t="inlineStr"><is><t>a</t></is><foo><t>b</t></foo></c>',
    ]
    const { r, t } = await one(cells.join(''))
    // Columns 4 and 5 hold no filled cell: they are left out.
    expect([t?.rows, t?.columnNumbers, r.warnings]).toEqual([
      [['iç', 'yalnız v', 'ab', 'xyz', 1, 'a']],
      [1, 2, 3, 6, 7, 8],
      [],
    ])
  })

  it('a formula is an x:f child of the cell; an empty x:v or x:is is a cached value', async () => {
    const cells = [
      '<c><f>1</f><v></v></c>',
      '<c t="inlineStr"><f>1</f><is/></c>',
      '<c><f/></c>',
      '<c><foo><f>1</f></foo></c>',
      `<c><o:f xmlns:o="urn:o">1</o:f></c>`,
      '<c t="e"><f>1/0</f><v>#DIV/0!</v></c>',
    ]
    const { r, t } = await one(cells.join(''))
    expect([t?.rows, t?.columnNumbers, formulaCount(r)]).toEqual([[['#DIV/0!']], [6], 1])
  })

  it('warns once per sheet part: each sheet has its own count', async () => {
    const r = await book({
      sheets: [
        { name: 'A', rows: [[{ f: 'X' }, { f: 'Y' }]] },
        { name: 'B', rows: [[{ f: 'Z' }, { vm: 1 }]] },
      ],
    })
    expect(r.warnings.map((w) => [w.code, w.part, w.count])).toEqual([
      ['FORMULA_RESULT_MISSING', 'xl/worksheets/sheet1.xml', 2],
      ['UNSUPPORTED_CONTENT', 'xl/worksheets/sheet2.xml', 1],
      ['FORMULA_RESULT_MISSING', 'xl/worksheets/sheet2.xml', 1],
    ])
    // A rich-value cell without a cached value warns too, and gives no cell: no sheet has a filled cell.
    expect([r.status, r.blocks]).toEqual(['partial', []])
  })

  it('an excluded hidden sheet gives no formula or rich-value warning; an included one does', async () => {
    // Before its first filled cell, which counts it and ends its reading.
    const rows = [[{ f: 'X' }, { vm: 1 }, { vm: 2, t: 'e', v: '#VALUE!' }, { vm: 3 }]]
    const spec: XlsxSpec = { sheets: [{ name: 'G', state: 'hidden', rows }] }
    const excluded = await book(spec)
    expect([excluded.warnings, excluded.hidden.sheets]).toEqual([[], 1])
    const included = await book(spec, { include: { hidden: true } })
    expect(included.warnings.map((w) => [w.code, w.count])).toEqual([
      ['UNSUPPORTED_CONTENT', 3],
      ['FORMULA_RESULT_MISSING', 1],
    ])
  })

  it('a cell outside the sheet gives no value and no warning', async () => {
    const cells =
      '<c r="A1" t="inlineStr"><is><t>a</t></is></c>' +
      '<c r="XFE1"><f>1</f></c><c r="AAAA1" vm="1"><v>1</v></c><c><f>1</f></c><c r="XFD1" vm="1"><f>1</f></c>'
    const far = '<row r="1048577"><c r="A1048577"><f>1</f></c><c r="B1048577" vm="1"><v>2</v></c></row>'
    const r = await book({
      sheets: [
        {
          name: 'S',
          xml: `<worksheet xmlns="${NS}"><sheetData><row r="1">${cells}</row>${far}</sheetData></worksheet>`,
        },
      ],
    })
    const t = r.blocks.find((b): b is TableBlock => b.kind === 'table')
    // Neither AAAA1's 1 nor B1048577's 2 is a value of the sheet.
    expect([r.status, r.text, t?.rows, t?.rowNumbers, t?.columnNumbers]).toEqual(['ok', 'S\n\na', [['a']], [1], [1]])
    expect(r.warnings.map((w) => [w.code, w.count])).toEqual([
      ['UNSUPPORTED_CONTENT', 1],
      ['FORMULA_RESULT_MISSING', 1],
    ])
  })

  it('the cell that cuts the sheet and the cells after it give no warning', async () => {
    // Row 4's first filled cell finds the three rows held too many for maxCells: it cuts the sheet.
    const rows = [['a', 'b'], ['c', 'd'], ['e', 'f'], [{ vm: 1, v: 'g' }], [{ f: 'X' }, { vm: 1, v: '1' }]]
    const r = await book({ sheets: [{ name: 'S', rows }] }, { limits: { maxCells: 4 } })
    expect([r.text, r.warnings.map((w) => w.code)]).toEqual([tt('S\n\na | b\nc | d'), ['OUTPUT_TRUNCATED']])
  })

  it('a row cut in its middle gives no warning for its cells read before the cut', async () => {
    // 'g' widens the table to four columns, past maxCells for the two rows held: it cuts the sheet, and row 3,
    // half read, is dropped whole with its formula and rich-value cells.
    const rows = [
      ['a', 'b'],
      ['c', 'd'],
      [{ f: 'X' }, { vm: 1, v: 'e' }, 'f', 'g'],
    ]
    const r = await book({ sheets: [{ name: 'S', rows }] }, { limits: { maxCells: 6 } })
    expect([r.status, r.text, r.warnings.map((w) => w.code)]).toEqual([
      'partial',
      tt('S\n\na | b\nc | d'),
      ['OUTPUT_TRUNCATED'],
    ])
  })

  it('a row held past maxCells, dropped when the sheet is cut later, still gives its warnings (the remaining case)', async () => {
    // Row 3 is held whole; row 4's first filled cell finds the rows held past maxCells and cuts the sheet, and the
    // table leaves row 3 out. Its formula was counted when the row ended: the sheet is partial, with OUTPUT_TRUNCATED.
    const rows = [['a', 'b'], ['c', 'd'], ['e', { f: 'X' }], ['g']]
    const r = await book({ sheets: [{ name: 'S', rows }] }, { limits: { maxCells: 4 } })
    expect([r.status, r.text, r.warnings.map((w) => [w.code, w.count ?? w.limit])]).toEqual([
      'partial',
      tt('S\n\na | b\nc | d'),
      [
        ['FORMULA_RESULT_MISSING', 1],
        ['OUTPUT_TRUNCATED', 'maxCells'],
      ],
    ])
  })
})

const inline = (text: string, r?: string) => ({
  t: 'inlineStr',
  is: `<t>${text}</t>`,
  ...(r === undefined ? {} : { r }),
})
it('rows and cells written out of order are left out with a CONTENT_SKIPPED warning (XP-18)', async () => {
  const rows = await book({
    sheets: [
      {
        name: 'S',
        rows: [
          { r: 3, cells: [inline('üçüncü')] },
          { r: 1, cells: [inline('birinci')] },
          { r: 2, cells: [inline('ikinci')] },
        ],
      },
    ],
  })
  expect([rows.status, rows.text, rows.warnings]).toEqual([
    'partial',
    'S\n\nüçüncü',
    [
      {
        code: 'CONTENT_SKIPPED',
        message: 'Cells that are out of row or column order are left out',
        part: 'xl/worksheets/sheet1.xml',
        kind: 'cell-order',
        count: 2,
      },
    ],
  ])
  const cells = await book({
    sheets: [{ name: 'S', rows: [[inline('c', 'C1'), inline('a', 'A1'), inline('b', 'B1')]] }],
  })
  expect([cells.status, cells.text, cells.warnings.map((w) => [w.kind, w.count])]).toEqual([
    'partial',
    'S\n\nc',
    [['cell-order', 2]],
  ])
})
it('a row written in two row elements keeps the cells of both and gives no warning', async () => {
  // Review Focus 4: a writer that streams may come back to a row; rows may be sparse.
  const { r, t } = await table({
    sheets: [
      {
        name: 'S',
        rows: [
          { r: 1, cells: [inline('a', 'A1')] },
          { r: 1, cells: [inline('b', 'B1')] },
          { r: 5, cells: [inline('c', 'A5')] },
        ],
      },
    ],
  })
  expect([r.status, t?.rows, t?.rowNumbers, r.warnings]).toEqual([
    'ok',
    [
      ['a', 'b'],
      ['c', null],
    ],
    [1, 5],
    [],
  ])
})
it('a cell that names a shared string the workbook does not have is left empty with a CONTENT_SKIPPED warning (CEK-15)', async () => {
  const s = (index: number | string) => ({ t: 's', v: String(index) })
  // No shared strings part at all.
  const none = await table({ sheets: [{ name: 'S', rows: [[s(0), s(1), s(2), 42]] }] })
  expect([none.r.status, none.t?.rows, none.r.warnings]).toEqual([
    'partial',
    [[42]],
    [
      {
        code: 'CONTENT_SKIPPED',
        message: 'Cells that name a shared string the workbook does not have are left empty',
        part: 'xl/worksheets/sheet1.xml',
        kind: 'shared-string',
        count: 3,
      },
    ],
  ])
  // Two entries, the second empty: index 1 is an empty cell, index 2 and 'x' name no string.
  const short = await table({
    sst: `<sst xmlns="${NS}"><si><t>yalnız bir</t></si><si><t></t></si></sst>`,
    sheets: [{ name: 'S', rows: [[s(0), s(1), s(2), s('x'), 42], { hidden: '1', cells: [s(9)] }] }],
  })
  // Columns 2–4, left empty, hold no filled cell: they are left out.
  expect([
    short.t?.rows,
    short.t?.columnNumbers,
    short.r.warnings.map((w) => [w.kind, w.count]),
    short.r.hidden.rows,
  ]).toEqual([[['yalnız bir', 42]], [1, 5], [['shared-string', 2]], 0])
})
it('a cell of type s whose value is only white space has no value: it is empty and not counted', async () => {
  const { r, t } = await table({ sheets: [{ name: 'S', rows: [[{ t: 's', v: ' ' }, { t: 's', v: '' }, 42]] }] })
  expect([r.status, t?.rows, r.warnings]).toEqual(['ok', [[42]], []])
})
it('a row cut in its middle gives no shared-string count: its cells are dropped whole', async () => {
  // Row 2's first filled cell (B2) widens the table past maxCells: the row is cut, A2's missing string with it.
  const r = await book(
    { sheets: [{ name: 'S', rows: [[inline('a')], [{ t: 's', v: '9' }, 42]] }] },
    { limits: { maxCells: 1 } },
  )
  expect([r.status, r.warnings.map((w) => [w.code, w.kind ?? w.limit])]).toEqual([
    'partial',
    [['OUTPUT_TRUNCATED', 'maxCells']],
  ])
})

it('counts the line breaks a cell keeps in rows beyond its text towards maxOutputChars, all sheets together', async () => {
  const limit = { limits: { maxOutputChars: 100 } }
  // Inline text keeps its 60 leading line breaks in rows: sheet A ('A', '\n\n', 'x' and 60 more) takes 64 of 100, and
  // sheet B's table would need 2 + 1 + 2 + 1 + 60 more (its heading goes with it).
  const lead = { t: 'inlineStr', is: `<t xml:space="preserve">${'\n'.repeat(60)}x</t>` }
  const a = await book(
    {
      sheets: [
        { name: 'A', rows: [[lead]] },
        { name: 'B', rows: [[lead]] },
      ],
    },
    limit,
  )
  expect([a.text, a.blocks.map((b) => b.kind === 'table' && b.rows), a.warnings.map((w) => w.limit)]).toEqual([
    'A\n\nx',
    [false, [[`${'\n'.repeat(60)}x`]]],
    ['maxOutputChars'],
  ])
  // A shared string keeps the line breaks between its lines: 'a b' and 39 more a row, so two rows of three fit.
  const s = `a${'\n'.repeat(40)}b`
  const m = await book({ sheets: [{ name: 'S', rows: [[s], [s], [s]] }] }, limit)
  expect([m.text, m.warnings.map((w) => w.limit)]).toEqual(['S\n\na b\na b', ['maxOutputChars']])
})

/** The characters of the string cells of the tables of `r` in rows. */
const rowChars = (r: { blocks: readonly { kind: string; rows?: readonly (readonly unknown[])[] }[] }) =>
  r.blocks.reduce(
    (n, b) => n + (b.rows ?? []).flat().reduce<number>((m, c) => m + (typeof c === 'string' ? c.length : 0), 0),
    0,
  )
it('counts all that a raw value holds past its line (blanks, tabs, deleted characters) towards maxOutputChars, all sheets together', async () => {
  const limit = { limits: { maxOutputChars: 100 } }
  const raw = (text: string) => ({ t: 'inlineStr', is: `<t xml:space="preserve">${text}</t>` })
  const spaces = `a${' '.repeat(90)}b`
  const tabs = `c${'\t'.repeat(90)}d`
  // Each sheet's two values are 'a b' and 'c d' in the text and 89 characters more each in rows. They held 1,380
  // characters in rows at a limit of 100, as no output limit counted those characters across the sheets.
  const sheets = Array.from({ length: 10 }, (_, i) => ({ name: `S${i}`, rows: [[raw(spaces)], [raw(tabs)]] }))
  const r = await book({ sheets }, limit)
  expect([r.status, r.warnings.map((w) => [w.code, w.limit])]).toEqual([
    'partial',
    [['OUTPUT_TRUNCATED', 'maxOutputChars']],
  ])
  expect(rowChars(r)).toBeLessThanOrEqual(100)
  // 'S0\n\na b' and the 89 characters 'a b' leaves out of its value take 96 of 100; 'c d' would need 4 + 89 more.
  expect([r.text, r.blocks.map((b) => b.kind === 'table' && b.rows)]).toEqual(['S0\n\na b', [false, [[spaces]]]])
  // One sheet: 'S\n\na b\nc d' is 10 characters, the two values hold 118 more; deleted characters count as blanks do.
  const deleted = `e${'\u200b'.repeat(60)}f`
  for (const second of [`c${' '.repeat(60)}d`, deleted]) {
    const one = await book({ sheets: [{ name: 'S', rows: [[raw(`a${' '.repeat(60)}b`)], [raw(second)]] }] }, limit)
    expect([one.status, one.text, one.warnings.map((w) => w.limit)], second).toEqual([
      'partial',
      'S\n\na b',
      ['maxOutputChars'],
    ])
  }
  // Within the limits nothing changes: every value is whole in rows.
  const whole = await book({ sheets })
  expect([whole.status, rowChars(whole)]).toEqual(['ok', 10 * 2 * 92])
})

it('a cell text longer than maxOutputChars + 1 stops the table at its row: it never enters rows with its blanks squeezed (decision 19)', async () => {
  const limit = { limits: { maxOutputChars: 100 } }
  // 'S\n\na b' is 6 characters and the value holds n - 1 more past its line: it fits while 6 + n - 1 <= 100. From
  // n = 100 on the value is longer than maxOutputChars + 1; it was held with its blanks as one space and gave 'a b' in
  // rows, status ok, where n = 96 to 99 gave a partial result.
  const cells = (v: string) => [
    { t: 'inlineStr', is: `<t xml:space="preserve">${v}</t>` },
    { t: 'str', f: '1', v },
  ]
  for (const n of [95, 96, 97, 99, 100, 150, 10_000]) {
    const v = `a${' '.repeat(n)}b`
    for (const cell of cells(v)) {
      const r = await book({ sheets: [{ name: 'S', rows: [[cell]] }] }, limit)
      const values = r.blocks.flatMap((b) => (b.kind === 'table' ? b.rows.flat() : []))
      expect([r.status, r.warnings.map((w) => [w.code, w.limit]), values], `${cell.t} ${n}`).toEqual(
        n <= 95 ? ['ok', [], [v]] : ['partial', [['OUTPUT_TRUNCATED', 'maxOutputChars']], []],
      )
    }
  }
})

it('a cell text too long for the output cuts at its row like any cell: rows before it stay, a hidden or blank one cuts nothing', async () => {
  const limit = { limits: { maxOutputChars: 100 } }
  const long = { t: 'str', f: '1', v: `a${' '.repeat(200)}b` }
  const cut = async (rows: CellInput[][]) => {
    const r = await book({ sheets: [{ name: 'S', rows }] }, limit)
    const t = r.blocks.find((b): b is TableBlock => b.kind === 'table')
    return [r.status, r.warnings.map((w) => [w.code, w.limit]), t?.rows]
  }
  const truncated = [['OUTPUT_TRUNCATED', 'maxOutputChars']]
  // The rows before it stay; its own row goes whole, the cells before it included, and nothing after it is read.
  expect(await cut([['x'], ['y', long], ['z']])).toEqual(['partial', truncated, [['x']]])
  // Left out as hidden (column B), it is not in the output and cuts nothing; with include.hidden on it cuts.
  const hidden = { cols: [{ min: 2, max: 2, hidden: '1' as const }] }
  const r = await book({ sheets: [{ name: 'S', ...hidden, rows: [['x', long], ['z']] }] }, limit)
  expect([r.status, r.warnings, r.hidden.columns]).toEqual(['ok', [], 1])
  const shown = await book(
    { sheets: [{ name: 'S', ...hidden, rows: [['x', long], ['z']] }] },
    {
      ...limit,
      include: { hidden: true },
    },
  )
  expect([shown.status, shown.warnings.map((w) => w.limit), shown.blocks]).toEqual(['partial', ['maxOutputChars'], []])
  // Blanks only: no filled cell.
  expect(await cut([['x', { t: 'str', f: '1', v: ' '.repeat(300) }], ['z']])).toEqual(['ok', [], [['x'], ['z']]])
  // In error mode it fails as any other cut.
  const error = await readBook(buildXlsx({ sheets: [{ name: 'S', rows: [['x'], [long]] }] }), {
    ...limit,
    onOutputLimit: 'error',
  })
  expect([error.status, error.status === 'error' && [error.error.code, error.error.limit]]).toEqual([
    'error',
    ['LIMIT_EXCEEDED', 'maxOutputChars'],
  ])
})

it('reads no number, Boolean, shared string or date from the held form of a cell text too long for the output', async () => {
  const limit = { limits: { maxOutputChars: 100 } }
  const soft = (n: number) => '&#xAD;'.repeat(n)
  const zw = (n: number) => '&#x200B;'.repeat(n)
  const read = async (cell: CellInput, opts: object = limit) => {
    const r = await book({ sheets: [{ name: 'S', rows: [['x'], [cell]] }] }, opts)
    const t = r.blocks.find((b): b is TableBlock => b.kind === 'table')
    return [r.status, r.warnings.map((w) => [w.code, w.limit ?? w.kind]), t?.rows]
  }
  const cut = ['partial', [['OUTPUT_TRUNCATED', 'maxOutputChars']], [['x']]]
  // Soft hyphens and zero-width spaces are deleted from the held form: '1…2' was read as 12, '…1' as TRUE, '…0' as the
  // first shared string and '…2024-01-15' as a date, with no warning. With 50 the text is held as written: no number.
  expect(await read({ v: `1${soft(50)}2` })).toEqual(['ok', [], [['x'], [`1${'\u00ad'.repeat(50)}2`]]])
  expect(await read({ v: `1${soft(150)}2` })).toEqual(cut)
  expect(await read({ t: 'b', v: `${zw(150)}1` })).toEqual(['ok', [], [['x']]])
  expect(await read({ t: 'd', v: `${zw(150)}2024-01-15` })).toEqual(cut)
  expect(await read({ t: 's', v: `${zw(150)}0` })).toEqual(['partial', [['CONTENT_SKIPPED', 'shared-string']], [['x']]])
  // A number is read whole at any maxOutputChars: up to 64 characters of a cell's text are always held as written.
  expect(await read({ v: '0.000000000000001' }, { limits: { maxOutputChars: 10 } })).toEqual([
    'ok',
    [],
    [['x'], [1e-15]],
  ])
})

it('a cell text longer than maxOutputChars + 1 as written but not once decoded is read whole (decision 19)', async () => {
  // 'a  b' and a CRLF written as _x000D_ and a LF, ten times: 130 characters in the part, 50 decoded. The reader held
  // what passed 101 written characters with its blanks squeezed, and rows got 'a b\na b…' with no warning.
  const v = 'a  b\n'.repeat(10)
  const written = 'a  b_x000D_\n'.repeat(10)
  for (const cell of [
    { t: 'str', f: '1', v: written },
    { t: 'inlineStr', is: `<t xml:space="preserve">${written}</t>` },
  ]) {
    const r = await book({ sheets: [{ name: 'S', rows: [[cell]] }] }, { limits: { maxOutputChars: 100 } })
    const t = r.blocks.find((b): b is TableBlock => b.kind === 'table')
    expect([r.status, t?.rows], cell.t).toEqual(['ok', [[v]]])
  }
})

it('writes a number as its number format shows it; rows keep the number (XP-3)', async () => {
  const numFmts: Array<[number, string]> = [
    [164, '#,##0.00\\ "TL"'],
    [165, '00000'],
    [166, '0##########'],
    [167, '#,##0.00 [$₺-41F]'],
    [168, '"₺"#,##0.00'],
    [169, '#,##0.00;(#,##0.00)'],
    [170, '# ?/?'],
    [171, '[h]:mm:ss'],
  ]
  const values = [1234.5, 501, 5321234567, 1234.5, 99.9, -1234.5, 0.5, 1.5]
  const cells = [...values.map((v, i) => ({ v: String(v), s: i + 1 })), { v: '1234.5', s: 9 }, { v: '1234.5', s: 10 }]
  const r = await book(
    {
      styles: { numFmts, xfs: [0, 164, 165, 166, 167, 168, 169, 170, 171, 3, 44] },
      sheets: [{ name: 'S', rows: [cells] }],
    },
    { tableText: 'tab' },
  )
  const t = r.blocks.find((b) => b.kind === 'table')
  expect(t?.kind === 'table' && t.rows).toEqual([[...values, 1234.5, 1234.5]])
  expect(t?.text.split('\t')).toEqual([
    '1,234.50 TL',
    '00501',
    '05321234567',
    '1,234.50 ₺',
    '₺99.90',
    '(1,234.50)',
    '0.5',
    '1.5',
    '1,235',
    '1234.5',
  ])
})
