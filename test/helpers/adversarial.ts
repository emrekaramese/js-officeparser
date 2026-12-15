import { enc } from './common.ts'
import { buildDocx, docxFiles, w } from './docx.ts'
import { MiB } from './heap.ts'
import { buildPptx, SMARTART_REL_ID, smartArtDeck } from './pptx.ts'
import { brt, buildXlsb, join, rec, rowHdr } from './xlsb.ts'
import { buildXlsx, smartArtParts, xdr } from './xlsx.ts'
import { zip } from './zip.ts'

// Adversarial inputs for the work and memory budgets (Plan 15a): files that make a reader hold or do as much as it
// may. Their large parts are never built as strings: `repeated` copies one unit into a buffer of the final size and
// `numbered` encodes its items 50,000 at a time. Each large part replaces a short one the helper writes, so that the
// helper still writes its relationship and its content type; the part written is a whole XML part, root included.

const NS_X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const NS_DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

/** How many items `numbered` encodes at a time. */
const SLICE = 50_000

/** `head`, `count` copies of `unit` and `tail` in one new buffer; the copies double, so that a large count is fast. */
function repeatedBytes(head: Uint8Array, unit: Uint8Array, count: number, tail: Uint8Array): Uint8Array {
  const size = unit.length * count
  const out = new Uint8Array(head.length + size + tail.length)
  out.set(head, 0)
  const start = head.length
  if (size > 0) {
    out.set(unit, start)
    for (let filled = unit.length; filled < size; ) {
      const n = Math.min(filled, size - filled)
      out.copyWithin(start + filled, start, start + n)
      filled += n
    }
  }
  out.set(tail, start + size)
  return out
}

/** The UTF-8 bytes of `head`, `count` copies of `unit` and `tail`, in one buffer of the final size. */
export function repeated(head: string, unit: string | Uint8Array, count: number, tail: string): Uint8Array {
  return repeatedBytes(enc(head), typeof unit === 'string' ? enc(unit) : unit, count, enc(tail))
}

/** The UTF-8 bytes of `head`, `make(0)` … `make(count - 1)` and `tail`; the items are encoded 50,000 at a time. */
export function numbered(head: string, make: (i: number) => string, count: number, tail: string): Uint8Array {
  const parts = [enc(head)]
  for (let from = 0; from < count; from += SLICE) {
    let items = ''
    for (let i = from; i < Math.min(count, from + SLICE); i++) items += make(i)
    parts.push(enc(items))
  }
  parts.push(enc(tail))
  return join(parts)
}

const SHEET_HEAD = `<worksheet xmlns="${NS_X}"><sheetData>`
const SHEET_TAIL = '</sheetData></worksheet>'

/** A worksheet part of `rows` rows of ten cells, each the number 7, without row or cell references. */
function denseSheet(rows: number): Uint8Array {
  return repeated(SHEET_HEAD, `<row>${'<c><v>7</v></c>'.repeat(10)}</row>`, rows, SHEET_TAIL)
}

/** A workbook of one sheet, `S`, of `rows` rows of ten numeric cells. */
export function denseXlsx(rows: number): Uint8Array {
  return buildXlsx({ sheets: [{ name: 'S' }], extra: { 'xl/worksheets/sheet1.xml': denseSheet(rows) } })
}

/**
 * A workbook of one sheet, `S`, of `rows` rows of two numeric cells, in columns A and XFD, whose column A is merged
 * into the row above in every second row: each merge changes a row whose first and last columns are 16,383 apart.
 */
export function wideMergesXlsx(rows: number): Uint8Array {
  const data = repeated(SHEET_HEAD, '<row><c><v>7</v></c><c r="XFD1"><v>7</v></c></row>', rows, '</sheetData>')
  const merges = numbered(
    '<mergeCells>',
    (k) => `<mergeCell ref="A${2 * k + 1}:A${2 * k + 2}"/>`,
    Math.floor(rows / 2),
    '</mergeCells></worksheet>',
  )
  return buildXlsx({ sheets: [{ name: 'S' }], extra: { 'xl/worksheets/sheet1.xml': join([data, merges]) } })
}

/** A workbook of `sheets` sheets, `S1` …, each of `rows` rows of one numeric cell. */
export function rowsXlsx(sheets: number, rows: number): Uint8Array {
  const part = repeated(SHEET_HEAD, '<row><c><v>7</v></c></row>', rows, SHEET_TAIL)
  const extra: Record<string, Uint8Array> = {}
  for (let i = 1; i <= sheets; i++) extra[`xl/worksheets/sheet${i}.xml`] = part
  return buildXlsx({ sheets: Array.from({ length: sheets }, (_, i) => ({ name: `S${i + 1}` })), extra })
}

/** A workbook of one sheet, `S`, of `rows` rows of six inline strings (A…F), each row and cell with its reference. */
export function inlineXlsx(rows: number): Uint8Array {
  const row = (i: number): string => {
    let cells = ''
    for (let j = 0; j < 6; j++)
      cells += `<c r="${'ABCDEF'[j]}${i}" t="inlineStr"><is><t>deger ${i}-${j} metni uzun</t></is></c>`
    return `<row r="${i}">${cells}</row>`
  }
  const sheet = numbered(SHEET_HEAD, (k) => row(k + 1), rows, SHEET_TAIL)
  return buildXlsx({ sheets: [{ name: 'S' }], extra: { 'xl/worksheets/sheet1.xml': sheet } })
}

/**
 * A workbook whose shared strings part has `entries` items, each `text` (written as given). Its sheet, `S`, is one
 * cell showing the first item when `rows` is 0, otherwise denseXlsx's sheet of `rows` rows.
 */
export function sstXlsx(entries: number, rows = 0, text = 'a'): Uint8Array {
  const sst = repeated(`<sst xmlns="${NS_X}">`, `<si><t>${text}</t></si>`, entries, '</sst>')
  const sheet = rows === 0 ? enc(`${SHEET_HEAD}<row><c t="s"><v>0</v></c></row>${SHEET_TAIL}`) : denseSheet(rows)
  return buildXlsx({
    sheets: [{ name: 'S' }],
    sst: '<sst/>',
    extra: { 'xl/sharedStrings.xml': sst, 'xl/worksheets/sheet1.xml': sheet },
  })
}

/** A workbook of one numeric cell whose styles part has `formats` cell XFs. */
export function xfXlsx(formats: number): Uint8Array {
  const styles = repeated(`<styleSheet xmlns="${NS_X}"><cellXfs>`, '<xf/>', formats, '</cellXfs></styleSheet>')
  return buildXlsx({ sheets: [{ name: 'S', rows: [[7]] }], extra: { 'xl/styles.xml': styles } })
}

/** A workbook of one sheet, `S`, of one numeric cell and `merges` merged ranges, each A1:B2. */
export function mergesXlsx(merges: number): Uint8Array {
  const sheet = repeated(
    `${SHEET_HEAD}<row r="1"><c r="A1"><v>7</v></c></row></sheetData><mergeCells>`,
    '<mergeCell ref="A1:B2"/>',
    merges,
    '</mergeCells></worksheet>',
  )
  return buildXlsx({ sheets: [{ name: 'S' }], extra: { 'xl/worksheets/sheet1.xml': sheet } })
}

const NONE = new Uint8Array(0)

/** An XLSB workbook whose shared strings part has `entries` items, each `text`; its one cell shows the first. */
export function sstXlsb(entries: number, text = 'a'): Uint8Array {
  const sst = join([
    rec(159, brt.u32(entries), brt.u32(entries)),
    repeatedBytes(NONE, rec(19, brt.u8(0), brt.wide(text)), entries, NONE),
    rec(160),
  ])
  return buildXlsb({
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'isst', v: 0 }] }] }],
    sst: [text],
    extra: { 'xl/sharedStrings.bin': sst },
  })
}

/** An XLSB workbook of one numeric cell whose styles part has `formats` cell XFs. */
export function xfXlsb(formats: number): Uint8Array {
  const styles = join([
    rec(278),
    rec(615, brt.u32(0)),
    rec(616),
    rec(617, brt.u32(formats)),
    repeatedBytes(NONE, rec(47, brt.u16(0), brt.u16(0)), formats, NONE),
    rec(618),
    rec(279),
  ])
  return buildXlsb({
    sheets: [{ name: 'S', rows: [{ r: 1, cells: [{ c: 1, t: 'rk', v: 7 }] }] }],
    xfs: [0],
    extra: { 'xl/styles.bin': styles },
  })
}

/**
 * An XLSB workbook of one sheet, `S`, of `rows` rows (1 … `rows`) of ten BrtCellRk cells (columns 0…9), each 7. The
 * records of a row are built once; each row only writes its `rw` into the copy (the u32 at byte 2 of BrtRowHdr).
 */
export function denseXlsb(rows: number): Uint8Array {
  const cells = Array.from({ length: 10 }, (_, col) => rec(2, brt.u32(col), brt.u32(0), brt.u32((7 << 2) | 2)))
  const row = join([rowHdr(0), ...cells])
  const bin = repeatedBytes(rec(145), row, rows, rec(146))
  const view = new DataView(bin.buffer)
  const start = rec(145).length
  for (let i = 0; i < rows; i++) view.setUint32(start + i * row.length + 2, i, true)
  return buildXlsb({ sheets: [{ name: 'S', bin }] })
}

/** A SmartArt data model of a doc point and `points` points without text, each connected to the one before it. */
function dataModel(points: number): Uint8Array {
  return join([
    numbered(
      `<dgm:dataModel xmlns:dgm="${NS_DGM}" xmlns:a="${NS_A}"><dgm:ptLst><dgm:pt modelId="0" type="doc"/>`,
      (k) => `<dgm:pt modelId="${k + 1}"/>`,
      points,
      '</dgm:ptLst><dgm:cxnLst>',
    ),
    numbered('', (k) => `<dgm:cxn srcId="${k}" destId="${k + 1}"/>`, points, '</dgm:cxnLst></dgm:dataModel>'),
  ])
}

/** A deck of one slide with a SmartArt frame whose data model has `points` points and connections. */
export function smartArtPptx(points: number): Uint8Array {
  const deck = smartArtDeck({ rawData: '<x/>' })
  return buildPptx({ ...deck, extra: { ...deck.extra, 'ppt/diagrams/data1.xml': dataModel(points) } })
}

/** A workbook whose sheet drawing has a SmartArt frame whose data model has `points` points and connections. */
export function smartArtXlsx(points: number): Uint8Array {
  const parts = smartArtParts({ rawData: '<x/>' })
  return buildXlsx({
    sheets: [{ name: 'S', drawing: xdr.smartArt(), drawingRels: parts.rels }],
    extra: { ...parts.files, 'xl/diagrams/data1.xml': dataModel(points) },
  })
}

/** The SmartArt frame of a Word body, naming the diagram parts by SMARTART_REL_ID. */
const DOCX_SMARTART_FRAME =
  `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="${NS_DGM}"><dgm:relIds r:dm="${SMARTART_REL_ID.dm}" ` +
  `r:lo="${SMARTART_REL_ID.lo}" r:qs="${SMARTART_REL_ID.qs}" r:cs="${SMARTART_REL_ID.cs}"/></a:graphicData></a:graphic>` +
  '</wp:inline></w:drawing></w:r>'

/** A Word document whose body is a SmartArt frame whose data model has `points` points and connections. */
export function smartArtDocx(points: number): Uint8Array {
  return buildDocx({
    body: w.p(DOCX_SMARTART_FRAME),
    smartArt: { rawData: '<x/>' },
    parts: { 'word/diagrams/data1.xml': dataModel(points) },
  })
}

/** A Word document of one paragraph whose `[Content_Types].xml` has `overrides` more Overrides, `/p/0.xml` …. */
export function contentTypesDocx(overrides: number): Uint8Array {
  const types = numbered(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
    (i) => `<Override PartName="/p/${i}.xml" ContentType="a/b"/>`,
    overrides,
    '</Types>',
  )
  return buildDocx({ body: w.para('metin'), parts: { '[Content_Types].xml': types } })
}

const DOCUMENT_HEAD = `<w:document xmlns:w="${NS_W}"><w:body>`
const DOCUMENT_TAIL = '</w:body></w:document>'
const PARAGRAPH = '<w:p><w:r><w:t>onyedi karakterli</w:t></w:r></w:p>'

/** A Word document of `paragraphs` paragraphs of 17 characters. */
export function parasDocx(paragraphs: number): Uint8Array {
  const document = repeated(DOCUMENT_HEAD, PARAGRAPH, paragraphs, DOCUMENT_TAIL)
  return buildDocx({ body: '', parts: { 'word/document.xml': document } })
}

/** deepDocx's main part: nine headings of outline levels 0 … 8 (`H1` … `H9`), then `paragraphs` paragraphs. */
function deepDocument(paragraphs: number): Uint8Array {
  let headings = ''
  for (let k = 0; k <= 8; k++)
    headings += `<w:p><w:pPr><w:outlineLvl w:val="${k}"/></w:pPr><w:r><w:t>H${k + 1}</w:t></w:r></w:p>`
  return repeated(DOCUMENT_HEAD + headings, PARAGRAPH, paragraphs, DOCUMENT_TAIL)
}

/** As parasDocx, after nine headings of outline levels 0 … 8 (`H1` … `H9`): every paragraph has a path of nine. */
export function deepDocx(paragraphs: number): Uint8Array {
  return buildDocx({ body: '', parts: { 'word/document.xml': deepDocument(paragraphs) } })
}

/** A Word document of one paragraph whose `w:document` tag has an attribute of `chars` characters. */
export function attrDocx(chars: number): Uint8Array {
  const document = repeated(
    `<w:document xmlns:w="${NS_W}" data-x="`,
    'a',
    chars,
    `"><w:body><w:p><w:r><w:t>metin</w:t></w:r></w:p>${DOCUMENT_TAIL}`,
  )
  return buildDocx({ body: '', parts: { 'word/document.xml': document } })
}

/** stylesDocx's styles part: `styles` paragraph styles, `s0` …. */
function stylesPart(styles: number): Uint8Array {
  return numbered(
    `<w:styles xmlns:w="${NS_W}">`,
    (i) => `<w:style w:type="paragraph" w:styleId="s${i}"/>`,
    styles,
    '</w:styles>',
  )
}

/** A Word document of one paragraph whose styles part has `styles` paragraph styles, `s0` …. */
export function stylesDocx(styles: number): Uint8Array {
  return buildDocx({ body: w.para('metin'), styles: '', parts: { 'word/styles.xml': stylesPart(styles) } })
}

/** A Word document of one paragraph whose numbering part has `nums` w:num, 1 …, each of the abstract numbering 0. */
export function numberingDocx(nums: number): Uint8Array {
  const part = numbered(
    `<w:numbering xmlns:w="${NS_W}">`,
    (k) => `<w:num w:numId="${k + 1}"><w:abstractNumId w:val="0"/></w:num>`,
    nums,
    '</w:numbering>',
  )
  return buildDocx({ body: w.para('metin'), numbering: '', parts: { 'word/numbering.xml': part } })
}

/**
 * A Word document of one paragraph whose numbering part has `abstracts` w:abstractNum, 0 …, each of one level (0,
 * decimal).
 */
export function abstractsDocx(abstracts: number): Uint8Array {
  const part = numbered(
    `<w:numbering xmlns:w="${NS_W}">`,
    (i) =>
      `<w:abstractNum w:abstractNumId="${i}"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>`,
    abstracts,
    '</w:numbering>',
  )
  return buildDocx({ body: w.para('metin'), numbering: '', parts: { 'word/numbering.xml': part } })
}

/** A Word document of stylesDocx's styles part of `styles` styles and deepDocx's body of `paragraphs` paragraphs. */
export function mixDocx(styles: number, paragraphs: number): Uint8Array {
  return buildDocx({
    body: '',
    styles: '',
    parts: { 'word/styles.xml': stylesPart(styles), 'word/document.xml': deepDocument(paragraphs) },
  })
}

const LOREM = '<w:p><w:r><w:t>Lorem ipsum dolor sit amet, consectetur adipiscing elit sed do eiusmod</w:t></w:r></w:p>'

/** A Word document of about `mib` MiB of paragraphs, in a ZIP archive that stores its entries. */
export function storedDocx(mib: number): Uint8Array {
  const document = repeated(DOCUMENT_HEAD, LOREM, Math.floor((mib * MiB) / LOREM.length), DOCUMENT_TAIL)
  return zip(docxFiles({ body: '', parts: { 'word/document.xml': document } }), { level: 0 })
}
