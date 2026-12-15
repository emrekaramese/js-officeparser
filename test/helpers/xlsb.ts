import type { ExtractOptions, ExtractResult, TableBlock } from '../../src/api/types.ts'
import { opcReader, runExtract } from '../../src/core/run.ts'
import { xlsbReader } from '../../src/formats/xlsb/read.ts'
import { readXlsx } from '../../src/formats/xlsx/read.ts'
import { type OpcPackage, openPackage } from '../../src/opc/package.ts'
import { relsPartFor } from '../../src/opc/part-name.ts'
import { asSuccess, concat, utf16le, XLSB_MAIN } from './common.ts'
import { CORE, relsXml, zipOf } from './pptx.ts'
import { buildXlsx, colName, type SheetSpec, type XlsxCell, type XlsxSpec, xlsxFiles } from './xlsx.ts'
import { zip } from './zip.ts'

// XLSB workbooks for tests. The record numbers and layouts are written here from [MS-XLSB], never imported from src,
// so that the helper is an oracle independent of the reader. Plan 3's XLSX helper writes the same workbook as XLSX
// (asXlsx), so that both readers can be held to one result: readXlsbFile, expectSame and expectParity read them. The
// short cell records 12–18 are not in [MS-XLSB]: they are written as other tools write them.

export const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
const REL_MS = 'http://schemas.microsoft.com/office/2006/relationships/'
const REL_CORE = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const NS_X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

/** The record types the helper writes ([MS-XLSB] 2.3.2); the short cell records of CELLS (12–18) are not in [MS-XLSB]. */
const T = {
  rowHdr: 0,
  sstItem: 19,
  fmt: 44,
  xf: 47,
  valueMeta: 50,
  colInfo: 60,
  beginSheet: 129,
  endSheet: 130,
  beginBook: 131,
  endBook: 132,
  beginBundleShs: 143,
  endBundleShs: 144,
  beginSheetData: 145,
  endSheetData: 146,
  wbProp: 153,
  bundleSh: 156,
  beginSst: 159,
  endSst: 160,
  mergeCell: 176,
  beginMergeCells: 177,
  endMergeCells: 178,
  beginStyleSheet: 278,
  endStyleSheet: 279,
  beginColInfos: 390,
  endColInfos: 391,
  drawing: 550,
  beginFmts: 615,
  endFmts: 616,
  beginCellXfs: 617,
  endCellXfs: 618,
} as const

/** A record header ([MS-XLSB] 2.1.4): the type in 1–2 bytes and the size in 1–4, 7 bits a byte, the shortest form. */
export function header(type: number, size: number): Uint8Array {
  if (!Number.isInteger(type) || type < 0 || type >= 2 ** 14) throw new RangeError(`Bad record type ${type}`)
  if (!Number.isInteger(size) || size < 0 || size >= 2 ** 28) throw new RangeError(`Bad record size ${size}`)
  const out = type < 0x80 ? [type] : [(type & 0x7f) | 0x80, type >> 7]
  let rest = size
  while (rest >= 0x80) {
    out.push((rest & 0x7f) | 0x80)
    rest >>>= 7
  }
  out.push(rest)
  return Uint8Array.from(out)
}

/** A record of `type` whose payload is `payload` joined. */
export function rec(type: number, ...payload: Uint8Array[]): Uint8Array {
  const body = join(payload)
  return concat(header(type, body.length), body)
}

/** The fields of a record payload, little-endian. */
export const brt: {
  u8(n: number): Uint8Array
  u16(n: number): Uint8Array
  u32(n: number): Uint8Array
  f64(n: number): Uint8Array
  /** An XLWideString: u32 `cch`, then `cch` UTF-16LE code units. */
  wide(s: string): Uint8Array
  /** An XLNullableWideString: as wide, or `cch` 0xFFFFFFFF for undefined. */
  nullableWide(s: string | undefined): Uint8Array
} = {
  u8: (n) => Uint8Array.of(n),
  u16: (n) => field(2, (v) => v.setUint16(0, n, true)),
  u32: (n) => field(4, (v) => v.setUint32(0, n, true)),
  f64: (n) => field(8, (v) => v.setFloat64(0, n, true)),
  wide: (s) => concat(brt.u32(s.length), utf16le(s, false)),
  nullableWide: (s) => (s === undefined ? brt.u32(0xffffffff) : brt.wide(s)),
}

/** `parts` joined into one new buffer, without spreading them into a call: a sheet may have millions of records. */
export function join(parts: readonly Uint8Array[]): Uint8Array {
  let size = 0
  for (const p of parts) size += p.length
  const out = new Uint8Array(size)
  let at = 0
  for (const p of parts) {
    out.set(p, at)
    at += p.length
  }
  return out
}

function field(size: number, write: (view: DataView) => void): Uint8Array {
  const out = new Uint8Array(size)
  write(new DataView(out.buffer))
  return out
}

export type XCellType =
  | 'blank'
  | 'rk'
  | 'error'
  | 'bool'
  | 'real'
  | 'st'
  | 'isst'
  | 'fmlaString'
  | 'fmlaNum'
  | 'fmlaBool'
  | 'fmlaError'
  | 'rstring'

/** v: rk → an integer, written as (v << 2) | 2; error kinds → the error code; bool kinds → 0 or 1; isst → the index;
 *  real, fmlaNum → the double; st, rstring, fmlaString → the text. s: cell XF index (default 0). */
export interface XCell {
  /** 1-based column. */
  readonly c: number
  readonly t: XCellType
  readonly v?: number | string
  readonly s?: number
  readonly richValue?: boolean
}
/** short: every cell whose column follows the previous one in the row and whose type has a short form
 *  (blank, rk, error, bool, real, st, isst) is written as a short record (12–18; 12–18 are not in [MS-XLSB]). */
export interface XRow {
  /** 1-based row. */
  readonly r: number
  readonly hidden?: boolean
  readonly short?: boolean
  readonly cells: readonly XCell[]
}
export interface XSheet {
  readonly name: string
  /** BrtBundleSh hsState: 0 visible, 1 hidden, 2 very hidden. */
  readonly state?: 0 | 1 | 2
  readonly kind?: 'worksheet' | 'chartsheet' | 'dialogsheet' | 'macrosheet' | 'intlMacrosheet'
  /** The relationship id in BrtBundleSh; default `rId<i>` (i: 1-based sheet order); null writes the null string. */
  readonly relId?: string | null
  readonly rows?: readonly XRow[]
  /** 1-based, inclusive. */
  readonly hiddenCols?: ReadonlyArray<readonly [first: number, last: number]>
  /** 1-based. */
  readonly merges?: ReadonlyArray<readonly [r1: number, c1: number, r2: number, c2: number]>
  /** The inner XML of xdr:wsDr, as Plan 3's SheetSpec.drawing. */
  readonly drawing?: string
  /** xlsb only: replaces the sheet part. */
  readonly bin?: Uint8Array
}
export interface XRel {
  readonly id: string
  readonly type: string
  readonly target: string
  readonly external?: boolean
}
export interface XlsbSpec {
  readonly sheets: readonly XSheet[]
  readonly sst?: readonly string[]
  readonly numFmts?: ReadonlyArray<readonly [id: number, code: string]>
  /** The numFmt id of each cell XF; without it no styles part is written. */
  readonly xfs?: readonly number[]
  readonly date1904?: boolean
  /** docProps/core.xml; default CORE('Book', 'Tester'). */
  readonly core?: string
  /** Written as the workbook rels part instead of the generated one; targets relative to xl/. */
  readonly rels?: readonly XRel[]
  /** How [Content_Types].xml declares the workbook: its own Override (default) or the `bin` Default, as Excel does. */
  readonly contentTypes?: 'override' | 'excel'
  /** Parts added or replaced, after omit. */
  readonly extra?: Readonly<Record<string, string | Uint8Array>>
  /** Parts removed. */
  readonly omit?: readonly string[]
  readonly level?: 0 | 6
}

/** A whole BrtRowHdr record (17-byte payload) of the 0-based row `rw0`; `hidden` sets fDyZero. */
export function rowHdr(rw0: number, hidden = false): Uint8Array {
  return rec(
    T.rowHdr,
    brt.u32(rw0),
    brt.u32(0), // ixfe
    brt.u16(300), // miyRw
    Uint8Array.of(0, hidden ? 0x10 : 0, 0),
    brt.u32(0), // ccolspan
  )
}

/** A whole BrtCellSt record in the 0-based column `col0`, style 0. */
export function cellSt(col0: number, text: string): Uint8Array {
  return rec(CELLS.st.long, brt.u32(col0), brt.u32(0), brt.wide(text))
}

/** The first table block of `r`; throws when there is none. */
export function firstTable(r: ExtractResult): TableBlock {
  const table = r.status === 'error' ? undefined : r.blocks.find((b): b is TableBlock => b.kind === 'table')
  if (table === undefined) throw new Error(`No table block in ${JSON.stringify(r)}`)
  return table
}

/** The package of a ZIP of `files`, opened with the default options. */
export async function pkgOf(files: Record<string, string | Uint8Array>): Promise<OpcPackage> {
  return openPackage(...(await zipOf(files)))
}

/** Per cell type: its long record type, its short one, and how its value is written. */
const CELLS: Readonly<
  Record<XCellType, { long: number; short?: number; value: (cell: XCell) => Uint8Array; formula?: true }>
> = {
  blank: { long: 1, short: 12, value: () => new Uint8Array(0) },
  rk: { long: 2, short: 13, value: (c) => brt.u32(rk(num(c))) },
  error: { long: 3, short: 14, value: (c) => brt.u8(num(c)) },
  bool: { long: 4, short: 15, value: (c) => brt.u8(num(c)) },
  real: { long: 5, short: 16, value: (c) => brt.f64(num(c)) },
  st: { long: 6, short: 17, value: (c) => brt.wide(str(c)) },
  isst: { long: 7, short: 18, value: (c) => brt.u32(num(c)) },
  fmlaString: { long: 8, value: (c) => brt.wide(str(c)), formula: true },
  fmlaNum: { long: 9, value: (c) => brt.f64(num(c)), formula: true },
  fmlaBool: { long: 10, value: (c) => brt.u8(num(c)), formula: true },
  fmlaError: { long: 11, value: (c) => brt.u8(num(c)), formula: true },
  rstring: { long: 62, value: (c) => concat(brt.u8(0), brt.wide(str(c))) },
}

function num(cell: XCell): number {
  if (typeof cell.v !== 'number') throw new Error(`A ${cell.t} cell needs a number, got ${JSON.stringify(cell.v)}`)
  return cell.v
}

function str(cell: XCell): string {
  if (typeof cell.v !== 'string') throw new Error(`A ${cell.t} cell needs a string, got ${JSON.stringify(cell.v)}`)
  return cell.v
}

/** The RkNumber of the integer `v`: fX100 0, fInt 1, the 30-bit value above them. */
function rk(v: number): number {
  if (!Number.isInteger(v) || v < -(2 ** 29) || v >= 2 ** 29) throw new RangeError(`${v} is not a 30-bit integer`)
  return ((v << 2) | 2) >>> 0
}

/** The records of one row: its BrtRowHdr, then each cell (see XRow.short). */
function rowBin(row: XRow): Uint8Array[] {
  const out = [rowHdr(row.r - 1, row.hidden)]
  let previous = -1
  for (const cell of row.cells) {
    const col0 = cell.c - 1
    const kind = CELLS[cell.t]
    const style = brt.u32((cell.s ?? 0) & 0xffffff)
    // Excel writes BrtValueMeta right before a cell whose value is a rich value.
    if (cell.richValue) out.push(rec(T.valueMeta, brt.u32(0)))
    const value = kind.value(cell)
    // A formula's value is followed by grbitFlags 0 and an empty CellParsedFormula (cce 0, cb 0).
    const tail = kind.formula ? [brt.u16(0), brt.u32(0), brt.u32(0)] : []
    if (row.short && kind.short !== undefined && col0 === previous + 1) out.push(rec(kind.short, style, value))
    else out.push(rec(kind.long, brt.u32(col0), style, value, ...tail))
    previous = col0
  }
  return out
}

/** The sheet part of `sheet`: BrtBeginSheet … ColInfos, SheetData, MergeCells, BrtDrawing … BrtEndSheet. */
export function sheetBin(sheet: XSheet): Uint8Array {
  const out = [rec(T.beginSheet)]
  const cols = sheet.hiddenCols ?? []
  if (cols.length > 0) {
    out.push(rec(T.beginColInfos))
    // colFirst, colLast, coldx, ixfe, then the flags with fHidden (bit 0).
    for (const [first, last] of cols)
      out.push(rec(T.colInfo, brt.u32(first - 1), brt.u32(last - 1), brt.u32(2304), brt.u32(0), brt.u16(1)))
    out.push(rec(T.endColInfos))
  }
  out.push(rec(T.beginSheetData))
  for (const row of sheet.rows ?? []) for (const record of rowBin(row)) out.push(record)
  out.push(rec(T.endSheetData))
  const merges = sheet.merges ?? []
  if (merges.length > 0) {
    out.push(rec(T.beginMergeCells, brt.u32(merges.length)))
    // An RfX: rwFirst, rwLast, colFirst, colLast.
    for (const [r1, c1, r2, c2] of merges)
      out.push(rec(T.mergeCell, brt.u32(r1 - 1), brt.u32(r2 - 1), brt.u32(c1 - 1), brt.u32(c2 - 1)))
    out.push(rec(T.endMergeCells))
  }
  if (sheet.drawing !== undefined) out.push(rec(T.drawing, brt.nullableWide('rIdDr1')))
  out.push(rec(T.endSheet))
  return join(out)
}

/** Per sheet kind: its folder, the relationship type from the workbook and its content type. */
const KINDS: Readonly<Record<NonNullable<XSheet['kind']>, { folder: string; rel: string; type: string }>> = {
  worksheet: { folder: 'worksheets', rel: `${REL}worksheet`, type: 'application/vnd.ms-excel.worksheet' },
  chartsheet: { folder: 'chartsheets', rel: `${REL}chartsheet`, type: 'application/vnd.ms-excel.chartsheet' },
  dialogsheet: { folder: 'dialogsheets', rel: `${REL}dialogsheet`, type: 'application/vnd.ms-excel.dialogsheet' },
  macrosheet: { folder: 'macrosheets', rel: `${REL_MS}xlMacrosheet`, type: 'application/vnd.ms-excel.macrosheet' },
  intlMacrosheet: {
    folder: 'macrosheets',
    rel: `${REL_MS}xlIntlMacrosheet`,
    type: 'application/vnd.ms-excel.intlmacrosheet',
  },
}

/** The relationship id of the i-th sheet (1-based) as BrtBundleSh writes it; undefined for the null string. */
function relIdOf(sheet: XSheet, i: number): string | undefined {
  return sheet.relId === null ? undefined : (sheet.relId ?? `rId${i}`)
}

/**
 * The parts of the workbook buildXlsb builds, before they are zipped: a record without a prototype, so that a part
 * named `__proto__` is an entry like any other.
 */
export function xlsbFiles(spec: XlsbSpec): Record<string, string | Uint8Array> {
  const overrides: Array<[string, string]> = []
  const parts: Array<[string, string | Uint8Array]> = []
  const workbookRels: XRel[] = []
  const book = [rec(T.beginBook)]
  if (spec.date1904) book.push(rec(T.wbProp, brt.u32(1)))
  book.push(rec(T.beginBundleShs))
  // The drawing parts, byte for byte as the XLSX helper writes them for the sheets' names and drawings alone.
  let xlsx: Record<string, string | Uint8Array> | undefined
  const drawingParts = () =>
    (xlsx ??= xlsxFiles({
      sheets: spec.sheets.map(
        (s): SheetSpec => (s.drawing === undefined ? { name: s.name } : { name: s.name, drawing: s.drawing }),
      ),
      styles: null,
    }))
  spec.sheets.forEach((sheet, k) => {
    const i = k + 1
    const kind = KINDS[sheet.kind ?? 'worksheet']
    const part = `xl/${kind.folder}/sheet${i}.bin`
    // hsState, iTabID, strRelID, strName.
    book.push(
      rec(T.bundleSh, brt.u32(sheet.state ?? 0), brt.u32(i), brt.nullableWide(relIdOf(sheet, i)), brt.wide(sheet.name)),
    )
    workbookRels.push({ id: `rId${i}`, type: kind.rel, target: `${kind.folder}/sheet${i}.bin` })
    overrides.push([part, kind.type])
    parts.push([part, sheet.bin ?? sheetBin(sheet)])
    if (sheet.drawing !== undefined) {
      const drawing = `xl/drawings/drawing${i}.xml`
      parts.push([
        relsPartFor(part),
        relsXml([{ id: 'rIdDr1', type: `${REL}drawing`, target: `../drawings/drawing${i}.xml` }]),
      ])
      overrides.push([drawing, 'application/vnd.openxmlformats-officedocument.drawing+xml'])
      for (const name of [drawing, relsPartFor(drawing)]) {
        const xml = drawingParts()[name]
        if (xml !== undefined) parts.push([name, xml])
      }
    }
  })
  book.push(rec(T.endBundleShs), rec(T.endBook))

  if (spec.sst !== undefined) {
    const items = spec.sst.map((s) => rec(T.sstItem, brt.u8(0), brt.wide(s)))
    const n = brt.u32(spec.sst.length)
    parts.push(['xl/sharedStrings.bin', join([rec(T.beginSst, n, n), ...items, rec(T.endSst)])])
    overrides.push(['xl/sharedStrings.bin', 'application/vnd.ms-excel.sharedStrings'])
    workbookRels.push({ id: 'rIdSst', type: `${REL}sharedStrings`, target: 'sharedStrings.bin' })
  }
  if (spec.xfs !== undefined) {
    const fmts = spec.numFmts ?? []
    // A cell XF: ixfeParent (style XF 0), iFmt, then 12 bytes of font, fill, border, alignment and flags, all 0.
    const xfs = spec.xfs.map((id) => rec(T.xf, brt.u16(0), brt.u16(id), new Uint8Array(12)))
    parts.push([
      'xl/styles.bin',
      join([
        rec(T.beginStyleSheet),
        rec(T.beginFmts, brt.u32(fmts.length)),
        ...fmts.map(([id, code]) => rec(T.fmt, brt.u16(id), brt.wide(code))),
        rec(T.endFmts),
        rec(T.beginCellXfs, brt.u32(xfs.length)),
        ...xfs,
        rec(T.endCellXfs),
        rec(T.endStyleSheet),
      ]),
    ])
    overrides.push(['xl/styles.bin', 'application/vnd.ms-excel.styles'])
    workbookRels.push({ id: 'rIdStyles', type: `${REL}styles`, target: 'styles.bin' })
  }
  overrides.push(['docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'])

  const excel = spec.contentTypes === 'excel'
  const files: Record<string, string | Uint8Array> = Object.create(null)
  files['[Content_Types].xml'] =
    `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    (excel ? `<Default Extension="bin" ContentType="${XLSB_MAIN}"/>` : '') +
    (excel ? '' : `<Override PartName="/xl/workbook.bin" ContentType="${XLSB_MAIN}"/>`) +
    overrides.map(([part, type]) => `<Override PartName="/${part}" ContentType="${type}"/>`).join('') +
    '</Types>'
  files['_rels/.rels'] = relsXml([
    { id: 'rId1', type: `${REL}officeDocument`, target: 'xl/workbook.bin' },
    { id: 'rId2', type: REL_CORE, target: 'docProps/core.xml' },
  ])
  files['docProps/core.xml'] = spec.core ?? CORE('Book', 'Tester')
  files['xl/workbook.bin'] = join(book)
  files['xl/_rels/workbook.bin.rels'] = relsXml(spec.rels ?? workbookRels)
  for (const [name, bytes] of parts) files[name] = bytes
  for (const name of spec.omit ?? []) delete files[name]
  const extra = spec.extra ?? {}
  for (const name of Object.keys(extra)) files[name] = extra[name] as string | Uint8Array
  return files
}

/** Builds the workbook `spec` as a ZIP archive: level 0 stores, 6 (default) deflates. */
export function buildXlsb(spec: XlsbSpec): Uint8Array {
  return zip(xlsbFiles(spec), { level: spec.level ?? 6 })
}

/** The XLSX name of an XLSB part: /\.bin(\.rels)?$/ → .xml$1 (xl/_rels/workbook.bin.rels → xl/_rels/workbook.xml.rels). */
export function xlsxName(name: string): string {
  return name.replace(/\.bin(\.rels)?$/, '.xml$1')
}

/** The helper's own error texts, from [MS-XLSB] BErr; any other code is '#N/A', as the readers give it. */
const ERROR_TEXTS: ReadonlyMap<number, string> = new Map([
  [0x00, '#NULL!'],
  [0x07, '#DIV/0!'],
  [0x0f, '#VALUE!'],
  [0x17, '#REF!'],
  [0x1d, '#NAME?'],
  [0x24, '#NUM!'],
  [0x2a, '#N/A'],
  [0x2b, '#GETTING_DATA'],
])

/**
 * XLSB text written as XLSX text that the XLSX reader reads back as the XLSB reader reads the XLSB text: `&`, `<` and
 * `>` escaped, CR as `&#13;` (the XML parser would make a written CR a LF), and each `_x` as `_x005F_x`, so that the
 * XLSX reader's `_xHHHH_` decoding gives back the literal text. A code unit XML does not allow (a C0 control other than
 * tab, LF and CR, U+FFFE, U+FFFF) is written as its `_xHHHH_` escape, which the XLSX reader decodes: it cannot be
 * written as it is in an XML part.
 */
function xmlText(s: string): string {
  return escapeDisallowed(s.replaceAll('_x', '_x005F_x'))
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('\r', '&#13;')
}

/** `s` with each code unit XML does not allow written as `_xHHHH_` (see xmlText). */
function escapeDisallowed(s: string): string {
  let out = ''
  let from = 0
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    const allowed = c >= 0x20 ? c !== 0xfffe && c !== 0xffff : c === 0x09 || c === 0x0a || c === 0x0d
    if (allowed) continue
    out += `${s.slice(from, i)}_x${c.toString(16).toUpperCase().padStart(4, '0')}_`
    from = i + 1
  }
  return from === 0 ? s : out + s.slice(from)
}

const STATES = ['visible', 'hidden', 'veryHidden'] as const

/** The XLSX cell of `cell` on the 1-based row `r`. */
function xlsxCell(cell: XCell, r: number): XlsxCell {
  // An XLSB cell always has a style index: 0 when none is given, which XLSX writes as s="0".
  const out: XlsxCell = { r: `${colName(cell.c)}${r}`, s: cell.s ?? 0 }
  if (cell.richValue) out.vm = 1
  switch (cell.t) {
    case 'blank':
      break
    case 'rk':
    case 'real':
      out.v = String(num(cell))
      break
    case 'fmlaNum':
      out.f = '1'
      out.v = String(num(cell))
      break
    case 'isst':
      out.t = 's'
      out.v = String(num(cell))
      break
    case 'st':
    case 'rstring':
      out.t = 'inlineStr'
      out.is = `<t xml:space="preserve">${xmlText(str(cell))}</t>`
      break
    case 'fmlaString':
      out.t = 'str'
      out.f = '1'
      out.v = xmlText(str(cell))
      break
    case 'bool':
    case 'fmlaBool':
      out.t = 'b'
      if (cell.t === 'fmlaBool') out.f = '1'
      out.v = num(cell) ? '1' : '0'
      break
    case 'error':
    case 'fmlaError':
      out.t = 'e'
      if (cell.t === 'fmlaError') out.f = '1'
      out.v = ERROR_TEXTS.get(num(cell)) ?? '#N/A'
      break
  }
  return out
}

/** The XLSX sheet of the i-th sheet (1-based). */
function xlsxSheet(sheet: XSheet, i: number): SheetSpec {
  if (sheet.bin !== undefined) throw new Error('asXlsx cannot express bin')
  if (sheet.kind === 'intlMacrosheet') throw new Error('asXlsx cannot express intlMacrosheet')
  // The workbook rels part names the sheet rId<i> either way; BrtBundleSh may name another id, or none.
  const out: SheetSpec = { name: sheet.name, relId: relIdOf(sheet, i) ?? '', relsId: `rId${i}` }
  if (sheet.state !== undefined) out.state = STATES[sheet.state]
  if (sheet.kind !== undefined) out.kind = sheet.kind === 'macrosheet' ? 'xlMacrosheet' : sheet.kind
  if (sheet.hiddenCols !== undefined)
    out.cols = sheet.hiddenCols.map(([min, max]) => ({ min, max, hidden: '1' as const }))
  if (sheet.merges !== undefined)
    out.merges = sheet.merges.map(([r1, c1, r2, c2]) => `${colName(c1)}${r1}:${colName(c2)}${r2}`)
  if (sheet.drawing !== undefined) out.drawing = sheet.drawing
  if (sheet.rows !== undefined)
    out.rows = sheet.rows.map((row) => ({
      r: row.r,
      ...(row.hidden ? { hidden: '1' as const } : {}),
      cells: row.cells.map((cell) => xlsxCell(cell, row.r)),
    }))
  return out
}

/** The XLSX spec of the same workbook, for Plan 3's buildXlsx; throws for what XLSX cannot express. */
export function toXlsxSpec(spec: XlsbSpec): XlsxSpec {
  const extra: Record<string, string | null> = Object.create(null)
  if (spec.rels !== undefined)
    extra['xl/_rels/workbook.xml.rels'] = relsXml(
      spec.rels.map((rel) => (rel.external ? rel : { ...rel, target: xlsxName(rel.target) })),
    )
  for (const name of spec.omit ?? []) extra[xlsxName(name)] = null
  for (const [name, part] of Object.entries(spec.extra ?? {})) {
    if (typeof part !== 'string') throw new Error(`asXlsx cannot express extra['${name}'] as bytes`)
    extra[xlsxName(name)] = part
  }
  const xlsx: XlsxSpec = {
    sheets: spec.sheets.map((sheet, k) => xlsxSheet(sheet, k + 1)),
    styles:
      spec.xfs === undefined
        ? null
        : { numFmts: (spec.numFmts ?? []).map(([id, code]): [number, string] => [id, code]), xfs: [...spec.xfs] },
    core: spec.core ?? CORE('Book', 'Tester'),
    extra,
  }
  if (spec.sst !== undefined)
    xlsx.sst =
      `<sst xmlns="${NS_X}">` +
      spec.sst.map((s) => `<si><t xml:space="preserve">${xmlText(s)}</t></si>`).join('') +
      '</sst>'
  if (spec.date1904) xlsx.date1904 = '1'
  return xlsx
}

/** The workbook `spec` as XLSX: buildXlsx(toXlsxSpec(spec), { level: spec.level ?? 6 }). */
export function asXlsx(spec: XlsbSpec): Uint8Array {
  return buildXlsx(toXlsxSpec(spec), { level: spec.level ?? 6 })
}

/**
 * Extracts `bytes` through the root entry point's pipeline with the XLSX reader and the native XLSB reader registered:
 * an XLSB file is read natively (format 'xlsx', inputFormat 'xlsb'), an XLSX file by Plan 3's reader.
 */
export function readXlsbFile(bytes: Uint8Array, opts?: ExtractOptions): Promise<ExtractResult> {
  return runExtract(bytes, opts, { xlsx: opcReader(readXlsx), xlsb: xlsbReader }, 'js-officeparser')
}

/**
 * Asserts that the XLSB file `xlsb` and the XLSX file `xlsx` give the same result with `opts`: both are read (neither
 * may fail), their inputFormat is checked ('xlsb', 'xlsx') and left out, the part of each XLSB warning is named as the
 * XLSX package names it (xlsxName), in its message too (a rels part that cannot be read is named there), and every
 * other field (status, format, text, blocks, stats, hidden, warnings, metadata) must be equal.
 */
export async function expectSame(xlsb: Uint8Array, xlsx: Uint8Array, opts?: ExtractOptions): Promise<void> {
  const { inputFormat: fromXlsb, ...b } = asSuccess(await readXlsbFile(xlsb, opts))
  const { inputFormat: fromXlsx, ...x } = asSuccess(await readXlsbFile(xlsx, opts))
  expect([fromXlsb, fromXlsx]).toEqual(['xlsb', 'xlsx'])
  const warnings = b.warnings.map((w) => {
    if (w.part === undefined) return w
    const part = xlsxName(w.part)
    return { ...w, part, message: w.message.replaceAll(w.part, part) }
  })
  expect({ ...b, warnings }).toEqual(x)
}

/** The workbook `spec` read as XLSB and as XLSX gives the same result (expectSame). */
export function expectParity(spec: XlsbSpec, opts?: ExtractOptions): Promise<void> {
  return expectSame(buildXlsb(spec), asXlsx(spec), opts)
}

/**
 * The layout of the records of a sheet or any other part: the offset of each header, and the [start, end) of each
 * payload. Throws for a record the bytes end inside.
 */
export function recordLayout(bin: Uint8Array): { headers: number[]; payloads: Array<[number, number]> } {
  const headers: number[] = []
  const payloads: Array<[number, number]> = []
  let at = 0
  const byte = (): number => {
    if (at >= bin.length) throw new Error(`A record header is cut at ${at}`)
    return bin[at++] as number
  }
  while (at < bin.length) {
    headers.push(at)
    const type = byte()
    // The high bit of the last byte allowed (the second of a type, the fourth of a size) is ignored ([MS-XLSB] 2.1.4).
    if (type & 0x80) byte()
    let size = 0
    for (let n = 0; ; n++) {
      const b = byte()
      size |= (b & 0x7f) << (7 * n)
      if (!(b & 0x80) || n === 3) break
    }
    if (at + size > bin.length) throw new Error(`A record runs past the end at ${at}`)
    payloads.push([at, at + size])
    at += size
  }
  return { headers, payloads }
}
