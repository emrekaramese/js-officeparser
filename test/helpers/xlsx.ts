import type { ExtractOptions, ExtractResult, ExtractSuccess } from '../../src/api/types.ts'
import { opcReader } from '../../src/core/run.ts'
import { readXlsx } from '../../src/formats/xlsx/read.ts'
import { relsPartFor } from '../../src/opc/part-name.ts'
import { asSuccess } from './common.ts'
import {
  REL as DIAGRAM_REL,
  dataModelXml,
  diagramStub,
  drawingXml,
  esc,
  type Para,
  paraXml,
  type RelSpec,
  relsXml,
  SMARTART_REL_ID,
  type SmartArtSpec,
  toStrict,
} from './pptx.ts'
import { extractWith } from './read.ts'
import { zip } from './zip.ts'

/** A cell written as given. `r` default: the ref of the cell's 1-based place in the row's array, null entries keeping
 *  their place (null: no r attribute). `is`: the inner XML of <is>. `xml`: the whole <c>, written instead. */
export interface XlsxCell {
  r?: string | null
  t?: string
  s?: number | string
  v?: string
  f?: string
  is?: string
  vm?: number
  xml?: string
}
/** A bare string is a shared string (gathered into sharedStrings.xml in order of first use), a number a numeric <v>,
 *  a boolean t="b", null no element. */
export type CellInput = string | number | boolean | null | XlsxCell
/** `r` default: the row's 1-based index in SheetSpec.rows (null: no r attribute). */
export interface RowSpec {
  r?: number | null
  hidden?: '1' | 'true' | '0'
  cells: CellInput[]
}
export interface ColSpec {
  min: number
  max: number
  hidden?: '1' | 'true'
}
export interface SheetSpec {
  name: string
  state?: 'visible' | 'hidden' | 'veryHidden'
  kind?: 'worksheet' | 'chartsheet' | 'dialogsheet' | 'xlMacrosheet'
  rows?: Array<RowSpec | CellInput[]>
  cols?: ColSpec[]
  merges?: string[]
  /** The inner XML of the sheet's xdr:wsDr (Görev 11); the drawing part and its relationship are written with it. */
  drawing?: string
  drawingRels?: RelSpec[]
  /** More relationships of the sheet, written as given into xl/worksheets/_rels/sheet<n>.xml.rels (after rIdDr1). */
  rels?: RelSpec[]
  /** Raw XML written right before </worksheet>, after mergeCells and drawing, e.g. <legacyDrawing r:id="rIdVml"/>. */
  after?: string
  /** Written as given: the whole worksheet part instead of the one built from rows, cols, merges and drawing. */
  xml?: string
  /** The r:id written for this sheet in workbook.xml; default relsId (so rIdS<n> when neither is set). The rels part
   *  keeps relsId. */
  relId?: string
  /** The Id of this sheet's relationship in the workbook rels part; default rIdS<n>. */
  relsId?: string
}
export interface XlsxSpec {
  sheets: SheetSpec[]
  /** Written as given instead of the gathered shared strings. */
  sst?: string
  /** numFmts and the numFmtId of each cellXfs xf; a string is written as given; null writes no styles part.
   *  Default: one xf with numFmtId 0. */
  styles?: { numFmts?: Array<[number, string]>; xfs: number[] } | string | null
  date1904?: '1' | 'true' | '0'
  contentType?: string
  /** More relationships of the workbook, written as given into xl/_rels/workbook.xml.rels (after the helper's own). */
  workbookRels?: RelSpec[]
  /** Relationship targets written as absolute part names (/xl/worksheets/sheet1.xml). */
  absoluteTargets?: boolean
  /** Strict OOXML namespace and relationship URIs: toStrict(xml) on every XML part (rels parts included), then
   *  replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main').
   *  toStrict already maps DrawingML (spreadsheetDrawing included) and the officeDocument relationships. */
  strict?: boolean
  core?: string
  app?: string
  /** Parts added or replaced; null removes a part. */
  extra?: Record<string, string | Uint8Array | null>
  /**
   * Part names written instead of xl/workbook.xml, xl/<folder>/sheet<n>.xml (`sheets[i]` names the part of sheets[i];
   * a sheet past the list keeps its default), xl/sharedStrings.xml and xl/styles.xml. The workbook is named by its
   * content type Override and by the package relationship, the other parts by the relationship targets from it; the
   * rels part of each moves with it.
   */
  paths?: { workbook?: string; sheets?: string[]; sst?: string; styles?: string }
}

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const NS_X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const NS_X_STRICT = 'http://purl.oclc.org/ooxml/spreadsheetml/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const NS_DECLS = `xmlns="${NS_X}" xmlns:r="${NS_R}"`

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
const REL_MS = 'http://schemas.microsoft.com/office/2006/relationships/'
const REL_CORE = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'

const SML = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const MAIN = `${SML}.sheet.main+xml`

/** Per sheet kind: its folder, the relationship type from the workbook, its content type and its root element. */
const KINDS: Readonly<
  Record<NonNullable<SheetSpec['kind']>, { folder: string; rel: string; type: string; root: string }>
> = {
  worksheet: { folder: 'worksheets', rel: `${REL}worksheet`, type: `${SML}.worksheet+xml`, root: 'worksheet' },
  chartsheet: { folder: 'chartsheets', rel: `${REL}chartsheet`, type: `${SML}.chartsheet+xml`, root: 'chartsheet' },
  dialogsheet: {
    folder: 'dialogsheets',
    rel: `${REL}dialogsheet`,
    type: `${SML}.dialogsheet+xml`,
    root: 'dialogsheet',
  },
  xlMacrosheet: {
    folder: 'macrosheets',
    rel: `${REL_MS}xlMacrosheet`,
    type: 'application/vnd.ms-excel.macrosheet+xml',
    root: 'xm:macrosheet',
  },
}

/** The column letters of a 1-based column number: 1 → 'A', 27 → 'AA', 16384 → 'XFD'. */
export function colName(column: number): string {
  let name = ''
  for (let n = column; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + ((n - 1) % 26)) + name
  return name
}

/** docProps/app.xml written by Excel, with only the application. */
export function xlsxApp(application: string): string {
  return (
    `${XML_DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"` +
    ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    `<Application>${esc(application)}</Application><DocSecurity>0</DocSecurity></Properties>`
  )
}

/** The shared strings of a workbook in order of first use, each with its index. */
class SharedStrings {
  readonly #index = new Map<string, number>()

  get size(): number {
    return this.#index.size
  }

  indexOf(s: string): number {
    let i = this.#index.get(s)
    if (i === undefined) {
      i = this.#index.size
      this.#index.set(s, i)
    }
    return i
  }

  xml(): string {
    const items = [...this.#index.keys()].map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('')
    return `${XML_DECL}<sst xmlns="${NS_X}" count="${this.size}" uniqueCount="${this.size}">${items}</sst>`
  }
}

function cellXml(cell: CellInput, ref: string, sst: SharedStrings): string {
  if (cell === null) return ''
  const r = (value: string | null | undefined): string => {
    const written = value === undefined ? ref : value
    return written === null ? '' : ` r="${written}"`
  }
  if (typeof cell === 'string') return `<c${r(undefined)} t="s"><v>${sst.indexOf(cell)}</v></c>`
  if (typeof cell === 'number') return `<c${r(undefined)}><v>${cell}</v></c>`
  if (typeof cell === 'boolean') return `<c${r(undefined)} t="b"><v>${cell ? 1 : 0}</v></c>`
  if (cell.xml !== undefined) return cell.xml
  const attrs =
    r(cell.r) +
    (cell.s === undefined ? '' : ` s="${cell.s}"`) +
    (cell.t === undefined ? '' : ` t="${cell.t}"`) +
    (cell.vm === undefined ? '' : ` vm="${cell.vm}"`)
  const children =
    (cell.f === undefined ? '' : `<f>${cell.f}</f>`) +
    (cell.v === undefined ? '' : `<v>${cell.v}</v>`) +
    (cell.is === undefined ? '' : `<is>${cell.is}</is>`)
  return `<c${attrs}>${children}</c>`
}

function rowXml(row: RowSpec | CellInput[], index: number, sst: SharedStrings): string {
  const spec: RowSpec = Array.isArray(row) ? { cells: row } : row
  const r = spec.r === undefined ? index + 1 : spec.r
  // A cell's default ref: its place in the array, on the row's number (its index when it is written without one).
  const refRow = r === null ? index + 1 : r
  const cells = spec.cells.map((cell, i) => cellXml(cell, `${colName(i + 1)}${refRow}`, sst)).join('')
  const attrs = (r === null ? '' : ` r="${r}"`) + (spec.hidden === undefined ? '' : ` hidden="${spec.hidden}"`)
  return `<row${attrs}>${cells}</row>`
}

/** The sheet part of `sheet`, its root element by its kind (see KINDS). */
function sheetXml(sheet: SheetSpec, sst: SharedStrings): string {
  const root = KINDS[sheet.kind ?? 'worksheet'].root
  const xm = root.startsWith('xm:') ? ` xmlns:xm="${NS_XM}"` : ''
  const cols =
    sheet.cols === undefined || sheet.cols.length === 0
      ? ''
      : `<cols>${sheet.cols.map((c) => `<col min="${c.min}" max="${c.max}"${c.hidden === undefined ? '' : ` hidden="${c.hidden}"`}/>`).join('')}</cols>`
  const rows = (sheet.rows ?? []).map((row, i) => rowXml(row, i, sst)).join('')
  const merges =
    sheet.merges === undefined || sheet.merges.length === 0
      ? ''
      : `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((ref) => `<mergeCell ref="${ref}"/>`).join('')}</mergeCells>`
  const drawing = sheet.drawing === undefined ? '' : '<drawing r:id="rIdDr1"/>'
  return (
    `${XML_DECL}<${root} ${NS_DECLS}${xm}>${cols}<sheetData>${rows}</sheetData>${merges}${drawing}` +
    `${sheet.after ?? ''}</${root}>`
  )
}

function stylesXml(styles: { numFmts?: Array<[number, string]>; xfs: number[] }): string {
  const numFmts = styles.numFmts ?? []
  const fmts =
    numFmts.length === 0
      ? ''
      : `<numFmts count="${numFmts.length}">${numFmts.map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${esc(code)}"/>`).join('')}</numFmts>`
  const xfs = styles.xfs.map((id) => `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0"/>`).join('')
  return `${XML_DECL}<styleSheet xmlns="${NS_X}">${fmts}<cellXfs count="${styles.xfs.length}">${xfs}</cellXfs></styleSheet>`
}

/** The relative target from the part `from` to the part `to` (`xl/worksheets/a.xml` → `xl/drawings/b.xml`: `../drawings/b.xml`). */
function relativeTarget(from: string, to: string): string {
  const base = from.split('/').slice(0, -1)
  const segments = to.split('/')
  let common = 0
  while (common < base.length && common < segments.length - 1 && base[common] === segments[common]) common++
  return '../'.repeat(base.length - common) + segments.slice(common).join('/')
}

/**
 * The parts of the workbook buildXlsx builds, before they are zipped: a record without a prototype, so that a part
 * named `__proto__` is an entry like any other.
 */
export function xlsxFiles(spec: XlsxSpec): Record<string, string | Uint8Array> {
  const WORKBOOK = spec.paths?.workbook ?? 'xl/workbook.xml'
  const SST = spec.paths?.sst ?? 'xl/sharedStrings.xml'
  const STYLES = spec.paths?.styles ?? 'xl/styles.xml'
  const target = (from: string, to: string): string => (spec.absoluteTargets ? `/${to}` : relativeTarget(from, to))
  const sst = new SharedStrings()
  const overrides: Array<[string, string]> = [[WORKBOOK, spec.contentType ?? MAIN]]
  const parts: Array<[string, string]> = []
  const workbookRels: RelSpec[] = []
  const sheetEntries: string[] = []

  spec.sheets.forEach((sheet, i) => {
    const n = i + 1
    const kind = KINDS[sheet.kind ?? 'worksheet']
    const part = spec.paths?.sheets?.[i] ?? `xl/${kind.folder}/sheet${n}.xml`
    overrides.push([part, kind.type])
    parts.push([part, sheet.xml ?? sheetXml(sheet, sst)])
    const relsId = sheet.relsId ?? `rIdS${n}`
    workbookRels.push({ id: relsId, type: kind.rel, target: target(WORKBOOK, part) })
    const state = sheet.state === undefined ? '' : ` state="${sheet.state}"`
    sheetEntries.push(`<sheet name="${esc(sheet.name)}" sheetId="${n}"${state} r:id="${esc(sheet.relId ?? relsId)}"/>`)

    const sheetRels: RelSpec[] = []
    if (sheet.drawing !== undefined) {
      const drawing = `xl/drawings/drawing${n}.xml`
      overrides.push([drawing, 'application/vnd.openxmlformats-officedocument.drawing+xml'])
      parts.push([
        drawing,
        `${XML_DECL}<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">${sheet.drawing}</xdr:wsDr>`,
      ])
      if (sheet.drawingRels !== undefined) parts.push([relsPartFor(drawing), relsXml(sheet.drawingRels)])
      sheetRels.push({ id: 'rIdDr1', type: `${REL}drawing`, target: target(part, drawing) })
    }
    sheetRels.push(...(sheet.rels ?? []))
    if (sheetRels.length > 0) parts.push([relsPartFor(part), relsXml(sheetRels)])
  })

  // After the sheets: their cells gather the shared strings.
  const sstXml = spec.sst ?? (sst.size > 0 ? sst.xml() : undefined)
  if (sstXml !== undefined) {
    overrides.push([SST, `${SML}.sharedStrings+xml`])
    workbookRels.push({ id: 'rIdSst', type: `${REL}sharedStrings`, target: target(WORKBOOK, SST) })
  }
  const styles = spec.styles === undefined ? { xfs: [0] } : spec.styles
  const stylesPart = styles === null ? undefined : typeof styles === 'string' ? styles : stylesXml(styles)
  if (stylesPart !== undefined) {
    overrides.push([STYLES, `${SML}.styles+xml`])
    workbookRels.push({ id: 'rIdStyles', type: `${REL}styles`, target: target(WORKBOOK, STYLES) })
  }
  workbookRels.push(...(spec.workbookRels ?? []))

  const pkgRels: RelSpec[] = [{ id: 'rId1', type: `${REL}officeDocument`, target: target('', WORKBOOK) }]
  if (spec.core !== undefined) {
    overrides.push(['docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'])
    pkgRels.push({ id: 'rId2', type: REL_CORE, target: target('', 'docProps/core.xml') })
  }
  if (spec.app !== undefined) {
    overrides.push(['docProps/app.xml', 'application/vnd.openxmlformats-officedocument.extended-properties+xml'])
    pkgRels.push({ id: 'rId3', type: `${REL}extended-properties`, target: target('', 'docProps/app.xml') })
  }

  const files: Record<string, string | Uint8Array> = Object.create(null)
  files['[Content_Types].xml'] =
    `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    overrides.map(([part, type]) => `<Override PartName="/${part}" ContentType="${type}"/>`).join('') +
    '</Types>'
  files['_rels/.rels'] = relsXml(pkgRels)
  if (spec.core !== undefined) files['docProps/core.xml'] = spec.core
  if (spec.app !== undefined) files['docProps/app.xml'] = spec.app
  const date1904 = spec.date1904 === undefined ? '' : ` date1904="${spec.date1904}"`
  files[WORKBOOK] =
    `${XML_DECL}<workbook ${NS_DECLS}><workbookPr${date1904}/>` +
    `<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12300"/></bookViews>` +
    `<sheets>${sheetEntries.join('')}</sheets><calcPr calcId="191029"/></workbook>`
  files[relsPartFor(WORKBOOK)] = relsXml(workbookRels)
  for (const [name, xml] of parts) files[name] = xml
  if (sstXml !== undefined) files[SST] = sstXml
  if (stylesPart !== undefined) files[STYLES] = stylesPart

  const extra = spec.extra ?? {}
  for (const name of Object.keys(extra)) {
    const part = extra[name]
    if (part === null || part === undefined) delete files[name]
    else files[name] = part
  }
  if (spec.strict)
    for (const name of Object.keys(files)) {
      const part = files[name]
      if (typeof part === 'string') files[name] = toStrict(part).replaceAll(NS_X, NS_X_STRICT)
    }
  return files
}

const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const NS_DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const NS_CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
const NS_A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
const XFRM = '<a:xfrm><a:off x="1828800" y="380999"/><a:ext cx="2743200" cy="1371601"/></a:xfrm>'
const FROM =
  '<xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
const TO =
  '<xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
const EXT = '<xdr:ext cx="2743200" cy="1371601"/>'

type Anchor = 'twoCell' | 'oneCell' | 'absolute'

/** `inner` (one shape, group or frame) in an anchor as Excel writes it: its place, the shape, then xdr:clientData. */
function anchorXml(inner: string, anchor: Anchor = 'twoCell'): string {
  switch (anchor) {
    case 'twoCell':
      return `<xdr:twoCellAnchor editAs="oneCell">${FROM}${TO}${inner}<xdr:clientData/></xdr:twoCellAnchor>`
    case 'oneCell':
      return `<xdr:oneCellAnchor>${FROM}${EXT}${inner}<xdr:clientData/></xdr:oneCellAnchor>`
    case 'absolute':
      return `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/>${EXT}${inner}<xdr:clientData/></xdr:absoluteAnchor>`
  }
}

/** The ` hidden="…"` of an xdr:cNvPr; none when `hidden` is undefined. */
function hiddenAttr(hidden: '1' | 'true' | undefined): string {
  return hidden === undefined ? '' : ` hidden="${hidden}"`
}

/** A text box (`xdr:sp` with `xdr:cNvSpPr@txBox`) with a text body of `paras`, without an anchor. */
function spXml(paras: Array<string | Para>, hidden: '1' | 'true' | undefined): string {
  return (
    `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="TextBox 1"${hiddenAttr(hidden)}/>` +
    `<xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr>${XFRM}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
    '<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" rtlCol="0" anchor="t"/><a:lstStyle/>' +
    `${paras.map(paraXml).join('')}</xdr:txBody></xdr:sp>`
  )
}

/**
 * The hidden `xdr:sp` Excel writes for a Forms check box, which stands in for its VML control (`a14:compatExt`), with
 * `label` as its text, without an anchor; `xmlnsA14` declares the a14 prefix on the a14:compatExt.
 */
function checkBoxSpXml(label: string, xmlnsA14: boolean): string {
  const declared = xmlnsA14 ? ` xmlns:a14="${NS_A14}"` : ''
  return (
    '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="1025" name="Check Box 1" hidden="1"><a:extLst>' +
    `<a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt${declared} spid="_x0000_s1025"/></a:ext>` +
    '</a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/>' +
    '<a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>' +
    '<a:ln><a:noFill/></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" wrap="square" lIns="27432" ' +
    'tIns="18288" rIns="0" bIns="18288" anchor="ctr" upright="1"/><a:lstStyle/>' +
    '<a:p><a:pPr algn="l" rtl="0"><a:defRPr sz="1000"/></a:pPr>' +
    `<a:r><a:rPr lang="en-US" sz="800"><a:latin typeface="Segoe UI"/></a:rPr><a:t>${esc(label)}</a:t></a:r></a:p>` +
    '</xdr:txBody></xdr:sp>'
  )
}

/** An `xdr:graphicFrame` whose `a:graphicData` has `uri` and holds `inner`, without an anchor. */
function graphicFrameXml(uri: string, inner: string, hidden: '1' | 'true' | undefined, name = 'Chart 1'): string {
  return (
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="${name}"${hiddenAttr(hidden)}/>` +
    '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
    `<a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></xdr:graphicFrame>`
  )
}

/** The elements of a sheet drawing (SheetSpec.drawing), as Excel writes them. */
export const xdr: {
  /** A text box (xdr:sp with txBody="1") in an anchor: twoCell (default), oneCell or absolute. */
  textBox(
    paras: Array<string | Para>,
    o?: { hidden?: '1' | 'true'; anchor?: 'twoCell' | 'oneCell' | 'absolute' },
  ): string
  /** An xdr:sp without an anchor, for groups. */
  sp(paras: Array<string | Para>, o?: { hidden?: '1' | 'true' }): string
  /** An anchored xdr:grpSp around `children` (xdr:sp or nested groups without anchors). */
  group(children: string[], o?: { hidden?: '1' | 'true' }): string
  /** A chart frame (c:chart); `ex`: a chartex frame in mc:AlternateContent whose Fallback is a text shape. */
  chart(o?: { hidden?: '1' | 'true'; ex?: boolean }): string
  /** A SmartArt frame whose dgm:relIds names SMARTART_REL_ID. */
  smartArt(o?: { hidden?: '1' | 'true' }): string
  picture(): string
  /**
   * A Forms check box as Excel writes it: in an mc:AlternateContent, an mc:Choice that requires a14 (and declares it)
   * holding the anchored stand-in shape (a hidden xdr:sp whose xdr:cNvPr has an a14:compatExt), then an empty
   * mc:Fallback. `o.bare`: the stand-in xdr:sp alone, without either, for groups.
   */
  checkBox(label: string, o?: { bare?: boolean }): string
} = {
  textBox(paras, o = {}) {
    return anchorXml(spXml(paras, o.hidden), o.anchor)
  },
  sp(paras, o = {}) {
    return spXml(paras, o.hidden)
  },
  group(children, o = {}) {
    return anchorXml(groupXml(children, o.hidden))
  },
  chart(o = {}) {
    if (!o.ex) return anchorXml(graphicFrameXml(NS_C, `<c:chart xmlns:c="${NS_C}" r:id="rIdChart1"/>`, o.hidden))
    // Excel's markup: the frame for Excel 2016 and later, a text shape that says so for the others.
    const frame = graphicFrameXml(NS_CX, `<cx:chart xmlns:cx="${NS_CX}" r:id="rIdChart1"/>`, o.hidden)
    const fallback = spXml(["This chart isn't available in your version of Excel."], undefined)
    return anchorXml(
      `<mc:AlternateContent xmlns:mc="${NS_MC}">` +
        '<mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">' +
        `${frame}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`,
    )
  },
  smartArt(o = {}) {
    const { dm, lo, qs, cs } = SMARTART_REL_ID
    const relIds = `<dgm:relIds xmlns:dgm="${NS_DGM}" r:dm="${dm}" r:lo="${lo}" r:qs="${qs}" r:cs="${cs}"/>`
    return anchorXml(graphicFrameXml(NS_DGM, relIds, o.hidden, 'Diagram 1'))
  },
  checkBox(label, o = {}) {
    if (o.bare) return checkBoxSpXml(label, true)
    return (
      `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:a14="${NS_A14}" Requires="a14">` +
      `${anchorXml(checkBoxSpXml(label, false))}</mc:Choice><mc:Fallback/></mc:AlternateContent>`
    )
  },
  picture() {
    return anchorXml(
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="Picture 3" descr="Bir resim"/><xdr:cNvPicPr>' +
        '<a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdImage1"/>' +
        `<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>${XFRM}` +
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>',
    )
  },
}

/** An `xdr:grpSp` around `children`, without an anchor. */
function groupXml(children: string[], hidden: '1' | 'true' | undefined): string {
  return (
    `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="5" name="Group 4"${hiddenAttr(hidden)}/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
    '<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>' +
    `</a:xfrm></xdr:grpSpPr>${children.join('')}</xdr:grpSp>`
  )
}

/**
 * The drawing relationships and the xl/diagrams/ parts of a SmartArt diagram (pptx helper's data model and drawing):
 * the data, layout, quick style and colors parts, each with its relationship from the drawing (`SMARTART_REL_ID`),
 * and, with `spec.drawing`, the cached drawing `xl/diagrams/drawing1.xml`, named by the data part. Give `rels` as
 * SheetSpec.drawingRels and `files` as XlsxSpec.extra.
 */
export function smartArtParts(spec: SmartArtSpec): { rels: RelSpec[]; files: Record<string, string> } {
  const rels: RelSpec[] = [
    { id: SMARTART_REL_ID.dm, type: DIAGRAM_REL.diagramData, target: '../diagrams/data1.xml' },
    { id: SMARTART_REL_ID.lo, type: DIAGRAM_REL.diagramLayout, target: '../diagrams/layout1.xml' },
    { id: SMARTART_REL_ID.qs, type: DIAGRAM_REL.diagramQuickStyle, target: '../diagrams/quickStyle1.xml' },
    { id: SMARTART_REL_ID.cs, type: DIAGRAM_REL.diagramColors, target: '../diagrams/colors1.xml' },
  ]
  const files: Record<string, string> = {
    'xl/diagrams/data1.xml': spec.rawData ?? dataModelXml(spec),
    'xl/diagrams/layout1.xml': diagramStub('layoutDef'),
    'xl/diagrams/quickStyle1.xml': diagramStub('styleDef'),
    'xl/diagrams/colors1.xml': diagramStub('colorsDef'),
  }
  if (spec.drawing !== undefined) {
    rels.push({ id: SMARTART_REL_ID.drawing, type: DIAGRAM_REL.diagramDrawing, target: '../diagrams/drawing1.xml' })
    files['xl/diagrams/drawing1.xml'] = drawingXml(spec.drawing)
  }
  return { rels, files }
}

/** Builds the workbook `spec` as a ZIP archive: 0 stores, 6 (default) deflates. */
export function buildXlsx(spec: XlsxSpec, opts: { level?: 0 | 6 } = {}): Uint8Array {
  return zip(xlsxFiles(spec), { level: opts.level ?? 6 })
}

/** Extracts `bytes` with only the XLSX reader registered. */
export function readBook(bytes: Uint8Array, opts?: ExtractOptions): Promise<ExtractResult> {
  return extractWith({ xlsx: opcReader(readXlsx) }, bytes, opts)
}

/** Builds the workbook `spec` and extracts it with the XLSX reader; fails the test when the result is not a success. */
export async function book(spec: XlsxSpec, opts?: ExtractOptions): Promise<ExtractSuccess> {
  return asSuccess(await readBook(buildXlsx(spec), opts))
}
