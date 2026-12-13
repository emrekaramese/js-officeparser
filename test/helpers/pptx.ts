import type { Ctx } from '../../src/core/context.ts'
import { toSource } from '../../src/io/source.ts'
import { relsPartFor } from '../../src/opc/part-name.ts'
import { readZip, type ZipArchive } from '../../src/zip/archive.ts'
import { ctFor, ctx, enc } from './common.ts'
import { type RawEntry, rawZip } from './raw-zip.ts'
import { zip } from './zip.ts'

/** Opens a ZIP of `files` (built with the zip helper) with the default options; returns it with its context. */
export async function zipOf(files: Record<string, string | Uint8Array>): Promise<[ZipArchive, Ctx]> {
  const c = ctx()
  return [await readZip(await toSource(zip(files), 1e9), c), c]
}

/** Like zipOf, for an archive built field by field with rawZip. */
export async function zipOfRaw(entries: RawEntry[]): Promise<[ZipArchive, Ctx]> {
  const c = ctx()
  return [await readZip(await toSource(rawZip(entries), 1e9), c), c]
}

/** The content type of the PPTX main part (`ppt/presentation.xml`). */
export const PPTX_MAIN = 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'

/** `[Content_Types].xml` declaring `ppt/presentation.xml` as the PPTX main part. */
export const CT_PPTX: string = ctFor('ppt/presentation.xml', PPTX_MAIN)

/** The package relationships: the main part, the core properties and the extended properties. */
export const PKG_RELS: string =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
  '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
  '</Relationships>'

/** A presentation.xml with the real PresentationML namespaces and an empty slide list. */
export const PRES_EMPTY: string =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
  ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
  ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
  '<p:sldIdLst/><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>' +
  '</p:presentation>'

/** docProps/core.xml with only a title and a creator (written as given, not escaped). */
export function CORE(title: string, creator: string): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"' +
    ' xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dc:title>${title}</dc:title><dc:creator>${creator}</dc:creator>` +
    '</cp:coreProperties>'
  )
}

/** docProps/app.xml written by PowerPoint, with only the application and the slide count. */
export function APP(slides: number): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"' +
    ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    `<Application>Microsoft Office PowerPoint</Application><Slides>${slides}</Slides>` +
    '</Properties>'
  )
}

const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const NS_DECLS = `xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"`

const PML = 'application/vnd.openxmlformats-officedocument.presentationml'
const CONTENT_TYPE = {
  slide: `${PML}.slide+xml`,
  slideLayout: `${PML}.slideLayout+xml`,
  slideMaster: `${PML}.slideMaster+xml`,
  notesSlide: `${PML}.notesSlide+xml`,
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
}

const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'

/** Transitional relationship type URIs, and Microsoft's for the cached drawing of a SmartArt diagram. */
export const REL: {
  slide: string
  slideLayout: string
  notesSlide: string
  diagramData: string
  diagramLayout: string
  diagramQuickStyle: string
  diagramColors: string
  diagramDrawing: string
} = {
  slide: `${REL_BASE}slide`,
  slideLayout: `${REL_BASE}slideLayout`,
  notesSlide: `${REL_BASE}notesSlide`,
  diagramData: `${REL_BASE}diagramData`,
  diagramLayout: `${REL_BASE}diagramLayout`,
  diagramQuickStyle: `${REL_BASE}diagramQuickStyle`,
  diagramColors: `${REL_BASE}diagramColors`,
  diagramDrawing: 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
}
const REL_SLIDE_MASTER = `${REL_BASE}slideMaster`
const REL_OFFICE_DOCUMENT = `${REL_BASE}officeDocument`
const REL_CORE = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'
const REL_APP = `${REL_BASE}extended-properties`

/** The Id of a slide's relationship to its layout and to its notes slide; SlideSpec.rels must use other Ids. */
const LAYOUT_REL_ID = 'rIdLayout1'
const NOTES_REL_ID = 'rIdNotes1'

/** One paragraph of a text body. `text` is escaped; each '\n' in it is written as `<a:br/>`. */
export interface Para {
  text: string
  /** `a:pPr@lvl`. */
  lvl?: number
  /** `a:buNone`, `a:buChar` or `a:buAutoNum` in the paragraph's `a:pPr`. */
  bullet?: 'none' | 'char' | 'autonum'
}

/** A relationship written into a rels part as given (the target is not rewritten by absoluteTargets). */
export interface RelSpec {
  id: string
  type: string
  target: string
  external?: boolean
}

/** One slide of a deck built by buildPptx. */
export interface SlideSpec {
  /** Shape elements written into the slide's `p:spTree`, after its group properties. */
  shapes: string
  /** `p:sld@show`: '0' or 'false' hides the slide. */
  show?: '0' | 'false'
  /**
   * Shape elements of the slide's notes slide (`ppt/notesSlides/notesSlideN.xml`, or `notesPart`); no notes slide
   * when both are absent.
   */
  notes?: string
  /**
   * The name of the slide's notes slide part. Slides that give the same name share one part, written with the `notes`
   * of the first of them that has `notes` (an empty notes slide when none has).
   */
  notesPart?: string
  /** Overrides the relationship from the presentation to this slide (type, target as written, TargetMode). */
  presRel?: { type?: string; target?: string; external?: boolean }
  /** Added to the slide's own rels part after the layout and notes relationships. */
  rels?: RelSpec[]
}

/** A deck for buildPptx. */
export interface PptxSpec {
  slides: SlideSpec[]
  /**
   * The order of `p:sldIdLst` as indexes into `slides`; default every slide once, in order. An index may repeat: each
   * repeat gets its own `p:sldId` and its own presentation relationship to the same slide part.
   */
  order?: number[]
  /** Parts written instead of the generated part of the same name, or added after the generated parts. */
  extra?: Record<string, string | Uint8Array>
  /** Parts left out of the archive; their content type overrides and the relationships to them stay. */
  omit?: string[]
  /** The content of `docProps/core.xml`; default CORE('Deck', 'Tester'). */
  core?: string
  /** The content of `docProps/app.xml`; default APP(number of slides). */
  app?: string
  /** Leaves `[Content_Types].xml` out of the archive. */
  omitContentTypes?: boolean
  /** Writes every generated relationship target as an absolute part name (`/ppt/slides/slide1.xml`). */
  absoluteTargets?: boolean
  /** Leaves `docProps/app.xml` out, with its relationship and its content type override. */
  omitApp?: boolean
  /**
   * Renames the p, a and r prefixes of elements and attributes in the generated PresentationML parts (presentation,
   * slides, notes slides, layout, master), the shapes and notes given included; only the new prefixes are declared.
   */
  prefixes?: { p: string; a: string; r: string }
  /** The text of the title placeholder in `slideLayout1.xml`; default 'Click to add title'. */
  layoutText?: string
  /** ZIP compression: 0 stores, 6 (default) deflates. */
  level?: 0 | 6
  /** The Id of the presentation's relationship to the first slide of `order` (its `p:sldId@r:id`); default 'rId1'. */
  sldRelId?: string
  /**
   * Writes the namespace and relationship type URIs of every part (the `extra` parts included) as Strict OOXML does
   * (see toStrict); the content types, package relationships and core properties namespaces stay as they are.
   */
  strict?: boolean
}

/** XML-escapes `s` for text and attribute values. */
export function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

const RPR = '<a:rPr lang="tr-TR" dirty="0"/>'

const BULLET_XML: Readonly<Record<NonNullable<Para['bullet']>, string>> = {
  none: '<a:buNone/>',
  char: '<a:buFont typeface="Arial"/><a:buChar char="•"/>',
  autonum: '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>',
}

/** One `a:p`: optional `a:pPr`, one run per line of the text, `a:br` between lines. */
export function paraXml(para: string | Para): string {
  const { text, lvl, bullet } = typeof para === 'string' ? { text: para, lvl: undefined, bullet: undefined } : para
  const level = lvl === undefined ? '' : ` lvl="${lvl}"`
  const bu = bullet === undefined ? '' : BULLET_XML[bullet]
  const pPr = level === '' && bu === '' ? '' : bu === '' ? `<a:pPr${level}/>` : `<a:pPr${level}>${bu}</a:pPr>`
  const runs = text
    .split('\n')
    .map((line) => (line === '' ? '' : `<a:r>${RPR}<a:t>${esc(line)}</a:t></a:r>`))
    .join(`<a:br>${RPR}</a:br>`)
  return `<a:p>${pPr}${runs}<a:endParaRPr lang="tr-TR" dirty="0"/></a:p>`
}

/** The `a:xfrm` of a plain shape, at `a:off@y` = `y`. */
function xfrm(y = 1825625): string {
  return `<a:xfrm><a:off x="838200" y="${y}"/><a:ext cx="10515600" cy="4351338"/></a:xfrm>`
}

const XFRM = xfrm()

interface SpOptions {
  name: string
  /** The `p:ph` element; none for a plain shape. */
  ph?: string
  hidden?: '1' | 'true' | undefined
  txBox?: boolean
  /** `a:off@y` of a plain shape. */
  y?: number | undefined
}

/** A `p:sp` with a text body of `paras`. Its `cNvPr@id` is 0: slideXml numbers the shapes of a slide. */
function spXml(o: SpOptions, paras: Array<string | Para>): string {
  const hidden = o.hidden === undefined ? '' : ` hidden="${o.hidden}"`
  const cNvSpPr =
    o.ph !== undefined ? '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' : `<p:cNvSpPr${o.txBox ? ' txBox="1"' : ''}/>`
  const nvPr = o.ph === undefined ? '<p:nvPr/>' : `<p:nvPr>${o.ph}</p:nvPr>`
  // A placeholder inherits its position from the layout; a plain shape has its own.
  const spPr =
    o.ph === undefined ? `<p:spPr>${xfrm(o.y)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` : '<p:spPr/>'
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="0" name="${esc(o.name)}"${hidden}/>${cNvSpPr}${nvPr}</p:nvSpPr>${spPr}` +
    `<p:txBody><a:bodyPr/><a:lstStyle/>${paras.map(paraXml).join('')}</p:txBody></p:sp>`
  )
}

/** One cell of shape.table; a string is the cell's text. */
export interface CellSpec {
  /** The cell's text: each '\n' starts a new `a:p` (paragraph). */
  text?: string
  /** Written as the paragraphs of the cell's `a:txBody` as given; overrides `text`. */
  xml?: string
  /** A number is written in decimal, a string as given (malformed values for tests). */
  gridSpan?: number | string
  rowSpan?: number | string
  /** true is written as '1', false leaves the attribute out, a string is written as given. */
  hMerge?: boolean | string
  vMerge?: boolean | string
}

/** The `uri` of `a:graphicData` that holds a table. */
const TABLE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/table'

/** The DrawingML diagram namespace, which is also the `uri` of `a:graphicData` that holds a SmartArt diagram. */
const NS_DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
/** The namespace of the cached drawing of a SmartArt diagram (Microsoft's extension). */
const NS_DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram'

/**
 * The Ids of the slide's relationships to the parts of the SmartArt diagram smartArtDeck writes: its data, layout,
 * quick style and colors (named by the frame's `dgm:relIds`), and its cached drawing (named by the data part).
 */
export const SMARTART_REL_ID = { dm: 'rId2', lo: 'rId3', qs: 'rId4', cs: 'rId5', drawing: 'rId6' } as const

/** A `p:graphicFrame` whose `a:graphicData` has `uri` and holds `inner`. Its `cNvPr@id` is 0 (see spXml). */
function graphicFrameXml(uri: string, inner: string, hidden: '1' | 'true' | undefined): string {
  const h = hidden === undefined ? '' : ` hidden="${hidden}"`
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="0" name="Graphic"${h}/>` +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
    '<p:xfrm><a:off x="838200" y="1825625"/><a:ext cx="10515600" cy="1483360"/></p:xfrm>' +
    `<a:graphic><a:graphicData uri="${esc(uri)}">${inner}</a:graphicData></a:graphic></p:graphicFrame>`
  )
}

/** A cell attribute: a number in decimal, true as '1', false and undefined left out, a string as given. */
function cellAttr(name: string, value: number | boolean | string | undefined): string {
  if (value === undefined || value === false) return ''
  return ` ${name}="${value === true ? '1' : esc(String(value))}"`
}

/** One `a:tc`: its attributes, a text body (one empty paragraph when the cell has no text) and `a:tcPr`. */
function cellXml(cell: string | CellSpec): string {
  const c = typeof cell === 'string' ? { text: cell } : cell
  const attrs =
    cellAttr('gridSpan', c.gridSpan) +
    cellAttr('rowSpan', c.rowSpan) +
    cellAttr('hMerge', c.hMerge) +
    cellAttr('vMerge', c.vMerge)
  const paras = c.xml ?? (c.text ?? '').split('\n').map(paraXml).join('')
  return `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/>${paras}</a:txBody><a:tcPr/></a:tc>`
}

/** The `idx` PowerPoint gives the footer-area placeholders; other non-title placeholders get 1. */
const PH_IDX: Readonly<Record<string, number>> = { dt: 10, ftr: 11, sldNum: 12 }

function phXml(type: string | null): string {
  if (type === null) return '<p:ph idx="1"/>'
  if (type === 'title' || type === 'ctrTitle') return `<p:ph type="${type}"/>`
  return `<p:ph type="${esc(type)}" idx="${PH_IDX[type] ?? 1}"/>`
}

/** Shape generators for SlideSpec.shapes and SlideSpec.notes. */
export const shape: {
  /** A title placeholder: one paragraph for a string, one per element for an array. */
  title(text: string | string[], o?: { type?: 'title' | 'ctrTitle'; hidden?: '1' | 'true' }): string
  subTitle(paras: string[]): string
  /** A body placeholder; `type: null` writes a typeless `p:ph idx="1"` (an obj placeholder). Default type 'body'. */
  body(paras: Array<string | Para>, o?: { type?: 'body' | 'obj' | null; hidden?: '1' | 'true' }): string
  /** A text box: a plain shape with `txBox="1"`; `y` is its `a:off@y` (default 1825625). */
  textBox(paras: Array<string | Para>, o?: { hidden?: '1' | 'true'; y?: number }): string
  /** A placeholder of `type` with one paragraph of `text`. */
  ph(type: string, text: string, o?: { hidden?: '1' | 'true' }): string
  /** A group shape around `inner`. */
  group(inner: string, o?: { hidden?: '1' | 'true' }): string
  /**
   * A table frame: one `a:tr` per row, one `a:tc` per cell. `gridCols` is the number of `a:gridCol` in its
   * `a:tblGrid`; without it the grid is empty (no `a:gridCol`).
   */
  table(rows: Array<Array<string | CellSpec>>, o?: { gridCols?: number; hidden?: '1' | 'true' }): string
  /** A graphic frame whose `a:graphicData` has `uri` and holds `inner` (a chart, an OLE object, …). */
  graphicFrame(uri: string, inner: string, o?: { hidden?: '1' | 'true' }): string
  /**
   * A SmartArt frame as PowerPoint writes it: its `dgm:relIds` names the data part by `r:dm` (default the relationship
   * smartArtDeck writes) and the layout, quick style and colors parts by `r:lo`, `r:qs` and `r:cs`.
   */
  smartArt(o?: { dm?: string; hidden?: '1' | 'true' }): string
  /** A picture (`p:pic`) whose blip references the relationship `rIdImage1`, which the slide's rels do not have. */
  picture(): string
} = {
  title(text, o = {}) {
    const type = o.type ?? 'title'
    return spXml({ name: 'Title', ph: phXml(type), hidden: o.hidden }, typeof text === 'string' ? [text] : text)
  },
  subTitle(paras) {
    return spXml({ name: 'Subtitle', ph: phXml('subTitle') }, paras)
  },
  body(paras, o = {}) {
    const type = o.type === undefined ? 'body' : o.type
    return spXml({ name: 'Content', ph: phXml(type), hidden: o.hidden }, paras)
  },
  textBox(paras, o = {}) {
    return spXml({ name: 'TextBox', hidden: o.hidden, txBox: true, y: o.y }, paras)
  },
  ph(type, text, o = {}) {
    return spXml({ name: type, ph: phXml(type), hidden: o.hidden }, [text])
  },
  group(inner, o = {}) {
    const hidden = o.hidden === undefined ? '' : ` hidden="${o.hidden}"`
    return (
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="0" name="Group"${hidden}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></p:grpSpPr>' +
      `${inner}</p:grpSp>`
    )
  },
  table(rows, o = {}) {
    const grid = '<a:gridCol w="3048000"/>'.repeat(o.gridCols ?? 0)
    const trs = rows.map((row) => `<a:tr h="370840">${row.map(cellXml).join('')}</a:tr>`).join('')
    const tbl =
      '<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>' +
      `<a:tblGrid>${grid}</a:tblGrid>${trs}</a:tbl>`
    return graphicFrameXml(TABLE_URI, tbl, o.hidden)
  },
  graphicFrame(uri, inner, o = {}) {
    return graphicFrameXml(uri, inner, o.hidden)
  },
  smartArt(o = {}) {
    const { lo, qs, cs } = SMARTART_REL_ID
    const relIds =
      `<dgm:relIds xmlns:dgm="${NS_DGM}" r:dm="${esc(o.dm ?? SMARTART_REL_ID.dm)}"` +
      ` r:lo="${lo}" r:qs="${qs}" r:cs="${cs}"/>`
    return graphicFrameXml(NS_DGM, relIds, o.hidden)
  },
  picture() {
    return (
      '<p:pic><p:nvPicPr><p:cNvPr id="0" name="Picture"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>' +
      '<p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdImage1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      `<p:spPr>${XFRM}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
    )
  },
}

/** A `p:cSld` whose shape tree holds `shapes`, their `p:cNvPr@id` numbered 2, 3, … (1 is the tree's). */
function cSld(shapes: string, name?: string): string {
  let id = 1
  const numbered = shapes.replace(/(:cNvPr id=")\d+"/g, (_, start: string) => `${start}${++id}"`)
  return (
    `<p:cSld${name === undefined ? '' : ` name="${name}"`}><p:spTree>` +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    `${numbered}</p:spTree></p:cSld>`
  )
}

/** The XML of a slide whose shape tree holds `shapes`; `show` is written as `p:sld@show`. */
export function slideXml(shapes: string, show?: '0' | 'false'): string {
  return (
    `${XML_DECL}<p:sld ${NS_DECLS}${show === undefined ? '' : ` show="${show}"`}>${cSld(shapes)}` +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
  )
}

function notesXml(shapes: string): string {
  return `${XML_DECL}<p:notes ${NS_DECLS}>${cSld(shapes)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`
}

function layoutXml(text: string): string {
  return (
    `${XML_DECL}<p:sldLayout ${NS_DECLS} type="title" preserve="1">${cSld(shape.title(text), 'Title Slide')}` +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
  )
}

const MASTER_XML: string =
  `${XML_DECL}<p:sldMaster ${NS_DECLS}>${cSld(shape.title('Click to edit Master title style'))}` +
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3"' +
  ' accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
  '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
  '</p:sldMaster>'

export function relsXml(rels: readonly RelSpec[]): string {
  const items = rels.map(
    (r) =>
      `<Relationship Id="${esc(r.id)}" Type="${esc(r.type)}" Target="${esc(r.target)}"` +
      `${r.external ? ' TargetMode="External"' : ''}/>`,
  )
  return `${XML_DECL}<Relationships xmlns="${NS_RELS}">${items.join('')}</Relationships>`
}

/** The relative target from the part `from` to the part `to` (`ppt/slides/a.xml` → `ppt/notesSlides/b.xml`: `../notesSlides/b.xml`). */
function relativeTarget(from: string, to: string): string {
  const base = from.split('/').slice(0, -1)
  const segments = to.split('/')
  let common = 0
  while (common < base.length && common < segments.length - 1 && base[common] === segments[common]) common++
  return '../'.repeat(base.length - common) + segments.slice(common).join('/')
}

/** Renames the p, a and r prefixes of element names, attribute names and xmlns declarations in the tags of `xml`. */
function renamePrefixes(xml: string, to: { p: string; a: string; r: string } | undefined): string {
  if (to === undefined) return xml
  const map = (prefix: string): string => to[prefix as keyof typeof to]
  return xml.replace(/<[^<>]*>/g, (tag) =>
    tag
      .replace(/^<(\/?)(p|a|r):/, (_, slash: string, prefix: string) => `<${slash}${map(prefix)}:`)
      .replace(/(\s)(p|a|r):(?=[\w.-]+\s*=)/g, (_, space: string, prefix: string) => `${space}${map(prefix)}:`)
      .replace(/(\sxmlns:)(p|a|r)(?=\s*=)/g, (_, decl: string, prefix: string) => `${decl}${map(prefix)}`),
  )
}

/**
 * The Transitional URIs (whole, or a prefix of the ones under them) and their Strict OOXML counterparts: PresentationML;
 * DrawingML (main, diagram, table, chart); the relationships namespace with the officeDocument relationship types under
 * it (extended-properties is spelled extendedProperties in Strict); the extended properties namespace.
 */
const STRICT_URIS: ReadonlyArray<readonly [string, string]> = [
  ['http://schemas.openxmlformats.org/presentationml/2006/main', 'http://purl.oclc.org/ooxml/presentationml/main'],
  ['http://schemas.openxmlformats.org/drawingml/2006/', 'http://purl.oclc.org/ooxml/drawingml/'],
  [`${REL_BASE}extended-properties`, 'http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties'],
  [NS_R, 'http://purl.oclc.org/ooxml/officeDocument/relationships'],
  [
    'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    'http://purl.oclc.org/ooxml/officeDocument/extendedProperties',
  ],
]

/** `xml` with its Transitional URIs written as Strict OOXML writes them (see STRICT_URIS). */
export function toStrict(xml: string): string {
  return STRICT_URIS.reduce((s, [transitional, strict]) => s.replaceAll(transitional, strict), xml)
}

/**
 * Builds a .pptx in the layout PowerPoint writes: content types, package relationships, core and extended
 * properties, `ppt/presentation.xml` listing the slides in `order`, one `ppt/slides/slideN.xml` per slide (with its
 * notes slide when it has notes), and one slide layout and slide master that every slide uses.
 */
export function buildPptx(spec: PptxSpec): Uint8Array {
  return zip(buildFiles(spec), { level: spec.level ?? 6 })
}

/**
 * The parts of the deck buildPptx builds, in archive order, before they are zipped: a record without a prototype, so
 * that a part named `__proto__` is an entry like any other.
 */
export function buildFiles(spec: PptxSpec): Record<string, string | Uint8Array> {
  const { slides } = spec
  const order = spec.order ?? slides.map((_, i) => i)
  /** A generated relationship target: `relative` as given, or `/absolute` with absoluteTargets. */
  const target = (relative: string, absolute: string): string => (spec.absoluteTargets ? `/${absolute}` : relative)
  const pml = (xml: string): string => renamePrefixes(xml, spec.prefixes)
  const slidePart = (i: number): string => `ppt/slides/slide${i + 1}.xml`
  const notesPart = (i: number): string => slides[i]?.notesPart ?? `ppt/notesSlides/notesSlide${i + 1}.xml`
  const LAYOUT = 'ppt/slideLayouts/slideLayout1.xml'
  const MASTER = 'ppt/slideMasters/slideMaster1.xml'

  // Each notes slide part once: the first slide that names it (its relationship back) and the notes it is written with.
  const notesSlides = new Map<string, { slide: number; shapes: string | undefined }>()
  slides.forEach((slide, i) => {
    if (slide.notes === undefined && slide.notesPart === undefined) return
    const known = notesSlides.get(notesPart(i))
    if (known === undefined) notesSlides.set(notesPart(i), { slide: i, shapes: slide.notes })
    else known.shapes ??= slide.notes
  })

  const overrides: [string, string][] = [['ppt/presentation.xml', PPTX_MAIN]]
  for (let i = 0; i < slides.length; i++) overrides.push([slidePart(i), CONTENT_TYPE.slide])
  for (const name of notesSlides.keys()) overrides.push([name, CONTENT_TYPE.notesSlide])
  overrides.push([LAYOUT, CONTENT_TYPE.slideLayout], [MASTER, CONTENT_TYPE.slideMaster])
  overrides.push(['docProps/core.xml', CONTENT_TYPE.core])
  if (!spec.omitApp) overrides.push(['docProps/app.xml', CONTENT_TYPE.app])

  const pkgRels: RelSpec[] = [
    { id: 'rId1', type: REL_OFFICE_DOCUMENT, target: target('ppt/presentation.xml', 'ppt/presentation.xml') },
    { id: 'rId2', type: REL_CORE, target: target('docProps/core.xml', 'docProps/core.xml') },
  ]
  if (!spec.omitApp) pkgRels.push({ id: 'rId3', type: REL_APP, target: target('docProps/app.xml', 'docProps/app.xml') })

  // One relationship per p:sldId, rId1… in list order (the first one sldRelId); the master's comes after them.
  const slideRelId = (k: number): string => (k === 0 && spec.sldRelId !== undefined ? spec.sldRelId : `rId${k + 1}`)
  const presRels: RelSpec[] = order.map((i, k) => {
    const o = slides[i]?.presRel ?? {}
    const rel: RelSpec = {
      id: slideRelId(k),
      type: o.type ?? REL.slide,
      target: o.target ?? target(`slides/slide${i + 1}.xml`, slidePart(i)),
    }
    if (o.external) rel.external = true
    return rel
  })
  const masterRelId = `rId${order.length + 1}`
  presRels.push({ id: masterRelId, type: REL_SLIDE_MASTER, target: target('slideMasters/slideMaster1.xml', MASTER) })

  const files: Record<string, string | Uint8Array> = Object.create(null)
  files['[Content_Types].xml'] =
    `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    overrides.map(([part, type]) => `<Override PartName="/${part}" ContentType="${type}"/>`).join('') +
    '</Types>'
  files['_rels/.rels'] = relsXml(pkgRels)
  files['docProps/core.xml'] = spec.core ?? CORE('Deck', 'Tester')
  if (!spec.omitApp) files['docProps/app.xml'] = spec.app ?? APP(slides.length)
  files['ppt/presentation.xml'] = pml(
    `${XML_DECL}<p:presentation ${NS_DECLS} saveSubsetFonts="1">` +
      `<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="${masterRelId}"/></p:sldMasterIdLst>` +
      `<p:sldIdLst>${order.map((_, k) => `<p:sldId id="${256 + k}" r:id="${esc(slideRelId(k))}"/>`).join('')}</p:sldIdLst>` +
      '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>' +
      '</p:presentation>',
  )
  files['ppt/_rels/presentation.xml.rels'] = relsXml(presRels)
  slides.forEach((slide, i) => {
    files[slidePart(i)] = pml(slideXml(slide.shapes, slide.show))
    const rels: RelSpec[] = [
      { id: LAYOUT_REL_ID, type: REL.slideLayout, target: target('../slideLayouts/slideLayout1.xml', LAYOUT) },
    ]
    if (slide.notes !== undefined || slide.notesPart !== undefined)
      rels.push({
        id: NOTES_REL_ID,
        type: REL.notesSlide,
        target: target(relativeTarget(slidePart(i), notesPart(i)), notesPart(i)),
      })
    rels.push(...(slide.rels ?? []))
    files[`ppt/slides/_rels/slide${i + 1}.xml.rels`] = relsXml(rels)
  })
  for (const [name, { slide, shapes }] of notesSlides) {
    files[name] = pml(notesXml(shapes ?? ''))
    files[relsPartFor(name)] = relsXml([
      { id: 'rId1', type: REL.slide, target: target(relativeTarget(name, slidePart(slide)), slidePart(slide)) },
    ])
  }
  files[LAYOUT] = pml(layoutXml(spec.layoutText ?? 'Click to add title'))
  files['ppt/slideLayouts/_rels/slideLayout1.xml.rels'] = relsXml([
    { id: 'rId1', type: REL_SLIDE_MASTER, target: target('../slideMasters/slideMaster1.xml', MASTER) },
  ])
  files[MASTER] = pml(MASTER_XML)
  files['ppt/slideMasters/_rels/slideMaster1.xml.rels'] = relsXml([
    { id: 'rId1', type: REL.slideLayout, target: target('../slideLayouts/slideLayout1.xml', LAYOUT) },
  ])

  if (spec.omitContentTypes) delete files['[Content_Types].xml']
  for (const name of spec.omit ?? []) delete files[name]
  const extra = spec.extra ?? {}
  for (const name of Object.keys(extra)) files[name] = extra[name] as string | Uint8Array
  if (spec.strict)
    for (const name of Object.keys(files)) {
      const part = files[name]
      if (typeof part === 'string') files[name] = toStrict(part)
    }
  return files
}

/**
 * A one-slide deck built with rawZip (stored entries) whose second central directory record points at the local header
 * of the first entry: two entries overlap.
 */
export function overlappingPptx(): Uint8Array {
  const files = buildFiles({ slides: [{ shapes: shape.title('A') }] })
  const entries: RawEntry[] = Object.keys(files).map((name) => {
    const part = files[name] as string | Uint8Array
    return { name, data: typeof part === 'string' ? enc(part) : part }
  })
  entries[1] = { ...(entries[1] as RawEntry), cdOffset: 0 }
  return rawZip(entries)
}

/** A slide with a SmartArt diagram, for smartArtDeck. */
export interface SmartArtSpec {
  /** The points of the data model, the modelId of each its index. `type` default 'node' (no attribute written). */
  data?: Array<{ type?: string; text?: string }>
  /**
   * The connections of the data model, between points by index. `type` default 'parOf' (no attribute written);
   * `srcOrd` is written as given, and not at all when absent.
   */
  cxn?: Array<{ src: number; dest: number; srcOrd?: number | string; type?: string }>
  /** The data part, written as given instead of one built from `data` and `cxn`. */
  rawData?: string
  /** The cached drawing: written when given, a text shape per element, and named by the data part. */
  drawing?: string[]
  /** Shapes written before and after the frames on the slide. */
  before?: string
  after?: string
  /** The number of frames that show the same data part (`r:dm`); default 1. */
  frames?: number
  /** `p:cNvPr@hidden` of each frame. */
  hidden?: '1' | 'true'
}

/**
 * A deck of one slide with a SmartArt diagram as PowerPoint writes it: `before`, the frames, then `after` on the
 * slide; the data part `ppt/diagrams/data1.xml` and stub layout, quick style and colors parts, each with its
 * relationship from the slide; and, with `drawing`, the cached drawing `ppt/diagrams/drawing1.xml`, its relationship
 * from the slide named by the data part's `dsp:dataModelExt@relId`.
 */
export function smartArtDeck(spec: SmartArtSpec): PptxSpec {
  const frame = shape.smartArt(spec.hidden === undefined ? {} : { hidden: spec.hidden })
  const shapes = (spec.before ?? '') + frame.repeat(spec.frames ?? 1) + (spec.after ?? '')
  const rels: RelSpec[] = [
    { id: SMARTART_REL_ID.dm, type: REL.diagramData, target: '../diagrams/data1.xml' },
    { id: SMARTART_REL_ID.lo, type: REL.diagramLayout, target: '../diagrams/layout1.xml' },
    { id: SMARTART_REL_ID.qs, type: REL.diagramQuickStyle, target: '../diagrams/quickStyle1.xml' },
    { id: SMARTART_REL_ID.cs, type: REL.diagramColors, target: '../diagrams/colors1.xml' },
  ]
  const extra: Record<string, string> = {
    'ppt/diagrams/data1.xml': spec.rawData ?? dataModelXml(spec),
    'ppt/diagrams/layout1.xml': diagramStub('layoutDef'),
    'ppt/diagrams/quickStyle1.xml': diagramStub('styleDef'),
    'ppt/diagrams/colors1.xml': diagramStub('colorsDef'),
  }
  if (spec.drawing !== undefined) {
    rels.push({ id: SMARTART_REL_ID.drawing, type: REL.diagramDrawing, target: '../diagrams/drawing1.xml' })
    extra['ppt/diagrams/drawing1.xml'] = drawingXml(spec.drawing)
  }
  return { slides: [{ shapes, rels }], extra }
}

/** A diagram part that holds only its root element `dgm:<root>` (the layout, quick style and colors parts). */
export function diagramStub(root: string): string {
  return `${XML_DECL}<dgm:${root} xmlns:dgm="${NS_DGM}" xmlns:a="${NS_A}"/>`
}

/** The data part of `spec`: its points, its connections and, with a drawing, the `dsp:dataModelExt` naming it. */
export function dataModelXml(spec: SmartArtSpec): string {
  const pts = (spec.data ?? []).map((pt, i) => {
    const type = pt.type === undefined ? '' : ` type="${esc(pt.type)}"`
    const paras = pt.text === undefined ? '<a:p><a:endParaRPr lang="tr-TR" dirty="0"/></a:p>' : paraXml(pt.text)
    return `<dgm:pt modelId="${i}"${type}><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/>${paras}</dgm:t></dgm:pt>`
  })
  const cxns = (spec.cxn ?? []).map((c, k) => {
    const type = c.type === undefined ? '' : ` type="${esc(c.type)}"`
    const srcOrd = c.srcOrd === undefined ? '' : ` srcOrd="${esc(String(c.srcOrd))}"`
    return `<dgm:cxn modelId="c${k}"${type} srcId="${c.src}" destId="${c.dest}"${srcOrd} destOrd="0"/>`
  })
  const ext =
    spec.drawing === undefined
      ? ''
      : '<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">' +
        `<dsp:dataModelExt xmlns:dsp="${NS_DSP}" relId="${SMARTART_REL_ID.drawing}" minVer="${NS_DGM}"/>` +
        '</a:ext></dgm:extLst>'
  return (
    `${XML_DECL}<dgm:dataModel xmlns:dgm="${NS_DGM}" xmlns:a="${NS_A}">` +
    `<dgm:ptLst>${pts.join('')}</dgm:ptLst><dgm:cxnLst>${cxns.join('')}</dgm:cxnLst><dgm:bg/><dgm:whole/>${ext}` +
    '</dgm:dataModel>'
  )
}

/** A cached drawing: a shape without text (as layouts draw backgrounds and arrows), then a text shape per text. */
export function drawingXml(texts: readonly string[]): string {
  const sp = (i: number, body: string): string =>
    `<dsp:sp modelId="{d${i}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>` +
    `<dsp:spPr>${XFRM}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></dsp:spPr>${body}</dsp:sp>`
  const textShapes = texts.map((text, i) =>
    sp(
      i + 1,
      `<dsp:txBody><a:bodyPr/><a:lstStyle/>${paraXml(text)}</dsp:txBody>` +
        '<dsp:txXfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></dsp:txXfrm>',
    ),
  )
  return (
    `${XML_DECL}<dsp:drawing xmlns:dgm="${NS_DGM}" xmlns:dsp="${NS_DSP}" xmlns:a="${NS_A}"><dsp:spTree>` +
    '<dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>' +
    `${sp(0, '')}${textShapes.join('')}</dsp:spTree></dsp:drawing>`
  )
}
