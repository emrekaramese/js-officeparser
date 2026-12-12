import { relsPartFor } from '../../src/opc/part-name.ts'
import { DOCX_MAIN } from './common.ts'
import { dataModelXml, drawingXml, REL, SMARTART_REL_ID, type SmartArtSpec } from './pptx.ts'
import { zip } from './zip.ts'

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const REL_BASE = `${NS_R}/`

/** The relationship type URIs of the parts a Word document's main part refers to (Transitional). */
export const DOCX_REL: Readonly<
  Record<
    | 'styles'
    | 'numbering'
    | 'footnotes'
    | 'endnotes'
    | 'comments'
    | 'header'
    | 'footer'
    | 'aFChunk'
    | 'diagramData'
    | 'diagramLayout'
    | 'diagramQuickStyle'
    | 'diagramColors'
    | 'diagramDrawing'
    | 'chart'
    | 'hyperlink'
    | 'image'
    | 'glossaryDocument',
    string
  >
> = Object.freeze({
  styles: `${REL_BASE}styles`,
  numbering: `${REL_BASE}numbering`,
  footnotes: `${REL_BASE}footnotes`,
  endnotes: `${REL_BASE}endnotes`,
  comments: `${REL_BASE}comments`,
  header: `${REL_BASE}header`,
  footer: `${REL_BASE}footer`,
  aFChunk: `${REL_BASE}aFChunk`,
  diagramData: `${REL_BASE}diagramData`,
  diagramLayout: `${REL_BASE}diagramLayout`,
  diagramQuickStyle: `${REL_BASE}diagramQuickStyle`,
  diagramColors: `${REL_BASE}diagramColors`,
  diagramDrawing: `${REL_BASE}diagramDrawing`,
  chart: `${REL_BASE}chart`,
  hyperlink: `${REL_BASE}hyperlink`,
  image: `${REL_BASE}image`,
  glossaryDocument: `${REL_BASE}glossaryDocument`,
})

/** A relationship of the main part, written as given; `target` is relative to the main part's folder. */
export interface DocxRel {
  readonly id: string
  readonly type: string
  readonly target: string
  readonly external?: boolean
}

/** A Word document for buildDocx; each story part is written with its root element and its relationship. */
export interface DocxSpec {
  /** The content of `w:body`. */
  readonly body: string
  /** The main part; default 'word/document.xml'. `_rels/.rels` and its Override name it. */
  readonly mainPart?: string
  /** The content of `w:styles` → word/styles.xml, relationship rIdStyles. */
  readonly styles?: string
  /** The content of `w:numbering` → word/numbering.xml, rIdNumbering. */
  readonly numbering?: string
  /** The content of `w:footnotes` → word/footnotes.xml, rIdFootnotes. */
  readonly footnotes?: string
  /** The content of `w:endnotes` → word/endnotes.xml, rIdEndnotes. */
  readonly endnotes?: string
  /** The content of `w:comments` → word/comments.xml, rIdComments. */
  readonly comments?: string
  /** Relationship Id → the content of `w:hdr`; the part is word/header-<Id>.xml. */
  readonly headers?: Readonly<Record<string, string>>
  /** Relationship Id → the content of `w:ftr`; the part is word/footer-<Id>.xml. */
  readonly footers?: Readonly<Record<string, string>>
  /**
   * A SmartArt diagram's parts in word/diagrams/: its data part (from `data` and `cxn`, or `rawData`), stub layout,
   * quick style and colors parts and, with `drawing`, its cached drawing; the main part's relationships to them use the
   * Ids of SMARTART_REL_ID. Only `data`, `cxn`, `rawData` and `drawing` are used.
   */
  readonly smartArt?: SmartArtSpec
  /** More relationships of the main part. */
  readonly rels?: readonly DocxRel[]
  /** Parts written instead of the generated part of the same name, or added after the generated parts. */
  readonly parts?: Readonly<Record<string, string | Uint8Array>>
  /** Part name (without a leading '/') → content type: an Override, written instead of a generated one. */
  readonly overrides?: Readonly<Record<string, string>>
  /** The content type of the main part's Override; default DOCX_MAIN; null writes no Override for it. */
  readonly mainType?: string | null
  /** The content of docProps/core.xml, with its package relationship; none when absent. */
  readonly core?: string
  /** The content of docProps/app.xml, with its package relationship; none when absent. */
  readonly app?: string
  /** More attributes of `w:document` (mc:Ignorable, xmlns:…), written as given. */
  readonly documentAttrs?: string
  /** Writes the namespace and relationship type URIs of every part (`parts` included) as Strict OOXML does. */
  readonly strict?: boolean
}

/** The prefixes every root element of a story or side part declares, as Word writes them. */
const NS_DECLS: string = [
  ['w', NS_W],
  ['r', NS_R],
  ['m', 'http://schemas.openxmlformats.org/officeDocument/2006/math'],
  ['mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006'],
  ['w14', 'http://schemas.microsoft.com/office/word/2010/wordml'],
  ['wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'],
  ['wps', 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'],
  ['wpg', 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'],
  ['a', 'http://schemas.openxmlformats.org/drawingml/2006/main'],
  ['pic', 'http://schemas.openxmlformats.org/drawingml/2006/picture'],
  ['v', 'urn:schemas-microsoft-com:vml'],
  ['o', 'urn:schemas-microsoft-com:office:office'],
  ['dgm', 'http://schemas.openxmlformats.org/drawingml/2006/diagram'],
  ['c', 'http://schemas.openxmlformats.org/drawingml/2006/chart'],
]
  .map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
  .join(' ')

const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const DML = 'application/vnd.openxmlformats-officedocument.drawingml'
const CONTENT_TYPE = {
  styles: `${WML}.styles+xml`,
  numbering: `${WML}.numbering+xml`,
  footnotes: `${WML}.footnotes+xml`,
  endnotes: `${WML}.endnotes+xml`,
  comments: `${WML}.comments+xml`,
  header: `${WML}.header+xml`,
  footer: `${WML}.footer+xml`,
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  diagramData: `${DML}.diagramData+xml`,
  diagramLayout: `${DML}.diagramLayout+xml`,
  diagramQuickStyle: `${DML}.diagramStyle+xml`,
  diagramColors: `${DML}.diagramColors+xml`,
  diagramDrawing: 'application/vnd.ms-office.drawingml.diagramDrawing+xml',
}
const REL_OFFICE_DOCUMENT = `${REL_BASE}officeDocument`
const REL_CORE = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties'
const REL_APP = `${REL_BASE}extended-properties`

/** XML-escapes `s` for text and attribute values. */
function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

/** A WordprocessingML part whose root element `w:<root>` declares NS_DECLS and holds `inner`. */
function rootXml(root: string, inner: string, attrs?: string): string {
  return `${XML_DECL}<w:${root} ${NS_DECLS}${attrs ? ` ${attrs}` : ''}>${inner}</w:${root}>`
}

function relsXml(rels: readonly DocxRel[]): string {
  const items = rels.map(
    (r) =>
      `<Relationship Id="${esc(r.id)}" Type="${esc(r.type)}" Target="${esc(r.target)}"` +
      `${r.external ? ' TargetMode="External"' : ''}/>`,
  )
  return `${XML_DECL}<Relationships xmlns="${NS_RELS}">${items.join('')}</Relationships>`
}

/** The relative target from the part `from` to the part `to` (`word/document.xml` → `word/styles.xml`: `styles.xml`). */
function relativeTarget(from: string, to: string): string {
  const base = from.split('/').slice(0, -1)
  const segments = to.split('/')
  let common = 0
  while (common < base.length && common < segments.length - 1 && base[common] === segments[common]) common++
  return '../'.repeat(base.length - common) + segments.slice(common).join('/')
}

/** A diagram part that holds only its root element `dgm:<root>` (the layout, quick style and colors parts). */
function diagramStub(root: string): string {
  return `${XML_DECL}<dgm:${root} xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"/>`
}

/**
 * The Transitional URIs (whole, or a prefix of the ones under them) and their Strict OOXML counterparts:
 * WordprocessingML; DrawingML (main, picture, wordprocessingDrawing, diagram, chart); Office Math; the relationships
 * namespace with the officeDocument relationship types under it (extended-properties is spelled extendedProperties in
 * Strict); the extended properties namespace. Content types, package relationships, the core properties and the
 * Microsoft namespaces stay as they are, as in Strict OOXML.
 */
const STRICT_URIS: ReadonlyArray<readonly [string, string]> = [
  [NS_W, 'http://purl.oclc.org/ooxml/wordprocessingml/main'],
  ['http://schemas.openxmlformats.org/drawingml/2006/', 'http://purl.oclc.org/ooxml/drawingml/'],
  ['http://schemas.openxmlformats.org/officeDocument/2006/math', 'http://purl.oclc.org/ooxml/officeDocument/math'],
  [REL_APP, 'http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties'],
  [NS_R, 'http://purl.oclc.org/ooxml/officeDocument/relationships'],
  [
    'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    'http://purl.oclc.org/ooxml/officeDocument/extendedProperties',
  ],
]

/** `xml` with its Transitional URIs written as Strict OOXML writes them (see STRICT_URIS). */
function toStrict(xml: string): string {
  return STRICT_URIS.reduce((s, [transitional, strict]) => s.replaceAll(transitional, strict), xml)
}

/**
 * The parts of the Word document `spec`, in archive order, before they are zipped: `[Content_Types].xml` (Defaults for
 * xml and rels, an Override for the main part unless `mainType` is null, and one for each part written), the package
 * relationships (the main part as officeDocument, and the core and extended properties when given), the properties,
 * the main part, its rels part (every side part written and `rels`, always written), then the side parts and `parts`.
 * A record without a prototype, so that a part named `__proto__` is an entry like any other.
 */
export function docxFiles(spec: DocxSpec): Record<string, string | Uint8Array> {
  const main = spec.mainPart ?? 'word/document.xml'
  const overrides = new Map<string, string>()
  const mainType = spec.mainType === undefined ? DOCX_MAIN : spec.mainType
  if (mainType !== null) overrides.set(main, mainType)

  const pkgRels: DocxRel[] = [{ id: 'rId1', type: REL_OFFICE_DOCUMENT, target: main }]
  const props: [string, string][] = []
  if (spec.core !== undefined) {
    pkgRels.push({ id: 'rId2', type: REL_CORE, target: 'docProps/core.xml' })
    props.push(['docProps/core.xml', spec.core])
    overrides.set('docProps/core.xml', CONTENT_TYPE.core)
  }
  if (spec.app !== undefined) {
    pkgRels.push({ id: 'rId3', type: REL_APP, target: 'docProps/app.xml' })
    props.push(['docProps/app.xml', spec.app])
    overrides.set('docProps/app.xml', CONTENT_TYPE.app)
  }

  const side: [string, string][] = []
  const mainRels: DocxRel[] = []
  const add = (id: string, type: string, name: string, contentType: string, xml: string): void => {
    side.push([name, xml])
    overrides.set(name, contentType)
    mainRels.push({ id, type, target: relativeTarget(main, name) })
  }
  const story = (key: 'styles' | 'numbering' | 'footnotes' | 'endnotes' | 'comments', id: string): void => {
    const inner = spec[key]
    if (inner !== undefined) add(id, DOCX_REL[key], `word/${key}.xml`, CONTENT_TYPE[key], rootXml(key, inner))
  }
  story('styles', 'rIdStyles')
  story('numbering', 'rIdNumbering')
  story('footnotes', 'rIdFootnotes')
  story('endnotes', 'rIdEndnotes')
  story('comments', 'rIdComments')
  for (const [id, inner] of Object.entries(spec.headers ?? {}))
    add(id, DOCX_REL.header, `word/header-${id}.xml`, CONTENT_TYPE.header, rootXml('hdr', inner))
  for (const [id, inner] of Object.entries(spec.footers ?? {}))
    add(id, DOCX_REL.footer, `word/footer-${id}.xml`, CONTENT_TYPE.footer, rootXml('ftr', inner))
  const art = spec.smartArt
  if (art !== undefined) {
    const { dm, lo, qs, cs, drawing } = SMARTART_REL_ID
    add(dm, REL.diagramData, 'word/diagrams/data1.xml', CONTENT_TYPE.diagramData, art.rawData ?? dataModelXml(art))
    add(lo, REL.diagramLayout, 'word/diagrams/layout1.xml', CONTENT_TYPE.diagramLayout, diagramStub('layoutDef'))
    add(
      qs,
      REL.diagramQuickStyle,
      'word/diagrams/quickStyle1.xml',
      CONTENT_TYPE.diagramQuickStyle,
      diagramStub('styleDef'),
    )
    add(cs, REL.diagramColors, 'word/diagrams/colors1.xml', CONTENT_TYPE.diagramColors, diagramStub('colorsDef'))
    if (art.drawing !== undefined)
      add(
        drawing,
        REL.diagramDrawing,
        'word/diagrams/drawing1.xml',
        CONTENT_TYPE.diagramDrawing,
        drawingXml(art.drawing),
      )
  }
  mainRels.push(...(spec.rels ?? []))
  for (const [name, type] of Object.entries(spec.overrides ?? {})) overrides.set(name, type)

  const files: Record<string, string | Uint8Array> = Object.create(null)
  files['[Content_Types].xml'] =
    `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    [...overrides].map(([part, type]) => `<Override PartName="/${esc(part)}" ContentType="${esc(type)}"/>`).join('') +
    '</Types>'
  files['_rels/.rels'] = relsXml(pkgRels)
  for (const [name, xml] of props) files[name] = xml
  files[main] = rootXml('document', `<w:body>${spec.body}</w:body>`, spec.documentAttrs)
  files[relsPartFor(main)] = relsXml(mainRels)
  for (const [name, xml] of side) files[name] = xml
  const extra = spec.parts ?? {}
  for (const name of Object.keys(extra)) files[name] = extra[name] as string | Uint8Array
  if (spec.strict)
    for (const name of Object.keys(files)) {
      const part = files[name]
      if (typeof part === 'string') files[name] = toStrict(part)
    }
  return files
}

/** Builds the Word document `spec` (see docxFiles) as a deflated ZIP archive. */
export function buildDocx(spec: DocxSpec): Uint8Array {
  return zip(docxFiles(spec))
}

/** Small XML builders; text is XML-escaped, other arguments are written as given. */
export const w: {
  /** `<w:p>[<w:pPr>pPr</w:pPr>]content</w:p>` */
  p(content?: string, pPr?: string): string
  /** `<w:r>[<w:rPr>rPr</w:rPr>]<w:t xml:space="preserve">text</w:t></w:r>` */
  r(text: string, rPr?: string): string
  /** A paragraph of one run: `w.p(w.r(text), pPr)`. */
  para(text: string, pPr?: string): string
  /** `<w:tbl><w:tblPr/>[<w:tblGrid>gridCols × <w:gridCol/></w:tblGrid>]rows</w:tbl>` */
  tbl(rows: string, gridCols?: number): string
  /** `<w:tr>[<w:trPr>trPr</w:trPr>]cells</w:tr>` */
  tr(cells: string, trPr?: string): string
  /** `<w:tc>[<w:tcPr>tcPr</w:tcPr>]content</w:tc>`; an empty `content` is written as `<w:p/>`. */
  tc(content: string, tcPr?: string): string
  /** `<w:style w:type="type" [w:default="1"] w:styleId="id">inner</w:style>` */
  style(type: 'paragraph' | 'character' | 'numbering', id: string, inner: string, isDefault?: boolean): string
} = {
  p(content = '', pPr) {
    return `<w:p>${pPr === undefined ? '' : `<w:pPr>${pPr}</w:pPr>`}${content}</w:p>`
  },
  r(text, rPr) {
    return `<w:r>${rPr === undefined ? '' : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`
  },
  para(text, pPr) {
    return w.p(w.r(text), pPr)
  },
  tbl(rows, gridCols) {
    const grid = gridCols === undefined ? '' : `<w:tblGrid>${'<w:gridCol/>'.repeat(gridCols)}</w:tblGrid>`
    return `<w:tbl><w:tblPr/>${grid}${rows}</w:tbl>`
  },
  tr(cells, trPr) {
    return `<w:tr>${trPr === undefined ? '' : `<w:trPr>${trPr}</w:trPr>`}${cells}</w:tr>`
  },
  tc(content, tcPr) {
    return `<w:tc>${tcPr === undefined ? '' : `<w:tcPr>${tcPr}</w:tcPr>`}${content === '' ? '<w:p/>' : content}</w:tc>`
  },
  style(type, id, inner, isDefault) {
    return `<w:style w:type="${type}"${isDefault ? ' w:default="1"' : ''} w:styleId="${id}">${inner}</w:style>`
  },
}
