import type { Ctx } from '../../src/core/context.ts'
import { toSource } from '../../src/io/source.ts'
import { readZip, type ZipArchive } from '../../src/zip/archive.ts'
import { ctFor, ctx } from './common.ts'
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
const SLIDE_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
const SLIDE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'

/** One slide of a deck built by buildPptx. */
export interface SlideSpec {
  /** Shape elements written into the slide's `p:spTree`, after its group properties. */
  shapes: string
}

/** A deck for buildPptx. */
export interface PptxSpec {
  slides: SlideSpec[]
  /** Parts written instead of the generated part of the same name, or added after the generated parts. */
  extra?: Record<string, string | Uint8Array>
  /** Parts left out of the archive; their content type overrides and the relationships to them stay. */
  omit?: string[]
  /** Leaves `[Content_Types].xml` out of the archive. */
  omitContentTypes?: boolean
}

/** The XML of a slide whose shape tree holds `shapes`. */
function slideXml(shapes: string): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">` +
    '<p:cSld><p:spTree>' +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
    shapes +
    '</p:spTree></p:cSld>' +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>' +
    '</p:sld>'
  )
}

/**
 * Builds a .pptx in the layout PowerPoint writes: content types, package relationships, core and extended
 * properties, `ppt/presentation.xml` listing the slides in order, and one `ppt/slides/slideN.xml` per slide.
 */
export function buildPptx(spec: PptxSpec): Uint8Array {
  const numbers = spec.slides.map((_, i) => i + 1)
  // A prototype-less record, so that a part named `__proto__` becomes an entry like any other.
  const files: Record<string, string | Uint8Array> = Object.create(null)
  files['[Content_Types].xml'] =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/ppt/presentation.xml" ContentType="${PPTX_MAIN}"/>` +
    numbers.map((i) => `<Override PartName="/ppt/slides/slide${i}.xml" ContentType="${SLIDE_TYPE}"/>`).join('') +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    '</Types>'
  files['_rels/.rels'] = PKG_RELS
  files['docProps/core.xml'] = CORE('Deck', 'Tester')
  files['docProps/app.xml'] = APP(spec.slides.length)
  files['ppt/presentation.xml'] =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<p:presentation xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">` +
    `<p:sldIdLst>${numbers.map((i) => `<p:sldId id="${255 + i}" r:id="rId${i}"/>`).join('')}</p:sldIdLst>` +
    '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>' +
    '</p:presentation>'
  files['ppt/_rels/presentation.xml.rels'] =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    numbers.map((i) => `<Relationship Id="rId${i}" Type="${SLIDE_REL}" Target="slides/slide${i}.xml"/>`).join('') +
    '</Relationships>'
  spec.slides.forEach((slide, i) => {
    files[`ppt/slides/slide${i + 1}.xml`] = slideXml(slide.shapes)
  })
  if (spec.omitContentTypes) delete files['[Content_Types].xml']
  for (const name of spec.omit ?? []) delete files[name]
  const extra = spec.extra ?? {}
  for (const name of Object.keys(extra)) files[name] = extra[name] as string | Uint8Array
  return zip(files)
}
