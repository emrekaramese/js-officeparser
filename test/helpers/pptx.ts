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

const PPTX_MAIN = 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'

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
