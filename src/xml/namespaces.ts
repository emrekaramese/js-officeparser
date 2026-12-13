/**
 * The canonical keys of the namespaces the readers know. An element or attribute in one of these namespaces carries
 * the key as its `ns`, whichever URI (Transitional or Strict OOXML) and prefix the document used.
 */
export const NS = {
  p: 'p',
  a: 'a',
  r: 'r',
  dgm: 'dgm',
  dsp: 'dsp',
  c: 'c',
  w: 'w',
  x: 'x',
  xdr: 'xdr',
  a14: 'a14',
  mc: 'mc',
  ct: 'ct',
  pr: 'pr',
  cp: 'cp',
  dc: 'dc',
  dcterms: 'dcterms',
  ep: 'ep',
  manifest: 'manifest',
  m: 'm',
  xml: 'xml',
  w14: 'w14',
  wps: 'wps',
  wpg: 'wpg',
  v: 'v',
  o: 'o',
} as const

/** The namespace the `xml` prefix is always bound to (Namespaces in XML 1.0 §3). */
export const XML_NAMESPACE: string = 'http://www.w3.org/XML/1998/namespace'
/** The namespace of `xmlns` declarations, which no prefix may be bound to. */
export const XMLNS_NAMESPACE: string = 'http://www.w3.org/2000/xmlns/'

type NsKey = (typeof NS)[keyof typeof NS]

/** The URIs of each known namespace: Transitional first, then Strict where Strict has its own. */
const URIS: Readonly<Record<NsKey, readonly string[]>> = {
  p: ['http://schemas.openxmlformats.org/presentationml/2006/main', 'http://purl.oclc.org/ooxml/presentationml/main'],
  a: ['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main'],
  r: [
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'http://purl.oclc.org/ooxml/officeDocument/relationships',
  ],
  dgm: ['http://schemas.openxmlformats.org/drawingml/2006/diagram', 'http://purl.oclc.org/ooxml/drawingml/diagram'],
  dsp: ['http://schemas.microsoft.com/office/drawing/2008/diagram'],
  c: ['http://schemas.openxmlformats.org/drawingml/2006/chart', 'http://purl.oclc.org/ooxml/drawingml/chart'],
  w: [
    'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'http://purl.oclc.org/ooxml/wordprocessingml/main',
  ],
  x: ['http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main'],
  xdr: [
    'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
    'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing',
  ],
  // DrawingML 2010 (the a14:compatExt of a legacy form control's stand-in shape): known, so that mc:Ignorable never
  // skips it.
  a14: ['http://schemas.microsoft.com/office/drawing/2010/main'],
  mc: ['http://schemas.openxmlformats.org/markup-compatibility/2006'],
  ct: ['http://schemas.openxmlformats.org/package/2006/content-types'],
  pr: ['http://schemas.openxmlformats.org/package/2006/relationships'],
  cp: ['http://schemas.openxmlformats.org/package/2006/metadata/core-properties'],
  dc: ['http://purl.org/dc/elements/1.1/'],
  dcterms: ['http://purl.org/dc/terms/'],
  ep: [
    'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    'http://purl.oclc.org/ooxml/officeDocument/extendedProperties',
  ],
  manifest: ['urn:oasis:names:tc:opendocument:xmlns:manifest:1.0'],
  m: ['http://schemas.openxmlformats.org/officeDocument/2006/math', 'http://purl.oclc.org/ooxml/officeDocument/math'],
  xml: [XML_NAMESPACE],
  // Word 2010 (checkboxes, text boxes and groups of shapes) and VML: known, so that mc:Ignorable never skips them.
  w14: ['http://schemas.microsoft.com/office/word/2010/wordml'],
  wps: ['http://schemas.microsoft.com/office/word/2010/wordprocessingShape'],
  wpg: ['http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'],
  v: ['urn:schemas-microsoft-com:vml'],
  o: ['urn:schemas-microsoft-com:office:office'],
}

const KEY_BY_URI: ReadonlyMap<string, string> = new Map(
  Object.entries(URIS).flatMap(([key, uris]) => uris.map((uri) => [uri, key] as const)),
)
const KEYS: ReadonlySet<string> = new Set(Object.values(NS))

/** The canonical key of a namespace URI, or the URI itself when the namespace is not known. URIs match exactly. */
export function canonicalNs(uri: string): string {
  return KEY_BY_URI.get(uri) ?? uri
}

/** Whether `key` (a result of canonicalNs) names a namespace the readers know. */
export function isKnownNs(key: string): boolean {
  return KEYS.has(key)
}
