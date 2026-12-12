import type { WarningKind } from '../../api/types'

// What a DrawingML graphic (`a:graphic/a:graphicData`) holds, by its `uri`. Shared by the formats whose drawings and
// graphic frames hold charts and OLE objects (PPTX slides, DOCX stories).

/** The last path segment of a URI: what follows its last '/'. */
export function lastSegment(uri: string | undefined): string | undefined {
  const s = uri?.trim()
  return s?.slice(s.lastIndexOf('/') + 1)
}

/**
 * The content a graphic holds that is reported as not extracted (UNSUPPORTED_CONTENT), by the last path segment of its
 * `a:graphicData@uri`; undefined for any other content.
 */
export function unsupportedKind(segment: string | undefined): WarningKind | undefined {
  switch (segment) {
    case 'chart':
    case 'chartex':
      return 'chart'
    case 'ole':
      return 'ole'
    default:
      return undefined
  }
}
