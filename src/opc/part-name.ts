/**
 * Resolves a relationship target to a part name: no leading `/`, `/` separators. A target written with a leading `/`
 * is relative to the package root, any other to the folder of `sourcePart` ('' is the package itself). `%XX` escapes
 * are decoded as UTF-8 first (see `percentDecode`); then `.` segments and empty segments are dropped and `..` removes
 * the segment before it, a `..` above the root being ignored. Never throws: a target that names no part simply finds
 * none when it is looked up.
 */
export function resolveTarget(sourcePart: string, target: string): string {
  const base = target.startsWith('/') ? '' : sourcePart.slice(0, sourcePart.lastIndexOf('/') + 1)
  const segments: string[] = []
  for (const segment of `${base}${percentDecode(target)}`.split('/')) {
    if (segment === '' || segment === '.') continue
    if (segment === '..') segments.pop()
    else segments.push(segment)
  }
  return segments.join('/')
}

/** The relationships part of `part`: `ppt/slides/_rels/slide1.xml.rels`, or `_rels/.rels` for the package (''). */
export function relsPartFor(part: string): string {
  const slash = part.lastIndexOf('/')
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`
}

/**
 * Decodes the `%XX` escapes of a part name or target, the bytes of consecutive escapes read as UTF-8. When an escape
 * is malformed (`%ZZ`, a cut `%A`) or the bytes are not valid UTF-8, `s` is returned unchanged.
 */
function percentDecode(s: string): string {
  if (!s.includes('%')) return s
  try {
    return decodeURIComponent(s)
  } catch {
    // URIError: a malformed escape or invalid UTF-8.
    return s
  }
}
