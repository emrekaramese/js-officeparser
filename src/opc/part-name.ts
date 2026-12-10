import { normalizeZipName } from '../zip/archive'

/** Path separators of part names and targets: `\` is read as `/`, as in ZIP entry names (see normalizeZipName). */
const SEPARATORS = /[/\\]/

/**
 * Resolves a relationship target to a part name: no leading `/`, `/` separators, so that normalizeZipName leaves it
 * unchanged. A target written with a leading `/` (or `\`) is relative to the package root, any other to the folder
 * of `sourcePart` ('' is the package itself); an escaped separator (`%2F`, `%5C`) never makes a target root-relative.
 * `%XX` escapes are decoded as UTF-8 first (see `percentDecode`); then `\` and `/` both separate segments, `.`
 * segments and empty segments are dropped and `..` removes the segment before it, a `..` above the root being
 * ignored. Never throws: a target that names no part simply finds none when it is looked up.
 */
export function resolveTarget(sourcePart: string, target: string): string {
  const source = normalizeZipName(sourcePart)
  const base = SEPARATORS.test(target.charAt(0)) ? '' : source.slice(0, source.lastIndexOf('/') + 1)
  const segments: string[] = []
  for (const segment of `${base}${percentDecode(target)}`.split(SEPARATORS)) {
    if (segment === '' || segment === '.') continue
    if (segment === '..') segments.pop()
    else segments.push(segment)
  }
  return segments.join('/')
}

/** The relationships part of `part`: `ppt/slides/_rels/slide1.xml.rels`, or `_rels/.rels` for the package (''). */
export function relsPartFor(part: string): string {
  const name = normalizeZipName(part)
  const slash = name.lastIndexOf('/')
  return `${name.slice(0, slash + 1)}_rels/${name.slice(slash + 1)}.rels`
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
