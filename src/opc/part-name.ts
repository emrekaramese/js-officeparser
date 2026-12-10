import { normalizeZipName } from '../zip/archive'

/** Path separators of part names and targets: `\` is read as `/`, as in ZIP entry names (see normalizeZipName). */
const SEPARATORS = /[/\\]/

/**
 * Resolves a relationship target to a part name: no leading `/`, `/` separators, so that normalizeZipName leaves it
 * unchanged. A target written with a leading `/` (or `\`) is relative to the package root, any other to the folder
 * of `sourcePart` ('' is the package itself).
 *
 * The target as written is split on `/` and `\` first; then each segment's `%XX` escapes are decoded on their own as
 * UTF-8 (see `percentDecode`). A segment whose escapes are malformed or not valid UTF-8, or whose decoded form holds
 * a `/` or `\`, keeps its spelling as written: OPC forbids escaped separators in part names, so `%2F` and `%5C`
 * never separate segments and never make a target root-relative. The decoded segments are then resolved: `.` and
 * empty segments are dropped and `..` removes the segment before it, a `..` above the root being ignored. Never
 * throws: a target that names no part simply finds none when it is looked up.
 */
export function resolveTarget(sourcePart: string, target: string): string {
  return resolve(sourcePart, target, percentDecode)
}

/**
 * Resolves a target like resolveTarget but keeps every segment's `%XX` escapes as written, for packages that store
 * URI-escaped ZIP item names (`ppt/notes%201.xml`). Only `.` and `..` written as such are dot segments.
 */
export function resolveTargetUndecoded(sourcePart: string, target: string): string {
  return resolve(sourcePart, target, (segment) => segment)
}

function resolve(sourcePart: string, target: string, decode: (segment: string) => string): string {
  const source = normalizeZipName(sourcePart)
  const segments: string[] = []
  if (!SEPARATORS.test(target.charAt(0))) {
    // The source part is a part name already: the segments of its folder are not decoded again.
    for (const segment of source.split('/').slice(0, -1)) push(segments, segment)
  }
  for (const segment of target.split(SEPARATORS)) push(segments, decode(segment))
  return segments.join('/')
}

function push(segments: string[], segment: string): void {
  if (segment === '' || segment === '.') return
  if (segment === '..') segments.pop()
  else segments.push(segment)
}

/** The relationships part of `part`: `ppt/slides/_rels/slide1.xml.rels`, or `_rels/.rels` for the package (''). */
export function relsPartFor(part: string): string {
  const name = normalizeZipName(part)
  const slash = name.lastIndexOf('/')
  return `${name.slice(0, slash + 1)}_rels/${name.slice(slash + 1)}.rels`
}

/**
 * The canonical key of a part name: normalized as a ZIP entry name (see normalizeZipName) and lower-cased, since
 * part names are compared case-insensitively. It is the only key later code may use for part-name seen-sets and
 * de-duplication, so that two spellings of one part (`PPT\Slides\Slide1.XML`, `/ppt/slides/slide1.xml`) count once.
 */
export function partKey(name: string): string {
  return normalizeZipName(name).toLowerCase()
}

/**
 * Decodes the `%XX` escapes of one segment of a target, the bytes of consecutive escapes read as UTF-8. When an
 * escape is malformed (`%ZZ`, a cut `%A`), the bytes are not valid UTF-8, or the decoded segment holds a separator
 * (`%2F`, `%5C`), `segment` is returned unchanged.
 */
function percentDecode(segment: string): string {
  if (!segment.includes('%')) return segment
  let decoded: string
  try {
    decoded = decodeURIComponent(segment)
  } catch {
    // URIError: a malformed escape or invalid UTF-8.
    return segment
  }
  return SEPARATORS.test(decoded) ? segment : decoded
}
