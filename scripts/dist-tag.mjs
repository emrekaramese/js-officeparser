// @ts-check
// The npm dist-tag a release is published under (spec §13). npm 11+ no longer moves `latest` to a prerelease by
// itself, so `pnpm release` always passes the tag explicitly.

/** A semver 2.0.0 version (semver.org's regular expression): major, minor, patch, then the optional prerelease. */
const SEMVER =
  /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-((?:0|[1-9]\d*|\d*[a-zA-Z-][0-9a-zA-Z-]*)(?:\.(?:0|[1-9]\d*|\d*[a-zA-Z-][0-9a-zA-Z-]*))*))?(?:\+[0-9a-zA-Z-]+(?:\.[0-9a-zA-Z-]+)*)?$/

/** The first stable 2.x release: the prereleases leading up to it go out as `latest`. */
const FIRST_STABLE = [2, 0, 0]

/**
 * The dist-tag for `version`:
 * - a release (no prerelease part) → `latest`;
 * - a prerelease of 2.0.0 or earlier (the 2.0.0 cycle, while no stable 2.x exists) → `latest`;
 * - a prerelease of any later version → `next`, so it never replaces the stable release users get by default.
 *
 * Build metadata plays no part. Throws an Error when `version` is not an exact semver version (a release type such
 * as `patch` included): the tag must follow from the version that is published.
 *
 * @param {string} version
 * @returns {'latest' | 'next'}
 */
export function distTag(version) {
  const match = SEMVER.exec(version)
  if (match === null) throw new Error(`Not a semver version: ${JSON.stringify(version)}`)
  const [, major, minor, patch, prerelease] = match
  if (prerelease === undefined) return 'latest'
  return compare([Number(major), Number(minor), Number(patch)], FIRST_STABLE) <= 0 ? 'latest' : 'next'
}

/**
 * Compares two [major, minor, patch] triples: negative, zero or positive like a sort comparator.
 *
 * @param {number[]} a
 * @param {number[]} b
 * @returns {number}
 */
function compare(a, b) {
  for (let i = 0; i < 3; i++) {
    const d = (a[i] ?? 0) - (b[i] ?? 0)
    if (d !== 0) return d
  }
  return 0
}
