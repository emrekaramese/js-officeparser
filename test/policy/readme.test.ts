// Invariants of the README and of docs/. What a page shows is checked by running it (docs.test.ts), not by pinning
// its sentences.
import { existsSync, readdirSync, readFileSync } from 'node:fs'

const DOCS = new URL('../../docs/', import.meta.url)
const README = readFileSync(new URL('../../README.md', import.meta.url), 'utf8')
const pkg = JSON.parse(readFileSync(new URL('../../package.json', import.meta.url), 'utf8'))
const pages = (): Array<[name: string, dir: URL, text: string]> => [
  ['README.md', new URL('../../', import.meta.url), README],
  ...readdirSync(DOCS)
    .filter((f) => f.endsWith('.md'))
    .map((f): [string, URL, string] => [`docs/${f}`, DOCS, readFileSync(new URL(f, DOCS), 'utf8')]),
]

it('the README and the docs speak in the present tense and promise no release', () => {
  const future =
    /\bplanned\b|\bbeing added\b|\bcoming (soon|in)\b|\bnot available yet\b|\bin a (future|later) release\b|\broadmap\b|\bwill\b|\bsoon\b|\bnot yet\b|\bupcoming\b|\bnext release\b/i
  // A version of this package (2.x.y or 3.x.y, not part of a longer number such as LibreOffice's 26.2.7.3), or a
  // sentence dated by one.
  const version = /(?<![\w.])[23]\.\d+\.\d+(?!\w|\.\d)|\b(?:in|since|from|until|as of|before|after) v?[23]\.\d+\b/i
  for (const [name, , text] of pages()) {
    expect(text, name).not.toMatch(future)
    // No sentence dates itself by a version of this package: the changelog does that.
    expect(text, name).not.toMatch(version)
  }
  // The patterns themselves: what they catch, and the version numbers of other software they let through.
  for (const said of [
    'XLS files will be read natively.',
    'Not yet supported: XLS.',
    'Since 2.6.0, tables use tabs.',
    'Added in version 2.6.0.',
    'until 3.0',
  ])
    expect(future.test(said) || version.test(said), said).toBe(true)
  for (const said of ['LibreOffice 26.2.7.3', 'Word 2.0 files', 'Node.js 22.12 or later', 'officeparser 8.9.0'])
    expect(future.test(said) || version.test(said), said).toBe(false)
})

it('every #anchor of a link names a heading of the page it points to', () => {
  // GitHub's anchor for a heading: lower case, without punctuation, a hyphen for each space.
  const slug = (heading: string): string =>
    heading
      .trim()
      .toLowerCase()
      .replace(/[^\p{L}\p{N}\s_-]/gu, '')
      .replace(/\s/g, '-')
  const anchors = (text: string): Set<string> =>
    new Set([...text.replace(/^```[\s\S]*?^```$/gm, '').matchAll(/^#{1,6} (.+)$/gm)].map((m) => slug(m[1] ?? '')))
  let checked = 0
  for (const [name, dir, text] of pages()) {
    for (const [, link = '', anchor = ''] of text.matchAll(/\]\((?!https?:|mailto:)([^)#\s]*)#([^)\s]+)\)/g)) {
      const target = link === '' ? text : readFileSync(new URL(link, dir), 'utf8')
      expect(anchors(target).has(anchor), `${name} → ${link}#${anchor}`).toBe(true)
      checked++
    }
  }
  expect(checked).toBeGreaterThan(0)
  expect(slug('Runtimes without DecompressionStream: `inflateRaw`')).toBe(
    'runtimes-without-decompressionstream-inflateraw',
  )
})

it('links only to files the package ships', () => {
  expect(pkg.files).toEqual(expect.arrayContaining(['dist', 'docs', 'CHANGELOG.md', 'SECURITY.md']))
  for (const [name, dir, text] of pages()) {
    for (const [, link = ''] of text.matchAll(/\]\((?!https?:|#|mailto:)([^)#\s]+)(?:#[^)]*)?\)/g)) {
      const target = new URL(link, dir)
      expect(existsSync(target), `${name} → ${link}`).toBe(true)
      const path = target.pathname.slice(new URL('../../', import.meta.url).pathname.length)
      const shipped =
        ['README.md', 'LICENSE', 'package.json'].includes(path) ||
        (pkg.files as string[]).some((f) => path === f || path.startsWith(`${f}/`))
      expect(shipped, `${name} → ${link}`).toBe(true)
    }
  }
})
