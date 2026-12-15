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
    /\bplanned\b|\bbeing added\b|\bcoming (soon|in)\b|\bnot available yet\b|\bin a (future|later) release\b|\broadmap\b/i
  for (const [name, , text] of pages()) {
    expect(text, name).not.toMatch(future)
    // No sentence dates itself by a version of this package: the changelog does that.
    expect(text, name).not.toMatch(/\b(?:in|since|from|until|as of) 2\.\d+(?:\.\d+)?\b/)
  }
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
