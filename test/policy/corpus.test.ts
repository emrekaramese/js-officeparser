// The committed corpus records agree with each other; the corpus itself is not needed.
import { readFileSync } from 'node:fs'
import { type Expectation, invalidExpectation, needsExpectation } from '../../scripts/corpus-gate.mjs'

const read = (name: string) => JSON.parse(readFileSync(`test/corpus/${name}`, 'utf8'))
const manifest = read('poi.manifest.json')
const expectations: Record<string, Expectation> = read('expectations.json')
const baseline: { commit: string; outcomes: Record<string, string> } = read('baseline.json')
const paths: string[] = manifest.files.map((f: [string, number, string]) => f[0])

it('the manifest pins 1,685 files of one commit, sorted, each with its size and SHA-256', () => {
  expect([manifest.schema, manifest.name, manifest.license, manifest.root]).toEqual([
    1,
    'poi',
    'Apache-2.0',
    'test-data',
  ])
  expect(manifest.commit).toBe('46c1b0d9fd573eb1cd2358c43242a9fbac405edc')
  expect(manifest.archive).toBe(`https://codeload.github.com/apache/poi/tar.gz/${manifest.commit}`)
  expect(manifest.treeDigest).toBe('6d65ea320a5d8beefa3080a903f94386efcba2738d733d9b076c626a12f77d59')
  expect([paths.length, manifest.totalBytes]).toEqual([1685, 204_645_686])
  expect(paths).toEqual([...new Set(paths)].sort((a, b) => (a < b ? -1 : a > b ? 1 : 0)))
  let total = 0
  for (const [path, bytes, hash] of manifest.files as Array<[string, number, string]>) {
    expect(path).not.toMatch(/^\/|(^|\/)\.\.(\/|$)|\\/)
    expect([Number.isInteger(bytes) && bytes >= 0, /^[0-9a-f]{64}$/.test(hash)], path).toEqual([true, true])
    total += bytes
  }
  expect(total).toBe(manifest.totalBytes)
})
it('the baseline records one outcome for every file of the manifest, at its commit', () => {
  expect(baseline.commit).toBe(manifest.commit)
  expect(Object.keys(baseline.outcomes)).toEqual(paths)
})
it('every expectation is valid and is the outcome the baseline records for its file', () => {
  for (const [file, x] of Object.entries(expectations)) {
    expect(invalidExpectation(x), file).toBeUndefined()
    expect(baseline.outcomes[file], file).toBe(x.outcome)
  }
})
it('the baseline holds no fatal outcome, and no error on a natively read file, without an expectation', () => {
  for (const [file, outcome] of Object.entries(baseline.outcomes))
    if (needsExpectation({ file, outcome })) expect(Object.hasOwn(expectations, file), `${file}: ${outcome}`).toBe(true)
})
