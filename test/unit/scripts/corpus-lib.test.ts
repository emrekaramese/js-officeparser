import { readFileSync } from 'node:fs'
import { extensionOf, isNative, percentile } from '../../../scripts/corpus-lib.mjs'

it('names a file by its lower-case extension', () => {
  expect(['a/b.DOCX', 'x.tar.gz', 'noext', '.hidden', 'dir.d/file'].map(extensionOf)).toEqual([
    'docx',
    'gz',
    '',
    '',
    '',
  ])
})
it('knows the files the root entry point reads natively, by extension or by what the result says', () => {
  expect([
    isNative({ file: 'a.xls' }),
    isNative({ file: 'a.XLSX' }),
    isNative({ file: 'a.bin', inputFormat: 'docx' }),
  ]).toEqual([false, true, true])
})
it('takes a percentile of an ascending list', () => {
  expect([0, 0.5, 0.95, 1].map((p) => percentile([1, 2, 3, 4, 5, 6, 7, 8, 9, 10], p))).toEqual([1, 5, 10, 10])
  expect(percentile([], 0.5)).toBe(0)
})
it('keeps the downloaded corpus and the reports out of git', () => {
  const ignored = readFileSync('.gitignore', 'utf8').split('\n')
  for (const line of ['test/corpus/files/', 'test/corpus/report*.json', 'test/corpus/compare.json'])
    expect(ignored).toContain(line)
})
