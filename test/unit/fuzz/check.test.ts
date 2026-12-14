import { readdirSync, readFileSync } from 'node:fs'
import { fuzzRuns } from '../../fuzz/_check.ts'

it('runs 300 times by default and JS_OFFICEPARSER_FUZZ_RUNS times when set', () => {
  expect(fuzzRuns({})).toBe(300)
  expect(fuzzRuns({ JS_OFFICEPARSER_FUZZ_RUNS: '' })).toBe(300)
  expect(fuzzRuns({ JS_OFFICEPARSER_FUZZ_RUNS: '20000' })).toBe(20000)
})
it.each(['0', '-1', 'abc', '1.5', '1e3'])('rejects JS_OFFICEPARSER_FUZZ_RUNS=%s', (v) => {
  expect(() => fuzzRuns({ JS_OFFICEPARSER_FUZZ_RUNS: v })).toThrow(
    `JS_OFFICEPARSER_FUZZ_RUNS must be a positive integer, got "${v}"`,
  )
})
it('every property in test/fuzz passes FUZZ, so the nightly run reaches all of them', () => {
  for (const f of readdirSync('test/fuzz').filter((n) => n.endsWith('.fuzz.test.ts'))) {
    const code = readFileSync(`test/fuzz/${f}`, 'utf8').replace(/^import .*$/gm, '')
    // Uses of FUZZ itself, not reads of its members (FUZZ.timeout).
    expect(code.match(/\bFUZZ\b(?!\.)/g)?.length ?? 0, f).toBe(code.match(/\bfc\.assert\(/g)?.length ?? 0)
  }
})
