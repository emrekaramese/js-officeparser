import { readdirSync, readFileSync } from 'node:fs'
import fc from 'fast-check'
import { check, fuzzRuns, fuzzSeed, HANG_MS, LAST_INPUT, record, within } from '../../fuzz/_check.ts'
import { minimalDocx } from '../../helpers/common.ts'

/** A call that keeps the event loop busy for `ms`: it never yields, as a synchronous parser loop does. */
const busy = (ms: number) => async (): Promise<string> => {
  const end = performance.now() + ms
  let spins = 0
  while (performance.now() < end) spins += 1
  return spins > 0 ? 'done' : 'done at once'
}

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
it('within fails a call that kept the event loop busy past the limit, which the timeout of fast-check cannot see', async () => {
  await expect(within(20, 'extract', busy(80))).rejects.toThrow(
    /^extract took \d+ ms, over the 20 ms limit: a run that long is a hang$/,
  )
  expect(await within(2000, 'extract', busy(5))).toBe('done')
  // The same busy run passes a property whose timeout is 20 ms: the timer cannot fire while the loop is busy.
  await fc.assert(
    fc.asyncProperty(fc.constant(0), async () => {
      await busy(80)()
    }),
    { numRuns: 2, timeout: 20 },
  )
})
it('check records the input before it reads it', async () => {
  const bytes = minimalDocx()
  expect((await check(bytes)).status).not.toBe('error')
  expect([...readFileSync(LAST_INPUT)]).toEqual([...bytes])
  expect(HANG_MS).toBe(2000)
})
it('record keeps the input of the run in progress, in .tmp/fuzz', () => {
  record(Uint8Array.of(1, 2, 3))
  record(Uint8Array.of(9))
  expect([...readFileSync(LAST_INPUT)]).toEqual([9])
  expect(LAST_INPUT.replaceAll('\\', '/')).toMatch(new RegExp(`/\\.tmp/fuzz/last-input-${process.pid}\\.bin$`))
})
it('fuzzSeed fixes the seed of the short run and frees it for the long one', () => {
  expect(fuzzSeed({}, 7)).toEqual({ seed: 7 })
  expect(fuzzSeed({ JS_OFFICEPARSER_FUZZ_RUNS: '' }, 7)).toEqual({ seed: 7 })
  expect(fuzzSeed({ JS_OFFICEPARSER_FUZZ_RUNS: '20000' }, 7)).toEqual({})
})
