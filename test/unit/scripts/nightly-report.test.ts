// test/unit/scripts/nightly-report.test.ts
import { bodyOf, type Gh, main, TITLE } from '../../../scripts/nightly-report.mjs'

const RUN = 'https://github.example/o/r/actions/runs/1'
const LIST = ['issue', 'list', '--state', 'open', '--search', 'Nightly fuzz failed in:title', '--json', 'number,title']
/** A stand-in for gh: answers the list call with `answer`, fails the call whose second word is `fail`. */
function fake(
  answer: string,
  fail?: string,
): { calls: string[][]; lines: string[]; run: Gh; log: (line: string) => void } {
  const calls: string[][] = []
  const lines: string[] = []
  const run: Gh = (args) => {
    calls.push(args)
    return { status: args[1] === fail ? 1 : 0, stdout: args[1] === 'list' ? answer : '' }
  }
  return { calls, lines, run, log: (line) => lines.push(line) }
}

it('opens an issue when none is open', () => {
  const f = fake('[]')
  expect(main({ RUN_URL: RUN }, f.run, f.log)).toBe(0)
  expect(f.calls).toEqual([LIST, ['issue', 'create', '--title', 'Nightly fuzz failed', '--body', bodyOf(RUN)]])
  expect(f.lines).toEqual(['opened an issue'])
})
it('comments on the open issue with exactly that title', () => {
  const f = fake('[{"number":9,"title":"Nightly fuzz failed again"},{"number":7,"title":"Nightly fuzz failed"}]')
  expect(main({ RUN_URL: RUN }, f.run, f.log)).toBe(0)
  expect(f.calls).toEqual([LIST, ['issue', 'comment', '7', '--body', bodyOf(RUN)]])
  expect(f.lines).toEqual(['commented on #7'])
})
it('says which step failed, and calls nothing without a run to point to', () => {
  let f = fake('[]', 'list')
  expect([main({ RUN_URL: RUN }, f.run, f.log), f.lines]).toEqual([1, ['gh issue list failed']])
  f = fake('[]', 'create')
  expect([main({ RUN_URL: RUN }, f.run, f.log), f.lines]).toEqual([1, ['gh issue create failed']])
  f = fake('[{"number":7,"title":"Nightly fuzz failed"}]', 'comment')
  expect([main({ RUN_URL: RUN }, f.run, f.log), f.lines]).toEqual([1, ['gh issue comment failed']])
  f = fake('[]')
  expect([main({}, f.run, f.log), f.calls, f.lines]).toEqual([2, [], ['RUN_URL is not set']])
})
it('points to the run and names what its artifact holds', () => {
  expect(TITLE).toBe('Nightly fuzz failed')
  expect(bodyOf(RUN).split('\n')).toHaveLength(5)
  expect(bodyOf(RUN).startsWith(`The nightly fuzz run failed: ${RUN}\n\n`)).toBe(true)
  for (const word of ['nightly-fuzz', 'junit.xml', 'last-input-<pid>.bin']) expect(bodyOf(RUN)).toContain(word)
})
