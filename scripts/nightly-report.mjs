// @ts-check
// Reports a failed nightly fuzz run (.github/workflows/nightly.yml): opens an issue titled TITLE, or comments on the
// open one with exactly that title, pointing to the run and to what its artifact holds. Uses the gh command of the
// runner image, with GH_TOKEN and GH_REPO from the workflow.
//
//   node scripts/nightly-report.mjs        RUN_URL: the address of the failed run
//
// Exit codes: 0 reported, 1 a gh call failed, 2 RUN_URL is not set.
import { spawnSync } from 'node:child_process'
import { pathToFileURL } from 'node:url'

export const TITLE = 'Nightly fuzz failed'

/**
 * The text of the issue or the comment: the run, and what its artifact `nightly-fuzz` holds.
 *
 * @param {string} runUrl
 * @returns {string}
 */
export function bodyOf(runUrl) {
  return [
    `The nightly fuzz run failed: ${runUrl}`,
    '',
    'The artifact `nightly-fuzz` of that run holds `junit.xml` (the failing property with the seed, the path and the',
    'counterexample fast-check printed) and, when the run hung or the process died, the input it was on',
    '(`last-input-<pid>.bin`).',
  ].join('\n')
}

/** @typedef {(args: string[]) => { status: number | null, stdout: string }} Gh */

/** @type {Gh} */
function gh(args) {
  const r = spawnSync('gh', args, { encoding: 'utf8', stdio: ['ignore', 'pipe', 'inherit'] })
  return { status: r.status, stdout: r.stdout ?? '' }
}

/**
 * The number of the open issue whose title is exactly TITLE, from the JSON gh issue list prints.
 *
 * @param {string} json
 * @returns {number | undefined}
 */
function openIssue(json) {
  /** @type {unknown} */
  const list = JSON.parse(json)
  if (!Array.isArray(list)) return undefined
  for (const item of list)
    if (item !== null && typeof item === 'object' && item.title === TITLE && Number.isInteger(item.number))
      return item.number
  return undefined
}

/**
 * @param {Readonly<Record<string, string | undefined>>} [env]
 * @param {Gh} [run]
 * @param {(line: string) => void} [log]
 * @returns {number} the exit code
 */
export function main(env = process.env, run = gh, log = (line) => console.log(line)) {
  const runUrl = env.RUN_URL
  if (runUrl === undefined || runUrl === '') {
    log('RUN_URL is not set')
    return 2
  }
  const list = run(['issue', 'list', '--state', 'open', '--search', `${TITLE} in:title`, '--json', 'number,title'])
  /** @type {number | undefined} */
  let number
  try {
    if (list.status !== 0) throw new Error('gh issue list failed')
    number = openIssue(list.stdout)
  } catch {
    log('gh issue list failed')
    return 1
  }
  const body = bodyOf(runUrl)
  if (number !== undefined) {
    if (run(['issue', 'comment', String(number), '--body', body]).status !== 0) {
      log('gh issue comment failed')
      return 1
    }
    log(`commented on #${number}`)
    return 0
  }
  if (run(['issue', 'create', '--title', TITLE, '--body', body]).status !== 0) {
    log('gh issue create failed')
    return 1
  }
  log('opened an issue')
  return 0
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = main(process.env)
