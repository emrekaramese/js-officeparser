// @ts-check
// pnpm smoke:lockfiles: refreshes the committed package-lock.json of every smoke project (test/smoke/<project>) with
// one date, a week ago unless --before gives one, and checks that no lockfile holds js-officeparser itself: the smoke
// test installs the package from the tarball of each build.
//
//   node scripts/smoke-lockfiles.mjs [--before=YYYY-MM-DD]
//
// npm reaches the registry; the tests put a stand-in npm on PATH. SMOKE_LOCKFILES_NOW (YYYY-MM-DD) stands for today.
//
// Exit codes: 0 every lockfile refreshed, 1 npm failed or a lockfile holds the package, 2 a wrong call or nothing to do.
import { spawnSync } from 'node:child_process'
import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const ROOT = fileURLToPath(new URL('..', import.meta.url))
const USAGE = 'usage: node scripts/smoke-lockfiles.mjs [--before=YYYY-MM-DD]'
const DAY_MS = 86_400_000

/**
 * True for a calendar date written YYYY-MM-DD. A date that V8 rolls over (2026-02-30 is read as 2 March) is not one.
 *
 * @param {string} v
 * @returns {boolean}
 */
function isDate(v) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) return false
  const d = new Date(`${v}T00:00:00Z`)
  return !Number.isNaN(d.getTime()) && d.toISOString().slice(0, 10) === v
}

/**
 * The smoke projects: the folders of test/smoke that hold a package-lock.json, in name order.
 *
 * @returns {string[]}
 */
function projects() {
  const smoke = join(ROOT, 'test', 'smoke')
  if (!existsSync(smoke)) return []
  return readdirSync(smoke, { withFileTypes: true })
    .filter((e) => e.isDirectory() && existsSync(join(smoke, e.name, 'package-lock.json')))
    .map((e) => e.name)
    .sort()
}

/**
 * @param {string[]} args
 * @param {Readonly<Record<string, string | undefined>>} [env]
 * @param {(line: string) => void} [log]
 * @returns {number} the exit code
 */
export function main(args, env = process.env, log = (line) => console.log(line)) {
  const before = args[0]
  if (args.length > 1 || (before !== undefined && !before.startsWith('--before='))) {
    log(USAGE)
    return 2
  }

  let date
  if (before !== undefined) {
    date = before.slice('--before='.length)
    if (!isDate(date)) {
      log(`invalid --before date: ${date}`)
      return 2
    }
  } else {
    const now = env.SMOKE_LOCKFILES_NOW
    let today
    if (now !== undefined && now !== '') {
      if (!isDate(now)) {
        log(`invalid SMOKE_LOCKFILES_NOW date: ${now}`)
        return 2
      }
      today = now
    } else today = new Date().toISOString().slice(0, 10)
    date = new Date(Date.parse(`${today}T00:00:00Z`) - 7 * DAY_MS).toISOString().slice(0, 10)
  }

  const list = projects()
  if (list.length === 0) {
    log('test/smoke holds no project with a package-lock.json')
    return 2
  }

  const npmArgs = ['install', '--package-lock-only', '--ignore-scripts', `--before=${date}`]
  for (const p of list) {
    log(`test/smoke/${p}: npm ${npmArgs.join(' ')}`)
    const cwd = join(ROOT, 'test', 'smoke', p)
    const r = spawnSync('npm', npmArgs, { cwd, env, stdio: 'inherit' })
    if (r.error !== undefined) {
      log(`cannot run npm: ${r.error.message}`)
      return 2
    }
    if (r.status !== 0) {
      log(`npm failed in test/smoke/${p} (exit ${r.status ?? r.signal})`)
      return 1
    }
    const lock = JSON.parse(readFileSync(join(cwd, 'package-lock.json'), 'utf8'))
    if (Object.hasOwn(lock.packages ?? {}, 'node_modules/js-officeparser')) {
      log(`test/smoke/${p}/package-lock.json must not hold js-officeparser`)
      return 1
    }
  }
  log(`smoke lockfiles: ${list.length} projects refreshed with --before=${date}`)
  return 0
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = main(process.argv.slice(2))
