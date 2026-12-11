// @ts-check
// `pnpm release <version>`: publishes js-officeparser from the developer's machine (spec §13). Log in first with
// `npm login`; no npm token is created or stored. The steps, in order:
//
//   1. stop unless the working tree is clean, `main` is checked out and, after git fetch, in sync with its upstream,
//      the tag v<version> exists neither locally nor on the remote, every local tag is on the remote at the same
//      object (bumpp pushes every local tag with `git push --tags`), and npm has a logged-in user;
//   2. the checks of pnpm verify, one by one: lint, types, tests, build, package checks, size and the smoke tests.
//      Right after the build the script records a SHA-256 of dist/. The later checks run third-party code beside it
//      (the smoke tests run Jest and its dependencies), so after them dist/ must still match that hash and the
//      working tree must still be clean;
//   3. bumpp: writes the version to package.json, commits it as `release: v<version>`, tags it `v<version>` and pushes;
//   4. dist/ and the working tree checked once more, then npm publish --tag <distTag(version)>: npm asks for the 2FA
//      code, so this script runs interactively;
//   5. npm view js-officeparser@<version> version: the registry serves the new version.
//
// The version is given exactly (a release type such as `patch` is refused), because the dist-tag follows from it.
// Commands run without a shell, so this script runs on macOS and Linux.
import { spawnSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { readdirSync, readFileSync, readlinkSync } from 'node:fs'
import { join, relative, sep } from 'node:path'
import process from 'node:process'
import { setTimeout as sleep } from 'node:timers/promises'
import { fileURLToPath } from 'node:url'
import { distTag } from './dist-tag.mjs'

const ROOT = fileURLToPath(new URL('..', import.meta.url))
const NAME = 'js-officeparser'
/** The only branch releases are made from. */
const BRANCH = 'main'
/** How often, and how many seconds apart, step 5 asks the registry before it gives up. */
const VIEW_ATTEMPTS = 6
const VIEW_DELAY_S = 10

const USAGE = 'usage: pnpm release <version>   (for example: pnpm release 2.0.0-alpha.0)'
/** The checks of `pnpm verify` (package.json), in its order; the release runs them one by one. */
const CHECKS = ['lint', 'typecheck', 'test', 'build', 'check:pkg', 'size', 'smoke']
/** How many tag names a refusal lists. */
const MAX_LISTED = 10

/** @param {string[]} args */
async function main(args) {
  if (args.length !== 1) return usageError(args.length === 0 ? 'no version given' : 'give a single version')
  const version = String(args[0])
  let tag
  try {
    tag = distTag(version)
  } catch (err) {
    return usageError(err instanceof Error ? err.message : String(err))
  }
  if (version.includes('+')) return usageError('npm drops build metadata; give the version without the +… part')

  step(`1. preflight: ${NAME}@${version}, dist-tag ${tag}`)
  const status = capture('git', ['status', '--porcelain'])
  if (status.status !== 0) return fail('git status failed')
  if (status.stdout.trim() !== '') return fail(`the working tree is not clean:\n${status.stdout}`)
  const branch = capture('git', ['rev-parse', '--abbrev-ref', 'HEAD'])
  if (branch.status !== 0) return fail('git rev-parse failed')
  if (branch.stdout.trim() !== BRANCH)
    return fail(
      `releases are made from ${BRANCH}, but ${branch.stdout.trim()} is checked out; run git switch ${BRANCH}`,
    )
  const upstream = capture('git', ['rev-parse', '--abbrev-ref', '--symbolic-full-name', '@{u}'])
  if (upstream.status !== 0 || upstream.stdout.trim() === '')
    return fail(`${BRANCH} has no upstream branch, so bumpp could not push; set one with git push -u`)
  const remoteBranch = upstream.stdout.trim()
  if (!run('git', ['fetch'])) return fail('git fetch failed')
  const ahead = capture('git', ['rev-list', '--count', '@{u}..HEAD'])
  const behind = capture('git', ['rev-list', '--count', 'HEAD..@{u}'])
  if (ahead.status !== 0 || behind.status !== 0) return fail(`cannot compare ${BRANCH} with ${remoteBranch}`)
  if (ahead.stdout.trim() !== '0' || behind.stdout.trim() !== '0')
    return fail(
      `${BRANCH} is not in sync with ${remoteBranch}: ${ahead.stdout.trim()} commit(s) ahead, ` +
        `${behind.stdout.trim()} behind; push or pull first`,
    )
  const tagName = `v${version}`
  const tagRef = `refs/tags/${tagName}`
  // Each local tag with the object it names: the tag object of an annotated tag, as ls-remote lists it.
  const localTags = capture('git', ['for-each-ref', '--format=%(objectname) %(refname)', 'refs/tags'])
  if (localTags.status !== 0) return fail('git for-each-ref failed')
  const local = refs(localTags.stdout, ' ')
  if (local.has(tagRef)) return fail(`the tag ${tagName} already exists locally`)
  // Without a repository argument, ls-remote asks the remote of the branch's upstream, as git fetch does above.
  const remoteTags = capture('git', ['ls-remote', '--tags'])
  if (remoteTags.status !== 0) return fail('git ls-remote --tags failed')
  const remote = refs(remoteTags.stdout, '\t')
  if (remote.has(tagRef) || remote.has(`${tagRef}^{}`)) return fail(`the tag ${tagName} already exists on the remote`)
  const stray = [...local].filter(([ref, object]) => remote.get(ref) !== object).map(([ref]) => ref.slice(10))
  if (stray.length > 0)
    return fail(
      `local tags that are not on the remote as they are here: ${list(stray)}; bumpp pushes every local tag ` +
        '(git push --tags), so delete them (git tag -d <tag>) or push them first',
    )
  const user = capture('npm', ['whoami'])
  if (user.status !== 0) return fail('npm has no logged-in user; run npm login first')
  console.log(
    `working tree clean; ${BRANCH} in sync with ${remoteBranch}; ${tagName} is new; npm user ${user.stdout.trim()}`,
  )

  step(`2. the checks of pnpm verify: ${CHECKS.join(', ')}`)
  /** The hash of dist/ right after the build. */
  let built = ''
  for (const check of CHECKS) {
    if (!run('pnpm', [check])) return fail(`pnpm ${check} failed; nothing was released`)
    if (check !== 'build') continue
    try {
      built = hashDist()
    } catch (err) {
      return fail(`cannot read dist/ after pnpm build: ${err instanceof Error ? err.message : String(err)}`)
    }
    console.log(`dist/ sha256 ${built}`)
  }
  const checked = unchanged(built)
  if (checked !== undefined) return fail(`${checked}; nothing was released`)

  step(`3. bumpp ${version}: commit, tag v${version}, push`)
  const bump = ['exec', 'bumpp', version, '--commit', 'release: v%s', '--tag', 'v%s', '--push', '--yes']
  if (!run('pnpm', bump)) return fail('bumpp failed; check git log, git tag and the remote before trying again')

  step(`4. npm publish --tag ${tag}`)
  const bumped = unchanged(built)
  if (bumped !== undefined)
    return fail(
      `${bumped}. v${version} is already committed, tagged and pushed, but nothing was published; find what ` +
        `changed it, rebuild, check the build, then publish with: npm publish --tag ${tag}`,
    )
  if (!run('npm', ['publish', '--tag', tag]))
    return fail(
      `npm publish failed. v${version} is already committed, tagged and pushed; once the problem is fixed, ` +
        `publish it with: npm publish --tag ${tag}`,
    )

  step(`5. npm view ${NAME}@${version} version`)
  for (let attempt = 1; attempt <= VIEW_ATTEMPTS; attempt++) {
    const view = capture('npm', ['view', `${NAME}@${version}`, 'version'])
    if (view.status === 0 && view.stdout.trim() === version) {
      console.log(`${NAME}@${version} is published under the ${tag} tag`)
      return
    }
    if (attempt < VIEW_ATTEMPTS) {
      console.log(`the registry does not serve ${version} yet; asking again in ${VIEW_DELAY_S} s`)
      await sleep(VIEW_DELAY_S * 1000)
    }
  }
  fail(`npm publish succeeded, but the registry does not serve ${NAME}@${version} yet; check it with npm view later`)
}

/**
 * Why what npm publish packs is no longer what the checks saw, or undefined when it still is: dist/ must match `built`,
 * its hash right after the build, and no tracked file may have changed since the preflight found the tree clean.
 *
 * @param {string} built
 * @returns {string | undefined}
 */
function unchanged(built) {
  let now
  try {
    now = hashDist()
  } catch (err) {
    return `cannot read dist/: ${err instanceof Error ? err.message : String(err)}`
  }
  if (now !== built) return `dist/ changed after pnpm build (sha256 ${built} → ${now})`
  const status = capture('git', ['status', '--porcelain'])
  if (status.status !== 0) return 'git status failed'
  if (status.stdout.trim() !== '') return `the working tree changed while the checks ran:\n${status.stdout}`
  return undefined
}

/**
 * A SHA-256 of dist/: the path, kind and content of every entry, in path order, so a changed, added or removed file
 * changes it.
 *
 * @returns {string}
 */
function hashDist() {
  const dist = join(ROOT, 'dist')
  const hash = createHash('sha256')
  const entries = readdirSync(dist, { recursive: true, withFileTypes: true })
    .map((entry) => ({ entry, path: relative(dist, join(entry.parentPath, entry.name)).split(sep).join('/') }))
    .sort((a, b) => (a.path < b.path ? -1 : a.path > b.path ? 1 : 0))
  for (const { entry, path } of entries) {
    const full = join(dist, path)
    if (entry.isFile()) {
      const content = readFileSync(full)
      hash.update(`file ${path} ${content.length}\0`).update(content)
    } else if (entry.isDirectory()) hash.update(`dir ${path}\0`)
    else if (entry.isSymbolicLink()) hash.update(`link ${path} ${readlinkSync(full)}\0`)
    else hash.update(`other ${path}\0`)
  }
  return hash.digest('hex')
}

/**
 * The refs of `git for-each-ref` or `git ls-remote` output, each with the object it names.
 *
 * @param {string} output
 * @param {string} separator between the object name and the ref
 * @returns {Map<string, string>}
 */
function refs(output, separator) {
  const map = new Map()
  for (const line of output.split('\n')) {
    const at = line.indexOf(separator)
    if (at > 0) map.set(line.slice(at + 1).trim(), line.slice(0, at).trim())
  }
  return map
}

/**
 * @param {string[]} names
 * @returns {string}
 */
function list(names) {
  const more = names.length - MAX_LISTED
  return names.slice(0, MAX_LISTED).join(', ') + (more > 0 ? ` and ${more} more` : '')
}

/**
 * Runs a command with the terminal attached (it may prompt, as npm publish does for 2FA). True when it exits with 0.
 *
 * @param {string} command
 * @param {string[]} args
 * @returns {boolean}
 */
function run(command, args) {
  const r = spawnSync(command, args, { cwd: ROOT, stdio: 'inherit' })
  if (r.error) console.error(`release: cannot run ${command}: ${r.error.message}`)
  return r.status === 0
}

/**
 * Runs a command and returns its exit status and stdout; stderr goes to the terminal.
 *
 * @param {string} command
 * @param {string[]} args
 * @returns {{ status: number | null, stdout: string }}
 */
function capture(command, args) {
  const r = spawnSync(command, args, { cwd: ROOT, encoding: 'utf8', stdio: ['ignore', 'pipe', 'inherit'] })
  if (r.error) console.error(`release: cannot run ${command}: ${r.error.message}`)
  return { status: r.status, stdout: r.stdout ?? '' }
}

/** @param {string} title */
function step(title) {
  console.log(`\n── ${title}`)
}

/** @param {string} message */
function fail(message) {
  console.error(`release: ${message}`)
  process.exitCode = 1
}

/** @param {string} message */
function usageError(message) {
  console.error(`release: ${message}\n${USAGE}`)
  process.exitCode = 2
}

await main(process.argv.slice(2))
