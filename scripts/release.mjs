// @ts-check
// `pnpm release <version>`: publishes js-officeparser from the developer's machine (spec §13). Log in first with
// `npm login`; no npm token is created or stored. The steps, in order:
//
//   1. stop unless the working tree is clean and npm has a logged-in user;
//   2. pnpm verify: lint, types, tests, build, package checks, size and the smoke tests;
//   3. bumpp: writes the version to package.json, commits it as `release: v<version>`, tags it `v<version>` and pushes;
//   4. npm publish --tag <distTag(version)>: npm asks for the 2FA code, so this script runs interactively;
//   5. npm view js-officeparser@<version> version: the registry serves the new version.
//
// The version is given exactly (a release type such as `patch` is refused), because the dist-tag follows from it.
// Commands run without a shell, so this script runs on macOS and Linux.
import { spawnSync } from 'node:child_process'
import process from 'node:process'
import { setTimeout as sleep } from 'node:timers/promises'
import { fileURLToPath } from 'node:url'
import { distTag } from './dist-tag.mjs'

const ROOT = fileURLToPath(new URL('..', import.meta.url))
const NAME = 'js-officeparser'
/** How often, and how many seconds apart, step 5 asks the registry before it gives up. */
const VIEW_ATTEMPTS = 6
const VIEW_DELAY_S = 10

const USAGE = 'usage: pnpm release <version>   (for example: pnpm release 2.0.0-alpha.0)'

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
  const user = capture('npm', ['whoami'])
  if (user.status !== 0) return fail('npm has no logged-in user; run npm login first')
  console.log(`working tree clean; npm user ${user.stdout.trim()}`)

  step('2. pnpm verify')
  if (!run('pnpm', ['verify'])) return fail('pnpm verify failed; nothing was released')

  step(`3. bumpp ${version}: commit, tag v${version}, push`)
  const bump = ['exec', 'bumpp', version, '--commit', 'release: v%s', '--tag', 'v%s', '--push', '--yes']
  if (!run('pnpm', bump)) return fail('bumpp failed; check git log, git tag and the remote before trying again')

  step(`4. npm publish --tag ${tag}`)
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
