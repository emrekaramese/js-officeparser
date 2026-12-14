#!/usr/bin/env node
import { constants, createReadStream } from 'node:fs'
import { access, stat } from 'node:fs/promises'
import { locateSoffice } from './cli/locate'
import { packageVersion } from './cli/package-version'
import { readBounded } from './cli/read-bounded'
import { type CliIo, runCli } from './cli/run'
import { nodeStdout } from './cli/stdout'
import { findLibreOffice } from './libreoffice'

// The bin entry point: runCli with the Node process streams and files. No top-level await, and the exit code is set
// rather than forced with process.exit, so pending stdout writes still reach a pipe.

/** Whether `path` is a regular file this process may execute; never throws. */
async function isExecutable(path: string): Promise<boolean> {
  try {
    if (!(await stat(path)).isFile()) return false
    await access(path, constants.X_OK)
    return true
  } catch {
    return false
  }
}

const io: CliIo = {
  stdout: nodeStdout(process),
  stderr: (s) => {
    process.stderr.write(s)
  },
  readFile: (path) => readBounded(createReadStream(path)),
  readStdin: () => readBounded(process.stdin),
  // This file is dist/cli.js once built: package.json is one level up, in the repository and in the packed tarball.
  readVersion: () => packageVersion(import.meta.url),
  locateLibreOffice: (path) =>
    path === undefined ? findLibreOffice() : locateSoffice(path, process.env, process.platform, { isExecutable }),
}

// A failing stderr has nowhere to report to.
process.stderr.on('error', () => {})

// --libreoffice: on POSIX soffice runs in its own process group, which a terminal's Ctrl-C never reaches. Without a
// handler only node would die, and soffice would keep running with its temporary folder left behind. So with that
// option SIGINT and SIGTERM abort the run instead: the converter kills the process tree and removes the folder, then
// the event loop empties and node exits by itself with the code a shell reports for the signal. Each handler runs
// once: a second Ctrl-C falls back to Node's default. Without the option, a signal behaves as it always did.
const argv = process.argv.slice(2)
const controller = new AbortController()
const STOP_CODES = { SIGINT: 130, SIGTERM: 143 } as const
let stopCode: number | undefined
const handlers: Array<[NodeJS.Signals, () => void]> = []
if (argv.some((arg) => arg === '--libreoffice' || arg.startsWith('--libreoffice='))) {
  for (const name of ['SIGINT', 'SIGTERM'] as const) {
    const onSignal = (): void => {
      stopCode ??= STOP_CODES[name]
      controller.abort(new Error(`interrupted by ${name}`))
      // A read of stdin (input "-") would otherwise wait for input that may never come.
      process.stdin.destroy()
    }
    handlers.push([name, onSignal])
    process.once(name, onSignal)
  }
}
/** Once runCli has settled, a signal behaves as it does without the option. */
const removeHandlers = (): void => {
  for (const [name, onSignal] of handlers) process.off(name, onSignal)
}

runCli(argv, io, { signal: controller.signal }).then(
  (code) => {
    removeHandlers()
    // A failed stdout write may have set exit code 2 already.
    process.exitCode ??= stopCode ?? code
  },
  (err) => {
    removeHandlers()
    process.stderr.write(`error: ${String(err)}\n`)
    process.exitCode = 2
  },
)
