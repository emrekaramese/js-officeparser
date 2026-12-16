#!/usr/bin/env node
import { constants, createReadStream } from 'node:fs'
import { access, stat } from 'node:fs/promises'
import { locateSoffice } from './cli/locate'
import { crashLine } from './cli/messages'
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
  readFile: (path, maxBytes) => readBounded(createReadStream(path), maxBytes),
  readStdin: (maxBytes) => readBounded(process.stdin, maxBytes),
  // This file is dist/cli.js once built: package.json is one level up, in the repository and in the packed tarball.
  readVersion: () => packageVersion(import.meta.url),
  locateLibreOffice: (path) =>
    path === undefined ? findLibreOffice() : locateSoffice(path, process.env, process.platform, { isExecutable }),
}

// A failing stderr has nowhere to report to.
process.stderr.on('error', () => {})

// --libreoffice: on POSIX soffice runs in its own process group, which a terminal's Ctrl-C never reaches. Without a
// handler only node would die, and soffice would keep running with its temporary folder left behind. So with that
// option SIGINT, SIGTERM and SIGHUP (a closed terminal) abort the run instead: the converter kills the process tree and
// removes the folder. Once that is done the event loop is empty ('beforeExit'), and node raises the same signal again
// to die by it, as it does without the option: a shell tells a death by SIGINT from an exit, and bash ends a loop on
// Ctrl-C only when the child died of SIGINT. Where a signal cannot be raised (win32) the exit code is the one a shell
// reports for it. Each handler runs once, and all are removed once runCli settles: another signal then gets Node's
// default.
const argv = process.argv.slice(2)
const controller = new AbortController()
const STOP_CODES = { SIGHUP: 129, SIGINT: 130, SIGTERM: 143 } as const
let stopped: keyof typeof STOP_CODES | undefined
const handlers: Array<[NodeJS.Signals, () => void]> = []
const removeHandlers = (): void => {
  for (const [name, onSignal] of handlers) process.off(name, onSignal)
}
if (argv.some((arg) => arg === '--libreoffice' || arg.startsWith('--libreoffice='))) {
  for (const name of ['SIGHUP', 'SIGINT', 'SIGTERM'] as const) {
    const onSignal = (): void => {
      if (stopped === undefined) {
        stopped = name
        process.once('beforeExit', () => {
          // With no listener left, the signal takes its default action and ends the process.
          removeHandlers()
          if (process.platform !== 'win32') process.kill(process.pid, name)
        })
      }
      controller.abort(new Error(`interrupted by ${name}`))
      // A read of stdin (input "-") would otherwise wait for input that may never come.
      process.stdin.destroy()
    }
    handlers.push([name, onSignal])
    process.once(name, onSignal)
  }
}

runCli(argv, io, { signal: controller.signal }).then(
  (code) => {
    removeHandlers()
    // A failed stdout write may have set exit code 2 already.
    process.exitCode ??= stopped === undefined ? code : STOP_CODES[stopped]
  },
  (err) => {
    removeHandlers()
    process.stderr.write(crashLine(err))
    process.exitCode = 2
  },
)
