#!/usr/bin/env node
import { createReadStream } from 'node:fs'
import { packageVersion } from './cli/package-version'
import { readBounded } from './cli/read-bounded'
import { type CliIo, runCli } from './cli/run'

// The bin entry point: runCli with the Node process streams and files. No top-level await, and the exit code is set
// rather than forced with process.exit, so pending stdout writes still reach a pipe.

const io: CliIo = {
  stdout: (s) => {
    process.stdout.write(s)
  },
  stderr: (s) => {
    process.stderr.write(s)
  },
  readFile: (path) => readBounded(createReadStream(path)),
  readStdin: () => readBounded(process.stdin),
  // This file is dist/cli.js once built: package.json is one level up, in the repository and in the packed tarball.
  readVersion: () => packageVersion(import.meta.url),
}

// A pipe's reader may stop early (`| head`): the rest of the output is dropped quietly rather than crashing with a
// stack trace. Any other failure to write the output is an I/O error, exit code 2.
process.stdout.on('error', (err: NodeJS.ErrnoException) => {
  if (err.code === 'EPIPE') return
  process.stderr.write(`error: cannot write the output: ${err.message}\n`)
  process.exitCode = 2
})
// A failing stderr has nowhere to report to.
process.stderr.on('error', () => {})

runCli(process.argv.slice(2), io).then(
  (code) => {
    // A failed stdout write may have set exit code 2 already.
    process.exitCode ??= code
  },
  (err) => {
    process.stderr.write(`error: ${String(err)}\n`)
    process.exitCode = 2
  },
)
