#!/usr/bin/env node
import { createReadStream } from 'node:fs'
import { packageVersion } from './cli/package-version'
import { readBounded } from './cli/read-bounded'
import { type CliIo, runCli } from './cli/run'
import { nodeStdout } from './cli/stdout'

// The bin entry point: runCli with the Node process streams and files. No top-level await, and the exit code is set
// rather than forced with process.exit, so pending stdout writes still reach a pipe.

const io: CliIo = {
  stdout: nodeStdout(process),
  stderr: (s) => {
    process.stderr.write(s)
  },
  readFile: (path) => readBounded(createReadStream(path)),
  readStdin: () => readBounded(process.stdin),
  // This file is dist/cli.js once built: package.json is one level up, in the repository and in the packed tarball.
  readVersion: () => packageVersion(import.meta.url),
}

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
