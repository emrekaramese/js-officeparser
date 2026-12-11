#!/usr/bin/env node
import { createReadStream } from 'node:fs'
import { type CliIo, runCli } from './cli/run'
import { DEFAULT_LIMITS } from './index'

// The bin entry point: runCli with the Node process streams and files. No top-level await, and the exit code is set
// rather than forced with process.exit, so pending stdout writes still reach a pipe.

/**
 * Reads `stream` to its end, but stops one chunk past maxInputBytes: extract rejects a larger input with
 * LIMIT_EXCEEDED, so a huge file or an endless pipe is never held whole in memory.
 */
async function readBounded(stream: AsyncIterable<Uint8Array>): Promise<Uint8Array> {
  const chunks: Uint8Array[] = []
  let size = 0
  for await (const chunk of stream) {
    chunks.push(chunk)
    size += chunk.length
    if (size > DEFAULT_LIMITS.maxInputBytes) break
  }
  return Buffer.concat(chunks)
}

const io: CliIo = {
  stdout: (s) => {
    process.stdout.write(s)
  },
  stderr: (s) => {
    process.stderr.write(s)
  },
  readFile: (path) => readBounded(createReadStream(path)),
  readStdin: () => readBounded(process.stdin),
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
