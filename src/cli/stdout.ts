import type { Writable } from 'node:stream'
import type { CliIo } from './run'

/** What the bin's stdout uses of the Node process: `process` itself, or a fake in tests. */
export interface StdoutProcess {
  readonly stdout: Writable
  readonly stderr: { write(s: string): unknown }
  exitCode?: number | string | null | undefined
}

/**
 * CliIo.stdout on `proc.stdout`. runCli waits on the promise it returns, so --json never runs more than a block ahead
 * of a slow reader.
 */
export function nodeStdout(proc: StdoutProcess): CliIo['stdout'] {
  const stream = proc.stdout
  // A pipe's reader may stop early (`| head`): the rest of the output is dropped quietly rather than crashing with a
  // stack trace. Any other failure to write the output is an I/O error, exit code 2.
  stream.on('error', (err: NodeJS.ErrnoException) => {
    if (err.code === 'EPIPE') return
    proc.stderr.write(`error: cannot write the output: ${err.message}\n`)
    proc.exitCode = 2
  })
  return (s) => (stream.write(s) ? undefined : drained(stream))
}

/**
 * Settles once `stream`, whose buffer is full, drains, closes or fails, whichever comes first. A closed or failed
 * stream never drains, and what is still written to it is dropped (see the 'error' handler above).
 */
function drained(stream: Writable): Promise<void> | undefined {
  if (stream.destroyed) return undefined
  return new Promise((resolve) => {
    const done = () => {
      stream.off('drain', done)
      stream.off('close', done)
      stream.off('error', done)
      resolve()
    }
    stream.on('drain', done)
    stream.on('close', done)
    stream.on('error', done)
  })
}
