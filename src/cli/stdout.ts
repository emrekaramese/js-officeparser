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
 * of a slow reader, and stops at the false it returns once a write has failed.
 */
export function nodeStdout(proc: StdoutProcess): CliIo['stdout'] {
  const stream = proc.stdout
  let failed = false
  // The first failure ends the output, and only it is reported. Node never leaves process.stdout destroyed (its
  // _destroy undoes the destroy), so every later write would fail again and emit another 'error'.
  stream.on('error', (err: NodeJS.ErrnoException) => {
    if (failed) return
    failed = true
    // A pipe's reader may stop early (`| head`): the rest of the output is dropped quietly rather than crashing with a
    // stack trace. Any other failure to write the output is an I/O error, exit code 2.
    if (err.code === 'EPIPE') return
    proc.stderr.write(`error: cannot write the output: ${err.message}\n`)
    proc.exitCode = 2
  })
  const open = () => !failed && !stream.destroyed
  return (s): boolean | Promise<boolean> => {
    if (!open()) return false
    if (stream.write(s)) return true
    // Backed up, or the write failed: Node emits the 'error' of a failed write a tick later.
    return open() && drained(stream).then(open)
  }
}

/** Settles once `stream`, whose buffer is full, drains, closes or fails, whichever comes first. */
function drained(stream: Writable): Promise<void> {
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
