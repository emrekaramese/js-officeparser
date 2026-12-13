// The only place that starts a process: soffice, with an argument array and no shell, in its own process group.
import { type ChildProcess, spawn } from 'node:child_process'
import { startFailed } from './messages'

/** How many characters from the end of stderr a run keeps (LibreOfficeError's cause). */
export const STDERR_TAIL_CHARS = 2048

// How long to wait, after the process exited (or was killed), for its pipes to close before the result is given anyway.
const CLOSE_WAIT_MS = 2000

export interface SofficeRun {
  /** The exit code; null when a signal stopped the process. */
  code: number | null
  signal: NodeJS.Signals | null
  /** True when timeoutMs passed and the process tree was killed. */
  timedOut: boolean
  /** The last STDERR_TAIL_CHARS characters of stderr. */
  stderrTail: string
}

export interface RunSofficeOptions {
  path: string
  /** One element per argument, passed verbatim. */
  args: readonly string[]
  env: Readonly<Record<string, string>>
  cwd: string
  timeoutMs: number
  signal: AbortSignal | undefined
}

const ignore = (): void => {}

/**
 * Runs soffice to the end and kills its whole process tree afterwards, so nothing it started stays behind. Resolves
 * with the exit status (`timedOut` when timeoutMs passed); rejects with signal.reason on abort, or when the program
 * cannot be started.
 */
export function runSoffice(o: RunSofficeOptions): Promise<SofficeRun> {
  const { signal } = o
  if (signal?.aborted) return Promise.reject(signal.reason)
  // Read once: the spawn options, killTree and the exit handler all follow this one value.
  const platform = process.platform
  return new Promise<SofficeRun>((resolve, reject) => {
    let child: ChildProcess
    try {
      child = spawn(o.path, o.args, {
        cwd: o.cwd,
        env: o.env,
        shell: false,
        // A new process group on POSIX, so that killTree reaches everything soffice starts.
        detached: platform !== 'win32',
        windowsHide: true,
        stdio: ['ignore', 'pipe', 'pipe'],
      })
    } catch (cause) {
      reject(new Error(startFailed(o.path), { cause }))
      return
    }

    let stderrTail = ''
    let code: number | null = null
    let exitSignal: NodeJS.Signals | null = null
    let exited = false
    let timedOut = false
    let aborted = false
    let settled = false
    let wait: ReturnType<typeof setTimeout> | undefined

    const finish = (error?: Error): void => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      clearTimeout(wait)
      signal?.removeEventListener('abort', onAbort)
      if (error !== undefined) reject(error)
      else if (aborted) reject(signal?.reason)
      else resolve({ code, signal: exitSignal, timedOut, stderrTail })
    }
    const killChildTree = (): void => {
      if (child.pid !== undefined) killTree(child.pid, platform)
    }
    // Gives up on the pipes: a process outside the group may hold them open for as long as it lives.
    const abandonPipes = (): void => {
      child.stdout?.destroy()
      child.stderr?.destroy()
      finish()
    }
    const waitThenAbandon = (): void => {
      clearTimeout(wait)
      wait = setTimeout(abandonPipes, CLOSE_WAIT_MS)
    }
    // Timeout or abort: kill the tree, then wait (bounded) for 'exit'; its handler waits for 'close'. After 'exit' there
    // is nothing more to kill: the exit handler already did what is safe, and the pid may no longer be the child's.
    const stop = (): void => {
      if (exited) return
      killChildTree()
      waitThenAbandon()
    }
    const onTimeout = (): void => {
      timedOut = true
      stop()
    }
    const onAbort = (): void => {
      aborted = true
      stop()
    }

    const timer = setTimeout(onTimeout, o.timeoutMs)
    signal?.addEventListener('abort', onAbort, { once: true })

    child.stdout?.on('error', ignore).resume()
    child.stderr?.on('error', ignore).setEncoding('utf8')
    child.stderr?.on('data', (chunk: string) => {
      stderrTail = (stderrTail + chunk).slice(-STDERR_TAIL_CHARS)
    })

    child.once('error', (cause) => {
      if (!exited) killChildTree()
      child.stdout?.destroy()
      child.stderr?.destroy()
      finish(new Error(startFailed(o.path), { cause }))
    })
    child.once('exit', (exitCode, sig) => {
      exited = true
      code = exitCode
      exitSignal = sig
      clearTimeout(timer)
      // POSIX: whatever soffice left running in its group dies now, including a process that holds the pipes: 'close'
      // waits for every holder, so waiting for it alone could time out a conversion whose output is already written.
      // The group id stays reserved while any member lives, so the signal cannot reach an unrelated process.
      // Windows: Node closes the process handle before 'exit', so the pid is no longer ours and may already belong to
      // another process, whose whole tree taskkill /T would kill. Leftovers after a clean exit are a known gap there
      // (Node exposes no Job Objects); the bounded wait for 'close' below still keeps them from holding the result.
      if (platform !== 'win32') killChildTree()
      waitThenAbandon()
    })
    child.once('close', () => finish())
  })
}

/**
 * Kills `pid` and every process under it: its process group on POSIX (the child leads one), `taskkill /T /F` on
 * Windows. Errors are swallowed; ESRCH just means nothing is left.
 */
export function killTree(pid: number, platform: string): void {
  try {
    if (platform === 'win32') {
      spawn('taskkill', ['/PID', String(pid), '/T', '/F'], { shell: false, windowsHide: true, stdio: 'ignore' }).on(
        'error',
        ignore,
      )
    } else {
      process.kill(-pid, 'SIGKILL')
    }
  } catch {
    // ESRCH (the group is gone) or EPERM: nothing more to do.
  }
}
