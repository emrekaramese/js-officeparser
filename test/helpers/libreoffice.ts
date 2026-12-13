import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { onTestFinished } from 'vitest'
import { cfb, currentUser, fib } from './cfb.ts'
import { concat, enc } from './common.ts'

/** The fake soffice program that the process and converter tests run instead of LibreOffice. */
export const FAKE_SOFFICE: string = fileURLToPath(new URL('./fake-soffice.mjs', import.meta.url))

/** The line that tells the fake soffice what to do; the newline before it lets `^` match it after binary bytes. */
export function fakeLine(command: string): Uint8Array {
  return enc(`\nFAKE ${command}\n`)
}

/** A Word 97-2003 file (a plain FIB) whose WordDocument stream carries a FAKE line. */
export function fakeDoc(command: string): Uint8Array {
  return cfb({ WordDocument: concat(fib(false), fakeLine(command)) })
}

/** A plain PowerPoint 97-2003 file whose PowerPoint Document stream is a FAKE line. */
export function fakePpt(command: string): Uint8Array {
  return cfb({ 'PowerPoint Document': fakeLine(command), 'Current User': currentUser(0xe391c05f) })
}

/** Base64 of `bytes`, for the fake soffice's output arguments. */
export function b64(bytes: Uint8Array): string {
  return Buffer.from(bytes).toString('base64')
}

/** A new empty folder (its path has no spaces), removed when the current test finishes. */
export function scratchDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'jsop-test-'))
  onTestFinished(() => rmSync(dir, { recursive: true, force: true }))
  return dir
}

/** Whether a process with this pid exists; one we may not signal (EPERM) exists too. */
export function alive(pid: number): boolean {
  try {
    process.kill(pid, 0)
    return true
  } catch (e) {
    return (e as NodeJS.ErrnoException).code === 'EPERM'
  }
}

/** Resolves once `cond()` holds, checking every 50 ms; rejects after `ms`. An error thrown by `cond` rejects at once. */
export async function waitUntil(cond: () => boolean, ms = 5000): Promise<void> {
  const deadline = Date.now() + ms
  while (!cond()) {
    if (Date.now() >= deadline) throw new Error(`The condition did not hold within ${ms} ms`)
    await new Promise((resolve) => setTimeout(resolve, 50))
  }
}

/**
 * The two pids (the fake soffice's, then its child's) of a pidfile. Throws unless the file holds exactly two positive
 * integers, so that `readPids(p).every(…)` is never true by itself for a missing or empty file.
 */
export function readPids(file: string): number[] {
  const text = readFileSync(file, 'utf8')
  const m = /^\s*([1-9]\d*)\s+([1-9]\d*)\s*$/.exec(text)
  if (m === null) throw new Error(`${file} does not hold two pids: ${JSON.stringify(text)}`)
  return [Number(m[1]), Number(m[2])]
}

/** The highest number of `+` lines not yet closed by a `-` line: how many slow runs overlapped at most. */
export function maxOverlap(log: string): number {
  let open = 0
  let max = 0
  for (const line of log.split('\n')) {
    if (line === '+') max = Math.max(max, ++open)
    else if (line === '-') open--
  }
  return max
}
