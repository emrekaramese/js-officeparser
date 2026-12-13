#!/usr/bin/env node
// A stand-in for LibreOffice's soffice in the process and converter tests. The input is the last argument; the first
// line of it (read as latin1) that matches /^FAKE (\S+)(.*)$/m says what to do, as the plan's protocol table lists.
// No line means `none`. It never calls process.exit(): it sets process.exitCode and lets the event loop end, so that
// what it wrote to stdout and stderr drains first (macOS pipes are asynchronous).
import { spawn } from 'node:child_process'
import {
  appendFileSync,
  closeSync,
  existsSync,
  openSync,
  readFileSync,
  renameSync,
  statSync,
  symlinkSync,
  writeFileSync,
  writeSync,
} from 'node:fs'
import { basename, dirname, extname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const argv = process.argv.slice(2)
const input = argv.at(-1)
const valueAfter = (name) => {
  const i = argv.indexOf(name)
  return i === -1 ? undefined : argv[i + 1]
}
const prefixed = (prefix) => argv.find((a) => a.startsWith(prefix))?.slice(prefix.length)

/** `<outdir>/<input name without its last extension>.<extension of --convert-to>`, or undefined. */
const output = (() => {
  const convertTo = valueAfter('--convert-to')
  const outDir = valueAfter('--outdir')
  if (convertTo === undefined || outDir === undefined || input === undefined) return undefined
  return join(outDir, `${basename(input, extname(input))}.${convertTo.split(':')[0]}`)
})()

/** The profile's registrymodifications.xcu when -env:UserInstallation is given ('' for a URL that is not a file URL). */
const profile = (() => {
  const url = prefixed('-env:UserInstallation=')
  if (url === undefined) return undefined
  try {
    return join(fileURLToPath(url), 'user', 'registrymodifications.xcu')
  } catch {
    return ''
  }
})()

const writeOutput = (b64) => {
  if (b64 !== undefined && output !== undefined) writeFileSync(output, Buffer.from(b64, 'base64'))
}

/** Writes `<own pid> <child pid>` whole: to a .tmp file first, then renamed into place. */
const writePids = (file, child) => {
  if (child.pid === undefined) throw new Error('fake soffice: the child process did not start')
  writeFileSync(`${file}.tmp`, `${process.pid} ${child.pid}\n`)
  renameSync(`${file}.tmp`, file)
}

const HANG = ['-e', 'setInterval(() => {}, 1000)']
const hangForever = () => setInterval(() => {}, 1000)

const commands = {
  ok(b64) {
    writeOutput(b64)
  },
  exit(n, b64) {
    process.stderr.write(`${'x'.repeat(5000)}TAIL`)
    writeOutput(b64)
    process.exitCode = Number(n)
  },
  crash(signal, b64) {
    writeOutput(b64)
    process.kill(process.pid, signal)
  },
  none() {},
  stall(ms) {
    setTimeout(() => {}, Number(ms))
  },
  big(n) {
    if (output === undefined) return
    const fd = openSync(output, 'w')
    const chunk = Buffer.alloc(1 << 20)
    for (let left = Number(n); left > 0; left -= chunk.length) writeSync(fd, chunk, 0, Math.min(left, chunk.length))
    closeSync(fd)
  },
  symlink() {
    if (output !== undefined) symlinkSync(input, output)
  },
  hang(pidfile) {
    // Same process group as this process: only a kill of the whole group stops it.
    writePids(pidfile, spawn(process.execPath, HANG))
    hangForever()
  },
  orphan(pidfile, b64) {
    const child = spawn(process.execPath, HANG, { stdio: 'ignore' })
    child.unref()
    writePids(pidfile, child)
    writeOutput(b64)
  },
  linger(pidfile, b64) {
    // Inherits stdout and stderr, so the parent's pipes stay open while it lives.
    const child = spawn(process.execPath, HANG, { stdio: 'inherit' })
    child.unref()
    writePids(pidfile, child)
    writeOutput(b64)
  },
  flood(n, b64) {
    const chunk = Buffer.alloc(Number(n), 0x79)
    let pending = 2
    const drained = () => {
      if (--pending === 0) writeOutput(b64)
    }
    process.stdout.write(chunk, drained)
    process.stderr.write(chunk, drained)
  },
  slow(ms, logfile, b64) {
    appendFileSync(logfile, '+\n')
    setTimeout(() => {
      appendFileSync(logfile, '-\n')
      writeOutput(b64)
    }, Number(ms))
  },
  args(recordfile, b64) {
    const record = {
      argv,
      env: process.env,
      xcu: profile === undefined ? null : readFileSync(profile, 'utf8'),
      inputMode: statSync(input).mode & 0o777,
      dirMode: statSync(dirname(dirname(input))).mode & 0o777,
    }
    writeFileSync(recordfile, JSON.stringify(record))
    writeOutput(b64)
  },
  filter(name, logfile, b64) {
    const value = prefixed('--infilter=')
    appendFileSync(logfile, `${value ?? ''}\n`)
    if (value === name.replaceAll('_', ' ')) writeOutput(b64)
  },
}

const main = () => {
  if (profile !== undefined && (profile === '' || !existsSync(profile))) {
    process.stderr.write('fake soffice: no profile\n')
    process.exitCode = 3
    return
  }
  let text = ''
  try {
    if (input !== undefined) text = readFileSync(input, 'latin1')
  } catch {
    // An unreadable input has no FAKE line: `none`.
  }
  const match = /^FAKE (\S+)(.*)$/m.exec(text)
  const name = match?.[1] ?? 'none'
  const args = (match?.[2] ?? '').trim().split(/\s+/).filter(Boolean)
  const command = Object.hasOwn(commands, name) ? commands[name] : undefined
  if (command === undefined) {
    process.stderr.write(`fake soffice: unknown command ${name}\n`)
    process.exitCode = 2
    return
  }
  command(...args)
}

main()
