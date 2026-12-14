// @ts-check
// pnpm smoke:browser: runs the built ES module (dist/) in headless Chrome. A local server on 127.0.0.1 serves a page,
// dist/, the real-file fixtures and their snapshots; the page reads every fixture that has a snapshot from a
// Uint8Array, a Blob and a ReadableStream, and once more with EDGE_LIMITS, and posts what differs to /result. No
// browser driver is used.
//
//   node scripts/browser-smoke.mjs [--chrome <path>] [--timeout-ms <n>] [--root <dir>]
//
// The browser is --chrome, else JS_OFFICEPARSER_CHROME, else the first of CHROME_PATHS that exists. With CI=true it
// runs without its sandbox: CI images give an unprivileged process no user namespace.
//
// Exit codes: 0 every result matches, 1 a result differs or the browser never reports, 2 a wrong call or no build.
import { spawn } from 'node:child_process'
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync } from 'node:fs'
import { createServer } from 'node:http'
import { tmpdir } from 'node:os'
import { extname, join, resolve, sep } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

export const CHROME_ENV = 'JS_OFFICEPARSER_CHROME'
/** @type {readonly string[]} */
export const CHROME_PATHS = Object.freeze([
  '/usr/bin/google-chrome',
  '/usr/bin/google-chrome-stable',
  '/usr/bin/chromium',
  '/usr/bin/chromium-browser',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
])

const USAGE = 'usage: node scripts/browser-smoke.mjs [--chrome <path>] [--timeout-ms <n>] [--root <dir>]'
const TIMEOUT_MS = 120_000
/** How long a browser that exited may still have a report on its way. */
const AFTER_EXIT_MS = 1000
const SNAPSHOTS = 'test/e2e/__snapshots__'

/** @typedef {{ ok: boolean, files: number, failures: string[], userAgent: string }} PageResult */

/**
 * The browser to start: JS_OFFICEPARSER_CHROME when set (whether or not it exists), else the first of CHROME_PATHS
 * that exists.
 *
 * @param {Readonly<Record<string, string | undefined>>} env
 * @param {(path: string) => boolean} exists
 * @returns {string | undefined}
 */
export function findChrome(env, exists) {
  const given = env[CHROME_ENV]
  if (given !== undefined && given !== '') return given
  return CHROME_PATHS.find((p) => exists(p))
}

/**
 * The page: it reads each named fixture and posts a PageResult to /result.
 *
 * @param {readonly string[]} names
 * @returns {string}
 */
export function pageHtml(names) {
  return `<!doctype html><meta charset="utf-8"><title>js-officeparser browser smoke</title><script type="module">
const report = (body) => fetch('/result', { method: 'POST', body: JSON.stringify(body) })
try {
  const { extract, EDGE_LIMITS } = await import('/dist/index.js')
  const names = ${JSON.stringify(names)}
  const shape = (r) => JSON.stringify({ status: r.status, text: r.text, blocks: r.blocks, warnings: r.warnings, hidden: r.hidden }, null, 2)
  const failures = []
  for (const name of names) {
    const bytes = new Uint8Array(await (await fetch('/fixtures/' + encodeURIComponent(name))).arrayBuffer())
    const want = await (await fetch('/snapshots/' + encodeURIComponent(name) + '.json')).text()
    const inputs = { Uint8Array: () => bytes, Blob: () => new Blob([bytes]), ReadableStream: () => new Blob([bytes]).stream() }
    for (const [kind, make] of Object.entries(inputs)) if (shape(await extract(make())) !== want) failures.push(name + ' (' + kind + ')')
    const edge = await extract(bytes, { limits: EDGE_LIMITS, signal: AbortSignal.timeout(30000) })
    if (shape(edge) !== want) failures.push(name + ' (EDGE_LIMITS)')
  }
  await report({ ok: failures.length === 0, files: names.length, failures, userAgent: navigator.userAgent })
} catch (e) {
  await report({ ok: false, files: 0, failures: [String((e && e.stack) || e)], userAgent: navigator.userAgent })
}
</script>`
}

/** @param {string} a @param {string} b @returns {number} */
const byCodeUnit = (a, b) => (a < b ? -1 : a > b ? 1 : 0)

/** @type {ReadonlyMap<string, string>} */
const TYPES = new Map([
  ['.js', 'text/javascript; charset=utf-8'],
  ['.json', 'application/json'],
])

/**
 * The file a request path names inside `base`, or undefined when it is not a file there: a path that leaves the
 * folder once resolved, a folder, a missing file or a broken percent-encoding.
 *
 * @param {string} base
 * @param {string} rest the request path after the folder's prefix, still percent-encoded
 * @returns {string | undefined}
 */
function fileIn(base, rest) {
  let name
  try {
    name = decodeURIComponent(rest)
  } catch {
    return undefined
  }
  const path = resolve(base, name)
  if (!path.startsWith(base + sep)) return undefined
  try {
    return statSync(path).isFile() ? path : undefined
  } catch {
    return undefined
  }
}

/**
 * A server on 127.0.0.1, on a free port, for the page, dist/, the fixtures and the snapshots of `root`. `result`
 * settles with the first report the page posts.
 *
 * @param {string} root
 * @returns {Promise<{ url: string, result: Promise<PageResult>, close(): void }>}
 */
export function serve(root) {
  const folders = new Map([
    ['/dist/', resolve(root, 'dist')],
    ['/fixtures/', resolve(root, 'test/fixtures/real')],
    ['/snapshots/', resolve(root, SNAPSHOTS)],
  ])
  const names = readdirSync(join(root, SNAPSHOTS))
    .filter((f) => f.endsWith('.json') && f !== 'MANIFEST.json')
    .map((f) => f.slice(0, -'.json'.length))
    .sort(byCodeUnit)
  const page = pageHtml(names)
  /** @type {(r: PageResult) => void} */
  let settle = () => {}
  /** @type {Promise<PageResult>} */
  const result = new Promise((r) => {
    settle = r
  })

  const server = createServer((req, res) => {
    const path = (req.url ?? '/').split('?')[0] ?? '/'
    /** @param {number} status @param {Record<string, string>} [headers] @param {string | Buffer} [body] */
    const send = (status, headers = {}, body = '') => {
      res.writeHead(status, { 'cache-control': 'no-store', ...headers })
      res.end(body)
    }
    if (req.method === 'POST' && path === '/result') {
      /** @type {Buffer[]} */
      const chunks = []
      req.on('data', (c) => chunks.push(c))
      req.on('end', () => {
        send(204)
        const text = Buffer.concat(chunks).toString('utf8')
        try {
          settle(JSON.parse(text))
        } catch {
          settle({ ok: false, files: 0, failures: [`the page posted no JSON: ${text.slice(0, 200)}`], userAgent: '' })
        }
      })
      return
    }
    if (req.method !== 'GET') return send(404)
    if (path === '/') return send(200, { 'content-type': 'text/html; charset=utf-8' }, page)
    for (const [prefix, base] of folders) {
      if (!path.startsWith(prefix)) continue
      const file = fileIn(base, path.slice(prefix.length))
      if (file === undefined) return send(404)
      const type = TYPES.get(extname(file)) ?? 'application/octet-stream'
      return send(200, { 'content-type': type }, readFileSync(file))
    }
    return send(404)
  })

  return new Promise((ready, fail) => {
    server.once('error', fail)
    server.listen(0, '127.0.0.1', () => {
      const address = server.address()
      const port = typeof address === 'object' && address !== null ? address.port : 0
      ready({
        url: `http://127.0.0.1:${port}/`,
        result,
        close() {
          server.closeAllConnections()
          server.close()
        },
      })
    })
  })
}

/**
 * @param {string[]} args
 * @returns {{ chrome?: string, timeoutMs: number, root?: string } | undefined}
 */
function parse(args) {
  /** @type {{ chrome?: string, timeoutMs?: number, root?: string }} */
  const o = {}
  for (let i = 0; i < args.length; i++) {
    const arg = args[i]
    const value = args[i + 1]
    if (value === undefined) return undefined
    if (arg === '--chrome' && o.chrome === undefined) o.chrome = value
    else if (arg === '--root' && o.root === undefined) o.root = value
    else if (arg === '--timeout-ms' && o.timeoutMs === undefined && /^[1-9]\d*$/.test(value)) {
      o.timeoutMs = Number(value)
      if (!Number.isSafeInteger(o.timeoutMs)) return undefined
    } else return undefined
    i++
  }
  return { ...o, timeoutMs: o.timeoutMs ?? TIMEOUT_MS }
}

/**
 * The browser in a user agent: HeadlessChrome/<version> or Chrome/<version>, else the whole string.
 *
 * @param {string} userAgent
 * @returns {string}
 */
const browserOf = (userAgent) => userAgent.match(/(?:Headless)?Chrome\/[\d.]+/)?.[0] ?? userAgent

/**
 * @param {string[]} args
 * @param {Readonly<Record<string, string | undefined>>} [env]
 * @param {(line: string) => void} [log]
 * @returns {Promise<number>} the exit code
 */
export async function main(args, env = process.env, log = (line) => console.log(line)) {
  const o = parse(args)
  if (o === undefined) {
    log(USAGE)
    return 2
  }
  const root = o.root === undefined ? fileURLToPath(new URL('..', import.meta.url)) : resolve(o.root)
  if (!existsSync(join(root, 'dist', 'index.js'))) {
    log('dist/index.js is missing; run pnpm build first')
    return 2
  }
  const chrome = o.chrome ?? findChrome(env, existsSync)
  if (chrome === undefined) {
    log('browser smoke: FAILED: no Chrome found; set JS_OFFICEPARSER_CHROME to its path')
    return 1
  }

  const dir = mkdtempSync(join(tmpdir(), 'js-officeparser-browser-'))
  /** @type {Awaited<ReturnType<typeof serve>> | undefined} */
  let server
  /** @type {import('node:child_process').ChildProcess | undefined} */
  let child
  /** @type {Promise<void>} */
  let exited = Promise.resolve()
  /** @type {NodeJS.Timeout[]} */
  const timers = []
  try {
    const s = await serve(root)
    server = s
    const flags = [
      '--headless=new',
      '--no-first-run',
      '--no-default-browser-check',
      '--disable-background-networking',
      '--disable-component-update',
      '--disable-sync',
      '--disable-extensions',
      '--disable-gpu',
      `--user-data-dir=${join(dir, 'profile')}`,
      ...(env.CI === 'true' ? ['--no-sandbox'] : []),
      s.url,
    ]
    /** @type {{ page: PageResult } | { reason: string }} */
    const outcome = await new Promise((settle) => {
      s.result.then((page) => settle({ page }))
      timers.push(setTimeout(() => settle({ reason: `no result within ${o.timeoutMs} ms` }), o.timeoutMs))
      const c = spawn(chrome, flags, { detached: true, stdio: 'ignore', env: { ...env, TMPDIR: dir } })
      child = c
      exited = new Promise((done) => c.once('close', () => done()))
      c.once('error', (error) => settle({ reason: `cannot start ${chrome}: ${error.message}` }))
      c.once('exit', (code) => {
        timers.push(
          setTimeout(
            () => settle({ reason: `the browser exited (code ${code}) before the page reported` }),
            AFTER_EXIT_MS,
          ),
        )
      })
    })

    if ('reason' in outcome) {
      log(`browser smoke: FAILED: ${outcome.reason}`)
      return 1
    }
    const { page } = outcome
    const browser = browserOf(String(page.userAgent))
    if (page.ok) {
      log(`browser smoke: ${page.files} files in ${browser}, all results match their snapshots`)
      return 0
    }
    log([`browser smoke: FAILED in ${browser}:`, ...page.failures].join('\n'))
    return 1
  } finally {
    for (const t of timers) clearTimeout(t)
    if (child?.pid !== undefined) {
      try {
        process.kill(-child.pid, 'SIGKILL') // the browser and every process it started
      } catch {
        // the group is gone already
      }
      // Wait until the browser has gone, so that nothing writes into the folder while it is removed.
      /** @type {NodeJS.Timeout | undefined} */
      let wait
      await Promise.race([exited, new Promise((done) => (wait = setTimeout(done, 5000)))])
      clearTimeout(wait)
    }
    server?.close()
    rmSync(dir, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 })
  }
}

if (process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href)
  process.exitCode = await main(process.argv.slice(2))
