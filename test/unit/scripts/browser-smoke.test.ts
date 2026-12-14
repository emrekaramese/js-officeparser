// test/unit/scripts/browser-smoke.test.ts
// scripts/browser-smoke.mjs with stand-in browsers (shell scripts): no browser is started.
import { chmodSync, mkdirSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { CHROME_PATHS, findChrome, main, pageHtml, serve } from '../../../scripts/browser-smoke.mjs'

it('takes the browser from JS_OFFICEPARSER_CHROME, else from the usual places', () => {
  expect(findChrome({ JS_OFFICEPARSER_CHROME: '/opt/my chrome' }, () => false)).toBe('/opt/my chrome')
  expect(findChrome({ JS_OFFICEPARSER_CHROME: '' }, (p) => p === '/usr/bin/chromium')).toBe('/usr/bin/chromium')
  expect(findChrome({}, (p) => p === CHROME_PATHS[1] || p === CHROME_PATHS[3])).toBe('/usr/bin/google-chrome-stable')
  expect(findChrome({}, () => false)).toBeUndefined()
})
it('writes the fixture names into the page as data', () => {
  const page = pageHtml(['a.docx', 'ö "q".pptx'])
  expect(page.startsWith('<!doctype html>')).toBe(true)
  expect(page).toContain('const names = ["a.docx","ö \\"q\\".pptx"]')
  expect(page).toContain("await import('/dist/index.js')")
})

describe.skipIf(process.platform === 'win32')('server and command', () => {
  let tmp: string
  let root: string
  /** An executable shell script in the scratch folder. */
  const stand = (name: string, body: string): string => {
    const path = join(tmp, name)
    writeFileSync(path, `#!/bin/sh\n${body}\n`)
    chmodSync(path, 0o755)
    return path
  }
  /** A stand-in browser that posts `result` to the page's address (its last argument), then stays open. */
  const reports = (name: string, result: object): string =>
    stand(
      name,
      `for last; do :; done\nexec "${process.execPath}" -e 'fetch(process.argv[1] + "result", { method: "POST", body: process.argv[2] }).then(() => setTimeout(() => {}, 5000))' "$last" '${JSON.stringify(result)}'`,
    )
  const run = async (...args: string[]): Promise<[number, string[]]> => {
    const lines: string[] = []
    return [await main(['--root', root, ...args], { PATH: process.env.PATH }, (line) => lines.push(line)), lines]
  }
  beforeAll(() => {
    tmp = mkdtempSync(join(tmpdir(), 'js-officeparser-browser-test-'))
    root = join(tmp, 'repo')
    for (const d of ['dist', 'test/fixtures/real', 'test/e2e/__snapshots__'])
      mkdirSync(join(root, d), { recursive: true })
    writeFileSync(join(root, 'dist/index.js'), 'export const x = 1\n')
    writeFileSync(join(root, 'test/fixtures/real/a b.docx'), 'bytes')
    writeFileSync(join(root, 'test/e2e/__snapshots__/a b.docx.json'), '{"status":"ok"}')
    writeFileSync(join(root, 'test/e2e/__snapshots__/MANIFEST.json'), '{}')
    writeFileSync(join(root, 'secret.txt'), 'outside the three folders')
  })
  afterAll(() => rmSync(tmp, { recursive: true, force: true }))

  it('serves the page and the three folders on 127.0.0.1, nothing else, and takes the result', async () => {
    const s = await serve(root)
    try {
      expect(s.url).toMatch(/^http:\/\/127\.0\.0\.1:\d+\/$/)
      const get = async (path: string): Promise<[number, string | null, string]> => {
        const r = await fetch(new URL(path, s.url))
        return [r.status, r.headers.get('content-type'), await r.text()]
      }
      const [status, type, html] = await get('/')
      expect([status, type, html.includes('const names = ["a b.docx"]')]).toEqual([
        200,
        'text/html; charset=utf-8',
        true,
      ])
      expect(await get('/dist/index.js')).toEqual([200, 'text/javascript; charset=utf-8', 'export const x = 1\n'])
      expect(await get('/fixtures/a%20b.docx')).toEqual([200, 'application/octet-stream', 'bytes'])
      expect(await get('/snapshots/a%20b.docx.json')).toEqual([200, 'application/json', '{"status":"ok"}'])
      for (const path of [
        '/secret.txt',
        '/dist/%2e%2e/secret.txt',
        '/fixtures/..%2F..%2F..%2Fsecret.txt',
        '/dist/',
        '/dist/missing.js',
        '/fixtures/%E0%A4%A',
      ])
        expect((await get(path))[0], path).toBe(404)
      const posted = { ok: true, files: 1, failures: [], userAgent: 'x' }
      expect((await fetch(new URL('/result', s.url), { method: 'POST', body: JSON.stringify(posted) })).status).toBe(
        204,
      )
      expect(await s.result).toEqual(posted)
    } finally {
      s.close()
    }
  })
  it('passes when the page reports that every result matches, and fails with what the page names', {
    timeout: 60_000,
  }, async () => {
    const good = reports('good', {
      ok: true,
      files: 1,
      failures: [],
      userAgent: 'Mozilla/5.0 HeadlessChrome/159.0.0.0 Safari/537.36',
    })
    expect(await run('--chrome', good)).toEqual([
      0,
      ['browser smoke: 1 files in HeadlessChrome/159.0.0.0, all results match their snapshots'],
    ])
    const bad = reports('bad', { ok: false, files: 1, failures: ['a b.docx (Blob)'], userAgent: 'Chrome/1.2' })
    expect(await run('--chrome', bad)).toEqual([1, ['browser smoke: FAILED in Chrome/1.2:\na b.docx (Blob)']])
  })
  it('fails within the time limit when the browser never reports', { timeout: 60_000 }, async () => {
    expect(await run('--chrome', stand('exits', 'exit 3'))).toEqual([
      1,
      ['browser smoke: FAILED: the browser exited (code 3) before the page reported'],
    ])
    expect(await run('--chrome', stand('sleeps', 'sleep 30'), '--timeout-ms', '300')).toEqual([
      1,
      ['browser smoke: FAILED: no result within 300 ms'],
    ])
    const [code, lines] = await run('--chrome', join(tmp, 'missing'))
    expect(code).toBe(1)
    expect(lines[0]).toMatch(/^browser smoke: FAILED: cannot start .*missing: /)
    expect(
      readdirSync(tmpdir()).filter(
        (f) => f.startsWith('js-officeparser-browser-') && !f.startsWith('js-officeparser-browser-test-'),
      ),
    ).toEqual([])
  })
  it('exits 2 on a wrong call', async () => {
    expect(await run('--bogus')).toEqual([
      2,
      ['usage: node scripts/browser-smoke.mjs [--chrome <path>] [--timeout-ms <n>] [--root <dir>]'],
    ])
  })
})
