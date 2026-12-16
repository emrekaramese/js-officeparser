// node min.mjs <deck.pptx>; prints `smoke ok`
// The minified single file of the packed package must load alone: it is copied to an empty folder and imported there.
import assert from 'node:assert/strict'
import { copyFileSync, mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import process from 'node:process'
import { pathToFileURL } from 'node:url'

const dir = mkdtempSync(join(tmpdir(), 'jsop-min-'))
try {
  const file = join(dir, 'js-officeparser.min.mjs')
  copyFileSync(new URL('./node_modules/js-officeparser/dist/js-officeparser.min.js', import.meta.url), file)
  const { detectFormat, EXTRACTOR_VERSION, extract } = await import(pathToFileURL(file).href)
  const deck = readFileSync(process.argv[2])
  const result = await extract(deck)
  assert.deepEqual({ status: result.status, text: result.text }, { status: 'ok', text: 'Merhaba' })
  assert.equal(await detectFormat(deck), 'pptx')
  assert.equal(EXTRACTOR_VERSION, 4)
  console.log('smoke ok')
} finally {
  rmSync(dir, { recursive: true, force: true })
}
