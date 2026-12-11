// Smoke test of the packed package as an ES module, run by scripts/smoke.mjs with Node, Bun and Deno.
// Usage: node smoke.mjs <deck.pptx>, the one-slide "Merhaba" deck scripts/smoke.mjs writes. Prints `smoke ok`.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import process from 'node:process'
import { detectFormat, EXTRACTOR_VERSION, extract } from 'js-officeparser'
import { extract as extractPptx } from 'js-officeparser/pptx'

const file = process.argv[2]
assert.ok(file, 'usage: smoke.mjs <deck.pptx>')
const bytes = readFileSync(file)

const root = await extract(bytes)
assert.deepEqual({ status: root.status, text: root.text }, { status: 'ok', text: 'Merhaba' })
const pptx = await extractPptx(bytes)
assert.deepEqual({ status: pptx.status, text: pptx.text }, { status: 'ok', text: 'Merhaba' })
assert.equal(EXTRACTOR_VERSION, 1)
assert.equal(await detectFormat(bytes), 'pptx')

console.log('smoke ok')
