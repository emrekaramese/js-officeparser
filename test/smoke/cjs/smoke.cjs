// Smoke test of the packed package through require, run by scripts/smoke.mjs with Node.
// Usage: node smoke.cjs <deck.pptx>, the one-slide "Merhaba" deck scripts/smoke.mjs writes. Prints `smoke ok`.
const assert = require('node:assert/strict')
const { readFileSync } = require('node:fs')
const { detectFormat, EXTRACTOR_VERSION, extract } = require('js-officeparser')
const { extract: extractPptx } = require('js-officeparser/pptx')

async function main() {
  const file = process.argv[2]
  assert.ok(file, 'usage: smoke.cjs <deck.pptx>')
  const bytes = readFileSync(file)

  const root = await extract(bytes)
  assert.deepEqual({ status: root.status, text: root.text }, { status: 'ok', text: 'Merhaba' })
  const pptx = await extractPptx(bytes)
  assert.deepEqual({ status: pptx.status, text: pptx.text }, { status: 'ok', text: 'Merhaba' })
  assert.equal(EXTRACTOR_VERSION, 1)
  assert.equal(await detectFormat(bytes), 'pptx')
}

main().then(
  () => console.log('smoke ok'),
  (err) => {
    console.error(err)
    process.exitCode = 1
  },
)
