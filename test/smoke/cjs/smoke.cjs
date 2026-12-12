// Smoke test of the packed package through require, run by scripts/smoke.mjs with Node.
// Usage: node smoke.cjs <deck.pptx> <doc.docx>, the one-slide "Merhaba" deck and the one-paragraph "Merhaba"
// document scripts/smoke.mjs writes. Prints `smoke ok`.
const assert = require('node:assert/strict')
const { readFileSync } = require('node:fs')
const { detectFormat, EXTRACTOR_VERSION, extract } = require('js-officeparser')
const { extract: extractDocx } = require('js-officeparser/docx')
const { extract: extractPptx } = require('js-officeparser/pptx')

async function main() {
  const [deckFile, docFile] = process.argv.slice(2)
  assert.ok(deckFile && docFile, 'usage: smoke.cjs <deck.pptx> <doc.docx>')
  const merhaba = { status: 'ok', text: 'Merhaba' }

  const deck = readFileSync(deckFile)
  const root = await extract(deck)
  assert.deepEqual({ status: root.status, text: root.text }, merhaba)
  const pptx = await extractPptx(deck)
  assert.deepEqual({ status: pptx.status, text: pptx.text }, merhaba)
  assert.equal(EXTRACTOR_VERSION, 2)
  assert.equal(await detectFormat(deck), 'pptx')

  const doc = readFileSync(docFile)
  const rootDoc = await extract(doc)
  assert.deepEqual({ status: rootDoc.status, text: rootDoc.text }, merhaba)
  const docx = await extractDocx(doc)
  assert.deepEqual({ status: docx.status, text: docx.text }, merhaba)
  assert.equal(await detectFormat(doc), 'docx')
}

main().then(
  () => console.log('smoke ok'),
  (err) => {
    console.error(err)
    process.exitCode = 1
  },
)
