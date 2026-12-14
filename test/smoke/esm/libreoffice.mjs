// Smoke test of the packed js-officeparser/libreoffice as an ES module, run by scripts/smoke.mjs with Node on POSIX.
// Usage: node libreoffice.mjs <deck.pptx> <deck.odp> <fake-soffice>: the one-slide "Merhaba" deck, the same deck as an
// ODP that carries a `FAKE ok` line, and the stand-in for soffice. Prints `smoke ok`.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import process from 'node:process'
import { extract } from 'js-officeparser'
import { convertWithLibreOffice, findLibreOffice, libreOffice } from 'js-officeparser/libreoffice'

const [deckFile, odpFile, fake] = process.argv.slice(2)
assert.ok(deckFile && odpFile && fake, 'usage: libreoffice.mjs <deck.pptx> <deck.odp> <fake-soffice>')
for (const fn of [libreOffice, findLibreOffice, convertWithLibreOffice]) assert.equal(typeof fn, 'function')

const deck = readFileSync(deckFile)
const converted = await convertWithLibreOffice(Buffer.from(`FAKE ok ${deck.toString('base64')}\n`), {
  path: fake,
  to: 'pptx',
  tempDir: tmpdir(),
})
const direct = await extract(converted)
assert.deepEqual({ status: direct.status, text: direct.text }, { status: 'ok', text: 'Merhaba' })

// An ODP, not a PPTX: a PPTX is read natively and never reaches the converter, so this proves the packed entry point
// really starts soffice and returns its output.
const viaHook = await extract(readFileSync(odpFile), { convert: libreOffice({ path: fake, tempDir: tmpdir() }) })
assert.deepEqual(
  { status: viaHook.status, text: viaHook.text, conversion: viaHook.conversion },
  { status: 'ok', text: 'Merhaba', conversion: { from: 'odp', to: 'pptx' } },
)
console.log('smoke ok')
