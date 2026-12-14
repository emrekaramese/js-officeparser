// Smoke test of the packed js-officeparser/libreoffice through require, run by scripts/smoke.mjs with Node on POSIX.
// Usage: node libreoffice.cjs <deck.pptx> <deck.odp> <fake-soffice>: the one-slide "Merhaba" deck, the same deck as an
// ODP that carries a `FAKE ok` line, and the stand-in for soffice. Prints `smoke ok`.
const assert = require('node:assert/strict')
const { readFileSync } = require('node:fs')
const { tmpdir } = require('node:os')
const { extract } = require('js-officeparser')
const { convertWithLibreOffice, findLibreOffice, libreOffice } = require('js-officeparser/libreoffice')

async function main() {
  const [deckFile, odpFile, fake] = process.argv.slice(2)
  assert.ok(deckFile && odpFile && fake, 'usage: libreoffice.cjs <deck.pptx> <deck.odp> <fake-soffice>')
  for (const fn of [libreOffice, findLibreOffice, convertWithLibreOffice]) assert.equal(typeof fn, 'function')

  const deck = readFileSync(deckFile)
  const converted = await convertWithLibreOffice(Buffer.from(`FAKE ok ${deck.toString('base64')}\n`), {
    path: fake,
    to: 'pptx',
    tempDir: tmpdir(),
  })
  const direct = await extract(converted)
  assert.deepEqual({ status: direct.status, text: direct.text }, { status: 'ok', text: 'Merhaba' })

  // An ODP, not a PPTX: a PPTX is read natively and never reaches the converter.
  const viaHook = await extract(readFileSync(odpFile), { convert: libreOffice({ path: fake, tempDir: tmpdir() }) })
  assert.deepEqual(
    { status: viaHook.status, text: viaHook.text, conversion: viaHook.conversion },
    { status: 'ok', text: 'Merhaba', conversion: { from: 'odp', to: 'pptx' } },
  )
  console.log('smoke ok')
}

main().catch((err) => {
  console.error(err)
  process.exit(1)
})
