// Smoke test of the packed package in a CommonJS project tested with Jest (the NestJS stack, spec §10). Jest runs the
// test in its own vm context, so this also checks that the package works across realms. scripts/smoke.mjs runs it
// with SMOKE_DECK set to the one-slide "Merhaba" deck.
const { readFileSync } = require('node:fs')
const { detectFormat, EXTRACTOR_VERSION, extract } = require('js-officeparser')
const { extract: extractPptx } = require('js-officeparser/pptx')

function deck() {
  const file = process.env.SMOKE_DECK
  if (!file) throw new Error('SMOKE_DECK is not set; run node scripts/smoke.mjs --run')
  return readFileSync(file)
}

test('require("js-officeparser") reads the deck', async () => {
  const bytes = deck()
  const result = await extract(bytes)
  expect({ status: result.status, text: result.text }).toEqual({ status: 'ok', text: 'Merhaba' })
  expect(EXTRACTOR_VERSION).toBe(1)
  expect(await detectFormat(bytes)).toBe('pptx')
})

test('require("js-officeparser/pptx") reads the deck', async () => {
  const result = await extractPptx(deck())
  expect({ status: result.status, text: result.text }).toEqual({ status: 'ok', text: 'Merhaba' })
})
