// Smoke test of the packed package in a CommonJS project tested with Jest (the NestJS stack, spec §10). Jest runs the
// test in its own vm context, so this also checks that the package works across realms. scripts/smoke.mjs runs it
// with SMOKE_DECK set to the one-slide "Merhaba" deck, SMOKE_DOC to the one-paragraph "Merhaba" document and
// SMOKE_BOOK to the one-sheet "Merhaba | 42" workbook.
const { readFileSync } = require('node:fs')
const { detectFormat, EXTRACTOR_VERSION, extract } = require('js-officeparser')
const { extract: extractDocx } = require('js-officeparser/docx')
const { extract: extractPptx } = require('js-officeparser/pptx')
const { extract: extractXlsx } = require('js-officeparser/xlsx')

/** The file the environment variable `name` names. */
function file(name) {
  const path = process.env[name]
  if (!path) throw new Error(`${name} is not set; run node scripts/smoke.mjs --run`)
  return readFileSync(path)
}
const deck = () => file('SMOKE_DECK')
const doc = () => file('SMOKE_DOC')
const book = () => file('SMOKE_BOOK')
const sheet = { status: 'ok', text: 'Sayfa1\n\nMerhaba | 42' }

test('require("js-officeparser") reads the deck', async () => {
  const bytes = deck()
  const result = await extract(bytes)
  expect({ status: result.status, text: result.text }).toEqual({ status: 'ok', text: 'Merhaba' })
  expect(EXTRACTOR_VERSION).toBe(4)
  expect(await detectFormat(bytes)).toBe('pptx')
})

test('require("js-officeparser/pptx") reads the deck', async () => {
  const result = await extractPptx(deck())
  expect({ status: result.status, text: result.text }).toEqual({ status: 'ok', text: 'Merhaba' })
})

test('require("js-officeparser") reads the document', async () => {
  const bytes = doc()
  const result = await extract(bytes)
  expect({ status: result.status, text: result.text }).toEqual({ status: 'ok', text: 'Merhaba' })
  expect(await detectFormat(bytes)).toBe('docx')
})

test('require("js-officeparser/docx") reads the document', async () => {
  const result = await extractDocx(doc())
  expect({ status: result.status, text: result.text }).toEqual({ status: 'ok', text: 'Merhaba' })
})

test('require("js-officeparser") reads the workbook', async () => {
  const bytes = book()
  const result = await extract(bytes)
  expect({ status: result.status, text: result.text }).toEqual(sheet)
  expect(await detectFormat(bytes)).toBe('xlsx')
})

test('require("js-officeparser/xlsx") reads the workbook', async () => {
  const result = await extractXlsx(book())
  expect({ status: result.status, text: result.text }).toEqual(sheet)
})
