// Smoke test of the packed package as an ES module, run by scripts/smoke.mjs with Node, Bun and Deno.
// Usage: node smoke.mjs <deck.pptx> <doc.docx> <book.xlsx>, the one-slide "Merhaba" deck, the one-paragraph "Merhaba"
// document and the one-sheet "Merhaba | 42" workbook scripts/smoke.mjs writes. Prints `smoke ok`.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import process from 'node:process'
import { detectFormat, EXTRACTOR_VERSION, extract } from 'js-officeparser'
import { extract as extractDocx } from 'js-officeparser/docx'
import { extract as extractPptx } from 'js-officeparser/pptx'
import { extract as extractXlsx } from 'js-officeparser/xlsx'

const [deckFile, docFile, bookFile] = process.argv.slice(2)
assert.ok(deckFile && docFile && bookFile, 'usage: smoke.mjs <deck.pptx> <doc.docx> <book.xlsx>')
const merhaba = { status: 'ok', text: 'Merhaba' }

const deck = readFileSync(deckFile)
const root = await extract(deck)
assert.deepEqual({ status: root.status, text: root.text }, merhaba)
const pptx = await extractPptx(deck)
assert.deepEqual({ status: pptx.status, text: pptx.text }, merhaba)
assert.equal(EXTRACTOR_VERSION, 4)
assert.equal(await detectFormat(deck), 'pptx')

const doc = readFileSync(docFile)
const rootDoc = await extract(doc)
assert.deepEqual({ status: rootDoc.status, text: rootDoc.text }, merhaba)
const docx = await extractDocx(doc)
assert.deepEqual({ status: docx.status, text: docx.text }, merhaba)
assert.equal(await detectFormat(doc), 'docx')

const book = readFileSync(bookFile)
const sheet = { status: 'ok', text: 'Sayfa1\n\nMerhaba | 42' }
const rootBook = await extract(book)
assert.deepEqual({ status: rootBook.status, text: rootBook.text }, sheet)
const xlsx = await extractXlsx(book)
assert.deepEqual({ status: xlsx.status, text: xlsx.text }, sheet)
assert.equal(await detectFormat(book), 'xlsx')

console.log('smoke ok')
