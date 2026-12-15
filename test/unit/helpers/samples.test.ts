import { extract } from '../../../src/index.ts'
import { asSuccess } from '../../helpers/common.ts'
import { largeDocument, SAMPLE_FORMATS, sampleDocument } from '../../helpers/samples.ts'

it.each(SAMPLE_FORMATS)('sampleDocument(%s) reads back its text and format', async (f) => {
  const r = asSuccess(await extract(sampleDocument(f, 'Örnek metin ğüşİ')))
  expect([r.status, r.inputFormat, r.text.includes('Örnek metin ğüşİ')]).toEqual(['ok', f, true])
})
it.each(SAMPLE_FORMATS)('largeDocument(%s, 400) holds its last paragraph, stored or not', async (f) => {
  for (const stored of [false, true]) {
    const r = asSuccess(await extract(largeDocument(f, 400, { stored })))
    expect([stored, r.status, r.text.includes('paragraph 399 ğüşİ')]).toEqual([stored, 'ok', true])
  }
})
it.each(SAMPLE_FORMATS)('largeDocument(%s) takes the text and, for sheets, the columns it is given', async (f) => {
  const r = asSuccess(await extract(largeDocument(f, 400, { text: (i) => `t${i}`, cols: 100 })))
  expect([r.status, r.text.includes('t399'), r.text.includes('paragraph')]).toEqual(['ok', true, false])
})
