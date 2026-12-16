import { FROZEN_CLOCK_TICKS } from '../../../src/core/scheduler.ts'
import { extract } from '../../../src/index.ts'
import { asSuccess } from '../../helpers/common.ts'
import { frozenClockTicks, largeDocument, longDocument, SAMPLE_FORMATS, sampleDocument } from '../../helpers/samples.ts'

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
it('frozenClockTicks counts the clock readings of a read with the clock standing still, and puts the clock back', async () => {
  const before = Object.getOwnPropertyDescriptor(performance, 'now')
  // One reading when the scheduler is made, then one a tick: a few for a small document, many more for a large one.
  const small = await frozenClockTicks(sampleDocument('docx', 'a'))
  const large = await frozenClockTicks(largeDocument('docx', 4000, { stored: true }))
  expect(small).toBeGreaterThan(1)
  expect(large).toBeGreaterThan(small)
  expect(Object.getOwnPropertyDescriptor(performance, 'now')).toEqual(before)
})
it('longDocument(f, minMs, minTicks) is also long enough in ticks, which do not depend on the machine', {
  timeout: 60_000,
}, async () => {
  // As pnpm smoke:workerd asks: a read with the clock standing still that passes FROZEN_CLOCK_TICKS gives the event loop
  // a turn in every runtime, however fast the machine that chose the document.
  const minTicks = FROZEN_CLOCK_TICKS + FROZEN_CLOCK_TICKS / 2
  const doc = await longDocument('docx', 0, minTicks)
  expect(await frozenClockTicks(doc)).toBeGreaterThanOrEqual(minTicks)
})
