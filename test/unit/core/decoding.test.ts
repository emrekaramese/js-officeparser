import { DecodeLog } from '../../../src/core/decoding.ts'

it('keeps the first note of each part; under() names every part as the outer one and adds up', () => {
  const log = new DecodeLog()
  log.report('word/document.xml', undefined, 2)
  log.report('WORD/document.xml', 'x-mac-turkish', 5)
  const inner = log.under('word/afchunk.docx')
  inner.report('word/document.xml', undefined, 1)
  inner.report('word/styles.xml', 'x-mac-turkish', 3)
  inner.under('ignored').report('a.xml', undefined, 10)
  expect(log.notes).toEqual([
    { part: 'word/document.xml', encoding: undefined, replaced: 2 },
    { part: 'word/afchunk.docx', encoding: 'x-mac-turkish', replaced: 14 },
  ])
})
it('names at most 1,000 parts', () => {
  const log = new DecodeLog()
  for (let i = 0; i < 1005; i++) log.report(`p${i}.xml`, undefined, 1)
  expect(log.notes).toHaveLength(1000)
})
it('an embedded document adds up the counts of at most 1,000 of its parts, each once', () => {
  const log = new DecodeLog()
  const inner = log.under('word/afchunk.docx')
  for (let i = 0; i < 1005; i++) inner.report(`p${i}.xml`, undefined, 1)
  inner.report('P0.xml', undefined, 7)
  expect(log.notes).toEqual([{ part: 'word/afchunk.docx', encoding: undefined, replaced: 1000 }])
})
