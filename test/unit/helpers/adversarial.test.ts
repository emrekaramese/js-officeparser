import { detectFormat, extract } from '../../../src/index.ts'
import * as adv from '../../helpers/adversarial.ts'

const SMALL: ReadonlyArray<readonly [string, () => Uint8Array, string]> = [
  ['denseXlsx', () => adv.denseXlsx(20), 'xlsx'],
  ['rowsXlsx', () => adv.rowsXlsx(2, 20), 'xlsx'],
  ['inlineXlsx', () => adv.inlineXlsx(20), 'xlsx'],
  ['sstXlsx', () => adv.sstXlsx(20), 'xlsx'],
  ['sstXlsx with a sheet', () => adv.sstXlsx(20, 5, 'abcdefgh'), 'xlsx'],
  ['xfXlsx', () => adv.xfXlsx(20), 'xlsx'],
  ['mergesXlsx', () => adv.mergesXlsx(20), 'xlsx'],
  ['sstXlsb', () => adv.sstXlsb(20), 'xlsb'],
  ['xfXlsb', () => adv.xfXlsb(20), 'xlsb'],
  ['denseXlsb', () => adv.denseXlsb(20), 'xlsb'],
  ['smartArtPptx', () => adv.smartArtPptx(20), 'pptx'],
  ['smartArtXlsx', () => adv.smartArtXlsx(20), 'xlsx'],
  ['smartArtDocx', () => adv.smartArtDocx(20), 'docx'],
  ['contentTypesDocx', () => adv.contentTypesDocx(20), 'docx'],
  ['parasDocx', () => adv.parasDocx(20), 'docx'],
  ['deepDocx', () => adv.deepDocx(20), 'docx'],
  ['attrDocx', () => adv.attrDocx(2000), 'docx'],
  ['stylesDocx', () => adv.stylesDocx(20), 'docx'],
  ['numberingDocx', () => adv.numberingDocx(20), 'docx'],
  ['abstractsDocx', () => adv.abstractsDocx(20), 'docx'],
  ['mixDocx', () => adv.mixDocx(20, 20), 'docx'],
  ['storedDocx', () => adv.storedDocx(0.01), 'docx'],
]
it.each(SMALL)('%s builds a file the reader takes without an error', async (_name, build, format) => {
  const bytes = build()
  expect(await detectFormat(bytes)).toBe(format)
  expect((await extract(bytes)).status).not.toBe('error')
})
it('the generators give what their sizes say', async () => {
  const table = (r: Awaited<ReturnType<typeof extract>>) => r.blocks.find((b) => b.kind === 'table')
  expect(table(await extract(adv.denseXlsx(20)))).toMatchObject({
    rows: Array.from({ length: 20 }, () => Array.from({ length: 10 }, () => 7)),
  })
  expect(table(await extract(adv.denseXlsb(20)))).toMatchObject({
    rows: Array.from({ length: 20 }, () => Array.from({ length: 10 }, () => 7)),
    rowNumbers: Array.from({ length: 20 }, (_, i) => i + 1),
  })
  const lines = Array.from({ length: 20 }, () => '7').join('\n')
  expect((await extract(adv.rowsXlsx(2, 20))).text).toBe(`S1\n\n${lines}\n\nS2\n\n${lines}`)
  expect((await extract(adv.sstXlsx(20, 0, 'abcdefgh'))).text).toBe('S\n\nabcdefgh')
  expect((await extract(adv.parasDocx(20))).blocks).toHaveLength(20)
  expect((await extract(adv.deepDocx(3))).blocks.at(-1)?.path).toHaveLength(9)
  expect((await extract(adv.smartArtPptx(3))).status).toBe('empty')
  expect((await extract(adv.storedDocx(0.01))).blocks).toHaveLength(101)
})
