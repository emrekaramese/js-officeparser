// The second readers of scripts/corpus-readers.mjs that run in this process, on the real-file fixtures.
import { readFileSync } from 'node:fs'
import { READERS } from '../../../scripts/corpus-readers.mjs'
import { missingWords } from '../../../scripts/words.mjs'

const real = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(new URL(`../../fixtures/real/${name}`, import.meta.url)))

describe('sheetjs', () => {
  const sheetjs = READERS.sheetjs as NonNullable<typeof READERS.sheetjs>
  it('reads the cells of every sheet, hidden ones too', async () => {
    const book = await sheetjs(real('libreoffice-features.xlsx'), 'xlsx')
    expect(book.status).toBe('ok')
    expect(missingWords(book.text, 'Ürün Adet Oran Tarih Onay Kalem TRUE boşluklu Birleşik gizli sayfa')).toEqual([])
    const binary = await sheetjs(real('testVarious.xlsb'), 'xlsb')
    expect(missingWords(binary.text, 'String This is a string integer float currency percent')).toEqual([])
  })
  it('reads spreadsheets only, and never throws on bytes that are none', async () => {
    expect(await sheetjs(real('sample.docx'), 'docx')).toEqual({ status: 'unsupported', text: '' })
    expect(['ok', 'failed']).toContain((await sheetjs(new Uint8Array([1, 2, 3]), 'xlsx')).status)
  })
})
