// The LibreOffice-generated workbooks (test/fixtures/SOURCES.md) checked against what the hand-written source
// test/fixtures/src/libreoffice-features.fods holds; real-files.test.ts keeps their file snapshots.
import { readFileSync } from 'node:fs'
import type { TableBlock } from '../../src/api/types.ts'
import { extract } from '../../src/index.ts'
import { asSuccess, tt } from '../helpers/common.ts'

const real = (name: string) => readFileSync(new URL(`../fixtures/real/${name}`, import.meta.url))
const tableOf = (r: { blocks: readonly unknown[] }, i = 0) =>
  (r.blocks as TableBlock[]).filter((b) => b.kind === 'table')[i]

describe('libreoffice-features.xlsx (LibreOffice export)', () => {
  it('reads the visible content with the default options', async () => {
    const r = asSuccess(await extract(real('libreoffice-features.xlsx')))
    const t = tableOf(r)
    expect([r.format, r.status, r.blocks.map((b) => b.kind), t?.rows, t?.rowNumbers, t?.columnNumbers]).toEqual([
      'xlsx',
      'ok',
      ['heading', 'table', 'paragraph'],
      [
        ['Ürün', 'Adet', 'Oran', 'Tarih', 'Onay'],
        ['Kalem', 3, 0.19, '2024-01-15', true],
        ['boşluklu', 300, null, null, null],
        ['Birleşik', null, null, null, null],
      ],
      [1, 2, 3, 5],
      [1, 2, 3, 4, 5],
    ])
    expect(r.text).toBe(
      tt(
        'Satış\n\nÜrün | Adet | Oran | Tarih | Onay\nKalem | 3 | 19% | 2024-01-15 | TRUE\nboşluklu | 300\nBirleşik\n\nNot kutusu',
      ),
    )
    expect([r.hidden.sheets, r.hidden.rows, r.hidden.columns, r.warnings]).toEqual([1, 1, 1, []])
    // LibreOffice writes the ODF dc:creator (the last author) as cp:lastModifiedBy and leaves dc:creator empty.
    expect(r.metadata).toMatchObject({
      title: 'js-officeparser LibreOffice fixture',
      lastModifiedBy: 'js-officeparser tests',
    })
    expect(r.metadata.author).toBeUndefined()
  })
  it('adds and marks the hidden sheet, row and column with include.hidden', async () => {
    const r = asSuccess(await extract(real('libreoffice-features.xlsx'), { include: { hidden: true } }))
    const second = tableOf(r, 1)?.source
    expect([
      tableOf(r)?.hiddenRows,
      tableOf(r)?.hiddenColumns,
      tableOf(r, 1)?.rows,
      second?.format === 'xlsx' && second.hidden,
    ]).toEqual([[4], [6], [['gizli sayfa']], true])
  })
  it.each(['libreoffice-features.xltx', 'libreoffice-features.xlsm'])('%s reads like the .xlsx', async (name) => {
    const a = asSuccess(await extract(real('libreoffice-features.xlsx')))
    const b = asSuccess(await extract(real(name)))
    expect([b.format, b.blocks]).toEqual(['xlsx', a.blocks])
  })
})
