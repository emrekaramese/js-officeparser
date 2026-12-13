import { extract as extractDocx } from '../../src/docx.ts'
import { extract, extractText } from '../../src/index.ts'
import { extract as extractPptx } from '../../src/pptx.ts'
import { extract as extractXlsx, extractText as extractXlsxText } from '../../src/xlsx.ts'
import { cfb, xlsWb } from '../helpers/cfb.ts'
import { asFailure, asSuccess, enc, minimalDocx, minimalXlsx } from '../helpers/common.ts'
import { buildPptx, shape } from '../helpers/pptx.ts'
import { buildXlsx } from '../helpers/xlsx.ts'
import { zip } from '../helpers/zip.ts'

const BOOK = buildXlsx({ sheets: [{ name: 'Sayfa1', rows: [['Merhaba', 42]] }] })
const TEXT = 'Sayfa1\n\nMerhaba | 42'
const PDF = enc('%PDF-1.7\n%âãÏÓ\n')
const ODS = zip({ mimetype: 'application/vnd.oasis.opendocument.spreadsheet' }, { level: 0 })
const unsupported = (message: string) => ({ status: 'error', error: { code: 'UNSUPPORTED_FORMAT', message } })

it('js-officeparser/xlsx offers extract and extractText only (spec §6)', async () => {
  expect(Object.keys(await import('../../src/xlsx.ts')).sort()).toEqual(['extract', 'extractText'])
})

it('both entry points read an XLSX alike (XLSX-38)', async () => {
  const root = await extract(BOOK)
  expect([root.status, root.format, root.text]).toEqual(['ok', 'xlsx', TEXT])
  expect(await extractXlsx(BOOK)).toEqual(root)
  expect([await extractText(BOOK), await extractXlsxText(BOOK)]).toEqual([TEXT, TEXT])
  expect(asSuccess(await extract(minimalXlsx())).status).toBe('empty')
})

it('words UNSUPPORTED_FORMAT as the roadmap §5.2 says (a1, b, PDF, subpath)', async () => {
  const legacy =
    'This is a legacy or OpenDocument file (XLS). Pass options.convert to read it (an official LibreOffice converter, js-officeparser/libreoffice, is planned for 2.3.0).'
  const deck = buildPptx({ slides: [{ shapes: shape.title('A') }] })
  const xls = cfb({ Workbook: xlsWb(false) })
  expect(await extract(xls)).toMatchObject({
    ...unsupported(`${legacy} Native XLS support is planned for 2.5.0.`),
    format: 'xls',
  })
  expect(await extractXlsx(xls)).toMatchObject({ ...unsupported(legacy), format: 'xls' })
  expect(await extract(PDF)).toMatchObject(
    unsupported('PDF is not supported. js-officeparser reads DOCX, XLSX and PPTX files.'),
  )
  expect(await extractXlsx(PDF)).toMatchObject(
    unsupported('PDF is not supported. js-officeparser/xlsx reads XLSX files.'),
  )
  expect(await extractXlsx(deck)).toMatchObject({
    ...unsupported('This entry point (js-officeparser/xlsx) reads only XLSX files; the input is PPTX.'),
    format: 'pptx',
  })
  expect(await extractXlsx(minimalDocx())).toMatchObject(
    unsupported('This entry point (js-officeparser/xlsx) reads only XLSX files; the input is DOCX.'),
  )
  expect(await extractPptx(BOOK)).toMatchObject({
    ...unsupported('This entry point (js-officeparser/pptx) reads only PPTX files; the input is XLSX.'),
    format: 'xlsx',
  })
  expect(await extractDocx(BOOK)).toMatchObject(
    unsupported('This entry point (js-officeparser/docx) reads only DOCX files; the input is XLSX.'),
  )
  expect(await extractPptx(xls)).toMatchObject(
    unsupported('XLS files are converted to XLSX, which this entry point cannot read.'),
  )
})

it('reads a spreadsheet the converter turns into XLSX, at the root and at js-officeparser/xlsx (spec §6.1)', async () => {
  for (const read of [extract, extractXlsx]) {
    const seen: string[] = []
    const r = asSuccess(
      await read(ODS, {
        convert: async (file) => {
          seen.push(`${file.from}->${file.to}`)
          return BOOK
        },
      }),
    )
    expect([seen, r.text, r.conversion]).toEqual([['ods->xlsx'], TEXT, { from: 'ods', to: 'xlsx' }])
  }
  expect(asFailure(await extractPptx(ODS, { convert: async () => BOOK })).error.message).toBe(
    'ODS files are converted to XLSX, which this entry point cannot read.',
  )
})
