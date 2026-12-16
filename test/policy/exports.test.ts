import { readFileSync } from 'node:fs'
import * as docx from '../../src/docx.ts'
import * as root from '../../src/index.ts'
import * as libreoffice from '../../src/libreoffice.ts'
import * as pptx from '../../src/pptx.ts'
import * as xlsx from '../../src/xlsx.ts'

/** The names in the `export type { … }` lists of an entry point's source, sorted. */
function typeNames(entry: string): string[] {
  const source = readFileSync(new URL(`../../src/${entry}.ts`, import.meta.url), 'utf8')
  return [...source.matchAll(/^export type \{([^}]*)\}/gm)]
    .flatMap((m) => (m[1] as string).split(','))
    .map((name) => name.trim())
    .filter((name) => name !== '')
    .sort()
}

/** The types every reading entry point exports, sorted. */
const TYPES = [
  'Block',
  'Cell',
  'Conversion',
  'Converter',
  'ConvertibleFormat',
  'DetectedFormat',
  'ErrorCode',
  'ExtractFailure',
  'ExtractOptions',
  'ExtractResult',
  'ExtractSuccess',
  'HeadingBlock',
  'HiddenSummary',
  'Input',
  'InputFormat',
  'Limits',
  'ListItemBlock',
  'Metadata',
  'OfficeFormat',
  'ParagraphBlock',
  'Source',
  'TableBlock',
  'TableTextFormat',
  'Warning',
]

it('exports exactly these runtime names from every entry point (M6-4)', () => {
  expect(Object.keys(root).sort()).toEqual([
    'DEFAULT_LIMITS',
    'EDGE_LIMITS',
    'EXTRACTOR_VERSION',
    'ExtractError',
    'detectFormat',
    'extract',
    'extractText',
  ])
  for (const sub of [docx, xlsx, pptx]) expect(Object.keys(sub).sort()).toEqual(['extract', 'extractText'])
  expect(Object.keys(libreoffice).sort()).toEqual(['convertWithLibreOffice', 'findLibreOffice', 'libreOffice'])
})
it('exports exactly these type names from the four reading entry points and from js-officeparser/libreoffice', () => {
  for (const entry of ['index', 'docx', 'xlsx', 'pptx']) expect(typeNames(entry), entry).toEqual(TYPES)
  expect(typeNames('libreoffice')).toEqual(['LibreOfficeOptions'])
})
