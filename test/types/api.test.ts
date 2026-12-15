// Type-level checks: tsc verifies them (pnpm typecheck); at runtime vitest only sees no-op assertions.
import { expectTypeOf } from 'vitest'
import type {
  Converter,
  HiddenKind,
  HiddenSummary,
  InflateRaw,
  OfficeFormat,
  SkippedKind,
  Warning,
  WarningKind,
} from '../../src/api/types.ts'
import type * as docx from '../../src/docx.ts'
import type * as root from '../../src/index.ts'
import type { Block, ExtractOptions, ExtractResult } from '../../src/index.ts'
import type { convertWithLibreOffice, findLibreOffice, LibreOfficeOptions, libreOffice } from '../../src/libreoffice.ts'
import type * as pptx from '../../src/pptx.ts'
import type * as xlsx from '../../src/xlsx.ts'

it('types inputFormat and exports InputFormat from every reading entry point', () => {
  expectTypeOf<root.ExtractResult['inputFormat']>().toEqualTypeOf<root.InputFormat | undefined>()
  expectTypeOf<pptx.InputFormat>().toEqualTypeOf<root.InputFormat>()
  expectTypeOf<docx.InputFormat>().toEqualTypeOf<root.InputFormat>()
  expectTypeOf<xlsx.InputFormat>().toEqualTypeOf<root.InputFormat>()
})

it('types tableText and exports TableTextFormat from every reading entry point', () => {
  expectTypeOf<ExtractOptions['tableText']>().toEqualTypeOf<'tab' | 'pipe' | 'csv' | undefined>()
  expectTypeOf<root.TableTextFormat>().toEqualTypeOf<'tab' | 'pipe' | 'csv'>()
  expectTypeOf<pptx.TableTextFormat>().toEqualTypeOf<root.TableTextFormat>()
  expectTypeOf<docx.TableTextFormat>().toEqualTypeOf<root.TableTextFormat>()
  expectTypeOf<xlsx.TableTextFormat>().toEqualTypeOf<root.TableTextFormat>()
})

it('narrows on status', () => {
  const narrow = (r: ExtractResult): void => {
    if (r.status === 'error') expectTypeOf(r.text).toEqualTypeOf<''>()
    else expectTypeOf(r.hidden.paragraphs).toEqualTypeOf<number>()
  }
  expectTypeOf(narrow).toBeFunction()
  expectTypeOf<Block['kind']>().toEqualTypeOf<'heading' | 'paragraph' | 'list-item' | 'table'>()
  expectTypeOf<ExtractOptions['onOutputLimit']>().toEqualTypeOf<'truncate' | 'error' | undefined>()
})

it('keeps the internal helper types in step with the public ones', () => {
  expectTypeOf<InflateRaw>().toEqualTypeOf<NonNullable<ExtractOptions['inflateRaw']>>()
  expectTypeOf<WarningKind | SkippedKind>().toEqualTypeOf<NonNullable<Warning['kind']>>()
  expectTypeOf<HiddenKind>().toEqualTypeOf<Exclude<keyof HiddenSummary, 'found' | 'included' | 'complete'>>()
  expectTypeOf<Parameters<Converter>[0]['native']>().toEqualTypeOf<boolean | undefined>()
})

it('gives js-officeparser/pptx the signatures and types of the root entry point', () => {
  expectTypeOf<typeof pptx.extract>().toEqualTypeOf<typeof root.extract>()
  expectTypeOf<typeof pptx.extractText>().toEqualTypeOf<typeof root.extractText>()
  expectTypeOf<pptx.ExtractResult>().toEqualTypeOf<root.ExtractResult>()
  expectTypeOf<pptx.ExtractOptions>().toEqualTypeOf<root.ExtractOptions>()
  expectTypeOf<pptx.Block>().toEqualTypeOf<root.Block>()
})

it('gives js-officeparser/xlsx the signatures and types of the root entry point', () => {
  expectTypeOf<typeof xlsx.extract>().toEqualTypeOf<typeof root.extract>()
  expectTypeOf<typeof xlsx.extractText>().toEqualTypeOf<typeof root.extractText>()
  expectTypeOf<xlsx.ExtractResult>().toEqualTypeOf<root.ExtractResult>()
  expectTypeOf<xlsx.ExtractOptions>().toEqualTypeOf<root.ExtractOptions>()
  expectTypeOf<xlsx.Block>().toEqualTypeOf<root.Block>()
})

it('gives js-officeparser/libreoffice its public signatures', () => {
  expectTypeOf<typeof libreOffice>().returns.toEqualTypeOf<Converter>()
  expectTypeOf<typeof findLibreOffice>().returns.toEqualTypeOf<Promise<string | undefined>>()
  expectTypeOf<typeof convertWithLibreOffice>().returns.toEqualTypeOf<Promise<Uint8Array>>()
  expectTypeOf<LibreOfficeOptions['mode']>().toEqualTypeOf<'always' | 'fallback' | undefined>()
  expectTypeOf<Parameters<typeof convertWithLibreOffice>[1]['to']>().toEqualTypeOf<OfficeFormat>()
})
