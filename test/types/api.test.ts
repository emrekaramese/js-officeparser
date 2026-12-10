// Type-level checks: tsc verifies them (pnpm typecheck); at runtime vitest only sees no-op assertions.
import { expectTypeOf } from 'vitest'
import type { HiddenKind, HiddenSummary, InflateRaw, Warning, WarningKind } from '../../src/api/types.ts'
import type { Block, ExtractOptions, ExtractResult } from '../../src/index.ts'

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
  expectTypeOf<WarningKind>().toEqualTypeOf<NonNullable<Warning['kind']>>()
  expectTypeOf<HiddenKind>().toEqualTypeOf<Exclude<keyof HiddenSummary, 'found' | 'included' | 'complete'>>()
})
