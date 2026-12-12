import { resolveOptions } from '../../../../src/api/options.ts'
import type { ExtractOptions, ExtractSuccess } from '../../../../src/api/types.ts'
import { ResultBuilder, StopReading } from '../../../../src/core/result.ts'
import { WordprocBuilder } from '../../../../src/formats/wordproc/builder.ts'
import { bigString, MiB, retainedBytes } from '../../../helpers/heap.ts'

const P = { kind: 'paragraph' } as const
const H = (level: number) => ({ kind: 'heading', level }) as const
function build(fn: (wb: WordprocBuilder) => void, opts: ExtractOptions = {}): ExtractSuccess {
  const out = new ResultBuilder('docx', resolveOptions(opts))
  fn(new WordprocBuilder(out))
  return out.finish({})
}
const body = { format: 'docx', part: 'body' } as const

it('gives body blocks the headings above them as path (spec §7.2)', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('A', H(1))
    wb.paragraph('x', P)
    wb.paragraph('B', H(3))
    wb.paragraph('y', P)
    wb.paragraph('C', H(2))
    wb.paragraph('z', P)
    wb.paragraph('D', H(1))
    wb.paragraph('w', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.text, b.path])).toEqual([
    ['A', []],
    ['x', ['A']],
    ['B', ['A']],
    ['y', ['A', 'B']],
    ['C', ['A']],
    ['z', ['A', 'C']],
    ['D', []],
    ['w', ['D']],
  ])
  expect(r.blocks[0]).toEqual({ kind: 'heading', level: 1, text: 'A', path: [], source: body })
})
it('other stories get path [] and leave the heading stack alone', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('Bölüm', H(1))
    wb.endStory()
    wb.beginStory('footnote')
    wb.paragraph('Not başlığı', H(2))
    wb.paragraph('not', P)
    wb.endStory()
  })
  expect(r.blocks.slice(1)).toEqual([
    { kind: 'heading', level: 2, text: 'Not başlığı', path: [], source: { format: 'docx', part: 'footnote' } },
    { kind: 'paragraph', text: 'not', path: [], source: { format: 'docx', part: 'footnote' } },
  ])
})
it('cuts a long heading in the path and ignores an empty heading', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('h'.repeat(250), H(1))
    wb.paragraph('  ', H(2))
    wb.paragraph('x', P)
    wb.endStory()
  })
  expect(r.blocks.at(-1)?.path).toEqual([`${'h'.repeat(199)}…`])
  expect(r.blocks).toHaveLength(2)
})
it('joins a paragraph to the next with no separator, keeping the first kind (drop cap, hidden mark)', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('B', P, { joinNext: true })
    wb.paragraph('ugün', P)
    wb.paragraph('Başlık', H(1), { joinNext: true, hidden: true })
    wb.paragraph(' devamı', P)
    wb.paragraph('son', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.kind, b.text, b.path])).toEqual([
    ['paragraph', 'Bugün', []],
    ['heading', 'Başlık devamı', []],
    ['paragraph', 'son', ['Başlık devamı']],
  ])
  expect(r.hidden.paragraphs).toBe(1)
})
it('counts a hidden paragraph once per call, even with no text (spec §8.6)', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('', P, { hidden: true })
    wb.paragraph('görünür', P, { hidden: true })
    wb.endStory()
  })
  expect([r.text, r.hidden.paragraphs, r.hidden.found]).toEqual(['görünür', 2, true])
})
it('takes back a header or footer story whose text repeats an earlier one of the same part, hidden counts included', () => {
  const story = (wb: WordprocBuilder, part: 'header' | 'footer', text: string) => {
    wb.beginStory(part)
    wb.paragraph(text, P, { hidden: true })
    wb.endStory()
  }
  const r = build((wb) => {
    story(wb, 'header', 'Üst')
    story(wb, 'header', 'Üst')
    story(wb, 'footer', 'Üst')
    story(wb, 'header', 'Diğer')
  })
  expect(r.blocks.map((b) => [b.source, b.text])).toEqual([
    [{ format: 'docx', part: 'header' }, 'Üst'],
    [{ format: 'docx', part: 'footer' }, 'Üst'],
    [{ format: 'docx', part: 'header' }, 'Diğer'],
  ])
  expect(r.hidden.paragraphs).toBe(3)
})
it('throws StopReading once the output stops', () => {
  expect(() =>
    build(
      (wb) => {
        wb.beginStory('body')
        wb.paragraph('a', P)
        wb.paragraph('b', P)
      },
      { limits: { maxBlocks: 1 } },
    ),
  ).toThrow(StopReading)
})
it('writes list items with level and ordered', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('madde', { kind: 'list-item', level: 1, ordered: true })
    wb.endStory()
  })
  expect(r.blocks).toEqual([{ kind: 'list-item', level: 1, ordered: true, text: 'madde', path: [], source: body }])
})

it('throws a plain Error when paragraph() or endStory() is called outside a story', () => {
  build((wb) => {
    expect(() => wb.paragraph('a', P)).toThrow('paragraph() needs an open story: call beginStory() first')
    expect(() => wb.endStory()).toThrow('endStory() needs an open story: call beginStory() first')
    wb.beginStory('body')
    wb.endStory()
    expect(() => wb.paragraph('a', P)).toThrow('paragraph() needs an open story: call beginStory() first')
  })
})
it('throws a plain Error when beginStory() is called while a story is open', () => {
  build((wb) => {
    wb.beginStory('body')
    expect(() => wb.beginStory('footnote')).toThrow(
      'beginStory() was called while a story is open: call endStory() first',
    )
  })
})
it('adds a pending join as it is when the story ends', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('Bölüm', H(1), { joinNext: true })
    wb.paragraph(' bir', H(2), { joinNext: true })
    wb.endStory()
    wb.beginStory('body')
    wb.paragraph('x', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.kind, b.text, b.path])).toEqual([
    ['heading', 'Bölüm bir', []],
    ['paragraph', 'x', ['Bölüm bir']],
  ])
})
it('keeps the heading stack from one body story to the next', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('A', H(1))
    wb.endStory()
    wb.beginStory('header')
    wb.paragraph('Üst', H(1))
    wb.endStory()
    wb.beginStory('body')
    wb.paragraph('x', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.text, b.path])).toEqual([
    ['A', []],
    ['Üst', []],
    ['x', ['A']],
  ])
})
it('compares the whole text of a header story, its blocks joined with blank lines', () => {
  const story = (wb: WordprocBuilder, ...texts: string[]) => {
    wb.beginStory('header')
    for (const t of texts) wb.paragraph(t, P)
    wb.endStory()
  }
  const r = build((wb) => {
    story(wb, 'a', 'b')
    story(wb, ' a ', '', 'b')
    story(wb, 'a')
    story(wb, 'a\n\nb')
  })
  expect(r.blocks.map((b) => b.text)).toEqual(['a', 'b', 'a'])
})
it('never takes back an empty header or footer story: it adds nothing and keeps its hidden counts', () => {
  const r = build((wb) => {
    for (const part of ['header', 'header', 'footer'] as const) {
      wb.beginStory(part)
      wb.paragraph('', P, { hidden: true })
      wb.endStory()
    }
    wb.beginStory('header')
    wb.paragraph('Üst', P)
    wb.endStory()
  })
  expect([r.blocks.map((b) => b.text), r.hidden.paragraphs]).toEqual([['Üst'], 3])
})
it('holds a pending join only up to what an output can show (maxOutputChars), then cuts there', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      for (let i = 0; i < 64; i++) wb.paragraph(bigString(i), P, { joinNext: true })
      // Held whole, the join would keep 64 MiB.
      expect(retainedBytes() - before).toBeLessThan(16 * MiB)
      expect(() => wb.endStory()).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 1000 } },
  )
  expect([r.status, r.blocks, r.warnings]).toEqual([
    'partial',
    [],
    [expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' })],
  ])
})
