import { resolveOptions } from '../../../../src/api/options.ts'
import type { ExtractOptions, ExtractSuccess } from '../../../../src/api/types.ts'
import { ResultBuilder, StopReading } from '../../../../src/core/result.ts'
import { WordprocBuilder } from '../../../../src/formats/wordproc/builder.ts'
import { extraChars, TextBuffer } from '../../../../src/text/normalize.ts'
import { tt } from '../../../helpers/common.ts'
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
it('a join takes the kind of its first paragraph with text: ones deleted or hidden whole leave the next its own', () => {
  const L = { kind: 'list-item', level: 0, ordered: false } as const
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('Bölüm', H(1))
    wb.paragraph('', L, { joinNext: true })
    wb.paragraph(' \t\n', H(2), { joinNext: true })
    wb.paragraph('metin', P)
    wb.paragraph('', H(2), { joinNext: true })
    wb.paragraph('B', P, { joinNext: true })
    wb.paragraph('ugün', H(3))
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.kind, b.text, b.path])).toEqual([
    ['heading', 'Bölüm', []],
    ['paragraph', 'metin', ['Bölüm']],
    ['paragraph', 'Bugün', ['Bölüm']],
  ])
})
it('a heading joining an empty join is placed by its own level; a list item gives its own level and ordered', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('Bölüm', H(1))
    wb.paragraph('', H(1), { joinNext: true })
    wb.paragraph('Alt', H(2))
    wb.paragraph('metin', P)
    wb.paragraph('', { kind: 'list-item', level: 0, ordered: false }, { joinNext: true })
    wb.paragraph('madde', { kind: 'list-item', level: 1, ordered: true })
    wb.endStory()
  })
  expect(r.blocks.map(({ source: _, ...b }) => b)).toEqual([
    { kind: 'heading', level: 1, text: 'Bölüm', path: [] },
    { kind: 'heading', level: 2, text: 'Alt', path: ['Bölüm'] },
    { kind: 'paragraph', text: 'metin', path: ['Bölüm', 'Alt'] },
    { kind: 'list-item', level: 1, ordered: true, text: 'madde', path: ['Bölüm', 'Alt'] },
  ])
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
it('abortStory() abandons the open story: its blocks and hidden counts, its pending join, open tables and boxes', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('Bölüm', H(1))
    wb.endStory()
    // In a text box, with a join pending at the story level.
    wb.beginStory('header')
    wb.paragraph('Aynı', P, { hidden: true })
    wb.paragraph('çapa', P, { joinNext: true })
    wb.beginTextBox()
    wb.paragraph('kutu', P)
    wb.abortStory()
    // In a cell of a nested table, in a text box of a story-level table.
    wb.beginStory('footer')
    wb.paragraph('önce', P)
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.beginTextBox()
    wb.beginTable()
    wb.beginRow()
    wb.beginCell()
    wb.paragraph('hücre', P, { hidden: true })
    wb.abortStory()
    // An abandoned header is not a repeat of a later one, nor of an earlier one.
    wb.beginStory('header')
    wb.paragraph('Aynı', P)
    wb.endStory()
    // An abandoned body story leaves the heading stack as it found it.
    wb.beginStory('body')
    wb.paragraph('Yeni', H(1))
    wb.paragraph('Alt', H(2))
    wb.abortStory()
    wb.beginStory('body')
    wb.paragraph('x', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.source.part, b.text, b.path])).toEqual([
    ['body', 'Bölüm', []],
    ['header', 'Aynı', []],
    ['body', 'x', ['Bölüm']],
  ])
  expect([r.hidden.paragraphs, r.status, r.warnings]).toEqual([0, 'ok', []])
})
it('abortStory() closes the story; outside one it throws a plain Error; once the output has stopped it still works', () => {
  build((wb) => {
    expect(() => wb.abortStory()).toThrow('abortStory() needs an open story: call beginStory() first')
    wb.beginStory('footnote')
    wb.abortStory()
    expect(() => wb.endStory()).toThrow('endStory() needs an open story: call beginStory() first')
    expect(() => wb.abortStory()).toThrow('abortStory() needs an open story: call beginStory() first')
  })
  const r = build(
    (wb) => {
      wb.beginStory('body')
      wb.paragraph('a', P)
      wb.endStory()
      wb.beginStory('footnote')
      wb.paragraph('b', P)
      expect(() => wb.paragraph('c', P)).toThrow(StopReading)
      wb.abortStory()
      expect(() => wb.beginStory('footnote')).toThrow(StopReading)
    },
    { limits: { maxBlocks: 2 } },
  )
  expect([r.text, r.status, r.warnings.map((x) => x.code)]).toEqual(['a', 'partial', ['OUTPUT_TRUNCATED']])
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

// Tables and text boxes (Task 7).
const cell = (wb: WordprocBuilder, ...paras: string[]) => {
  wb.beginCell()
  for (const p of paras) wb.paragraph(p, P)
  wb.endCell()
}
const rowsOf = (r: ExtractSuccess, i = 0) => {
  const block = r.blocks[i]
  return block?.kind === 'table' ? block.rows : undefined
}

it('builds a table: cells join their paragraphs, covered and skipped positions are null', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('Bölüm', H(1))
    wb.beginTable(3)
    wb.beginRow()
    cell(wb, 'a')
    wb.beginCell(2)
    wb.paragraph('b', P)
    wb.endCell()
    wb.endRow()
    wb.beginRow()
    wb.coveredCell()
    cell(wb, 'c1', 'c2')
    wb.skipCells(1)
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  expect(r.blocks[1]).toEqual({
    kind: 'table',
    text: tt('a | b\n | c1 c2'),
    rows: [
      ['a', 'b', null],
      [null, 'c1\nc2', null],
    ],
    path: ['Bölüm'],
    source: body,
  })
})
it('flattens a nested table into the cell text: rows "\\n", cells " | "', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.paragraph('önce', P)
    wb.beginTable(2)
    wb.beginRow()
    cell(wb, 'n1')
    cell(wb, 'n2')
    wb.endRow()
    wb.beginRow()
    cell(wb, 'n3')
    wb.coveredCell()
    wb.endRow()
    wb.endTable()
    wb.paragraph('sonra', P)
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  expect(rowsOf(r)).toEqual([['önce\nn1 | n2\nn3\nsonra']])
})
it('puts body text boxes after the anchoring paragraph, nested boxes after their own anchor', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTextBox()
    wb.beginTextBox()
    wb.paragraph('iç', P)
    wb.endTextBox()
    wb.paragraph('dış', P)
    wb.endTextBox()
    wb.paragraph('çapa', P)
    wb.paragraph('sonraki', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => b.text)).toEqual(['çapa', 'dış', 'iç', 'sonraki'])
})
it('appends text boxes in a cell to the end of the cell text', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.beginTextBox()
    wb.paragraph('kutu', P)
    wb.endTextBox()
    wb.paragraph('hücre', P)
    wb.paragraph('ikinci', P)
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  expect(rowsOf(r)).toEqual([['hücre\nikinci\nkutu']])
})
it('a text box in a cell whose paragraphs have no text adds no line to the cell; its hidden paragraphs still count', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.paragraph('h', P)
    wb.beginTextBox()
    wb.paragraph('', P, { hidden: true })
    wb.paragraph(' ', P, { hidden: true })
    wb.endTextBox()
    wb.beginTextBox()
    wb.beginTextBox()
    wb.paragraph('', P)
    wb.endTextBox()
    wb.endTextBox()
    wb.beginTextBox()
    wb.paragraph('', P)
    wb.paragraph('kutu', P)
    wb.endTextBox()
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  // A box with text keeps its empty paragraphs as lines, as a cell does.
  expect([rowsOf(r), r.hidden.paragraphs]).toEqual([[['h\n\nkutu']], 2])
})
it('a table in a text box becomes one paragraph after the anchor', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTextBox()
    wb.beginTable(2)
    wb.beginRow()
    cell(wb, 'a')
    cell(wb, 'b')
    wb.endRow()
    wb.endTable()
    wb.endTextBox()
    wb.paragraph('çapa', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.kind, b.text])).toEqual([
    ['paragraph', 'çapa'],
    ['paragraph', 'a | b'],
  ])
})
it('tables outside the body get path []; a table without text adds nothing', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('B', H(1))
    wb.beginTable(1)
    wb.beginRow()
    cell(wb, '')
    wb.endRow()
    wb.endTable()
    wb.endStory()
    wb.beginStory('footer')
    wb.beginTable(1)
    wb.beginRow()
    cell(wb, 'alt')
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.kind, b.path])).toEqual([
    ['heading', []],
    ['table', []],
  ])
})
it('a table over maxCells is cut with OUTPUT_TRUNCATED', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      wb.beginTable(2)
      for (let i = 0; i < 3; i++) {
        wb.beginRow()
        cell(wb, `r${i}`)
        cell(wb, 'x')
        wb.endRow()
      }
      // addTable stops the output, so endTable throws StopReading (roadmap §3.1).
      expect(() => wb.endTable()).toThrow(StopReading)
    },
    { limits: { maxCells: 4 } },
  )
  expect(r.status).toBe('partial')
  expect(rowsOf(r)).toEqual([
    ['r0', 'x'],
    ['r1', 'x'],
  ])
  expect(r.warnings).toEqual([expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxCells' })])
})

it('throws StopReading from every call once the output has stopped, even one that adds nothing', () => {
  build(
    (wb) => {
      wb.beginStory('body')
      wb.paragraph('a', P)
      expect(() => wb.paragraph('b', P)).toThrow(StopReading)
      for (const call of [
        () => wb.paragraph('', P),
        () => wb.paragraph('c', P, { joinNext: true }),
        () => wb.beginTable(),
        () => wb.beginTextBox(),
        () => wb.endStory(),
        () => wb.beginStory('footer'),
      ])
        expect(call).toThrow(StopReading)
    },
    { limits: { maxBlocks: 1 } },
  )
})
it('takes back every block of a repeated header story, its join added at endStory included', () => {
  const story = (wb: WordprocBuilder) => {
    wb.beginStory('header')
    wb.paragraph('Bir', P, { hidden: true })
    wb.beginTable(1)
    wb.beginRow()
    cell(wb, 'hücre')
    wb.endRow()
    wb.endTable()
    wb.paragraph('Son', P, { joinNext: true, hidden: true })
    wb.endStory()
  }
  const r = build((wb) => {
    story(wb)
    story(wb)
  })
  expect([r.blocks.map((b) => b.text), r.hidden.paragraphs]).toEqual([['Bir', 'hücre', 'Son'], 2])
})
it('compares header and footer tables by their text when it takes back a repeated story', () => {
  const story = (wb: WordprocBuilder, part: 'header' | 'footer', ...cells: string[]) => {
    wb.beginStory(part)
    wb.beginTable(2)
    wb.beginRow()
    for (const c of cells) cell(wb, c)
    wb.endRow()
    wb.endTable()
    wb.endStory()
  }
  const r = build((wb) => {
    story(wb, 'header', 'a', 'b')
    story(wb, 'header', 'a', 'b')
    story(wb, 'header', 'a', 'c')
    story(wb, 'footer', 'a', 'b')
  })
  expect(r.blocks.map((b) => [b.source.part, b.text])).toEqual([
    ['header', tt('a | b')],
    ['header', tt('a | c')],
    ['footer', tt('a | b')],
  ])
})
it('throws a plain Error when a table or text box method is called outside a story', () => {
  build((wb) => {
    const calls: [string, () => void][] = [
      ['beginTable', () => wb.beginTable()],
      ['beginRow', () => wb.beginRow()],
      ['beginCell', () => wb.beginCell()],
      ['coveredCell', () => wb.coveredCell()],
      ['skipCells', () => wb.skipCells(1)],
      ['endCell', () => wb.endCell()],
      ['endRow', () => wb.endRow()],
      ['endTable', () => wb.endTable()],
      ['beginTextBox', () => wb.beginTextBox()],
      ['endTextBox', () => wb.endTextBox()],
    ]
    for (const [name, call] of calls) expect(call).toThrow(`${name}() needs an open story: call beginStory() first`)
  })
})
it('throws a plain Error when a table or text box call comes out of order', () => {
  const order = (method: string, need: string) => `${method}() was called out of order: it needs ${need}`
  const flow = 'a story, a cell or a text box, not a table outside its cells'
  build((wb) => {
    wb.beginStory('body')
    expect(() => wb.endCell()).toThrow(order('endCell', 'an open cell'))
    expect(() => wb.endTextBox()).toThrow(order('endTextBox', 'an open text box'))
    expect(() => wb.beginRow()).toThrow(order('beginRow', 'an open table and no open row'))
    expect(() => wb.endTable()).toThrow(order('endTable', 'an open table and no open row'))
    expect(() => wb.skipCells(1)).toThrow(order('skipCells', 'an open table row and no open cell'))
    wb.beginTable(2)
    expect(() => wb.paragraph('a', P)).toThrow(order('paragraph', flow))
    expect(() => wb.beginTextBox()).toThrow(order('beginTextBox', flow))
    expect(() => wb.beginTable()).toThrow(order('beginTable', flow))
    expect(() => wb.beginCell()).toThrow(order('beginCell', 'an open table row and no open cell'))
    expect(() => wb.endStory()).toThrow(order('endStory', 'every table and text box of the story closed'))
    wb.beginRow()
    expect(() => wb.beginRow()).toThrow(order('beginRow', 'an open table and no open row'))
    expect(() => wb.endTable()).toThrow(order('endTable', 'an open table and no open row'))
    expect(() => wb.endCell()).toThrow(order('endCell', 'an open cell'))
    wb.beginCell()
    expect(() => wb.beginCell()).toThrow(order('beginCell', 'an open table row and no open cell'))
    expect(() => wb.coveredCell()).toThrow(order('coveredCell', 'an open table row and no open cell'))
    expect(() => wb.endRow()).toThrow(order('endRow', 'an open table row and no open cell'))
    wb.beginTextBox()
    expect(() => wb.endCell()).toThrow(order('endCell', 'an open cell'))
    expect(() => wb.endStory()).toThrow(order('endStory', 'every table and text box of the story closed'))
  })
})
it('adds a pending join where a table starts or a cell or text box ends, and lets a join run across a text box', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('B', P, { joinNext: true })
    wb.beginTextBox()
    wb.paragraph('kutu', P, { joinNext: true })
    wb.endTextBox()
    wb.paragraph('ugün', P)
    wb.beginTextBox()
    wb.paragraph('ikinci kutu', P)
    wb.endTextBox()
    wb.paragraph('Baş', P, { joinNext: true })
    wb.paragraph('ka', P)
    wb.paragraph('tablodan önce', P, { joinNext: true })
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.paragraph('hüc', P, { joinNext: true })
    wb.paragraph('re', P, { joinNext: true })
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  expect(r.blocks.map((b) => b.text)).toEqual(['Bugün', 'kutu', 'Başka', 'ikinci kutu', 'tablodan önce', 'hücre'])
})
it('places text boxes after an anchor with no text, and those with no anchor at the end of their box or story', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTextBox()
    wb.paragraph('k1', P)
    wb.endTextBox()
    wb.paragraph('', P)
    wb.paragraph('sonra', P)
    wb.beginTextBox()
    wb.paragraph('dış', P)
    wb.beginTextBox()
    wb.paragraph('iç', P)
    wb.endTextBox()
    wb.endTextBox()
    wb.endStory()
  })
  expect(r.blocks.map((b) => b.text)).toEqual(['k1', 'sonra', 'dış', 'iç'])
})
it('leaves text boxes waiting at the story level across a table: the next paragraph of the story anchors them', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTextBox()
    wb.paragraph('kutu', P)
    wb.endTextBox()
    wb.beginTable(1)
    wb.beginRow()
    cell(wb, 'hücre')
    wb.endRow()
    wb.endTable()
    wb.paragraph('sonra', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => b.text)).toEqual(['hücre', 'sonra', 'kutu'])
})
it('a heading from a text box changes the heading stack when it is added', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.paragraph('Bölüm', H(1))
    wb.beginTextBox()
    wb.paragraph('Kutu başlığı', H(2))
    wb.endTextBox()
    wb.paragraph('çapa', P)
    wb.paragraph('sonra', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.text, b.path])).toEqual([
    ['Bölüm', []],
    ['çapa', ['Bölüm']],
    ['Kutu başlığı', ['Bölüm']],
    ['sonra', ['Bölüm', 'Kutu başlığı']],
  ])
})
it('a text box in a cell keeps its empty paragraphs and its table as lines; its headings stay text', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.beginTextBox()
    wb.paragraph('Kutu başlığı', H(1))
    wb.paragraph('', P)
    wb.beginTable(2)
    wb.beginRow()
    cell(wb, 'a')
    cell(wb, 'b')
    wb.endRow()
    wb.beginRow()
    cell(wb, 'c')
    cell(wb, 'd')
    wb.endRow()
    wb.endTable()
    wb.endTextBox()
    wb.paragraph('hücre', P)
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.paragraph('sonra', P)
    wb.endStory()
  })
  expect(rowsOf(r)).toEqual([['hücre\nKutu başlığı\n\na | b\nc | d']])
  expect(r.blocks[1]?.path).toEqual([])
})
it('flattens a nested table as its table text: spans, covered and skipped positions are empty, end rows dropped', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.beginTable(3)
    wb.beginRow()
    wb.endRow()
    wb.beginRow()
    wb.beginCell(2)
    wb.paragraph('a', P)
    wb.endCell()
    cell(wb, 'b')
    wb.endRow()
    wb.beginRow()
    cell(wb, '')
    wb.endRow()
    wb.beginRow()
    wb.skipCells(1)
    wb.coveredCell()
    cell(wb, 'c')
    wb.endRow()
    wb.beginRow()
    wb.skipCells(0)
    cell(wb, 'd', 'e')
    wb.coveredCell(5)
    wb.endRow()
    wb.beginRow()
    cell(wb, ' ')
    wb.endRow()
    wb.endTable()
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  expect(rowsOf(r)).toEqual([['a | | b\n\n| | c\nd e']])
})
it('caps a nested span to the known columns, and to 1024 positions when they are not known', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.beginTable(2)
    wb.beginRow()
    wb.beginCell(9)
    wb.paragraph('a', P)
    wb.endCell()
    cell(wb, 'b')
    wb.endRow()
    wb.endTable()
    wb.beginTable()
    wb.beginRow()
    wb.coveredCell(5000)
    cell(wb, 'c')
    wb.endRow()
    wb.endTable()
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  const [text] = rowsOf(r)?.[0] ?? []
  const [first, second] = String(text).split('\n')
  expect(first).toBe('a | | b')
  expect(second).toBe(`${'| '.repeat(1024)}c`)
})
it('skips nothing for a skipCells count below 1 or not finite, and floors a fraction', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable()
    wb.beginRow()
    for (const n of [0, -2, 0.5, Number.NaN, Number.POSITIVE_INFINITY]) wb.skipCells(n)
    cell(wb, 'a')
    wb.endRow()
    wb.beginRow()
    wb.skipCells(1.9)
    cell(wb, 'b')
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  expect(rowsOf(r)).toEqual([
    ['a', null],
    [null, 'b'],
  ])
})
it('a nested table or a table in a text box without text adds nothing', () => {
  const empty = (wb: WordprocBuilder) => {
    wb.beginTable(1)
    wb.beginRow()
    cell(wb, ' ', '')
    wb.endRow()
    wb.endTable()
  }
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.paragraph('önce', P)
    empty(wb)
    wb.paragraph('sonra', P)
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.beginTextBox()
    empty(wb)
    wb.endTextBox()
    wb.paragraph('çapa', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => b.text)).toEqual(['önce sonra', 'çapa'])
  expect(rowsOf(r)).toEqual([['önce\nsonra']])
})
it('holds a cell text only up to what an output can show (maxOutputChars)', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      wb.beginTable(1)
      wb.beginRow()
      wb.beginCell()
      const before = retainedBytes()
      for (let i = 0; i < 64; i++) wb.paragraph(bigString(i), P)
      // Held whole, the cell would keep 64 MiB.
      expect(retainedBytes() - before).toBeLessThan(16 * MiB)
      wb.endCell()
      wb.endRow()
      expect(() => wb.endTable()).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 1000 } },
  )
  expect([r.status, r.blocks]).toEqual(['partial', []])
})
it('holds text box paragraphs only up to what an output can show (maxOutputChars)', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      wb.beginTextBox()
      for (let i = 0; i < 32; i++) wb.paragraph(bigString(i), P)
      wb.endTextBox()
      for (let i = 32; i < 64; i++) {
        wb.beginTextBox()
        wb.paragraph(bigString(i), P)
        wb.endTextBox()
      }
      // Held whole, the boxes would keep 64 MiB.
      expect(retainedBytes() - before).toBeLessThan(16 * MiB)
      expect(() => wb.paragraph('çapa', P)).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 1000 } },
  )
  expect([r.status, r.blocks.map((b) => b.text)]).toEqual(['partial', ['çapa']])
})
it('still holds the anchor of a nested text box whose inner box alone is over maxOutputChars', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      wb.beginTextBox()
      wb.beginTextBox()
      wb.paragraph('x'.repeat(30), P)
      wb.endTextBox()
      wb.paragraph('iç çapa', P)
      wb.endTextBox()
      expect(() => wb.paragraph('çapa', P)).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 20 } },
  )
  expect(r.blocks.map((b) => b.text)).toEqual(['çapa', 'iç çapa'])
})
it('holds a text box paragraph detached from the string it was cut from', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    const before = retainedBytes()
    let big: string | undefined = bigString(0, 16 * MiB)
    wb.beginTextBox()
    // A slice of 100 characters keeps its 16 MiB parent alive unless copied.
    wb.paragraph(big.slice(0, 100), P)
    wb.endTextBox()
    big = undefined
    expect(retainedBytes() - before).toBeLessThan(8 * MiB)
    wb.paragraph('çapa', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => b.text.length)).toEqual([4, 100])
})
it('lets go of what nested text boxes hold once the anchors held after it push it past maxOutputChars', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      for (let i = 0; i < 32; i++) wb.beginTextBox()
      wb.paragraph(bigString(0), P)
      // Each box's anchor, held in the box around it, comes before the 1 MiB paragraphs of the boxes inside it.
      for (let i = 1; i < 32; i++) {
        wb.endTextBox()
        wb.paragraph(bigString(i), P)
      }
      wb.endTextBox()
      // Kept whole, the boxes would hold 32 MiB.
      expect(retainedBytes() - before).toBeLessThan(16 * MiB)
      expect(() => wb.paragraph('çapa', P)).toThrow(StopReading)
    },
    { limits: { maxOutputChars: MiB } },
  )
  expect([r.status, r.blocks.map((b) => b.text)]).toEqual(['partial', ['çapa']])
})

// Fix round 1: the output limits bound nested tables and held text boxes together.
/** A flattened table of `rows` rows, each a skip of 1,024 positions and a cell 'x': about 2,000 characters a row. */
const wide = (wb: WordprocBuilder, rows: number) => {
  wb.beginTable()
  for (let i = 0; i < rows; i++) {
    wb.beginRow()
    wb.skipCells(1024)
    cell(wb, 'x')
    wb.endRow()
  }
  wb.endTable()
}
it('bounds the text held for nested tables at any depth by maxOutputChars together', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      for (let d = 0; d <= 40; d++) {
        wb.beginTable()
        wb.beginRow()
        wb.beginCell()
        if (d < 40) wide(wb, 60)
      }
      // Each level held up to maxOutputChars on its own would keep about 4 MiB.
      expect(retainedBytes() - before).toBeLessThan(MiB)
      for (let d = 40; d > 0; d--) {
        wb.endCell()
        wb.endRow()
        wb.endTable()
      }
      wb.endCell()
      wb.endRow()
      expect(() => wb.endTable()).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 100_000 } },
  )
  expect([r.status, r.blocks, r.warnings]).toEqual([
    'partial',
    [],
    [expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit: 'maxOutputChars' })],
  ])
})
it('bounds the text held for the cells of a story-level table by maxOutputChars together', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      wb.beginTable()
      wb.beginRow()
      for (let c = 0; c < 40; c++) {
        wb.beginCell()
        wide(wb, 60)
        wb.endCell()
      }
      // Each cell held up to maxOutputChars on its own would keep about 4 MiB.
      expect(retainedBytes() - before).toBeLessThan(MiB)
      wb.endRow()
      expect(() => wb.endTable()).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 100_000 } },
  )
  expect([r.status, r.blocks]).toEqual(['partial', []])
})
it('still outputs whole a table whose cells together fit maxOutputChars', () => {
  const run = (maxOutputChars: number) =>
    build(
      (wb) => {
        wb.beginStory('body')
        wb.beginTable(2)
        wb.beginRow()
        cell(wb, 'a'.repeat(40))
        wb.beginCell()
        wb.beginTable(1)
        wb.beginRow()
        cell(wb, 'b'.repeat(40))
        wb.endRow()
        wb.endTable()
        wb.endCell()
        wb.endRow()
        wb.endTable()
        wb.endStory()
      },
      { limits: { maxOutputChars } },
    )
  // The two cells and the separator between them: exactly what the limit allows; one character less cuts the table.
  const text = tt(`${'a'.repeat(40)} | ${'b'.repeat(40)}`)
  const whole = run(text.length)
  expect([whole.status, whole.text]).toEqual(['ok', text])
  expect(() => run(text.length - 1)).toThrow(StopReading)
})
it('holds a text box in a cell like the cell text: a million empty paragraphs cost no more than one', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      wb.beginTable(1)
      wb.beginRow()
      wb.beginCell()
      const before = retainedBytes()
      wb.beginTextBox()
      for (let i = 0; i < 1_000_000; i++) wb.paragraph('', P)
      wb.endTextBox()
      expect(retainedBytes() - before).toBeLessThan(4 * MiB)
      wb.paragraph('hücre', P)
      wb.endCell()
      wb.endRow()
      wb.endTable()
      wb.endStory()
    },
    { limits: { maxOutputChars: 1000 } },
  )
  expect(rowsOf(r)).toEqual([['hücre']])
})
it('holds the empty paragraphs of a text box in a cell as line breaks, which the cell line counts as one space', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      wb.beginTable(1)
      wb.beginRow()
      wb.beginCell()
      wb.beginTextBox()
      wb.paragraph('x', P)
      for (let i = 0; i < 100; i++) wb.paragraph('', P)
      wb.paragraph('son', P)
      wb.endTextBox()
      wb.paragraph('hücre', P)
      wb.endCell()
      wb.endRow()
      wb.endTable()
      wb.endStory()
    },
    // What the output needs: 'hücre x son' and the 100 line breaks its line does not show (decision 13).
    { limits: { maxOutputChars: 111 } },
  )
  expect(rowsOf(r)).toEqual([[`hücre\nx\n${'\n'.repeat(100)}son`]])
})
it('holds text box paragraphs at the story level only up to maxBlocks of them', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      wb.beginTextBox()
      for (let i = 0; i < 500_000; i++) wb.paragraph('x', P)
      wb.endTextBox()
      expect(retainedBytes() - before).toBeLessThan(4 * MiB)
      expect(() => wb.paragraph('çapa', P)).toThrow(StopReading)
    },
    { limits: { maxBlocks: 1000 } },
  )
  expect([r.status, r.blocks.length, r.blocks[0]?.text, r.blocks[999]?.text]).toEqual(['partial', 1000, 'çapa', 'x'])
})
it('a row with no position adds no line to a flattened table, as in a table block', () => {
  const rows = (wb: WordprocBuilder) => {
    wb.beginRow()
    cell(wb, 'a')
    wb.endRow()
    wb.beginRow()
    wb.endRow()
    wb.beginRow()
    wb.skipCells(0)
    wb.endRow()
    wb.beginRow()
    cell(wb, 'b')
    wb.endRow()
  }
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable(1)
    rows(wb)
    wb.endTable()
    wb.beginTable(1)
    wb.beginRow()
    wb.beginCell()
    wb.beginTable(1)
    rows(wb)
    wb.endTable()
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  expect([rowsOf(r, 0), rowsOf(r, 1)]).toEqual([[['a'], ['b']], [['a\nb']]])
})
it('compares a header table by the text of its block: it repeats a header paragraph with that text', () => {
  // One column: the text of the table is the same in every table text format.
  const r = build((wb) => {
    wb.beginStory('header')
    wb.beginTable(1)
    wb.beginRow()
    cell(wb, ' ')
    wb.endRow()
    wb.beginRow()
    cell(wb, 'a')
    wb.endRow()
    wb.beginRow()
    cell(wb, 'b', 'c')
    wb.endRow()
    wb.endTable()
    wb.endStory()
    wb.beginStory('header')
    wb.paragraph('a\nb c', P)
    wb.endStory()
  })
  expect(r.blocks.map((b) => [b.kind, b.text])).toEqual([['table', 'a\nb c']])
})
it('which header stories repeat does not depend on tableText: a table is compared by its text in the default format', () => {
  const kinds = (['tab', 'pipe', 'csv'] as const).map((tableText) =>
    build(
      (wb) => {
        wb.beginStory('header')
        wb.paragraph('a | b', P)
        wb.endStory()
        wb.beginStory('header')
        wb.beginTable(2)
        wb.beginRow()
        cell(wb, 'a')
        cell(wb, 'b')
        wb.endRow()
        wb.endTable()
        wb.endStory()
      },
      { tableText },
    ).blocks.map((b) => b.kind),
  )
  expect(kinds[1]).toEqual(kinds[0])
  expect(kinds[2]).toEqual(kinds[0])
  // In the tab default the table's text is 'a\tb', not the paragraph's 'a | b': both stay. (With ' | ' as the default,
  // the table was taken for a repeat of the first header and left out.)
  expect(kinds[0]).toEqual(['paragraph', 'table'])
})
it('costs a paragraph a text box holds at the story level its length plus the block separator', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      wb.beginTextBox()
      for (let i = 0; i < 1_000_000; i++) wb.paragraph('x', P)
      wb.endTextBox()
      // 100,000 paragraphs held (9 MiB); counted by length alone, 300,000 (27 MiB).
      expect(retainedBytes() - before).toBeLessThan(16 * MiB)
      expect(() => wb.paragraph('çapa', P)).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 300_000 } },
  )
  // 'çapa' and 99,998 of them fill the output: 4 + 99,998 × 3 characters.
  expect([r.status, r.blocks.length]).toEqual(['partial', 99_999])
})

// Fix round 2: what waits in a cell and pending joins count in the budget; the paragraph that reports a cut is kept.
/** Opens `depth` nested tables, each with a row and a cell; `fill` runs in each new cell. Closes them with `close`. */
const nest = (wb: WordprocBuilder, depth: number, fill: (d: number) => void) => {
  for (let d = 0; d < depth; d++) {
    wb.beginTable()
    wb.beginRow()
    wb.beginCell()
    fill(d)
  }
}
const close = (wb: WordprocBuilder, depth: number, each: () => void = () => {}) => {
  for (let d = depth - 1; d > 0; d--) {
    each()
    wb.endCell()
    wb.endRow()
    wb.endTable()
  }
  each()
  wb.endCell()
  wb.endRow()
  expect(() => wb.endTable()).toThrow(StopReading)
}
it('counts the text boxes waiting in the cells around a nested table in its budget', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      nest(wb, 40, () => {
        wb.beginTextBox()
        wide(wb, 60)
        wb.endTextBox()
      })
      // Each level held up to maxOutputChars in its box would keep about 4 MiB.
      expect(retainedBytes() - before).toBeLessThan(MiB)
      close(wb, 40)
    },
    { limits: { maxOutputChars: 100_000 } },
  )
  expect([r.status, r.blocks]).toEqual(['partial', []])
})
it('counts the pending joins of the cells around a text box in its budget', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      nest(wb, 40, (d) => {
        wb.paragraph(bigString(d, 100_000), P, { joinNext: true })
        wb.beginTextBox()
      })
      // Each level held a join of maxOutputChars characters: about 4 MiB.
      expect(retainedBytes() - before).toBeLessThan(MiB)
      close(wb, 40, () => wb.endTextBox())
    },
    { limits: { maxOutputChars: 100_000 } },
  )
  expect([r.status, r.blocks]).toEqual(['partial', []])
})
it('counts a pending join and the boxes waiting at the story level in the budget of a text box there', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      for (let d = 0; d < 40; d++) {
        wb.paragraph(bigString(d, 100_000), P, { joinNext: true })
        wb.beginTextBox()
      }
      expect(retainedBytes() - before).toBeLessThan(MiB)
      for (let d = 0; d < 40; d++) wb.endTextBox()
      expect(() => wb.endStory()).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 100_000 } },
  )
  // The story's own join fits; what the first box holds is past maxOutputChars.
  expect([r.status, r.blocks.length]).toEqual(['partial', 1])
})
it('bounds tables in cells of a story-level text box whose boxes wait in their cells', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      const before = retainedBytes()
      wb.beginTextBox()
      for (let d = 0; d < 40; d++) {
        wb.beginTextBox()
        wide(wb, 60)
        wb.endTextBox()
        wb.beginTable()
        wb.beginRow()
        wb.beginCell()
      }
      expect(retainedBytes() - before).toBeLessThan(MiB)
      for (let d = 0; d < 40; d++) {
        wb.endCell()
        wb.endRow()
        wb.endTable()
      }
      wb.endTextBox()
      expect(() => wb.endStory()).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 100_000 } },
  )
  expect(r.status).toBe('partial')
})
it('counts no pending join that has no text yet in the budget of a text box: its text fits whole', () => {
  for (const inBox of [false, true])
    for (const join of ['', '\u00ad']) {
      const r = build(
        (wb) => {
          wb.beginStory('footnote')
          if (inBox) wb.beginTextBox()
          wb.paragraph(join, P, { joinNext: true })
          wb.beginTextBox()
          wb.paragraph('Ünlü kelime', P)
          wb.endTextBox()
          if (inBox) wb.endTextBox()
          wb.endStory()
        },
        { limits: { maxOutputChars: 11, maxBlocks: 1 } },
      )
      expect([r.status, r.text]).toEqual(['ok', 'Ünlü kelime'])
    }
})
describe('keeps the text box paragraph that reports a cut (spec §9)', () => {
  const truncated = (limit: string) => [expect.objectContaining({ code: 'OUTPUT_TRUNCATED', limit })]
  /** build, where `fn` must end with StopReading: the call that adds the paragraph past the limit throws it. */
  const stops = (fn: (wb: WordprocBuilder) => void, opts: ExtractOptions) =>
    build((wb) => expect(() => fn(wb)).toThrow(StopReading), opts)
  const box = (wb: WordprocBuilder, ...texts: string[]) => {
    wb.beginTextBox()
    for (const t of texts) wb.paragraph(t, P)
    wb.endTextBox()
  }
  it('one paragraph past maxBlocks, with an empty anchor or none', () => {
    for (const anchor of [true, false]) {
      const r = stops(
        (wb) => {
          wb.beginStory('body')
          box(wb, 'x0', 'x1', 'x2', 'x3')
          if (anchor) wb.paragraph('', P)
          wb.endStory()
        },
        { limits: { maxBlocks: 3 } },
      )
      expect([r.status, r.text, r.warnings]).toEqual(['partial', 'x0\n\nx1\n\nx2', truncated('maxBlocks')])
    }
  })
  it('with maxBlocks 0', () => {
    const r = stops(
      (wb) => {
        wb.beginStory('body')
        box(wb, 'x')
        wb.endStory()
      },
      { limits: { maxBlocks: 0 } },
    )
    expect([r.status, r.blocks, r.warnings]).toEqual(['partial', [], truncated('maxBlocks')])
  })
  it('one paragraph past maxOutputChars, as the first block of the output', () => {
    const r = stops(
      (wb) => {
        wb.beginStory('body')
        box(wb, 'abcd', 'e')
        wb.paragraph('', P)
        wb.endStory()
      },
      { limits: { maxOutputChars: 5 } },
    )
    expect([r.status, r.text, r.warnings]).toEqual(['partial', 'abcd', truncated('maxOutputChars')])
  })
  it('one paragraph past maxOutputChars after the pending join that anchors it', () => {
    const r = stops(
      (wb) => {
        wb.beginStory('body')
        wb.paragraph('abcd', P, { joinNext: true })
        box(wb, 'e')
        wb.paragraph('', P)
        wb.endStory()
      },
      { limits: { maxOutputChars: 4 } },
    )
    expect([r.status, r.text, r.warnings]).toEqual(['partial', 'abcd', truncated('maxOutputChars')])
  })
  it('when nested boxes are let go of at their anchor', () => {
    const r = stops(
      (wb) => {
        wb.beginStory('body')
        wb.beginTextBox()
        box(wb, 'in0', 'in1', 'in2')
        wb.paragraph('a', P)
        wb.endTextBox()
        wb.paragraph('', P)
        wb.endStory()
      },
      { limits: { maxBlocks: 3 } },
    )
    expect([r.status, r.text, r.warnings]).toEqual(['partial', 'a\n\nin0\n\nin1', truncated('maxBlocks')])
  })
  it('one paragraph past maxOutputChars when nested boxes are placed at an empty anchor', () => {
    const r = stops(
      (wb) => {
        wb.beginStory('body')
        wb.beginTextBox()
        box(wb, 'abcd', 'e')
        wb.paragraph('', P)
        wb.endTextBox()
        wb.paragraph('', P)
        wb.endStory()
      },
      { limits: { maxOutputChars: 5 } },
    )
    expect([r.status, r.text, r.warnings]).toEqual(['partial', 'abcd', truncated('maxOutputChars')])
  })
})
it('outputs whole a document whose limits are just what it needs, and reports any limit below (2,000 programs)', () => {
  // A seeded generator of nested paragraphs, joins, text boxes and tables in body and footnote stories (a header or
  // footer story taken back as a repeat gives its share back only at its end).
  let seed = 7
  const next = () => {
    seed = (seed * 1103515245 + 12345) % 2147483648
    return seed / 2147483648
  }
  const pick = <T>(a: readonly T[]): T => a[Math.floor(next() * a.length)] as T
  const texts = ['', ' ', '­', 'a', 'b c', 'x\ny', 'Ünlü kelime', '|', 'aa\n\nbb']
  type Call = (wb: WordprocBuilder) => void
  const flow = (calls: Call[], depth: number, n: number): void => {
    for (let i = 0; i < n; i++) {
      const c = next()
      if (c < 0.55 || depth >= 3) {
        const text = pick(texts)
        const joinNext = next() < 0.25
        calls.push((wb) => wb.paragraph(text, P, { joinNext }))
      } else if (c < 0.8) {
        calls.push((wb) => wb.beginTable())
        for (let row = Math.floor(next() * 3); row > 0; row--) {
          calls.push((wb) => wb.beginRow())
          for (let cell = 1 + Math.floor(next() * 3); cell > 0; cell--) {
            calls.push((wb) => wb.beginCell())
            flow(calls, depth + 1, Math.floor(next() * 3))
            calls.push((wb) => wb.endCell())
          }
          calls.push((wb) => wb.endRow())
        }
        calls.push((wb) => wb.endTable())
      } else {
        calls.push((wb) => wb.beginTextBox())
        flow(calls, depth + 1, Math.floor(next() * 4))
        calls.push((wb) => wb.endTextBox())
      }
    }
  }
  const run = (calls: Call[], opts: ExtractOptions = {}) =>
    build((wb) => {
      try {
        for (const call of calls) call(wb)
      } catch (e) {
        if (!(e instanceof StopReading)) throw e
      }
    }, opts)
  let checked = 0
  for (let p = 0; p < 2000; p++) {
    const calls: Call[] = []
    for (let s = 1 + Math.floor(next() * 2); s > 0; s--) {
      const part = pick(['body', 'footnote'] as const)
      calls.push((wb) => wb.beginStory(part))
      flow(calls, 0, 1 + Math.floor(next() * 5))
      calls.push((wb) => wb.endStory())
    }
    const full = run(calls)
    if (full.status !== 'ok' || full.blocks.length === 0) continue
    checked++
    // What it needs: its text and the line breaks its tables hold in rows beyond it (extraChars, decision 13).
    let chars = full.text.length
    for (const b of full.blocks)
      if (b.kind === 'table') for (const c of b.rows.flat()) if (typeof c === 'string') chars += extraChars(c)
    const blocks = full.blocks.length
    const exact = run(calls, { limits: { maxOutputChars: chars, maxBlocks: blocks } })
    expect([exact.status, exact.text]).toEqual(['ok', full.text])
    // Any limit below what it needs cuts it, and the cut is reported.
    expect(run(calls, { limits: { maxOutputChars: Math.floor(next() * chars) } }).status).toBe('partial')
    expect(run(calls, { limits: { maxBlocks: Math.floor(next() * blocks) } }).status).toBe('partial')
  }
  expect(checked).toBeGreaterThan(1000)
})

// DOCX-24: a nested table's text is passed up without being read again, and gives the output it gave before.
it('passes the text of nested tables on without reading it again: the characters read do not grow with the depth', () => {
  const text = 'kelime '.repeat(2000)
  /** The characters given to TextBuffer.append while `text` is written in the innermost of `depth` nested tables. */
  const read = (depth: number): number => {
    const append = vi.spyOn(TextBuffer.prototype, 'append')
    const r = build((wb) => {
      wb.beginStory('body')
      for (let d = 0; d < depth; d++) {
        wb.beginTable()
        wb.beginRow()
        wb.beginCell()
      }
      wb.paragraph(text, P)
      for (let d = 0; d < depth; d++) {
        wb.endCell()
        wb.endRow()
        wb.endTable()
      }
      wb.endStory()
    })
    const chars = append.mock.calls.reduce((n, [raw]) => n + raw.length, 0)
    append.mockRestore()
    expect([r.status, r.text]).toEqual(['ok', text.trim()])
    return chars
  }
  // Once, into the innermost cell: 2.4.0 read it twice more at each level (236 more times at depth 119).
  expect([read(1), read(2), read(60), read(119)]).toEqual([14_000, 14_000, 14_000, 14_000])
})
it('gives nested tables three deep the text it gave before: rows are lines in `rows`, deeper ones spaces', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      wb.beginTable()
      wb.beginRow()
      wb.beginCell()
      wb.paragraph('dış', P)
      wb.beginTable()
      wb.beginRow()
      wb.beginCell()
      wb.paragraph('a1\na2', P)
      wb.beginTable()
      wb.beginRow()
      cell(wb, 'b1')
      cell(wb, 'b2')
      wb.endRow()
      wb.beginRow()
      wb.skipCells(1)
      cell(wb, 'b3', 'b4')
      wb.endRow()
      wb.endTable()
      wb.beginTextBox()
      wb.paragraph('kutu1', P)
      wb.paragraph('', P)
      wb.paragraph('kutu2', P)
      wb.endTextBox()
      wb.paragraph('a3', P, { joinNext: true })
      wb.paragraph('\na4', P)
      wb.endCell()
      cell(wb, 'A2')
      wb.endRow()
      wb.beginRow()
      cell(wb, ' ')
      cell(wb, 'A3')
      wb.endRow()
      wb.endTable()
      wb.paragraph('son', P)
      wb.endCell()
      wb.endRow()
      wb.endTable()
      wb.endStory()
    },
    { tableText: 'pipe' },
  )
  expect(rowsOf(r)).toEqual([['dış\na1 a2 b1 | b2 | b3 b4 a3 a4 kutu1 kutu2 | A2\n| A3\nson']])
  // The outer table's line escapes the '|' of the cell's flattened table (tableText 'pipe').
  expect(r.text).toBe('dış a1 a2 b1 \\| b2 \\| b3 b4 a3 a4 kutu1 kutu2 \\| A2 \\| A3 son')
})
it('a nested table cut at its room does not close the cell around it to the text box waiting there (no silent cut)', () => {
  const r = build(
    (wb) => {
      wb.beginStory('body')
      wb.paragraph('önce', P)
      wb.beginTable()
      wb.beginRow()
      wb.beginCell()
      wb.beginTextBox()
      wb.paragraph('kutu-metni-1234', P)
      wb.endTextBox()
      wb.beginTable()
      wb.beginRow()
      cell(wb, 'icerdeki tablo')
      wb.endRow()
      wb.endTable()
      wb.endCell()
      wb.endRow()
      expect(() => wb.endTable()).toThrow(StopReading)
    },
    { limits: { maxOutputChars: 20 } },
  )
  // The nested table has room for 5 characters (20, less the 15 of the box that waits) and is cut at 6. With the box
  // the cell has 22: its row is cut and reported. A cell closed at the nested table's cut would show 'icerde' alone.
  expect([r.status, r.text, r.warnings.map((w) => w.limit)]).toEqual(['partial', 'önce', ['maxOutputChars']])
})
it('a nested table past the output limit fails in error mode as it did, wherever it is cut', () => {
  const run = (maxOutputChars: number): unknown => {
    const out = new ResultBuilder(
      'docx',
      resolveOptions({ limits: { maxOutputChars }, onOutputLimit: 'error', tableText: 'pipe' }),
    )
    const wb = new WordprocBuilder(out)
    try {
      wb.beginStory('body')
      wb.beginTable()
      wb.beginRow()
      wb.beginCell()
      wb.beginTable()
      wb.beginRow()
      cell(wb, 'icerdeki tablo')
      cell(wb, 'ikinci')
      wb.endRow()
      wb.endTable()
      wb.endCell()
      wb.endRow()
      wb.endTable()
      wb.endStory()
    } catch (err) {
      return err
    }
    return out.finish({}).text
  }
  // The cell's flattened table is 23 characters; the outer table's line escapes its '|' (tableText 'pipe'): 24.
  for (const max of [0, 5, 13, 22, 23])
    expect(run(max)).toMatchObject({ name: 'DocError', code: 'LIMIT_EXCEEDED', limit: 'maxOutputChars' })
  expect(run(24)).toBe('icerdeki tablo \\| ikinci')
})
it('a nested cell that holds only line breaks, blanks or deleted characters is an empty position', () => {
  const r = build((wb) => {
    wb.beginStory('body')
    wb.beginTable()
    wb.beginRow()
    wb.beginCell()
    wb.beginTable()
    wb.beginRow()
    cell(wb, 'a')
    cell(wb, '\n \t', '\u00ad', '\r\n')
    cell(wb, 'b\r', '\nc')
    cell(wb, '\u200b')
    wb.endRow()
    wb.beginRow()
    cell(wb, ' ', '')
    wb.endRow()
    wb.beginRow()
    cell(wb, '\n')
    cell(wb, 'd')
    wb.endRow()
    wb.endTable()
    wb.endCell()
    wb.endRow()
    wb.endTable()
    wb.endStory()
  })
  // The lines are 'a |  | b c', '' and ' | d' (tableLine); the cell that holds them trims each and joins its blanks.
  expect(rowsOf(r)).toEqual([['a | | b c\n\n| d']])
})
