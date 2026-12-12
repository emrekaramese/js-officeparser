import type { WordprocSink } from '../../../src/formats/wordproc/builder.ts'
import { Recorder, replay } from '../../../src/xml/recorder.ts'

const P = { kind: 'paragraph' } as const

/** A sink that writes down each call it gets, as [method, ...args]. */
function calls(): { sink: WordprocSink; calls: unknown[] } {
  const list: unknown[] = []
  const sink = new Proxy({} as WordprocSink, {
    get:
      (_, m) =>
      (...args: unknown[]) =>
        list.push([m, ...args]),
  })
  return { sink, calls: list }
}

it('records calls in order and stops after the event that spends the shared budget, closing what is open', () => {
  const budget = { chars: 10, events: 100, blocks: 100, entries: 0 }
  const a = new Recorder(budget)
  a.paragraph('a'.repeat(8), P)
  a.beginTable(2)
  a.beginRow()
  a.beginCell()
  a.paragraph('b'.repeat(8), P)
  a.paragraph('c', P)
  a.endCell()
  const b = new Recorder(budget)
  b.paragraph('d', P)
  expect(a.events).toEqual([
    ['paragraph', 'a'.repeat(8), P],
    ['beginTable', 2],
    ['beginRow'],
    ['beginCell'],
    ['paragraph', 'b'.repeat(8), P],
    ['endCell'],
    ['endRow'],
    ['endTable'],
  ])
  expect([a.cut, b.events, b.cut]).toEqual(['maxOutputChars', [], 'maxOutputChars'])
  const calls: unknown[] = []
  replay(
    a.events,
    new Proxy({} as never, {
      get:
        (_, m) =>
        (...args: unknown[]) =>
          calls.push([m, ...args]),
    }),
  )
  expect(calls).toEqual(a.events)
})
it('every event spends the shared event budget, so empty cells cannot pile up', () => {
  const r = new Recorder({ chars: 1e9, events: 50, blocks: 100, entries: 0 })
  r.beginTable()
  r.beginRow()
  for (let i = 0; i < 200_000; i++) {
    r.beginCell()
    r.endCell()
  }
  r.endRow()
  r.endTable()
  expect(r.events).toHaveLength(54) // 51 recorded (the 51st spends the budget), then endCell, endRow, endTable
  expect(r.events.slice(-3)).toEqual([['endCell'], ['endRow'], ['endTable']])
  expect(r.cut).toBe('maxBlocks')
})

describe('Recorder', () => {
  it('records the arguments as they were passed, every sink method included', () => {
    const r = new Recorder({ chars: 100, events: 100, blocks: 100, entries: 0 })
    const flags = { hidden: true, joinNext: false }
    const heading = { kind: 'heading', level: 2 } as const
    r.paragraph('a', heading, flags)
    r.beginTable()
    r.beginRow()
    r.skipCells(2)
    r.beginCell(3)
    r.beginTextBox()
    r.paragraph('', P)
    r.endTextBox()
    r.endCell()
    r.coveredCell()
    r.coveredCell(2)
    r.endRow()
    r.endTable()
    const recorded = [
      ['paragraph', 'a', heading, flags],
      ['beginTable'],
      ['beginRow'],
      ['skipCells', 2],
      ['beginCell', 3],
      ['beginTextBox'],
      ['paragraph', '', P],
      ['endTextBox'],
      ['endCell'],
      ['coveredCell'],
      ['coveredCell', 2],
      ['endRow'],
      ['endTable'],
    ]
    // toStrictEqual: no argument was added (an undefined `columns`, say).
    expect(r.events).toStrictEqual(recorded)
    expect(r.cut).toBeUndefined()
    const { sink, calls: replayed } = calls()
    replay(r.events, sink)
    expect(replayed).toStrictEqual(recorded)
  })
  it('a budget brought to exactly zero is not spent: the event after it cuts', () => {
    const budget = { chars: 3, events: 3, blocks: 100, entries: 7 }
    const r = new Recorder(budget)
    r.paragraph('abc', P)
    r.paragraph('', P)
    r.beginTextBox()
    expect([r.cut, budget]).toEqual([undefined, { chars: 0, events: 0, blocks: 99, entries: 7 }])
    r.paragraph('', P)
    expect(r.events).toEqual([
      ['paragraph', 'abc', P],
      ['paragraph', '', P],
      ['beginTextBox'],
      ['paragraph', '', P],
      ['endTextBox'],
    ])
    // The closing events spend nothing; nothing is recorded or spent once cut.
    r.paragraph('x', P)
    r.endTextBox()
    expect([r.cut, budget, r.events.length]).toEqual(['maxBlocks', { chars: 0, events: -1, blocks: 99, entries: 7 }, 5])
  })
  it('closes the open containers innermost first: a text box in a cell of a table in a text box', () => {
    const r = new Recorder({ chars: 4, events: 100, blocks: 100, entries: 0 })
    r.beginTextBox()
    r.beginTable(1)
    r.beginRow()
    r.beginCell()
    r.beginTextBox()
    r.paragraph('12345', P)
    expect(r.events.slice(6)).toEqual([['endTextBox'], ['endCell'], ['endRow'], ['endTable'], ['endTextBox']])
    expect(r.cut).toBe('maxOutputChars')
  })
  it('a recorder that finds the budget spent records nothing; both spent is maxOutputChars', () => {
    const events = new Recorder({ chars: 5, events: -1, blocks: 100, entries: 0 })
    events.beginTable()
    expect([events.events, events.cut]).toEqual([[], 'maxBlocks'])
    const both = new Recorder({ chars: -1, events: -1, blocks: 100, entries: 0 })
    both.paragraph('', P)
    expect([both.events, both.cut]).toEqual([[], 'maxOutputChars'])
    // A recorder never called is not cut, however spent the budget is.
    expect(new Recorder({ chars: -1, events: -1, blocks: 100, entries: 0 }).cut).toBeUndefined()
  })
  it('the event that spends both budgets cuts at maxOutputChars', () => {
    const r = new Recorder({ chars: 1, events: 0, blocks: 100, entries: 0 })
    r.paragraph('ab', P)
    expect([r.events, r.cut]).toEqual([[['paragraph', 'ab', P]], 'maxOutputChars'])
  })
})
