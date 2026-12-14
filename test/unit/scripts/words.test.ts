// The word comparisons of scripts/words.mjs: the oracle's multiset difference and the rules that take the known
// differences of LibreOffice's direct export out of it. Pure functions: no process is started.
import { agreed, directGap, lettered, missingWordsLoose, stripListLabels, without } from '../../../scripts/words.mjs'

it('takes words out of a list one occurrence at a time', () => {
  expect(without(['b', 'a', 'b', 'c', 'b'], ['b', 'c', 'z', 'b'])).toEqual(['a', 'b'])
  expect(without(['1', '1'], [])).toEqual(['1', '1'])
})
it('strips the byte order mark and the list label that starts a line, and nothing that only looks like one', () => {
  const text =
    '\uFEFF   Introduction\n    • First bullet\n        ◦ Nested\n    1. First step\n    2) Second\n   iv. Fourth\n   B. Letter\n2024 was a year\n- dash item\n3.14 is pi\nA.B. Smith'
  expect(stripListLabels(text)).toBe(
    '   Introduction\nFirst bullet\nNested\nFirst step\nSecond\nFourth\nLetter\n2024 was a year\ndash item\n3.14 is pi\nA.B. Smith',
  )
})
it('finds a word that carries a note anchor, once per unused occurrence of the word', () => {
  expect(
    missingWordsLoose('Eto ochen prostoy text so snoskoy\n\nsnoska', 'Eto ochen prostoy1 text so snoskoy'),
  ).toEqual([])
  expect(missingWordsLoose('a footnote and an endnote', 'a footnote1 and an endnotei')).toEqual([])
  expect(missingWordsLoose('note note note', 'note12 noteiv notexix note')).toEqual(['notexix'])
  expect(missingWordsLoose('prostoy', 'prostoy prostoy1')).toEqual(['prostoy1'])
  // an ending that is a number or a numeral does not make a word of what is left
  expect(missingWordsLoose('ta', 'valid mix x2 b14')).toEqual(['valid', 'mix', 'x2', 'b14'])
  expect(missingWordsLoose('x b', 'valid mix x2 b14')).toEqual(['valid', 'mix'])
})
it('keeps the words that hold a letter', () => {
  expect(lettered(['42', 'a1', '2024', 'öğün', '٣'])).toEqual(['a1', 'öğün'])
})
it('compares with the direct export after its known differences are taken out', () => {
  expect(
    directGap('First step\nSecond step', '\uFEFF    1. First step\n    2. Second step\n', { family: 'writer' }),
  ).toEqual([])
  expect(directGap('kept text', 'kept removed text', { family: 'writer', deleted: 'removed' })).toEqual([])
  expect(directGap('kept text', 'kept removed removed text', { family: 'writer', deleted: 'removed' })).toEqual([
    'removed',
  ])
  expect(directGap('Kalem 3 19% 2024-01-15', 'Kalem\t3\t0.19\t45306\tEksik', { family: 'calc' })).toEqual(['eksik'])
  expect(directGap('Kalem 3', 'Kalem\t3\t0.19', { family: 'writer' })).toEqual(['0', '19'])
})
it('keeps the words at least two lists hold, as often as the second of them holds each', () => {
  expect(agreed([['a', 'b', 'b'], ['b', 'c', 'b', 'b'], ['a']])).toEqual(['a', 'b', 'b'])
  expect([agreed([['a', 'b']]), agreed([])]).toEqual([[], []])
})
