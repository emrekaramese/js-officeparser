import { columnOf, parseRef } from '../../../../src/formats/xlsx/sheet.ts'

it.each([
  ['A', 1],
  ['a', 1],
  ['Z', 26],
  ['AA', 27],
  ['ZZ', 702],
  ['XFD', 16384],
  ['xfd', 16384],
  ['XFE', undefined],
  ['AAAA', undefined],
  ['', undefined],
  ['A1', undefined],
  ['Ç', undefined],
] as const)('columnOf(%j) is %s', (letters, column) => {
  expect(columnOf(letters)).toBe(column)
})

it.each([
  ['A1', { row: 1, column: 1 }],
  ['b3', { row: 3, column: 2 }],
  ['XFD1048576', { row: 1_048_576, column: 16_384 }],
  ['A0', undefined],
  ['A1048577', undefined],
  ['XFE1', undefined],
  ['1A', undefined],
  ['A', undefined],
  ['A1B', undefined],
  ['', undefined],
] as const)('parseRef(%j) is %j', (ref, cell) => {
  expect(parseRef(ref)).toEqual(cell)
})

// Decision 51: leading zeros are digits; a sign, '$', white space or a fourth letter is no ref.
it.each([
  ['A01', { row: 1, column: 1 }],
  ['xfd0001048576', { row: 1_048_576, column: 16_384 }],
  ['$A$1', undefined],
  ['A$1', undefined],
  [' A1', undefined],
  ['A1 ', undefined],
  ['A+1', undefined],
  ['A-1', undefined],
  ['AAAA1', undefined],
  ['Ç1', undefined],
  ['A99999999999999999999', undefined],
] as const)('parseRef(%j) is %j', (ref, cell) => {
  expect(parseRef(ref)).toEqual(cell)
})
