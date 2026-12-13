import { columnOf } from '../../../../src/formats/xlsx/sheet.ts'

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
