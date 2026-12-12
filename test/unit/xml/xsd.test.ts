import { isOn } from '../../../src/xml/xsd.ts'

it.each([
  [undefined, true],
  ['1', true],
  ['true', true],
  ['on', true],
  [' true ', true],
  ['', true],
  ['0', false],
  ['false', false],
  ['off', false],
  [' off ', false],
] as const)('isOn(%j) is %s', (value, on) => expect(isOn(value)).toBe(on))
