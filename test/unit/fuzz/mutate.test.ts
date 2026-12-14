// test/unit/fuzz/mutate.test.ts
import { attrSpans, elementSpans, mutateXml } from '../../helpers/mutate.ts'

const XML = '<?xml version="1.0"?><r><a x="1"><b/>t</a><c y="2">u</c></r>'
const body = (m: Parameters<typeof mutateXml>[1]): string => mutateXml(XML, m).slice('<?xml version="1.0"?>'.length)

it('finds the span of every element and of every attribute value', () => {
  expect(elementSpans(XML)).toEqual([
    [21, 60],
    [24, 42],
    [33, 37],
    [42, 56],
  ])
  expect(attrSpans(XML)).toEqual([
    [15, 18],
    [30, 31],
    [48, 49],
  ])
  // a tag that closes nothing is ignored; a ">" inside an attribute value does not end the tag
  expect(elementSpans('<a><b></a></b><c/>')).toEqual([
    [0, 10],
    [14, 18],
  ])
  expect(elementSpans('<a t="x>y"><b/></a>')).toEqual([
    [0, 19],
    [11, 15],
  ])
  expect(elementSpans('text only')).toEqual([])
})
it('deletes, duplicates and moves whole elements, never the root', () => {
  expect(body({ kind: 'delete', index: 0 })).toBe('<r><c y="2">u</c></r>')
  expect(body({ kind: 'delete', index: 1 })).toBe('<r><a x="1">t</a><c y="2">u</c></r>')
  expect(body({ kind: 'delete', index: 3 })).toBe('<r><c y="2">u</c></r>') // the index wraps around
  expect(body({ kind: 'duplicate', index: 1, times: 0 })).toBe('<r><a x="1"><b/><b/>t</a><c y="2">u</c></r>')
  expect(body({ kind: 'duplicate', index: 2, times: 2 })).toBe(`<r><a x="1"><b/>t</a>${'<c y="2">u</c>'.repeat(4)}</r>`)
  expect(body({ kind: 'move', index: 2, to: 0 })).toBe('<r><c y="2">u</c><a x="1"><b/>t</a></r>')
  expect(body({ kind: 'move', index: 1, to: 0 })).toBe('<r><b/><a x="1">t</a><c y="2">u</c></r>')
  // an element does not move into itself, and moving it to where it is changes nothing
  expect(body({ kind: 'move', index: 0, to: 1 })).toBe('<r><a x="1"><b/>t</a><c y="2">u</c></r>')
  expect(body({ kind: 'move', index: 0, to: 2 })).toBe('<r><a x="1"><b/>t</a><c y="2">u</c></r>')
})
it('replaces an attribute value and cuts raw characters', () => {
  expect(mutateXml(XML, { kind: 'attr', index: 0, value: '9' })).toBe(
    '<?xml version="9"?><r><a x="1"><b/>t</a><c y="2">u</c></r>',
  )
  expect(body({ kind: 'attr', index: 1, value: '' })).toBe('<r><a x=""><b/>t</a><c y="2">u</c></r>')
  expect(body({ kind: 'attr', index: 2, value: 'zz' })).toBe('<r><a x="1"><b/>t</a><c y="zz">u</c></r>')
  expect(body({ kind: 'cut', from: 24, length: 3 })).toBe('<r>x="1"><b/>t</a><c y="2">u</c></r>')
  expect(body({ kind: 'cut', from: 1000, length: 70 })).toBe('<r>1"><b/>t</a><c y="2">u</c></r>')
})
it('leaves alone what it cannot mutate', () => {
  expect(mutateXml('<a/>', { kind: 'delete', index: 5 })).toBe('<a/>')
  expect(mutateXml('<a>t</a>', { kind: 'attr', index: 0, value: 'v' })).toBe('<a>t</a>')
})
