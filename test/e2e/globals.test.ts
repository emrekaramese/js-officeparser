// Ek A A6: an extraction leaves the global object and the built-in prototypes as it found them (spec §9).
import { extract } from '../../src/index.ts'
import { buildPptx, shape } from '../helpers/pptx.ts'

it('A6: touches no globals or built-in prototypes', async () => {
  const snap = () => [
    Object.getOwnPropertyNames(globalThis).sort().join(),
    Object.getOwnPropertyNames(Map.prototype).join(),
    Object.getOwnPropertyNames(Object.prototype).join(),
  ]
  const before = snap()
  await extract(buildPptx({ slides: [{ shapes: shape.title('x') }] }))
  expect(snap()).toEqual(before)
})
