// Only the scheduler's yield lets AbortSignal.timeout fire here: the ZIP data is stored, and inflateRaw (fflate's
// inflateSync) is synchronous, so nothing in the reading itself waits for a macrotask (D11).
import { inflateSync } from 'fflate'
import { extract } from '../../src/index.ts'
import { longDocument, SAMPLE_FORMATS } from '../helpers/samples.ts'

const inflateRaw = (c: Uint8Array, size: number) => inflateSync(c, { out: new Uint8Array(size + 1) })

it.each(SAMPLE_FORMATS)(
  '%s: a 10 ms timeout rejects with its TimeoutError through the scheduler alone',
  {
    timeout: 60_000,
  },
  async (f) => {
    const doc = await longDocument(f)
    await expect(extract(doc, { inflateRaw, signal: AbortSignal.timeout(10) })).rejects.toMatchObject({
      name: 'TimeoutError',
    })
  },
)
