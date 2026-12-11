// Ek A O3: external relationships are never followed and the network is never touched (spec §9).
import { extract } from '../../src/index.ts'
import { buildPptx, shape } from '../helpers/pptx.ts'

it('O3: never touches the network, even with external relationships', async () => {
  const stubs = { fetch: vi.fn(), WebSocket: vi.fn(), XMLHttpRequest: vi.fn() }
  for (const [k, v] of Object.entries(stubs)) vi.stubGlobal(k, v)
  try {
    const r = await extract(
      buildPptx({
        slides: [
          {
            shapes: shape.title('A') + shape.picture(),
            rels: [
              {
                id: 'rIdImg',
                type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
                target: 'https://example.invalid/a.png',
                external: true,
              },
              {
                id: 'rIdOle',
                type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject',
                target: 'file:///etc/passwd',
                external: true,
              },
            ],
          },
        ],
      }),
    )
    expect([r.status, r.text]).toEqual(['ok', 'A'])
    for (const v of Object.values(stubs)) expect(v).not.toHaveBeenCalled()
  } finally {
    vi.unstubAllGlobals()
  }
})
