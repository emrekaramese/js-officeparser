// test/unit/scripts/workerd-smoke.test.ts
import { configOf } from '../../../scripts/workerd-smoke.mjs'

it("writes the worker's modules and bindings as Cap'n Proto text", () => {
  expect(
    configOf({
      names: ['a.docx', 'b "x".pptx'],
      modules: ['index.js', 'read-1a2b.js'],
      compatibilityDate: '2026-12-10',
    }),
  ).toBe(
    [
      'using Workerd = import "/workerd/workerd.capnp";',
      '',
      'const config :Workerd.Config = (',
      '  services = [ (name = "smoke", worker = .smoke) ],',
      ');',
      '',
      'const smoke :Workerd.Worker = (',
      '  modules = [',
      '    (name = "worker.mjs", esModule = embed "worker.mjs"),',
      '    (name = "dist/index.js", esModule = embed "dist/index.js"),',
      '    (name = "dist/read-1a2b.js", esModule = embed "dist/read-1a2b.js"),',
      '  ],',
      '  bindings = [',
      '    (name = "NAMES", json = "[\\"a.docx\\",\\"b \\\\\\"x\\\\\\".pptx\\"]"),',
      '    (name = "F0", data = embed "fixtures/a.docx"),',
      '    (name = "S0", text = embed "snapshots/a.docx.json"),',
      '    (name = "F1", data = embed "fixtures/b \\"x\\".pptx"),',
      '    (name = "S1", text = embed "snapshots/b \\"x\\".pptx.json"),',
      '  ],',
      '  compatibilityDate = "2026-12-10",',
      ');',
      '',
    ].join('\n'),
  )
})

it('binds the long documents after the fixtures when it is given them', () => {
  const o = { names: ['a.docx'], modules: ['index.js'], compatibilityDate: '2026-12-11' }
  expect(configOf(o)).not.toContain('"LONG"')
  expect(configOf({ ...o, long: [] })).toBe(configOf(o))
  expect(configOf({ ...o, long: ['docx', 'xlsb'] })).toContain(
    [
      '    (name = "S0", text = embed "snapshots/a.docx.json"),',
      '    (name = "LONG", json = "[\\"docx\\",\\"xlsb\\"]"),',
      '    (name = "L0", data = embed "long/docx.bin"),',
      '    (name = "L1", data = embed "long/xlsb.bin"),',
      '  ],',
    ].join('\n'),
  )
})
