import { ResultBuilder } from '../../../../src/core/result.ts'
import { readDiagrams } from '../../../../src/formats/docx/diagrams.ts'
import { toSource } from '../../../../src/io/source.ts'
import { openPackage } from '../../../../src/opc/package.ts'
import { readZip } from '../../../../src/zip/archive.ts'
import { ctx } from '../../../helpers/common.ts'
import { buildDocx, DOCX_REL } from '../../../helpers/docx.ts'
import { dataModelXml } from '../../../helpers/pptx.ts'

it('readDiagrams gives the texts of each Id a diagramData relationship has, [] when there are none; undefined otherwise', async () => {
  const c = ctx()
  const rel = (id: string, type: string, target: string) => ({ id, type, target })
  const bytes = buildDocx({
    body: '',
    rels: [
      // The first relationship with the Id is not followed: readSmartArt finds none, yet the Id is a diagram's.
      rel('rIdA', DOCX_REL.image, 'media/a.png'),
      rel('rIdA', DOCX_REL.diagramData, 'diagrams/data1.xml'),
      rel('rIdB', DOCX_REL.diagramData, 'diagrams/missing.xml'),
      rel('rIdC', DOCX_REL.diagramData, 'diagrams/data1.xml'),
      // A second relationship to a part read, and a second one to the missing part.
      rel('rIdC2', DOCX_REL.diagramData, 'diagrams/DATA1.xml'),
      rel('rIdB2', DOCX_REL.diagramData, 'diagrams/missing.xml'),
      // The first relationship with the Id is followed but of another kind.
      rel('rIdD', DOCX_REL.header, 'header1.xml'),
      rel('rIdD', DOCX_REL.diagramData, 'diagrams/data1.xml'),
      rel('rIdE', DOCX_REL.header, 'header2.xml'),
    ],
    parts: {
      'word/diagrams/data1.xml': dataModelXml({ data: [{ type: 'doc' }, { text: 'Bir' }], cxn: [{ src: 0, dest: 1 }] }),
    },
  })
  const pkg = await openPackage(await readZip(await toSource(bytes, 1e9), c), c)
  const out = new ResultBuilder('docx', c.opts)
  const seen = new Set<string>()
  const diagrams = await readDiagrams(pkg, 'word/document.xml', await pkg.rels('word/document.xml'), out, seen)
  expect(['rIdA', 'rIdB', 'rIdC', 'rIdC2', 'rIdB2', 'rIdD', 'rIdE', 'rIdX', ''].map((id) => diagrams.get(id))).toEqual([
    [],
    [],
    ['Bir'],
    [],
    [],
    [],
    undefined,
    undefined,
    undefined,
  ])
  // The part read is held as read; the missing one is not (no attempt can read it), and it is named once.
  expect([...seen]).toEqual(['word/diagrams/data1.xml'])
  expect(out.finish({}).warnings).toEqual([
    {
      code: 'PART_SKIPPED',
      message: 'The part could not be read and was skipped: Part not found',
      part: 'word/diagrams/missing.xml',
    },
  ])
})
