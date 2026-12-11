import { checkManifest, writeManifest } from '../../../scripts/snapshot-manifest.mjs'

const m = (released: number, snapshots: Record<string, { fixture: string; snapshot: string }>) => ({
  releasedExtractorVersion: released,
  snapshots,
})
const A = { fixture: 'f1', snapshot: 's1' }

describe('checkManifest (roadmap §9.4)', () => {
  it('accepts a manifest that matches', () => {
    expect(checkManifest(m(1, { 'a.pptx.json': A }), { 'a.pptx.json': A })).toEqual([])
  })
  it('names missing, extra, changed and fixture-less entries, sorted', () => {
    const actual = {
      'a.pptx.json': { fixture: 'f1', snapshot: 's2' },
      'lost.docx.json': { fixture: '', snapshot: 's8' },
      'new.docx.json': { fixture: 'f9', snapshot: 's9' },
    }
    expect(checkManifest(m(1, { 'a.pptx.json': A, 'gone.pptx.json': A }), actual)).toEqual([
      'changed: a.pptx.json',
      'missing from the manifest: lost.docx.json',
      'missing from the manifest: new.docx.json',
      'no fixture for: lost.docx.json',
      'no longer a snapshot: gone.pptx.json',
    ])
  })
})
describe('writeManifest', () => {
  const changed = { 'a.pptx.json': { fixture: 'f1', snapshot: 's2' } }
  it('rejects a changed snapshot of an unchanged fixture without a new EXTRACTOR_VERSION', () => {
    expect(writeManifest(m(1, { 'a.pptx.json': A }), changed, 1).rejected).toEqual([
      'snapshot changed without a new EXTRACTOR_VERSION: a.pptx.json',
    ])
  })
  it('accepts it once EXTRACTOR_VERSION is above the released one, keeping releasedExtractorVersion', () => {
    expect(writeManifest(m(1, { 'a.pptx.json': A }), changed, 2)).toEqual({ manifest: m(1, changed), rejected: [] })
  })
  it('accepts a snapshot change that comes with a regenerated fixture (D25), new and removed entries', () => {
    const actual = {
      'a.pptx.json': { fixture: 'f2', snapshot: 's2' },
      'b.docx.json': { fixture: 'f3', snapshot: 's3' },
    }
    expect(writeManifest(m(1, { 'a.pptx.json': A, 'old.pptx.json': A }), actual, 1)).toEqual({
      manifest: m(1, actual),
      rejected: [],
    })
  })
})
