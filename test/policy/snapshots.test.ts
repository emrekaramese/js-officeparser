import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { actualEntries, checkManifest, MANIFEST_PATH, readExtractorVersion } from '../../scripts/snapshot-manifest.mjs'
import { EXTRACTOR_VERSION } from '../../src/api/version.ts'

const ROOT = fileURLToPath(new URL('../..', import.meta.url))
const manifest = JSON.parse(readFileSync(new URL(`../../${MANIFEST_PATH}`, import.meta.url), 'utf8'))

it('every snapshot and its fixture match the manifest (G1, roadmap §9.4)', () => {
  expect(checkManifest(manifest, actualEntries(ROOT))).toEqual([])
})
it('reads the EXTRACTOR_VERSION the code exports', () => {
  expect(readExtractorVersion(ROOT)).toBe(EXTRACTOR_VERSION)
})
it('the released output version is never ahead of the code', () => {
  expect(manifest.releasedExtractorVersion).toBeLessThanOrEqual(EXTRACTOR_VERSION)
})
