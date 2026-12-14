// Types of js-officeparser/libreoffice for the consumer type matrix, compiled with the node10 and node16 resolutions
// (the entry point is exported under the `node` condition only, so the bundler configurations leave it out).
import type { ExtractOptions } from 'js-officeparser'
import {
  convertWithLibreOffice,
  findLibreOffice,
  type LibreOfficeOptions,
  libreOffice,
} from 'js-officeparser/libreoffice'

const options: LibreOfficeOptions = {
  path: '/usr/bin/soffice',
  timeoutMs: 30_000,
  concurrency: 2,
  maxQueue: 8,
  tempDir: '/tmp',
  mode: 'fallback',
}
export const convert: NonNullable<ExtractOptions['convert']> = libreOffice(options)
export const found: Promise<string | undefined> = findLibreOffice()
export const converted: Promise<Uint8Array> = convertWithLibreOffice(new Uint8Array(0), {
  to: 'docx',
  extension: 'wps',
  maxBytes: 1024,
})
