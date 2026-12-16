// Types of js-officeparser/libreoffice for the consumer type matrix, compiled with the node10, node16 and bundler
// resolutions (under bundler resolution only its types resolve: the entry point runs in Node.js).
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
