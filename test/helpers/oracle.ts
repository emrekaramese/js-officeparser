// The LibreOffice oracle (roadmap §9.6): LibreOffice's own reading of a file, converted to DOCX/XLSX/PPTX and read
// back natively, is the reference the native text is compared with, word by word. The gated tests run only with
// JS_OFFICEPARSER_ORACLE=1 (`pnpm test:oracle`).
import { readFileSync } from 'node:fs'
import type { ConvertibleFormat, DetectedFormat, OfficeFormat } from '../../src/api/types.ts'
import { NATURAL_TARGET } from '../../src/core/run.ts'
import { detectFormat, extract } from '../../src/index.ts'
import { convertWithLibreOffice, findLibreOffice } from '../../src/libreoffice.ts'

const WORD = /[\p{L}\p{N}][\p{L}\p{M}\p{N}]*/gu

const words = (text: string): string[] => text.normalize('NFC').toLowerCase().match(WORD) ?? []

/**
 * The words of `reference` that `native` lacks, as a multiset: both texts NFC-normalized and lower-cased, and each
 * word of `native` used up by one occurrence in `reference`. In the order of `reference`.
 */
export function missingWords(native: string, reference: string): string[] {
  const counts = new Map<string, number>()
  for (const w of words(native)) counts.set(w, (counts.get(w) ?? 0) + 1)
  const missing: string[] = []
  for (const w of words(reference)) {
    const n = counts.get(w) ?? 0
    if (n > 0) counts.set(w, n - 1)
    else missing.push(w)
  }
  return missing
}

/**
 * The soffice the gated oracle tests run, or undefined to skip them: without JS_OFFICEPARSER_ORACLE=1, or when no
 * LibreOffice is found. In CI a missing LibreOffice throws instead, so a broken install cannot skip them silently.
 */
export async function oracleSoffice(): Promise<string | undefined> {
  if (process.env.JS_OFFICEPARSER_ORACLE !== '1') return undefined
  const soffice = await findLibreOffice()
  if (soffice === undefined && process.env.CI === 'true')
    throw new Error('JS_OFFICEPARSER_ORACLE=1 in CI, but LibreOffice was not found')
  return soffice
}

const isOffice = (f: DetectedFormat): f is OfficeFormat => f === 'docx' || f === 'xlsx' || f === 'pptx'
const isConvertible = (f: DetectedFormat): f is ConvertibleFormat => Object.hasOwn(NATURAL_TARGET, f)

/**
 * LibreOffice's text of a file: converted to its natural target (an OOXML file is re-saved in its own format), with
 * the extension of `name` as the input name's hint, then read by the native reader.
 */
export async function referenceText(bytes: Uint8Array, name: string, soffice: string): Promise<string> {
  const format = await detectFormat(bytes)
  const to = isOffice(format) ? format : isConvertible(format) ? NATURAL_TARGET[format] : undefined
  if (to === undefined) throw new Error(`${name}: LibreOffice has no target for the format '${format}'`)
  const extension = name.slice(name.lastIndexOf('.') + 1)
  const r = await extract(await convertWithLibreOffice(bytes, { path: soffice, to, extension }))
  if (r.status === 'error') throw new Error(`${name}: the converted file failed: ${r.error.code} ${r.error.message}`)
  return r.text
}

/** The words of LibreOffice's text of a file that the native text lacks; throws when the native reader fails. */
export async function oracleGap(bytes: Uint8Array, name: string, soffice: string): Promise<string[]> {
  const native = await extract(bytes)
  if (native.status === 'error') throw new Error(`${name}: ${native.error.code} ${native.error.message}`)
  return missingWords(native.text, await referenceText(bytes, name, soffice))
}

interface AllowlistEntry {
  words: string[]
  reason: string
}

const ALLOWLIST = JSON.parse(readFileSync(new URL('../oracle/allowlist.json', import.meta.url), 'utf8')) as Record<
  string,
  AllowlistEntry
>

/** The words a file may lack against LibreOffice's text (test/oracle/allowlist.json, each with its reason). */
export function allowedWords(name: string): readonly string[] {
  return Object.hasOwn(ALLOWLIST, name) ? (ALLOWLIST[name]?.words ?? []) : []
}
