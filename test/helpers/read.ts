import type { ExtractOptions, ExtractResult } from '../../src/api/types.ts'
import { opcReader, type Readers, runExtract } from '../../src/core/run.ts'
import { readDocx } from '../../src/formats/docx/read.ts'
import { readPptx } from '../../src/formats/pptx/read.ts'
import { buildDocx, type DocxSpec } from './docx.ts'
import { buildPptx, type PptxSpec } from './pptx.ts'

/** Extracts `bytes` through the root entry point's pipeline with only `readers` registered. */
export function extractWith(readers: Readers, bytes: Uint8Array, opts?: ExtractOptions): Promise<ExtractResult> {
  return runExtract(bytes, opts, readers, 'js-officeparser')
}

/** Builds the deck `spec` and extracts it with the PPTX reader. */
export function readDeck(spec: PptxSpec, opts?: ExtractOptions): Promise<ExtractResult> {
  return extractWith({ pptx: opcReader(readPptx) }, buildPptx(spec), opts)
}

/** Builds the Word document `spec` and extracts it with the DOCX reader. */
export function readDocument(spec: DocxSpec, opts?: ExtractOptions): Promise<ExtractResult> {
  return extractWith({ docx: opcReader(readDocx) }, buildDocx(spec), opts)
}
