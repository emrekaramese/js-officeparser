// A consumer of the packed package's types (spec §11, consumer type matrix). scripts/smoke.mjs compiles it with
// TypeScript 5.9 under each tsconfig.<environment>-<resolution>.json here: the DOM lib, @types/node alone or
// @cloudflare/workers-types alone, with node10, node16 or bundler resolution. skipLibCheck is off everywhere, so the
// shipped .d.ts/.d.cts files are checked in every environment too: a global the package declares, or one it needs
// but the environment lacks, fails the compilation.
import {
  type Block,
  DEFAULT_LIMITS,
  type DetectedFormat,
  detectFormat,
  EDGE_LIMITS,
  EXTRACTOR_VERSION,
  ExtractError,
  type ExtractOptions,
  type ExtractResult,
  extract,
  extractText,
  type Input,
  type InputFormat,
} from 'js-officeparser'
import * as docx from 'js-officeparser/docx'
import * as pptx from 'js-officeparser/pptx'
import * as xlsx from 'js-officeparser/xlsx'

declare const bytes: Uint8Array
declare const buffer: ArrayBuffer
declare const blob: Blob
declare const stream: ReadableStream<Uint8Array>

/**
 * Every Input type goes to extract, extractText and detectFormat, of the root entry, of js-officeparser/docx, of
 * js-officeparser/pptx and of js-officeparser/xlsx.
 */
export async function readEveryInput(): Promise<string[]> {
  const options: ExtractOptions = {
    signal: new AbortController().signal,
    include: { notes: false, hidden: true },
    limits: { ...EDGE_LIMITS, maxOutputChars: DEFAULT_LIMITS.maxOutputChars },
    onOutputLimit: 'error',
    tableText: 'csv',
  }
  const lines: string[] = [
    describe(await extract(bytes)),
    describe(await extract(buffer)),
    describe(await extract(blob)),
    describe(await extract(stream)),
  ]
  const inputs: Input[] = [bytes, buffer, blob, stream]
  for (const input of inputs) {
    lines.push(describe(await extract(input, options)))
    const fromSubpath: ExtractResult = await pptx.extract(input, options)
    lines.push(describe(fromSubpath))
    const fromDocx: ExtractResult = await docx.extract(input, options)
    lines.push(describe(fromDocx))
    const fromXlsx: ExtractResult = await xlsx.extract(input, options)
    lines.push(describe(fromXlsx))
    lines.push(await textOrCode(input))
    lines.push(await pptx.extractText(input))
    lines.push(await docx.extractText(input))
    lines.push(await xlsx.extractText(input))
    const format: DetectedFormat = await detectFormat(input, { limits: { maxInputBytes: 1024 } })
    lines.push(format)
  }
  const version: number = EXTRACTOR_VERSION
  lines.push(String(version))
  return lines
}

/** Narrows ExtractResult on `status`. */
function describe(result: ExtractResult): string {
  if (result.status === 'error') {
    const empty: '' = result.text
    const none: [] = result.blocks
    return `${result.error.code} ${result.format} ${result.error.part ?? ''} ${result.error.limit ?? ''}${empty}${none.length}`
  }
  const status: 'ok' | 'partial' | 'empty' = result.status
  const kind: InputFormat | undefined = result.inputFormat
  const hidden = result.hidden.found ? `${result.hidden.slides} hidden slides` : ''
  const warnings = result.warnings.map((w) => `${w.code} ${w.part ?? ''}`).join(', ')
  return `${status} ${result.format} ${kind ?? ''} ${result.metadata.title ?? ''} ${hidden} ${warnings}\n${result.blocks.map(blockText).join('\n')}`
}

function blockText(block: Block): string {
  switch (block.kind) {
    case 'heading':
    case 'list-item':
      return `${block.level} ${block.text}`
    case 'paragraph':
      return block.text
    case 'table':
      return block.rows.map((row) => row.map((cell) => String(cell ?? '')).join('\t')).join('\n')
  }
}

/** extractText rejects a failed result with an ExtractError. */
async function textOrCode(input: Input): Promise<string> {
  try {
    return await extractText(input)
  } catch (err) {
    if (err instanceof ExtractError) return `${err.code} ${err.format} ${err.part ?? ''}`
    throw err
  }
}
