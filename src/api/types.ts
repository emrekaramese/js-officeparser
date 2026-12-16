// Public types (spec §6 and §7), followed by the internal types shared across modules.
// Blob, ReadableStream and AbortSignal are the global web types (declared for the core in src/env.d.ts).

// ── Formats and input ───────────────────────────────────────────

export type OfficeFormat = 'docx' | 'xlsx' | 'pptx'

/** The kind of file that was read, from its content. May grow in minor releases. */
export type InputFormat =
  | 'docx'
  | 'docm'
  | 'dotx'
  | 'dotm'
  | 'doc'
  | 'dot'
  | 'rtf'
  | 'odt'
  | 'ott'
  | 'fodt'
  | 'xlsx'
  | 'xlsm'
  | 'xltx'
  | 'xltm'
  | 'xlam'
  | 'xlsb'
  | 'xls'
  | 'ods'
  | 'ots'
  | 'fods'
  | 'pptx'
  | 'pptm'
  | 'ppsx'
  | 'ppsm'
  | 'potx'
  | 'potm'
  | 'ppam'
  | 'ppt'
  | 'odp'
  | 'otp'
  | 'fodp'

/** A format the detector can recognise. May grow in minor releases. */
export type DetectedFormat =
  | OfficeFormat
  | 'encrypted-ooxml'
  | 'doc'
  | 'xls'
  | 'ppt'
  | 'xlsb'
  | 'cfb'
  | 'odt'
  | 'ods'
  | 'odp'
  | 'pdf'
  | 'rtf'
  | 'zip'
  | 'unknown'

/**
 * Converts a legacy or OpenDocument file to docx/xlsx/pptx; returns null when it cannot. It is called for a file the
 * entry point does not read natively, once for a file whose native reading failed as corrupt, and first of all with
 * `convertFirst`.
 */
export type Converter = (file: {
  /** The original file (treat it as read-only). */
  bytes: Uint8Array
  /** The detected format. */
  from: ConvertibleFormat
  /** Target format: doc/rtf/odt → docx; xls/xlsb/ods → xlsx; ppt/odp → pptx. */
  to: OfficeFormat
  /** Equals limits.maxInputBytes; the converter should not produce a larger file. */
  maxBytes: number
  /** The extract call's signal. When it aborts, extract rejects with signal.reason at once, even if the converter keeps running. */
  signal?: AbortSignal
  /**
   * True only with `convertFirst`, for a file this entry point reads natively: null or an error then leaves the file to
   * the native reader.
   */
  native?: boolean
}) => Promise<Uint8Array | null>

export type ConvertibleFormat = 'doc' | 'xls' | 'ppt' | 'xlsb' | 'odt' | 'ods' | 'odp' | 'rtf'

/**
 * The document bytes:
 * - Uint8Array or ArrayBuffer: Node buffers are Uint8Array instances too. The input is never modified or detached.
 *   A Uint8Array over a SharedArrayBuffer is copied once first; a detached (transferred) buffer is rejected with a
 *   TypeError.
 * - Blob (a File too): only the byte ranges that are needed are read, with slice.
 * - ReadableStream: buffered in memory up to maxInputBytes (reading a ZIP needs its end).
 */
export type Input = Uint8Array | ArrayBuffer | Blob | ReadableStream<Uint8Array>

/** How the cells of a table row are joined in `text`. More formats may be added in minor releases. */
export type TableTextFormat = 'tab' | 'pipe' | 'csv'

export interface ExtractOptions {
  signal?: AbortSignal
  include?: {
    /** PPTX speaker notes. Default true. */
    notes?: boolean
    /** DOCX footnotes and endnotes. Default true. */
    footnotes?: boolean
    /** DOCX headers and footers plus PPTX slide footers; repeats are removed. Default true. */
    headersFooters?: boolean
    /** DOCX comments. Default false. */
    comments?: boolean
    /**
     * Hidden slides, shapes and text; in an XLSX file hidden and very hidden sheets, hidden rows (rows a filter hides
     * included), hidden columns and hidden drawing shapes. Default false.
     */
    hidden?: boolean
  }
  /** Overrides for some of DEFAULT_LIMITS; Infinity turns a limit off. */
  limits?: Partial<Limits>
  /** What happens when an output limit is exceeded. Default 'truncate'. */
  onOutputLimit?: 'truncate' | 'error'
  /**
   * How a table row becomes a line of `text`. Default 'tab'.
   * - 'tab': the cells joined with a tab character. A cell's text never holds one, so nothing is escaped.
   * - 'pipe': the cells joined with ' | '; a '|' inside a cell is written '\|'.
   * - 'csv': the cells joined with ','; a cell that holds ',' or '"' is quoted, and each '"' in it doubled.
   * Empty cells at the end of a row are left out in every format. `rows` do not depend on this option. A table inside
   * a cell or a text box (DOCX) is flattened into that text, always with ' | ' between its cells.
   */
  tableText?: TableTextFormat
  /**
   * Converter hook for legacy and OpenDocument files (DOC, RTF, ODT, XLS, XLSB, ODS, PPT and ODP; js-officeparser/libreoffice
   * provides one): it turns them into an OOXML file this entry point reads. The entry point reads a file natively when it
   * can (the root entry point reads XLSB) and calls the hook only for a file it cannot read natively, or once after
   * native reading failed as corrupt. Without it, files the entry point does not read natively give UNSUPPORTED_FORMAT.
   */
  convert?: Converter
  /**
   * Calls `convert` before the native reader for every file it converts. When the converter gives no file that can be
   * read, a natively readable file is read natively and the result has a CONVERSION_SKIPPED warning. Default false.
   */
  convertFirst?: boolean
  /**
   * Raw DEFLATE decoder for runtimes without DecompressionStream('deflate-raw').
   * It must not produce more than maxBytes bytes; parts decoded this way are held whole in memory.
   */
  inflateRaw?: (compressed: Uint8Array, declaredSize: number, maxBytes: number) => Uint8Array | Promise<Uint8Array>
}

// ── Result ──────────────────────────────────────────────────────

export type ExtractResult = ExtractSuccess | ExtractFailure

interface ResultBase {
  /**
   * On a successful result, the kind of blocks it holds ('docx', 'xlsx' or 'pptx'), which is not always the kind of
   * file: an XLSB file gives 'xlsx'. On a failed result, the format that was found ('doc', 'pdf', 'zip', 'unknown', …).
   * `inputFormat` names the file itself. The format of a successful result gains members only in a major release; that
   * of a failed result can grow in a minor release, as DetectedFormat does.
   */
  format: DetectedFormat
  /**
   * The kind of file that was read, from its content; absent for pdf, zip, cfb, unknown and encrypted OOXML. Names the
   * original input when a converter was used.
   */
  inputFormat?: InputFormat
  metadata: Metadata
  warnings: Warning[]
  /** Equals EXTRACTOR_VERSION. */
  version: number
}

export interface ExtractSuccess extends ResultBase {
  /**
   * partial: content is missing: a PART_SKIPPED, OUTPUT_TRUNCATED, CONTENT_SKIPPED or UNSUPPORTED_ENCODING warning
   * exists, or the result has no text while an UNSUPPORTED_CONTENT warning exists (partial wins even when the text is
   * empty).
   * empty: there is no text, and no warning says that content is missing.
   */
  status: 'ok' | 'partial' | 'empty'
  /** The kind of blocks this result holds; see ResultBase.format. Gains members only in a major release. */
  format: OfficeFormat
  /** The plain texts of the blocks joined with '\n\n'. */
  text: string
  /**
   * A flat list in document order. In a PPTX file: slide by slide, and on each slide in the order of its shape tree
   * (z-order, back to front), which is not always the visual reading order. In a DOCX file: the body, then the
   * footnotes, endnotes, comments (with include.comments), headers and footers; `source.part` names each. In an XLSX
   * file: sheet by sheet in tab order, each sheet's name as a heading, then its one table, then its drawing text.
   */
  blocks: Block[]
  /** slides (PPTX) and sheets (XLSX): how many made it into the output. */
  stats: { blocks: number; chars: number; slides?: number; sheets?: number }
  /** Summary of the hidden content in the file. */
  hidden: HiddenSummary
  /** Present when the result was read from the file the converter returned. */
  conversion?: Conversion
}

export interface Conversion {
  from: ConvertibleFormat
  to: OfficeFormat
}

export interface HiddenSummary {
  /** Whether any count is above zero. */
  found: boolean
  /** Equals include.hidden; the counts do not depend on it. */
  included: boolean
  /** false: the output was truncated, so the file was not scanned to its end. */
  complete: boolean
  slides: number
  sheets: number
  rows: number
  columns: number
  shapes: number
  paragraphs: number
}

/** May grow in minor releases. */
export type ErrorCode =
  | 'UNSUPPORTED_FORMAT'
  | 'CORRUPT'
  | 'ENCRYPTED'
  | 'LIMIT_EXCEEDED'
  | 'CONVERSION_FAILED'
  | 'INTERNAL'
  | 'UNSUPPORTED_RUNTIME'

export interface ExtractFailure extends ResultBase {
  status: 'error'
  error: {
    code: ErrorCode
    message: string
    part?: string
    limit?: keyof Limits
    /** The underlying error for INTERNAL and CONVERSION_FAILED. Non-enumerable, so it stays out of JSON and logs. */
    cause?: unknown
  }
  /** Always empty, so reading .text is safe without narrowing. */
  text: ''
  blocks: []
  /**
   * Present when the error is the converter's (CONVERSION_FAILED) or came from the file it returned; only for a file the
   * entry point does not read natively.
   */
  conversion?: Conversion
}

export type Block = HeadingBlock | ParagraphBlock | ListItemBlock | TableBlock

interface BlockBase {
  /** The plain text of this block. */
  text: string
  /** Context of the block, such as the slide title or the headings above it. */
  path: string[]
  source: Source
}

export interface HeadingBlock extends BlockBase {
  kind: 'heading'
  /** 1–9. */
  level: number
}

export interface ParagraphBlock extends BlockBase {
  kind: 'paragraph'
}

export interface ListItemBlock extends BlockBase {
  kind: 'list-item'
  /** Starts at 0. */
  level: number
  ordered: boolean
}

export interface TableBlock extends BlockBase {
  kind: 'table'
  /**
   * Rectangular: every row has the same length. xlsx: the cells of one sheet; rows and columns without a filled cell
   * are left out, and hidden rows and columns too unless include.hidden. In a table cut by an output limit, a column
   * whose filled cells were all in the rows cut off can remain, empty. Cells past row 1,048,576 or column XFD (16,384),
   * which Excel cannot write, are dropped.
   */
  rows: Cell[][]
  /** xlsx only: the Excel row number (from 1) of rows[i]. It has gaps where empty or hidden rows are left out. */
  rowNumbers?: number[]
  /**
   * xlsx only: the Excel column number (from 1) of rows[i][j] is columnNumbers[j]. It has gaps where empty or hidden
   * columns are left out.
   */
  columnNumbers?: number[]
  /** xlsx with include.hidden only: Excel numbers of the hidden rows present in rows. */
  hiddenRows?: number[]
  /** xlsx with include.hidden only: Excel numbers of the hidden columns present in rows. */
  hiddenColumns?: number[]
}

/**
 * docx/pptx: string | null.
 * xlsx: number → the raw double (the text writes it as its number format shows it; see docs/tables.md);
 * date → ISO text; boolean; error → text such as '#N/A'; empty → null.
 */
export type Cell = string | number | boolean | null

export type Source =
  | { format: 'docx'; part: 'body' | 'header' | 'footer' | 'footnote' | 'endnote' | 'comment' }
  | { format: 'pptx'; slide: number; hidden: boolean; part: 'slide' | 'notes' | 'footer' }
  | {
      format: 'xlsx'
      /**
       * The sheet's name as written in the workbook, capped at 200 characters (UTF-16 code units) like a path element:
       * a longer name is cut and ends with '…'.
       */
      sheet: string
      /** The sheet's place in the tab order, from 1; every listed sheet has one, hidden and chart sheets included. */
      sheetNumber: number
      /** The sheet is hidden or very hidden. */
      hidden: boolean
      part: 'sheet-name' | 'table' | 'drawing'
      /** The range is present only for part 'table': the first and last Excel row and column in the output. */
      firstRow?: number
      lastRow?: number
      firstColumn?: number
      lastColumn?: number
    }

/**
 * From core.xml and app.xml. Flat and JSON-safe; dates are ISO text as stored. Texts are trimmed, and a blank one is
 * left out. No output limit counts metadata: instead, each text field keeps at most its first 65,536 characters
 * (UTF-16 code units, never half a surrogate pair), without a warning.
 */
export interface Metadata {
  title?: string
  subject?: string
  author?: string
  keywords?: string
  description?: string
  lastModifiedBy?: string
  created?: string
  modified?: string
  /** From app.xml, written by the last program that saved the file; may be stale. */
  application?: string
  pages?: number
  words?: number
  slides?: number
}

export interface Warning {
  /** May grow in minor releases. */
  code:
    | 'PART_SKIPPED'
    | 'UNSUPPORTED_CONTENT'
    | 'OUTPUT_TRUNCATED'
    | 'FORMULA_RESULT_MISSING'
    | 'CONVERSION_SKIPPED'
    | 'CONTENT_SKIPPED'
    | 'UNSUPPORTED_ENCODING'
  /** English, for humans. */
  message: string
  /**
   * Path of the ZIP part: its first 1,024 characters followed by '…' when it is longer. Absent on the one
   * PART_SKIPPED warning that says further skipped parts are not named. A part skipped inside an embedded DOCX document
   * (altChunk) is named `<embedded part>!/<its name inside it>`, for example
   * `word/afchunk.docx!/word/diagrams/data1.xml`; the other warnings of an embedded document name the embedded part.
   */
  part?: string
  /** UNSUPPORTED_CONTENT and CONTENT_SKIPPED only; docs/result.md lists the kinds of each. May grow in minor releases. */
  kind?: 'chart' | 'ole' | 'altchunk' | 'richvalue' | 'image' | 'field' | 'cell-order' | 'shared-string'
  /** OUTPUT_TRUNCATED only. */
  limit?: 'maxOutputChars' | 'maxBlocks' | 'maxCells' | 'maxRows'
  count?: number
}

/** Every limit can be changed; Infinity really means unlimited. */
export interface Limits {
  /** Default 100 MiB. */
  maxInputBytes: number
  /** Default 10 000. In a DOCX file, the entries of the Word documents embedded in it (altChunk) count too. */
  maxEntries: number
  /** Default 128 MiB: the decompressed size of a single part. */
  maxEntryBytes: number
  /**
   * Default 256 MiB: the decompressed total of all parts read; the time an extraction takes grows with it. A PPTX file
   * whose slide list has more than 1,024 entries or 65,536 characters of relationship ids, or an XLSX file whose sheet
   * list has more than 1,024 sheets or 65,536 characters of sheet names and relationship ids, has its presentation or
   * workbook part decompressed and parsed a second time but counted once.
   */
  maxTotalBytes: number
  /** Default 20 000 000. */
  maxOutputChars: number
  /** Default 1 000 000. */
  maxBlocks: number
  /** Default 5 000 000: table area in the output (rows × columns as output, empty cells included). */
  maxCells: number
  /**
   * Default 512. Also bounds DOCX style chains (`basedOn`), numbering style links (`numStyleLink`), field nesting and the nesting of
   * XLSB (BIFF12) AC blocks; the other BIFF12 begin/end blocks do not nest.
   */
  maxXmlDepth: number
  /**
   * Default 64 MiB: the memory, as the reader estimates it, that it may hold while it reads besides the output: shared
   * strings, cell formats, Word styles and numbering definitions, the data model of a SmartArt diagram and a single XML
   * tag. The cells of the sheet being read are bounded by maxCells and maxRows instead.
   */
  maxHeldBytes: number
  /** Default 2 000 000: the rows of all the tables in the output together. */
  maxRows: number
}

// ── Internal types (not exported from the package entry points) ──

export type InflateRaw = (
  compressed: Uint8Array,
  declaredSize: number,
  maxBytes: number,
) => Uint8Array | Promise<Uint8Array>

export type HiddenKind = 'slides' | 'sheets' | 'rows' | 'columns' | 'shapes' | 'paragraphs'

export type WarningKind = 'chart' | 'ole' | 'altchunk' | 'richvalue' | 'image'

export type SkippedKind = 'field' | 'cell-order' | 'shared-string'

export interface ResolvedOptions {
  signal: AbortSignal | undefined
  include: { notes: boolean; footnotes: boolean; headersFooters: boolean; comments: boolean; hidden: boolean }
  limits: Limits
  onOutputLimit: 'truncate' | 'error'
  convert: Converter | undefined
  convertFirst: boolean
  inflateRaw: InflateRaw | undefined
  tableText: TableTextFormat
}
