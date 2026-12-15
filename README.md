# js-officeparser

Text extraction for Office documents: Word, Excel and PowerPoint, in plain JavaScript with zero dependencies.

[![npm](https://img.shields.io/npm/v/js-officeparser)](https://www.npmjs.com/package/js-officeparser)
[![CI](https://github.com/emrekaramese/js-officeparser/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/emrekaramese/js-officeparser/actions/workflows/ci.yml)
[![types](https://img.shields.io/npm/types/js-officeparser)](https://www.npmjs.com/package/js-officeparser)
[![dependencies](https://img.shields.io/badge/dependencies-0-brightgreen)](package.json)
[![node](https://img.shields.io/node/v/js-officeparser)](package.json)
[![license](https://img.shields.io/npm/l/js-officeparser)](LICENSE)

js-officeparser reads Word (DOCX), Excel (XLSX, XLSB) and PowerPoint (PPTX) files and returns their plain text, together
with a structured list of headings, paragraphs, list items and tables, each with its source. It is for applications
that take documents from users, for example to index, search or summarize them.

Independent project; not affiliated with officeparser.

## At a glance

```sh
npm install js-officeparser
```

`review.pptx` is a two-slide deck: a title slide, then a slide with a title, three bullets, a small table and a
speaker note.

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'

const result = await extract(await readFile('review.pptx'))
console.log(result.status)
console.log(result.text)
console.log(result.blocks.find((block) => block.kind === 'table'))
```

It prints, on Node.js 24:

```text
ok
Quarterly review

Sales team, Q3 2026

Highlights

Revenue up 12%

Two new markets

Churn below 3%

Region | Revenue
North | 4.2M
South | 3.1M

Thank the regional leads.
{
  kind: 'table',
  text: 'Region | Revenue\nNorth | 4.2M\nSouth | 3.1M',
  path: [ 'Highlights' ],
  source: { format: 'pptx', slide: 2, hidden: false, part: 'slide' },
  rows: [ [ 'Region', 'Revenue' ], [ 'North', '4.2M' ], [ 'South', '3.1M' ] ]
}
```

The other seven blocks are the two slide titles as headings, the subtitle and the speaker note as paragraphs, and the
three bullets as list items. [Result shape](#result-shape) describes the result.

Word documents and Excel workbooks are read with the same call. A workbook gives, for each sheet, its name as a heading,
one table of its cells and the text of its drawing; see [Per-sheet text](#per-sheet-text).

## Why js-officeparser

- **Zero runtime dependencies.** Installing it adds one package and runs no install scripts.
- **One codebase for many runtimes.** The same code is written for Node.js 22.12+, Bun, Deno, browsers and edge
  runtimes, and its core imports no Node.js modules. [Supported environments](#supported-environments) says which of
  them are tested.
- **Structured output.** Each block records where it came from (the slide, speaker notes or footer of a deck; the body,
  a footnote, endnote, comment, header or footer of a Word document; the sheet of a workbook, with the Excel row and
  column numbers of its table), and the result also holds the document metadata, warnings and a summary of hidden
  content.
- **Document problems are results, not exceptions.** With `extract`, a broken, encrypted, unsupported or oversized file
  resolves to `status: 'error'` with an error code; it rejects only for a wrong argument, an input stream or Blob that
  fails to read, or an abort.
- **Limits on every call.** By default, every call caps the input size, the number of ZIP entries, the decompressed
  bytes per part and in total, the XML nesting depth and the size of the output. For untrusted files, pass the lower
  `EDGE_LIMITS` and an `AbortSignal` timeout; see [Limits and untrusted input](#limits-and-untrusted-input).
- **Small and typed.** At most 58 kB minified and gzipped per entry point, shipped as ES modules and CommonJS with
  TypeScript types.
- **A command-line tool.** `npx js-officeparser report.docx` prints the text; `--json` prints the whole result.

## Supported formats

| Format                                  | Status                                                                                                                                                                                                                                                              |
| --------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| DOCX                                    | Supported: documents and templates (docx, docm, dotx, dotm)                                                                                                                                                                                                         |
| XLSX                                    | Supported: workbooks and templates (xlsx, xlsm, xltx, xltm)                                                                                                                                                                                                         |
| PPTX                                    | Supported                                                                                                                                                                                                                                                           |
| DOC, RTF, ODT, XLS, XLSB, ODS, PPT, ODP | Through the [`convert` hook](#convert-hook): bring your own converter to DOCX, XLSX or PPTX. The official converter, `js-officeparser/libreoffice`, is described in [LibreOffice converter](#libreoffice-converter); XLSB is read natively by the root entry point. |

From a DOCX file, js-officeparser reads the body in document order, with its headings, paragraphs, lists, tables (merged
cells included), text boxes, SmartArt text, equations (as linear text), fields and content controls, then the footnotes,
endnotes, comments (when asked for), headers and footers, and the document properties. Tracked changes are read as
accepted (insertions in, deletions out), checkboxes appear as ☒ or ☐, and embedded documents (altChunk) are read in
place: the body of an embedded Word document, or embedded plain text; other embedded types, such as HTML, RTF or MHT,
give an `UNSUPPORTED_CONTENT` warning with `kind: 'altchunk'`.

From an XLSX file, js-officeparser reads the sheets in tab order. Each sheet gives its name as a heading, then one table
of its cells, then the text of its drawing: text boxes, shapes, groups, SmartArt and the labels of form controls such as
check boxes. A cell gives the value stored in it: text, a number, a boolean, an error such as `#N/A`, or the saved
result of a formula. Dates and times become ISO text, percentages are written as Excel shows them (`19%`), and a
merged cell keeps its value in its top-left cell. A chart sheet gives a warning, unless it is a hidden sheet that is
left out, and dialog and macro sheets are passed over; they all keep their place in the sheet numbers. It also reads the
document properties.

From a PPTX file, js-officeparser reads the slides in presentation order, with their titles, text, lists, tables (merged
cells included), SmartArt text and equations (as linear text). It also reads the speaker notes, the slide footers and
the document properties.

From an XLSB file, the root entry point reads the same things natively: the sheets in tab order, shared strings, dates
from number formats, hidden sheets, rows and columns, merged cells, drawing text and the document properties. The result
has `format: 'xlsx'` and `inputFormat: 'xlsb'`.

[Known limitations](#known-limitations) lists what it leaves out. Other formats, such as PDF, resolve to an
`UNSUPPORTED_FORMAT` error.

### Native reading and the convert hook

| File                               | `js-officeparser`         | `js-officeparser/docx`, `/xlsx`, `/pptx`    |
| ---------------------------------- | ------------------------- | ------------------------------------------- |
| DOCX, DOCM, DOTX, DOTM             | native                    | `/docx`: native                             |
| XLSX, XLSM, XLTX, XLTM             | native                    | `/xlsx`: native                             |
| XLSB                               | native                    | `/xlsx`: through `options.convert`          |
| PPTX, PPTM, PPSX, PPSM, POTX, POTM | native                    | `/pptx`: native                             |
| XLS                                | through `options.convert` | `/xlsx`: through `options.convert`          |
| DOC                                | through `options.convert` | `/docx`: through `options.convert`          |
| PPT                                | through `options.convert` | `/pptx`: through `options.convert`          |
| ODS                                | through `options.convert` | `/xlsx`: through `options.convert`          |
| ODT, ODP                           | through `options.convert` | `/docx`, `/pptx`: through `options.convert` |
| RTF                                | through `options.convert` | `/docx`: through `options.convert`          |

An entry point reads a file natively whenever it can. `options.convert` is called for a file the entry point cannot read
natively, and once more for a file whose native reading failed as corrupt: that result is `partial`, has `conversion`,
and a `PART_SKIPPED` warning that says so. `convertFirst: true` calls the converter first instead.

## Contents

- [Install](#install)
- [Quick start](#quick-start)
- [Result shape](#result-shape)
- [Hidden content](#hidden-content)
- [Limits and untrusted input](#limits-and-untrusted-input)
- [Errors](#errors)
- [Per-slide text](#per-slide-text)
- [Per-sheet text](#per-sheet-text)
- [Runtimes without DecompressionStream: `inflateRaw`](#runtimes-without-decompressionstream-inflateraw)
- [Convert hook](#convert-hook)
- [LibreOffice converter](#libreoffice-converter)
- [Supported environments](#supported-environments)
- [Known limitations](#known-limitations)
- [CLI](#cli)
- [Versioning and changelog](#versioning-and-changelog)
- [Security](#security)
- [License](#license)

## Install

```sh
npm install js-officeparser
```

Use `pnpm add`, `yarn add` or `bun add` in the same way; Deno imports `npm:js-officeparser`. On Node.js, version 22.12
or later is required.

The package ships ES modules and CommonJS with TypeScript types, and has no runtime dependencies. Installed, the
package takes 1,375.6 kB unpacked, in 35 files (a 406.3 kB download), as `npm pack` reports: both builds, unminified
and with their types, the command-line tool, this README and the changelog.

What an import adds to a bundle, measured with size-limit (ESM, minified and gzipped):

| Import                        | Size     |
| ----------------------------- | -------- |
| `js-officeparser`             | 57.39 kB |
| `js-officeparser/docx`        | 41.17 kB |
| `js-officeparser/pptx`        | 31.28 kB |
| `js-officeparser/xlsx`        | 35.98 kB |
| `js-officeparser/libreoffice` | 4.77 kB  |

(Node.js only; the size leaves out the Node.js built-in modules it imports)

The command-line tool adds 3.08 kB on top of the root and libreoffice entries it imports.

## Quick start

```js
import { openAsBlob } from 'node:fs'
import { extract, extractText } from 'js-officeparser'

const result = await extract(await openAsBlob('deck.pptx'))
if (result.status === 'error') {
  console.error(`${result.error.code}: ${result.error.message}`)
} else {
  console.log(result.text)
}

// Only the text; rejects with an ExtractError when the file cannot be read.
const text = await extractText(await openAsBlob('deck.pptx'))
```

`extract` never rejects because of the document: a broken, encrypted, unsupported or oversized file resolves to
`status: 'error'`. See [Errors](#errors) for the few cases that reject.

`extractText` is a lossy shortcut. It returns the text of a successful result and drops everything else: the `partial`
status, the truncation warning and the hidden-content summary. A truncated or partly unreadable file therefore looks
complete. Use `extract` when completeness matters.

`js-officeparser/docx`, `js-officeparser/xlsx` and `js-officeparser/pptx` export the same `extract` and `extractText`,
limited to DOCX, to XLSX and to PPTX. `detectFormat`, the constants and `ExtractError` are exported by `js-officeparser`
only.

### Input

The input is the file's content, never a file path:

- **`Uint8Array` or `ArrayBuffer`.** Node.js `Buffer`s are `Uint8Array`s, so `await fs.promises.readFile(path)` works.
  The input is read in place and never modified. A `Uint8Array` over a `SharedArrayBuffer` is copied once first. A
  buffer that was transferred (detached), for example with `postMessage`, is rejected with a `TypeError`.
- **`Blob` or `File`.** Only the byte ranges that are needed are read. In Node.js, `fs.openAsBlob(path)` gives a Blob
  backed by the file (stable since Node.js 22.17). In a browser, pass the `File` from an `<input type="file">`.
- **`ReadableStream<Uint8Array>`**, such as `response.body` of a `fetch`. It is buffered in memory, up to
  `maxInputBytes`, because a ZIP file is read from its end. Chunks of 64 KiB or more are kept as they are, not copied:
  do not change them after enqueueing them.

### Options

All options are optional.

| Option                                  | Default          | Effect                                                                                                 |
| --------------------------------------- | ---------------- | ------------------------------------------------------------------------------------------------------ |
| `include.notes`                         | `true`           | Speaker notes.                                                                                         |
| `include.headersFooters`                | `true`           | DOCX headers and footers, and PPTX slide footers; each distinct text once.                             |
| `include.hidden`                        | `false`          | Hidden text, slides, sheets, rows, columns and shapes; see [Hidden content](#hidden-content).          |
| `include.footnotes`, `include.comments` | `true`, `false`  | DOCX footnotes and endnotes; DOCX comments.                                                            |
| `limits`                                | `DEFAULT_LIMITS` | Overrides for some of the limits; see [Limits and untrusted input](#limits-and-untrusted-input).       |
| `onOutputLimit`                         | `'truncate'`     | `'error'` fails instead of truncating when an output limit is reached.                                 |
| `signal`                                | none             | An `AbortSignal` that cancels the call; see [Limits and untrusted input](#limits-and-untrusted-input). |
| `convert`                               | none             | A converter for DOC, RTF, ODT, XLS, XLSB, ODS, PPT and ODP files; see [Convert hook](#convert-hook).   |
| `convertFirst`                          | `false`          | Calls `convert` before the native reader; see [Convert hook](#convert-hook).                           |
| `inflateRaw`                            | none             | A raw DEFLATE decoder; see [`inflateRaw`](#runtimes-without-decompressionstream-inflateraw).           |

## Result shape

A successful result holds `status`, `format`, `text`, `blocks`, `stats`, `hidden`, `metadata`, `warnings` and
`version`, and `conversion` when a converter was used. A failed result holds an `error` instead of `stats` and
`hidden`; see [Errors](#errors).

<details>
<summary>The full result of <code>extract</code> for a two-slide deck whose second slide is hidden</summary>

```json
{
  "status": "ok",
  "format": "pptx",
  "inputFormat": "pptx",
  "text": "Q3 review\n\nRevenue up 12%\n\nTwo new markets\n\nMention the Berlin office.",
  "blocks": [
    {
      "kind": "heading",
      "level": 1,
      "text": "Q3 review",
      "path": [],
      "source": { "format": "pptx", "slide": 1, "hidden": false, "part": "slide" }
    },
    {
      "kind": "list-item",
      "level": 0,
      "ordered": false,
      "text": "Revenue up 12%",
      "path": ["Q3 review"],
      "source": { "format": "pptx", "slide": 1, "hidden": false, "part": "slide" }
    },
    {
      "kind": "list-item",
      "level": 0,
      "ordered": false,
      "text": "Two new markets",
      "path": ["Q3 review"],
      "source": { "format": "pptx", "slide": 1, "hidden": false, "part": "slide" }
    },
    {
      "kind": "paragraph",
      "text": "Mention the Berlin office.",
      "path": ["Q3 review"],
      "source": { "format": "pptx", "slide": 1, "hidden": false, "part": "notes" }
    }
  ],
  "stats": { "blocks": 4, "chars": 70, "slides": 1 },
  "hidden": {
    "found": true,
    "included": false,
    "complete": true,
    "slides": 1,
    "sheets": 0,
    "rows": 0,
    "columns": 0,
    "shapes": 0,
    "paragraphs": 0
  },
  "metadata": { "title": "Q3 review", "author": "Jane Doe", "application": "Microsoft Office PowerPoint", "slides": 2 },
  "warnings": [],
  "version": 3
}
```

</details>

<details>
<summary>The full result of <code>extract</code> for a workbook whose first sheet has an empty row 3, a hidden column C
and a text box, and whose second sheet is hidden</summary>

```json
{
  "status": "ok",
  "format": "xlsx",
  "inputFormat": "xlsx",
  "text": "Sales\n\nRegion | Revenue | Updated | Share\nNorth | 1250.5 | 2024-01-15 | 56%\nSouth | 980 | 2024-02-15 | 44%\n\nFigures in EUR",
  "blocks": [
    {
      "kind": "heading",
      "level": 1,
      "text": "Sales",
      "path": [],
      "source": { "format": "xlsx", "sheet": "Sales", "sheetNumber": 1, "hidden": false, "part": "sheet-name" }
    },
    {
      "kind": "table",
      "text": "Region | Revenue | Updated | Share\nNorth | 1250.5 | 2024-01-15 | 56%\nSouth | 980 | 2024-02-15 | 44%",
      "path": ["Sales"],
      "source": {
        "format": "xlsx",
        "sheet": "Sales",
        "sheetNumber": 1,
        "hidden": false,
        "part": "table",
        "firstRow": 1,
        "lastRow": 4,
        "firstColumn": 1,
        "lastColumn": 5
      },
      "rows": [
        ["Region", "Revenue", "Updated", "Share"],
        ["North", 1250.5, "2024-01-15", 0.56],
        ["South", 980, "2024-02-15", 0.44]
      ],
      "rowNumbers": [1, 2, 4],
      "columnNumbers": [1, 2, 4, 5]
    },
    {
      "kind": "paragraph",
      "text": "Figures in EUR",
      "path": ["Sales"],
      "source": { "format": "xlsx", "sheet": "Sales", "sheetNumber": 1, "hidden": false, "part": "drawing" }
    }
  ],
  "stats": { "blocks": 3, "chars": 122, "sheets": 1 },
  "hidden": {
    "found": true,
    "included": false,
    "complete": true,
    "slides": 0,
    "sheets": 1,
    "rows": 0,
    "columns": 1,
    "shapes": 0,
    "paragraphs": 0
  },
  "metadata": { "title": "Q3 sales", "author": "Jane Doe" },
  "warnings": [],
  "version": 3
}
```

With `include: { hidden: true }`, the table also holds column C (`"columnNumbers": [1, 2, 3, 4, 5]`) and lists it in
`"hiddenColumns": [3]`, next to `"hiddenRows": []`; the heading and table of the hidden sheet follow, with
`"hidden": true` in their `source`.

</details>

- **`status`**
  - `'ok'`: the whole document was read.
  - `'partial'`: content is missing: a warning exists that makes the result partial (see the table under
    `warnings`), or the result has no text while the file holds content that is not extracted.
  - `'empty'`: the document has no text, and no warning says that content is missing.
  - `'error'`: see [Errors](#errors).
- **`format`**: the format that was read; on a failed result, the format that was found.
- **`inputFormat`**: the kind of file that was read, from its content, such as `'xlsb'` for an XLSB file that `format: 'xlsx'`
  describes; absent for PDF, plain ZIP, CFB, unknown and encrypted OOXML files. With a converter it names the original input.
- **`text`**: the texts of the blocks, joined with a blank line (`'\n\n'`).
- **`blocks`**: a flat list in document order: in a PPTX file, slide by slide, and on each slide in the order of its
  shape tree (z-order, back to front), which is not always the visual reading order (see
  [Known limitations](#known-limitations)). Each block has a `kind` (`'heading'`, `'paragraph'`, `'list-item'` or
  `'table'`), its `text`, its `path` (on a slide: the slide title; in a workbook: the sheet name) and its `source`. In a
  DOCX file: the body first, then the footnotes, endnotes, comments, headers and footers, with `source.part` naming
  each (`'body'`, `'footnote'`, …). The `path` of a body block is the headings above it; blocks outside the body have
  `path: []`. A text box follows the paragraph it is anchored to. In an XLSX file: sheet by sheet, in tab order.
  - Speaker notes follow the blocks of their slide, with `part: 'notes'`.
  - Slide footers come at the end of the blocks, once for each distinct text, with `part: 'footer'`.
  - A slide's title placeholder becomes one `heading`, with `level: 1`.
  - A sheet gives a `heading` with its name (`level: 1`, `part: 'sheet-name'`, `path: []`), then one `table` of its
    cells (`part: 'table'`), then the text of its drawing (`part: 'drawing'`), in the order of the drawing's shapes. A
    sheet with a blank name has no heading, and its other blocks have `path: []`; a sheet without filled cells has no
    table; a sheet with neither filled cells nor drawing text gives no blocks.
  - A `list-item` also has `level`, its indent level from 0, and `ordered`, true for a numbered item.
  - `source` names the `format` and the `part`; in a PPTX file also the `slide` (from 1) and whether that slide is
    `hidden`. In an XLSX file it also names the `sheet`, its `sheetNumber` (its place in the tab order, from 1; hidden,
    chart, dialog and macro sheets have one too, so the numbers in the output can skip) and whether the sheet is
    `hidden`; a table's `source` also has `firstRow`, `lastRow`, `firstColumn` and `lastColumn`, the Excel numbers of
    the first and last row and column in the output.
  - A `table` block also has `rows`, a rectangular grid of cells. A merged cell keeps its value in its top-left
    cell, and the cells it covers are `null`. In `text`, each row is one line, the cells are joined with `' | '` and
    empty cells at the end of a row are left out.
  - An XLSX table holds a whole sheet. Rows without a filled cell are left out, and the columns run from the first to
    the last column the rows fill. `rowNumbers[i]` is the Excel row number of `rows[i]` and `columnNumbers[j]` the
    Excel column number of `rows[i][j]` (column A is 1): `rowNumbers` skips the rows that are left out, and
    `columnNumbers` the hidden columns that are. With `include: { hidden: true }`, the table also has `hiddenRows` and
    `hiddenColumns`, the Excel numbers of the hidden rows and columns it holds. Cells and merged ranges past row
    1,048,576 or column XFD (16,384), which Excel cannot write, are dropped.
  - An XLSX cell is a number (the stored double; `text` writes it with at most 15 significant digits), `true` or
    `false` (`TRUE` and `FALSE` in `text`), a string (text, an error such as `#N/A`, or a date or time as ISO text:
    `2024-01-15`, `2024-01-15T09:30:00` or `09:30:00`) or `null`. A percentage stays a number in `rows` and is
    written as Excel shows it in `text` (`0.56` → `56%`).
- **`stats`**: `blocks`, the number of blocks; `chars`, the length of `text`; in a PPTX file also `slides`, how many
  slides made it into the output, and in an XLSX file `sheets`, how many sheets did.
- **`hidden`**: the hidden content in the file; see [Hidden content](#hidden-content).
- **`metadata`**: the title, author, dates and other properties stored in the file. `application` and the counts are
  written by the program that last saved the file and may be stale. Each text property keeps at most its first
  65,536 characters.
- **`warnings`**: what could not be read in full. The list of codes and kinds may grow in minor releases.

  | `code`                   | Given when                                                                                                                                       | `kind`                                                                                                                                                                                                                | `count`                                                         | Makes the result `partial`       |
  | ------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------- | -------------------------------- |
  | `PART_SKIPPED`           | A part could not be read and was skipped; `part` names it.                                                                                       |                                                                                                                                                                                                                       |                                                                 | yes                              |
  | `OUTPUT_TRUNCATED`       | An output limit cut the output; `limit` names it.                                                                                                |                                                                                                                                                                                                                       |                                                                 | yes                              |
  | `CONTENT_SKIPPED`        | Content the reader had to leave out; `part` names where.                                                                                         | `'field'`: a DOCX field that never ends hides the text after it. `'cell-order'`: spreadsheet cells written out of row or column order. `'shared-string'`: cells that name a shared string the workbook does not have. | The characters hidden (`'field'`); the cells (the other kinds). | yes                              |
  | `UNSUPPORTED_ENCODING`   | A part declares a text encoding the runtime cannot decode and was read as UTF-8, or holds bytes that are not valid in its encoding.              |                                                                                                                                                                                                                       | The U+FFFD characters written for such bytes.                   | yes                              |
  | `UNSUPPORTED_CONTENT`    | Content whose text is not extracted. One warning per part and kind.                                                                              | `'chart'`, `'ole'`, `'altchunk'`, `'richvalue'`; `'image'` only when the result has no text.                                                                                                                          | How many.                                                       | only when the result has no text |
  | `FORMULA_RESULT_MISSING` | A sheet has formulas saved without their result; those cells are left empty. `part` names the worksheet part. Formulas are never evaluated.      |                                                                                                                                                                                                                       | The cells.                                                      | no                               |
  | `CONVERSION_SKIPPED`     | The converter was called and gave no file that could be read: it returned `null`, threw, or returned something unusable; the message says which. |                                                                                                                                                                                                                       |                                                                 | no                               |

  `PART_SKIPPED`: a slide, notes or SmartArt part, a DOCX styles, numbering, notes, comments, header or footer part, an
  XLSX worksheet, styles or drawing part, or an embedded document could not be read. `part` names it (its first 1,024
  characters, then '…' when longer). A part skipped inside an embedded Word document (altChunk) is named
  `<embedded part>!/<its name inside it>`, for example `word/afchunk.docx!/word/diagrams/data1.xml`. The first 1,000
  such parts are named; one more `PART_SKIPPED` warning, without a `part`, says that more were skipped.
- **`version`**: `EXTRACTOR_VERSION`, the version of the output rules. See
  [Versioning and changelog](#versioning-and-changelog).
- **`conversion`**: `{ from, to }` when the result was read from the file the converter returned; on a failed result,
  when the error is the converter's own or came from the file it returned; see [Convert hook](#convert-hook).

The result never contains the options or hooks you passed, so it can be logged or returned from an API without
exposing them.

## Hidden content

By default the output matches what a person sees when they open the file in Word, Excel or PowerPoint: hidden text,
slides, sheets, rows, columns and shapes are left out. Every successful result has a `hidden` summary of what was left
out. It counts only hidden items that would add text, so `found: true` means that `include: { hidden: true }` would add
something.

The library cannot ask the user whether hidden content should be read, but your application can:

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'

// Keep the bytes until the user has answered: the second call reads the file again from the start.
const bytes = await readFile('deck.pptx')
let result = await extract(bytes)

if (result.status !== 'error' && result.hidden.found) {
  const { slides, shapes } = result.hidden
  // askUser is your application's own prompt.
  if (await askUser(`This file has ${slides} hidden slide(s) and ${shapes} hidden shape(s). Include them?`)) {
    result = await extract(bytes, { include: { hidden: true } })
  }
}
```

- Keep the input until the question is answered. A `ReadableStream` can be read only once, so keep its bytes, or the
  `Blob` or `File` it came from.
- With `include: { hidden: true }`, blocks from hidden slides and sheets have `source.hidden: true`, and an XLSX table
  lists the hidden rows and columns it holds in `hiddenRows` and `hiddenColumns`. Hidden shapes on visible slides and
  sheets are not marked. Hidden Word text is counted per paragraph (`hidden.paragraphs`) and is not marked in the
  output.
- In an XLSX file, hidden and very hidden sheets count in `hidden.sheets`, hidden rows (rows a filter hides included)
  in `hidden.rows`, hidden columns in `hidden.columns` and hidden shapes of a sheet's drawing in `hidden.shapes`. A
  hidden row or column counts only when it holds a filled cell, so a template that hides all its unused columns counts
  none. In a hidden sheet only the sheet counts, not its hidden rows, columns or shapes.
- A merged range whose top-left cell is in a hidden row or column shows no value: the value is in that cell, which is
  left out, and the range's other cells are empty. `include: { hidden: true }` gives the value back, and as the cell is
  filled, `hidden.rows` or `hidden.columns` counts its row or column.
- Excel marks the drawing shape that stands in for a form control (a check box, for example) as hidden, yet shows the
  control. Its label is read as visible drawing text and is not counted as hidden.
- `hidden.complete: false` means the output was truncated before the end of the file. The counts then cover only the
  part that was read.
- A hidden footer is counted only when no visible footer shows the same text, which is known only at the end of the
  deck. When more hidden footers wait for that than the output limits could show, the next ones are counted at once,
  so in such decks `shapes` can be a little higher than what `include: { hidden: true }` would add.

## Limits and untrusted input

Every extraction runs under limits: six security limits (input size, ZIP entries, decompressed bytes per part and in
total, XML depth, memory held while reading) and four output limits (characters, blocks, table cells, table rows). Any
of them can be changed: pass the ones to change in `options.limits`, and the rest keep their defaults. `Infinity` turns
a limit off.

| Limit                                                                                                                                                                                      | Kind     | `DEFAULT_LIMITS` | `EDGE_LIMITS` |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ | -------- | ---------------- | ------------- |
| `maxInputBytes`: the size of the input                                                                                                                                                     | security | 100 MiB          | 16 MiB        |
| `maxEntries`: entries in the ZIP archive, and in the Word documents embedded in a DOCX file                                                                                                | security | 10 000           | 10 000        |
| `maxEntryBytes`: the decompressed size of one part                                                                                                                                         | security | 128 MiB          | 16 MiB        |
| `maxTotalBytes`: the decompressed size of all parts read                                                                                                                                   | security | 256 MiB          | 64 MiB        |
| `maxXmlDepth`: XML nesting depth; in a DOCX file also style chains, numbering style links and field nesting                                                                                | security | 512              | 512           |
| `maxHeldBytes`: what the reader holds in memory besides the output while it reads, as it estimates it: shared strings, cell formats, Word styles and numbering, SmartArt data, one XML tag | security | 64 MiB           | 8 MiB         |
| `maxOutputChars`: characters of `text`, and the line breaks table cells have in `rows` but not in `text`                                                                                   | output   | 20 000 000       | 2 000 000     |
| `maxBlocks`: blocks                                                                                                                                                                        | output   | 1 000 000        | 100 000       |
| `maxCells`: table cells in the output (rows × columns)                                                                                                                                     | output   | 5 000 000        | 500 000       |
| `maxRows`: table rows in the output, all tables together                                                                                                                                   | output   | 2 000 000        | 200 000       |

- **Security limits.** Going over one fails the extraction with `LIMIT_EXCEEDED`, and `error.limit` names the limit. A
  PPTX file whose slide list has more than 1,024 entries or 65,536 characters of relationship ids, or an XLSX file whose
  sheet list has more than 1,024 sheets or 65,536 characters of sheet names and relationship ids, has its presentation
  or workbook part decompressed and parsed a second time but counted once.
- **Work and memory.** The time an extraction takes grows with the bytes it decompresses, which `maxTotalBytes` bounds;
  what it holds in memory is bounded by `maxHeldBytes` and by the output limits. The repository's adversarial inputs
  (`test/budget`) are measured for every release, on Node.js 24: none takes more than 130 ms for a decompressed MiB;
  with `DEFAULT_LIMITS` none holds more than 310 MiB of live memory and each finishes in a process with a 512 MB heap;
  with `EDGE_LIMITS` none holds more than 40 MiB and each finishes in a 128 MB heap.
- **Output limits.** Going over one truncates the output by default. The result keeps the blocks produced so far, with
  `status: 'partial'` and an `OUTPUT_TRUNCATED` warning. The cut is made between blocks, and inside a table between
  rows. With `onOutputLimit: 'error'`, an output limit fails with `LIMIT_EXCEEDED` too. A Word document embedded in a
  DOCX file (altChunk) is read ahead within these limits, and a cut made while it is read ahead names `maxOutputChars`,
  or `maxBlocks` for its blocks and its table cells alike.
- **Merged ranges.** An XLSX sheet's merged ranges are held until the sheet ends, 16 bytes each, at most `maxCells` +
  16,384 of them (in a list that grows by doubling), so a sheet with millions of merged ranges holds up to about 134 MB
  at the default limits (briefly up to about 200 MB while the list grows), even when it has little text.
- **Metadata.** The output limits do not count `metadata`. Instead, each of its text properties keeps at most its
  first 65,536 characters, without a warning.

For files you trust, for example your own documents, every limit can be turned off:

```js
import { DEFAULT_LIMITS, extract } from 'js-officeparser'

const unlimited = Object.fromEntries(Object.keys(DEFAULT_LIMITS).map((key) => [key, Infinity]))
const result = await extract(file, { limits: unlimited })
```

What remains is the memory of the machine, the runtime's own limits (such as the longest string it allows) and a few
fixed checks no real document reaches: an XML element with more than 4,096 attributes, for example, makes its part
count as corrupt (Office writes a few dozen at most). In the same way, a relationship whose target is longer than
1,024 characters leads to a part that is not found, and the relationships of a part whose own name is longer than that
are not read (the part names Office writes have a few dozen characters).

For untrusted files, pass lower limits and a time limit:

```js
import { EDGE_LIMITS, extract } from 'js-officeparser'

const result = await extract(file, { limits: EDGE_LIMITS, signal: AbortSignal.timeout(5_000) })
```

- **Timeouts.** An aborted `signal` makes `extract` reject with `signal.reason` (a `TimeoutError` for
  `AbortSignal.timeout`). With or without a signal, the library gives the event loop a turn after every 50 ms of parsing
  and checks the signal then, so a timer can fire during a long extraction. Three steps cannot be interrupted and are
  bounded by the limits instead: reading one XML tag (`maxHeldBytes`), building one table of a DOCX or PPTX file
  (`maxCells`) and joining the final text (`maxOutputChars`). On the adversarial inputs the longest gap is 60 ms with
  `EDGE_LIMITS` and 120 ms with `DEFAULT_LIMITS`.
- **Cloudflare Workers.** `performance.now()` does not advance during CPU-only work there, so the library also gives the
  event loop a turn after every 1,024 steps of work while the clock stands still. Whether an `AbortSignal.timeout` then
  fires in the middle of a parse on Workers is not tested; the platform's CPU time limit and the byte and output limits
  (`EDGE_LIMITS`) bound the work.
- **Node.js servers.** The most robust setup runs each extraction in a worker thread with a memory cap and a deadline.
  The thread is terminated when the deadline passes, even in the middle of CPU-bound work.

<details>
<summary>Recipe: each extraction in a worker thread, with a memory cap and a deadline</summary>

```js
// extract-worker.mjs
import { parentPort, workerData } from 'node:worker_threads'
import { EDGE_LIMITS, extract } from 'js-officeparser'

parentPort.postMessage(await extract(workerData, { limits: EDGE_LIMITS }))
```

```js
// extract-in-worker.mjs
import { Worker } from 'node:worker_threads'

export function extractInWorker(bytes, timeoutMs = 10_000) {
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL('./extract-worker.mjs', import.meta.url), {
      workerData: bytes, // copied into the worker
      resourceLimits: { maxOldGenerationSizeMb: 256 },
    })
    const timer = setTimeout(() => {
      worker.terminate()
      reject(new Error(`extraction took longer than ${timeoutMs} ms`))
    }, timeoutMs)
    worker.once('message', (result) => {
      clearTimeout(timer)
      resolve(result)
    })
    worker.once('error', (err) => {
      clearTimeout(timer)
      reject(err)
    })
    worker.once('exit', (code) => {
      clearTimeout(timer)
      reject(new Error(`the extraction worker stopped with exit code ${code}`))
    })
  })
}
```

A promise settles only once: after a result or a timeout, the `reject` in the `exit` handler does nothing.

</details>

What the library does and does not do with a file:

- It never uses the network and never follows links to external files, templates or images.
- It never evaluates code and does not touch global objects.
- An XML part that contains `<!DOCTYPE` is treated as corrupt, so no entity is ever expanded.
- A ZIP file with data in front of its first entry (a polyglot) is rejected as corrupt.
- The CRC-32 of every part that is read is checked; a part that does not match it is corrupt.
- Bytes after the end of the ZIP archive are ignored. A name that two entries share is refused when a part is read
  by it.

**`detectFormat` is not a malware scanner.** It names a format from the file's content (never from its name) and reads
only enough of the file to do so:

```js
import { detectFormat } from 'js-officeparser'

const format = await detectFormat(bytes) // 'pptx', 'docx', 'xlsx', 'pdf', 'doc', 'odp', 'zip', 'unknown', …
```

A file that `detectFormat` calls `'pptx'` may still be broken, oversized or malicious. Use `extract`, with limits, to
read it. In a runtime without `DecompressionStream('deflate-raw')`, pass `inflateRaw` to `detectFormat` too. To report a
vulnerability, see [SECURITY.md](SECURITY.md).

## Errors

`extract` rejects only in three cases:

- a `TypeError` for a wrong input or option (a detached buffer included), or a `RangeError` for a negative or `NaN`
  limit;
- your own read error, when reading the input fails (a stream or Blob that errors);
- `signal.reason`, when the signal is aborted.

Every document problem resolves to a result with `status: 'error'` and an `error.code`:

| `error.code`          | Meaning                                                                                                                                                                                                                                                                                         |
| --------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `UNSUPPORTED_FORMAT`  | Not a format this entry point reads. `format` names what was found, such as `'pdf'`, `'odp'` without a converter, `'pptx'` at `js-officeparser/xlsx`, `'xlsb'` at a subpath entry point without a converter (the message says that the `js-officeparser` entry point reads it), or `'unknown'`. |
| `CORRUPT`             | A broken ZIP archive, malformed XML or a missing main part.                                                                                                                                                                                                                                     |
| `ENCRYPTED`           | The document is password-protected.                                                                                                                                                                                                                                                             |
| `LIMIT_EXCEEDED`      | A security limit was exceeded, or an output limit with `onOutputLimit: 'error'`. `error.limit` names it.                                                                                                                                                                                        |
| `CONVERSION_FAILED`   | The convert hook threw, or returned a file of the wrong format or a detached buffer, for a file this entry point does not read natively.                                                                                                                                                        |
| `UNSUPPORTED_RUNTIME` | The runtime lacks something the file needs: `DecompressionStream('deflate-raw')` for a compressed file when no [`inflateRaw`](#runtimes-without-decompressionstream-inflateraw) is given, or a UTF-16 `TextDecoder` for an XLSB file or a part written in UTF-16.                               |
| `INTERNAL`            | A bug in js-officeparser, or an error thrown by your `inflateRaw`. Please report bugs.                                                                                                                                                                                                          |

- The underlying error of `INTERNAL` and `CONVERSION_FAILED` is in `error.cause`. That property is non-enumerable, so
  it stays out of JSON and logs.
- A failed result still has `text: ''` and `blocks: []`, so reading them needs no check.
- New codes may be added in minor releases.

`extractText` rejects with an `ExtractError`, which has the same `code`, `format`, `part` and `limit`. **Check its
`code` rather than using `instanceof ExtractError`.** An application can load the package more than once, for example
its ES module and its CommonJS build, or two installed versions. Each copy has its own `ExtractError` class, so
`instanceof` can be false for a genuine `ExtractError`.

```js
import { extractText } from 'js-officeparser'

try {
  console.log(await extractText(bytes))
} catch (err) {
  switch (err?.code) {
    case 'ENCRYPTED':
      console.error('This file is password-protected.')
      break
    case 'UNSUPPORTED_FORMAT':
      console.error(`Cannot read this file (${err.format}).`)
      break
    default:
      throw err
  }
}
```

## Per-slide text

The plain text does not mark where one slide ends and the next begins; no "Slide 3" text is added. For text per
slide, group the blocks by `source.slide`:

```js
import { extract } from 'js-officeparser'

const result = await extract(bytes)
if (result.status !== 'error') {
  const slides = new Map()
  for (const block of result.blocks) {
    if (block.source.format !== 'pptx' || block.source.part !== 'slide') continue
    const texts = slides.get(block.source.slide) ?? []
    texts.push(block.text)
    slides.set(block.source.slide, texts)
  }
  for (const [slide, texts] of slides) console.log(`Slide ${slide}:\n${texts.join('\n')}`)
}
```

- `source.slide` is the slide number that PowerPoint shows (from 1). Left-out hidden slides keep their numbers.
- To include speaker notes, also accept `part: 'notes'`.
- Slide footers come at the end of the blocks, once for each distinct footer text, with `part: 'footer'`. Their
  `source.slide` is the first slide that shows them.

## Per-sheet text

The cells of a sheet are one `table` block, after a `heading` with the sheet's name; a sheet without filled cells has no
table, and one with a blank name no heading. For the cells of each sheet, take the tables:

```js
import { extract } from 'js-officeparser'

const result = await extract(bytes)
if (result.status !== 'error')
  for (const block of result.blocks)
    if (block.kind === 'table' && block.source.format === 'xlsx') console.log(block.source.sheet, block.rows)
```

- `source.sheet` is the sheet's name, and `source.sheetNumber` its place in the tab order (from 1). Every sheet keeps
  its number: left-out hidden sheets, chart sheets, dialog and macro sheets included.
- `rowNumbers` and `columnNumbers` give the Excel row and column of each cell. To split a large sheet into parts that
  keep their place, slice `rows` and `rowNumbers` together.
- The text of a sheet's drawing follows its table, with `part: 'drawing'`.

## Runtimes without DecompressionStream: `inflateRaw`

js-officeparser decompresses with the built-in `DecompressionStream('deflate-raw')`. A runtime without it, such as
React Native (Hermes), can pass its own raw DEFLATE decoder as `inflateRaw`. With [fflate](https://github.com/101arrowz/fflate):

```js
import { inflateSync } from 'fflate'
import { extract } from 'js-officeparser'

const result = await extract(bytes, {
  inflateRaw: (compressed, declaredSize) => inflateSync(compressed, { out: new Uint8Array(declaredSize + 1) }),
})
```

- The function receives `(compressed, declaredSize, maxBytes)` and must not decompress much more than `maxBytes`
  bytes.
- js-officeparser calls it only when the part's declared size is within the limits:
  `declaredSize ≤ maxBytes`, where `maxBytes` is the smaller of `maxEntryBytes` and what is left of `maxTotalBytes`.
  The buffer allocated above therefore stays within your limits plus one byte, and fflate never writes past its end.
- A part may be decompressed more than once, and each time the function gets the same arguments.
- A result whose length differs from `declaredSize`, or is longer than `maxBytes`, makes the part corrupt. This is
  why the buffer has one spare byte: fflate stops without an error when its buffer is full, so with a buffer of
  exactly `declaredSize` bytes a part that holds more data than its header declares would come back cut to the
  declared size and be read as sound.
- An error thrown by the function gives an `INTERNAL` result, with the error as its `cause`.
- When the option is given, it is used for every compressed part, even where `DecompressionStream` exists.
- A call cannot be interrupted. With a `signal`, js-officeparser checks it right before and right after each call, so
  a timeout can take effect up to one call late: the time your function takes to decompress the largest part.
- `detectFormat` takes `inflateRaw` too. Without it, in a runtime without `DecompressionStream('deflate-raw')`, it
  rejects with the message of the `UNSUPPORTED_RUNTIME` error when it has to read a compressed part.

**Memory:** `DecompressionStream` decodes a part chunk by chunk, but `inflateRaw` decompresses each part into memory
all at once. Peak memory then grows by the size of the largest part read. Keep `maxEntryBytes` and `maxTotalBytes` at
values your runtime can hold.

## Convert hook

Legacy and OpenDocument files can be read through a converter that turns them into OOXML. A converter is a function
that receives the file and returns the converted file, or `null` when it cannot convert it. This example uses a fake
converter that returns a PPTX the application already has:

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'

// A fake converter for illustration: a real one would convert `bytes` from `from` to `to`.
const result = await extract(await readFile('slides.odp'), {
  convert: async ({ bytes, from, to, maxBytes, signal }) => (from === 'odp' ? readFile('converted.pptx') : null),
})
if (result.conversion) console.log(`read as ${result.conversion.to}, converted from ${result.conversion.from}`)
```

- **When it is called.** The detected format must be convertible (`doc`, `rtf`, `odt`, `xls`, `xlsb`, `ods`, `ppt` or
  `odp`), and the entry point must read its target: doc/rtf/odt → docx, xls/xlsb/ods → xlsx, ppt/odp → pptx. Every
  convertible format can be read this way: DOC, RTF, ODT, XLS, XLSB, ODS, PPT and ODP files. A file the entry point
  reads natively (XLSB at the root) is read natively instead: the converter is called for it only after native reading
  failed as corrupt, or first with `convertFirst: true`.
- **At most once per call.** It is never called for encrypted files, PDF, plain ZIP, unknown CFB files or unknown
  files.
- **What it returns.** For a file without a native reader, `null` gives `UNSUPPORTED_FORMAT`, and a thrown error or a
  file that is not the target format gives `CONVERSION_FAILED`. For a file the entry point reads natively, any of these
  leaves the file to the native reader (or leaves the native error as the result). A `CONVERSION_SKIPPED` warning says
  that the converter gave no file: after a `null`, and after any of these for a file the entry point reads natively.
- **The converted file is untrusted input.** It is detected again and read under the same limits. It must not be
  larger than `maxBytes` (equal to `limits.maxInputBytes`).
- **`result.conversion`.** It holds `{ from, to }` when the result was read from the converted file, and on a failed
  result whose error is the converter's (`CONVERSION_FAILED`) or came from the converted file.
- **Cancellation.** The `signal` passed to `extract` is passed on to the converter. If it aborts, `extract` rejects with
  `signal.reason` at once, even when the converter ignores the signal; the converter also receives `native`, which is
  `true` only with `convertFirst`, for a file the entry point reads natively.
- **The input bytes.** `file.bytes` may be a view of the buffer you passed to `extract`; the converter must not transfer
  or modify it. With `convertFirst` the converter gets a copy.

Without `convert`, these files give `UNSUPPORTED_FORMAT` with a message such as: "This is a legacy or OpenDocument file
(PPT). Pass options.convert to read it, for example with the LibreOffice converter from js-officeparser/libreoffice."

The official converter, `js-officeparser/libreoffice`, is described in [LibreOffice converter](#libreoffice-converter).

**A converter that calls a remote service sends the whole document to that service.** Whether the files of your users
may leave your system is your decision; make it deliberately.

## LibreOffice converter

`js-officeparser/libreoffice` runs LibreOffice as a child process and turns legacy and OpenDocument files into OOXML,
for the [`convert` hook](#convert-hook). It works in Node.js only (the `node` export condition). **LibreOffice must be
installed on the machine that runs your code, such as your server.** It is not available in browsers or edge runtimes;
there, use a converter that calls your own server, as described in [Convert hook](#convert-hook).

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'
import { libreOffice } from 'js-officeparser/libreoffice'

const convert = libreOffice() // finds LibreOffice at the first conversion
const result = await extract(await readFile('report.doc'), { convert })
```

Files that need LibreOffice:

| Files                                        | How                                                                                                    |
| -------------------------------------------- | ------------------------------------------------------------------------------------------------------ |
| Word: DOC, DOT, RTF, ODT                     | Through the hook.                                                                                      |
| Word: OTT                                    | With `convertWithLibreOffice`, as in [the two-step recipe](#reading-other-files-in-two-steps).         |
| Excel: XLS, XLT, ODS                         | Through the hook.                                                                                      |
| Excel: OTS                                   | In two steps.                                                                                          |
| PowerPoint: PPT, PPS, POT, ODP               | Through the hook.                                                                                      |
| PowerPoint: OTP                              | In two steps.                                                                                          |
| Word 6.0 and Word 95                         | Through the hook: the converter tries the Word 97, Word 95 and Word 6.0 import filters in turn.        |
| Excel 5.0/95 and earlier                     | Through the hook (the Excel 97, Excel 95 and Excel 5.0/95 filters are tried in turn), or in two steps. |
| Works, WordPerfect, Word 2.0, BIFF2 to BIFF4 | In two steps.                                                                                          |
| PowerPoint 95 and earlier                    | LibreOffice does not read them either.                                                                 |

`libreOffice(options)` checks its options at once and throws a `TypeError` or `RangeError` for a wrong one. All are
optional:

| Option        | Default                   | Meaning                                                                                                                                                 |
| ------------- | ------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `path`        | found at first conversion | The `soffice` to run; when given, no search is made.                                                                                                    |
| `timeoutMs`   | `120000`                  | The time one conversion may take, in milliseconds; after it the whole process tree is killed.                                                           |
| `concurrency` | `1`                       | How many conversions run at once.                                                                                                                       |
| `maxQueue`    | `16`                      | How many conversions may wait for a free slot; one more is rejected at once.                                                                            |
| `tempDir`     | `os.tmpdir()`             | The folder that holds the temporary folder of each conversion.                                                                                          |
| `mode`        | `'always'`                | `'always'` converts every file the hook is called with; `'fallback'` returns `null` when `file.native` is true, which happens only with `convertFirst`. |

### Behavior

- **Failures.** A conversion that fails gives `CONVERSION_FAILED`; the reason is the `cause` of the error. It is a
  message such as: "LibreOffice was not found. Install it, pass options.path or set JS_OFFICEPARSER_SOFFICE.", "The
  LibreOffice queue is full (maxQueue 16).", "LibreOffice could not be started (path).", "LibreOffice did not finish
  within 120000 ms; the process tree was killed.", "LibreOffice exited with code 1." (or "LibreOffice was stopped by
  SIGSEGV.", for a signal), "LibreOffice produced no output file.", "The converted file is larger than maxBytes (...
  bytes)." and "The converted file is not a regular file." For the timeout, exit-code and no-output errors, the `cause`
  of that error holds the end of LibreOffice's stderr; "could not be started" carries the error of the failed start.
  Other errors, such as a missing `tempDir`, can also reach you.
- **`'always'` and `'fallback'`.** The entry point reads a file it can read natively before it calls the hook, so
  without `convertFirst` the two modes behave alike. With `convertFirst: true`, `'always'` converts every file and
  `'fallback'` leaves natively readable files alone. When LibreOffice fails for a natively readable file, the file is
  read natively and the `CONVERSION_SKIPPED` warning carries LibreOffice's message.
- **Cancellation.** Aborting the `signal` of `extract` kills the LibreOffice process tree and removes its temporary
  folder; `extract` rejects with `signal.reason`. LibreOffice runs in its own process group, so a Ctrl-C in the
  terminal does not reach it. To stop conversions when your process stops, abort their signal on SIGINT and SIGTERM, as
  the CLI does.

### Where LibreOffice is searched

`findLibreOffice()` resolves to the path of `soffice`, or to `undefined`. It looks, in this order, at:

1. the `JS_OFFICEPARSER_SOFFICE` environment variable;
2. the folders of `PATH` (`soffice` and `libreoffice`; on Windows `soffice.exe` and `libreoffice.exe`), leaving out
   `/snap/` folders;
3. the usual install paths: on macOS `/Applications/LibreOffice.app/Contents/MacOS/soffice`; on Windows
   `LibreOffice\program\soffice.exe` under `ProgramFiles` and `ProgramFiles(x86)`; on Linux `/usr/bin/soffice`,
   `/usr/bin/libreoffice`, then the newest `/opt/libreoffice*/program/soffice`.

`options.path` skips the search.

### Reading other files in two steps

Files the hook never sees, such as Works, WordPerfect, Word 2.0 and damaged files, can be converted first. The
conversion lets LibreOffice detect the file type; `extension` is a hint for it.

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'
import { convertWithLibreOffice } from 'js-officeparser/libreoffice'

const docx = await convertWithLibreOffice(await readFile('letter.wps'), { to: 'docx', extension: 'wps' })
const result = await extract(docx)
```

`convertWithLibreOffice` rejects when the conversion fails. It takes `path`, `timeoutMs` and `tempDir` like the hook,
and `to` (`'docx'`, `'xlsx'` or `'pptx'`), `extension`, `signal` and `maxBytes`.

### Security

- Each conversion runs in its own temporary folder, with its own LibreOffice profile; the folder is removed afterwards.
- Macros are turned off, and links and linked content are not updated.
- The environment is minimal: the environment variables of your application do not reach LibreOffice.
- No shell is used.
- LibreOffice is a large attack surface. For files you do not trust, run it in a container or sandbox, as a separate,
  unprivileged operating-system user.

### Platforms

- On Linux, CI tests the converter with a real LibreOffice. On macOS it is tested with a stand-in `soffice` written in
  Node.js.
- On Windows the code path exists (`taskkill` ends the process tree) but is not tested. A LibreOffice process left
  behind after a successful conversion is not killed there, because Node.js has no Job Objects and killing by pid
  after the exit could hit an unrelated process; timeouts and aborts still kill the tree.
- Bun and Deno are expected to work through their Node.js compatibility layer; this is not tested.
- LibreOffice installed with snap is not found automatically; pass `path` and a `tempDir` under `$HOME`.

On the command line, [`--libreoffice[=path]`](#cli) does the same.

## Supported environments

| Environment                                                                 | Status                                                                                                                                                                                                                            |
| --------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Node.js 22.12, 24, 26 and the current Node.js                               | Tested in CI: the test suite on all four. On 22.12 and 24 the built package reads the real-file fixtures and a corpus of real files, and the packed package is imported (ESM), required (CommonJS) and its command-line tool run. |
| Bun, Deno 2                                                                 | Tested in CI: the packed package, imported as an ES module, and the built ES module on the real-file fixtures.                                                                                                                    |
| CommonJS with Jest                                                          | Tested in CI: a CommonJS project with Jest uses the packed package.                                                                                                                                                               |
| TypeScript 5.9                                                              | Tested in CI: the published types with the DOM lib, with `@types/node` only and with `@cloudflare/workers-types`; `moduleResolution` node10, node16 and bundler.                                                                  |
| Chromium                                                                    | Tested in CI: the built ES module in headless Chrome reads the real-file fixtures from a `Uint8Array`, a `Blob` and a `ReadableStream`.                                                                                           |
| Cloudflare Workers (workerd)                                                | Tested in CI: the built ES module in workerd reads the real-file fixtures. The platform's memory and CPU limits are not part of that test.                                                                                        |
| Firefox 113+, Safari 16.4+                                                  | Expected to work; not tested.                                                                                                                                                                                                     |
| Runtimes without `DecompressionStream('deflate-raw')`, such as React Native | Through the [`inflateRaw`](#runtimes-without-decompressionstream-inflateraw) option.                                                                                                                                              |
| `js-officeparser/libreoffice`                                               | Node.js 22.12+ on Linux (tested in CI with LibreOffice) and macOS (tested with a stand-in soffice); Windows not tested.                                                                                                           |

## Known limitations

In this release:

- **DOCX, XLSX, XLSB and PPTX natively.** The other legacy and OpenDocument files are read through the
  [LibreOffice converter](#libreoffice-converter) or another [converter](#convert-hook).
- **Encrypted files.** Password-protected files, including XLS files that Excel protected with its built-in default
  password, give `ENCRYPTED` and are never passed to the converter.
- **Damaged legacy files.** A damaged legacy file can come back as `empty` instead of `CONVERSION_FAILED`: LibreOffice
  may accept it and produce an empty document. Through the convert hook LibreOffice is always given the file's import
  filter, so it does not read a damaged file as plain text.
- **Shapes are read in z-order.** That is the order of the slide's shape tree, from back to front, not the visual
  reading order. A text box drawn last comes last, even when it sits at the top of the slide. The shapes of a sheet's
  drawing come in the same order, after the sheet's table.
- **No list numbers in PowerPoint files.** List items carry `ordered` and `level`, but no number or bullet appears in
  the text. List detection is a heuristic:
  - in body and content placeholders, a paragraph is a list item unless its bullet is turned off;
  - in text boxes, only paragraphs with an explicit bullet or number are list items;
  - styles inherited from slide layouts and masters are not followed.
- **No list numbers or right-to-left refinements in Word files.** List items carry `ordered` and `level`, not the number
  Word would show; right-to-left text is extracted in storage order.
- **Equations in Word files.** Hidden formatting on the runs inside an equation is ignored, so that text is extracted
  even when hidden. A text box inside an equation is not read, and neither is text in ordinary Word runs placed directly
  inside an equation, outside its math runs.
- **Formulas are not evaluated.** An Excel cell with a formula gives the result saved with it. A formula saved without
  its result leaves the cell empty and gives a `FORMULA_RESULT_MISSING` warning. Files written by libraries such as
  openpyxl or ExcelJS often save formulas without their results.
- **Number formats in Excel files.** Only date, time and percentage formats are applied: dates and times become ISO
  text, and percentages are written as Excel shows them. Other formats, such as currency, thousands separators,
  fractions, scientific notation and durations (`[h]:mm`), are not: the cell's text is the plain number (`1234.5`, not
  `$1,234.50`).
- **Rich-value cells in Excel files.** A picture in a cell, an `IMAGE()` formula or a linked data type gives the value
  saved in the cell (often `#VALUE!`) and an `UNSUPPORTED_CONTENT` warning with `kind: 'richvalue'`.
- **No comments, notes or pivot tables in Excel files (XLSX and XLSB).** Cell comments and notes are not read
  (`include.comments` is for Word documents), and neither are pivot table definitions or their cached text; the values a pivot table shows are cells of its sheet and
  are read as such. Sheet headers and footers are not read either.
- **No chart text.** The titles, series and categories of charts are not extracted. A chart, and in a workbook a chart
  sheet, gives an `UNSUPPORTED_CONTENT` warning with `kind: 'chart'`, and an OLE object one with `kind: 'ole'`; hidden
  content that is left out gives none.
- **No layout or master text.** The text of slide layouts and masters is never extracted, and neither are the date
  and slide-number placeholders.
- **Symbol fonts in Word files.** Symbol is read in full; of Wingdings and Wingdings 2, the common characters
  (arrows, faces, check marks, ballot boxes, bullets, circled digits). Any other symbol is written as U+FFFD. Only
  a run's own font counts: a symbol font that comes from a style or the theme is not followed.
- **Text encodings of XML parts.** A part is read as UTF-8 or UTF-16, or in the encoding its XML declaration names
  when the runtime's `TextDecoder` has it. Otherwise it is read as UTF-8, with an `UNSUPPORTED_ENCODING` warning.
- **No OCR.** Text inside images is not read. A file that gives no text but holds pictures, such as a scanned
  document, has `status: 'partial'` and an `UNSUPPORTED_CONTENT` warning with `kind: 'image'`.

## CLI

```sh
npx js-officeparser report.docx
npx js-officeparser sales.xlsx
npx js-officeparser deck.pptx
npx js-officeparser deck.pptx --json > result.json
cat deck.pptx | npx js-officeparser -
```

```text
js-officeparser <file|-> [--json] [--hidden] [--comments] [--no-footnotes] [--no-notes] [--no-headers-footers] [--on-output-limit=error] [--libreoffice[=path]]
js-officeparser --help | --version
```

| Option                    | Effect                                                                                                                                                                                                                                 |
| ------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `-`                       | Read the file from stdin.                                                                                                                                                                                                              |
| `--json`                  | Print the whole result as JSON, for a failed extraction too.                                                                                                                                                                           |
| `--hidden`                | Include hidden text, slides, sheets, rows, columns and shapes.                                                                                                                                                                         |
| `--comments`              | Word documents: include comments.                                                                                                                                                                                                      |
| `--no-footnotes`          | Leave out DOCX footnotes and endnotes.                                                                                                                                                                                                 |
| `--no-notes`              | Leave out PPTX speaker notes.                                                                                                                                                                                                          |
| `--no-headers-footers`    | Leave out DOCX headers and footers and PPTX slide footers.                                                                                                                                                                             |
| `--on-output-limit=error` | Fail instead of truncating when an output limit is reached.                                                                                                                                                                            |
| `--libreoffice[=path]`    | Convert legacy and OpenDocument files with [LibreOffice](#libreoffice-converter), found automatically or at `path`; needs LibreOffice installed; used for files without a native reader and for files the native reader finds corrupt. |
| `-h`, `--help`            | Print the usage.                                                                                                                                                                                                                       |
| `--version`               | Print the package version.                                                                                                                                                                                                             |

- **Output.** The text goes to stdout, so it can be piped. Warnings, errors and the note on left-out hidden content
  (for example `note: 1 hidden slide skipped; use --hidden`) go to stderr. With `--json`, the warnings and the
  `hidden` summary are part of the JSON on stdout instead.
- **Limits.** The default limits apply.

| Exit code | When                                                                                                |
| --------- | --------------------------------------------------------------------------------------------------- |
| `0`       | The file was read (status `ok`, `partial` or `empty`).                                              |
| `1`       | A document error.                                                                                   |
| `2`       | A usage error, a file that cannot be read, output that cannot be written, or LibreOffice not found. |

Ctrl-C (SIGINT), SIGTERM or SIGHUP stops a running LibreOffice conversion and removes its temporary folder; then the
command ends by that signal, as it does without `--libreoffice` (a shell reports 130, 143 or 129).

A failed write stops the output and is reported in one error line (in text mode the warnings and the note still
follow on stderr); it gives `2` even for a document error. When a pipe's reader stops early (`| head`), the rest is
dropped quietly and the exit code stays as it would have been.

## Versioning and changelog

js-officeparser 2.x follows [semantic versioning](https://semver.org/). Changes are listed in the
[changelog](CHANGELOG.md), which also ships in the package.

- **The output has its own version.** `EXTRACTOR_VERSION`, the result's `version` field, is the version of the output
  rules; the changelog names the release that raised it each time. A release that changes the output for a document
  is at least a minor release: it raises `EXTRACTOR_VERSION` and lists the change under "Output changes" in the
  changelog. Patch releases never change the output.
- **Lists that may grow in minor releases:** the error codes, the warning codes and the formats `detectFormat` names.

## Security

To report a vulnerability, use GitHub's private vulnerability reporting as described in [SECURITY.md](SECURITY.md),
not a public issue. How the library handles untrusted files is described in
[Limits and untrusted input](#limits-and-untrusted-input).

## License

[MIT](LICENSE) © Emre Karameşe
