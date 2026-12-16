# The result

[Back to the README](../README.md)

## Input

The input is the file's content, never a file path:

- **`Uint8Array` or `ArrayBuffer`.** Node.js `Buffer`s are `Uint8Array`s, so `await fs.promises.readFile(path)` works.
  The input is read in place and never modified. A `Uint8Array` over a `SharedArrayBuffer` is copied once first. A
  buffer that was transferred (detached), for example with `postMessage`, is rejected with a `TypeError`.
- **`Blob` or `File`.** Only the byte ranges that are needed are read. In Node.js, `fs.openAsBlob(path)` gives a Blob
  backed by the file (stable since Node.js 22.17). In a browser, pass the `File` from an `<input type="file">`.
- **`ReadableStream<Uint8Array>`**, such as `response.body` of a `fetch`. It is buffered in memory, up to
  `maxInputBytes`, because a ZIP file is read from its end. Chunks of 64 KiB or more are kept as they are, not copied:
  do not change them after enqueueing them.

## Result shape

A successful result holds `status`, `format`, `text`, `blocks`, `stats`, `hidden`, `metadata`, `warnings` and
`version`, and `conversion` when a converter was used. A failed result holds an `error` instead of `stats` and
`hidden`; see [Errors](errors.md).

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
  "version": 4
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
  "text": "Sales\n\nRegion\tRevenue\tUpdated\tShare\nNorth\t1250.5\t2024-01-15\t56%\nSouth\t980\t2024-02-15\t44%\n\nFigures in EUR",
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
      "text": "Region\tRevenue\tUpdated\tShare\nNorth\t1250.5\t2024-01-15\t56%\nSouth\t980\t2024-02-15\t44%",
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
  "stats": { "blocks": 3, "chars": 104, "sheets": 1 },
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
  "version": 4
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
  - `'error'`: see [Errors](errors.md).
- **`format`**: the format that was read; on a failed result, the format that was found.
- **`inputFormat`**: the kind of file that was read, from its content, such as `'xlsb'` for an XLSB file that `format: 'xlsx'`
  describes; absent for PDF, plain ZIP, CFB, unknown and encrypted OOXML files. With a converter it names the original input.
- **`text`**: the texts of the blocks, joined with a blank line (`'\n\n'`).
- **`blocks`**: a flat list in document order: in a PPTX file, slide by slide, and on each slide in the order of its
  shape tree (z-order, back to front), which is not always the visual reading order (see
  [Known limitations](formats.md#known-limitations)). Each block has a `kind` (`'heading'`, `'paragraph'`,
  `'list-item'` or `'table'`), its `text`, its `path` (on a slide: the slide title; in a workbook: the sheet name) and
  its `source`. In a DOCX file: the body first, then the footnotes, endnotes, comments, headers and footers, with
  `source.part` naming each (`'body'`, `'footnote'`, …). The `path` of a body block is the headings above it; blocks
  outside the body have `path: []`. A text box follows the paragraph it is anchored to. In an XLSX file: sheet by
  sheet, in tab order.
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
    cell, and the cells it covers are `null`. In `text`, each row is one line; see [Tables in the text](tables.md).
  - An XLSX table holds a whole sheet. Rows and columns without a filled cell are left out. `rowNumbers[i]` is the
    Excel row number of `rows[i]` and `columnNumbers[j]` the Excel column number of `rows[i][j]` (column A is 1):
    `rowNumbers` and `columnNumbers` skip the rows and columns that are left out; see
    [Columns of a sheet](tables.md#columns-of-a-sheet). With `include: { hidden: true }`, the table also has
    `hiddenRows` and `hiddenColumns`, the Excel numbers of the hidden rows and columns it holds. Cells and merged ranges
    past row 1,048,576 or column XFD (16,384), which Excel cannot write, are dropped.
  - An XLSX cell is a number (the stored double; `text` writes it as its number format shows it, see
    [Numbers](tables.md#numbers)), `true` or `false` (`TRUE` and `FALSE` in `text`), a string (text, an error such as
    `#N/A`, or a date or time as ISO text: `2024-01-15`, `2024-01-15T09:30:00` or `09:30:00`) or `null`. A percentage
    stays a number in `rows` and is written as Excel shows it in `text` (`0.56` → `56%`). A string is the text of the
    cell. Text from the workbook's shared-string table has its whitespace normalized (a run of spaces or tabs is one
    space, and each line is trimmed); text written in the cell itself, such as an inline string or the text result of a
    formula, is kept as the file has it. A line break inside a cell is "\n" in both. A text of the cell itself longer
    than `maxOutputChars` + 1 characters is never in `rows`: the table stops before its row, with an `OUTPUT_TRUNCATED`
    warning (see [Limits and untrusted input](limits.md)).
- **`stats`**: `blocks`, the number of blocks; `chars`, the length of `text`; in a PPTX file also `slides`, how many
  slides made it into the output, and in an XLSX file `sheets`, how many sheets did.
- **`hidden`**: the hidden content in the file; see [Hidden content](#hidden-content).
- **`metadata`**: the title, author, dates and other properties stored in the file. `application` and the counts are
  written by the program that last saved the file and may be stale. Each text property keeps at most its first
  65,536 characters.
- **`warnings`**: what could not be read in full. The list of codes and kinds may grow in minor releases.

  | `code`                   | Given when                                                                                                                                       | `kind`                                                                                                                                                                                                                                                                                                            | `count`                                                                | Makes the result `partial`       |
  | ------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------ | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------- | -------------------------------- |
  | `PART_SKIPPED`           | A part could not be read and was skipped; `part` names it.                                                                                       |                                                                                                                                                                                                                                                                                                                   |                                                                        | yes                              |
  | `OUTPUT_TRUNCATED`       | An output limit cut the output; `limit` names it.                                                                                                |                                                                                                                                                                                                                                                                                                                   |                                                                        | yes                              |
  | `CONTENT_SKIPPED`        | Content the reader had to leave out; `part` names where.                                                                                         | `'field'`: a DOCX field that never ends hides the text after it, or a `MACROBUTTON` field's display text is cut where its instruction passes 255 characters. `'cell-order'`: spreadsheet cells written out of row or column order. `'shared-string'`: cells that name a shared string the workbook does not have. | The characters hidden or cut (`'field'`); the cells (the other kinds). | yes                              |
  | `UNSUPPORTED_ENCODING`   | A part declares a text encoding the runtime cannot decode and was read as UTF-8, or holds bytes that are not valid in its encoding.              |                                                                                                                                                                                                                                                                                                                   | The U+FFFD characters written for such bytes.                          | yes                              |
  | `UNSUPPORTED_CONTENT`    | Content whose text is not extracted. One warning per part and kind.                                                                              | `'chart'`, `'ole'`, `'altchunk'`, `'richvalue'`; `'image'` only when the result has no text.                                                                                                                                                                                                                      | How many.                                                              | only when the result has no text |
  | `FORMULA_RESULT_MISSING` | A sheet has formulas saved without their result; those cells are left empty. `part` names the worksheet part. Formulas are never evaluated.      |                                                                                                                                                                                                                                                                                                                   | The cells.                                                             | no                               |
  | `CONVERSION_SKIPPED`     | The converter was called and gave no file that could be read: it returned `null`, threw, or returned something unusable; the message says which. |                                                                                                                                                                                                                                                                                                                   |                                                                        | no                               |

  `PART_SKIPPED`: a slide, notes or SmartArt part, a DOCX styles, numbering, notes, comments, header or footer part, an
  XLSX worksheet, styles or drawing part, or an embedded document could not be read. `part` names it (its first 1,024
  characters, then '…' when longer). A part skipped inside an embedded Word document (altChunk) is named
  `<embedded part>!/<its name inside it>`, for example `word/afchunk.docx!/word/diagrams/data1.xml`. The first 1,000
  such parts are named; one more `PART_SKIPPED` warning, without a `part`, says that more were skipped.
- **`version`**: `EXTRACTOR_VERSION`, the version of the output rules. See
  [Versioning and changelog](../README.md#versioning-and-changelog).
- **`conversion`**: `{ from, to }` when the result was read from the file the converter returned; on a failed result,
  when the error is the converter's own or came from the file it returned; see [Converters](convert.md).

The result never contains the options or hooks you passed, so it can be logged or returned from an API without
exposing them.

## Hidden content

By default, content that the file marks as hidden is left out: hidden text (the Hidden font effect in Word), slides,
sheets, rows, columns and shapes. Text that is only hard to see, such as white or very small text, is not marked as
hidden and stays in the output. Every successful result has a `hidden` summary of what was left out. It counts only
hidden items that would add text, so `found: true` means that `include: { hidden: true }` would add something.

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
