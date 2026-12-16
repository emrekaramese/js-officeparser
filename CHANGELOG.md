# Changelog

## 2.6.0

### Added

- `tableText` option: `'tab'`, `'pipe'` or `'csv'` sets how the cells of a table row are joined in `text`.
- Command line: several files in one run, `--format=text|json|jsonl`, `--table-text`, `--limits=default|edge|none`,
  `--timeout=<ms>`, `--strict` (exit code 3 for a partial result) and `--`.
- `dist/js-officeparser.min.js`: the root entry point as one minified ES module, for a script tag or a CDN URL.
- The package ships `docs/` and `SECURITY.md`; `SECURITY.md` states the supported versions, what to expect after a
  report and what is in scope: the library, the command-line tool reading a file and the code of
  `js-officeparser/libreoffice`, not LibreOffice itself.
- CI checks in workerd, the Cloudflare Workers runtime, that an `AbortSignal.timeout` stops a long DOCX, XLSX, PPTX or
  XLSB file in the middle of the parse, also with `performance.now()` held still as on Workers.

### Changed

- Command line: a usage error prints its reason and a pointer to `--help` instead of the whole usage.
- Command line: error messages say what to do at the command line (convert the file or use `--libreoffice`; where the
  PDF recipe is; which files are read), a failed conversion shows its cause, and LibreOffice is looked up only when a
  file needs it.
- The `UNSUPPORTED_FORMAT` message for a file without a native reader says which format to convert it to and no longer
  names a converter.
- Command line: text mode writes control characters from a document as U+FFFD (tabs and line breaks stay), and the JSON
  formats escape U+007F to U+009F too.
- The types of `js-officeparser/libreoffice` resolve with `moduleResolution: bundler` (they needed
  `customConditions: ["node"]`).
- The README is a first screen: what is read, a measured comparison, when not to use the package and the result at a
  glance. The reference moved to `docs/`, which ships in the package.

### Output changes

`EXTRACTOR_VERSION` is 4.

- The cells of a table row are joined with a tab in `text` (they were joined with `' | '`). `tableText: 'pipe'` writes
  the former separator, with a `|` inside a cell as `\|`. A DOCX header or footer table is compared with the other
  headers and footers by that text, so it is no longer left out as a repeat of a paragraph that reads like its cells
  joined with `' | '`.
- An XLSX or XLSB table keeps only the columns that hold a filled cell, as it already kept only such rows;
  `columnNumbers` skips the others. `maxCells` counts rows × kept columns, so one cell far to the right no longer cuts a
  sheet.
- DOCX tables: a vertically merged cell past the 1,024th grid column is read like the others: a continuation with no
  merge above it is a cell of its own there too. Its text was dropped without a warning. A row follows its vertical
  merges in its first `maxCells` + 1 grid columns, and at least in its first 1,024, as a PPTX table does: past them a
  continuation is a cell of its own. A table that wide is cut by `maxCells` at its first row, with a warning; a table
  flattened into text (inside a cell or a text box) now writes such a cell's text, where a merge above it hid it.
- DOCX: the display text of a `MACROBUTTON` field is still cut where its instruction passes 255 characters, but the
  characters cut are now reported in a `CONTENT_SKIPPED` warning of kind `'field'` (one per part, their number in
  `count`), and the result is partial; where a field that never ends hides the field, they count with what it hides.
  The message of that warning names both of its causes. The cut no longer splits a character outside the Basic
  Multilingual Plane: such a character at the limit is cut whole, where the text ended in half of it before.
- XLSX and XLSB: all that a cell's value keeps in `rows` beyond its line in `text` counts towards `maxOutputChars`, for
  all tables together: the blanks, tabs and deleted characters of a cell's own text (an inline string or a formula
  result, which `rows` keeps as written), as well as the line breaks that already counted. At a `maxOutputChars` of
  100, ten sheets with two such values of 92 characters each gave 1,380 characters in `rows`; such a table is now cut
  at a row (`OUTPUT_TRUNCATED` with `limit: 'maxOutputChars'`).
- XLSX and XLSB: a cell's own text (an inline string or a formula result) longer than `maxOutputChars` + 1 characters
  stops its table before the cell's row, with `OUTPUT_TRUNCATED` (`limit: 'maxOutputChars'`), as no output can hold
  it. Such a text was put in `rows` with each run of blanks as one space and its deleted characters dropped, and the
  result was `ok`: at a `maxOutputChars` of 100, `a`, 99 spaces and `b` gave a partial result, `a`, 100 spaces and `b`
  gave `a b`. A text that is that long only as written, such as one with many `_x000D_` escapes, and fits once
  decoded, is now kept whole in `rows`; it was held squeezed too. No number, Boolean, shared-string index or date is
  read from such a text any more (soft hyphens or zero-width spaces between digits were dropped, so `1`, 150 soft
  hyphens and `2` gave the number 12), and up to 64 characters of a cell's text are read as written at any
  `maxOutputChars` (at 10, `0.000000000000001` gave 0).
- A number in an XLSX or XLSB cell is written in `text` as its number format shows it: fixed decimals, the thousands
  separator, leading zeros, currency and other text around the digits, and the sections for negative numbers and zero.
  `rows` keep the number. The separators are always `,` and `.`. A negative number whose section writes no sign of its
  own (`0.00;[Red]0.00`, `#,##0;#,##0`) is written with a `-` before it (`-1234.10`), where Excel shows the sign only
  by a color, if at all. A hyphen-minus, a minus sign or a dash (`-`, `−`, `‒`, `–`, `—`, `―`, `﹣`, `－`),
  parentheses around the number (a `(` before it that no `)` closes there, and a `)` after it that no `(` there
  opens), and `CR` or `DR` as a word are a section's own sign (`0;0" CR"` writes `5 CR`); text in parentheses is not
  (`0;"(USD) "0" (approx.)"` writes `-(USD) 5 (approx.)`).

### Fixed

- An extraction no longer leaves its OOXML package alive until the next one. The package gave its relationships a
  function of its own to look parts up, and optimized code could keep that function, and through it the package with
  the parts and relationships text it had read (some 8 to 15 MB for a deck of thousands of relationships).
- Where `performance.now()` stands still during CPU work, as on Cloudflare Workers, DOCX, XLSX and XLSB files give the
  event loop a turn about equally often, so an `AbortSignal.timeout` fires in the middle of their parse. The steps of an
  XML part were counted by the chunks it came in, and about a second of parsing passed between two turns: a shorter
  DOCX or XLSX file was read to its end. An XLSB file counted a step every 1,024 records, about twice the work of a
  step of an XML part; it counts one every 512.

## 2.5.0

### Added

- CI runs the built ES module in headless Chrome on the real-file fixtures.
- CI runs the built ES module in workerd, the Cloudflare Workers runtime, on the real-file fixtures.
- The `UNSUPPORTED_RUNTIME` error code: a runtime without `DecompressionStream('deflate-raw')` and without `inflateRaw`
  now gets this code and a message that names the option, instead of `INTERNAL`.
- `detectFormat` accepts `inflateRaw`.
- `limits.maxHeldBytes` (64 MiB; 8 MiB in `EDGE_LIMITS`): a security limit on what the reader holds in memory besides
  the output while it reads: shared strings, cell formats, Word styles and numbering definitions, the data model of a
  SmartArt diagram and a single XML tag. Going over it fails with `LIMIT_EXCEEDED`.
- `limits.maxRows` (2,000,000; 200,000 in `EDGE_LIMITS`): an output limit on the rows of all tables together. A table
  row holds memory whatever its cells do, so `maxCells` alone let a 326 kB workbook of one-cell rows give a 380 MB
  result.
- `options.convertFirst`: calls the converter before the native reader, the order of 2.4.0.
- The `CONVERSION_SKIPPED` warning: the converter was called and gave no file that could be read; its message says why.
- `UNSUPPORTED_CONTENT` warnings of kind `'image'`: given when a file gives no text but holds pictures (a scanned
  document), one per part with the number of pictures.
- `UNSUPPORTED_ENCODING` warnings: a part declares a text encoding the runtime cannot decode, or holds bytes that are
  not valid in its encoding; `count` is the number of U+FFFD written for them.
- `inputFormat` names Excel and PowerPoint add-ins: `'xlam'` and `'ppam'`.

### Changed

- `extract` gives the event loop a turn after every 50 ms of parsing without a `signal` too; before, a call without a
  signal could block it for the whole read of a stored or `inflateRaw`-decoded part.
- While `performance.now()` stands still during CPU-only work, as in Cloudflare Workers, the library also gives the
  event loop a turn after every 1,024 steps of work.
- `detectFormat` rejects with that message in such a runtime, instead of a `ReferenceError`.
- `UNSUPPORTED_FORMAT` messages no longer name a release; the message for a PDF lists every format the entry point
  reads natively ("DOCX, XLSX, PPTX and XLSB" at the root).
- A `ReadableStream` input is read from its chunks without being joined, so it is held once in memory; chunks of
  64 KiB or more are kept as they are, not copied.
- Of `[Content_Types].xml`, only the first `maxEntries` Override elements and the first `maxEntries` Default elements
  are kept; a package has at most one of each for an entry.
- A part that is always read to its end (relationships, content types, shared strings, styles, numbering, a worksheet,
  SmartArt data) fails with `LIMIT_EXCEEDED` before it is read when its declared size is over `maxEntryBytes` or over
  what is left of `maxTotalBytes`, as it already did with `inflateRaw`.
- Error and warning messages hold no control characters and at most 1,024 characters, and `error.part` at most 1,024,
  as `warning.part` already did: names taken from the archive can no longer forge a log line or grow a message to tens
  of kilobytes.
- The native reader goes first. With `options.convert` given, a file the entry point reads natively (XLSB at the root)
  is read by the native reader and the converter is not called; 2.4.0 called the converter first. The converter is still
  called for files without a native reader, and now once for a file whose native reading failed as corrupt. Pass
  `convertFirst: true` for the 2.4.0 order.
- With a native reader, a converter that returns `null`, throws or returns something unusable never gives
  `CONVERSION_FAILED`: the file is read natively (or the native error stays the result) and a `CONVERSION_SKIPPED`
  warning says what happened. A converter that transfers its input no longer fails the call: with `convertFirst` it gets
  a copy of the bytes.
- An entry point that reads a file natively reads it even when it does not read the converter's target format.
- `libreOffice()` rejects when LibreOffice fails (exit code, timeout, no output) for a natively readable file too,
  instead of returning `null`; the reason reaches the result in the `CONVERSION_SKIPPED` warning.
- CLI: `--libreoffice` is also used for a file the native reader finds corrupt, and the warnings of a failed result are
  printed.
- XLSB: a record header whose last allowed byte has its high bit set is read as the format says, instead of failing
  the part as corrupt.
- An XLSB workbook whose main part is declared with the content type `application/vnd.ms-excel.main` is recognised
  at any path.
- A ZIP file with bytes after its end (a line end, padding) is read; it was rejected as corrupt. Data in front of the
  archive is still rejected.
- A ZIP file in which two entries share a name (ignoring case) is read as long as no part that is read has that name;
  it was rejected as corrupt whatever the entries were. A part with two entries still fails the document.
- A character reference written with more than eight digits, leading zeros included (`&#0000000065;`), is read; it
  made the part corrupt.
- A runtime whose TextDecoder has no UTF-16 decoder gets UNSUPPORTED_RUNTIME for an XLSB file or a part written in
  UTF-16, instead of INTERNAL.

### Output changes

`EXTRACTOR_VERSION` is 3.

- A file whose shared strings, cell formats, styles, numbering definitions, SmartArt data model or a single XML tag
  need more than `maxHeldBytes` now fails with `LIMIT_EXCEEDED`; such files were read before, with hundreds of
  megabytes of memory. Raise `limits.maxHeldBytes` to read them.
- Content type declarations past the first `maxEntries` are ignored.
- A damaged archive whose side part declares a size over a limit fails with `LIMIT_EXCEEDED` instead of skipping the
  part.
- `PART_SKIPPED` messages hold no control characters and at most 1,024 characters.
- A document whose tables have more than `maxRows` rows in total is cut at that row (`OUTPUT_TRUNCATED` with
  `limit: 'maxRows'`).
- With `options.convert` given, a natively readable file gives the native reader's result: no `conversion` field, the
  values stored in the file (for example `#NAME?` where LibreOffice recalculated `#VALUE!`), and the native reader's
  warnings.
- A natively readable file that is corrupt and that the converter rescues gives `status: 'partial'` with a
  `PART_SKIPPED` warning; 2.4.0 gave `ok` or `empty` without a warning in `'always'` mode and `CORRUPT` in `'fallback'`
  mode.
- A result without text whose file holds content that is not extracted (an `UNSUPPORTED_CONTENT` warning, for
  example a document that is one HTML altChunk or one chart) has `status: 'partial'` instead of `'empty'`.
- A DOCX, PPTX, XLSX or XLSB file whose only content is pictures has `status: 'partial'` and `UNSUPPORTED_CONTENT`
  warnings of kind `'image'`, instead of an empty result without warnings.
- A DOCX field that is still in its instruction when its story or text box ends no longer hides the text after it
  silently: the result has `status: 'partial'` and a `CONTENT_SKIPPED` warning of kind `'field'` whose `count` is the
  number of characters hidden.
- An XLSX or XLSB sheet whose rows or cells are written out of order no longer loses them silently: the cells that are
  left out give `status: 'partial'` and one `CONTENT_SKIPPED` warning of kind `'cell-order'` per sheet, with their
  number.
- An XLSX or XLSB cell that names a shared string the workbook does not have (no shared strings part, or an index past
  its end) is still left empty, and now gives `status: 'partial'` and one `CONTENT_SKIPPED` warning of kind
  `'shared-string'` per sheet, with the number of such cells.
- The `part` of an `UNSUPPORTED_CONTENT` or `FORMULA_RESULT_MISSING` warning holds at most the first 1,024 characters
  of the part's name followed by '…', as that of the other warnings does.
- An XML part that declares a single-byte or multi-byte encoding (`<?xml … encoding="windows-1254"?>`) is decoded in
  it when the runtime has a decoder for it; it was read as UTF-8 before, which turned its non-ASCII letters into U+FFFD.
- Bytes that are not valid in the encoding of an XML part still become U+FFFD, and now give `status: 'partial'` and
  an `UNSUPPORTED_ENCODING` warning that names the part.
- The text of DrawingML shapes in a DOCX file (a locked canvas, as Word stores shapes pasted from PowerPoint or Excel)
  is read as a text box; it was left out without a warning.
- VML WordArt text in a DOCX file, a watermark included (`v:textpath`), is read as a text box of its paragraph; it was
  left out without a warning.
- In `rows`, a DOCX or PPTX table cell keeps the empty paragraphs at its start as line breaks (`'\nGross Income\n…'`),
  so that its lines stay aligned with those of the cells beside it. The text of the block is unchanged.
- A number format code written for an id decides how an XLSX or XLSB cell is read, also for an id of the built-in
  table (0–81): `yyyy-mm-dd` written for id 60 is a date, `0.000` written for id 67 a plain number. The built-in table
  applies to ids written without a code.
- The text of a percentage cell rounds halves away from zero on the decimal digits, as spreadsheet programs show it:
  0.20005 under `0.00%` is `20.01%`, where it was `20.00%`.
- An XLSB number format written inside alternate-content blocks (two ACFMT, as the format allows) is read: cells of
  such a date format are dates, where they were serial numbers.
- XLSB: records inside a future-record block (BrtFRTBegin … BrtFRTEnd) are no longer read as cells or row headers.
- The format and the main part of an OOXML file come from the package's officeDocument relationship when it names a
  part with a main content type; the order of `[Content_Types].xml` and the standard paths decide only without it.
  `detectFormat` reads `_rels/.rels` too. A package that holds the main parts of two formats is read as an office
  program opens it.
- DOCX: a first-page header or footer is read only where a section shows it (`w:titlePg`), and an even-page one only
  when the document turns even and odd headers on (`w:evenAndOddHeaders` in its settings part). They were always read,
  which put text Word never shows into the output.
- DOCX: a heading that ends with a style separator (a hidden paragraph mark) is a block of its own, and the text
  after the separator is a paragraph under it. The two were one heading before, which put body text into `path`.
- DOCX: `w:sym` characters of Wingdings (the AutoCorrect arrows and faces, bullets, circled digits) and Wingdings 2
  (check marks and ballot boxes) are read. A symbol the reader has no character for (Webdings, Wingdings 3, other
  codes) now leaves U+FFFD in the text instead of nothing.
- DOCX: text typed in a symbol font (a run whose own font is Symbol, Wingdings or Webdings) is written as the
  symbols it shows: `a` in Symbol is `α`, `J` in Wingdings is `☺`. It was written as the plain letters.
- DOCX: each character of a run whose own font is a symbol font takes the font of its range: `w:ascii` for
  U+0000–U+007F, `w:hAnsi` above. An `é` in a run whose `w:ascii` is Symbol and whose `w:hAnsi` is Times New Roman
  stays `é`; it was U+FFFD. An absent attribute no longer takes the font of the other one.
- DOCX: a `SYMBOL` field gives the character it shows and a `MACROBUTTON` field its display text; both have no result
  and were left out.
- DOCX: a table cell marked as the continuation of a vertical merge (`w:vMerge`) with no merge above it is read as a
  cell of its own. Its text was dropped without a warning.
- Markup compatibility: an `mc:Choice` whose `Requires` names a namespace that is not an Office one is not read; the
  next `mc:Choice`, or the `mc:Fallback`, is. Only the first `mc:Choice` was considered before, whatever it required.
- Markup compatibility: the content of an ignored element that `mc:ProcessContent` names is read; it was skipped with
  the element.
- An equation PowerPoint or Word writes in `a14:m` is read also when the part lists `a14` in `mc:Ignorable`; it was
  skipped without a warning, and the fallback picture's text took its place.
- Text inside elements of namespaces the reader does not know, and that the file does not mark ignorable, is read in
  PowerPoint slides and notes, SmartArt diagrams and sheet drawings, as in Word documents; it was left out without a
  warning, and a hidden shape inside such an element was not counted.
- A heading is one line: a line break inside a PowerPoint title or a Word heading becomes a space, in the block's text
  and in the `path` of the blocks under it.
- The line breaks a table cell has in `rows` but not in the block's `text` (those at the start of the cell, all but one
  of each run between two of its lines and, in an XLSX or XLSB cell, those after its last line) count towards
  `maxOutputChars` with the characters of `text`, for all tables together. A DOCX or PPTX cell of 200,000 empty
  paragraphs gave a value of over 200,000 characters at a `maxOutputChars` of 100; such a table is now cut at a row
  (`OUTPUT_TRUNCATED` with `limit: 'maxOutputChars'`).
- The CRC-32 of every part that is read to its end is checked. A part whose data does not match it is corrupt: the
  main part fails the document, and any other part is skipped as one that cannot be read, with a `PART_SKIPPED`
  warning (the package relationships, the content types and the metadata parts count as missing, without a warning,
  as they do whenever they cannot be read). Such a file was read as sound before.

## 2.4.1

### Fixed

- Reading time no longer grows with the number of references to a relationship times the length of its target. A
  workbook whose sheets all name one relationship (XLSX and XLSB), or a slide or sheet drawing whose SmartArt frames
  do, had that target resolved again for each of them, so a file of a few kilobytes could keep the reader busy for
  minutes. A target that is named again is now kept, and two fixed checks bound what following a relationship costs:
  a relationship whose target is longer than 1,024 characters (an escape such as `%C3` counting as one) leads to a
  part that is not found (a `PART_SKIPPED` warning, or `CORRUPT` for a part the document cannot be read without), and
  the relationships of a part whose own name is longer than 1,024 characters are not read (`PART_SKIPPED` for its
  rels part, `CORRUPT` for the main part).
  The result is unchanged for every file without such names; Office and LibreOffice write none.
- DOCX: the text of a table nested in other tables is read once, however deep the tables are nested. Each level read
  it again before, in one piece that a `signal` could not interrupt, so a file of a few kilobytes could block the event
  loop for seconds. The result is unchanged.

## 2.4.0

### Added

- XLSB files are read natively by `js-officeparser`: sheets, shared strings, dates from number formats, hidden sheets,
  rows and columns, merged cells, drawing text and document properties. The result has `format: 'xlsx'`.
- The `InputFormat` type and the `inputFormat` field of the result: the kind of file that was read, such as `'xlsb'`.

### Changed

- `options.convert` is called first for XLSB too; when it returns `null`, the root entry point reads the file natively.
  An XLSB file given without `convert` now gives a result at the root instead of `UNSUPPORTED_FORMAT`.
- `native` on the converter argument is now `true` for XLSB at the root entry point.
- The XLSB messages of the subpath entry points point to the `js-officeparser` entry point.
- CLI: `--libreoffice` no longer converts XLSB files; the native reader reads them.

## 2.3.0

### Added

- `js-officeparser/libreoffice` (Node.js only): `libreOffice()`, a converter for the `convert` hook that runs
  LibreOffice in a fresh temporary folder and profile for each file; `findLibreOffice()`; and `convertWithLibreOffice()`
  for files the hook never sees.
- `native` on the converter argument: whether the entry point could read the file without the converter (always
  `false` in 2.3.0).
- CLI: `--libreoffice[=path]` reads legacy and OpenDocument files through the LibreOffice converter; Ctrl-C (SIGINT),
  SIGTERM and SIGHUP stop the conversion, remove its temporary folder, and end the command by that signal.

### Changed

- The `UNSUPPORTED_FORMAT` message for legacy and OpenDocument files points to the LibreOffice converter in
  `js-officeparser/libreoffice`.
- Aborting `signal` rejects `extract` at once, even when the converter ignores the signal.
- A relative `JS_OFFICEPARSER_SOFFICE` path now works: it is resolved against the working directory when LibreOffice is
  searched.
- A `signal` that lacks `removeEventListener` is rejected up front with a `TypeError`, instead of leaving `extract`
  pending.
- A converter that returns a Uint8Array over a detached buffer gives `CONVERSION_FAILED` instead of `INTERNAL`.

## 2.2.0

### Added

- XLSX, XLSM, XLTX and XLTM workbooks: each sheet as its name heading and one table, dates and percents as text,
  merged cells, drawing text boxes and SmartArt, hidden sheets, rows, columns and shapes, and a `FORMULA_RESULT_MISSING`
  warning for formulas without a cached result.
- The `js-officeparser/xlsx` entry point.

### Changed

- The root entry point reads XLSX files, which gave `UNSUPPORTED_FORMAT` before.
- The `convert` hook reads XLS, XLSB and ODS files converted to XLSX, at the root and at `js-officeparser/xlsx`.
- The CLI help and the package description name XLSX.

## 2.1.2

### Fixed

- PPTX and DOCX files with many relationships to missing parts (slides, SmartArt diagrams, footnotes, endnotes,
  comments, headers or footers) no longer make the reader hold memory for each of them while it reads: each such part
  still gives at most one warning. The result is unchanged except in one rare case: a missing part named in two
  spellings that differ only in a final Greek sigma (`Σ` and `ς`) now has its notes or diagrams read whichever spelling
  comes first.

## 2.1.1

### Fixed

- On Node 22, a read that stops early (at a limit, on an abort, or when a `Readable.toWeb()` input passes
  `maxInputBytes`, for example) no longer crashes the process with an uncaught `ERR_INVALID_STATE` from Node's web
  streams (nodejs/node#64529). An input stream that is read no further is now cancelled just after the call settles
  instead of just before; on an abort, a stalled stream is still cancelled first, since that ends the wait.
- A PPTX file whose slide list has many entries that lead nowhere no longer makes the reader hold one string per entry:
  memory stays small however long the list is, and the result is unchanged.
- PPTX and DOCX files with many relationships (tens of thousands in one part) are read with far less memory: the reader
  keeps only what it uses of each relationship, and the result is unchanged.

### Changed

- The presentation part of a PPTX whose slide list has more than 1,024 entries or 65,536 characters of relationship
  ids is parsed twice: an `inflateRaw` option is called twice for that part, with the same arguments, and
  `maxTotalBytes` counts the part once.

## 2.1.0

### Added

- DOCX reading: Word documents, macro-enabled documents and templates (docx, docm, dotx, dotm) at the root entry point
  and through the new `js-officeparser/docx` entry point. Paragraphs, headings, list items and tables become blocks;
  footnotes, endnotes, comments, headers and footers follow the body; text boxes, SmartArt, equations, fields, content
  controls and embedded Word or plain-text documents (altChunk) are read in place. Tracked changes are read in the
  accepted view. Hidden text is left out unless `include.hidden` is set; `hidden.paragraphs` counts the paragraphs that
  hold it.
- The CLI option `--no-footnotes` leaves out DOCX footnotes and endnotes; `--comments` now includes DOCX comments.

### Changed

- `UNSUPPORTED_FORMAT` messages for legacy and OpenDocument files at the root entry point name the release planned to
  read each format natively, for example "Native PPT support is planned for 2.7.0."
- The `UNSUPPORTED_FORMAT` message for a PDF lists the formats the entry point reads in a fixed order: DOCX, XLSX, PPTX.
- The CLI help, the README and the package description name DOCX as supported; the `convert` hook reads DOC, RTF and
  ODT files at the root entry point through a converter to DOCX.

### Output changes

`EXTRACTOR_VERSION` is 2.

- NEL (U+0085), LINE SEPARATOR (U+2028) and PARAGRAPH SEPARATOR (U+2029) are line breaks: `\n` in the text of a
  block, a space in the text of a table row.
- XML line ends are normalized as XML 1.0 requires: a CRLF or CR written in text is one line break, and a CRLF written
  in an attribute value is one space instead of two.
- A part whose root element is in a namespace its own `mc:Ignorable` names is no longer read as empty: a main part
  gives `CORRUPT` and any other part `PART_SKIPPED`.
- Elements and attributes in the Word 2010 (`w14`, `wps`, `wpg`) and VML (`v`, `o`) namespaces are no longer skipped
  when `mc:Ignorable` names those namespaces. In a PPTX file, text inside such an element in a text body or an
  equation is read; PowerPoint writes none there. A root element in these namespaces is named by its namespace key,
  for example `<v:shape>`, instead of its URI in `CORRUPT` and `PART_SKIPPED` messages.
- Leading whitespace in a document property no longer counts towards the 65,536-character limit of a metadata field.
- The warning about more than 1,000 skipped parts writes the number as "1,000".

## 2.0.0

The first stable release of js-officeparser 2, with the same API and output contract as 2.0.0-alpha.0
(EXTRACTOR_VERSION 1). It reads PPTX, and PPT and ODP through the `convert` hook. DOCX support is planned for 2.1.0,
XLSX for 2.2.0 and the official LibreOffice converter, `js-officeparser/libreoffice`, for 2.3.0. These releases take
the place of the 2.0.0-alpha.1 to 2.0.0-alpha.3 releases announced below.

### Changed

- `UNSUPPORTED_FORMAT` messages name the release that brings each missing piece (DOCX 2.1.0, XLSX 2.2.0, the
  LibreOffice converter 2.3.0) instead of a 2.0.0 pre-release.
- The `UNSUPPORTED_FORMAT` message for a PDF names only the formats the entry point reads (PPTX in 2.0), no longer
  DOCX and XLSX.
- The CLI help says DOCX and XLSX support is planned for 2.1.0 and 2.2.0.
- The type documentation of the `convert` option no longer says that DOCX and XLSX files are read.
- The README is rewritten.

## 2.0.0-alpha.0

The first release of js-officeparser 2: a text extractor for Office documents with no runtime dependencies. It
replaces the 1.0.x placeholder, which had no functionality. This alpha reads PPTX only. DOCX arrives in
2.0.0-alpha.1, XLSX in 2.0.0-alpha.2 and a LibreOffice converter in 2.0.0-alpha.3.

### Added

- `extract(input, options)`: the text, blocks (heading, paragraph, list item, table), metadata, warnings, statistics
  and hidden-content summary of a PPTX file. The input can be a `Uint8Array`, `ArrayBuffer`, `Blob` or
  `ReadableStream`. A document problem resolves to a result with `status: 'error'` and an error code.
- `extractText(input, options)`: only the plain text, a lossy shortcut. A failed extraction rejects with an
  `ExtractError`.
- `detectFormat(input, options)`: names the format from the content: DOCX, XLSX, PPTX, encrypted OOXML, DOC, XLS, PPT,
  XLSB, ODT, ODS, ODP, PDF, RTF, a plain ZIP or CFB file, or unknown.
- The `js-officeparser/pptx` subpath: `extract` and `extractText` for PPTX files only.
- PPTX reading:
  - slides in presentation order, with the title placeholder as a heading;
  - list items (a heuristic) and tables, with merged cells;
  - speaker notes, and slide footers once for each distinct text;
  - SmartArt text, and equations as linear text;
  - hidden slides and shapes, left out by default and counted in `hidden`;
  - warnings for charts and OLE objects, whose text is not extracted.
- Security and output limits (`DEFAULT_LIMITS`, `EDGE_LIMITS`) and the `onOutputLimit` option.
- Cancellation with `signal`.
- The `convert` hook for legacy and OpenDocument presentations (PPT and ODP): a converter turns them into PPTX,
  which this release reads. The other legacy and OpenDocument formats follow with their readers.
- The `inflateRaw` option for runtimes without `DecompressionStream`.
- The `js-officeparser` command.
- ES modules and CommonJS builds with TypeScript types, for Node.js 22.12 or later, Bun and Deno 2.

### Output changes

- Initial output contract (EXTRACTOR_VERSION 1).
