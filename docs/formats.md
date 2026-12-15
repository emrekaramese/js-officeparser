# What is read from each file

[Back to the README](../README.md)

## What each reader extracts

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

## Entry points and converters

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

## Known limitations

- **DOCX, XLSX, XLSB and PPTX natively.** The other legacy and OpenDocument files are read through the
  [LibreOffice converter](libreoffice.md) or another [converter](convert.md).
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
