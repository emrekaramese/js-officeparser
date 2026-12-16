# js-officeparser

Text and structure from Word, Excel and PowerPoint files, in plain JavaScript with zero dependencies.

[![npm](https://img.shields.io/npm/v/js-officeparser)](https://www.npmjs.com/package/js-officeparser)
[![CI](https://github.com/emrekaramese/js-officeparser/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/emrekaramese/js-officeparser/actions/workflows/ci.yml)
[![types](https://img.shields.io/npm/types/js-officeparser)](https://www.npmjs.com/package/js-officeparser)
[![dependencies](https://img.shields.io/badge/dependencies-0-brightgreen)](package.json)
[![node](https://img.shields.io/node/v/js-officeparser)](package.json)
[![license](https://img.shields.io/npm/l/js-officeparser)](LICENSE)

js-officeparser reads DOCX, XLSX, XLSB and PPTX files, and their macro-enabled and template variants. It returns the
plain text and a list of typed blocks (headings, paragraphs, list items and tables). Each block says where it came
from: the part of the document, the slide or the sheet, and a sheet's table carries its Excel row and column numbers.
A broken, encrypted or oversized file gives a result with an error code instead of an exception, and every call runs
under size limits.

Independent project; not affiliated with officeparser.

```sh
npm install js-officeparser
```

```js
import { readFile } from 'node:fs/promises'
import { extract } from 'js-officeparser'

const result = await extract(await readFile('sales.xlsx'))
console.log(result.status)
console.log(result.text)
```

For a workbook with one sheet named Sales, it prints:

```text
ok
Sales

Region	Revenue	Share
North	1,250.50 EUR	56%
South	980.00 EUR	44%
```

The cells of a row are separated by a tab; the `tableText` option changes that. Numbers are written as their number
format shows them, and `result.blocks` holds the same table as rows of values (`1250.5`, `0.56`) with their Excel row
and column numbers. Word documents and PowerPoint decks are read with the same call.

## What it reads

| Files                              | How                                                                  |
| ---------------------------------- | -------------------------------------------------------------------- |
| DOCX, DOCM, DOTX, DOTM             | natively                                                             |
| XLSX, XLSM, XLTX, XLTM             | natively                                                             |
| XLSB                               | natively                                                             |
| PPTX, PPTM, PPSX, PPSM, POTX, POTM | natively                                                             |
| DOC, XLS, PPT, ODT, ODS, ODP, RTF  | through a converter that you pass; see [Converters](docs/convert.md) |
| PDF                                | not read; [PDF files](docs/pdf.md) shows how to combine a PDF engine |

"Natively" means by this package's own code, with nothing else installed; a runtime without `DecompressionStream`
needs a raw DEFLATE decoder passed as `inflateRaw`; see [Runtimes](docs/environments.md).
[What is read from each file](docs/formats.md) lists what is extracted and what is left out.

## How it compares

Measured on 2026-12-16 against officeparser 8.9.0. An import is measured minified and gzipped: by size-limit for
js-officeparser, by Bundlephobia for officeparser.

|                      | js-officeparser | officeparser                                  |
| -------------------- | --------------- | --------------------------------------------- |
| Runtime dependencies | 0               | 5                                             |
| Packages installed   | 1               | 29                                            |
| Installed size       | 1.9 MB          | 165 MB                                        |
| Install scripts      | none            | in 1 package                                  |
| Node.js              | `>=22.12`       | `>=22.23.4 <23 or >=24.22.1 <25 or >=26.12.1` |
| Root import          | 68.00 kB        | 1,908 kB                                      |

The two packages differ in scope. officeparser reads 14 kinds of files, PDF, OpenDocument, RTF, CSV, Markdown,
HTML, EPUB and LaTeX among them, and runs OCR; js-officeparser reads the Office Open XML files above and XLSB. Neither
reads legacy DOC, XLS or PPT files natively.

## When not to use it

- **PDF files.** They are not read; [PDF files](docs/pdf.md) shows how to send them to a PDF engine.
- **Scanned pages and text inside images.** There is no OCR.
- **Legacy and OpenDocument files, where no converter can run.** DOC, XLS, PPT, ODT, ODS, ODP and RTF files are read
  only through a [converter](docs/convert.md).
- **Writing, converting or filling documents.** The package only reads.
- **Formatting and layout.** Fonts, colours, bold text and positions on a page are not in the output.
- **Markdown or HTML output, and ready-made chunks.** The output is plain text and blocks; the `path` and `source` of
  each block are what a chunker needs.

## The result

`extract` resolves to one object; it rejects only for a wrong argument, an input that fails to read, or an abort.

- `status`: `'ok'`, `'partial'` (a part could not be read, content was skipped or could not be decoded, an output
  limit cut the output, or there is no text but content whose text is not extracted; `warnings` says which), `'empty'`
  or `'error'` (with `error.code`).
- `text`: the text of the blocks, joined with a blank line.
- `blocks`: each with its `kind`, `text`, `path` (the headings, slide title or sheet name above it) and `source`; a
  table block also has `rows`.
- `warnings`, `hidden` (the hidden content that was left out), `metadata` and `version`.

| File                               | `format` | `inputFormat`                                              | `detectFormat` |
| ---------------------------------- | -------- | ---------------------------------------------------------- | -------------- |
| DOCX, DOCM, DOTX, DOTM             | `'docx'` | `'docx'`, `'docm'`, `'dotx'`, `'dotm'`                     | `'docx'`       |
| XLSX, XLSM, XLTX, XLTM             | `'xlsx'` | `'xlsx'`, `'xlsm'`, `'xltx'`, `'xltm'`                     | `'xlsx'`       |
| XLSB                               | `'xlsx'` | `'xlsb'`                                                   | `'xlsb'`       |
| PPTX, PPTM, PPSX, PPSM, POTX, POTM | `'pptx'` | `'pptx'`, `'pptm'`, `'ppsx'`, `'ppsm'`, `'potx'`, `'potm'` | `'pptx'`       |

`format` says which kind of blocks a successful result holds; `inputFormat` says what the file is. The last column
is what `detectFormat(input)` resolves to: it names the kind of file without reading the document, and does not
tell a template or a macro-enabled file from a plain one. On a failed result `format` is what was found, such as
`'doc'`, `'pdf'` or `'unknown'`.

`inputFormat`, the error codes, the warning codes, the formats `detectFormat` names and the `format` of a failed result
can grow in a minor release; the `format` of a successful result and the `source` of a block can gain members in a
major release. Write a `default` branch when you switch on any of them.

[The result](docs/result.md) describes every field, [Tables in the text](docs/tables.md) the text of tables and
numbers, and [Errors](docs/errors.md) the error codes.

## Options

| Option                                                         | Default          | Effect                                                                                                  |
| -------------------------------------------------------------- | ---------------- | ------------------------------------------------------------------------------------------------------- |
| `include.notes`, `include.footnotes`, `include.headersFooters` | `true`           | Speaker notes; footnotes and endnotes; headers and footers, each distinct text once.                    |
| `include.comments`, `include.hidden`                           | `false`          | Word comments; hidden text, slides, sheets, rows, columns and shapes.                                   |
| `tableText`                                                    | `'tab'`          | How the cells of a table row are joined in `text`: `'tab'`, `'pipe'` or `'csv'`.                        |
| `limits`                                                       | `DEFAULT_LIMITS` | Overrides for some of the limits; see [Limits and untrusted input](docs/limits.md).                     |
| `onOutputLimit`                                                | `'truncate'`     | `'error'` fails instead of truncating when an output limit is reached.                                  |
| `signal`                                                       | none             | An `AbortSignal` that cancels the call.                                                                 |
| `convert`                                                      | none             | A converter for files without a native reader; see [Converters](docs/convert.md).                       |
| `convertFirst`                                                 | `false`          | Calls `convert` before the native reader for every file it converts.                                    |
| `inflateRaw`                                                   | none             | A raw DEFLATE decoder for runtimes without `DecompressionStream`; see [Runtimes](docs/environments.md). |

## Limits and untrusted input

Every call runs under limits on the size of the input, the ZIP entries, the decompressed bytes, the XML depth and the
size of the output. `options.limits` changes them, and `EDGE_LIMITS` is a lower set for small runtimes. For files you
do not trust, pass lower limits and an `AbortSignal` timeout, or run each extraction in a worker thread:
[Limits and untrusted input](docs/limits.md) has the numbers and the recipes.

## Install and size

The package has no runtime dependencies and runs no install script. It takes 1,878.8 kB unpacked, in 47
files, and needs Node.js 22.12 or later, Bun, Deno or a browser. It ships ES modules and CommonJS with TypeScript
types. What an import adds to a bundle, minified and gzipped, as size-limit measures it:

| Import                        | Size     |
| ----------------------------- | -------- |
| `js-officeparser`             | 68.00 kB |
| `js-officeparser/docx`        | 48.15 kB |
| `js-officeparser/pptx`        | 35.64 kB |
| `js-officeparser/xlsx`        | 43.48 kB |
| `js-officeparser/libreoffice` | 4.76 kB  |
| `dist/js-officeparser.min.js` | 68.02 kB |

`dist/js-officeparser.min.js` is the whole root entry point as one file, for a browser without a bundler.
[Runtimes](docs/environments.md) says where each runtime is tested.

## Command line

```sh
npx js-officeparser report.docx
npx js-officeparser *.xlsx --format=jsonl > workbooks.jsonl
```

[Command line](docs/cli.md) lists the options and the exit codes.

## Documentation

- [What is read from each file](docs/formats.md): what each reader extracts, the entry points, known limitations.
- [The result](docs/result.md): what you can pass in, every field, hidden content, text per slide and per sheet.
- [Tables in the text](docs/tables.md): the `tableText` formats, the columns of a sheet, numbers.
- [Limits and untrusted input](docs/limits.md): the limits, timeouts, the worker-thread recipe.
- [Errors](docs/errors.md): the error codes and what rejects.
- [Converters](docs/convert.md): reading files without a native reader through `options.convert`.
- [The LibreOffice converter](docs/libreoffice.md): the converter for Node.js that runs LibreOffice.
- [PDF files](docs/pdf.md): combining a PDF engine with js-officeparser.
- [Runtimes](docs/environments.md): tested environments, browsers without a bundler, `inflateRaw`.
- [Command line](docs/cli.md): the `js-officeparser` command.

## Versioning

js-officeparser follows [semantic versioning](https://semver.org/); the [changelog](CHANGELOG.md) ships in the
package. The output has a version of its own: `EXTRACTOR_VERSION`, the `version` field of every result, rises whenever
the output for a document changes, and that happens only in a minor or major release.

## Security

To report a vulnerability, see [SECURITY.md](SECURITY.md).

## License

[MIT](LICENSE) © Emre Karameşe
