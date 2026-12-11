# Changelog

## Unreleased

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
