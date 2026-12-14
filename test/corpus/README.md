# Real-file corpus

Real files are not kept in this repository. `pnpm corpus:fetch` downloads them once and checks every file against a
committed manifest; the corpus scripts read each file through the built package (`dist/`), one process per file.

## Source

| Corpus | Source | License | Size |
| --- | --- | --- | --- |
| `poi` | Apache POI, `test-data/` at commit `46c1b0d9fd573eb1cd2358c43242a9fbac405edc` | Apache-2.0 | 1,685 files, 204,645,686 bytes |

The files are downloaded for testing and are not redistributed. Many of them are broken on purpose (fuzzer output,
truncated files, decompression bombs): reading them without a crash is the point.

## Commands

```bash
pnpm build                 # the corpus is read through dist/
pnpm corpus:fetch          # download (once) and verify test/corpus/files/poi
pnpm corpus:run            # read every file; writes test/corpus/report.json
pnpm corpus:gate           # compare the report with expectations.json and baseline.json
pnpm corpus:gate --release # as above, and nothing may be deferred
pnpm corpus:baseline       # record the report as the new baseline.json
pnpm corpus:compare        # compare the text with LibreOffice and other readers; writes compare.json
```

`pnpm corpus:run --dir <folder>` reads any folder; `pnpm corpus:gate --fatal-only` then checks that report for
INTERNAL, hang and crash alone. `--limits edge` reads with `EDGE_LIMITS`, `--include all` with hidden content and
comments.

## Outcomes

`ok`, `partial`, `empty`: what `extract` returned. `error:<CODE>`: an error result. `threw`: `extract` rejected.
`hang`: the file took longer than 60 s. `crash`: the process died, for example at the 512 MB heap limit.
`error:INTERNAL`, `hang`, `crash` and `threw` are fatal: the gate never passes them unexplained.

## Files in this folder

- `poi.manifest.json`: path, size and SHA-256 of every corpus file. Written by `node scripts/corpus-fetch.mjs
  --write-manifest --commit <sha>`.
- `expectations.json`: why a file fails. Every fatal outcome, and every error on a file the package reads natively,
  needs an entry: `broken` (damaged on purpose), `encrypted`, `finding` (another reader reads the file; tracked by
  its `id`) or `deferred` (a fatal outcome, tracked by its `id`).
- `baseline.json`: the last reviewed outcome of every file. Any difference fails the gate, an improvement too: run
  `pnpm corpus:baseline` and review the diff.
- `files/`, `report*.json`, `compare.json`: not tracked.

## A private corpus

```bash
JS_OFFICEPARSER_PRIVATE_CORPUS=/path/to/folder pnpm corpus:run --private
```

The report (`report.private.json`, not tracked) names no file: each one is listed by a hash of its content and its
extension, without messages.
