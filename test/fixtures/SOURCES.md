# Test fixture sources

The files under `test/fixtures/` are test data only. They are not part of the npm package: `package.json` `files`
ships only `dist` and `CHANGELOG.md`. `test/e2e/real-files.test.ts` reads every file in `real/` with the default
options and compares the result with its file snapshot in `test/e2e/__snapshots__/`.
`test/e2e/__snapshots__/MANIFEST.json` records the SHA-256 of every snapshot and of its fixture;
`node scripts/snapshot-manifest.mjs --write` updates it.

## Decks (`real/`)

| File | Origin | License | SHA-256 | Covers |
| --- | --- | --- | --- | --- |
| `sample.pptx` | Apache POI, [`test-data/slideshow/sample.pptx`](https://raw.githubusercontent.com/apache/poi/trunk/test-data/slideshow/sample.pptx) | Apache-2.0 | `108d7219130a8460298896f45ff777dfe52b8b5527a4b4628b10731ed01d6a8e` | Speaker notes (both notes bodies are empty; only their slide-number placeholders hold text, which is never read); title and subtitle, title and bulleted body |
| `present1.pptx` | Apache POI, [`test-data/slideshow/present1.pptx`](https://raw.githubusercontent.com/apache/poi/trunk/test-data/slideshow/present1.pptx) | Apache-2.0 | `e9aaf62bb1851c62f63dd109a9bccf3a1776c832efe75ebbb5729c992c5bad48` | Table (one cell) on a slide whose title and subtitle placeholders are empty |
| `smartart-simple.pptx` | Apache POI, [`test-data/slideshow/smartart-simple.pptx`](https://raw.githubusercontent.com/apache/poi/trunk/test-data/slideshow/smartart-simple.pptx) | Apache-2.0 | `238ff6433dac00b2722edb9a29d97f56ab4f3c9c37f33a73d6f53baf494916aa` | SmartArt with a cached drawing part and the same text in its data model (read once); a text box with a line break |
| `SmartArt.pptx` | Apache POI, [`test-data/slideshow/SmartArt.pptx`](https://raw.githubusercontent.com/apache/poi/trunk/test-data/slideshow/SmartArt.pptx) | Apache-2.0 | `b97e4c6d2ee1dd4094f50f9043820610268dd452d7717c537f5456636adcc353` | SmartArt whose points hold only placeholder prompts and no text, so the result is `empty` |
| `sample_pptx_grouping_issues.pptx` | Apache POI, [`test-data/slideshow/sample_pptx_grouping_issues.pptx`](https://raw.githubusercontent.com/apache/poi/trunk/test-data/slideshow/sample_pptx_grouping_issues.pptx) | Apache-2.0 | `a8639e12e763a01d889a6178e154c21db2dd4275f8f35ac81a458f81e26b2c18` | Groups: 11 groups of shapes without text, and a notes slide with only slide-number fields, so the result is `empty` |
| `bug58144-headers-footers-2007.pptx` | Apache POI, [`test-data/slideshow/bug58144-headers-footers-2007.pptx`](https://raw.githubusercontent.com/apache/poi/trunk/test-data/slideshow/bug58144-headers-footers-2007.pptx) | Apache-2.0 | `63e0db239ef3083b8537705941247af195b200e83535f8d92c246e774f771289` | Footers: a slide footer (read once, at the end), a notes header and footer (not read), a handout master |
| `WithMaster.pptx` | Apache POI, [`test-data/slideshow/WithMaster.pptx`](https://raw.githubusercontent.com/apache/poi/trunk/test-data/slideshow/WithMaster.pptx) | Apache-2.0 | `54ae7677fd2813a815160cc72bd8960a4e482690dfc369b392868521c9b61549` | Master and layout text that must not appear; an empty title; a slide-level footer |
| `no-slides.pptx` | python-pptx, [`tests/test_files/no-slides.pptx`](https://raw.githubusercontent.com/scanny/python-pptx/master/tests/test_files/no-slides.pptx) | MIT | `76b8a109c450fedce7a44bf03b385a327ad0bf99d583e492fa49b760860a77db` | Empty deck: no slides, so the result is `empty` |
| `libreoffice-features.pptx` | Generated locally by LibreOffice 26.8.2.2: `soffice --headless --convert-to pptx test/fixtures/src/libreoffice-features.fodp` | MIT, like this repository | `5868113fefe204074dd5401f0d0d794af49bbb342425fa57525ac030b48de5dd` | A title placeholder on every slide (headings and slide paths); notes on slide 1 in the notes body placeholder, right after the slide's blocks; a table with an empty cell on slide 2; a group of two text boxes on slide 3; hidden slide 4 (`show="0"`). The master and notes master hold LibreOffice's prompt texts, which must not appear |

The Apache POI files were retrieved on 2026-12-11.

## Other files

| File | What it is | SHA-256 |
| --- | --- | --- |
| `NOTICE` | The Apache POI `NOTICE`, verbatim, from <https://raw.githubusercontent.com/apache/poi/trunk/legal/NOTICE> (Apache-2.0 §4(d)) | `a89ff8b670bcacd3e98ebee64979e0569181c7942e9ad795f4222b25e5637a61` |
| `LICENSE-Apache-2.0.txt` | The standard text of the Apache License, Version 2.0, which covers the Apache POI files (Apache-2.0 §4(a)) | `b40930bbcf80744c86c46a12bc9da056641d722716c378f5659b9e555ef833e1` |
| `LICENSE-python-pptx` | The python-pptx MIT license, verbatim, from <https://raw.githubusercontent.com/scanny/python-pptx/master/LICENSE> (Copyright (c) 2013 Steve Canny), which covers `no-slides.pptx` | `7652f271e46d0d533e9dc463f3b5fcbdcacf4d6a9c8d6b554d15efd0f37f6132` |
| `src/libreoffice-features.fodp` | The hand-written source of `libreoffice-features.pptx`. To regenerate the deck, run the command above from the repository root with `--outdir test/fixtures/real`; a new build may differ byte for byte, so update its SHA-256 and snapshot. Every `presentation:class` frame has a `presentation:style-name`; without one, LibreOffice exports the frame as a plain text box instead of a placeholder | `1482c61ec6cec9af427f9ba48ed517e549e68f38fdc01a5e596f62448c3208a1` |

## Licenses

- The Apache POI files are licensed under the Apache License, Version 2.0 (`LICENSE-Apache-2.0.txt`); their
  attribution notices are in `NOTICE`. They are redistributed unmodified.
- `no-slides.pptx` is licensed under the MIT license of python-pptx (`LICENSE-python-pptx`). It is redistributed
  unmodified.
- `libreoffice-features.pptx` and `src/libreoffice-features.fodp` are licensed like this repository (`../../LICENSE`).
