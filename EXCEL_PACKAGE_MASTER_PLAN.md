# excel-forge — Master Plan

**Zero-dependency, tree-shakeable, TypeScript-first XLSX library for React/browser and Node.js**

| | |
|---|---|
| Document date | 23 November 2026 |
| Status | Phase 1 (existing-package analysis) and issue scan complete; architecture proposed; no implementation yet |
| Working name | `excel-forge` (placeholder until the real name is chosen) |
| Development stack | React + Vite workspace, TypeScript (strict), Vitest |
| Runtime dependencies | **None** (`"dependencies": {}`) |

### How this document was produced

- **Source inspection, not READMEs.** Every package below was downloaded from npm (`npm pack`) and its published code was inspected: folder structure, dependency list, module format, which OOXML parts it reads and writes (by searching the code for the XML element names each feature needs), and CSP-unsafe code (`new Function`, `eval`).
- **Measured bundle sizes.** Each package was bundled for the browser with esbuild (`--bundle --minify --platform=browser --format=esm`), then compressed with `gzip -9` and Brotli. Same tool, same settings, for every package.
- **Measured performance baseline.** A Node 22 script wrote and re-read the same workbook with four libraries at 1k / 10k / 100k rows.
- **Issue scan.** Open and historical issues were collected for ExcelJS, SheetJS, xlsx-js-style, xlsx-populate and read-excel-file from GitHub (via the issues.ecosyste.ms mirror), git.sheetjs.com and security advisories. Each recurring issue is mapped to a design decision and a regression test in [section 7](#7-known-issues-in-existing-packages-and-how-we-solve-them).
- **No code was copied.** The analysis records *behaviour and architecture*. Our implementation will be written from the ECMA-376 (OOXML) specification.

### Legend used in all matrices

| Mark | Meaning |
|---|---|
| ✅ | Supported |
| 🟡 | Partial: present but with known gaps, read-only/write-only, or only preserved (pass-through) |
| ❌ | Not supported |
| ❔ | Not verified yet (Phase 2 will confirm with test files) |

Package column abbreviations: **EJ** ExcelJS · **SJ** SheetJS CE (`xlsx`) · **XJS** xlsx-js-style (incl. `@redoper1` fork) · **XP** xlsx-populate · **WXF** write-excel-file · **RXF** read-excel-file · **OK** @office-kit/xlsx · **EB** excel-bridge · **HU** hucre

---

## Table of contents

1. [Executive summary](#1-executive-summary)
2. [Packages analyzed](#2-packages-analyzed)
3. [Measured bundle sizes](#3-measured-bundle-sizes)
4. [Measured performance baseline](#4-measured-performance-baseline)
5. [Package-by-package architecture analysis](#5-package-by-package-architecture-analysis)
6. [Complete feature inventory and comparison matrix](#6-complete-feature-inventory-and-comparison-matrix)
7. [Known issues in existing packages and how we solve them](#7-known-issues-in-existing-packages-and-how-we-solve-them)
8. [Our architecture](#8-our-architecture)
9. [React + Vite project setup](#9-react--vite-project-setup)
10. [Testing, compatibility and quality gates](#10-testing-compatibility-and-quality-gates)
11. [Roadmap and milestones](#11-roadmap-and-milestones)
12. [Risks and open decisions](#12-risks-and-open-decisions)
13. [Sources](#13-sources)

---

## 1. Executive summary

### What we found

1. **The two most-used libraries are stale and heavy.**
   - **ExcelJS** 4.4.0 was released in October 2023 and has had no stable release since. It pulls in 9 direct runtime dependencies (193 installed packages, 53 MB of `node_modules` on a clean install), and npm flags 6 packages in that tree as deprecated (`uuid@8`, `inflight`, `glob@7`, `rimraf@2`, `fstream`, `lodash.isequal`). Its browser bundle is **263.5 KB gzip**, ships CommonJS only, and contains `new Function` (breaks strict Content-Security-Policy).
   - **SheetJS** stopped publishing to npm at 0.18.5 (March 2022). That npm version is affected by a prototype-pollution CVE (CVE-2023-30533) and a ReDoS CVE (CVE-2024-22363); fixes exist only on the SheetJS CDN. The free Community Edition cannot write cell styles, images, charts or conditional formatting.
2. **Style-focused forks inherit those problems.** xlsx-js-style (last release April 2022) and its `@redoper1` fork are SheetJS 0.18.x forks: **338–355 KB gzip**, 10 runtime dependencies, inherited vulnerabilities.
3. **Template-editing (xlsx-populate)** is the best at preserving unknown XML, but its last release was March 2020, it has no TypeScript, no streaming, no style deduplication (files balloon with styles; Excel errors past ~65,500 styled cells) and uses `eval`.
4. **A new generation exists (2025–2026)** and is the real competition:
   - **hucre** — already **zero-dependency**, TypeScript, tree-shakeable, broad features (charts, CF, pivots, sparklines, ODS/CSV). Write path 37.7 KB gzip, read path 35.4 KB gzip, everything 127.6 KB gzip.
   - **@office-kit/xlsx** — the most complete OOXML model (24 chart kinds, round-trip of pivots/VBA), but 65–78 KB gzip per path, 2 dependencies (`saxes`, `fflate`), Node 22+, pre-1.0.
   - **excel-bridge** — the smallest full read/write library (write 12.5 KB, read 9.6 KB gzip), 1 dependency (`fflate`), but no images, charts, comments, or streaming reader.
   - **write-excel-file / read-excel-file** — small single-purpose libraries (19.5 KB / 16.4 KB gzip), 1 and 4 dependencies.
5. **Nobody combines all of these at once:** zero dependencies + full feature set + per-feature cost in a few KB + a familiar mutable object API (ExcelJS-style) + verified Excel compatibility + a hardened reader.

### What our package must do to be worth building

| Goal | Concrete target | Best existing reference |
|---|---|---|
| Zero runtime dependencies | `"dependencies": {}` enforced in CI | hucre (0) |
| Smallest "basic styled export" path | core + writer + styles **≤ 20 KB gzip** | excel-bridge write 12.5 KB (fewer features), hucre write 37.7 KB |
| Smallest reader | values-only reader **≤ 15 KB gzip**, full reader ≤ 40 KB | excel-bridge read 9.6 KB, hucre read 35.4 KB |
| Feature breadth | Everything in the matrix rated P0–P2 | @office-kit/xlsx, ExcelJS |
| Familiar API | ExcelJS-like `workbook.addWorksheet().getCell('A1').value` | ExcelJS |
| Correctness | Every recurring bug class in section 7 has a regression test | — |
| Large files | Streaming write and read with constant memory | ExcelJS, hucre, office-kit |
| Security | Hardened reader (zip bomb, XXE, path traversal, prototype pollution, ReDoS) | excel-bridge (has reader limits) |
| Platform | Same API in all modern browsers and Node ≥ 20.19 | — |

**Honest positioning:** hucre already proves a zero-dependency, feature-rich XLSX library is possible. Our differentiation has to be (a) a cleaner, ExcelJS-familiar object model, (b) smaller cost per feature through strict subpath isolation, (c) systematic Excel/LibreOffice compatibility validation, and (d) the regression suite built from other libraries' real-world bugs. If those four are not met, adopting hucre would be the cheaper option, and the plan should be revisited at the Milestone 2 checkpoint.

---

## 2. Packages analyzed

Versions are the latest on npm as of 23 Nov 2026.

| Package | Version | Last release | License | Runtime deps | Dependency list | Module format | Node engines |
|---|---|---|---|---|---|---|---|
| exceljs | 4.4.0 | 2023-10-19 | MIT | 9 | archiver, dayjs, fast-csv, jszip, readable-stream, saxes, tmp, unzipper, uuid | CommonJS only (browser: prebuilt UMD) | ≥ 8.3 |
| xlsx (SheetJS CE, npm) | 0.18.5 | 2022-03-24 | Apache-2.0 | 7 | adler-32, cfb, codepage, crc-32, ssf, wmf, word (own family) | CJS + `.mjs` | ≥ 0.8 |
| xlsx-js-style | 1.2.0 | 2022-04-05 | Apache-2.0 | 10 | SheetJS family + commander, exit-on-epipe, fflate | CJS/UMD | ≥ 0.8 |
| @redoper1/xlsx-js-style | 1.2.4 | 2024-11-24 | Apache-2.0 | 10 | same as above | CJS + `.mjs` | — |
| xlsx-populate | 1.21.0 | 2020-03-01 | MIT | 4 | cfb, jszip, lodash, sax | CommonJS | — |
| write-excel-file | 4.1.1 | 2026-06-08 | MIT | 1 | fflate | ESM + CJS | ≥ 18 |
| read-excel-file | 9.3.20 | 2026-11-19 | MIT | 4 | fflate, saxen, unzipper-esm, worker-f | ESM + CJS | ≥ 18 |
| @office-kit/xlsx | 0.28.0 | 2026-11-21 | MIT | 2 | fflate, saxes | ESM only, 15 subpaths | ≥ 22 |
| excel-bridge | 2.0.0 | 2026-10-29 | MIT | 1 | fflate | ESM + CJS | ^20.19 / ^22.13 / ≥ 24 |
| hucre | 1.3.0 | 2026-10-26 | MIT | **0** | — | ESM, 7 subpaths | — |

Note: SheetJS now publishes newer versions (0.19.x / 0.20.x) only at `cdn.sheetjs.com`. That CDN was not reachable from the analysis environment, so the npm 0.18.5 build was measured — which is also the version most projects still install.

---

## 3. Measured bundle sizes

Method: esbuild 0.28.2, `--bundle --minify --platform=browser --format=esm`, `NODE_ENV=production`; gzip at level 9; Brotli at default quality (11). Sizes in KB (1 KB = 1024 bytes). "Typical import" is what an app would write for that task.

| Package — typical import | Minified | Gzip | Brotli |
|---|---:|---:|---:|
| exceljs — `import ExcelJS from 'exceljs'` (browser build, no tree-shaking possible) | 924.8 | **263.5** | 213.1 |
| xlsx — `import * as XLSX` (everything) | 422.3 | 138.9 | 116.8 |
| xlsx — `{ utils, write }` only (best case write) | 280.7 | 92.4 | 78.5 |
| xlsx-js-style — everything | 1,211.2 | 338.4 | 202.9 |
| @redoper1/xlsx-js-style — everything | 1,284.0 | 354.7 | 216.6 |
| xlsx-populate — browser build | 647.7 | 204.4 | 170.9 |
| write-excel-file — `write-excel-file/browser` | 70.7 | 19.5 | 17.1 |
| read-excel-file — `read-excel-file/browser` | 52.9 | 16.4 | 14.6 |
| @office-kit/xlsx — create + set cells + write | 227.0 | 65.0 | 56.4 |
| @office-kit/xlsx — `loadWorkbook` (read) | 245.2 | 77.8 | 67.2 |
| excel-bridge — `ExcelWriter` | 31.2 | 12.5 | 11.4 |
| excel-bridge — `ExcelReader` | 22.9 | 9.6 | 8.7 |
| excel-bridge — everything | 66.3 | 25.2 | 22.8 |
| hucre — `writeXlsx` | 127.0 | 37.7 | 32.6 |
| hucre — `readXlsx` | 126.8 | 35.4 | 30.8 |
| hucre — everything | 440.2 | 127.6 | 104.4 |

**Our budgets (proposed, measured the same way in CI):**

| Import path | Gzip budget | Compared with |
|---|---:|---|
| `core` (model only) | ≤ 8 KB | — |
| `core` + `writer` (unstyled export) | ≤ 15 KB | excel-bridge write 12.5 KB |
| `core` + `writer` + `styles` (styled export) | ≤ 20 KB | hucre write 37.7 KB |
| `reader` (values only) | ≤ 15 KB | read-excel-file 16.4 KB, excel-bridge 9.6 KB |
| `reader` (full: styles, merges, tables, CF, DV, comments, images) | ≤ 40 KB | hucre read 35.4 KB, office-kit 77.8 KB |
| each feature module (tables, validation, CF, hyperlinks, comments) | ≤ 3–6 KB | — |
| `images` | ≤ 6 KB | — |
| `charts` (7 common types) | ≤ 25 KB | — |
| `streaming` (writer + reader) | ≤ 25 KB | — |
| `formula` evaluator (optional) | ≤ 30 KB for ~100 functions | — |

---

## 4. Measured performance baseline

Method: Node 22.23, single run per cell, `--expose-gc`, each library warmed up once. Workbook: 1 sheet, 10 columns of mixed values (text / number / boolean), default options for each library. "Heap Δ" is the heap growth measured around the write call; it is indicative only (garbage collection timing affects it). This is a baseline for setting targets, not a published benchmark — Phase 21 will repeat it with many runs, styled data, formulas, images and browser measurements.

| Library | Rows | Write (ms) | Read (ms) | File size (KB) | Heap Δ on write (MB) |
|---|---:|---:|---:|---:|---:|
| ExcelJS | 1,000 | 131 | 125 | 59 | 9 |
| SheetJS | 1,000 | 32 | 58 | 139 | 17 |
| hucre | 1,000 | 25 | 67 | 57 | 1 |
| excel-bridge | 1,000 | 54 | 57 | 47 | 5 |
| ExcelJS | 10,000 | 697 | 369 | 534 | 84 |
| SheetJS | 10,000 | 244 | 340 | 1,344 | 43 |
| hucre | 10,000 | 186 | 241 | 532 | 44 |
| excel-bridge | 10,000 | 251 | 270 | 449 | 29 |
| ExcelJS | 100,000 | 6,431 | 3,367 | 5,355 | 772 |
| SheetJS | 100,000 | 3,248 | 3,109 | 13,473 | 140 |
| hucre | 100,000 | 2,081 | 1,677 | 5,330 | 300 |
| excel-bridge | 100,000 | 3,062 | 1,483 | 4,489 | 49 |

Observations that shape our design:

- ExcelJS is 2–3× slower than the others and uses roughly 15× more heap than excel-bridge at 100k rows (object-per-cell model plus intermediate XML object trees).
- SheetJS output was about 2.5× larger at the same data even with `compression: true` — worth investigating in Phase 21 (likely string storage choices).
- excel-bridge produced the smallest files (it writes compact XML: omits default attributes, short style indexes).
- **Our targets:** 100k × 10 write in ≤ 1.5 s and ≤ 60 MB heap in the in-memory writer; constant memory (< 30 MB regardless of row count) in the streaming writer; file size within 5% of the smallest library.

---

## 5. Package-by-package architecture analysis

### 5.1 ExcelJS

| Area | What the source shows |
|---|---|
| Model | Classic object model: `Workbook` → `Worksheet` → `Row` → `Cell`, plus `Column`, `Range`, `Table`, `Image`, `DataValidations`, `DefinedNames` (`lib/doc/*`). Every cell is an object; styles are plain objects attached by reference. |
| XLSX generation/parsing | The **"xform" pattern** (`lib/xlsx/xform/**`): one class per XML element (113 xform files: `cell-xform`, `row-xform`, `page-setup-xform`, `cf/*`, `drawing/*`, `style/*`, `table/*`…). Each xform implements `render()` (model → XML) and `parseOpen/parseText/parseClose` (SAX events → model). Composite and list xforms combine them. |
| ZIP | JSZip for in-memory, `archiver` (writing) and `unzipper` (reading) for streams; temp files via `tmp`. |
| XML | Reading: `saxes` SAX parser. Writing: custom `XmlStream` string builder. |
| Shared strings / styles | `SharedStrings` utility; `StylesXform` deduplicates fonts/fills/borders/numFmts/xfs by serialized key. |
| Streaming | A separate implementation in `lib/stream/xlsx/*` (`workbook-writer`, `worksheet-writer`, `workbook-reader`, `worksheet-reader`, `hyperlink-reader`) — not shared with the normal writer, which is why many features don't work in streaming mode (see section 7). |
| Features present | Styles, rich text, formulas (shared/array), merges, freeze panes, autoFilter, tables, data validation, conditional formatting incl. x14 data bars/icon sets, images (one/two-cell anchors), comments (VML), hyperlinks, defined names, page setup, header/footer, print titles, page breaks, sheet protection, outline levels, CSV. |
| Missing | Charts (open request since the project's early days, issue #141), pivot tables, workbook protection, threaded comments, sparklines, VBA preservation, number-format rendering. |
| TypeScript | Hand-written `index.d.ts` that drifts from the code (e.g. #2818 `dataValidations` missing from `Worksheet` type). |
| Browser | Prebuilt UMD with polyfills (regenerator, core-js style) → 263.5 KB gzip, `new Function` present, not tree-shakeable. |
| **Learn from** | The mental model users already know; the xform idea of one serializer per element; style dedup by key. |
| **Avoid** | Separate streaming code path; class-per-element overhead (113 xform classes); mutable shared style objects; dependencies for zip/date/uuid/streams. |

### 5.2 SheetJS Community Edition (`xlsx`)

| Area | What the source shows |
|---|---|
| Model | Not an object model: a workbook is a plain object `{ SheetNames, Sheets }`; a sheet is a dictionary keyed by A1 address (`ws['A1'] = { t, v, w, f, s }`) plus `!ref`, `!merges`, `!cols`, `!rows`. Optional dense mode (array of arrays). |
| Code layout | One monolithic generated file (`xlsx.mjs`, ~25k lines) concatenated from many small source modules at build time. Supports ~30 formats (XLSX, XLSB, XLS/BIFF, ODS, CSV, HTML, DBF, SYLK, Lotus…). |
| ZIP | Own ZIP + `cfb` for compound files; CRC/Adler from its own packages. |
| XML | Regex-driven tag scanning, not a full parser. Fast but caused the ReDoS CVE. |
| Styles | Reads some styles with `cellStyles: true`; **does not write cell styles in CE** (sold in Pro). |
| Number formats | `ssf` — a full number-format renderer (formatted text `w`). |
| Missing in CE | Style writing, images, charts, conditional formatting, data validation writing, freeze panes writing. |
| Security | npm 0.18.5: CVE-2023-30533 (prototype pollution via crafted file, fixed 0.19.3) and CVE-2024-22363 (ReDoS, fixed 0.20.2) — fixes are CDN-only. |
| **Learn from** | Breadth of format knowledge; plain-data interop (`aoa_to_sheet`, `sheet_to_json` are loved by users); number-format renderer. |
| **Avoid** | Monolith with no tree-shaking; regex parsing of untrusted XML; prototype-based dictionaries keyed by file content. |

### 5.3 xlsx-js-style and @redoper1/xlsx-js-style

Both are forks of SheetJS 0.18.x that add style writing (`cell.s = { font, fill, border, alignment, numFmt }`). They inherit SheetJS's architecture, its CVEs and its size, and add 300+ KB of codepage tables to the default bundle. Issue tracker shows: cells typed as `any` (#13), style reading broken (#18), large file sizes (#34), requests to rebase on newer SheetJS (#17, #21), no images (#11, #25), no auto width (#12).
**Learn from:** the style object shape users already use. **Avoid:** everything structural.

### 5.4 xlsx-populate

| Area | What the source shows |
|---|---|
| Model | Wraps the **parsed XML DOM** (`XmlParser` → JS node tree; `XmlBuilder` to serialize). `Workbook`, `Sheet`, `Row`, `Column`, `Cell`, `Range`, `RichText`, `Style`, `StyleSheet`, `Relationships`, `ContentTypes`, `SharedStrings`, `PageBreaks`, `Encryptor`. |
| Strength | Because it edits the original XML tree, **everything it doesn't understand survives** (charts, pivots, macros) — ideal for template filling. Also supports password encryption/decryption (`Encryptor.js` + `cfb`). |
| ZIP / XML | JSZip; `sax` for parsing; lodash utilities. |
| Weaknesses | Whole file kept as DOM → heavy memory, no streaming; no style dedup (each style call creates new `xf` → files balloon, #188; Excel error beyond ~65,500 styles, #369); no TypeScript; `eval` in browser bundle; unmaintained since 2020. |
| **Learn from** | Round-trip preservation of unknown parts — our reader keeps unrecognized parts and XML extensions as opaque blobs. |
| **Avoid** | DOM-everything memory model; per-call style creation. |

### 5.5 write-excel-file

Write-only, data-first API (`writeExcelFile(rows, { columns, sheet })`), cells as `{ value, type, format, fontWeight, ... }`. Generates XML with template strings, `fflate` for ZIP. Has an extensible "feature" hook system that can transform each generated XML part (conditional formatting and images are implemented this way). Small (19.5 KB gzip).
**Learn from:** the feature-hook idea (we formalize it as typed part extensions); compact string-template XML. **Avoid:** XML manipulation via string search.

### 5.6 read-excel-file

Read-only, returns rows as arrays and supports a schema to map/validate rows into objects. Own XML via `saxen` + custom DOM helpers; `fflate` + `unzipper-esm`; optional Web Worker. Issues show: stack overflow on 73k+ rows (#38), multibyte characters corrupted in large files (#67), `_x000D_` escapes not decoded (#107), strings misdetected as dates (#115).
**Learn from:** schema-based row mapping (useful optional helper), worker support. **Avoid:** recursion/spread on large arrays; decoding text without a streaming `TextDecoder`.

### 5.7 @office-kit/xlsx

The most complete modern OOXML model (described as covering much of the openpyxl surface): functional API (`createWorkbook`, `addWorksheet`, `setCell`, `loadWorkbook`, `workbookToBytes`) over 15 subpath entries; discriminated-union cell values; style pool with dedup; 16 classic chart types + 8 "chartex" types; ISO 29500 Strict input; byte-identical pass-through of pivots/VBA/threaded comments; ZIP64; streaming read and write. Costs: 65–78 KB gzip per path, `saxes` + `fflate`, Node ≥ 22, pre-1.0 API.
**Learn from:** pass-through of unknown parts, Strict-namespace normalization at load boundary, discriminated unions, subpath design. **Avoid:** large per-path cost; functional-only API (harder ExcelJS migration).

### 5.8 excel-bridge

Report-oriented: `new ExcelWriter().createWorkbookBuffer([{ data, styles, options }])` and `new ExcelReader().parseFromBuffer()`. Own small XML tokenizer, `fflate` for ZIP, reader limits for untrusted files, streaming writer. Very compact XML output (smallest files in our benchmark). No images, charts, comments, streaming reader or round-trip.
**Learn from:** compact XML emission, reader limits, size discipline. **Avoid:** style map keyed by `'row-col'` strings (simple but limited).

### 5.9 hucre

Zero-dependency engine: XLSX read/write, CSV, ODS, XLSB/XLS read, JSON/XML; ZIP built on `CompressionStream`/`DecompressionStream` with a pure-TS fallback; streaming both ways; charts (read, write, clone), pivot tables, sparklines, 13 conditional-formatting rule types, data validation, images incl. WPS cell images, password protection, number-format renderer, template engine, schema validation. Data-first API (`writeXlsx({ sheets: [{ columns, data }] })`).
**Learn from:** proof that native compression streams + pure-TS fallback works across runtimes; breadth. **Differentiate by:** mutable ExcelJS-like object model, smaller per-feature cost (its write path is 37.7 KB gzip for a basic export), Excel-validated golden files.

---

## 6. Complete feature inventory and comparison matrix

This is the union of everything the analyzed packages do. Evidence: presence of the relevant OOXML elements in each package's published code, plus its documentation and issue tracker. Cells marked ❔ will be confirmed in Phase 2 by round-tripping test files.

Column meaning for our side:
- **Cx** — implementation complexity: L (low) · M (medium) · H (high) · VH (very high)
- **Size** — estimated gzip cost added to the bundle *only when that feature is imported*
- **Pri** — P0 must-have for v1.0 · P1 v1.0 · P2 v1.x · P3 later / optional module
- **Module** — where it lives in our package

### 6.1 File I/O and formats

| Feature | EJ | SJ | XJS | XP | WXF | RXF | OK | EB | HU | Cx | Size | Pri | Module |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Write .xlsx | ✅ | ✅ | ✅ | ✅ | ✅ | ❌ | ✅ | ✅ | ✅ | M | 4–6 KB | P0 | `writer` |
| Read .xlsx | ✅ | ✅ | ✅ | ✅ | ❌ | ✅ | ✅ | ✅ | ✅ | H | 8–12 KB | P0 | `reader` |
| Edit an existing file, keep unknown parts (round-trip) | 🟡 | 🟡 | 🟡 | ✅ | ❌ | ❌ | ✅ | ❌ | ✅ | H | 2–4 KB | P1 | `reader` + `writer` pass-through |
| Streaming write (constant memory) | ✅ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ✅ | ✅ | H | 6–8 KB | P1 | `streaming` |
| Streaming read (row iterator) | ✅ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ✅ | H | 6–8 KB | P1 | `streaming` |
| .xlsm (macro workbook) — preserve VBA | ❌ | ✅ | ✅ | 🟡 | ❌ | ❌ | ✅ | ❌ | ❔ | M | 1 KB | P2 | pass-through |
| .xltx/.xltm templates | 🟡 | ✅ | ✅ | 🟡 | ❌ | ❌ | ❔ | ❌ | ❔ | L | < 1 KB | P2 | `writer` option |
| ISO 29500 Strict input | ❌ | 🟡 | 🟡 | ❌ | ❌ | ❌ | ✅ | ❌ | ❔ | M | 1–2 KB | P2 | `reader` |
| ZIP64 (> 65,535 entries / > 4 GB) | ❔ | ❔ | ❔ | ❌ | ❌ | ❌ | 🟡 | ❔ | ❔ | M | 1 KB | P2 | `zip` |
| CSV read/write | ✅ | ✅ | ✅ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | L | 2 KB | P2 | `csv` |
| Password-to-open encryption (MS-OFFCRYPTO agile) | ❌ | 🟡 | 🟡 | ✅ | ❌ | ❌ | ❌ | ❌ | 🟡 | VH | 8–12 KB | P3 | `crypto` |
| Legacy .xls / .xlsb / .ods | ❌ | ✅ | ✅ | ❌ | ❌ | ❌ | ❌ | ❌ | 🟡 | VH | 30+ KB | Out of scope (see §12) | — |

### 6.2 Cell values and data types

| Feature | EJ | SJ | XJS | XP | WXF | RXF | OK | EB | HU | Cx | Size | Pri | Module |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| string, number, boolean, null/empty | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | L | core | P0 | `core` |
| Date / time (1900 and 1904 systems) | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | M | 1 KB | P0 | `core/date` |
| Durations / time-of-day values | 🟡 | 🟡 | 🟡 | 🟡 | 🟡 | 🟡 | 🟡 | ❔ | ❔ | M | < 1 KB | P1 | `core/date` |
| Error values (`#N/A`, `#DIV/0!`…) | ✅ | ✅ | ✅ | ✅ | 🟡 | 🟡 | ✅ | 🟡 | ✅ | L | core | P0 | `core` |
| Rich text (runs with own font) | ✅ | 🟡 | 🟡 | ✅ | ❌ | ❌ | ✅ | ❌ | ✅ | M | 1–2 KB | P1 | `rich-text` |
| Shared strings table | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | L | core | P0 | `writer` |
| Inline strings (for streaming) | ✅ | 🟡 | 🟡 | ❔ | ❔ | ✅ | ✅ | ❔ | ✅ | L | < 1 KB | P0 | `writer` |
| Hyperlinks (external, internal, mailto) | ✅ | ✅ | ✅ | ✅ | 🟡 | ❌ | ✅ | ✅ | ✅ | L | 1 KB | P0 | `hyperlinks` |
| Formulas — write and read (with cached result) | ✅ | ✅ | ✅ | ✅ | ✅ | 🟡 | ✅ | ✅ | ✅ | L | < 1 KB | P0 | `core` |
| Shared and array (CSE) formulas | ✅ | ✅ | ✅ | 🟡 | ❌ | ❌ | ✅ | ❌ | 🟡 | M | 1 KB | P1 | `formulas` |
| Dynamic-array formulas (spill, `_xlfn.` prefixes) | 🟡 | 🟡 | ❌ | ❌ | ❌ | ❌ | 🟡 | ❌ | 🟡 | M | 1–2 KB | P1 | `formulas` |
| Formula evaluation engine | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ❔ | VH | 20–30 KB | P3 | `formula-engine` (optional) |
| Number-format rendering (displayed text) | ❌ | ✅ | ✅ | ❌ | ❌ | ❌ | ❔ | ❌ | ✅ | H | 5–8 KB | P2 | `number-format` |
| Images embedded in a cell (Excel 365 "Place in Cell") | 🟡 | ❌ | ❌ | ❌ | ❌ | ❌ | ❔ | ❌ | 🟡 | H | 3 KB | P3 | `images` |
| Checkbox cells (Excel 2024) | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ❔ | ❌ | ✅ | M | 1 KB | P3 | `controls` |

### 6.3 Styling

| Feature | EJ | SJ | XJS | XP | WXF | RXF | OK | EB | HU | Cx | Size | Pri | Module |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Font: bold, italic, underline styles, strike, size, family, color, vertAlign | ✅ | ❌ | ✅ | ✅ | ✅ | ❌ | ✅ | ✅ | ✅ | M | 2 KB | P0 | `styles` |
| Fill: solid, pattern (18 types), gradient | ✅ | ❌ | 🟡 | ✅ | 🟡 | ❌ | ✅ | 🟡 | ✅ | M | 1 KB | P0 (solid/pattern), P1 (gradient) | `styles` |
| Borders: 13 styles, colors, per side, diagonal | ✅ | ❌ | ✅ | ✅ | ✅ | ❌ | ✅ | ✅ | ✅ | M | 1 KB | P0 | `styles` |
| Alignment: horizontal, vertical, wrap, rotation, indent, shrink, RTL | ✅ | ❌ | ✅ | ✅ | ✅ | ❌ | ✅ | ✅ | ✅ | L | 1 KB | P0 | `styles` |
| Number formats: built-in ids 0–49 + custom ≥ 164 | ✅ | ✅ | ✅ | ✅ | ✅ | 🟡 | ✅ | ✅ | ✅ | M | 1 KB | P0 | `styles` |
| Cell protection (locked / hidden) | ✅ | ❌ | 🟡 | 🟡 | ❔ | ❌ | ✅ | ❌ | ❔ | L | < 1 KB | P1 | `styles` |
| Theme colors + tint, indexed colors | 🟡 | 🟡 | 🟡 | ✅ | ❌ | ❌ | ✅ | ❌ | ❔ | M | 1–2 KB | P1 | `styles/theme` |
| Style deduplication | ✅ | — | 🟡 | ❌ | ❔ | — | ✅ | ❔ | ❔ | M | 1 KB | P0 | `styles` |
| Named cell styles (Normal, Good, Bad…) | 🟡 | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ❔ | M | 1 KB | P2 | `styles` |
| Read styles back from a file | ✅ | 🟡 | 🟡 | ✅ | ❌ | ❌ | ✅ | ✅ | ✅ | M | 3–4 KB | P1 | `reader/styles` |
| Row / column default styles | ✅ | ❌ | ❌ | ✅ | 🟡 | ❌ | ✅ | ❔ | ❔ | M | < 1 KB | P1 | `styles` |

### 6.4 Worksheet structure and view

| Feature | EJ | SJ | XJS | XP | WXF | RXF | OK | EB | HU | Cx | Size | Pri | Module |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Multiple sheets, rename, reorder, delete | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | L | core | P0 | `core` |
| Hidden and veryHidden sheets | ✅ | ✅ | ✅ | ✅ | ❌ | ❌ | ✅ | 🟡 | ✅ | L | < 1 KB | P0 | `core` |
| Row height, column width | ✅ | ✅ | ✅ | ✅ | ✅ | ❌ | ✅ | ✅ | ✅ | L | < 1 KB | P0 | `core` |
| Hidden rows/columns, outline (grouping) levels, collapsed | ✅ | ✅ | ✅ | 🟡 | ❌ | ❌ | ✅ | ❌ | ✅ | M | 1 KB | P1 | `core` |
| Merged cells | ✅ | ✅ | ✅ | ✅ | ✅ | 🟡 | ✅ | ✅ | ✅ | M | 1 KB | P0 | `core` |
| Freeze panes / split panes | ✅ | ❌ | ❌ | ✅ | ✅ | ❌ | ✅ | ✅ | ✅ | L | < 1 KB | P0 | `core/view` |
| Sheet view: gridlines, headings, zoom, RTL, selection, active cell | ✅ | 🟡 | 🟡 | ✅ | 🟡 | ❌ | ✅ | ❌ | ✅ | L | < 1 KB | P1 | `core/view` |
| Tab color | ✅ | ❌ | ❌ | ✅ | ❌ | ❌ | ✅ | ❌ | ✅ | L | < 1 KB | P1 | `core/view` |
| AutoFilter range | ✅ | ✅ | ✅ | ✅ | 🟡 | ❌ | ✅ | ✅ | ✅ | L | < 1 KB | P0 | `filters` |
| Filter criteria and sort state | 🟡 | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ❔ | M | 1–2 KB | P2 | `filters` |
| Defined names / named ranges (workbook and sheet scope) | ✅ | ✅ | ✅ | ✅ | 🟡 | ❌ | ✅ | ✅ | ✅ | M | 1 KB | P0 | `defined-names` |
| Document properties (core, app, custom) | ✅ | ✅ | ✅ | ✅ | 🟡 | ❌ | ✅ | ❔ | ❔ | L | 1 KB | P1 | `core` |
| Workbook calc properties (`fullCalcOnLoad`, calc mode) | 🟡 | 🟡 | 🟡 | 🟡 | ❔ | ❌ | ✅ | ❔ | ❔ | L | < 1 KB | P0 | `writer` |

### 6.5 Protection, print and page setup

| Feature | EJ | SJ | XJS | XP | WXF | RXF | OK | EB | HU | Cx | Size | Pri | Module |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Sheet protection (options + password hash) | ✅ | ✅ | 🟡 | 🟡 | 🟡 | ❌ | ✅ | ❌ | ✅ | M | 1–2 KB | P1 | `protection` |
| Workbook protection (structure/windows) | ❌ | ✅ | 🟡 | 🟡 | ❌ | ❌ | ✅ | ❌ | ✅ | L | < 1 KB | P1 | `protection` |
| Page setup: orientation, paper size, scale, fit-to-page | ✅ | 🟡 | 🟡 | 🟡 | 🟡 | ❌ | ✅ | ❌ | ✅ | L | 1 KB | P1 | `print` |
| Margins, center on page, print gridlines/headings | ✅ | 🟡 | 🟡 | 🟡 | 🟡 | ❌ | ✅ | ❌ | ✅ | L | < 1 KB | P1 | `print` |
| Headers and footers (odd/even/first, `&P`, `&D` codes) | ✅ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ✅ | M | 1 KB | P1 | `print` |
| Print area and print titles (repeat rows/cols) | ✅ | 🟡 | 🟡 | 🟡 | ❌ | ❌ | ✅ | ❌ | ✅ | L | < 1 KB | P1 | `print` |
| Manual row/column page breaks | ✅ | ❌ | ❌ | ✅ | ❌ | ❌ | ✅ | ❌ | ✅ | L | < 1 KB | P1 | `print` |

### 6.6 Data features

| Feature | EJ | SJ | XJS | XP | WXF | RXF | OK | EB | HU | Cx | Size | Pri | Module |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Tables (ListObjects): name, range, header, totals row, style, banding, column formulas | ✅ | 🟡 | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ✅ | M | 3–4 KB | P1 | `tables` |
| Data validation: list, whole, decimal, date, time, text length, custom; prompt, error, allow blank | ✅ | ❌ | ❌ | ✅ | ❌ | ❌ | ✅ | ✅ | ✅ | M | 2–3 KB | P1 | `validation` |
| Conditional formatting — cell value rules, expression, text, dates, blanks, duplicates/unique, top/bottom, above average | ✅ | ❌ | ❌ | 🟡 | ✅ | ❌ | ✅ | ✅ | ✅ | M | 3–4 KB | P1 | `conditional-formatting` |
| Conditional formatting — color scales, data bars, icon sets (incl. x14 extensions) | ✅ | ❌ | ❌ | ❌ | 🟡 | ❌ | ✅ | ❔ | ✅ | H | 2–3 KB | P1 | `conditional-formatting` |
| Comments / notes (legacy, VML) | ✅ | ✅ | ✅ | ❌ | ❌ | ❌ | ✅ | ❌ | ✅ | M | 3 KB | P1 | `comments` |
| Threaded comments (Excel 365) | ❌ | ✅ | ✅ | ❌ | ❌ | ❌ | 🟡 | ❌ | 🟡 | M | 2 KB | P2 | `comments` |
| Sparklines | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ✅ | M | 2 KB | P2 | `sparklines` |
| Pivot tables — preserve | ❌ | ❌ | ❌ | 🟡 | ❌ | ❌ | ✅ | ❌ | ✅ | M | pass-through | P2 | pass-through |
| Pivot tables — create | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ❔ | ❌ | 🟡 | VH | 10+ KB | P3 | `pivot` |
| External workbook links — preserve | ❌ | 🟡 | 🟡 | 🟡 | ❌ | ❌ | ✅ | ❌ | ✅ | L | pass-through | P2 | pass-through |

### 6.7 Drawings, images and charts

| Feature | EJ | SJ | XJS | XP | WXF | RXF | OK | EB | HU | Cx | Size | Pri | Module |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Images: PNG, JPEG, GIF | ✅ | ❌ | ❌ | ❌ | ✅ | ❌ | ✅ | ❌ | ✅ | M | 3–4 KB | P1 | `images` |
| Image anchors: one-cell, two-cell, absolute; offsets; size | ✅ | ❌ | ❌ | ❌ | 🟡 | ❌ | ✅ | ❌ | ✅ | M | incl. | P1 | `drawings` |
| SVG images (with PNG fallback) | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ❔ | M | 1 KB | P2 | `images` |
| Read images from a file | 🟡 | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ✅ | M | 2 KB | P1 | `reader/images` |
| Charts: bar, column, line, pie, doughnut, area, scatter | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ✅ | H | 15–20 KB | P1 | `charts` |
| Charts: radar, bubble, stock, surface, combo, secondary axis | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ❔ | H | +5 KB | P2 | `charts` |
| Chartex: waterfall, treemap, sunburst, histogram, funnel, box-whisker | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ❔ | VH | +8 KB | P3 | `charts-ex` |
| Chart sheets | ❌ | 🟡 | 🟡 | ❌ | ❌ | ❌ | ✅ | ❌ | ❔ | M | 1 KB | P2 | `charts` |
| Shapes and text boxes | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | 🟡 | ❌ | ❔ | H | 3 KB | P3 | `drawings` |
| Read charts (model) | ❌ | ❌ | ❌ | ❌ | ❌ | ❌ | ✅ | ❌ | ✅ | H | 6 KB | P2 | `reader/charts` |

### 6.8 Platform, packaging and quality

| Feature | EJ | SJ | XJS | XP | WXF | RXF | OK | EB | HU | Our target |
|---|---|---|---|---|---|---|---|---|---|---|
| Zero runtime dependencies | ❌ 9 | ❌ 7 | ❌ 10 | ❌ 4 | ❌ 1 | ❌ 4 | ❌ 2 | ❌ 1 | ✅ 0 | ✅ 0 |
| Native ESM with subpath exports (tree-shakeable) | ❌ | 🟡 | ❌ | ❌ | 🟡 | 🟡 | ✅ | ✅ | ✅ | ✅ |
| TypeScript source, strict, no `any` in public API | 🟡 | 🟡 | ❌ | ❌ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ |
| CSP-safe (no `eval` / `new Function`) — measured | ❌ | ✅ | ✅ | ❌ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ |
| Same API in browser and Node | ✅ | ✅ | ✅ | 🟡 | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ |
| Web Worker friendly (no DOM use) | 🟡 | ✅ | ✅ | 🟡 | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ |
| Hardened reader (size/ratio/depth limits, no DTD) | ❌ | 🟡 | 🟡 | ❌ | — | 🟡 | 🟡 | ✅ | ❔ | ✅ |
| No known open CVEs in latest npm version | 🟡 (deps) | ❌ | ❌ | 🟡 (deps) | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ |
| Actively maintained (release in 2026) | ❌ | ❌ (npm) | ❌ | ❌ | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ |

### 6.9 Summary of priorities for our package

- **P0 (first usable release):** writer, reader (values), core model, all cell types, formulas (write/read), shared strings, styles with dedup, number formats, merges, freeze panes, widths/heights, hidden sheets, autoFilter, hyperlinks, defined names, calc-on-load.
- **P1 (v1.0):** streaming write/read, round-trip pass-through, rich text, shared/array/dynamic formulas, durations, theme colors, read styles, outline, sheet view, tab color, protection, full print setup, tables, data validation, all conditional formatting, legacy comments, images (PNG/JPEG/GIF) incl. reading, 7 core chart types.
- **P2 (v1.x):** VBA/pivot/external-link pass-through, Strict input, ZIP64, CSV, number-format renderer, filter criteria, named styles, threaded comments, sparklines, SVG images, more chart types, chart sheets, read charts.
- **P3 (optional modules later):** formula evaluator, password encryption, images in cells, checkboxes, pivot creation, chartex, shapes.

---

## 7. Known issues in existing packages and how we solve them

Each row is a recurring bug class found in the issue trackers. Every one becomes a named regression test (`RT-…`) that must pass before v1.0.

### 7.1 Cross-cutting issue themes

| # | Problem users hit | Evidence (package #issue) | Root cause | Our solution | Regression test |
|---|---|---|---|---|---|
| 1 | **"Excel found unreadable content / needs to repair"** | EJ #106 (57 comments, open), EJ #2843 (table name with hyphen), EJ #2806 (protected view after tables in a loop), EJ #2784 (hyperlink + validation in streaming), EJ #1594 (streamed file corrupted), XP #157, XP #300 | OOXML requires a **strict child-element order** in `<worksheet>`, valid names, unique ids, ≤ 255-char validation lists, non-overlapping tables/merges; libraries emit invalid combinations silently | (a) one schema-ordered serializer per part with the element order taken from the ECMA-376 schema; (b) a `validate()` pass before every write that throws typed errors (`InvalidTableNameError`, `OverlappingMergeError`, `ValidationListTooLongError`…); (c) CI validates every golden file against the official XSDs and opens it in LibreOffice headless | `RT-REPAIR-*` (one per cause) |
| 2 | **Styles change or are lost after read → write** | EJ #62, #157, #223, #2830 (`cellStyleXfs` not preserved), XP #362, #368 | Reader drops style parts it doesn't model, then re-generates `styles.xml` from scratch | Reader keeps the original style tables and maps indexes 1:1; unknown style children (`extLst`, `cellStyleXfs`, `dxfs`, `tableStyles`, `colors`) are preserved verbatim | `RT-STYLE-ROUNDTRIP` |
| 3 | **Changing one cell's style changes others / whole column** | EJ #1705 (fill applies to entire column), EJ #330 | Style objects shared by reference between cells, rows and columns | Styles are **immutable** and interned: a cell stores a style id; `cell.style = {...}` creates/looks up a new id (copy-on-write). Row/column styles are defaults, never aliased | `RT-STYLE-ALIAS` |
| 4 | **File size explodes with styles; error past ~65k styles** | XP #188 (26 comments), XP #369, XJS #34, EJ #139 | No deduplication — every style call adds a new `xf` record; Excel caps unique cell formats at ~64,000 | Canonical style key → id map for fonts, fills, borders, numFmts and xfs; tests write 1M styled cells with 10 distinct styles and assert `cellXfs count ≤ 11` | `RT-STYLE-DEDUP` |
| 5 | **Out of memory / very slow on large files** | EJ #5, #133, #282, #1842, #1609, #2792 (RangeError invalid array length); SJ #540; RXF #38 (stack overflow at 73k rows), #66; XJS #20 | Object per cell, intermediate XML DOM, `push(...bigArray)` / `Math.max(...arr)` spreads, building one giant string | Packed row storage (typed arrays + value columns) in the model; XML emitted in chunks into a byte sink; **lint rule bans spread of unbounded arrays and recursion over data**; streaming APIs with backpressure | `RT-PERF-100K`, `RT-STACK-1M` |
| 6 | **Streaming mode lacks features or corrupts files** | EJ #1709 (no images), #1693 (numFmt), #1689 (table widths), #2790 (drops worksheets), #1594, #2784 | ExcelJS has a **second, separate** streaming implementation that drifted from the normal writer | Streaming and in-memory writers **share the same part serializers**; only the sheet-data emission differs. Feature parity is enforced by running the whole golden suite through both writers and diffing the output XML | `RT-STREAM-PARITY` |
| 7 | **Dates off by one day / timezone shifts / fractions of a second** | SJ #1470, #2644, #2910, #2942 (before 1 Mar 1900), #663; EJ #428; RXF #109, #70, #83 | Mixing local time and UTC; ignoring the 1900 leap-year bug; float rounding of serials | Explicit date policy: `Date` values converted in **UTC by default** (option `dateMode: 'utc' \| 'local'`); exact 1900/1904 serial math including the fictitious 29 Feb 1900; serials rounded to the millisecond; separate `Duration` and `TimeOfDay` types | `RT-DATE-*` (table of 40 known dates incl. 1900-02-28/03-01, 1904 system, DST edges) |
| 8 | **Text wrongly detected as a date or number on read** | RXF #115, EJ #1617 (text starting with number and dot treated as date) | Guessing type from string content | Types come only from the cell type attribute; dates detected only from the **number format** of a numeric cell (built-in date ids + custom format scan ignoring quoted text) | `RT-TYPE-DETECT` |
| 9 | **Special characters broken** — control chars, `_x000D_`, trailing spaces, emoji, multibyte text | XP #241 (`\x10`), RXF #107 (`_x000D_` shown), XP #312 (trailing spaces cleared), RXF #67 (Chinese chars corrupted in large files), EJ #296 (newlines) | No `_xHHHH_` encoding/decoding; missing `xml:space="preserve"`; decoding UTF-8 in chunks without a streaming decoder | Writer: encode XML-invalid chars as `_xHHHH_`, escape literal `_x` sequences, add `xml:space="preserve"` when needed. Reader: decode `_xHHHH_`; use `TextDecoder` with `{ stream: true }` | `RT-TEXT-*` |
| 10 | **Numbers lose precision** | XJS #38 (9-digit number rounded) | Number formatted with fixed precision before writing | Always serialize with JavaScript's shortest round-trip representation; reject `NaN`/`Infinity` with a typed error (Excel has no such values) | `RT-NUMBER-PRECISION` |
| 11 | **Built-in number format not applied** | XJS #32 (`numFmt: '0'` shows General) | Built-in format strings not mapped to their reserved ids | Table of built-in ids 0–49 (locale-independent ones); custom formats start at 164; dedup by format string | `RT-NUMFMT-BUILTIN` |
| 12 | **Formula results missing / not updated** | EJ #24, #246, #431, XP #354, #265 | Library writes formula without a cached value and Excel isn't told to recalculate | Write the cached value when the user provides one; set `<calcPr fullCalcOnLoad="1"/>` by default; on read expose both `formula` and `result`; optional evaluator module | `RT-FORMULA-CACHE` |
| 13 | **Merged-cell handling bugs** | EJ #1445 (can't set value), #1399 (`cell.text` throws on non-master), #1567 (addRow drops merges), #292 (copy sheet loses merges), #1648 (border lost when merging); RXF #105 | Merges stored as a side list without cell-level awareness | Merge index (interval map) queryable via `sheet.getMergeAt(addr)`; `cell.isMerged`, `cell.master`; writes to a non-master cell go to the master; copy/insert/delete row APIs move merges; optional outline border helper for merged ranges | `RT-MERGE-*` |
| 14 | **Image placement wrong** | EJ #1640 (fractional offsets), #1820 (non-default row heights), #1804, #2827 (invisible on Android Excel), #2788 (cell images not shown) | Pixel→EMU conversion ignores actual column widths / row heights; missing `ext` sizes | EMU math uses the real column widths (character units → pixels using the workbook's default font metrics) and row heights; always emit `xdr:ext`; explicit anchor types | `RT-IMAGE-ANCHOR` |
| 15 | **Comments break or hang** | EJ #2796 (hangs when `vmlDrawing1.vml` exists), #1429 (comment with table present), #1465 (no comment box size), XP #355 (can't add comments), EJ #2797 | Relationship ids / part names collide; VML parsed as XML-strict | Central relationship manager allocates unique `rId`s and part names; VML generated from a template with size/position options; VML read with a tolerant scanner and size limits | `RT-COMMENTS-*` |
| 16 | **Data validation problems** | EJ #2820 (one rule per cell → huge XML), #1647 (whole column), #1739 (custom formula not loaded), #2818 (types missing) | Rules stored per address; formula element read incorrectly | Rules stored once with a multi-range `sqref`; identical rules merged; whole-column refs (`A:A`) supported; list literals > 255 chars rejected with guidance to use a range reference | `RT-DV-*` |
| 17 | **Table bugs** | EJ #2843 (hyphen in name), #2806, #1615 (header hidden removes AutoFilter), #1429, #2793 | Names not validated; table ids not unique across workbook | Name validation (letters, digits, `_`, `.`; no spaces/hyphens; not a cell reference; unique workbook-wide, case-insensitive); global table id allocator; table AutoFilter independent of header visibility | `RT-TABLE-*` |
| 18 | **Defined names with the same name on different sheets** | EJ #1497 | Scope (`localSheetId`) ignored | Names keyed by `(scope, name)`; sheet-scoped names supported in read and write | `RT-NAMES-SCOPE` |
| 19 | **Sheet order changes on read/write** | XP #342, RXF #24, #92 (sheet named "Overview" crashes) | Order derived from file names or relationship order instead of `workbook.xml` | Sheet order and names always from `<sheets>` in `workbook.xml`; part names never derived from sheet names | `RT-SHEET-ORDER` |
| 20 | **Hidden row/column flags read wrong** | XP #286 (always false), EJ #2789 | Attribute parsing bug / boolean coercion (`"0"`, `"false"`, `"1"`, `"true"`) | One shared OOXML boolean parser (`xsd:boolean` accepts `1/0/true/false`) | `RT-BOOL-ATTR` |
| 21 | **No auto column width** | EJ #83 (29 comments), XP #293, XJS #12 | Excel computes widths at render time; libraries don't approximate | Optional `autoFitColumns(sheet, opts)` helper using a compact width table for common fonts (Calibri/Aptos/Arial) and the cell's displayed text; documented as an approximation | `RT-AUTOFIT` |
| 22 | **Can't get the displayed (formatted) value** | EJ #2801, XP #357, #319 | No number-format renderer | Optional `number-format` module: `formatValue(value, format, { date1904 })` | `RT-NUMFMT-RENDER` |
| 23 | **Bundler / environment errors** | EJ #2841 & #1601 (`Workbook is not a constructor` after minification), #1520 (no ESM), #1580 (dayjs `extend` error), #1492 (`F_OK` undefined); XP #346, #367 (`fs` not resolved); RXF #20, #63, #82, #111 (ESM types) | CommonJS/UMD interop, Node built-ins imported in shared code, default-export ambiguity | ESM-only named exports; platform code isolated behind `exports` conditions (`browser` / `node` / `default`); **no `node:` imports outside `src/platform/node`** (lint rule); `publint` + `@arethetypeswrong/cli` in CI | `RT-BUNDLERS` (Vite, webpack 5, Rollup, esbuild, Next.js, Node ESM, Node `require(esm)`) |
| 24 | **Download fails on iOS / mobile browsers** | EJ #2834, XJS #15 | Blob download via `a[download]` unreliable on some iOS browsers | Optional `excel-forge/browser` helper `downloadWorkbook(bytes, name)` with Blob + object URL, `navigator.share` fallback when available, and correct MIME type | `RT-DOWNLOAD` (manual checklist) |
| 25 | **Security: vulnerable or deprecated dependencies** | SJ CVE-2023-30533, CVE-2024-22363 (fixes CDN-only); XJS #23; EJ #2829, #2813 (deprecated deps); XP many dependency-bump PRs | Dependency trees; regex parsing; dictionaries built from file content on plain objects | Zero dependencies; linear-time hand-written parsers (no backtracking regex on untrusted input); content-keyed maps use `Map` or `Object.create(null)`; reserved keys (`__proto__`, `constructor`, `prototype`) rejected; fuzz tests | `RT-SEC-*` |
| 26 | **TypeScript types wrong or `any`** | EJ #2818, #1747, #1398, #1681; XJS #13 (cells typed `any`); XP #338 (no TS); RXF #71, #111 | Hand-written `.d.ts` separate from code | Library written in TypeScript; declarations generated by `tsc`; public API covered by type tests (`expectTypeOf`) and `attw` | `RT-TYPES` |
| 27 | **Password-protected files can't be opened** | XP #352, XJS #28, RXF #64 | Requires MS-OFFCRYPTO + compound-file (CFB) container | Reader detects CFB containers and throws `EncryptedWorkbookError` (or `LegacyXlsError`) with guidance; optional P3 `crypto` module using WebCrypto (AES + SHA-512) and our own CFB reader/writer | `RT-ENCRYPTED-DETECT` |
| 28 | **Package too large for frontend use** | EJ #2808, XJS #34 | Monolithic builds, polyfills, codepage tables | Subpath modules with CI-enforced size budgets (section 3); no polyfills; no codepage tables (XLSX is always UTF-8) | `size-limit` gate |

### 7.2 Package-specific issue summary

**ExcelJS** — the most issues, because it is the most used. Beyond the themes above: no charts (#141), no pivot tables (#1392), no macro preservation (#1654), no cell padding (#1859), comment box size (#1465), `defaultRowHeight` ignored (#1836, #1884), default font size breaks column widths (#1851), async-iterable errors in streaming reader (#1838, #1558 race conditions), blank cell at index 0 in stream reader (#1436), last empty cell missing (#1456), custom paper sizes (#2805) and missing A3 in the paper-size enum (#2795). Each maps to a P0–P2 feature or a regression test in the matrix above.

**SheetJS CE** — npm package frozen with two CVEs; style writing, images, charts, CF, DV and freeze-pane writing are not available in CE; date conversion edge cases (#1470, #2644, #2910, #2942); memory on large writes (#540).

**xlsx-js-style** — frozen on an old SheetJS base (#17, #21), inherited vulnerabilities (#23), weak types (#13), style reading (#18), stub cells not styled (#37), partial-cell (rich text) styling (#29), border color wrong (#35), no images or hyperlink visited style (#11, #22, #25).

**xlsx-populate** — unmaintained since 2020: no style dedup (#188, #369), file can't open after edit (#157, #300), sheet order (#342), comments (#355), images (#224, #359, #366), print titles (#291), autofit (#293), formula values (#354), password files (#352), `fs` in browser builds (#346, #367).

**read-excel-file** — stack overflow on large sheets (#38), multibyte corruption (#67), `_x000D_` (#107), merged cells (#105), empty leading columns skipped (#102), strings parsed as dates (#115), ESM typing (#111).

---

## 8. Our architecture

### 8.1 Design principles

1. **Zero runtime dependencies.** Everything (ZIP, CRC-32, XML, dates, IDs) is implemented in the package or uses platform built-ins (`CompressionStream`, `DecompressionStream`, `TextEncoder`/`TextDecoder`, `crypto`, Web Streams; `node:zlib` / `node:fs` only inside the Node platform adapter).
2. **Pay only for what you import.** The core never statically imports an optional feature. Features attach to a workbook through a typed extension registry (§8.6), so a bundler drops every feature you don't call.
3. **One serializer per OOXML part, shared by every writer.** The in-memory writer and the streaming writer use the same part serializers; only sheet-data emission differs. This removes ExcelJS's biggest class of bugs (§7.1 #6).
4. **Valid by construction.** Element order follows the ECMA-376 schema; a `validate()` pass runs before writing; CI validates output against the XSDs.
5. **Immutable, interned styles.** Styles are values, not shared mutable objects.
6. **Cheap cells.** Rows store values in packed arrays; `Cell` objects are lightweight views created on access, so the familiar `getCell('A1').value = …` API doesn't cost an object per cell in memory.
7. **Untrusted input is hostile.** The reader enforces size, ratio, depth and count limits, refuses DTDs, normalizes paths, and never builds prototype-based dictionaries from file content.
8. **Preserve what we don't understand.** Unknown parts, relationships and `extLst` blocks are kept as opaque bytes and written back unchanged.

### 8.2 Layers

```
┌───────────────────────────────────────────────────────────────────────────┐
│  Feature modules (each optional, each its own subpath)                    │
│  tables · validation · conditional-formatting · comments · hyperlinks ·   │
│  images/drawings · charts · sparklines · protection · print · csv ·       │
│  number-format · formula-engine · streaming · crypto (later)              │
├───────────────────────────────────────────────────────────────────────────┤
│  Writer (xlsx)                    │  Reader (xlsx)                        │
│  part serializers, validate(),    │  part parsers, limits, pass-through,  │
│  shared strings, styles part      │  shared strings, styles part          │
├───────────────────────────────────┴───────────────────────────────────────┤
│  Core model: Workbook · Worksheet · Row · Column · Cell (view) · Address  │
│  · Date serials · Style interning · Extension registry · Errors           │
├───────────────────────────────────────────────────────────────────────────┤
│  OPC: content types · relationships · part names                          │
├───────────────────────────────────────────────────────────────────────────┤
│  XML: escape/encode · chunked writer · pull tokenizer (no DTD)            │
├───────────────────────────────────────────────────────────────────────────┤
│  ZIP: CRC-32 · writer · reader · streaming writer/reader · limits         │
├───────────────────────────────────────────────────────────────────────────┤
│  Platform: bytes · compression (Web Streams or node:zlib) · file helpers  │
└───────────────────────────────────────────────────────────────────────────┘
```

Dependency rule: each layer may import only from layers below it. Feature modules may import core, opc and xml, never each other (except `charts` → `drawings`, `images` → `drawings`). `madge` enforces no circular imports.

### 8.3 Library source structure

```
packages/excel-forge/src/
├── platform/
│   ├── bytes.ts                 # concat, Uint8Array helpers, BlobLike handling
│   ├── compression.ts           # deflateRaw/inflateRaw via CompressionStream / DecompressionStream
│   ├── node/                    # ONLY place allowed to import node:* (zlib, fs) — 'node' export condition
│   └── browser/                 # downloadWorkbook(), File/Blob input helpers — 'browser' export condition
├── zip/
│   ├── crc32.ts
│   ├── writer.ts                # in-memory ZIP writer
│   ├── stream-writer.ts         # data-descriptor (bit 3) streaming writer
│   ├── reader.ts                # EOCD → central directory → lazy entry access
│   ├── stream-reader.ts
│   ├── zip64.ts
│   ├── inflate.ts               # optional pure-TS fallback (own subpath, not in default graph)
│   └── limits.ts
├── xml/
│   ├── escape.ts                # attribute/text escaping, _xHHHH_ encode/decode
│   ├── writer.ts                # chunked XmlSink → Uint8Array chunks
│   ├── tokenizer.ts             # pull parser: open/close/text events, no DTD, depth/attr limits
│   ├── namespaces.ts            # prefix-independent element matching (x:worksheet == worksheet)
│   └── values.ts                # xsd:boolean, ints, ST_Ref parsing
├── opc/
│   ├── content-types.ts
│   ├── relationships.ts         # unique rId allocation, target resolution + traversal checks
│   └── part-names.ts            # xl/worksheets/sheetN.xml allocation, normalization
├── core/
│   ├── workbook/                # Workbook, properties, calc settings, sheet order
│   ├── worksheet/               # Worksheet, view, merges (interval index), dimensions
│   ├── row/                     # Row with packed value + style-id storage
│   ├── column/                  # Column width, hidden, outline, default style
│   ├── cell/                    # Cell view, value setters/getters, type discrimination
│   ├── address/                 # A1 ↔ (row, col), ranges, absolute refs, sheet-qualified refs
│   ├── date/                    # Excel serial ↔ Date (1900/1904), Duration, TimeOfDay
│   ├── extensions.ts            # typed feature registry (see §8.6)
│   ├── limits.ts                # Excel limits (rows, cols, name length…)
│   ├── errors.ts                # typed error classes
│   └── types/                   # public types (CellValue, Style, etc.)
├── styles/
│   ├── model.ts                 # Font, Fill, Border, Alignment, Protection, NumFmt types
│   ├── intern.ts                # canonical key → id (dedup)
│   ├── builtin-numfmts.ts       # ids 0–49
│   ├── colors.ts                # #RRGGBB / ARGB / theme+tint / indexed
│   └── serialize.ts             # styles.xml part
├── writer/
│   ├── index.ts                 # writeXlsx(workbook, options)
│   ├── order.ts                 # CT_Worksheet child order table
│   ├── validate.ts
│   ├── workbook-part.ts · sheet-part.ts · shared-strings.ts · doc-props.ts
├── reader/
│   ├── index.ts                 # readXlsx(input, options)
│   ├── workbook-part.ts · sheet-part.ts · shared-strings.ts · styles-part.ts
│   ├── passthrough.ts           # keep unknown parts / extLst
│   └── limits.ts
├── rich-text/ · hyperlinks/ · defined-names/ · filters/ · protection/ · print/
├── tables/ · validation/ · conditional-formatting/ · comments/ · sparklines/
├── drawings/ · images/ · charts/
├── streaming/                   # createStreamingWriter / readXlsxStream
├── csv/ · number-format/ · formula-engine/
├── compat/exceljs/              # optional migration layer (see §8.5)
└── utils/                       # autoFitColumns, aoa/json helpers
```

### 8.4 Subpath exports and budgets

| Import | Contents | Gzip budget |
|---|---|---:|
| `excel-forge` | `createWorkbook`, core model, types (no I/O) | ≤ 8 KB |
| `excel-forge/writer` | `writeXlsx` (+ ZIP writer, XML writer, styles part) | ≤ 7 KB on top of core |
| `excel-forge/reader` | `readXlsx` (values, formulas, styles, merges, names, view) | ≤ 15 KB values-only / ≤ 40 KB full |
| `excel-forge/styles` | style helpers, theme colors, named styles | ≤ 3 KB |
| `excel-forge/rich-text` | rich text runs | ≤ 1.5 KB |
| `excel-forge/hyperlinks` | `addHyperlink` | ≤ 1 KB |
| `excel-forge/defined-names` | names, print area, print titles | ≤ 1.5 KB |
| `excel-forge/filters` | autoFilter criteria, sort state | ≤ 2 KB |
| `excel-forge/protection` | sheet/workbook protection + password hash | ≤ 2 KB |
| `excel-forge/print` | page setup, margins, header/footer, breaks | ≤ 2 KB |
| `excel-forge/tables` | tables | ≤ 4 KB |
| `excel-forge/validation` | data validation | ≤ 3 KB |
| `excel-forge/conditional-formatting` | all CF rule types | ≤ 6 KB |
| `excel-forge/comments` | notes (VML) + threaded | ≤ 4 KB |
| `excel-forge/images` | images + drawing anchors | ≤ 6 KB |
| `excel-forge/charts` | 7 core chart types (+ drawings) | ≤ 25 KB |
| `excel-forge/sparklines` | sparklines | ≤ 2 KB |
| `excel-forge/streaming` | streaming writer + reader | ≤ 25 KB |
| `excel-forge/csv` | CSV parse/write | ≤ 2 KB |
| `excel-forge/number-format` | `formatValue()` renderer | ≤ 8 KB |
| `excel-forge/formula-engine` | optional evaluator | ≤ 30 KB |
| `excel-forge/browser` | `downloadWorkbook`, File/Blob helpers | ≤ 1 KB |
| `excel-forge/node` | `readFile`/`writeFile` helpers | ≤ 1 KB |
| `excel-forge/compat/exceljs` | ExcelJS-shaped `Workbook` class with `.xlsx.writeBuffer()/load()` | bundles writer + reader |

### 8.5 Public API (design sketch)

**Writing** — matches the requested API, with I/O as an imported function so the core stays small:

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';

const workbook = createWorkbook({ creator: 'Acme' });
const sheet = workbook.addWorksheet('Customers', { tabColor: '#4472C4' });

sheet.getCell('A1').value = 'Name';
sheet.getCell(1, 2).value = 'Email';            // row/column (1-based) API

sheet.getCell('A1').style = {
  font: { bold: true, color: '#FFFFFF' },
  fill: { type: 'solid', color: '#4472C4' },
  alignment: { horizontal: 'center' },
};

sheet.addRow(['Ada Lovelace', 'ada@example.com']);
sheet.getColumn('B').width = 32;
sheet.freeze({ rows: 1 });
sheet.mergeCells('D1:F1');

sheet.getCell('C2').value = { formula: 'LEN(B2)', result: 15 };
sheet.getCell('D2').value = new Date(Date.UTC(2026, 10, 23));
sheet.getCell('D2').style = { numFmt: 'yyyy-mm-dd' };

const bytes: Uint8Array = await writeXlsx(workbook);
```

**Why `writeXlsx(workbook)` and not `workbook.xlsx.write()`:** a method on the workbook would force the writer (and reader) into every bundle that creates a workbook, which defeats tree-shaking. For teams migrating from ExcelJS, `excel-forge/compat/exceljs` provides the familiar shape (`new Workbook()`, `workbook.xlsx.writeBuffer()`, `workbook.xlsx.load()`), accepting the larger bundle in exchange for minimal code changes.

**Optional features** attach by import:

```ts
import { addTable } from 'excel-forge/tables';
import { addDataValidation } from 'excel-forge/validation';
import { addConditionalFormat } from 'excel-forge/conditional-formatting';
import { addImage } from 'excel-forge/images';
import { addChart } from 'excel-forge/charts';

addTable(sheet, { name: 'Customers', ref: 'A1:B100', style: 'TableStyleMedium2', totalsRow: true });
addDataValidation(sheet, 'C2:C100', { type: 'list', values: ['Active', 'Paused'], allowBlank: true,
  prompt: { title: 'Status', message: 'Choose a status' } });
addConditionalFormat(sheet, 'E2:E100', { type: 'dataBar', color: '#63BE7B' });
addImage(sheet, { data: pngBytes, type: 'png', anchor: { from: 'H2', size: { width: 240, height: 120 } } });
addChart(sheet, {
  type: 'column',
  title: 'Revenue by month',
  series: [{ name: 'Revenue', categories: 'Data!A2:A13', values: 'Data!B2:B13', color: '#4472C4' }],
  anchor: { from: 'H10', to: 'P30' },
  legend: { position: 'bottom' },
});
```

**Reading** — usable without importing any writer code:

```ts
import { readXlsx } from 'excel-forge/reader';
import { tablesReader } from 'excel-forge/tables';

const workbook = await readXlsx(fileOrBytes, {
  features: [tablesReader],          // opt in to extra parts; unknown parts are preserved anyway
  limits: { maxUncompressedBytes: 200 * 1024 * 1024 },
});

for (const row of workbook.getWorksheet('Customers')!.rows()) {
  console.log(row.number, row.values);
}
```

**Streaming:**

```ts
import { createStreamingWriter } from 'excel-forge/streaming';

const writer = createStreamingWriter({ sink: fileWritableStream });   // WritableStream<Uint8Array>
const sheet = await writer.addWorksheet('Data', { columns: [{ width: 12 }, { width: 30 }] });
for await (const record of source) {
  await sheet.addRow([record.id, record.name]);   // awaits backpressure
}
await writer.finalize();
```

**Cell value type** (discriminated, no `any`):

```ts
export type CellError = { readonly error: '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A' | '#GETTING_DATA' | '#SPILL!' | '#CALC!' };
export type ScalarValue = string | number | boolean | Date | CellError;
export type RichTextValue = { readonly richText: readonly RichTextRun[] };
export type HyperlinkValue = { readonly text: string; readonly hyperlink: string; readonly tooltip?: string };
export type FormulaValue = {
  readonly formula: string;
  readonly result?: ScalarValue;
  readonly kind?: 'normal' | 'array' | 'dynamic';
  readonly ref?: string;            // array/dynamic range
};
export type CellValue = null | ScalarValue | RichTextValue | HyperlinkValue | FormulaValue;
```

### 8.6 Feature extension mechanism (how tree-shaking works)

The writer knows only a generic list of *part handlers*; it never imports a feature.

```ts
// core/extensions.ts  (design sketch)
export interface SheetWriteContext {
  readonly sheet: WorksheetModel;
  readonly xml: XmlSink;
  readonly rels: RelationshipSet;
  readonly parts: PartRegistry;           // add xl/tables/table1.xml etc.
}

export interface FeatureHandler<TSheetData> {
  readonly key: string;                   // e.g. 'tables'
  readonly slot: WorksheetSlot;           // where its XML goes in the CT_Worksheet order
  writeSheet(ctx: SheetWriteContext, data: TSheetData): void;
  validate?(sheet: WorksheetModel, data: TSheetData): readonly ValidationIssue[];
}

// tables/index.ts
export function addTable(sheet: Worksheet, options: TableOptions): Table {
  const data = sheet.extension(tablesHandler);   // registers handler on the workbook on first use
  const table = createTable(options, sheet);
  data.push(table);
  return table;
}
```

If an app never calls `addTable`, nothing references `tablesHandler`, so the bundler removes all table code. The same pattern exists on the reader side (`features: [tablesReader]`).

### 8.7 ZIP engine

| Topic | Decision |
|---|---|
| Compression | `CompressionStream('deflate-raw')` / `DecompressionStream('deflate-raw')` in browsers, Deno, Bun and Node ≥ 20.19. The Node adapter may use `node:zlib` (built-in) if benchmarks show it's faster. Options: `compression: 'deflate' \| 'store'`. |
| Fallback | `store` (no compression) is always valid OOXML. An optional pure-TS inflate (`excel-forge/zip/inflate`, ~4 KB gzip) is available for environments without `DecompressionStream`. |
| CRC-32 | Table-driven, 1 KB table built lazily; slice-by-4 variant if benchmarks justify it. |
| Writer | Local header → data → data descriptor (bit 3) so entries can stream without knowing sizes; central directory + EOCD; ZIP64 records when > 65,535 entries or > 4 GB. Entries written in a fixed order (`[Content_Types].xml` first) for compatibility with picky readers. |
| Reader | Find EOCD from the end (bounded search), read central directory, verify each local header matches, inflate entries lazily on demand, verify CRC. |
| Limits | See §8.11. |

### 8.8 XML engine

| Topic | Decision |
|---|---|
| Writing | `XmlSink` appends strings to a chunk buffer and flushes encoded `Uint8Array` chunks (≈ 64 KB) via `TextEncoder.encodeInto` — no giant strings, works for streaming. Escaping uses a precomputed fast-path check so clean strings are copied unchanged. |
| Reading | Hand-written pull tokenizer over decoded text chunks: emits open/close/text events with attributes. Supports the 5 predefined entities and numeric character references only. **Any `<!DOCTYPE` or `<!ENTITY` is rejected.** |
| Namespaces | Elements matched by namespace URI, not prefix, so files written with `x:` prefixes (common from .NET generators) or ISO Strict namespaces parse correctly. |
| Text | `_xHHHH_` escapes decoded on read and encoded on write; `xml:space="preserve"` added when text has leading/trailing whitespace or newlines. |
| No recursion | Parsing and serialization are iterative (explicit stacks), so deep or huge documents can't overflow the call stack. |

### 8.9 Styles engine

- Public style object: `{ font, fill, border, alignment, protection, numFmt }`, all fields optional, colors as `#RRGGBB`, `#AARRGGBB`, `{ theme, tint }` or `{ indexed }`.
- Interning: each sub-object is normalized (defaults removed, keys sorted, colors canonicalized) into a key; pools for fonts, fills, borders, numFmts and xfs map keys → ids. `cellXfs[0]` is the default style; fills 0 and 1 are the reserved `none` and `gray125` patterns.
- Cells store one style id. Changing a cell's style computes a new id; nothing else changes.
- Reading keeps the original pools and indexes so round-trips are byte-stable where possible.

### 8.10 Dates

- 1900 system: serial 1 = 1900-01-01; serial 60 = the fictitious 1900-02-29 (Lotus compatibility); dates from 1900-03-01 onward use epoch 1899-12-30. 1904 system: serial 0 = 1904-01-01.
- Default `dateMode: 'utc'` — a JS `Date` is written using its UTC components, and dates read from a file come back as UTC dates. `'local'` uses local components. Plain `{ year, month, day }` and ISO strings are also accepted.
- Serials rounded to the nearest millisecond; `Duration` and `TimeOfDay` types for values that aren't calendar dates.
- A numeric cell is reported as a date only if its number format is a date/time format.

### 8.11 Security model (reader)

| Threat | Defence | Default limit (configurable) |
|---|---|---|
| Zip bomb | Total uncompressed bytes, per-entry uncompressed bytes, compression ratio — checked *while* inflating, not after | 1 GB total · 256 MB per entry · ratio 1000:1 above 1 MB |
| Too many entries | Entry count cap | 10,000 |
| Path traversal / odd names | Reject absolute paths, `..`, backslashes, drive letters, NUL, duplicate names (case-insensitive) | — |
| XXE / billion laughs | No DTD support at all; only predefined entities | — |
| Deep / huge XML | Element depth, attributes per element, attribute and text length | depth 256 · 1,000 attrs · 32 MB text node |
| Invalid relationships | Targets resolved and normalized; must point inside the package unless `TargetMode="External"`; external targets never fetched | — |
| Prototype pollution | Content-keyed data in `Map` / `Object.create(null)`; `__proto__`, `constructor`, `prototype` keys rejected | — |
| ReDoS | No backtracking regular expressions on untrusted input; parsers are linear-time | — |
| Memory exhaustion | Row/column bounds (1,048,576 × 16,384), shared-string count cap, streaming reader for large files | 10 M shared strings |
| Malicious content | Formulas returned as text, never evaluated unless the optional engine is explicitly used; hyperlinks returned as data | — |
| Encrypted / legacy files | CFB container detected → typed error | — |

### 8.12 Excel limits enforced by `validate()`

| Limit | Value |
|---|---|
| Rows × columns | 1,048,576 × 16,384 (A1:XFD1048576) |
| Sheet name | 1–31 chars, no `: \ / ? * [ ]`, not starting/ending with `'`, not `History`, unique case-insensitive |
| Cell text | 32,767 characters |
| Formula length | 8,192 characters |
| Unique cell formats | 64,000 |
| Hyperlinks per sheet | 65,530 |
| Column width | 0–255 characters |
| Row height | 0–409 points |
| Data-validation list literal | 255 characters (longer lists must reference a range) |
| Table / defined name | ≤ 255 chars, starts with letter, `_` or `\`, no spaces, not a cell reference, unique |

---

## 9. React + Vite project setup

### 9.1 Tooling (current versions, checked on npm 23 Nov 2026 — dev-only)

| Tool | Version | Purpose |
|---|---|---|
| TypeScript | 7.0.2 | Language, declaration generation |
| Vite | 8.3.8 | Library build (library mode) and playground dev server |
| React / React DOM | 19.3.1 | Playground app only (never a library dependency) |
| @vitejs/plugin-react | 6.3.0 | Playground |
| Vitest (+ coverage-v8, browser) | 5.1.1 | Unit/integration tests, coverage, real-browser tests |
| Playwright | 1.65.1 | Browser test runner for Chromium, Firefox, WebKit |
| ESLint / typescript-eslint | 10.15.0 / 8.73.0 | Linting (no `any`, no ts-ignore, import rules) |
| size-limit | 14.3.0 | Bundle-size gates per subpath |
| publint / @arethetypeswrong/cli | 0.3.25 / 0.18.5 | Package exports + types correctness |
| knip | 6.48.0 | Unused files, exports, dependencies |
| madge | 8.0.0 | Circular dependency check |
| exceljs, xlsx, hucre, excel-bridge, @office-kit/xlsx | latest | **devDependencies only** — compatibility read-back and benchmarks |

If any tool lags behind TypeScript 7, pin TypeScript 6.x for that tool until it catches up.

### 9.2 Workspace layout

```
excel-forge/                           # repository root (pnpm workspace)
├── package.json                     # private; scripts: build, test, lint, size, bench, check
├── pnpm-workspace.yaml              # packages/*, apps/*
├── tsconfig.base.json
├── eslint.config.js
├── packages/
│   └── excel-forge/                   # the published library
│       ├── package.json             # "dependencies": {} — exports map below
│       ├── vite.config.ts           # library mode, one entry per subpath
│       ├── tsconfig.json
│       ├── src/                     # see §8.3
│       └── tests/                   # unit + integration tests next to the library
├── apps/
│   └── playground/                  # React + Vite app: live demos of every feature, manual QA
│       ├── src/demos/               # basic, styles, tables, validation, cf, images, charts, streaming, reading
│       ├── src/workers/excel.worker.ts
│       └── vite.config.ts
├── tests/
│   ├── golden/                      # expected .xlsx outputs + XML snapshots
│   ├── fixtures/                    # real-world files (Excel, LibreOffice, Google Sheets, .NET, Strict)
│   ├── compat/                      # read-back with ExcelJS/SheetJS/hucre; LibreOffice headless conversion
│   └── fuzz/                        # malformed ZIP/XML corpus
├── benchmarks/                      # size + speed + memory vs other libraries
└── docs/                            # guides, API reference, migration guides
```

A simpler alternative is a single Vite project with `src/lib` (library) and `src/demo` (React app). The workspace is recommended because it guarantees the library can't accidentally import React or app code, and it mirrors how the package is consumed from npm.

### 9.3 Library `package.json` (key fields)

```json
{
  "name": "excel-forge",
  "version": "0.0.0",
  "type": "module",
  "sideEffects": false,
  "dependencies": {},
  "engines": { "node": ">=20.19" },
  "files": ["dist"],
  "exports": {
    ".":                         { "types": "./dist/index.d.ts",  "default": "./dist/index.js" },
    "./writer":                  { "types": "./dist/writer.d.ts", "default": "./dist/writer.js" },
    "./reader":                  { "types": "./dist/reader.d.ts", "default": "./dist/reader.js" },
    "./styles":                  { "types": "./dist/styles.d.ts", "default": "./dist/styles.js" },
    "./tables":                  { "types": "./dist/tables.d.ts", "default": "./dist/tables.js" },
    "./validation":              { "types": "./dist/validation.d.ts", "default": "./dist/validation.js" },
    "./conditional-formatting":  { "types": "./dist/conditional-formatting.d.ts", "default": "./dist/conditional-formatting.js" },
    "./images":                  { "types": "./dist/images.d.ts", "default": "./dist/images.js" },
    "./charts":                  { "types": "./dist/charts.d.ts", "default": "./dist/charts.js" },
    "./streaming":               { "types": "./dist/streaming.d.ts", "default": "./dist/streaming.js" },
    "./browser":                 { "types": "./dist/browser.d.ts", "default": "./dist/browser.js" },
    "./node":                    { "types": "./dist/node.d.ts", "node": "./dist/node.js" },
    "./package.json": "./package.json"
  }
}
```

(All other subpaths from §8.4 follow the same pattern. Platform-specific compression is selected internally with `browser` / `node` / `default` conditions on an internal entry.)

### 9.4 Library build — `vite.config.ts` (sketch)

```ts
import { defineConfig } from 'vite';

const entries = ['index', 'writer', 'reader', 'styles', 'tables', 'validation',
  'conditional-formatting', 'images', 'charts', 'streaming', 'browser', 'node'] as const;

export default defineConfig({
  build: {
    target: 'es2022',
    minify: false,                       // consumers minify; keeps readable output and accurate size checks
    sourcemap: true,
    lib: {
      entry: Object.fromEntries(entries.map((e) => [e, `src/entries/${e}.ts`])),
      formats: ['es'],
    },
    rolldownOptions: {                   // Vite 8 bundles with Rolldown (`rollupOptions` is deprecated)
      external: [/^node:/],              // Node built-ins only in the node entry
      output: { preserveModules: true, preserveModulesRoot: 'src', entryFileNames: '[name].js' },
    },
  },
});
```

Declarations are generated with `tsc --emitDeclarationOnly` (no extra plugin needed). `preserveModules` keeps one output file per source module so consumer bundlers can tree-shake at module granularity.

### 9.5 TypeScript configuration (strictness)

```json
{
  "compilerOptions": {
    "target": "ES2022",
    "module": "ESNext",
    "moduleResolution": "Bundler",
    "lib": ["ES2022", "DOM", "DOM.Iterable"],
    "strict": true,
    "exactOptionalPropertyTypes": true,
    "noUncheckedIndexedAccess": true,
    "noImplicitOverride": true,
    "noPropertyAccessFromIndexSignature": true,
    "noFallthroughCasesInSwitch": true,
    "useUnknownInCatchVariables": true,
    "verbatimModuleSyntax": true,
    "isolatedDeclarations": true,
    "declaration": true,
    "declarationMap": true
  }
}
```

ESLint rules: `@typescript-eslint/no-explicit-any: error`, `@typescript-eslint/ban-ts-comment: error` (no `@ts-ignore`/`@ts-nocheck`), `no-restricted-imports` (no `node:*` outside `src/platform/node`, no feature-to-feature imports), `no-restricted-syntax` (no spread of arrays into function calls, no `eval`/`new Function`), `no-warning-comments` for TODO/FIXME at release time.

### 9.6 Playground (React + Vite)

The playground demonstrates and manually verifies every feature. A typical React usage pattern:

```tsx
import { useCallback, useState } from 'react';
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { downloadWorkbook } from 'excel-forge/browser';

type Customer = { name: string; email: string; joined: Date };

export function ExportButton({ customers }: { customers: readonly Customer[] }) {
  const [busy, setBusy] = useState(false);

  const onExport = useCallback(async () => {
    setBusy(true);
    try {
      const wb = createWorkbook();
      const ws = wb.addWorksheet('Customers');
      ws.addRow(['Name', 'Email', 'Joined']).style = { font: { bold: true } };
      for (const c of customers) ws.addRow([c.name, c.email, c.joined]);
      ws.getColumn(3).style = { numFmt: 'yyyy-mm-dd' };
      downloadWorkbook(await writeXlsx(wb), 'customers.xlsx');
    } finally {
      setBusy(false);
    }
  }, [customers]);

  return <button onClick={onExport} disabled={busy}>{busy ? 'Exporting…' : 'Export to Excel'}</button>;
}
```

For very large exports the playground runs the same code in a module Web Worker (`new Worker(new URL('./workers/excel.worker.ts', import.meta.url), { type: 'module' })`) and transfers the resulting `Uint8Array` back to the page, keeping the UI responsive.

---

## 10. Testing, compatibility and quality gates

| Layer | What | Tooling |
|---|---|---|
| Unit | ZIP, CRC, XML tokenizer/escaping, addresses, dates, style interning, every part serializer and parser | Vitest (Node) |
| Property / fuzz | Round-trip properties (write → read = same model); random malformed ZIP/XML must throw typed errors, never hang or crash | Vitest + fast-check (dev-only) |
| Integration | Full workbooks per feature; streaming vs in-memory XML parity | Vitest |
| Golden files | `basic`, `styles`, `formulas`, `tables`, `validation`, `conditional-formatting`, `images`, `charts`, `comments`, `print`, `protection`, `large` (100k rows), `streaming` — XML of each part snapshotted and diffed | Vitest snapshots |
| Schema validation | Every golden file's parts validated against the ECMA-376 Transitional XSDs | xmllint in CI (system tool, not an npm dependency) |
| Read-back compatibility | Our files read by ExcelJS, SheetJS, hucre; their files and real-world fixtures (Excel, LibreOffice, Google Sheets, .NET OpenXML SDK, Strict) read by us | Vitest (dev deps) |
| LibreOffice | Headless conversion of each golden file to `.xlsx` and `.csv`; non-zero exit or repair = failure | `soffice --headless` in CI |
| Microsoft Excel | Manual checklist per release on Windows and macOS (no repair prompt, visuals match playground screenshots); optional Windows CI runner with Excel automation | Manual + optional CI |
| Google Sheets | Manual import checklist per release | Manual |
| Browsers | Real-browser tests in Chromium, Firefox, WebKit (Safari engine) | Vitest browser mode + Playwright |
| Bundlers | Consumer smoke projects: Vite, webpack 5, Rollup, esbuild, Next.js, Node ESM, Node `require(esm)` | CI matrix |
| Types | `expectTypeOf` tests, `attw`, `publint` | CI |
| Size | `size-limit` per subpath with the budgets in §8.4 (gzip and Brotli) | CI gate |
| Performance | Benchmarks vs ExcelJS, SheetJS, hucre, excel-bridge, office-kit at 1k/10k/100k/1M rows, styled, formulas, images, charts; time + heap | `benchmarks/` |
| Coverage | ≥ 95% statements, branches, functions, lines | Vitest coverage-v8 thresholds |
| Hygiene | No `any`, no `@ts-ignore`, no TODO/FIXME, no unused code (knip), no cycles (madge), no runtime deps (script asserts `dependencies` is empty) | CI |

**Release rule:** a version is not released if any gate fails, any golden file fails XSD validation or LibreOffice conversion, or the manual Excel checklist has an open item.

---

## 11. Roadmap and milestones

| Milestone | Scope | Exit criteria |
|---|---|---|
| **M0 — Plan** (this document) | Analysis, feature matrix, issue mapping, architecture, project setup | Decisions in §12 answered |
| **M1 — Engine** | Workspace + CI, platform, ZIP (writer/reader), XML (writer/tokenizer), OPC, core model, minimal writer | `basic.xlsx` passes XSD, LibreOffice, ExcelJS/SheetJS read-back and opens in Excel without repair; core + writer ≤ 15 KB gzip |
| **M2 — Styles & worksheet basics** | Styles + dedup, number formats, dates, merges, freeze panes, widths/heights, hidden sheets, autoFilter, hyperlinks, defined names | `styles.xlsx` golden passes; styled export ≤ 20 KB gzip; **checkpoint: compare size/speed/features with hucre and excel-bridge — continue only if ahead on our differentiators** |
| **M3 — Reader** | Values, formulas, shared strings, styles, merges, names, view, pass-through; security limits; fuzz suite | All fixtures read; fuzz corpus clean; reader ≤ 15 KB values-only |
| **M4 — Worksheet features** | Rich text, outline, protection, print setup, headers/footers, page breaks, doc properties | Golden files pass all gates |
| **M5 — Data features** | Tables, data validation, conditional formatting (all types), comments | Regression tests RT-TABLE/DV/CF/COMMENTS pass |
| **M6 — Images & drawings** | PNG/JPEG/GIF, anchors, reading images, SVG with fallback | `images.xlsx` correct in Excel, LibreOffice, Google Sheets |
| **M7 — Charts** | 7 core chart types, titles, legends, axes, series colors; chart reading model | `charts.xlsx` renders in Excel and LibreOffice; charts ≤ 25 KB |
| **M8 — Streaming** | Streaming writer + reader sharing part serializers | 1M rows with constant memory; parity suite identical XML |
| **M9 — Extras** | CSV, number-format renderer, autofit, sparklines, threaded comments, ExcelJS compat layer | Docs + tests |
| **M10 — Hardening & release** | Benchmarks, docs, migration guides, final audit (§10), 1.0.0 | Every gate green; final report published |
| Later (optional modules) | Formula engine, encryption, pivot creation, chartex, images in cells | Separate milestones |

---

## 12. Risks and open decisions

### Risks

| Risk | Impact | Mitigation |
|---|---|---|
| hucre (zero-dep) and office-kit (feature-complete) already exist | Our package may not be differentiated enough | M2 checkpoint with measured comparison; focus on ExcelJS-familiar API, per-feature size, validated compatibility, regression suite |
| No Microsoft Excel in automated CI | Repair-prompt bugs reach users | XSD validation + LibreOffice in CI; manual Excel checklist per release; optional Windows runner |
| Charts and conditional formatting have huge XML surface | Schedule slip | Ship the 7 common chart types first; generate from compact templates; expand in P2 |
| `DecompressionStream('deflate-raw')` missing in older browsers | Reader fails | Optional pure-TS inflate subpath; documented support matrix |
| 95% branch coverage on parsers | Slows development | Property/fuzz tests generate branches; coverage tracked per module from M1 |
| Formula evaluation expectations | Scope creep | Preserve-only by default; evaluator is a separate optional module with a published function list |

### Decisions needed from you

1. **Package name** (replace `excel-forge`).
2. **Minimum Node version:** 20.19 (matches Vite 8 and covers most LTS users) or 22+.
3. **Root entry API style:** functions (`writeXlsx(workbook)`, recommended for tree-shaking) plus the optional ExcelJS-compat class — agree?
4. **Formula engine:** preserve-only for v1.0 (recommended), or include the optional evaluator in v1.0 scope?
5. **Legacy formats (.xls, .xlsb, .ods):** out of scope (recommended) — XLSX and CSV only.
6. **Repository:** your GitHub repo, or built here and handed over.
7. **License:** MIT recommended.

---

## 13. Sources

**Package source (inspected):** npm tarballs of [exceljs](https://www.npmjs.com/package/exceljs), [xlsx](https://www.npmjs.com/package/xlsx), [xlsx-js-style](https://npmjs.com/package/xlsx-js-style), [@redoper1/xlsx-js-style](https://www.npmjs.com/package/@redoper1/xlsx-js-style), [xlsx-populate](https://www.npmjs.com/package/xlsx-populate), [write-excel-file](https://www.npmjs.com/package/write-excel-file), [read-excel-file](https://www.npmjs.com/package/read-excel-file), [@office-kit/xlsx](https://www.npmjs.com/package/@office-kit/xlsx), [excel-bridge](https://www.npmjs.com/package/excel-bridge), [hucre](https://www.npmjs.com/package/hucre) — downloaded 23 Nov 2026.

**Issue trackers:**
- ExcelJS issues — [GitHub](https://www.Github.com/exceljs/exceljs/issues), mirrored pages [1](https://issues.ecosyste.ms/hosts/GitHub/repositories/exceljs%2Fexceljs/issues?page=1), [7](https://issues.ecosyste.ms/hosts/GitHub/repositories/exceljs%2Fexceljs/issues?page=7), [10](https://issues.ecosyste.ms/hosts/GitHub/repositories/exceljs%2Fexceljs/issues?page=10)
- [xlsx-js-style issues](https://www.github.com/gitbrent/xlsx-js-style/issues)
- [xlsx-populate issues (mirror)](https://issues.ecosyste.ms/hosts/GitHub/repositories/dtjohnson%2Fxlsx-populate/issues)
- [read-excel-file issues (mirror)](https://issues.ecosyste.ms/hosts/GitHub/repositories/catamphetamine%2Fread-excel-file/issues)
- SheetJS issues: [#3012 (0.18.5 vulnerability)](https://git.sheetjs.com/sheetjs/sheetjs/issues/3012), [#1470](https://git.sheetjs.com/sheetjs/sheetjs/issues/1470), [#2644](https://git.sheetjs.com/sheetjs/sheetjs/issues/2644), [#2910](https://git.sheetjs.com/sheetjs/sheetjs/issues/2910), [#2942](https://git.sheetjs.com/sheetjs/sheetjs/issues/2942), [#540](https://git.sheetjs.com/sheetjs/sheetjs/issues/540), [#2850](https://git.sheetjs.com/sheetjs/sheetjs/issues/2850)

**Security advisories:**
- [CVE-2023-30533 — GitLab advisory](https://advisories.gitlab.com/npm/xlsx/CVE-2023-30533/)
- [CVE-2024-22363 — GitLab advisory](https://advisories.gitlab.com/npm/xlsx/CVE-2024-22363/), [NVD](https://nvd.nist.gov/vuln/detail/CVE-2024-22363)
- [Snyk: xlsx vulnerabilities](https://security.snyk.io/package/npm/xlsx)

**Specification:** ECMA-376 Office Open XML File Formats (Parts 1–4), Transitional schemas; MS-OFFCRYPTO (for the optional encryption module); APPNOTE.TXT (ZIP format).

**Measurements:** bundle sizes, CSP checks, deprecated-dependency list and performance baseline were produced in the analysis environment on 23 Nov 2026 with Node 22.23 and esbuild 0.28.2.
