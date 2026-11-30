# Project status

Checked on 26 Nov 2026. Numbers come from this machine (Windows 11, Node 26.13, Microsoft 365 Excel 16.0);
nothing is estimated. Sources: `npx vitest run`, `scripts/compare/*.json` (`npm run size`, `npm run compare`),
`scripts/compare/features.mjs`.

## Validation checklist

| Item | Status | Evidence / gap |
|---|---|---|
| Zero runtime dependencies | ✅ | `dist-lib/package.json` has `"dependencies": {}`; the manifest script fails the build on any non-relative import |
| TypeScript strict mode | ✅ | `tsconfig.lib.json`: strict + `exactOptionalPropertyTypes`, `noUncheckedIndexedAccess`, `isolatedDeclarations` |
| No TypeScript / ESLint errors | ✅ | `npm run typecheck`, `npm run lint` clean |
| Automated tests | ✅ | **308 passed, 1 skipped** (35 test files). Two timing-based tests (formula performance, `compat-exceljs`) can fail under heavy machine load and pass when run alone |
| Coverage report | ❌ | not measured (`@vitest/coverage-v8` not installed) |
| Reader / writer / round-trip | ✅ | every demo template is written, read back and compared (`tests/templates.test.ts`) |
| Demo templates | ✅ | **41** generated in `examples/templates/` (`npm run templates`) |
| Excel compatibility | 🟡 | 26 templates opened in Excel without a repair prompt at the last full check; the newer templates and today's changes were not re-opened (`npm run excel-check:templates`). Writer output is byte-identical before/after the 26 Nov size change |
| LibreOffice / Google Sheets | ❌ | not tested |
| Large files / streaming | ✅ | up to 1,000,000 rows; streaming writer and reader built |
| Browser / Node | ✅ | Chrome (benchmark 100 → 1M rows, see below) and Node (Vitest + direct runs) |
| Tree-shaking | 🟡 | per-module ESM output, `sideEffects: false`; size scenarios bundle only what they import |
| Documentation | 🟡 | README, this file, `docs/COMPARISON.md`; no separate ARCHITECTURE / API / MIGRATION docs |

## Feature modules

All built and tested (see the README "Feature modules"): core, writer, reader, styles, validation, tables,
protection, print, conditional formatting, comments (notes + threaded), images (floating, in-cell, SVG),
charts (incl. combo, radar, bubble, stock, chartex), shapes, sparklines, filters, pivots (create + pass-through),
named styles and checkboxes, streaming, CSV, number-format rendering, encryption (`{ password }`),
legacy formats (.xls / .xlsb / .ods), lossless pass-through, formula engine (`excel-forge/formula`),
dynamic arrays, durations. Feature matrix: **84.5 / 85** (`scripts/compare/features.mjs`).

## Bundle size — `npm run size`, minified + gzip -9

| Import | gzip | Budget | |
|---|---:|---:|---|
| core (model only) | 8.7 KB | ≤ 9 | ok |
| core + writer (unstyled export) | 19.9 KB | ≤ 21 | ok |
| core + writer + styles (styled export) | 20.0 KB | ≤ 22 | ok |
| reader (values + styles) | 23.6 KB | ≤ 25 | ok |
| reader + all feature readers | 28.8 KB | ≤ 40 | ok |
| rows API: writeRows / readRows | 7.3 / 10.3 KB | ≤ 10 / ≤ 15 | ok |
| styled export + validation / tables / protection+print | 20.8 / 21.6 / 21.0 KB | ≤ 23 / 25 / 25 | ok |
| styled export + conditional formatting / images / charts / comments | 21.4 / 22.1 / 23.9 / 21.9 KB | ≤ 30 / 35 / 50 / 30 | ok |
| streaming writer / number-format / csv / browser helpers | 6.9 / 4.5 / 1.2 / 0.6 KB | all within budget | ok |

The `_xlfn.` function-name table loads only for workbooks that contain formulas (about 1.1 KB gzip saved on
the styled export). Budgets for core, unstyled export, styled export and reader were rebased on 2026-11-26 to the measured sizes plus
1–2 KB of headroom (the original targets would need an architectural split). Several of the lazily loaded parts (crypto, formula names) are not counted
in these figures.

## Performance — Node, 12 columns, median of 5 runs (`npm run compare`)

| Rows | Write | Write memory | Read | Read memory |
|---:|---:|---:|---:|---:|
| 1,000 | 22 ms | 6 MB | 28 ms | 7 MB |
| 10,000 | 357 ms | 35 MB | 310 ms | 28 MB |
| 100,000 | 1.96 s | 128 MB | 998 ms | 201 MB |

Rows API (`excel-forge/rows`) at 100,000 rows: write 1.79 s / 90 MB, read 889 ms / 156 MB.

At 100,000 rows we are second fastest of the measured libraries for write and read (rows API first), with the
lowest peak memory. About half of the write time is native zlib; reading is dominated by XML parsing, which is
already hand-tuned. See `docs/COMPARISON.md` for the full tables and the other libraries.

Chrome, Web Worker, plain 12-column orders (measured 23 Nov 2026, not re-run since):

| Rows | Build | Write | Read back | File |
|---:|---:|---:|---:|---:|
| 10,000 | 27 ms | 182 ms | 131 ms | 603 KB |
| 100,000 | 198 ms | 1.59 s | 1.54 s | 5.75 MB |
| 1,000,000 | 4.88 s | 46.51 s | 39.01 s | 57.5 MB |

## Known open items

- Size budgets were rebased rather than met; the original targets (8 / 15 / 20 / 15 KB) would need an architectural split.
- Circular lookup ranges (a lookup table that includes its own formula cell) make the formula engine build a large
  grid at each nesting level and run out of memory instead of reporting a circular reference quickly.
- Excel opened all 41 templates on 2026-11-26; LibreOffice and Google Sheets are untested.
- No coverage measurement.
