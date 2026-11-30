# our-excel (working name)

Zero-dependency, tree-shakeable, TypeScript-first XLSX library for browsers and Node.js, plus a
React + Vite playground. The design is in [EXCEL_PACKAGE_MASTER_PLAN.md](./EXCEL_PACKAGE_MASTER_PLAN.md).

> Status: core, writer, reader, styles, validation, tables, protection and printing are implemented.
> The spec checklist, bundle sizes and measured performance are in [docs/STATUS.md](./docs/STATUS.md);
> the measured comparison with ExcelJS, SheetJS, hucre, office-kit and others is in [docs/COMPARISON.md](./docs/COMPARISON.md).

## Layout

This repository uses the plan's "single Vite project" option (§9.2): the library lives in
`src/lib`, the playground in `src/`. ESLint rules keep `src/lib` free of React, Node built-ins
(outside `platform/node`) and any non-relative import, so it can be published on its own.

```
src/lib/
  platform/   bytes, CompressionStream deflate, browser download, node file helpers
  zip/        CRC-32, ZIP writer, hardened ZIP reader, limits
  xml/        escaping (+ _xHHHH_), chunked XML sink, pull tokenizer (no DTD)
  opc/        content types, relationships, part registry
  core/       Workbook, Worksheet, Row, Column, Cell (view), addresses, dates, errors, extensions
  styles/     style model, interning/dedup, built-in number formats, styles.xml serializer
  writer/     writeXlsx, sheet/workbook/doc-props parts, shared strings, validate()
  reader/     readXlsx, styles/shared-strings/sheet parsers, shared-formula translation
  validation/ data validation          (optional modules, via the extension registry)
  tables/     tables with totals rows
  protection/ sheet protection (+ workbook structure lock in core)
  print/      page setup, margins, headers/footers, print area/titles, page breaks
  entries/    public subpath entry points
src/          demo dashboard (React): pages/, components/, demos/ (data + 26 templates), workers/excel.worker.ts
examples/templates/  generated demo workbooks (npm run templates) + REPORT.md
tests/        Vitest suites (unit, round-trip, security, ExcelJS compatibility, perf, golden files)
scripts/      size gate, library manifest, Excel COM check
```

## Usage

```ts
import { createWorkbook } from 'our-excel';
import { writeXlsx } from 'our-excel/writer';
import { readXlsx } from 'our-excel/reader';
import { downloadWorkbook } from 'our-excel/browser';

const wb = createWorkbook({ creator: 'Acme' });
const ws = wb.addWorksheet('Customers', { tabColor: '#4472C4' });
ws.addRow(['Name', 'Email', 'Joined']).style = { font: { bold: true } };
ws.addRow(['Ada Lovelace', { text: 'ada@example.com', hyperlink: 'mailto:ada@example.com' }, new Date()]);
ws.getCell('D2').value = { formula: 'LEN(A2)', result: 12 };
ws.getColumn('B').width = 30;
ws.freeze({ rows: 1 });
ws.mergeCells('F1:H1');

const bytes = await writeXlsx(wb);          // Uint8Array
await downloadWorkbook(bytes, 'customers.xlsx');

const back = await readXlsx(bytes);          // Uint8Array | ArrayBuffer | Blob
```

Optional features attach by import (tree-shaken when unused):

```ts
import { addDataValidation, validationReader } from 'our-excel/validation';
addDataValidation(ws, 'C2:C100', { type: 'list', values: ['Active', 'Paused'] });
await readXlsx(bytes, { features: [validationReader] });
```

## Scripts

| Script | What it does |
|---|---|
| `npm run dev` | Demo dashboard at http://localhost:5173 (small/huge demos, 100 → 1M row benchmark, reader) |
| `npm test` | Vitest suites (101 tests; huge templates run at 500 rows) |
| `npm run templates` | Builds all 26 demo templates at full size into `examples/templates/` + `REPORT.md` |
| `npm run excel-check:templates` | Opens every template in Microsoft Excel (COM) and reports repairs |
| `npm run typecheck` | `tsc -b` over library (strict, `isolatedDeclarations`), app, tests, configs |
| `npm run lint` | ESLint, including the library rules (no deps, no `node:*`, no eval, no unbounded spreads) |
| `npm run build:lib` | Builds `dist-lib/` (ESM, one file per module, `.d.ts`, generated `package.json` with `"dependencies": {}`) |
| `npm run size` | Bundle-size gate against the plan's budgets (run after `build:lib`) |
| `npm run excel-check` | Writes golden files to `tests/output/` and opens each in Microsoft Excel via COM (Windows) |
| `npm run compare` | Benchmarks 9 libraries (write/read/memory at 1k–100k rows), bundle sizes, interop; regenerates `docs/COMPARISON.md` |
| `npm run check` | lint + typecheck + test + build:lib |

## Progress against the plan

**Done**
- ZIP writer/reader (deflate via `CompressionStream`, store fallback), CRC-32. Size limits are opt-in
  (default: none, like Excel/SheetJS/ExcelJS; `SAFE_LIMITS` preset or your own values for untrusted input):
  entry count, per-entry/total size, compression ratio. Always on: path traversal, duplicates, CRC, declared
  sizes, encrypted/CFB detection.
- Reader streams worksheets and shared strings in blocks (`zip.stream()` → `streamSheetXml`): no part is ever
  held as one byte array or one string, so sheets past the JS engine's ~512 MB string limit read fine.
- XML sink and pull tokenizer: no DTD/entities, depth/attribute/text limits, prefix-independent names, `_xHHHH_`.
- Core model: workbook/sheets (validated names, order, hidden/veryHidden, active sheet), rows/columns
  (height, width, hidden, outline), cells as views over packed row arrays, merges with an index
  (writes to non-master cells go to the master), freeze panes, sheet view, tab color, autoFilter,
  defined names with sheet scope, document properties, calc-on-load.
- All cell value types: string, number, boolean, Date (1900/1904, UTC/local), errors, rich text,
  hyperlinks (external/internal), formulas with cached results, array formulas, automatic `_xlfn.` prefixes.
- Styles: font, fill (solid/pattern/gradient), border, alignment, protection, number formats;
  immutable, interned, deduplicated; row/column default styles.
- Writer with schema-ordered parts and `validate()`; reader for values, formulas (incl. shared),
  styles, merges, names, views, properties.
- Extension registry (writer slots + reader features) with data validation as the first module.
- Regression tests: RT-DATE, RT-TEXT, RT-NUMBER-PRECISION, RT-NUMFMT-BUILTIN, RT-FORMULA-CACHE,
  RT-STYLE-DEDUP, RT-STYLE-ALIAS, RT-MERGE, RT-NAMES-SCOPE, RT-SHEET-ORDER, RT-BOOL-ATTR,
  RT-TYPE-DETECT, RT-DV, RT-SEC, RT-ENCRYPTED-DETECT, RT-PERF-100K.

**Measured**
- 100k rows × 10 columns: write ≈ 1.2 s, read ≈ 1.1 s, 4.7 MB (Node 26, this machine).
- Microsoft Excel (COM automation) opens the golden files without repair; formulas recalculate.
- Size (`npm run size`, gzip): core 8.2 KB (budget 8), core+writer 17.4 KB (budget 15),
  styled export 17.5 KB (budget 20, OK), reader 18.0 KB (values-only budget 15; full budget 40).

**Feature modules** (each is its own subpath; unused modules are not bundled)

| Subpath | What it adds |
|---|---|
| `our-excel/styles` | Excel's 48 built-in named styles (Good, Bad, Heading 1, Currency, 20% - Accent1…), custom named styles, checkbox cells |
| `our-excel/comments` | notes (VML boxes) and threaded comments with replies / resolved state |
| `our-excel/charts` | column, bar, line, area, pie, doughnut, scatter, radar, bubble, stock; combo charts and a secondary axis |
| `our-excel/chartex` | waterfall, treemap, sunburst, funnel, histogram, pareto, box & whisker |
| `our-excel/shapes` | preset shapes and text boxes |
| `our-excel/images`, `/cell-images` | floating pictures; pictures placed in cells (Excel 365 rich values) |
| `our-excel/pivots` | create pivot tables (row / column / filter fields, sum / count / average / max / min…) |
| `our-excel/passthrough` | keep pivot tables, external links, theme, connections, custom XML through read → write |
| `our-excel/crypto` | password-to-open: Agile + Standard decrypt, Agile AES-256 encrypt (`readXlsx`/`writeXlsx` `{ password }`) |
| `our-excel/legacy` | read .xls, .xlsb, .ods; write .ods; `readSpreadsheet` sniffs the format |
| `our-excel/formula` | formula evaluation engine (`evaluateWorkbook`, `evaluateFormula`) |
| `our-excel/validation`, `/tables`, `/protection`, `/print`, `/conditional-formatting`, `/filters`, `/sparklines` | as named |
| `our-excel/rows`, `/streaming`, `/csv`, `/number-format`, `/browser`, `/node` | array API, constant-memory streaming, CSV, display-text rendering, download/save helpers |

Core also has `fillFormula()` (shared formulas), `kind: 'dynamic'` spilling formulas, `setDuration()` /
`getDuration()`, automatic ZIP64, and reads ISO 29500 Strict files.

**Known limits**
- Features introduced in Excel 365 (checkboxes, images in cells, threaded comments, dynamic arrays) show their
  fallback (TRUE/FALSE, #VALUE!, plain notes, #NAME?) in older Excel; the Excel build used for verification here
  is pre-365, so those four are verified against the file format and by round-trip tests, not visually.
- Funnel charts need Excel 2019+; older versions show the placeholder box.
- .xls / .xlsb readers return cached formula results, not formula text.
- Unknown sheet-level `extLst` content is not kept on round trip.
- Bundle budgets: core and the unstyled-writer / values-only-reader targets are over budget (`npm run size`).