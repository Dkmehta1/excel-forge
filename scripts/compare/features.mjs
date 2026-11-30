// Feature matrix. Columns: ExcelJS, SheetJS CE, xlsx-js-style, xlsx-populate, write-excel-file,
// read-excel-file, @office-kit/xlsx, excel-bridge, hucre, OURS.
// Competitor marks: from the source-code inspection in EXCEL_PACKAGE_MASTER_PLAN.md §6
// (Y supported · P partial · N not supported · ? not verified). OURS: current implementation.
export const LIBS = ['ExcelJS', 'SheetJS', 'xlsx-js-style', 'xlsx-populate', 'write-excel-file', 'read-excel-file', 'office-kit', 'excel-bridge', 'hucre', 'excel-forge']

export const SECTIONS = [
  ['File I/O & formats', [
    ['Write .xlsx', 'Y Y Y Y Y N Y Y Y Y'],
    ['Read .xlsx', 'Y Y Y Y N Y Y Y Y Y'],
    ['Edit existing file, keep unknown parts (round-trip)', 'P P P Y N N Y N Y P', 'excel-forge/passthrough keeps pivots, external links, theme, connections, custom XML, slicer caches; unknown sheet extLst still dropped'],
    ['Streaming write (constant memory)', 'Y N N N N N Y Y Y Y', 'excel-forge/streaming: 1M rows with flat memory'],
    ['Streaming read (row iterator)', 'Y N N N N N Y N Y Y', 'streamRows() async iterator'],
    ['.xlsm — preserve VBA', 'N Y Y P N N Y N ? Y', 'vbaProject kept byte-for-byte'],
    ['.xltx / .xltm templates', 'P Y Y P N N ? N ? Y', 'writeXlsx(wb, { template: true })'],
    ['ISO 29500 Strict input', 'N P P N N N Y N ? Y', 'Excel-saved Strict file read in tests (values, dates, formulas, merges, notes, charts)'],
    ['ZIP64', '? ? ? N N N P ? ? Y', 'automatic ZIP64 records in the writer, streaming writer and reader'],
    ['CSV read/write', 'Y Y Y N N N N N Y Y', 'excel-forge/csv'],
    ['Password-to-open encryption', 'N P P Y N N N N P Y', 'excel-forge/crypto: Agile + Standard decrypt, Agile AES-256 encrypt; readXlsx/writeXlsx { password }'],
    ['Legacy .xls / .xlsb / .ods', 'N Y Y N N N N N P Y', 'excel-forge/legacy: read .xls, .xlsb, .ods; write .ods (binary formats: cached formula values)'],
  ]],
  ['Cell values & data types', [
    ['string, number, boolean, empty', 'Y Y Y Y Y Y Y Y Y Y'],
    ['Dates (1900 & 1904 systems, UTC/local)', 'Y Y Y Y Y Y Y Y Y Y'],
    ['Durations / time-of-day', 'P P P P P P P ? ? Y', 'setDuration/getDuration ([h]:mm:ss), timeToSerial()'],
    ['Error values (#N/A, #DIV/0! …)', 'Y Y Y Y P P Y P Y Y'],
    ['Rich text runs', 'Y P P Y N N Y N Y Y'],
    ['Shared strings table', 'Y Y Y Y Y Y Y Y Y Y'],
    ['Inline strings', 'Y P P ? ? Y Y ? Y Y'],
    ['Hyperlinks (external, internal, mailto)', 'Y Y Y Y P N Y Y Y Y'],
    ['Formulas with cached results (write + read)', 'Y Y Y Y Y P Y Y Y Y'],
    ['Shared & array formulas', 'Y Y Y P N N Y N P Y', 'fillFormula() writes shared formulas; array formulas; shared formulas round-trip'],
    ['Dynamic-array / new functions (_xlfn. prefixes)', 'P P N N N N P N P Y', 'kind: \'dynamic\' writes cm + XLDAPR metadata; _xlfn prefixes automatic'],
    ['Formula evaluation engine', 'N N N N N N N N ? Y', 'excel-forge/formula: parser + evaluator, dynamic arrays, golden-tested against Excel'],
    ['Number-format rendering (display text)', 'N Y Y N N N ? N Y Y', 'excel-forge/number-format formatValue()'],
    ['Images in cells (Place in Cell)', 'P N N N N N ? N P Y', 'excel-forge/cell-images (rich values + metadata, read and write)'],
    ['Checkbox cells', 'N N N N N N ? N Y Y', 'excel-forge/styles checkbox() (feature property bag)'],
  ]],
  ['Styling', [
    ['Font: bold, italic, underline, strike, size, family, color, vertAlign', 'Y N Y Y Y N Y Y Y Y'],
    ['Fill: solid, 18 patterns, gradient', 'Y N P Y P N Y P Y Y'],
    ['Borders: 13 styles, colors, diagonal', 'Y N Y Y Y N Y Y Y Y'],
    ['Alignment: horizontal, vertical, wrap, rotation, indent, shrink, RTL', 'Y N Y Y Y N Y Y Y Y'],
    ['Number formats: built-in ids + custom', 'Y Y Y Y Y P Y Y Y Y'],
    ['Cell protection (locked / hidden)', 'Y N P P ? N Y N ? Y'],
    ['Theme colors + tint, indexed colors', 'P P P Y N N Y N ? Y'],
    ['Style deduplication', 'Y - P N ? - Y ? ? Y', '50k fully styled rows → 20 style records'],
    ['Named cell styles (Good, Bad…)', 'P N N N N N Y N ? Y', 'excel-forge/styles: 48 built-in gallery styles + custom named styles, read and write'],
    ['Read styles back', 'Y P P Y N N Y Y Y Y'],
    ['Row / column default styles', 'Y N N Y P N Y ? ? Y'],
  ]],
  ['Worksheet structure & view', [
    ['Multiple sheets, rename, reorder, delete', 'Y Y Y Y Y Y Y Y Y Y'],
    ['Hidden & very hidden sheets', 'Y Y Y Y N N Y P Y Y'],
    ['Row height, column width', 'Y Y Y Y Y N Y Y Y Y'],
    ['Hidden rows/cols, outline levels, collapsed', 'Y Y Y P N N Y N Y Y'],
    ['Merged cells', 'Y Y Y Y Y P Y Y Y Y'],
    ['Freeze panes', 'Y N N Y Y N Y Y Y Y'],
    ['Sheet view: gridlines, headings, zoom, RTL, active cell', 'Y P P Y P N Y N Y Y'],
    ['Tab color', 'Y N N Y N N Y N Y Y'],
    ['AutoFilter range', 'Y Y Y Y P N Y Y Y Y'],
    ['Filter criteria & sort state', 'P N N N N N Y N ? Y', 'excel-forge/filters (values, custom, top 10, sort; hides rows)'],
    ['Defined names (workbook & sheet scope)', 'Y Y Y Y P N Y Y Y Y'],
    ['Document properties', 'Y Y Y Y P N Y ? ? Y', 'core, app and custom properties'],
    ['Calc properties (fullCalcOnLoad)', 'P P P P ? N Y ? ? Y'],
  ]],
  ['Protection & printing', [
    ['Sheet protection (options + password hash)', 'Y Y P P P N Y N Y Y'],
    ['Workbook protection (structure / windows)', 'N Y P P N N Y N Y Y'],
    ['Page setup: orientation, paper, scale, fit-to-page', 'Y P P P P N Y N Y Y'],
    ['Margins, centering, print gridlines/headings', 'Y P P P P N Y N Y Y'],
    ['Headers & footers (odd/even/first, &P &N codes)', 'Y N N N N N Y N Y Y'],
    ['Print area & print titles', 'Y P P P N N Y N Y Y'],
    ['Manual row/column page breaks', 'Y N N Y N N Y N Y Y'],
  ]],
  ['Data features', [
    ['Tables: name, range, header, totals row, style, banding', 'Y P N N N N Y N Y Y'],
    ['Data validation: list, whole, decimal, date, time, length, custom', 'Y N N Y N N Y Y Y Y'],
    ['Conditional formatting: value/expression/text/top/duplicates', 'Y N N P Y N Y Y Y Y', 'excel-forge/conditional-formatting'],
    ['Conditional formatting: color scales, data bars, icon sets', 'Y N N N P N Y ? Y Y'],
    ['Comments / notes', 'Y Y Y N N N Y N Y Y', 'excel-forge/comments (notes with VML boxes)'],
    ['Threaded comments', 'N Y Y N N N P N P Y', 'excel-forge/comments addThreadedComment / replies / resolved, with legacy note fallback'],
    ['Sparklines', 'N N N N N N Y N Y Y', 'excel-forge/sparklines (line, column, win/loss)'],
    ['Pivot tables — preserve', 'N N N P N N Y N Y Y', 'excel-forge/passthrough (verified in Excel: pivot refreshes)'],
    ['Pivot tables — create', 'N N N N N N ? N P Y', 'excel-forge/pivots: row/column/filter fields, sum/count/average/max/min…'],
    ['External links — preserve', 'N P P P N N Y N Y Y', 'excel-forge/passthrough'],
  ]],
  ['Drawings, images & charts', [
    ['Images: PNG, JPEG, GIF', 'Y N N N Y N Y N Y Y', 'excel-forge/images'],
    ['Image anchors (one-cell, two-cell, absolute)', 'Y N N N P N Y N Y Y'],
    ['SVG images', 'N N N N N N Y N ? Y', 'svgBlip + required PNG fallback'],
    ['Read images', 'P N N N N N Y N Y Y'],
    ['Charts: bar, column, line, pie, doughnut, area, scatter', 'N N N N N N Y N Y Y', 'excel-forge/charts (stacked, labels, axes, cached values)'],
    ['Charts: radar, bubble, stock, combo, secondary axis', 'N N N N N N Y N ? Y', 'excel-forge/charts (per-series type, secondaryAxis, OHLC/HLC)'],
    ['Chartex: waterfall, treemap, funnel…', 'N N N N N N Y N ? Y', 'excel-forge/chartex: waterfall, treemap, sunburst, funnel, histogram, pareto, box & whisker'],
    ['Shapes & text boxes', 'N N N N N N P N ? Y', 'excel-forge/shapes: preset shapes, text boxes, fill/line/rotation/text, read and write'],
  ]],
  ['Platform & quality', [
    ['Zero runtime dependencies', 'N N N N N N N N Y Y', 'measured from npm metadata'],
    ['Native ESM with subpath exports (tree-shakeable)', 'N P N N P P Y Y Y Y'],
    ['TypeScript types, no `any` in public API', 'P P N N Y Y Y Y Y Y'],
    ['CSP-safe (no eval / new Function)', 'N Y Y N Y Y Y Y Y Y', 'measured in bundled output'],
    ['Same API in browser and Node', 'Y Y Y P Y Y Y Y Y Y'],
    ['Web Worker friendly', 'P Y Y P Y Y Y Y Y Y', 'our dashboard runs everything in a worker'],
    ['Hardened reader (zip bomb, XXE, path traversal limits)', 'N P P N - P P Y ? Y'],
    ['No known open CVEs in the npm version', 'P N N P Y Y Y Y Y Y'],
    ['Released in 2026', 'N N N N Y Y Y Y Y Y'],
  ]],
]

/** Score: Y = 1, P = 0.5. */
export function scores() {
  const total = Array(LIBS.length).fill(0)
  let count = 0
  for (const [, rows] of SECTIONS) {
    for (const [, marks] of rows) {
      count++
      marks.split(' ').forEach((m, i) => (total[i] += m === 'Y' ? 1 : m === 'P' ? 0.5 : 0))
    }
  }
  return { total, count }
}
