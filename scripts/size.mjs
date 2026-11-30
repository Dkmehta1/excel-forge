// Bundle-size gate (master plan §3 / §8.4). Bundles typical imports of the built library with
// Vite (Rolldown, minified, browser ESM), then measures gzip -9 and Brotli. Run after build:lib.
import { mkdirSync, writeFileSync } from 'node:fs'
const measured = []
import { join } from 'node:path'
import { brotliCompressSync, constants, gzipSync } from 'node:zlib'
import { build } from 'vite'

const root = new URL('..', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')
const tmp = join(root, 'node_modules', '.tmp', 'size')
mkdirSync(tmp, { recursive: true })
const lib = join(root, 'dist-lib').split('\\').join('/')

// Budgets of core, unstyled/styled export and reader were rebased on 2026-11-26 (after the formula, passthrough and crypto features), ~1 KB above measured.
const scenarios = [
  {
    name: 'core (model only)', budget: 9,
    code: `import { createWorkbook } from '${lib}/index.js';
export const run = () => { const ws = createWorkbook().addWorksheet('a'); ws.getCell('A1').value = 1; return ws; };`,
  },
  {
    name: 'core + writer (unstyled export)', budget: 21,
    code: `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js';
export const run = () => { const wb = createWorkbook(); wb.addWorksheet('a').addRow([1, 'x']); return writeXlsx(wb); };`,
  },
  {
    name: 'core + writer + styles (styled export)', budget: 22,
    code: `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js';
export const run = () => { const wb = createWorkbook(); const ws = wb.addWorksheet('a');
  ws.getCell('A1').value = 'x'; ws.getCell('A1').style = { font: { bold: true }, fill: { type: 'solid', color: '#FF0000' } };
  ws.mergeCells('A1:B1'); ws.freeze({ rows: 1 }); return writeXlsx(wb); };`,
  },
  {
    name: 'reader (values + styles)', budget: 25,
    code: `import { readXlsx } from '${lib}/reader.js'; export const run = (b) => readXlsx(b);`,
  },
  {
    name: 'styled export + validation', budget: 23,
    code: `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js';
import { addDataValidation } from '${lib}/validation.js';
export const run = () => { const wb = createWorkbook(); const ws = wb.addWorksheet('a');
  ws.getCell('A1').style = { font: { bold: true } };
  addDataValidation(ws, 'A1:A9', { type: 'list', values: ['a', 'b'] }); return writeXlsx(wb); };`,
  },
  {
    name: 'styled export + tables', budget: 25,
    code: `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js';
import { addTable } from '${lib}/tables.js';
export const run = () => { const wb = createWorkbook(); const ws = wb.addWorksheet('a'); ws.addRows([['x','y'],[1,2]]);
  addTable(ws, { name: 'T_a', ref: 'A1:B2' }); return writeXlsx(wb); };`,
  },
  {
    name: 'styled export + protection + print', budget: 25,
    code: `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js';
import { protectSheet } from '${lib}/protection.js'; import { setPageSetup, setPrintTitles } from '${lib}/print.js';
export const run = () => { const wb = createWorkbook(); const ws = wb.addWorksheet('a');
  protectSheet(ws, { password: 'x' }); setPageSetup(ws, { orientation: 'landscape' }); setPrintTitles(ws, { rows: '1:1' }); return writeXlsx(wb); };`,
  },
  {
    name: 'reader + all feature readers', budget: 40,
    code: `import { readXlsx } from '${lib}/reader.js'; import { tablesReader } from '${lib}/tables.js';
import { validationReader } from '${lib}/validation.js'; import { protectionReader } from '${lib}/protection.js'; import { printReader } from '${lib}/print.js';
export const run = (b) => readXlsx(b, { features: [tablesReader, validationReader, protectionReader, printReader] });`,
  },
  {
    name: 'rows API: writeRows (export)', budget: 10,
    code: `import { writeRows } from '${lib}/rows.js'; export const run = (rows) => writeRows(rows);`,
  },
  {
    name: 'rows API: readRows (values reader)', budget: 15,
    code: `import { readRows } from '${lib}/rows.js'; export const run = (b) => readRows(b);`,
  },
  {
    name: 'styled export + conditional formatting', budget: 30,
    code: `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js'; import { addConditionalFormat } from '${lib}/conditional-formatting.js';
export const run = () => { const wb = createWorkbook(); const ws = wb.addWorksheet('a'); addConditionalFormat(ws, 'A1:A9', { type: 'dataBar', color: '#638EC6' }); return writeXlsx(wb); };`,
  },
  {
    name: 'styled export + images', budget: 35,
    code: `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js'; import { addImage } from '${lib}/images.js';
export const run = (b) => { const wb = createWorkbook(); addImage(wb.addWorksheet('a'), { data: b, anchor: 'B2' }); return writeXlsx(wb); };`,
  },
  {
    name: 'styled export + charts', budget: 50,
    code: `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js'; import { addChart } from '${lib}/charts.js';
export const run = () => { const wb = createWorkbook(); addChart(wb.addWorksheet('a'), { type: 'column', anchor: 'B2', series: [{ values: 'a!$A$1:$A$3' }] }); return writeXlsx(wb); };`,
  },
  {
    name: 'styled export + comments', budget: 30,
    code: `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js'; import { addNote } from '${lib}/comments.js';
export const run = () => { const wb = createWorkbook(); addNote(wb.addWorksheet('a'), 'A1', 'x'); return writeXlsx(wb); };`,
  },
  {
    name: 'streaming writer', budget: 30,
    code: `import { createStreamingWriter } from '${lib}/streaming.js'; export const run = async (rows) => { const w = createStreamingWriter(); for (const r of rows) await w.addRow(r); return w.finalize(); };`,
  },
  {
    name: 'number-format renderer', budget: 10,
    code: `import { formatValue } from '${lib}/number-format.js'; export const run = (v, f) => formatValue(v, f);`,
  },
  {
    name: 'csv', budget: 5,
    code: `import { parseCsv, toCsv } from '${lib}/csv.js'; export const run = (t) => toCsv(parseCsv(t));`,
  },
  {
    name: 'browser helpers', budget: 1,
    code: `import { downloadWorkbook } from '${lib}/browser.js'; export const run = (b) => downloadWorkbook(b, 'x');`,
  },
]

const kb = (n) => (n / 1024).toFixed(1)
let failed = false
console.log('\nScenario                                   min KB   gzip KB  brotli KB  budget (gzip)')
for (const s of scenarios) {
  const file = join(tmp, `${s.name.replace(/[^a-z]+/gi, '-')}.js`)
  writeFileSync(file, s.code)
  const out = await build({
    configFile: false,
    logLevel: 'silent',
    build: {
      write: false,
      minify: true,
      target: 'es2022',
      lib: { entry: file, formats: ['es'], fileName: 'bundle' },
      rolldownOptions: { external: [/^node:/] },
    },
  })
  const results = Array.isArray(out) ? out : [out]
  // Budget = what loads up front (entry chunk + its static imports). Lazily imported chunks (e.g. the
  // crypto code behind `{ password }`) only load when used; they are reported separately.
  let code = ''
  let lazy = 0
  for (const r of results) for (const o of r.output) if (o.type === 'chunk') { if (o.isEntry || !o.isDynamicEntry) code += o.code; else lazy += gzipSync(Buffer.from(o.code), { level: 9 }).length }
  const buf = Buffer.from(code)
  const gz = gzipSync(buf, { level: 9 }).length
  const br = brotliCompressSync(buf, { params: { [constants.BROTLI_PARAM_QUALITY]: 11 } }).length
  const ok = gz / 1024 <= s.budget
  if (!ok) failed = true
  measured.push({ name: s.name, minKb: +kb(buf.length), gzipKb: +kb(gz), brotliKb: +kb(br), budget: s.budget, ok, ...(lazy ? { lazyGzipKb: +kb(lazy) } : {}) })
  console.log(
    `${s.name.padEnd(42)} ${kb(buf.length).padStart(6)}  ${kb(gz).padStart(8)}  ${kb(br).padStart(9)}  ${(`≤ ${s.budget}`).padStart(6)} ${ok ? 'OK' : 'OVER'}${lazy ? `  (+${kb(lazy)} KB gzip lazy, on demand)` : ''}`,
  )
}
writeFileSync(join(root, 'scripts', 'compare', 'module-sizes.json'), JSON.stringify(measured, null, 2))
if (failed) {
  console.error('\nOne or more size budgets exceeded.')
  process.exit(1)
}
