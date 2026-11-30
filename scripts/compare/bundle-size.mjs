// Browser bundle size of a typical import for every library, measured identically:
// Vite 8 (Rolldown) library build, minified, browser conditions, then gzip -9 and Brotli.
// Also flags CSP-unsafe code (eval / new Function) in the bundled output.
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { brotliCompressSync, constants, gzipSync } from 'node:zlib'
import { build } from 'vite'

const root = new URL('../..', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')
const tmp = join(root, 'node_modules', '.tmp', 'bundle-size')
mkdirSync(tmp, { recursive: true })
const lib = join(root, 'dist-lib').split('\\').join('/')

const cases = [
  ['excel-forge', 'write', `import { createWorkbook } from '${lib}/index.js'; import { writeXlsx } from '${lib}/writer.js';
export const run = (rows) => { const wb = createWorkbook(); const ws = wb.addWorksheet('a'); rows.forEach((r) => ws.addRow(r)); ws.getCell('A1').style = { font: { bold: true } }; return writeXlsx(wb); };`],
  ['excel-forge', 'read', `import { readXlsx } from '${lib}/reader.js'; export const run = (b) => readXlsx(b);`],
  ['excel-forge/rows', 'write', `import { writeRows } from '${lib}/rows.js'; export const run = (rows) => writeRows(rows);`],
  ['excel-forge/rows', 'read', `import { readRows } from '${lib}/rows.js'; export const run = (b) => readRows(b);`],
  ['exceljs', 'write+read', `import ExcelJS from 'exceljs'; export const run = () => new ExcelJS.Workbook();`],
  ['xlsx (SheetJS)', 'write', `import { utils, write } from 'xlsx'; export const run = (rows) => { const wb = utils.book_new(); utils.book_append_sheet(wb, utils.aoa_to_sheet(rows), 'a'); return write(wb, { type: 'array', bookType: 'xlsx' }); };`],
  ['xlsx (SheetJS)', 'read', `import { read, utils } from 'xlsx'; export const run = (b) => utils.sheet_to_json(read(b).Sheets.a, { header: 1 });`],
  ['xlsx-js-style', 'write+read', `import XLSX from 'xlsx-js-style'; export const run = (rows) => XLSX.utils.aoa_to_sheet(rows);`],
  ['write-excel-file', 'write', `import writeXlsxFile from 'write-excel-file/browser'; export const run = (rows) => writeXlsxFile(rows);`],
  ['read-excel-file', 'read', `import readXlsxFile from 'read-excel-file/browser'; export const run = (f) => readXlsxFile(f);`],
  ['excel-bridge', 'write', `import { ExcelWriter } from 'excel-bridge'; export const run = (rows) => new ExcelWriter().createWorkbookBuffer([{ data: rows }]);`],
  ['excel-bridge', 'read', `import { ExcelReader } from 'excel-bridge'; export const run = (b) => new ExcelReader().parseFromBuffer(b);`],
  ['hucre', 'write', `import { writeXlsx } from 'hucre'; export const run = (rows) => writeXlsx({ sheets: [{ name: 'a', rows }] });`],
  ['hucre', 'read', `import { readXlsx } from 'hucre'; export const run = (b) => readXlsx(b);`],
  ['@office-kit/xlsx', 'write', `import { createWorkbook, addWorksheet } from '@office-kit/xlsx/workbook'; import { appendRow } from '@office-kit/xlsx/worksheet'; import { workbookToBytes } from '@office-kit/xlsx/io';
export const run = (rows) => { const wb = createWorkbook(); const ws = addWorksheet(wb, 'a'); rows.forEach((r) => appendRow(ws, r)); return workbookToBytes(wb); };`],
  ['@office-kit/xlsx', 'read', `import { loadWorkbook, fromArrayBuffer } from '@office-kit/xlsx/io'; export const run = (b) => loadWorkbook(fromArrayBuffer(b));`],
  ['xlsx-populate', 'write+read', `import XlsxPopulate from 'xlsx-populate'; export const run = () => XlsxPopulate.fromBlankAsync();`],
]

const kb = (n) => Number((n / 1024).toFixed(1))
const out = []
for (const [name, path, code] of cases) {
  const file = join(tmp, `${name.replace(/[^a-z0-9]+/gi, '_')}-${path.replace('+', '_')}.js`)
  writeFileSync(file, code)
  try {
    const res = await build({
      configFile: false,
      logLevel: 'silent',
      root,
      resolve: { conditions: ['browser', 'module', 'import', 'default'], mainFields: ['browser', 'module', 'main'] },
      define: { 'process.env.NODE_ENV': '"production"' },
      build: {
        write: false,
        minify: true,
        target: 'es2022',
        lib: { entry: file, formats: ['es'], fileName: 'bundle' },
        rolldownOptions: { onwarn: () => {} },
      },
    })
    let js = ''
    for (const r of Array.isArray(res) ? res : [res]) for (const o of r.output) if (o.type === 'chunk') js += o.code
    const buf = Buffer.from(js)
    const row = {
      name, path,
      minKb: kb(buf.length),
      gzipKb: kb(gzipSync(buf, { level: 9 }).length),
      brotliKb: kb(brotliCompressSync(buf, { params: { [constants.BROTLI_PARAM_QUALITY]: 11 } }).length),
      cspUnsafe: /(?:\bnew\s+)?\bFunction\s*\(\s*["'`]|[^.\w]eval\s*\(/.test(js),
    }
    out.push(row)
    console.log(`${name.padEnd(18)} ${path.padEnd(11)} min ${String(row.minKb).padStart(7)}  gzip ${String(row.gzipKb).padStart(6)}  br ${String(row.brotliKb).padStart(6)}${row.cspUnsafe ? '  eval/new Function!' : ''}`)
  } catch (e) {
    out.push({ name, path, error: String(e.message ?? e).split('\n')[0].slice(0, 160) })
    console.log(`${name.padEnd(18)} ${path.padEnd(11)} FAILED: ${String(e.message ?? e).split('\n')[0].slice(0, 120)}`)
  }
}
writeFileSync(join(root, 'scripts/compare/bundle-sizes.json'), JSON.stringify(out, null, 2))
