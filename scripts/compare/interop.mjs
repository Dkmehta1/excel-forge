// Interoperability, measured:
//  A) every library's reader opens our demo templates (feature-rich files)
//  B) our reader opens the files every other library's writer produced (from bench.mjs, 1,000 rows)
import { existsSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { makeRows, readBytes, readers } from './adapters.mjs'

const root = new URL('../..', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')
const templates = join(root, 'examples', 'templates')
const benchDir = join(root, 'node_modules', '.tmp', 'compare')
const files = [
  ['02-multiple-sheets.xlsx', 'multi-sheet, cross-sheet formulas'],
  ['05-styled-report.xlsx', 'merges, fills, gradients, rich text'],
  ['13-sales-table.xlsx', 'table + totals row'],
  ['16-data-validation.xlsx', 'all validation types'],
  ['28-protected-sheet.xlsx', 'sheet + workbook protection'],
  ['29-printable-report.xlsx', 'page setup, print titles, breaks'],
  ['30-named-ranges.xlsx', 'sheet-scoped names'],
  ['31-10k-rows.xlsx', '10,000 rows'],
]

const text = (v) => (v instanceof Date ? v.toISOString().slice(0, 10) : v && typeof v === 'object' ? String(v.result ?? v.text ?? v.value ?? '') : String(v ?? ''))
const result = { a: {}, b: {} }

console.log('A) other readers → our templates')
for (const [file] of files) {
  const bytes = await readBytes(join(templates, file))
  for (const [lib, read] of Object.entries(readers)) {
    let status
    try {
      const rows = await read(bytes)
      status = rows.length > 0 ? `ok (${rows.length} rows)` : 'empty'
    } catch (e) {
      status = `error: ${String(e?.message ?? e).slice(0, 90)}`
    }
    ;(result.a[file] ??= {})[lib] = status
  }
  console.log(`  ${file.padEnd(28)} ${Object.entries(result.a[file]).map(([l, s]) => `${l}=${s.startsWith('ok') ? 'ok' : s}`).join('  ')}`)
}

console.log('B) our reader → other writers (1,000 rows)')
const expected = makeRows(1000)
for (const lib of ['exceljs', 'xlsx (SheetJS)', 'xlsx-js-style', 'write-excel-file', 'excel-bridge', 'hucre', '@office-kit/xlsx', 'xlsx-populate']) {
  const path = join(benchDir, `${lib.replace(/[^a-z0-9]+/gi, '_')}-1000.xlsx`)
  if (!existsSync(path)) continue
  let status
  try {
    const rows = await readers['excel-forge'](await readBytes(path))
    const exp = expected[1000]
    const last = rows[rows.length - 1] ?? []
    const dateOk = text(last[1]) === exp[1].toISOString().slice(0, 10)
    const ok = rows.length === 1001 && text(last[0]) === exp[0] && Number(last[8]) === exp[8] && last[11] === exp[11]
    status = ok ? `ok (1001 rows; values${dateOk ? ', dates' : ', date as number'})` : `mismatch (rows=${rows.length}, last=${text(last[0])})`
  } catch (e) {
    status = `error: ${String(e?.message ?? e).slice(0, 90)}`
  }
  result.b[lib] = status
  console.log(`  ${lib.padEnd(18)} ${status}`)
}
writeFileSync(join(root, 'scripts/compare/interop.json'), JSON.stringify({ files, ...result }, null, 2))
