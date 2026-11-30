// One write + one read adapter per library, using each library's documented public API.
// All writers receive the same rows; all readers must return the parsed rows so we can verify them.
import { readFile } from 'node:fs/promises'

export const HEADER = ['Order', 'Date', 'Customer', 'Region', 'SKU', 'Product', 'Category', 'Qty', 'Unit price', 'Discount', 'Status', 'Paid']

/** Deterministic dataset: 12 columns — strings, a Date, integers, decimals, a boolean. */
export function makeRows(n) {
  let s = 42
  const r = () => ((s = (Math.imul(s ^ (s >>> 15), 2246822507) + 0x9e3779b9) >>> 0) / 4294967296)
  const first = ['Olivia', 'Liam', 'Emma', 'Noah', 'Ava', 'Arjun', 'Priya', 'Chen', 'Mei', 'Fatima', 'Omar', 'Sofia', 'Diego', 'Elena', 'Lars']
  const last = ['Smith', 'Patel', 'Shah', 'Kim', 'Nguyen', 'Chen', 'Tanaka', 'Müller', 'Rossi', 'Dubois', 'Silva', 'Novak', 'Okafor', 'Khan', "O'Brien"]
  const regions = ['North America', 'Europe', 'Asia Pacific', 'Latin America', 'Middle East & Africa']
  const cats = ['Electronics', 'Office Supplies', 'Furniture', 'Software', 'Accessories', 'Networking']
  const status = ['Delivered', 'Shipped', 'Processing', 'Cancelled', 'Returned']
  const pick = (a) => a[Math.floor(r() * a.length)]
  const base = Date.UTC(2024, 0, 1)
  const rows = [HEADER]
  for (let i = 0; i < n; i++) {
    const cat = pick(cats)
    rows.push([
      `SO-${String(100000 + i).padStart(7, '0')}`,
      new Date(base + Math.floor(r() * 1050) * 86400000),
      `${pick(first)} ${pick(last)}`,
      pick(regions),
      `${cat.slice(0, 3).toUpperCase()}-${String(1 + Math.floor(r() * 80)).padStart(4, '0')}`,
      `${cat} item ${1 + Math.floor(r() * 40)}`,
      cat,
      1 + Math.floor(r() * 25),
      Math.round((5 + r() * 900) * 100) / 100,
      pick([0, 0, 0.05, 0.1, 0.15]),
      pick(status),
      r() < 0.8,
    ])
  }
  return rows
}

const toU8 = (b) => (b instanceof Uint8Array ? b : new Uint8Array(b))

export const writers = {
  'excel-forge': async (rows) => {
    const { createWorkbook } = await import('../../dist-lib/index.js')
    const { writeXlsx } = await import('../../dist-lib/writer.js')
    const wb = createWorkbook()
    const ws = wb.addWorksheet('Orders')
    for (const row of rows) ws.addRow(row)
    return writeXlsx(wb)
  },
  'excel-forge/rows': async (rows) => {
    const { writeRows } = await import('../../dist-lib/rows.js')
    return writeRows([{ name: 'Orders', rows }])
  },
  exceljs: async (rows) => {
    const ExcelJS = (await import('exceljs')).default
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('Orders')
    ws.addRows(rows)
    ws.getColumn(2).numFmt = 'yyyy-mm-dd'
    return toU8(await wb.xlsx.writeBuffer())
  },
  'xlsx (SheetJS)': async (rows) => {
    const XLSX = await import('xlsx')
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows, { cellDates: true }), 'Orders')
    return toU8(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx', compression: true }))
  },
  'xlsx-js-style': async (rows) => {
    const XLSX = (await import('xlsx-js-style')).default
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows, { cellDates: true }), 'Orders')
    return toU8(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx', compression: true }))
  },
  'write-excel-file': async (rows) => {
    const writeXlsxFile = (await import('write-excel-file/node')).default
    const data = rows.map((row) => row.map((v) => (v instanceof Date ? { value: v, format: 'yyyy-mm-dd' } : { value: v })))
    return toU8(await writeXlsxFile(data, { sheet: 'Orders' }).toBuffer())
  },
  'excel-bridge': async (rows) => {
    const { ExcelWriter } = await import('excel-bridge')
    return toU8(new ExcelWriter().createWorkbookBuffer([{ data: rows, options: { sheetName: 'Orders' } }]))
  },
  hucre: async (rows) => {
    const { writeXlsx } = await import('hucre')
    return toU8(await writeXlsx({ sheets: [{ name: 'Orders', rows }] }))
  },
  '@office-kit/xlsx': async (rows) => {
    const { createWorkbook, addWorksheet } = await import('@office-kit/xlsx/workbook')
    const { appendRow } = await import('@office-kit/xlsx/worksheet')
    const { workbookToBytes } = await import('@office-kit/xlsx/io')
    const wb = createWorkbook()
    const ws = addWorksheet(wb, 'Orders')
    for (const row of rows) appendRow(ws, row)
    return toU8(await workbookToBytes(wb))
  },
  'xlsx-populate': async (rows) => {
    const XlsxPopulate = (await import('xlsx-populate')).default
    const wb = await XlsxPopulate.fromBlankAsync()
    wb.sheet(0).name('Orders')
    wb.sheet(0).cell('A1').value(rows)
    return toU8(await wb.outputAsync())
  },
}

/** Each reader returns a 2D array (or array-likes) of the first sheet. */
export const readers = {
  'excel-forge': async (bytes) => {
    const { readXlsx } = await import('../../dist-lib/reader.js')
    const wb = await readXlsx(bytes)
    return [...wb.worksheets[0].rows()].map((r) => r.values)
  },
  'excel-forge/rows': async (bytes) => {
    const { readRows } = await import('../../dist-lib/rows.js')
    return (await readRows(bytes, { sheet: 0 }))[0].rows
  },
  exceljs: async (bytes) => {
    const ExcelJS = (await import('exceljs')).default
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.load(bytes)
    const out = []
    wb.worksheets[0].eachRow((row) => out.push(row.values.slice(1)))
    return out
  },
  'xlsx (SheetJS)': async (bytes) => {
    const XLSX = await import('xlsx')
    const wb = XLSX.read(bytes, { type: 'buffer', cellDates: true })
    return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 })
  },
  'read-excel-file': async (bytes) => {
    const readXlsxFile = (await import('read-excel-file/node')).default
    const sheets = await readXlsxFile(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))
    return sheets[0].data
  },
  'excel-bridge': async (bytes) => {
    const { ExcelReader } = await import('excel-bridge')
    const wb = new ExcelReader().parseFromBuffer(bytes)
    return wb.sheets[0].data.map((row) => (Array.isArray(row) ? row : row.cells ?? row.values ?? Object.values(row)))
  },
  hucre: async (bytes) => {
    const { readXlsx } = await import('hucre')
    const wb = await readXlsx(bytes)
    return wb.sheets[0].rows
  },
  '@office-kit/xlsx': async (bytes) => {
    const { loadWorkbook, iterWorksheets } = { ...(await import('@office-kit/xlsx/io')), ...(await import('@office-kit/xlsx/workbook')) }
    const { fromBuffer } = await import('@office-kit/xlsx/node')
    const { iterRows } = await import('@office-kit/xlsx/worksheet')
    const wb = await loadWorkbook(fromBuffer(bytes))
    const ws = iterWorksheets(wb).next().value
    return [...iterRows(ws)].map((row) => row.map((c) => c?.value))
  },
  'xlsx-populate': async (bytes) => {
    const XlsxPopulate = (await import('xlsx-populate')).default
    const wb = await XlsxPopulate.fromDataAsync(Buffer.from(bytes))
    return wb.sheet(0).usedRange().value()
  },
}

export async function readBytes(path) {
  return new Uint8Array(await readFile(path))
}
