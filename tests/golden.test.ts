/**
 * Golden sample workbooks. Written to tests/output/ (git-ignored) so they can be opened in
 * Excel / LibreOffice / Google Sheets — see scripts/excel-check.ps1 for the automated Excel run.
 */
import { mkdirSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'excel-forge';
import type { Workbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addDataValidation } from 'excel-forge/validation';

const outDir = fileURLToPath(new URL('./output/', import.meta.url));

function basic(): Workbook {
  const wb = createWorkbook({ creator: 'excel-forge golden' });
  const ws = wb.addWorksheet('Basic');
  ws.addRow(['Text', 'Number', 'Boolean', 'Date', 'Formula', 'Error']);
  ws.addRow(['hello', 42.5, true, new Date(Date.UTC(2026, 10, 23)), { formula: 'B2*2', result: 85 }, { error: '#N/A' }]);
  ws.addRow(['  spaces  ', -1e-7, false, new Date(Date.UTC(1900, 0, 1)), { formula: 'CONCAT(A2,"!")', result: 'hello!' }, { error: '#DIV/0!' }]);
  ws.addRow(['lookup', 3, true, new Date(Date.UTC(2026, 0, 1, 18, 30)), { formula: 'XLOOKUP(42.5,B2:B3,A2:A3,"none")', result: 'hello' }, { formula: 'TEXTJOIN("-",TRUE,A2:A3)' }]);
  ws.getCell('D4').numFmt = 'yyyy-mm-dd hh:mm';
  for (const [col, width] of [['A', 12], ['B', 10], ['D', 18], ['E', 14], ['F', 18]] as const) ws.getColumn(col).width = width;
  return wb;
}

function styled(): Workbook {
  const wb = createWorkbook({ creator: 'excel-forge golden', title: 'Styled report' });
  const ws = wb.addWorksheet('Report', { tabColor: '#4472C4' });
  ws.mergeCells('A1:F1');
  ws.getCell('A1').value = 'Quarterly revenue';
  ws.getCell('A1').style = {
    font: { bold: true, size: 16, color: '#FFFFFF' },
    fill: { type: 'solid', color: '#1F4E79' },
    alignment: { horizontal: 'center', vertical: 'center' },
  };
  ws.getRow(1).height = 28;
  const header = ws.addRow(['Region', 'Q1', 'Q2', 'Q3', 'Q4', 'Total']);
  header.style = {
    font: { bold: true },
    fill: { type: 'pattern', pattern: 'lightGray', fgColor: '#D9E1F2', bgColor: '#FFFFFF' },
    border: { bottom: { style: 'medium', color: '#1F4E79' } },
    alignment: { horizontal: 'center' },
  };
  const regions = ['North', 'South', 'East', 'West'];
  regions.forEach((name, i) => {
    const r = i + 3;
    ws.addRow([name, 1000 + i * 120, 1100 + i * 90, 1200 + i * 60, 1300 + i * 30, { formula: `SUM(B${r}:E${r})` }]);
  });
  for (let r = 3; r <= 6; r++) {
    for (let c = 2; c <= 6; c++) ws.getCell(r, c).numFmt = '#,##0.00 [$€-x-euro2]';
  }
  ws.getCell('A7').value = { richText: [{ text: 'Total ', font: { bold: true } }, { text: '(all regions)', font: { italic: true, color: '#808080' } }] };
  for (let c = 2; c <= 6; c++) {
    const L = String.fromCharCode(64 + c);
    ws.getCell(7, c).value = { formula: `SUM(${L}3:${L}6)` };
    ws.getCell(7, c).style = { font: { bold: true }, numFmt: '#,##0.00', border: { top: { style: 'thin' }, bottom: { style: 'double' } } };
  }
  ws.getCell('H2').value = 'Gradient';
  ws.getCell('H2').fill = { type: 'gradient', degree: 90, stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: '#4472C4' }] };
  ws.getCell('H3').value = 'Rotated';
  ws.getCell('H3').alignment = { textRotation: 45 };
  ws.getCell('H4').value = 'Wrapped text that is long enough to wrap in the cell';
  ws.getCell('H4').alignment = { wrapText: true, vertical: 'top' };
  ws.getCell('H5').value = { text: 'Open example.com', hyperlink: 'https://example.com', tooltip: 'External link' };
  ws.getCell('H5').font = { color: '#0563C1', underline: true };
  ws.getCell('H6').value = { text: 'Go to Data!A1', hyperlink: "#'Data sheet'!A1" };
  ws.getColumn('A').width = 18;
  ws.getColumn('H').width = 28;
  ws.freeze({ rows: 2, cols: 1 });
  ws.autoFilter = 'A2:F6';

  const data = wb.addWorksheet('Data sheet');
  data.addRow(['Status', 'Score', 'Joined']);
  data.addRow(['Active', 7, new Date(Date.UTC(2026, 0, 15))]);
  addDataValidation(data, 'A2:A100', { type: 'list', values: ['Active', 'Paused'], allowBlank: true, prompt: { title: 'Status', message: 'Pick one' } });
  addDataValidation(data, 'B2:B100', { type: 'whole', operator: 'between', formula1: 0, formula2: 10, error: { title: 'Score', message: '0–10 only' } });
  data.getRow(5).outlineLevel = 1;
  data.getRow(6).outlineLevel = 1;
  data.getColumn('D').hidden = true;
  wb.addDefinedName('Scores', "'Data sheet'!$B$2:$B$100");
  wb.addWorksheet('Hidden', { state: 'hidden' }).getCell('A1').value = 'secret';
  return wb;
}

function large(): Workbook {
  const wb = createWorkbook();
  const ws = wb.addWorksheet('Large');
  ws.addRow(['id', 'name', 'amount', 'date']).style = { font: { bold: true } };
  for (let i = 1; i <= 20_000; i++) ws.addRow([i, `row ${i}`, i * 1.25, new Date(Date.UTC(2026, 0, 1 + (i % 365)))]);
  return wb;
}

describe('golden files', () => {
  it.each([
    ['basic', basic],
    ['styled', styled],
    ['large', large],
  ] as const)('%s.xlsx writes and reads back', async (name, build) => {
    const bytes = await writeXlsx(build(), { now: new Date(Date.UTC(2026, 10, 23)) });
    mkdirSync(outDir, { recursive: true });
    writeFileSync(`${outDir}${name}.xlsx`, bytes);
    const back = await readXlsx(bytes);
    expect(back.worksheets.length).toBeGreaterThan(0);
  });
});
