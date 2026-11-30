import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { InvalidSheetNameError, InvalidValueError, createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { readRows, writeRows } from 'excel-forge/rows';
import { partText } from './helpers';

const d = (y: number, m: number, day: number): Date => new Date(Date.UTC(y, m - 1, day));

describe('excel-forge/rows', () => {
  it('writes plain rows and reads them back', async () => {
    const rows = [
      ['Name', 'Joined', 'Spend', 'Active', 'Formula', 'Error'],
      ['Ada', d(2026, 1, 5), 1520.5, true, { formula: 'C2*2', result: 3041 }, { error: '#N/A' as const }],
      ['Grace', d(2025, 12, 31), -3, false, { formula: '=UPPER(A3)', result: 'GRACE' }, null],
      [],
      ['  padded  ', null, 0, null, null, 'x\u0001y'],
    ];
    const bytes = await writeRows(rows);
    const [sheet] = await readRows(bytes);
    expect(sheet?.name).toBe('Sheet1');
    expect(sheet?.rows).toEqual([
      ['Name', 'Joined', 'Spend', 'Active', 'Formula', 'Error'],
      ['Ada', d(2026, 1, 5), 1520.5, true, 3041, { error: '#N/A' }],
      ['Grace', d(2025, 12, 31), -3, false, 'GRACE'],
      [],
      ['  padded  ', null, 0, null, null, 'x\u0001y'],
    ]);
  });

  it('supports sheets with header, widths, formats and the full reader understands them', async () => {
    const bytes = await writeRows([
      { name: 'Orders', header: true, widths: [12, 30, 14], formats: [undefined, undefined, '#,##0.00'], rows: [['Id', 'Product', 'Amount'], [1, 'Desk', 529], [2, 'Chair', 349.99]] },
      { name: 'Notes', rows: [['hello']] },
    ]);
    const wb = await readXlsx(bytes);
    const ws = wb.getWorksheet('Orders');
    expect(wb.worksheets.map((s) => s.name)).toEqual(['Orders', 'Notes']);
    expect(ws?.frozen).toEqual({ rows: 1, cols: 0 });
    expect(ws?.autoFilter).toBe('A1:C3');
    expect(ws?.getCell('A1').font?.bold).toBe(true);
    expect(ws?.getCell('C2').numFmt).toBe('#,##0.00');
    expect(ws?.getColumn('B').width).toBe(30);
    expect((await readRows(bytes, { sheet: 'Notes' })).map((s) => s.name)).toEqual(['Notes']);
    expect((await readRows(bytes, { sheet: 0 }))[0]?.rows[2]).toEqual([2, 'Chair', 349.99]);
  });

  it('adds _xlfn prefixes and writes a styles part with deduplicated formats', async () => {
    const bytes = await writeRows([{ rows: [[{ formula: 'XLOOKUP(1,A:A,B:B)' }, d(2026, 1, 1), d(2026, 1, 2)]] }]);
    expect(await partText(bytes, 'xl/worksheets/sheet1.xml')).toContain('<f>_xlfn.XLOOKUP(1,A:A,B:B)</f>');
    expect(await partText(bytes, 'xl/styles.xml')).toContain('<cellXfs count="2">');
  });

  it('validates input', async () => {
    await expect(writeRows([[NaN]])).rejects.toBeInstanceOf(InvalidValueError);
    await expect(writeRows([{ name: 'a/b', rows: [] }])).rejects.toBeInstanceOf(InvalidSheetNameError);
    await expect(writeRows([{ name: 'A', rows: [] }, { name: 'a', rows: [] }])).rejects.toBeInstanceOf(InvalidSheetNameError);
    // An empty row list is one empty sheet.
    expect((await readRows(await writeRows([])))[0]?.rows).toEqual([]);
  });

  it('ExcelJS reads writeRows output; readRows reads ExcelJS output', async () => {
    const bytes = await writeRows([{ name: 'Data', header: true, rows: [['a', 'b'], [1, d(2026, 3, 4)]] }]);
    const ej = new ExcelJS.Workbook();
    await ej.xlsx.load(bytes.buffer as ArrayBuffer);
    expect(ej.getWorksheet('Data')?.getCell('A2').value).toBe(1);
    expect((ej.getWorksheet('Data')?.getCell('B2').value as Date).toISOString()).toBe('2026-03-04T00:00:00.000Z');

    const src = new ExcelJS.Workbook();
    const s = src.addWorksheet('From ExcelJS');
    s.addRow(['x', 3.5, true]);
    s.addRow([{ richText: [{ text: 'rich ' }, { text: 'text', font: { bold: true } }] }, new Date(Date.UTC(2026, 0, 2))]);
    s.getCell('B2').numFmt = 'yyyy-mm-dd';
    const back = await readRows(new Uint8Array(await src.xlsx.writeBuffer()));
    expect(back[0]?.rows).toEqual([['x', 3.5, true], ['rich text', new Date(Date.UTC(2026, 0, 2))]]);
  });

  it('readRows matches the full reader on a styled workbook with hidden sheets', async () => {
    const wb = createWorkbook();
    const a = wb.addWorksheet('A');
    a.addRow(['t', 1, new Date(Date.UTC(2026, 5, 1)), { richText: [{ text: 'r' }, { text: 's' }] }]);
    a.getCell('A1').style = { font: { bold: true }, fill: { type: 'solid', color: '#FF0000' } };
    wb.addWorksheet('Hidden', { state: 'hidden' }).getCell('B2').value = 'h';
    const res = await readRows(await writeXlsx(wb, { sharedStrings: false }));
    expect(res.map((r) => [r.name, r.state])).toEqual([['A', 'visible'], ['Hidden', 'hidden']]);
    expect(res[0]?.rows[0]).toEqual(['t', 1, new Date(Date.UTC(2026, 5, 1)), 'rs']);
    expect(res[1]?.rows).toEqual([[], [null, 'h']]);
  });
});
