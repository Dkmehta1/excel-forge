/**
 * Read-back compatibility with ExcelJS (dev dependency only): our files must load in ExcelJS
 * with the same values, and files written by ExcelJS must load in our reader.
 */
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addDataValidation } from 'excel-forge/validation';

describe('compatibility with ExcelJS', () => {
  it('ExcelJS reads our file', async () => {
    const wb = createWorkbook({ creator: 'compat' });
    const ws = wb.addWorksheet('Data');
    ws.addRow(['Name', 'Amount', 'When', 'Ok']).style = { font: { bold: true } };
    ws.addRow(['Ada', 12.5, new Date(Date.UTC(2026, 10, 23)), true]);
    ws.addRow(['Bob', { formula: 'B2*2', result: 25 }, new Date(Date.UTC(2026, 0, 1)), false]);
    ws.getCell('E1').value = { text: 'link', hyperlink: 'https://example.com' };
    ws.mergeCells('F1:G2');
    ws.freeze({ rows: 1 });
    addDataValidation(ws, 'D2:D10', { type: 'list', values: ['TRUE', 'FALSE'] });

    const ej = new ExcelJS.Workbook();
    await ej.xlsx.load((await writeXlsx(wb)).buffer as ArrayBuffer);
    const s = ej.getWorksheet('Data');
    if (!s) throw new Error('missing sheet');
    expect(s.getCell('A1').value).toBe('Name');
    expect(s.getCell('A1').font?.bold).toBe(true);
    expect(s.getCell('B2').value).toBe(12.5);
    expect((s.getCell('C2').value as Date).toISOString()).toBe('2026-11-23T00:00:00.000Z');
    expect(s.getCell('D2').value).toBe(true);
    expect(s.getCell('B3').value).toMatchObject({ formula: 'B2*2', result: 25 });
    expect(s.getCell('E1').value).toMatchObject({ text: 'link', hyperlink: 'https://example.com' });
    expect(s.getCell('G2').isMerged).toBe(true);
    expect(s.views[0]).toMatchObject({ state: 'frozen', ySplit: 1 });
    expect(s.getCell('D5').dataValidation).toMatchObject({ type: 'list', formulae: ['"TRUE,FALSE"'] });
  });

  it('our reader loads an ExcelJS file', async () => {
    const ej = new ExcelJS.Workbook();
    ej.creator = 'exceljs';
    const s = ej.addWorksheet('From ExcelJS');
    s.addRow(['Title', 'Value']);
    s.addRow(['pi', 3.14159]);
    s.addRow(['date', new Date(Date.UTC(2026, 1, 3))]);
    s.getCell('B3').numFmt = 'yyyy-mm-dd';
    s.getCell('A1').font = { bold: true, color: { argb: 'FFFF0000' } };
    s.getCell('C1').value = { formula: 'B2*2', result: 6.28318 };
    s.mergeCells('D1:E2');
    s.getCell('A5').value = { richText: [{ text: 'rich ', font: { italic: true } }, { text: 'text' }] };
    const bytes = new Uint8Array(await ej.xlsx.writeBuffer());

    const wb = await readXlsx(bytes);
    const ws = wb.getWorksheet('From ExcelJS');
    if (!ws) throw new Error('missing sheet');
    expect(ws.getCell('A1').value).toBe('Title');
    expect(ws.getCell('A1').font).toMatchObject({ bold: true, color: '#FFFF0000' });
    expect(ws.getCell('B2').value).toBe(3.14159);
    expect(ws.getCell('B3').value).toEqual(new Date(Date.UTC(2026, 1, 3)));
    expect(ws.getCell('C1').value).toEqual({ formula: 'B2*2', result: 6.28318 });
    expect(ws.merges).toEqual(['D1:E2']);
    expect(ws.getCell('A5').text).toBe('rich text');
    expect(wb.properties.creator).toBe('exceljs');
  });
});
