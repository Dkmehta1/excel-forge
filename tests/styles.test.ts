import { describe, expect, it } from 'vitest';
import { createWorkbook, isDateFormat } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { partText } from './helpers';

describe('styles', () => {
  it('RT-STYLE-DEDUP: 100k styled cells with 10 distinct styles → 11 xfs', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    const colors = ['#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#00FFFF', '#FF00FF', '#000000', '#888888', '#123456', '#ABCDEF'];
    for (let r = 1; r <= 10_000; r++) {
      for (let c = 1; c <= 10; c++) {
        const cell = ws.getCell(r, c);
        cell.value = r * c;
        // A fresh object every time: dedup must work on content, not identity.
        cell.style = { font: { bold: true, color: colors[c - 1] as string } };
      }
    }
    expect(wb.styles.size).toBe(11);
    const xml = await partText(await writeXlsx(wb), 'xl/styles.xml');
    expect(xml).toContain('<cellXfs count="11">');
  });

  it('RT-STYLE-ALIAS: changing one cell never changes another', () => {
    const ws = createWorkbook().addWorksheet('S');
    const shared = { font: { bold: true } };
    ws.getCell('A1').style = shared;
    ws.getCell('A2').style = shared;
    ws.getCell('A1').fill = { type: 'solid', color: '#FF0000' };
    expect(ws.getCell('A2').fill).toBeUndefined();
    expect(ws.getCell('A2').font?.bold).toBe(true);
    expect(Object.isFrozen(ws.getCell('A1').style)).toBe(true);
    expect(() => {
      (ws.getCell('A1').style as { numFmt?: string }).numFmt = '0';
    }).toThrow(TypeError);
  });

  it('column style merges into existing cells (keeps header bold)', () => {
    const ws = createWorkbook().addWorksheet('S');
    ws.addRow(['Name', 'Joined']).style = { font: { bold: true } };
    ws.addRow(['Ada', new Date(Date.UTC(2026, 0, 1))]);
    ws.getColumn(2).style = { numFmt: 'dd/mm/yyyy' };
    expect(ws.getCell('B1').font?.bold).toBe(true);
    expect(ws.getCell('B1').numFmt).toBe('dd/mm/yyyy');
    expect(ws.getCell('B2').numFmt).toBe('dd/mm/yyyy');
    ws.getCell('B3').value = new Date();
    expect(ws.getCell('B3').numFmt).toBe('dd/mm/yyyy'); // new cells pick up the column default
  });

  it('RT-NUMFMT-BUILTIN: built-in formats use reserved ids, custom start at 164', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.getCell('A1').numFmt = '0';
    ws.getCell('A2').value = 1;
    ws.getCell('A2').numFmt = '0.00%';
    ws.getCell('A3').value = 1;
    ws.getCell('A3').numFmt = '#,##0.000 "kg"';
    const xml = await partText(await writeXlsx(wb), 'xl/styles.xml');
    expect(xml).toContain('<xf numFmtId="1" ');
    expect(xml).toContain('<xf numFmtId="10" ');
    expect(xml).toContain('<numFmt numFmtId="164" formatCode="#,##0.000 &quot;kg&quot;"/>');
  });

  it('RT-TYPE-DETECT: date format detection ignores quoted text and colors', () => {
    for (const f of ['yyyy-mm-dd', 'd/m/yy', 'h:mm', '[h]:mm:ss', 'mmm yyyy', '[$-409]d-mmm-yy']) expect(isDateFormat(f), f).toBe(true);
    for (const f of ['General', '0.00', '#,##0', '"days" 0', '[Red]0.00', '0.00E+00', '@', '0 "ms"', '\\d0']) {
      expect(isDateFormat(f), f).toBe(false);
    }
  });
});
