import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { chartsReader, getCharts } from 'excel-forge/charts';
import { getNotes, notesReader } from 'excel-forge/comments';

// Saved by Microsoft Excel as "Strict Open XML Spreadsheet" (purl.oclc.org namespaces everywhere).
const strict = new Uint8Array(readFileSync(new URL('./fixtures/strict.xlsx', import.meta.url)));

describe('ISO 29500 Strict input', () => {
  it('reads values, dates, formulas, merges, notes and charts from a Strict file', async () => {
    const wb = await readXlsx(strict, { features: [chartsReader, notesReader] });
    const ws = wb.getWorksheet('Data')!;
    expect(ws.getCell('A2').value).toBe('M1');
    expect(ws.getCell('B2').value).toBe(1000);
    expect(ws.getCell('J1').value).toBe('strict text');
    expect(ws.getCell('K1').value).toEqual(new Date(Date.UTC(2023, 2, 15)));
    expect(ws.getCell('L1').value).toMatchObject({ formula: 'SUM(B2:B13)' });
    expect(ws.getCell('M1').value).toBe(true);
    expect(ws.merges.map(String)).toContain('N1:O1');
    expect(getNotes(ws).map((n) => n.address)).toContain('J1');
    expect(getCharts(ws).map((c) => c.type)).toEqual(['column', 'radar', 'radar', 'bubble', 'stock', 'stock']);
    // and it converts to a Transitional file
    const out = await readXlsx(await writeXlsx(wb));
    expect(out.getWorksheet('Data')!.getCell('J1').value).toBe('strict text');
  });
});
