import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addSparklines, getSparklines, sparklinesReader } from 'excel-forge/sparklines';
import { partText } from './helpers';

describe('sparklines', () => {
  it('writes an x14 sparkline group at the end of the worksheet and reads it back', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('Trend data');
    for (let r = 1; r <= 3; r++) ws.addRow([`Item ${r}`, ...Array.from({ length: 12 }, (_, i) => Math.round(Math.sin(i + r) * 50 + 60))]);
    addSparklines(ws, { dataRange: 'B1:M3', locationRange: 'N1:N3', markers: true, high: true, color: '#1F4E79' });
    addSparklines(ws, { type: 'column', sparklines: [{ data: 'B1:M1', location: 'O1' }], negative: true });
    const bytes = await writeXlsx(wb);
    const xml = await partText(bytes, 'xl/worksheets/sheet1.xml');
    expect(xml).toMatch(/<extLst><ext uri="\{05C60535-1F16-4fd2-B633-F4F36F0B64E0\}" xmlns:x14=".*"><x14:sparklineGroups/);
    expect(xml).toContain("<x14:sparkline><xm:f>'Trend data'!B2:M2</xm:f><xm:sqref>N2</xm:sqref></x14:sparkline>");
    expect(xml).toContain('<x14:sparklineGroup type="column" displayEmptyCellsAs="gap" negative="1">');
    expect(xml.endsWith('</extLst></worksheet>')).toBe(true);
    const back = getSparklines((await readXlsx(bytes, { features: [sparklinesReader] })).getWorksheet('Trend data')!);
    expect(back.map((g) => [g.type, g.sparklines.length])).toEqual([['line', 3], ['column', 1]]);
    expect(back[0]).toMatchObject({ markers: true, high: true, color: '#1F4E79' });
  });

  it('validates ranges', () => {
    const ws = createWorkbook().addWorksheet('S');
    expect(() => addSparklines(ws, { dataRange: 'B1:M3', locationRange: 'N1:N2' })).toThrow(/locationRange/);
    expect(() => addSparklines(ws, {})).toThrow();
  });
});
