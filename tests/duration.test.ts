import { describe, expect, it } from 'vitest';
import { Workbook, getDuration, setDuration } from 'our-excel';
import { readXlsx } from 'our-excel/reader';
import { writeXlsx } from 'our-excel/writer';
import { formatValue } from 'our-excel/number-format';

describe('durations', () => {
  it('stores elapsed time with [h]:mm:ss and reads it back as milliseconds', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('T');
    setDuration(ws.getCell('A1'), 30 * 3_600_000 + 15 * 60_000 + 5_000); // 30:15:05
    setDuration(ws.getCell('A2'), 90_000, '[mm]:ss');
    expect(formatValue(ws.getCell('A1').value as number, '[h]:mm:ss')).toBe('30:15:05');
    const back = (await readXlsx(await writeXlsx(wb))).getWorksheet('T')!;
    expect(getDuration(back.getCell('A1'))).toBe(108_905_000);
    expect(getDuration(back.getCell('A2'))).toBe(90_000);
    expect(back.getCell('A2').style.numFmt).toBe('[mm]:ss');
    back.getCell('B1').value = 'x';
    expect(getDuration(back.getCell('B1'))).toBeUndefined();
  });
});
