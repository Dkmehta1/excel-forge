/** RT-PERF-100K / RT-STACK: large workbooks complete without stack overflow. Timings are logged. */
import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';

describe('large workbooks', () => {
  it('writes and reads 100k rows × 10 columns', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('Data');
    const t0 = performance.now();
    for (let i = 1; i <= 100_000; i++) {
      ws.addRow([i, `name ${i}`, i % 2 === 0, i * 1.5, `cat${i % 10}`, i, `x${i}`, i / 3, i % 7 === 0, 'const']);
    }
    const t1 = performance.now();
    const bytes = await writeXlsx(wb);
    const t2 = performance.now();
    const back = await readXlsx(bytes);
    const t3 = performance.now();
    console.log(
      `[perf] build ${(t1 - t0).toFixed(0)} ms · write ${(t2 - t1).toFixed(0)} ms · read ${(t3 - t2).toFixed(0)} ms · ` +
        `${(bytes.length / 1024).toFixed(0)} KB`,
    );
    const sheet = back.getWorksheet('Data');
    expect(sheet?.rowCount).toBe(100_000);
    expect(sheet?.getCell('B100000').value).toBe('name 100000');
    expect(sheet?.getCell('H99999').value).toBeCloseTo(33333, 6);
  }, 120_000);
});
