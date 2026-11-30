import { describe, expect, it } from 'vitest';
import { readXlsx } from 'excel-forge/reader';
import { readRows, writeRows } from 'excel-forge/rows';
import { createStreamingWriter, streamRows } from 'excel-forge/streaming';

const d = (i: number): Date => new Date(Date.UTC(2026, 0, 1 + (i % 365)));

describe('streaming writer', () => {
  it('writes multiple sheets to a callback sink and the result reads back', async () => {
    const chunks: Uint8Array[] = [];
    const w = createStreamingWriter({ sink: (c) => void chunks.push(c.slice()) });
    const a = w.addWorksheet('Orders', { header: true, widths: [10, 20], formats: [undefined, undefined, '#,##0.00'] });
    await a.addRow(['Id', 'Name', 'Amount', 'Date', 'Paid', 'Formula']);
    for (let i = 1; i <= 5000; i++) await a.addRow([i, `name ${i}`, i * 1.5, d(i), i % 2 === 0, { formula: `C${i + 1}*2`, result: i * 3 }]);
    const b = w.addWorksheet('Notes');
    await b.addRow(['done', { error: '#N/A' }]);
    expect(await w.finalize()).toBeUndefined();
    const total = chunks.reduce((n, c) => n + c.length, 0);
    expect(w.bytesWritten).toBe(total);
    const file = new Uint8Array(total);
    let o = 0;
    for (const c of chunks) {
      file.set(c, o);
      o += c.length;
    }
    const wb = await readXlsx(file);
    const s = wb.getWorksheet('Orders')!;
    expect(wb.worksheets.map((x) => x.name)).toEqual(['Orders', 'Notes']);
    expect(s.rowCount).toBe(5001);
    expect(s.getRow(5001).values).toEqual([5000, 'name 5000', 7500, d(5000), true, { formula: 'C5001*2', result: 15000 }]);
    expect(s.getCell('A1').font?.bold).toBe(true);
    expect(s.frozen).toEqual({ rows: 1, cols: 0 });
    expect(s.autoFilter).toBe('A1:F5001');
    expect(wb.getWorksheet('Notes')!.getRow(1).values).toEqual(['done', { error: '#N/A' }]);
  });

  it('supports WritableStream sinks, shared strings, store mode and returning bytes', async () => {
    const parts: Uint8Array[] = [];
    const stream = new WritableStream<Uint8Array>({ write: (c) => void parts.push(c) });
    const w = createStreamingWriter({ sink: stream, sharedStrings: true });
    await w.addRow(['a', 'a', 'b']);
    await w.finalize();
    const file = new Uint8Array(parts.reduce((n, c) => n + c.length, 0));
    let o = 0;
    for (const c of parts) {
      file.set(c, o);
      o += c.length;
    }
    expect((await readRows(file))[0]?.rows).toEqual([['a', 'a', 'b']]);

    const w2 = createStreamingWriter({ compression: 'store' });
    w2.addWorksheet('S');
    await w2.addRow([1, 'x']);
    const bytes = await w2.finalize();
    expect((await readRows(bytes!))[0]?.rows).toEqual([[1, 'x']]);
  });

  it('rejects invalid input and misuse', async () => {
    const w = createStreamingWriter();
    w.addWorksheet('S');
    await expect(w.addRow([NaN])).rejects.toThrow(/NaN/);
    expect(() => w.addWorksheet('s')).toThrow(/duplicate/);
    await w.finalize();
    await expect(w.finalize()).rejects.toThrow(/finalized/);
  });
});

describe('streamRows', () => {
  it('yields rows of large sheets incrementally, matching readRows', async () => {
    const rows = [['id', 'name', 'when'], ...Array.from({ length: 30_000 }, (_, i) => [i + 1, `row ${i + 1} — ünïcödé`, d(i)])];
    const bytes = await writeRows([{ name: 'Big', rows }, { name: 'Other', rows: [['x']] }]);
    let count = 0;
    let last: unknown;
    for await (const r of streamRows(bytes, { sheet: 'Big' })) {
      count++;
      last = r;
    }
    expect(count).toBe(30_001);
    expect(last).toEqual({ row: 30_001, values: [30_000, 'row 30000 — ünïcödé', d(29_999)] });
    const first: unknown[] = [];
    for await (const r of streamRows(bytes, { sheet: 1 })) first.push(r);
    expect(first).toEqual([{ row: 1, values: ['x'] }]);
  });

  it('reads inline strings and gaps from the streaming writer', async () => {
    const w = createStreamingWriter();
    await w.addRow(['a', null, 'c']);
    await w.addRow([]);
    await w.addRow([1]);
    const bytes = (await w.finalize())!;
    const out: unknown[] = [];
    for await (const r of streamRows(bytes)) out.push(r);
    expect(out).toEqual([{ row: 1, values: ['a', null, 'c'] }, { row: 2, values: [] }, { row: 3, values: [1] }]);
  });
});
