import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { assembleZip, compressEntry, writeZip } from '../src/lib/zip/writer';
import { openZip } from '../src/lib/zip/reader';
import { DEFAULT_LIMITS } from '../src/lib/zip/limits';

const enc = new TextEncoder();

describe('ZIP64', () => {
  it('writes and reads more than 65,535 entries', async () => {
    const entries = Array.from({ length: 70_000 }, (_, i) => ({ name: `d/${i}.txt`, data: enc.encode(String(i)) }));
    const bytes = await writeZip(entries, { compression: 'store' });
    const v = new DataView(bytes.buffer, bytes.byteOffset);
    expect(v.getUint16(bytes.length - 22 + 10, true)).toBe(0xffff); // EOCD count points to ZIP64
    const zip = await openZip(bytes, DEFAULT_LIMITS);
    expect(zip.names.length).toBe(70_000);
    expect(new TextDecoder().decode(await zip.read('d/69999.txt'))).toBe('69999');
  });

  it('forced ZIP64 records (extra fields + 64-bit end records) round-trip', async () => {
    const p = await compressEntry('a.xml', enc.encode('<x>' + 'y'.repeat(1000) + '</x>'));
    const bytes = assembleZip([p], { zip64: true });
    const zip = await openZip(bytes, DEFAULT_LIMITS);
    expect(new TextDecoder().decode(await zip.read('a.xml'))).toContain('yyyy');
  });

  it('an XLSX written with zip64: true still reads back', async () => {
    const wb = createWorkbook();
    wb.addWorksheet('S').addRow(['zip64', 1]);
    const back = await readXlsx(await writeXlsx(wb, { zip64: true }));
    expect(back.getWorksheet('S')?.getRow(1).values).toEqual(['zip64', 1]);
  });
});
