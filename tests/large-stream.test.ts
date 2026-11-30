import { describe, expect, it } from 'vitest';
import { LimitExceededError, createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { readRows } from 'excel-forge/rows';
import { streamRows } from 'excel-forge/streaming';
import { readPlainSharedStrings, streamSharedStringsXml, streamSheetXml } from '../src/lib/reader/xml-stream';
import { scanSheetData } from '../src/lib/reader/sheet-data-fast';
import { SAFE_LIMITS } from '../src/lib/zip/limits';

const enc = new TextEncoder();

/** Split text into tiny byte chunks (also splits multi-byte UTF-8 sequences). */
async function* chunked(text: string, size: number): AsyncGenerator<Uint8Array> {
  const bytes = enc.encode(text);
  for (let i = 0; i < bytes.length; i += size) yield bytes.subarray(i, i + size);
}

function sheetXml(prefix: string, rows: string): string {
  const p = prefix ? `${prefix}:` : '';
  const ns = prefix ? ` xmlns:${prefix}="http://schemas.openxmlformats.org/spreadsheetml/2006/main"` : ' xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  return `<?xml version="1.0"?>\n<${p}worksheet${ns}><${p}cols><${p}col min="1" max="1" width="20"/></${p}cols>` +
    `<${p}sheetData>${rows}</${p}sheetData><${p}mergeCells count="1"><${p}mergeCell ref="A1:B1"/></${p}mergeCells></${p}worksheet>`;
}

async function collectRows(xml: string, chunk: number, batch: number): Promise<{ cells: string[]; rest: string; head: string }> {
  const cells: string[] = [];
  let head = '';
  const res = await streamSheetXml(chunked(xml, chunk), {
    head: (h) => { head = h; },
    rows: (src, to, prefix) =>
      scanSheetData(src, 0, to, { row: (r) => cells.push(`R${r ?? '?'}`), cell: (r, _s, _t, v) => cells.push(`${r ?? '?'}=${v ?? ''}`) }, Infinity, prefix),
  }, batch);
  return { cells, rest: res.rest, head };
}

describe('streaming sheet XML (block boundaries)', () => {
  const rows = Array.from({ length: 300 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c><c r="B${i + 1}" t="str"><v>é€${i}</v></c></row>`).join('') +
    '<row r="301"/><row r="302" ht="20" customHeight="1"/><row r="303"><c r="A303"><v>end</v></c></row>';

  for (const prefix of ['', 'x']) {
    it(`gives identical results for every chunk/batch size (prefix "${prefix}")`, async () => {
      const xml = sheetXml(prefix, prefix ? rows.replace(/<(\/?)(row|c|v)/g, `<$1${prefix}:$2`) : rows);
      const ref = await collectRows(xml, 1 << 20, 1 << 30);
      expect(ref.cells.length).toBe(300 * 3 + 4);
      expect(ref.rest).toContain('mergeCell');
      for (const [chunk, batch] of [[1, 1], [7, 13], [64, 100], [1000, 50]] as const) {
        const got = await collectRows(xml, chunk, batch);
        expect(got.cells).toEqual(ref.cells);
        expect(got.rest).toBe(ref.rest);
        expect(got.head).toBe(ref.head);
      }
    });
  }

  it('handles a self-closing or missing sheetData', async () => {
    const empty = await collectRows(sheetXml('', '').replace('<sheetData></sheetData>', '<sheetData/>'), 5, 3);
    expect(empty.cells).toEqual([]);
    expect(empty.rest).toContain('mergeCells');
    const none = await streamSheetXml(chunked('<worksheet><cols/></worksheet>', 4), { head: () => undefined, rows: () => undefined }, 2);
    expect(none.found).toBe(false);
    expect(none.rest).toBe('<worksheet><cols/></worksheet>');
  });
});

describe('streaming shared strings', () => {
  const items = ['<si><t>plain</t></si>', '<si/>', '<si><r><t>ri</t></r><r><rPr><b/></rPr><t>ch</t></r></si>', '<si><t>ph</t><rPh sb="0" eb="1"><t>X</t></rPh></si>', '<si><t xml:space="preserve"> é€ &amp; &lt;si&gt; </t></si>'];
  const xml = `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="10">${items.join('')}${items.join('')}<si/></sst>`;

  it('splits only on complete items, at any chunk/batch size', async () => {
    const expected = ['plain', '', 'rich', 'ph', ' é€ & <si> '];
    const want = [...expected, ...expected, ''];
    for (const [chunk, batch] of [[1, 1], [3, 17], [1 << 16, 1 << 20]] as const) {
      const frags: string[] = [];
      await streamSharedStringsXml(chunked(xml, chunk), (x) => frags.push(x), batch);
      expect(frags.every((f) => f.startsWith('<sst>') && f.endsWith('</sst>'))).toBe(true);
      const all = await readPlainSharedStrings(chunked(xml, chunk), SAFE_LIMITS);
      expect(all).toEqual(want);
    }
  });

  it('supports prefixed elements', async () => {
    const px = '<x:sst xmlns:x="ns"><x:si><x:t>a</x:t></x:si><x:si><x:t>b</x:t></x:si></x:sst>';
    expect(await readPlainSharedStrings(chunked(px, 2), SAFE_LIMITS)).toEqual(['a', 'b']);
  });
});

describe('large files: no default limits, opt-in limits', () => {
  it('reads a sheet whose XML spans many blocks, identically through all three readers', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('Big');
    const n = 60_000;
    for (let r = 1; r <= n; r++) {
      ws.getCell(r, 1).value = r;
      ws.getCell(r, 2).value = `name ${r % 997} é`;
      ws.getCell(r, 3).value = r % 3 === 0;
    }
    ws.mergeCells('E1:F1');
    ws.getCell(1, 7).value = { text: 'link', hyperlink: 'https://example.com' };
    const bytes = await writeXlsx(wb);

    const back = await readXlsx(bytes);
    const s = back.getWorksheet('Big');
    expect(s?.rowCount).toBe(n);
    expect(s?.getCell(n, 1).value).toBe(n);
    expect(s?.getCell(12345, 2).value).toBe(`name ${12345 % 997} é`);
    expect(s?.getCell(9, 3).value).toBe(true);
    expect(s?.getCell(1, 7).value).toEqual({ text: 'link', hyperlink: 'https://example.com' });

    const [rows] = await readRows(bytes);
    expect(rows?.rows.length).toBe(n);
    expect(rows?.rows[n - 1]?.[0]).toBe(n);

    let count = 0;
    let last: unknown;
    for await (const row of streamRows(bytes)) {
      count++;
      last = row.values[1];
    }
    expect(count).toBe(n);
    expect(last).toBe(`name ${n % 997} é`);
  });

  it('applies limits only when the caller sets them', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    for (let r = 1; r <= 5000; r++) ws.getCell(r, 1).value = r;
    const file = await writeXlsx(wb);
    await expect(readXlsx(file)).resolves.toBeTruthy();
    await expect(readXlsx(file, { limits: { maxEntryBytes: 1000 } })).rejects.toBeInstanceOf(LimitExceededError);
    await expect(readRows(file, { limits: { maxEntryBytes: 1000 } })).rejects.toBeInstanceOf(LimitExceededError);
  });
});
