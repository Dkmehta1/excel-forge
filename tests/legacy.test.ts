import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
  excelFormulaToOds, odsFormulaToExcel, readOds, readSpreadsheet, readXls, readXlsb, sniffSpreadsheet, writeOds,
} from 'excel-forge/legacy';
import { EncryptedWorkbookError, InvalidFileError, LimitExceededError, Workbook, isFormula } from 'excel-forge';
import type { CellValue } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { writeCfb } from '../src/lib/cfb/index';
import { writeZip } from '../src/lib/zip/writer';

const fixture = (ext: string): Uint8Array =>
  new Uint8Array(readFileSync(new URL(`./fixtures/legacy-source.${ext}`, import.meta.url)));
const enc = (s: string): Uint8Array => new TextEncoder().encode(s);

function norm(v: CellValue): unknown {
  if (isFormula(v)) return norm(v.result ?? null);
  return v instanceof Date ? v.toISOString() : v;
}

/** Comparable view of a workbook: sheets, states, merges and cell values (formulas → cached result). */
function snapshot(wb: Workbook): unknown {
  return wb.worksheets.map((ws) => {
    const cells: Record<string, unknown> = {};
    for (const row of ws.rows()) row.values.forEach((v, i) => v !== null && (cells[`${row.number}:${i + 1}`] = norm(v)));
    return { name: ws.name, state: ws.state, merges: ws.merges, cells };
  });
}

function formulas(wb: Workbook): Record<string, string> {
  const out: Record<string, string> = {};
  for (const ws of wb.worksheets) for (const row of ws.rows()) row.values.forEach((v, i) => isFormula(v) && (out[`${ws.name}!${row.number}:${i + 1}`] = v.formula));
  return out;
}

describe('legacy readers agree with readXlsx on the same Excel-made workbook', async () => {
  const reference = await readXlsx(fixture('xlsx'));
  const expected = snapshot(reference);

  it.each([['xls', readXls], ['xlsb', readXlsb], ['ods', readOds]] as const)('%s', async (ext, read) => {
    const wb = await read(fixture(ext));
    expect(snapshot(wb)).toEqual(expected);
    const data = wb.getWorksheet('Data')!;
    expect(data.getCell('B1').value).toBe('Ünïcödé — 日本語 😀');
    expect(data.getCell('A4').value).toEqual({ error: '#N/A' });
    expect(data.getCell('A5').value).toEqual(new Date(Date.UTC(2024, 2, 15)));
    expect(data.getCell('B5').value).toEqual(new Date(Date.UTC(2024, 2, 15, 13, 45, 30)));
    expect(data.getCell('B5').numFmt?.replace(/\\/g, '')).toBe('yyyy-mm-dd hh:mm:ss');
    expect(data.getCell('A1').font?.bold).toBe(true);
    expect(data.getColumn(2).width).toBeGreaterThan(29);
    expect(data.getColumn(2).width).toBeLessThan(32);
    expect(wb.getWorksheet('Hidden')!.state).toBe('hidden');
    expect(wb.getWorksheet('Hidden')!.getCell('A2000').value).toBe('Item 2000 distinct text');
    expect(wb.activeSheet).toBe(0);
  });

  it('ods keeps formulas, converted to Excel syntax', async () => {
    expect(formulas(await readOds(fixture('ods')))).toEqual(formulas(reference));
  });

  it('readSpreadsheet sniffs and dispatches every format', async () => {
    for (const ext of ['xlsx', 'xls', 'xlsb', 'ods']) {
      expect(await sniffSpreadsheet(fixture(ext))).toBe(ext);
      expect(snapshot(await readSpreadsheet(fixture(ext)))).toEqual(expected);
    }
    expect(await sniffSpreadsheet(enc('hello'))).toBe('unknown');
    await expect(readSpreadsheet(enc('not a spreadsheet at all'))).rejects.toBeInstanceOf(InvalidFileError);
  });

  it('cellDates: false keeps serial numbers', async () => {
    const reads = [['xls', readXls], ['xlsb', readXlsb], ['ods', readOds]] as const;
    for (const [ext, read] of reads) {
      expect((await read(fixture(ext), { cellDates: false })).getWorksheet('Data')!.getCell('A5').value).toBe(45366);
    }
  });
});

function modelWorkbook(): Workbook {
  const wb = new Workbook({ title: 'Legacy test' });
  const ws = wb.addWorksheet('My Sheet');
  const a1 = ws.getCell('A1');
  a1.value = '  two leading spaces,\ttab and\nsecond   line';
  a1.font = { bold: true, italic: true, underline: true, color: '#FF0000' };
  a1.alignment = { wrapText: true, horizontal: 'center' };
  ws.getCell('B1').value = 1234.5;
  ws.getCell('B1').numFmt = '#,##0.00';
  ws.getCell('B1').fill = { type: 'solid', color: '#00FF00' };
  ws.getCell('C1').value = 0.25;
  ws.getCell('C1').numFmt = '0.00%';
  ws.getCell('D1').value = new Date(Date.UTC(2023, 11, 31, 23, 59, 58));
  ws.getCell('D1').numFmt = 'dd/mm/yyyy hh:mm';
  ws.getCell('E1').value = { text: 'link', hyperlink: 'https://example.com/?a=1&b=2' };
  ws.getCell('A2').value = { formula: "SUM('Other sheet'!A1:B2,B1)*2", result: 7 };
  ws.getCell('B2').value = { formula: 'IF(B1>0,"a,b;c",$C$1)', result: 'a,b;c' };
  ws.getCell('C2').value = { error: '#DIV/0!' };
  ws.getCell('D2').value = new Date(Date.UTC(2020, 1, 29));
  ws.getCell('A3').value = 'merged';
  ws.mergeCells('A3:C5');
  ws.getColumn(1).width = 20;
  ws.getColumn(3).hidden = true;
  ws.getRow(6).height = 30;
  ws.getCell('A6').value = 'tall row';
  const other = wb.addWorksheet('Other sheet', { state: 'hidden' });
  other.getCell('A1').value = 1;
  other.getCell('B2').value = true;
  return wb;
}

describe('writeOds', () => {
  it('round-trips the Excel workbook through ODS', async () => {
    const reference = await readXlsx(fixture('xlsx'));
    const out = await writeOds(reference);
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/legacy-roundtrip.ods', import.meta.url), out);
    const back = await readOds(out);
    expect(snapshot(back)).toEqual(snapshot(reference));
    expect(formulas(back)).toEqual(formulas(reference));
    const data = back.getWorksheet('Data')!;
    expect(data.getCell('A1').font?.bold).toBe(true);
    expect(data.getCell('B5').numFmt).toBe('yyyy-mm-dd hh:mm:ss');
    expect(data.getColumn(2).width).toBeCloseTo(reference.getWorksheet('Data')!.getColumn(2).width!, 1);
  });

  it('writes mimetype first and stored, plus manifest, content, styles and meta', async () => {
    const out = await writeOds(new Workbook());
    const view = new DataView(out.buffer, out.byteOffset, out.byteLength);
    expect(view.getUint32(0, true)).toBe(0x04034b50);
    expect(view.getUint16(8, true)).toBe(0); // method: stored
    expect(view.getUint16(28, true)).toBe(0); // no extra field
    expect(new TextDecoder().decode(out.subarray(30, 38))).toBe('mimetype');
    expect(new TextDecoder().decode(out.subarray(38, 38 + 46))).toBe('application/vnd.oasis.opendocument.spreadsheet');
    const text = new TextDecoder('latin1').decode(out);
    for (const part of ['META-INF/manifest.xml', 'content.xml', 'styles.xml', 'meta.xml']) expect(text).toContain(part);
    expect((await readOds(out)).worksheets.length).toBe(0);
  });

  it('round-trips values, styles, layout and formulas of a model workbook', async () => {
    const out = await writeOds(modelWorkbook());
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/legacy-model.ods', import.meta.url), out);
    const back = await readOds(out);
    const ws = back.getWorksheet('My Sheet')!;
    expect(ws.getCell('A1').value).toBe('  two leading spaces,\ttab and\nsecond   line');
    expect(ws.getCell('B1').value).toBe(1234.5);
    expect(ws.getCell('B1').numFmt).toBe('#,##0.00');
    expect(ws.getCell('C1').value).toBe(0.25);
    expect(ws.getCell('C1').numFmt).toBe('0.00%');
    expect(ws.getCell('D1').value).toEqual(new Date(Date.UTC(2023, 11, 31, 23, 59, 58)));
    expect(ws.getCell('D1').numFmt).toBe('dd/mm/yyyy hh:mm');
    expect(ws.getCell('D2').value).toEqual(new Date(Date.UTC(2020, 1, 29)));
    expect(ws.getCell('D2').numFmt).toBe('yyyy-mm-dd');
    expect(ws.getCell('E1').value).toEqual({ text: 'link', hyperlink: 'https://example.com/?a=1&b=2' });
    expect(ws.getCell('A2').value).toEqual({ formula: "SUM('Other sheet'!A1:B2,B1)*2", result: 7 });
    expect(ws.getCell('B2').value).toEqual({ formula: 'IF(B1>0,"a,b;c",$C$1)', result: 'a,b;c' });
    expect(ws.getCell('C2').value).toEqual({ error: '#DIV/0!' });
    expect(ws.getCell('A1').font).toMatchObject({ bold: true, italic: true, underline: 'single', color: '#FFFF0000' });
    expect(ws.getCell('B1').fill).toEqual({ type: 'solid', color: '#FF00FF00' });
    expect(ws.getCell('A1').alignment).toEqual({ wrapText: true, horizontal: 'center' });
    expect(ws.merges).toEqual(['A3:C5']);
    expect(ws.getCell('A3').value).toBe('merged');
    expect(ws.getCell('A6').value).toBe('tall row');
    expect(ws.getColumn(1).width).toBe(20);
    expect(ws.getColumn(3).hidden).toBe(true);
    expect(back.getWorksheet('Other sheet')!.state).toBe('hidden');
    expect(back.getWorksheet('Other sheet')!.getCell('B2').value).toBe(true);
    expect(back.properties.title).toBe('Legacy test');
  });
});

describe('OpenFormula conversion', () => {
  it.each([
    ['SUM(A1:A3)', 'of:=SUM([.A1:.A3])'],
    ['A1&" world"', 'of:=[.A1]&" world"'],
    ['Hidden!A1', 'of:=[$Hidden.A1]'],
    ["'My Sheet'!$A$1:B$2", "of:=[$'My Sheet'.$A$1:.B$2]"],
    ['IF(A1>0,"x,y",B2)', 'of:=IF([.A1]>0;"x,y";[.B2])'],
    ['SUM(A:A)+SUM(1:3)', 'of:=SUM([.A:.A])+SUM([.1:.3])'],
    ['LOG10(100)+Sales', 'of:=LOG10(100)+Sales'],
    ['SUM({1,2;3,4})', 'of:=SUM({1;2|3;4})'],
    ['#REF!+1', 'of:=#REF!+1'],
    ['_xlfn.CONCAT(A1,B1)', 'of:=CONCAT([.A1];[.B1])'],
  ])('%s ↔ %s', (excel, ods) => {
    expect(excelFormulaToOds(excel)).toBe(ods);
    expect(odsFormulaToExcel(ods)).toBe(excel.replace('_xlfn.', ''));
  });

  it('reads other ODS spellings', () => {
    expect(odsFormulaToExcel('of:=[Sheet2.A1:Sheet2.B3]')).toBe('Sheet2!A1:B3');
    expect(odsFormulaToExcel('of:=SUM([$Sheet1.A1:$Sheet3.A1])')).toBe('SUM(Sheet1:Sheet3!A1:A1)');
    expect(odsFormulaToExcel("of:=['file:///x.ods'#$Sheet1.A1]")).toBe('#REF!');
    expect(odsFormulaToExcel('oooc:=[.A1]+1')).toBe('A1+1');
    expect(odsFormulaToExcel('msoxl:=A1+1')).toBe('A1+1');
  });
});

// ---------------------------------------------------------------- hostile / synthetic input

function odsWith(body: string): Promise<Uint8Array> {
  const content =
    '<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ' +
    'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">' +
    `<office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`;
  return writeZip([
    { name: 'mimetype', data: enc('application/vnd.oasis.opendocument.spreadsheet') },
    { name: 'content.xml', data: enc(content) },
  ]);
}

describe('hostile ODS input', () => {
  it('huge empty repeats at the sheet end cost nothing', async () => {
    const t0 = performance.now();
    const wb = await readOds(await odsWith(
      '<table:table table:name="S"><table:table-column table:number-columns-repeated="16384"/>' +
        '<table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row>' +
        '<table:table-row table:number-rows-repeated="1048575"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>' +
        '<table:table-row table:number-rows-repeated="99999999"><table:table-cell table:number-columns-repeated="99999999"/></table:table-row></table:table>',
    ));
    expect(performance.now() - t0).toBeLessThan(2000);
    expect(wb.worksheets[0]!.rowCount).toBe(1);
    expect(wb.worksheets[0]!.getCell('A1').value).toBe(1);
  });

  it('repeated values are materialised but bounded', async () => {
    const wb = await readOds(await odsWith(
      '<table:table table:name="S"><table:table-row table:number-rows-repeated="3"><table:table-cell office:value-type="string" table:number-columns-repeated="2"><text:p>x</text:p></table:table-cell></table:table-row></table:table>',
    ));
    expect(wb.worksheets[0]!.getCell('B3').value).toBe('x');
    await expect(readOds(await odsWith(
      '<table:table table:name="S"><table:table-row table:number-rows-repeated="1048576"><table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="16384"/></table:table-row></table:table>',
    ))).rejects.toBeInstanceOf(LimitExceededError);
  });

  it('rejects DTDs and non-ODS mimetypes', async () => {
    await expect(readOds(await writeZip([{ name: 'mimetype', data: enc('application/zip') }, { name: 'content.xml', data: enc('<a/>') }]))).rejects.toBeInstanceOf(InvalidFileError);
    const dtd = await writeZip([{ name: 'content.xml', data: enc('<!DOCTYPE x [<!ENTITY a "b">]><x/>') }]);
    await expect(readOds(dtd)).rejects.toThrow(/DTD/);
  });
});

const u16 = (n: number): number[] => [n & 255, (n >>> 8) & 255];
const u32 = (n: number): number[] => [...u16(n & 0xffff), ...u16(n >>> 16)];
const rec = (type: number, data: number[]): number[] => [...u16(type), ...u16(data.length), ...data];
const ascii = (s: string): number[] => [...s].map((c) => c.charCodeAt(0));
const utf16 = (s: string): number[] => [...s].flatMap((c) => u16(c.charCodeAt(0)));
const f64 = (n: number): number[] => {
  const b = new Uint8Array(8);
  new DataView(b.buffer).setFloat64(0, n, true);
  return [...b];
};
const bof = (dt: number): number[] => rec(0x0809, [...u16(0x0600), ...u16(dt), ...new Array<number>(12).fill(0)]);
const eof = (): number[] => rec(0x000a, []);

/** Globals (BOF, body, one BOUNDSHEET8, EOF) followed by one worksheet substream. */
function biff(globalsBody: number[], sheetBody: number[]): Uint8Array {
  const boundsheet = (pos: number): number[] => rec(0x0085, [...u32(pos), 0, 0, 5, 0, ...ascii('Synth')]);
  const globalsLen = bof(5).length + globalsBody.length + boundsheet(0).length + eof().length;
  return new Uint8Array([...bof(5), ...globalsBody, ...boundsheet(globalsLen), ...eof(), ...bof(0x10), ...sheetBody, ...eof()]);
}

describe('synthetic BIFF8 (.xls)', () => {
  it('reads SST strings split across CONTINUE with a new option byte, cells, merges and formula strings', async () => {
    // String 0: "ABC" compressed | CONTINUE: option byte 1 + "DÉ€" in UTF-16, then string 1: "XY".
    const sst = rec(0x00fc, [...u32(3), ...u32(2), ...u16(6), 0, ...ascii('ABC')]);
    const cont = rec(0x003c, [1, ...utf16('DÉ€'), ...u16(2), 0, ...ascii('XY')]);
    const cell = (r: number, c: number): number[] => [...u16(r), ...u16(c), ...u16(0)];
    const sheet = [
      ...rec(0x00fd, [...cell(0, 0), ...u32(0)]),
      ...rec(0x00fd, [...cell(0, 1), ...u32(1)]),
      ...rec(0x0203, [...cell(1, 0), ...f64(1.5)]),
      ...rec(0x027e, [...cell(1, 1), ...u32((7 << 2) | 2)]),
      ...rec(0x00bd, [...u16(2), ...u16(0), ...u16(0), ...u32(((-3 << 2) | 2) >>> 0), ...u16(0), ...u32((12345 << 2) | 3), ...u16(1)]),
      ...rec(0x0205, [...cell(3, 0), 1, 0]),
      ...rec(0x0205, [...cell(3, 1), 0x2a, 1]),
      ...rec(0x0006, [...cell(4, 0), 0, 0, 0, 0, 0, 0, 0xff, 0xff, ...u16(0), ...u32(0), ...u16(0)]),
      ...rec(0x0207, [...u16(3), 0, ...ascii('res')]),
      ...rec(0x0204, [...cell(4, 1), ...u16(2), 1, ...utf16('Ωμ')]),
      ...rec(0x00e5, [...u16(1), ...u16(5), ...u16(6), ...u16(0), ...u16(1)]),
    ];
    const wb = await readXls(writeCfb([{ name: 'Workbook', data: biff([...sst, ...cont], sheet) }]));
    const ws = wb.getWorksheet('Synth')!;
    expect(ws.getCell('A1').value).toBe('ABCDÉ€');
    expect(ws.getCell('B1').value).toBe('XY');
    expect(ws.getCell('A2').value).toBe(1.5);
    expect(ws.getCell('B2').value).toBe(7);
    expect(ws.getCell('A3').value).toBe(-3);
    expect(ws.getCell('B3').value).toBe(123.45);
    expect(ws.getCell('A4').value).toBe(true);
    expect(ws.getCell('B4').value).toEqual({ error: '#N/A' });
    expect(ws.getCell('A5').value).toBe('res');
    expect(ws.getCell('B5').value).toBe('Ωμ');
    expect(ws.merges).toEqual(['A6:B7']);
  });

  it('throws EncryptedWorkbookError for FILEPASS and typed errors for corrupt streams', async () => {
    const encrypted = writeCfb([{ name: 'Workbook', data: new Uint8Array([...bof(5), ...rec(0x002f, [0, 0, 1, 0]), ...eof()]) }]);
    await expect(readXls(encrypted)).rejects.toBeInstanceOf(EncryptedWorkbookError);
    await expect(readSpreadsheet(encrypted)).rejects.toBeInstanceOf(EncryptedWorkbookError);
    await expect(readXls(writeCfb([{ name: 'Other', data: new Uint8Array(8) }]))).rejects.toBeInstanceOf(InvalidFileError);
    const overrun = biff(rec(0x00fc, [...u32(1), ...u32(1), ...u16(50), 0, ...ascii('short')]), []);
    await expect(readXls(writeCfb([{ name: 'Workbook', data: overrun }]))).rejects.toBeInstanceOf(InvalidFileError);
    await expect(readXls(fixture('xls').slice(0, 5000))).rejects.toBeInstanceOf(InvalidFileError);
  });
});

describe('hostile XLSB input', () => {
  it('throws InvalidFileError on truncated records instead of reading past the end', async () => {
    const truncated = await writeZip([{ name: 'xl/workbook.bin', data: new Uint8Array([0x9c, 0x01, 0x20, 0x00]) }]);
    await expect(readXlsb(truncated)).rejects.toBeInstanceOf(InvalidFileError);
    const longName = await writeZip([{ name: 'xl/workbook.bin', data: new Uint8Array([0x9c, 0x01, 12, 0, 0, 0, 0, 0, 0, 0, 0, 0xff, 0xff, 0xff, 0x7f]) }]);
    await expect(readXlsb(longName)).rejects.toBeInstanceOf(InvalidFileError);
  });

  it('a workbook read from xlsb writes to xlsx with the same values', async () => {
    const wb = await readXlsb(fixture('xlsb'));
    expect(snapshot(await readXlsx(await writeXlsx(wb)))).toEqual(snapshot(wb));
  });
});
