import { describe, expect, it } from 'vitest';
import {
  EncryptedWorkbookError, InvalidFileError, LimitExceededError, SecurityError, XmlParseError, createWorkbook,
} from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { writeZip } from '../src/lib/zip/writer';
import { openZip } from '../src/lib/zip/reader';
import { DEFAULT_LIMITS, SAFE_LIMITS } from '../src/lib/zip/limits';
import { XmlTokenizer, decodeEntities } from '../src/lib/xml/tokenizer';
import { crc32 } from '../src/lib/zip/crc32';

const enc = new TextEncoder();

/** Build a ZIP with arbitrary entry names (bypassing nothing: the writer doesn't validate names). */
async function zipOf(files: Record<string, string>): Promise<Uint8Array> {
  return writeZip(Object.entries(files).map(([name, text]) => ({ name, data: enc.encode(text) })));
}

async function minimalPackage(sheetXml: string, extra: Record<string, string> = {}): Promise<Uint8Array> {
  return zipOf({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
    '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    'xl/workbook.xml': '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': sheetXml,
    ...extra,
  });
}

describe('ZIP layer', () => {
  it('CRC-32 matches the reference value', () => {
    expect(crc32(enc.encode('123456789'))).toBe(0xcbf43926);
  });

  it('round-trips entries with deflate', async () => {
    const big = 'hello world '.repeat(10_000);
    const zip = await openZip(await zipOf({ 'a.txt': big, 'dir/b.txt': 'b' }), DEFAULT_LIMITS);
    expect(zip.names).toEqual(['a.txt', 'dir/b.txt']);
    expect(new TextDecoder().decode(await zip.read('a.txt'))).toBe(big);
  });

  it('RT-SEC: rejects path traversal and odd entry names', async () => {
    for (const name of ['../evil.xml', '/abs.xml', 'C:/x.xml', 'a\\b.xml', 'a/./b.xml']) {
      await expect(openZip(await zipOf({ [name]: 'x' }), DEFAULT_LIMITS), name).rejects.toBeInstanceOf(SecurityError);
    }
    await expect(openZip(await zipOf({ 'A.xml': '1', 'a.xml': '2' }), DEFAULT_LIMITS)).rejects.toBeInstanceOf(SecurityError);
  });

  it('RT-SEC: zip bomb is stopped by ratio and size limits', async () => {
    const bomb = await zipOf({ 'bomb.xml': '0'.repeat(5 * 1024 * 1024) });
    const zip = await openZip(bomb, { ...DEFAULT_LIMITS, maxCompressionRatio: 100 });
    await expect(zip.read('bomb.xml')).rejects.toBeInstanceOf(LimitExceededError);
    const zip2 = await openZip(bomb, { ...DEFAULT_LIMITS, maxEntryBytes: 1024 * 1024 });
    await expect(zip2.read('bomb.xml')).rejects.toBeInstanceOf(LimitExceededError);
    await expect(openZip(await zipOf({ a: '1', b: '2', c: '3' }), { ...DEFAULT_LIMITS, maxEntries: 2 })).rejects.toBeInstanceOf(LimitExceededError);
  });

  it('RT-ENCRYPTED-DETECT: compound files get a typed error', async () => {
    const cfb = new Uint8Array(512);
    cfb.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    await expect(readXlsx(cfb)).rejects.toBeInstanceOf(EncryptedWorkbookError);
    await expect(readXlsx(enc.encode('not a zip at all, definitely not'))).rejects.toBeInstanceOf(InvalidFileError);
  });

  it('detects corrupted data via CRC', async () => {
    const bytes = await zipOf({ 'a.txt': 'abcdefgh' }); // stored (too small to deflate)
    const copy = bytes.slice();
    copy[30 + 'a.txt'.length] ^= 0xff;
    const zip = await openZip(copy, DEFAULT_LIMITS);
    await expect(zip.read('a.txt')).rejects.toBeInstanceOf(InvalidFileError);
  });
});

describe('XML layer', () => {
  const limits = DEFAULT_LIMITS;
  const drain = (xml: string, l = limits): void => {
    const t = new XmlTokenizer(xml, l);
    while (t.next() !== 0) { /* consume */ }
  };

  it('RT-SEC: refuses DTDs (XXE, billion laughs)', () => {
    expect(() => drain('<!DOCTYPE x [<!ENTITY a "aaaa">]><x>&a;</x>')).toThrow(SecurityError);
    expect(() => drain('<?xml version="1.0"?><!DOCTYPE foo SYSTEM "file:///etc/passwd"><foo/>')).toThrow(SecurityError);
    expect(() => drain('<x>&custom;</x>')).toThrow(XmlParseError);
  });

  it('decodes predefined and numeric entities only', () => {
    expect(decodeEntities('&lt;&gt;&amp;&quot;&apos;&#65;&#x42;')).toBe('<>&"\'AB');
    expect(() => decodeEntities('&#0;')).toThrow(XmlParseError);
  });

  it('enforces depth and attribute limits when asked (none by default)', () => {
    expect(() => drain('<a>'.repeat(300) + '</a>'.repeat(300))).not.toThrow();
    expect(() => drain('<a>'.repeat(300) + '</a>'.repeat(300), SAFE_LIMITS)).toThrow(LimitExceededError);
    const attrs = Array.from({ length: 20 }, (_, i) => ` a${i}="1"`).join('');
    expect(() => drain(`<x${attrs}/>`, { ...limits, maxAttributes: 10 })).toThrow(LimitExceededError);
  });

  it('matches elements regardless of namespace prefix', () => {
    const t = new XmlTokenizer('<x:worksheet xmlns:x="ns"><x:c r="A1" x:t="s"/></x:worksheet>', limits);
    t.next();
    expect(t.name).toBe('worksheet');
    t.next();
    expect(t.name).toBe('c');
    expect(t.attrs['r']).toBe('A1');
    expect(t.attrs['t']).toBe('s');
  });

  it('rejects malformed documents', () => {
    expect(() => drain('<a><b></a>')).toThrow(XmlParseError);
    expect(() => drain('<a>')).toThrow(XmlParseError);
    expect(() => drain('<a x=1/>')).toThrow(XmlParseError);
  });
});

describe('reader hardening', () => {
  it('RT-SEC: prototype keys in file content do not pollute objects', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('__proto__');
    ws.getCell('A1').value = 'constructor';
    wb.addDefinedName('prototype', '1');
    const back = await readXlsx(await writeXlsx(wb));
    expect(back.getWorksheet('__proto__')?.getCell('A1').value).toBe('constructor');
    expect(({} as Record<string, unknown>)['polluted']).toBeUndefined();
    expect(Object.prototype).not.toHaveProperty('A1');
  });

  it('RT-SEC: relationship targets cannot escape the package', async () => {
    const bytes = await zipOf({
      '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="../../etc/workbook.xml"/></Relationships>',
    });
    await expect(readXlsx(bytes)).rejects.toBeInstanceOf(SecurityError);
  });

  it('RT-BOOL-ATTR: accepts 1/0/true/false for xsd:boolean', async () => {
    const bytes = await minimalPackage(
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="5" customWidth="true" hidden="true"/><col min="2" max="2" width="5" hidden="0"/></cols>' +
        '<sheetData><row r="1" hidden="true"><c r="A1" t="b"><v>1</v></c></row><row r="2" hidden="false"><c r="A2" t="b"><v>0</v></c></row><row r="3" hidden="1"/></sheetData></worksheet>',
    );
    const ws = (await readXlsx(bytes)).getWorksheet('S');
    expect(ws?.getColumn(1).hidden).toBe(true);
    expect(ws?.getColumn(2).hidden).toBe(false);
    expect(ws?.getRow(1).hidden).toBe(true);
    expect(ws?.getRow(2).hidden).toBe(false);
    expect(ws?.getRow(3).hidden).toBe(true);
    expect(ws?.getCell('A1').value).toBe(true);
    expect(ws?.getCell('A2').value).toBe(false);
  });

  it('reads prefixed (x:) SpreadsheetML, inline strings, missing r attributes and shared formulas', async () => {
    const bytes = await minimalPackage(
      '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>' +
        '<x:row><x:c t="inlineStr"><x:is><x:t>first</x:t></x:is></x:c><x:c><x:v>2</x:v></x:c></x:row>' +
        '<x:row r="3"><x:c r="B3"><x:f t="shared" ref="B3:B5" si="0">A3*2+$A$1</x:f><x:v>4</x:v></x:c></x:row>' +
        '<x:row r="4"><x:c r="B4"><x:f t="shared" si="0"/><x:v>6</x:v></x:c></x:row>' +
        '<x:row r="5"><x:c r="C5"><x:f t="shared" si="0"/></x:c></x:row>' +
        '</x:sheetData></x:worksheet>',
    );
    const ws = (await readXlsx(bytes)).getWorksheet('S');
    expect(ws?.getCell('A1').value).toBe('first');
    expect(ws?.getCell('B1').value).toBe(2);
    expect(ws?.getCell('B3').value).toEqual({ formula: 'A3*2+$A$1', kind: 'shared', ref: 'B3:B5', result: 4 });
    expect(ws?.getCell('B4').value).toEqual({ formula: 'A4*2+$A$1', kind: 'shared', result: 6 });
    expect(ws?.getCell('C5').value).toEqual({ formula: 'B5*2+$A$1', kind: 'shared' });
  });
});
