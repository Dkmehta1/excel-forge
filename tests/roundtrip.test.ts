import { describe, expect, it } from 'vitest';
import { WorkbookValidationError, createWorkbook } from 'excel-forge';
import type { CellValue } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { partNames, partText } from './helpers';

describe('writer output', () => {
  it('writes a minimal valid package with [Content_Types].xml first', async () => {
    const wb = createWorkbook();
    wb.addWorksheet('Data').getCell('A1').value = 'x';
    const bytes = await writeXlsx(wb);
    const names = await partNames(bytes);
    expect(names[0]).toBe('[Content_Types].xml');
    expect(names).toEqual(expect.arrayContaining([
      '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml',
      'xl/sharedStrings.xml', 'xl/worksheets/sheet1.xml', 'docProps/core.xml', 'docProps/app.xml',
    ]));
  });

  it('compactRefs omits r on consecutive cells only, and round-trips identically', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('B1').value = 2;
    ws.getCell('C1').value = true;
    ws.getCell('E1').value = 'after gap';
    ws.getCell('B2').value = { formula: 'B1*2', result: 4 };
    ws.getCell('C2').value = 'x';
    const compact = await writeXlsx(wb, { compactRefs: true });
    const xml = await partText(compact, 'xl/worksheets/sheet1.xml');
    expect(xml).toContain('<row r="1"><c r="A1" t="s"><v>0</v></c><c><v>2</v></c><c t="b"><v>1</v></c><c r="E1" t="s"><v>1</v></c></row>');
    expect(xml).toContain('<row r="2"><c r="B2"><f>B1*2</f><v>4</v></c><c t="s"><v>2</v></c></row>');
    const back = await readXlsx(compact);
    const plain = await readXlsx(await writeXlsx(wb));
    const values = (w: typeof back): unknown[] => ['A1', 'B1', 'C1', 'D1', 'E1', 'B2', 'C2'].map((a) => w.getWorksheet('S')?.getCell(a).value);
    expect(values(back)).toEqual(values(plain));
  });

  it('RT-FORMULA-CACHE: writes cached results and fullCalcOnLoad', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = { formula: 'LEN("abc")', result: 3 };
    ws.getCell('A2').value = { formula: 'UPPER("a")', result: 'A' };
    ws.getCell('A3').value = { formula: 'SUM(B1:B3)' };
    const bytes = await writeXlsx(wb);
    const sheet = await partText(bytes, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<c r="A1"><f>LEN("abc")</f><v>3</v></c>');
    expect(sheet).toContain('<c r="A2" t="str"><f>UPPER("a")</f><v>A</v></c>');
    expect(sheet).toContain('<c r="A3"><f>SUM(B1:B3)</f></c>');
    expect(await partText(bytes, 'xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
  });

  it('adds _xlfn. prefixes for post-2007 functions and removes them on read', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = { formula: 'XLOOKUP(1,B:B,C:C)+SUM(IFS(A2>0,1,TRUE,0))' };
    ws.getCell('A2').value = { formula: 'FILTER(B1:B9,B1:B9>0,"CONCAT(")' };
    ws.getCell('A3').value = { formula: "'CONCAT sheet'!A1&_xlfn.CONCAT(B1)" };
    const bytes = await writeXlsx(wb);
    const xml = await partText(bytes, 'xl/worksheets/sheet1.xml');
    expect(xml).toContain('<f>_xlfn.XLOOKUP(1,B:B,C:C)+SUM(_xlfn.IFS(A2&gt;0,1,TRUE,0))</f>');
    expect(xml).toContain('<f>_xlfn._xlws.FILTER(B1:B9,B1:B9&gt;0,"CONCAT(")</f>');
    expect(xml).toContain("<f>'CONCAT sheet'!A1&amp;_xlfn.CONCAT(B1)</f>");
    const back = (await readXlsx(bytes)).getWorksheet('S');
    expect(back?.getCell('A1').value).toEqual({ formula: 'XLOOKUP(1,B:B,C:C)+SUM(IFS(A2>0,1,TRUE,0))' });
    expect(back?.getCell('A2').value).toEqual({ formula: 'FILTER(B1:B9,B1:B9>0,"CONCAT(")' });
    expect(back?.getCell('A3').value).toEqual({ formula: "'CONCAT sheet'!A1&CONCAT(B1)" });
  });

  it('adds _xlfn. prefixes on every write path (validate off, formulas on a later sheet, from a write hook)', async () => {
    const wb = createWorkbook();
    wb.addWorksheet('Plain').getCell('A1').value = 1;
    wb.addWorksheet('F').getCell('B2').value = { formula: 'XLOOKUP(1,A:A,B:B)' };
    const off = await partText(await writeXlsx(wb, { validate: false }), 'xl/worksheets/sheet2.xml');
    expect(off).toContain('>_xlfn.XLOOKUP(1,A:A,B:B)</f>');

    // A formula that only appears while writing (added by a package hook) is still prefixed.
    const hooked = createWorkbook();
    const hs = hooked.addWorksheet('H');
    hs.getCell('A1').value = 'no formulas yet';
    hooked.writeHooks.set('test', () => {
      hs.getCell('A2').value = { formula: 'TEXTJOIN(",",TRUE,A1)' };
    });
    expect(await partText(await writeXlsx(hooked), 'xl/worksheets/sheet1.xml')).toContain('<f>_xlfn.TEXTJOIN(",",TRUE,A1)</f>');

    // Workbooks without formulas never load the prefix table and are unchanged.
    const none = createWorkbook();
    none.addWorksheet('N').getCell('A1').value = 'x';
    expect(await partText(await writeXlsx(none), 'xl/worksheets/sheet1.xml')).toContain('<c r="A1" t="s"><v>0</v></c>');
  });

  it('emits worksheet children in schema order', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S', { tabColor: '#4472C4' });
    ws.getCell('A1').value = { text: 'site', hyperlink: 'https://example.com' };
    ws.getColumn('A').width = 30;
    ws.freeze({ rows: 1 });
    ws.mergeCells('B1:C1');
    ws.autoFilter = 'A1:C10';
    const xml = await partText(await writeXlsx(wb), 'xl/worksheets/sheet1.xml');
    const order = ['<sheetPr>', '<dimension', '<sheetViews>', '<sheetFormatPr', '<cols>', '<sheetData>', '<autoFilter', '<mergeCells', '<hyperlinks>'];
    const positions = order.map((t) => xml.indexOf(t));
    expect(positions.every((p) => p >= 0)).toBe(true);
    expect([...positions].sort((a, b) => a - b)).toEqual(positions);
  });

  it('RT-TEXT: control chars, _x escapes, whitespace and emoji survive', async () => {
    const values = ['a\u0001b', 'literal _x000D_ text', '  padded  ', 'line1\nline2', '😀 multibyte 中文', 'tab\there', '<&>"\''];
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    values.forEach((v, i) => (ws.getCell(i + 1, 1).value = v));
    const bytes = await writeXlsx(wb);
    const sst = await partText(bytes, 'xl/sharedStrings.xml');
    expect(sst).toContain('a_x0001_b');
    expect(sst).toContain('literal _x005F_x000D_ text');
    expect(sst).toContain('<t xml:space="preserve">  padded  </t>');
    const back = (await readXlsx(bytes)).getWorksheet('S');
    values.forEach((v, i) => expect(back?.getCell(i + 1, 1).value).toBe(v));
  });

  it('validate() blocks files Excel would repair', async () => {
    const wb = createWorkbook();
    await expect(writeXlsx(wb)).rejects.toBeInstanceOf(WorkbookValidationError);
    wb.addWorksheet('Hidden', { state: 'hidden' });
    await expect(writeXlsx(wb)).rejects.toThrow(/visible/);
  });
});

describe('write → read round-trip', () => {
  it('preserves values, types, styles, layout and names', async () => {
    const wb = createWorkbook({ creator: 'Tester', title: 'Round trip', company: 'Acme' });
    const ws = wb.addWorksheet('Customers', { tabColor: '#4472C4' });
    const other = wb.addWorksheet('Other sheet', { state: 'hidden' });
    wb.addWorksheet('Third');
    wb.activeSheet = 2;

    ws.getCell('A1').value = 'Name';
    ws.getCell('A1').style = {
      font: { bold: true, color: '#FFFFFF', size: 12, name: 'Arial', underline: 'double' },
      fill: { type: 'solid', color: '#4472C4' },
      alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
      border: { bottom: { style: 'thick', color: '#000000' }, top: { style: 'dashed' } },
      protection: { locked: false },
    };
    const values: CellValue[] = [
      'text', 42, -0.5, 1e21, true, false,
      new Date(Date.UTC(2026, 10, 23, 12, 30)),
      { error: '#N/A' },
      { formula: 'B2*2', result: 84 },
      { formula: 'NOW()', result: new Date(Date.UTC(2026, 0, 1)) },
      { richText: [{ text: 'bold', font: { bold: true } }, { text: ' plain' }] },
      { text: 'Example', hyperlink: 'https://example.com/?a=1&b=2', tooltip: 'Go' },
      { text: 'Jump', hyperlink: '#\'Other sheet\'!A1' },
    ];
    ws.addRow(values);
    ws.getCell('C3').value = 1234.5;
    ws.getCell('C3').numFmt = '#,##0.00 "USD"';
    ws.getColumn('B').width = 25;
    ws.getColumn('D').hidden = true;
    ws.getRow(3).height = 30;
    ws.getRow(3).outlineLevel = 1;
    ws.mergeCells('E5:G6');
    ws.freeze({ rows: 1, cols: 1 });
    ws.autoFilter = 'A1:M2';
    ws.view.showGridLines = false;
    ws.view.zoomScale = 120;
    other.getCell('A1').value = 'hidden data';
    wb.addDefinedName('Total', 'Customers!$C$3');
    wb.addDefinedName('Local', "'Other sheet'!$A$1", { scope: other });

    const back = await readXlsx(await writeXlsx(wb));

    expect(back.worksheets.map((s) => s.name)).toEqual(['Customers', 'Other sheet', 'Third']);
    expect(back.worksheets.map((s) => s.state)).toEqual(['visible', 'hidden', 'visible']);
    expect(back.activeSheet).toBe(2);
    expect(back.properties.creator).toBe('Tester');
    expect(back.properties.title).toBe('Round trip');
    expect(back.properties.company).toBe('Acme');

    const s = back.getWorksheet('Customers');
    if (!s) throw new Error('missing sheet');
    expect(s.tabColor).toBe('#FF4472C4');
    expect(s.getRow(2).values).toEqual(values);
    expect(s.getCell('C3').value).toBe(1234.5);
    expect(s.getCell('C3').numFmt).toBe('#,##0.00 "USD"');
    expect(s.getCell('G2').numFmt).toBe('yyyy-mm-dd'); // auto date format

    const st = s.getCell('A1').style;
    expect(st.font).toMatchObject({ bold: true, color: '#FFFFFFFF', size: 12, name: 'Arial', underline: 'double' });
    expect(st.fill).toEqual({ type: 'solid', color: '#FF4472C4' });
    expect(st.alignment).toEqual({ horizontal: 'center', vertical: 'center', wrapText: true });
    expect(st.border).toEqual({ bottom: { style: 'thick', color: '#FF000000' }, top: { style: 'dashed' } });
    expect(st.protection).toEqual({ locked: false });

    expect(s.getColumn('B').width).toBe(25);
    expect(s.getColumn('D').hidden).toBe(true);
    expect(s.getRow(3).height).toBe(30);
    expect(s.getRow(3).outlineLevel).toBe(1);
    expect(s.merges).toEqual(['E5:G6']);
    expect(s.frozen).toEqual({ rows: 1, cols: 1 });
    expect(s.autoFilter).toBe('A1:M2');
    expect(s.view.showGridLines).toBe(false);
    expect(s.view.zoomScale).toBe(120);

    expect(back.getDefinedName('Total')?.ref).toBe('Customers!$C$3');
    const otherBack = back.getWorksheet('Other sheet');
    expect(back.getDefinedName('Local', otherBack, true)?.ref).toBe("'Other sheet'!$A$1");
  });

  it('RT-SHEET-ORDER: order comes from workbook.xml, not part names', async () => {
    const wb = createWorkbook();
    for (const n of ['Zeta', 'Alpha', 'Overview', 'Mu']) wb.addWorksheet(n).getCell('A1').value = n;
    const third = wb.getWorksheet('Overview');
    if (third) wb.moveWorksheet(third, 0);
    const back = await readXlsx(await writeXlsx(wb));
    expect(back.worksheets.map((s) => s.name)).toEqual(['Overview', 'Zeta', 'Alpha', 'Mu']);
    expect(back.worksheets.map((s) => s.getCell('A1').value)).toEqual(['Overview', 'Zeta', 'Alpha', 'Mu']);
  });

  it('inline strings and store compression read back the same', async () => {
    const wb = createWorkbook();
    wb.addWorksheet('S').addRows([['a', 1], ['b', 2]]);
    const bytes = await writeXlsx(wb, { sharedStrings: false, compression: 'store' });
    expect((await partNames(bytes)).includes('xl/sharedStrings.xml')).toBe(false);
    const back = await readXlsx(bytes);
    expect(back.getWorksheet('S')?.getRow(2).values).toEqual(['b', 2]);
  });

  it('1904 date system round-trips', async () => {
    const wb = createWorkbook({ date1904: true });
    const d = new Date(Date.UTC(2020, 5, 1));
    wb.addWorksheet('S').getCell('A1').value = d;
    const bytes = await writeXlsx(wb);
    expect(await partText(bytes, 'xl/workbook.xml')).toContain('date1904="1"');
    const back = await readXlsx(bytes);
    expect(back.date1904).toBe(true);
    expect(back.getWorksheet('S')?.getCell('A1').value).toEqual(d);
  });
});
