import { describe, expect, it } from 'vitest';
import { InvalidValueError, WorkbookValidationError, createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addTable, getTables, tablesReader } from 'excel-forge/tables';
import { getSheetProtection, protectSheet, protectionReader } from 'excel-forge/protection';
import {
  PaperSize, addColumnBreak, addRowBreak, getPageBreaks, getPageSetup, printReader, setPageSetup, setPrintArea, setPrintTitles,
} from 'excel-forge/print';
import { legacyPasswordHash } from '../src/lib/core/password';
import { partNames, partText } from './helpers';

function salesSheet() {
  const wb = createWorkbook();
  const ws = wb.addWorksheet('Sales');
  ws.addRow(['Region', 'Units', 'Revenue']);
  ws.addRows([['North', 10, 1200], ['South', 7, 860], ['East', 12, 1490]]);
  return { wb, ws };
}

describe('RT-TABLE: tables', () => {
  it('writes a table part with totals, relationships and content type', async () => {
    const { wb, ws } = salesSheet();
    addTable(ws, {
      name: 'SalesTable',
      ref: 'A1:C5',
      totalsRow: true,
      columns: [
        { name: 'Region', totalsRowLabel: 'Total' },
        { name: 'Units', totalsRowFunction: 'sum' },
        { name: 'Revenue', totalsRowFunction: 'average' },
      ],
      style: { theme: 'TableStyleMedium9', showColumnStripes: true },
    });
    expect(ws.getCell('B5').value).toEqual({ formula: 'SUBTOTAL(109,SalesTable[Units])' });
    expect(ws.getCell('A5').value).toBe('Total');
    const bytes = await writeXlsx(wb);
    expect(await partNames(bytes)).toContain('xl/tables/table1.xml');
    const table = await partText(bytes, 'xl/tables/table1.xml');
    expect(table).toContain('ref="A1:C5"');
    expect(table).toContain('totalsRowCount="1"');
    expect(table).toContain('<autoFilter ref="A1:C4"/>');
    expect(table).toContain('name="TableStyleMedium9"');
    expect(await partText(bytes, '[Content_Types].xml')).toContain('/xl/tables/table1.xml');
    expect(await partText(bytes, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain('../tables/table1.xml');
    expect(await partText(bytes, 'xl/worksheets/sheet1.xml')).toContain('<tableParts count="1"><tablePart r:id="rId1"/></tableParts>');
  });

  it('derives column names from header cells and round-trips', async () => {
    const { wb, ws } = salesSheet();
    addTable(ws, { name: 'Tbl_Sales', ref: 'A1:C4' });
    const back = await readXlsx(await writeXlsx(wb), { features: [tablesReader] });
    const [t] = getTables(back.getWorksheet('Sales')!);
    expect(t).toMatchObject({ name: 'Tbl_Sales', ref: 'A1:C4', headerRow: true, totalsRow: false, autoFilter: true });
    expect(t?.columns.map((c) => c.name)).toEqual(['Region', 'Units', 'Revenue']);
  });

  it.each([
    ['has space', /letter/],
    ['A1', /cell reference/],
    ['1abc', /letter/],
    ['T1', /cell reference/],
    ['a-b', /letter/],
  ])('rejects invalid table name %s', (name, msg) => {
    const { ws } = salesSheet();
    expect(() => addTable(ws, { name, ref: 'A1:C4' })).toThrow(msg);
  });

  it('rejects duplicates workbook-wide (case-insensitive), overlaps and duplicate columns', () => {
    const { wb, ws } = salesSheet();
    addTable(ws, { name: 'Sales1', ref: 'A1:C4' });
    const other = wb.addWorksheet('Other');
    other.addRow(['a', 'b']);
    other.addRow([1, 2]);
    expect(() => addTable(other, { name: 'SALES1', ref: 'A1:B2' })).toThrow(InvalidValueError);
    expect(() => addTable(ws, { name: 'Sales2', ref: 'B2:C6' })).toThrow(/overlaps/);
    other.getCell('B1').value = 'a';
    expect(() => addTable(other, { name: 'Dup', ref: 'A1:B2' })).toThrow(/duplicate column/);
  });

  it('validate() catches header edits, merges and sheet autoFilter overlap', async () => {
    const { wb, ws } = salesSheet();
    addTable(ws, { name: 'Tbl', ref: 'A1:C4' });
    ws.getCell('B1').value = 'Changed';
    ws.autoFilter = 'A1:C4';
    await expect(writeXlsx(wb)).rejects.toSatisfy(
      (e: unknown) =>
        e instanceof WorkbookValidationError &&
        e.issues.some((i) => i.code === 'TABLE_HEADER') &&
        e.issues.some((i) => i.code === 'TABLE_AUTOFILTER'),
    );
  });

  it('uses unique table ids across sheets', async () => {
    const wb = createWorkbook();
    for (const n of ['A', 'B']) {
      const ws = wb.addWorksheet(n);
      ws.addRows([['x', 'y'], [1, 2]]);
      addTable(ws, { name: `Tbl${n}`, ref: 'A1:B2' });
    }
    const bytes = await writeXlsx(wb);
    expect(await partText(bytes, 'xl/tables/table1.xml')).toContain('id="1"');
    expect(await partText(bytes, 'xl/tables/table2.xml')).toContain('id="2"');
  });
});

describe('sheet & workbook protection', () => {
  it('legacy password hash matches the known Excel value', () => {
    expect(legacyPasswordHash('password')).toBe('83AF');
    expect(legacyPasswordHash('')).toBe('CE4B');
  });

  it('writes sheetProtection with allowed actions and round-trips', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('Form');
    ws.getCell('B2').value = 'editable';
    ws.getCell('B2').protection = { locked: false };
    protectSheet(ws, { password: 'password', formatColumns: true, sort: true, selectLockedCells: false });
    wb.protection = { lockStructure: true, password: 'password' };
    const bytes = await writeXlsx(wb);
    const sheet = await partText(bytes, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<sheetProtection password="83AF" sheet="1" objects="1" scenarios="1" selectLockedCells="1" formatColumns="0" sort="0"/>');
    expect(await partText(bytes, 'xl/workbook.xml')).toContain('<workbookProtection workbookPassword="83AF" lockStructure="1"/>');

    const back = await readXlsx(bytes, { features: [protectionReader] });
    expect(getSheetProtection(back.getWorksheet('Form')!)).toEqual({
      passwordHash: '83AF', formatColumns: true, sort: true, selectLockedCells: false,
    });
    expect(back.protection).toEqual({ lockStructure: true, passwordHash: '83AF' });
    expect(back.getWorksheet('Form')!.getCell('B2').protection).toEqual({ locked: false });
  });
});

describe('printing', () => {
  it('writes page setup elements in schema order and round-trips', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('Report');
    for (let i = 1; i <= 60; i++) ws.addRow([`Item ${i}`, i]);
    setPageSetup(ws, {
      orientation: 'landscape',
      paperSize: PaperSize.A4,
      fitToWidth: 1,
      fitToHeight: 0,
      horizontalCentered: true,
      printGridLines: true,
      margins: { left: 0.5, right: 0.5 },
      header: { odd: '&C&"Calibri,Bold"&14Quarterly report' },
      footer: { odd: '&LConfidential&RPage &P of &N', first: '&CCover' },
    });
    addRowBreak(ws, 30);
    addColumnBreak(ws, 1);
    setPrintArea(ws, 'A1:B60');
    setPrintTitles(ws, { rows: '1:1', columns: 'A:A' });
    const bytes = await writeXlsx(wb);
    const xml = await partText(bytes, 'xl/worksheets/sheet1.xml');
    const order = ['<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>', '<printOptions', '<pageMargins', '<pageSetup', '<headerFooter', '<rowBreaks', '<colBreaks'];
    const pos = order.map((t) => xml.indexOf(t));
    expect(pos.every((p) => p >= 0)).toBe(true);
    expect([...pos].sort((a, b) => a - b)).toEqual(pos);
    expect(xml).toContain('<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>');
    const wbXml = await partText(bytes, 'xl/workbook.xml');
    expect(wbXml).toContain('<definedName name="_xlnm.Print_Area" localSheetId="0">Report!$A$1:$B$60</definedName>');
    expect(wbXml).toContain('<definedName name="_xlnm.Print_Titles" localSheetId="0">Report!$A:$A,Report!$1:$1</definedName>');

    const back = (await readXlsx(bytes, { features: [printReader] })).getWorksheet('Report')!;
    expect(getPageSetup(back)).toMatchObject({
      orientation: 'landscape', paperSize: 9, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true, printGridLines: true,
      margins: { left: 0.5, right: 0.5, top: 0.75 },
      header: { odd: '&C&"Calibri,Bold"&14Quarterly report' },
      footer: { odd: '&LConfidential&RPage &P of &N', first: '&CCover' },
    });
    expect(getPageBreaks(back)).toEqual({ rows: [30], cols: [1] });
  });
});
