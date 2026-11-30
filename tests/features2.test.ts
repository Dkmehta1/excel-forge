import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addConditionalFormat, conditionalFormattingReader, getConditionalFormats } from 'excel-forge/conditional-formatting';
import { addNote, getNotes, notesReader } from 'excel-forge/comments';
import { addImage, detectImageType, getImages, imageSize, imagesReader } from 'excel-forge/images';
import { partNames, partText } from './helpers';

const PNG_1x1 = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));
const GIF_1x1 = Uint8Array.from(atob('R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw=='), (c) => c.charCodeAt(0));

describe('conditional formatting', () => {
  function sheet() {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('KPIs');
    for (let i = 1; i <= 10; i++) ws.addRow([i * 10, `item ${i}`, new Date(Date.UTC(2026, 10, i))]);
    return { wb, ws };
  }

  it('writes every rule type in schema position with deduplicated dxfs', async () => {
    const { wb, ws } = sheet();
    const red = { font: { color: '#9C0006' }, fill: { type: 'solid' as const, color: '#FFC7CE' } };
    addConditionalFormat(ws, 'A1:A10', { type: 'cellIs', operator: 'greaterThan', formulae: [50], style: red });
    addConditionalFormat(ws, 'A1:A10', { type: 'cellIs', operator: 'between', formulae: [10, 30], style: { font: { bold: true } } });
    addConditionalFormat(ws, 'B1:B10', { type: 'containsText', text: 'item 1', style: red });
    addConditionalFormat(ws, 'C1:C10', { type: 'timePeriod', timePeriod: 'last7Days', style: red });
    addConditionalFormat(ws, 'A1:A10', { type: 'top10', rank: 3, style: red });
    addConditionalFormat(ws, 'A1:A10', { type: 'aboveAverage', below: true, style: red });
    addConditionalFormat(ws, 'A1:A10', { type: 'duplicateValues', style: red });
    addConditionalFormat(ws, 'A1:A10', { type: 'expression', formula: '=MOD(ROW(),2)=0', style: { fill: { type: 'solid', color: '#EEEEEE' } } });
    addConditionalFormat(ws, 'A1:A10', { type: 'colorScale', colors: ['#F8696B', '#FFEB84', '#63BE7B'] });
    addConditionalFormat(ws, 'A1:A10', { type: 'dataBar', color: '#638EC6' });
    addConditionalFormat(ws, 'A1:A10', { type: 'iconSet', iconSet: '3Arrows' });
    const bytes = await writeXlsx(wb);
    const xml = await partText(bytes, 'xl/worksheets/sheet1.xml');
    expect(xml.match(/<conditionalFormatting /g)?.length).toBe(11);
    expect(xml).toContain('<cfRule type="cellIs" priority="1" dxfId="0" operator="greaterThan"><formula>50</formula></cfRule>');
    expect(xml).toContain('operator="containsText" text="item 1"><formula>NOT(ISERROR(SEARCH("item 1",B1)))</formula>');
    expect(xml).toContain('<colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/>');
    expect(xml).toContain('<iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>');
    expect(xml.indexOf('<conditionalFormatting')).toBeGreaterThan(xml.indexOf('</sheetData>'));
    const styles = await partText(bytes, 'xl/styles.xml');
    expect(styles).toContain('<dxfs count="3">'); // red, bold, grey — red reused
    expect(styles).toContain('<fill><patternFill patternType="solid"><bgColor rgb="FFFFC7CE"/></patternFill></fill>');
  });

  it('round-trips rules and their styles through the reader', async () => {
    const { wb, ws } = sheet();
    addConditionalFormat(ws, 'A1:A10 A12', { type: 'cellIs', operator: 'lessThan', formulae: [20], style: { font: { bold: true, color: '#FF0000' } } });
    addConditionalFormat(ws, 'B1:B10', { type: 'beginsWith', text: 'item', style: { fill: { type: 'solid', color: '#00FF00' } } });
    addConditionalFormat(ws, 'A1:A10', { type: 'dataBar', color: '#638EC6', showValue: false });
    addConditionalFormat(ws, 'A1:A10', { type: 'iconSet', iconSet: '5Rating', reverse: true });
    const back = await readXlsx(await writeXlsx(wb), { features: [conditionalFormattingReader] });
    const rules = getConditionalFormats(back.getWorksheet('KPIs')!);
    expect(rules.map((r) => [r.ranges, r.rule.type])).toEqual([['A1:A10 A12', 'cellIs'], ['B1:B10', 'beginsWith'], ['A1:A10', 'dataBar'], ['A1:A10', 'iconSet']]);
    expect(rules[0]?.rule).toMatchObject({ operator: 'lessThan', formulae: [20], style: { font: { bold: true, color: '#FFFF0000' } } });
    expect(rules[1]?.rule).toMatchObject({ text: 'item', style: { fill: { type: 'solid', color: '#FF00FF00' } } });
    expect(rules[2]?.rule).toMatchObject({ color: '#FF638EC6', showValue: false });
    expect(rules[3]?.rule).toMatchObject({ iconSet: '5Rating', reverse: true });
  });

  it('ExcelJS sees the rules', async () => {
    const { wb, ws } = sheet();
    addConditionalFormat(ws, 'A1:A10', { type: 'cellIs', operator: 'greaterThan', formulae: [50], style: { font: { bold: true } } });
    const ej = new ExcelJS.Workbook();
    await ej.xlsx.load((await writeXlsx(wb)).buffer as ArrayBuffer);
    const cf = (ej.getWorksheet('KPIs') as unknown as { conditionalFormattings: { ref: string; rules: { type: string }[] }[] }).conditionalFormattings;
    expect(cf[0]?.ref).toBe('A1:A10');
    expect(cf[0]?.rules[0]?.type).toBe('cellIs');
  });
});

describe('notes (comments)', () => {
  it('writes comments + VML parts and reads them back', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('Review');
    ws.getCell('B2').value = 42;
    addNote(ws, 'B2', { text: 'Checked by finance', author: 'Ada' });
    addNote(ws, 'C5', { text: [{ text: 'Bold ', font: { bold: true } }, { text: 'and plain' }], author: 'Grace', visible: true });
    addNote(ws, 'A1', 'No author');
    const bytes = await writeXlsx(wb);
    const names = await partNames(bytes);
    expect(names).toEqual(expect.arrayContaining(['xl/comments1.xml', 'xl/drawings/vmlDrawing1.vml']));
    expect(await partText(bytes, 'xl/worksheets/sheet1.xml')).toMatch(/<legacyDrawing r:id="rId\d"\/><\/worksheet>/);
    expect(await partText(bytes, '[Content_Types].xml')).toContain('Extension="vml"');
    const back = await readXlsx(bytes, { features: [notesReader] });
    const notes = getNotes(back.getWorksheet('Review')!);
    expect(notes.map((n) => n.address)).toEqual(['A1', 'B2', 'C5']);
    expect(notes[1]).toMatchObject({ text: 'Checked by finance', author: 'Ada' });
    expect(notes[2]?.text).toEqual([{ text: 'Bold ', font: { bold: true } }, { text: 'and plain' }]);
  });

  it('ExcelJS reads our notes', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B2').value = 42; // ExcelJS's reader drops notes on cells without a value (Excel does not)
    addNote(ws, 'B2', { text: 'hello', author: 'me' });
    const ej = new ExcelJS.Workbook();
    await ej.xlsx.load((await writeXlsx(wb)).buffer as ArrayBuffer);
    const note = ej.getWorksheet('S')?.getCell('B2').note as { texts: { text: string }[] } | string;
    expect(typeof note === 'string' ? note : note.texts.map((t) => t.text).join('')).toContain('hello');
  });
});

describe('images', () => {
  it('detects type and natural size', () => {
    expect(detectImageType(PNG_1x1)).toBe('png');
    expect(detectImageType(GIF_1x1)).toBe('gif');
    expect(imageSize(PNG_1x1, 'png')).toEqual({ width: 1, height: 1 });
    expect(imageSize(GIF_1x1, 'gif')).toEqual({ width: 1, height: 1 });
  });

  it('writes drawing, media (deduplicated) and reads anchors back', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('Gallery');
    addImage(ws, { data: PNG_1x1, anchor: 'B2', size: { width: 120, height: 60 }, description: 'Company logo' });
    addImage(ws, { data: PNG_1x1, anchor: { from: { cell: 'D2', offsetX: 5 }, to: 'F8' } });
    addImage(ws, { data: GIF_1x1, anchor: { x: 300, y: 40 }, scale: 50 });
    const bytes = await writeXlsx(wb);
    const names = await partNames(bytes);
    expect(names.filter((n) => n.startsWith('xl/media/'))).toEqual(['xl/media/image1.png', 'xl/media/image2.gif']);
    const drawing = await partText(bytes, 'xl/drawings/drawing1.xml');
    expect(drawing).toContain('<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row>');
    expect(drawing).toContain(`<xdr:ext cx="${120 * 9525}" cy="${60 * 9525}"/>`);
    expect(drawing).toContain('descr="Company logo"');
    expect(drawing).toContain('<xdr:twoCellAnchor editAs="oneCell">');
    expect(drawing).toContain('<xdr:absoluteAnchor><xdr:pos x="2857500" y="381000"/>');
    const back = await readXlsx(bytes, { features: [imagesReader] });
    const imgs = getImages(back.getWorksheet('Gallery')!);
    expect(imgs.map((i) => [i.type, i.anchor])).toEqual([
      ['png', 'B2'],
      ['png', { from: { cell: 'D2', offsetX: 5 }, to: { cell: 'F8' } }],
      ['gif', { x: 300, y: 40 }],
    ]);
    expect(imgs[0]).toMatchObject({ size: { width: 120, height: 60 }, description: 'Company logo' });
    expect(imgs[0]?.data).toEqual(PNG_1x1);
  });

  it('ExcelJS reads our image', async () => {
    const wb = createWorkbook();
    addImage(wb.addWorksheet('S'), { data: PNG_1x1, anchor: 'C3', size: { width: 50, height: 50 } });
    const ej = new ExcelJS.Workbook();
    await ej.xlsx.load((await writeXlsx(wb)).buffer as ArrayBuffer);
    expect(ej.getWorksheet('S')?.getImages().length).toBe(1);
  });
});

describe('package features', () => {
  it('keeps a VBA project byte-for-byte and marks the workbook macro-enabled', async () => {
    const wb = createWorkbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    wb.vbaProject = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3, 4]);
    const bytes = await writeXlsx(wb);
    expect(await partText(bytes, '[Content_Types].xml')).toContain('application/vnd.ms-excel.sheet.macroEnabled.main+xml');
    expect(await partText(bytes, 'xl/_rels/workbook.xml.rels')).toContain('relationships/vbaProject');
    const back = await readXlsx(bytes);
    expect(back.vbaProject).toEqual(wb.vbaProject);
  });

  it('writes templates (.xltx) and custom document properties', async () => {
    const wb = createWorkbook({ custom: { Department: 'Finance', Reviewed: true, Version: 3, Ratio: 0.75, Due: new Date(Date.UTC(2026, 11, 1)) } });
    wb.addWorksheet('S');
    const bytes = await writeXlsx(wb, { template: true });
    expect(await partText(bytes, '[Content_Types].xml')).toContain('spreadsheetml.template.main+xml');
    const back = await readXlsx(bytes);
    expect(back.properties.custom).toEqual({ Department: 'Finance', Reviewed: true, Version: 3, Ratio: 0.75, Due: new Date(Date.UTC(2026, 11, 1)) });
  });
});

describe('SVG images', () => {
  const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="120" height="40" viewBox="0 0 120 40"><rect width="120" height="40" fill="#1F4E79"/></svg>');
  it('writes svgBlip with a PNG fallback and reads both back', async () => {
    expect(detectImageType(svg)).toBe('svg');
    expect(imageSize(svg, 'svg')).toEqual({ width: 120, height: 40 });
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    expect(() => addImage(ws, { data: svg, anchor: 'A1' })).toThrow(/fallback/);
    addImage(ws, { data: svg, fallback: PNG_1x1, anchor: 'B2' });
    const bytes = await writeXlsx(wb);
    const names = await partNames(bytes);
    expect(names).toEqual(expect.arrayContaining(['xl/media/image1.png', 'xl/media/image2.svg']));
    expect(await partText(bytes, 'xl/drawings/drawing1.xml')).toContain('<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId2"/>');
    expect(await partText(bytes, '[Content_Types].xml')).toContain('image/svg+xml');
    const [img] = getImages((await readXlsx(bytes, { features: [imagesReader] })).getWorksheet('S')!);
    expect(img).toMatchObject({ type: 'svg', size: { width: 120, height: 40 } });
    expect(img?.data).toEqual(svg);
    expect(img?.fallback).toEqual(PNG_1x1);
  });
});
