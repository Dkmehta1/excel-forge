import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Workbook, fillFormula } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addCellImage, cellImagesReader, getCellImages } from 'excel-forge/cell-images';
import { partNames, partText } from './helpers';

// 1×1 red PNG
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));

describe('shared + dynamic-array formulas', () => {
  it('fillFormula writes one shared formula and reads back per-cell formulas', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('F');
    for (let r = 2; r <= 1001; r++) {
      ws.getCell(`A${r}`).value = r;
      ws.getCell(`B${r}`).value = r * 2;
    }
    fillFormula(ws, 'C2:C1001', 'A2*B2+$A$2');
    expect(ws.getCell('C3').value).toEqual({ formula: 'A3*B3+$A$2', kind: 'shared' });
    ws.getCell('E2').value = { formula: 'SORT(UNIQUE(A2:A20))', kind: 'dynamic', ref: 'E2:E20' };
    const out = await writeXlsx(wb);
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/formulas-shared-dynamic.xlsx', import.meta.url), out);

    const sheet = await partText(out, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<f t="shared" ref="C2:C1001" si="0">A2*B2+$A$2</f>');
    expect(sheet.match(/<f t="shared" si="0"\/>/g)).toHaveLength(999);
    expect(sheet).toContain('cm="1"><f t="array" ref="E2:E20" aca="false">_xlfn._xlws.SORT(_xlfn.UNIQUE(A2:A20))</f>');
    const meta = await partText(out, 'xl/metadata.xml');
    expect(meta).toContain('name="XLDAPR"');
    expect(meta).toContain('<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>');
    expect(await partText(out, 'xl/_rels/workbook.xml.rels')).toContain('relationships/sheetMetadata');

    const back = (await readXlsx(out)).getWorksheet('F')!;
    expect(back.getCell('C2').value).toEqual({ formula: 'A2*B2+$A$2', kind: 'shared', ref: 'C2:C1001' });
    expect(back.getCell('C1001').value).toEqual({ formula: 'A1001*B1001+$A$2', kind: 'shared' });
    expect(back.getCell('E2').value).toEqual({ formula: 'SORT(UNIQUE(A2:A20))', kind: 'dynamic', ref: 'E2:E20' });
  });

  it('plain workbooks get no metadata part', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = { formula: '1+1' };
    expect(await partNames(await writeXlsx(wb))).not.toContain('xl/metadata.xml');
  });
});

describe('images in cells', () => {
  it('writes rich values + metadata and reads the images back', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('Products');
    const ws2 = wb.addWorksheet('More');
    ws.getCell('A1').value = 'Photo';
    addCellImage(ws, 'A2', PNG, { alt: 'Red pixel' });
    addCellImage(ws, 'A3', PNG);
    addCellImage(ws2, 'C5', PNG);
    ws2.getCell('A1').value = { formula: 'FILTER(Products!A1:A3,TRUE)', kind: 'dynamic', ref: 'A1:A3' };
    const out = await writeXlsx(wb);
    writeFileSync(new URL('./output/cell-images.xlsx', import.meta.url), out);

    const names = await partNames(out);
    for (const p of ['xl/richData/rdrichvalue.xml', 'xl/richData/rdrichvaluestructure.xml', 'xl/richData/richValueRel.xml', 'xl/richData/_rels/richValueRel.xml.rels', 'xl/metadata.xml']) expect(names).toContain(p);
    expect(names.filter((n) => n.startsWith('xl/media/'))).toHaveLength(1); // same bytes stored once
    const s1 = await partText(out, 'xl/worksheets/sheet1.xml');
    expect(s1).toContain('<c r="A2" t="e" vm="1"><v>#VALUE!</v></c>');
    expect(s1).toContain('<c r="A3" t="e" vm="2"><v>#VALUE!</v></c>');
    expect(await partText(out, 'xl/worksheets/sheet2.xml')).toContain('<c r="C5" t="e" vm="3">');
    const meta = await partText(out, 'xl/metadata.xml');
    expect(meta).toContain('<valueMetadata count="3"><bk><rc t="2" v="0"/></bk>'); // XLDAPR is type 1 here
    expect(await partText(out, 'xl/richData/rdrichvalue.xml')).toContain('<rv s="0"><v>0</v><v>5</v><v>Red pixel</v></rv>');

    const back = await readXlsx(out, { features: [cellImagesReader] });
    const imgs = getCellImages(back);
    expect(imgs.map((i) => `${i.sheet.name}!${i.address}`)).toEqual(['Products!A2', 'Products!A3', 'More!C5']);
    expect(imgs[0]!.alt).toBe('Red pixel');
    expect(imgs[0]!.data).toEqual(PNG);
    // round trip keeps them
    const again = await writeXlsx(back);
    expect(await partText(again, 'xl/worksheets/sheet1.xml')).toContain('vm="2"');
  });

  it('drops vm attributes when the image cell was overwritten or not read', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    addCellImage(ws, 'A1', PNG);
    ws.getCell('A1').value = 5;
    const out = await writeXlsx(wb);
    expect(await partNames(out)).not.toContain('xl/metadata.xml');
    const fixture = readFileSync(new URL('./output/cell-images.xlsx', import.meta.url));
    const plain = await readXlsx(new Uint8Array(fixture)); // no cellImagesReader
    const s = await partText(await writeXlsx(plain), 'xl/worksheets/sheet1.xml');
    expect(s).not.toContain('vm=');
  });

  it('rejects non-image bytes', () => {
    const wb = new Workbook();
    expect(() => addCellImage(wb.addWorksheet('S'), 'A1', new Uint8Array([1, 2, 3]))).toThrow(/PNG, JPEG or GIF/);
  });
});
