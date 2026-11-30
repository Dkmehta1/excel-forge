import { mkdirSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Workbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addShape, addTextBox, getShapes, shapesReader } from 'excel-forge/shapes';
import { addChart, chartsReader, getCharts } from 'excel-forge/charts';
import { partText } from './helpers';

describe('shapes & text boxes', () => {
  it('writes shapes, text boxes and a chart in one drawing and reads them back', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('Board');
    ws.getCell('A1').value = 'x';
    ws.getCell('A2').value = 3;
    addShape(ws, { type: 'roundRect', anchor: { from: 'B2', to: 'E6' }, text: 'Q3 target met', fill: '#70AD47', font: { bold: true, size: 14 } });
    addShape(ws, { type: 'rightArrow', anchor: 'G2', size: { width: 160, height: 60 }, fill: '#ED7D31', line: false, rotation: 30 });
    addShape(ws, { type: 'ellipse', anchor: 'B8', text: 'Ellipse', fill: 'none', line: { color: '#C00000', width: 2, dash: 'dash' }, font: { color: '#C00000', italic: true } });
    addTextBox(ws, { anchor: { from: 'G8', to: 'K12' }, text: 'Notes\nSecond line', font: { name: 'Arial', size: 10 }, align: 'right', verticalAlign: 'bottom' });
    addChart(ws, { type: 'column', anchor: { from: 'B14', to: 'H28' }, series: [{ values: 'Board!$A$2:$A$2' }] });

    const out = await writeXlsx(wb);
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/shapes.xlsx', import.meta.url), out);
    const drawing = await partText(out, 'xl/drawings/drawing1.xml');
    expect(drawing.match(/<xdr:sp /g)).toHaveLength(4);
    expect(drawing).toContain('<a:prstGeom prst="roundRect">');
    expect(drawing).toContain('rot="1800000"');
    expect(drawing).toContain('txBox="1"');
    expect(drawing).toContain('<xdr:graphicFrame');

    const back = await readXlsx(out, { features: [shapesReader, chartsReader] });
    const shapes = getShapes(back.getWorksheet('Board')!);
    expect(shapes).toHaveLength(4);
    expect(shapes[0]).toMatchObject({ type: 'roundRect', text: 'Q3 target met', fill: '#70AD47', anchor: { from: 'B2', to: 'E6' }, font: { bold: true, size: 14 } });
    expect(shapes[1]).toMatchObject({ type: 'rightArrow', line: false, rotation: 30, size: { width: 160, height: 60 } });
    expect(shapes[2]).toMatchObject({ fill: 'none', line: { color: '#C00000', width: 2, dash: 'dash' }, font: { italic: true, color: '#C00000' } });
    expect(shapes[3]).toMatchObject({ textBox: true, text: 'Notes\nSecond line', align: 'right', verticalAlign: 'bottom', font: { name: 'Arial', size: 10 } });
    expect(getCharts(back.getWorksheet('Board')!)).toHaveLength(1);
  });

  it('rejects invalid preset names', () => {
    const wb = new Workbook();
    expect(() => addShape(wb.addWorksheet('S'), { anchor: 'A1', type: 'rect"><x' })).toThrow(/Invalid shape type/);
  });
});
