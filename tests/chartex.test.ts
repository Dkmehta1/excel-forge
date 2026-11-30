import { mkdirSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Workbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addChartEx, chartExReader, getChartExs } from 'excel-forge/chartex';
import { getShapes, shapesReader } from 'excel-forge/shapes';
import { chartsReader, getCharts } from 'excel-forge/charts';
import { partText } from './helpers';

function book(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('Data');
  const flow: [string, number][] = [['Start', 500], ['Sales', 320], ['Returns', -80], ['Costs', -210], ['Tax', -60], ['End', 470]];
  ws.getRow(1).values = ['Step', 'Amount', 'Region', 'Country', 'Revenue', 'Score', 'Stage', 'Count'];
  flow.forEach(([s, v], i) => (ws.getRow(i + 2).values = [s, v]));
  const tree: [string, string, number][] = [['Europe', 'France', 40], ['Europe', 'Germany', 55], ['Europe', 'Spain', 20], ['Asia', 'Japan', 60], ['Asia', 'India', 45], ['Americas', 'USA', 90], ['Americas', 'Brazil', 25]];
  tree.forEach(([r, c, v], i) => {
    ws.getCell(`C${i + 2}`).value = r;
    ws.getCell(`D${i + 2}`).value = c;
    ws.getCell(`E${i + 2}`).value = v;
  });
  for (let i = 0; i < 60; i++) ws.getCell(`F${i + 2}`).value = Math.round(50 + 30 * Math.sin(i * 1.7) + (i % 7) * 4);
  const funnel: [string, number][] = [['Visits', 5000], ['Sign-ups', 1800], ['Trials', 700], ['Paid', 210]];
  funnel.forEach(([s, v], i) => {
    ws.getCell(`G${i + 2}`).value = s;
    ws.getCell(`H${i + 2}`).value = v;
  });
  return wb;
}

describe('chartEx (Excel 2016+ charts)', () => {
  it('writes waterfall, treemap, sunburst, funnel, histogram, pareto, box & whisker and reads them back', async () => {
    const wb = book();
    const ws = wb.getWorksheet('Data')!;
    addChartEx(ws, { type: 'waterfall', anchor: { from: 'J2', to: 'Q17' }, title: 'Cash flow', categories: 'Data!$A$2:$A$7', values: 'Data!$B$2:$B$7', subtotals: [0, 5], dataLabels: true });
    addChartEx(ws, { type: 'treemap', anchor: { from: 'S2', to: 'Z17' }, title: 'Revenue by country', categories: 'Data!$C$2:$D$8', values: 'Data!$E$2:$E$8', dataLabels: true });
    addChartEx(ws, { type: 'sunburst', anchor: { from: 'J19', to: 'Q34' }, categories: 'Data!$C$2:$D$8', values: 'Data!$E$2:$E$8' });
    addChartEx(ws, { type: 'funnel', anchor: { from: 'S19', to: 'Z34' }, title: 'Conversion', categories: 'Data!$G$2:$G$5', values: 'Data!$H$2:$H$5', color: '#5B9BD5' });
    addChartEx(ws, { type: 'histogram', anchor: { from: 'J36', to: 'Q51' }, title: 'Scores', values: 'Data!$F$2:$F$61', bins: 8 });
    addChartEx(ws, { type: 'pareto', anchor: { from: 'S36', to: 'Z51' }, values: 'Data!$F$2:$F$61' });
    addChartEx(ws, { type: 'boxWhisker', anchor: { from: 'J53', to: 'Q68' }, title: 'Spread', values: 'Data!$F$2:$F$61', name: 'Data!$F$1' });

    const out = await writeXlsx(wb);
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/chartex.xlsx', import.meta.url), out);

    const waterfall = await partText(out, 'xl/charts/chartEx1.xml');
    expect(waterfall).toContain('layoutId="waterfall"');
    expect(waterfall).toContain('<cx:subtotals><cx:idx val="0"/><cx:idx val="5"/></cx:subtotals>');
    const treemap = await partText(out, 'xl/charts/chartEx2.xml');
    expect(treemap.indexOf('France')).toBeLessThan(treemap.indexOf('Europe')); // leaf level first
    expect(await partText(out, 'xl/charts/chartEx4.xml')).toContain('layoutId="funnel"');
    expect(await partText(out, 'xl/charts/chartEx6.xml')).toContain('layoutId="paretoLine"');
    const drawing = await partText(out, 'xl/drawings/drawing1.xml');
    expect(drawing.match(/<mc:AlternateContent/g)).toHaveLength(7);
    expect(drawing).toContain('Requires="cx2"');

    const back = await readXlsx(out, { features: [chartExReader, shapesReader, chartsReader] });
    const s = back.getWorksheet('Data')!;
    const charts = getChartExs(s);
    expect(charts.map((c) => c.type)).toEqual(['waterfall', 'treemap', 'sunburst', 'funnel', 'histogram', 'pareto', 'boxWhisker']);
    expect(charts[0]).toMatchObject({ title: 'Cash flow', categories: 'Data!$A$2:$A$7', values: 'Data!$B$2:$B$7', subtotals: [0, 5], dataLabels: true });
    expect(charts[3]!.color).toBe('#5B9BD5');
    expect(charts[4]!.bins).toBe(8);
    expect(charts[6]!.name).toBe('Data!$F$1');
    expect(getShapes(s)).toHaveLength(0); // fallback boxes are not shapes
    expect(getCharts(s)).toHaveLength(0);
  });
});
