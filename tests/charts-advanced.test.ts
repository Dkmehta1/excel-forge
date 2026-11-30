import { mkdirSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Workbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addChart, chartsReader, getCharts } from 'excel-forge/charts';
import { partText } from './helpers';

function data(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('Data');
  ws.getRow(1).values = ['Month', 'Revenue', 'Margin %', 'Units', 'Open', 'High', 'Low', 'Close'];
  for (let i = 0; i < 12; i++) {
    const open = 100 + Math.sin(i) * 10;
    ws.getRow(i + 2).values = [`M${i + 1}`, 1000 + i * 120, 0.2 + (i % 4) * 0.03, 20 + ((i * 7) % 15), open, open + 8, open - 6, open + (i % 2 ? 4 : -3)];
  }
  return wb;
}

describe('advanced charts', () => {
  it('writes radar, bubble, stock, combo and secondary-axis charts and reads them back', async () => {
    const wb = data();
    const ws = wb.getWorksheet('Data')!;
    const cats = 'Data!$A$2:$A$13';
    addChart(ws, {
      type: 'column', anchor: { from: 'J2', to: 'Q18' }, title: 'Revenue and margin',
      series: [
        { name: 'Data!$B$1', categories: cats, values: 'Data!$B$2:$B$13' },
        { name: 'Data!$C$1', categories: cats, values: 'Data!$C$2:$C$13', type: 'line', secondaryAxis: true },
      ],
      yAxis: { title: 'Revenue', numFmt: '#,##0' }, y2Axis: { title: 'Margin', numFmt: '0%' },
    });
    addChart(ws, { type: 'radar', anchor: { from: 'J20', to: 'Q36' }, title: 'Units radar', series: [{ name: 'Units', categories: cats, values: 'Data!$D$2:$D$13' }] });
    addChart(ws, { type: 'radar', radarStyle: 'filled', anchor: { from: 'S20', to: 'Z36' }, series: [{ categories: cats, values: 'Data!$D$2:$D$13' }] });
    addChart(ws, { type: 'bubble', anchor: { from: 'S2', to: 'Z18' }, title: 'Revenue vs units', series: [{ name: 'Months', categories: 'Data!$D$2:$D$13', values: 'Data!$B$2:$B$13', sizes: 'Data!$C$2:$C$13' }] });
    addChart(ws, {
      type: 'stock', anchor: { from: 'J38', to: 'Q54' }, title: 'OHLC',
      series: ['E', 'F', 'G', 'H'].map((c) => ({ name: `Data!$${c}$1`, categories: cats, values: `Data!$${c}$2:$${c}$13` })),
    });
    addChart(ws, {
      type: 'stock', anchor: { from: 'S38', to: 'Z54' }, title: 'HLC',
      series: ['F', 'G', 'H'].map((c) => ({ categories: cats, values: `Data!$${c}$2:$${c}$13` })),
    });

    const out = await writeXlsx(wb);
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/charts-advanced.xlsx', import.meta.url), out);

    const combo = await partText(out, 'xl/charts/chart1.xml');
    expect(combo).toMatch(/<c:barChart>.*<c:axId val="500000001"\/><c:axId val="500000002"\/><\/c:barChart><c:lineChart>.*<c:axId val="500000003"\/><c:axId val="500000004"\/><\/c:lineChart>/);
    expect(combo).toContain('<c:axPos val="r"/>');
    expect(combo).toContain('<c:crosses val="max"/>');
    expect(await partText(out, 'xl/charts/chart2.xml')).toContain('<c:radarStyle val="marker"/>');
    expect(await partText(out, 'xl/charts/chart4.xml')).toContain('<c:bubbleSize><c:numRef><c:f>Data!$C$2:$C$13</c:f>');
    const ohlc = await partText(out, 'xl/charts/chart5.xml');
    expect(ohlc).toContain('<c:hiLowLines>');
    expect(ohlc).toContain('<c:upDownBars>');
    expect(await partText(out, 'xl/charts/chart6.xml')).not.toContain('<c:upDownBars>');

    const back = await readXlsx(out, { features: [chartsReader] });
    const charts = getCharts(back.getWorksheet('Data')!);
    expect(charts.map((c) => c.type)).toEqual(['column', 'radar', 'radar', 'bubble', 'stock', 'stock']);
    expect(charts[0]!.series[1]).toMatchObject({ type: 'line', secondaryAxis: true });
    expect(charts[0]!.series[0]!.secondaryAxis).toBeUndefined();
    expect(charts[2]!.radarStyle).toBe('filled');
    expect(charts[3]!.series[0]!.sizes).toBe('Data!$C$2:$C$13');
    expect(charts[4]!.series).toHaveLength(4);
  });

  it('validates stock series count', () => {
    const wb = data();
    expect(() => addChart(wb.getWorksheet('Data')!, { type: 'stock', anchor: 'A1', series: [{ values: 'Data!$B$2:$B$13' }] })).toThrow(/stock chart/);
  });
});
