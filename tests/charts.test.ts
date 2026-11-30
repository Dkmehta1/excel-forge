import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addChart, chartsReader, getCharts } from 'excel-forge/charts';
import type { ChartType } from 'excel-forge/charts';
import { addImage, getImages, imagesReader } from 'excel-forge/images';
import { partNames, partText } from './helpers';

const PNG_1x1 = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));

function data() {
  const wb = createWorkbook();
  const ws = wb.addWorksheet('Sales data');
  ws.addRow(['Month', 'Revenue', 'Cost']);
  ['Jan', 'Feb', 'Mar', 'Apr'].forEach((m, i) => ws.addRow([m, 100 + i * 20, 60 + i * 5]));
  return { wb, ws };
}

describe('charts', () => {
  it.each(['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'] as ChartType[])('writes a %s chart with cached values', async (type) => {
    const { wb, ws } = data();
    addChart(ws, {
      type,
      title: `Revenue (${type})`,
      anchor: { from: 'E2', to: 'L18' },
      series: [{ name: "'Sales data'!$B$1", categories: "'Sales data'!$A$2:$A$5", values: "'Sales data'!$B$2:$B$5", color: '#2E75B6' }],
      dataLabels: true,
      yAxis: { title: 'USD', numFmt: '#,##0' },
    });
    const bytes = await writeXlsx(wb);
    expect(await partNames(bytes)).toEqual(expect.arrayContaining(['xl/drawings/drawing1.xml', 'xl/charts/chart1.xml', 'xl/drawings/_rels/drawing1.xml.rels']));
    const chart = await partText(bytes, 'xl/charts/chart1.xml');
    const el = ({ column: 'barChart', bar: 'barChart', line: 'lineChart', area: 'areaChart', pie: 'pieChart', doughnut: 'doughnutChart', scatter: 'scatterChart' } as Record<string, string>)[type];
    expect(chart).toContain(`<c:${el}>`);
    expect(chart).toContain('<c:pt idx="3"><c:v>160</c:v></c:pt>');
    expect(chart).toContain('Revenue (');
    expect(await partText(bytes, '[Content_Types].xml')).toContain('drawingml.chart+xml');
  });

  it('shares one drawing part between images and charts, and reads both back', async () => {
    const { wb, ws } = data();
    addImage(ws, { data: PNG_1x1, anchor: 'A8', size: { width: 40, height: 40 } });
    addChart(ws, { type: 'line', anchor: 'E2', series: [{ categories: "'Sales data'!$A$2:$A$5", values: "'Sales data'!$B$2:$B$5" }, { name: 'Cost', values: "'Sales data'!$C$2:$C$5" }], stacked: true });
    const bytes = await writeXlsx(wb);
    expect((await partNames(bytes)).filter((n) => n.startsWith('xl/drawings/drawing'))).toEqual(['xl/drawings/drawing1.xml']);
    expect((await partText(bytes, 'xl/worksheets/sheet1.xml')).match(/<drawing /g)?.length).toBe(1);
    const back = await readXlsx(bytes, { features: [imagesReader, chartsReader] });
    const s = back.getWorksheet('Sales data')!;
    expect(getImages(s).length).toBe(1);
    expect(getCharts(s)).toEqual([{
      type: 'line', anchor: 'E2', stacked: true,
      series: [{ categories: "'Sales data'!$A$2:$A$5", values: "'Sales data'!$B$2:$B$5" }, { name: 'Cost', values: "'Sales data'!$C$2:$C$5" }],
    }]);
    // round-trip again keeps both
    const again = await readXlsx(await writeXlsx(back), { features: [imagesReader, chartsReader] });
    expect(getCharts(again.getWorksheet('Sales data')!).length).toBe(1);
    expect(getImages(again.getWorksheet('Sales data')!).length).toBe(1);
  });

  it('ExcelJS still loads a workbook with charts', async () => {
    const { wb, ws } = data();
    addChart(ws, { type: 'pie', anchor: 'E2', series: [{ categories: "'Sales data'!$A$2:$A$5", values: "'Sales data'!$B$2:$B$5" }] });
    const ej = new ExcelJS.Workbook();
    await ej.xlsx.load((await writeXlsx(wb)).buffer as ArrayBuffer);
    expect(ej.getWorksheet('Sales data')?.getCell('B5').value).toBe(160);
  });
});
