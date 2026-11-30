/** Chart demo templates (22–25). Charts reference live cells: edit a number and the chart updates. */
import { createWorkbook } from 'excel-forge';
import type { Workbook } from 'excel-forge';
import { addChart } from 'excel-forge/charts';
import { addConditionalFormat } from 'excel-forge/conditional-formatting';
import { addImage } from 'excel-forge/images';
import { CATEGORIES, MONTH_NAMES, REGIONS, monthlyMetrics, products, rng } from '../data';
import { logoPng } from '../png';
import { BRAND, FMT, formats, header, meta, title, widths } from './kit';

export function salesChart(): Workbook {
  const wb = meta(createWorkbook(), 'Sales by region');
  const ws = wb.addWorksheet('Sales');
  title(ws, 'Sales by region — 2026', 6, 'Clustered column chart with one series per quarter');
  header(ws, 4, ['Region', 'Q1', 'Q2', 'Q3', 'Q4', 'Total']);
  const r = rng(22);
  REGIONS.forEach((reg, i) => {
    const row = 5 + i;
    const base = 900_000 - i * 150_000;
    ws.addRow([reg, ...[0, 1, 2, 3].map((q) => Math.round(base * (0.9 + q * 0.05 + r() * 0.1))), { formula: `SUM(B${row}:E${row})` }]);
  });
  formats(ws, { 2: FMT.money0, 3: FMT.money0, 4: FMT.money0, 5: FMT.money0, 6: FMT.money0 });
  widths(ws, [22, 12, 12, 12, 12, 13]);
  const colors = ['#1F4E79', '#2E75B6', '#9DC3E6', '#F4B183'];
  addChart(ws, {
    type: 'column',
    title: 'Revenue by region and quarter',
    anchor: { from: 'H2', to: 'Q22' },
    series: ['B', 'C', 'D', 'E'].map((col, i) => ({ name: `Sales!$${col}$4`, categories: 'Sales!$A$5:$A$9', values: `Sales!$${col}$5:$${col}$9`, color: colors[i] as string })),
    yAxis: { numFmt: '"$"#,##0,"K"', title: 'Revenue' },
    legend: 'bottom',
  });
  addChart(ws, {
    type: 'pie',
    title: 'Share of annual revenue',
    anchor: { from: 'A12', to: 'F28' },
    series: [{ name: 'Total', categories: 'Sales!$A$5:$A$9', values: 'Sales!$F$5:$F$9' }],
    dataLabels: true,
    legend: 'right',
  });
  return wb;
}

export function monthlyRevenue(): Workbook {
  const wb = meta(createWorkbook(), 'Monthly revenue');
  const ws = wb.addWorksheet('Revenue');
  title(ws, 'Monthly revenue, cost and profit — 2025 vs 2026', 6);
  header(ws, 3, ['Month', 'Revenue 2025', 'Revenue 2026', 'Cost 2026', 'Profit 2026', 'Margin 2026']);
  const y25 = monthlyMetrics(2025, 1, 23);
  const y26 = monthlyMetrics(2026, 1, 24);
  MONTH_NAMES.forEach((m, i) => {
    const row = 4 + i;
    ws.addRow([m, y25[i]?.revenue as number, y26[i]?.revenue as number, y26[i]?.cost as number, { formula: `C${row}-D${row}` }, { formula: `E${row}/C${row}` }]);
  });
  formats(ws, { 2: FMT.money0, 3: FMT.money0, 4: FMT.money0, 5: FMT.money0, 6: FMT.pct });
  widths(ws, [8, 14, 14, 13, 13, 12]);
  addChart(ws, {
    type: 'line',
    title: 'Revenue trend',
    anchor: { from: 'H2', to: 'Q18' },
    series: [
      { name: 'Revenue!$B$3', categories: 'Revenue!$A$4:$A$15', values: 'Revenue!$B$4:$B$15', color: '#A5A5A5' },
      { name: 'Revenue!$C$3', categories: 'Revenue!$A$4:$A$15', values: 'Revenue!$C$4:$C$15', color: BRAND },
    ],
    smooth: true,
    yAxis: { numFmt: '"$"#,##0,"K"' },
  });
  addChart(ws, {
    type: 'area',
    title: 'Cost and profit (stacked)',
    anchor: { from: 'H20', to: 'Q36' },
    series: [
      { name: 'Revenue!$D$3', categories: 'Revenue!$A$4:$A$15', values: 'Revenue!$D$4:$D$15', color: '#F4B183' },
      { name: 'Revenue!$E$3', categories: 'Revenue!$A$4:$A$15', values: 'Revenue!$E$4:$E$15', color: '#70AD47' },
    ],
    stacked: true,
    yAxis: { numFmt: '"$"#,##0,"K"' },
  });
  return wb;
}

export function productPerformance(): Workbook {
  const wb = meta(createWorkbook(), 'Product performance');
  const ws = wb.addWorksheet('Products');
  title(ws, 'Product performance', 5, 'Bar chart of top sellers; scatter of price vs units');
  header(ws, 3, ['Product', 'Category', 'Price', 'Units sold', 'Revenue']);
  const r = rng(24);
  const list = products(15, 24).map((p) => ({ ...p, units: Math.round(200 + r() * 2400 - p.price) }));
  list.sort((a, b) => b.units - a.units);
  list.forEach((p, i) => ws.addRow([p.name, p.category, p.price, Math.max(20, p.units), { formula: `C${4 + i}*D${4 + i}` }]));
  formats(ws, { 3: FMT.money, 4: FMT.int, 5: FMT.money0 });
  widths(ws, [30, 16, 10, 11, 13]);
  addConditionalFormat(ws, 'D4:D18', { type: 'dataBar', color: '#9DC3E6' });
  addChart(ws, {
    type: 'bar',
    title: 'Units sold by product',
    anchor: { from: 'G2', to: 'P24' },
    series: [{ name: 'Units', categories: 'Products!$A$4:$A$18', values: 'Products!$D$4:$D$18', color: '#2E75B6' }],
    legend: false,
    dataLabels: true,
  });
  addChart(ws, {
    type: 'scatter',
    title: 'Price vs units sold',
    anchor: { from: 'G26', to: 'P44' },
    series: [{ name: 'Products', categories: 'Products!$C$4:$C$18', values: 'Products!$D$4:$D$18', color: '#C55A11' }],
    xAxis: { title: 'Price (USD)', numFmt: '"$"#,##0' },
    yAxis: { title: 'Units' },
    legend: false,
  });
  return wb;
}

export function dashboard(): Workbook {
  const wb = meta(createWorkbook(), 'Executive dashboard');
  const dash = wb.addWorksheet('Dashboard', { tabColor: BRAND });
  const data = wb.addWorksheet('Data');
  // Data sheet
  header(data, 1, ['Month', 'Revenue', 'Orders', 'New customers', 'Churned']);
  monthlyMetrics(2026, 1, 25).forEach((m, i) => data.addRow([MONTH_NAMES[i] as string, m.revenue, Math.round(m.revenue / 410), m.newCustomers, m.churned]));
  header(data, 15, ['Category', 'Revenue']);
  const r = rng(25);
  CATEGORIES.forEach((c) => data.addRow([c, Math.round(300_000 + r() * 900_000)]));
  formats(data, { 2: FMT.money0, 3: FMT.int });
  widths(data, [18, 13, 9, 14, 9]);
  const catEnd = 15 + CATEGORIES.length;

  dash.view.showGridLines = false;
  addImage(dash, { data: logoPng(96), anchor: { from: { cell: 'A1', offsetX: 6, offsetY: 4 } }, size: { width: 48, height: 48 }, description: 'Logo' });
  dash.getRow(1).height = 44;
  dash.mergeCells('B1:H1');
  dash.getCell('B1').value = 'Executive dashboard — FY2026';
  dash.getCell('B1').style = { font: { bold: true, size: 20, color: BRAND }, alignment: { vertical: 'center' } };
  const kpis: [string, string, string][] = [
    ['Revenue', 'SUM(Data!B2:B13)', FMT.money0],
    ['Orders', 'SUM(Data!C2:C13)', FMT.int],
    ['New customers', 'SUM(Data!D2:D13)', FMT.int],
    ['Net adds', 'SUM(Data!D2:D13)-SUM(Data!E2:E13)', '+#,##0;-#,##0'],
  ];
  kpis.forEach(([label, f, fmt], i) => {
    const col = 2 + i * 2;
    dash.mergeCells(3, col, 3, col + 1);
    dash.mergeCells(4, col, 4, col + 1);
    dash.getCell(3, col).value = label;
    dash.getCell(3, col).style = { font: { color: '#595959' }, alignment: { horizontal: 'center' }, fill: { type: 'solid', color: '#F2F2F2' } };
    dash.getCell(4, col).value = { formula: f };
    dash.getCell(4, col).style = { font: { bold: true, size: 18, color: BRAND }, alignment: { horizontal: 'center' }, numFmt: fmt, fill: { type: 'solid', color: '#F2F2F2' } };
  });
  dash.getRow(4).height = 30;
  widths(dash, [8, 12, 12, 12, 12, 12, 12, 12, 12]);
  addChart(dash, { type: 'column', title: 'Monthly revenue', anchor: { from: 'B6', to: 'I22' }, series: [{ name: 'Revenue', categories: 'Data!$A$2:$A$13', values: 'Data!$B$2:$B$13', color: '#2E75B6' }], legend: false, yAxis: { numFmt: '"$"#,##0,"K"' } });
  addChart(dash, { type: 'doughnut', title: 'Revenue by category', anchor: { from: 'J6', to: 'P22' }, series: [{ name: 'Revenue', categories: `Data!$A$16:$A$${catEnd}`, values: `Data!$B$16:$B$${catEnd}` }], legend: 'right', holeSize: 55 });
  addChart(dash, { type: 'line', title: 'Customers gained vs lost', anchor: { from: 'B24', to: 'I40' }, series: [{ name: 'Data!$D$1', categories: 'Data!$A$2:$A$13', values: 'Data!$D$2:$D$13', color: '#70AD47' }, { name: 'Data!$E$1', categories: 'Data!$A$2:$A$13', values: 'Data!$E$2:$E$13', color: '#C00000' }] });
  addChart(dash, { type: 'bar', title: 'Orders per month', anchor: { from: 'J24', to: 'P40' }, series: [{ name: 'Orders', categories: 'Data!$A$2:$A$13', values: 'Data!$C$2:$C$13', color: '#FFC000' }], legend: false });
  return wb;
}
