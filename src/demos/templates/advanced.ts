/** Advanced feature templates (36–41): newer chart types, pivots, collaboration, modern formulas, encryption. */
import { createWorkbook, fillFormula, setDuration } from 'excel-forge';
import type { Workbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { addChart } from 'excel-forge/charts';
import { addChartEx } from 'excel-forge/chartex';
import { addPivotTable } from 'excel-forge/pivots';
import { addShape, addTextBox } from 'excel-forge/shapes';
import { addThreadedComment } from 'excel-forge/comments';
import { addNamedStyle, checkbox, addBuiltinStyles } from 'excel-forge/styles';
import { addCellImage } from 'excel-forge/cell-images';
import { MONTH_NAMES, REGIONS, rng } from '../data';
import { thumbnailPng } from '../png';
import { FMT, formats, header, meta, title, widths } from './kit';

export function advancedCharts(): Workbook {
  const wb = meta(createWorkbook(), 'Advanced charts');
  const ws = wb.addWorksheet('Data');
  title(ws, 'Advanced charts', 8, 'Combo with secondary axis, radar, bubble and stock (OHLC)');
  header(ws, 4, ['Month', 'Revenue', 'Margin %', 'Deals', 'Open', 'High', 'Low', 'Close']);
  const r = rng(36);
  let price = 100;
  MONTH_NAMES.forEach((m, i) => {
    const open = price;
    price = Math.round((price + (r() - 0.45) * 12) * 100) / 100;
    ws.addRow([m, Math.round(80_000 + i * 6_000 + r() * 9_000), Math.round((0.18 + r() * 0.12) * 1000) / 1000, Math.round(20 + r() * 30), open, Math.max(open, price) + 4, Math.min(open, price) - 4, price]);
  });
  formats(ws, { 2: FMT.money0, 3: FMT.pct });
  widths(ws, [10, 12, 10, 8, 9, 9, 9, 9]);
  const cats = 'Data!$A$5:$A$16';
  addChart(ws, {
    type: 'column', anchor: { from: 'J2', to: 'R18' }, title: 'Revenue and margin',
    series: [{ name: 'Data!$B$4', categories: cats, values: 'Data!$B$5:$B$16' }, { name: 'Data!$C$4', categories: cats, values: 'Data!$C$5:$C$16', type: 'line', secondaryAxis: true }],
    yAxis: { numFmt: '$#,##0' }, y2Axis: { numFmt: '0%' },
  });
  addChart(ws, { type: 'radar', anchor: { from: 'T2', to: 'AB18' }, title: 'Deals by month', series: [{ name: 'Data!$D$4', categories: cats, values: 'Data!$D$5:$D$16' }] });
  addChart(ws, { type: 'bubble', anchor: { from: 'J20', to: 'R36' }, title: 'Deals vs revenue (bubble = margin)', series: [{ name: 'Months', categories: 'Data!$D$5:$D$16', values: 'Data!$B$5:$B$16', sizes: 'Data!$C$5:$C$16' }] });
  addChart(ws, { type: 'stock', anchor: { from: 'T20', to: 'AB36' }, title: 'Share price (OHLC)', series: ['E', 'F', 'G', 'H'].map((c) => ({ name: `Data!$${c}$4`, categories: cats, values: `Data!$${c}$5:$${c}$16` })) });
  return wb;
}

export function modernCharts(): Workbook {
  const wb = meta(createWorkbook(), 'Excel 2016+ charts');
  const ws = wb.addWorksheet('Data');
  title(ws, 'Excel 2016+ charts', 8, 'Waterfall, treemap, sunburst, funnel, histogram, pareto, box & whisker');
  header(ws, 4, ['Step', 'Amount', 'Region', 'Country', 'Revenue', 'Score', 'Stage', 'Count']);
  const flow: [string, number][] = [['Opening', 120_000], ['Sales', 86_000], ['Services', 24_000], ['Refunds', -9_000], ['Payroll', -64_000], ['Rent', -18_000], ['Closing', 139_000]];
  const tree: [string, string, number][] = [['Europe', 'France', 40], ['Europe', 'Germany', 55], ['Europe', 'Spain', 20], ['Asia', 'Japan', 60], ['Asia', 'India', 45], ['Americas', 'USA', 90], ['Americas', 'Brazil', 25]];
  const stages: [string, number][] = [['Visits', 12_000], ['Sign-ups', 3_400], ['Trials', 1_100], ['Paid', 380]];
  const r = rng(37);
  for (let i = 0; i < 80; i++) {
    const row = 5 + i;
    const f = flow[i];
    const t = tree[i];
    const s = stages[i];
    if (f) ws.getRow(row).getCell(1).value = f[0];
    if (f) ws.getRow(row).getCell(2).value = f[1];
    if (t) [t[0], t[1], t[2]].forEach((v, k) => (ws.getRow(row).getCell(3 + k).value = v));
    ws.getCell(`F${row}`).value = Math.round(40 + r() * 40 + r() * 20);
    if (s) [s[0], s[1]].forEach((v, k) => (ws.getRow(row).getCell(7 + k).value = v));
  }
  formats(ws, { 2: FMT.money0 });
  widths(ws, [11, 12, 10, 10, 9, 7, 10, 9]);
  addChartEx(ws, { type: 'waterfall', anchor: { from: 'J2', to: 'Q17' }, title: 'Cash flow', categories: 'Data!$A$5:$A$11', values: 'Data!$B$5:$B$11', subtotals: [0, 6], dataLabels: true });
  addChartEx(ws, { type: 'treemap', anchor: { from: 'S2', to: 'Z17' }, title: 'Revenue by country', categories: 'Data!$C$5:$D$11', values: 'Data!$E$5:$E$11', dataLabels: true });
  addChartEx(ws, { type: 'sunburst', anchor: { from: 'J19', to: 'Q34' }, title: 'Revenue mix', categories: 'Data!$C$5:$D$11', values: 'Data!$E$5:$E$11' });
  addChartEx(ws, { type: 'funnel', anchor: { from: 'S19', to: 'Z34' }, title: 'Conversion', categories: 'Data!$G$5:$G$8', values: 'Data!$H$5:$H$8' });
  addChartEx(ws, { type: 'histogram', anchor: { from: 'J36', to: 'Q51' }, title: 'Score distribution', values: 'Data!$F$5:$F$84', bins: 8 });
  addChartEx(ws, { type: 'pareto', anchor: { from: 'S36', to: 'Z51' }, title: 'Pareto', values: 'Data!$F$5:$F$84' });
  addChartEx(ws, { type: 'boxWhisker', anchor: { from: 'J53', to: 'Q68' }, title: 'Score spread', values: 'Data!$F$5:$F$84' });
  return wb;
}

export function pivotReport(rows = 2_000): Workbook {
  const wb = meta(createWorkbook(), 'Pivot report');
  const data = wb.addWorksheet('Sales');
  header(data, 1, ['Region', 'Product', 'Year', 'Units', 'Revenue']);
  const products = ['Laptops', 'Phones', 'Tablets', 'Monitors'];
  const r = rng(38);
  for (let i = 0; i < rows; i++) {
    const units = Math.round(1 + r() * 40);
    data.addRow([REGIONS[i % REGIONS.length], products[Math.floor(r() * products.length)], 2024 + (i % 3), units, Math.round(units * (180 + r() * 900))]);
  }
  formats(data, { 5: FMT.money0 });
  widths(data, [16, 12, 8, 8, 12]);
  const report = wb.addWorksheet('Report');
  const src = `Sales!$A$1:$E$${rows + 1}`;
  addPivotTable(report, { source: src, anchor: 'A3', name: 'RevenueByRegion', rows: ['Region'], values: [{ field: 'Revenue', numFmt: '$#,##0' }] });
  addPivotTable(report, { source: src, anchor: 'D3', name: 'UnitsByProductYear', rows: ['Product'], columns: ['Year'], filters: ['Region'], values: [{ field: 'Units' }] });
  addPivotTable(report, { source: src, anchor: 'A20', name: 'Detail', rows: ['Region', 'Product'], values: [{ field: 'Units', summary: 'average', numFmt: '0.0' }, { field: 'Revenue', summary: 'max', numFmt: '$#,##0' }] });
  wb.activeSheet = 1;
  return wb;
}

export function collaboration(): Workbook {
  const wb = meta(createWorkbook(), 'Review workbook');
  const ws = wb.addWorksheet('Review');
  addBuiltinStyles(wb, 'Title', 'Heading 2', 'Good', 'Bad', 'Neutral', 'Input', 'Note');
  addNamedStyle(wb, 'Approved stamp', { font: { bold: true, color: '#FFFFFF' }, fill: { type: 'solid', color: '#375623' }, alignment: { horizontal: 'center' } });
  ws.getCell('A1').value = 'Budget review';
  ws.getCell('A1').style = { name: 'Title' };
  ['Item', 'Budget', 'Actual', 'Status', 'Done'].forEach((h, i) => {
    const c = ws.getCell(3, i + 1);
    c.value = h;
    c.style = { name: 'Heading 2' };
  });
  const items: [string, number, number][] = [['Cloud hosting', 42_000, 39_800], ['Marketing', 65_000, 71_200], ['Travel', 18_000, 18_100], ['Hardware', 30_000, 22_400], ['Training', 12_000, 12_000]];
  items.forEach(([name, budget, actual], i) => {
    const row = 4 + i;
    ws.getCell(row, 1).value = name;
    ws.getCell(row, 2).value = budget;
    ws.getCell(row, 2).style = { name: 'Input', numFmt: '$#,##0' };
    ws.getCell(row, 3).value = actual;
    ws.getCell(row, 3).style = { numFmt: '$#,##0' };
    const over = actual / budget - 1;
    ws.getCell(row, 4).value = over > 0.05 ? 'Over' : over < -0.05 ? 'Under' : 'On track';
    ws.getCell(row, 4).style = { name: over > 0.05 ? 'Bad' : over < -0.05 ? 'Neutral' : 'Good' };
    checkbox(ws.getCell(row, 5), i % 2 === 0);
  });
  ws.getCell('A10').value = 'APPROVED';
  ws.getCell('A10').style = { name: 'Approved stamp' };
  addThreadedComment(ws, 'C5', { author: 'Finance', text: 'Marketing is 9.5% over budget — can we explain?', date: new Date('2026-11-02T09:00:00Z'), replies: [{ author: 'Marketing', text: 'Two extra campaigns approved in Q3.', date: new Date('2026-11-02T11:30:00Z') }] });
  addThreadedComment(ws, 'C7', { author: 'Finance', text: 'Hardware savings confirmed.', done: true, date: new Date('2026-11-03T08:15:00Z') });
  addShape(ws, { type: 'wedgeRoundRectCallout', anchor: { from: 'G3', to: 'J7' }, text: 'Totals reconcile with the ledger', fill: '#FFF2CC', line: { color: '#BF9000' }, font: { color: '#7F6000', bold: true } });
  addShape(ws, { type: 'rightArrow', anchor: { from: 'G9', to: 'I11' }, text: 'Next: Q1 plan', fill: '#2E75B6' });
  addTextBox(ws, { anchor: { from: 'G13', to: 'K18' }, text: 'Reviewer notes\nCheckboxes and threaded comments need Excel 365 / 2024;\nolder Excel shows TRUE/FALSE and plain notes.', font: { size: 10 } });
  widths(ws, [18, 12, 12, 11, 7]);
  return wb;
}

export function modernFormulas(): Workbook {
  const wb = meta(createWorkbook(), 'Modern formulas');
  const ws = wb.addWorksheet('Catalog');
  header(ws, 1, ['SKU', 'Photo', 'Price', 'Qty', 'Line total', 'Handling time']);
  const r = rng(40);
  for (let i = 0; i < 200; i++) {
    const row = i + 2;
    ws.getCell(row, 1).value = `SKU-${1000 + i}`;
    ws.getCell(row, 3).value = Math.round((5 + r() * 95) * 100) / 100;
    ws.getCell(row, 4).value = Math.round(1 + r() * 20);
    setDuration(ws.getCell(row, 6), Math.round((10 + r() * 500) * 60_000));
  }
  for (let i = 0; i < 5; i++) addCellImage(ws, `B${i + 2}`, thumbnailPng(['#C00000', '#2E75B6', '#70AD47', '#FFC000', '#7030A0'][i] as string, i), { alt: `Product ${i + 1}` });
  fillFormula(ws, 'E2:E201', 'C2*D2');
  ws.getCell('H1').value = 'Top 5 line totals (dynamic array)';
  ws.getCell('H2').value = { formula: 'TAKE(SORT(E2:E201,1,-1),5)', kind: 'dynamic', ref: 'H2:H6' };
  ws.getCell('J1').value = 'Unique quantities';
  ws.getCell('J2').value = { formula: 'SORT(UNIQUE(D2:D201))', kind: 'dynamic', ref: 'J2:J21' };
  formats(ws, { 3: FMT.money, 5: FMT.money });
  widths(ws, [11, 10, 9, 6, 11, 13, 2, 30, 2, 16]);
  return wb;
}

/** Password "demo" (Agile AES-256, as Excel uses). */
export async function encryptedWorkbook(): Promise<Uint8Array> {
  const wb = meta(createWorkbook(), 'Encrypted workbook');
  const ws = wb.addWorksheet('Secret');
  header(ws, 1, ['Employee', 'Salary']);
  ['Avery', 'Blake', 'Casey', 'Devon'].forEach((n, i) => ws.addRow([n, 60_000 + i * 7_500]));
  formats(ws, { 2: FMT.money0 });
  return writeXlsx(wb, { password: 'demo' });
}
