/** Demo templates for conditional formatting, notes and images (18–21). */
import { createWorkbook } from 'excel-forge';
import type { Workbook } from 'excel-forge';
import { addConditionalFormat } from 'excel-forge/conditional-formatting';
import { addNote } from 'excel-forge/comments';
import { addImage } from 'excel-forge/images';
import { CATEGORIES, employees, products, rng } from '../data';
import { logoPng, thumbnailPng } from '../png';
import { BRAND, FMT, formats, header, meta, title, widths } from './kit';

const BAD = { font: { color: '#9C0006' }, fill: { type: 'solid' as const, color: '#FFC7CE' } };
const GOOD = { font: { color: '#006100' }, fill: { type: 'solid' as const, color: '#C6EFCE' } };
const WARN = { font: { color: '#9C5700' }, fill: { type: 'solid' as const, color: '#FFEB9C' } };

export function performanceReport(): Workbook {
  const wb = meta(createWorkbook(), 'Performance report');
  const ws = wb.addWorksheet('Q3 performance', { tabColor: BRAND });
  title(ws, 'Sales performance — Q3 2026', 8, 'Data bars, icon sets, color scales and highlight rules are live: change a number and Excel re-colours it');
  header(ws, 4, ['Employee', 'Team', 'Target', 'Actual', 'Attainment', 'Deals', 'Win rate', 'Trend vs Q2']);
  const r = rng(18);
  const team = employees(40, 18);
  team.forEach((e, i) => {
    const row = 5 + i;
    const target = Math.round((80_000 + r() * 70_000) / 1000) * 1000;
    const actual = Math.round(target * (0.55 + r() * 0.75));
    ws.addRow([e.name, e.department, target, actual, { formula: `D${row}/C${row}` }, Math.round(8 + r() * 40), Math.round((0.15 + r() * 0.5) * 100) / 100, Math.round((r() - 0.4) * 40) / 100]);
  });
  const last = ws.rowCount;
  formats(ws, { 3: FMT.money0, 4: FMT.money0, 5: FMT.pct, 7: FMT.pct, 8: '+0.0%;-0.0%;0.0%' });
  widths(ws, [22, 13, 11, 11, 12, 7, 9, 12]);
  ws.freeze({ rows: 4, cols: 1 });
  addConditionalFormat(ws, `D5:D${last}`, { type: 'dataBar', color: '#5B9BD5' });
  addConditionalFormat(ws, `E5:E${last}`, { type: 'colorScale', colors: ['#F8696B', '#FFEB84', '#63BE7B'] });
  addConditionalFormat(ws, `E5:E${last}`, { type: 'cellIs', operator: 'lessThan', formulae: [0.8], style: { font: { bold: true, color: '#9C0006' } } });
  addConditionalFormat(ws, `F5:F${last}`, { type: 'top10', rank: 5, style: GOOD });
  addConditionalFormat(ws, `G5:G${last}`, { type: 'iconSet', iconSet: '3TrafficLights1', cfvo: [{ type: 'num', value: 0 }, { type: 'num', value: 0.3 }, { type: 'num', value: 0.45 }] });
  addConditionalFormat(ws, `H5:H${last}`, { type: 'iconSet', iconSet: '3Arrows', cfvo: [{ type: 'num', value: -1 }, { type: 'num', value: -0.02 }, { type: 'num', value: 0.02 }] });
  addConditionalFormat(ws, `A5:H${last}`, { type: 'expression', formula: '$E5>=1.2', style: { font: { bold: true } } });
  addNote(ws, 'E4', { text: 'Attainment = Actual / Target.\nRed text below 80%.', author: 'Sales Ops' });
  addNote(ws, 'H4', { text: 'Change in win rate versus Q2 (percentage points).', author: 'Sales Ops' });
  return wb;
}

export function inventoryAlert(): Workbook {
  const wb = meta(createWorkbook(), 'Inventory alerts');
  const ws = wb.addWorksheet('Stock levels');
  title(ws, 'Inventory alert board', 7, 'Out of stock = red, below reorder level = amber, healthy = green; duplicate SKUs and discontinued items flagged');
  header(ws, 4, ['SKU', 'Product', 'Category', 'On hand', 'Reorder at', 'Status', 'Last count']);
  const list = products(120, 19);
  const r = rng(19);
  list.forEach((p, i) => {
    const row = 5 + i;
    const sku = i === 37 ? (list[12] as typeof p).sku : p.sku; // a deliberate duplicate to flag
    const onHand = i % 17 === 0 ? 0 : p.stock;
    ws.addRow([sku, i % 23 === 0 ? `${p.name} (Discontinued)` : p.name, p.category, onHand, p.reorderLevel,
      { formula: `IF(D${row}=0,"OUT",IF(D${row}<E${row},"LOW","OK"))` }, new Date(Date.UTC(2026, 10, 1 + Math.floor(r() * 22)))]);
  });
  const last = ws.rowCount;
  formats(ws, { 4: FMT.int, 5: FMT.int, 7: FMT.dateLong });
  widths(ws, [11, 34, 16, 9, 10, 8, 13]);
  ws.freeze({ rows: 4 });
  ws.autoFilter = `A4:G${last}`;
  addConditionalFormat(ws, `A5:G${last}`, { type: 'expression', formula: '$D5=0', style: BAD, stopIfTrue: true });
  addConditionalFormat(ws, `A5:G${last}`, { type: 'expression', formula: 'AND($D5>0,$D5<$E5)', style: WARN });
  addConditionalFormat(ws, `F5:F${last}`, { type: 'cellIs', operator: 'equal', formulae: ['"OK"'], style: GOOD });
  addConditionalFormat(ws, `A5:A${last}`, { type: 'duplicateValues', style: { font: { bold: true, color: '#C00000' }, border: { bottom: { style: 'thin', color: '#C00000' } } } });
  addConditionalFormat(ws, `B5:B${last}`, { type: 'containsText', text: 'Discontinued', style: { font: { italic: true, strike: true, color: '#7F7F7F' } } });
  addConditionalFormat(ws, `G5:G${last}`, { type: 'timePeriod', timePeriod: 'last7Days', style: { font: { color: '#1F4E79', bold: true } } });
  addNote(ws, 'A4', { text: 'Duplicate SKUs are outlined in red — fix them before the next count.', author: 'Warehouse' });
  return wb;
}

export function companyLogo(): Workbook {
  const wb = meta(createWorkbook(), 'Letterhead with logo');
  const ws = wb.addWorksheet('Letterhead');
  ws.view.showGridLines = false;
  addImage(ws, { data: logoPng(160), anchor: { from: { cell: 'A1', offsetX: 8, offsetY: 8 } }, size: { width: 80, height: 80 }, name: 'Logo', description: 'Example Co. logo' });
  ws.getRow(1).height = 36;
  ws.getRow(2).height = 36;
  ws.mergeCells('C1:F1');
  ws.getCell('C1').value = 'Example Co.';
  ws.getCell('C1').style = { font: { bold: true, size: 22, color: BRAND }, alignment: { vertical: 'bottom' } };
  ws.mergeCells('C2:F2');
  ws.getCell('C2').value = '221B Market Street · Austin, TX 78701 · example.com';
  ws.getCell('C2').style = { font: { color: '#595959' }, alignment: { vertical: 'top' } };
  ws.getCell('A5').value = 'Monthly operations summary — November 2026';
  ws.getCell('A5').font = { bold: true, size: 14 };
  header(ws, 7, ['Metric', 'October', 'November', 'Change']);
  const rows: [string, number, number][] = [['Orders shipped', 4120, 4688], ['On-time delivery', 0.94, 0.962], ['Returns', 133, 118], ['Support tickets', 812, 744], ['NPS', 41, 46]];
  rows.forEach(([m, a, b], i) => {
    const r = 8 + i;
    ws.addRow([m, a, b, { formula: `IF(B${r}=0,0,C${r}/B${r}-1)` }]);
    if (m === 'On-time delivery') for (const c of [2, 3]) ws.getCell(r, c).numFmt = FMT.pct;
    else for (const c of [2, 3]) ws.getCell(r, c).numFmt = FMT.int;
    ws.getCell(r, 4).numFmt = '+0.0%;-0.0%';
  });
  widths(ws, [20, 12, 12, 10, 12, 12]);
  addImage(ws, { data: logoPng(64, '#548235', '#A9D18E'), anchor: { x: 520, y: 260 }, size: { width: 32, height: 32 }, description: 'Approved stamp' });
  return wb;
}

export function productCatalog(): Workbook {
  const wb = meta(createWorkbook(), 'Product catalog');
  const ws = wb.addWorksheet('Catalog');
  title(ws, 'Product catalog 2026', 5, 'One thumbnail per row, anchored to its cell');
  header(ws, 4, ['Image', 'SKU', 'Product', 'Category', 'Price']);
  const palette = ['#C55A11', '#2E75B6', '#548235', '#7030A0', '#BF8F00', '#1F4E79', '#C00000'];
  const list = products(40, 21);
  list.forEach((p, i) => {
    const row = 5 + i;
    ws.addRow([null, p.sku, p.name, p.category, p.price]);
    ws.getRow(row).height = 40;
    const ci = CATEGORIES.indexOf(p.category);
    addImage(ws, { data: thumbnailPng(palette[ci % palette.length] as string, ci), anchor: { from: { cell: `A${row}`, offsetX: 10, offsetY: 3 } }, size: { width: 48, height: 48 }, description: `${p.category} icon` });
  });
  for (let r = 5; r <= ws.rowCount; r++) for (let c = 2; c <= 5; c++) ws.getCell(r, c).alignment = { vertical: 'center' };
  formats(ws, { 5: FMT.money });
  widths(ws, [10, 12, 32, 16, 10]);
  ws.freeze({ rows: 4 });
  return wb;
}
