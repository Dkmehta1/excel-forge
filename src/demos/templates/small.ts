/** Small-data demo templates (tens to a few thousand rows). Built only with our package. */
import { createWorkbook, timeToSerial } from 'excel-forge';
import type { CellValue, Style, Workbook } from 'excel-forge';
import { addDataValidation } from 'excel-forge/validation';
import { addTable } from 'excel-forge/tables';
import { protectSheet } from 'excel-forge/protection';
import { addNote } from 'excel-forge/comments';
import { addSparklines } from 'excel-forge/sparklines';
import { PaperSize, addRowBreak, setPageSetup, setPrintArea, setPrintTitles } from 'excel-forge/print';
import {
  CATEGORIES, DEPARTMENTS, EXPENSE_CATEGORIES, MONTH_NAMES, PAYMENT_METHODS, REGIONS,
  customers, employees, expenses, monthlyMetrics, orders, products,
} from '../data';
import { BRAND, BRAND_LIGHT, FMT, band, col, formats, header, headerStyle, inputStyle, meta, title, totalStyle, widths } from './kit';

// ------------------------------------------------------------------ 01–04 basics

export function basicWorkbook(): Workbook {
  const wb = meta(createWorkbook(), 'Basic workbook');
  const ws = wb.addWorksheet('Value types');
  title(ws, 'Every basic cell type', 3, 'Strings, numbers, dates, booleans, formulas, errors, hyperlinks and rich text');
  header(ws, 4, ['Type', 'Value', 'Notes']);
  const rows: [string, CellValue, string, string?][] = [
    ['Text', 'Quarterly planning notes', 'Shared string'],
    ['Integer', 1250, 'Number'],
    ['Decimal', 3.14159265358979, 'Full double precision'],
    ['Negative', -4875.5, 'Red when negative', FMT.moneyNeg],
    ['Currency', 1999.99, 'Number format', FMT.money],
    ['Percent', 0.1875, 'Stored as 0.1875', FMT.pct],
    ['Date', new Date(Date.UTC(2026, 10, 23)), 'Excel serial date', FMT.dateLong],
    ['Date & time', new Date(Date.UTC(2026, 10, 23, 14, 45)), 'Serial with fraction', 'yyyy-mm-dd hh:mm'],
    ['Time of day', timeToSerial(9, 30), 'Day fraction', FMT.time],
    ['Duration', timeToSerial(37, 15), 'Elapsed hours', '[h]:mm'],
    ['Boolean', true, 'TRUE / FALSE'],
    ['Formula', { formula: 'B6*2', result: 2500 }, 'Cached result + recalculation on open'],
    ['Error', { error: '#N/A' }, 'Error value'],
    ['Hyperlink', { text: 'Open example.com', hyperlink: 'https://example.com', tooltip: 'External link' }, 'External link'],
    ['Internal link', { text: 'Jump to Notes!A1', hyperlink: '#Notes!A1' }, 'Link inside the workbook'],
    ['Rich text', { richText: [{ text: 'Bold ', font: { bold: true } }, { text: 'italic ', font: { italic: true } }, { text: 'red', font: { color: '#C00000' } }] }, 'Runs with own fonts'],
    ['Multi-line', 'Line one\nLine two\nLine three', 'Wrap text'],
  ];
  for (const [type, value, note, fmt] of rows) {
    const r = ws.addRow([type, value, note]);
    if (fmt) r.getCell(2).numFmt = fmt;
  }
  ws.getCell(`B${ws.rowCount}`).alignment = { wrapText: true, vertical: 'top' };
  widths(ws, [16, 34, 38]);
  ws.getRow(5 + rows.findIndex((r) => r[0] === 'Hyperlink')).getCell(2).font = { color: '#0563C1', underline: true };
  const notes = wb.addWorksheet('Notes');
  notes.getCell('A1').value = 'Internal hyperlinks land here.';
  return wb;
}

export function multipleSheets(): Workbook {
  const wb = meta(createWorkbook(), 'Multiple sheets');
  const cs = customers(50);
  const ps = products(30);
  const os = orders(200);

  const summary = wb.addWorksheet('Summary', { tabColor: BRAND });
  const cust = wb.addWorksheet('Customers', { tabColor: '#548235' });
  const prod = wb.addWorksheet('Products', { tabColor: '#BF8F00' });
  const ord = wb.addWorksheet('Orders', { tabColor: '#C55A11' });

  header(cust, 1, ['ID', 'Name', 'Email', 'City', 'Country', 'Segment']);
  for (const c of cs) cust.addRow([c.id, c.name, c.email, c.city, c.country, c.segment]);
  widths(cust, [12, 22, 32, 14, 18, 12]);

  header(prod, 1, ['SKU', 'Product', 'Category', 'Price']);
  for (const p of ps) prod.addRow([p.sku, p.name, p.category, p.price]);
  formats(prod, { 4: FMT.money });
  widths(prod, [12, 30, 16, 10]);

  header(ord, 1, ['Order', 'Date', 'Customer', 'Region', 'Product', 'Qty', 'Unit price', 'Line total']);
  os.forEach((o, i) => {
    const r = i + 2;
    ord.addRow([o.id, o.date, o.customer, o.region, o.product, o.quantity, o.unitPrice, { formula: `F${r}*G${r}` }]);
  });
  formats(ord, { 2: FMT.date, 7: FMT.money, 8: FMT.money });
  widths(ord, [12, 12, 22, 20, 30, 6, 12, 12]);

  title(summary, 'Workbook summary', 3, 'Formulas reference the other sheets');
  header(summary, 4, ['Metric', 'Value', 'Formula']);
  const metrics: [string, string, string?][] = [
    ['Customers', 'COUNTA(Customers!A2:A51)'],
    ['Products', 'COUNTA(Products!A2:A31)'],
    ['Orders', 'COUNTA(Orders!A2:A201)'],
    ['Units sold', 'SUM(Orders!F2:F201)', FMT.int],
    ['Revenue', 'SUM(Orders!H2:H201)', FMT.money],
    ['Average order', 'AVERAGE(Orders!H2:H201)', FMT.money],
    ['Largest order', 'MAX(Orders!H2:H201)', FMT.money],
  ];
  for (const [label, f, fmt] of metrics) {
    const r = summary.addRow([label, { formula: f }, `=${f}`]);
    if (fmt) r.getCell(2).numFmt = fmt;
  }
  widths(summary, [18, 16, 34]);
  return wb;
}

export function customerList(): Workbook {
  const wb = meta(createWorkbook(), 'Customer list');
  const ws = wb.addWorksheet('Customers');
  header(ws, 1, ['Customer ID', 'Name', 'Email', 'Phone', 'City', 'Country', 'Segment', 'Customer since', 'Status', 'Lifetime value']);
  for (const c of customers(250)) {
    ws.addRow([c.id, c.name, { text: c.email, hyperlink: `mailto:${c.email}` }, c.phone, c.city, c.country, c.segment, c.joined, c.status, c.lifetimeValue]);
  }
  formats(ws, { 8: FMT.dateLong, 10: FMT.money });
  widths(ws, [13, 22, 32, 17, 14, 20, 12, 15, 10, 15]);
  ws.freeze({ rows: 1, cols: 2 });
  ws.autoFilter = `A1:J${ws.rowCount}`;
  return wb;
}

export function productList(): Workbook {
  const wb = meta(createWorkbook(), 'Product list');
  const ws = wb.addWorksheet('Products');
  header(ws, 1, ['SKU', 'Product', 'Category', 'Supplier', 'Price', 'Cost', 'Margin', 'In stock', 'Reorder at', 'Stock value', 'Action']);
  products(150).forEach((p, i) => {
    const r = i + 2;
    ws.addRow([
      p.sku, p.name, p.category, p.supplier, p.price, p.cost,
      { formula: `IF(E${r}=0,0,(E${r}-F${r})/E${r})` }, p.stock, p.reorderLevel,
      { formula: `H${r}*F${r}` }, { formula: `IF(H${r}<I${r},"Reorder","OK")` },
    ]);
  });
  formats(ws, { 5: FMT.money, 6: FMT.money, 7: FMT.pct, 8: FMT.int, 9: FMT.int, 10: FMT.money });
  widths(ws, [11, 30, 16, 22, 10, 10, 9, 9, 10, 13, 9]);
  ws.freeze({ rows: 1 });
  ws.autoFilter = `A1:K${ws.rowCount}`;
  return wb;
}

// ------------------------------------------------------------------ 05–08 styling

export function styledReport(): Workbook {
  const wb = meta(createWorkbook(), 'Styled sales report');
  const ws = wb.addWorksheet('Regional sales', { tabColor: BRAND });
  title(ws, 'Regional sales — FY2026', 7, 'Units and revenue by region and quarter (USD)');
  header(ws, 4, ['Region', 'Q1', 'Q2', 'Q3', 'Q4', 'Total', 'Share']);
  const base = [412_300, 388_150, 264_900, 141_200, 97_450];
  REGIONS.forEach((region, i) => {
    const r = 5 + i;
    const q = base[i] as number;
    ws.addRow([region, q, Math.round(q * 1.06), Math.round(q * 1.11), Math.round(q * 1.24), { formula: `SUM(B${r}:E${r})` }, { formula: `F${r}/$F$10` }]);
  });
  const total = ws.addRow(['Total', ...[2, 3, 4, 5, 6].map((c) => ({ formula: `SUM(${col(c)}5:${col(c)}9)` })), { formula: 'SUM(G5:G9)' }]);
  total.style = { ...totalStyle, fill: { type: 'solid', color: BRAND_LIGHT } };
  formats(ws, { 2: FMT.money0, 3: FMT.money0, 4: FMT.money0, 5: FMT.money0, 6: FMT.money0, 7: FMT.pct });
  band(ws, 6, 9, 7);
  for (let r = 5; r <= 9; r++) ws.getCell(r, 1).font = { bold: true, color: BRAND };
  ws.getCell('A12').value = {
    richText: [
      { text: 'Note: ', font: { bold: true } },
      { text: 'Q4 includes the holiday campaign. ' },
      { text: 'Figures are unaudited.', font: { italic: true, color: '#C00000' } },
    ],
  };
  ws.mergeCells('A12:G12');
  ws.getCell('I4').value = 'Style showcase';
  ws.getCell('I4').style = headerStyle;
  const demo: [string, Style][] = [
    ['Gradient fill', { fill: { type: 'gradient', degree: 90, stops: [{ position: 0, color: '#FFFFFF' }, { position: 1, color: '#9BC2E6' }] } }],
    ['Pattern fill', { fill: { type: 'pattern', pattern: 'lightTrellis', fgColor: '#F4B183', bgColor: '#FFFFFF' } }],
    ['Thick red border', { border: { left: { style: 'thick', color: '#C00000' }, right: { style: 'thick', color: '#C00000' }, top: { style: 'thick', color: '#C00000' }, bottom: { style: 'thick', color: '#C00000' } } }],
    ['Dashed + double', { border: { top: { style: 'dashed' }, bottom: { style: 'double' } } }],
    ['Rotated 45°', { alignment: { textRotation: 45, horizontal: 'center' } }],
    ['Indented ×2', { alignment: { indent: 2 } }],
    ['Strike + underline', { font: { strike: true, underline: 'double' } }],
    ['Superscript x²', { font: { vertAlign: 'superscript' } }],
    ['Georgia 14 italic', { font: { name: 'Georgia', size: 14, italic: true } }],
  ];
  demo.forEach(([text, style], i) => {
    const c = ws.getCell(5 + i, 9);
    c.value = text;
    c.style = style;
    ws.getRow(5 + i).height = 24;
  });
  widths(ws, [22, 13, 13, 13, 13, 15, 9, 3, 22]);
  ws.view.showGridLines = false;
  return wb;
}

export function financialReport(): Workbook {
  const wb = meta(createWorkbook(), 'Profit and loss FY2026');
  const ws = wb.addWorksheet('P&L 2026', { tabColor: '#548235' });
  title(ws, 'Profit & loss statement — FY2026', 14, 'All amounts in USD; negative values in red');
  header(ws, 4, ['Line item', ...MONTH_NAMES, 'FY total']);
  const m = monthlyMetrics(2026, 1);
  const line = (label: string, values: (number | string)[], bold = false, fmt: string = FMT.moneyNeg): void => {
    const cells = values.map((v) => (typeof v === 'string' ? { formula: v } : v));
    const row = ws.addRow([label, ...cells]);
    if (bold) row.style = { font: { bold: true }, border: { top: { style: 'thin' } } };
    for (let c = 2; c <= 14; c++) row.getCell(c).numFmt = fmt;
  };
  const months = Array.from({ length: 12 }, (_, i) => i);
  const sumRow = (r: number): string => `SUM(B${r}:M${r})`;
  line('Revenue', [...months.map((i) => m[i]!.revenue), sumRow(5)]);
  line('Cost of goods sold', [...months.map((i) => -m[i]!.cost), sumRow(6)]);
  line('Gross profit', [...months.map((i) => `${col(i + 2)}5+${col(i + 2)}6`), sumRow(7)], true);
  line('Gross margin', [...months.map((i) => `IF(${col(i + 2)}5=0,0,${col(i + 2)}7/${col(i + 2)}5)`), 'IF(N5=0,0,N7/N5)'], false, FMT.pct);
  const opex: [string, number][] = [['Salaries', 0.16], ['Marketing', 0], ['Rent & facilities', 0.035], ['Software', 0.018], ['Travel', 0.009]];
  for (const [name, share] of opex) {
    line(name, [...months.map((i) => -(name === 'Marketing' ? m[i]!.marketing : Math.round(m[i]!.revenue * share))), sumRow(ws.rowCount + 1)]);
  }
  line('Total operating expenses', [...months.map((i) => `SUM(${col(i + 2)}9:${col(i + 2)}13)`), sumRow(14)], true);
  line('EBITDA', [...months.map((i) => `${col(i + 2)}7+${col(i + 2)}14`), sumRow(15)], true);
  line('EBITDA margin', [...months.map((i) => `IF(${col(i + 2)}5=0,0,${col(i + 2)}15/${col(i + 2)}5)`), 'IF(N5=0,0,N15/N5)'], false, FMT.pct);
  ws.getRow(15).style = { font: { bold: true, color: '#FFFFFF' }, fill: { type: 'solid', color: BRAND } };
  addNote(ws, 'A15', { text: 'EBITDA = gross profit + operating expenses (expenses are negative).', author: 'Finance' });
  widths(ws, [26, ...months.map(() => 11), 13]);
  ws.freeze({ rows: 4, cols: 1 });
  setPageSetup(ws, { orientation: 'landscape', paperSize: PaperSize.A4, fitToWidth: 1, fitToHeight: 0, footer: { odd: '&LP&&L FY2026&RPage &P of &N' } });
  return wb;
}

export function invoice(): Workbook {
  const wb = meta(createWorkbook(), 'Invoice INV-2026-0142');
  const ws = wb.addWorksheet('Invoice');
  widths(ws, [44, 10, 14, 16]);
  ws.view.showGridLines = false;
  ws.mergeCells('A1:B1');
  ws.getCell('A1').value = 'Example Co.';
  ws.getCell('A1').style = { font: { bold: true, size: 20, color: BRAND } };
  ws.getCell('A2').value = '221B Market Street, Suite 400 · Austin, TX 78701';
  ws.getCell('A3').value = 'billing@example.com · +1 555 010 2026';
  for (const a of ['A2', 'A3']) ws.getCell(a).font = { color: '#595959' };
  ws.getCell('D1').value = 'INVOICE';
  ws.getCell('D1').style = { font: { bold: true, size: 20, color: '#7F7F7F' }, alignment: { horizontal: 'right' } };

  const meta2: [string, unknown, string?][] = [
    ['Invoice #', 'INV-2026-0142'],
    ['Invoice date', new Date(Date.UTC(2026, 10, 23)), FMT.dateLong],
    ['Due date', { formula: 'D6+30' }, FMT.dateLong],
    ['Customer ID', 'CUS-00042'],
  ];
  meta2.forEach(([label, value, fmt], i) => {
    const r = 5 + i;
    ws.getCell(`C${r}`).value = label;
    ws.getCell(`C${r}`).style = { font: { bold: true }, alignment: { horizontal: 'right' } };
    ws.getCell(`D${r}`).value = value as never;
    ws.getCell(`D${r}`).alignment = { horizontal: 'right' };
    if (fmt) ws.getCell(`D${r}`).numFmt = fmt;
  });
  ws.getCell('A5').value = 'Bill to';
  ws.getCell('A5').font = { bold: true, color: BRAND };
  ['Grace Hopper', 'Hopper Analytics Ltd.', '12 Harbour Road', 'Vancouver, BC V6B 1A1, Canada'].forEach((t, i) => (ws.getCell(`A${6 + i}`).value = t));

  header(ws, 11, ['Description', 'Qty', 'Unit price', 'Amount']);
  const items: [string, number, number][] = [
    ['Ergonomic Chair — mesh back', 4, 349], ['Standing Desk 160×80', 4, 529], ['27" 4K Monitor', 8, 289.99],
    ['USB-C Dock', 8, 129.5], ['Wireless Mouse', 8, 24.99], ['Mechanical Keyboard', 8, 89],
    ['On-site installation (hours)', 6, 85], ['Delivery & packaging', 1, 120],
  ];
  items.forEach(([d, q, p], i) => {
    const r = 12 + i;
    ws.addRow([d, q, p, { formula: `ROUND(B${r}*C${r},2)` }]);
    if (i % 2) for (let c = 1; c <= 4; c++) ws.getCell(r, c).fill = { type: 'solid', color: '#F2F2F2' };
  });
  const last = 11 + items.length;
  formats(ws, { 3: FMT.money, 4: FMT.money });
  ws.getCell('D6').numFmt = FMT.dateLong;
  ws.getCell('D7').numFmt = FMT.dateLong;
  const sums: [string, string, string?][] = [
    ['Subtotal', `SUM(D12:D${last})`],
    ['Tax rate', '0.0825', FMT.pct],
    ['Tax', `ROUND(D${last + 2}*D${last + 3},2)`],
    ['Total due', `D${last + 2}+D${last + 4}`],
  ];
  sums.forEach(([label, f, fmt], i) => {
    const r = last + 2 + i;
    ws.getCell(`C${r}`).value = label;
    ws.getCell(`C${r}`).style = { font: { bold: true }, alignment: { horizontal: 'right' } };
    ws.getCell(`D${r}`).value = label === 'Tax rate' ? 0.0825 : { formula: f };
    if (fmt) ws.getCell(`D${r}`).numFmt = fmt;
  });
  ws.getCell(`C${last + 5}`).style = { font: { bold: true, size: 13 }, alignment: { horizontal: 'right' } };
  ws.getCell(`D${last + 5}`).style = { font: { bold: true, size: 13, color: '#FFFFFF' }, fill: { type: 'solid', color: BRAND }, numFmt: FMT.money };
  ws.getCell(`A${last + 8}`).value = 'Payment terms: Net 30. Please include the invoice number with your payment.';
  ws.getCell(`A${last + 9}`).value = 'Thank you for your business!';
  ws.getCell(`A${last + 9}`).font = { italic: true, color: BRAND };
  setPageSetup(ws, { paperSize: PaperSize.Letter, fitToWidth: 1, fitToHeight: 1, horizontalCentered: true, margins: { left: 0.5, right: 0.5 } });
  setPrintArea(ws, `A1:D${last + 9}`);
  return wb;
}

export function employeeReport(): Workbook {
  const wb = meta(createWorkbook(), 'Employee report');
  const sum = wb.addWorksheet('By department', { tabColor: BRAND });
  const ws = wb.addWorksheet('Employees');
  const list = employees(180);
  header(ws, 1, ['Employee ID', 'Name', 'Email', 'Department', 'Title', 'Hire date', 'Salary', 'Rating', 'Remote', 'City']);
  for (const e of list) ws.addRow([e.id, e.name, e.email, e.department, e.title, e.hireDate, e.salary, e.rating, e.remote, e.city]);
  formats(ws, { 6: FMT.date, 7: FMT.money0, 8: '0.0' });
  widths(ws, [12, 22, 32, 13, 24, 12, 11, 8, 8, 14]);
  ws.freeze({ rows: 1 });
  ws.autoFilter = `A1:J${ws.rowCount}`;
  const n = ws.rowCount;

  title(sum, 'Headcount & payroll by department', 6, 'Live formulas over the Employees sheet');
  header(sum, 4, ['Department', 'Headcount', 'Average salary', 'Total payroll', 'Average rating', 'Remote %']);
  DEPARTMENTS.forEach((d, i) => {
    const r = 5 + i;
    sum.addRow([
      d,
      { formula: `COUNTIF(Employees!$D$2:$D$${n},A${r})` },
      { formula: `IFERROR(AVERAGEIF(Employees!$D$2:$D$${n},A${r},Employees!$G$2:$G$${n}),0)` },
      { formula: `SUMIF(Employees!$D$2:$D$${n},A${r},Employees!$G$2:$G$${n})` },
      { formula: `IFERROR(AVERAGEIF(Employees!$D$2:$D$${n},A${r},Employees!$H$2:$H$${n}),0)` },
      { formula: `IF(B${r}=0,0,COUNTIFS(Employees!$D$2:$D$${n},A${r},Employees!$I$2:$I$${n},TRUE)/B${r})` },
    ]);
  });
  const t = 5 + DEPARTMENTS.length;
  sum.addRow(['Company', { formula: `SUM(B5:B${t - 1})` }, { formula: `AVERAGE(Employees!G2:G${n})` }, { formula: `SUM(D5:D${t - 1})` }, { formula: `AVERAGE(Employees!H2:H${n})` }, { formula: `COUNTIF(Employees!I2:I${n},TRUE)/B${t}` }]).style = totalStyle;
  formats(sum, { 3: FMT.money0, 4: FMT.money0, 5: '0.00', 6: FMT.pct });
  widths(sum, [18, 12, 16, 16, 15, 11]);
  return wb;
}

// ------------------------------------------------------------------ 09–12 formulas

export function salesCalculation(): Workbook {
  const wb = meta(createWorkbook(), 'Sales calculation');
  const ws = wb.addWorksheet('Order lines');
  header(ws, 1, ['Order', 'Date', 'Product', 'Qty', 'Unit price', 'Discount', 'Subtotal', 'Discount amt', 'Tax (8%)', 'Total', 'Size']);
  const list = orders(300, 9);
  list.forEach((o, i) => {
    const r = i + 2;
    ws.addRow([
      o.id, o.date, o.product, o.quantity, o.unitPrice, o.discount,
      { formula: `D${r}*E${r}` }, { formula: `ROUND(G${r}*F${r},2)` }, { formula: `ROUND((G${r}-H${r})*0.08,2)` },
      { formula: `G${r}-H${r}+I${r}` }, { formula: `IF(J${r}>=1000,"Large",IF(J${r}>=250,"Medium","Small"))` },
    ]);
  });
  const n = ws.rowCount;
  formats(ws, { 2: FMT.date, 5: FMT.money, 6: '0%', 7: FMT.money, 8: FMT.money, 9: FMT.money, 10: FMT.money });
  widths(ws, [12, 12, 30, 6, 11, 9, 12, 12, 11, 12, 8]);
  ws.freeze({ rows: 1 });

  const s = wb.addWorksheet('Summary', { tabColor: BRAND });
  wb.moveWorksheet(s, 0);
  title(s, 'Sales calculations', 3, 'SUM, AVERAGE, COUNT, MIN, MAX, IF, AND, OR, NOT, ROUND over the order lines');
  header(s, 4, ['Calculation', 'Result', 'Formula']);
  const calcs: [string, string, string?][] = [
    ['Total revenue', `SUM('Order lines'!J2:J${n})`, FMT.money],
    ['Average order', `ROUND(AVERAGE('Order lines'!J2:J${n}),2)`, FMT.money],
    ['Smallest order', `MIN('Order lines'!J2:J${n})`, FMT.money],
    ['Largest order', `MAX('Order lines'!J2:J${n})`, FMT.money],
    ['Order count', `COUNT('Order lines'!J2:J${n})`],
    ['Products listed', `COUNTA('Order lines'!C2:C${n})`],
    ['Large orders', `COUNTIF('Order lines'!K2:K${n},"Large")`],
    ['Discounted lines', `COUNTIF('Order lines'!F2:F${n},">0")`],
    ['Revenue target met?', 'IF(B5>=500000,"Yes","No")'],
    ['Healthy mix?', 'IF(AND(B11>10,B12<B9),"Yes","No")'],
    ['Needs review?', 'IF(OR(B7<5,NOT(B13="Yes")),"Review","OK")'],
  ];
  for (const [label, f, fmt] of calcs) {
    const r = s.addRow([label, { formula: f }, `=${f}`]);
    if (fmt) r.getCell(2).numFmt = fmt;
  }
  widths(s, [22, 16, 52]);
  return wb;
}

export function expenseCalculation(): Workbook {
  const wb = meta(createWorkbook(), 'Expense report');
  const summary = wb.addWorksheet('Summary', { tabColor: BRAND });
  const ws = wb.addWorksheet('Expenses');
  header(ws, 1, ['Date', 'Category', 'Vendor', 'Description', 'Employee', 'Amount', 'Approved']);
  for (const e of expenses(400)) ws.addRow([e.date, e.category, e.vendor, e.description, e.employee, e.amount, e.approved]);
  const n = ws.rowCount;
  formats(ws, { 1: FMT.date, 6: FMT.money });
  widths(ws, [12, 12, 20, 34, 20, 12, 10]);
  ws.freeze({ rows: 1 });
  ws.autoFilter = `A1:G${n}`;

  title(summary, 'Expenses by category — Jan–Oct 2026', 6);
  header(summary, 3, ['Category', 'Count', 'Total', 'Average', 'Share', 'Unapproved']);
  EXPENSE_CATEGORIES.forEach((c, i) => {
    const r = 4 + i;
    summary.addRow([
      c,
      { formula: `COUNTIF(Expenses!$B$2:$B$${n},A${r})` },
      { formula: `SUMIF(Expenses!$B$2:$B$${n},A${r},Expenses!$F$2:$F$${n})` },
      { formula: `IF(B${r}=0,0,C${r}/B${r})` },
      { formula: `C${r}/$C$${4 + EXPENSE_CATEGORIES.length}` },
      { formula: `COUNTIFS(Expenses!$B$2:$B$${n},A${r},Expenses!$G$2:$G$${n},FALSE)` },
    ]);
  });
  const t = 4 + EXPENSE_CATEGORIES.length;
  summary.addRow(['Total', { formula: `SUM(B4:B${t - 1})` }, { formula: `SUM(C4:C${t - 1})` }, { formula: `IF(B${t}=0,0,C${t}/B${t})` }, { formula: `SUM(E4:E${t - 1})` }, { formula: `SUM(F4:F${t - 1})` }]).style = totalStyle;
  formats(summary, { 3: FMT.money, 4: FMT.money, 5: FMT.pct });
  widths(summary, [16, 9, 14, 12, 9, 12]);
  return wb;
}

export function monthlySummary(): Workbook {
  const wb = meta(createWorkbook(), 'Monthly summary 2024–2026');
  const ws = wb.addWorksheet('Monthly');
  title(ws, 'Monthly business summary', 10, '36 months of revenue, profit, growth and customers');
  header(ws, 4, ['Month', 'Revenue', 'Cost', 'Gross profit', 'Margin', 'MoM growth', 'YTD revenue', 'New customers', 'Churned', 'Net adds']);
  monthlyMetrics(2024, 3).forEach((m, i) => {
    const r = 5 + i;
    const first = i % 12 === 0;
    ws.addRow([
      m.month, m.revenue, m.cost,
      { formula: `B${r}-C${r}` }, { formula: `ROUND(D${r}/B${r},4)` },
      i === 0 ? null : { formula: `ROUND((B${r}-B${r - 1})/B${r - 1},4)` },
      { formula: first ? `B${r}` : `G${r - 1}+B${r}` },
      m.newCustomers, m.churned, { formula: `H${r}-I${r}` },
    ]);
  });
  formats(ws, { 1: FMT.month, 2: FMT.money0, 3: FMT.money0, 4: FMT.money0, 5: FMT.pct, 6: '0.0%;[Red]-0.0%', 7: FMT.money0, 8: FMT.int, 9: FMT.int, 10: '#,##0;[Red]-#,##0' });
  band(ws, 6, ws.rowCount, 10);
  widths(ws, [11, 13, 13, 13, 9, 11, 14, 13, 9, 9, 3, 26]);
  ws.freeze({ rows: 4, cols: 1 });
  ws.getCell('L3').value = 'Revenue / margin / net adds trend';
  ws.getCell('L3').font = { italic: true, color: '#595959' };
  addSparklines(ws, { sparklines: [{ data: `B5:B${ws.rowCount}`, location: 'L4' }], markers: false, high: true, low: true, color: '#1F4E79' });
  addSparklines(ws, { sparklines: [{ data: `E5:E${ws.rowCount}`, location: 'L5' }], color: '#548235' });
  addSparklines(ws, { type: 'column', sparklines: [{ data: `J5:J${ws.rowCount}`, location: 'L6' }], negative: true });
  for (const r of [4, 5, 6]) ws.getRow(r).height = 28;
  return wb;
}

export function dashboardData(): Workbook {
  const wb = meta(createWorkbook(), 'Dashboard data');
  const kpi = wb.addWorksheet('KPIs', { tabColor: BRAND });
  const data = wb.addWorksheet('Orders');
  const regions = wb.addWorksheet('Regions');
  const prices = wb.addWorksheet('Price list');

  header(data, 1, ['Order', 'Date', 'Region', 'SKU', 'Product', 'Qty', 'Unit price', 'Revenue']);
  orders(500, 12).forEach((o, i) => {
    const r = i + 2;
    data.addRow([o.id, o.date, o.region, o.sku, o.product, o.quantity, o.unitPrice, { formula: `F${r}*G${r}` }]);
  });
  const n = data.rowCount;
  formats(data, { 2: FMT.date, 7: FMT.money, 8: FMT.money });
  widths(data, [12, 12, 20, 11, 30, 6, 11, 12]);

  header(regions, 1, ['Region', 'Revenue', 'Orders']);
  REGIONS.forEach((reg, i) => {
    const r = i + 2;
    regions.addRow([reg, { formula: `SUMIF(Orders!$C$2:$C$${n},A${r},Orders!$H$2:$H$${n})` }, { formula: `COUNTIF(Orders!$C$2:$C$${n},A${r})` }]);
  });
  formats(regions, { 2: FMT.money });
  widths(regions, [22, 14, 9]);

  header(prices, 1, ['SKU', 'Product', 'Price']);
  for (const p of products(80, 13)) prices.addRow([p.sku, p.name, p.price]);
  formats(prices, { 3: FMT.money });
  widths(prices, [11, 30, 10]);
  // A horizontal lookup table for HLOOKUP
  prices.getCell('E1').value = 'Quarter';
  ['Q1', 'Q2', 'Q3', 'Q4'].forEach((q, i) => {
    prices.getCell(1, 6 + i).value = q;
    prices.getCell(2, 6 + i).value = [0.22, 0.24, 0.25, 0.29][i] as number;
  });
  prices.getCell('E2').value = 'Target share';

  title(kpi, 'Sales dashboard', 3, 'Every value is a live formula');
  header(kpi, 4, ['KPI', 'Value', 'Formula']);
  const rows: [string, string, string?][] = [
    ['Total revenue', `SUM(Orders!H2:H${n})`, FMT.money],
    ['Orders', `COUNTA(Orders!A2:A${n})`, FMT.int],
    ['Average order value', `ROUND(AVERAGE(Orders!H2:H${n}),2)`, FMT.money],
    ['Best region', 'INDEX(Regions!A2:A6,MATCH(MAX(Regions!B2:B6),Regions!B2:B6,0))'],
    ['Best region revenue', 'MAX(Regions!B2:B6)', FMT.money],
    ['Price of first SKU (VLOOKUP)', "VLOOKUP(Orders!D2,'Price list'!A2:C81,3,FALSE)", FMT.money],
    ['Q4 target share (HLOOKUP)', "HLOOKUP(\"Q4\",'Price list'!F1:I2,2,FALSE)", FMT.pct],
    ['SKU prefix (LEFT)', 'LEFT(Orders!D2,3)'],
    ['SKU number (RIGHT)', 'RIGHT(Orders!D2,4)'],
    ['Order digits (MID)', 'MID(Orders!A2,4,7)'],
    ['Product name length (LEN)', 'LEN(Orders!E2)'],
    ['Report label (CONCAT, Excel 2019+)', 'CONCAT("Orders through ",TEXT(MAX(Orders!B2:B' + n + '),"d mmm yyyy"))'],
    ['Report label (& operator, any Excel)', '"Orders through "&TEXT(MAX(Orders!B2:B' + n + '),"d mmm yyyy")'],
    ['Today (TODAY)', 'TODAY()', FMT.dateLong],
    ['Generated at (NOW)', 'NOW()', 'yyyy-mm-dd hh:mm'],
  ];
  for (const [label, f, fmt] of rows) {
    const r = kpi.addRow([label, { formula: f }, `=${f}`]);
    if (fmt) r.getCell(2).numFmt = fmt;
  }
  widths(kpi, [28, 22, 70]);
  return wb;
}

// ------------------------------------------------------------------ 13–15 tables

export function salesTable(): Workbook {
  const wb = meta(createWorkbook(), 'Sales table');
  const ws = wb.addWorksheet('Sales');
  const list = orders(120, 13);
  ws.addRow(['Order', 'Date', 'Customer', 'Region', 'Category', 'Qty', 'Unit price', 'Revenue']);
  list.forEach((o, i) => ws.addRow([o.id, o.date, o.customer, o.region, o.category, o.quantity, o.unitPrice, { formula: `F${i + 2}*G${i + 2}` }]));
  const last = ws.rowCount + 1; // totals row
  addTable(ws, {
    name: 'SalesData',
    ref: `A1:H${last}`,
    totalsRow: true,
    columns: [
      { name: 'Order', totalsRowLabel: 'Total' }, { name: 'Date' }, { name: 'Customer' }, { name: 'Region' },
      { name: 'Category' }, { name: 'Qty', totalsRowFunction: 'sum' }, { name: 'Unit price', totalsRowFunction: 'average' },
      { name: 'Revenue', totalsRowFunction: 'sum' },
    ],
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
  });
  formats(ws, { 2: FMT.date, 7: FMT.money, 8: FMT.money });
  widths(ws, [12, 12, 22, 20, 16, 7, 12, 13]);
  ws.freeze({ rows: 1 });
  return wb;
}

export function inventoryTable(): Workbook {
  const wb = meta(createWorkbook(), 'Inventory table');
  const ws = wb.addWorksheet('Inventory');
  ws.addRow(['SKU', 'Product', 'Category', 'Supplier', 'On hand', 'Reorder level', 'Unit cost', 'Stock value', 'Status']);
  products(100, 14).forEach((p, i) => {
    const r = i + 2;
    ws.addRow([p.sku, p.name, p.category, p.supplier, p.stock, p.reorderLevel, p.cost, { formula: `E${r}*G${r}` }, { formula: `IF(E${r}=0,"Out of stock",IF(E${r}<F${r},"Low","OK"))` }]);
  });
  const last = ws.rowCount + 1;
  addTable(ws, {
    name: 'Inventory',
    ref: `A1:I${last}`,
    totalsRow: true,
    columns: [
      { name: 'SKU', totalsRowFunction: 'count' }, { name: 'Product' }, { name: 'Category' }, { name: 'Supplier' },
      { name: 'On hand', totalsRowFunction: 'sum' }, { name: 'Reorder level' }, { name: 'Unit cost', totalsRowFunction: 'average' },
      { name: 'Stock value', totalsRowFunction: 'sum' }, { name: 'Status' },
    ],
    style: { theme: 'TableStyleLight9', showRowStripes: false, showColumnStripes: true, showFirstColumn: true },
  });
  formats(ws, { 5: FMT.int, 6: FMT.int, 7: FMT.money, 8: FMT.money });
  widths(ws, [11, 30, 16, 22, 9, 13, 11, 13, 12]);
  return wb;
}

export function employeeTable(): Workbook {
  const wb = meta(createWorkbook(), 'Employee table');
  const ws = wb.addWorksheet('Team');
  title(ws, 'Team directory', 7, 'Table starts at row 3 — totals show headcount and averages');
  ws.getRow(3).values = ['ID', 'Name', 'Department', 'Title', 'Hire date', 'Salary', 'Rating'];
  employees(60, 15).forEach((e, i) => ws.getRow(4 + i).values = [e.id, e.name, e.department, e.title, e.hireDate, e.salary, e.rating]);
  const last = ws.rowCount + 1;
  addTable(ws, {
    name: 'Team',
    ref: `A3:G${last}`,
    totalsRow: true,
    columns: [
      { name: 'ID', totalsRowFunction: 'count' }, { name: 'Name' }, { name: 'Department' }, { name: 'Title' },
      { name: 'Hire date', totalsRowFunction: 'min' }, { name: 'Salary', totalsRowFunction: 'average' }, { name: 'Rating', totalsRowFunction: 'max' },
    ],
    style: { theme: 'TableStyleMedium7', showLastColumn: true },
  });
  formats(ws, { 5: FMT.date, 6: FMT.money0, 7: '0.0' });
  widths(ws, [12, 22, 13, 24, 12, 11, 8]);
  return wb;
}

// ------------------------------------------------------------------ 16–17 validation

export function dataValidation(): Workbook {
  const wb = meta(createWorkbook(), 'Data validation');
  const ws = wb.addWorksheet('Validation rules');
  title(ws, 'Data validation — every rule type', 4, 'Try typing invalid values into the yellow cells');
  header(ws, 4, ['Rule', 'Input', 'Allowed', 'Message']);
  const rows: [string, string, string, Parameters<typeof addDataValidation>[2]][] = [
    ['Dropdown list', 'Active', 'Active, Paused, Closed', { type: 'list', values: ['Active', 'Paused', 'Closed'], allowBlank: true, prompt: { title: 'Status', message: 'Pick a status' } }],
    ['Whole number', '42', '1 to 100', { type: 'whole', operator: 'between', formula1: 1, formula2: 100, error: { title: 'Out of range', message: 'Enter a whole number from 1 to 100' } }],
    ['Decimal', '19.99', '≥ 0', { type: 'decimal', operator: 'greaterThanOrEqual', formula1: 0, error: { message: 'Price cannot be negative' } }],
    ['Date', '', 'During 2026', { type: 'date', operator: 'between', formula1: new Date(Date.UTC(2026, 0, 1)), formula2: new Date(Date.UTC(2026, 11, 31)), prompt: { message: 'Any date in 2026' } }],
    ['Time', '', '09:00–17:00', { type: 'time', operator: 'between', formula1: timeToSerial(9), formula2: timeToSerial(17), error: { message: 'Office hours only', style: 'warning' } }],
    ['Text length', 'ABC-123', '≤ 10 characters', { type: 'textLength', operator: 'lessThanOrEqual', formula1: 10, error: { message: 'Maximum 10 characters', style: 'information' } }],
    ['Custom formula', 'name@example.com', 'Contains "@"', { type: 'custom', formula: 'ISNUMBER(SEARCH("@",B11))', error: { message: 'Enter an e-mail address' } }],
  ];
  rows.forEach(([rule, input, allowed, v], i) => {
    const r = 5 + i;
    ws.getRow(r).values = [rule, input === '' ? null : /^\d+(\.\d+)?$/.test(input) ? Number(input) : input, allowed, v.prompt?.message ?? v.error?.message ?? ''];
    ws.getCell(r, 2).style = inputStyle;
    addDataValidation(ws, `B${r}`, v);
  });
  ws.getCell('B8').numFmt = FMT.dateLong;
  ws.getCell('B9').numFmt = FMT.time;
  widths(ws, [18, 22, 22, 40]);
  return wb;
}

export function dropdownForm(): Workbook {
  const wb = meta(createWorkbook(), 'Order entry form');
  const form = wb.addWorksheet('Order form', { tabColor: BRAND });
  const lists = wb.addWorksheet('Lists', { state: 'hidden' });
  const cs = customers(50, 17);
  const ps = products(40, 18);
  lists.getRow(1).values = ['Customers', 'Product', 'Price', 'Payment', 'Priority'];
  cs.forEach((c, i) => (lists.getCell(i + 2, 1).value = c.name));
  ps.forEach((p, i) => lists.getRow(i + 2).values = [cs[i]?.name ?? null, p.name, p.price]);
  PAYMENT_METHODS.forEach((p, i) => (lists.getCell(i + 2, 4).value = p));
  wb.addDefinedName('CustomerList', `Lists!$A$2:$A$${cs.length + 1}`);
  wb.addDefinedName('ProductList', `Lists!$B$2:$B$${ps.length + 1}`);
  wb.addDefinedName('PriceTable', `Lists!$B$2:$C$${ps.length + 1}`);
  wb.addDefinedName('PaymentList', `Lists!$D$2:$D$${PAYMENT_METHODS.length + 1}`);

  title(form, 'New order', 3, 'Choose from the dropdowns — lists live on a hidden sheet');
  form.view.showGridLines = false;
  const fields: [string, unknown, Parameters<typeof addDataValidation>[2] | null, string?][] = [
    ['Customer', cs[0]?.name, { type: 'list', source: 'CustomerList', prompt: { message: 'Start typing or pick a customer' } }],
    ['Product', ps[0]?.name, { type: 'list', source: 'ProductList' }],
    ['Quantity', 3, { type: 'whole', operator: 'between', formula1: 1, formula2: 500, error: { message: 'Quantity must be 1–500' } }],
    ['Unit price', { formula: 'IFERROR(VLOOKUP(B6,PriceTable,2,FALSE),0)' }, null, FMT.money],
    ['Line total', { formula: 'B7*B8' }, null, FMT.money],
    ['Payment', 'Credit card', { type: 'list', source: 'PaymentList' }],
    ['Priority', 'Normal', { type: 'list', values: ['Low', 'Normal', 'High', 'Urgent'] }],
    ['Delivery date', new Date(Date.UTC(2026, 11, 1)), { type: 'date', operator: 'greaterThanOrEqual', formula1: '=TODAY()', error: { message: 'Delivery date cannot be in the past' } }, FMT.dateLong],
    ['Notes', 'Leave at reception', { type: 'textLength', operator: 'lessThanOrEqual', formula1: 120 }],
  ];
  fields.forEach(([label, value, rule, fmt], i) => {
    const r = 5 + i;
    form.getCell(r, 1).value = label;
    form.getCell(r, 1).style = { font: { bold: true }, alignment: { horizontal: 'right' } };
    form.getCell(r, 2).value = value as never;
    form.getCell(r, 2).style = rule ? inputStyle : { fill: { type: 'solid', color: '#EDEDED' } };
    if (fmt) form.getCell(r, 2).numFmt = fmt;
    if (rule) addDataValidation(form, `B${r}`, rule);
    form.getRow(r).height = 20;
  });
  widths(form, [16, 36, 4]);
  return wb;
}

// ------------------------------------------------------------------ 26–30 layout, protection, printing, names

export function freezeFilterReport(): Workbook {
  const wb = meta(createWorkbook(), 'Freeze & filter');
  const ws = wb.addWorksheet('Orders');
  header(ws, 1, ['Order', 'Customer', 'Date', 'Region', 'Category', 'Product', 'Qty', 'Unit price', 'Discount', 'Status', 'Payment']);
  for (const o of orders(1500, 26)) ws.addRow([o.id, o.customer, o.date, o.region, o.category, o.product, o.quantity, o.unitPrice, o.discount, o.status, o.payment]);
  formats(ws, { 3: FMT.date, 8: FMT.money, 9: '0%' });
  widths(ws, [12, 22, 12, 20, 16, 30, 6, 11, 9, 11, 16]);
  ws.freeze({ rows: 1, cols: 2 });
  ws.autoFilter = `A1:K${ws.rowCount}`;
  ws.view.zoomScale = 90;
  return wb;
}

export function hiddenSheet(): Workbook {
  const wb = meta(createWorkbook(), 'Hidden sheets');
  const quote = wb.addWorksheet('Quote', { tabColor: BRAND });
  const rates = wb.addWorksheet('Rates', { state: 'hidden' });
  const config = wb.addWorksheet('Config', { state: 'veryHidden' });
  header(rates, 1, ['Category', 'Discount', 'Tax']);
  CATEGORIES.forEach((c, i) => rates.addRow([c, [0.05, 0.1, 0.08, 0.15, 0, 0.12, 0.07][i] as number, 0.0825]));
  config.getRow(1).values = ['Quote validity (days)', 30];
  config.getRow(2).values = ['Currency', 'USD'];

  title(quote, 'Price quote', 6, '"Rates" is hidden, "Config" is very hidden (only visible via VBA)');
  header(quote, 4, ['Product', 'Category', 'List price', 'Discount', 'Net price', 'Valid until']);
  products(12, 27).forEach((p, i) => {
    const r = 5 + i;
    quote.addRow([p.name, p.category, p.price, { formula: `VLOOKUP(B${r},Rates!$A$2:$B$8,2,FALSE)` }, { formula: `ROUND(C${r}*(1-D${r}),2)` }, { formula: `DATE(2026,11,23)+Config!$B$1` }]);
  });
  formats(quote, { 3: FMT.money, 4: '0%', 5: FMT.money, 6: FMT.dateLong });
  widths(quote, [30, 16, 11, 9, 11, 14]);
  return wb;
}

export function protectedSheet(): Workbook {
  const wb = meta(createWorkbook(), 'Protected budget form');
  const ws = wb.addWorksheet('Budget');
  title(ws, 'Department budget request', 4, 'Sheet is protected (password: demo). Only yellow cells are editable.');
  header(ws, 4, ['Line item', 'Last year', 'Request', 'Change']);
  const items: [string, number, number][] = [
    ['Salaries', 820_000, 865_000], ['Contractors', 120_000, 95_000], ['Software', 64_000, 78_000],
    ['Hardware', 42_000, 51_000], ['Travel', 38_000, 41_500], ['Training', 22_000, 30_000], ['Events', 18_000, 12_000],
  ];
  items.forEach(([name, last, req], i) => {
    const r = 5 + i;
    ws.addRow([name, last, req, { formula: `IF(B${r}=0,0,(C${r}-B${r})/B${r})` }]);
    ws.getCell(r, 3).style = { ...inputStyle, numFmt: FMT.money0 };
  });
  const t = 5 + items.length;
  ws.addRow(['Total', { formula: `SUM(B5:B${t - 1})` }, { formula: `SUM(C5:C${t - 1})` }, { formula: `IF(B${t}=0,0,(C${t}-B${t})/B${t})` }]).style = totalStyle;
  ws.getCell('B5').numFmt = FMT.money0;
  formats(ws, { 2: FMT.money0, 4: '0.0%;[Red]-0.0%' });
  for (let r = 5; r < t; r++) ws.getCell(r, 3).numFmt = FMT.money0;
  ws.getCell(`C${t}`).numFmt = FMT.money0;
  ws.getCell(`A${t + 2}`).value = 'Justification';
  ws.getCell(`A${t + 2}`).font = { bold: true };
  ws.mergeCells(`B${t + 2}:D${t + 4}`);
  ws.getCell(`B${t + 2}`).value = 'Explain any change above 10%.';
  ws.getCell(`B${t + 2}`).style = { ...inputStyle, alignment: { wrapText: true, vertical: 'top' } };
  widths(ws, [18, 14, 14, 10]);
  protectSheet(ws, { password: 'demo', formatColumns: true, selectLockedCells: true });
  wb.protection = { lockStructure: true, password: 'demo' };
  return wb;
}

export function printableReport(): Workbook {
  const wb = meta(createWorkbook(), 'Printable order report');
  const ws = wb.addWorksheet('Order report');
  title(ws, 'Order report — November 2026', 8, 'Landscape A4 · fit to one page wide · repeating header · page breaks every 50 rows');
  header(ws, 3, ['Order', 'Date', 'Customer', 'Region', 'Product', 'Qty', 'Unit price', 'Line total']);
  orders(300, 29).forEach((o, i) => {
    const r = 4 + i;
    ws.addRow([o.id, o.date, o.customer, o.region, o.product, o.quantity, o.unitPrice, { formula: `F${r}*G${r}` }]);
  });
  const last = ws.rowCount;
  formats(ws, { 2: FMT.date, 7: FMT.money, 8: FMT.money });
  band(ws, 5, last, 8);
  widths(ws, [12, 11, 22, 20, 30, 6, 11, 12]);
  setPageSetup(ws, {
    orientation: 'landscape',
    paperSize: PaperSize.A4,
    fitToWidth: 1,
    fitToHeight: 0,
    horizontalCentered: true,
    margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6 },
    header: { odd: '&L&"Calibri,Bold"Example Co.&COrder report&R&D' },
    footer: { odd: '&LConfidential — internal use&RPage &P of &N' },
  });
  for (let r = 53; r < last; r += 50) addRowBreak(ws, r);
  setPrintArea(ws, `A1:H${last}`);
  setPrintTitles(ws, { rows: '3:3' });
  ws.freeze({ rows: 3 });
  return wb;
}

export function namedRanges(): Workbook {
  const wb = meta(createWorkbook(), 'Named ranges');
  const inputs = wb.addWorksheet('Inputs', { tabColor: BRAND });
  const s2025 = wb.addWorksheet('2025');
  const s2026 = wb.addWorksheet('2026');
  title(inputs, 'Named ranges', 3, 'Workbook-scoped and sheet-scoped names used in formulas');
  inputs.getRow(4).values = ['Tax rate', 0.0825];
  inputs.getRow(5).values = ['FX rate EUR', 0.92];
  inputs.getCell('B4').numFmt = FMT.pct;
  wb.addDefinedName('TaxRate', 'Inputs!$B$4', { comment: 'Sales tax applied to all regions' });
  wb.addDefinedName('FxEur', 'Inputs!$B$5');

  for (const [ws, factor] of [[s2025, 1], [s2026, 1.14]] as const) {
    header(ws, 1, ['Month', 'Revenue', 'Revenue (EUR)', 'Tax']);
    MONTH_NAMES.forEach((m, i) => {
      const r = i + 2;
      ws.addRow([m, Math.round((380_000 + i * 9_500) * factor), { formula: `B${r}*FxEur` }, { formula: `ROUND(B${r}*TaxRate,2)` }]);
    });
    formats(ws, { 2: FMT.money0, 4: FMT.money });
    ws.getColumn(3).style = { numFmt: '[$€-x-euro2] #,##0' };
    widths(ws, [8, 13, 14, 12]);
    wb.addDefinedName('Revenue', `'${ws.name}'!$B$2:$B$13`, { scope: ws });
    wb.addDefinedName('Target', String(Math.round(5_000_000 * factor)), { scope: ws });
    ws.getRow(15).values = ['Total', { formula: 'SUM(Revenue)' }, null, { formula: 'SUM(D2:D13)' }];
    ws.getRow(16).values = ['Target', { formula: 'Target' }];
    ws.getRow(17).values = ['vs target', { formula: 'B15/B16-1' }];
    ws.getCell('B17').numFmt = '0.0%;[Red]-0.0%';
    ws.getRow(15).style = totalStyle;
  }
  inputs.getRow(7).values = ['Growth 2026 vs 2025', { formula: "SUM('2026'!Revenue)/SUM('2025'!Revenue)-1" }];
  inputs.getCell('B7').numFmt = FMT.pct;
  widths(inputs, [22, 12, 30]);
  return wb;
}
