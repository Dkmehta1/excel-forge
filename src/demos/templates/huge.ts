/** Huge-data demo templates. Row counts are parameters so the playground can scale them. */
import { createWorkbook } from 'excel-forge';
import { createStreamingWriter } from 'excel-forge/streaming';
import type { Style, Workbook } from 'excel-forge';
import { orderStream } from '../data';
import { BAND, FMT, header, meta, widths } from './kit';

const ORDER_HEADER = ['Order', 'Date', 'Customer', 'Region', 'SKU', 'Product', 'Category', 'Qty', 'Unit price', 'Discount', 'Status', 'Payment'];
const ORDER_WIDTHS = [12, 12, 22, 20, 11, 30, 16, 6, 11, 9, 11, 16];

/** Plain order rows (10k / 100k / custom). Values only, column formats, frozen header, filter. */
export function largeOrders(rows: number, label: string): Workbook {
  const wb = meta(createWorkbook(), `${label} orders`);
  const ws = wb.addWorksheet('Orders');
  header(ws, 1, ORDER_HEADER);
  ws.getColumn(2).style = { numFmt: FMT.date };
  ws.getColumn(9).style = { numFmt: FMT.money };
  ws.getColumn(10).style = { numFmt: '0%' };
  for (const o of orderStream(rows, 31)) {
    ws.addRow([o.id, o.date, o.customer, o.region, o.sku, o.product, o.category, o.quantity, o.unitPrice, o.discount, o.status, o.payment]);
  }
  widths(ws, ORDER_WIDTHS);
  ws.freeze({ rows: 1 });
  ws.autoFilter = `A1:L${ws.rowCount}`;
  return wb;
}

/**
 * Styled large report: banded rows, status colours, formats and a formula per row — every cell is
 * styled, yet style interning keeps the styles part to a handful of records.
 */
export function largeStyledReport(rows: number): Workbook {
  const wb = meta(createWorkbook(), 'Large styled report');
  const ws = wb.addWorksheet('Orders report');
  header(ws, 1, [...ORDER_HEADER, 'Line total']);
  const statusFont: Record<string, Style['font']> = {
    Delivered: { color: '#2E7D32' },
    Shipped: { color: '#1565C0' },
    Processing: { color: '#EF6C00' },
    Cancelled: { color: '#C62828', strike: true },
    Returned: { color: '#6A1B9A', italic: true },
  };
  const fmt: Record<number, string> = { 2: FMT.date, 9: FMT.money, 10: '0%', 13: FMT.money };
  const border: Style['border'] = { bottom: { style: 'hair', color: '#BFBFBF' } };
  // Pre-intern the handful of styles once; cells then share ids (cheap per-cell assignment).
  const styleId = new Map<string, number>();
  const idFor = (band: boolean, c: number, status: string): number => {
    const key = `${band}|${c}|${c === 11 ? status : ''}`;
    let id = styleId.get(key);
    if (id === undefined) {
      const s: Style = {
        border,
        ...(band ? { fill: { type: 'solid', color: BAND } } : {}),
        ...(fmt[c] ? { numFmt: fmt[c] } : {}),
        ...(c === 11 && statusFont[status] ? { font: statusFont[status] } : {}),
      };
      id = wb.styles.intern(s);
      styleId.set(key, id);
    }
    return id;
  };
  let r = 1;
  for (const o of orderStream(rows, 33)) {
    r++;
    ws.addRow([o.id, o.date, o.customer, o.region, o.sku, o.product, o.category, o.quantity, o.unitPrice, o.discount, o.status, o.payment, { formula: `ROUND(H${r}*I${r}*(1-J${r}),2)` }]);
    const band = r % 2 === 1;
    for (let c = 1; c <= 13; c++) ws.setStyleIdAt(r, c, idFor(band, c, o.status));
  }
  widths(ws, [...ORDER_WIDTHS, 12]);
  ws.freeze({ rows: 1, cols: 1 });
  ws.autoFilter = `A1:M${r}`;
  return wb;
}

/** Wide raw export meant for import / reader benchmarks: no styles beyond formats. */
export function largeImport(rows: number): Workbook {
  const wb = meta(createWorkbook(), 'Large import file');
  const ws = wb.addWorksheet('Import');
  ws.addRow(['order_id', 'order_date', 'customer', 'region', 'sku', 'category', 'quantity', 'unit_price', 'discount', 'status']);
  ws.getColumn(2).style = { numFmt: FMT.date };
  for (const o of orderStream(rows, 35)) {
    ws.addRow([o.id, o.date, o.customer, o.region, o.sku, o.category, o.quantity, o.unitPrice, o.discount, o.status]);
  }
  return wb;
}

/** Streaming export: rows go straight to the ZIP stream (constant memory), never into a Workbook. */
export async function streamingExport(rows: number): Promise<Uint8Array> {
  const w = createStreamingWriter();
  w.addWorksheet('Orders', { header: true, widths: ORDER_WIDTHS, formats: [undefined, FMT.date, undefined, undefined, undefined, undefined, undefined, undefined, FMT.money, '0%'] });
  await w.addRow(ORDER_HEADER);
  for (const o of orderStream(rows, 34)) {
    await w.addRow([o.id, o.date, o.customer, o.region, o.sku, o.product, o.category, o.quantity, o.unitPrice, o.discount, o.status, o.payment]);
  }
  return (await w.finalize()) as Uint8Array;
}
