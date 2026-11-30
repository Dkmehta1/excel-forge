/** Shared styling helpers for demo templates. */
import type { Style, Workbook, Worksheet } from 'excel-forge';

export const BRAND = '#1F4E79';
export const BRAND_LIGHT = '#D9E1F2';
export const BAND = '#F3F6FA';

export const FMT = {
  money: '"$"#,##0.00',
  money0: '"$"#,##0',
  moneyNeg: '"$"#,##0;[Red]-"$"#,##0',
  int: '#,##0',
  pct: '0.0%',
  date: 'yyyy-mm-dd',
  dateLong: 'd mmm yyyy',
  month: 'mmm yyyy',
  time: 'hh:mm',
} as const;

export const headerStyle: Style = {
  font: { bold: true, color: '#FFFFFF' },
  fill: { type: 'solid', color: BRAND },
  alignment: { vertical: 'center', wrapText: true },
  border: { bottom: { style: 'thin', color: '#0F2D4A' } },
};

export const totalStyle: Style = {
  font: { bold: true },
  border: { top: { style: 'thin' }, bottom: { style: 'double' } },
};

export const inputStyle: Style = {
  fill: { type: 'solid', color: '#FFF2CC' },
  border: { left: { style: 'thin', color: '#BF9000' }, right: { style: 'thin', color: '#BF9000' }, top: { style: 'thin', color: '#BF9000' }, bottom: { style: 'thin', color: '#BF9000' } },
  protection: { locked: false },
};

/** Big merged title (+ optional subtitle) across `cols` columns starting at `row`. */
export function title(ws: Worksheet, text: string, cols: number, subtitle?: string, row = 1): void {
  const last = String.fromCharCode(64 + cols);
  ws.mergeCells(`A${row}:${last}${row}`);
  const c = ws.getCell(`A${row}`);
  c.value = text;
  c.style = { font: { bold: true, size: 18, color: BRAND }, alignment: { vertical: 'center' } };
  ws.getRow(row).height = 30;
  if (subtitle) {
    ws.mergeCells(`A${row + 1}:${last}${row + 1}`);
    ws.getCell(`A${row + 1}`).value = subtitle;
    ws.getCell(`A${row + 1}`).style = { font: { italic: true, color: '#595959' } };
  }
}

/** Header row at `row` with the brand style. */
export function header(ws: Worksheet, row: number, labels: readonly string[]): void {
  labels.forEach((label, i) => {
    const c = ws.getCell(row, i + 1);
    c.value = label;
    c.style = headerStyle;
  });
  ws.getRow(row).height = 22;
}

export function widths(ws: Worksheet, list: readonly number[]): void {
  list.forEach((w, i) => (ws.getColumn(i + 1).width = w));
}

/** Number format per column (1-based): merged into existing cells and used for new ones. */
export function formats(ws: Worksheet, byCol: Readonly<Record<number, string>>): void {
  for (const [c, fmt] of Object.entries(byCol)) ws.getColumn(Number(c)).style = { numFmt: fmt };
}

/** Light band fill on every other row (keeps each cell's other style fields). */
export function band(ws: Worksheet, from: number, to: number, cols: number): void {
  for (let r = from; r <= to; r += 2) {
    for (let c = 1; c <= cols; c++) ws.getCell(r, c).fill = { type: 'solid', color: BAND };
  }
}

export function meta(wb: Workbook, titleText: string): Workbook {
  wb.properties.title = titleText;
  wb.properties.creator = 'excel-forge demo templates';
  wb.properties.company = 'Example Co.';
  return wb;
}

export const col = (n: number): string => {
  let s = '';
  for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s;
  return s;
};
