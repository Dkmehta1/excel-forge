/**
 * Named cell styles (`excel-forge/styles`): Excel's built-in gallery styles ("Good", "Heading 1",
 * "Currency", "20% - Accent1"…) and your own named styles, plus checkbox cells.
 *
 *   addBuiltinStyles(wb, 'Good');                    // register a built-in style once
 *   ws.getCell('A1').style = { name: 'Good' };    // cell uses it (shows as "Good" in the gallery)
 *   addNamedStyle(wb, 'Brand', { font: { bold: true, color: '#1F4E79' } });
 *   checkbox(ws.getCell('B2'), true);             // TRUE shown as a ticked checkbox (Excel 365)
 *
 * Only the styles you register are written, so the table costs nothing until used.
 */
import type { Cell } from '../core/cell';
import type { Workbook } from '../core/workbook';
import type { Color, Style } from '../styles/model';

const t = (theme: number, tint?: number): Color => (tint ? { theme, tint } : { theme });
const thin = (color: Color) => ({ style: 'thin', color }) as const;
const box = (color: Color) => ({ left: thin(color), right: thin(color), top: thin(color), bottom: thin(color) });
const accent = (n: number): [string, number, Style][] => {
  const theme = 3 + n; // accent1 = theme 4
  return [
    [`Accent${n}`, 29 + (n - 1) * 4, { font: { color: t(0) }, fill: { type: 'solid', color: t(theme) } }],
    [`20% - Accent${n}`, 30 + (n - 1) * 4, { font: { color: t(1) }, fill: { type: 'solid', color: t(theme, 0.7999816888943144) } }],
    [`40% - Accent${n}`, 31 + (n - 1) * 4, { font: { color: t(1) }, fill: { type: 'solid', color: t(theme, 0.5999938962981048) } }],
    [`60% - Accent${n}`, 32 + (n - 1) * 4, { font: { color: t(0) }, fill: { type: 'solid', color: t(theme, 0.3999755851924192) } }],
  ];
};

/** Excel's built-in named styles (Office theme): name → [builtinId, style]. */
const BUILTIN: ReadonlyMap<string, readonly [string, number, Style]> = /* @__PURE__ */ (() => {
  const rows: [string, number, Style][] = [
    ['Comma', 3, { numFmt: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)' }],
    ['Currency', 4, { numFmt: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)' }],
    ['Percent', 5, { numFmt: '0%' }],
    ['Comma [0]', 6, { numFmt: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)' }],
    ['Currency [0]', 7, { numFmt: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)' }],
    ['Hyperlink', 8, { font: { color: t(10), underline: true } }],
    ['Followed Hyperlink', 9, { font: { color: t(11), underline: true } }],
    ['Note', 10, { fill: { type: 'solid', color: '#FFFFCC' }, border: box('#B2B2B2') }],
    ['Warning Text', 11, { font: { color: '#FF0000' } }],
    ['Title', 15, { font: { name: 'Calibri Light', size: 18, color: t(3), scheme: 'major' } }],
    ['Heading 1', 16, { font: { size: 15, bold: true, color: t(3) }, border: { bottom: { style: 'thick', color: t(4) } } }],
    ['Heading 2', 17, { font: { size: 13, bold: true, color: t(3) }, border: { bottom: { style: 'thick', color: t(4, 0.499984740745262) } } }],
    ['Heading 3', 18, { font: { bold: true, color: t(3) }, border: { bottom: { style: 'medium', color: t(4, 0.3999755851924192) } } }],
    ['Heading 4', 19, { font: { bold: true, color: t(3) } }],
    ['Input', 20, { font: { color: '#3F3F76' }, fill: { type: 'solid', color: '#FFCC99' }, border: box('#7F7F7F') }],
    ['Output', 21, { font: { bold: true, color: '#3F3F3F' }, fill: { type: 'solid', color: '#F2F2F2' }, border: box('#3F3F3F') }],
    ['Calculation', 22, { font: { bold: true, color: '#FA7D00' }, fill: { type: 'solid', color: '#F2F2F2' }, border: box('#7F7F7F') }],
    ['Check Cell', 23, { font: { bold: true, color: t(0) }, fill: { type: 'solid', color: '#A5A5A5' }, border: { left: { style: 'double', color: '#3F3F3F' }, right: { style: 'double', color: '#3F3F3F' }, top: { style: 'double', color: '#3F3F3F' }, bottom: { style: 'double', color: '#3F3F3F' } } }],
    ['Linked Cell', 24, { font: { color: '#FA7D00' }, border: { bottom: { style: 'double', color: '#FF8001' } } }],
    ['Total', 25, { font: { bold: true, color: t(1) }, border: { top: { style: 'thin', color: t(4) }, bottom: { style: 'double', color: t(4) } } }],
    ['Good', 26, { font: { color: '#006100' }, fill: { type: 'solid', color: '#C6EFCE' } }],
    ['Bad', 27, { font: { color: '#9C0006' }, fill: { type: 'solid', color: '#FFC7CE' } }],
    ['Neutral', 28, { font: { color: '#9C5700' }, fill: { type: 'solid', color: '#FFEB9C' } }],
    ['Explanatory Text', 53, { font: { italic: true, color: '#7F7F7F' } }],
    ...[1, 2, 3, 4, 5, 6].flatMap(accent),
  ];
  return new Map(rows.map(([name, id, style]) => [name.toLowerCase(), [name, id, style] as const]));
})();

/** Names of Excel's built-in named styles. */
export function builtinStyleNames(): string[] {
  return [...BUILTIN.values()].map((b) => b[0]);
}

/** Register one or more built-in named styles so cells can use `{ name }`. Case-insensitive. */
export function addBuiltinStyles(wb: Workbook, ...names: string[]): void {
  for (const name of names) {
    const hit = BUILTIN.get(name.toLowerCase());
    if (!hit) throw new RangeError(`"${name}" is not a built-in Excel style (see builtinStyleNames())`);
    wb.styles.registerNamedStyle(hit[0], hit[2], hit[1]);
  }
}

/** Register a custom named style (appears under "Custom" in Excel's cell style gallery). */
export function addNamedStyle(wb: Workbook, name: string, style: Style): void {
  if (BUILTIN.has(name.toLowerCase())) addBuiltinStyles(wb, name);
  else wb.styles.registerNamedStyle(name, style);
}

/** Make a cell a checkbox (Excel 365 / 2024 Insert → Checkbox). Other Excel versions show TRUE/FALSE. */
export function checkbox(cell: Cell, checked = false): void {
  cell.value = checked;
  cell.style = { ...cell.style, checkbox: true };
}
