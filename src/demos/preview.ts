/** Turns a Workbook into a small, serialisable preview (computed inside the worker). */
import { valueToText } from 'excel-forge';
import { formatValue } from 'excel-forge/number-format';
import type { CellValue, Color, Workbook } from 'excel-forge';
import { getTables } from 'excel-forge/tables';
import { getDataValidations } from 'excel-forge/validation';
import { getSheetProtection } from 'excel-forge/protection';
import { getPageSetup } from 'excel-forge/print';
import { listSheets, streamRows } from 'excel-forge/streaming';
import type { StreamValue } from 'excel-forge/streaming';
import type { ReaderLimits } from 'excel-forge/reader';

export interface PreviewCell {
  readonly t: string;
  readonly b?: true;
  readonly i?: true;
  readonly u?: true;
  readonly s?: true;
  /** Font size in points (only when not 11). */
  readonly sz?: number;
  readonly bg?: string;
  readonly fg?: string;
  readonly al?: 'left' | 'center' | 'right';
  readonly wrap?: true;
  /** Formula text, shown as a tooltip. */
  readonly f?: string;
  /** Formula with no cached result: `t` is the formula text, not a value. */
  readonly nc?: true;
  /** Merge anchor: column / row span. */
  readonly cs?: number;
  readonly rs?: number;
  /** Covered by a merge whose anchor is at this row index (into `rows`). */
  readonly cov?: number;
}

export interface SheetPreview {
  readonly name: string;
  readonly state: string;
  readonly rowCount: number;
  readonly columnCount: number;
  readonly features: readonly string[];
  readonly firstRow: number;
  /** Column widths in pixels (index 0 = column A). */
  readonly widths: readonly number[];
  readonly rows: readonly (readonly PreviewCell[])[];
}

export interface WorkbookPreview {
  readonly sheets: readonly SheetPreview[];
  readonly names: readonly string[];
  readonly styleRecords: number;
  readonly protectedStructure: boolean;
}

/**
 * The whole sheet is previewed, like the downloaded file. Only a safety cap on cells per sheet
 * applies so a 1M-row workbook can't exhaust the tab's memory when sent to the page.
 */
export const MAX_PREVIEW_CELLS = 1_500_000;
/** Excel's limit is 16,384 columns; beyond this the grid stops being useful in a browser. */
const MAX_COLS = 256;
const DEFAULT_WIDTH_PX = 64;

function css(c: Color | undefined): string | undefined {
  if (typeof c !== 'string') return undefined;
  return `#${c.slice(-6)}`;
}

/** Excel column width (characters) → pixels at 100 % zoom (Calibri 11). */
const widthPx = (w: number | undefined): number => (w === undefined ? DEFAULT_WIDTH_PX : Math.max(0, Math.round(w * 7 + 5)));

function display(v: CellValue, numFmt: string | undefined, date1904: boolean): string {
  try {
    return formatValue(v, numFmt, date1904 ? { date1904: true } : {});
  } catch {
    return valueToText(v);
  }
}

const isFormulaValue = (v: CellValue): v is Extract<CellValue, { formula: string }> => v !== null && typeof v === 'object' && 'formula' in v;

export function previewWorkbook(wb: Workbook): WorkbookPreview {
  const sheets = wb.worksheets.map((ws): SheetPreview => {
    const features: string[] = [];
    if (ws.frozen) features.push(`frozen ${ws.frozen.rows} row(s) / ${ws.frozen.cols} col(s)`);
    if (ws.autoFilter) features.push(`filter ${ws.autoFilter}`);
    if (ws.merges.length) features.push(`${ws.merges.length} merge(s)`);
    for (const t of getTables(ws)) features.push(`table ${t.name} (${t.ref}${t.totalsRow ? ', totals' : ''})`);
    const dv = getDataValidations(ws);
    if (dv.length) features.push(`${dv.length} validation rule(s)`);
    if (getSheetProtection(ws)) features.push('protected');
    const ps = getPageSetup(ws);
    if (ps.orientation || ps.paperSize || ps.fitToWidth !== undefined) {
      features.push(`print: ${ps.orientation ?? 'portrait'}${ps.fitToWidth !== undefined ? ', fit to width' : ''}`);
    }
    if (ws.tabColor) features.push('tab color');

    // Like Excel, the grid starts at row 1 / column A.
    const firstRow = 1;
    const cols = Math.min(ws.columnCount, MAX_COLS);
    const maxRows = Math.max(1, Math.floor(MAX_PREVIEW_CELLS / Math.max(1, cols)));
    const lastRow = Math.min(ws.rowCount, firstRow + maxRows - 1);

    const widths: number[] = Array.from({ length: cols }, () => DEFAULT_WIDTH_PX);
    for (const [n, data] of ws.columnEntries()) {
      if (n <= cols) widths[n - 1] = data.hidden ? 0 : widthPx(data.width);
    }

    const date1904 = wb.date1904;
    const rows: PreviewCell[][] = [];
    for (let r = firstRow; r <= lastRow; r++) {
      const line: PreviewCell[] = [];
      for (let c = 1; c <= cols; c++) {
        const merge = ws.getMergeAt(r, c);
        if (merge && (merge.top !== r || merge.left !== c)) {
          line.push({ t: '', cov: merge.top - firstRow });
          continue;
        }
        const cell = ws.getCell(r, c);
        const st = cell.style;
        const v = cell.value;
        const fill = st.fill;
        const bg = fill?.type === 'solid' ? css(fill.color) : fill?.type === 'pattern' ? css(fill.fgColor) : fill?.type === 'gradient' ? css(fill.stops[fill.stops.length - 1]?.color) : undefined;
        const font = st.font;
        const fg = css(font?.color);
        const isFormula = isFormulaValue(v);
        const shown = isFormula ? v.result : v;
        const noCache = isFormula && v.result === undefined;
        const h = st.alignment?.horizontal;
        const al: PreviewCell['al'] =
          h === 'center' || h === 'centerContinuous' ? 'center'
            : h === 'right' ? 'right'
              : h === 'left' || h === 'fill' || h === 'justify' || h === 'distributed' ? 'left'
                : typeof shown === 'number' || shown instanceof Date || noCache ? 'right'
                  : typeof shown === 'boolean' || (shown !== null && typeof shown === 'object' && 'error' in shown) ? 'center'
                    : undefined;
        line.push({
          t: noCache ? `=${v.formula}` : display(v, st.numFmt, date1904),
          ...(font?.bold ? { b: true as const } : {}),
          ...(font?.italic ? { i: true as const } : {}),
          ...(font?.underline ? { u: true as const } : {}),
          ...(font?.strike ? { s: true as const } : {}),
          ...(font?.size && font.size !== 11 ? { sz: font.size } : {}),
          ...(bg ? { bg } : {}),
          ...(fg ? { fg } : {}),
          ...(al ? { al } : {}),
          ...(st.alignment?.wrapText ? { wrap: true as const } : {}),
          ...(isFormula ? { f: `=${v.formula}` } : {}),
          ...(noCache ? { nc: true as const } : {}),
          ...(merge ? { cs: merge.right - merge.left + 1, rs: merge.bottom - merge.top + 1 } : {}),
        });
      }
      rows.push(line);
    }
    return { name: ws.name, state: ws.state, rowCount: ws.rowCount, columnCount: ws.columnCount, features, firstRow, widths, rows };
  });
  return {
    sheets,
    names: wb.definedNames.filter((n) => !n.name.startsWith('_xlnm.')).map((n) => `${n.name}${n.scope ? ` (${n.scope.name})` : ''} → ${n.ref}`),
    styleRecords: wb.styles.size,
    protectedStructure: wb.protection?.lockStructure ?? false,
  };
}


function streamedCell(v: StreamValue): PreviewCell {
  if (v === null) return { t: '' };
  if (v instanceof Date) {
    const iso = v.toISOString();
    return { t: iso.endsWith('T00:00:00.000Z') ? iso.slice(0, 10) : `${iso.slice(0, 10)} ${iso.slice(11, 16)}`, al: 'right' };
  }
  if (typeof v === 'number') return { t: formatValue(v), al: 'right' };
  if (typeof v === 'boolean') return { t: v ? 'TRUE' : 'FALSE', al: 'center' };
  return { t: valueToText(v) };
}

/**
 * Values-only preview that never builds a workbook model: every sheet is streamed row by row,
 * keeping only the first rows for display. Memory stays flat even for multi-GB sheet XML.
 */
export async function previewStreamed(bytes: Uint8Array, limits: Partial<ReaderLimits>): Promise<{ preview: WorkbookPreview; cells: number }> {
  const list = await listSheets(bytes, { limits });
  const sheets: SheetPreview[] = [];
  let cells = 0;
  for (const [index, sh] of list.entries()) {
    const rows: PreviewCell[][] = [];
    let rowCount = 0;
    let columnCount = 0;
    let kept = 0;
    for await (const row of streamRows(bytes, { sheet: index, limits })) {
      rowCount = row.row;
      if (row.values.length > columnCount) columnCount = row.values.length;
      if (kept < MAX_PREVIEW_CELLS) {
        while (rows.length < row.row - 1) rows.push([]);
        const line = row.values.slice(0, MAX_COLS).map(streamedCell);
        kept += Math.max(1, line.length);
        rows.push(line);
      }
    }
    cells += rowCount * columnCount;
    const cols = Math.min(columnCount, MAX_COLS);
    sheets.push({
      name: sh.name, state: sh.state, rowCount, columnCount, features: ['values only (streamed)'], firstRow: 1,
      widths: Array.from({ length: cols }, () => DEFAULT_WIDTH_PX), rows,
    });
  }
  return { preview: { sheets, names: [], styleRecords: 0, protectedStructure: false }, cells };
}
