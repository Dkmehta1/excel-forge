/** Worksheet: packed row storage, columns, merges (indexed), view, autoFilter, extensions. */
import {
  formatRange,
  lettersToColumn,
  parseAddress,
  parseRange,
  rangeContains,
  rangesOverlap,
} from './address';
import type { RangeRef } from './address';
import { Cell } from './cell';
import { Column } from './column';
import type { ColumnData } from './column';
import { InvalidValueError, OverlappingMergeError } from './errors';
import type { FeatureHandler } from './extensions';
import { MAX_CELL_TEXT, MAX_COLS, MAX_FORMULA_LENGTH, MAX_ROWS } from './limits';
import { Row } from './row';
import type { RowData } from './row';
import { ERROR_VALUES, isCellError, isFormula, isHyperlink, isRichText } from './types';
import type { CellValue, FormulaValue, ScalarValue } from './types';
import type { Color, Style } from '../styles/model';
import type { Workbook } from './workbook';

export type SheetState = 'visible' | 'hidden' | 'veryHidden';

export interface SheetView {
  showGridLines?: boolean;
  showRowColHeaders?: boolean;
  /** 10–400 (percent). */
  zoomScale?: number;
  rightToLeft?: boolean;
  /** Active cell, e.g. "B2". */
  activeCell?: string;
}

export interface FrozenPanes {
  /** Number of frozen rows at the top. */
  readonly rows: number;
  /** Number of frozen columns on the left. */
  readonly cols: number;
}

export interface WorksheetOptions {
  readonly state?: SheetState;
  readonly tabColor?: Color;
  readonly view?: SheetView;
  readonly frozen?: Partial<FrozenPanes>;
  readonly defaultRowHeight?: number;
  readonly defaultColWidth?: number;
}

const BIG_MERGE_ROWS = 10_000;
const VALID_ERRORS: ReadonlySet<string> = new Set<string>(ERROR_VALUES);

interface ExtensionEntry {
  readonly handler: FeatureHandler<unknown>;
  readonly data: unknown;
}

function checkScalar(v: ScalarValue, where: string): void {
  if (typeof v === 'number') {
    if (!Number.isFinite(v)) throw new InvalidValueError(`${where}: NaN and Infinity cannot be stored in Excel`);
  } else if (typeof v === 'string') {
    if (v.length > MAX_CELL_TEXT) throw new InvalidValueError(`${where}: text longer than ${MAX_CELL_TEXT} characters`);
  } else if (v instanceof Date) {
    if (Number.isNaN(v.getTime())) throw new InvalidValueError(`${where}: invalid Date`);
  } else if (isCellError(v)) {
    if (!VALID_ERRORS.has(v.error)) throw new InvalidValueError(`${where}: unknown error value ${String(v.error)}`);
  } else if (typeof v !== 'boolean') {
    throw new InvalidValueError(`${where}: unsupported value`);
  }
}

/** Validate and normalise a value before storing it. */
function normalizeValue(v: CellValue | undefined, where: string): CellValue | undefined {
  if (v === null || v === undefined) return undefined;
  if (typeof v !== 'object' || v instanceof Date || isCellError(v)) {
    checkScalar(v, where);
    return v;
  }
  if (isFormula(v)) {
    const formula = v.formula.startsWith('=') ? v.formula.slice(1) : v.formula;
    if (formula.length === 0) throw new InvalidValueError(`${where}: empty formula`);
    if (formula.length > MAX_FORMULA_LENGTH) {
      throw new InvalidValueError(`${where}: formula longer than ${MAX_FORMULA_LENGTH} characters`);
    }
    if (v.result !== undefined) checkScalar(v.result, where);
    if (v.ref !== undefined) parseRange(v.ref);
    const out: { -readonly [K in keyof FormulaValue]: FormulaValue[K] } = { formula };
    if (v.result !== undefined) out.result = v.result;
    if (v.kind !== undefined && v.kind !== 'normal') out.kind = v.kind;
    if (v.ref !== undefined) out.ref = v.ref;
    return Object.freeze(out);
  }
  if (isRichText(v)) {
    let len = 0;
    for (const r of v.richText) len += r.text.length;
    if (len > MAX_CELL_TEXT) throw new InvalidValueError(`${where}: text longer than ${MAX_CELL_TEXT} characters`);
    return v;
  }
  if (isHyperlink(v)) {
    if (v.text.length > MAX_CELL_TEXT) throw new InvalidValueError(`${where}: text longer than ${MAX_CELL_TEXT} characters`);
    if (v.hyperlink.length === 0) throw new InvalidValueError(`${where}: empty hyperlink`);
    return v;
  }
  throw new InvalidValueError(`${where}: unsupported value`);
}

export class Worksheet {
  readonly workbook: Workbook;
  state: SheetState;
  tabColor: Color | undefined;
  view: SheetView;
  defaultRowHeight: number | undefined;
  defaultColWidth: number | undefined;
  /** Print scaling uses fitToWidth/fitToHeight from page setup (sheetPr/pageSetUpPr). */
  fitToPage = false;
  /** @internal Relationships kept from a read file (e.g. pivot tables) — no XML element refers to them. */
  readonly extraRels: { readonly type: string; readonly target: string }[] = [];
  /** @internal Value-metadata index (`vm`) per cell address — rich values such as images in cells. */
  cellVm: Map<string, number> | undefined;

  private sheetName: string;
  private frozenPanes: FrozenPanes | null = null;
  private filterRange: RangeRef | null = null;
  private readonly rowMap = new Map<number, RowData>();
  private rowKeys: number[] = [];
  private rowKeysSorted = true;
  private readonly colMap = new Map<number, ColumnData>();
  private readonly mergeList: RangeRef[] = [];
  private readonly mergeByRow = new Map<number, RangeRef[]>();
  private readonly bigMerges: RangeRef[] = [];
  private readonly extensions = new Map<string, ExtensionEntry>();
  private lastRow = 0;

  /** Use `workbook.addWorksheet()` instead. */
  constructor(workbook: Workbook, name: string, options: WorksheetOptions = {}) {
    this.workbook = workbook;
    this.sheetName = name;
    this.state = options.state ?? 'visible';
    this.tabColor = options.tabColor;
    this.view = { ...options.view };
    this.defaultRowHeight = options.defaultRowHeight;
    this.defaultColWidth = options.defaultColWidth;
    if (options.frozen) this.freeze(options.frozen);
  }

  get name(): string {
    return this.sheetName;
  }

  set name(value: string) {
    this.workbook.assertSheetName(value, this);
    this.sheetName = value;
  }

  // ---------------------------------------------------------------- cells

  /** `getCell('B3')` or `getCell(row, col)` (1-based). */
  getCell(addressOrRow: string | number, col?: number | string): Cell {
    if (typeof addressOrRow === 'string') {
      const ref = parseAddress(addressOrRow);
      return new Cell(this, ref.row, ref.col);
    }
    const c = typeof col === 'string' ? lettersToColumn(col) : col;
    if (c === undefined) throw new InvalidValueError('getCell(row, col) needs a column');
    checkRowCol(addressOrRow, c);
    return new Cell(this, addressOrRow, c);
  }

  getValueAt(row: number, col: number): CellValue {
    return this.rowMap.get(row)?.values[col - 1] ?? null;
  }

  setValueAt(row: number, col: number, value: CellValue): void {
    checkRowCol(row, col);
    const v = normalizeValue(value, `Cell R${row}C${col}`);
    if (v === undefined) {
      const data = this.rowMap.get(row);
      if (data && col - 1 < data.values.length) {
        delete data.values[col - 1];
        trimTrailing(data.values);
      }
      return;
    }
    const data = this.ensureRow(row);
    data.values[col - 1] = v;
    this.applyDefaultStyle(data, col);
  }

  /** Effective style id: cell â†’ row default â†’ column default â†’ 0. */
  getStyleIdAt(row: number, col: number): number {
    const data = this.rowMap.get(row);
    const own = data?.styles[col - 1];
    if (own !== undefined) return own;
    if (data?.styleId !== undefined) return data.styleId;
    return this.colMap.get(col)?.styleId ?? 0;
  }

  setStyleIdAt(row: number, col: number, id: number): void {
    checkRowCol(row, col);
    this.ensureRow(row).styles[col - 1] = id;
  }

  private applyDefaultStyle(data: RowData, col: number): void {
    if (data.styles[col - 1] !== undefined) return;
    const fallback = data.styleId ?? this.colMap.get(col)?.styleId;
    if (fallback !== undefined) data.styles[col - 1] = fallback;
  }

  /** @internal Fast path for the reader: no validation, no default-style lookup. */
  setCellRaw(row: number, col: number, value: CellValue | undefined, styleId: number): void {
    const data = this.ensureRow(row);
    if (value !== undefined && value !== null) data.values[col - 1] = value;
    // An explicit 0 matters when a row/column default style would otherwise apply.
    if (styleId || data.styleId !== undefined || this.colMap.get(col)?.styleId !== undefined) {
      data.styles[col - 1] = styleId;
    }
  }

  // ---------------------------------------------------------------- rows

  private cachedRow = 0;
  private cachedData: RowData | undefined;

  private ensureRow(row: number): RowData {
    if (row === this.cachedRow && this.cachedData) return this.cachedData;
    let data = this.rowMap.get(row);
    if (!data) {
      data = { values: [], styles: [] };
      this.rowMap.set(row, data);
      const last = this.rowKeys[this.rowKeys.length - 1];
      if (last !== undefined && row < last) this.rowKeysSorted = false;
      this.rowKeys.push(row);
    }
    if (row > this.lastRow) this.lastRow = row;
    this.cachedRow = row;
    this.cachedData = data;
    return data;
  }

  getRow(row: number): Row {
    checkRowCol(row, 1);
    return new Row(this, row, this.ensureRow(row));
  }

  /** Row if it exists, without creating it. */
  findRow(row: number): Row | undefined {
    const data = this.rowMap.get(row);
    return data ? new Row(this, row, data) : undefined;
  }

  /** Append a row after the last used row. Values are 0-based (index 0 = column A). */
  addRow(values: readonly CellValue[] = []): Row {
    const n = this.lastRow + 1;
    checkRowCol(n, 1);
    const data = this.ensureRow(n);
    for (let i = 0; i < values.length; i++) {
      const v = normalizeValue(values[i], `Cell R${n}C${i + 1}`);
      if (v !== undefined) {
        data.values[i] = v;
        this.applyDefaultStyle(data, i + 1);
      }
    }
    return new Row(this, n, data);
  }

  addRows(rows: readonly (readonly CellValue[])[]): Row[] {
    return rows.map((r) => this.addRow(r));
  }

  /** Highest row number that was ever given a value, style or setting. */
  get rowCount(): number {
    return this.lastRow;
  }

  /** Highest column number holding a value or style. */
  get columnCount(): number {
    let max = 0;
    for (const data of this.rowMap.values()) {
      max = Math.max(max, data.values.length, data.styles.length);
    }
    return max;
  }

  /** Existing rows in ascending order. */
  *rows(): IterableIterator<Row> {
    for (const n of this.sortedRowNumbers()) {
      const data = this.rowMap.get(n);
      if (data) yield new Row(this, n, data);
    }
  }

  /** @internal Row numbers in ascending order. */
  sortedRowNumbers(): readonly number[] {
    if (!this.rowKeysSorted) {
      this.rowKeys.sort((a, b) => a - b);
      this.rowKeysSorted = true;
    }
    return this.rowKeys;
  }

  /** @internal Raw row storage (writer fast path). */
  rowData(row: number): RowData | undefined {
    return this.rowMap.get(row);
  }

  /** Used range (values and styles), or null for an empty sheet. */
  get dimensions(): RangeRef | null {
    let top = 0, bottom = 0, left = Infinity, right = 0;
    for (const n of this.sortedRowNumbers()) {
      const d = this.rowMap.get(n);
      if (!d) continue;
      const len = Math.max(d.values.length, d.styles.length);
      if (len === 0) continue;
      let first = -1;
      for (let i = 0; i < len; i++) {
        if (d.values[i] !== undefined || d.styles[i] !== undefined) {
          first = i;
          break;
        }
      }
      if (first < 0) continue;
      if (!top) top = n;
      bottom = n;
      left = Math.min(left, first + 1);
      right = Math.max(right, len);
    }
    return top ? { top, left, bottom, right } : null;
  }

  // ---------------------------------------------------------------- columns

  getColumn(col: number | string): Column {
    const n = typeof col === 'string' ? lettersToColumn(col) : col;
    checkRowCol(1, n);
    let data = this.colMap.get(n);
    if (!data) {
      data = {};
      this.colMap.set(n, data);
    }
    return new Column(this, n, data);
  }

  /** @internal Column settings in ascending order. */
  columnEntries(): [number, ColumnData][] {
    return [...this.colMap.entries()].sort((a, b) => a[0] - b[0]);
  }

  /** @internal Merge `style` into every existing cell of a column. */
  applyColumnStyle(col: number, style: Style): void {
    const pool = this.workbook.styles;
    const cache = new Map<number, number>();
    for (const data of this.rowMap.values()) {
      if (data.values[col - 1] === undefined && data.styles[col - 1] === undefined) continue;
      const base = data.styles[col - 1] ?? 0;
      let next = cache.get(base);
      if (next === undefined) {
        next = pool.merge(base, style);
        cache.set(base, next);
      }
      data.styles[col - 1] = next;
    }
  }

  // ---------------------------------------------------------------- merges

  /** `mergeCells('A1:C2')` or `mergeCells(top, left, bottom, right)`. */
  mergeCells(rangeOrTop: string | number, left?: number, bottom?: number, right?: number): void {
    const r =
      typeof rangeOrTop === 'string'
        ? parseRange(rangeOrTop)
        : { top: rangeOrTop, left: left ?? 0, bottom: bottom ?? 0, right: right ?? 0 };
    checkRowCol(r.top, r.left);
    checkRowCol(r.bottom, r.right);
    if (r.top === r.bottom && r.left === r.right) {
      throw new InvalidValueError(`Merge ${formatRange(r)} must span at least two cells`);
    }
    const hit = this.findOverlap(r);
    if (hit) throw new OverlappingMergeError(formatRange(r), formatRange(hit));
    this.mergeList.push(r);
    if (r.bottom - r.top + 1 > BIG_MERGE_ROWS) this.bigMerges.push(r);
    else {
      for (let row = r.top; row <= r.bottom; row++) {
        const list = this.mergeByRow.get(row);
        if (list) list.push(r);
        else this.mergeByRow.set(row, [r]);
      }
    }
  }

  unmergeCells(range: string): void {
    const r = parseRange(range);
    const i = this.mergeList.findIndex((m) => m.top === r.top && m.left === r.left && m.bottom === r.bottom && m.right === r.right);
    if (i < 0) return;
    const m = this.mergeList[i] as RangeRef;
    this.mergeList.splice(i, 1);
    const big = this.bigMerges.indexOf(m);
    if (big >= 0) this.bigMerges.splice(big, 1);
    else {
      for (let row = m.top; row <= m.bottom; row++) {
        const list = this.mergeByRow.get(row);
        if (!list) continue;
        const j = list.indexOf(m);
        if (j >= 0) list.splice(j, 1);
        if (list.length === 0) this.mergeByRow.delete(row);
      }
    }
  }

  private findOverlap(r: RangeRef): RangeRef | undefined {
    for (const m of this.bigMerges) if (rangesOverlap(m, r)) return m;
    if (r.bottom - r.top + 1 > BIG_MERGE_ROWS) return this.mergeList.find((m) => rangesOverlap(m, r));
    for (let row = r.top; row <= r.bottom; row++) {
      const list = this.mergeByRow.get(row);
      if (list) for (const m of list) if (rangesOverlap(m, r)) return m;
    }
    return undefined;
  }

  /** The merged range containing a cell, if any. */
  getMergeAt(row: number, col: number): RangeRef | undefined {
    const list = this.mergeByRow.get(row);
    if (list) for (const m of list) if (rangeContains(m, row, col)) return m;
    for (const m of this.bigMerges) if (rangeContains(m, row, col)) return m;
    return undefined;
  }

  /** Merged ranges as A1 strings. */
  get merges(): string[] {
    return this.mergeList.map((m) => formatRange(m));
  }

  /** @internal */
  mergeRanges(): readonly RangeRef[] {
    return this.mergeList;
  }

  // ---------------------------------------------------------------- view & filter

  /** Freeze the top `rows` rows and/or left `cols` columns. */
  freeze(panes: Partial<FrozenPanes>): void {
    const rows = panes.rows ?? 0;
    const cols = panes.cols ?? 0;
    if (!Number.isInteger(rows) || !Number.isInteger(cols) || rows < 0 || cols < 0 || rows >= MAX_ROWS || cols >= MAX_COLS) {
      throw new InvalidValueError('Frozen rows/cols must be non-negative integers inside the sheet');
    }
    this.frozenPanes = rows || cols ? { rows, cols } : null;
  }

  unfreeze(): void {
    this.frozenPanes = null;
  }

  get frozen(): FrozenPanes | null {
    return this.frozenPanes;
  }

  /** AutoFilter range ("A1:D100") or null. */
  get autoFilter(): string | null {
    return this.filterRange ? formatRange(this.filterRange) : null;
  }

  set autoFilter(range: string | null) {
    this.filterRange = range === null ? null : parseRange(range);
  }

  // ---------------------------------------------------------------- extensions

  /** Data of a feature on this sheet, created (and registered) on first use. */
  extension<T>(handler: FeatureHandler<T>): T {
    const hit = this.extensions.get(handler.key);
    if (hit) return hit.data as T;
    const data = handler.create();
    this.extensions.set(handler.key, { handler: handler as FeatureHandler<unknown>, data });
    return data;
  }

  /** @internal Registered features and their data. */
  extensionEntries(): readonly ExtensionEntry[] {
    return [...this.extensions.values()];
  }
}

function checkRowCol(row: number, col: number): void {
  if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS) throw new InvalidValueError(`Row ${row} is outside 1–${MAX_ROWS}`);
  if (!Number.isInteger(col) || col < 1 || col > MAX_COLS) throw new InvalidValueError(`Column ${col} is outside 1–${MAX_COLS}`);
}

function trimTrailing(values: CellValue[]): void {
  let n = values.length;
  while (n > 0 && values[n - 1] === undefined) n--;
  values.length = n;
}
