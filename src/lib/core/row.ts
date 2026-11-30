/** Row storage (packed arrays) and the Row view. */
import { lettersToColumn } from './address';
import { Cell } from './cell';
import { InvalidValueError } from './errors';
import { MAX_ROW_HEIGHT } from './limits';
import type { Style } from '../styles/model';
import type { CellValue } from './types';
import type { Worksheet } from './worksheet';

/** Internal storage for one row. Index = column - 1. Sparse arrays, no per-cell objects. */
export interface RowData {
  values: CellValue[];
  styles: number[];
  height?: number;
  hidden?: boolean;
  outlineLevel?: number;
  collapsed?: boolean;
  /** Row default style id (customFormat). */
  styleId?: number;
}

export class Row {
  readonly worksheet: Worksheet;
  /** 1-based row number. */
  readonly number: number;
  private readonly data: RowData;

  constructor(worksheet: Worksheet, number: number, data: RowData) {
    this.worksheet = worksheet;
    this.number = number;
    this.data = data;
  }

  getCell(col: number | string): Cell {
    return new Cell(this.worksheet, this.number, typeof col === 'string' ? lettersToColumn(col) : col);
  }

  /** Values as a 0-based array (index 0 = column A). Holes are `null`. */
  get values(): CellValue[] {
    const out: CellValue[] = [];
    const v = this.data.values;
    for (let i = 0; i < v.length; i++) out.push(v[i] ?? null);
    return out;
  }

  /** Replace the row's values (index 0 = column A). */
  set values(values: readonly CellValue[]) {
    this.data.values = [];
    values.forEach((v, i) => this.worksheet.setValueAt(this.number, i + 1, v));
  }

  /** Number of the last column holding a value or style in this row. */
  get cellCount(): number {
    return Math.max(this.data.values.length, this.data.styles.length);
  }

  /** Calls `fn` for each non-empty cell, in column order. */
  eachCell(fn: (cell: Cell, col: number) => void): void {
    const v = this.data.values;
    for (let i = 0; i < v.length; i++) {
      const value = v[i];
      if (value !== undefined && value !== null) fn(new Cell(this.worksheet, this.number, i + 1), i + 1);
    }
  }

  get height(): number | undefined {
    return this.data.height;
  }
  set height(h: number | undefined) {
    if (h !== undefined && (!(h >= 0) || h > MAX_ROW_HEIGHT)) {
      throw new InvalidValueError(`Row height must be between 0 and ${MAX_ROW_HEIGHT} points`);
    }
    if (h === undefined) delete this.data.height;
    else this.data.height = h;
  }

  get hidden(): boolean {
    return this.data.hidden ?? false;
  }
  set hidden(v: boolean) {
    if (v) this.data.hidden = true;
    else delete this.data.hidden;
  }

  get outlineLevel(): number {
    return this.data.outlineLevel ?? 0;
  }
  set outlineLevel(v: number) {
    if (!Number.isInteger(v) || v < 0 || v > 7) throw new InvalidValueError('Outline level must be 0–7');
    if (v) this.data.outlineLevel = v;
    else delete this.data.outlineLevel;
  }

  get collapsed(): boolean {
    return this.data.collapsed ?? false;
  }
  set collapsed(v: boolean) {
    if (v) this.data.collapsed = true;
    else delete this.data.collapsed;
  }

  /**
   * Row default style (used for new cells in the row). Setting it also merges the given fields
   * into every existing cell of the row, so `row.style = { font: { bold: true } }` keeps each
   * cell's number format.
   */
  get style(): Style {
    return this.worksheet.workbook.styles.get(this.data.styleId ?? 0);
  }
  set style(s: Style) {
    const pool = this.worksheet.workbook.styles;
    const id = pool.intern(s);
    if (id) this.data.styleId = id;
    else delete this.data.styleId;
    const cache = new Map<number, number>();
    const n = Math.max(this.data.values.length, this.data.styles.length);
    for (let i = 0; i < n; i++) {
      if (this.data.values[i] === undefined && this.data.styles[i] === undefined) continue;
      const base = this.data.styles[i] ?? 0;
      let next = cache.get(base);
      if (next === undefined) {
        next = pool.merge(base, s);
        cache.set(base, next);
      }
      this.data.styles[i] = next;
    }
  }
}
