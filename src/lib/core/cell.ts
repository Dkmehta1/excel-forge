/**
 * Cell — a lightweight view (sheet, row, col). Values live in packed row arrays inside the
 * worksheet, so a million cells do not cost a million Cell objects.
 */
import { formatAddress } from './address';
import type { Alignment, Border, Fill, Font, Protection, Style } from '../styles/model';
import { getValueType, valueToText } from './types';
import type { CellType, CellValue } from './types';
import type { Worksheet } from './worksheet';

export class Cell {
  readonly worksheet: Worksheet;
  /** 1-based row number. */
  readonly row: number;
  /** 1-based column number. */
  readonly col: number;

  constructor(worksheet: Worksheet, row: number, col: number) {
    this.worksheet = worksheet;
    this.row = row;
    this.col = col;
  }

  get address(): string {
    return formatAddress(this.row, this.col);
  }

  /** The merge master when this cell is inside a merged range, otherwise this cell. */
  get master(): Cell {
    const m = this.worksheet.getMergeAt(this.row, this.col);
    return m && (m.top !== this.row || m.left !== this.col) ? new Cell(this.worksheet, m.top, m.left) : this;
  }

  get isMerged(): boolean {
    return this.worksheet.getMergeAt(this.row, this.col) !== undefined;
  }

  /** Value of the cell; inside a merge, reads and writes go to the master cell. */
  get value(): CellValue {
    const m = this.master;
    return this.worksheet.getValueAt(m.row, m.col);
  }

  set value(v: CellValue) {
    const m = this.master;
    this.worksheet.setValueAt(m.row, m.col, v);
  }

  get type(): CellType {
    return getValueType(this.value);
  }

  /** Plain text of the value (no number formatting). */
  get text(): string {
    return valueToText(this.value);
  }

  get styleId(): number {
    return this.worksheet.getStyleIdAt(this.row, this.col);
  }

  /** Frozen style of this cell. Assigning replaces the whole style. */
  get style(): Style {
    return this.worksheet.workbook.styles.get(this.styleId);
  }

  set style(s: Style) {
    this.worksheet.setStyleIdAt(this.row, this.col, this.worksheet.workbook.styles.intern(s));
  }

  private patch(p: { readonly [K in keyof Style]?: Style[K] | null }): void {
    const pool = this.worksheet.workbook.styles;
    this.worksheet.setStyleIdAt(this.row, this.col, pool.merge(this.styleId, p));
  }

  get font(): Font | undefined {
    return this.style.font;
  }
  set font(v: Font | undefined) {
    this.patch({ font: v ?? null });
  }
  get fill(): Fill | undefined {
    return this.style.fill;
  }
  set fill(v: Fill | undefined) {
    this.patch({ fill: v ?? null });
  }
  get border(): Border | undefined {
    return this.style.border;
  }
  set border(v: Border | undefined) {
    this.patch({ border: v ?? null });
  }
  get alignment(): Alignment | undefined {
    return this.style.alignment;
  }
  set alignment(v: Alignment | undefined) {
    this.patch({ alignment: v ?? null });
  }
  get protection(): Protection | undefined {
    return this.style.protection;
  }
  set protection(v: Protection | undefined) {
    this.patch({ protection: v ?? null });
  }
  get numFmt(): string | undefined {
    return this.style.numFmt;
  }
  set numFmt(v: string | undefined) {
    this.patch({ numFmt: v ?? null });
  }
}
