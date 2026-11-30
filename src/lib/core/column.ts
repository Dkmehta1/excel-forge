/** Column settings and the Column view. */
import { columnToLetters } from './address';
import { InvalidValueError } from './errors';
import { MAX_COLUMN_WIDTH } from './limits';
import type { Style } from '../styles/model';
import type { Worksheet } from './worksheet';

export interface ColumnData {
  width?: number;
  hidden?: boolean;
  outlineLevel?: number;
  collapsed?: boolean;
  styleId?: number;
}

export class Column {
  readonly worksheet: Worksheet;
  /** 1-based column number. */
  readonly number: number;
  private readonly data: ColumnData;

  constructor(worksheet: Worksheet, number: number, data: ColumnData) {
    this.worksheet = worksheet;
    this.number = number;
    this.data = data;
  }

  get letter(): string {
    return columnToLetters(this.number);
  }

  /** Width in characters of the default font's maximum digit width. */
  get width(): number | undefined {
    return this.data.width;
  }
  set width(w: number | undefined) {
    if (w !== undefined && (!(w >= 0) || w > MAX_COLUMN_WIDTH)) {
      throw new InvalidValueError(`Column width must be between 0 and ${MAX_COLUMN_WIDTH}`);
    }
    if (w === undefined) delete this.data.width;
    else this.data.width = w;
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
   * Column default style (used for new cells in the column). Setting it also merges the given
   * fields into every existing cell of the column.
   */
  get style(): Style {
    return this.worksheet.workbook.styles.get(this.data.styleId ?? 0);
  }
  set style(s: Style) {
    const id = this.worksheet.workbook.styles.intern(s);
    if (id) this.data.styleId = id;
    else delete this.data.styleId;
    this.worksheet.applyColumnStyle(this.number, s);
  }
}
