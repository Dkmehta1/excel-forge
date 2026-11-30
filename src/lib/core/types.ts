/** Public value types. Discriminated by shape, no `any`. */
import type { Font } from '../styles/model';

export const ERROR_VALUES = [
  '#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CALC!',
] as const;
export type ErrorCode = (typeof ERROR_VALUES)[number];

export interface CellError {
  readonly error: ErrorCode;
}

export type ScalarValue = string | number | boolean | Date | CellError;

export interface RichTextRun {
  readonly text: string;
  readonly font?: Font;
}

export interface RichTextValue {
  readonly richText: readonly RichTextRun[];
}

export interface HyperlinkValue {
  readonly text: string;
  /** External URL / mailto:, or "#Sheet2!A1" for an internal location. */
  readonly hyperlink: string;
  readonly tooltip?: string;
}

export interface FormulaValue {
  /** Formula text without the leading "=". */
  readonly formula: string;
  /** Cached result written to the file (shown before Excel recalculates). */
  readonly result?: ScalarValue;
  /**
   * `array`: CSE array formula over `ref`. `dynamic`: Excel 365 dynamic-array formula that spills over
   * `ref` (FILTER, SORT, UNIQUE…). `shared`: one formula filled over `ref` (set on the top-left cell;
   * the other cells carry `kind: 'shared'` without `ref` — see `fillFormula`).
   */
  readonly kind?: 'normal' | 'array' | 'dynamic' | 'shared';
  readonly ref?: string;
}

export type CellValue = null | ScalarValue | RichTextValue | HyperlinkValue | FormulaValue;

export type CellType =
  | 'empty' | 'string' | 'number' | 'boolean' | 'date' | 'error' | 'richText' | 'hyperlink' | 'formula';

export function isCellError(v: unknown): v is CellError {
  return typeof v === 'object' && v !== null && 'error' in v;
}

export function isFormula(v: unknown): v is FormulaValue {
  return typeof v === 'object' && v !== null && 'formula' in v;
}

export function isRichText(v: unknown): v is RichTextValue {
  return typeof v === 'object' && v !== null && 'richText' in v;
}

export function isHyperlink(v: unknown): v is HyperlinkValue {
  return typeof v === 'object' && v !== null && 'hyperlink' in v;
}

export function getValueType(v: CellValue | undefined): CellType {
  if (v === null || v === undefined) return 'empty';
  switch (typeof v) {
    case 'string': return 'string';
    case 'number': return 'number';
    case 'boolean': return 'boolean';
    default:
      if (v instanceof Date) return 'date';
      if (isFormula(v)) return 'formula';
      if (isRichText(v)) return 'richText';
      if (isHyperlink(v)) return 'hyperlink';
      return 'error';
  }
}

/** Plain-text rendering (no number formatting): rich text joined, hyperlinks → text. */
export function valueToText(v: CellValue | undefined): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'number' || typeof v === 'boolean') return String(v);
  if (v instanceof Date) return v.toISOString();
  if (isFormula(v)) return v.result === undefined ? '' : valueToText(v.result);
  if (isRichText(v)) return v.richText.map((r) => r.text).join('');
  if (isHyperlink(v)) return v.text;
  return v.error;
}
