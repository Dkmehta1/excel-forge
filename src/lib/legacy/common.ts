/** Helpers shared by the legacy readers (ODS, XLSB, XLS). Small on purpose: each reader stays separable. */
import type { DateMode } from '../core/date';
import { InvalidFileError } from '../core/errors';
import { MAX_SHEET_NAME } from '../core/limits';
import type { CellError, ErrorCode } from '../core/types';
import type { Workbook } from '../core/workbook';
import type { SheetState, Worksheet } from '../core/worksheet';
import { BUILTIN_NUMFMTS, isBuiltinDateId, isDateFormat } from '../styles/builtin-numfmts';
import type { Font, Style } from '../styles/model';
import type { ReaderLimits } from '../zip/limits';

export interface LegacyReadOptions {
  /** Reader safety limits (ZIP / XML), as for `readXlsx`. */
  readonly limits?: Partial<ReaderLimits>;
  /** How date serials become JS Dates (default 'utc'). */
  readonly dateMode?: DateMode;
  /** Convert numbers with a date format into Date objects (default true). */
  readonly cellDates?: boolean;
}

/** Cap on cells materialised from one file (repeat counts, MULRK runs…) — keeps hostile input bounded. */
export const MAX_LEGACY_CELLS = 20_000_000;

/** BIFF8 / XLSB error byte → error value. */
export function biffError(code: number): CellError {
  const e: ErrorCode =
    code === 0x00 ? '#NULL!' : code === 0x07 ? '#DIV/0!' : code === 0x0f ? '#VALUE!' : code === 0x17 ? '#REF!'
    : code === 0x1d ? '#NAME?' : code === 0x24 ? '#NUM!' : code === 0x2b ? '#GETTING_DATA' : '#N/A';
  return { error: e };
}

/** RkNumber (BIFF8 RK / XLSB BrtCellRk): 30-bit int or the high 30 bits of a double, optionally ÷100. */
export function rkValue(rk: number): number {
  let v: number;
  if (rk & 2) v = rk >> 2;
  else {
    const dv = new DataView(new ArrayBuffer(8));
    dv.setUint32(4, rk & 0xfffffffc, true);
    v = dv.getFloat64(0, true);
  }
  return rk & 1 ? v / 100 : v;
}

const FORBIDDEN = /[:\\/?*[\]]/g;

/** Add a sheet whose name came from a file: repair names Excel would refuse instead of failing the read. */
export function addSheet(wb: Workbook, raw: string, state: SheetState): Worksheet {
  let base = raw.replace(FORBIDDEN, '_').replace(/^'+|'+$/g, '').slice(0, MAX_SHEET_NAME) || 'Sheet';
  if (base.toLowerCase() === 'history') base = 'History_';
  let name = base;
  for (let i = 2; wb.getWorksheet(name); i++) {
    if (i > 100_000) throw new InvalidFileError('Too many duplicate sheet names');
    const suffix = ` (${i})`;
    name = base.slice(0, MAX_SHEET_NAME - suffix.length) + suffix;
  }
  return wb.addWorksheet(name, { state });
}

export interface BiffXf {
  readonly fmt: number;
  readonly font?: Font;
}

/** Cell formats (XF records) → workbook style ids + "is a date format" flags. */
export function mapXfs(wb: Workbook, xfs: readonly BiffXf[], fmts: ReadonlyMap<number, string>): { ids: number[]; isDate: boolean[] } {
  const ids: number[] = [];
  const isDate: boolean[] = [];
  for (const xf of xfs) {
    const code = fmts.get(xf.fmt) ?? BUILTIN_NUMFMTS.get(xf.fmt);
    const s: { -readonly [K in keyof Style]?: Style[K] } = {};
    if (code !== undefined && code !== 'General') s.numFmt = code;
    if (xf.font) s.font = xf.font;
    ids.push(s.numFmt || s.font ? wb.styles.intern(s) : 0);
    isDate.push(code !== undefined ? isDateFormat(code) : isBuiltinDateId(xf.fmt));
  }
  return { ids, isDate };
}

/** Bold / italic only — the cheap part of a legacy font record. */
export function fontOf(bold: boolean, italic: boolean): Font | undefined {
  if (!bold && !italic) return undefined;
  return { ...(bold ? { bold: true } : {}), ...(italic ? { italic: true } : {}) };
}
