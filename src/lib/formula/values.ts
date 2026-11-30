/**
 * Formula values: scalars, references and arrays; Excel's coercion, comparison and
 * number ↔ text rules; the evaluation context handed to functions; argument helpers.
 */
import type { CellError, ErrorCode } from '../core/types';
import type { Worksheet } from '../core/worksheet';
import type { Ast } from './parser';

export type { CellError } from '../core/types';

/** A single value. `null` = blank (empty cell or omitted argument). */
export type Scalar = number | string | boolean | null | CellError;

/** A rectangular reference (1-based, inclusive). */
export interface RefVal {
  readonly kind: 'ref';
  readonly sheet: Worksheet;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** A row-major array of values (array constants, function results, range contents). */
export interface ArrVal {
  readonly kind: 'arr';
  readonly rows: number;
  readonly cols: number;
  readonly data: readonly Scalar[];
  /** Per-evaluation memo of aggregates over this (cached) array. */
  memo?: Map<string, Scalar>;
  /** Per-evaluation lookup indexes over this (cached) array. */
  aux?: Map<string, unknown>;
}

/** A union of references: (A1:B2,D4). */
export interface UnionVal {
  readonly kind: 'union';
  readonly refs: readonly RefVal[];
}

export type Value = Scalar | RefVal | ArrVal | UnionVal;

// ---------------------------------------------------------------- errors

export const E_NULL: CellError = { error: '#NULL!' };
export const E_DIV0: CellError = { error: '#DIV/0!' };
export const E_VALUE: CellError = { error: '#VALUE!' };
export const E_REF: CellError = { error: '#REF!' };
export const E_NAME: CellError = { error: '#NAME?' };
export const E_NUM: CellError = { error: '#NUM!' };
export const E_NA: CellError = { error: '#N/A' };
export const E_CALC: CellError = { error: '#CALC!' };
const E_SPILL: CellError = { error: '#SPILL!' };
const E_GETTING: CellError = { error: '#GETTING_DATA' };

/** Canonical error object for an error code (case-insensitive), or undefined. */
export function errorOf(code: string): CellError | undefined {
  switch (code.toUpperCase()) {
    case '#NULL!': return E_NULL;
    case '#DIV/0!': return E_DIV0;
    case '#VALUE!': return E_VALUE;
    case '#REF!': return E_REF;
    case '#NAME?': return E_NAME;
    case '#NUM!': return E_NUM;
    case '#N/A': return E_NA;
    case '#CALC!': return E_CALC;
    case '#SPILL!': return E_SPILL;
    case '#GETTING_DATA': return E_GETTING;
    default: return undefined;
  }
}

export function isErr(v: unknown): v is CellError {
  return typeof v === 'object' && v !== null && 'error' in v;
}

/** Error code list in ERROR.TYPE order. */
export const ERROR_TYPE_ORDER: readonly ErrorCode[] = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA'];

// ---------------------------------------------------------------- dates

let sys1904 = false;
const DAY_MS = 86_400_000;
const EPOCH_1900 = -2_209_161_600_000; // Date.UTC(1899, 11, 30)

/** @internal Set by the evaluator for the duration of a (synchronous) evaluation. */
export function setDate1904(on: boolean): boolean {
  const prev = sys1904;
  sys1904 = on;
  return prev;
}

export function isDate1904(): boolean {
  return sys1904;
}

function utcDays(y: number, m: number, d: number): number {
  const dt = new Date(0);
  dt.setUTCFullYear(y, m - 1, d);
  return Math.round((dt.getTime() - EPOCH_1900) / DAY_MS);
}

/** Serial for a (possibly overflowing) year/month/day in the active date system. */
export function ymdToSerial(y: number, m: number, d: number): number {
  const days = utcDays(y, m, d);
  if (sys1904) return days - 1462;
  return days < 61 ? days - 1 : days;
}

/** [year, month, day] of a serial (1900 system keeps the fictitious 1900-02-29 and 1900-01-00). */
export function serialToYmd(serial: number): [number, number, number] {
  let s = Math.floor(serial);
  if (sys1904) s += 1462;
  else {
    if (s === 60) return [1900, 2, 29];
    if (s === 0) return [1900, 1, 0];
    if (s < 60) s += 1;
  }
  const dt = new Date(EPOCH_1900 + s * DAY_MS);
  return [dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate()];
}

/** Serial in 1900-system numbering (for weekday arithmetic). */
export function serial1900(serial: number): number {
  return sys1904 ? Math.floor(serial) + 1462 : Math.floor(serial);
}

export function maxSerial(): number {
  return sys1904 ? 2_957_003 : 2_958_465;
}

export function daysInMonth(y: number, m: number): number {
  const dt = new Date(0);
  dt.setUTCFullYear(y, m, 0);
  return dt.getUTCDate();
}

// ---------------------------------------------------------------- text → number

const PLAIN_NUMBER = /^[+-]?\$?[+-]?(?:\d{1,3}(?:,\d{3})+|\d*)(?:\.\d*)?(?:[eE][+-]?\d+)?%?$/;
const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

function monthOf(word: string): number {
  const w = word.toLowerCase();
  if (w.length < 3) return 0;
  const i = MONTHS.indexOf(w.slice(0, 3));
  if (i < 0) return 0;
  const full = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'][i] as string;
  return full.startsWith(w) || (i === 8 && w === 'sept') ? i + 1 : 0;
}

function fullYear(y: string): number {
  const n = Number(y);
  if (y.length <= 2) return n < 30 ? 2000 + n : 1900 + n;
  return n;
}

function validDate(y: number, m: number, d: number): number | undefined {
  if (m < 1 || m > 12 || d < 1 || y < 1900 || y > 9999) return undefined;
  if (d > daysInMonth(y, m)) {
    if (!(y === 1900 && m === 2 && d === 29) || sys1904) return undefined;
    return 60;
  }
  const s = ymdToSerial(y, m, d);
  return s < 0 ? undefined : s;
}

const TIME_RE = /(?:^|\s)(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*([AaPp][Mm]?)?$|(?:^|\s)(\d{1,2})\s*([AaPp][Mm])$/;

function parseTime(s: string): { frac: number; rest: string } | undefined {
  const m = TIME_RE.exec(s);
  if (!m) return undefined;
  let h = Number(m[1] ?? m[5]);
  const min = Number(m[2] ?? '0');
  const sec = Number(m[3] ?? '0');
  const ap = (m[4] ?? m[6])?.toLowerCase();
  if (min > 59 || sec >= 60) return undefined;
  if (ap) {
    if (h < 1 || h > 12) return h === 0 && ap.startsWith('a') ? { frac: (min * 60 + sec) / 86400, rest: s.slice(0, m.index).trim() } : undefined;
    if (ap.startsWith('p') && h < 12) h += 12;
    if (ap.startsWith('a') && h === 12) h = 0;
  }
  return { frac: (h * 3600 + min * 60 + sec) / 86400, rest: s.slice(0, m.index).trim() };
}

function parseDatePart(s: string): number | undefined {
  let m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/.exec(s);
  if (m) return validDate(Number(m[1]), Number(m[2]), Number(m[3]));
  m = /^(\d{1,2})[-/](\d{1,2})[-/](\d{1,4})$/.exec(s);
  if (m) return validDate(fullYear(m[3] as string), Number(m[1]), Number(m[2]));
  m = /^(\d{1,2})[-/](\d{1,2})$/.exec(s);
  if (m) {
    const a = Number(m[1]);
    const b = Number(m[2]);
    return validDate(new Date().getFullYear(), a, b);
  }
  m = /^(\d{1,2})[-/ ]([A-Za-z]{3,9})\.?(?:[-/ ,]+(\d{1,4}))?$/.exec(s);
  if (m) {
    const mo = monthOf(m[2] as string);
    if (!mo) return undefined;
    return validDate(m[3] ? fullYear(m[3]) : new Date().getFullYear(), mo, Number(m[1]));
  }
  m = /^([A-Za-z]{3,9})\.?[-/ ]+(\d{1,4})(?:[, ]+(\d{1,4}))?$/.exec(s);
  if (m) {
    const mo = monthOf(m[1] as string);
    if (!mo) return undefined;
    const a = m[2] as string;
    if (m[3]) return validDate(fullYear(m[3]), mo, Number(a));
    if (a.length <= 2 && Number(a) <= daysInMonth(new Date().getFullYear(), mo) && Number(a) >= 1) {
      return validDate(new Date().getFullYear(), mo, Number(a));
    }
    return validDate(fullYear(a), mo, 1);
  }
  return undefined;
}

/** Date/time text → serial (Excel's DATEVALUE/TIMEVALUE parsing, en-US), or undefined. */
export function parseDateTime(text: string): number | undefined {
  const s = text.trim();
  if (!s || s.length > 64) return undefined;
  const t = parseTime(s);
  if (t) {
    if (!t.rest) return t.frac;
    const d = parseDatePart(t.rest);
    return d === undefined ? undefined : d + t.frac;
  }
  return parseDatePart(s);
}

/** Text → number the way Excel coerces text in arithmetic ("3", " 1,234.5 ", "50%", "$5", "(2)", dates, times). */
export function textToNumber(text: string): number | undefined {
  let s = text.trim();
  if (!s) return undefined;
  let neg = false;
  if (s.charCodeAt(0) === 40 && s.charCodeAt(s.length - 1) === 41) {
    s = s.slice(1, -1).trim();
    neg = true;
  }
  if (s.length < 40 && PLAIN_NUMBER.test(s) && /\d/.test(s)) {
    let pct = false;
    if (s.endsWith('%')) {
      pct = true;
      s = s.slice(0, -1);
    }
    let sign = 1;
    let body = '';
    for (let i = 0; i < s.length; i++) {
      const c = s[i] as string;
      if (c === '-') sign = -sign;
      else if (c !== '+' && c !== '$' && c !== ',') body += c;
    }
    let n = Number(body) * sign;
    if (!Number.isFinite(n)) return undefined;
    if (pct) n /= 100;
    return neg ? -n : n;
  }
  if (neg) return undefined;
  return parseDateTime(s);
}

// ---------------------------------------------------------------- number → text

/** Number as Excel converts it to text (15 significant digits, "General"-like). */
export function numberToText(n: number): string {
  if (n === 0 || !Number.isFinite(n)) return Number.isFinite(n) ? '0' : String(n);
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  const p = Math.abs(n).toExponential(14); // d.dddddddddddddde±x
  const e = p.indexOf('e');
  let digits = p.slice(0, 1) + p.slice(2, e);
  const exp = Number(p.slice(e + 1));
  digits = digits.replace(/0+$/, '');
  if (digits === '') return '0';
  if (exp < -307) return '0';
  let dec: string;
  if (exp >= 0) {
    dec = digits.length <= exp + 1 ? digits + '0'.repeat(exp + 1 - digits.length) : `${digits.slice(0, exp + 1)}.${digits.slice(exp + 1)}`;
  } else dec = `0.${'0'.repeat(-exp - 1)}${digits}`;
  if (dec.length > 20) {
    const mant = digits.length > 1 ? `${digits[0]}.${digits.slice(1)}` : digits;
    const es = String(Math.abs(exp));
    dec = `${mant}E${exp < 0 ? '-' : '+'}${es.length < 2 ? `0${es}` : es}`;
  }
  return n < 0 ? `-${dec}` : dec;
}

// ---------------------------------------------------------------- coercion

export function toNum(v: Scalar): number | CellError {
  switch (typeof v) {
    case 'number': return v;
    case 'boolean': return v ? 1 : 0;
    case 'string': {
      const n = textToNumber(v);
      return n === undefined ? E_VALUE : n;
    }
    default:
      return v === null ? 0 : v;
  }
}

export function toStr(v: Scalar): string | CellError {
  switch (typeof v) {
    case 'string': return v;
    case 'number': return numberToText(v);
    case 'boolean': return v ? 'TRUE' : 'FALSE';
    default:
      return v === null ? '' : v;
  }
}

export function toBool(v: Scalar): boolean | CellError {
  switch (typeof v) {
    case 'boolean': return v;
    case 'number': return v !== 0;
    case 'string': {
      const l = v.toLowerCase();
      if (l === 'true') return true;
      if (l === 'false') return false;
      return E_VALUE;
    }
    default:
      return v === null ? false : v;
  }
}

/** Equal to 15 significant digits (Excel's comparison tolerance). */
export function nearlyEqual(a: number, b: number): boolean {
  if (a === b) return true;
  const d = Math.abs(a - b);
  return d <= Math.max(Math.abs(a), Math.abs(b)) * 1e-15;
}

function rank(v: number | string | boolean): number {
  return typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
}

/** Compare two non-error scalars with Excel's operator rules (numbers < text < logicals). */
export function compareScalars(a: Scalar, b: Scalar): number {
  if (a === null && b === null) return 0;
  const x = a === null ? blankLike(b) : a;
  const y = b === null ? blankLike(a) : b;
  if (isErr(x) || isErr(y)) return 0;
  const rx = rank(x);
  const ry = rank(y);
  if (rx !== ry) return rx < ry ? -1 : 1;
  if (rx === 0) return nearlyEqual(x as number, y as number) ? 0 : (x as number) < (y as number) ? -1 : 1;
  if (rx === 1) {
    const sx = (x as string).toLowerCase();
    const sy = (y as string).toLowerCase();
    return sx === sy ? 0 : sx < sy ? -1 : 1;
  }
  return x === y ? 0 : x ? 1 : -1;
}

function blankLike(v: Scalar): number | string | boolean {
  return typeof v === 'string' ? '' : typeof v === 'boolean' ? false : 0;
}

/** Exact-match equality used by lookups (no blank coercion; text case-insensitive). */
export function lookupEq(a: Scalar, b: Scalar): boolean {
  if (typeof a !== typeof b || a === null || b === null) return false;
  if (typeof a === 'string') return a.toLowerCase() === (b as string).toLowerCase();
  if (isErr(a)) return isErr(b) && a.error === b.error;
  return a === b;
}

// ---------------------------------------------------------------- context & function types

export interface Ctx {
  /** Sheet, row and column of the formula being evaluated. */
  readonly sheet: Worksheet;
  readonly row: number;
  readonly col: number;
  cell(ws: Worksheet, row: number, col: number): Scalar;
  /** Values of a reference (row-major; whole columns/rows clipped to the used area). */
  grid(ref: RefVal): ArrVal;
  evaluate(node: Ast): Value;
  pushScope(vars: Map<string, Value>): void;
  popScope(): void;
  /** INDIRECT: resolve reference text. */
  resolveText(text: string): Value;
  isSubtotalCell(ws: Worksheet, row: number, col: number): boolean;
  isRowHidden(ws: Worksheet, row: number): boolean;
  isFormulaCell(ws: Worksheet, row: number, col: number): boolean;
  sheetIndex(ws: Worksheet): number;
}

export type FnImpl = (args: readonly Value[], ctx: Ctx) => Value;
export interface LazyFn {
  readonly lazy: (args: readonly Ast[], ctx: Ctx) => Value;
}
export type FnEntry = FnImpl | LazyFn;
export type FnTable = Record<string, FnEntry>;

// ---------------------------------------------------------------- value helpers

export function mkArr(rows: number, cols: number, data: readonly Scalar[]): ArrVal {
  return { kind: 'arr', rows, cols, data };
}

export function mkRef(sheet: Worksheet, top: number, left: number, bottom: number, right: number): RefVal {
  return { kind: 'ref', sheet, top, left, bottom, right };
}

/** True for multi-cell references and arrays with more than one element. */
export function isMulti(v: Value): v is RefVal | ArrVal | UnionVal {
  if (v === null || typeof v !== 'object' || isErr(v)) return false;
  if (v.kind === 'ref') return v.top !== v.bottom || v.left !== v.right;
  if (v.kind === 'arr') return v.rows * v.cols > 1;
  return true;
}

export function isRef(v: Value): v is RefVal {
  return v !== null && typeof v === 'object' && (v as RefVal).kind === 'ref';
}

/** Scalar view of a value: single cell, top-left of a range/array. */
export function scalar(v: Value, ctx: Ctx): Scalar {
  if (v === null || typeof v !== 'object' || isErr(v)) return v;
  if (v.kind === 'ref') return ctx.cell(v.sheet, v.top, v.left);
  if (v.kind === 'arr') return v.data[0] ?? null;
  return E_VALUE;
}

/** Array view of a value (scalars become 1×1). */
export function toArr(v: Value, ctx: Ctx): ArrVal {
  if (v === null || typeof v !== 'object' || isErr(v)) return mkArr(1, 1, [v]);
  if (v.kind === 'ref') return ctx.grid(v);
  if (v.kind === 'arr') return v;
  if (v.refs.length === 1) return ctx.grid(v.refs[0] as RefVal);
  return mkArr(1, 1, [E_VALUE]);
}

export function num(v: Value, ctx: Ctx): number | CellError {
  return toNum(scalar(v, ctx));
}

export function str(v: Value, ctx: Ctx): string | CellError {
  return toStr(scalar(v, ctx));
}

export function bool(v: Value, ctx: Ctx): boolean | CellError {
  return toBool(scalar(v, ctx));
}

/** Optional numeric argument (absent or omitted → `def`). */
export function optNum(args: readonly Value[], i: number, ctx: Ctx, def: number): number | CellError {
  const v = args[i];
  return v === undefined || v === null ? def : num(v, ctx);
}

export function optBool(args: readonly Value[], i: number, ctx: Ctx, def: boolean): boolean | CellError {
  const v = args[i];
  return v === undefined || v === null ? def : bool(v, ctx);
}

/** Element (i, j) of a broadcast array (size-1 dimensions repeat; outside → #N/A). */
export function pick(a: ArrVal, i: number, j: number): Scalar {
  const r = a.rows === 1 ? 0 : i;
  const c = a.cols === 1 ? 0 : j;
  if (r >= a.rows || c >= a.cols) return E_NA;
  return a.data[r * a.cols + c] ?? null;
}

/**
 * Wrap a scalar implementation so range/array arguments are evaluated element-wise
 * (dynamic-array lifting). Only the first `liftCount` arguments lift.
 */
export function lift(impl: (a: Scalar[], ctx: Ctx) => Scalar, liftCount = 255): FnImpl {
  return (args, ctx) => {
    const n = args.length;
    const sc: Scalar[] = new Array<Scalar>(n);
    let arrs: (ArrVal | undefined)[] | undefined;
    let rows = 1;
    let cols = 1;
    for (let i = 0; i < n; i++) {
      const v = args[i] as Value;
      if (i < liftCount && isMulti(v)) {
        const a = toArr(v, ctx);
        arrs ??= new Array<ArrVal | undefined>(n);
        arrs[i] = a;
        if (a.rows > rows) rows = a.rows;
        if (a.cols > cols) cols = a.cols;
      } else sc[i] = scalar(v, ctx);
    }
    if (!arrs) return impl(sc, ctx);
    const out: Scalar[] = new Array<Scalar>(rows * cols);
    for (let i = 0; i < rows; i++) {
      for (let j = 0; j < cols; j++) {
        const cur = sc.slice();
        for (let k = 0; k < n; k++) {
          const a = arrs[k];
          if (a) cur[k] = pick(a, i, j);
        }
        out[i * cols + j] = impl(cur, ctx);
      }
    }
    return mkArr(rows, cols, out);
  };
}

/** Visit aggregate argument values. `fromRange` = the value came from a reference or array. */
export function eachValue(
  args: readonly Value[],
  ctx: Ctx,
  fn: (v: Scalar, fromRange: boolean) => CellError | undefined,
): CellError | undefined {
  for (const a of args) {
    if (a !== null && typeof a === 'object' && !isErr(a)) {
      const list = a.kind === 'union' ? a.refs.map((r) => ctx.grid(r)) : [toArr(a, ctx)];
      for (const g of list) {
        const d = g.data;
        for (let i = 0; i < d.length; i++) {
          const e = fn(d[i] ?? null, true);
          if (e) return e;
        }
      }
    } else {
      const e = fn(a, false);
      if (e) return e;
    }
  }
  return undefined;
}

/**
 * Numbers of aggregate arguments. Direct values coerce (text numbers, logicals; bad text →
 * #VALUE!); values from ranges count only numbers — or, with `a`, text as 0 and logicals as 1/0.
 */
export function collectNumbers(args: readonly Value[], ctx: Ctx, a = false): number[] | CellError {
  const out: number[] = [];
  const e = eachValue(args, ctx, (v, fromRange) => {
    if (typeof v === 'number') out.push(v);
    else if (v === null) return undefined;
    else if (isErr(v)) return v;
    else if (fromRange) {
      if (a) out.push(typeof v === 'boolean' ? (v ? 1 : 0) : 0);
    } else {
      const n = toNum(v);
      if (isErr(n)) return n;
      out.push(n);
    }
    return undefined;
  });
  return e ?? out;
}

/** Memoised aggregate over a single reference argument (cached grids are shared across formulas). */
export function memoRef(args: readonly Value[], ctx: Ctx, key: string, compute: () => Scalar): Scalar {
  const only = args.length === 1 ? args[0] : undefined;
  if (only === undefined || !isRef(only) || !isMulti(only)) return compute();
  const g = ctx.grid(only);
  const hit = g.memo?.get(key);
  if (hit !== undefined) return hit;
  const v = compute();
  (g.memo ??= new Map()).set(key, v);
  return v;
}

/** Flatten a value to its elements (row-major). */
export function flat(v: Value, ctx: Ctx): readonly Scalar[] {
  if (v !== null && typeof v === 'object' && !isErr(v) && v.kind === 'union') {
    const out: Scalar[] = [];
    for (const r of v.refs) for (const x of ctx.grid(r).data) out.push(x);
    return out;
  }
  return toArr(v, ctx).data;
}

/** Dimensions of a value without materialising it. */
export function dims(v: Value): [number, number] {
  if (v !== null && typeof v === 'object' && !isErr(v)) {
    if (v.kind === 'ref') return [v.bottom - v.top + 1, v.right - v.left + 1];
    if (v.kind === 'arr') return [v.rows, v.cols];
  }
  return [1, 1];
}

/** Numeric scalar argument; absent or blank → `def`. */
export function argNum(a: readonly Scalar[], i: number, def = 0): number | CellError {
  const v = a[i];
  return v === undefined || v === null ? def : toNum(v);
}

/** Text scalar argument; absent or blank → `def`. */
export function argStr(a: readonly Scalar[], i: number, def = ''): string | CellError {
  const v = a[i];
  return v === undefined || v === null ? def : toStr(v);
}

/** Logical scalar argument; absent or blank → `def`. */
export function argBool(a: readonly Scalar[], i: number, def = false): boolean | CellError {
  const v = a[i];
  return v === undefined || v === null ? def : toBool(v);
}

/** Map over the first argument when it is an array/range (dynamic-array lifting), else apply once. */
export function liftFirst(args: readonly Value[], ctx: Ctx, fn: (x: Scalar) => Scalar): Value {
  const v = args[0] ?? null;
  if (!isMulti(v)) return fn(scalar(v, ctx));
  const a = toArr(v, ctx);
  return mkArr(a.rows, a.cols, a.data.map((x) => fn(x)));
}

/** Clean binary noise: round to 15 significant digits. */
export function clean15(x: number): number {
  return Number.isFinite(x) && x !== 0 ? Number(x.toPrecision(15)) : x;
}

/** x^y with Excel's rules: 0^0 → #NUM!, 0^-n → #DIV/0!, odd roots of negatives are real. */
export function power(x: number, y: number): number | CellError {
  if (x === 0 && y === 0) return E_NUM;
  if (x === 0 && y < 0) return E_DIV0;
  if (x < 0 && !Number.isInteger(y)) {
    const inv = 1 / y;
    const k = Math.round(inv);
    if (Math.abs(inv - k) > 1e-10 || k % 2 === 0) return E_NUM;
    return -Math.exp(Math.log(-x) * y);
  }
  const r = Math.pow(x, y);
  return Number.isFinite(r) ? r : E_NUM;
}
