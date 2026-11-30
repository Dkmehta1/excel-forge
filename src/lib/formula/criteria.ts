/**
 * *IF(S) criteria (">=10", "<>x", "a*", "?b", "=", "") and Excel wildcards (* ? with ~ escape).
 * The wildcard matcher is iterative (no regex, no exponential backtracking).
 */
import { MAX_COLS, MAX_ROWS } from '../core/limits';
import type { CellError } from '../core/types';
import { E_VALUE, errorOf, isErr, isRef, lift, mkRef, nearlyEqual, textToNumber, toArr } from './values';
import type { ArrVal, Ctx, Scalar, Value } from './values';

const STAR = -2;
const QMARK = -1;

/** A compiled wildcard pattern (lower-cased). `toks` undefined = no wildcards (plain text). */
export interface Wild {
  readonly plain: string;
  readonly toks: readonly number[] | undefined;
}

export function compileWild(pattern: string, useWildcards = true): Wild {
  const p = pattern.toLowerCase();
  if (!useWildcards || !/[*?~]/.test(p)) return { plain: p, toks: undefined };
  const toks: number[] = [];
  let plain = '';
  let wild = false;
  for (let i = 0; i < p.length; i++) {
    const c = p.charCodeAt(i);
    if (c === 126 && i + 1 < p.length && /[*?~]/.test(p[i + 1] as string)) {
      toks.push(p.charCodeAt(++i));
      plain += p[i];
    } else if (c === 42) {
      toks.push(STAR);
      wild = true;
    } else if (c === 63) {
      toks.push(QMARK);
      wild = true;
    } else {
      toks.push(c);
      plain += p[i];
    }
  }
  return { plain, toks: wild ? toks : undefined };
}

function matchToks(toks: readonly number[], s: string, from: number): boolean {
  let i = from;
  let j = 0;
  let star = -1;
  let mark = 0;
  const n = s.length;
  while (i < n) {
    const t = toks[j];
    if (j < toks.length && (t === QMARK || t === s.charCodeAt(i))) {
      i++;
      j++;
    } else if (j < toks.length && t === STAR) {
      star = j++;
      mark = i;
    } else if (star >= 0) {
      j = star + 1;
      i = ++mark;
    } else return false;
  }
  while (j < toks.length && toks[j] === STAR) j++;
  return j === toks.length;
}

/** Whole-text match of a lower-cased string. */
export function wildTest(w: Wild, lower: string): boolean {
  return w.toks ? matchToks(w.toks, lower, 0) : w.plain === lower;
}

/** First position (0-based) at or after `from` where the pattern matches a substring, or -1. */
export function wildFind(w: Wild, lower: string, from: number): number {
  if (!w.toks) return lower.indexOf(w.plain, from);
  const toks = [...w.toks, STAR];
  for (let i = from; i <= lower.length; i++) if (matchToks(toks, lower, i)) return i;
  return -1;
}

export type Matcher = (v: Scalar) => boolean;

function cmpOp(op: string, c: number): boolean {
  switch (op) {
    case '<': return c < 0;
    case '<=': return c <= 0;
    case '>': return c > 0;
    case '>=': return c >= 0;
    case '<>': return c !== 0;
    default: return c === 0;
  }
}

/** Compile an *IF criterion into a predicate over cell values. */
export function compileCriterion(crit: Scalar): Matcher {
  if (crit === null) crit = 0;
  if (typeof crit === 'number') {
    const n = crit;
    return (v) => (typeof v === 'number' ? nearlyEqual(v, n) : typeof v === 'string' && textToNumber(v) === n);
  }
  if (typeof crit === 'boolean') {
    const b = crit;
    return (v) => v === b;
  }
  if (isErr(crit)) {
    const code = crit.error;
    return (v) => isErr(v) && v.error === code;
  }
  let op = '';
  let rest = crit;
  for (const o of ['<=', '>=', '<>', '<', '>', '=']) {
    if (crit.startsWith(o)) {
      op = o;
      rest = crit.slice(o.length);
      break;
    }
  }
  if (rest === '') {
    if (op === '') return (v) => v === null || v === '';
    if (op === '=') return (v) => v === null;
    if (op === '<>') return (v) => v !== null;
    return () => false;
  }
  const n = textToNumber(rest);
  if (n !== undefined) {
    if (op === '' || op === '=') return (v) => (typeof v === 'number' ? nearlyEqual(v, n) : typeof v === 'string' && textToNumber(v) === n);
    if (op === '<>') return (v) => !(typeof v === 'number' ? nearlyEqual(v, n) : typeof v === 'string' && textToNumber(v) === n);
    return (v) => typeof v === 'number' && cmpOp(op, nearlyEqual(v, n) ? 0 : v < n ? -1 : 1);
  }
  const upper = rest.toUpperCase();
  if (upper === 'TRUE' || upper === 'FALSE') {
    const b = upper === 'TRUE';
    if (op === '<>') return (v) => v !== b;
    if (op === '' || op === '=') return (v) => v === b;
    return (v) => typeof v === 'boolean' && cmpOp(op, v === b ? 0 : v ? 1 : -1);
  }
  const err = errorOf(rest);
  if (err) {
    if (op === '<>') return (v) => !(isErr(v) && v.error === err.error);
    return (v) => isErr(v) && v.error === err.error;
  }
  if (op === '' || op === '=' || op === '<>') {
    const w = compileWild(rest);
    const neg = op === '<>';
    return (v) => (typeof v === 'string' && wildTest(w, v.toLowerCase())) !== neg;
  }
  const lower = rest.toLowerCase();
  return (v) => {
    if (typeof v !== 'string') return false;
    const s = v.toLowerCase();
    return cmpOp(op, s === lower ? 0 : s < lower ? -1 : 1);
  };
}

/** Values of `v` resized to rows×cols from its top-left cell (the SUMIF sum_range rule). */
export function sizedTo(v: Value, rows: number, cols: number, ctx: Ctx): ArrVal {
  if (isRef(v)) {
    return ctx.grid(mkRef(v.sheet, v.top, v.left, Math.min(MAX_ROWS, v.top + rows - 1), Math.min(MAX_COLS, v.left + cols - 1)));
  }
  return toArr(v, ctx);
}

/** Positions matching every (range, criterion) pair; all ranges must have the same shape. */
export function criteriaMask(ranges: readonly ArrVal[], crits: readonly Scalar[]): Uint8Array | CellError {
  const first = ranges[0];
  if (!first) return E_VALUE;
  const mask = new Uint8Array(first.data.length).fill(1);
  for (let k = 0; k < ranges.length; k++) {
    const r = ranges[k] as ArrVal;
    if (r.rows !== first.rows || r.cols !== first.cols) return E_VALUE;
    const m = compileCriterion(crits[k] ?? null);
    const d = r.data;
    for (let i = 0; i < d.length; i++) if (mask[i] && !m(d[i] ?? null)) mask[i] = 0;
  }
  return mask;
}

function critKey(c: Scalar): string {
  if (c === null) return 'z';
  if (isErr(c)) return `e${c.error}`;
  return `${typeof c}:${String(c)}`;
}

/**
 * Memoise a single-criterion aggregate (COUNTIF/SUMIF/AVERAGEIF) on its criteria range: cached
 * range grids are shared by every formula in an evaluation pass, so repeated criteria are free.
 */
export function memoCriterion(range: ArrVal, kind: string, target: ArrVal | undefined, crit: Scalar, compute: () => Scalar): Scalar {
  const aux = (range.aux ??= new Map());
  let byTarget = aux.get(kind) as Map<ArrVal | undefined, Map<string, Scalar>> | undefined;
  if (!byTarget) {
    byTarget = new Map();
    aux.set(kind, byTarget);
  }
  let m = byTarget.get(target);
  if (!m) {
    m = new Map();
    byTarget.set(target, m);
  }
  const k = critKey(crit);
  const hit = m.get(k);
  if (hit !== undefined) return hit;
  const v = compute();
  m.set(k, v);
  return v;
}

/** Run an *IF(S) aggregate for each criterion value (array criteria give an array result). */
export function withCriteria(critArgs: readonly Value[], ctx: Ctx, fn: (crits: Scalar[]) => Scalar): Value {
  return lift((cs) => fn(cs))(critArgs, ctx);
}
