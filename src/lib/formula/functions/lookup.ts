/** Lookup & reference functions, including the dynamic-array ones (FILTER, SORT, UNIQUE, ...). */
import { columnToLetters, quoteSheetName } from '../../core/address';
import { MAX_COLS, MAX_ROWS } from '../../core/limits';
import { compileWild, wildTest } from '../criteria';
import {
  E_CALC, E_NA, E_REF, E_VALUE, argBool, argNum, argStr, compareScalars, dims, isErr, isMulti, isRef, lift,
  liftFirst, lookupEq, mkArr, mkRef, num, scalar, str, toArr, toBool,
} from '../values';
import type { ArrVal, CellError, Ctx, FnTable, Scalar, Value } from '../values';

// ---------------------------------------------------------------- search helpers

function column(a: ArrVal, j: number): readonly Scalar[] {
  if (a.cols === 1) return a.data;
  const key = `c${j}`;
  const hit = a.aux?.get(key) as Scalar[] | undefined;
  if (hit) return hit;
  const out: Scalar[] = new Array<Scalar>(a.rows);
  for (let i = 0; i < a.rows; i++) out[i] = a.data[i * a.cols + j] ?? null;
  (a.aux ??= new Map()).set(key, out);
  return out;
}

function row(a: ArrVal, i: number): readonly Scalar[] {
  return a.rows === 1 ? a.data : a.data.slice(i * a.cols, (i + 1) * a.cols);
}

function hashKey(v: Scalar): string | undefined {
  if (typeof v === 'number') return `n${v}`;
  if (typeof v === 'string') return `s${v.toLowerCase()}`;
  if (typeof v === 'boolean') return `b${v}`;
  return undefined;
}

/** Exact-match index (first occurrence) cached on a values vector. */
function exactIndex(owner: ArrVal, key: string, vals: readonly Scalar[]): Map<string, number> {
  let m = owner.aux?.get(key) as Map<string, number> | undefined;
  if (!m) {
    m = new Map();
    for (let i = 0; i < vals.length; i++) {
      const k = hashKey(vals[i] ?? null);
      if (k !== undefined && !m.has(k)) m.set(k, i);
    }
    (owner.aux ??= new Map()).set(key, m);
  }
  return m;
}

/** Position of an exact match (case-insensitive; wildcards for text when allowed), or -1. */
function findExact(vals: readonly Scalar[], x: Scalar, wildcards: boolean, reverse = false, owner?: ArrVal, ownerKey?: string): number {
  if (typeof x === 'string') {
    const w = compileWild(x, wildcards);
    if (!w.toks && owner && ownerKey && !reverse && vals.length >= 16) return exactIndex(owner, ownerKey, vals).get(`s${w.plain}`) ?? -1;
    const n = vals.length;
    for (let k = 0; k < n; k++) {
      const i = reverse ? n - 1 - k : k;
      const v = vals[i];
      if (typeof v === 'string' && wildTest(w, v.toLowerCase())) return i;
    }
    return -1;
  }
  if (owner && ownerKey && !reverse && vals.length >= 16) {
    const k = hashKey(x);
    return k === undefined ? -1 : (exactIndex(owner, ownerKey, vals).get(k) ?? -1);
  }
  const n = vals.length;
  for (let k = 0; k < n; k++) {
    const i = reverse ? n - 1 - k : k;
    if (lookupEq(vals[i] ?? null, x)) return i;
  }
  return -1;
}

function cmpTyped(v: Scalar, x: Scalar): number | undefined {
  if (v === null || isErr(v) || typeof v !== typeof x) return undefined;
  return compareScalars(v, x);
}

/** Binary search: last position with value ≤ x (ascending) or ≥ x (descending), or -1. */
function approx(vals: readonly Scalar[], x: Scalar, desc: boolean): number {
  let lo = 0;
  let hi = vals.length - 1;
  let found = -1;
  while (lo <= hi) {
    let mid = (lo + hi) >> 1;
    let c = cmpTyped(vals[mid] ?? null, x);
    if (c === undefined) {
      let m = mid - 1;
      while (m >= lo && (c = cmpTyped(vals[m] ?? null, x)) === undefined) m--;
      if (m < lo || c === undefined) {
        lo = mid + 1;
        continue;
      }
      mid = m;
    }
    if (desc ? c >= 0 : c <= 0) {
      found = mid;
      lo = mid + 1;
    } else hi = mid - 1;
  }
  return found;
}

function lookupValue(v: Value, ctx: Ctx): Scalar {
  const s = scalar(v, ctx);
  return s === null ? 0 : s;
}

function vectorOf(a: ArrVal): readonly Scalar[] | undefined {
  return a.rows === 1 || a.cols === 1 ? a.data : undefined;
}

/** XLOOKUP / XMATCH search. */
function xfind(vals: readonly Scalar[], x: Scalar, matchMode: number, searchMode: number): number {
  const n = vals.length;
  if (searchMode === 2 || searchMode === -2) {
    const desc = searchMode === -2;
    const i = approx(vals, x, desc);
    const exact = i >= 0 && cmpTyped(vals[i] ?? null, x) === 0;
    if (matchMode === 0 || matchMode === 2) return exact ? i : -1;
    if (exact) return i;
    if (matchMode === -1) return desc ? (i + 1 < n ? i + 1 : -1) : i;
    return desc ? i : i + 1 < n ? i + 1 : -1;
  }
  const reverse = searchMode === -1;
  if (matchMode === 0 || matchMode === 2) return findExact(vals, x, matchMode === 2, reverse);
  let best = -1;
  for (let k = 0; k < n; k++) {
    const i = reverse ? n - 1 - k : k;
    const c = cmpTyped(vals[i] ?? null, x);
    if (c === undefined) continue;
    if (c === 0) return i;
    if (matchMode === -1 ? c < 0 : c > 0) {
      if (best < 0) best = i;
      else {
        const d = compareScalars(vals[i] ?? null, vals[best] ?? null);
        if (matchMode === -1 ? d > 0 : d < 0) best = i;
      }
    }
  }
  return best;
}

// ---------------------------------------------------------------- array helpers

function sortCmp(a: Scalar, b: Scalar): number {
  const ra = a === null ? 4 : isErr(a) ? 3 : 0;
  const rb = b === null ? 4 : isErr(b) ? 3 : 0;
  if (ra || rb) return ra - rb;
  return compareScalars(a, b);
}

function rowsOf(a: ArrVal, byCol: boolean): Scalar[][] {
  const out: Scalar[][] = [];
  if (!byCol) for (let i = 0; i < a.rows; i++) out.push(a.data.slice(i * a.cols, (i + 1) * a.cols) as Scalar[]);
  else for (let j = 0; j < a.cols; j++) out.push(column(a, j) as Scalar[]);
  return out;
}

function fromRows(lines: Scalar[][], byCol: boolean): Value {
  if (lines.length === 0) return E_CALC;
  const len = (lines[0] as Scalar[]).length;
  const data: Scalar[] = [];
  if (!byCol) {
    for (const l of lines) for (const v of l) data.push(v);
    return mkArr(lines.length, len, data);
  }
  for (let i = 0; i < len; i++) for (const l of lines) data.push(l[i] ?? null);
  return mkArr(len, lines.length, data);
}

function blankToZero(a: ArrVal): ArrVal {
  return a.data.includes(null) ? mkArr(a.rows, a.cols, a.data.map((v) => (v === null ? 0 : v))) : a;
}

function sliceResult(src: Value, ctx: Ctx, idx: number, vertical: boolean): Value {
  if (isRef(src)) {
    return vertical ? mkRef(src.sheet, src.top + idx, src.left, src.top + idx, src.right) : mkRef(src.sheet, src.top, src.left + idx, src.bottom, src.left + idx);
  }
  const a = toArr(src, ctx);
  if (vertical) return a.cols === 1 ? (a.data[idx] ?? null) : mkArr(1, a.cols, row(a, idx) as Scalar[]);
  return a.rows === 1 ? (a.data[idx] ?? null) : mkArr(a.rows, 1, column(a, idx) as Scalar[]);
}

function intArg(v: Value | undefined, ctx: Ctx, def: number): number | CellError {
  if (v === undefined || v === null) return def;
  const n = num(v, ctx);
  return isErr(n) ? n : Math.trunc(n);
}

function indexOf(src: Value, r: number, c: number | undefined, ctx: Ctx): Value {
  if (isRef(src)) {
    const h = src.bottom - src.top + 1;
    const w = src.right - src.left + 1;
    let rr = r;
    let cc = c;
    if (cc === undefined) {
      if (h === 1 && w > 1) {
        cc = rr;
        rr = 1;
      } else cc = w === 1 ? 1 : 0;
    }
    if (rr < 0 || cc < 0 || rr > h || cc > w) return E_REF;
    return mkRef(src.sheet, rr === 0 ? src.top : src.top + rr - 1, cc === 0 ? src.left : src.left + cc - 1, rr === 0 ? src.bottom : src.top + rr - 1, cc === 0 ? src.right : src.left + cc - 1);
  }
  const a = toArr(src, ctx);
  let rr = r;
  let cc = c;
  if (cc === undefined) {
    if (a.rows === 1 && a.cols > 1) {
      cc = rr;
      rr = 1;
    } else cc = a.cols === 1 ? 1 : 0;
  }
  if (rr < 0 || cc < 0 || rr > a.rows || cc > a.cols) return E_REF;
  if (rr > 0 && cc > 0) return a.data[(rr - 1) * a.cols + cc - 1] ?? null;
  if (rr === 0 && cc === 0) return a;
  if (rr === 0) return mkArr(a.rows, 1, column(a, cc - 1) as Scalar[]);
  return mkArr(1, a.cols, row(a, rr - 1) as Scalar[]);
}

/** R1C1 reference text (INDIRECT(text, FALSE)). */
function parseR1C1(text: string, ctx: Ctx): Value {
  const m = /^(?:(.+)!)?R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?::R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?)?$/i.exec(text.trim());
  if (!m) return E_REF;
  let ws = ctx.sheet;
  if (m[1]) {
    const name = m[1].startsWith("'") && m[1].endsWith("'") ? m[1].slice(1, -1).replace(/''/g, "'") : m[1];
    const hit = ctx.resolveText(`${quoteSheetName(name)}!A1`);
    if (!isRef(hit)) return E_REF;
    ws = hit.sheet;
  }
  const part = (s: string | undefined, base: number): number => {
    if (s === undefined) return base;
    return s.startsWith('[') ? base + Number(s.slice(1, -1)) : Number(s);
  };
  const r1 = part(m[2], ctx.row);
  const c1 = part(m[3], ctx.col);
  const r2 = m[4] !== undefined || m[5] !== undefined || text.includes(':') ? part(m[4], ctx.row) : r1;
  const c2 = m[4] !== undefined || m[5] !== undefined || text.includes(':') ? part(m[5], ctx.col) : c1;
  const top = Math.min(r1, r2);
  const bottom = Math.max(r1, r2);
  const left = Math.min(c1, c2);
  const right = Math.max(c1, c2);
  if (top < 1 || left < 1 || bottom > MAX_ROWS || right > MAX_COLS) return E_REF;
  return mkRef(ws, top, left, bottom, right);
}

// ---------------------------------------------------------------- table

export function lookupFunctions(): FnTable {
  const hv = (vertical: boolean) => (args: readonly Value[], ctx: Ctx): Value => {
    const tableArg = args[1] ?? null;
    const t = toArr(tableArg, ctx);
    const n = intArg(args[2], ctx, 1);
    if (isErr(n)) return n;
    const ap = args[3] === undefined || args[3] === null ? true : toBool(scalar(args[3], ctx));
    if (isErr(ap)) return ap;
    if (n < 1) return E_VALUE;
    if (n > (vertical ? t.cols : t.rows)) return E_REF;
    const keys = vertical ? column(t, 0) : row(t, 0);
    return liftFirst(args, ctx, (x0) => {
      if (isErr(x0)) return x0;
      const x = x0 === null ? 0 : x0;
      const i = ap ? approx(keys, x, false) : findExact(keys, x, true, false, t, vertical ? 'x0' : 'xr0');
      if (i < 0) return E_NA;
      return (vertical ? t.data[i * t.cols + n - 1] : t.data[(n - 1) * t.cols + i]) ?? null;
    });
  };
  return {
    VLOOKUP: hv(true),
    HLOOKUP: hv(false),
    LOOKUP: (args, ctx) => {
      const x = lookupValue(args[0] ?? null, ctx);
      if (isErr(x)) return x;
      const a = toArr(args[1] ?? null, ctx);
      let keys: readonly Scalar[];
      let result: readonly Scalar[];
      if (args[2] !== undefined && args[2] !== null) {
        const v = vectorOf(a);
        if (!v) return E_NA;
        keys = v;
        const r = toArr(args[2], ctx);
        const rv = vectorOf(r);
        if (!rv) return E_NA;
        result = rv;
      } else if (a.cols > a.rows) {
        keys = row(a, 0);
        result = row(a, a.rows - 1);
      } else {
        keys = column(a, 0);
        result = column(a, a.cols - 1);
      }
      const i = approx(keys, x, false);
      if (i < 0 || i >= result.length) return E_NA;
      return result[i] ?? null;
    },
    INDEX: (args, ctx) => {
      let src = args[0] ?? null;
      if (src !== null && typeof src === 'object' && !isErr(src) && src.kind === 'union') {
        const area = intArg(args[3], ctx, 1);
        if (isErr(area)) return area;
        const ref = src.refs[area - 1];
        if (!ref) return E_REF;
        src = ref;
      }
      if (isErr(src)) return src;
      const target = src;
      const rArg = args[1] ?? null;
      const cArg = args.length > 2 ? (args[2] ?? null) : undefined;
      if (isMulti(rArg) || (cArg !== undefined && isMulti(cArg))) {
        return lift((a) => {
          const r = argNum(a, 0);
          const c = a.length > 1 ? argNum(a, 1) : undefined;
          if (isErr(r)) return r;
          if (c !== undefined && isErr(c)) return c;
          return scalar(indexOf(target, Math.trunc(r), c === undefined ? undefined : Math.trunc(c), ctx), ctx);
        })(cArg === undefined ? [rArg] : [rArg, cArg], ctx);
      }
      const r = intArg(rArg, ctx, 0);
      if (isErr(r)) return r;
      const c = cArg === undefined ? undefined : intArg(cArg, ctx, 0);
      if (c !== undefined && isErr(c)) return c;
      return indexOf(target, r, c, ctx);
    },
    MATCH: (args, ctx) => {
      const a = toArr(args[1] ?? null, ctx);
      const vals = vectorOf(a);
      const t = intArg(args[2], ctx, 1);
      if (isErr(t)) return t;
      return liftFirst(args, ctx, (x0) => {
        if (isErr(x0)) return x0;
        if (!vals) return E_NA;
        const x = x0 === null ? 0 : x0;
        const i = t === 0 ? findExact(vals, x, true, false, a, 'm') : approx(vals, x, t < 0);
        return i < 0 ? E_NA : i + 1;
      });
    },
    XLOOKUP: (args, ctx) => {
      const look = toArr(args[1] ?? null, ctx);
      const vals = vectorOf(look);
      if (!vals) return E_VALUE;
      const ret = args[2] ?? null;
      const [rr, rc] = isRef(ret) ? [ret.bottom - ret.top + 1, ret.right - ret.left + 1] : dims(ret);
      const vertical = look.cols === 1 && (look.rows > 1 || rr === look.rows);
      const retRows = isRef(ret) && ret.top === 1 && ret.bottom === MAX_ROWS ? look.rows : rr;
      if (vertical ? retRows !== look.rows : rc !== look.cols) return E_VALUE;
      const mm = intArg(args[4], ctx, 0);
      const sm = intArg(args[5], ctx, 1);
      if (isErr(mm)) return mm;
      if (isErr(sm)) return sm;
      if (![0, -1, 1, 2].includes(mm) || ![1, -1, 2, -2].includes(sm)) return E_VALUE;
      const one = (x0: Scalar): Value => {
        if (isErr(x0)) return x0;
        const i = xfind(vals, x0 === null ? 0 : x0, mm, sm);
        if (i < 0) return args[3] === undefined || args[3] === null ? E_NA : (args[3] as Value);
        return sliceResult(ret, ctx, i, vertical);
      };
      const xv = args[0] ?? null;
      if (isMulti(xv)) return liftFirst(args, ctx, (x) => scalar(one(x), ctx));
      return one(scalar(xv, ctx));
    },
    XMATCH: (args, ctx) => {
      const a = toArr(args[1] ?? null, ctx);
      const vals = vectorOf(a);
      const mm = intArg(args[2], ctx, 0);
      const sm = intArg(args[3], ctx, 1);
      if (isErr(mm)) return mm;
      if (isErr(sm)) return sm;
      return liftFirst(args, ctx, (x0) => {
        if (isErr(x0)) return x0;
        if (!vals) return E_VALUE;
        const i = xfind(vals, x0 === null ? 0 : x0, mm, sm);
        return i < 0 ? E_NA : i + 1;
      });
    },
    OFFSET: (args, ctx) => {
      const ref = args[0] ?? null;
      if (!isRef(ref)) return isErr(ref) ? ref : E_VALUE;
      const vals = [intArg(args[1], ctx, 0), intArg(args[2], ctx, 0), intArg(args[3], ctx, ref.bottom - ref.top + 1), intArg(args[4], ctx, ref.right - ref.left + 1)];
      for (const v of vals) if (isErr(v)) return v;
      const [dr, dc, h, w] = vals as number[];
      if (h === 0 || w === 0) return E_REF;
      let top = ref.top + (dr as number);
      let left = ref.left + (dc as number);
      let bottom = top + (h as number) - 1;
      let right = left + (w as number) - 1;
      if ((h as number) < 0) [top, bottom] = [top + (h as number) + 1, top];
      if ((w as number) < 0) [left, right] = [left + (w as number) + 1, left];
      if (top < 1 || left < 1 || bottom > MAX_ROWS || right > MAX_COLS) return E_REF;
      return mkRef(ref.sheet, top, left, bottom, right);
    },
    INDIRECT: (args, ctx) => {
      const t = str(args[0] ?? null, ctx);
      if (isErr(t)) return t;
      const a1 = args[1] === undefined || args[1] === null ? true : toBool(scalar(args[1], ctx));
      if (isErr(a1)) return a1;
      return a1 ? ctx.resolveText(t) : parseR1C1(t, ctx);
    },
    ROW: (args, ctx) => {
      const v = args[0];
      if (v === undefined || v === null) return ctx.row;
      if (!isRef(v)) return isErr(v) ? v : E_VALUE;
      if (v.top === v.bottom) return v.top;
      const out: Scalar[] = [];
      for (let r = v.top; r <= v.bottom; r++) out.push(r);
      return mkArr(out.length, 1, out);
    },
    COLUMN: (args, ctx) => {
      const v = args[0];
      if (v === undefined || v === null) return ctx.col;
      if (!isRef(v)) return isErr(v) ? v : E_VALUE;
      if (v.left === v.right) return v.left;
      const out: Scalar[] = [];
      for (let c = v.left; c <= v.right; c++) out.push(c);
      return mkArr(1, out.length, out);
    },
    ROWS: (args) => {
      const v = args[0] ?? null;
      return isErr(v) ? v : dims(v)[0];
    },
    COLUMNS: (args) => {
      const v = args[0] ?? null;
      return isErr(v) ? v : dims(v)[1];
    },
    AREAS: (args) => {
      const v = args[0] ?? null;
      if (isRef(v)) return 1;
      return v !== null && typeof v === 'object' && !isErr(v) && v.kind === 'union' ? v.refs.length : E_VALUE;
    },
    ADDRESS: lift((a) => {
      const r = argNum(a, 0);
      const c = argNum(a, 1);
      const abs = argNum(a, 2, 1);
      const a1 = argBool(a, 3, true);
      const sheet = argStr(a, 4, '');
      for (const v of [r, c, abs, a1, sheet]) if (isErr(v)) return v;
      const row = Math.trunc(r as number);
      const col = Math.trunc(c as number);
      const mode = Math.trunc(abs as number);
      if (row < 1 || col < 1 || row > MAX_ROWS || col > MAX_COLS || mode < 1 || mode > 4) return E_VALUE;
      let ref: string;
      if (a1) {
        const cs = mode === 1 || mode === 3 ? '$' : '';
        const rs = mode === 1 || mode === 2 ? '$' : '';
        ref = `${cs}${columnToLetters(col)}${rs}${row}`;
      } else {
        ref = `R${mode === 1 || mode === 2 ? row : `[${row}]`}C${mode === 1 || mode === 3 ? col : `[${col}]`}`;
      }
      return sheet ? `${quoteSheetName(sheet as string)}!${ref}` : ref;
    }),
    TRANSPOSE: (args, ctx) => {
      const a = toArr(args[0] ?? null, ctx);
      const out: Scalar[] = new Array<Scalar>(a.data.length);
      for (let i = 0; i < a.rows; i++) for (let j = 0; j < a.cols; j++) out[j * a.rows + i] = a.data[i * a.cols + j] ?? null;
      return blankToZero(mkArr(a.cols, a.rows, out));
    },
    FILTER: (args, ctx) => {
      const a = toArr(args[0] ?? null, ctx);
      const inc = toArr(args[1] ?? null, ctx);
      let byCol: boolean;
      if (inc.rows === a.rows && inc.cols === 1) byCol = false;
      else if (inc.cols === a.cols && inc.rows === 1) byCol = true;
      else return E_VALUE;
      const lines = rowsOf(a, byCol);
      const keep: Scalar[][] = [];
      for (let i = 0; i < lines.length; i++) {
        const v = inc.data[i] ?? null;
        if (isErr(v)) return v;
        const b = toBool(v);
        if (isErr(b)) return b;
        if (b) keep.push(lines[i] as Scalar[]);
      }
      if (keep.length === 0) return args[2] === undefined ? E_CALC : (args[2] as Value);
      const r = fromRows(keep, byCol);
      return isErr(r) ? r : blankToZero(r as ArrVal);
    },
    SORT: (args, ctx) => {
      const a = toArr(args[0] ?? null, ctx);
      const byCol = args[3] === undefined || args[3] === null ? false : toBool(scalar(args[3], ctx));
      if (isErr(byCol)) return byCol;
      const idx = args[1] === undefined || args[1] === null ? [1] : toArr(args[1], ctx).data;
      const ord = args[2] === undefined || args[2] === null ? [1] : toArr(args[2], ctx).data;
      const keys: { i: number; o: number }[] = [];
      for (let k = 0; k < idx.length; k++) {
        const i = typeof idx[k] === 'number' ? Math.trunc(idx[k] as number) : NaN;
        const o = ord[Math.min(k, ord.length - 1)];
        if (!(i >= 1) || i > (byCol ? a.rows : a.cols) || (o !== 1 && o !== -1)) return E_VALUE;
        keys.push({ i: i - 1, o });
      }
      const lines = rowsOf(a, byCol).map((l, n) => ({ l, n }));
      lines.sort((x, y) => {
        for (const k of keys) {
          const c = sortCmp(x.l[k.i] ?? null, y.l[k.i] ?? null);
          if (c) return x.l[k.i] === null || y.l[k.i] === null ? c : c * k.o;
        }
        return x.n - y.n;
      });
      const r = fromRows(lines.map((x) => x.l), byCol);
      return isErr(r) ? r : blankToZero(r as ArrVal);
    },
    SORTBY: (args, ctx) => {
      const a = toArr(args[0] ?? null, ctx);
      const bys: { v: readonly Scalar[]; o: number }[] = [];
      let byCol = false;
      for (let k = 1; k < args.length; k += 2) {
        const b = toArr(args[k] ?? null, ctx);
        const o = intArg(args[k + 1], ctx, 1);
        if (isErr(o)) return o;
        if (o !== 1 && o !== -1) return E_VALUE;
        if (b.cols === 1 && b.rows === a.rows) byCol = false;
        else if (b.rows === 1 && b.cols === a.cols) byCol = true;
        else return E_VALUE;
        bys.push({ v: b.data, o });
      }
      const lines = rowsOf(a, byCol).map((l, n) => ({ l, n }));
      lines.sort((x, y) => {
        for (const b of bys) {
          const p = b.v[x.n] ?? null;
          const q = b.v[y.n] ?? null;
          const c = sortCmp(p, q);
          if (c) return p === null || q === null ? c : c * b.o;
        }
        return x.n - y.n;
      });
      const r = fromRows(lines.map((x) => x.l), byCol);
      return isErr(r) ? r : blankToZero(r as ArrVal);
    },
    UNIQUE: (args, ctx) => {
      const a = toArr(args[0] ?? null, ctx);
      const byCol = args[1] === undefined || args[1] === null ? false : toBool(scalar(args[1], ctx));
      const once = args[2] === undefined || args[2] === null ? false : toBool(scalar(args[2], ctx));
      if (isErr(byCol)) return byCol;
      if (isErr(once)) return once;
      const lines = rowsOf(a, byCol);
      const counts = new Map<string, number>();
      const keyOf = (l: Scalar[]): string => l.map((v) => (v === null ? 'z' : isErr(v) ? `e${v.error}` : hashKey(v))).join('\u0001');
      for (const l of lines) {
        const k = keyOf(l);
        counts.set(k, (counts.get(k) ?? 0) + 1);
      }
      const seen = new Set<string>();
      const out: Scalar[][] = [];
      for (const l of lines) {
        const k = keyOf(l);
        if (seen.has(k)) continue;
        seen.add(k);
        if (!once || counts.get(k) === 1) out.push(l);
      }
      const r = fromRows(out, byCol);
      return isErr(r) ? r : blankToZero(r as ArrVal);
    },
    SEQUENCE: (args, ctx) => {
      const r = intArg(args[0], ctx, 1);
      const c = intArg(args[1], ctx, 1);
      const s = args[2] === undefined || args[2] === null ? 1 : num(args[2], ctx);
      const st = args[3] === undefined || args[3] === null ? 1 : num(args[3], ctx);
      for (const v of [r, c, s, st]) if (isErr(v)) return v;
      const rows = r as number;
      const cols = c as number;
      if (rows < 1 || cols < 1) return E_CALC;
      if (rows * cols > 1_048_576 * 16) return E_VALUE;
      const out: Scalar[] = new Array<Scalar>(rows * cols);
      for (let i = 0; i < rows * cols; i++) out[i] = (s as number) + i * (st as number);
      return mkArr(rows, cols, out);
    },
    CHOOSECOLS: (args, ctx) => chooseLines(args, ctx, true),
    CHOOSEROWS: (args, ctx) => chooseLines(args, ctx, false),
    TAKE: (args, ctx) => takeDrop(args, ctx, true),
    DROP: (args, ctx) => takeDrop(args, ctx, false),
    VSTACK: (args, ctx) => stack(args, ctx, true),
    HSTACK: (args, ctx) => stack(args, ctx, false),
    TOCOL: (args, ctx) => {
      const a = toArr(args[0] ?? null, ctx);
      return mkArr(a.data.length, 1, a.data.map((v) => (v === null ? 0 : v)));
    },
    TOROW: (args, ctx) => {
      const a = toArr(args[0] ?? null, ctx);
      return mkArr(1, a.data.length, a.data.map((v) => (v === null ? 0 : v)));
    },
    SINGLE: (args, ctx) => scalar(args[0] ?? null, ctx),
    ANCHORARRAY: () => E_REF,
  };
}

function chooseLines(args: readonly Value[], ctx: Ctx, cols: boolean): Value {
  const a = toArr(args[0] ?? null, ctx);
  const lines = rowsOf(a, cols);
  const out: Scalar[][] = [];
  for (let k = 1; k < args.length; k++) {
    for (const v of toArr(args[k] ?? null, ctx).data) {
      if (typeof v !== 'number') return E_VALUE;
      const i = Math.trunc(v);
      const line = lines[i > 0 ? i - 1 : lines.length + i];
      if (!line || i === 0) return E_VALUE;
      out.push(line);
    }
  }
  return fromRows(out, cols);
}

function takeDrop(args: readonly Value[], ctx: Ctx, take: boolean): Value {
  const a = toArr(args[0] ?? null, ctx);
  const r = intArg(args[1], ctx, take ? a.rows : 0);
  const c = intArg(args[2], ctx, take ? a.cols : 0);
  if (isErr(r)) return r;
  if (isErr(c)) return c;
  const span = (n: number, len: number): [number, number] => {
    if (take) return n >= 0 ? [0, Math.min(n, len)] : [Math.max(0, len + n), len];
    return n >= 0 ? [Math.min(n, len), len] : [0, Math.max(0, len + n)];
  };
  const [r0, r1] = span(r, a.rows);
  const [c0, c1] = span(c, a.cols);
  if (r1 <= r0 || c1 <= c0) return E_CALC;
  const out: Scalar[] = [];
  for (let i = r0; i < r1; i++) for (let j = c0; j < c1; j++) out.push(a.data[i * a.cols + j] ?? null);
  return mkArr(r1 - r0, c1 - c0, out);
}

function stack(args: readonly Value[], ctx: Ctx, vertical: boolean): Value {
  const arrs = args.map((v) => toArr(v, ctx));
  if (arrs.length === 0) return E_VALUE;
  const rows = vertical ? arrs.reduce((s, a) => s + a.rows, 0) : arrs.reduce((m, a) => Math.max(m, a.rows), 0);
  const cols = vertical ? arrs.reduce((m, a) => Math.max(m, a.cols), 0) : arrs.reduce((s, a) => s + a.cols, 0);
  const out: Scalar[] = new Array<Scalar>(rows * cols).fill(E_NA);
  let off = 0;
  for (const a of arrs) {
    for (let i = 0; i < a.rows; i++) {
      for (let j = 0; j < a.cols; j++) {
        const v = a.data[i * a.cols + j] ?? null;
        const at = vertical ? (off + i) * cols + j : i * cols + off + j;
        out[at] = v === null ? 0 : v;
      }
    }
    off += vertical ? a.rows : a.cols;
  }
  return mkArr(rows, cols, out);
}

