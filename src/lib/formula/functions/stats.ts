/** Statistical functions, plus SUBTOTAL and AGGREGATE. */
import { compileCriterion, criteriaMask, memoCriterion, sizedTo, withCriteria } from '../criteria';
import {
  E_DIV0, E_NA, E_NUM, E_VALUE, argNum, collectNumbers, eachValue, isErr, isMulti, isRef, lift, memoRef, num,
  scalar, toArr, toNum,
} from '../values';
import type { ArrVal, CellError, Ctx, FnImpl, FnTable, Scalar, Value } from '../values';

type Nums = number[] | CellError;

function sumOf(ns: readonly number[]): number {
  let s = 0;
  for (const x of ns) s += x;
  return s;
}

function mean(ns: readonly number[]): Scalar {
  return ns.length === 0 ? E_DIV0 : sumOf(ns) / ns.length;
}

function variance(ns: readonly number[], sample: boolean): Scalar {
  const n = ns.length;
  if (n < (sample ? 2 : 1)) return E_DIV0;
  const m = sumOf(ns) / n;
  let ss = 0;
  for (const x of ns) ss += (x - m) * (x - m);
  return ss / (sample ? n - 1 : n);
}

function stdev(ns: readonly number[], sample: boolean): Scalar {
  const v = variance(ns, sample);
  return typeof v === 'number' ? Math.sqrt(v) : v;
}

function sorted(ns: readonly number[]): number[] {
  return [...ns].sort((a, b) => a - b);
}

function median(ns: readonly number[]): Scalar {
  if (ns.length === 0) return E_NUM;
  const s = sorted(ns);
  const h = s.length >> 1;
  return s.length % 2 ? (s[h] as number) : ((s[h - 1] as number) + (s[h] as number)) / 2;
}

function modeSngl(ns: readonly number[]): Scalar {
  const counts = new Map<number, number>();
  let best: number | undefined;
  let bestCount = 1;
  for (const x of ns) {
    const c = (counts.get(x) ?? 0) + 1;
    counts.set(x, c);
    if (c > bestCount) {
      bestCount = c;
      best = x;
    }
  }
  return best === undefined ? E_NA : best;
}

function percentileInc(ns: readonly number[], k: number): Scalar {
  if (ns.length === 0 || k < 0 || k > 1) return E_NUM;
  const s = sorted(ns);
  const pos = k * (s.length - 1);
  const lo = Math.floor(pos);
  const frac = pos - lo;
  const a = s[lo] as number;
  return frac === 0 ? a : a + frac * ((s[lo + 1] as number) - a);
}

function percentileExc(ns: readonly number[], k: number): Scalar {
  const n = ns.length;
  if (n === 0 || k <= 0 || k >= 1) return E_NUM;
  const pos = k * (n + 1);
  if (pos < 1 || pos > n) return E_NUM;
  const s = sorted(ns);
  const lo = Math.floor(pos);
  const frac = pos - lo;
  const a = s[lo - 1] as number;
  return frac === 0 ? a : a + frac * ((s[lo] as number) - a);
}

function kth(ns: readonly number[], k: number, largest: boolean): Scalar {
  const i = Math.ceil(k);
  if (ns.length === 0 || i < 1 || i > ns.length) return E_NUM;
  const s = sorted(ns);
  return (largest ? s[s.length - i] : s[i - 1]) as number;
}

/** Numbers from a single "array" argument (range semantics even for direct values). */
function arrayNumbers(v: Value, ctx: Ctx): Nums {
  if (!isMulti(v) && !isRef(v)) {
    const s = scalar(v, ctx);
    if (isErr(s)) return s;
    const n = toNum(s);
    return isErr(n) ? n : [n];
  }
  return collectNumbers([v], ctx);
}

/** Aggregate over numbers from all arguments; memoised for a single shared range. */
function agg(key: string, f: (ns: number[]) => Scalar, a = false): FnImpl {
  return (args, ctx) =>
    memoRef(args, ctx, key, () => {
      const ns = collectNumbers(args, ctx, a);
      return isErr(ns) ? ns : f(ns);
    });
}

function countA(args: readonly Value[], ctx: Ctx): number {
  let n = 0;
  eachValue(args, ctx, (v, fromRange) => {
    if (v !== null || !fromRange) n++;
    return undefined;
  });
  return n;
}

/** Cells of a whole-column/row reference that were clipped away (always blank). */
function clippedBlanks(v: Value, g: ArrVal): number {
  if (!isRef(v)) return 0;
  return (v.bottom - v.top + 1) * (v.right - v.left + 1) - g.data.length;
}

function ifsArgs(args: readonly Value[], start: number, ctx: Ctx): { ranges: ArrVal[]; crits: Value[] } | CellError {
  if ((args.length - start) % 2 !== 0 || args.length - start < 2) return E_VALUE;
  const ranges: ArrVal[] = [];
  const crits: Value[] = [];
  for (let i = start; i < args.length; i += 2) {
    ranges.push(toArr(args[i] ?? null, ctx));
    crits.push(args[i + 1] ?? null);
  }
  return { ranges, crits };
}

/** Numbers of `target` at positions matching all criteria. */
function ifsNumbers(target: ArrVal, ranges: ArrVal[], crits: Scalar[]): Nums {
  const first = ranges[0] as ArrVal;
  if (first.rows !== target.rows || first.cols !== target.cols) return E_VALUE;
  const mask = criteriaMask(ranges, crits);
  if (isErr(mask)) return mask;
  const out: number[] = [];
  for (let i = 0; i < mask.length; i++) {
    if (!mask[i]) continue;
    const v = target.data[i];
    if (typeof v === 'number') out.push(v);
  }
  return out;
}

function rankOf(args: readonly Value[], ctx: Ctx, avg: boolean): Value {
  const ns = collectNumbers([args[1] ?? null], ctx);
  if (isErr(ns)) return ns;
  const order = optNumber(args[2], ctx, 0);
  if (isErr(order)) return order;
  return lift((a) => {
    const x = argNum(a, 0);
    if (isErr(x)) return x;
    let before = 0;
    let same = 0;
    for (const v of ns) {
      if (v === x) same++;
      else if (order === 0 ? v > x : v < x) before++;
    }
    if (same === 0) return E_NA;
    return avg ? before + (same + 1) / 2 : before + 1;
  }, 1)([args[0] ?? null], ctx);
}

function optNumber(v: Value | undefined, ctx: Ctx, def: number): number | CellError {
  return v === undefined || v === null ? def : num(v, ctx);
}

/** SUBTOTAL / AGGREGATE function codes 1–13 over collected values. */
function byCode(code: number, vals: readonly Scalar[]): Scalar {
  const ns: number[] = [];
  let count = 0;
  for (const v of vals) {
    if (isErr(v)) return v;
    if (v !== null) count++;
    if (typeof v === 'number') ns.push(v);
  }
  switch (code) {
    case 1: return mean(ns);
    case 2: return ns.length;
    case 3: return count;
    case 4: return ns.length ? ns.reduce((m, x) => (x > m ? x : m), -Infinity) : 0;
    case 5: return ns.length ? ns.reduce((m, x) => (x < m ? x : m), Infinity) : 0;
    case 6: return ns.length ? ns.reduce((p, x) => p * x, 1) : 0;
    case 7: return stdev(ns, true);
    case 8: return stdev(ns, false);
    case 9: return sumOf(ns);
    case 10: return variance(ns, true);
    case 11: return variance(ns, false);
    case 12: return median(ns);
    case 13: return modeSngl(ns);
    default: return E_VALUE;
  }
}

/** Values of reference arguments honouring SUBTOTAL/AGGREGATE skip rules. */
function subtotalValues(args: readonly Value[], ctx: Ctx, skipHidden: boolean, skipNested: boolean, skipErrors: boolean): Scalar[] {
  const out: Scalar[] = [];
  for (const a of args) {
    const refs = a !== null && typeof a === 'object' && !isErr(a) ? (a.kind === 'union' ? a.refs : a.kind === 'ref' ? [a] : undefined) : undefined;
    if (!refs) {
      for (const v of toArr(a, ctx).data) if (!(skipErrors && isErr(v))) out.push(v);
      continue;
    }
    for (const r of refs) {
      const g = ctx.grid(r);
      for (let i = 0; i < g.data.length; i++) {
        const v = g.data[i] ?? null;
        if (v === null) continue;
        if (skipErrors && isErr(v)) continue;
        const row = r.top + Math.floor(i / g.cols);
        if (skipHidden && ctx.isRowHidden(r.sheet, row)) continue;
        if (skipNested && ctx.isSubtotalCell(r.sheet, row, r.left + (i % g.cols))) continue;
        out.push(v);
      }
    }
  }
  return out;
}

export function statsFunctions(): FnTable {
  const minF = (ns: number[]): Scalar => (ns.length ? ns.reduce((m, x) => (x < m ? x : m), Infinity) : 0);
  const maxF = (ns: number[]): Scalar => (ns.length ? ns.reduce((m, x) => (x > m ? x : m), -Infinity) : 0);
  return {
    AVERAGE: agg('avg', mean),
    AVERAGEA: agg('avga', mean, true),
    MIN: agg('min', minF),
    MAX: agg('max', maxF),
    MINA: agg('mina', minF, true),
    MAXA: agg('maxa', maxF, true),
    MEDIAN: agg('median', median),
    MODE: agg('mode', modeSngl),
    'MODE.SNGL': agg('mode', modeSngl),
    STDEV: agg('stdev', (ns) => stdev(ns, true)),
    'STDEV.S': agg('stdev', (ns) => stdev(ns, true)),
    STDEVP: agg('stdevp', (ns) => stdev(ns, false)),
    'STDEV.P': agg('stdevp', (ns) => stdev(ns, false)),
    STDEVA: agg('stdeva', (ns) => stdev(ns, true), true),
    STDEVPA: agg('stdevpa', (ns) => stdev(ns, false), true),
    VAR: agg('var', (ns) => variance(ns, true)),
    'VAR.S': agg('var', (ns) => variance(ns, true)),
    VARP: agg('varp', (ns) => variance(ns, false)),
    'VAR.P': agg('varp', (ns) => variance(ns, false)),
    VARA: agg('vara', (ns) => variance(ns, true), true),
    VARPA: agg('varpa', (ns) => variance(ns, false), true),
    DEVSQ: agg('devsq', (ns) => {
      const m = ns.length ? sumOf(ns) / ns.length : 0;
      return ns.reduce((s, x) => s + (x - m) * (x - m), 0);
    }),
    AVEDEV: agg('avedev', (ns) => {
      if (!ns.length) return E_NUM;
      const m = sumOf(ns) / ns.length;
      return ns.reduce((s, x) => s + Math.abs(x - m), 0) / ns.length;
    }),
    GEOMEAN: agg('geomean', (ns) => {
      if (!ns.length || ns.some((x) => x <= 0)) return E_NUM;
      return Math.exp(ns.reduce((s, x) => s + Math.log(x), 0) / ns.length);
    }),
    HARMEAN: agg('harmean', (ns) => {
      if (!ns.length || ns.some((x) => x <= 0)) return E_NUM;
      return ns.length / ns.reduce((s, x) => s + 1 / x, 0);
    }),
    COUNT: (args, ctx) =>
      memoRef(args, ctx, 'count', () => {
        let n = 0;
        eachValue(args, ctx, (v, fromRange) => {
          if (typeof v === 'number') n++;
          else if (!fromRange && (typeof v === 'boolean' || (typeof v === 'string' && !isErr(toNum(v))))) n++;
          return undefined;
        });
        return n;
      }),
    COUNTA: (args, ctx) => memoRef(args, ctx, 'counta', () => countA(args, ctx)),
    COUNTBLANK: (args, ctx) => {
      const v = args[0] ?? null;
      const g = toArr(v, ctx);
      let n = clippedBlanks(v, g);
      for (const x of g.data) if (x === null || x === '') n++;
      return n;
    },
    COUNTIF: (args, ctx) => {
      const v = args[0] ?? null;
      const g = toArr(v, ctx);
      return withCriteria([args[1] ?? null], ctx, ([c]) =>
        memoCriterion(g, isRef(v) ? `countif${clippedBlanks(v, g)}` : 'countif', undefined, c ?? null, () => {
          const m = compileCriterion(c ?? null);
          let n = m(null) ? clippedBlanks(v, g) : 0;
          for (const x of g.data) if (m(x)) n++;
          return n;
        }));
    },
    COUNTIFS: (args, ctx) => {
      const p = ifsArgs(args, 0, ctx);
      if (isErr(p)) return p;
      return withCriteria(p.crits, ctx, (cs) => {
        const mask = criteriaMask(p.ranges, cs);
        if (isErr(mask)) return mask;
        let n = 0;
        for (const b of mask) n += b;
        return n;
      });
    },
    AVERAGEIF: (args, ctx) => {
      const range = toArr(args[0] ?? null, ctx);
      const target = args[2] === undefined || args[2] === null ? range : sizedTo(args[2], range.rows, range.cols, ctx);
      return withCriteria([args[1] ?? null], ctx, ([c]) =>
        memoCriterion(range, 'averageif', target, c ?? null, () => {
          const mask = criteriaMask([range], [c ?? null]);
          if (isErr(mask)) return mask;
          let s = 0;
          let n = 0;
          for (let i = 0; i < mask.length; i++) {
            if (!mask[i]) continue;
            const v = target.data[Math.floor(i / range.cols) * target.cols + (i % range.cols)];
            if (typeof v === 'number') {
              s += v;
              n++;
            } else if (isErr(v)) return v;
          }
          return n ? s / n : E_DIV0;
        }));
    },
    AVERAGEIFS: (args, ctx) => {
      const p = ifsArgs(args, 1, ctx);
      if (isErr(p)) return p;
      const target = toArr(args[0] ?? null, ctx);
      return withCriteria(p.crits, ctx, (cs) => {
        const ns = ifsNumbers(target, p.ranges, cs);
        return isErr(ns) ? ns : mean(ns);
      });
    },
    MINIFS: (args, ctx) => {
      const p = ifsArgs(args, 1, ctx);
      if (isErr(p)) return p;
      const target = toArr(args[0] ?? null, ctx);
      return withCriteria(p.crits, ctx, (cs) => {
        const ns = ifsNumbers(target, p.ranges, cs);
        return isErr(ns) ? ns : minF(ns);
      });
    },
    MAXIFS: (args, ctx) => {
      const p = ifsArgs(args, 1, ctx);
      if (isErr(p)) return p;
      const target = toArr(args[0] ?? null, ctx);
      return withCriteria(p.crits, ctx, (cs) => {
        const ns = ifsNumbers(target, p.ranges, cs);
        return isErr(ns) ? ns : maxF(ns);
      });
    },
    LARGE: (args, ctx) => kthFn(args, ctx, true),
    SMALL: (args, ctx) => kthFn(args, ctx, false),
    RANK: (args, ctx) => rankOf(args, ctx, false),
    'RANK.EQ': (args, ctx) => rankOf(args, ctx, false),
    'RANK.AVG': (args, ctx) => rankOf(args, ctx, true),
    PERCENTILE: (args, ctx) => pctFn(args, ctx, percentileInc, 1),
    'PERCENTILE.INC': (args, ctx) => pctFn(args, ctx, percentileInc, 1),
    'PERCENTILE.EXC': (args, ctx) => pctFn(args, ctx, percentileExc, 1),
    QUARTILE: (args, ctx) => pctFn(args, ctx, percentileInc, 4),
    'QUARTILE.INC': (args, ctx) => pctFn(args, ctx, percentileInc, 4),
    'QUARTILE.EXC': (args, ctx) => pctFn(args, ctx, percentileExc, 4),
    'MODE.MULT': (args, ctx) => {
      const ns = collectNumbers(args, ctx);
      if (isErr(ns)) return ns;
      const counts = new Map<number, number>();
      for (const x of ns) counts.set(x, (counts.get(x) ?? 0) + 1);
      let best = 1;
      for (const c of counts.values()) if (c > best) best = c;
      if (best === 1) return E_NA;
      const out = [...counts.entries()].filter(([, c]) => c === best).map(([x]) => x);
      return { kind: 'arr', rows: out.length, cols: 1, data: out };
    },
    CORREL: (args, ctx) => pairStat(args, ctx, 'correl'),
    PEARSON: (args, ctx) => pairStat(args, ctx, 'correl'),
    RSQ: (args, ctx) => pairStat(args, ctx, 'rsq'),
    SLOPE: (args, ctx) => pairStat(args, ctx, 'slope'),
    INTERCEPT: (args, ctx) => pairStat(args, ctx, 'intercept'),
    'COVARIANCE.P': (args, ctx) => pairStat(args, ctx, 'covp'),
    COVAR: (args, ctx) => pairStat(args, ctx, 'covp'),
    'COVARIANCE.S': (args, ctx) => pairStat(args, ctx, 'covs'),
    SUBTOTAL: (args, ctx) => {
      const c = optNumber(args[0], ctx, 0);
      if (isErr(c)) return c;
      const code = Math.trunc(c);
      const base = code > 100 ? code - 100 : code;
      if (base < 1 || base > 11) return E_VALUE;
      return byCode(base, subtotalValues(args.slice(1), ctx, code > 100, true, false));
    },
    AGGREGATE: (args, ctx) => {
      const f = optNumber(args[0], ctx, 0);
      if (isErr(f)) return f;
      const o = optNumber(args[1], ctx, 0);
      if (isErr(o)) return o;
      const fn = Math.trunc(f);
      const opt = Math.trunc(o);
      if (fn < 1 || fn > 19 || opt < 0 || opt > 7) return E_VALUE;
      const skipHidden = opt === 1 || opt === 3 || opt === 5 || opt === 7;
      const skipErrors = opt === 2 || opt === 3 || opt === 6 || opt === 7;
      const skipNested = opt <= 3;
      if (fn <= 13) return byCode(fn, subtotalValues(args.slice(2), ctx, skipHidden, skipNested, skipErrors));
      const vals = subtotalValues([args[2] ?? null], ctx, skipHidden, skipNested, skipErrors);
      const ns: number[] = [];
      for (const v of vals) {
        if (isErr(v)) return v;
        if (typeof v === 'number') ns.push(v);
      }
      const k = optNumber(args[3], ctx, 0);
      if (isErr(k)) return k;
      switch (fn) {
        case 14: return kth(ns, k, true);
        case 15: return kth(ns, k, false);
        case 16: return percentileInc(ns, k);
        case 17: return Number.isInteger(k) ? percentileInc(ns, k / 4) : E_NUM;
        case 18: return percentileExc(ns, k);
        default: return Number.isInteger(k) ? percentileExc(ns, k / 4) : E_NUM;
      }
    },
  };
}

function kthFn(args: readonly Value[], ctx: Ctx, largest: boolean): Value {
  const ns = arrayNumbers(args[0] ?? null, ctx);
  if (isErr(ns)) return ns;
  return lift((a) => {
    const k = argNum(a, 0);
    return isErr(k) ? k : kth(ns, k, largest);
  })([args[1] ?? null], ctx);
}

function pctFn(args: readonly Value[], ctx: Ctx, f: (ns: readonly number[], k: number) => Scalar, div: number): Value {
  const ns = arrayNumbers(args[0] ?? null, ctx);
  if (isErr(ns)) return ns;
  return lift((a) => {
    const k = argNum(a, 0);
    if (isErr(k)) return k;
    if (div === 4) {
      const q = Math.trunc(k);
      if (q < 0 || q > 4) return E_NUM;
      return f(ns, q / 4);
    }
    return f(ns, k);
  })([args[1] ?? null], ctx);
}

function pairStat(args: readonly Value[], ctx: Ctx, kind: string): Scalar {
  // SLOPE / INTERCEPT take (known_y's, known_x's)
  const yFirst = kind === 'slope' || kind === 'intercept';
  const a = toArr((yFirst ? args[1] : args[0]) ?? null, ctx);
  const b = toArr((yFirst ? args[0] : args[1]) ?? null, ctx);
  if (a.data.length !== b.data.length) return E_NA;
  const xs: number[] = [];
  const ys: number[] = [];
  for (let i = 0; i < a.data.length; i++) {
    const x = a.data[i];
    const y = b.data[i];
    if (isErr(x)) return x;
    if (isErr(y)) return y;
    if (typeof x === 'number' && typeof y === 'number') {
      xs.push(x);
      ys.push(y);
    }
  }
  const n = xs.length;
  if (n === 0 || (kind === 'covs' && n < 2)) return E_DIV0;
  const mx = sumOf(xs) / n;
  const my = sumOf(ys) / n;
  let sxy = 0;
  let sxx = 0;
  let syy = 0;
  for (let i = 0; i < n; i++) {
    const dx = (xs[i] as number) - mx;
    const dy = (ys[i] as number) - my;
    sxy += dx * dy;
    sxx += dx * dx;
    syy += dy * dy;
  }
  switch (kind) {
    case 'covp': return sxy / n;
    case 'covs': return sxy / (n - 1);
    case 'slope': return sxx === 0 ? E_DIV0 : sxy / sxx;
    case 'intercept': return sxx === 0 ? E_DIV0 : my - (sxy / sxx) * mx;
    default: {
      if (sxx === 0 || syy === 0) return E_DIV0;
      const r = sxy / Math.sqrt(sxx * syy);
      return kind === 'rsq' ? r * r : r;
    }
  }
}
