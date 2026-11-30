/** Math & trigonometry functions. */
import { criteriaMask, memoCriterion, sizedTo, withCriteria } from '../criteria';
import {
  E_DIV0, E_NA, E_NUM, E_VALUE, argNum, clean15, collectNumbers, isErr, lift, memoRef, power, toArr,
} from '../values';
import type { ArrVal, CellError, Ctx, FnImpl, FnTable, Scalar, Value } from '../values';

/** Number function of one argument, lifted over arrays. */
function fn1(f: (x: number) => Scalar): FnImpl {
  return lift((a) => {
    const x = argNum(a, 0);
    return isErr(x) ? x : f(x);
  });
}

/** Number function of two arguments (second optional with default), lifted over arrays. */
function fn2(f: (x: number, y: number) => Scalar, def = 0): FnImpl {
  return lift((a) => {
    const x = argNum(a, 0);
    if (isErr(x)) return x;
    const y = argNum(a, 1, def);
    return isErr(y) ? y : f(x, y);
  });
}

function finite(x: number): Scalar {
  return Number.isFinite(x) ? x : E_NUM;
}

/** Scale |x| by 10^d, cleaned to 15 digits so 2.675*100 rounds like Excel. */
function scaled(x: number, d: number): number {
  const m = Math.pow(10, Math.abs(d));
  return Number((d >= 0 ? Math.abs(x) * m : Math.abs(x) / m).toPrecision(15));
}

function unscale(r: number, d: number, neg: boolean): number {
  const m = Math.pow(10, Math.abs(d));
  const v = d >= 0 ? r / m : r * m;
  return neg ? -v : v;
}

export function roundHalfAway(x: number, digits: number): number {
  const d = Math.trunc(digits);
  if (d > 15 || x === 0) return x;
  return unscale(Math.round(scaled(x, d)), d, x < 0);
}

function roundUp(x: number, digits: number): number {
  const d = Math.trunc(digits);
  if (d > 15 || x === 0) return x;
  return unscale(Math.ceil(scaled(x, d)), d, x < 0);
}

function roundDown(x: number, digits: number): number {
  const d = Math.trunc(digits);
  if (d > 15 || x === 0) return x;
  return unscale(Math.floor(scaled(x, d)), d, x < 0);
}

/** Quotient snapped to an integer when it is one up to float noise. */
function snapQ(q: number): number {
  const r = Math.round(q);
  return Math.abs(q - r) <= 1e-12 * Math.max(1, Math.abs(q)) ? r : q;
}

function ceilMult(x: number, s: number): number {
  return clean15(Math.ceil(snapQ(x / s)) * s);
}

function floorMult(x: number, s: number): number {
  return clean15(Math.floor(snapQ(x / s)) * s);
}

function sum(args: readonly Value[], ctx: Ctx): Scalar {
  return memoRef(args, ctx, 'sum', () => {
    const ns = collectNumbers(args, ctx);
    if (isErr(ns)) return ns;
    let s = 0;
    for (const x of ns) s += x;
    return s;
  });
}

function fact(n: number): number {
  let r = 1;
  for (let i = 2; i <= n; i++) r *= i;
  return r;
}

function gcd2(a: number, b: number): number {
  while (b) [a, b] = [b, a % b];
  return a;
}

function intArgs(args: readonly Value[], ctx: Ctx): number[] | CellError {
  const ns = collectNumbers(args, ctx);
  if (isErr(ns)) return ns;
  const out: number[] = [];
  for (const x of ns) {
    if (x < 0) return E_NUM;
    out.push(Math.trunc(x));
  }
  return out;
}

export function mathFunctions(): FnTable {
  return {
    SUM: sum,
    PRODUCT: (args, ctx) => {
      const ns = collectNumbers(args, ctx);
      if (isErr(ns)) return ns;
      if (ns.length === 0) return 0;
      let p = 1;
      for (const x of ns) p *= x;
      return finite(p);
    },
    SUMSQ: (args, ctx) => {
      const ns = collectNumbers(args, ctx);
      if (isErr(ns)) return ns;
      let s = 0;
      for (const x of ns) s += x * x;
      return finite(s);
    },
    SUMIF: (args, ctx) => {
      const range = toArr(args[0] ?? null, ctx);
      const target = args[2] === undefined || args[2] === null ? range : sizedTo(args[2], range.rows, range.cols, ctx);
      return withCriteria([args[1] ?? null], ctx, ([c]) =>
        memoCriterion(range, 'sumif', target, c ?? null, () => {
          const mask = criteriaMask([range], [c ?? null]);
          if (isErr(mask)) return mask;
          let s = 0;
          for (let i = 0; i < mask.length; i++) {
            if (!mask[i]) continue;
            const r = Math.floor(i / range.cols);
            const v = target.data[r * target.cols + (i % range.cols)];
            if (typeof v === 'number') s += v;
            else if (isErr(v)) return v;
          }
          return s;
        }));
    },
    SUMIFS: (args, ctx) => {
      if (args.length < 3 || args.length % 2 === 0) return E_VALUE;
      const target = toArr(args[0] ?? null, ctx);
      const ranges: ArrVal[] = [];
      const crits: Value[] = [];
      for (let i = 1; i < args.length; i += 2) {
        ranges.push(toArr(args[i] ?? null, ctx));
        crits.push(args[i + 1] ?? null);
      }
      return withCriteria(crits, ctx, (cs) => {
        const mask = criteriaMask([target, ...ranges], [null, ...cs].map((c, i) => (i === 0 ? '<>\u0000' : c)));
        if (isErr(mask)) return mask;
        let s = 0;
        for (let i = 0; i < mask.length; i++) {
          if (!mask[i]) continue;
          const v = target.data[i];
          if (typeof v === 'number') s += v;
          else if (isErr(v)) return v;
        }
        return s;
      });
    },
    SUMPRODUCT: (args, ctx) => {
      if (args.length === 0) return E_VALUE;
      const arrs = args.map((a) => toArr(a, ctx));
      const first = arrs[0] as ArrVal;
      for (const a of arrs) if (a.rows !== first.rows || a.cols !== first.cols) return E_VALUE;
      let s = 0;
      const n = first.data.length;
      for (let i = 0; i < n; i++) {
        let p = 1;
        for (const a of arrs) {
          const v = a.data[i];
          if (isErr(v)) return v;
          p *= typeof v === 'number' ? v : 0;
        }
        s += p;
      }
      return finite(s);
    },
    ABS: fn1(Math.abs),
    SIGN: fn1(Math.sign),
    INT: fn1(Math.floor),
    TRUNC: fn2((x, d) => roundDown(x, d)),
    ROUND: fn2((x, d) => roundHalfAway(x, d)),
    ROUNDUP: fn2((x, d) => roundUp(x, d)),
    ROUNDDOWN: fn2((x, d) => roundDown(x, d)),
    MOD: fn2((x, d) => {
      if (d === 0) return E_DIV0;
      const r = x - d * Math.floor(x / d);
      return Math.abs(r) < Math.abs(d) * 1e-15 ? 0 : r;
    }),
    QUOTIENT: fn2((x, d) => (d === 0 ? E_DIV0 : Math.trunc(x / d))),
    POWER: fn2(power),
    SQRT: fn1((x) => (x < 0 ? E_NUM : Math.sqrt(x))),
    SQRTPI: fn1((x) => (x < 0 ? E_NUM : Math.sqrt(x * Math.PI))),
    EXP: fn1((x) => finite(Math.exp(x))),
    LN: fn1((x) => (x <= 0 ? E_NUM : Math.log(x))),
    LOG10: fn1((x) => (x <= 0 ? E_NUM : Math.log10(x))),
    LOG: fn2((x, b) => {
      if (x <= 0 || b <= 0) return E_NUM;
      if (b === 1) return E_DIV0;
      return b === 10 ? Math.log10(x) : Math.log(x) / Math.log(b);
    }, 10),
    PI: () => Math.PI,
    CEILING: fn2((x, s) => {
      if (s === 0) return 0;
      if (x > 0 && s < 0) return E_NUM;
      return ceilMult(x, s);
    }, 1),
    'CEILING.MATH': lift((a) => {
      const x = argNum(a, 0);
      if (isErr(x)) return x;
      const s0 = argNum(a, 1, 1);
      if (isErr(s0)) return s0;
      const mode = argNum(a, 2, 0);
      if (isErr(mode)) return mode;
      const s = Math.abs(s0);
      if (s === 0) return 0;
      return x < 0 && mode !== 0 ? floorMult(x, s) : ceilMult(x, s);
    }),
    'CEILING.PRECISE': fn2((x, s) => (s === 0 ? 0 : ceilMult(x, Math.abs(s))), 1),
    'ISO.CEILING': fn2((x, s) => (s === 0 ? 0 : ceilMult(x, Math.abs(s))), 1),
    FLOOR: fn2((x, s) => {
      if (s === 0) return x === 0 ? 0 : E_DIV0;
      if (x > 0 && s < 0) return E_NUM;
      return floorMult(x, s);
    }, 1),
    'FLOOR.MATH': lift((a) => {
      const x = argNum(a, 0);
      if (isErr(x)) return x;
      const s0 = argNum(a, 1, 1);
      if (isErr(s0)) return s0;
      const mode = argNum(a, 2, 0);
      if (isErr(mode)) return mode;
      const s = Math.abs(s0);
      if (s === 0) return 0;
      return x < 0 && mode !== 0 ? ceilMult(x, s) : floorMult(x, s);
    }),
    'FLOOR.PRECISE': fn2((x, s) => (s === 0 ? 0 : floorMult(x, Math.abs(s))), 1),
    MROUND: fn2((x, m) => {
      if (m === 0) return 0;
      if (x * m < 0) return E_NUM;
      return clean15(roundHalfAway(snapQ(x / m), 0) * m);
    }),
    EVEN: fn1((x) => {
      const r = Math.ceil(Math.abs(x) / 2 - 1e-12) * 2;
      return x < 0 ? -r : r;
    }),
    ODD: fn1((x) => {
      let r = Math.ceil(Math.abs(x) - 1e-12);
      if (r % 2 === 0) r += 1;
      return x < 0 ? -r : r;
    }),
    FACT: fn1((x) => (x < 0 ? E_NUM : finite(fact(Math.trunc(x))))),
    COMBIN: fn2((n, k) => {
      const a = Math.trunc(n);
      const b = Math.trunc(k);
      if (a < 0 || b < 0 || b > a) return E_NUM;
      let r = 1;
      for (let i = 1; i <= b; i++) r = (r * (a - b + i)) / i;
      return finite(Math.round(r));
    }),
    PERMUT: fn2((n, k) => {
      const a = Math.trunc(n);
      const b = Math.trunc(k);
      if (a < 0 || b < 0 || b > a) return E_NUM;
      let r = 1;
      for (let i = 0; i < b; i++) r *= a - i;
      return finite(r);
    }),
    GCD: (args, ctx) => {
      const ns = intArgs(args, ctx);
      if (isErr(ns)) return ns;
      let g = 0;
      for (const x of ns) g = gcd2(g, x);
      return g;
    },
    LCM: (args, ctx) => {
      const ns = intArgs(args, ctx);
      if (isErr(ns)) return ns;
      let l = 1;
      for (const x of ns) {
        if (x === 0) return 0;
        l = (l * x) / gcd2(l, x);
      }
      return finite(l);
    },
    RAND: () => Math.random(),
    RANDBETWEEN: fn2((lo, hi) => {
      const a = Math.ceil(lo);
      const b = Math.floor(hi);
      if (a > b) return E_NUM;
      return a + Math.floor(Math.random() * (b - a + 1));
    }),
    DEGREES: fn1((x) => (x * 180) / Math.PI),
    RADIANS: fn1((x) => (x * Math.PI) / 180),
    SIN: fn1(Math.sin),
    COS: fn1(Math.cos),
    TAN: fn1(Math.tan),
    ASIN: fn1((x) => (x < -1 || x > 1 ? E_NUM : Math.asin(x))),
    ACOS: fn1((x) => (x < -1 || x > 1 ? E_NUM : Math.acos(x))),
    ATAN: fn1(Math.atan),
    ATAN2: fn2((x, y) => (x === 0 && y === 0 ? E_DIV0 : Math.atan2(y, x))),
    SINH: fn1((x) => finite(Math.sinh(x))),
    COSH: fn1((x) => finite(Math.cosh(x))),
    TANH: fn1(Math.tanh),
    ASINH: fn1(Math.asinh),
    ACOSH: fn1((x) => (x < 1 ? E_NUM : Math.acosh(x))),
    ATANH: fn1((x) => (x <= -1 || x >= 1 ? E_NUM : Math.atanh(x))),
    SUMX2MY2: (args, ctx) => pairSum(args, ctx, (x, y) => x * x - y * y),
    SUMX2PY2: (args, ctx) => pairSum(args, ctx, (x, y) => x * x + y * y),
    SUMXMY2: (args, ctx) => pairSum(args, ctx, (x, y) => (x - y) * (x - y)),
    BASE: lift((a) => {
      const n = argNum(a, 0);
      const r = argNum(a, 1);
      const len = argNum(a, 2, 0);
      if (isErr(n)) return n;
      if (isErr(r)) return r;
      if (isErr(len)) return len;
      if (n < 0 || r < 2 || r > 36) return E_NUM;
      const s = Math.trunc(n).toString(Math.trunc(r)).toUpperCase();
      return s.padStart(Math.trunc(len), '0');
    }),
    DECIMAL: lift((a) => {
      const s = a[0];
      const r = argNum(a, 1);
      if (isErr(r)) return r;
      if (isErr(s)) return s;
      const t = typeof s === 'string' ? s : String(s ?? '');
      const base = Math.trunc(r);
      if (base < 2 || base > 36) return E_NUM;
      let v = 0;
      for (const ch of t.toLowerCase()) {
        const d = parseInt(ch, 36);
        if (Number.isNaN(d) || d >= base) return E_NUM;
        v = v * base + d;
      }
      return v;
    }),
  };
}

function pairSum(args: readonly Value[], ctx: Ctx, f: (x: number, y: number) => number): Scalar {
  const a = toArr(args[0] ?? null, ctx);
  const b = toArr(args[1] ?? null, ctx);
  if (a.data.length !== b.data.length) return E_NA;
  let s = 0;
  for (let i = 0; i < a.data.length; i++) {
    const x = a.data[i];
    const y = b.data[i];
    if (isErr(x)) return x;
    if (isErr(y)) return y;
    if (typeof x === 'number' && typeof y === 'number') s += f(x, y);
  }
  return s;
}
