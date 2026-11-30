/** Financial functions (annuities, NPV/IRR, RATE). */
import { E_DIV0, E_NUM, argNum, collectNumbers, isErr, lift } from '../values';
import type { CellError, FnTable, Scalar } from '../values';

function nums(a: readonly Scalar[], defs: readonly (number | undefined)[]): number[] | CellError {
  const out: number[] = [];
  for (let i = 0; i < defs.length; i++) {
    const v = argNum(a, i, defs[i] ?? 0);
    if (isErr(v)) return v;
    out.push(v);
  }
  return out;
}

function fin(x: number): Scalar {
  return Number.isFinite(x) ? x : E_NUM;
}

function pmt(r: number, n: number, pv: number, fv: number, type: number): number {
  if (r === 0) return -(pv + fv) / n;
  const f = Math.pow(1 + r, n);
  return (-(pv * f + fv) * r) / ((1 + r * type) * (f - 1));
}

function fv(r: number, n: number, p: number, pv: number, type: number): number {
  if (r === 0) return -(pv + p * n);
  const f = Math.pow(1 + r, n);
  return -(pv * f + (p * (1 + r * type) * (f - 1)) / r);
}

function pv(r: number, n: number, p: number, fvv: number, type: number): number {
  if (r === 0) return -(fvv + p * n);
  const f = Math.pow(1 + r, n);
  return -(fvv + (p * (1 + r * type) * (f - 1)) / r) / f;
}

function ipmt(r: number, per: number, n: number, pvv: number, fvv: number, type: number): number {
  const p = pmt(r, n, pvv, fvv, type);
  let interest: number;
  if (per === 1) interest = type === 1 ? 0 : -pvv;
  else interest = type === 1 ? fv(r, per - 2, p, pvv, 1) - p : fv(r, per - 1, p, pvv, 0);
  return interest * r;
}

/** Newton's method with a bisection-free fallback over a few starting points. */
function solve(f: (x: number) => number, guess: number): number | undefined {
  for (const start of [guess, 0.1, 0.01, -0.5, 0.5, 1]) {
    let x = start;
    for (let i = 0; i < 100; i++) {
      const y = f(x);
      if (!Number.isFinite(y)) break;
      const h = Math.max(1e-7, Math.abs(x) * 1e-7);
      const d = (f(x + h) - f(x - h)) / (2 * h);
      if (!Number.isFinite(d) || d === 0) break;
      const nx = x - y / d;
      if (!Number.isFinite(nx) || nx <= -1) break;
      if (Math.abs(nx - x) <= 1e-13 * Math.max(1, Math.abs(nx))) {
        return Math.abs(f(nx)) < 1e-6 * Math.max(1, Math.abs(y)) || Math.abs(f(nx)) < 1e-7 ? nx : undefined;
      }
      x = nx;
    }
  }
  return undefined;
}

export function financialFunctions(): FnTable {
  return {
    PMT: lift((a) => {
      const v = nums(a, [0, 0, 0, 0, 0]);
      if (isErr(v)) return v;
      const [r, n, p, f, t] = v as [number, number, number, number, number];
      if (n === 0) return E_NUM;
      return fin(pmt(r, n, p, f, t ? 1 : 0));
    }),
    FV: lift((a) => {
      const v = nums(a, [0, 0, 0, 0, 0]);
      if (isErr(v)) return v;
      const [r, n, p, pvv, t] = v as [number, number, number, number, number];
      return fin(fv(r, n, p, pvv, t ? 1 : 0));
    }),
    PV: lift((a) => {
      const v = nums(a, [0, 0, 0, 0, 0]);
      if (isErr(v)) return v;
      const [r, n, p, f, t] = v as [number, number, number, number, number];
      return fin(pv(r, n, p, f, t ? 1 : 0));
    }),
    IPMT: lift((a) => {
      const v = nums(a, [0, 0, 0, 0, 0, 0]);
      if (isErr(v)) return v;
      const [r, per, n, p, f, t] = v as [number, number, number, number, number, number];
      if (per < 1 || per > n) return E_NUM;
      return fin(ipmt(r, per, n, p, f, t ? 1 : 0));
    }),
    PPMT: lift((a) => {
      const v = nums(a, [0, 0, 0, 0, 0, 0]);
      if (isErr(v)) return v;
      const [r, per, n, p, f, t] = v as [number, number, number, number, number, number];
      if (per < 1 || per > n) return E_NUM;
      const tt = t ? 1 : 0;
      return fin(pmt(r, n, p, f, tt) - ipmt(r, per, n, p, f, tt));
    }),
    NPER: lift((a) => {
      const v = nums(a, [0, 0, 0, 0, 0]);
      if (isErr(v)) return v;
      const [r, p, pvv, f, t] = v as [number, number, number, number, number];
      if (r === 0) return p === 0 ? E_NUM : fin(-(pvv + f) / p);
      const k = p * (1 + r * (t ? 1 : 0));
      const x = (k - f * r) / (k + pvv * r);
      if (x <= 0 || 1 + r <= 0) return E_NUM;
      return fin(Math.log(x) / Math.log(1 + r));
    }),
    RATE: lift((a) => {
      const v = nums(a, [0, 0, 0, 0, 0, 0.1]);
      if (isErr(v)) return v;
      const [n, p, pvv, f, t, g] = v as [number, number, number, number, number, number];
      const tt = t ? 1 : 0;
      const r = solve((x) => {
        if (Math.abs(x) < 1e-12) return pvv + p * n + f;
        const q = Math.pow(1 + x, n);
        return pvv * q + (p * (1 + x * tt) * (q - 1)) / x + f;
      }, g);
      return r === undefined ? E_NUM : r;
    }),
    NPV: (args, ctx) => {
      const rv = collectNumbers([args[0] ?? null], ctx);
      if (isErr(rv)) return rv;
      const r = rv[0] ?? 0;
      if (r === -1) return E_DIV0;
      const ns = collectNumbers(args.slice(1), ctx);
      if (isErr(ns)) return ns;
      let s = 0;
      ns.forEach((x, i) => {
        s += x / Math.pow(1 + r, i + 1);
      });
      return fin(s);
    },
    IRR: (args, ctx) => {
      const ns = collectNumbers([args[0] ?? null], ctx);
      if (isErr(ns)) return ns;
      const gv = args[1] === undefined || args[1] === null ? [0.1] : collectNumbers([args[1]], ctx);
      if (isErr(gv)) return gv;
      if (!ns.some((x) => x > 0) || !ns.some((x) => x < 0)) return E_NUM;
      const r = solve((x) => {
        let s = 0;
        for (let i = 0; i < ns.length; i++) s += (ns[i] as number) / Math.pow(1 + x, i);
        return s;
      }, gv[0] ?? 0.1);
      return r === undefined ? E_NUM : r;
    },
    SLN: lift((a) => {
      const v = nums(a, [0, 0, 0]);
      if (isErr(v)) return v;
      const [c, s, l] = v as [number, number, number];
      return l === 0 ? E_DIV0 : (c - s) / l;
    }),
    EFFECT: lift((a) => {
      const v = nums(a, [0, 0]);
      if (isErr(v)) return v;
      const [r, n] = v as [number, number];
      const k = Math.trunc(n);
      if (r <= 0 || k < 1) return E_NUM;
      return Math.pow(1 + r / k, k) - 1;
    }),
    NOMINAL: lift((a) => {
      const v = nums(a, [0, 0]);
      if (isErr(v)) return v;
      const [r, n] = v as [number, number];
      const k = Math.trunc(n);
      if (r <= 0 || k < 1) return E_NUM;
      return (Math.pow(1 + r, 1 / k) - 1) * k;
    }),
  };
}
