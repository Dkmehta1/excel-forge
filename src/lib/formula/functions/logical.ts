/** Logical functions. IF/IFS/IFERROR/IFNA/SWITCH/CHOOSE/LET evaluate their arguments lazily. */
import type { Ast } from '../parser';
import {
  E_NA, E_VALUE, compareScalars, eachValue, isErr, isMulti, isRef, lift, mkArr, pick, scalar, toArr, toBool,
} from '../values';
import type { CellError, Ctx, FnTable, Scalar, Value } from '../values';

function cond(v: Value, ctx: Ctx): boolean | CellError {
  const s = scalar(v, ctx);
  return isErr(s) ? s : toBool(s);
}

function logical(args: readonly Value[], ctx: Ctx, step: (acc: number, b: boolean) => number, init: number): Scalar {
  let acc = init;
  let seen = false;
  const e = eachValue(args, ctx, (v, fromRange) => {
    if (isErr(v)) return v;
    if (v === null) return undefined;
    if (typeof v === 'number' || typeof v === 'boolean') {
      acc = step(acc, typeof v === 'number' ? v !== 0 : v);
      seen = true;
      return undefined;
    }
    if (fromRange) return undefined;
    const b = toBool(v);
    if (isErr(b)) return b;
    acc = step(acc, b);
    seen = true;
    return undefined;
  });
  if (e) return e;
  return seen ? acc : E_VALUE;
}

/** Replace error elements (all errors, or only #N/A) by the fallback. */
function onError(args: readonly Ast[], ctx: Ctx, onlyNA: boolean): Value {
  const v = ctx.evaluate(args[0] ?? { k: 'miss' });
  const hit = (s: Scalar): boolean => isErr(s) && (!onlyNA || s.error === '#N/A');
  const alt = (): Value => {
    const a = args[1];
    return a === undefined || a.k === 'miss' ? 0 : ctx.evaluate(a);
  };
  if (isMulti(v)) {
    const a = toArr(v, ctx);
    if (!a.data.some(hit)) return isRef(v) ? mkArr(a.rows, a.cols, a.data.map((x) => x ?? 0)) : v;
    const fb = alt();
    const fa = toArr(fb, ctx);
    const out = a.data.map((s, i) => (hit(s) ? pick(fa, Math.floor(i / a.cols), i % a.cols) : s) ?? 0);
    return mkArr(a.rows, a.cols, out);
  }
  const s = isRef(v) ? scalar(v, ctx) : v;
  return hit(s as Scalar) ? alt() : v;
}

export function logicalFunctions(): FnTable {
  return {
    IF: {
      lazy: (args, ctx) => {
        if (args.length < 1 || args.length > 3) return E_VALUE;
        const c = ctx.evaluate(args[0] as Ast);
        const branch = (i: number): Value => {
          const a = args[i];
          if (a === undefined) return i === 2 ? false : 0;
          return a.k === 'miss' ? 0 : ctx.evaluate(a);
        };
        if (isMulti(c)) {
          const ca = toArr(c, ctx);
          const ta = toArr(branch(1), ctx);
          const fa = toArr(branch(2), ctx);
          const rows = Math.max(ca.rows, ta.rows, fa.rows);
          const cols = Math.max(ca.cols, ta.cols, fa.cols);
          const out: Scalar[] = [];
          for (let i = 0; i < rows; i++) {
            for (let j = 0; j < cols; j++) {
              const x = pick(ca, i, j);
              const b = isErr(x) ? x : toBool(x);
              out.push(isErr(b) ? b : (pick(b ? ta : fa, i, j) ?? 0));
            }
          }
          return mkArr(rows, cols, out);
        }
        const b = cond(c, ctx);
        if (isErr(b)) return b;
        return branch(b ? 1 : 2);
      },
    },
    IFS: {
      lazy: (args, ctx) => {
        if (args.length < 2 || args.length % 2) return E_VALUE;
        for (let i = 0; i < args.length; i += 2) {
          const b = cond(ctx.evaluate(args[i] as Ast), ctx);
          if (isErr(b)) return b;
          if (b) return ctx.evaluate(args[i + 1] as Ast);
        }
        return E_NA;
      },
    },
    IFERROR: { lazy: (args, ctx) => onError(args, ctx, false) },
    IFNA: { lazy: (args, ctx) => onError(args, ctx, true) },
    AND: (args, ctx) => andOrResult(args, ctx, 'and'),
    OR: (args, ctx) => andOrResult(args, ctx, 'or'),
    XOR: (args, ctx) => andOrResult(args, ctx, 'xor'),
    NOT: lift((a) => {
      const v = a[0] ?? null;
      if (isErr(v)) return v;
      const b = toBool(v);
      return isErr(b) ? b : !b;
    }),
    TRUE: () => true,
    FALSE: () => false,
    SWITCH: {
      lazy: (args, ctx) => {
        if (args.length < 3) return E_VALUE;
        const x = scalar(ctx.evaluate(args[0] as Ast), ctx);
        if (isErr(x)) return x;
        const pairs = args.length - 1;
        for (let i = 1; i + 1 < args.length; i += 2) {
          const v = scalar(ctx.evaluate(args[i] as Ast), ctx);
          if (isErr(v)) return v;
          if (typeof v === typeof x && compareScalars(v, x) === 0) return ctx.evaluate(args[i + 1] as Ast);
        }
        return pairs % 2 ? ctx.evaluate(args[args.length - 1] as Ast) : E_NA;
      },
    },
    CHOOSE: {
      lazy: (args, ctx) => {
        if (args.length < 2) return E_VALUE;
        const iv = ctx.evaluate(args[0] as Ast);
        if (isMulti(iv)) {
          return lift((a) => {
            const k = a[0] ?? null;
            const n = typeof k === 'number' ? Math.trunc(k) : NaN;
            const node = args[n];
            return n >= 1 && node ? scalar(ctx.evaluate(node), ctx) : E_VALUE;
          })([iv], ctx);
        }
        const s = scalar(iv, ctx);
        if (isErr(s)) return s;
        const n = typeof s === 'number' ? Math.trunc(s) : typeof s === 'boolean' ? (s ? 1 : 0) : NaN;
        const node = args[n];
        if (!(n >= 1) || node === undefined) return E_VALUE;
        return node.k === 'miss' ? 0 : ctx.evaluate(node);
      },
    },
    LET: {
      lazy: (args, ctx) => {
        if (args.length < 3 || args.length % 2 === 0) return E_VALUE;
        const vars = new Map<string, Value>();
        ctx.pushScope(vars);
        try {
          for (let i = 0; i + 1 < args.length; i += 2) {
            const nameNode = args[i] as Ast;
            if (nameNode.k !== 'name' || nameNode.sheet !== undefined) return E_VALUE;
            vars.set(nameNode.name, ctx.evaluate(args[i + 1] as Ast));
          }
          return ctx.evaluate(args[args.length - 1] as Ast);
        } finally {
          ctx.popScope();
        }
      },
    },
  };
}

function andOrResult(args: readonly Value[], ctx: Ctx, kind: 'and' | 'or' | 'xor'): Scalar {
  const r =
    kind === 'and'
      ? logical(args, ctx, (acc, b) => (acc && b ? 1 : 0), 1)
      : kind === 'or'
        ? logical(args, ctx, (acc, b) => (acc || b ? 1 : 0), 0)
        : logical(args, ctx, (acc, b) => (b ? 1 - acc : acc), 0);
  return typeof r === 'number' ? r === 1 : r;
}
