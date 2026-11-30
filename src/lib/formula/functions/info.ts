/** Information functions (IS*, TYPE, N, NA, ERROR.TYPE). */
import { E_NA, E_VALUE, ERROR_TYPE_ORDER, isErr, isMulti, isRef, lift, scalar, toNum } from '../values';
import type { FnTable, Scalar } from '../values';

function is(test: (v: Scalar) => boolean): ReturnType<typeof lift> {
  return lift((a) => test(a[0] ?? null));
}

function parity(odd: boolean): ReturnType<typeof lift> {
  return lift((a) => {
    const v = a[0] ?? null;
    if (isErr(v)) return v;
    if (typeof v === 'boolean') return E_VALUE;
    const n = toNum(v);
    if (isErr(n)) return n;
    return (Math.abs(Math.trunc(n)) % 2 === 1) === odd;
  });
}

export function infoFunctions(): FnTable {
  return {
    ISBLANK: is((v) => v === null),
    ISNUMBER: is((v) => typeof v === 'number'),
    ISTEXT: is((v) => typeof v === 'string'),
    ISNONTEXT: is((v) => typeof v !== 'string'),
    ISLOGICAL: is((v) => typeof v === 'boolean'),
    ISERROR: is((v) => isErr(v)),
    ISERR: is((v) => isErr(v) && v.error !== '#N/A'),
    ISNA: is((v) => isErr(v) && v.error === '#N/A'),
    ISEVEN: parity(false),
    ISODD: parity(true),
    ISREF: (args) => {
      const v = args[0] ?? null;
      return isRef(v) || (v !== null && typeof v === 'object' && !isErr(v) && v.kind === 'union');
    },
    ISFORMULA: (args, ctx) => {
      const v = args[0] ?? null;
      return isRef(v) ? ctx.isFormulaCell(v.sheet, v.top, v.left) : E_VALUE;
    },
    NA: () => E_NA,
    TYPE: (args, ctx) => {
      const v = args[0] ?? null;
      if (isMulti(v)) return 64;
      const s = scalar(v, ctx);
      if (s === null || typeof s === 'number') return 1;
      if (typeof s === 'string') return 2;
      if (typeof s === 'boolean') return 4;
      return 16;
    },
    N: (args, ctx) => {
      const s = scalar(args[0] ?? null, ctx);
      if (typeof s === 'number') return s;
      if (typeof s === 'boolean') return s ? 1 : 0;
      return isErr(s) ? s : 0;
    },
    'ERROR.TYPE': lift((a) => {
      const v = a[0] ?? null;
      if (!isErr(v)) return E_NA;
      const i = ERROR_TYPE_ORDER.indexOf(v.error);
      return i < 0 ? E_NA : i + 1;
    }),
    SHEET: (args, ctx) => {
      const v = args[0];
      if (v === undefined) return ctx.sheetIndex(ctx.sheet) + 1;
      return isRef(v) ? ctx.sheetIndex(v.sheet) + 1 : E_NA;
    },
  };
}
