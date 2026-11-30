/** Text functions. TEXT/FIXED/DOLLAR use the library's number-format renderer. */
import { MAX_CELL_TEXT } from '../../core/limits';
import { formatValue } from '../../number-format/index';
import { compileWild, wildFind } from '../criteria';
import {
  E_NA, E_VALUE, argBool, argNum, argStr, eachValue, isDate1904, isErr, isMulti, lift, scalar, textToNumber, toArr,
  toNum, toStr,
} from '../values';
import type { Ctx, FnImpl, FnTable, Scalar, Value } from '../values';

/** Windows-1252 characters for bytes 0x80–0x9F (CHAR / CODE). */
const CP1252 = '€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008DŽ\u008F\u0090‘’“”•–—˜™š›œ\u009DžŸ';

function textOut(s: string): Scalar {
  return s.length > MAX_CELL_TEXT ? E_VALUE : s;
}

/** Text function over lifted scalar arguments; `a[i]` already coerced to text for i in `textArgs`. */
function t1(f: (s: string, a: Scalar[]) => Scalar): FnImpl {
  return lift((a) => {
    const s = argStr(a, 0);
    return isErr(s) ? s : f(s, a);
  });
}

function fmt(v: Scalar, code: string): Scalar {
  try {
    return formatValue(v, code, { date1904: isDate1904() });
  } catch {
    return E_VALUE;
  }
}

function fixedCode(decimals: number, commas: boolean): string {
  const d = Math.max(0, Math.min(127, decimals));
  return `${commas ? '#,##0' : '0'}${d > 0 ? `.${'0'.repeat(d)}` : ''}`;
}

function roundTo(x: number, d: number): number {
  const m = Math.pow(10, Math.abs(d));
  const s = Number((d >= 0 ? Math.abs(x) * m : Math.abs(x) / m).toPrecision(15));
  const r = Math.round(s);
  const v = d >= 0 ? r / m : r * m;
  return x < 0 ? -v : v;
}

function beforeAfter(after: boolean): FnImpl {
  return (args, ctx) => {
    const delims = toArr(args[1] ?? null, ctx).data;
    return lift((a) => {
      const text = argStr(a, 0);
      if (isErr(text)) return text;
      const inst = argNum(a, 1, 1);
      const mode = argNum(a, 2, 0);
      const end = argNum(a, 3, 0);
      if (isErr(inst)) return inst;
      if (isErr(mode)) return mode;
      if (isErr(end)) return end;
      const n = Math.trunc(inst);
      if (n === 0 || Math.abs(n) > text.length + 1) return E_VALUE;
      const ds: string[] = [];
      for (const d of delims) {
        const s = toStr(d);
        if (isErr(s)) return s;
        ds.push(s);
      }
      const ci = mode !== 0;
      const hay = ci ? text.toLowerCase() : text;
      const needles = ci ? ds.map((d) => d.toLowerCase()) : ds;
      const notFound = (): Scalar => (a[4] === undefined ? E_NA : (a[4] ?? null));
      // all occurrences [start, length]
      const hits: [number, number][] = [];
      for (let i = 0; i <= hay.length; ) {
        let best = -1;
        let len = 0;
        for (const d of needles) {
          if (d === '') {
            if (best < 0 || i < best) {
              best = i;
              len = 0;
            }
            continue;
          }
          const p = hay.indexOf(d, i);
          if (p >= 0 && (best < 0 || p < best || (p === best && d.length > len))) {
            best = p;
            len = d.length;
          }
        }
        if (best < 0) break;
        hits.push([best, len]);
        i = best + Math.max(1, len);
      }
      if (end !== 0) {
        if (n > 0) hits.push([text.length, 0]);
        else hits.unshift([0, 0]);
      }
      const h = n > 0 ? hits[n - 1] : hits[hits.length + n];
      if (!h) return notFound();
      return after ? text.slice(h[0] + h[1]) : text.slice(0, h[0]);
    }, 1)([args[0] ?? null, args[2] ?? null, args[3] ?? null, args[4] ?? null, ...(args.length > 5 ? [args[5] ?? null] : [])], ctx);
  };
}

function joinValues(args: readonly Value[], ctx: Ctx, delim: readonly string[], ignoreEmpty: boolean): Scalar {
  const parts: string[] = [];
  const e = eachValue(args, ctx, (v) => {
    if (isErr(v)) return v;
    const s = toStr(v) as string;
    if (ignoreEmpty && s === '') return undefined;
    parts.push(s);
    return undefined;
  });
  if (e) return e;
  if (delim.length <= 1) return textOut(parts.join(delim[0] ?? ''));
  let out = '';
  parts.forEach((p, i) => {
    out += (i > 0 ? delim[(i - 1) % delim.length] : '') + p;
  });
  return textOut(out);
}

export function textFunctions(): FnTable {
  return {
    CONCATENATE: lift((a) => {
      let s = '';
      for (const v of a) {
        const t = toStr(v ?? null);
        if (isErr(t)) return t;
        s += t;
      }
      return textOut(s);
    }),
    CONCAT: (args, ctx) => joinValues(args, ctx, [''], false),
    TEXTJOIN: (args, ctx) => {
      const ds: string[] = [];
      for (const d of toArr(args[0] ?? null, ctx).data) {
        const s = toStr(d);
        if (isErr(s)) return s;
        ds.push(s);
      }
      const ie = scalar(args[1] ?? null, ctx);
      const ignore = typeof ie === 'boolean' ? ie : typeof ie === 'number' ? ie !== 0 : ie === null ? false : toStr(ie) === 'TRUE';
      return joinValues(args.slice(2), ctx, ds, ignore);
    },
    LEFT: t1((s, a) => {
      const n = argNum(a, 1, 1);
      if (isErr(n)) return n;
      return n < 0 ? E_VALUE : s.slice(0, Math.trunc(n));
    }),
    RIGHT: t1((s, a) => {
      const n = argNum(a, 1, 1);
      if (isErr(n)) return n;
      if (n < 0) return E_VALUE;
      const k = Math.trunc(n);
      return k === 0 ? '' : s.slice(Math.max(0, s.length - k));
    }),
    MID: t1((s, a) => {
      const st = argNum(a, 1);
      const n = argNum(a, 2);
      if (isErr(st)) return st;
      if (isErr(n)) return n;
      if (st < 1 || n < 0) return E_VALUE;
      const b = Math.trunc(st) - 1;
      return s.slice(b, b + Math.trunc(n));
    }),
    LEN: t1((s) => s.length),
    LOWER: t1((s) => s.toLowerCase()),
    UPPER: t1((s) => s.toUpperCase()),
    PROPER: t1((s) => {
      let out = '';
      let prevLetter = false;
      for (const ch of s) {
        const letter = ch.toLowerCase() !== ch.toUpperCase();
        out += letter ? (prevLetter ? ch.toLowerCase() : ch.toUpperCase()) : ch;
        prevLetter = letter;
      }
      return out;
    }),
    TRIM: t1((s) => s.replace(/ +/g, ' ').replace(/^ | $/g, '')),
    CLEAN: t1((s) => {
      let out = '';
      for (let i = 0; i < s.length; i++) if (s.charCodeAt(i) >= 32) out += s[i];
      return out;
    }),
    SUBSTITUTE: t1((s, a) => {
      const from = argStr(a, 1);
      const to = argStr(a, 2);
      if (isErr(from)) return from;
      if (isErr(to)) return to;
      if (from === '') return s;
      if (a[3] === undefined || a[3] === null) return textOut(s.split(from).join(to));
      const inst = toNum(a[3]);
      if (isErr(inst)) return inst;
      const k = Math.trunc(inst);
      if (k < 1) return E_VALUE;
      let pos = -1;
      for (let i = 0; i < k; i++) {
        pos = s.indexOf(from, pos + 1);
        if (pos < 0) return s;
      }
      return textOut(s.slice(0, pos) + to + s.slice(pos + from.length));
    }),
    REPLACE: t1((s, a) => {
      const st = argNum(a, 1);
      const n = argNum(a, 2);
      const rep = argStr(a, 3);
      if (isErr(st)) return st;
      if (isErr(n)) return n;
      if (isErr(rep)) return rep;
      if (st < 1 || n < 0) return E_VALUE;
      const b = Math.trunc(st) - 1;
      return textOut(s.slice(0, b) + rep + s.slice(b + Math.trunc(n)));
    }),
    FIND: lift((a) => {
      const f = argStr(a, 0);
      const s = argStr(a, 1);
      const st = argNum(a, 2, 1);
      if (isErr(f)) return f;
      if (isErr(s)) return s;
      if (isErr(st)) return st;
      const b = Math.trunc(st);
      if (b < 1 || b > s.length + (f === '' ? 1 : 0)) return E_VALUE;
      const p = s.indexOf(f, b - 1);
      return p < 0 ? E_VALUE : p + 1;
    }),
    SEARCH: lift((a) => {
      const f = argStr(a, 0);
      const s = argStr(a, 1);
      const st = argNum(a, 2, 1);
      if (isErr(f)) return f;
      if (isErr(s)) return s;
      if (isErr(st)) return st;
      const b = Math.trunc(st);
      if (b < 1 || b > s.length + (f === '' ? 1 : 0)) return E_VALUE;
      const p = wildFind(compileWild(f), s.toLowerCase(), b - 1);
      return p < 0 ? E_VALUE : p + 1;
    }),
    REPT: t1((s, a) => {
      const n = argNum(a, 1);
      if (isErr(n)) return n;
      if (n < 0) return E_VALUE;
      const k = Math.trunc(n);
      if (s.length * k > MAX_CELL_TEXT) return E_VALUE;
      return s.repeat(k);
    }),
    EXACT: lift((a) => {
      const x = argStr(a, 0);
      const y = argStr(a, 1);
      if (isErr(x)) return x;
      if (isErr(y)) return y;
      return x === y;
    }),
    VALUE: lift((a) => {
      const v = a[0] ?? null;
      if (typeof v === 'number' || isErr(v)) return v;
      if (typeof v === 'boolean') return E_VALUE;
      if (v === null) return 0;
      const n = textToNumber(v);
      return n === undefined ? E_VALUE : n;
    }),
    NUMBERVALUE: lift((a) => {
      const v = a[0] ?? null;
      if (typeof v === 'number' || isErr(v)) return v;
      const s = argStr(a, 0);
      const dec = argStr(a, 1, '.');
      const grp = argStr(a, 2, ',');
      if (isErr(s)) return s;
      if (isErr(dec)) return dec;
      if (isErr(grp)) return grp;
      const d = dec.charAt(0);
      const g = grp.charAt(0);
      if (d === '' || d === g) return E_VALUE;
      let body = s.replace(/\s+/g, '');
      if (body === '') return 0;
      let pct = 0;
      while (body.endsWith('%')) {
        pct++;
        body = body.slice(0, -1);
      }
      const di = body.indexOf(d);
      if (di >= 0 && body.indexOf(g, di) >= 0) return E_VALUE;
      body = body.split(g).join('');
      if (d !== '.') body = body.replace(d, '.');
      if (!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(body)) return E_VALUE;
      return Number(body) / Math.pow(100, pct);
    }),
    TEXT: lift((a) => {
      let v = a[0] ?? null;
      const f = argStr(a, 1);
      if (isErr(f)) return f;
      if (isErr(v)) return v;
      if (typeof v === 'string') {
        const n = textToNumber(v);
        if (n !== undefined) v = n;
      }
      return fmt(v === null ? 0 : v, f);
    }),
    FIXED: lift((a) => {
      const n = argNum(a, 0);
      const d = argNum(a, 1, 2);
      const nc = argBool(a, 2, false);
      if (isErr(n)) return n;
      if (isErr(d)) return d;
      if (isErr(nc)) return nc;
      const dd = Math.trunc(d);
      return fmt(roundTo(n, dd), fixedCode(dd, !nc));
    }),
    DOLLAR: lift((a) => {
      const n = argNum(a, 0);
      const d = argNum(a, 1, 2);
      if (isErr(n)) return n;
      if (isErr(d)) return d;
      const dd = Math.trunc(d);
      const code = `$${fixedCode(dd, true)}`;
      return fmt(roundTo(n, dd), `${code};(${code})`);
    }),
    CHAR: lift((a) => {
      const n = argNum(a, 0);
      if (isErr(n)) return n;
      const c = Math.trunc(n);
      if (c < 1 || c > 255) return E_VALUE;
      return c >= 128 && c <= 159 ? CP1252.charAt(c - 128) : String.fromCharCode(c);
    }),
    CODE: t1((s) => {
      if (s === '') return E_VALUE;
      const c = s.charCodeAt(0);
      if (c < 128 || (c >= 160 && c <= 255)) return c;
      const i = CP1252.indexOf(s.charAt(0));
      return i >= 0 ? 128 + i : 63;
    }),
    UNICHAR: lift((a) => {
      const n = argNum(a, 0);
      if (isErr(n)) return n;
      const c = Math.trunc(n);
      if (c < 1 || c > 0x10ffff || (c >= 0xd800 && c <= 0xdfff)) return E_VALUE;
      return String.fromCodePoint(c);
    }),
    UNICODE: t1((s) => (s === '' ? E_VALUE : (s.codePointAt(0) as number))),
    T: (args, ctx) => {
      const v = scalar(args[0] ?? null, ctx);
      return typeof v === 'string' ? v : isErr(v) ? v : '';
    },
    TEXTBEFORE: beforeAfter(false),
    TEXTAFTER: beforeAfter(true),
    HYPERLINK: (args, ctx) => {
      const v = args.length > 1 ? args[1] : args[0];
      return isMulti(v ?? null) ? E_VALUE : scalar(v ?? null, ctx);
    },
  };
}

