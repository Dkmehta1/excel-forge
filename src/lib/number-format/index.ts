/**
 * Number-format renderer (`excel-forge/number-format`): the text Excel would display for a value
 * and a format code — `formatValue(1234.5, '#,##0.00 "USD"')` → "1,234.50 USD".
 *
 * Supports: up to 4 sections and [conditions]; 0 # ? placeholders; thousands separators and
 * scaling commas; %; scientific (E+ / E-); fractions (# ?/?, # ??/??, ?/8); quoted text, \x
 * escapes, _x padding, *x fill (dropped), [Color] (dropped), [$€-407] currency; dates and times
 * (y m d h s, AM/PM, A/P, fractional seconds) and elapsed [h] [m] [s]; General; @ text.
 * English month/day names. Linear scanning, no regex on the value.
 */
import { BUILTIN_NUMFMTS } from '../styles/builtin-numfmts';
import { dateToSerial, serialToDate } from '../core/date';
import type { CellValue } from '../core/types';
import { isCellError, isFormula, isHyperlink, isRichText } from '../core/types';

export interface FormatOptions {
  readonly date1904?: boolean;
}

type Tok =
  | { readonly k: 'lit'; readonly v: string }
  | { readonly k: 'digit'; readonly v: '0' | '#' | '?' }
  | { readonly k: 'dot' }
  | { readonly k: 'comma' }
  | { readonly k: 'pct' }
  | { readonly k: 'exp'; readonly plus: boolean }
  | { readonly k: 'slash' }
  | { readonly k: 'date'; readonly v: string }
  | { readonly k: 'ampm'; readonly v: string }
  | { readonly k: 'elapsed'; readonly v: string }
  | { readonly k: 'general' }
  | { readonly k: 'text' };

interface Section {
  readonly toks: readonly Tok[];
  readonly cond?: { readonly op: string; readonly val: number };
  readonly isDate: boolean;
}

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

/** Split on ';' outside quotes, brackets and escapes. */
function splitSections(fmt: string): string[] {
  const out: string[] = [];
  let cur = '';
  for (let i = 0; i < fmt.length; i++) {
    const c = fmt[i] as string;
    if (c === '"') {
      const e = fmt.indexOf('"', i + 1);
      const end = e < 0 ? fmt.length - 1 : e;
      cur += fmt.slice(i, end + 1);
      i = end;
    } else if (c === '\\' || c === '_' || c === '*') {
      cur += fmt.slice(i, i + 2);
      i++;
    } else if (c === '[') {
      const e = fmt.indexOf(']', i);
      const end = e < 0 ? fmt.length - 1 : e;
      cur += fmt.slice(i, end + 1);
      i = end;
    } else if (c === ';') {
      out.push(cur);
      cur = '';
    } else cur += c;
  }
  out.push(cur);
  return out;
}

function tokenize(src: string): Section {
  const toks: Tok[] = [];
  let cond: Section['cond'];
  let isDate = false;
  const lower = src.toLowerCase();
  for (let i = 0; i < src.length; i++) {
    const c = src[i] as string;
    const l = c.toLowerCase();
    if (c === '"') {
      const e = src.indexOf('"', i + 1);
      const end = e < 0 ? src.length : e;
      toks.push({ k: 'lit', v: src.slice(i + 1, end) });
      i = end;
    } else if (c === '\\') {
      toks.push({ k: 'lit', v: src[i + 1] ?? '' });
      i++;
    } else if (c === '_') {
      toks.push({ k: 'lit', v: ' ' });
      i++;
    } else if (c === '*') {
      i++; // fill character: ignored in plain text output
    } else if (c === '[') {
      const e = src.indexOf(']', i);
      const inner = src.slice(i + 1, e < 0 ? src.length : e);
      const il = inner.toLowerCase();
      if (/^(h+|m+|s+)$/.test(il)) {
        toks.push({ k: 'elapsed', v: il });
        isDate = true;
      } else if (inner.startsWith('$')) {
        const dash = inner.indexOf('-');
        const sym = inner.slice(1, dash < 0 ? inner.length : dash);
        if (sym) toks.push({ k: 'lit', v: sym });
      } else if (/^(<=|>=|<>|<|>|=)/.test(inner)) {
        const op = /^(<=|>=|<>|<|>|=)/.exec(inner)?.[1] ?? '=';
        const val = Number(inner.slice(op.length));
        if (Number.isFinite(val)) cond = { op, val };
      } // [Red], [Color10], [DBNum1]…: ignored
      i = e < 0 ? src.length : e;
    } else if (lower.startsWith('general', i)) {
      toks.push({ k: 'general' });
      i += 6;
    } else if (lower.startsWith('am/pm', i)) {
      toks.push({ k: 'ampm', v: src.slice(i, i + 5) });
      isDate = true;
      i += 4;
    } else if (lower.startsWith('a/p', i)) {
      toks.push({ k: 'ampm', v: src.slice(i, i + 3) });
      isDate = true;
      i += 2;
    } else if ((c === 'E' || c === 'e') && (src[i + 1] === '+' || src[i + 1] === '-')) {
      toks.push({ k: 'exp', plus: src[i + 1] === '+' });
      i++;
    } else if (l === 'y' || l === 'm' || l === 'd' || l === 'h' || l === 's' || l === 'e') {
      let j = i;
      while (j < src.length && (src[j] as string).toLowerCase() === l) j++;
      toks.push({ k: 'date', v: lower.slice(i, j) });
      isDate = true;
      i = j - 1;
    } else if (c === '0' || c === '#' || c === '?') toks.push({ k: 'digit', v: c });
    else if (c === '.') toks.push({ k: 'dot' });
    else if (c === ',') toks.push({ k: 'comma' });
    else if (c === '%') toks.push({ k: 'pct' });
    else if (c === '@') toks.push({ k: 'text' });
    else if (c === '/') toks.push({ k: 'slash' });
    else toks.push({ k: 'lit', v: c });
  }
  // Digits after a date token in "ss.00" are fractional seconds, keep them as date tokens.
  return cond ? { toks, cond, isDate } : { toks, isDate };
}

function test(cond: NonNullable<Section['cond']>, v: number): boolean {
  switch (cond.op) {
    case '<': return v < cond.val;
    case '<=': return v <= cond.val;
    case '>': return v > cond.val;
    case '>=': return v >= cond.val;
    case '<>': return v !== cond.val;
    default: return v === cond.val;
  }
}

function general(v: number): string {
  if (v === 0) return '0';
  const a = Math.abs(v);
  if (a >= 1e11 || a < 1e-9) {
    const [m, e] = v.toExponential(5).split('e') as [string, string];
    const mant = m.includes('.') ? m.replace(/0+$/, '').replace(/\.$/, '') : m;
    const exp = Number(e);
    return `${mant}E${exp < 0 ? '-' : '+'}${String(Math.abs(exp)).padStart(2, '0')}`;
  }
  for (let p = 10; p >= 1; p--) {
    const s = String(Number(v.toPrecision(p)));
    if (s.length <= 11) return s;
  }
  return String(v);
}

function groupDigits(s: string): string {
  let out = '';
  for (let i = 0; i < s.length; i++) {
    if (i > 0 && (s.length - i) % 3 === 0) out += ',';
    out += s[i];
  }
  return out;
}

function bestFraction(x: number, maxDen: number): [number, number] {
  // Stern–Brocot / continued fractions with a denominator bound.
  let [a, b, c, d] = [0, 1, 1, 0];
  let best: [number, number] = [Math.round(x), 1];
  let bestErr = Math.abs(x - best[0]);
  for (let i = 0; i < 64; i++) {
    const mn = a + c;
    const md = b + d;
    if (md > maxDen) break;
    const err = Math.abs(x - mn / md);
    if (err < bestErr) {
      best = [mn, md];
      bestErr = err;
    }
    if (mn / md < x) [a, b] = [mn, md];
    else if (mn / md > x) [c, d] = [mn, md];
    else break;
  }
  return best;
}

function formatNumber(value: number, toks: readonly Tok[], autoMinus: boolean): string {
  let v = value;
  const neg = v < 0;
  v = Math.abs(v);
  const pct = toks.filter((t) => t.k === 'pct').length;
  v *= 100 ** pct;

  let lastDigit = toks.reduce((acc, t, i) => (t.k === 'digit' ? i : acc), -1);
  const slashAt = toks.findIndex((t) => t.k === 'slash');
  if (slashAt >= 0) {
    for (let i = slashAt + 1; i < toks.length; i++) {
      const t = toks[i] as Tok;
      if (t.k === 'digit' || (t.k === 'lit' && t.v >= '0' && t.v <= '9')) lastDigit = Math.max(lastDigit, i);
      else break;
    }
  }
  const firstDigit = toks.findIndex((t) => t.k === 'digit');
  if (firstDigit < 0) {
    // No placeholders: literals only (e.g. "-" or "Zero").
    return toks.map((t) => (t.k === 'lit' ? t.v : t.k === 'pct' ? '%' : '')).join('');
  }
  // Scaling commas right after the last placeholder (before the decimal point or at the end).
  let scale = 0;
  for (let i = lastDigit + 1; i < toks.length && toks[i]?.k === 'comma'; i++) scale++;
  const dotIdx = toks.findIndex((t) => t.k === 'dot');
  if (dotIdx >= 0) for (let i = dotIdx - 1; i >= 0 && toks[i]?.k === 'comma'; i--) scale++;
  v /= 1000 ** scale;

  const slash = toks.findIndex((t) => t.k === 'slash');
  const expIdx = toks.findIndex((t) => t.k === 'exp');
  const pre = toks.slice(0, firstDigit).map((t) => (t.k === 'lit' ? t.v : '')).join('');
  const post = toks.slice(lastDigit + 1).map((t) => (t.k === 'lit' ? t.v : t.k === 'pct' ? '%' : '')).join('');
  const sign = neg && autoMinus ? '-' : '';

  if (slash > firstDigit) {
    // Fraction: [integer placeholders] [space] numerator / denominator
    const body = toks.slice(firstDigit, lastDigit + 1);
    const sl = body.findIndex((t) => t.k === 'slash');
    const numToks = body.slice(0, sl);
    const denToks = body.slice(sl + 1);
    let split = -1;
    for (let i = numToks.length - 1; i >= 0; i--) if (numToks[i]?.k !== 'digit') { split = i; break; }
    const intToks = split >= 0 ? numToks.slice(0, split).filter((t) => t.k === 'digit') : [];
    const numDigits = numToks.slice(split + 1).filter((t) => t.k === 'digit').length;
    const denLit = denToks.map((t) => (t.k === 'lit' ? t.v : t.k === 'digit' && t.v === '0' ? '' : '?')).join('');
    const fixedDen = /^\d+$/.test(denLit) ? Number(denLit) : 0;
    const denDigits = denToks.filter((t) => t.k === 'digit').length || denLit.length;
    const whole = intToks.length ? Math.floor(v) : 0;
    const frac = v - whole;
    const best = fixedDen ? [Math.round(frac * fixedDen), fixedDen] : bestFraction(frac, 10 ** Math.max(1, denDigits) - 1);
    let n = best[0] as number;
    const d = best[1] as number;
    let w = whole;
    if (n === d && d !== 0) {
      w += 1;
      n = 0;
    }
    const sep = split >= 0 ? (numToks[split]?.k === 'lit' ? (numToks[split] as { v: string }).v : ' ') : '';
    if (n === 0) return `${sign}${pre}${intToks.length ? String(w) : '0'}${post}`;
    const fracStr = `${String(n).padStart(numDigits, ' ')}/${String(d).padEnd(denDigits, ' ')}`;
    return `${sign}${pre}${intToks.length && w ? `${w}${sep}` : ''}${fracStr}${post}`;
  }

  const mantEnd = expIdx >= 0 ? expIdx : lastDigit + 1;
  const intToks: Tok[] = [];
  const decToks: Tok[] = [];
  let grouping = false;
  for (let i = firstDigit; i < mantEnd; i++) {
    const t = toks[i] as Tok;
    if (dotIdx >= 0 && i > dotIdx) {
      if (t.k === 'digit') decToks.push(t);
    } else if (dotIdx < 0 || i < dotIdx) {
      if (t.k === 'comma') {
        const nextDigit = toks.slice(i + 1, dotIdx >= 0 ? dotIdx : mantEnd).some((x) => x.k === 'digit');
        if (nextDigit) grouping = true;
      } else intToks.push(t);
    }
  }
  const intDigitCount = intToks.filter((t) => t.k === 'digit').length;

  let expStr = '';
  if (expIdx >= 0) {
    const expToks = toks.slice(expIdx + 1, lastDigit + 1).filter((t) => t.k === 'digit');
    const plus = (toks[expIdx] as { plus: boolean }).plus;
    let e = v === 0 ? 0 : Math.floor(Math.log10(v));
    const step = intDigitCount > 1 && intToks.some((t) => t.k === 'digit' && t.v === '#') ? intDigitCount : 1;
    e = step > 1 ? Math.floor(e / step) * step : e - Math.max(0, intDigitCount - 1);
    v = v / 10 ** e;
    if (Number(v.toFixed(decToks.length)) >= 10 ** Math.max(1, step === 1 ? intDigitCount : step)) {
      v /= 10 ** step;
      e += step;
    }
    expStr = `E${e < 0 ? '-' : plus ? '+' : ''}${String(Math.abs(e)).padStart(expToks.length, '0')}`;
  }

  const fixed = v.toFixed(Math.min(decToks.length, 20));
  const [intPartRaw, decPartRaw = ''] = fixed.split('.') as [string, string?];
  let intDigits = intPartRaw === '0' ? '' : intPartRaw;

  // Integer part.
  let intOut: string;
  if (grouping) {
    const minZeros = intToks.filter((t) => t.k === 'digit' && t.v === '0').length;
    intDigits = intDigits.padStart(minZeros, '0');
    intOut = groupDigits(intDigits);
  } else {
    const parts: string[] = [];
    let di = intDigits.length - 1;
    for (let i = intToks.length - 1; i >= 0; i--) {
      const t = intToks[i] as Tok;
      if (t.k === 'digit') {
        if (di >= 0) parts.unshift(intDigits[di--] as string);
        else parts.unshift(t.v === '0' ? '0' : t.v === '?' ? ' ' : '');
      } else if (t.k === 'lit') parts.unshift(t.v);
      else if (t.k === 'pct') parts.unshift('%');
    }
    if (di >= 0) parts.unshift(intDigits.slice(0, di + 1));
    intOut = parts.join('');
  }

  // Decimal part: trailing zeros removed for '#', spaced for '?'.
  let dec = decPartRaw.split('');
  for (let i = dec.length - 1; i >= 0; i--) {
    const t = decToks[i] as { v: string };
    if (dec[i] !== '0') break;
    if (t.v === '#') dec = dec.slice(0, i);
    else if (t.v === '?') dec[i] = ' ';
    else break;
  }
  const decOut = dotIdx >= 0 && dotIdx < mantEnd ? `.${dec.join('')}` : '';
  return `${sign}${pre}${intOut}${decOut}${expStr}${post}`;
}

function formatDate(serial: number, toks: readonly Tok[], opts: FormatOptions): string {
  const hasAmPm = toks.some((t) => t.k === 'ampm');
  const fracTok = toks.findIndex((t, i) => t.k === 'dot' && toks[i - 1]?.k === 'date' && (toks[i - 1] as { v: string }).v.startsWith('s'));
  const fracDigits = fracTok >= 0 ? toks.slice(fracTok + 1).findIndex((t) => t.k !== 'digit') : 0;
  const nFrac = fracTok >= 0 ? (fracDigits < 0 ? toks.length - fracTok - 1 : fracDigits) : 0;
  // Round to the displayed precision (Excel rounds, it does not truncate, seconds).
  const unit = 86_400 * 10 ** nFrac;
  const rounded = Math.round(serial * unit) / unit;
  const d = serialToDate(rounded, opts.date1904 ? { date1904: true } : {});
  const Y = d.getUTCFullYear(), M = d.getUTCMonth(), D = d.getUTCDate(), W = d.getUTCDay();
  const h = d.getUTCHours(), mi = d.getUTCMinutes(), s = d.getUTCSeconds(), ms = d.getUTCMilliseconds();
  const pad = (n: number, w: number): string => String(n).padStart(w, '0');
  const dateToks = toks.map((t, i) => ({ t, i })).filter((x) => x.t.k === 'date' || x.t.k === 'elapsed');
  const isMinute = (idx: number): boolean => {
    const pos = dateToks.findIndex((x) => x.i === idx);
    const prev = dateToks[pos - 1]?.t as { v: string } | undefined;
    const next = dateToks[pos + 1]?.t as { v: string } | undefined;
    return (prev !== undefined && prev.v.startsWith('h')) || (next !== undefined && next.v.startsWith('s'));
  };
  let out = '';
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i] as Tok;
    if (t.k === 'lit') out += t.v;
    else if (t.k === 'date') {
      const v = t.v;
      if (v[0] === 'y' || v[0] === 'e') out += v.length <= 2 && v[0] === 'y' ? pad(Y % 100, 2) : String(Y);
      else if (v[0] === 'm') {
        if (v.length <= 2 && isMinute(i)) out += v.length === 2 ? pad(mi, 2) : String(mi);
        else out += v.length === 1 ? String(M + 1) : v.length === 2 ? pad(M + 1, 2) : v.length === 3 ? (MONTHS[M] as string).slice(0, 3) : v.length === 5 ? (MONTHS[M] as string)[0] : MONTHS[M];
      } else if (v[0] === 'd') out += v.length === 1 ? String(D) : v.length === 2 ? pad(D, 2) : v.length === 3 ? (DAYS[W] as string).slice(0, 3) : DAYS[W];
      else if (v[0] === 'h') {
        const hh = hasAmPm ? h % 12 || 12 : h;
        out += v.length >= 2 ? pad(hh, 2) : String(hh);
      } else if (v[0] === 's') out += v.length >= 2 ? pad(s, 2) : String(s);
    } else if (t.k === 'dot' && i === fracTok) {
      out += nFrac ? `.${pad(ms, 3).slice(0, nFrac)}` : '.';
      i += nFrac;
    } else if (t.k === 'ampm') {
      const pm = h >= 12;
      out += t.v.length === 5 ? (pm ? 'PM' : 'AM') : t.v[0] === 'a' ? (pm ? 'p' : 'a') : pm ? 'P' : 'A';
    } else if (t.k === 'elapsed') {
      const total = rounded * 86_400;
      const n = t.v[0] === 'h' ? Math.floor(total / 3600) : t.v[0] === 'm' ? Math.floor(total / 60) : Math.floor(total);
      out += pad(n, t.v.length);
    } else if (t.k === 'digit') out += t.v === '0' ? '0' : '';
    else if (t.k === 'comma') out += ',';
    else if (t.k === 'slash') out += '/';
    else if (t.k === 'pct') out += '%';
  }
  return out;
}

const cache = new Map<string, Section[]>();

function sections(format: string): Section[] {
  let s = cache.get(format);
  if (!s) {
    s = splitSections(format).map(tokenize);
    if (cache.size > 500) cache.clear();
    cache.set(format, s);
  }
  return s;
}

/** Format code for a built-in id (0–49) or a code string. */
export function resolveFormat(format: string | number | undefined): string {
  if (format === undefined) return 'General';
  if (typeof format === 'number') return BUILTIN_NUMFMTS.get(format) ?? 'General';
  return format;
}

/** Text Excel displays for `value` under `format` (code string or built-in id). */
export function formatValue(value: CellValue | undefined, format?: string | number, options: FormatOptions = {}): string {
  const fmt = resolveFormat(format);
  if (value === null || value === undefined) return '';
  if (isFormula(value)) return value.result === undefined ? '' : formatValue(value.result, fmt, options);
  if (isHyperlink(value)) return value.text;
  if (isRichText(value)) return value.richText.map((r) => r.text).join('');
  if (isCellError(value)) return value.error;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  const secs = sections(fmt);
  if (typeof value === 'string') {
    const textSec = secs.length >= 4 ? secs[3] : secs.find((s) => s.toks.some((t) => t.k === 'text'));
    if (!textSec) return value;
    return textSec.toks.map((t) => (t.k === 'text' ? value : t.k === 'lit' ? t.v : '')).join('');
  }
  const num = value instanceof Date ? dateToSerial(value, options.date1904 ? { date1904: true } : {}) : value;
  if (!Number.isFinite(num)) return String(num);

  // Choose the section.
  let sec = secs[0] as Section;
  let autoMinus = true;
  const conditional = secs.some((s) => s.cond);
  if (conditional) {
    const hit = secs.slice(0, 3).find((s) => s.cond && test(s.cond, num));
    const plain = secs.slice(0, 3).filter((s) => !s.cond && !s.toks.some((t) => t.k === 'text'));
    sec = hit ?? plain[0] ?? sec;
    autoMinus = !hit || !(hit.cond && hit.cond.op.includes('<') && num < 0);
  } else if (secs.length >= 2 && num < 0) {
    sec = secs[1] as Section;
    autoMinus = false;
  } else if (secs.length >= 3 && num === 0) sec = secs[2] as Section;

  if (sec.toks.length === 0) return '';
  if (sec.toks.some((t) => t.k === 'general')) {
    const pre = sec.toks.slice(0, sec.toks.findIndex((t) => t.k === 'general')).map((t) => (t.k === 'lit' ? t.v : '')).join('');
    const post = sec.toks.slice(sec.toks.findIndex((t) => t.k === 'general') + 1).map((t) => (t.k === 'lit' ? t.v : '')).join('');
    const g = general(autoMinus ? num : Math.abs(num));
    return `${pre}${g}${post}`;
  }
  if (sec.isDate) {
    if (num < 0) return '#'.repeat(11); // Excel shows ##### for negative dates
    return formatDate(num, sec.toks, options);
  }
  return formatNumber(num, sec.toks, autoMinus);
}
