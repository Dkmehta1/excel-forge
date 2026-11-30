/** Date & time functions over serial numbers (1900 or 1904 system). */
import {
  E_NUM, E_VALUE, argNum, argStr, daysInMonth, isErr, lift, maxSerial, parseDateTime, serial1900, serialToYmd,
  toArr, toNum, ymdToSerial,
} from '../values';
import type { CellError, Ctx, FnImpl, FnTable, Scalar, Value } from '../values';

function dateArg(a: readonly Scalar[], i: number): number | CellError {
  const v = a[i] ?? null;
  if (typeof v === 'boolean') return E_VALUE;
  const n = toNum(v);
  if (isErr(n)) return n;
  if (n < 0 || n >= maxSerial() + 1) return E_NUM;
  return n;
}

function d1(f: (serial: number, a: Scalar[]) => Scalar): FnImpl {
  return lift((a) => {
    const s = dateArg(a, 0);
    return isErr(s) ? s : f(s, a);
  });
}

function checkSerial(s: number): Scalar {
  return s < 0 || s > maxSerial() ? E_NUM : s;
}

function isLeap(y: number): boolean {
  return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
}

/** Day of week of a serial: 0 = Sunday … 6 = Saturday. */
function dow(serial: number): number {
  return (((serial1900(serial) + 6) % 7) + 7) % 7;
}

function secondsOf(serial: number): number {
  const frac = serial - Math.floor(serial);
  return Math.round(frac * 86400) % 86400;
}

/** Weekend mask (index 0 = Monday) for WORKDAY.INTL / NETWORKDAYS.INTL codes. */
function weekendMask(v: Scalar): boolean[] | CellError {
  if (v === null) return [false, false, false, false, false, true, true];
  if (typeof v === 'string') {
    if (!/^[01]{7}$/.test(v) || v === '1111111') return E_VALUE;
    return [...v].map((c) => c === '1');
  }
  const n = toNum(v);
  if (isErr(n)) return n;
  const m = [false, false, false, false, false, false, false];
  if (n >= 1 && n <= 7) {
    // 1: Sat+Sun, 2: Sun+Mon, … 7: Fri+Sat
    m[(n + 4) % 7] = true;
    m[(n + 5) % 7] = true;
    return m;
  }
  if (n >= 11 && n <= 17) {
    m[(n - 11 + 6) % 7] = true;
    return m;
  }
  return E_NUM;
}

function holidaySet(v: Value | undefined, ctx: Ctx): Set<number> | CellError {
  const out = new Set<number>();
  if (v === undefined || v === null) return out;
  for (const h of toArr(v, ctx).data) {
    if (h === null) continue;
    const n = toNum(h);
    if (isErr(n)) return n;
    out.add(Math.floor(n));
  }
  return out;
}

function isWorkday(serial: number, weekend: boolean[], holidays: Set<number>): boolean {
  return !weekend[(dow(serial) + 6) % 7] && !holidays.has(serial);
}

function networkdays(args: readonly Value[], ctx: Ctx, intl: boolean): Value {
  const weekendArg = intl ? (args[2] ?? null) : null;
  const holidays = holidaySet(intl ? args[3] : args[2], ctx);
  if (isErr(holidays)) return holidays;
  return lift((a) => {
    const s = dateArg(a, 0);
    const e = dateArg(a, 1);
    if (isErr(s)) return s;
    if (isErr(e)) return e;
    const wm = weekendMask(a[2] ?? null);
    if (isErr(wm)) return wm;
    let from = Math.floor(s);
    let to = Math.floor(e);
    const sign = from <= to ? 1 : -1;
    if (sign < 0) [from, to] = [to, from];
    let count = 0;
    for (let d = from; d <= to; d++) if (isWorkday(d, wm, holidays)) count++;
    return sign * count;
  }, 2)([args[0] ?? null, args[1] ?? null, weekendArg], ctx);
}

function workday(args: readonly Value[], ctx: Ctx, intl: boolean): Value {
  const weekendArg = intl ? (args[2] ?? null) : null;
  const holidays = holidaySet(intl ? args[3] : args[2], ctx);
  if (isErr(holidays)) return holidays;
  return lift((a) => {
    const s = dateArg(a, 0);
    const n = argNum(a, 1);
    if (isErr(s)) return s;
    if (isErr(n)) return n;
    const wm = weekendMask(a[2] ?? null);
    if (isErr(wm)) return wm;
    let d = Math.floor(s);
    let left = Math.trunc(n);
    const step = left >= 0 ? 1 : -1;
    while (left !== 0) {
      d += step;
      if (d < 0 || d > maxSerial()) return E_NUM;
      if (isWorkday(d, wm, holidays)) left -= step;
    }
    return d;
  }, 2)([args[0] ?? null, args[1] ?? null, weekendArg], ctx);
}

function weekStart(type: number): number | undefined {
  // returns start day 0 = Sunday … 6 = Saturday
  if (type === 1 || type === 17) return 0;
  if (type === 2 || type === 11) return 1;
  if (type >= 12 && type <= 16) return type - 10;
  return undefined;
}

function isoWeek(serial: number): number {
  const [y, m, d] = serialToYmd(serial);
  const date = Date.UTC(y, m - 1, d);
  const day = (new Date(date).getUTCDay() + 6) % 7; // Monday = 0
  const thursday = date + (3 - day) * 86_400_000;
  const ty = new Date(thursday).getUTCFullYear();
  const jan4 = Date.UTC(ty, 0, 4);
  const jan4Day = (new Date(jan4).getUTCDay() + 6) % 7;
  const week1 = jan4 - jan4Day * 86_400_000;
  return Math.floor((thursday - week1) / (7 * 86_400_000)) + 1;
}

function lastOfFeb(y: number, m: number, d: number): boolean {
  return m === 2 && d === daysInMonth(y, 2);
}

function yearfrac(s0: number, e0: number, basis: number): Scalar {
  let s = Math.floor(s0);
  let e = Math.floor(e0);
  if (s > e) [s, e] = [e, s];
  const [y1, m1, dd1] = serialToYmd(s);
  const [y2, m2, dd2] = serialToYmd(e);
  let d1 = dd1;
  let d2 = dd2;
  switch (basis) {
    case 0: {
      if (d1 === 31 && d2 === 31) {
        d1 = 30;
        d2 = 30;
      } else if (d1 === 31) d1 = 30;
      else if (d1 === 30 && d2 === 31) d2 = 30;
      else if (lastOfFeb(y1, m1, dd1) && lastOfFeb(y2, m2, dd2)) {
        d1 = 30;
        d2 = 30;
      } else if (lastOfFeb(y1, m1, dd1)) d1 = 30;
      return ((y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)) / 360;
    }
    case 1: {
      if (s === e) return 0;
      const withinYear = y1 === y2 || (y2 === y1 + 1 && (m1 > m2 || (m1 === m2 && dd1 >= dd2)));
      if (withinYear) {
        let len = 365;
        if (y1 === y2 && isLeap(y1)) len = 366;
        else {
          for (let y = y1; y <= y2; y++) {
            if (!isLeap(y)) continue;
            const feb29 = ymdToSerial(y, 2, 29);
            if (feb29 >= s && feb29 <= e) len = 366;
          }
        }
        return (e - s) / len;
      }
      let total = 0;
      for (let y = y1; y <= y2; y++) total += isLeap(y) ? 366 : 365;
      return (e - s) / (total / (y2 - y1 + 1));
    }
    case 2: return (e - s) / 360;
    case 3: return (e - s) / 365;
    case 4: {
      if (d1 === 31) d1 = 30;
      if (d2 === 31) d2 = 30;
      return ((y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)) / 360;
    }
    default: return E_NUM;
  }
}

function nowSerial(withTime: boolean): number {
  const now = new Date();
  const day = ymdToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate());
  if (!withTime) return day;
  return day + (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds() + now.getMilliseconds() / 1000) / 86400;
}

export function dateFunctions(): FnTable {
  return {
    DATE: lift((a) => {
      const vals = [argNum(a, 0), argNum(a, 1), argNum(a, 2)];
      for (const v of vals) if (isErr(v)) return v;
      const [y0, m, d] = (vals as number[]).map(Math.trunc) as [number, number, number];
      if (y0 < 0 || y0 >= 10000) return E_NUM;
      return checkSerial(ymdToSerial(y0 < 1900 ? y0 + 1900 : y0, m, d));
    }),
    TIME: lift((a) => {
      const vals = [argNum(a, 0), argNum(a, 1), argNum(a, 2)];
      for (const v of vals) if (isErr(v)) return v;
      const [h, m, s] = (vals as number[]).map(Math.trunc) as [number, number, number];
      const total = h * 3600 + m * 60 + s;
      if (total < 0) return E_NUM;
      return (total % 86400) / 86400;
    }),
    TODAY: () => nowSerial(false),
    NOW: () => nowSerial(true),
    YEAR: d1((s) => serialToYmd(s)[0]),
    MONTH: d1((s) => serialToYmd(s)[1]),
    DAY: d1((s) => serialToYmd(s)[2]),
    HOUR: d1((s) => Math.floor(secondsOf(s) / 3600)),
    MINUTE: d1((s) => Math.floor(secondsOf(s) / 60) % 60),
    SECOND: d1((s) => secondsOf(s) % 60),
    WEEKDAY: d1((s, a) => {
      const t = argNum(a, 1, 1);
      if (isErr(t)) return t;
      const type = Math.trunc(t);
      const w = dow(s);
      if (type === 1) return w + 1;
      if (type === 2) return ((w + 6) % 7) + 1;
      if (type === 3) return (w + 6) % 7;
      const start = weekStart(type);
      if (start === undefined || type < 11) return E_NUM;
      return ((w - start + 7) % 7) + 1;
    }),
    WEEKNUM: d1((s, a) => {
      const t = argNum(a, 1, 1);
      if (isErr(t)) return t;
      const type = Math.trunc(t);
      if (type === 21) return isoWeek(s);
      const start = weekStart(type);
      if (start === undefined) return E_NUM;
      const [y] = serialToYmd(s);
      const jan1 = ymdToSerial(y, 1, 1);
      const offset = (dow(jan1) - start + 7) % 7;
      return Math.floor((Math.floor(s) - jan1 + offset) / 7) + 1;
    }),
    ISOWEEKNUM: d1((s) => isoWeek(s)),
    EDATE: d1((s, a) => {
      const n = argNum(a, 1);
      if (isErr(n)) return n;
      const [y, m, d] = serialToYmd(s);
      const tm = m + Math.trunc(n);
      const ty = y + Math.floor((tm - 1) / 12);
      const mm = ((((tm - 1) % 12) + 12) % 12) + 1;
      return checkSerial(ymdToSerial(ty, mm, Math.min(d, daysInMonth(ty, mm))));
    }),
    EOMONTH: d1((s, a) => {
      const n = argNum(a, 1);
      if (isErr(n)) return n;
      const [y, m] = serialToYmd(s);
      const tm = m + Math.trunc(n);
      const ty = y + Math.floor((tm - 1) / 12);
      const mm = ((((tm - 1) % 12) + 12) % 12) + 1;
      return checkSerial(ymdToSerial(ty, mm, daysInMonth(ty, mm)));
    }),
    DATEDIF: lift((a) => {
      const s0 = dateArg(a, 0);
      const e0 = dateArg(a, 1);
      const u = argStr(a, 2);
      if (isErr(s0)) return s0;
      if (isErr(e0)) return e0;
      if (isErr(u)) return u;
      const s = Math.floor(s0);
      const e = Math.floor(e0);
      if (s > e) return E_NUM;
      const [y1, m1, d1] = serialToYmd(s);
      const [y2, m2, d2] = serialToYmd(e);
      switch (u.toUpperCase()) {
        case 'Y': return y2 - y1 - (m2 < m1 || (m2 === m1 && d2 < d1) ? 1 : 0);
        case 'M': return (y2 - y1) * 12 + m2 - m1 - (d2 < d1 ? 1 : 0);
        case 'D': return e - s;
        case 'MD': {
          let md = d2 - d1;
          if (md < 0) {
            const pm = m2 === 1 ? 12 : m2 - 1;
            md += daysInMonth(m2 === 1 ? y2 - 1 : y2, pm);
          }
          return md;
        }
        case 'YM': return (m2 - m1 - (d2 < d1 ? 1 : 0) + 12) % 12;
        case 'YD': {
          let start = ymdToSerial(y2, m1, d1);
          if (start > e) start = ymdToSerial(y2 - 1, m1, d1);
          return e - start;
        }
        default: return E_NUM;
      }
    }),
    DAYS: lift((a) => {
      const e = dateArg(a, 0);
      const s = dateArg(a, 1);
      if (isErr(e)) return e;
      if (isErr(s)) return s;
      return Math.floor(e) - Math.floor(s);
    }),
    DAYS360: lift((a) => {
      const s = dateArg(a, 0);
      const e = dateArg(a, 1);
      if (isErr(s)) return s;
      if (isErr(e)) return e;
      const eu = a[2] === true || (typeof a[2] === 'number' && a[2] !== 0);
      const [y1, m1, dd1] = serialToYmd(s);
      const [y2, m2, dd2] = serialToYmd(e);
      let d1 = dd1;
      let d2 = dd2;
      if (eu) {
        if (d1 === 31) d1 = 30;
        if (d2 === 31) d2 = 30;
      } else {
        if (d1 === 31 || lastOfFeb(y1, m1, dd1)) d1 = 30;
        if (d2 === 31 && d1 >= 30) d2 = 30;
      }
      return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1);
    }),
    NETWORKDAYS: (args, ctx) => networkdays(args, ctx, false),
    'NETWORKDAYS.INTL': (args, ctx) => networkdays(args, ctx, true),
    WORKDAY: (args, ctx) => workday(args, ctx, false),
    'WORKDAY.INTL': (args, ctx) => workday(args, ctx, true),
    DATEVALUE: lift((a) => {
      const v = a[0] ?? null;
      if (isErr(v)) return v;
      if (typeof v !== 'string') return E_VALUE;
      const n = parseDateTime(v);
      return n === undefined ? E_VALUE : Math.floor(n);
    }),
    TIMEVALUE: lift((a) => {
      const v = a[0] ?? null;
      if (isErr(v)) return v;
      if (typeof v !== 'string') return E_VALUE;
      const n = parseDateTime(v);
      return n === undefined ? E_VALUE : n - Math.floor(n);
    }),
    YEARFRAC: lift((a) => {
      const s = dateArg(a, 0);
      const e = dateArg(a, 1);
      const b = argNum(a, 2, 0);
      if (isErr(s)) return s;
      if (isErr(e)) return e;
      if (isErr(b)) return b;
      return yearfrac(s, e, Math.trunc(b));
    }),
  };
}
