/**
 * Excel serial dates.
 * - 1900 system: serial 1 = 1900-01-01, serial 60 = the fictitious 1900-02-29 (Lotus bug),
 *   from 1900-03-01 onwards serial = days since 1899-12-30.
 * - 1904 system: serial 0 = 1904-01-01.
 * `mode: 'utc'` (default) uses a Date's UTC components; `'local'` its local components.
 */
import { InvalidValueError } from './errors';

export type DateMode = 'utc' | 'local';

export interface DateOptions {
  readonly date1904?: boolean;
  readonly mode?: DateMode;
}

const DAY_MS = 86_400_000;
const EPOCH_1900 = Date.UTC(1899, 11, 30);
const EPOCH_1904 = Date.UTC(1904, 0, 1);

function utcMillis(date: Date, mode: DateMode): number {
  if (mode === 'utc') return date.getTime();
  return Date.UTC(
    date.getFullYear(), date.getMonth(), date.getDate(),
    date.getHours(), date.getMinutes(), date.getSeconds(), date.getMilliseconds(),
  );
}

export function dateToSerial(date: Date, options: DateOptions = {}): number {
  const t = date.getTime();
  if (Number.isNaN(t)) throw new InvalidValueError('Invalid Date cannot be written to a cell');
  const ms = utcMillis(date, options.mode ?? 'utc');
  let serial: number;
  if (options.date1904) {
    serial = (ms - EPOCH_1904) / DAY_MS;
  } else {
    serial = (ms - EPOCH_1900) / DAY_MS;
    if (serial < 61) serial -= 1; // before 1900-03-01: account for the fictitious 29 Feb 1900
  }
  if (serial < 0) {
    throw new InvalidValueError(`Date ${date.toISOString()} is before the workbook's date epoch`);
  }
  // Round to the nearest millisecond to avoid float noise.
  return Math.round(serial * DAY_MS) / DAY_MS;
}

export function serialToDate(serial: number, options: DateOptions = {}): Date {
  if (!Number.isFinite(serial)) throw new InvalidValueError(`Invalid date serial ${serial}`);
  let ms: number;
  if (options.date1904) ms = EPOCH_1904 + Math.round(serial * DAY_MS);
  else {
    // Serials below 60 are shifted by one day; 60 (fictitious 29 Feb) collapses onto 28 Feb.
    const adjusted = serial < 60 ? serial + 1 : serial;
    ms = EPOCH_1900 + Math.round(adjusted * DAY_MS);
  }
  if ((options.mode ?? 'utc') === 'utc') return new Date(ms);
  const d = new Date(ms);
  return new Date(
    d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(),
    d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds(), d.getUTCMilliseconds(),
  );
}

/** Time-of-day or duration as a day fraction: timeToSerial(36, 30) = 1.5208… ([h]:mm). */
export function timeToSerial(hours: number, minutes = 0, seconds = 0, milliseconds = 0): number {
  return (((hours * 60 + minutes) * 60 + seconds) * 1000 + milliseconds) / DAY_MS;
}
