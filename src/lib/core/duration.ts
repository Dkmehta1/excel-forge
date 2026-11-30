/**
 * Durations (elapsed time). Excel stores them as a fraction of days with an elapsed-time format
 * such as `[h]:mm:ss` (hours keep counting past 24).
 *
 *   setDuration(ws.getCell('B2'), 90 * 60_000);        // 1:30:00
 *   getDuration(ws.getCell('B2'));                     // 5_400_000 (ms)
 */
import type { Cell } from './cell';
import { dateToSerial } from './date';
import { isFormula } from './types';

const DAY_MS = 86_400_000;

export function durationToSerial(ms: number): number {
  return ms / DAY_MS;
}

export function serialToDuration(serial: number): number {
  return Math.round(serial * DAY_MS);
}

/** Store a duration (milliseconds) in a cell with an elapsed-time format (default `[h]:mm:ss`). */
export function setDuration(cell: Cell, ms: number, format = '[h]:mm:ss'): void {
  cell.value = durationToSerial(ms);
  cell.style = { ...cell.style, numFmt: format };
}

/**
 * A cell's duration in milliseconds: numbers are read as days, and dates read from files with an
 * elapsed-time format (which readers turn into Date) are converted back. Undefined otherwise.
 */
export function getDuration(cell: Cell): number | undefined {
  let v: unknown = cell.value;
  if (isFormula(v)) v = v.result;
  if (typeof v === 'number') return serialToDuration(v);
  if (v instanceof Date) {
    const wb = cell.worksheet.workbook;
    return serialToDuration(dateToSerial(v, { date1904: wb.date1904, mode: wb.dateMode }));
  }
  return undefined;
}
