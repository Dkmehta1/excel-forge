/** A1 addresses and ranges. Hand-written linear parsers (no regex on user input). */
import { InvalidAddressError } from './errors';
import { MAX_COLS, MAX_ROWS } from './limits';

export interface CellRef {
  /** 1-based row number. */
  readonly row: number;
  /** 1-based column number. */
  readonly col: number;
}

export interface RangeRef {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** 1 → "A", 26 → "Z", 27 → "AA", 16384 → "XFD". */
export function columnToLetters(col: number): string {
  if (!Number.isInteger(col) || col < 1 || col > MAX_COLS) throw new InvalidAddressError(String(col));
  let s = '';
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = (n - 1 - r) / 26;
  }
  return s;
}

/** "A" → 1, "XFD" → 16384 (case-insensitive). */
export function lettersToColumn(letters: string): number {
  if (letters.length === 0 || letters.length > 3) throw new InvalidAddressError(letters);
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    let c = letters.charCodeAt(i);
    if (c >= 97 && c <= 122) c -= 32;
    if (c < 65 || c > 90) throw new InvalidAddressError(letters);
    n = n * 26 + (c - 64);
  }
  if (n > MAX_COLS) throw new InvalidAddressError(letters);
  return n;
}

/** Scan `[$]LETTERS[$]DIGITS` from `start`; returns end index or -1. Parts may be absent. */
function scanRef(s: string, start: number): { col: number; row: number; end: number } {
  let i = start;
  const isLetter = (c: number): boolean => (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
  if (s.charCodeAt(i) === 36 && isLetter(s.charCodeAt(i + 1))) i++; // "$A"
  let col = 0;
  let letters = 0;
  while (i < s.length) {
    let c = s.charCodeAt(i);
    if (!isLetter(c)) break;
    if (c >= 97) c -= 32;
    col = col * 26 + (c - 64);
    letters++;
    i++;
  }
  if (s.charCodeAt(i) === 36) i++; // "$1"
  let row = 0;
  let digits = 0;
  while (i < s.length) {
    const c = s.charCodeAt(i);
    if (c < 48 || c > 57) break;
    row = row * 10 + (c - 48);
    digits++;
    i++;
  }
  if (letters > 3 || digits > 7) return { col: -1, row: -1, end: -1 };
  return { col: letters ? col : 0, row: digits ? row : 0, end: i };
}

/** "B3" or "$B$3" → { row: 3, col: 2 }. */
export function parseAddress(address: string): CellRef {
  const r = scanRef(address, 0);
  if (r.end !== address.length || r.col < 1 || r.row < 1 || r.col > MAX_COLS || r.row > MAX_ROWS) {
    throw new InvalidAddressError(address);
  }
  return { row: r.row, col: r.col };
}

/**
 * Column of a plain cell reference such as "AB12", without allocating. Falls back to
 * `parseAddress` (which throws `InvalidAddressError`) for anything unusual.
 */
export function refColumn(ref: string): number {
  const n = ref.length;
  let col = 0;
  let i = 0;
  for (; i < n && i < 4; i++) {
    const c = ref.charCodeAt(i);
    if (c >= 65 && c <= 90) col = col * 26 + c - 64;
    else break;
  }
  let digits = 0;
  let row = 0;
  for (; i < n; i++, digits++) {
    const c = ref.charCodeAt(i);
    if (c < 48 || c > 57) return parseAddress(ref).col;
    row = row * 10 + c - 48;
  }
  if (col < 1 || col > MAX_COLS || digits === 0 || row < 1 || row > MAX_ROWS) return parseAddress(ref).col;
  return col;
}

export function formatAddress(row: number, col: number, absolute = false): string {
  if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS) throw new InvalidAddressError(`R${row}C${col}`);
  return absolute ? `$${columnToLetters(col)}$${row}` : `${columnToLetters(col)}${row}`;
}

/** "A1:C3", "A1", "A:C" (whole columns), "2:5" (whole rows). Normalises reversed corners. */
export function parseRange(range: string): RangeRef {
  const colon = range.indexOf(':');
  const a = colon < 0 ? range : range.slice(0, colon);
  const b = colon < 0 ? range : range.slice(colon + 1);
  const ra = scanRef(a, 0);
  const rb = scanRef(b, 0);
  if (ra.end !== a.length || rb.end !== b.length || a.length === 0 || b.length === 0) {
    throw new InvalidAddressError(range);
  }
  let top: number, bottom: number, left: number, right: number;
  if (ra.col && ra.row && rb.col && rb.row) {
    top = ra.row; bottom = rb.row; left = ra.col; right = rb.col;
  } else if (colon >= 0 && ra.col && rb.col && !ra.row && !rb.row) {
    top = 1; bottom = MAX_ROWS; left = ra.col; right = rb.col;
  } else if (colon >= 0 && ra.row && rb.row && !ra.col && !rb.col) {
    top = ra.row; bottom = rb.row; left = 1; right = MAX_COLS;
  } else throw new InvalidAddressError(range);
  if (top > bottom) [top, bottom] = [bottom, top];
  if (left > right) [left, right] = [right, left];
  if (top < 1 || left < 1 || bottom > MAX_ROWS || right > MAX_COLS) throw new InvalidAddressError(range);
  return { top, left, bottom, right };
}

export function formatRange(r: RangeRef, absolute = false): string {
  const a = formatAddress(r.top, r.left, absolute);
  if (r.top === r.bottom && r.left === r.right) return a;
  return `${a}:${formatAddress(r.bottom, r.right, absolute)}`;
}

export function rangesOverlap(a: RangeRef, b: RangeRef): boolean {
  return a.left <= b.right && b.left <= a.right && a.top <= b.bottom && b.top <= a.bottom;
}

export function rangeContains(r: RangeRef, row: number, col: number): boolean {
  return row >= r.top && row <= r.bottom && col >= r.left && col <= r.right;
}

/** Quote a sheet name for formulas / defined names when needed: My Sheet → 'My Sheet'. */
export function quoteSheetName(name: string): string {
  if (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !looksLikeCellRef(name)) return name;
  return `'${name.replace(/'/g, "''")}'`;
}

/** True for strings that Excel would read as an A1 or R1C1 reference ("A1", "R1C1", "R", "C"). */
export function looksLikeCellRef(s: string): boolean {
  const r = scanRef(s, 0);
  if (r.end === s.length && r.col >= 1 && r.row >= 1 && r.col <= MAX_COLS && r.row <= MAX_ROWS) return true;
  return /^[RrCc]$/.test(s) || /^[Rr][0-9]*[Cc][0-9]*$/.test(s);
}

/** Absolute, sheet-qualified range: 'My Sheet'!$A$1:$B$2. */
export function qualifiedRange(sheetName: string, r: RangeRef): string {
  return `${quoteSheetName(sheetName)}!${formatRange(r, true)}`;
}
