/**
 * CSV (`excel-forge/csv`): RFC 4180 parsing and writing, plus worksheet ⇄ CSV helpers.
 * Linear-time state machine (no regex on input). Handles quotes, escaped quotes, CR/LF/CRLF,
 * newlines inside quoted fields and a UTF-8 BOM.
 */
import type { CellValue } from '../core/types';
import { valueToText } from '../core/types';
import type { Workbook } from '../core/workbook';
import type { Worksheet } from '../core/worksheet';

export interface CsvParseOptions {
  /** Field separator. Default: auto-detect from the first line (`,` `;` tab `|`). */
  readonly delimiter?: string;
  /** Convert numeric text to numbers and TRUE/FALSE to booleans. Default false. */
  readonly inferTypes?: boolean;
  /** Maximum number of characters accepted (default 256 MB). */
  readonly maxLength?: number;
}

export interface CsvWriteOptions {
  readonly delimiter?: string;
  /** Line ending (default CRLF, per RFC 4180). */
  readonly eol?: '\r\n' | '\n';
  /** Prefix a UTF-8 BOM so Excel opens non-ASCII text correctly (default false). */
  readonly bom?: boolean;
  /**
   * Neutralise spreadsheet formula injection: fields starting with = + - @ tab or CR get a leading
   * apostrophe (OWASP "CSV injection"). Default false (exact data).
   */
  readonly escapeFormulas?: boolean;
}

function detectDelimiter(text: string): string {
  const end = text.indexOf('\n');
  const line = end < 0 ? text : text.slice(0, end);
  let best = ',';
  let bestCount = 0;
  for (const d of [',', ';', '\t', '|']) {
    let n = 0;
    let quoted = false;
    for (let i = 0; i < line.length; i++) {
      const c = line[i];
      if (c === '"') quoted = !quoted;
      else if (!quoted && c === d) n++;
    }
    if (n > bestCount) {
      best = d;
      bestCount = n;
    }
  }
  return best;
}

const NUMBER = /^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/;

function infer(field: string): string | number | boolean {
  if (field === 'TRUE' || field === 'true') return true;
  if (field === 'FALSE' || field === 'false') return false;
  // Keep values with leading zeros ("007") and very long digit strings (IDs) as text.
  if (field.length <= 20 && NUMBER.test(field) && !/^[+-]?0\d/.test(field)) {
    const n = Number(field);
    if (Number.isFinite(n)) return n;
  }
  return field;
}

/** Parse CSV text into rows of fields. */
export function parseCsv(text: string, options: CsvParseOptions = {}): (string | number | boolean)[][] {
  if (text.length > (options.maxLength ?? 256 * 1024 * 1024)) throw new RangeError('CSV text exceeds maxLength');
  const src = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  const d = options.delimiter ?? detectDelimiter(src);
  const rows: (string | number | boolean)[][] = [];
  let row: (string | number | boolean)[] = [];
  let field = '';
  let quoted = false;
  let wasQuoted = false;
  const push = (): void => {
    row.push(options.inferTypes && !wasQuoted ? infer(field) : field);
    field = '';
    wasQuoted = false;
  };
  let i = 0;
  const n = src.length;
  while (i < n) {
    const c = src[i] as string;
    if (quoted) {
      if (c === '"') {
        if (src[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        quoted = false;
        i++;
        continue;
      }
      // Copy a run of ordinary characters at once.
      const next = src.indexOf('"', i);
      const end = next < 0 ? n : next;
      field += src.slice(i, end);
      i = end;
      continue;
    }
    if (c === '"' && field === '') {
      quoted = true;
      wasQuoted = true;
      i++;
    } else if (c === d || (d.length > 1 && src.startsWith(d, i))) {
      push();
      i += d.length;
    } else if (c === '\r' || c === '\n') {
      push();
      rows.push(row);
      row = [];
      i += c === '\r' && src[i + 1] === '\n' ? 2 : 1;
    } else {
      field += c;
      i++;
    }
  }
  if (field !== '' || wasQuoted || row.length > 0) {
    push();
    rows.push(row);
  }
  return rows;
}

function csvText(v: CellValue | undefined): string {
  if (v instanceof Date) {
    const iso = v.toISOString();
    return iso.endsWith('T00:00:00.000Z') ? iso.slice(0, 10) : iso.replace('.000Z', 'Z');
  }
  return valueToText(v);
}

/** Serialize rows to CSV text. Dates become ISO 8601; formulas their cached result. */
export function toCsv(rows: readonly (readonly (CellValue | undefined)[])[], options: CsvWriteOptions = {}): string {
  const d = options.delimiter ?? ',';
  const eol = options.eol ?? '\r\n';
  const lines: string[] = [];
  for (const row of rows) {
    const fields: string[] = [];
    for (const v of row) {
      let s = csvText(v);
      if (options.escapeFormulas && /^[=+\-@\t\r]/.test(s)) s = `'${s}`;
      fields.push(s.includes(d) || s.includes('"') || s.includes('\n') || s.includes('\r') ? `"${s.replace(/"/g, '""')}"` : s);
    }
    lines.push(fields.join(d));
  }
  return (options.bom ? '﻿' : '') + lines.join(eol) + (lines.length ? eol : '');
}

/** Add a worksheet filled from CSV text (types inferred by default). */
export function addWorksheetFromCsv(workbook: Workbook, name: string, text: string, options: CsvParseOptions = {}): Worksheet {
  const ws = workbook.addWorksheet(name);
  for (const row of parseCsv(text, { inferTypes: true, ...options })) ws.addRow(row);
  return ws;
}

/** CSV text of a worksheet's used range (values only). */
export function worksheetToCsv(sheet: Worksheet, options: CsvWriteOptions = {}): string {
  const dim = sheet.dimensions;
  if (!dim) return '';
  const rows: (CellValue | undefined)[][] = [];
  for (let r = dim.top; r <= dim.bottom; r++) {
    const row: (CellValue | undefined)[] = [];
    for (let c = dim.left; c <= dim.right; c++) row.push(sheet.getValueAt(r, c));
    rows.push(row);
  }
  return toCsv(rows, options);
}
