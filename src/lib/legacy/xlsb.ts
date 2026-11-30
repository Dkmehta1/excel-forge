/**
 * `readXlsb(bytes)` — Excel binary workbook (.xlsb, MS-XLSB) → Workbook.
 * Sheets (name, visibility, active tab), cell values incl. cached formula results, shared strings,
 * merges, column widths, number formats (dates become Date values) and bold/italic fonts.
 * Formula text is not decoded: formula cells hold their cached value.
 */
import { serialToDate } from '../core/date';
import { InvalidFileError, LimitExceededError } from '../core/errors';
import { MAX_COLS, MAX_ROWS } from '../core/limits';
import type { CellValue } from '../core/types';
import { Workbook } from '../core/workbook';
import type { Worksheet } from '../core/worksheet';
import { relsPathFor, resolveTarget } from '../opc/relationships';
import { utf8Decode } from '../platform/bytes';
import { END, OPEN, XmlTokenizer } from '../xml/tokenizer';
import { resolveLimits } from '../zip/limits';
import type { ReaderLimits } from '../zip/limits';
import { openZip } from '../zip/reader';
import type { ZipArchive } from '../zip/reader';
import { MAX_LEGACY_CELLS, addSheet, biffError, fontOf, mapXfs, rkValue } from './common';
import type { BiffXf, LegacyReadOptions } from './common';

type RecordFn = (type: number, view: DataView, start: number, end: number) => void;

function bad(why: string): never {
  throw new InvalidFileError(`Malformed XLSB part: ${why}`);
}

/** Walk the variable-length records of a .bin part (7-bit varint type ≤ 2 bytes, size ≤ 4 bytes). */
function records(b: Uint8Array, fn: RecordFn): void {
  const view = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const n = b.length;
  let p = 0;
  while (p < n) {
    let t = b[p++] as number;
    if (t & 0x80) {
      if (p >= n) bad('truncated record type');
      t = (t & 0x7f) | (((b[p++] as number) & 0x7f) << 7);
    }
    let size = 0;
    for (let i = 0; ; i++) {
      if (p >= n || i > 3) bad('truncated record size');
      const x = b[p++] as number;
      size |= (x & 0x7f) << (7 * i);
      if (!(x & 0x80)) break;
    }
    if (p + size > n) bad('record overruns the part');
    fn(t, view, p, p + size);
    p += size;
  }
}

const utf16 = (): TextDecoder => new TextDecoder('utf-16le');

/** XLWideString at `o` (u32 count + UTF-16LE). Returns [text, next offset]; null count (0xFFFFFFFF) → ''. */
function wstr(v: DataView, o: number, end: number, dec: TextDecoder): [string, number] {
  if (o + 4 > end) bad('string header');
  const cch = v.getUint32(o, true);
  if (cch === 0xffffffff) return ['', o + 4];
  if (o + 4 + cch * 2 > end) bad('string overruns its record');
  return [dec.decode(new Uint8Array(v.buffer, v.byteOffset + o + 4, cch * 2)), o + 4 + cch * 2];
}

async function readRels(zip: ZipArchive, part: string, limits: ReaderLimits): Promise<Map<string, { type: string; target: string }>> {
  const out = new Map<string, { type: string; target: string }>();
  const path = relsPathFor(part);
  if (!zip.has(path)) return out;
  const tok = new XmlTokenizer(utf8Decode(await zip.read(path)), limits);
  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN || tok.name !== 'Relationship') continue;
    const { Id: id, Type: type, Target: target, TargetMode: mode } = tok.attrs;
    if (id && type && target && mode !== 'External') out.set(id, { type, target: resolveTarget(part, target) });
  }
  return out;
}

export async function readXlsb(bytes: Uint8Array, options: LegacyReadOptions = {}): Promise<Workbook> {
  const limits = resolveLimits(options.limits);
  return readXlsbZip(await openZip(bytes, limits), limits, options);
}

/** @internal Shared with `readSpreadsheet` (the ZIP is already open). */
export async function readXlsbZip(zip: ZipArchive, limits: ReaderLimits, options: LegacyReadOptions): Promise<Workbook> {
  const root = await readRels(zip, '', limits);
  const wbPath = [...root.values()].find((r) => r.type.endsWith('/officeDocument') && r.target.endsWith('.bin'))?.target ?? 'xl/workbook.bin';
  if (!zip.has(wbPath)) throw new InvalidFileError('Not an XLSB workbook (xl/workbook.bin missing)');
  const rels = await readRels(zip, wbPath, limits);
  const dec = utf16();
  const mode = options.dateMode ?? 'utc';
  const cellDates = options.cellDates ?? true;

  let date1904 = false;
  let activeTab = 0;
  const sheets: { name: string; state: number; rel: string }[] = [];
  records(await zip.read(wbPath), (t, v, o, end) => {
    if (t === 0x99 && end - o >= 4) date1904 = (v.getUint32(o, true) & 1) === 1; // BrtWbProp
    else if (t === 0x9e && end - o >= 28) activeTab = v.getUint32(o + 24, true); // BrtBookView
    else if (t === 0x9c) { // BrtBundleSh
      if (end - o < 12) bad('sheet record');
      const state = v.getUint32(o, true);
      const [rel, p] = wstr(v, o + 8, end, dec);
      const [name] = wstr(v, p, end, dec);
      sheets.push({ name, state, rel });
    }
  });

  const wb = new Workbook({ date1904, dateMode: mode });
  const byType = (suffix: string, fallback: string): string => [...rels.values()].find((r) => r.type.endsWith(suffix))?.target ?? fallback;

  // Shared strings
  const sst: string[] = [];
  const sstPath = byType('/sharedStrings', 'xl/sharedStrings.bin');
  if (zip.has(sstPath)) {
    records(await zip.read(sstPath), (t, v, o, end) => {
      if (t !== 0x13) return; // BrtSSTItem: flags byte + XLWideString (+ runs / phonetics, ignored)
      if (sst.length >= limits.maxSharedStrings) throw new LimitExceededError('Too many shared strings');
      sst.push(wstr(v, o + 1, end, dec)[0]);
    });
  }

  // Styles: number formats, fonts (bold/italic), cell XFs
  const fmts = new Map<number, string>();
  const fonts: ReturnType<typeof fontOf>[] = [];
  const xfs: BiffXf[] = [];
  const stylesPath = byType('/styles', 'xl/styles.bin');
  if (zip.has(stylesPath)) {
    let inCellXfs = false;
    records(await zip.read(stylesPath), (t, v, o, end) => {
      if (t === 0x2c && end - o >= 6) fmts.set(v.getUint16(o, true), wstr(v, o + 2, end, dec)[0]); // BrtFmt
      else if (t === 0x2b && end - o >= 6) fonts.push(fontOf(v.getUint16(o + 4, true) >= 700, (v.getUint16(o + 2, true) & 2) !== 0)); // BrtFont
      else if (t === 0x269) inCellXfs = true; // BrtBeginCellXFs
      else if (t === 0x26a) inCellXfs = false;
      else if (t === 0x2f && inCellXfs && end - o >= 6) { // BrtXF
        const font = fonts[v.getUint16(o + 4, true)];
        xfs.push({ fmt: v.getUint16(o + 2, true), ...(font ? { font } : {}) });
      }
    });
  }
  const { ids: styleIds, isDate } = mapXfs(wb, xfs, fmts);

  let total = 0;
  let selected: Worksheet | undefined;
  for (const [i, s] of sheets.entries()) {
    const target = rels.get(s.rel);
    if (!target || !target.type.endsWith('/worksheet')) continue; // chart / macro / dialog sheets
    const ws = addSheet(wb, s.name, s.state === 2 ? 'veryHidden' : s.state === 1 ? 'hidden' : 'visible');
    if (i === activeTab) selected = ws;
    if (!zip.has(target.target)) continue;
    let row = 0;
    let lastCol = -1;
    records(await zip.read(target.target), (t, v, o, end) => {
      if (t === 0x00) { // BrtRowHdr
        if (end - o < 4) bad('row header');
        row = v.getUint32(o, true);
        if (row >= MAX_ROWS) bad(`row ${row + 1} out of range`);
        lastCol = -1;
        return;
      }
      if (t === 0x3c && end - o >= 18) { // BrtColInfo
        const first = v.getUint32(o, true);
        const last = Math.min(v.getUint32(o + 4, true), MAX_COLS - 1);
        const width = v.getUint32(o + 8, true) / 256;
        const hidden = (v.getUint16(o + 16, true) & 1) === 1;
        if (last - first < 1024) {
          for (let c = first; c <= last; c++) {
            const col = ws.getColumn(c + 1);
            if (width > 0 && width <= 255) col.width = width;
            if (hidden) col.hidden = true;
          }
        }
        return;
      }
      if (t === 0xb0 && end - o >= 16) { // BrtMergeCell
        const r1 = v.getUint32(o, true), r2 = v.getUint32(o + 4, true), c1 = v.getUint32(o + 8, true), c2 = v.getUint32(o + 12, true);
        if (r2 < MAX_ROWS && c2 < MAX_COLS && r1 <= r2 && c1 <= c2 && (r1 !== r2 || c1 !== c2)) {
          try {
            ws.mergeCells(r1 + 1, c1 + 1, r2 + 1, c2 + 1);
          } catch {
            // overlapping merge in the file: ignored
          }
        }
        return;
      }
      const short = t >= 0x0c && t <= 0x12; // BrtShort*: no column, next cell of the row
      if (!(t <= 0x0b || short || t === 0x3e)) return;
      let p = o;
      let col: number;
      if (short) col = lastCol + 1;
      else {
        if (end - p < 4) bad('cell');
        col = v.getUint32(p, true);
        p += 4;
      }
      if (end - p < 4) bad('cell');
      const xf = v.getUint32(p, true) & 0xffffff;
      p += 4;
      if (col >= MAX_COLS) bad(`column ${col + 1} out of range`);
      lastCol = col;
      const need = (n: number): void => {
        if (end - p < n) bad('cell value');
      };
      let value: CellValue | undefined;
      let num: number | undefined;
      switch (short ? t - 0x0b : t) {
        case 0x01: break; // blank
        case 0x02: need(4); num = rkValue(v.getUint32(p, true)); break;
        case 0x03: case 0x0b: need(1); value = biffError(v.getUint8(p)); break;
        case 0x04: case 0x0a: need(1); value = v.getUint8(p) !== 0; break;
        case 0x05: case 0x09: need(8); num = v.getFloat64(p, true); break;
        case 0x06: case 0x08: value = wstr(v, p, end, dec)[0]; break;
        case 0x07: {
          need(4);
          const s = sst[v.getUint32(p, true)];
          if (s === undefined) bad('shared string index out of range');
          value = s;
          break;
        }
        case 0x3e: need(1); value = wstr(v, p + 1, end, dec)[0]; break; // BrtCellRString
      }
      if (num !== undefined) value = Number.isFinite(num) ? (cellDates && isDate[xf] ? serialToDate(num, { date1904, mode }) : num) : undefined;
      const sid = styleIds[xf] ?? 0;
      if (value === undefined && sid === 0) return;
      if (++total > MAX_LEGACY_CELLS) throw new LimitExceededError(`More than ${MAX_LEGACY_CELLS} cells`);
      ws.setCellRaw(row + 1, col + 1, value, sid);
    });
  }
  if (selected) wb.activeSheet = wb.worksheets.indexOf(selected);
  return wb;
}
