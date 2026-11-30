/**
 * `readXls(bytes)` — Excel 97-2003 workbook (.xls, BIFF8 in a compound file) → Workbook.
 * Sheets (name, visibility, active tab), shared strings (incl. CONTINUE splits), LABELSST / LABEL /
 * NUMBER / RK / MULRK / BOOLERR / BLANK / MULBLANK, cached FORMULA results (+ STRING), merges,
 * column widths, number formats (dates become Date values, 1904 mode) and bold/italic fonts.
 * Formula text is not decoded: formula cells hold their cached value. Encrypted files (FILEPASS)
 * throw EncryptedWorkbookError; BIFF5 and older throw UnsupportedFeatureError.
 */
import { readCfb } from '../cfb/index';
import { serialToDate } from '../core/date';
import { EncryptedWorkbookError, InvalidFileError, LimitExceededError, UnsupportedFeatureError } from '../core/errors';
import { MAX_COLS } from '../core/limits';
import type { CellValue } from '../core/types';
import { Workbook } from '../core/workbook';
import type { Worksheet } from '../core/worksheet';
import type { Font } from '../styles/model';
import { resolveLimits } from '../zip/limits';
import { MAX_LEGACY_CELLS, addSheet, biffError, fontOf, mapXfs, rkValue } from './common';
import type { BiffXf, LegacyReadOptions } from './common';

const BOF = 0x0809, EOF = 0x000a, CONTINUE = 0x003c;

function bad(why: string): never {
  throw new InvalidFileError(`Malformed .xls workbook: ${why}`);
}

function latin1(b: Uint8Array): string {
  let s = '';
  for (let i = 0; i < b.length; i += 0x2000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x2000) as unknown as number[]);
  return s;
}

/**
 * Cursor over a record's data plus its CONTINUE records. Character runs that cross a record boundary
 * restart with a fresh option byte (fHighByte) as BIFF8 requires; other fields continue seamlessly.
 */
class Segments {
  private i = 0;
  private p = 0;
  private cur: Uint8Array;
  private readonly segs: readonly Uint8Array[];
  private readonly dec: TextDecoder;

  constructor(segs: readonly Uint8Array[], dec: TextDecoder) {
    this.segs = segs;
    this.cur = segs[0] ?? new Uint8Array(0);
    this.dec = dec;
  }

  private advance(): void {
    const next = this.segs[++this.i];
    if (!next) bad('string data runs past its records');
    this.cur = next;
    this.p = 0;
  }

  u8(): number {
    while (this.p >= this.cur.length) this.advance();
    return this.cur[this.p++] as number;
  }

  u16(): number {
    return this.u8() | (this.u8() << 8);
  }

  u32(): number {
    return (this.u16() | (this.u16() << 16)) >>> 0;
  }

  skip(n: number): void {
    let left = n;
    while (left > 0) {
      if (this.p >= this.cur.length) this.advance();
      const k = Math.min(left, this.cur.length - this.p);
      this.p += k;
      left -= k;
    }
  }

  chars(cch: number, high: boolean): string {
    let out = '';
    let left = cch;
    let hi = high;
    while (left > 0) {
      if (this.p >= this.cur.length) {
        this.advance();
        hi = ((this.cur[this.p++] ?? 0) & 1) === 1;
        continue;
      }
      const per = hi ? 2 : 1;
      const n = Math.min(left, Math.floor((this.cur.length - this.p) / per));
      if (n === 0) {
        this.p = this.cur.length; // stray half character: skip it
        continue;
      }
      const raw = this.cur.subarray(this.p, this.p + n * per);
      out += hi ? this.dec.decode(raw) : latin1(raw);
      this.p += n * per;
      left -= n;
    }
    return out;
  }

  /** XLUnicodeString (cch u16, flags, chars) or, with `rich`, XLUnicodeRichExtendedString. */
  string(rich: boolean, cch = this.u16()): string {
    const flags = this.u8();
    const runs = rich && flags & 8 ? this.u16() : 0;
    const ext = rich && flags & 4 ? this.u32() : 0;
    const s = this.chars(cch, (flags & 1) === 1);
    if (runs) this.skip(runs * 4);
    if (ext) this.skip(ext);
    return s;
  }
}

export async function readXls(bytes: Uint8Array, options: LegacyReadOptions = {}): Promise<Workbook> {
  const streams = readCfb(bytes);
  let stream: Uint8Array | undefined;
  for (const [name, data] of streams) {
    const n = name.toLowerCase();
    if (n === 'encryptioninfo' || n === 'encryptedpackage') throw new EncryptedWorkbookError();
    if (n === 'workbook' || (n === 'book' && !stream)) stream = data;
  }
  if (!stream) throw new InvalidFileError('Not an Excel 97-2003 workbook (no Workbook stream in the compound file)');
  return parseBiff8(stream, options);
}

/** @internal BIFF8 workbook stream → Workbook. */
export function parseBiff8(b: Uint8Array, options: LegacyReadOptions = {}): Workbook {
  const limits = resolveLimits(options.limits);
  const view = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const dec = new TextDecoder('utf-16le');
  const mode = options.dateMode ?? 'utc';
  const cellDates = options.cellDates ?? true;
  const header = (p: number): [number, number] => {
    if (p + 4 > b.length) bad('truncated record header');
    const size = view.getUint16(p + 2, true);
    if (p + 4 + size > b.length) bad('record overruns the stream');
    return [view.getUint16(p, true), size];
  };
  /** Record data at p plus any CONTINUE records after it; returns the segments and the next record offset. */
  const gather = (p: number): [Uint8Array[], number] => {
    const [, size] = header(p);
    const segs = [b.subarray(p + 4, p + 4 + size)];
    let q = p + 4 + size;
    while (q + 4 <= b.length && view.getUint16(q, true) === CONTINUE) {
      const [, n] = header(q);
      segs.push(b.subarray(q + 4, q + 4 + n));
      q += 4 + n;
    }
    return [segs, q];
  };
  const checkBof = (p: number): number => {
    const [t, size] = header(p);
    if (t !== BOF || size < 4) bad('missing BOF record');
    const vers = view.getUint16(p + 4, true);
    if (vers !== 0x0600) throw new UnsupportedFeatureError('Only BIFF8 .xls files (Excel 97 and later) are supported');
    return view.getUint16(p + 6, true);
  };

  // ---- workbook globals
  if (checkBof(0) !== 0x0005) bad('first substream is not the workbook globals');
  let date1904 = false;
  let activeTab = 0;
  const sheets: { name: string; state: number; pos: number }[] = [];
  const sst: string[] = [];
  const fmts = new Map<number, string>();
  const fonts: (Font | undefined)[] = [];
  const xfs: BiffXf[] = [];
  for (let p = 0; p < b.length; ) {
    const [t, size] = header(p);
    const o = p + 4;
    if (t === EOF) break;
    if (t === 0x002f) throw new EncryptedWorkbookError(); // FILEPASS
    if (t === 0x0022 && size >= 2) date1904 = view.getUint16(o, true) === 1; // DATEMODE
    else if (t === 0x003d && size >= 12) activeTab = view.getUint16(o + 10, true); // WINDOW1
    else if (t === 0x0031 && size >= 8) fonts.push(fontOf(view.getUint16(o + 6, true) >= 700, (view.getUint16(o + 2, true) & 2) !== 0)); // FONT
    else if (t === 0x00e0 && size >= 4) { // XF
      const ifnt = view.getUint16(o, true);
      const font = fonts[ifnt < 4 ? ifnt : ifnt - 1];
      xfs.push({ fmt: view.getUint16(o + 2, true), ...(font ? { font } : {}) });
    } else if (t === 0x041e && size >= 5) { // FORMAT
      const s = new Segments([b.subarray(o + 2, o + size)], dec);
      fmts.set(view.getUint16(o, true), s.string(false));
    } else if (t === 0x0085 && size >= 8) { // BOUNDSHEET8
      const s = new Segments([b.subarray(o + 6, o + size)], dec);
      const cch = s.u8();
      const name = s.string(false, cch);
      if (b[o + 5] === 0) sheets.push({ name, state: (b[o + 4] as number) & 3, pos: view.getUint32(o, true) });
      else sheets.push({ name, state: -1, pos: 0 }); // chart / macro / VB module sheet: not modelled
    } else if (t === 0x00fc && size >= 8) { // SST (+ CONTINUE)
      const [segs, next] = gather(p);
      const unique = view.getUint32(o + 4, true);
      let bytes = 0;
      for (const sg of segs) bytes += sg.length;
      if (unique > bytes / 3 + 1) bad('shared string count exceeds the data');
      if (unique > limits.maxSharedStrings) throw new LimitExceededError('Too many shared strings');
      const s = new Segments(segs, dec);
      s.skip(8);
      for (let i = 0; i < unique; i++) sst.push(s.string(true));
      p = next;
      continue;
    }
    p = o + size;
  }

  const wb = new Workbook({ date1904, dateMode: mode });
  const { ids: styleIds, isDate } = mapXfs(wb, xfs, fmts);
  const num = (n: number, xf: number): CellValue | undefined =>
    Number.isFinite(n) ? (cellDates && isDate[xf] ? serialToDate(n, { date1904, mode }) : n) : undefined;

  let total = 0;
  let selected: Worksheet | undefined;
  for (const [index, sheet] of sheets.entries()) {
    if (sheet.state < 0) continue;
    const ws = addSheet(wb, sheet.name, sheet.state === 2 ? 'veryHidden' : sheet.state === 1 ? 'hidden' : 'visible');
    if (index === activeTab) selected = ws;
    if (sheet.pos <= 0 || sheet.pos >= b.length) continue;
    checkBof(sheet.pos);
    const put = (r: number, c: number, v: CellValue | undefined, xf: number): void => {
      const sid = styleIds[xf] ?? 0;
      if (v === undefined && sid === 0) return;
      if (c >= MAX_COLS) bad(`column ${c + 1} out of range`);
      if (++total > MAX_LEGACY_CELLS) throw new LimitExceededError(`More than ${MAX_LEGACY_CELLS} cells`);
      ws.setCellRaw(r + 1, c + 1, v, sid);
    };
    let pending: [number, number, number] | null = null; // FORMULA waiting for its STRING record
    let depth = 0;
    const first = header(sheet.pos);
    for (let p = sheet.pos + 4 + first[1]; p < b.length; ) {
      const [t, size] = header(p);
      const o = p + 4;
      if (t === BOF) depth++; // embedded chart substream
      else if (t === EOF) {
        if (depth === 0) break;
        depth--;
      }
      if (depth > 0 || t === EOF || size < 6) {
        p = o + size;
        continue;
      }
      const r = view.getUint16(o, true);
      const c = view.getUint16(o + 2, true);
      const xf = view.getUint16(o + 4, true);
      switch (t) {
        case 0x00fd: // LABELSST
          if (size >= 10) {
            const s = sst[view.getUint32(o + 6, true)];
            if (s === undefined) bad('shared string index out of range');
            put(r, c, s, xf);
          }
          break;
        case 0x0203: if (size >= 14) put(r, c, num(view.getFloat64(o + 6, true), xf), xf); break; // NUMBER
        case 0x027e: if (size >= 10) put(r, c, num(rkValue(view.getUint32(o + 6, true)), xf), xf); break; // RK
        case 0x00bd: // MULRK
          for (let k = 0, q = o + 4; q + 6 <= o + size - 2; k++, q += 6) {
            const x = view.getUint16(q, true);
            put(r, c + k, num(rkValue(view.getUint32(q + 2, true)), x), x);
          }
          break;
        case 0x00be: // MULBLANK
          for (let k = 0, q = o + 4; q + 2 <= o + size - 2; k++, q += 2) put(r, c + k, undefined, view.getUint16(q, true));
          break;
        case 0x0201: put(r, c, undefined, xf); break; // BLANK
        case 0x0205: // BOOLERR
          if (size >= 8) put(r, c, b[o + 7] ? biffError(b[o + 6] as number) : b[o + 6] !== 0, xf);
          break;
        case 0x0204: case 0x00d6: { // LABEL, RSTRING
          const [segs, next] = gather(p);
          const s = new Segments(segs, dec);
          s.skip(6);
          put(r, c, s.string(false), xf);
          p = next;
          continue;
        }
        case 0x0006: { // FORMULA: cached result
          if (size < 20) break;
          pending = null;
          if (view.getUint16(o + 12, true) !== 0xffff) put(r, c, num(view.getFloat64(o + 6, true), xf), xf);
          else {
            const kind = b[o + 6];
            if (kind === 0) pending = [r, c, xf];
            else if (kind === 1) put(r, c, b[o + 8] !== 0, xf);
            else if (kind === 2) put(r, c, biffError(b[o + 8] as number), xf);
            else put(r, c, '', xf);
          }
          break;
        }
        case 0x0207: { // STRING (result of the preceding FORMULA)
          const [segs, next] = gather(p);
          if (pending) put(pending[0], pending[1], new Segments(segs, dec).string(false), pending[2]);
          pending = null;
          p = next;
          continue;
        }
        case 0x00e5: { // MERGECELLS
          const n = r; // cmcs
          for (let k = 0, q = o + 2; k < n && q + 8 <= o + size; k++, q += 8) {
            const r1 = view.getUint16(q, true), r2 = view.getUint16(q + 2, true), c1 = view.getUint16(q + 4, true), c2 = view.getUint16(q + 6, true);
            if (r1 <= r2 && c1 <= c2 && (r1 !== r2 || c1 !== c2)) {
              try {
                ws.mergeCells(r1 + 1, c1 + 1, r2 + 1, c2 + 1);
              } catch {
                // overlapping merge in the file: ignored
              }
            }
          }
          break;
        }
        case 0x007d: // COLINFO
          if (size >= 10) {
            const width = view.getUint16(o + 4, true) / 256;
            const hidden = (view.getUint16(o + 8, true) & 1) === 1;
            for (let col = r; col <= Math.min(c, 255); col++) {
              const column = ws.getColumn(col + 1);
              if (width > 0) column.width = Math.min(255, width);
              if (hidden) column.hidden = true;
            }
          }
          break;
      }
      p = o + size;
    }
  }
  if (selected) wb.activeSheet = wb.worksheets.indexOf(selected);
  return wb;
}
