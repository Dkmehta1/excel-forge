/**
 * Streaming (`excel-forge/streaming`) — constant-memory export and import of very large sheets.
 *
 * Writer: rows are serialized and deflated as they arrive and written to your sink as a ZIP stream
 * (entries with data descriptors), so memory does not grow with the row count. Strings are written
 * inline by default (no shared-strings table to keep in memory).
 *
 * Reader: `streamRows()` inflates one sheet incrementally and yields rows as they are parsed; the
 * sheet XML is never held as one string.
 */
import { refColumn } from '../core/address';
import { serialToDate } from '../core/date';
import type { DateMode } from '../core/date';
import { InvalidFileError, InvalidValueError, UnsupportedFeatureError } from '../core/errors';
import type { CellError, ErrorCode } from '../core/types';
import { RelType, isRelType, relsPathFor, resolveTarget } from '../opc/relationships';
import { hasCompressionStreams } from '../platform/compression';
import { toBytes } from '../platform/bytes';
import type { BinaryInput } from '../platform/bytes';
import { inlineStringText, scanSheetData } from '../reader/sheet-data-fast';
import { decodeBatches, lastRowStart, readPlainSharedStrings, sheetDataStart } from '../reader/xml-stream';
import { StringTable, StyleRegistry, checkSheetName, packageParts, rowXml, sheetHead, sheetTail } from '../rows/serialize';
import type { CellContext, RowValue, SheetLayout } from '../rows/serialize';
import { BUILTIN_NUMFMTS, isBuiltinDateId, isDateFormat } from '../styles/builtin-numfmts';
import { decodeXstring } from '../xml/escape';
import { END, OPEN, XmlTokenizer } from '../xml/tokenizer';
import { crc32 } from '../zip/crc32';
import { resolveLimits } from '../zip/limits';
import type { ReaderLimits } from '../zip/limits';
import { openZip } from '../zip/reader';
import type { ZipArchive } from '../zip/reader';
import type { SheetState } from '../core/worksheet';

export type { SheetState };

export type { RowValue, SheetLayout } from '../rows/serialize';

export type ByteSink = WritableStream<Uint8Array> | ((chunk: Uint8Array) => void | Promise<void>);

export interface StreamingWriterOptions {
  /** Where the .xlsx bytes go. Without a sink, `finalize()` returns the whole file. */
  readonly sink?: ByteSink;
  readonly compression?: 'deflate' | 'store';
  /** Use a shared-strings table (smaller files, memory grows with unique strings). Default false. */
  readonly sharedStrings?: boolean;
  readonly dateFormat?: string;
  readonly date1904?: boolean;
  readonly dateMode?: DateMode;
}

export interface StreamingSheet {
  readonly name: string;
  /** Append a row (index 0 = column A). Await it to respect the sink's backpressure. */
  addRow(values: readonly RowValue[]): Promise<void>;
  /** Finish this sheet (done automatically by the next addWorksheet / finalize). */
  commit(): Promise<void>;
}

export interface StreamingWriter {
  addWorksheet(name: string, layout?: SheetLayout): StreamingSheet;
  /** Append a row to the current worksheet. */
  addRow(values: readonly RowValue[]): Promise<void>;
  /** Write the remaining parts and the ZIP directory. Returns the file when no sink was given. */
  finalize(): Promise<Uint8Array | undefined>;
  /** Bytes emitted so far. */
  readonly bytesWritten: number;
}

const FLUSH_CHARS = 256 * 1024;
const enc: TextEncoder = /* @__PURE__ */ new TextEncoder();

interface CentralRecord {
  readonly name: Uint8Array;
  readonly method: number;
  readonly crc: number;
  readonly csize: number;
  readonly size: number;
  readonly offset: number;
}

/** Writes ZIP entries sequentially to an output function, with data descriptors. */
class ZipStream {
  readonly records: CentralRecord[] = [];
  offset = 0;
  private readonly out: (b: Uint8Array) => Promise<void>;
  private readonly deflate: boolean;
  constructor(out: (b: Uint8Array) => Promise<void>, deflate: boolean) {
    this.out = out;
    this.deflate = deflate;
  }

  private async emit(b: Uint8Array): Promise<void> {
    this.offset += b.length;
    await this.out(b);
  }

  /** Open an entry; returns `write(chunk)` and `close()`. */
  async open(name: string): Promise<{ write(chunk: Uint8Array): Promise<void>; close(): Promise<void> }> {
    const nameBytes = enc.encode(name);
    const start = this.offset;
    const method = this.deflate ? 8 : 0;
    const h = new Uint8Array(30 + nameBytes.length);
    const v = new DataView(h.buffer);
    v.setUint32(0, 0x04034b50, true);
    v.setUint16(4, 20, true);
    v.setUint16(6, 0x0808, true); // UTF-8 names + sizes in data descriptor
    v.setUint16(8, method, true);
    v.setUint16(12, 0x0021, true); // 1980-01-01
    v.setUint16(26, nameBytes.length, true);
    h.set(nameBytes, 30);
    await this.emit(h);

    let size = 0;
    let csize = 0;
    let crc = 0;
    if (!this.deflate) {
      return {
        write: async (chunk) => {
          size += chunk.length;
          crc = crc32(chunk, crc);
          csize += chunk.length;
          await this.emit(chunk);
        },
        close: () => this.finish(nameBytes, method, crc, csize, size, start),
      };
    }
    // Native gzip: strip the 10-byte header, hold back the 8-byte trailer (CRC + size).
    const cs = new CompressionStream('gzip');
    const writer = cs.writable.getWriter();
    const reader = cs.readable.getReader();
    let header = 10;
    let tail = new Uint8Array(0);
    const pump = (async (): Promise<void> => {
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        let chunk = value;
        if (header > 0) {
          const skip = Math.min(header, chunk.length);
          header -= skip;
          chunk = chunk.subarray(skip);
        }
        const joined = new Uint8Array(tail.length + chunk.length);
        joined.set(tail);
        joined.set(chunk, tail.length);
        const keep = Math.min(8, joined.length);
        const body = joined.subarray(0, joined.length - keep);
        tail = joined.slice(joined.length - keep);
        if (body.length) {
          csize += body.length;
          await this.emit(body);
        }
      }
    })();
    pump.catch(() => undefined);
    return {
      write: async (chunk) => {
        size += chunk.length;
        await writer.write(chunk as Uint8Array<ArrayBuffer>);
      },
      close: async () => {
        await writer.close();
        await pump;
        const tv = new DataView(tail.buffer, tail.byteOffset, tail.byteLength);
        await this.finish(nameBytes, method, tv.getUint32(0, true), csize, size, start);
      },
    };
  }

  private async finish(name: Uint8Array, method: number, crc: number, csize: number, size: number, offset: number): Promise<void> {
    // A single entry must stay under 4 GB (its data descriptor has 32-bit sizes); the whole file may exceed it.
    if (size >= 0xffffffff || csize >= 0xffffffff) throw new UnsupportedFeatureError('A single streamed part of 4 GB or more is not supported');
    const d = new Uint8Array(16);
    const v = new DataView(d.buffer);
    v.setUint32(0, 0x08074b50, true);
    v.setUint32(4, crc, true);
    v.setUint32(8, csize, true);
    v.setUint32(12, size, true);
    await this.emit(d);
    this.records.push({ name, method, crc, csize, size, offset });
  }

  async directory(): Promise<void> {
    const MAX = 0xffffffff;
    const set64 = (v: DataView, at: number, n: number): void => {
      v.setUint32(at, n % 0x100000000, true);
      v.setUint32(at + 4, Math.floor(n / 0x100000000), true);
    };
    const start = this.offset;
    for (const r of this.records) {
      const big = r.offset >= MAX;
      const c = new Uint8Array(46 + r.name.length + (big ? 12 : 0));
      const v = new DataView(c.buffer);
      v.setUint32(0, 0x02014b50, true);
      v.setUint16(4, big ? 45 : 20, true);
      v.setUint16(6, big ? 45 : 20, true);
      v.setUint16(8, 0x0808, true);
      v.setUint16(10, r.method, true);
      v.setUint16(14, 0x0021, true);
      v.setUint32(16, r.crc, true);
      v.setUint32(20, r.csize, true);
      v.setUint32(24, r.size, true);
      v.setUint16(28, r.name.length, true);
      v.setUint16(30, big ? 12 : 0, true);
      v.setUint32(42, big ? MAX : r.offset, true);
      c.set(r.name, 46);
      if (big) {
        v.setUint16(46 + r.name.length, 0x0001, true);
        v.setUint16(48 + r.name.length, 8, true);
        set64(v, 50 + r.name.length, r.offset);
      }
      await this.emit(c);
    }
    const cdSize = this.offset - start;
    const zip64 = this.records.length > 0xffff || start >= MAX || cdSize >= MAX || this.records.some((r) => r.offset >= MAX);
    if (zip64) {
      const rec = this.offset;
      const z = new Uint8Array(76);
      const v = new DataView(z.buffer);
      v.setUint32(0, 0x06064b50, true);
      set64(v, 4, 44);
      v.setUint16(12, 45, true);
      v.setUint16(14, 45, true);
      set64(v, 24, this.records.length);
      set64(v, 32, this.records.length);
      set64(v, 40, cdSize);
      set64(v, 48, start);
      v.setUint32(56, 0x07064b50, true);
      set64(v, 64, rec);
      v.setUint32(72, 1, true);
      await this.emit(z);
    }
    const e = new Uint8Array(22);
    const v = new DataView(e.buffer);
    v.setUint32(0, 0x06054b50, true);
    v.setUint16(8, zip64 ? 0xffff : this.records.length, true);
    v.setUint16(10, zip64 ? 0xffff : this.records.length, true);
    v.setUint32(12, zip64 ? MAX : cdSize, true);
    v.setUint32(16, zip64 ? MAX : start, true);
    await this.emit(e);
  }}

/** Create a constant-memory streaming writer. */
export function createStreamingWriter(options: StreamingWriterOptions = {}): StreamingWriter {
  const collected: Uint8Array[] = [];
  let out: (b: Uint8Array) => Promise<void>;
  let closeSink: () => Promise<void> = async () => undefined;
  const sink = options.sink;
  if (!sink) out = async (b) => void collected.push(b.slice());
  else if (typeof sink === 'function') out = async (b) => sink(b);
  else {
    const w = sink.getWriter();
    out = (b) => w.write(b.slice() as Uint8Array<ArrayBuffer>);
    closeSink = () => w.close();
  }
  const zip = new ZipStream(out, (options.compression ?? 'deflate') === 'deflate' && hasCompressionStreams());
  const ctx: CellContext = {
    styles: new StyleRegistry(),
    strings: options.sharedStrings ? new StringTable() : null,
    dateFormat: options.dateFormat ?? 'yyyy-mm-dd',
    date: { date1904: options.date1904 ?? false, mode: options.dateMode ?? 'utc' },
  };
  const taken = new Set<string>();
  const names: string[] = [];
  type InternalSheet = StreamingSheet & { readonly done: boolean };
  let current: InternalSheet | null = null;
  let chain: Promise<void> = Promise.resolve();
  let finalized = false;

  const addWorksheet = (name: string, layout: SheetLayout = {}): InternalSheet => {
    if (finalized) throw new InvalidValueError('Writer already finalized');
    const sheetName = checkSheetName(name, taken);
    names.push(sheetName);
    const index = names.length;
    const prev = current;
    let entry: Awaited<ReturnType<ZipStream['open']>> | undefined;
    let buf: string[] = [];
    let pending = 0;
    let rows = 0;
    let maxCol = 0;
    let done = false;
    // Sheets are written one after another; every operation is chained so callers may skip awaits.
    const run = (task: () => Promise<void>): Promise<void> => (chain = chain.then(task));
    const flush = async (): Promise<void> => {
      if (!buf.length || !entry) return;
      const text = buf.join('');
      buf = [];
      pending = 0;
      await entry.write(enc.encode(text));
    };
    // Commit the previous sheet first: its tasks are queued before this sheet's (no waiting inside the chain).
    if (prev && !prev.done) void prev.commit();
    void run(async () => {
      entry = await zip.open(`xl/worksheets/sheet${index}.xml`);
      // Dimension is unknown while streaming; Excel recomputes it.
      await entry.write(enc.encode(sheetHead(layout, undefined)));
    });
    const sheet = {
      name: sheetName,
      get done(): boolean {
        return done;
      },
      addRow(values: readonly RowValue[]): Promise<void> {
        if (done) return Promise.reject(new InvalidValueError(`Worksheet "${sheetName}" is already committed`));
        // Serialize synchronously (validates values immediately), write asynchronously.
        let xml: string;
        try {
          xml = rowXml(rows + 1, values, layout, ctx, !!layout.header && rows === 0);
        } catch (e) {
          return Promise.reject(e);
        }
        rows++;
        if (values.length > maxCol) maxCol = values.length;
        buf.push(xml);
        pending += xml.length;
        return pending >= FLUSH_CHARS ? run(flush) : chain;
      },
      commit(): Promise<void> {
        if (done) return chain;
        done = true;
        return run(async () => {
          buf.push(sheetTail(layout, rows, maxCol));
          await flush();
          await entry?.close();
        });
      },
    };
    current = sheet;
    return sheet;
  };

  return {
    get bytesWritten(): number {
      return zip.offset;
    },
    addWorksheet,
    addRow(values: readonly RowValue[]): Promise<void> {
      const sheet = current ?? addWorksheet('Sheet1');
      return sheet.addRow(values);
    },
    async finalize(): Promise<Uint8Array | undefined> {
      if (finalized) throw new InvalidValueError('Writer already finalized');
      if (!names.length) addWorksheet('Sheet1');
      if (current && !current.done) await current.commit();
      await chain;
      finalized = true;
      const strings = ctx.strings;
      const parts: [string, string][] = [...packageParts(names, !!strings && strings.size > 0, ctx.date.date1904), ['xl/styles.xml', ctx.styles.xml()]];
      if (strings && strings.size) parts.push(['xl/sharedStrings.xml', strings.xml()]);
      for (const [n, x] of parts) {
        const e = await zip.open(n);
        await e.write(enc.encode(x));
        await e.close();
      }
      await zip.directory();
      await closeSink();
      if (sink) return undefined;
      const total = collected.reduce((s, c) => s + c.length, 0);
      const file = new Uint8Array(total);
      let o = 0;
      for (const c of collected) {
        file.set(c, o);
        o += c.length;
      }
      return file;
    },
  };
}

// ------------------------------------------------------------------------------------ reading

export type StreamValue = string | number | boolean | Date | CellError | null;

export interface StreamRowsOptions {
  /** Sheet name or 0-based index (default: first worksheet). */
  readonly sheet?: string | number;
  readonly cellDates?: boolean;
  readonly dateMode?: DateMode;
  readonly limits?: Partial<ReaderLimits>;
}

export interface StreamedRow {
  /** 1-based row number. */
  readonly row: number;
  /** Values, index 0 = column A; missing cells are null; formulas give their cached result. */
  readonly values: StreamValue[];
}

type Rels = Map<string, { type: string; target: string }>;

/** Workbook-level parts every streaming read needs (small; read in full). */
async function openWorkbook(zip: ZipArchive, limits: ReaderLimits) {
  const dec = new TextDecoder();
  const text = async (p: string): Promise<string> => dec.decode(await zip.read(p));
  const rels = async (part: string): Promise<Rels> => {
    const out = new Map<string, { type: string; target: string }>();
    const path = relsPathFor(part);
    if (!zip.has(path)) return out;
    const t = new XmlTokenizer(await text(path), limits);
    for (let k = t.next(); k !== END; k = t.next()) {
      const a = t.attrs;
      if (k === OPEN && t.name === 'Relationship' && a['Id'] && a['Type'] && a['Target'] !== undefined && a['TargetMode'] !== 'External') {
        out.set(a['Id'], { type: a['Type'], target: resolveTarget(part, a['Target']) });
      }
    }
    return out;
  };
  const find = (m: Rels, type: string): string | undefined => {
    for (const r of m.values()) if (isRelType(r.type, type) && zip.has(r.target)) return r.target;
    return undefined;
  };
  const wbPath = find(await rels(''), RelType.officeDocument) ?? 'xl/workbook.xml';
  if (!zip.has(wbPath)) throw new InvalidFileError('Not an XLSX workbook (xl/workbook.xml missing)');
  const wbRels = await rels(wbPath);
  const sheets: { name: string; state: SheetState; target: string }[] = [];
  let date1904 = false;
  const wt = new XmlTokenizer(await text(wbPath), limits);
  for (let k = wt.next(); k !== END; k = wt.next()) {
    if (k !== OPEN) continue;
    const a = wt.attrs;
    if (wt.name === 'workbookPr') date1904 = a['date1904'] === '1' || a['date1904'] === 'true';
    else if (wt.name === 'sheet' && a['name'] !== undefined) {
      const rel = wbRels.get(a['r:id'] ?? a['id'] ?? '');
      const state: SheetState = a['state'] === 'hidden' || a['state'] === 'veryHidden' ? a['state'] : 'visible';
      if (rel && isRelType(rel.type, RelType.worksheet)) sheets.push({ name: a['name'], state, target: rel.target });
    }
  }
  return { text, find, wbRels, sheets, date1904 };
}

/** Names and visibility of the worksheets, in workbook order, without reading any sheet data. */
export async function listSheets(input: BinaryInput, options: { readonly limits?: Partial<ReaderLimits> } = {}): Promise<{ name: string; state: SheetState }[]> {
  const limits = resolveLimits(options.limits);
  const { sheets } = await openWorkbook(await openZip(await toBytes(input), limits), limits);
  return sheets.map(({ name, state }) => ({ name, state }));
}

/** Iterate the rows of one sheet with memory independent of the sheet size. */
export async function* streamRows(input: BinaryInput, options: StreamRowsOptions = {}): AsyncGenerator<StreamedRow, void, undefined> {
  const limits = resolveLimits(options.limits);
  const zip = await openZip(await toBytes(input), limits);
  const { text, find, wbRels, sheets, date1904 } = await openWorkbook(zip, limits);
  const sel = options.sheet ?? 0;
  const sheet = typeof sel === 'number' ? sheets[sel] : sheets.find((s) => s.name === sel);
  if (!sheet) throw new InvalidValueError(`Worksheet ${String(sel)} not found`);

  const xfDate: boolean[] = [];
  const stylesPath = find(wbRels, RelType.styles);
  if (stylesPath && options.cellDates !== false) {
    const fmts = new Map<number, string>(BUILTIN_NUMFMTS);
    const st = new XmlTokenizer(await text(stylesPath), limits);
    let inXfs = false;
    for (let k = st.next(); k !== END; k = st.next()) {
      if (k === OPEN && st.name === 'numFmt') {
        const id = Number(st.attrs['numFmtId']);
        if (Number.isInteger(id) && st.attrs['formatCode'] !== undefined) fmts.set(id, st.attrs['formatCode']);
      } else if (k === OPEN && st.name === 'cellXfs') inXfs = !st.selfClosing;
      else if (k === OPEN && st.name === 'xf' && inXfs) {
        const id = Number(st.attrs['numFmtId'] ?? 0);
        const code = fmts.get(id);
        xfDate.push(code !== undefined ? isDateFormat(code) : isBuiltinDateId(id));
        if (!st.selfClosing) st.skip();
      } else if (k !== OPEN && st.name === 'cellXfs') inXfs = false;
    }
  }
  const sstPath = find(wbRels, RelType.sharedStrings);
  const sst: string[] = sstPath ? await readPlainSharedStrings(zip.stream(sstPath), limits) : [];

  const dateOpts = { date1904, mode: options.dateMode ?? 'utc' };
  let buffer = '';
  let prefix: string | null = null;
  let rowNum = 0;
  let col = 0;
  let current: StreamedRow | null = null;
  const ready: StreamedRow[] = [];
  const sink = {
    row(ref: string | undefined): void {
      if (current) ready.push(current);
      rowNum = ref !== undefined ? Number(ref) : rowNum + 1;
      if (!Number.isInteger(rowNum) || rowNum < 1 || rowNum > 1_048_576) throw new InvalidFileError(`Row number ${ref} out of range`);
      col = 0;
      current = { row: rowNum, values: [] };
    },
    cell(ref: string | undefined, s: string | undefined, t: string | undefined, v: string | undefined, _f: unknown, is: string | undefined): void {
      col = ref !== undefined ? refColumn(ref) : col + 1;
      let value: StreamValue = null;
      if (t === 's') value = v === undefined ? null : sst[Number(v)] ?? null;
      else if (t === 'str') value = v === undefined ? null : decodeXstring(v);
      else if (t === 'inlineStr') value = is === undefined ? null : inlineStringText(is, limits);
      else if (t === 'b') value = v === undefined ? null : v === '1' || v === 'true';
      else if (t === 'e') value = v === undefined ? null : { error: v as ErrorCode };
      else if (t === 'd') value = v === undefined ? null : new Date(v);
      else if (v !== undefined && v !== '') {
        const num = Number(v);
        value = Number.isFinite(num) ? (s !== undefined && xfDate[Number(s)] ? serialToDate(num, dateOpts) : num) : null;
      }
      const vals = (current as StreamedRow).values;
      while (vals.length < col - 1) vals.push(null);
      vals[col - 1] = value;
    },
  };

  for await (const text of decodeBatches(zip.stream(sheet.target), 1 << 20)) {
    buffer = buffer ? buffer + text : text;
    if (prefix === null) {
      const at = sheetDataStart(buffer);
      if (!at) continue;
      prefix = at.prefix;
      buffer = buffer.slice(at.from);
      if (at.selfClosing) break;
    }
    const endAt = buffer.indexOf(`</${prefix}sheetData>`);
    const cut = endAt >= 0 ? endAt : lastRowStart(buffer, prefix);
    if (cut > 0) {
      scanSheetData(buffer, 0, cut, sink, limits.maxTextLength, prefix);
      buffer = buffer.slice(cut);
    }
    if (ready.length) {
      const batch = ready.splice(0);
      for (const r of batch) yield r;
    }
    if (endAt >= 0) break; // rest of the part (merges, links) is not needed for values
  }
  if (current) yield current;
}
