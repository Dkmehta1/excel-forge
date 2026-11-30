/**
 * In-memory ZIP writer (APPNOTE.TXT). Entries are written in the order given, which lets the
 * XLSX writer put `[Content_Types].xml` first for picky readers.
 *
 * `compressEntry` accepts either bytes or a chunk iterator; iterators are compressed in a pipeline
 * (chunk N is compressed natively while chunk N+1 is generated), so generating a big sheet and
 * deflating it overlap instead of running one after the other.
 */
import { UnsupportedFeatureError } from '../core/errors';
import { deflateChunksWithCrc, hasCompressionStreams } from '../platform/compression';
import { concatBytes } from '../platform/bytes';
import { crc32 } from './crc32';

export interface ZipEntryInput {
  readonly name: string;
  readonly data: Uint8Array;
}

export interface ZipWriteOptions {
  /** `deflate` (default when the platform supports it) or `store` (no compression). */
  readonly compression?: 'deflate' | 'store';
  /** Modification time written for every entry. Default: 1980-01-01 (reproducible output). */
  readonly date?: Date;
  /** Force ZIP64 records (otherwise added automatically only when needed). */
  readonly zip64?: boolean;
}

export interface PreparedEntry {
  readonly name: Uint8Array;
  readonly crc: number;
  readonly method: 0 | 8;
  readonly payload: Uint8Array;
  readonly size: number;
}

const LOCAL_SIG = 0x04034b50;
const CENTRAL_SIG = 0x02014b50;
const EOCD_SIG = 0x06054b50;
const FLAG_UTF8 = 0x0800;
const MAX_U32 = 0xffffffff;
const encoder: TextEncoder = /* @__PURE__ */ new TextEncoder();

function dosDateTime(date: Date): { time: number; date: number } {
  const year = Math.max(1980, date.getFullYear());
  return {
    time: (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1),
    date: ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate(),
  };
}

function useDeflate(options: ZipWriteOptions): boolean {
  return (options.compression ?? 'deflate') === 'deflate' && hasCompressionStreams();
}

/** Compress one entry. `data` may be bytes or an iterator of chunks (consumed exactly once). */
export async function compressEntry(
  name: string,
  data: Uint8Array | Iterable<Uint8Array>,
  options: ZipWriteOptions = {},
): Promise<PreparedEntry> {
  const nameBytes = encoder.encode(name);
  const deflate = useDeflate(options);
  if (!(data instanceof Uint8Array)) {
    if (!deflate) {
      const chunks: Uint8Array[] = [];
      for (const c of data) chunks.push(c);
      return compressEntry(name, concatBytes(chunks), options);
    }
    // CRC and size come from the native gzip trailer — no CRC loop in JavaScript.
    const { deflated, crc, size } = await deflateChunksWithCrc(data);
    checkSize(size, deflated.length);
    return { name: nameBytes, crc, method: 8, payload: deflated, size };
  }
  if (deflate && data.length > 64) {
    const { deflated, crc } = await deflateChunksWithCrc([data]);
    checkSize(data.length, deflated.length);
    return deflated.length < data.length
      ? { name: nameBytes, crc, method: 8, payload: deflated, size: data.length }
      : { name: nameBytes, crc, method: 0, payload: data, size: data.length };
  }
  checkSize(data.length, data.length);
  return { name: nameBytes, crc: crc32(data), method: 0, payload: data, size: data.length };
}

function checkSize(size: number, compressed: number): void {
  if (size > Number.MAX_SAFE_INTEGER || compressed > Number.MAX_SAFE_INTEGER) throw new UnsupportedFeatureError('ZIP entry too large');
}

const set64 = (v: DataView, at: number, n: number): void => {
  v.setUint32(at, n % 0x100000000, true);
  v.setUint32(at + 4, Math.floor(n / 0x100000000), true);
};

/**
 * Lay out local headers, data, central directory and EOCD. ZIP64 records are added automatically
 * when there are more than 65,535 entries or a size/offset reaches 4 GB (or with `zip64: true`).
 */
export function assembleZip(prepared: readonly PreparedEntry[], options: ZipWriteOptions = {}): Uint8Array {
  const stamp = dosDateTime(options.date ?? new Date(1980, 0, 1));
  // First pass: offsets and which entries need ZIP64 fields.
  const offsets: number[] = [];
  const big: boolean[] = [];
  let localSize = 0;
  for (const p of prepared) {
    offsets.push(localSize);
    const need = options.zip64 === true || p.size >= MAX_U32 || p.payload.length >= MAX_U32 || localSize >= MAX_U32;
    big.push(need);
    localSize += 30 + p.name.length + (need ? 20 : 0) + p.payload.length;
  }
  let centralSize = 0;
  prepared.forEach((p, i) => (centralSize += 46 + p.name.length + (big[i] ? 28 : 0)));
  const zip64 = options.zip64 === true || prepared.length > 0xffff || localSize >= MAX_U32 || centralSize >= MAX_U32 || big.some(Boolean);
  const total = localSize + centralSize + (zip64 ? 56 + 20 : 0) + 22;
  const out = new Uint8Array(total);
  const view = new DataView(out.buffer);
  let pos = 0;

  prepared.forEach((p, i) => {
    const b = big[i] as boolean;
    view.setUint32(pos, LOCAL_SIG, true);
    view.setUint16(pos + 4, b ? 45 : 20, true);
    view.setUint16(pos + 6, FLAG_UTF8, true);
    view.setUint16(pos + 8, p.method, true);
    view.setUint16(pos + 10, stamp.time, true);
    view.setUint16(pos + 12, stamp.date, true);
    view.setUint32(pos + 14, p.crc, true);
    view.setUint32(pos + 18, b ? MAX_U32 : p.payload.length, true);
    view.setUint32(pos + 22, b ? MAX_U32 : p.size, true);
    view.setUint16(pos + 26, p.name.length, true);
    view.setUint16(pos + 28, b ? 20 : 0, true);
    out.set(p.name, pos + 30);
    pos += 30 + p.name.length;
    if (b) {
      view.setUint16(pos, 0x0001, true);
      view.setUint16(pos + 2, 16, true);
      set64(view, pos + 4, p.size);
      set64(view, pos + 12, p.payload.length);
      pos += 20;
    }
    out.set(p.payload, pos);
    pos += p.payload.length;
  });

  const centralStart = pos;
  prepared.forEach((p, i) => {
    const b = big[i] as boolean;
    view.setUint32(pos, CENTRAL_SIG, true);
    view.setUint16(pos + 4, b ? 45 : 20, true); // version made by
    view.setUint16(pos + 6, b ? 45 : 20, true); // version needed
    view.setUint16(pos + 8, FLAG_UTF8, true);
    view.setUint16(pos + 10, p.method, true);
    view.setUint16(pos + 12, stamp.time, true);
    view.setUint16(pos + 14, stamp.date, true);
    view.setUint32(pos + 16, p.crc, true);
    view.setUint32(pos + 20, b ? MAX_U32 : p.payload.length, true);
    view.setUint32(pos + 24, b ? MAX_U32 : p.size, true);
    view.setUint16(pos + 28, p.name.length, true);
    view.setUint16(pos + 30, b ? 28 : 0, true);
    view.setUint32(pos + 42, b ? MAX_U32 : (offsets[i] as number), true);
    out.set(p.name, pos + 46);
    pos += 46 + p.name.length;
    if (b) {
      view.setUint16(pos, 0x0001, true);
      view.setUint16(pos + 2, 24, true);
      set64(view, pos + 4, p.size);
      set64(view, pos + 12, p.payload.length);
      set64(view, pos + 20, offsets[i] as number);
      pos += 28;
    }
  });
  const cdSize = pos - centralStart;

  if (zip64) {
    const rec = pos;
    view.setUint32(pos, 0x06064b50, true);
    set64(view, pos + 4, 44); // size of the remaining record
    view.setUint16(pos + 12, 45, true);
    view.setUint16(pos + 14, 45, true);
    set64(view, pos + 24, prepared.length);
    set64(view, pos + 32, prepared.length);
    set64(view, pos + 40, cdSize);
    set64(view, pos + 48, centralStart);
    pos += 56;
    view.setUint32(pos, 0x07064b50, true);
    set64(view, pos + 8, rec);
    view.setUint32(pos + 16, 1, true);
    pos += 20;
  }
  view.setUint32(pos, EOCD_SIG, true);
  view.setUint16(pos + 8, zip64 ? 0xffff : prepared.length, true);
  view.setUint16(pos + 10, zip64 ? 0xffff : prepared.length, true);
  view.setUint32(pos + 12, zip64 ? MAX_U32 : cdSize, true);
  view.setUint32(pos + 16, zip64 ? MAX_U32 : centralStart, true);
  return out;
}
export async function writeZip(entries: readonly ZipEntryInput[], options: ZipWriteOptions = {}): Promise<Uint8Array> {
  const prepared = await Promise.all(entries.map((e) => compressEntry(e.name, e.data, options)));
  return assembleZip(prepared, options);
}
