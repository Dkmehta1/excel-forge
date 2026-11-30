/**
 * ZIP reader for untrusted input: EOCD → central directory → lazy, limited entry access.
 * Rejects path traversal, duplicate names, encrypted entries and zip bombs.
 */
import {
  EncryptedWorkbookError,
  InvalidFileError,
  LimitExceededError,
  SecurityError,
  UnsupportedFeatureError,
} from '../core/errors';
import { inflateRawChunks, inflateRawVerified } from '../platform/compression';
import { crc32 } from './crc32';
import type { ReaderLimits } from './limits';

const LOCAL_SIG = 0x04034b50;
const CENTRAL_SIG = 0x02014b50;
const EOCD_SIG = 0x06054b50;
const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;

interface CentralEntry {
  readonly name: string;
  readonly flags: number;
  readonly method: number;
  readonly crc: number;
  readonly compressedSize: number;
  readonly size: number;
  readonly localOffset: number;
}

export interface ZipArchive {
  /** Entry names in central-directory order (directories excluded). */
  readonly names: readonly string[];
  has(name: string): boolean;
  read(name: string): Promise<Uint8Array>;
  /** Uncompressed bytes of an entry as a stream of chunks (bounded memory for huge parts). */
  stream(name: string): AsyncGenerator<Uint8Array>;
  /** Uncompressed size declared for an entry (0 when missing). */
  size(name: string): number;
  /** Compressed bytes and metadata of an entry, after all safety checks (for streaming inflate). */
  raw(name: string): { readonly data: Uint8Array; readonly method: number; readonly size: number; readonly crc: number };
}

function isCompoundFile(bytes: Uint8Array): boolean {
  return bytes.length >= 8 && CFB_MAGIC.every((b, i) => bytes[i] === b);
}

/** Reject names that could escape an extraction root or confuse part lookup. */
function checkEntryName(name: string): void {
  if (name.length === 0) throw new SecurityError('Empty ZIP entry name');
  if (name.includes('\0')) throw new SecurityError('ZIP entry name contains NUL');
  if (name.includes('\\')) throw new SecurityError(`ZIP entry name contains a backslash: ${name}`);
  if (name.startsWith('/')) throw new SecurityError(`Absolute ZIP entry name: ${name}`);
  if (/^[A-Za-z]:/.test(name)) throw new SecurityError(`ZIP entry name with drive letter: ${name}`);
  for (const segment of name.split('/')) {
    if (segment === '..' || segment === '.') {
      throw new SecurityError(`ZIP entry name with relative segment: ${name}`);
    }
  }
}

export async function openZip(bytes: Uint8Array, limits: ReaderLimits): Promise<ZipArchive> {
  if (isCompoundFile(bytes)) throw new EncryptedWorkbookError();
  if (bytes.length < 22) throw new InvalidFileError('File is too small to be an XLSX (ZIP) package');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  // EOCD is at most 22 + 65535 (comment) bytes from the end. Bounded backwards search.
  let eocd = -1;
  const stop = Math.max(0, bytes.length - 22 - 0xffff);
  for (let i = bytes.length - 22; i >= stop; i--) {
    if (view.getUint32(i, true) === EOCD_SIG) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new InvalidFileError('Not a ZIP package (end of central directory not found)');

  const u64 = (at: number): number => view.getUint32(at, true) + view.getUint32(at + 4, true) * 0x100000000;
  let count = view.getUint16(eocd + 10, true);
  let cdSize = view.getUint32(eocd + 12, true);
  let cdOffset = view.getUint32(eocd + 16, true);
  let dirEnd = eocd;
  if (count === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    // ZIP64: locator (20 bytes) right before the EOCD points at the ZIP64 end-of-directory record.
    const loc = eocd - 20;
    if (loc < 0 || view.getUint32(loc, true) !== 0x07064b50) throw new InvalidFileError('ZIP64 locator missing');
    const rec = u64(loc + 8);
    if (rec + 56 > loc || view.getUint32(rec, true) !== 0x06064b50) throw new InvalidFileError('Corrupt ZIP64 end of central directory');
    count = u64(rec + 32);
    cdSize = u64(rec + 40);
    cdOffset = u64(rec + 48);
    dirEnd = rec;
  }
  if (count > limits.maxEntries) {
    throw new LimitExceededError(`ZIP has ${count} entries (limit ${limits.maxEntries})`);
  }
  if (cdOffset + cdSize > dirEnd) throw new InvalidFileError('Corrupt ZIP central directory');

  const decoder = new TextDecoder('utf-8');
  const entries = new Map<string, CentralEntry>();
  const names: string[] = [];
  let pos = cdOffset;
  for (let i = 0; i < count; i++) {
    if (pos + 46 > dirEnd || view.getUint32(pos, true) !== CENTRAL_SIG) {
      throw new InvalidFileError('Corrupt ZIP central directory entry');
    }
    const flags = view.getUint16(pos + 8, true);
    const method = view.getUint16(pos + 10, true);
    const crc = view.getUint32(pos + 16, true);
    let compressedSize = view.getUint32(pos + 20, true);
    let size = view.getUint32(pos + 24, true);
    const nameLen = view.getUint16(pos + 28, true);
    const extraLen = view.getUint16(pos + 30, true);
    const commentLen = view.getUint16(pos + 32, true);
    let localOffset = view.getUint32(pos + 42, true);
    if (pos + 46 + nameLen > dirEnd) throw new InvalidFileError('Corrupt ZIP entry name');
    if (size === 0xffffffff || compressedSize === 0xffffffff || localOffset === 0xffffffff) {
      // ZIP64 extended information extra field (id 0x0001): only the maxed-out fields, in this order.
      let x = pos + 46 + nameLen;
      const xEnd = x + extraLen;
      let found = false;
      while (x + 4 <= xEnd) {
        const id = view.getUint16(x, true);
        const len = view.getUint16(x + 2, true);
        if (id === 0x0001) {
          let p = x + 4;
          if (size === 0xffffffff) { size = u64(p); p += 8; }
          if (compressedSize === 0xffffffff) { compressedSize = u64(p); p += 8; }
          if (localOffset === 0xffffffff) localOffset = u64(p);
          found = true;
          break;
        }
        x += 4 + len;
      }
      if (!found) throw new InvalidFileError('ZIP64 entry without extended information');
    }
    const name = decoder.decode(bytes.subarray(pos + 46, pos + 46 + nameLen));
    pos += 46 + nameLen + extraLen + commentLen;

    if (name.endsWith('/')) continue; // directory entry
    checkEntryName(name);
    const key = name.toLowerCase(); // OPC part names are case-insensitive
    if (entries.has(key)) throw new SecurityError(`Duplicate ZIP entry: ${name}`);
    entries.set(key, { name, flags, method, crc, compressedSize, size, localOffset });
    names.push(name);
  }

  let totalRead = 0;

  const locate = (name: string): { e: CentralEntry; raw: Uint8Array } => {
    const e = entries.get(name.toLowerCase());
    if (!e) throw new InvalidFileError(`Missing package part: ${name}`);
    if (e.flags & 0x1) throw new EncryptedWorkbookError();
    if (e.size > limits.maxEntryBytes) {
      throw new LimitExceededError(`Entry ${e.name} is ${e.size} bytes (limit ${limits.maxEntryBytes})`);
    }
    if (e.size > limits.ratioThresholdBytes && e.size / Math.max(1, e.compressedSize) > limits.maxCompressionRatio) {
      throw new LimitExceededError(`Entry ${e.name} exceeds the maximum compression ratio`);
    }
    if (e.size > limits.maxUncompressedBytes - totalRead) throw new LimitExceededError('Package exceeds the total uncompressed size limit');
    const lh = e.localOffset;
    if (lh + 30 > bytes.length || view.getUint32(lh, true) !== LOCAL_SIG) throw new InvalidFileError(`Corrupt local header for ${e.name}`);
    const start = lh + 30 + view.getUint16(lh + 26, true) + view.getUint16(lh + 28, true);
    const end = start + e.compressedSize;
    if (end > bytes.length) throw new InvalidFileError(`Truncated ZIP entry ${e.name}`);
    return { e, raw: bytes.subarray(start, end) };
  };

  return {
    names,
    has: (name: string): boolean => entries.has(name.toLowerCase()),
    raw(name: string): { readonly data: Uint8Array; readonly method: number; readonly size: number; readonly crc: number } {
      const { e, raw } = locate(name);
      totalRead += e.size;
      return { data: raw, method: e.method, size: e.size, crc: e.crc };
    },
    size: (name: string): number => entries.get(name.toLowerCase())?.size ?? 0,
    async *stream(name: string): AsyncGenerator<Uint8Array> {
      const { e, raw } = locate(name);
      totalRead += e.size;
      if (e.method === 0) {
        if (raw.length !== e.size) throw new InvalidFileError(`Size mismatch in ZIP entry ${e.name}`);
        if (crc32(raw) !== e.crc) throw new InvalidFileError(`CRC mismatch in ZIP entry ${e.name}`);
        yield raw;
      } else if (e.method === 8) yield* inflateRawChunks(raw, e.size, e.crc);
      else throw new UnsupportedFeatureError(`ZIP compression method ${e.method} is not supported`);
    },
    async read(name: string): Promise<Uint8Array> {
      const { e, raw } = locate(name);
      let data: Uint8Array;
      if (e.method === 0) {
        data = raw;
        if (data.length !== e.size) throw new InvalidFileError(`Size mismatch in ZIP entry ${e.name}`);
        if (crc32(data) !== e.crc) throw new InvalidFileError(`CRC mismatch in ZIP entry ${e.name}`);
      } else if (e.method === 8) {
        // Native decoder checks CRC + size and never inflates past the declared size.
        data = await inflateRawVerified(raw, e.size, e.crc);
      } else throw new UnsupportedFeatureError(`ZIP compression method ${e.method} is not supported`);
      totalRead += data.length;
      return data;
    },
  };
}
