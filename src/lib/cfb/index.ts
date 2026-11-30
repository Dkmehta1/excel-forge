/**
 * Minimal Compound File Binary (CFB / OLE2, MS-CFB) reader and writer.
 * Reader: v3 (512-byte sectors) and v4 (4096), FAT + DIFAT, mini stream, any directory tree.
 * Every chain and tree walk is bounds- and loop-checked, so malformed files throw instead of hanging.
 * Writer: v3, enough for encrypted OOXML packages (streams and nested storages).
 */
import { InvalidFileError } from '../core/errors';

const MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;
const END = 0xfffffffe;
const FREE = 0xffffffff;
const NONE = 0xffffffff;
const MINI_CUTOFF = 4096;

/** True when the bytes start with the CFB signature. */
export function isCfb(bytes: Uint8Array): boolean {
  return bytes.length >= 512 && MAGIC.every((b, i) => bytes[i] === b);
}

function bad(why: string): never {
  throw new InvalidFileError(`Malformed compound file: ${why}`);
}

function words(b: Uint8Array): Uint32Array {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const t = new Uint32Array(b.length >>> 2);
  for (let i = 0; i < t.length; i++) t[i] = v.getUint32(i * 4, true);
  return t;
}

/** Directory of a CFB file: stream path → lazy (memoized) reader. */
export function openCfb(bytes: Uint8Array): Map<string, () => Uint8Array> {
  if (!isCfb(bytes)) bad('missing signature');
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u32 = (o: number): number => dv.getUint32(o, true);
  const shift = dv.getUint16(0x1e, true);
  const major = dv.getUint16(0x1a, true);
  if (!((major === 3 && shift === 9) || (major === 4 && shift === 12)) || dv.getUint16(0x20, true) !== 6) bad('unsupported version');
  const ssz = 1 << shift;
  const nSec = Math.ceil((bytes.length - ssz) / ssz);
  if (nSec <= 0) bad('truncated');
  const sector = (s: number): Uint8Array => bytes.subarray((s + 1) * ssz, (s + 2) * ssz);

  // FAT sector ids: 109 in the header, the rest in the DIFAT chain.
  const fatIds: number[] = [];
  for (let i = 0; i < 109; i++) fatIds.push(u32(0x4c + i * 4));
  for (let s = u32(0x44), n = 0; s !== END && s !== FREE; n++) {
    if (s >= nSec || n >= nSec) bad('DIFAT chain');
    const o = (s + 1) * ssz;
    for (let i = 0; i < ssz / 4 - 1; i++) fatIds.push(u32(o + i * 4));
    s = u32(o + ssz - 4);
  }
  const nFat = u32(0x2c);
  if (nFat > fatIds.length) bad('FAT count');
  const fat = new Uint32Array((nFat * ssz) / 4).fill(FREE);
  for (let i = 0; i < nFat; i++) {
    const id = fatIds[i]!;
    if (id >= nSec) bad('FAT sector');
    fat.set(words(sector(id)), (i * ssz) / 4);
  }

  /** Concatenate a chain into `size` bytes (or the whole chain when size < 0). `used` rejects loops and cross-links. */
  const follow = (
    start: number,
    size: number,
    table: Uint32Array,
    used: Uint8Array,
    unit: number,
    get: (s: number) => Uint8Array,
  ): Uint8Array => {
    const parts: Uint8Array[] = [];
    let total = 0;
    for (let s = start; s !== END && (size < 0 || total < size); ) {
      if (s >= used.length || used[s]) bad('sector chain');
      used[s] = 1;
      const p = get(s);
      parts.push(p);
      total += unit;
      s = table[s] ?? END;
    }
    if (size >= 0 && total < size) bad('stream shorter than its size');
    const out = new Uint8Array(size < 0 ? total : size);
    let o = 0;
    for (const p of parts) {
      const n = Math.min(p.length, out.length - o);
      if (n <= 0) break;
      out.set(p.subarray(0, n), o);
      o += n;
    }
    return out;
  };
  const used = new Uint8Array(Math.min(nSec, fat.length));
  const chain = (start: number, size: number): Uint8Array => follow(start, size, fat, used, ssz, sector);

  const dir = chain(u32(0x30), -1);
  const nEntries = dir.length >>> 7;
  const ddv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
  const e32 = (id: number, o: number): number => ddv.getUint32(id * 128 + o, true);
  const size = (id: number): number => {
    if (major === 4 && e32(id, 124)) bad('stream too large');
    return e32(id, 120);
  };
  if (!nEntries || dir[66] !== 5) bad('no root entry');

  let mini: { data: Uint8Array; fat: Uint32Array; used: Uint8Array } | undefined;
  const miniStream = (): NonNullable<typeof mini> => {
    if (!mini) {
      const t = words(chain(u32(0x3c), -1));
      const rootSize = size(0);
      if (rootSize > bytes.length) bad('mini stream size');
      const data = chain(e32(0, 116), rootSize);
      mini = { data, fat: t, used: new Uint8Array(Math.min(t.length, data.length >>> 6)) };
    }
    return mini;
  };

  const out = new Map<string, () => Uint8Array>();
  const seen = new Uint8Array(nEntries);
  seen[0] = 1;
  const stack: [number, string][] = [[e32(0, 76), '']];
  while (stack.length) {
    const [id, prefix] = stack.pop()!;
    if (id === NONE) continue;
    if (id >= nEntries || seen[id]) bad('directory tree');
    seen[id] = 1;
    const o = id * 128;
    const chars = Math.min(32, ddv.getUint16(o + 64, true) >>> 1) - 1;
    let name = '';
    for (let i = 0; i < chars; i++) name += String.fromCharCode(ddv.getUint16(o + i * 2, true));
    stack.push([e32(id, 68), prefix], [e32(id, 72), prefix]);
    const type = dir[o + 66];
    if (type === 1) stack.push([e32(id, 76), `${prefix}${name}/`]);
    else if (type === 2) {
      const read = (): Uint8Array => {
        const n = size(id);
        const start = e32(id, 116);
        if (n >= MINI_CUTOFF) {
          if (n > bytes.length) bad('stream size');
          return chain(start, n);
        }
        const m = miniStream();
        if (n > m.data.length) bad('stream size');
        return follow(start, n, m.fat, m.used, 64, (s) => m.data.subarray(s * 64, s * 64 + 64));
      };
      let cached: Uint8Array | undefined;
      out.set(prefix + name, () => (cached ??= read()));
    }
  }
  return out;
}

/** Read every stream of a CFB file: path → bytes ('EncryptionInfo', 'Storage/Stream', …). */
export function readCfb(bytes: Uint8Array): Map<string, Uint8Array> {
  const out = new Map<string, Uint8Array>();
  for (const [path, read] of openCfb(bytes)) out.set(path, read());
  return out;
}

/** A stream to write; `/` in the name creates (nested) storages. */
export interface CfbEntry {
  readonly name: string;
  readonly data: Uint8Array;
}

interface Node {
  readonly name: string;
  readonly kids: Node[];
  data?: Uint8Array;
  left: number;
  right: number;
  child: number;
  red: boolean;
  start: number;
}

/** Same order MS-CFB requires for siblings: shorter names first, then case-insensitive code units. */
function compare(a: Node, b: Node): number {
  if (a.name.length !== b.name.length) return a.name.length - b.name.length;
  const x = a.name.toUpperCase();
  const y = b.name.toUpperCase();
  return x < y ? -1 : x > y ? 1 : 0;
}

/** Write a version 3 compound file holding the given streams. */
export function writeCfb(entries: readonly CfbEntry[]): Uint8Array {
  const node = (name: string): Node => {
    if (!name || name.length > 31 || /[/\\:!]/.test(name)) throw new InvalidFileError(`Invalid compound file entry name "${name}"`);
    return { name, kids: [], left: NONE, right: NONE, child: NONE, red: false, start: END };
  };
  const root = node('Root Entry');
  for (const e of entries) {
    let at = root;
    const parts = e.name.split('/');
    parts.forEach((part, i) => {
      const last = i === parts.length - 1;
      let next = at.kids.find((k) => k.name.toUpperCase() === part.toUpperCase());
      if (next && (last || next.data)) throw new InvalidFileError(`Duplicate compound file entry "${e.name}"`);
      if (!next) at.kids.push((next = node(part)));
      if (last) next.data = e.data;
      at = next;
    });
  }

  // Flatten (root = 0) and give each storage a balanced red-black sibling tree.
  const nodes: Node[] = [root];
  const balance = (list: Node[], lo: number, hi: number, depth: number, full: number): number => {
    if (lo > hi) return NONE;
    const mid = (lo + hi) >>> 1;
    const n = list[mid]!;
    n.red = depth >= full;
    n.left = balance(list, lo, mid - 1, depth + 1, full);
    n.right = balance(list, mid + 1, hi, depth + 1, full);
    return nodes.indexOf(n);
  };
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i]!;
    const kids = n.kids.sort(compare);
    for (const k of kids) nodes.push(k);
    n.child = balance(kids, 0, kids.length - 1, 0, 31 - Math.clz32(kids.length + 1));
  }

  // Mini stream for small streams, regular sectors for the rest.
  const miniFat: number[] = [];
  const miniParts: Uint8Array[] = [];
  const big: Node[] = [];
  for (const n of nodes) {
    const d = n.data;
    if (!d || !d.length) continue;
    if (d.length >= MINI_CUTOFF) {
      big.push(n);
      continue;
    }
    n.start = miniFat.length;
    const count = Math.ceil(d.length / 64);
    for (let i = 1; i < count; i++) miniFat.push(n.start + i);
    miniFat.push(END);
    miniParts.push(d, new Uint8Array(count * 64 - d.length));
  }
  const secs = (n: number): number => Math.ceil(n / 512);
  const miniBytes = miniFat.length * 64;
  // Contiguous runs of sectors after the FAT/DIFAT sectors.
  const runs: { len: number; start: number; data: Uint8Array[] }[] = [];
  const add = (len: number, data: Uint8Array[]): { start: number } => {
    const run = { len, start: END, data };
    if (len) runs.push(run);
    return run;
  };
  const miniFatBytes = new Uint8Array(miniFat.length * 4);
  const mdv = new DataView(miniFatBytes.buffer);
  miniFat.forEach((v, i) => mdv.setUint32(i * 4, v, true));
  const miniFatRun = add(miniFatBytes.length, [miniFatBytes]);
  const dirBytes = new Uint8Array(secs(nodes.length * 128) * 512);
  const dirRun = add(dirBytes.length, [dirBytes]);
  const miniRun = add(miniBytes, miniParts);
  const bigRuns = big.map((n) => add(n.data!.length, [n.data!]));

  const dataSecs = runs.reduce((s, r) => s + secs(r.len), 0);
  let nFat = 1;
  let nDifat: number;
  for (;;) {
    nDifat = nFat > 109 ? Math.ceil((nFat - 109) / 127) : 0;
    if (nFat * 128 >= dataSecs + nFat + nDifat) break;
    nFat++;
  }
  const total = nFat + nDifat + dataSecs;
  const out = new Uint8Array((total + 1) * 512);
  const dv = new DataView(out.buffer);
  const put = (o: number, v: number): void => dv.setUint32(o, v, true);
  const fatAt = (s: number): number => 512 * (1 + Math.floor(s / 128)) + (s % 128) * 4;
  for (let s = 0; s < nFat * 128; s++) put(fatAt(s), s < nFat ? 0xfffffffd : s < nFat + nDifat ? 0xfffffffc : FREE);
  let next = nFat + nDifat;
  for (const r of runs) {
    r.start = next;
    const n = secs(r.len);
    for (let i = 0; i < n; i++) put(fatAt(next + i), i === n - 1 ? END : next + i + 1);
    let o = (next + 1) * 512;
    for (const d of r.data) {
      out.set(d, o);
      o += d.length;
    }
    next += n;
  }
  big.forEach((n, i) => (n.start = bigRuns[i]!.start));

  // Header.
  out.set(MAGIC);
  dv.setUint16(0x18, 0x3e, true);
  dv.setUint16(0x1a, 3, true);
  dv.setUint16(0x1c, 0xfffe, true);
  dv.setUint16(0x1e, 9, true);
  dv.setUint16(0x20, 6, true);
  put(0x2c, nFat);
  put(0x30, dirRun.start);
  put(0x38, MINI_CUTOFF);
  put(0x3c, miniFatRun.start);
  put(0x40, secs(miniFatBytes.length));
  put(0x44, nDifat ? nFat : END);
  put(0x48, nDifat);
  for (let i = 0; i < 109; i++) put(0x4c + i * 4, i < nFat ? i : FREE);
  for (let d = 0; d < nDifat; d++) {
    const o = (nFat + d + 1) * 512;
    for (let i = 0; i < 127; i++) {
      const id = 109 + d * 127 + i;
      put(o + i * 4, id < nFat ? id : FREE);
    }
    put(o + 508, d === nDifat - 1 ? END : nFat + d + 1);
  }

  // Directory.
  const ddv = new DataView(dirBytes.buffer);
  for (let i = 0; i < dirBytes.length / 128; i++) {
    const o = i * 128;
    const n = nodes[i];
    ddv.setUint32(o + 68, n ? n.left : NONE, true);
    ddv.setUint32(o + 72, n ? n.right : NONE, true);
    ddv.setUint32(o + 76, n ? n.child : NONE, true);
    if (!n) continue;
    for (let c = 0; c < n.name.length; c++) ddv.setUint16(o + c * 2, n.name.charCodeAt(c), true);
    ddv.setUint16(o + 64, (n.name.length + 1) * 2, true);
    dirBytes[o + 66] = i === 0 ? 5 : n.data ? 2 : 1;
    dirBytes[o + 67] = n.red ? 0 : 1;
    if (i === 0) {
      ddv.setUint32(o + 116, miniRun.start, true);
      ddv.setUint32(o + 120, miniBytes, true);
    } else if (n.data) {
      ddv.setUint32(o + 116, n.start, true);
      ddv.setUint32(o + 120, n.data.length, true);
    }
  }
  // The directory was copied into `out` before it was filled: copy it again.
  out.set(dirBytes, (dirRun.start + 1) * 512);
  return out;
}
