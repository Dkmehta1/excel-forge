import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import * as SheetCfb from 'cfb';
import { readCfb, writeCfb } from '../src/lib/cfb/index';
import { InvalidFileError } from '../src/lib/core/errors';

interface SheetJsCfb {
  read(data: Uint8Array, opts: { type: 'buffer' }): { FullPaths: string[]; FileIndex: { type: number; content?: ArrayLike<number> }[] };
}
const CFB = SheetCfb as unknown as SheetJsCfb;
const END = 0xfffffffe;
const FREE = 0xffffffff;
const NONE = 0xffffffff;

const excelFile = new Uint8Array(readFileSync(new URL('./fixtures/enc-agile-excel.xlsx', import.meta.url)));
const pattern = (n: number, seed = 1): Uint8Array => Uint8Array.from({ length: n }, (_, i) => (i * 31 + seed * 7 + (i >> 9)) & 255);

/** Streams as SheetJS's independent CFB reader sees them (root prefix stripped). */
function sheetJsStreams(bytes: Uint8Array): Map<string, Uint8Array> {
  const f = CFB.read(bytes, { type: 'buffer' });
  const out = new Map<string, Uint8Array>();
  f.FileIndex.forEach((e, i) => {
    if (e.type === 2) out.set(f.FullPaths[i]!.replace(/^[^/]*\//, ''), Uint8Array.from(e.content ?? []));
  });
  return out;
}

/** Hand-built version 4 file (4096-byte sectors): one regular stream and one mini stream. */
function v4File(big: Uint8Array, small: Uint8Array): Uint8Array {
  const S = 4096;
  const out = new Uint8Array(S * 8);
  const dv = new DataView(out.buffer);
  const u32 = (o: number, v: number): void => dv.setUint32(o, v, true);
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  dv.setUint16(0x18, 0x3e, true);
  dv.setUint16(0x1a, 4, true);
  dv.setUint16(0x1c, 0xfffe, true);
  dv.setUint16(0x1e, 12, true);
  dv.setUint16(0x20, 6, true);
  u32(0x28, 1);
  u32(0x2c, 1);
  u32(0x30, 1);
  u32(0x38, 4096);
  u32(0x3c, 2);
  u32(0x40, 1);
  u32(0x44, END);
  for (let i = 0; i < 109; i++) u32(0x4c + i * 4, i === 0 ? 0 : FREE);
  // sectors: 0 FAT, 1 directory, 2 mini FAT, 3 mini stream, 4-6 big stream
  [0xfffffffd, END, END, END, 5, 6, END].forEach((v, i) => u32(S + i * 4, v));
  for (let i = 7; i < 1024; i++) u32(S + i * 4, FREE);
  const entry = (i: number, name: string, type: number, right: number, child: number, start: number, size: number): void => {
    const o = 2 * S + i * 128;
    for (let c = 0; c < name.length; c++) dv.setUint16(o + c * 2, name.charCodeAt(c), true);
    dv.setUint16(o + 64, (name.length + 1) * 2, true);
    out[o + 66] = type;
    out[o + 67] = 1;
    u32(o + 68, NONE);
    u32(o + 72, right);
    u32(o + 76, child);
    u32(o + 116, start);
    u32(o + 120, size);
  };
  entry(0, 'Root Entry', 5, NONE, 1, 3, Math.ceil(small.length / 64) * 64);
  entry(1, 'Big', 2, 2, NONE, 4, big.length);
  entry(2, 'Small', 2, NONE, NONE, 0, small.length);
  const miniSecs = Math.ceil(small.length / 64);
  for (let i = 0; i < 1024; i++) u32(3 * S + i * 4, i < miniSecs - 1 ? i + 1 : i === miniSecs - 1 ? END : FREE);
  out.set(small, 4 * S);
  out.set(big, 5 * S);
  return out;
}

describe('readCfb', () => {
  it('reads the streams of a real Excel encrypted file, matching SheetJS', () => {
    const streams = readCfb(excelFile);
    expect([...streams.keys()].sort()).toEqual(
      [
        'EncryptedPackage',
        'EncryptionInfo',
        '\u0006DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace',
        '\u0006DataSpaces/DataSpaceMap',
        '\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary',
        '\u0006DataSpaces/Version',
      ].sort(),
    );
    for (const [path, data] of sheetJsStreams(excelFile)) expect(streams.get(path), path).toEqual(data);
  });

  it('reads version 4 files (4096-byte sectors)', () => {
    const big = pattern(10000);
    const small = pattern(100, 2);
    const streams = readCfb(v4File(big, small));
    expect(streams.get('Big')).toEqual(big);
    expect(streams.get('Small')).toEqual(small);
  });

  it('rejects malformed files with InvalidFileError instead of hanging', () => {
    const base = writeCfb([{ name: 'Big', data: pattern(10000) }]);
    // layout: sector 0 FAT, 1 directory, 2.. stream
    const mutate = (f: (dv: DataView) => void): Uint8Array => {
      const b = base.slice();
      f(new DataView(b.buffer));
      return b;
    };
    const cases = [
      new Uint8Array(100),
      base.subarray(0, 1500),
      mutate((dv) => dv.setUint32(512 + 2 * 4, 2, true)), // FAT self-loop
      mutate((dv) => dv.setUint32(512 + 3 * 4, 2, true)), // FAT loop back
      mutate((dv) => dv.setUint32(1024 + 128 + 72, 0, true)), // directory cycle to root
      mutate((dv) => dv.setUint32(1024 + 128 + 120, 0x7fffffff, true)), // size beyond the file
      mutate((dv) => dv.setUint32(1024 + 128 + 116, 0x10000, true)), // start beyond the file
      mutate((dv) => dv.setUint32(0x2c, 0x7fffffff, true)), // absurd FAT count
      mutate((dv) => (dv.setUint32(0x44, 0, true), dv.setUint32(0x2c, 200, true))), // DIFAT chain into the FAT
      mutate((dv) => (dv.setUint32(0x44, 2, true), dv.setUint32(3 * 512 - 4, 2, true))), // DIFAT self-loop
      mutate((dv) => dv.setUint16(0x1e, 10, true)), // bad sector shift
    ];
    cases.forEach((c, i) => expect(() => readCfb(c), `case ${i}`).toThrow(InvalidFileError));
    expect(readCfb(base).get('Big')).toEqual(pattern(10000));
  });
});

describe('writeCfb', () => {
  it('round-trips streams of every size class and nested storages (also read by SheetJS)', () => {
    const entries = [0, 1, 63, 64, 65, 4095, 4096, 4097, 100_000].map((n, i) => ({ name: `S${i}`, data: pattern(n, i) }));
    entries.push({ name: 'Store/Inner/Deep', data: pattern(700, 9) }, { name: 'Store/Big', data: pattern(9000, 10) }, { name: '\u0006Odd Name', data: pattern(5, 11) });
    const file = writeCfb(entries);
    const mine = readCfb(file);
    const theirs = sheetJsStreams(file);
    for (const e of entries) {
      expect(mine.get(e.name), e.name).toEqual(e.data);
      expect(theirs.get(e.name), e.name).toEqual(e.data);
    }
    expect(mine.size).toBe(entries.length);
  });

  it('builds valid red-black sibling trees in MS-CFB order', () => {
    const names = Array.from({ length: 23 }, (_, i) => `n${'x'.repeat(i % 5)}${i}`);
    const file = writeCfb(names.map((name) => ({ name, data: pattern(10) })));
    const dv = new DataView(file.buffer);
    const dirStart = dv.getUint32(0x30, true);
    const at = (id: number): number => (dirStart + 1) * 512 + id * 128;
    const name = (id: number): string => {
      let s = '';
      for (let i = 0; i < dv.getUint16(at(id) + 64, true) / 2 - 1; i++) s += String.fromCharCode(dv.getUint16(at(id) + i * 2, true));
      return s;
    };
    const order: string[] = [];
    const blackHeights = new Set<number>();
    const walk = (id: number, blacks: number, parentRed: boolean): void => {
      if (id === NONE) return void blackHeights.add(blacks);
      const red = file[at(id) + 66 + 1] === 0;
      expect(red && parentRed).toBe(false);
      walk(dv.getUint32(at(id) + 68, true), blacks + (red ? 0 : 1), red);
      order.push(name(id));
      walk(dv.getUint32(at(id) + 72, true), blacks + (red ? 0 : 1), red);
    };
    walk(dv.getUint32(at(0) + 76, true), 0, false);
    expect(blackHeights.size).toBe(1);
    const sorted = [...names].sort((a, b) => a.length - b.length || (a.toUpperCase() < b.toUpperCase() ? -1 : 1));
    expect(order).toEqual(sorted);
  });

  it('uses DIFAT sectors for large files (> 109 FAT sectors)', () => {
    const big = pattern(8 * 1024 * 1024, 3);
    const file = writeCfb([{ name: 'Huge', data: big }, { name: 'Tiny', data: pattern(10) }]);
    expect(new DataView(file.buffer).getUint32(0x48, true)).toBeGreaterThan(0);
    expect(readCfb(file).get('Huge')).toEqual(big);
    expect(sheetJsStreams(file).get('Huge')!.length).toBe(big.length);
  });

  it('rejects invalid and duplicate names', () => {
    expect(() => writeCfb([{ name: 'x'.repeat(32), data: pattern(1) }])).toThrow(InvalidFileError);
    expect(() => writeCfb([{ name: 'A', data: pattern(1) }, { name: 'a', data: pattern(1) }])).toThrow(InvalidFileError);
    expect(() => writeCfb([{ name: 'A', data: pattern(1) }, { name: 'A/B', data: pattern(1) }])).toThrow(InvalidFileError);
  });
});
