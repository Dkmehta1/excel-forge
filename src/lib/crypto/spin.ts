/**
 * MS-OFFCRYPTO password "spin": H = hash(LE32(i) + H) repeated spinCount times (100 000 for Excel).
 * WebCrypto costs one async round trip per digest (seconds for 100 000), so SHA-512 and SHA-1 run here
 * as a single-block compression in plain JS; other hashes fall back to WebCrypto.
 */

let k512: Int32Array | undefined;

/** SHA-512 round constants + IV (hi, lo pairs), derived from prime roots instead of shipping 1.4 KB of hex. */
function constants(): Int32Array {
  if (!k512) {
    const iroot = (n: bigint, k: bigint): bigint => {
      let x = 1n << (BigInt(n.toString(2).length) / k + 1n);
      for (;;) {
        const y = ((k - 1n) * x + n / x ** (k - 1n)) / k;
        if (y >= x) return x;
        x = y;
      }
    };
    k512 = new Int32Array(176);
    for (let p = 2, i = 0; i < 80; p++) {
      let prime = true;
      for (let d = 2; d * d <= p; d++) if (p % d === 0) prime = false;
      if (!prime) continue;
      const set = (at: number, v: bigint): void => {
        k512![at] = Number((v >> 32n) & 0xffffffffn);
        k512![at + 1] = Number(v & 0xffffffffn);
      };
      set(i * 2, iroot(BigInt(p) << 192n, 3n));
      if (i < 8) set(160 + i * 2, iroot(BigInt(p) << 128n, 2n));
      i++;
    }
  }
  return k512;
}

// 64-bit rotate right of (h, l): high and low halves.
const rh = (h: number, l: number, n: number): number => (n < 32 ? (h >>> n) | (l << (32 - n)) : (l >>> (n - 32)) | (h << (64 - n)));
const rl = (h: number, l: number, n: number): number => (n < 32 ? (l >>> n) | (h << (32 - n)) : (h >>> (n - 32)) | (l << (64 - n)));
const C = 0x100000000;

function sha512(io: DataView, w: Int32Array): void {
  const K = constants();
  for (let i = 0; i < 32; i++) w[i] = io.getInt32(i * 4);
  for (let t = 32; t < 160; t += 2) {
    const h0 = w[t - 30]!, l0 = w[t - 29]!, h1 = w[t - 4]!, l1 = w[t - 3]!;
    const lo = ((rl(h0, l0, 1) ^ rl(h0, l0, 8) ^ ((l0 >>> 7) | (h0 << 25))) >>> 0) + ((rl(h1, l1, 19) ^ rl(h1, l1, 61) ^ ((l1 >>> 6) | (h1 << 26))) >>> 0) + (w[t - 31]! >>> 0) + (w[t - 13]! >>> 0);
    w[t + 1] = lo;
    w[t] = (rh(h0, l0, 1) ^ rh(h0, l0, 8) ^ (h0 >>> 7)) + (rh(h1, l1, 19) ^ rh(h1, l1, 61) ^ (h1 >>> 6)) + w[t - 32]! + w[t - 14]! + ((lo / C) | 0);
  }
  let ah = K[160]!, al = K[161]!, bh = K[162]!, bl = K[163]!, ch = K[164]!, cl = K[165]!, dh = K[166]!, dl = K[167]!;
  let eh = K[168]!, el = K[169]!, fh = K[170]!, fl = K[171]!, gh = K[172]!, gl = K[173]!, hh = K[174]!, hl = K[175]!;
  for (let t = 0; t < 160; t += 2) {
    const t1l = (hl >>> 0) + ((rl(eh, el, 14) ^ rl(eh, el, 18) ^ rl(eh, el, 41)) >>> 0) + (((el & fl) ^ (~el & gl)) >>> 0) + (K[t + 1]! >>> 0) + (w[t + 1]! >>> 0);
    const t1h = hh + (rh(eh, el, 14) ^ rh(eh, el, 18) ^ rh(eh, el, 41)) + ((eh & fh) ^ (~eh & gh)) + K[t]! + w[t]! + ((t1l / C) | 0);
    const t2l = ((rl(ah, al, 28) ^ rl(ah, al, 34) ^ rl(ah, al, 39)) >>> 0) + (((al & bl) ^ (al & cl) ^ (bl & cl)) >>> 0);
    const t2h = (rh(ah, al, 28) ^ rh(ah, al, 34) ^ rh(ah, al, 39)) + ((ah & bh) ^ (ah & ch) ^ (bh & ch));
    hh = gh; hl = gl; gh = fh; gl = fl; fh = eh; fl = el;
    let x = (dl >>> 0) + (t1l >>> 0);
    el = x | 0;
    eh = (dh + t1h + ((x / C) | 0)) | 0;
    dh = ch; dl = cl; ch = bh; cl = bl; bh = ah; bl = al;
    x = (t1l >>> 0) + t2l;
    al = x | 0;
    ah = (t1h + t2h + ((x / C) | 0)) | 0;
  }
  const s = [ah, al, bh, bl, ch, cl, dh, dl, eh, el, fh, fl, gh, gl, hh, hl];
  for (let i = 0; i < 16; i += 2) {
    const lo = (K[161 + i]! >>> 0) + (s[i + 1]! >>> 0);
    io.setInt32(4 + i * 4 + 4, lo | 0);
    io.setInt32(4 + i * 4, (K[160 + i]! + s[i]! + ((lo / C) | 0)) | 0);
  }
}

function sha1(io: DataView, w: Int32Array): void {
  for (let i = 0; i < 80; i++) {
    const x = i < 16 ? io.getInt32(i * 4) : w[i - 3]! ^ w[i - 8]! ^ w[i - 14]! ^ w[i - 16]!;
    w[i] = i < 16 ? x : (x << 1) | (x >>> 31);
  }
  const iv = [0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476, 0xc3d2e1f0];
  let [a, b, c, d, e] = iv as [number, number, number, number, number];
  for (let i = 0; i < 80; i++) {
    const f = i < 20 ? (b & c) | (~b & d) : i < 40 || i >= 60 ? b ^ c ^ d : (b & c) | (b & d) | (c & d);
    const k = i < 20 ? 0x5a827999 : i < 40 ? 0x6ed9eba1 : i < 60 ? 0x8f1bbcdc : 0xca62c1d6;
    const t = (((a << 5) | (a >>> 27)) + f + e + k + w[i]!) | 0;
    e = d; d = c; c = (b << 30) | (b >>> 2); b = a; a = t;
  }
  [a, b, c, d, e].forEach((v, i) => io.setInt32(4 + i * 4, (v + iv[i]!) | 0));
}

/** Run the spin loop on `h` (the hash of salt + password) and return the final hash. */
export async function spin(alg: string, h: Uint8Array, count: number): Promise<Uint8Array> {
  const n = h.length;
  const fast = alg === 'SHA-512' && n === 64 ? sha512 : alg === 'SHA-1' && n === 20 ? sha1 : undefined;
  const block = new Uint8Array(fast === sha512 ? 128 : fast ? 64 : 4 + n);
  const io = new DataView(block.buffer);
  block.set(h, 4);
  if (fast) {
    // One padded block: LE32(i) ‖ H ‖ 0x80 ‖ 0… ‖ bit length.
    block[4 + n] = 0x80;
    io.setUint16(block.length - 2, (4 + n) * 8);
  }
  const w = new Int32Array(160);
  for (let i = 0; i < count; i++) {
    io.setUint32(0, i, true);
    if (fast) fast(io, w);
    else block.set(new Uint8Array(await globalThis.crypto.subtle.digest(alg, block)), 4);
  }
  return block.slice(4, 4 + n);
}
