/**
 * Minimal synchronous PNG encoder for demo images (logos, thumbnails). Uses stored (uncompressed)
 * zlib blocks — the XLSX ZIP layer compresses the media part anyway.
 */
type RGBA = readonly [number, number, number, number];

let crcTable: Uint32Array | undefined;
function crc32(data: Uint8Array): number {
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      crcTable[n] = c >>> 0;
    }
  }
  let c = 0xffffffff;
  for (const b of data) c = (crcTable[(c ^ b) & 0xff] as number) ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const v = new DataView(out.buffer);
  v.setUint32(0, data.length);
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
  out.set(data, 8);
  v.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
  return out;
}

function zlibStored(raw: Uint8Array): Uint8Array {
  const blocks = Math.max(1, Math.ceil(raw.length / 65535));
  const out = new Uint8Array(2 + raw.length + blocks * 5 + 4);
  out[0] = 0x78;
  out[1] = 0x01;
  let p = 2;
  for (let i = 0; i < blocks; i++) {
    const start = i * 65535;
    const len = Math.min(65535, raw.length - start);
    out[p] = i === blocks - 1 ? 1 : 0;
    out[p + 1] = len & 0xff;
    out[p + 2] = len >> 8;
    out[p + 3] = ~len & 0xff;
    out[p + 4] = (~len >> 8) & 0xff;
    out.set(raw.subarray(start, start + len), p + 5);
    p += 5 + len;
  }
  let a = 1;
  let b = 0;
  for (const x of raw) {
    a = (a + x) % 65521;
    b = (b + a) % 65521;
  }
  new DataView(out.buffer).setUint32(p, ((b << 16) | a) >>> 0);
  return out;
}

export function encodePng(width: number, height: number, pixel: (x: number, y: number) => RGBA): Uint8Array {
  const raw = new Uint8Array(height * (1 + width * 4));
  let p = 0;
  for (let y = 0; y < height; y++) {
    raw[p++] = 0; // filter: none
    for (let x = 0; x < width; x++) {
      const [r, g, b, al] = pixel(x, y);
      raw[p++] = r;
      raw[p++] = g;
      raw[p++] = b;
      raw[p++] = al;
    }
  }
  const ihdr = new Uint8Array(13);
  const v = new DataView(ihdr.buffer);
  v.setUint32(0, width);
  v.setUint32(4, height);
  ihdr.set([8, 6, 0, 0, 0], 8); // 8-bit RGBA
  const parts = [new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr), chunk('IDAT', zlibStored(raw)), chunk('IEND', new Uint8Array(0))];
  const out = new Uint8Array(parts.reduce((n, x) => n + x.length, 0));
  let o = 0;
  for (const x of parts) {
    out.set(x, o);
    o += x.length;
  }
  return out;
}

const hex = (h: string): [number, number, number] => [parseInt(h.slice(1, 3), 16), parseInt(h.slice(3, 5), 16), parseInt(h.slice(5, 7), 16)];

/** A simple company logo: rounded tile with a gradient, a ring and three rising bars. */
export function logoPng(size = 160, from = '#1F4E79', to = '#2E75B6'): Uint8Array {
  const [r1, g1, b1] = hex(from);
  const [r2, g2, b2] = hex(to);
  const rad = size * 0.18;
  return encodePng(size, size, (x, y) => {
    const cx = Math.min(Math.max(x, rad), size - rad);
    const cy = Math.min(Math.max(y, rad), size - rad);
    if (Math.hypot(x - cx, y - cy) > rad) return [0, 0, 0, 0];
    const t = (x + y) / (2 * size);
    let px: RGBA = [r1 + (r2 - r1) * t, g1 + (g2 - g1) * t, b1 + (b2 - b1) * t, 255];
    const d = Math.hypot(x - size * 0.5, y - size * 0.5);
    if (d > size * 0.3 && d < size * 0.36) px = [255, 255, 255, 255];
    const bars = [[0.38, 0.6], [0.47, 0.5], [0.56, 0.4]] as const;
    for (const [bx, top] of bars) if (x > size * bx && x < size * (bx + 0.07) && y > size * top && y < size * 0.66) px = [255, 214, 102, 255];
    return px;
  });
}

const SHAPES = ['circle', 'square', 'triangle', 'diamond'] as const;

/** A product thumbnail: colored background with a simple white glyph. */
export function thumbnailPng(color: string, shape: number, size = 64): Uint8Array {
  const [r, g, b] = hex(color);
  const kind = SHAPES[shape % SHAPES.length];
  const c = size / 2;
  return encodePng(size, size, (x, y) => {
    const dx = x - c;
    const dy = y - c;
    const inside =
      kind === 'circle' ? Math.hypot(dx, dy) < size * 0.28
      : kind === 'square' ? Math.abs(dx) < size * 0.24 && Math.abs(dy) < size * 0.24
      : kind === 'triangle' ? dy < size * 0.22 && dy > -size * 0.26 && Math.abs(dx) < (dy + size * 0.26) * 0.6
      : Math.abs(dx) + Math.abs(dy) < size * 0.3;
    return inside ? [255, 255, 255, 255] : [r, g, b, 255];
  });
}
