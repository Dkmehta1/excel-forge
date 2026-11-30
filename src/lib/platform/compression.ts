/**
 * DEFLATE via the platform's Web Streams (`CompressionStream` / `DecompressionStream`).
 * Available in all modern browsers, Deno, Bun and Node >= 20.19. No dependency, no fallback code
 * in the default graph: when unavailable the writer falls back to STORE (always valid OOXML).
 *
 * ZIP entries need raw DEFLATE plus a CRC-32 of the uncompressed bytes. We run the native *gzip*
 * codec and use its framing: on write, the gzip trailer already contains the CRC (no CRC in JS);
 * on read, we wrap the raw data in a gzip header/trailer carrying the expected CRC and size, so the
 * native decoder verifies integrity for us.
 */
import { InvalidFileError, LimitExceededError, UnsupportedFeatureError } from '../core/errors';

type Bytes = Uint8Array<ArrayBuffer>;

export function hasCompressionStreams(): boolean {
  return typeof CompressionStream === 'function' && typeof DecompressionStream === 'function';
}

async function pump(
  transform: { writable: WritableStream<BufferSource>; readable: ReadableStream<Uint8Array> },
  input: readonly Uint8Array[],
  maxOutput: number,
): Promise<Uint8Array> {
  const writer = transform.writable.getWriter();
  // Do not await writes before reading: the readable side applies backpressure.
  for (const chunk of input) writer.write(chunk as Bytes).catch(() => undefined);
  writer.close().catch(() => undefined);

  const reader = transform.readable.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.length;
    if (total > maxOutput) {
      await reader.cancel().catch(() => undefined);
      throw new LimitExceededError(`Decompressed data exceeds the limit of ${maxOutput} bytes`);
    }
    chunks.push(value);
  }
  if (chunks.length === 1 && chunks[0]) return chunks[0];
  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.length;
  }
  return out;
}

function unsupported(): Promise<never> {
  return Promise.reject(new UnsupportedFeatureError('CompressionStream / DecompressionStream is not available'));
}

const u32 = (b: Uint8Array, i: number): number =>
  ((b[i] as number) | ((b[i + 1] as number) << 8) | ((b[i + 2] as number) << 16) | ((b[i + 3] as number) << 24)) >>> 0;

async function collect(readable: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  const reader = readable.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    total += value.length;
  }
  if (chunks.length === 1 && chunks[0]) return chunks[0];
  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.length;
  }
  return out;
}

/**
 * Raw DEFLATE data, CRC-32 and size of the concatenated chunks, all produced natively.
 * Pipelined: while chunk N is being compressed, the iterator generates chunk N+1.
 */
export async function deflateChunksWithCrc(
  chunks: Iterable<Uint8Array>,
): Promise<{ readonly deflated: Uint8Array; readonly crc: number; readonly size: number }> {
  if (!hasCompressionStreams()) return unsupported();
  const cs = new CompressionStream('gzip');
  const writer = cs.writable.getWriter();
  const output = collect(cs.readable);
  let size = 0;
  // Up to WINDOW chunks in flight: the native codec stays busy while JS generates the next chunk,
  // and memory stays bounded (WINDOW × chunk size) even for huge sheets.
  const WINDOW = 4;
  const inflight: Promise<void>[] = [];
  try {
    for (const chunk of chunks) {
      if (chunk.length === 0) continue;
      size += chunk.length;
      if (inflight.length >= WINDOW) await inflight.shift();
      inflight.push(writer.write(chunk as Bytes));
    }
    await Promise.all(inflight);
    await writer.close();
  } catch (e) {
    writer.abort(e).catch(() => undefined);
    output.catch(() => undefined);
    throw e;
  }
  const gz = await output;
  // CompressionStream writes a fixed 10-byte header (no FEXTRA/FNAME/FCOMMENT) and an 8-byte trailer.
  if (gz.length < 18 || gz[0] !== 0x1f || gz[1] !== 0x8b || gz[3] !== 0) {
    throw new UnsupportedFeatureError('Unexpected gzip framing from CompressionStream');
  }
  if (u32(gz, gz.length - 4) !== size >>> 0) throw new UnsupportedFeatureError('gzip size mismatch');
  return { deflated: gz.subarray(10, gz.length - 8), crc: u32(gz, gz.length - 8), size };
}
const GZIP_HEADER: Uint8Array = /* @__PURE__ */ new Uint8Array([0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 0xff]);

/**
 * Inflate raw DEFLATE data, verifying CRC-32 and size natively. Aborts as soon as the output grows
 * past `size` (zip-bomb defence: never inflate beyond the declared size).
 */
export async function inflateRawVerified(raw: Uint8Array, size: number, crc: number): Promise<Uint8Array> {
  if (!hasCompressionStreams()) return unsupported();
  const trailer = new Uint8Array(8);
  const v = new DataView(trailer.buffer);
  v.setUint32(0, crc, true);
  v.setUint32(4, size >>> 0, true);
  try {
    return await pump(new DecompressionStream('gzip'), [GZIP_HEADER, raw, trailer], size);
  } catch (e) {
    if (e instanceof LimitExceededError) throw e;
    throw new InvalidFileError(`Corrupt ZIP entry (bad DEFLATE data or CRC mismatch): ${e instanceof Error ? e.message : String(e)}`);
  }
}

/**
 * Inflate raw DEFLATE data chunk by chunk, with CRC-32 and size verified natively at the end.
 * Memory stays at a few chunks no matter how large the entry is. Output never exceeds `size`.
 */
export async function* inflateRawChunks(raw: Uint8Array, size: number, crc: number): AsyncGenerator<Uint8Array> {
  if (!hasCompressionStreams()) await unsupported();
  const ds = new DecompressionStream('gzip');
  const w = ds.writable.getWriter();
  const trailer = new Uint8Array(8);
  const tv = new DataView(trailer.buffer);
  tv.setUint32(0, crc, true);
  tv.setUint32(4, size >>> 0, true);
  // Feed compressed data in slices; the readable side applies backpressure.
  const feeding = (async () => {
    await w.write(GZIP_HEADER as Bytes);
    const SLICE = 1 << 20;
    for (let i = 0; i < raw.length; i += SLICE) await w.write(raw.subarray(i, i + SLICE) as Bytes);
    await w.write(trailer);
    await w.close();
  })();
  feeding.catch(() => undefined); // errors surface on the reader side
  // Read-ahead buffer: decompression keeps running (off-thread where the platform allows) while
  // the caller parses the previous block, instead of stalling on every read.
  const ahead = ds.readable.pipeThrough(new TransformStream<Uint8Array, Uint8Array>(undefined, undefined, new CountQueuingStrategy({ highWaterMark: 64 })));
  const r = ahead.getReader();
  let total = 0;
  try {
    for (;;) {
      const { done, value } = await r.read();
      if (done) break;
      total += value.length;
      if (total > size) throw new LimitExceededError('ZIP entry inflates beyond its declared size');
      yield value;
    }
  } catch (e) {
    await r.cancel().catch(() => undefined);
    if (e instanceof LimitExceededError) throw e;
    throw new InvalidFileError(`Corrupt ZIP entry (bad DEFLATE data or CRC mismatch): ${e instanceof Error ? e.message : String(e)}`);
  } finally {
    // Also runs when the consumer stops early: stop decompressing what nobody will read.
    await r.cancel().catch(() => undefined);
  }
}
