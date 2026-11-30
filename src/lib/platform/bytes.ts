/** Byte helpers shared by every layer. No Node or DOM-only APIs. */

/** Anything the reader accepts as workbook input. */
export type BinaryInput = Uint8Array | ArrayBuffer | ArrayBufferView | Blob;

const encoder: TextEncoder = /* @__PURE__ */ new TextEncoder();

export function utf8Encode(text: string): Uint8Array {
  return encoder.encode(text);
}

export function utf8Decode(bytes: Uint8Array): string {
  // A fresh decoder per call: no shared streaming state, BOM stripped.
  return new TextDecoder('utf-8').decode(bytes);
}

/** Concatenate chunks without spreading (safe for any number of chunks). */
export function concatBytes(chunks: readonly Uint8Array[]): Uint8Array {
  let total = 0;
  for (const c of chunks) total += c.length;
  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.length;
  }
  return out;
}

/** Normalise any supported binary input to a Uint8Array (no copy when possible). */
export async function toBytes(input: BinaryInput): Promise<Uint8Array> {
  if (input instanceof Uint8Array) return input;
  if (input instanceof ArrayBuffer) return new Uint8Array(input);
  if (ArrayBuffer.isView(input)) return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
  if (typeof Blob !== 'undefined' && input instanceof Blob) return new Uint8Array(await input.arrayBuffer());
  throw new TypeError('Unsupported input: expected Uint8Array, ArrayBuffer, typed array or Blob');
}
