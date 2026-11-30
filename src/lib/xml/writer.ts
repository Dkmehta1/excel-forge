/**
 * Chunked XML sink: accumulates small strings and flushes them as UTF-8 chunks (~64 KB) so a
 * large sheet never becomes one giant JS string.
 */
import { concatBytes } from '../platform/bytes';
import { escapeAttr } from './escape';

export const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const FLUSH_AT = 256 * 1024;

export class XmlSink {
  private parts: string[] = [];
  private pending = 0;
  private readonly chunks: Uint8Array[] = [];
  private readonly encoder: TextEncoder = new TextEncoder();

  constructor(withDeclaration = true) {
    if (withDeclaration) this.raw(XML_DECLARATION);
  }

  /** Append already-escaped markup. */
  raw(s: string): void {
    this.parts.push(s);
    this.pending += s.length;
    if (this.pending >= FLUSH_AT) this.flush();
  }

  /** Append `<name a="1" …/>` or the opening tag, skipping undefined/false attributes. */
  open(name: string, attrs?: Attrs, selfClose = false): void {
    this.raw(`<${name}${formatAttrs(attrs)}${selfClose ? '/>' : '>'}`);
  }

  empty(name: string, attrs?: Attrs): void {
    this.open(name, attrs, true);
  }

  close(name: string): void {
    this.raw(`</${name}>`);
  }

  private flush(): void {
    if (this.parts.length === 0) return;
    this.chunks.push(this.encoder.encode(this.parts.join('')));
    this.parts = [];
    this.pending = 0;
  }

  /** True when at least one encoded chunk is ready to be taken. */
  get hasChunks(): boolean {
    return this.chunks.length > 0;
  }

  /** Hand over the encoded chunks produced so far (for pipelined compression). */
  *drain(): Generator<Uint8Array, void, undefined> {
    for (const c of this.chunks.splice(0)) yield c;
  }

  /** Flush everything and hand over all remaining chunks. */
  *drainAll(): Generator<Uint8Array, void, undefined> {
    this.flush();
    yield* this.drain();
  }

  finish(): Uint8Array {
    this.flush();
    return this.chunks.length === 1 && this.chunks[0] ? this.chunks[0] : concatBytes(this.chunks);
  }
}

export type AttrValue = string | number | boolean | undefined | null;
export type Attrs = Readonly<Record<string, AttrValue>>;

/** ` a="1" b="x"`; `true` → "1", `false`/`undefined`/`null` omitted. Insertion order kept. */
export function formatAttrs(attrs?: Attrs): string {
  if (!attrs) return '';
  let out = '';
  for (const key of Object.keys(attrs)) {
    const v = attrs[key];
    if (v === undefined || v === null || v === false) continue;
    out += ` ${key}="${v === true ? '1' : typeof v === 'number' ? String(v) : escapeAttr(v)}"`;
  }
  return out;
}
