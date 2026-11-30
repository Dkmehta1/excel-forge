/**
 * Streaming helpers for the two parts that can be huge: worksheets (`<sheetData>`) and the shared
 * strings table. Decompressed bytes arrive in chunks, are decoded incrementally and handed on in
 * blocks of complete rows / `<si>` items. The whole part never exists as one byte array or one
 * string, so sheets far beyond the JS engine's maximum string length (~512 MB in V8) can be read,
 * and peak memory is the parsed model plus a few MB of buffer.
 */
import { InvalidFileError, LimitExceededError } from '../core/errors';
import { decodeXstring } from '../xml/escape';
import { CLOSE, END, OPEN, XmlTokenizer } from '../xml/tokenizer';
import type { TokenizerLimits } from '../xml/tokenizer';

/** Characters accumulated before a block is scanned (amortises per-block overhead). */
const BATCH_CHARS = 4 << 20;

/** Decode UTF-8 chunks into strings of at least `batch` characters (except the last). */
export async function* decodeBatches(chunks: AsyncIterable<Uint8Array>, batch: number = BATCH_CHARS): AsyncGenerator<string> {
  const dec = new TextDecoder('utf-8');
  let parts: string[] = [];
  let len = 0;
  for await (const chunk of chunks) {
    const s = dec.decode(chunk, { stream: true });
    if (!s) continue;
    parts.push(s);
    len += s.length;
    if (len >= batch) {
      yield parts.length === 1 ? (parts[0] as string) : parts.join('');
      parts = [];
      len = 0;
    }
  }
  const last = dec.decode();
  if (last) parts.push(last);
  if (parts.length) yield parts.join('');
}

const isNameEnd = (c: number): boolean => c === 32 || c === 9 || c === 10 || c === 13 || c === 62 /* > */ || c === 47 /* / */;

/** Locate the `<sheetData>` start tag. `undefined` until enough text has arrived. */
export function sheetDataStart(src: string): { prefix: string; lt: number; from: number; selfClosing: boolean } | undefined {
  for (let i = src.indexOf('sheetData'); i >= 0; i = src.indexOf('sheetData', i + 9)) {
    let lt = i - 1;
    while (lt >= 0 && src.charCodeAt(lt) !== 60 && i - lt < 64) lt--;
    if (lt < 0 || src.charCodeAt(lt) !== 60) continue;
    const prefix = src.slice(lt + 1, i);
    if (prefix !== '' && !/^[A-Za-z_][\w.-]*:$/.test(prefix)) continue;
    if (i + 9 >= src.length) return undefined; // need more data
    if (!isNameEnd(src.charCodeAt(i + 9))) continue;
    const gt = src.indexOf('>', i);
    if (gt < 0) return undefined; // need more data
    return { prefix, lt, from: gt + 1, selfClosing: src.charCodeAt(gt - 1) === 47 };
  }
  return undefined;
}

/** Index of the last `<row` start tag in src (a safe cut: everything before it is complete rows). */
export function lastRowStart(src: string, prefix: string): number {
  const tag = `<${prefix}row`;
  for (let i = src.lastIndexOf(tag); i > 0; i = src.lastIndexOf(tag, i - 1)) {
    if (i + tag.length < src.length && isNameEnd(src.charCodeAt(i + tag.length))) return i;
  }
  return -1;
}

/** The document's root start tag (e.g. `<worksheet xmlns=...>`), skipping the prolog. */
export function rootStartTag(head: string): string {
  let i = 0;
  for (;;) {
    const lt = head.indexOf('<', i);
    if (lt < 0) throw new InvalidFileError('Worksheet has no root element');
    const c = head.charCodeAt(lt + 1);
    if (c === 63 /* ? */) {
      i = head.indexOf('?>', lt) + 2;
      if (i < 2) throw new InvalidFileError('Unterminated processing instruction');
      continue;
    }
    if (c === 33 /* ! */) {
      // Comments are skipped; a DOCTYPE is passed through so the tokenizer can refuse it.
      if (!head.startsWith('<!--', lt)) return head.slice(lt, head.indexOf('>', lt) + 1);
      i = head.indexOf('-->', lt) + 3;
      if (i < 3) throw new InvalidFileError('Unterminated comment');
      continue;
    }
    let q = 0; // quote-aware scan for the closing '>'
    for (let p = lt + 1; p < head.length; p++) {
      const d = head.charCodeAt(p);
      if (q) {
        if (d === q) q = 0;
      } else if (d === 34 || d === 39) q = d;
      else if (d === 62) return head.slice(lt, p + 1);
    }
    throw new InvalidFileError('Unterminated root element');
  }
}

/** Qualified name of a start tag such as `<x:worksheet a="1">`. */
export function tagName(startTag: string): string {
  let e = 1;
  while (e < startTag.length && !isNameEnd(startTag.charCodeAt(e))) e++;
  return startTag.slice(1, e);
}

export interface SheetStreamHandlers {
  /** Everything before `<sheetData`; called once, before any `rows` call. */
  head(xml: string, prefix: string): void | Promise<void>;
  /** Complete rows in `src.slice(0, to)` (content of sheetData, no wrapper). */
  rows(src: string, to: number, prefix: string): void;
}

export interface SheetStreamResult {
  /** False when the part has no `<sheetData>`; `rest` is then the whole document. */
  readonly found: boolean;
  /** Text after `</sheetData>` (merges, hyperlinks, tables...), or the whole document. */
  readonly rest: string;
}

/** Stream a worksheet part: head → blocks of rows → tail, never holding the whole XML. */
export async function streamSheetXml(chunks: AsyncIterable<Uint8Array>, h: SheetStreamHandlers, batch: number = BATCH_CHARS): Promise<SheetStreamResult> {
  let buffer = '';
  let prefix: string | null = null;
  let done = false;
  const tail: string[] = [];
  for await (const text of decodeBatches(chunks, batch)) {
    if (done) {
      tail.push(text);
      continue;
    }
    buffer = buffer ? buffer + text : text;
    if (prefix === null) {
      const at = sheetDataStart(buffer);
      if (!at) continue;
      prefix = at.prefix;
      await h.head(buffer.slice(0, at.lt), prefix);
      buffer = buffer.slice(at.from);
      if (at.selfClosing) {
        done = true;
        tail.push(buffer);
        buffer = '';
        continue;
      }
    }
    const endTag = `</${prefix}sheetData>`;
    const endAt = buffer.indexOf(endTag);
    if (endAt >= 0) {
      h.rows(buffer, endAt, prefix);
      tail.push(buffer.slice(endAt + endTag.length));
      buffer = '';
      done = true;
      continue;
    }
    const cut = lastRowStart(buffer, prefix);
    if (cut > 0) {
      h.rows(buffer, cut, prefix);
      buffer = buffer.slice(cut);
    }
  }
  if (prefix === null) return { found: false, rest: buffer };
  if (!done) throw new InvalidFileError('Unterminated <sheetData>');
  return { found: true, rest: tail.join('') };
}

/**
 * Stream a shared strings part: `onItems` receives well-formed fragments `<sst>…complete <si>…</sst>`
 * in document order, each small enough to tokenize cheaply.
 */
export async function streamSharedStringsXml(chunks: AsyncIterable<Uint8Array>, onItems: (xml: string) => void, batch: number = BATCH_CHARS): Promise<void> {
  let buffer = '';
  let rootSeen = false;
  for await (const text of decodeBatches(chunks, batch)) {
    buffer = buffer ? buffer + text : text;
    if (!rootSeen) {
      let start: string;
      try {
        start = rootStartTag(buffer);
      } catch {
        continue; // root start tag not complete yet
      }
      if (start.startsWith('<!')) throw new InvalidFileError('DTD not allowed in shared strings');
      buffer = buffer.slice(buffer.indexOf(start) + start.length);
      rootSeen = true;
    }
    const cut = lastItemEnd(buffer);
    if (cut > 0) {
      onItems(`<sst>${buffer.slice(0, cut)}</sst>`);
      buffer = buffer.slice(cut);
    }
  }
  // Remainder: trailing self-closing <si/> items, maybe <extLst>, then the root close tag.
  const close = buffer.lastIndexOf('</');
  const rest = close >= 0 ? buffer.slice(0, close) : buffer;
  if (rest.trim()) onItems(`<sst>${rest}</sst>`);
}

const isNameChar = (c: number): boolean =>
  (c >= 97 && c <= 122) || (c >= 65 && c <= 90) || (c >= 48 && c <= 57) || c === 95 || c === 45 || c === 46;

/** Index just past the last `</si>` / `</x:si>` close tag, or -1. */
function lastItemEnd(src: string): number {
  for (let i = src.lastIndexOf('si>'); i >= 2; i = src.lastIndexOf('si>', i - 1)) {
    let k = i - 1;
    if (src.charCodeAt(k) === 58 /* : */) {
      k--;
      while (k >= 0 && isNameChar(src.charCodeAt(k))) k--;
    }
    if (k >= 1 && src.charCodeAt(k) === 47 /* / */ && src.charCodeAt(k - 1) === 60 /* < */) return i + 3;
  }
  return -1;
}

/**
 * Shared strings as plain text (rich-text runs joined, phonetic runs skipped), streamed.
 * Used by the values-only readers, which do not need fonts.
 */
export async function readPlainSharedStrings(
  chunks: AsyncIterable<Uint8Array>,
  limits: TokenizerLimits & { readonly maxSharedStrings: number },
): Promise<string[]> {
  const sst: string[] = [];
  await streamSharedStringsXml(chunks, (xml) => {
    const t = new XmlTokenizer(xml, limits);
    let cur: string | null = null;
    let skip = 0;
    for (let k = t.next(); k !== END; k = t.next()) {
      if (k === OPEN) {
        if (t.name === 'si') {
          if (sst.length >= limits.maxSharedStrings) throw new LimitExceededError(`More than ${limits.maxSharedStrings} shared strings`);
          if (t.selfClosing) sst.push('');
          else cur = '';
        } else if ((t.name === 'rPh' || t.name === 'phoneticPr') && !t.selfClosing) skip++;
        else if (t.name === 't' && cur !== null && skip === 0 && !t.selfClosing) cur += decodeXstring(t.readText());
      } else if (k === CLOSE) {
        if (t.name === 'si' && cur !== null) {
          sst.push(cur);
          cur = null;
        } else if (t.name === 'rPh' || t.name === 'phoneticPr') skip--;
      }
    }
  });
  return sst;
}
