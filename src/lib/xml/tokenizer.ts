/**
 * Pull tokenizer for untrusted XML. Iterative (no recursion), linear time, no DTD support:
 * any `<!DOCTYPE` / `<!ENTITY` is rejected (blocks XXE and billion-laughs). Only the five
 * predefined entities and numeric character references are decoded.
 *
 * Elements and attributes are exposed by local name (prefix stripped) so files written with
 * `x:` prefixes (common from .NET generators) parse the same as unprefixed ones.
 */
import { LimitExceededError, SecurityError, XmlParseError } from '../core/errors';

export const END = 0;
export const OPEN = 1;
export const CLOSE = 2;
export const TEXT = 3;
export type TokenType = typeof END | typeof OPEN | typeof CLOSE | typeof TEXT;

export interface TokenizerLimits {
  readonly maxXmlDepth: number;
  readonly maxAttributes: number;
  readonly maxTextLength: number;
}

export type XmlAttrs = Record<string, string | undefined>;

function localName(qname: string): string {
  const i = qname.indexOf(':');
  return i < 0 ? qname : qname.slice(i + 1);
}

function isSpace(c: number): boolean {
  return c === 32 || c === 9 || c === 10 || c === 13;
}

function isValidCodePoint(cp: number): boolean {
  return (
    cp === 9 || cp === 10 || cp === 13 ||
    (cp >= 0x20 && cp <= 0xd7ff) ||
    (cp >= 0xe000 && cp <= 0xfffd) ||
    (cp >= 0x10000 && cp <= 0x10ffff)
  );
}

export function decodeEntities(s: string, position = 0): string {
  let amp = s.indexOf('&');
  if (amp < 0) return s;
  let out = '';
  let last = 0;
  while (amp >= 0) {
    const semi = s.indexOf(';', amp);
    if (semi < 0 || semi - amp > 12) throw new XmlParseError('Malformed entity reference', position + amp);
    const ent = s.slice(amp + 1, semi);
    let rep: string;
    if (ent === 'lt') rep = '<';
    else if (ent === 'gt') rep = '>';
    else if (ent === 'amp') rep = '&';
    else if (ent === 'quot') rep = '"';
    else if (ent === 'apos') rep = "'";
    else if (ent.charCodeAt(0) === 35 /* # */) {
      const hex = ent.charCodeAt(1) === 120 || ent.charCodeAt(1) === 88;
      const digits = ent.slice(hex ? 2 : 1);
      const cp = digits.length > 0 ? parseInt(digits, hex ? 16 : 10) : NaN;
      if (!Number.isFinite(cp) || !isValidCodePoint(cp) || !/^[0-9A-Fa-f]+$/.test(digits)) {
        throw new XmlParseError(`Invalid character reference &${ent};`, position + amp);
      }
      rep = String.fromCodePoint(cp);
    } else {
      // No DTD → no custom entities, ever.
      throw new XmlParseError(`Undefined entity &${ent};`, position + amp);
    }
    out += s.slice(last, amp) + rep;
    last = semi + 1;
    amp = s.indexOf('&', last);
  }
  return out + s.slice(last);
}

export class XmlTokenizer {
  /** Local name of the current element (OPEN / CLOSE). */
  name = '';
  /** Qualified name (with prefix) of the current OPEN element. */
  qname = '';
  /** Attributes of the current OPEN element, keyed by local name (and by qname when prefixed). */
  attrs: XmlAttrs = Object.create(null) as XmlAttrs;
  selfClosing = false;
  /** Decoded text of the current TEXT token. */
  text = '';
  /** Current nesting depth (after the current token). */
  depth = 0;

  private pos = 0;
  private readonly stack: string[] = [];
  private readonly src: string;
  private readonly limits: TokenizerLimits;

  constructor(src: string, limits: TokenizerLimits) {
    this.src = src;
    this.limits = limits;
  }

  next(): TokenType {
    const src = this.src;
    const len = src.length;
    for (;;) {
      if (this.pos >= len) {
        if (this.stack.length > 0) throw new XmlParseError(`Unclosed element <${this.stack[this.stack.length - 1]}>`, this.pos);
        return END;
      }
      const start = this.pos;
      if (src.charCodeAt(start) !== 60 /* < */) {
        let end = src.indexOf('<', start);
        if (end < 0) end = len;
        this.pos = end;
        if (this.stack.length === 0) continue; // whitespace outside the root
        const raw = src.slice(start, end);
        if (raw.length > this.limits.maxTextLength) throw new LimitExceededError('XML text node too large');
        this.text = decodeEntities(raw.includes('\r') ? raw.replace(/\r\n?/g, '\n') : raw, start);
        return TEXT;
      }

      const c1 = src.charCodeAt(start + 1);
      if (c1 === 63 /* ? */) {
        const end = src.indexOf('?>', start + 2);
        if (end < 0) throw new XmlParseError('Unterminated processing instruction', start);
        this.pos = end + 2;
        continue;
      }
      if (c1 === 33 /* ! */) {
        if (src.startsWith('<!--', start)) {
          const end = src.indexOf('-->', start + 4);
          if (end < 0) throw new XmlParseError('Unterminated comment', start);
          this.pos = end + 3;
          continue;
        }
        if (src.startsWith('<![CDATA[', start)) {
          const end = src.indexOf(']]>', start + 9);
          if (end < 0) throw new XmlParseError('Unterminated CDATA section', start);
          this.pos = end + 3;
          if (end - start - 9 > this.limits.maxTextLength) throw new LimitExceededError('XML CDATA too large');
          this.text = src.slice(start + 9, end);
          return TEXT;
        }
        throw new SecurityError('XML document type declarations (DTD / ENTITY) are not allowed');
      }

      if (c1 === 47 /* / */) {
        const end = src.indexOf('>', start + 2);
        if (end < 0) throw new XmlParseError('Unterminated closing tag', start);
        const qname = src.slice(start + 2, end).trim();
        const expected = this.stack.pop();
        if (expected !== qname) throw new XmlParseError(`Mismatched closing tag </${qname}>`, start);
        this.pos = end + 1;
        this.depth = this.stack.length;
        this.name = localName(qname);
        return CLOSE;
      }

      return this.readOpenTag(start);
    }
  }

  private readOpenTag(start: number): TokenType {
    const src = this.src;
    const len = src.length;
    let p = start + 1;
    while (p < len) {
      const c = src.charCodeAt(p);
      if (isSpace(c) || c === 62 /* > */ || c === 47 /* / */) break;
      p++;
    }
    const qname = src.slice(start + 1, p);
    if (qname.length === 0) throw new XmlParseError('Empty element name', start);
    const attrs = Object.create(null) as XmlAttrs;
    let count = 0;
    let selfClosing = false;
    for (;;) {
      while (p < len && isSpace(src.charCodeAt(p))) p++;
      if (p >= len) throw new XmlParseError(`Unterminated tag <${qname}>`, start);
      const c = src.charCodeAt(p);
      if (c === 62) {
        p++;
        break;
      }
      if (c === 47) {
        if (src.charCodeAt(p + 1) !== 62) throw new XmlParseError('Expected "/>"', p);
        p += 2;
        selfClosing = true;
        break;
      }
      const nameStart = p;
      while (p < len) {
        const d = src.charCodeAt(p);
        if (isSpace(d) || d === 61 /* = */ || d === 62 || d === 47) break;
        p++;
      }
      const aname = src.slice(nameStart, p);
      while (p < len && isSpace(src.charCodeAt(p))) p++;
      if (src.charCodeAt(p) !== 61) throw new XmlParseError(`Expected "=" after attribute ${aname}`, p);
      p++;
      while (p < len && isSpace(src.charCodeAt(p))) p++;
      const q = src.charCodeAt(p);
      if (q !== 34 && q !== 39) throw new XmlParseError('Expected quoted attribute value', p);
      const end = src.indexOf(q === 34 ? '"' : "'", p + 1);
      if (end < 0) throw new XmlParseError('Unterminated attribute value', p);
      let raw = src.slice(p + 1, end);
      if (raw.length > this.limits.maxTextLength) throw new LimitExceededError('XML attribute too large');
      if (raw.includes('<')) throw new XmlParseError('"<" not allowed in attribute value', p);
      p = end + 1;
      if (++count > this.limits.maxAttributes) throw new LimitExceededError('Too many XML attributes');
      if (aname === 'xmlns' || aname.startsWith('xmlns:')) continue;
      if (raw.indexOf('\n') >= 0 || raw.indexOf('\t') >= 0 || raw.indexOf('\r') >= 0) raw = raw.replace(/[\t\n\r]/g, ' ');
      const value = decodeEntities(raw, p);
      const colon = aname.indexOf(':');
      if (colon < 0) {
        attrs[aname] = value;
      } else {
        attrs[aname] = value;
        const local = aname.slice(colon + 1);
        if (attrs[local] === undefined) attrs[local] = value;
      }
    }
    this.pos = p;
    this.name = localName(qname);
    this.qname = qname;
    this.attrs = attrs;
    this.selfClosing = selfClosing;
    if (!selfClosing) {
      this.stack.push(qname);
      if (this.stack.length > this.limits.maxXmlDepth) throw new LimitExceededError('XML nesting too deep');
    }
    this.depth = this.stack.length;
    return OPEN;
  }

  /** After a non-self-closing OPEN: concatenated text up to the matching CLOSE. */
  readText(): string {
    if (this.selfClosing) return '';
    const target = this.depth - 1;
    let out = '';
    for (;;) {
      const t = this.next();
      if (t === TEXT) out += this.text;
      else if (t === CLOSE && this.depth === target) return out;
      else if (t === END) throw new XmlParseError('Unexpected end of document', this.pos);
    }
  }

  /** Offset just after the current token. */
  get position(): number {
    return this.pos;
  }

  /** The underlying document text. */
  get source(): string {
    return this.src;
  }

  /** Jump forward to pos (used after a fast scanner consumed an element's content). */
  seek(pos: number): void {
    if (pos < this.pos) throw new XmlParseError('Cannot seek backwards', pos);
    this.pos = pos;
  }

  /** After a non-self-closing OPEN: skip to the matching CLOSE. */
  skip(): void {
    if (this.selfClosing) return;
    this.skipTo(this.depth - 1);
  }

  /** Consume tokens until a CLOSE brings the depth back to `depth`. */
  skipTo(depth: number): void {
    while (this.depth > depth) {
      const t = this.next();
      if (t === END) throw new XmlParseError('Unexpected end of document', this.pos);
    }
  }
}

/**
 * Iterate the direct children of the element whose OPEN token is current. `fn` is called on each
 * child's OPEN token; whatever it leaves unconsumed of that child is skipped automatically.
 */
export function forEachChild(tok: XmlTokenizer, fn: (name: string) => void): void {
  if (tok.selfClosing) return;
  const parent = tok.depth;
  for (;;) {
    const t = tok.next();
    if (t === OPEN) {
      fn(tok.name);
      if (tok.depth > parent) tok.skipTo(parent);
    } else if (t === CLOSE && tok.depth < parent) return;
    else if (t === END) return;
  }
}
