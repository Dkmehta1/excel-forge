/**
 * Fast scanner for `<sheetData>` — the part of a workbook that holds almost all the bytes.
 * Instead of a generic token + attribute object per element, it scans `<row>`/`<c>` tags with
 * indexOf and reads only the attributes it needs. Linear time, no recursion, no regex on input.
 * prefix is the namespace prefix of the sheetData element ('' or e.g. 'x:' from .NET writers).
 */
import { LimitExceededError, SecurityError, XmlParseError } from '../core/errors';
import { END, OPEN, XmlTokenizer, decodeEntities } from '../xml/tokenizer';
import type { TokenizerLimits } from '../xml/tokenizer';
import { decodeXstring } from '../xml/escape';

export interface FastFormula {
  readonly t: string | undefined;
  readonly si: string | undefined;
  readonly ref: string | undefined;
  readonly text: string;
}

export interface FastSink {
  /** `extra` holds row attributes other than r/spans, or null when there are none. */
  row(r: string | undefined, extra: Record<string, string> | null): void;
  /** `is` is the raw inner XML of an inline string, parsed by the caller. */
  cell(r: string | undefined, s: string | undefined, t: string | undefined, v: string | undefined, f: FastFormula | undefined, is: string | undefined, cm: string | undefined, vm: string | undefined): void;
}

function isSpace(c: number): boolean {
  return c === 32 || c === 9 || c === 10 || c === 13;
}

function text(src: string, a: number, b: number, max: number): string {
  if (b - a > max) throw new LimitExceededError('XML text node too large');
  const raw = src.slice(a, b);
  if (raw.indexOf('&') < 0 && raw.indexOf('\r') < 0) return raw;
  return decodeEntities(raw.includes('\r') ? raw.replace(/\r\n?/g, '\n') : raw, a);
}

/**
 * Plain text of an inline string's inner XML. Fast path for the common single <t>…</t>;
 * rich text runs are joined and phonetic <rPh> runs skipped via the tokenizer.
 */
export function inlineStringText(inner: string, limits: TokenizerLimits): string {
  if (inner.startsWith('<t') && (inner.charCodeAt(2) === 62 || inner.charCodeAt(2) === 32)) {
    const gt = inner.indexOf('>');
    const end = inner.length - 4;
    if (inner.endsWith('</t>') && inner.indexOf('<', gt + 1) === end && inner.charCodeAt(gt - 1) !== 47) {
      const body = inner.slice(gt + 1, end);
      return decodeXstring(body.indexOf('&') < 0 ? body : decodeEntities(body));
    }
  }
  const t = new XmlTokenizer(`<is>${inner}</is>`, limits);
  let out = '';
  let skip = 0;
  for (let k = t.next(); k !== END; k = t.next()) {
    if (k === OPEN) {
      if (t.name === 'rPh' && !t.selfClosing) skip++;
      else if (t.name === 't' && !skip && !t.selfClosing) out += decodeXstring(t.readText());
    } else if (k === 2 && t.name === 'rPh') skip--;
  }
  return out;
}

export function scanSheetData(src: string, from: number, to: number, sink: FastSink, maxText: number, prefix = ''): void {
  let i = from;
  const ROW = `<${prefix}row`;
  const C = `<${prefix}c`;
  const C_END = `</${prefix}c>`;
  const V = `<${prefix}v`;
  const V_END = `</${prefix}v>`;
  const F = `<${prefix}f`;
  const F_END = `</${prefix}f>`;
  const IS = `<${prefix}is`;
  const IS_END = `</${prefix}is>`;
  // Attribute cursor state (reused, no per-tag allocation).
  let selfClosing = false;

  /**
   * Parse attributes starting at `p` (after the tag name). Returns the index after '>'.
   * `mode` selects the receiver (no per-tag closures: one monomorphic hot loop):
   * 0 = ignore, 1 = row, 2 = cell (r/s/t only, no name allocation), 3 = formula.
   */
  const attrs = (p: number, mode: number): number => {
    for (;;) {
      let c = src.charCodeAt(p);
      while (c === 32 || c === 9 || c === 10 || c === 13) c = src.charCodeAt(++p);
      if (c === 62 /* > */) {
        selfClosing = false;
        return p + 1;
      }
      if (c === 47 /* / */ && src.charCodeAt(p + 1) === 62) {
        selfClosing = true;
        return p + 2;
      }
      if (p >= to) throw new XmlParseError('Unterminated tag in sheetData', p);
      const ns = p;
      while (p < to) {
        const d = src.charCodeAt(p);
        if (d === 61 /* = */ || isSpace(d) || d === 62 || d === 47) break;
        p++;
      }
      const ne = p;
      while (p < to && isSpace(src.charCodeAt(p))) p++;
      if (src.charCodeAt(p) !== 61) throw new XmlParseError(`Expected "=" after ${src.slice(ns, ne)}`, p);
      p++;
      while (p < to && isSpace(src.charCodeAt(p))) p++;
      const q = src.charCodeAt(p);
      if (q !== 34 && q !== 39) throw new XmlParseError('Expected quoted attribute value', p);
      const end = src.indexOf(q === 34 ? '"' : "'", p + 1);
      if (end < 0 || end >= to) throw new XmlParseError('Unterminated attribute value', p);
      if (end - p > maxText) throw new LimitExceededError('XML attribute too large');
      if (mode === 2) {
        if (ne - ns === 1) {
          const n = src.charCodeAt(ns);
          if (n === 114 /* r */ || n === 115 /* s */ || n === 116 /* t */) {
            const raw = src.slice(p + 1, end);
            const value = raw.indexOf('&') < 0 ? raw : decodeEntities(raw, p);
            if (n === 114) cR = value;
            else if (n === 115) cS = value;
            else cT = value;
          }
        } else if (ne - ns === 2 && src.charCodeAt(ns + 1) === 109 /* m */) {
          const n = src.charCodeAt(ns);
          if (n === 99 /* cm */) cCm = src.slice(p + 1, end);
          else if (n === 118 /* vm */) cVm = src.slice(p + 1, end);
        }
      } else if (mode !== 0) {
        const raw = src.slice(p + 1, end);
        const value = raw.indexOf('&') < 0 ? raw : decodeEntities(raw, p);
        if (mode === 1) setRow(src.slice(ns, ne), value);
        else setF(src.slice(ns, ne), value);
      }
      p = end + 1;
    }
  };

  /** Skip an element we don't model (e.g. extLst inside a row), starting at its '<'. */
  const skipElement = (p: number): number => {
    if (src.startsWith('<!--', p)) {
      const e = src.indexOf('-->', p + 4);
      if (e < 0 || e >= to) throw new XmlParseError('Unterminated comment', p);
      return e + 3;
    }
    if (src.charCodeAt(p + 1) === 33 /* ! */) throw new SecurityError('DTD / CDATA not allowed inside sheetData');
    let q = p + 1;
    while (q < to && !isSpace(src.charCodeAt(q)) && src.charCodeAt(q) !== 62 && src.charCodeAt(q) !== 47) q++;
    const name = src.slice(p + 1, q);
    const after = attrs(q, 0);
    if (selfClosing) return after;
    // Find the matching close tag, counting nested elements with the same name.
    let depth = 1;
    let k = after;
    while (depth > 0) {
      const lt = src.indexOf('<', k);
      if (lt < 0 || lt >= to) throw new XmlParseError(`Unclosed <${name}>`, p);
      if (src.startsWith(`</${name}`, lt)) {
        depth--;
        k = src.indexOf('>', lt) + 1;
      } else if (src.startsWith(`<${name}`, lt) && /[\s>/]/.test(src.charAt(lt + name.length + 1))) {
        const e = attrs(lt + name.length + 1, 0);
        if (!selfClosing) depth++;
        k = e;
      } else k = lt + 1;
      if (k <= 0) throw new XmlParseError(`Unclosed <${name}>`, p);
    }
    return k;
  };

  let rowR: string | undefined;
  let rowExtra: Record<string, string> | null = null;
  const setRow = (name: string, value: string): void => {
    if (name === 'r') rowR = value;
    else if (name !== 'spans' && !name.includes(':')) (rowExtra ??= Object.create(null) as Record<string, string>)[name] = value;
  };
  let cR: string | undefined;
  let cS: string | undefined;
  let cT: string | undefined;
  let cCm: string | undefined;
  let cVm: string | undefined;
  let fT: string | undefined;
  let fSi: string | undefined;
  let fRef: string | undefined;
  const setF = (name: string, value: string): void => {
    if (name === 't') fT = value;
    else if (name === 'si') fSi = value;
    else if (name === 'ref') fRef = value;
  };

  const tagIs = (p: number, name: string): boolean => {
    if (!src.startsWith(name, p)) return false;
    const c = src.charCodeAt(p + name.length);
    return isSpace(c) || c === 62 || c === 47;
  };

  while (i < to) {
    const lt = src.indexOf('<', i);
    if (lt < 0 || lt >= to) break;
    if (tagIs(lt, ROW)) {
      rowR = undefined;
      rowExtra = null;
      i = attrs(lt + ROW.length, 1);
      sink.row(rowR, rowExtra);
      continue;
    }
    if (src.charCodeAt(lt + 1) === 47 /* </row> or another closing tag */) {
      const e = src.indexOf('>', lt);
      if (e < 0 || e >= to) throw new XmlParseError('Unterminated closing tag', lt);
      i = e + 1;
      continue;
    }
    if (tagIs(lt, C)) {
      cR = cS = cT = cCm = cVm = undefined;
      i = attrs(lt + C.length, 2);
      let v: string | undefined;
      let f: FastFormula | undefined;
      let is: string | undefined;
      if (!selfClosing) {
        for (;;) {
          const k = src.indexOf('<', i);
          if (k < 0 || k >= to) throw new XmlParseError('Unclosed <c>', lt);
          if (src.startsWith(C_END, k)) {
            i = k + C_END.length;
            break;
          }
          if (tagIs(k, V)) {
            let s: number;
            if (src.charCodeAt(k + V.length) === 62 /* plain <v> */) {
              s = k + V.length + 1;
              selfClosing = false;
            } else s = attrs(k + V.length, 0);
            if (selfClosing) {
              v = '';
              i = s;
              continue;
            }
            const e = src.indexOf(V_END, s);
            if (e < 0 || e >= to) throw new XmlParseError('Unclosed <v>', k);
            v = text(src, s, e, maxText);
            i = e + V_END.length;
          } else if (tagIs(k, F)) {
            fT = fSi = fRef = undefined;
            const s = attrs(k + F.length, 3);
            let body = '';
            if (!selfClosing) {
              const e = src.indexOf(F_END, s);
              if (e < 0 || e >= to) throw new XmlParseError('Unclosed <f>', k);
              body = text(src, s, e, maxText);
              i = e + F_END.length;
            } else i = s;
            f = { t: fT, si: fSi, ref: fRef, text: body };
          } else if (tagIs(k, IS)) {
            const s = attrs(k + IS.length, 0);
            if (selfClosing) {
              is = '';
              i = s;
              continue;
            }
            const e = src.indexOf(IS_END, s);
            if (e < 0 || e >= to) throw new XmlParseError('Unclosed <is>', k);
            if (e - s > maxText) throw new LimitExceededError('Inline string too large');
            is = src.slice(s, e);
            i = e + IS_END.length;
          } else i = skipElement(k);
        }
      }
      sink.cell(cR, cS, cT, v, f, is, cCm, cVm);
      continue;
    }
    i = skipElement(lt);
  }
}
