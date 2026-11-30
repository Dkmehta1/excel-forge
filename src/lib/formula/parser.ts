/**
 * Precedence-climbing parser: tokens → AST. Excel precedence, highest first:
 * `:` range, ` ` intersection, `,` union (inside parentheses), unary `-`/`+`, `%`, `^`,
 * `* /`, `+ -`, `&`, comparisons. `^` is left-associative and unary minus binds tighter
 * than `^` (=-2^2 is 4), as in Excel.
 *
 * Relative cell references are stored as offsets from the formula's cell (R1C1 style), so a
 * formula copied down a column ("A1*2", "A2*2", ...) shares one cached AST.
 */
import { MAX_COLS, MAX_ROWS } from '../core/limits';
import type { ErrorCode } from '../core/types';
import { FormulaSyntaxError, tokenize } from './lexer';
import type { Tok } from './lexer';
import { errorOf, mkArr } from './values';
import type { ArrVal, Scalar } from './values';

export type Ast =
  | { readonly k: 'num'; readonly v: number }
  | { readonly k: 'str'; readonly v: string }
  | { readonly k: 'bool'; readonly v: boolean }
  | { readonly k: 'err'; readonly v: ErrorCode }
  | RefAst
  /** Defined name or LET variable (lower-cased). */
  | { readonly k: 'name'; readonly sheet: string | undefined; readonly name: string }
  | { readonly k: 'un'; readonly op: string; readonly a: Ast }
  | { readonly k: 'bin'; readonly op: string; readonly a: Ast; readonly b: Ast }
  /** Function call; `name` upper-cased with `_xlfn.` / `_xlws.` prefixes removed. */
  | { readonly k: 'fn'; readonly name: string; readonly args: readonly Ast[] }
  | { readonly k: 'arr'; readonly v: ArrVal }
  | { readonly k: 'union'; readonly items: readonly Ast[] }
  | { readonly k: 'miss' };

/**
 * Cell or area reference. `sheet` is lower-cased (undefined = the formula's sheet). Corners
 * (r1, c1) and (r2, c2) are absolute, or offsets from the formula cell where `rel` has the bit
 * set (1 = r1, 2 = c1, 4 = r2, 8 = c2). `cell` = written as a single cell.
 */
export interface RefAst {
  readonly k: 'ref';
  readonly sheet: string | undefined;
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
  readonly rel: number;
  readonly cell: boolean;
}

/** Absolute, normalised bounds of a reference evaluated at (row, col). */
export function refBounds(n: RefAst, row: number, col: number): { top: number; left: number; bottom: number; right: number } {
  const a = n.rel & 1 ? row + n.r1 : n.r1;
  const b = n.rel & 4 ? row + n.r2 : n.r2;
  const c = n.rel & 2 ? col + n.c1 : n.c1;
  const d = n.rel & 8 ? col + n.c2 : n.c2;
  return { top: a < b ? a : b, left: c < d ? c : d, bottom: a < b ? b : a, right: c < d ? d : c };
}

const BINARY: Readonly<Record<string, number>> = {
  '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5,
};

/** Functions whose result is a reference (operands of `:` and intersection). */
const REF_FUNCTIONS: Readonly<Record<string, 1>> = {
  INDEX: 1, OFFSET: 1, INDIRECT: 1, CHOOSE: 1, IF: 1, IFS: 1, SWITCH: 1, XLOOKUP: 1, LET: 1, SINGLE: 1,
};

interface Part {
  readonly kind: 'cell' | 'col' | 'row';
  readonly row: number;
  readonly col: number;
  readonly rowAbs: boolean;
  readonly colAbs: boolean;
}

/** "$B$3" → cell, "B"/"$B" → col, "3"/"$3" → row (text of a word token). */
export function classifyWord(s: string): Part | undefined {
  let i = 0;
  const colAbs = s.charCodeAt(0) === 36;
  if (colAbs) i++;
  let col = 0;
  let letters = 0;
  while (i < s.length) {
    let c = s.charCodeAt(i);
    if (c >= 97 && c <= 122) c -= 32;
    if (c < 65 || c > 90) break;
    col = col * 26 + (c - 64);
    letters++;
    i++;
  }
  if (letters > 3) return undefined;
  if (letters > 0 && i === s.length) return col <= MAX_COLS ? { kind: 'col', row: 0, col, rowAbs: true, colAbs: true } : undefined;
  const rowAbs = s.charCodeAt(i) === 36;
  if (rowAbs) i++;
  let row = 0;
  let digits = 0;
  while (i < s.length) {
    const c = s.charCodeAt(i);
    if (c < 48 || c > 57) return undefined;
    row = row * 10 + (c - 48);
    digits++;
    i++;
  }
  if (digits === 0 || digits > 7 || row < 1 || row > MAX_ROWS) return undefined;
  if (letters === 0) return { kind: 'row', row, col: 0, rowAbs: true, colAbs: true };
  return col <= MAX_COLS ? { kind: 'cell', row, col, rowAbs, colAbs } : undefined;
}

function classify(t: Tok): Part | undefined {
  if (t.k === 'num') {
    return Number.isInteger(t.n) && t.n >= 1 && t.n <= MAX_ROWS && /^\d+$/.test(t.v) ? { kind: 'row', row: t.n, col: 0, rowAbs: true, colAbs: true } : undefined;
  }
  return t.k === 'word' ? classifyWord(t.v) : undefined;
}

class Parser {
  private readonly toks: Tok[];
  private readonly row: number;
  private readonly col: number;
  private i = 0;

  constructor(toks: Tok[], row: number, col: number) {
    this.toks = toks;
    this.row = row;
    this.col = col;
  }

  /** Reference node for two corner parts (cell parts may be relative). */
  private ref(sheet: string | undefined, a: Part, b: Part, cell: boolean): Ast {
    if (a.kind === 'col') return { k: 'ref', sheet, r1: 1, c1: a.col, r2: MAX_ROWS, c2: b.col, rel: 0, cell: false };
    if (a.kind === 'row') return { k: 'ref', sheet, r1: a.row, c1: 1, r2: b.row, c2: MAX_COLS, rel: 0, cell: false };
    const rel = (a.rowAbs ? 0 : 1) | (a.colAbs ? 0 : 2) | (b.rowAbs ? 0 : 4) | (b.colAbs ? 0 : 8);
    return {
      k: 'ref', sheet,
      r1: a.rowAbs ? a.row : a.row - this.row, c1: a.colAbs ? a.col : a.col - this.col,
      r2: b.rowAbs ? b.row : b.row - this.row, c2: b.colAbs ? b.col : b.col - this.col,
      rel, cell,
    };
  }

  private peek(o = 0): Tok {
    return this.toks[this.i + o] ?? (this.toks[this.toks.length - 1] as Tok);
  }

  private next(): Tok {
    const t = this.peek();
    this.i++;
    return t;
  }

  private expect(k: Tok['k']): void {
    const t = this.next();
    if (t.k !== k) throw new FormulaSyntaxError(`Expected "${k}" but found "${t.v || t.k}"`);
  }

  parseFormula(): Ast {
    const e = this.expr(0);
    if (this.peek().k !== 'end') throw new FormulaSyntaxError(`Unexpected "${this.peek().v || this.peek().k}"`);
    return e;
  }

  private expr(minBp: number): Ast {
    let left = this.unary();
    for (;;) {
      const t = this.peek();
      if (t.k !== 'op') break;
      const bp = BINARY[t.v];
      if (bp === undefined || bp < minBp) break;
      this.i++;
      const right = this.expr(bp + 1);
      left = { k: 'bin', op: t.v, a: left, b: right };
    }
    return left;
  }

  private unary(): Ast {
    const t = this.peek();
    if (t.k === 'op' && (t.v === '-' || t.v === '+' || t.v === '@')) {
      this.i++;
      const a = this.unary();
      if (t.v === '-' && a.k === 'num') return { k: 'num', v: -a.v };
      return { k: 'un', op: t.v, a };
    }
    let e = this.intersection();
    for (;;) {
      const p = this.peek();
      if (p.k === 'op' && p.v === '%') {
        this.i++;
        e = { k: 'un', op: '%', a: e };
      } else if (p.k === 'op' && p.v === '#') {
        this.i++;
        e = { k: 'fn', name: 'ANCHORARRAY', args: [e] };
      } else break;
    }
    return e;
  }

  private intersection(): Ast {
    let e = this.range();
    for (;;) {
      const t = this.peek();
      if (!t.sp || !(t.k === 'word' || t.k === 'sheet' || t.k === '(') || !refish(e)) break;
      const r = this.range();
      e = { k: 'bin', op: ' ', a: e, b: r };
    }
    return e;
  }

  private range(): Ast {
    let e = this.primary();
    while (this.peek().k === 'op' && this.peek().v === ':') {
      this.i++;
      e = { k: 'bin', op: ':', a: e, b: this.primary() };
    }
    return e;
  }

  private primary(): Ast {
    const t = this.peek();
    switch (t.k) {
      case 'num': {
        const r = this.tryArea(undefined);
        if (r) return r;
        this.i++;
        return { k: 'num', v: t.n };
      }
      case 'str':
        this.i++;
        return { k: 'str', v: t.v };
      case 'err':
        this.i++;
        return { k: 'err', v: t.v as ErrorCode };
      case '(': {
        this.i++;
        const e = this.expr(0);
        if (this.peek().k === ',') {
          const items: Ast[] = [e];
          while (this.peek().k === ',') {
            this.i++;
            items.push(this.expr(0));
          }
          this.expect(')');
          return { k: 'union', items };
        }
        this.expect(')');
        return e;
      }
      case '{':
        this.i++;
        return this.arrayLiteral();
      case 'sheet': {
        this.i++;
        const sheet = t.v.toLowerCase();
        const w = this.peek();
        if (w.k !== 'word' && w.k !== 'num' && w.k !== 'err') throw new FormulaSyntaxError(`Expected a reference after ${t.v}!`);
        if (w.k === 'err') {
          this.i++;
          return { k: 'err', v: w.v as ErrorCode };
        }
        if (t.v.includes('[')) {
          this.i++;
          this.skipAreaTail();
          return { k: 'err', v: '#REF!' };
        }
        return this.refWord(sheet);
      }
      case 'word': {
        if (this.peek(1).k === '(' && !this.peek(1).sp) return this.call();
        return this.refWord(undefined);
      }
      default:
        throw new FormulaSyntaxError(t.k === 'end' ? 'Unexpected end of formula' : `Unexpected "${t.v}"`);
    }
  }

  private skipAreaTail(): void {
    if (this.peek().k === 'op' && this.peek().v === ':' && (this.peek(1).k === 'word' || this.peek(1).k === 'num')) this.i += 2;
  }

  /** A1:B2, A:C, 1:3 written as one reference. */
  private tryArea(sheet: string | undefined): Ast | undefined {
    const a = this.peek();
    const colon = this.peek(1);
    const b = this.peek(2);
    if (colon.k !== 'op' || colon.v !== ':' || (b.k !== 'word' && b.k !== 'num') || this.peek(3).k === '(') return undefined;
    const pa = classify(a);
    const pb = classify(b);
    if (!pa || !pb || pa.kind !== pb.kind) return undefined;
    this.i += 3;
    return this.ref(sheet, pa, pb, false);
  }

  private refWord(sheet: string | undefined): Ast {
    const area = this.tryArea(sheet);
    if (area) return area;
    const t = this.next();
    if (t.k === 'num') throw new FormulaSyntaxError(`Unexpected number after sheet name`);
    if (t.v.includes('[')) return { k: 'err', v: '#REF!' };
    const p = classify(t);
    if (p && p.kind === 'cell') return this.ref(sheet, p, p, true);
    const upper = t.v.toUpperCase();
    if (sheet === undefined && (upper === 'TRUE' || upper === 'FALSE')) return { k: 'bool', v: upper === 'TRUE' };
    return { k: 'name', sheet, name: t.v.toLowerCase() };
  }

  private call(): Ast {
    let name = this.next().v.toUpperCase();
    for (;;) {
      if (name.startsWith('_XLFN.')) name = name.slice(6);
      else if (name.startsWith('_XLWS.')) name = name.slice(6);
      else break;
    }
    this.expect('(');
    const args: Ast[] = [];
    if (this.peek().k === ')') {
      this.i++;
      return { k: 'fn', name, args };
    }
    for (;;) {
      const t = this.peek();
      if (t.k === ',' || t.k === ')') args.push({ k: 'miss' });
      else args.push(this.expr(0));
      const sep = this.next();
      if (sep.k === ')') break;
      if (sep.k !== ',') throw new FormulaSyntaxError(`Expected "," or ")" in ${name}(...)`);
    }
    return { k: 'fn', name, args };
  }

  private arrayLiteral(): Ast {
    const rows: Scalar[][] = [[]];
    for (;;) {
      let t = this.next();
      let neg = false;
      while (t.k === 'op' && (t.v === '-' || t.v === '+')) {
        if (t.v === '-') neg = !neg;
        t = this.next();
      }
      let v: Scalar;
      if (t.k === 'num') v = neg ? -t.n : t.n;
      else if (neg) throw new FormulaSyntaxError('Bad array constant');
      else if (t.k === 'str') v = t.v;
      else if (t.k === 'err') v = errorOf(t.v) ?? null;
      else if (t.k === 'word' && (t.v.toUpperCase() === 'TRUE' || t.v.toUpperCase() === 'FALSE')) v = t.v.toUpperCase() === 'TRUE';
      else throw new FormulaSyntaxError('Bad array constant');
      (rows[rows.length - 1] as Scalar[]).push(v);
      const sep = this.next();
      if (sep.k === '}') break;
      if (sep.k === ';') rows.push([]);
      else if (sep.k !== ',') throw new FormulaSyntaxError('Bad array constant');
    }
    const cols = (rows[0] as Scalar[]).length;
    if (rows.some((r) => r.length !== cols)) throw new FormulaSyntaxError('Array constant rows differ in length');
    const data: Scalar[] = [];
    for (const r of rows) for (const v of r) data.push(v);
    return { k: 'arr', v: mkArr(rows.length, cols, data) };
  }
}

function refish(e: Ast): boolean {
  return e.k === 'ref' || e.k === 'name' || e.k === 'union' || (e.k === 'bin' && (e.op === ':' || e.op === ' ')) ||
    (e.k === 'fn' && REF_FUNCTIONS[e.name] === 1);
}

/**
 * Parse formula text (with or without the leading "=") written in cell (row, col).
 * Throws FormulaSyntaxError.
 */
export function parseFormula(text: string, row = 1, col = 1): Ast {
  const src = text.charCodeAt(0) === 61 ? text.slice(1) : text;
  return new Parser(tokenize(src), row, col).parseFormula();
}

function isWordStart(c: number): boolean {
  return (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || c === 95 || c === 92 || c === 36 || c > 127;
}

function isWordChar(c: number): boolean {
  return isWordStart(c) || (c >= 48 && c <= 57) || c === 46 || c === 63;
}

/**
 * Cache key of a formula written in (row, col): the text with every cell reference replaced by
 * its relative (R1C1-style) form. Word boundaries follow the lexer, so formulas with the same
 * key parse to the same AST.
 */
export function relativeKey(src: string, row: number, col: number): string {
  let out = '';
  let last = 0;
  const n = src.length;
  let i = 0;
  while (i < n) {
    const c = src.charCodeAt(i);
    if (c === 34 || c === 39) {
      let j = i + 1;
      while (j < n) {
        if (src.charCodeAt(j) === c) {
          if (src.charCodeAt(j + 1) === c) j += 2;
          else break;
        } else j++;
      }
      i = j + 1;
      continue;
    }
    if (c >= 48 && c <= 57) {
      // a number (or a "1Sheet!" prefix): never a cell reference
      let j = i;
      while (j < n && isWordChar(src.charCodeAt(j))) j++;
      i = j;
      continue;
    }
    if (isWordStart(c) || c === 91) {
      let j = i;
      let bracket = false;
      while (j < n) {
        const d = src.charCodeAt(j);
        if (d === 91) {
          bracket = true;
          let depth = 0;
          while (j < n) {
            const e = src.charCodeAt(j);
            if (e === 91) depth++;
            else if (e === 93 && --depth === 0) break;
            j++;
          }
          j++;
          continue;
        }
        if (!isWordChar(d)) break;
        j++;
      }
      const next = src.charCodeAt(j);
      if (!bracket && next !== 33 && next !== 40) {
        const p = classifyWord(src.slice(i, j));
        if (p && p.kind === 'cell') {
          out += `${src.slice(last, i)}\u0002${p.colAbs ? `C${p.col}` : `c${p.col - col}`}${p.rowAbs ? `R${p.row}` : `r${p.row - row}`}\u0002`;
          last = j;
        }
      }
      i = j;
      continue;
    }
    i++;
  }
  return last === 0 ? src : out + src.slice(last);
}

let cache: Map<string, Ast | string> | undefined;
const CACHE_LIMIT = 100_000;

/**
 * Cached parse of a formula written in (row, col): the AST (shared by every formula with the
 * same relative form), or an error message for invalid formulas.
 */
export function parseCached(text: string, row = 1, col = 1): Ast | string {
  cache ??= new Map();
  const key = relativeKey(text, row, col);
  let hit = cache.get(key);
  if (hit === undefined) {
    try {
      hit = parseFormula(text, row, col);
    } catch (e) {
      hit = e instanceof Error ? e.message : String(e);
    }
    if (cache.size >= CACHE_LIMIT) cache.clear();
    cache.set(key, hit);
  }
  return hit;
}
