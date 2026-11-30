/**
 * OpenFormula (ODF 1.2, `of:=SUM([.A1:.A3])`) ↔ Excel A1 formula text (`SUM(A1:A3)`).
 * Converts the common reference syntax, argument separators and inline arrays. Linear scans,
 * string literals and quoted sheet names are copied untouched.
 */
import { quoteSheetName } from '../core/address';

const ERROR_LITERAL = /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!)/y;
const A1_REF = /\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+/y;

function isIdent(c: number): boolean {
  return (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || (c >= 48 && c <= 57) || c === 95 || c === 46 || c === 36 || c === 92 || c > 127;
}

/** Index just after a quoted run starting at `i` ('' or "" escapes the quote). */
function skipQuoted(s: string, i: number): number {
  const q = s.charCodeAt(i);
  let j = i + 1;
  while (j < s.length) {
    if (s.charCodeAt(j) === q) {
      if (s.charCodeAt(j + 1) === q) j += 2;
      else return j + 1;
    } else j++;
  }
  return s.length;
}

function unquote(s: string): string {
  return s.startsWith("'") && s.endsWith("'") && s.length >= 2 ? s.slice(1, -1).replace(/''/g, "'") : s;
}

/** Split at `sep` outside single quotes. */
function splitTop(s: string, sep: number, last: boolean): [string, string] | null {
  let at = -1;
  for (let i = 0; i < s.length; ) {
    const c = s.charCodeAt(i);
    if (c === 39) i = skipQuoted(s, i);
    else {
      if (c === sep) {
        at = i;
        if (!last) break;
      }
      i++;
    }
  }
  return at < 0 ? null : [s.slice(0, at), s.slice(at + 1)];
}

/** `[$Sheet.A1:.B2]` content → `Sheet!A1:B2`. */
function odsRefToExcel(content: string): string {
  if (content.includes('#') && /^'?[a-z]+:/i.test(content)) return '#REF!'; // external document
  const pair = splitTop(content, 58 /* : */, false);
  const parts = pair ? pair : [content];
  let sheet1 = '';
  let sheet2 = '';
  const cells: string[] = [];
  parts.forEach((p, i) => {
    const dot = splitTop(p, 46 /* . */, true);
    const sheet = dot ? unquote(dot[0].startsWith('$') ? dot[0].slice(1) : dot[0]) : '';
    cells.push(dot ? dot[1] : p);
    if (i === 0) sheet1 = sheet;
    else sheet2 = sheet;
  });
  if (cells.some((c) => c.includes('#REF!'))) return '#REF!';
  let prefix = '';
  if (sheet1) {
    if (sheet2 && sheet2 !== sheet1) {
      const a = quoteSheetName(sheet1);
      const b = quoteSheetName(sheet2);
      prefix = a === sheet1 && b === sheet2 ? `${a}:${b}!` : `${quoteSheetName(`${sheet1}:${sheet2}`)}!`;
    } else prefix = `${quoteSheetName(sheet1)}!`;
  }
  return prefix + cells.join(':');
}

/** ODS `table:formula` (with or without the `of:` namespace) → Excel formula text without "=". */
export function odsFormulaToExcel(raw: string): string {
  let f = raw;
  const ns = /^([A-Za-z]+):=/.exec(f);
  if (ns) {
    f = f.slice(ns[0].length);
    if ((ns[1] as string).toLowerCase() === 'msoxl') return f; // already Excel syntax
  } else if (f.startsWith('=')) f = f.slice(1);
  let out = '';
  let brace = 0;
  const n = f.length;
  for (let i = 0; i < n; ) {
    const c = f.charCodeAt(i);
    if (c === 34 /* " */) {
      const j = skipQuoted(f, i);
      out += f.slice(i, j);
      i = j;
    } else if (c === 91 /* [ */) {
      let j = i + 1;
      while (j < n && f.charCodeAt(j) !== 93) j = f.charCodeAt(j) === 39 ? skipQuoted(f, j) : j + 1;
      out += odsRefToExcel(f.slice(i + 1, j));
      i = j + 1;
    } else {
      if (c === 123) brace++;
      else if (c === 125) brace = Math.max(0, brace - 1);
      out += c === 59 /* ; */ ? ',' : c === 124 /* | */ && brace ? ';' : c === 126 /* ~ */ ? ',' : f[i];
      i++;
    }
  }
  return out;
}

function odsSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

function odsRef(sheet: string | null, ref: string): string {
  const [a, b] = ref.split(':') as [string, string | undefined];
  return `[${sheet === null ? '' : `$${sheet}`}.${a}${b === undefined ? '' : `:.${b}`}]`;
}

/** Excel formula text (with or without "=") → ODS `table:formula` value (`of:=…`). */
export function excelFormulaToOds(formula: string): string {
  const f = formula.startsWith('=') ? formula.slice(1) : formula;
  let out = '';
  let brace = 0;
  const n = f.length;
  const refAt = (p: number): string | null => {
    A1_REF.lastIndex = p;
    const m = A1_REF.exec(f);
    if (!m) return null;
    const next = f.charCodeAt(p + m[0].length);
    return isIdent(next) || next === 40 /* ( */ || next === 33 /* ! */ ? null : m[0];
  };
  for (let i = 0; i < n; ) {
    const c = f.charCodeAt(i);
    if (c === 34) {
      const j = skipQuoted(f, i);
      out += f.slice(i, j);
      i = j;
    } else if (c === 39 /* ' */) {
      const j = skipQuoted(f, i);
      const ref = f.charCodeAt(j) === 33 ? refAt(j + 1) : null;
      if (ref !== null) {
        out += odsRef(f.slice(i, j), ref);
        i = j + 1 + ref.length;
      } else {
        out += f.slice(i, j);
        i = j;
      }
    } else if (c === 91 /* [ structured reference */) {
      let depth = 0;
      let j = i;
      for (; j < n; j++) {
        const d = f.charCodeAt(j);
        if (d === 91) depth++;
        else if (d === 93 && --depth === 0) break;
      }
      out += f.slice(i, j + 1);
      i = j + 1;
    } else if (c === 35 /* # */) {
      ERROR_LITERAL.lastIndex = i;
      const m = ERROR_LITERAL.exec(f);
      const len = m ? m[0].length : 1;
      out += f.slice(i, i + len);
      i += len;
    } else if (isIdent(c)) {
      let q = i;
      while (q < n && isIdent(f.charCodeAt(q))) q++;
      const tok = f.slice(i, q);
      const next = f.charCodeAt(q);
      if (next === 33 /* ! */) {
        const ref = refAt(q + 1);
        if (ref !== null) {
          out += odsRef(odsSheet(tok), ref);
          i = q + 1 + ref.length;
          continue;
        }
        out += `${tok}!`;
        i = q + 1;
      } else if (next === 40 /* ( */) {
        out += tok.startsWith('_xlfn.') ? tok.slice(6) : tok;
        i = q;
      } else {
        const ref = c === 46 ? null : refAt(i);
        if (ref !== null) {
          out += odsRef(null, ref);
          i += ref.length;
        } else {
          out += tok;
          i = q;
        }
      }
    } else {
      if (c === 123) brace++;
      else if (c === 125) brace = Math.max(0, brace - 1);
      out += c === 44 /* , */ ? ';' : c === 59 && brace ? '|' : f[i];
      i++;
    }
  }
  return `of:=${out}`;
}
