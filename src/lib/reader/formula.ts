/**
 * Translate a shared formula from its master cell to a dependent cell by shifting relative A1
 * references. String literals, quoted sheet names, structured references and function names
 * are left untouched. Linear scan, no regex.
 */
import { columnToLetters } from '../core/address';
import { MAX_COLS, MAX_ROWS } from '../core/limits';

function isIdentChar(c: number): boolean {
  return (
    (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || (c >= 48 && c <= 57) ||
    c === 95 /* _ */ || c === 46 /* . */ || c === 92 /* \ */ || c > 127
  );
}

function isLetter(c: number): boolean {
  return (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
}

export function shiftFormula(formula: string, dRow: number, dCol: number): string {
  if (dRow === 0 && dCol === 0) return formula;
  let out = '';
  let i = 0;
  const n = formula.length;
  while (i < n) {
    const c = formula.charCodeAt(i);
    if (c === 34 /* " */ || c === 39 /* ' */) {
      let j = i + 1;
      while (j < n) {
        if (formula.charCodeAt(j) === c) {
          if (formula.charCodeAt(j + 1) === c) j += 2;
          else break;
        } else j++;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (c === 91 /* [ */) {
      let depth = 0;
      let j = i;
      for (; j < n; j++) {
        const d = formula.charCodeAt(j);
        if (d === 91) depth++;
        else if (d === 93 && --depth === 0) break;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    const prev = i > 0 ? formula.charCodeAt(i - 1) : 0;
    if ((c === 36 || isLetter(c)) && !isIdentChar(prev)) {
      // Try [$]COL[$]ROW
      let j = i;
      const colAbs = formula.charCodeAt(j) === 36;
      if (colAbs) j++;
      const colStart = j;
      while (j < n && isLetter(formula.charCodeAt(j)) && j - colStart < 4) j++;
      const colLetters = formula.slice(colStart, j);
      const rowAbs = formula.charCodeAt(j) === 36;
      if (rowAbs) j++;
      const rowStart = j;
      while (j < n && formula.charCodeAt(j) >= 48 && formula.charCodeAt(j) <= 57) j++;
      const rowDigits = formula.slice(rowStart, j);
      const next = j < n ? formula.charCodeAt(j) : 0;
      if (
        colLetters.length >= 1 && colLetters.length <= 3 && rowDigits.length >= 1 &&
        !isIdentChar(next) && next !== 40 /* ( */ && next !== 33 /* ! */
      ) {
        let col = 0;
        for (let k = 0; k < colLetters.length; k++) col = col * 26 + ((colLetters.charCodeAt(k) & ~32) - 64);
        let row = Number(rowDigits);
        if (col <= MAX_COLS && row <= MAX_ROWS) {
          if (!colAbs) col += dCol;
          if (!rowAbs) row += dRow;
          if (col < 1 || row < 1 || col > MAX_COLS || row > MAX_ROWS) out += '#REF!';
          else out += `${colAbs ? '$' : ''}${columnToLetters(col)}${rowAbs ? '$' : ''}${row}`;
          i = j;
          continue;
        }
      }
    }
    if (isIdentChar(c)) {
      // Copy the whole identifier (function names, defined names, numbers).
      let j = i;
      while (j < n && isIdentChar(formula.charCodeAt(j))) j++;
      out += formula.slice(i, j);
      i = j;
      continue;
    }
    out += formula[i];
    i++;
  }
  return out;
}
