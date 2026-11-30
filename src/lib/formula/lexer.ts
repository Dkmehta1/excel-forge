/** Formula tokenizer: linear scan, no regex on the formula text. */

export type TokKind = 'num' | 'str' | 'err' | 'word' | 'sheet' | 'op' | '(' | ')' | ',' | ';' | '{' | '}' | 'end';

export interface Tok {
  readonly k: TokKind;
  /** Text: identifier, operator, string contents, error code, sheet name. */
  readonly v: string;
  /** Numeric value of a `num` token. */
  readonly n: number;
  /** Whitespace precedes this token (the intersection operator). */
  readonly sp: boolean;
}

export class FormulaSyntaxError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'FormulaSyntaxError';
  }
}

const ERROR_LITERALS = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CALC!'];

function isWordStart(c: number): boolean {
  return (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || c === 95 || c === 92 || c === 36 || c > 127;
}

function isWordChar(c: number): boolean {
  return isWordStart(c) || (c >= 48 && c <= 57) || c === 46 || c === 63;
}

function isDigit(c: number): boolean {
  return c >= 48 && c <= 57;
}

function isSpace(c: number): boolean {
  return c === 32 || c === 9 || c === 10 || c === 13 || c === 160;
}

export function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  const n = src.length;
  let i = 0;
  let sp = false;
  const push = (k: TokKind, v: string, num = 0): void => {
    out.push({ k, v, n: num, sp });
    sp = false;
  };
  const prevIsOperand = (): boolean => {
    const p = out[out.length - 1];
    return p !== undefined && (p.k === 'word' || p.k === ')' || p.k === 'num');
  };
  while (i < n) {
    const c = src.charCodeAt(i);
    if (isSpace(c)) {
      sp = true;
      i++;
      continue;
    }
    if (c === 34) {
      // "string" with "" escapes
      let j = i + 1;
      let s = '';
      for (;;) {
        if (j >= n) throw new FormulaSyntaxError('Unterminated string');
        const d = src.charCodeAt(j);
        if (d === 34) {
          if (src.charCodeAt(j + 1) === 34) {
            s += '"';
            j += 2;
            continue;
          }
          break;
        }
        s += src[j];
        j++;
      }
      push('str', s);
      i = j + 1;
      continue;
    }
    if (c === 39) {
      // 'quoted sheet'!
      let j = i + 1;
      let s = '';
      for (;;) {
        if (j >= n) throw new FormulaSyntaxError('Unterminated sheet name');
        const d = src.charCodeAt(j);
        if (d === 39) {
          if (src.charCodeAt(j + 1) === 39) {
            s += "'";
            j += 2;
            continue;
          }
          break;
        }
        s += src[j];
        j++;
      }
      if (src.charCodeAt(j + 1) !== 33) throw new FormulaSyntaxError(`Expected "!" after '${s}'`);
      push('sheet', s);
      i = j + 2;
      continue;
    }
    if (isDigit(c) || (c === 46 && isDigit(src.charCodeAt(i + 1)))) {
      let j = i;
      while (j < n && isDigit(src.charCodeAt(j))) j++;
      if (src.charCodeAt(j) === 46) {
        j++;
        while (j < n && isDigit(src.charCodeAt(j))) j++;
      }
      const e = src.charCodeAt(j);
      if (e === 69 || e === 101) {
        let k = j + 1;
        const s = src.charCodeAt(k);
        if (s === 43 || s === 45) k++;
        if (isDigit(src.charCodeAt(k))) {
          while (k < n && isDigit(src.charCodeAt(k))) k++;
          j = k;
        }
      }
      // "1Sheet!A1"-style sheet names start with digits
      if (j < n && (isWordStart(src.charCodeAt(j)) || src.charCodeAt(j) === 33)) {
        let k = j;
        while (k < n && isWordChar(src.charCodeAt(k))) k++;
        if (src.charCodeAt(k) === 33) {
          push('sheet', src.slice(i, k));
          i = k + 1;
          continue;
        }
      }
      const text = src.slice(i, j);
      push('num', text, Number(text));
      i = j;
      continue;
    }
    if (isWordStart(c) || c === 91) {
      let j = i;
      while (j < n) {
        const d = src.charCodeAt(j);
        if (d === 91) {
          // [ ... ] (structured / external reference) — keep it inside the word
          let depth = 0;
          while (j < n) {
            const e = src.charCodeAt(j);
            if (e === 91) depth++;
            else if (e === 93) {
              depth--;
              if (depth === 0) break;
            }
            j++;
          }
          j++;
          continue;
        }
        if (!isWordChar(d)) break;
        j++;
      }
      const word = src.slice(i, j);
      if (src.charCodeAt(j) === 33) {
        push('sheet', word);
        i = j + 1;
      } else {
        push('word', word);
        i = j;
      }
      continue;
    }
    if (c === 35) {
      // #ERROR literal, or the spill operator after an operand
      const rest = src.slice(i, i + 14).toUpperCase();
      const lit = ERROR_LITERALS.find((e) => rest.startsWith(e));
      if (lit) {
        push('err', lit);
        i += lit.length;
        continue;
      }
      if (prevIsOperand()) {
        push('op', '#');
        i++;
        continue;
      }
      throw new FormulaSyntaxError(`Unknown error literal at ${i}`);
    }
    switch (c) {
      case 40: push('(', '('); break;
      case 41: push(')', ')'); break;
      case 44: push(',', ','); break;
      case 59: push(';', ';'); break;
      case 123: push('{', '{'); break;
      case 125: push('}', '}'); break;
      case 60: {
        const d = src.charCodeAt(i + 1);
        if (d === 61 || d === 62) {
          push('op', d === 61 ? '<=' : '<>');
          i += 2;
          continue;
        }
        push('op', '<');
        break;
      }
      case 62:
        if (src.charCodeAt(i + 1) === 61) {
          push('op', '>=');
          i += 2;
          continue;
        }
        push('op', '>');
        break;
      case 43: case 45: case 42: case 47: case 94: case 38: case 61: case 37: case 58: case 64:
        push('op', src[i] as string);
        break;
      default:
        throw new FormulaSyntaxError(`Unexpected character "${src[i] ?? ''}" at ${i}`);
    }
    i++;
  }
  push('end', '');
  return out;
}
