/**
 * Formula evaluation: builds the dependency graph of every formula cell, evaluates in
 * topological order and stores results as cached formula values. Run-time references
 * (INDIRECT, OFFSET, A1:INDEX(...)) are evaluated on demand; real circular references are
 * detected while evaluating and produce #CALC! (or are iterated with `maxIterations`).
 */
import { formatAddress, parseAddress, quoteSheetName } from '../core/address';
import { dateToSerial, serialToDate } from '../core/date';
import { InvalidValueError } from '../core/errors';
import { MAX_CELL_TEXT, MAX_COLS, MAX_ROWS } from '../core/limits';
import { isFormula } from '../core/types';
import type { CellError, CellValue, ErrorCode, FormulaValue, ScalarValue } from '../core/types';
import type { Workbook } from '../core/workbook';
import type { Worksheet } from '../core/worksheet';
import { dateFunctions } from './functions/date';
import { financialFunctions } from './functions/financial';
import { infoFunctions } from './functions/info';
import { logicalFunctions } from './functions/logical';
import { lookupFunctions } from './functions/lookup';
import { mathFunctions } from './functions/math';
import { statsFunctions } from './functions/stats';
import { textFunctions } from './functions/text';
import { collectDeps, topoSort } from './graph';
import type { Deps } from './graph';
import { parseCached, refBounds } from './parser';
import type { Ast } from './parser';
import {
  E_CALC, E_DIV0, E_NAME, E_NULL, E_NUM, E_REF, E_VALUE, compareScalars, errorOf, isErr, mkArr, mkRef, pick, power,
  setDate1904, toNum, toStr,
} from './values';
import type { ArrVal, Ctx, FnEntry, RefVal, Scalar, Value } from './values';

// ---------------------------------------------------------------- public types

/** Value of a custom-function argument or result. Ranges/arrays are row-major 2-D arrays. */
export type CustomScalar = number | string | boolean | null | CellError | Date;
export type CustomValue = CustomScalar | readonly (readonly CustomScalar[])[];
export type CustomFn = (...args: CustomValue[]) => CustomValue;

export interface EvaluateOptions {
  /** Extra or overriding functions, by name (case-insensitive). */
  readonly functions?: Readonly<Record<string, CustomFn>>;
  /**
   * Iterative calculation for circular references (Excel's "Enable iterative calculation"):
   * up to this many passes, stopping when no value changes by more than 0.001. Without it,
   * cells on a cycle evaluate to #CALC! and are listed in `cycles`.
   */
  readonly maxIterations?: number;
}

/** Result of a formula: blank results become 0, arrays give their top-left value. */
export type CellResult = number | string | boolean | CellError;

export interface FormulaIssue {
  readonly sheet: string;
  readonly address: string;
  readonly formula: string;
  readonly error: ErrorCode;
  readonly message?: string;
}

export interface EvaluateResult {
  /** Formula cells evaluated (and stored). */
  readonly evaluated: number;
  /** Formula cells whose result is an error value. */
  readonly errors: readonly FormulaIssue[];
  /** Circular references found, as lists of qualified addresses ("Sheet1!A1"). */
  readonly cycles: readonly (readonly string[])[];
  /** Function names used by formulas that are not implemented (they evaluate to #NAME?). */
  readonly unknownFunctions: readonly string[];
}

// ---------------------------------------------------------------- function table

let table: Map<string, FnEntry> | undefined;

function functions(): Map<string, FnEntry> {
  if (!table) {
    table = new Map();
    for (const t of [mathFunctions(), statsFunctions(), logicalFunctions(), lookupFunctions(), textFunctions(), dateFunctions(), infoFunctions(), financialFunctions()]) {
      for (const k of Object.keys(t)) table.set(k, t[k] as FnEntry);
    }
  }
  return table;
}

/** Names of all built-in functions, sorted. */
export function supportedFunctions(): string[] {
  return [...functions().keys()].sort();
}

// ---------------------------------------------------------------- session

/** Graph vertex: a formula cell, or a shared range (hyper-edge) node. */
interface GNode {
  ix: number;
  prec: GNode[] | undefined;
}

/** A large range read by several formulas: its formula cells feed it once, it feeds its readers. */
interface RNode extends GNode {
  readonly range: true;
}

interface FNode extends GNode {
  readonly ws: Worksheet;
  readonly si: number;
  readonly row: number;
  readonly col: number;
  readonly fv: FormulaValue;
  ast: Ast | string | undefined;
  state: 0 | 1 | 2;
  value: Scalar;
}

interface SheetInfo {
  readonly ws: Worksheet;
  readonly index: number;
  /** Columns holding formulas (ascending) → formula nodes by ascending row. */
  readonly cols: number[];
  readonly byCol: Map<number, FNode[]>;
}

const SUBTOTAL_RE = /^\s*(?:_xlfn\.)?(?:SUBTOTAL|AGGREGATE)\s*\(/i;
const GRID_CACHE_MIN = 64;
const GRID_CACHE_BUDGET = 20_000_000;
/** Ranges holding more formula cells than this become shared graph nodes. */
const RANGE_NODE_MIN = 16;

function isFNode(n: GNode): n is FNode {
  return !('range' in n);
}

function lowerBound(a: readonly number[], x: number): number {
  let lo = 0;
  let hi = a.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((a[mid] as number) < x) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

function lowerBoundRow(a: readonly FNode[], row: number): number {
  let lo = 0;
  let hi = a.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((a[mid] as FNode).row < row) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

function arith(op: string, x: Scalar, y: Scalar): Scalar {
  if (op === '&') {
    const a = toStr(x);
    if (isErr(a)) return a;
    const b = toStr(y);
    if (isErr(b)) return b;
    return a + b;
  }
  if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
    if (isErr(x)) return x;
    if (isErr(y)) return y;
    const c = compareScalars(x, y);
    switch (op) {
      case '=': return c === 0;
      case '<>': return c !== 0;
      case '<': return c < 0;
      case '>': return c > 0;
      case '<=': return c <= 0;
      default: return c >= 0;
    }
  }
  const a = toNum(x);
  if (isErr(a)) return a;
  const b = toNum(y);
  if (isErr(b)) return b;
  let r: number;
  switch (op) {
    case '+':
    case '-':
      r = op === '+' ? a + b : a - b;
      // Excel snaps results that cancel to within the operands' precision to 0 (=0.1+0.2-0.3 is 0)
      if (r !== 0 && Math.abs(r) <= Math.max(Math.abs(a), Math.abs(b)) * 1e-15) r = 0;
      break;
    case '*': r = a * b; break;
    case '/':
      if (b === 0) return E_DIV0;
      r = a / b;
      break;
    default: {
      const p = power(a, b);
      if (isErr(p)) return p;
      r = p;
    }
  }
  return Number.isFinite(r) ? r : E_NUM;
}

function toCustom(v: Value, ctx: Ctx): CustomValue {
  if (v === null || typeof v !== 'object' || isErr(v)) return v;
  if (v.kind === 'ref' && v.top === v.bottom && v.left === v.right) return ctx.cell(v.sheet, v.top, v.left);
  const a = v.kind === 'union' ? (v.refs.length === 1 ? ctx.grid(v.refs[0] as RefVal) : mkArr(1, 1, [E_VALUE])) : v.kind === 'ref' ? ctx.grid(v) : v;
  const out: Scalar[][] = [];
  for (let r = 0; r < a.rows; r++) out.push(a.data.slice(r * a.cols, (r + 1) * a.cols) as Scalar[]);
  return out;
}

function fromCustom(v: CustomValue | undefined, date1904: boolean): Value {
  const one = (s: CustomScalar | undefined): Scalar => {
    if (s === undefined) return null;
    if (s instanceof Date) {
      try {
        return dateToSerial(s, { date1904 });
      } catch {
        return E_NUM;
      }
    }
    if (typeof s === 'number' && !Number.isFinite(s)) return E_NUM;
    if (typeof s === 'object' && s !== null && !isErr(s)) return E_VALUE;
    return s;
  };
  if (!Array.isArray(v)) return one(v as CustomScalar | undefined);
  const rows = v as readonly (readonly CustomScalar[])[];
  const cols = rows.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 1), 0);
  if (rows.length === 0 || cols === 0) return E_CALC;
  const data: Scalar[] = [];
  for (const r of rows) for (let c = 0; c < cols; c++) data.push(Array.isArray(r) ? one(r[c]) : one(r as unknown as CustomScalar));
  return mkArr(rows.length, cols, data);
}

class Session implements Ctx {
  sheet: Worksheet;
  row = 1;
  col = 1;
  readonly wb: Workbook;
  readonly date1904: boolean;
  readonly nodes = new Map<number, FNode>();
  readonly nodeList: FNode[] = [];
  readonly cycles: string[][] = [];
  readonly cycleNodes = new Set<FNode>();
  readonly unknown = new Set<string>();
  private readonly sheets: SheetInfo[] = [];
  private readonly sheetByName = new Map<string, SheetInfo>();
  private readonly sheetByWs = new Map<Worksheet, SheetInfo>();
  private readonly custom: Map<string, CustomFn> | undefined;
  private readonly fns = functions();
  private readonly maxIterations: number;
  private readonly grids = new Map<string, ArrVal>();
  private gridCells = 0;
  private cacheGrids = true;
  /** Grid keys currently being filled → stack depth when the fill began (re-entrance = circular range). */
  private readonly building = new Map<string, number>();
  /** Shared all-#CALC! grid handed to re-entrant requests of a key (one allocation per key). */
  private readonly circularGrids = new Map<string, ArrVal>();
  private iterating = false;
  private scopes: Map<string, Value>[] = [];
  private readonly stack: FNode[] = [];
  private readonly cycleKeys = new Set<string>();
  private readonly nameAsts = new Map<string, Ast | null>();
  private readonly nameDeps = new Map<string, Deps[]>();
  private readonly rangeNodes = new Map<string, RNode>();
  private nameDepth = 0;
  private rowsUsed = -1;
  private colsUsed = -1;

  constructor(wb: Workbook, options: EvaluateOptions) {
    this.wb = wb;
    this.date1904 = wb.date1904;
    this.maxIterations = Math.max(0, Math.floor(options.maxIterations ?? 0));
    if (options.functions) {
      this.custom = new Map();
      for (const k of Object.keys(options.functions)) {
        const f = options.functions[k];
        if (typeof f === 'function') this.custom.set(k.toUpperCase(), f);
      }
    }
    const first = wb.worksheets[0];
    if (!first) throw new InvalidValueError('Workbook has no worksheets');
    this.sheet = first;
    wb.worksheets.forEach((ws, index) => {
      const info: SheetInfo = { ws, index, cols: [], byCol: new Map() };
      this.sheets.push(info);
      this.sheetByName.set(ws.name.toLowerCase(), info);
      this.sheetByWs.set(ws, info);
      for (const r of ws.sortedRowNumbers()) {
        const vals = ws.rowData(r)?.values;
        if (!vals) continue;
        for (let c = 0; c < vals.length; c++) {
          const v = vals[c];
          if (v === undefined || v === null || typeof v !== 'object' || !('formula' in v)) continue;
          const n: FNode = { ix: -1, ws, si: index, row: r, col: c + 1, fv: v, ast: undefined, prec: undefined, state: 0, value: null };
          this.nodes.set(this.key(index, r, c + 1), n);
          this.nodeList.push(n);
          let list = info.byCol.get(c + 1);
          if (!list) {
            list = [];
            info.byCol.set(c + 1, list);
            info.cols.push(c + 1);
          }
          list.push(n);
        }
      }
      info.cols.sort((a, b) => a - b);
    });
  }

  private key(si: number, row: number, col: number): number {
    return (si * 1_048_577 + row) * 16_385 + col;
  }

  sheetIndex(ws: Worksheet): number {
    return this.sheetByWs.get(ws)?.index ?? -1;
  }

  info(name: string): SheetInfo | undefined {
    return this.sheetByName.get(name);
  }

  // ------------------------------------------------------------ graph

  private astOf(n: FNode): Ast | string {
    if (n.ast === undefined) n.ast = parseCached(n.fv.formula, n.row, n.col);
    return n.ast;
  }

  precOf(n: GNode): GNode[] {
    if (n.prec) return n.prec;
    const out: GNode[] = [];
    if (isFNode(n)) {
      const ast = this.astOf(n);
      if (typeof ast !== 'string') this.resolveDeps(collectDeps(ast), n.si, n.row, n.col, out, 0);
    }
    n.prec = out;
    return out;
  }

  private resolveDeps(deps: Deps, si: number, row: number, col: number, out: GNode[], depth: number): void {
    for (const ref of deps.refs) {
      const info = ref.sheet === undefined ? this.sheets[si] : this.sheetByName.get(ref.sheet);
      if (!info) continue;
      const r = refBounds(ref, row, col);
      if (r.top === r.bottom && r.left === r.right) {
        const hit = this.nodes.get(this.key(info.index, r.top, r.left));
        if (hit) out.push(hit);
        continue;
      }
      const key = `${info.index}:${r.top}:${r.left}:${r.bottom}:${r.right}`;
      const shared = this.rangeNodes.get(key);
      if (shared) {
        out.push(shared);
        continue;
      }
      const inRange: FNode[] = [];
      for (let k = lowerBound(info.cols, r.left); k < info.cols.length; k++) {
        const c = info.cols[k] as number;
        if (c > r.right) break;
        const list = info.byCol.get(c) as FNode[];
        for (let i = lowerBoundRow(list, r.top); i < list.length; i++) {
          const node = list[i] as FNode;
          if (node.row > r.bottom) break;
          inRange.push(node);
        }
      }
      if (inRange.length > RANGE_NODE_MIN) {
        const rn: RNode = { ix: -1, prec: inRange, range: true };
        this.rangeNodes.set(key, rn);
        out.push(rn);
      } else for (const node of inRange) out.push(node);
    }
    if (depth > 20) return;
    for (const nm of deps.names) {
      const scope = nm.sheet === undefined ? this.sheets[si] : this.sheetByName.get(nm.sheet);
      if (!scope) continue;
      const key = `${scope.index}|${nm.name}`;
      let list = this.nameDeps.get(key);
      if (!list) {
        const def = this.wb.getDefinedName(nm.name, scope.ws);
        const ast = def ? parseCached(def.ref) : undefined;
        list = ast !== undefined && typeof ast !== 'string' ? [collectDeps(ast)] : [];
        this.nameDeps.set(key, list);
      }
      for (const d of list) this.resolveDeps(d, si, row, col, out, depth + 1);
    }
  }

  /** Evaluate `targets` and everything they depend on, in dependency order. */
  run(targets: readonly GNode[]): void {
    const sorted = topoSort(this.closure(targets), (n) => this.precOf(n));
    for (const n of sorted.order) if (isFNode(n)) this.computeNode(n);
    const rest = sorted.rest.filter(isFNode);
    if (rest.length === 0) return;
    this.cacheGrids = false;
    this.grids.clear();
    for (const n of rest) this.computeNode(n);
    if (this.maxIterations > 0 && this.cycles.length > 0) {
      this.iterating = true;
      for (const n of rest) n.value = 0;
      for (let it = 0; it < this.maxIterations; it++) {
        let change = 0;
        for (const n of rest) {
          const old = n.value;
          n.state = 0;
          const v = this.computeNode(n);
          if (typeof v === 'number' && typeof old === 'number') change = Math.max(change, Math.abs(v - old));
          else if (v !== old) change = Infinity;
        }
        if (change < 0.001) break;
      }
      this.iterating = false;
    }
  }

  /** `seed` plus everything it depends on (formula and range nodes), seeds first. */
  private closure(seed: readonly GNode[]): GNode[] {
    const seen = new Set<GNode>(seed);
    const out = [...seen];
    for (let i = 0; i < out.length; i++) {
      for (const p of this.precOf(out[i] as GNode)) {
        if (seen.has(p)) continue;
        seen.add(p);
        out.push(p);
      }
    }
    return out;
  }

  depsOfAst(ast: Ast, si: number): GNode[] {
    const out: GNode[] = [];
    this.resolveDeps(collectDeps(ast), si, 1, 1, out, 0);
    return out;
  }

  private recordCycle(n: FNode): void {
    const i = this.stack.lastIndexOf(n);
    this.recordMembers(i >= 0 ? this.stack.slice(i) : [n]);
  }

  private recordMembers(members: readonly FNode[]): void {
    for (const m of members) this.cycleNodes.add(m);
    const addrs = members.map((m) => `${quoteSheetName(m.ws.name)}!${formatAddress(m.row, m.col)}`);
    const key = [...addrs].sort().join('|');
    if (this.cycleKeys.has(key)) return;
    this.cycleKeys.add(key);
    this.cycles.push(addrs);
  }

  computeNode(n: FNode): Scalar {
    if (n.state === 2) return n.value;
    if (n.state === 1) {
      if (this.iterating) return n.value;
      this.recordCycle(n);
      return E_CALC;
    }
    n.state = 1;
    this.stack.push(n);
    const { sheet, row, col, scopes } = this;
    this.sheet = n.ws;
    this.row = n.row;
    this.col = n.col;
    this.scopes = [];
    let v: Scalar;
    try {
      const ast = this.astOf(n);
      v = typeof ast === 'string' ? E_NAME : this.finalize(this.evaluate(ast));
    } catch {
      v = E_VALUE;
    }
    this.sheet = sheet;
    this.row = row;
    this.col = col;
    this.scopes = scopes;
    this.stack.pop();
    n.value = v;
    n.state = 2;
    return v;
  }

  finalize(v: Value): Scalar {
    let s: Scalar;
    if (v === null) return 0;
    if (typeof v !== 'object' || isErr(v)) s = v;
    else if (v.kind === 'ref') s = this.cell(v.sheet, v.top, v.left);
    else if (v.kind === 'arr') s = v.data[0] ?? null;
    else s = E_VALUE;
    if (s === null) return 0;
    if (typeof s === 'number') return Number.isFinite(s) ? (s === 0 ? 0 : s) : E_NUM;
    if (typeof s === 'string' && s.length > MAX_CELL_TEXT) return E_VALUE;
    return s;
  }

  // ------------------------------------------------------------ cells & ranges

  private conv(v: CellValue, ws: Worksheet, row: number, col: number): Scalar {
    switch (typeof v) {
      case 'number':
      case 'string':
      case 'boolean':
        return v;
      default:
        break;
    }
    if (v === null) return null;
    if (v instanceof Date) {
      try {
        return dateToSerial(v, { date1904: this.date1904, mode: this.wb.dateMode });
      } catch {
        return E_NUM;
      }
    }
    if ('formula' in v) {
      const si = this.sheetIndex(ws);
      const n = this.nodes.get(this.key(si, row, col));
      if (n) return this.computeNode(n);
      return v.result === undefined ? 0 : this.conv(v.result, ws, row, col);
    }
    if ('error' in v) return errorOf(v.error) ?? E_VALUE;
    if ('richText' in v) return v.richText.map((r) => r.text).join('');
    if ('hyperlink' in v) return v.text;
    return null;
  }

  cell(ws: Worksheet, row: number, col: number): Scalar {
    const v = ws.getValueAt(row, col);
    return v === null ? null : this.conv(v, ws, row, col);
  }

  private usedRows(): number {
    if (this.rowsUsed < 0) this.rowsUsed = this.sheets.reduce((m, s) => Math.max(m, s.ws.rowCount), 1);
    return this.rowsUsed;
  }

  private usedCols(): number {
    if (this.colsUsed < 0) this.colsUsed = this.sheets.reduce((m, s) => Math.max(m, s.ws.columnCount), 1);
    return this.colsUsed;
  }

  grid(ref: RefVal): ArrVal {
    const { top, left } = ref;
    let { bottom, right } = ref;
    if (top === 1 && bottom === MAX_ROWS) bottom = Math.max(1, Math.min(bottom, this.usedRows()));
    if (left === 1 && right === MAX_COLS) right = Math.max(1, Math.min(right, this.usedCols()));
    const rows = bottom - top + 1;
    const cols = right - left + 1;
    const size = rows * cols;
    let key: string | undefined;
    let guard: string | undefined;
    if (size >= GRID_CACHE_MIN) {
      const k = `${this.sheetIndex(ref.sheet)}:${top}:${left}:${bottom}:${right}`;
      if (this.cacheGrids) {
        key = k;
        const hit = this.grids.get(k);
        if (hit) return hit;
      }
      const depth = this.building.get(k);
      if (depth !== undefined) {
        // A cell inside this range, evaluated while the range itself is being read, needs the range
        // again: that cell (and everything between it and here) depends on itself. Report the cycle
        // and answer with errors instead of re-reading the whole range at every nesting level.
        this.recordMembers(this.stack.slice(depth));
        let g = this.circularGrids.get(k);
        if (!g) {
          g = mkArr(rows, cols, new Array<Scalar>(size).fill(E_CALC));
          this.circularGrids.set(k, g);
        }
        return g;
      }
      this.building.set(k, this.stack.length);
      guard = k;
    }
    try {
      return this.fillGrid(ref, top, left, bottom, right, rows, cols, size, key);
    } finally {
      if (guard !== undefined) this.building.delete(guard);
    }
  }

  private fillGrid(ref: RefVal, top: number, left: number, bottom: number, right: number, rows: number, cols: number, size: number, key: string | undefined): ArrVal {
    const data = new Array<Scalar>(size).fill(null);
    const ws = ref.sheet;
    const visit = (r: number): void => {
      const vals = ws.rowData(r)?.values;
      if (!vals) return;
      const lim = Math.min(right, vals.length);
      const base = (r - top) * cols - left;
      for (let c = left; c <= lim; c++) {
        const v = vals[c - 1];
        if (v !== undefined && v !== null) data[base + c] = this.conv(v, ws, r, c);
      }
    };
    const keys = ws.sortedRowNumbers();
    if (rows > keys.length * 2) {
      for (let k = lowerBound(keys, top); k < keys.length; k++) {
        const r = keys[k] as number;
        if (r > bottom) break;
        visit(r);
      }
    } else for (let r = top; r <= bottom; r++) visit(r);
    const g = mkArr(rows, cols, data);
    if (key !== undefined) {
      this.gridCells += size;
      if (this.gridCells > GRID_CACHE_BUDGET) {
        this.grids.clear();
        this.gridCells = size;
      }
      this.grids.set(key, g);
    }
    return g;
  }

  // ------------------------------------------------------------ evaluation

  private sheetOf(name: string | undefined): Worksheet | undefined {
    return name === undefined ? this.sheet : this.sheetByName.get(name)?.ws;
  }

  /** Operand of an operator: a scalar, or an array for multi-cell values. */
  private operand(n: Ast): Scalar | ArrVal {
    if (n.k === 'num') return n.v;
    if (n.k === 'ref' && n.cell) {
      const ws = this.sheetOf(n.sheet);
      return ws ? this.cell(ws, n.rel & 1 ? this.row + n.r1 : n.r1, n.rel & 2 ? this.col + n.c1 : n.c1) : E_REF;
    }
    const v = this.evaluate(n);
    if (v === null || typeof v !== 'object' || isErr(v)) return v;
    if (v.kind === 'ref') return v.top === v.bottom && v.left === v.right ? this.cell(v.sheet, v.top, v.left) : this.grid(v);
    if (v.kind === 'arr') return v.rows * v.cols === 1 ? (v.data[0] ?? null) : v;
    return v.refs.length === 1 ? this.grid(v.refs[0] as RefVal) : E_VALUE;
  }

  evaluate(n: Ast): Value {
    switch (n.k) {
      case 'num':
      case 'str':
      case 'bool':
        return n.v;
      case 'err':
        return errorOf(n.v) ?? E_VALUE;
      case 'miss':
        return null;
      case 'arr':
        return n.v;
      case 'ref': {
        const ws = this.sheetOf(n.sheet);
        if (!ws) return E_REF;
        const b = refBounds(n, this.row, this.col);
        return mkRef(ws, b.top, b.left, b.bottom, b.right);
      }
      case 'name':
        return this.evalName(n.sheet, n.name);
      case 'un': {
        if (n.op === '+') return this.evaluate(n.a);
        if (n.op === '@') {
          const v = this.evaluate(n.a);
          return v !== null && typeof v === 'object' && !isErr(v) && v.kind === 'ref' ? this.cell(v.sheet, v.top, v.left) : v !== null && typeof v === 'object' && !isErr(v) && v.kind === 'arr' ? (v.data[0] ?? null) : v;
        }
        const a = this.operand(n.a);
        const f = (x: Scalar): Scalar => {
          const v = toNum(x);
          if (isErr(v)) return v;
          return n.op === '-' ? -v : v / 100;
        };
        if (a !== null && typeof a === 'object' && !isErr(a)) return mkArr(a.rows, a.cols, a.data.map(f));
        return f(a);
      }
      case 'bin': {
        if (n.op === ':' || n.op === ' ') return this.refOp(n.op, this.evaluate(n.a), this.evaluate(n.b));
        const a = this.operand(n.a);
        const b = this.operand(n.b);
        const aa = a !== null && typeof a === 'object' && !isErr(a);
        const ba = b !== null && typeof b === 'object' && !isErr(b);
        if (!aa && !ba) return arith(n.op, a as Scalar, b as Scalar);
        const A = aa ? (a as ArrVal) : mkArr(1, 1, [a as Scalar]);
        const B = ba ? (b as ArrVal) : mkArr(1, 1, [b as Scalar]);
        const rows = Math.max(A.rows, B.rows);
        const cols = Math.max(A.cols, B.cols);
        const out: Scalar[] = new Array<Scalar>(rows * cols);
        for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) out[i * cols + j] = arith(n.op, pick(A, i, j), pick(B, i, j));
        return mkArr(rows, cols, out);
      }
      case 'union': {
        const refs: RefVal[] = [];
        for (const it of n.items) {
          const v = this.evaluate(it);
          if (v === null || typeof v !== 'object' || isErr(v)) return isErr(v) ? v : E_VALUE;
          if (v.kind === 'ref') refs.push(v);
          else if (v.kind === 'union') for (const r of v.refs) refs.push(r);
          else return E_VALUE;
        }
        return { kind: 'union', refs };
      }
      case 'fn': {
        const custom = this.custom?.get(n.name);
        if (custom) {
          try {
            const args = n.args.map((a) => toCustom(this.evaluate(a), this));
            return fromCustom(Reflect.apply(custom, undefined, args) as CustomValue, this.date1904);
          } catch {
            return E_VALUE;
          }
        }
        const def = this.fns.get(n.name);
        if (def === undefined) {
          this.unknown.add(n.name);
          return E_NAME;
        }
        if (typeof def !== 'function') return def.lazy(n.args, this);
        const args = new Array<Value>(n.args.length);
        for (let i = 0; i < n.args.length; i++) args[i] = this.evaluate(n.args[i] as Ast);
        return def(args, this);
      }
    }
  }

  private refOp(op: string, a: Value, b: Value): Value {
    if (isErr(a)) return a;
    if (isErr(b)) return b;
    const ra = a !== null && typeof a === 'object' && a.kind === 'ref' ? a : undefined;
    const rb = b !== null && typeof b === 'object' && b.kind === 'ref' ? b : undefined;
    if (!ra || !rb || ra.sheet !== rb.sheet) return E_VALUE;
    if (op === ':') {
      return mkRef(ra.sheet, Math.min(ra.top, rb.top), Math.min(ra.left, rb.left), Math.max(ra.bottom, rb.bottom), Math.max(ra.right, rb.right));
    }
    const top = Math.max(ra.top, rb.top);
    const left = Math.max(ra.left, rb.left);
    const bottom = Math.min(ra.bottom, rb.bottom);
    const right = Math.min(ra.right, rb.right);
    return top > bottom || left > right ? E_NULL : mkRef(ra.sheet, top, left, bottom, right);
  }

  private evalName(sheet: string | undefined, name: string): Value {
    if (sheet === undefined) {
      for (let i = this.scopes.length - 1; i >= 0; i--) {
        const hit = this.scopes[i]?.get(name);
        if (hit !== undefined) return hit;
      }
    }
    const scope = sheet === undefined ? this.sheetByWs.get(this.sheet) : this.sheetByName.get(sheet);
    if (!scope) return E_REF;
    const key = `${scope.index}|${name}`;
    let ast = this.nameAsts.get(key);
    if (ast === undefined) {
      const def = this.wb.getDefinedName(name, scope.ws);
      const parsed = def ? parseCached(def.ref) : undefined;
      ast = parsed !== undefined && typeof parsed !== 'string' ? parsed : null;
      this.nameAsts.set(key, ast);
    }
    if (ast === null || this.nameDepth > 32) return E_NAME;
    this.nameDepth++;
    const saved = this.scopes;
    this.scopes = [];
    try {
      return this.evaluate(ast);
    } finally {
      this.scopes = saved;
      this.nameDepth--;
    }
  }

  pushScope(vars: Map<string, Value>): void {
    this.scopes.push(vars);
  }

  popScope(): void {
    this.scopes.pop();
  }

  resolveText(text: string): Value {
    const ast = parseCached(text.trim());
    if (typeof ast === 'string') return E_REF;
    if (ast.k !== 'ref' && ast.k !== 'name' && !(ast.k === 'bin' && ast.op === ':')) return E_REF;
    const { row, col } = this;
    this.row = 1;
    this.col = 1;
    let v: Value;
    try {
      v = this.evaluate(ast);
    } finally {
      this.row = row;
      this.col = col;
    }
    return v !== null && typeof v === 'object' && !isErr(v) && v.kind === 'ref' ? v : E_REF;
  }

  isSubtotalCell(ws: Worksheet, row: number, col: number): boolean {
    const v = ws.getValueAt(row, col);
    return isFormula(v) && SUBTOTAL_RE.test(v.formula);
  }

  isRowHidden(ws: Worksheet, row: number): boolean {
    return ws.rowData(row)?.hidden === true;
  }

  isFormulaCell(ws: Worksheet, row: number, col: number): boolean {
    return isFormula(ws.getValueAt(row, col));
  }

  // ------------------------------------------------------------ results

  toStored(n: FNode): ScalarValue {
    const v = n.value;
    if (typeof v === 'number' && n.fv.result instanceof Date && v >= 0) {
      try {
        return serialToDate(v, { date1904: this.date1904, mode: this.wb.dateMode });
      } catch {
        return v;
      }
    }
    return v === null ? 0 : v;
  }

  store(): number {
    let count = 0;
    for (const n of this.nodeList) {
      if (n.state !== 2) continue;
      const fv = n.fv;
      const next: { -readonly [K in keyof FormulaValue]: FormulaValue[K] } = { formula: fv.formula, result: this.toStored(n) };
      if (fv.kind !== undefined) next.kind = fv.kind;
      if (fv.ref !== undefined) next.ref = fv.ref;
      n.ws.setValueAt(n.row, n.col, next);
      count++;
    }
    return count;
  }

  issues(): FormulaIssue[] {
    const out: FormulaIssue[] = [];
    for (const n of this.nodeList) {
      if (n.state !== 2 || !isErr(n.value)) continue;
      const message = typeof n.ast === 'string' ? `Invalid formula: ${n.ast}` : this.cycleNodes.has(n) ? 'Circular reference' : undefined;
      out.push({
        sheet: n.ws.name,
        address: formatAddress(n.row, n.col),
        formula: n.fv.formula,
        error: n.value.error,
        ...(message !== undefined ? { message } : {}),
      });
    }
    return out;
  }

  node(ws: Worksheet, row: number, col: number): FNode | undefined {
    return this.nodes.get(this.key(this.sheetIndex(ws), row, col));
  }
}

function withDateSystem<T>(wb: Workbook, fn: () => T): T {
  const prev = setDate1904(wb.date1904);
  try {
    return fn();
  } finally {
    setDate1904(prev);
  }
}

function toResult(v: Scalar): CellResult {
  return v === null ? 0 : v;
}

// ---------------------------------------------------------------- public API

/**
 * Compute every formula in the workbook in dependency order and store each result as the
 * cell's cached formula result (what readers without a calculation engine display).
 */
export function evaluateWorkbook(wb: Workbook, options: EvaluateOptions = {}): EvaluateResult {
  if (wb.worksheets.length === 0) return { evaluated: 0, errors: [], cycles: [], unknownFunctions: [] };
  return withDateSystem(wb, () => {
    const s = new Session(wb, options);
    s.run(s.nodeList);
    const evaluated = s.store();
    return { evaluated, errors: s.issues(), cycles: s.cycles, unknownFunctions: [...s.unknown].sort() };
  });
}

function sheetOrThrow(wb: Workbook, sheetName: string): Worksheet {
  const ws = wb.getWorksheet(sheetName);
  if (!ws) throw new InvalidValueError(`No worksheet named "${sheetName}"`);
  return ws;
}

/** Evaluate formula text in the context of a sheet, without storing anything. */
export function evaluateFormula(wb: Workbook, sheetName: string, formula: string, options: EvaluateOptions = {}): CellResult {
  const ws = sheetOrThrow(wb, sheetName);
  return withDateSystem(wb, () => {
    const s = new Session(wb, options);
    const ast = parseCached(formula.trim());
    if (typeof ast === 'string') return E_NAME;
    s.run(s.depsOfAst(ast, s.sheetIndex(ws)));
    s.sheet = ws;
    try {
      return toResult(s.finalize(s.evaluate(ast)));
    } catch {
      return E_VALUE;
    }
  });
}

/** Recompute one cell (and the formulas it depends on), store the results and return its value. */
export function evaluateCell(wb: Workbook, sheetName: string, address: string, options: EvaluateOptions = {}): CellResult {
  const ws = sheetOrThrow(wb, sheetName);
  const { row, col } = parseAddress(address);
  return withDateSystem(wb, () => {
    const s = new Session(wb, options);
    const target = s.node(ws, row, col);
    if (!target) return toResult(s.finalize(s.cell(ws, row, col)));
    s.run([target]);
    s.store();
    return toResult(target.value);
  });
}
