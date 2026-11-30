/**
 * Dependency graph helpers: static references of a formula AST and a topological order
 * (Kahn's algorithm, iterative — no recursion depth limits). References the evaluator can only
 * discover at run time (INDIRECT, OFFSET, A1:INDEX(...)) are handled by on-demand evaluation.
 */
import type { Ast, RefAst } from './parser';

/** A reference read by a formula (relative corners resolve against the formula cell). */
export type StaticRef = RefAst;

export interface NameRef {
  readonly sheet: string | undefined;
  readonly name: string;
}

export interface Deps {
  readonly refs: readonly StaticRef[];
  readonly names: readonly NameRef[];
}

/** Functions that only look at a reference's position, never its values (no dependency). */
const POSITION_ONLY: Readonly<Record<string, 1>> = {
  ROW: 1, ROWS: 1, COLUMN: 1, COLUMNS: 1, ISREF: 1, ISFORMULA: 1, FORMULATEXT: 1, CELL: 1, AREAS: 1,
};

let memo: WeakMap<Ast, Deps> | undefined;

/** References and names an AST reads (memoised per AST). */
export function collectDeps(ast: Ast): Deps {
  memo ??= new WeakMap();
  const hit = memo.get(ast);
  if (hit) return hit;
  const refs: StaticRef[] = [];
  const names: NameRef[] = [];
  const stack: Ast[] = [ast];
  while (stack.length) {
    const n = stack.pop() as Ast;
    switch (n.k) {
      case 'ref':
        refs.push(n);
        break;
      case 'name':
        names.push(n);
        break;
      case 'un':
        stack.push(n.a);
        break;
      case 'bin':
        stack.push(n.a, n.b);
        break;
      case 'union':
        for (const a of n.items) stack.push(a);
        break;
      case 'fn':
        if (POSITION_ONLY[n.name] === 1) {
          for (const a of n.args) if (a.k !== 'ref') stack.push(a);
        } else if (n.name === 'OFFSET') {
          // OFFSET's first argument is a position; the target is found at run time
          n.args.forEach((a, i) => {
            if (i > 0 || a.k !== 'ref') stack.push(a);
          });
        } else for (const a of n.args) stack.push(a);
        break;
      default:
        break;
    }
  }
  const deps: Deps = { refs, names };
  memo.set(ast, deps);
  return deps;
}

/**
 * Topological order of `nodes` given each node's precedents (edges to nodes outside the set are
 * ignored). `rest` = nodes on or downstream of a cycle, in input order.
 */
export function topoSort<N extends { ix: number }>(nodes: readonly N[], precOf: (n: N) => readonly N[]): { order: N[]; rest: N[] } {
  const n = nodes.length;
  for (let i = 0; i < n; i++) (nodes[i] as N).ix = i;
  const inSet = (p: N): boolean => p.ix >= 0 && p.ix < n && nodes[p.ix] === p;
  const indeg = new Int32Array(n);
  const start = new Int32Array(n + 1);
  for (let i = 0; i < n; i++) {
    for (const p of precOf(nodes[i] as N)) {
      if (!inSet(p)) continue;
      indeg[i] = (indeg[i] as number) + 1;
      start[p.ix + 1] = (start[p.ix + 1] as number) + 1;
    }
  }
  for (let i = 0; i < n; i++) start[i + 1] = (start[i + 1] as number) + (start[i] as number);
  const fill = start.slice(0, n);
  const adj = new Int32Array(start[n] as number);
  for (let i = 0; i < n; i++) {
    for (const p of precOf(nodes[i] as N)) {
      if (!inSet(p)) continue;
      const at = fill[p.ix] as number;
      adj[at] = i;
      fill[p.ix] = at + 1;
    }
  }
  const queue = new Int32Array(n);
  let head = 0;
  let tail = 0;
  for (let i = 0; i < n; i++) if (indeg[i] === 0) queue[tail++] = i;
  const order: N[] = [];
  while (head < tail) {
    const i = queue[head++] as number;
    order.push(nodes[i] as N);
    for (let e = start[i] as number, end = start[i + 1] as number; e < end; e++) {
      const j = adj[e] as number;
      const d = (indeg[j] as number) - 1;
      indeg[j] = d;
      if (d === 0) queue[tail++] = j;
    }
  }
  const rest: N[] = [];
  if (order.length < n) for (let i = 0; i < n; i++) if ((indeg[i] as number) > 0) rest.push(nodes[i] as N);
  return { order, rest };
}
