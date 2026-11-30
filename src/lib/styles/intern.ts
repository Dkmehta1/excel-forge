/**
 * Style interning. A cell stores one integer (the cellXfs index). Equal styles always get the
 * same id, so 1M cells with 10 distinct styles produce 11 xf records (10 + default).
 * Style objects are frozen: changing a cell's style creates/looks up a new id (copy-on-write),
 * it can never change another cell.
 */
import { InvalidValueError, TooManyStylesError } from '../core/errors';
import { MAX_CELL_FORMATS } from '../core/limits';
import { FIRST_CUSTOM_NUMFMT, builtinIdFor } from './builtin-numfmts';
import { normalizeColor } from './colors';
import type { Alignment, Border, BorderSide, Color, Fill, Font, Protection, Style } from './model';

const DEFAULT_FONT_NAME = 'Calibri';
const DEFAULT_FONT_SIZE = 11;
const DEFAULT_FONT_FAMILY = 2;

export interface XfRecord {
  readonly fontId: number;
  readonly fillId: number;
  readonly borderId: number;
  readonly numFmtId: number;
  readonly alignment?: Alignment;
  readonly protection?: Protection;
  /** Index into cellStyleXfs (named style). */
  readonly xfId?: number;
  readonly checkbox?: true;
}

export interface NamedStyleRecord {
  readonly name: string;
  readonly builtinId?: number;
  readonly base: Style;
  readonly xf: XfRecord;
}

/** Deterministic key: object keys sorted, undefined skipped. */
export function stableKey(v: unknown): string {
  if (v === undefined) return '';
  if (v === null || typeof v !== 'object') return JSON.stringify(v);
  if (Array.isArray(v)) return `[${v.map(stableKey).join(',')}]`;
  const obj = v as Record<string, unknown>;
  const keys = Object.keys(obj).filter((k) => obj[k] !== undefined).sort();
  return `{${keys.map((k) => `${JSON.stringify(k)}:${stableKey(obj[k])}`).join(',')}}`;
}

type Mutable<T> = { -readonly [K in keyof T]: T[K] };

function freezeDeep<T>(v: T): T {
  if (v && typeof v === 'object' && !Object.isFrozen(v)) {
    for (const k of Object.keys(v)) freezeDeep((v as Record<string, unknown>)[k]);
    Object.freeze(v);
  }
  return v;
}

export function normalizeFont(f: Font | undefined): Font {
  const src = f ?? {};
  const out: Mutable<Font> = { name: src.name ?? DEFAULT_FONT_NAME, size: src.size ?? DEFAULT_FONT_SIZE };
  const family = src.family ?? (src.name === undefined || src.name === DEFAULT_FONT_NAME ? DEFAULT_FONT_FAMILY : undefined);
  if (family !== undefined) out.family = family;
  if (src.scheme) out.scheme = src.scheme;
  if (src.bold) out.bold = true;
  if (src.italic) out.italic = true;
  if (src.underline) out.underline = src.underline === true ? 'single' : src.underline;
  if (src.strike) out.strike = true;
  if (src.outline) out.outline = true;
  if (src.shadow) out.shadow = true;
  if (src.vertAlign) out.vertAlign = src.vertAlign;
  if (src.color !== undefined) out.color = normalizeColor(src.color);
  return out;
}

function normalizeFill(f: Fill | undefined): Fill | undefined {
  if (!f) return undefined;
  if (f.type === 'solid') return { type: 'solid', color: normalizeColor(f.color) };
  if (f.type === 'pattern') {
    if (f.pattern === 'none') return undefined;
    if (f.pattern === 'solid' && f.fgColor !== undefined && f.bgColor === undefined) {
      return { type: 'solid', color: normalizeColor(f.fgColor) };
    }
    const out: Mutable<Fill & { type: 'pattern' }> = { type: 'pattern', pattern: f.pattern };
    if (f.fgColor !== undefined) out.fgColor = normalizeColor(f.fgColor);
    if (f.bgColor !== undefined) out.bgColor = normalizeColor(f.bgColor);
    return out;
  }
  const g: Mutable<Fill & { type: 'gradient' }> = {
    type: 'gradient',
    stops: f.stops.map((s) => ({ position: s.position, color: normalizeColor(s.color) })),
  };
  if (f.gradient === 'path') {
    g.gradient = 'path';
    if (f.left !== undefined) g.left = f.left;
    if (f.right !== undefined) g.right = f.right;
    if (f.top !== undefined) g.top = f.top;
    if (f.bottom !== undefined) g.bottom = f.bottom;
  } else if (f.degree) g.degree = f.degree;
  return g;
}

function normalizeSide(s: BorderSide | undefined): BorderSide | undefined {
  if (!s) return undefined;
  return s.color !== undefined ? { style: s.style, color: normalizeColor(s.color) } : { style: s.style };
}

function normalizeBorder(b: Border | undefined): Border | undefined {
  if (!b) return undefined;
  const out: Mutable<Border> = {};
  for (const side of ['left', 'right', 'top', 'bottom', 'diagonal'] as const) {
    const n = normalizeSide(b[side]);
    if (n) out[side] = n;
  }
  if (b.diagonalUp) out.diagonalUp = true;
  if (b.diagonalDown) out.diagonalDown = true;
  return Object.keys(out).length ? out : undefined;
}

function normalizeAlignment(a: Alignment | undefined): Alignment | undefined {
  if (!a) return undefined;
  const out: Mutable<Alignment> = {};
  if (a.horizontal && a.horizontal !== 'general') out.horizontal = a.horizontal;
  if (a.vertical && a.vertical !== 'bottom') out.vertical = a.vertical;
  if (a.wrapText) out.wrapText = true;
  if (a.shrinkToFit) out.shrinkToFit = true;
  if (a.indent) out.indent = a.indent;
  if (a.textRotation) out.textRotation = a.textRotation;
  if (a.readingOrder && a.readingOrder !== 'context') out.readingOrder = a.readingOrder;
  return Object.keys(out).length ? out : undefined;
}

function normalizeProtection(p: Protection | undefined): Protection | undefined {
  if (!p) return undefined;
  const out: Mutable<Protection> = {};
  if (p.locked === false) out.locked = false; // Excel default: locked
  if (p.hidden) out.hidden = true;
  return Object.keys(out).length ? out : undefined;
}

/** Normalised, frozen copy of a style (defaults removed, colors canonical). */
export function normalizeStyle(style: Style | undefined): Style {
  const out: Mutable<Style> = {};
  if (!style) return freezeDeep(out);
  if (style.font) out.font = normalizeFont(style.font);
  const fill = normalizeFill(style.fill);
  if (fill) out.fill = fill;
  const border = normalizeBorder(style.border);
  if (border) out.border = border;
  const alignment = normalizeAlignment(style.alignment);
  if (alignment) out.alignment = alignment;
  const protection = normalizeProtection(style.protection);
  if (protection) out.protection = protection;
  if (style.numFmt && style.numFmt !== 'General') out.numFmt = style.numFmt;
  if (style.name && style.name !== 'Normal') out.name = style.name;
  if (style.checkbox) out.checkbox = true;
  return freezeDeep(out);
}

class Pool<T> {
  readonly items: T[] = [];
  private readonly keys = new Map<string, number>();
  replace(index: number, item: T): void {
    const old = this.items[index];
    if (old !== undefined) this.keys.delete(stableKey(old));
    this.items[index] = item;
    this.keys.set(stableKey(item), index);
  }
  add(item: T): number {
    const key = stableKey(item);
    const hit = this.keys.get(key);
    if (hit !== undefined) return hit;
    this.items.push(item);
    this.keys.set(key, this.items.length - 1);
    return this.items.length - 1;
  }
}

const NONE_FILL: Fill = { type: 'pattern', pattern: 'none' };
const GRAY125_FILL: Fill = { type: 'pattern', pattern: 'gray125' };

export class StylePool {
  private readonly fontPool = new Pool<Font>();
  private readonly fillPool = new Pool<Fill>();
  private readonly borderPool = new Pool<Border>();
  private readonly customNumFmts = new Map<string, number>();
  private readonly xfPool = new Pool<XfRecord>();
  private readonly styles: Style[] = [];
  private readonly styleKeys = new Map<string, number>();
  private readonly dxfPool = new Pool<Style>();
  private readonly named: NamedStyleRecord[] = [];

  constructor() {
    this.fontPool.add(normalizeFont(undefined));
    this.fillPool.add(NONE_FILL); // reserved index 0
    this.fillPool.add(GRAY125_FILL); // reserved index 1
    this.borderPool.add({});
    this.intern(undefined); // cellXfs[0] = default style
  }

  /** Id for a style (0 = default). Equal styles share an id. */
  intern(style: Style | undefined): number {
    const norm = normalizeStyle(style);
    const key = stableKey(norm);
    const hit = this.styleKeys.get(key);
    if (hit !== undefined) return hit;

    let eff: Style = norm;
    let xfId = 0;
    if (norm.name) {
      const i = this.named.findIndex((n) => n.name.toLowerCase() === (norm.name as string).toLowerCase());
      if (i < 0) throw new InvalidValueError(`Unknown named style "${norm.name}" — register it first (addBuiltinStyles / addNamedStyle in excel-forge/styles)`);
      eff = { ...(this.named[i] as NamedStyleRecord).base, ...norm };
      xfId = i + 1;
    }
    const xf: Mutable<XfRecord> = this.xfFor(eff);
    if (xfId) xf.xfId = xfId;
    if (eff.checkbox) xf.checkbox = true;
    const id = this.xfPool.add(xf);
    if (id >= MAX_CELL_FORMATS) throw new TooManyStylesError(MAX_CELL_FORMATS);
    // Two different style objects can map to the same xf only if normalisation differs; keep 1:1.
    this.styles[id] = this.styles[id] ?? norm;
    this.styleKeys.set(key, id);
    return id;
  }

  private numFmtId(format: string | undefined): number {
    if (format === undefined) return 0;
    const builtin = builtinIdFor(format);
    if (builtin !== undefined) return builtin;
    let id = this.customNumFmts.get(format);
    if (id === undefined) {
      id = FIRST_CUSTOM_NUMFMT + this.customNumFmts.size;
      this.customNumFmts.set(format, id);
    }
    return id;
  }

  private xfFor(s: Style): Mutable<XfRecord> {
    const xf: Mutable<XfRecord> = {
      fontId: this.fontPool.add(normalizeFont(s.font)),
      fillId: s.fill ? this.fillPool.add(s.fill) : 0,
      borderId: s.border ? this.borderPool.add(s.border) : 0,
      numFmtId: this.numFmtId(s.numFmt),
    };
    if (s.alignment) xf.alignment = s.alignment;
    if (s.protection) xf.protection = s.protection;
    return xf;
  }

  /** Register a named cell style (cellStyleXfs + cellStyles). Re-registering a name is a no-op. */
  registerNamedStyle(name: string, base: Style, builtinId?: number): void {
    if (this.named.some((n) => n.name.toLowerCase() === name.toLowerCase())) return;
    const norm = normalizeStyle({ ...base, name: undefined as never });
    this.named.push({ name, base: norm, xf: this.xfFor(norm), ...(builtinId !== undefined ? { builtinId } : {}) });
  }

  get namedStyles(): readonly NamedStyleRecord[] {
    return this.named;
  }

  /** True when any cell format shows a checkbox (needs the feature property bag part). */
  get usesCheckboxes(): boolean {
    return this.xfPool.items.some((x) => x.checkbox);
  }

  /** The (frozen, normalised) style for an id. */
  get(id: number): Style {
    return this.styles[id] ?? (this.styles[0] as Style);
  }

  /** Id of `base` with the given top-level fields replaced (`null` removes a field). */
  merge(baseId: number, patch: { readonly [K in keyof Style]?: Style[K] | null }): number {
    const next: Record<string, unknown> = { ...this.get(baseId) };
    for (const k of Object.keys(patch) as (keyof Style)[]) {
      const v = patch[k];
      if (v === null || v === undefined) delete next[k];
      else next[k] = v;
    }
    return this.intern(next as Style);
  }

  /**
   * Differential format (dxf) id for conditional formatting / table styles. Only the given fields
   * are stored — no defaults are filled in, so the rule overrides just what it specifies.
   */
  internDxf(style: Style): number {
    const out: Mutable<Style> = {};
    if (style.font) {
      const f: Mutable<Font> = {};
      for (const k of Object.keys(style.font) as (keyof Font)[]) {
        const v = style.font[k];
        if (v !== undefined && v !== false) (f as Record<string, unknown>)[k] = k === 'color' ? normalizeColor(v as Color) : k === 'underline' && v === true ? 'single' : v;
      }
      out.font = f;
    }
    const fill = normalizeFill(style.fill);
    if (fill) out.fill = fill;
    const border = normalizeBorder(style.border);
    if (border) out.border = border;
    if (style.numFmt) out.numFmt = style.numFmt;
    return this.dxfPool.add(freezeDeep(out));
  }

  get dxfs(): readonly Style[] {
    return this.dxfPool.items;
  }

  /** @internal Number-format id used by dxfs (registers custom formats). */
  formatId(format: string): number {
    return this.numFmtId(format);
  }

  /** @internal Replace font 0, the workbook default font (the reader keeps the file's default). */
  setDefaultFont(font: Font): void {
    this.fontPool.replace(0, normalizeFont(font));
  }

  get size(): number {
    return this.xfPool.items.length;
  }

  // ---- read access for the styles.xml serializer ----
  get fonts(): readonly Font[] {
    return this.fontPool.items;
  }
  get fills(): readonly Fill[] {
    return this.fillPool.items;
  }
  get borders(): readonly Border[] {
    return this.borderPool.items;
  }
  get numFmts(): ReadonlyMap<string, number> {
    return this.customNumFmts;
  }
  get xfs(): readonly XfRecord[] {
    return this.xfPool.items;
  }
}
