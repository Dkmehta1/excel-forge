/**
 * AutoFilter criteria and sort state (`excel-forge/filters`): value lists, custom conditions,
 * top/bottom N, plus sort conditions. With `apply` (default) the rows that do not match are hidden,
 * which is what Excel shows for a filtered sheet.
 */
import { columnToLetters, formatRange, parseRange } from '../core/address';
import type { RangeRef } from '../core/address';
import { InvalidValueError } from '../core/errors';
import type { FeatureHandler, ReaderFeature } from '../core/extensions';
import { valueToText } from '../core/types';
import type { Worksheet } from '../core/worksheet';
import { escapeAttr } from '../xml/escape';
import { forEachChild } from '../xml/tokenizer';
import { parseBool, parseIntOr } from '../xml/values';

export type FilterOperator = 'equal' | 'notEqual' | 'greaterThan' | 'greaterThanOrEqual' | 'lessThan' | 'lessThanOrEqual';

export interface FilterColumn {
  /** 0-based column offset inside the filter range. */
  readonly column: number;
  /** Show only these values (compared as displayed text). */
  readonly values?: readonly string[];
  /** Also show blank cells (with `values`). */
  readonly blanks?: boolean;
  /** One or two conditions; `and` (default false = OR). Values may use * and ? wildcards. */
  readonly custom?: { readonly and?: boolean; readonly conditions: readonly { readonly operator: FilterOperator; readonly value: string | number }[] };
  /** Top / bottom N items or percent. */
  readonly top10?: { readonly bottom?: boolean; readonly percent?: boolean; readonly value: number };
}

export interface SortCondition {
  /** 0-based column offset inside the filter range. */
  readonly column: number;
  readonly descending?: boolean;
}

export interface AutoFilterOptions {
  readonly columns?: readonly FilterColumn[];
  readonly sort?: readonly SortCondition[];
  /** Hide rows that do not match the criteria (default true). */
  readonly apply?: boolean;
}

interface FilterData {
  range: RangeRef | null;
  columns: FilterColumn[];
  sort: SortCondition[];
}

function wildcard(pattern: string, text: string): boolean {
  // Linear glob match (* and ?), case-insensitive like Excel.
  const p = pattern.toLowerCase();
  const t = text.toLowerCase();
  let pi = 0, ti = 0, star = -1, mark = 0;
  while (ti < t.length) {
    if (pi < p.length && (p[pi] === '?' || p[pi] === t[ti])) { pi++; ti++; }
    else if (pi < p.length && p[pi] === '*') { star = pi++; mark = ti; }
    else if (star >= 0) { pi = star + 1; ti = ++mark; }
    else return false;
  }
  while (pi < p.length && p[pi] === '*') pi++;
  return pi === p.length;
}

function compare(op: FilterOperator, cell: unknown, value: string | number): boolean {
  const n = typeof cell === 'number' ? cell : cell instanceof Date ? NaN : Number(cell);
  const target = typeof value === 'number' ? value : Number(value);
  if (typeof value === 'number' || (!Number.isNaN(target) && !Number.isNaN(n) && typeof value === 'string' && value.trim() !== '')) {
    if (Number.isNaN(n)) return op === 'notEqual';
    switch (op) {
      case 'equal': return n === target;
      case 'notEqual': return n !== target;
      case 'greaterThan': return n > target;
      case 'greaterThanOrEqual': return n >= target;
      case 'lessThan': return n < target;
      case 'lessThanOrEqual': return n <= target;
    }
  }
  const text = valueToText(cell as never);
  const eq = wildcard(String(value), text);
  if (op === 'equal') return eq;
  if (op === 'notEqual') return !eq;
  const c = text.localeCompare(String(value));
  return op === 'greaterThan' ? c > 0 : op === 'greaterThanOrEqual' ? c >= 0 : op === 'lessThan' ? c < 0 : c <= 0;
}

export const autoFilterHandler: FeatureHandler<FilterData> = {
  key: 'filters',
  slot: 'autoFilter',
  create: (): FilterData => ({ range: null, columns: [], sort: [] }),
  isEmpty: (d: FilterData): boolean => d.range === null,
  writeSheet(ctx, d: FilterData): void {
    const r = d.range as RangeRef;
    let x = `<autoFilter ref="${formatRange(r)}">`;
    for (const c of [...d.columns].sort((a, b) => a.column - b.column)) {
      x += `<filterColumn colId="${c.column}">`;
      if (c.values) {
        x += `<filters${c.blanks ? ' blank="1"' : ''}>${c.values.map((v) => `<filter val="${escapeAttr(v)}"/>`).join('')}</filters>`;
      } else if (c.custom) {
        x += `<customFilters${c.custom.and ? ' and="1"' : ''}>${c.custom.conditions.slice(0, 2).map((k) => `<customFilter${k.operator === 'equal' ? '' : ` operator="${k.operator}"`} val="${escapeAttr(String(k.value))}"/>`).join('')}</customFilters>`;
      } else if (c.top10) {
        x += `<top10${c.top10.bottom ? ' top="0"' : ''}${c.top10.percent ? ' percent="1"' : ''} val="${c.top10.value}"/>`;
      }
      x += '</filterColumn>';
    }
    x += '</autoFilter>';
    if (d.sort.length) {
      const body = { ...r, top: r.top + 1 };
      x += `<sortState ref="${formatRange(body)}">`;
      for (const s of d.sort) {
        const col = r.left + s.column;
        x += `<sortCondition${s.descending ? ' descending="1"' : ''} ref="${columnToLetters(col)}${body.top}:${columnToLetters(col)}${body.bottom}"/>`;
      }
      x += '</sortState>';
    }
    ctx.xml.raw(x);
  },
};

/** Set the sheet's AutoFilter range with criteria and/or sort state. */
export function setAutoFilter(sheet: Worksheet, range: string, options: AutoFilterOptions = {}): void {
  const r = parseRange(range);
  const width = r.right - r.left + 1;
  for (const c of [...(options.columns ?? []), ...(options.sort ?? [])]) {
    if (!Number.isInteger(c.column) || c.column < 0 || c.column >= width) throw new InvalidValueError(`Filter column ${c.column} is outside ${range}`);
  }
  sheet.autoFilter = formatRange(r);
  const d = sheet.extension(autoFilterHandler);
  d.range = r;
  d.columns = [...(options.columns ?? [])];
  d.sort = [...(options.sort ?? [])];
  if (options.apply === false || d.columns.length === 0) return;

  // Pre-compute top-10 thresholds per column.
  const thresholds = new Map<number, (v: unknown) => boolean>();
  for (const c of d.columns) {
    if (!c.top10) continue;
    const nums: number[] = [];
    for (let row = r.top + 1; row <= r.bottom; row++) {
      const v = sheet.getValueAt(row, r.left + c.column);
      if (typeof v === 'number') nums.push(v);
    }
    nums.sort((a, b) => (c.top10?.bottom ? a - b : b - a));
    const count = c.top10.percent ? Math.max(1, Math.round((nums.length * c.top10.value) / 100)) : c.top10.value;
    const cut = nums[Math.min(nums.length, count) - 1];
    thresholds.set(c.column, (v) => typeof v === 'number' && cut !== undefined && (c.top10?.bottom ? v <= cut : v >= cut));
  }
  for (let row = r.top + 1; row <= r.bottom; row++) {
    let visible = true;
    for (const c of d.columns) {
      const v = sheet.getValueAt(row, r.left + c.column);
      if (c.values) {
        const text = valueToText(v);
        visible = text === '' ? !!c.blanks : c.values.includes(text);
      } else if (c.custom) {
        const results = c.custom.conditions.map((k) => compare(k.operator, v, k.value));
        visible = c.custom.and ? results.every(Boolean) : results.some(Boolean);
      } else if (c.top10) visible = thresholds.get(c.column)?.(v) ?? true;
      if (!visible) break;
    }
    if (!visible) sheet.getRow(row).hidden = true;
    else if (sheet.findRow(row)?.hidden) sheet.getRow(row).hidden = false;
  }
}

export function getAutoFilter(sheet: Worksheet): { readonly range: string; readonly columns: readonly FilterColumn[]; readonly sort: readonly SortCondition[] } | null {
  const d = sheet.extension(autoFilterHandler);
  return d.range ? { range: formatRange(d.range), columns: d.columns, sort: d.sort } : null;
}

/** Reader feature: `readXlsx(bytes, { features: [filtersReader] })`. */
export const filtersReader: ReaderFeature = {
  key: 'filters',
  elements: ['autoFilter', 'sortState'],
  readSheet({ sheet, xml }): void {
    const d = sheet.extension(autoFilterHandler);
    if (xml.name === 'autoFilter') {
      const ref = xml.attrs['ref'];
      if (!ref) return;
      sheet.autoFilter = ref;
      d.range = parseRange(ref);
      forEachChild(xml, (n) => {
        if (n !== 'filterColumn') return;
        const column = parseIntOr(xml.attrs['colId'], -1);
        if (column < 0) return;
        let col: FilterColumn | undefined;
        forEachChild(xml, (k) => {
          const a = xml.attrs;
          if (k === 'filters') {
            const values: string[] = [];
            const blanks = parseBool(a['blank']);
            forEachChild(xml, (f) => {
              if (f === 'filter' && xml.attrs['val'] !== undefined) values.push(xml.attrs['val']);
            });
            col = { column, values, ...(blanks ? { blanks } : {}) };
          } else if (k === 'customFilters') {
            const and = parseBool(a['and']);
            const conditions: { operator: FilterOperator; value: string | number }[] = [];
            forEachChild(xml, (f) => {
              if (f !== 'customFilter') return;
              const v = xml.attrs['val'] ?? '';
              conditions.push({ operator: (xml.attrs['operator'] ?? 'equal') as FilterOperator, value: v.trim() !== '' && Number.isFinite(Number(v)) ? Number(v) : v });
            });
            col = { column, custom: { ...(and ? { and } : {}), conditions } };
          } else if (k === 'top10') {
            col = { column, top10: { value: Number(a['val'] ?? 10), ...(a['top'] !== undefined && !parseBool(a['top'], true) ? { bottom: true } : {}), ...(parseBool(a['percent']) ? { percent: true } : {}) } };
          }
        });
        if (col) d.columns.push(col);
      });
    } else if (xml.name === 'sortState' && d.range) {
      const left = d.range.left;
      forEachChild(xml, (n) => {
        if (n !== 'sortCondition' || !xml.attrs['ref']) return;
        const ref = parseRange(xml.attrs['ref']);
        d.sort.push({ column: ref.left - left, ...(parseBool(xml.attrs['descending']) ? { descending: true } : {}) });
      });
    }
  },
};
