/**
 * Pivot tables (`excel-forge/pivots`): create a pivot table from a worksheet range.
 *
 *   addPivotTable(report, {
 *     source: 'Sales!$A$1:$E$5000', anchor: 'A3',
 *     rows: ['Region'], columns: ['Year'], filters: ['Product'],
 *     values: [{ field: 'Revenue', summary: 'sum', numFmt: '#,##0' }],
 *   });
 *
 * The pivot cache definition lists each axis field's items, and the table is laid out with its
 * computed items, so Excel shows it immediately. It is also marked refresh-on-load, so Excel
 * rebuilds it from the source data when the file opens.
 */
import { formatAddress, parseAddress, parseRange } from '../core/address';
import { InvalidValueError } from '../core/errors';
import type { FeatureHandler, PackageWriteContext } from '../core/extensions';
import { isFormula, valueToText } from '../core/types';
import type { Worksheet } from '../core/worksheet';
import { R_NS } from '../opc/relationships';
import { utf8Encode } from '../platform/bytes';
import { MAIN_NS } from '../styles/serialize';
import { escapeAttr } from '../xml/escape';
import { XML_DECLARATION } from '../xml/writer';

export type PivotSummary = 'sum' | 'count' | 'average' | 'max' | 'min' | 'product' | 'countNums' | 'stdDev' | 'var';

export interface PivotValue {
  /** Source column header. */
  readonly field: string;
  readonly summary?: PivotSummary;
  /** Caption, default e.g. "Sum of Revenue". */
  readonly name?: string;
  readonly numFmt?: string;
}

export interface PivotTableOptions {
  /** Source range including the header row, e.g. "Data!$A$1:$E$500". */
  readonly source: string;
  /** Top-left cell of the pivot table on the target sheet. */
  readonly anchor: string;
  readonly rows?: readonly string[];
  readonly columns?: readonly string[];
  readonly values: readonly PivotValue[];
  /** Report filter fields (shown above the table). */
  readonly filters?: readonly string[];
  readonly name?: string;
  /** Built-in pivot style (default PivotStyleLight16). */
  readonly style?: string;
  readonly grandTotals?: boolean;
}

interface Pivot {
  readonly options: PivotTableOptions;
  cachePart?: string;
  cacheId?: number;
}

const CACHE_DEF_REL = `${R_NS}/pivotCacheDefinition`;
const LABEL: Record<PivotSummary, string> = { sum: 'Sum', count: 'Count', average: 'Average', max: 'Max', min: 'Min', product: 'Product', countNums: 'Count', stdDev: 'StdDev', var: 'Var' };

interface SourceData {
  readonly sheet: string;
  readonly ref: string;
  readonly headers: string[];
  readonly columns: unknown[][];
}

function sourceData(target: Worksheet, source: string): SourceData {
  const bang = source.lastIndexOf('!');
  const sheet = bang < 0 ? target.name : source.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
  const ws = target.workbook.getWorksheet(sheet);
  if (!ws) throw new InvalidValueError(`Pivot source sheet "${sheet}" not found`);
  const r = parseRange(source.slice(bang + 1));
  const headers: string[] = [];
  const columns: unknown[][] = [];
  for (let c = r.left; c <= r.right; c++) {
    headers.push(valueToText(ws.getValueAt(r.top, c) as never) || `Column${c - r.left + 1}`);
    const col: unknown[] = [];
    for (let row = r.top + 1; row <= r.bottom; row++) {
      let v: unknown = ws.getValueAt(row, c);
      if (isFormula(v)) v = v.result;
      col.push(v ?? null);
    }
    columns.push(col);
  }
  return { sheet, ref: `${formatAddress(r.top, r.left)}:${formatAddress(r.bottom, r.right)}`, headers, columns };
}

/** Distinct values in first-seen order (strings compared case-insensitively, like Excel). */
function distinct(values: readonly unknown[]): unknown[] {
  const seen = new Map<string, unknown>();
  for (const v of values) {
    const key = v === null ? '\u0000blank' : typeof v === 'string' ? `s${v.toLowerCase()}` : v instanceof Date ? `d${v.getTime()}` : `${typeof v}${String(v)}`;
    if (!seen.has(key)) seen.set(key, v);
  }
  return [...seen.values()];
}

/** [min, max] without spreading (columns can have millions of values). */
function minMax(nums: readonly number[]): [number, number] {
  let lo = Infinity;
  let hi = -Infinity;
  for (const n of nums) {
    if (n < lo) lo = n;
    if (n > hi) hi = n;
  }
  return [lo, hi];
}

function itemXml(v: unknown): string {
  if (v === null) return '<m/>';
  if (typeof v === 'number') return `<n v="${v}"/>`;
  if (typeof v === 'boolean') return `<b v="${v ? 1 : 0}"/>`;
  if (v instanceof Date) return `<d v="${v.toISOString().slice(0, 19)}"/>`;
  return `<s v="${escapeAttr(valueToText(v as never))}"/>`;
}

function fieldIndex(data: SourceData, name: string): number {
  const i = data.headers.findIndex((h) => h.toLowerCase() === name.toLowerCase());
  if (i < 0) throw new InvalidValueError(`Pivot field "${name}" is not a column of ${data.sheet}!${data.ref}`);
  return i;
}

function cacheXml(data: SourceData, axis: ReadonlySet<number>): string {
  const fields = data.headers.map((h, i) => {
    const col = data.columns[i] as unknown[];
    if (axis.has(i)) {
      const items = distinct(col);
      const hasBlank = items.includes(null);
      const nums = items.filter((v) => typeof v === 'number') as number[];
      const strs = items.some((v) => typeof v === 'string');
      const attrs = strs || !nums.length
        ? `${hasBlank ? ' containsBlank="1"' : ''}`
        : ` containsSemiMixedTypes="0" containsString="0" containsNumber="1"${nums.every(Number.isInteger) ? ' containsInteger="1"' : ''} minValue="${minMax(nums)[0]}" maxValue="${minMax(nums)[1]}"${hasBlank ? ' containsBlank="1"' : ''}`;
      return `<cacheField name="${escapeAttr(h)}" numFmtId="0"><sharedItems${attrs} count="${items.length}">${items.map(itemXml).join('')}</sharedItems></cacheField>`;
    }
    const nums = col.filter((v) => typeof v === 'number') as number[];
    const onlyNums = nums.length > 0 && col.every((v) => v === null || typeof v === 'number');
    const attrs = onlyNums
      ? ` containsSemiMixedTypes="0" containsString="0" containsNumber="1"${nums.every(Number.isInteger) ? ' containsInteger="1"' : ''} minValue="${minMax(nums)[0]}" maxValue="${minMax(nums)[1]}"${col.includes(null) ? ' containsBlank="1"' : ''}`
      : '';
    return `<cacheField name="${escapeAttr(h)}" numFmtId="0"><sharedItems${attrs}/></cacheField>`;
  });
  return (
    `${XML_DECLARATION}<pivotCacheDefinition xmlns="${MAIN_NS}" xmlns:r="${R_NS}" saveData="0" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${data.columns[0]?.length ?? 0}">` +
    `<cacheSource type="worksheet"><worksheetSource ref="${data.ref}" sheet="${escapeAttr(data.sheet)}"/></cacheSource>` +
    `<cacheFields count="${fields.length}">${fields.join('')}</cacheFields></pivotCacheDefinition>`
  );
}

function tableXml(sheet: Worksheet, p: Pivot, data: SourceData, index: number): string {
  const o = p.options;
  const rows = (o.rows ?? []).map((n) => fieldIndex(data, n));
  const cols = (o.columns ?? []).map((n) => fieldIndex(data, n));
  const filters = (o.filters ?? []).map((n) => fieldIndex(data, n));
  const values = o.values.map((v) => ({ ...v, fld: fieldIndex(data, v.field) }));
  const items = new Map<number, unknown[]>();
  for (const f of [...rows, ...cols, ...filters]) items.set(f, distinct(data.columns[f] as unknown[]));
  const totals = o.grandTotals !== false;

  const pivotFields = data.headers.map((_, i) => {
    const axis = rows.includes(i) ? 'axisRow' : cols.includes(i) ? 'axisCol' : filters.includes(i) ? 'axisPage' : '';
    const dataField = values.some((v) => v.fld === i) ? ' dataField="1"' : '';
    if (!axis) return `<pivotField${dataField} showAll="0"/>`;
    const list = items.get(i) as unknown[];
    return `<pivotField axis="${axis}"${dataField} showAll="0"><items count="${list.length + 1}">${list.map((_, k) => `<item x="${k}"/>`).join('')}<item t="default"/></items></pivotField>`;
  });

  // Layout (outline form): one row per item of the first row field (+ nested items when several fields).
  const rowItems: string[] = [];
  const walk = (level: number, prefix: number[]): void => {
    const f = rows[level];
    if (f === undefined) return;
    (items.get(f) as unknown[]).forEach((_, k) => {
      const path = [...prefix, k];
      rowItems.push(`<i${level ? ` r="${level}"` : ''}>${path.slice(level).map((x) => (x ? `<x v="${x}"/>` : '<x/>')).join('')}</i>`);
      walk(level + 1, path);
    });
  };
  walk(0, []);
  if (!rows.length) rowItems.push('<i/>');
  else if (totals) rowItems.push('<i t="grand"><x/></i>');
  const multi = values.length > 1;
  const colItems: string[] = [];
  const firstCol = cols[0];
  if (firstCol !== undefined) {
    // item × value-field combinations; `r="1"` repeats the column item of the previous entry.
    (items.get(firstCol) as unknown[]).forEach((_, k) => {
      const x = k ? `<x v="${k}"/>` : '<x/>';
      if (!multi) colItems.push(`<i>${x}</i>`);
      else values.forEach((__, d) => colItems.push(d ? `<i r="1" i="${d}"><x v="${d}"/></i>` : `<i>${x}<x/></i>`));
    });
    if (totals) values.forEach((_, d) => colItems.push(`<i t="grand"${d ? ` i="${d}"` : ''}><x/></i>`));
  } else if (multi) values.forEach((_, d) => colItems.push(d ? `<i i="${d}"><x v="${d}"/></i>` : '<i><x/></i>'));
  else colItems.push('<i/>');

  const headerRows = firstCol !== undefined || multi ? 2 : 1;
  const height = headerRows + rowItems.length;
  const width = (rows.length ? 1 : 0) + Math.max(1, colItems.length);
  const at = parseAddress(o.anchor);
  const top = at.row + (filters.length ? filters.length + 1 : 0);
  const location =
    `<location ref="${formatAddress(top, at.col)}:${formatAddress(top + height - 1, at.col + width - 1)}" firstHeaderRow="1" firstDataRow="${headerRows}" firstDataCol="${rows.length ? 1 : 0}"` +
    `${filters.length ? ` rowPageCount="${filters.length}" colPageCount="1"` : ''}/>`;

  const colFields = [...cols, ...(multi ? [-2] : [])];
  return (
    `${XML_DECLARATION}<pivotTableDefinition xmlns="${MAIN_NS}" name="${escapeAttr(o.name ?? `PivotTable${index}`)}" cacheId="${p.cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0"${totals ? '' : ' rowGrandTotals="0" colGrandTotals="0"'}>` +
    location +
    `<pivotFields count="${pivotFields.length}">${pivotFields.join('')}</pivotFields>` +
    (rows.length ? `<rowFields count="${rows.length}">${rows.map((f) => `<field x="${f}"/>`).join('')}</rowFields>` : '') +
    `<rowItems count="${rowItems.length}">${rowItems.join('')}</rowItems>` +
    (colFields.length ? `<colFields count="${colFields.length}">${colFields.map((f) => `<field x="${f}"/>`).join('')}</colFields>` : '') +
    `<colItems count="${colItems.length}">${colItems.join('')}</colItems>` +
    (filters.length ? `<pageFields count="${filters.length}">${filters.map((f) => `<pageField fld="${f}" hier="-1"/>`).join('')}</pageFields>` : '') +
    `<dataFields count="${values.length}">${values
      .map((v) => {
        const s = v.summary ?? 'sum';
        const numFmtId = v.numFmt ? ` numFmtId="${sheet.workbook.styles.formatId(v.numFmt)}"` : '';
        return `<dataField name="${escapeAttr(v.name ?? `${LABEL[s]} of ${data.headers[v.fld]}`)}" fld="${v.fld}"${s === 'sum' ? '' : ` subtotal="${s}"`} baseField="0" baseItem="0"${numFmtId}/>`;
      })
      .join('')}</dataFields>` +
    `<pivotTableStyleInfo name="${escapeAttr(o.style ?? 'PivotStyleLight16')}" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`
  );
}

const pivotHandler: FeatureHandler<Pivot[]> = {
  key: 'pivotTables',
  slot: 'tableParts', // no sheet XML of its own: only a relationship to the pivot table part
  create: (): Pivot[] => [],
  isEmpty: (d: Pivot[]): boolean => d.length === 0,
  writeSheet(ctx, pivots: Pivot[]): void {
    for (const p of pivots) {
      if (!p.cachePart) continue;
      const part = ctx.parts.allocate('xl/pivotTables/pivotTable', '.xml');
      const n = Number(part.slice('xl/pivotTables/pivotTable'.length, -4));
      ctx.parts.add(part, utf8Encode(tableXml(ctx.sheet, p, sourceData(ctx.sheet, p.options.source), n)));
      ctx.parts.add(
        `xl/pivotTables/_rels/pivotTable${n}.xml.rels`,
        utf8Encode(`${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${CACHE_DEF_REL}" Target="../pivotCache/${p.cachePart.slice('xl/pivotCache/'.length)}"/></Relationships>`),
      );
      ctx.contentTypes.addOverride(part, 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml');
      ctx.rels.add(`${R_NS}/pivotTable`, `../pivotTables/pivotTable${n}.xml`);
    }
  },
};

/** Workbook-level part: one pivot cache per pivot table (written before the sheets). */
function writeCaches(ctx: PackageWriteContext): void {
  const used = new Set<number>();
  for (const x of ctx.workbook.extraWorkbookXml) if (x.slot === 'pivotCaches') for (const m of x.xml.matchAll(/cacheId="(\d+)"/g)) used.add(Number(m[1]));
  let next = 1;
  for (const ws of ctx.workbook.worksheets) {
    for (const p of ws.extension(pivotHandler)) {
      while (used.has(next)) next++;
      const o = p.options;
      const data = sourceData(ws, o.source);
      const axis = new Set([...(o.rows ?? []), ...(o.columns ?? []), ...(o.filters ?? [])].map((f) => fieldIndex(data, f)));
      const part = ctx.parts.allocate('xl/pivotCache/pivotCacheDefinition', '.xml');
      ctx.parts.add(part, utf8Encode(cacheXml(data, axis)));
      ctx.contentTypes.addOverride(part, 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml');
      const rid = ctx.addWorkbookRel(CACHE_DEF_REL, part.slice('xl/'.length));
      ctx.pivotCaches.push(`<pivotCache cacheId="${next}" r:id="${rid}"/>`);
      p.cachePart = part;
      p.cacheId = next;
      used.add(next);
    }
  }
}

/** Create a pivot table on `sheet` from a source range. */
export function addPivotTable(sheet: Worksheet, options: PivotTableOptions): PivotTableOptions {
  if (!options.values.length) throw new InvalidValueError('A pivot table needs at least one value field');
  if ((options.columns?.length ?? 0) > 1) throw new InvalidValueError('Pivot tables support one column field');
  parseAddress(options.anchor);
  const data = sourceData(sheet, options.source); // validates the source and field names now
  for (const f of [...(options.rows ?? []), ...(options.columns ?? []), ...(options.filters ?? []), ...options.values.map((v) => v.field)]) fieldIndex(data, f);
  sheet.extension(pivotHandler).push({ options });
  sheet.workbook.writeHooks.set('pivotCaches', writeCaches);
  return options;
}

export function getPivotTables(sheet: Worksheet): readonly PivotTableOptions[] {
  return sheet.extension(pivotHandler).map((p) => p.options);
}
