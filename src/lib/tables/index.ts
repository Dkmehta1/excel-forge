/**
 * Tables / ListObjects (`excel-forge/tables`): name, range, header row, totals row with SUBTOTAL
 * formulas, built-in table styles, banded rows/columns, filter buttons.
 *
 * Guards against Excel's "repair" triggers: invalid or duplicate names (workbook-wide,
 * case-insensitive), overlapping tables, header cells that don't match column names,
 * a sheet AutoFilter on top of a table, and merged cells inside a table.
 */
import { formatRange, looksLikeCellRef, parseRange, rangesOverlap } from '../core/address';
import type { RangeRef } from '../core/address';
import { InvalidValueError } from '../core/errors';
import type { ValidationIssue } from '../core/errors';
import type { FeatureHandler, ReaderFeature } from '../core/extensions';
import { valueToText } from '../core/types';
import type { Worksheet } from '../core/worksheet';
import { R_NS } from '../opc/relationships';
import { MAIN_NS } from '../styles/serialize';
import { XmlTokenizer, forEachChild, END, OPEN } from '../xml/tokenizer';
import { XML_DECLARATION, formatAttrs } from '../xml/writer';
import { parseBool, parseIntOr } from '../xml/values';
import { utf8Encode } from '../platform/bytes';

export type TotalsFunction = 'sum' | 'average' | 'count' | 'countNums' | 'max' | 'min' | 'stdDev' | 'var' | 'none';

export interface TableColumnOptions {
  readonly name: string;
  readonly totalsRowFunction?: TotalsFunction;
  /** Text shown in the totals row (usually on the first column, e.g. "Total"). */
  readonly totalsRowLabel?: string;
}

export interface TableStyleOptions {
  /** Built-in style, e.g. "TableStyleMedium2", "TableStyleLight9", "TableStyleDark1". */
  readonly theme?: string;
  readonly showRowStripes?: boolean;
  readonly showColumnStripes?: boolean;
  readonly showFirstColumn?: boolean;
  readonly showLastColumn?: boolean;
}

export interface TableOptions {
  readonly name: string;
  /** Whole table range including header and totals rows, e.g. "A1:E21". */
  readonly ref: string;
  /** Default true. */
  readonly headerRow?: boolean;
  /** Adds a totals row as the last row of `ref`. Default false. */
  readonly totalsRow?: boolean;
  /** Column names; default: taken from the header cells. Header cells are set to these names. */
  readonly columns?: readonly TableColumnOptions[];
  readonly style?: TableStyleOptions;
  /** Show filter buttons on the header row. Default true. */
  readonly autoFilter?: boolean;
}

export interface Table {
  readonly name: string;
  readonly ref: string;
  readonly headerRow: boolean;
  readonly totalsRow: boolean;
  readonly columns: readonly TableColumnOptions[];
  readonly style: TableStyleOptions;
  readonly autoFilter: boolean;
}

interface StoredTable extends Table {
  readonly range: RangeRef;
}

const SUBTOTAL_CODES: Readonly<Record<Exclude<TotalsFunction, 'none'>, number>> = {
  average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, sum: 109, var: 110,
};

const TABLE_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
const TABLE_REL = `${R_NS}/table`;

/** Column names inside structured references escape [ ] # ' with a leading apostrophe. */
function structuredColumn(name: string): string {
  return name.replace(/[[\]#']/g, "'$&");
}

function checkName(name: string): string | undefined {
  if (name.length === 0 || name.length > 255) return 'must be 1–255 characters';
  if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name)) return 'must start with a letter or "_" and contain only letters, digits, "_" and "."';
  if (looksLikeCellRef(name)) return 'looks like a cell reference';
  return undefined;
}

function workbookTables(sheet: Worksheet): StoredTable[] {
  const all: StoredTable[] = [];
  for (const ws of sheet.workbook.worksheets) {
    for (const { handler, data } of ws.extensionEntries()) {
      if (handler.key === tablesHandler.key) for (const t of data as StoredTable[]) all.push(t);
    }
  }
  return all;
}

export const tablesHandler: FeatureHandler<StoredTable[]> = {
  key: 'tables',
  slot: 'tableParts',
  create: (): StoredTable[] => [],
  isEmpty: (d: StoredTable[]): boolean => d.length === 0,
  validate(sheet: Worksheet, tables: StoredTable[]): readonly ValidationIssue[] {
    const issues: ValidationIssue[] = [];
    const push = (code: string, message: string): void => {
      issues.push({ code, sheet: sheet.name, message });
    };
    const af = sheet.autoFilter;
    tables.forEach((t, i) => {
      const bad = checkName(t.name);
      if (bad) push('TABLE_NAME', `Table name "${t.name}" ${bad}`);
      if (sheet.workbook.definedNames.some((n) => n.name.toLowerCase() === t.name.toLowerCase())) {
        push('TABLE_NAME', `Table name "${t.name}" clashes with a defined name`);
      }
      for (const other of tables.slice(i + 1)) {
        if (rangesOverlap(t.range, other.range)) push('TABLE_OVERLAP', `Tables "${t.name}" and "${other.name}" overlap`);
      }
      if (af && rangesOverlap(parseRange(af), t.range)) push('TABLE_AUTOFILTER', `Sheet AutoFilter overlaps table "${t.name}"`);
      for (const m of sheet.mergeRanges()) {
        if (rangesOverlap(m, t.range)) push('TABLE_MERGE', `Table "${t.name}" contains merged cells (${formatRange(m)})`);
      }
      if (t.headerRow) {
        t.columns.forEach((c, ci) => {
          const v = sheet.getValueAt(t.range.top, t.range.left + ci);
          if (valueToText(v) !== c.name) push('TABLE_HEADER', `Header cell of column "${c.name}" in "${t.name}" does not match the column name`);
        });
      }
    });
    // Workbook-wide name uniqueness: report once, from the sheet holding the later duplicate.
    const all = workbookTables(sheet);
    for (const t of tables) {
      const first = all.find((o) => o.name.toLowerCase() === t.name.toLowerCase());
      if (first && first !== t) push('TABLE_DUPLICATE', `Table name "${t.name}" is used more than once`);
    }
    return issues;
  },
  writeSheet(ctx, tables: StoredTable[]): void {
    const ids: string[] = [];
    for (const t of tables) {
      const part = ctx.parts.allocate('xl/tables/table', '.xml');
      const id = Number(part.slice('xl/tables/table'.length, -4));
      const r = t.range;
      const dataBottom = t.totalsRow ? r.bottom - 1 : r.bottom;
      let x = `${XML_DECLARATION}<table xmlns="${MAIN_NS}"${formatAttrs({
        id,
        name: t.name,
        displayName: t.name,
        ref: formatRange(r),
        headerRowCount: t.headerRow ? undefined : '0',
        totalsRowCount: t.totalsRow ? 1 : undefined,
        totalsRowShown: t.totalsRow ? undefined : '0',
      })}>`;
      if (t.headerRow && t.autoFilter) x += `<autoFilter ref="${formatRange({ ...r, bottom: dataBottom })}"/>`;
      x += `<tableColumns count="${t.columns.length}">`;
      t.columns.forEach((c, i) => {
        x += `<tableColumn${formatAttrs({
          id: i + 1,
          name: c.name,
          totalsRowLabel: c.totalsRowLabel,
          totalsRowFunction: c.totalsRowFunction && c.totalsRowFunction !== 'none' ? c.totalsRowFunction : undefined,
        })}/>`;
      });
      x += '</tableColumns>';
      const s = t.style;
      x += `<tableStyleInfo${formatAttrs({
        name: s.theme ?? 'TableStyleMedium2',
        showFirstColumn: s.showFirstColumn ? '1' : '0',
        showLastColumn: s.showLastColumn ? '1' : '0',
        showRowStripes: s.showRowStripes === false ? '0' : '1',
        showColumnStripes: s.showColumnStripes ? '1' : '0',
      })}/></table>`;
      ctx.parts.add(part, utf8Encode(x));
      ctx.contentTypes.addOverride(part, TABLE_CT);
      ids.push(ctx.rels.add(TABLE_REL, `../tables/table${id}.xml`));
    }
    ctx.xml.raw(`<tableParts count="${ids.length}">${ids.map((id) => `<tablePart r:id="${id}"/>`).join('')}</tableParts>`);
  },
};

function store(sheet: Worksheet, t: StoredTable): Table {
  sheet.extension(tablesHandler).push(t);
  return t;
}

/** Add a table. Writes header names into the header cells and SUBTOTAL formulas into the totals row. */
export function addTable(sheet: Worksheet, options: TableOptions): Table {
  const bad = checkName(options.name);
  if (bad) throw new InvalidValueError(`Table name "${options.name}" ${bad}`);
  if (workbookTables(sheet).some((t) => t.name.toLowerCase() === options.name.toLowerCase())) {
    throw new InvalidValueError(`A table named "${options.name}" already exists in this workbook`);
  }
  const range = parseRange(options.ref);
  const headerRow = options.headerRow ?? true;
  const totalsRow = options.totalsRow ?? false;
  const width = range.right - range.left + 1;
  const minRows = (headerRow ? 1 : 0) + (totalsRow ? 1 : 0) + 1;
  if (range.bottom - range.top + 1 < minRows) throw new InvalidValueError(`Table range ${options.ref} is too small`);
  for (const t of sheet.extension(tablesHandler)) {
    if (rangesOverlap(t.range, range)) throw new InvalidValueError(`Table "${options.name}" overlaps table "${t.name}"`);
  }

  let columns: TableColumnOptions[];
  if (options.columns) {
    if (options.columns.length !== width) {
      throw new InvalidValueError(`Table "${options.name}" spans ${width} columns but ${options.columns.length} were given`);
    }
    columns = [...options.columns];
  } else {
    columns = [];
    for (let i = 0; i < width; i++) {
      const text = headerRow ? valueToText(sheet.getValueAt(range.top, range.left + i)).trim() : '';
      columns.push({ name: text || `Column${i + 1}` });
    }
  }
  const seen = new Set<string>();
  for (const c of columns) {
    const key = c.name.toLowerCase();
    if (!c.name) throw new InvalidValueError(`Table "${options.name}" has an empty column name`);
    if (seen.has(key)) throw new InvalidValueError(`Table "${options.name}" has duplicate column name "${c.name}"`);
    seen.add(key);
  }

  if (headerRow) columns.forEach((c, i) => sheet.setValueAt(range.top, range.left + i, c.name));
  if (totalsRow) {
    columns.forEach((c, i) => {
      const fn = c.totalsRowFunction;
      if (fn && fn !== 'none') {
        sheet.setValueAt(range.bottom, range.left + i, {
          formula: `SUBTOTAL(${SUBTOTAL_CODES[fn]},${options.name}[${structuredColumn(c.name)}])`,
        });
      } else if (c.totalsRowLabel) sheet.setValueAt(range.bottom, range.left + i, c.totalsRowLabel);
    });
  }

  return store(sheet, {
    name: options.name,
    ref: formatRange(range),
    range,
    headerRow,
    totalsRow,
    columns,
    style: { ...options.style },
    autoFilter: options.autoFilter ?? true,
  });
}

export function getTables(sheet: Worksheet): readonly Table[] {
  return sheet.extension(tablesHandler);
}

/** Reader feature: `readXlsx(bytes, { features: [tablesReader] })`. */
export const tablesReader: ReaderFeature = {
  key: 'tables',
  elements: ['tableParts'],
  readSheet(ctx): void {
    const { sheet, xml } = ctx;
    const targets: string[] = [];
    forEachChild(xml, (name) => {
      const id = xml.attrs['r:id'] ?? xml.attrs['id'];
      const rel = id !== undefined ? ctx.rels.get(id) : undefined;
      if (name === 'tablePart' && rel && !rel.external) targets.push(rel.target);
    });
    for (const target of targets) {
      ctx.defer(async () => {
        const tok = new XmlTokenizer(await ctx.readPart(target), { maxXmlDepth: 64, maxAttributes: 100, maxTextLength: 1 << 20 });
        let table: { -readonly [K in keyof StoredTable]: StoredTable[K] } | undefined;
        const columns: TableColumnOptions[] = [];
        let autoFilter = false;
        for (let t = tok.next(); t !== END; t = tok.next()) {
          if (t !== OPEN) continue;
          const a = tok.attrs;
          if (tok.name === 'table' && a['ref']) {
            const range = parseRange(a['ref']);
            table = {
              name: a['displayName'] ?? a['name'] ?? `Table${columns.length + 1}`,
              ref: formatRange(range),
              range,
              headerRow: a['headerRowCount'] !== '0',
              totalsRow: parseIntOr(a['totalsRowCount'], 0) > 0,
              columns,
              style: {},
              autoFilter: false,
            };
          } else if (tok.name === 'autoFilter') autoFilter = true;
          else if (tok.name === 'tableColumn' && a['name'] !== undefined) {
            const fn = a['totalsRowFunction'];
            columns.push({
              name: a['name'],
              ...(fn && fn !== 'custom' && fn !== 'none' ? { totalsRowFunction: fn as TotalsFunction } : {}),
              ...(a['totalsRowLabel'] ? { totalsRowLabel: a['totalsRowLabel'] } : {}),
            });
          } else if (tok.name === 'tableStyleInfo' && table) {
            table.style = {
              ...(a['name'] ? { theme: a['name'] } : {}),
              showRowStripes: parseBool(a['showRowStripes']),
              showColumnStripes: parseBool(a['showColumnStripes']),
              showFirstColumn: parseBool(a['showFirstColumn']),
              showLastColumn: parseBool(a['showLastColumn']),
            };
          }
        }
        if (table) {
          table.autoFilter = autoFilter;
          store(sheet, table);
        }
      });
    }
  },
};
