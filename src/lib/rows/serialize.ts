/**
 * Shared serialization for the array-based writers (`writeRows` and the streaming writer):
 * cell XML, a tiny style registry (number format × bold), the styles part and package parts.
 */
import { columnToLetters } from '../core/address';
import { dateToSerial } from '../core/date';
import type { DateMode } from '../core/date';
import { InvalidSheetNameError, InvalidValueError } from '../core/errors';
import { addFunctionPrefixes } from '../core/formula-names';
import { MAX_CELL_TEXT } from '../core/limits';
import type { CellError } from '../core/types';
import { R_NS, RelType } from '../opc/relationships';
import { escapeAttr, escapeText, textElement } from '../xml/escape';
import { XML_DECLARATION } from '../xml/writer';

export type RowValue = string | number | boolean | Date | null | undefined | CellError | { readonly formula: string; readonly result?: string | number | boolean };

export interface SheetLayout {
  /** Column widths in characters (index 0 = column A). */
  readonly widths?: readonly (number | undefined)[];
  /** Number format per column, e.g. ["@", "yyyy-mm-dd", "#,##0.00"]. */
  readonly formats?: readonly (string | undefined)[];
  /** First row is a header: bold, frozen, with filter buttons. */
  readonly header?: boolean;
}

export const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

/** Number format × bold → cellXfs index. */
export class StyleRegistry {
  private readonly fmtIds = new Map<string, number>();
  private readonly xfs: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  private readonly index = new Map<string, number>([['|0', 0]]);

  id(fmt: string | undefined, bold: boolean): number {
    const key = `${fmt ?? ''}|${bold ? 1 : 0}`;
    let id = this.index.get(key);
    if (id === undefined) {
      let numFmtId = 0;
      if (fmt && fmt !== 'General') {
        numFmtId = this.fmtIds.get(fmt) ?? 164 + this.fmtIds.size;
        this.fmtIds.set(fmt, numFmtId);
      }
      id = this.xfs.length;
      this.xfs.push(`<xf numFmtId="${numFmtId}" fontId="${bold ? 1 : 0}" fillId="0" borderId="0" xfId="0"${numFmtId ? ' applyNumberFormat="1"' : ''}${bold ? ' applyFont="1"' : ''}/>`);
      this.index.set(key, id);
    }
    return id;
  }

  xml(): string {
    const numFmts = [...this.fmtIds].map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`).join('');
    return `${XML_DECLARATION}<styleSheet xmlns="${MAIN}">${numFmts ? `<numFmts count="${this.fmtIds.size}">${numFmts}</numFmts>` : ''}` +
      '<fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  }
}

/** Shared-strings table, or inline strings when `inline` is true (constant memory). */
export class StringTable {
  private readonly map = new Map<string, number>();
  private readonly items: string[] = [];
  private refs = 0;

  get size(): number {
    return this.items.length;
  }

  index(s: string): number {
    this.refs++;
    let i = this.map.get(s);
    if (i === undefined) {
      i = this.items.length;
      this.map.set(s, i);
      this.items.push(textElement('t', s));
    }
    return i;
  }

  xml(): string {
    return `${XML_DECLARATION}<sst xmlns="${MAIN}" count="${this.refs}" uniqueCount="${this.items.length}"><si>${this.items.join('</si><si>')}</si></sst>`;
  }
}

export interface CellContext {
  readonly styles: StyleRegistry;
  /** null → inline strings */
  readonly strings: StringTable | null;
  readonly dateFormat: string;
  readonly date: { readonly date1904: boolean; readonly mode: DateMode };
}

const letterCache: string[] = [];
const letters = (c: number): string => (letterCache[c] ??= columnToLetters(c + 1));

/** XML of one row (`n` is 1-based). */
export function rowXml(n: number, row: readonly RowValue[], layout: SheetLayout, ctx: CellContext, bold: boolean): string {
  let out = `<row r="${n}">`;
  for (let c = 0; c < row.length; c++) {
    const v = row[c];
    if (v === null || v === undefined) continue;
    const ref = `${letters(c)}${n}`;
    const fmt = layout.formats?.[c];
    if (typeof v === 'string') {
      if (v.length > MAX_CELL_TEXT) throw new InvalidValueError(`Row ${n}, column ${c + 1}: text longer than ${MAX_CELL_TEXT} characters`);
      const st = bold || fmt ? ctx.styles.id(fmt, bold) : 0;
      out += ctx.strings
        ? `<c r="${ref}"${st ? ` s="${st}"` : ''} t="s"><v>${ctx.strings.index(v)}</v></c>`
        : `<c r="${ref}"${st ? ` s="${st}"` : ''} t="inlineStr"><is>${textElement('t', v)}</is></c>`;
    } else if (typeof v === 'number') {
      if (!Number.isFinite(v)) throw new InvalidValueError(`Row ${n}, column ${c + 1}: NaN/Infinity cannot be stored`);
      const st = bold || fmt ? ctx.styles.id(fmt, bold) : 0;
      out += `<c r="${ref}"${st ? ` s="${st}"` : ''}><v>${v === 0 ? 0 : v}</v></c>`;
    } else if (typeof v === 'boolean') {
      const st = bold ? ctx.styles.id(fmt, bold) : 0;
      out += `<c r="${ref}"${st ? ` s="${st}"` : ''} t="b"><v>${v ? 1 : 0}</v></c>`;
    } else if (v instanceof Date) {
      out += `<c r="${ref}" s="${ctx.styles.id(fmt ?? ctx.dateFormat, bold)}"><v>${dateToSerial(v, ctx.date)}</v></c>`;
    } else if ('error' in v) {
      out += `<c r="${ref}" t="e"><v>${escapeText(v.error)}</v></c>`;
    } else {
      const res = v.result;
      const st = bold || fmt ? ctx.styles.id(fmt, bold) : 0;
      const t = typeof res === 'string' ? ' t="str"' : typeof res === 'boolean' ? ' t="b"' : '';
      const cached = res === undefined ? '' : `<v>${typeof res === 'boolean' ? (res ? 1 : 0) : escapeText(String(res))}</v>`;
      const f = v.formula.startsWith('=') ? v.formula.slice(1) : v.formula;
      out += `<c r="${ref}"${st ? ` s="${st}"` : ''}${t}><f>${escapeText(addFunctionPrefixes(f))}</f>${cached}</c>`;
    }
  }
  return `${out}</row>`;
}

/** Everything in `<worksheet>` before the rows. */
export function sheetHead(layout: SheetLayout, dimension: string | undefined): string {
  let x = `<worksheet xmlns="${MAIN}"><dimension ref="${dimension ?? 'A1'}"/>`;
  x += layout.header
    ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>'
    : '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
  x += '<sheetFormatPr defaultRowHeight="15"/>';
  if (layout.widths?.some((w) => w !== undefined)) {
    x += '<cols>';
    layout.widths.forEach((w, i) => {
      if (w !== undefined) x += `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`;
    });
    x += '</cols>';
  }
  return `${x}<sheetData>`;
}

/** Everything after the rows. */
export function sheetTail(layout: SheetLayout, rows: number, maxCol: number): string {
  const filter = layout.header && rows && maxCol ? `<autoFilter ref="A1:${columnToLetters(maxCol)}${rows}"/>` : '';
  return `</sheetData>${filter}</worksheet>`;
}

export function checkSheetName(n: string, taken: Set<string>): string {
  if (!n || n.length > 31 || /[:\\/?*[\]]/.test(n) || n.startsWith("'") || n.endsWith("'")) throw new InvalidSheetNameError(n, 'invalid Excel sheet name');
  if (taken.has(n.toLowerCase())) throw new InvalidSheetNameError(n, 'duplicate sheet name');
  taken.add(n.toLowerCase());
  return n;
}

/** [Content_Types].xml, package rels, workbook.xml and its rels for N sheets. */
export function packageParts(sheetNames: readonly string[], hasStrings: boolean, date1904: boolean): [string, string][] {
  const rel = (id: string, type: string, target: string): string => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
  const sheets = sheetNames.map((n, i) => `<sheet name="${escapeAttr(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('');
  return [
    [
      '[Content_Types].xml',
      `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        `<Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>` +
        (hasStrings ? `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>` : '') +
        sheetNames.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.worksheet+xml"/>`).join('') + '</Types>',
    ],
    ['_rels/.rels', `${XML_DECLARATION}<Relationships xmlns="${PKG_REL}">${rel('rId1', RelType.officeDocument, 'xl/workbook.xml')}</Relationships>`],
    [
      'xl/workbook.xml',
      `${XML_DECLARATION}<workbook xmlns="${MAIN}" xmlns:r="${R_NS}"><workbookPr${date1904 ? ' date1904="1"' : ''}/><bookViews><workbookView/></bookViews>` +
        `<sheets>${sheets}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `${XML_DECLARATION}<Relationships xmlns="${PKG_REL}">${sheetNames.map((_, i) => rel(`rId${i + 1}`, RelType.worksheet, `worksheets/sheet${i + 1}.xml`)).join('')}` +
        rel(`rId${sheetNames.length + 1}`, RelType.styles, 'styles.xml') +
        (hasStrings ? rel(`rId${sheetNames.length + 2}`, RelType.sharedStrings, 'sharedStrings.xml') : '') + '</Relationships>',
    ],
  ];
}
