/**
 * `readOds(bytes)` — OpenDocument Spreadsheet (.ods) → Workbook.
 * Values, formulas (OpenFormula → Excel syntax), merges, repeated rows/columns (bounded), sheet
 * visibility, column widths and basic cell styles (bold/italic/underline/color/fill/number format).
 */
import { dateToSerial } from '../core/date';
import type { DateMode } from '../core/date';
import { InvalidFileError, LimitExceededError } from '../core/errors';
import { MAX_CELL_TEXT, MAX_COLS, MAX_ROWS } from '../core/limits';
import { ERROR_VALUES } from '../core/types';
import type { CellValue, ErrorCode, ScalarValue } from '../core/types';
import { Workbook } from '../core/workbook';
import type { Worksheet } from '../core/worksheet';
import type { Fill, Font, Style } from '../styles/model';
import { utf8Decode } from '../platform/bytes';
import { END, OPEN, CLOSE, TEXT, XmlTokenizer } from '../xml/tokenizer';
import type { XmlAttrs } from '../xml/tokenizer';
import { resolveLimits } from '../zip/limits';
import type { ReaderLimits } from '../zip/limits';
import { openZip } from '../zip/reader';
import type { ZipArchive } from '../zip/reader';
import { MAX_LEGACY_CELLS, addSheet } from './common';
import type { LegacyReadOptions } from './common';
import { odsFormulaToExcel } from './ods-formula';

export const ODS_MIME = 'application/vnd.oasis.opendocument.spreadsheet';

/** Attribute by qualified name, falling back to the local name (other prefixes). */
function ga(a: XmlAttrs, qname: string): string | undefined {
  return a[qname] ?? a[qname.slice(qname.indexOf(':') + 1)];
}

function count(v: string | undefined, max: number): number {
  const n = v === undefined ? 1 : Number(v);
  return Number.isInteger(n) && n >= 1 ? Math.min(n, max) : 1;
}

/** "1.69cm" / "0.89in" / "64pt" / "22mm" / "100px" → inches. */
export function lengthToInches(v: string | undefined): number | undefined {
  const m = v === undefined ? null : /^([0-9.]+)(cm|mm|in|pt|pc|px)$/.exec(v.trim());
  if (!m) return undefined;
  const n = Number(m[1]);
  if (!Number.isFinite(n)) return undefined;
  const per: Record<string, number> = { cm: 2.54, mm: 25.4, in: 1, pt: 72, pc: 6, px: 96 };
  return n / (per[m[2] as string] as number);
}

interface CellStyleDef {
  parent?: string;
  data?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fill?: string;
  wrap?: boolean;
  align?: 'left' | 'center' | 'right' | 'justify';
}

interface NumberStyleDef {
  code: string;
  maps: string[];
}

interface Styles {
  readonly numbers: Map<string, NumberStyleDef>;
  readonly cells: Map<string, CellStyleDef>;
  readonly colWidths: Map<string, number>;
  readonly hiddenTables: Set<string>;
}

const LITERAL_OK = /^[-/:,. ()]*$/;

/** Read one number:*-style element (current OPEN token) into an Excel format code. */
function readNumberStyle(tok: XmlTokenizer, kind: string): NumberStyleDef {
  const top = tok.depth - 1;
  let code = '';
  let general = kind === 'number-style';
  let parts = 0;
  const maps: string[] = [];
  const time = kind === 'time-style' && ga(tok.attrs, 'number:truncate-on-overflow') === 'false';
  const long = (a: XmlAttrs): boolean => ga(a, 'number:style') === 'long';
  if (tok.selfClosing) return { code: 'General', maps };
  for (;;) {
    const t = tok.next();
    if (t === END) throw new InvalidFileError('Unterminated number style');
    if (t === CLOSE && tok.depth === top) break;
    if (t !== OPEN) continue;
    const a = tok.attrs;
    parts++;
    switch (tok.name) {
      case 'number': {
        const dp = ga(a, 'number:decimal-places');
        const mi = count(ga(a, 'number:min-integer-digits') ?? '1', 30);
        const grouping = ga(a, 'number:grouping') === 'true';
        if (dp !== undefined || grouping || mi !== 1) general = false;
        const d = Math.min(30, Math.max(0, Number(dp ?? 0) || 0));
        code += (grouping ? '#,##0' : '0'.repeat(mi)) +
          (d ? `.${'0'.repeat(d)}` : '');
        break;
      }
      case 'scientific-number': {
        const d = Math.min(30, Number(ga(a, 'number:decimal-places') ?? 2) || 0);
        const e = count(ga(a, 'number:min-exponent-digits') ?? '2', 5);
        code += `0${d ? `.${'0'.repeat(d)}` : ''}E+${'0'.repeat(e)}`;
        general = false;
        break;
      }
      case 'fraction': {
        const dd = count(ga(a, 'number:min-denominator-digits') ?? '1', 5);
        code += `# ${'?'.repeat(dd)}/${'?'.repeat(dd)}`;
        general = false;
        break;
      }
      case 'text':
      case 'currency-symbol': {
        const s = tok.readText();
        if (s === '%' && kind === 'percentage-style') code += '%';
        else if (s) code += LITERAL_OK.test(s) ? s : `"${s.replace(/"/g, '')}"`;
        general = false;
        break;
      }
      case 'text-content': code += '@'; general = false; break;
      case 'year': code += long(a) ? 'yyyy' : 'yy'; break;
      case 'month': code += ga(a, 'number:textual') === 'true' ? (long(a) ? 'mmmm' : 'mmm') : long(a) ? 'mm' : 'm'; break;
      case 'day': code += long(a) ? 'dd' : 'd'; break;
      case 'day-of-week': code += long(a) ? 'dddd' : 'ddd'; break;
      case 'hours': code += time ? (long(a) ? '[hh]' : '[h]') : long(a) ? 'hh' : 'h'; break;
      case 'minutes': code += long(a) ? 'mm' : 'm'; break;
      case 'seconds': {
        const d = Math.min(9, Number(ga(a, 'number:decimal-places') ?? 0) || 0);
        code += (long(a) ? 'ss' : 's') + (d ? `.${'0'.repeat(d)}` : '');
        break;
      }
      case 'am-pm': code += 'AM/PM'; break;
      case 'map': {
        const name = ga(a, 'style:apply-style-name');
        if (name) maps.push(name);
        break;
      }
      default: parts--;
    }
  }
  if (kind === 'boolean-style' || (general && parts <= 1) || !code) code = kind === 'text-style' ? '@' : 'General';
  return { code, maps };
}

/** Collect styles from styles.xml or content.xml (number styles, cell/column/table styles). */
function readStyles(xml: string, limits: ReaderLimits, out: Styles): void {
  const tok = new XmlTokenizer(xml, limits);
  let cell: CellStyleDef | null = null;
  let family = '';
  let name = '';
  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN) {
      if (t === CLOSE && tok.name === 'style') cell = null;
      continue;
    }
    const a = tok.attrs;
    switch (tok.name) {
      case 'body':
        return; // content.xml: styles are done
      case 'number-style': case 'currency-style': case 'percentage-style': case 'date-style':
      case 'time-style': case 'boolean-style': case 'text-style': {
        const n = ga(a, 'style:name');
        const def = readNumberStyle(tok, tok.name);
        if (n) out.numbers.set(n, def);
        break;
      }
      case 'style':
      case 'default-style': {
        family = ga(a, 'style:family') ?? '';
        name = ga(a, 'style:name') ?? (tok.name === 'default-style' ? `#default-${family}` : '');
        cell = null;
        if (family === 'table-cell' && name) {
          cell = {};
          const parent = ga(a, 'style:parent-style-name');
          const data = ga(a, 'style:data-style-name');
          if (parent) cell.parent = parent;
          if (data) cell.data = data;
          out.cells.set(name, cell);
        }
        if (tok.selfClosing) cell = null;
        break;
      }
      case 'text-properties':
        if (cell) {
          const w = ga(a, 'fo:font-weight');
          if (w) cell.bold = w === 'bold' || Number(w) >= 600;
          const st = ga(a, 'fo:font-style');
          if (st) cell.italic = st === 'italic' || st === 'oblique';
          const ul = ga(a, 'style:text-underline-style');
          if (ul) cell.underline = ul !== 'none';
          const lt = ga(a, 'style:text-line-through-style');
          if (lt) cell.strike = lt !== 'none';
          const color = ga(a, 'fo:color');
          if (color && /^#[0-9a-fA-F]{6}$/.test(color)) cell.color = color.toUpperCase();
        }
        break;
      case 'table-cell-properties':
        if (cell) {
          const bg = ga(a, 'fo:background-color');
          if (bg && /^#[0-9a-fA-F]{6}$/.test(bg)) cell.fill = bg.toUpperCase();
          else if (bg === 'transparent') delete cell.fill;
          if (ga(a, 'fo:wrap-option') === 'wrap') cell.wrap = true;
        }
        break;
      case 'paragraph-properties':
        if (cell) {
          const al = ga(a, 'fo:text-align');
          if (al === 'center' || al === 'justify') cell.align = al;
          else if (al === 'end' || al === 'right') cell.align = 'right';
          else if (al === 'start' || al === 'left') cell.align = 'left';
        }
        break;
      case 'table-column-properties': {
        const w = lengthToInches(ga(a, 'style:column-width'));
        if (family === 'table-column' && name && w !== undefined) {
          out.colWidths.set(name, Math.min(255, Math.max(0, Math.round(((w * 96 - 5) / 7) * 100) / 100)));
        }
        break;
      }
      case 'table-properties':
        if (family === 'table' && name && ga(a, 'table:display') === 'false') out.hiddenTables.add(name);
        break;
    }
  }
}

function numberCode(styles: Styles, name: string | undefined, depth = 0): string | undefined {
  const def = name === undefined ? undefined : styles.numbers.get(name);
  if (!def) return undefined;
  if (!def.maps.length || depth > 2) return def.code;
  const sections = def.maps.map((m) => numberCode(styles, m, depth + 1) ?? 'General');
  sections.push(def.code);
  return sections.slice(0, 4).join(';');
}

function resolveStyle(styles: Styles, name: string): Style {
  const chain: CellStyleDef[] = [];
  for (let n: string | undefined = name; n !== undefined && chain.length < 8; ) {
    const def = styles.cells.get(n);
    if (!def) break;
    chain.unshift(def);
    n = def.parent;
  }
  const d: CellStyleDef = {};
  for (const c of chain) Object.assign(d, c);
  const font: { -readonly [K in keyof Font]?: Font[K] } = {};
  if (d.bold) font.bold = true;
  if (d.italic) font.italic = true;
  if (d.underline) font.underline = true;
  if (d.strike) font.strike = true;
  if (d.color && d.color !== '#000000') font.color = d.color;
  const s: { -readonly [K in keyof Style]?: Style[K] } = {};
  if (Object.keys(font).length) s.font = font;
  if (d.fill) s.fill = { type: 'solid', color: d.fill } satisfies Fill;
  const code = numberCode(styles, d.data);
  if (code && code !== 'General') s.numFmt = code;
  if (d.wrap || d.align) s.alignment = { ...(d.wrap ? { wrapText: true } : {}), ...(d.align ? { horizontal: d.align } : {}) };
  return s;
}

const ERRORS: ReadonlySet<string> = /* @__PURE__ */ new Set<string>(ERROR_VALUES);

function parseOdsDate(v: string, mode: DateMode): Date | undefined {
  const m = /^(-?\d{4,})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d)(\.\d+)?)?)?/.exec(v);
  if (!m) return undefined;
  const ms = m[7] ? Math.round(Number(m[7]) * 1000) : 0;
  const p = [Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4] ?? 0), Number(m[5] ?? 0), Number(m[6] ?? 0), ms] as const;
  const d = mode === 'utc' ? new Date(Date.UTC(p[0], p[1], p[2], p[3], p[4], p[5], p[6])) : new Date(p[0], p[1], p[2], p[3], p[4], p[5], p[6]);
  if (mode === 'utc' && p[0] < 100) d.setUTCFullYear(p[0]);
  return Number.isNaN(d.getTime()) ? undefined : d;
}

/** ISO 8601 duration ("PT13H45M30S", "-P1DT2H") → days. */
export function parseDuration(v: string): number | undefined {
  const m = /^(-)?P(?:(\d+(?:\.\d+)?)D)?(?:T(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?)?$/.exec(v.trim());
  if (!m) return undefined;
  const days = Number(m[2] ?? 0) + Number(m[3] ?? 0) / 24 + Number(m[4] ?? 0) / 1440 + Number(m[5] ?? 0) / 86400;
  return Number.isFinite(days) ? (m[1] ? -days : days) : undefined;
}

interface PendingCell {
  readonly col: number;
  readonly repeat: number;
  readonly value: CellValue | undefined;
  readonly style: number;
  readonly spanC: number;
  readonly spanR: number;
}

/** Read text content of the current (non-self-closing) table-cell: paragraphs joined by "\n", first link. */
function readCellText(tok: XmlTokenizer): { text: string; link: string | undefined } {
  const top = tok.depth - 1;
  const paras: string[] = [];
  let cur: string | null = null;
  let link: string | undefined;
  let len = 0;
  const add = (s: string): void => {
    if (cur === null) return;
    len += s.length;
    if (len > MAX_CELL_TEXT * 4) throw new LimitExceededError('Cell text too long');
    cur += s;
  };
  for (;;) {
    const t = tok.next();
    if (t === END) throw new InvalidFileError('Unterminated table cell');
    if (t === TEXT) add(tok.text);
    else if (t === OPEN) {
      switch (tok.name) {
        case 'p': case 'h':
          if (tok.selfClosing) paras.push('');
          else cur = '';
          break;
        case 'annotation': tok.skip(); break;
        case 's': add(' '.repeat(count(ga(tok.attrs, 'text:c'), MAX_CELL_TEXT))); break;
        case 'tab': add('\t'); break;
        case 'line-break': add('\n'); break;
        case 'a': link ??= ga(tok.attrs, 'xlink:href'); break;
      }
    } else if (t === CLOSE) {
      if (tok.depth === top) break;
      if ((tok.name === 'p' || tok.name === 'h') && cur !== null) {
        paras.push(cur);
        cur = null;
      }
    }
  }
  return { text: paras.join('\n'), link };
}

async function readMeta(zip: ZipArchive, limits: ReaderLimits, wb: Workbook): Promise<void> {
  if (!zip.has('meta.xml')) return;
  const tok = new XmlTokenizer(utf8Decode(await zip.read('meta.xml')), limits);
  const p = wb.properties;
  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN || tok.selfClosing || tok.depth < 3) continue;
    const q = tok.qname;
    const v = tok.readText().trim();
    if (!v) continue;
    if (q === 'dc:title') p.title = v;
    else if (q === 'dc:subject') p.subject = v;
    else if (q === 'dc:description') p.description = v;
    else if (q === 'meta:keyword') p.keywords = p.keywords ? `${p.keywords}, ${v}` : v;
    else if (q === 'meta:initial-creator') p.creator = v;
    else if (q === 'dc:creator') p.lastModifiedBy = v;
    else if (q === 'meta:creation-date' || q === 'dc:date') {
      const d = new Date(/[zZ]|[+-]\d\d:\d\d$/.test(v) ? v : `${v}Z`);
      if (!Number.isNaN(d.getTime())) p[q === 'dc:date' ? 'modified' : 'created'] = d;
    }
  }
}

export async function readOds(bytes: Uint8Array, options: LegacyReadOptions = {}): Promise<Workbook> {
  const limits = resolveLimits(options.limits);
  return readOdsZip(await openZip(bytes, limits), limits, options);
}

/** @internal Shared with `readSpreadsheet` (the ZIP is already open). */
export async function readOdsZip(zip: ZipArchive, limits: ReaderLimits, options: LegacyReadOptions): Promise<Workbook> {
  if (!zip.has('content.xml')) throw new InvalidFileError('Not an OpenDocument spreadsheet (content.xml missing)');
  if (zip.has('mimetype')) {
    const mt = utf8Decode(await zip.read('mimetype')).trim();
    if (!mt.startsWith(ODS_MIME)) throw new InvalidFileError(`Not an OpenDocument spreadsheet (${mt.slice(0, 80)})`);
  }
  const mode = options.dateMode ?? 'utc';
  const cellDates = options.cellDates ?? true;
  const styles: Styles = { numbers: new Map(), cells: new Map(), colWidths: new Map(), hiddenTables: new Set() };
  if (zip.has('styles.xml')) readStyles(utf8Decode(await zip.read('styles.xml')), limits, styles);
  const content = utf8Decode(await zip.read('content.xml'));
  readStyles(content, limits, styles);

  const wb = new Workbook({ dateMode: mode });
  await readMeta(zip, limits, wb);
  const styleIds = new Map<string, number>();
  const styleId = (name: string | undefined): number => {
    if (name === undefined) return 0;
    let id = styleIds.get(name);
    if (id === undefined) {
      id = wb.styles.intern(resolveStyle(styles, name));
      styleIds.set(name, id);
    }
    return id;
  };

  const tok = new XmlTokenizer(content, limits);
  let ws: Worksheet | null = null;
  let row = 0; // rows consumed so far (0-based)
  let col = 0;
  let colDefaults: (string | undefined)[] = [];
  let columns: { start: number; n: number; style: string | undefined; hidden: boolean }[] = [];
  let cells: PendingCell[] = [];
  let rowRepeat = 1;
  let total = 0;
  let inBody = false;

  const flushColumns = (): void => {
    if (!ws || !columns.length) return;
    const sheet = ws;
    const use = new Map<string | undefined, number>();
    for (const c of columns) use.set(c.style, (use.get(c.style) ?? 0) + c.n);
    let dflt: string | undefined;
    let best = -1;
    for (const [k, v] of use) if (v > best) [dflt, best] = [k, v];
    for (const c of columns) {
      const w = c.style === dflt || c.style === undefined ? undefined : styles.colWidths.get(c.style);
      if ((w === undefined && !c.hidden) || c.n > 1024) continue;
      for (let k = 0; k < c.n; k++) {
        const column = sheet.getColumn(c.start + k);
        if (w !== undefined) column.width = w;
        if (c.hidden) column.hidden = true;
      }
    }
    columns = [];
  };

  const flushRow = (): void => {
    if (!ws) return;
    for (let r = 0; r < rowRepeat && cells.length; r++) {
      const R = row + r + 1;
      if (R > MAX_ROWS) throw new LimitExceededError(`Row ${R} is beyond the sheet limit`);
      for (const c of cells) {
        for (let k = 0; k < c.repeat; k++) {
          if (++total > MAX_LEGACY_CELLS) throw new LimitExceededError(`More than ${MAX_LEGACY_CELLS} cells`);
          ws.setCellRaw(R, c.col + k + 1, c.value, c.style);
          if (c.spanC > 1 || c.spanR > 1) {
            const bottom = Math.min(MAX_ROWS, R + c.spanR - 1);
            const right = Math.min(MAX_COLS, c.col + k + c.spanC);
            try {
              ws.mergeCells(R, c.col + k + 1, bottom, right);
            } catch {
              // overlapping or degenerate merge in the file: keep the value, drop the merge
            }
          }
        }
      }
    }
    row = Math.min(row + rowRepeat, MAX_ROWS + 1);
    cells = [];
  };

  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN) {
      if (t === CLOSE && tok.name === 'table-row' && ws) flushRow();
      continue;
    }
    const a = tok.attrs;
    switch (tok.name) {
      case 'spreadsheet':
        inBody = true;
        break;
      case 'null-date': {
        const nd = ga(a, 'table:date-value');
        if (nd?.startsWith('1904-01-01')) wb.date1904 = true;
        break;
      }
      case 'table': {
        if (!inBody) break;
        flushColumns();
        const style = ga(a, 'table:style-name');
        ws = addSheet(wb, ga(a, 'table:name') ?? 'Sheet', style && styles.hiddenTables.has(style) ? 'hidden' : 'visible');
        row = 0;
        colDefaults = [];
        columns = [];
        break;
      }
      case 'table-column': {
        if (!ws) break;
        const start = colDefaults.length;
        const n = count(ga(a, 'table:number-columns-repeated'), MAX_COLS - start);
        if (start >= MAX_COLS) break;
        const dcs = ga(a, 'table:default-cell-style-name');
        for (let k = 0; k < n; k++) colDefaults.push(dcs);
        columns.push({ start: start + 1, n, style: ga(a, 'table:style-name'), hidden: ga(a, 'table:visibility') === 'collapse' });
        break;
      }
      case 'table-row':
        if (!ws) break;
        flushColumns();
        rowRepeat = count(ga(a, 'table:number-rows-repeated'), MAX_ROWS);
        col = 0;
        cells = [];
        if (tok.selfClosing) flushRow();
        break;
      case 'table-cell':
      case 'covered-table-cell': {
        if (!ws) break;
        const repeat = count(ga(a, 'table:number-columns-repeated'), MAX_COLS);
        const covered = tok.name === 'covered-table-cell';
        const vt = ga(a, 'office:value-type');
        const formula = ga(a, 'table:formula');
        const { text, link } = tok.selfClosing ? { text: '', link: undefined } : readCellText(tok);
        const startCol = col;
        col += repeat;
        if (covered || startCol >= MAX_COLS) break;
        const n = Math.min(repeat, MAX_COLS - startCol);
        let v: ScalarValue | undefined;
        switch (vt) {
          case 'float': case 'percentage': case 'currency': {
            const num = Number(ga(a, 'office:value'));
            v = Number.isFinite(num) ? num : undefined;
            break;
          }
          case 'date': {
            const d = parseOdsDate(ga(a, 'office:date-value') ?? '', mode);
            v = d && !cellDates ? dateToSerial(d, { date1904: wb.date1904, mode }) : d;
            break;
          }
          case 'time': v = parseDuration(ga(a, 'office:time-value') ?? ''); break;
          case 'boolean': v = ga(a, 'office:boolean-value') === 'true'; break;
          case 'string': v = ga(a, 'office:string-value') ?? text; break;
          default: v = text ? text : undefined;
        }
        if (a['calcext:value-type'] === 'error' || (formula && ERRORS.has(text) && vt !== 'string' && vt !== 'boolean' && !Number(ga(a, 'office:value')))) {
          v = ERRORS.has(text) ? { error: text as ErrorCode } : { error: '#VALUE!' };
        }
        let value: CellValue | undefined = v;
        if (formula) {
          const f = odsFormulaToExcel(formula);
          if (ERRORS.has(f)) value = { error: f as ErrorCode };
          else if (f) value = v === undefined ? { formula: f } : { formula: f, result: v };
        } else if (link && typeof v === 'string') value = { text: v, hyperlink: link };
        const sid = styleId(ga(a, 'table:style-name') ?? colDefaults[startCol]);
        const spanC = count(ga(a, 'table:number-columns-spanned'), MAX_COLS);
        const spanR = count(ga(a, 'table:number-rows-spanned'), MAX_ROWS);
        if (value === undefined && spanC === 1 && spanR === 1 && (sid === 0 || n * rowRepeat > 4096)) break;
        cells.push({ col: startCol, repeat: n, value, style: sid, spanC, spanR });
        break;
      }
    }
  }
  flushColumns();
  return wb;
}
