/**
 * `writeOds(wb)` — Workbook → OpenDocument Spreadsheet (.ods, ODF 1.2).
 * Values, formulas (Excel → OpenFormula), merges, hidden sheets/rows/columns, column widths, row
 * heights and basic cell styles (font bold/italic/underline/strike/color/size/name, solid fill,
 * alignment, wrap, number format). `mimetype` is the first, stored ZIP entry as ODF requires.
 */
import { isDateFormat } from '../styles/builtin-numfmts';
import type { Color, Style } from '../styles/model';
import { isCellError, isFormula, isHyperlink, isRichText } from '../core/types';
import type { CellValue, ScalarValue } from '../core/types';
import type { Workbook } from '../core/workbook';
import type { Worksheet } from '../core/worksheet';
import { utf8Encode } from '../platform/bytes';
import { escapeAttr, escapeText } from '../xml/escape';
import { writeZip } from '../zip/writer';
import { ODS_MIME } from './ods';
import { excelFormulaToOds } from './ods-formula';

export interface OdsWriteOptions {
  /** ZIP compression (default 'deflate' where the platform supports it). */
  readonly compression?: 'deflate' | 'store';
}

const NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
  'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" ' +
  'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" ' +
  'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" ' +
  'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.2"';
const HEAD = '<?xml version="1.0" encoding="UTF-8"?>\n';
// eslint-disable-next-line no-control-regex
const INVALID = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;

const esc = (s: string): string => escapeText(s.replace(INVALID, ''));
const attr = (s: string): string => escapeAttr(s.replace(INVALID, ''));

function rgb(c: Color | undefined): string | undefined {
  return typeof c === 'string' ? `#${c.replace('#', '').slice(-6).toUpperCase()}` : undefined;
}

/** First section of a format code, split outside quotes / brackets. */
function firstSection(code: string): string {
  let q = false;
  for (let i = 0; i < code.length; i++) {
    const c = code[i];
    if (c === '"') q = !q;
    else if (c === '\\') i++;
    else if (c === ';' && !q) return code.slice(0, i);
  }
  return code;
}

const DATE_TOKEN = /^(?:"[^"]*"|\\.|\[(?:h+|m+|s+)\]|\[[^\]]*\]|yyyy|yy|e|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|\.0+|AM\/PM|am\/pm|A\/P|a\/p|.)/i;

/** Excel number format code → ODF number style element (undefined for General). */
export function numberStyleXml(name: string, code: string): string | undefined {
  const n = ` style:name="${name}"`;
  const fmt = firstSection(code);
  if (!fmt || fmt === 'General') return undefined;
  const lit = (s: string): string => (s ? `<number:text>${esc(s)}</number:text>` : '');
  if (fmt === '@') return `<number:text-style${n}><number:text-content/></number:text-style>`;
  if (isDateFormat(fmt)) {
    const toks: string[] = [];
    for (let rest = fmt; rest; ) {
      const t = (DATE_TOKEN.exec(rest) as RegExpExecArray)[0];
      toks.push(t);
      rest = rest.slice(t.length);
    }
    let body = '';
    let text = '';
    let onlyTime = true;
    let elapsed = false;
    const el = (x: string): void => {
      body += lit(text) + x;
      text = '';
    };
    toks.forEach((t, i) => {
      const l = t.toLowerCase();
      const prevTime = toks.slice(0, i).reverse().find((x) => /^[hms[]/i.test(x) && !/^\[(?![hms])/i.test(x))?.toLowerCase();
      const nextS = toks.slice(i + 1).find((x) => /^[a-z[]/i.test(x))?.toLowerCase();
      const long = (x: string): string => (x.length > 1 ? ' number:style="long"' : '');
      if (t.startsWith('"')) text += t.slice(1, -1);
      else if (t.startsWith('\\')) text += t.slice(1);
      else if (/^\[(h+|m+|s+)\]$/i.test(t)) {
        elapsed = true;
        const u = l[1];
        el(u === 'h' ? `<number:hours${long(l.slice(1, -1))}/>` : u === 'm' ? `<number:minutes${long(l.slice(1, -1))}/>` : `<number:seconds${long(l.slice(1, -1))}/>`);
      } else if (t.startsWith('[')) return;
      else if (l === 'yyyy' || l === 'yy' || l === 'e') { onlyTime = false; el(`<number:year${l === 'yy' ? '' : ' number:style="long"'}/>`); }
      else if (l.startsWith('m') && l.length <= 2 && (prevTime?.startsWith('h') || prevTime?.startsWith('[h') || nextS?.startsWith('s'))) el(`<number:minutes${long(l)}/>`);
      else if (l.startsWith('m')) { onlyTime = false; el(`<number:month${l.length >= 3 ? ' number:textual="true"' : ''}${l.length === 2 || l.length === 4 ? ' number:style="long"' : ''}/>`); }
      else if (l === 'dddd' || l === 'ddd') { onlyTime = false; el(`<number:day-of-week${l === 'dddd' ? ' number:style="long"' : ''}/>`); }
      else if (l.startsWith('d')) { onlyTime = false; el(`<number:day${long(l)}/>`); }
      else if (l.startsWith('h')) el(`<number:hours${long(l)}/>`);
      else if (l.startsWith('s')) el(`<number:seconds${long(l)}/>`);
      else if (l.startsWith('.0')) body = body.replace(/<number:seconds([^/]*)\/>$/, `<number:seconds$1 number:decimal-places="${l.length - 1}"/>`);
      else if (l === 'am/pm' || l === 'a/p') el('<number:am-pm/>');
      else text += t;
    });
    body += lit(text);
    const kind = onlyTime ? 'time-style' : 'date-style';
    return `<number:${kind}${n}${elapsed ? ' number:truncate-on-overflow="false"' : ''}>${body}</number:${kind}>`;
  }
  // Numbers: optional literal prefix / suffix around one numeric pattern.
  const clean = fmt.replace(/\[[^\]]*\]/g, '').replace(/_./g, ' ').replace(/\*./g, '');
  const m = /^((?:"[^"]*"|\\.|[^0#?.,%E])*)([0#?,]*(?:\.[0#?]*)?(?:E[+-]?0+)?(?:\s*[0#?]+\/[0#?]+)?)(.*)$/i.exec(clean);
  if (!m) return undefined;
  const unq = (s: string): string => s.replace(/"([^"]*)"|\\(.)/g, '$1$2');
  const pat = m[2] as string;
  let suffix = unq(m[3] as string);
  const pre = lit(unq(m[1] as string));
  const percent = suffix.includes('%');
  if (percent) suffix = suffix.replace('%', '');
  const [int = '', dec = ''] = pat.replace(/E.*$/i, '').split('.');
  const d = (dec.match(/[0#?]/g) ?? []).length;
  const mi = (int.match(/0/g) ?? []).length;
  let num: string;
  if (/E/i.test(pat)) {
    num = `<number:scientific-number number:decimal-places="${d}" number:min-integer-digits="${Math.max(1, mi)}" number:min-exponent-digits="${(/E[+-]?(0+)/i.exec(pat)?.[1] ?? '00').length}"/>`;
  } else if (pat.includes('/')) {
    const den = (/\/([0#?]+)/.exec(pat)?.[1] ?? '?').length;
    num = `<number:fraction number:min-integer-digits="0" number:min-numerator-digits="1" number:min-denominator-digits="${den}"/>`;
  } else {
    num = `<number:number number:decimal-places="${d}" number:min-decimal-places="${(dec.match(/0/g) ?? []).length}" number:min-integer-digits="${mi}"${int.includes(',') ? ' number:grouping="true"' : ''}/>`;
  }
  const kind = percent ? 'percentage-style' : 'number-style';
  return `<number:${kind}${n}>${pre}${num}${lit(suffix)}${percent ? '<number:text>%</number:text>' : ''}</number:${kind}>`;
}

function textParagraphs(s: string): string {
  return s
    .split('\n')
    .map((line) => `<text:p>${esc(line).replace(/\t/g, '<text:tab/>').replace(/^ | $| {2,}/g, (m) => (m.length === 1 ? '<text:s/>' : ` <text:s text:c="${m.length - 1}"/>`))}</text:p>`)
    .join('');
}

const pad = (n: number, w = 2): string => String(n).padStart(w, '0');

function isoDate(d: Date, utc: boolean): string {
  const y = utc ? d.getUTCFullYear() : d.getFullYear();
  const parts = utc
    ? [d.getUTCMonth() + 1, d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds(), d.getUTCMilliseconds()]
    : [d.getMonth() + 1, d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds(), d.getMilliseconds()];
  const [mo, da, h, mi, s, ms] = parts as [number, number, number, number, number, number];
  return `${pad(y, 4)}-${pad(mo)}-${pad(da)}T${pad(h)}:${pad(mi)}:${pad(s)}${ms ? `.${pad(ms, 3)}` : ''}`;
}

function scalarAttrs(v: ScalarValue, utc: boolean): { attrs: string; text: string } {
  if (typeof v === 'number') return { attrs: ` office:value-type="float" office:value="${v}"`, text: String(v) };
  if (typeof v === 'boolean') return { attrs: ` office:value-type="boolean" office:boolean-value="${v}"`, text: v ? 'TRUE' : 'FALSE' };
  if (typeof v === 'string') return { attrs: ' office:value-type="string"', text: v };
  if (v instanceof Date) {
    const iso = isoDate(v, utc);
    return { attrs: ` office:value-type="date" office:date-value="${iso}"`, text: iso.replace('T', ' ') };
  }
  return { attrs: ' office:value-type="float" office:value="0"', text: v.error };
}

export async function writeOds(wb: Workbook, options: OdsWriteOptions = {}): Promise<Uint8Array> {
  const utc = wb.dateMode === 'utc';
  const pool = wb.styles;
  const defaultFont = pool.fonts[0] ?? {};
  const fonts = new Set<string>([defaultFont.name ?? 'Calibri']);
  const dataStyles = new Map<string, string>(); // code → N name
  const dataXml: string[] = [];
  const cellStyles = new Map<string, string>(); // key → ce name
  const cellXml: string[] = [];
  const colStyles = new Map<number, string>();
  const rowStyles = new Map<number, string>();
  const autoXml: string[] = [];

  const dataStyle = (code: string): string | undefined => {
    let name = dataStyles.get(code);
    if (name === undefined) {
      name = `N${dataStyles.size + 1}`;
      const xml = numberStyleXml(name, code);
      if (xml === undefined) return undefined;
      dataStyles.set(code, name);
      dataXml.push(xml);
    }
    return name;
  };

  /** ce style for a pool style id; `date` adds a default date format when the style has none. */
  const cellStyle = (id: number, date: '' | 'd' | 'dt'): string | undefined => {
    const key = `${id}|${date}`;
    const hit = cellStyles.get(key);
    if (hit !== undefined) return hit;
    const s: Style = pool.get(id);
    let code = s.numFmt;
    if (date && (code === undefined || !isDateFormat(code))) code = date === 'd' ? 'yyyy-mm-dd' : 'yyyy-mm-dd hh:mm:ss';
    const ds = code === undefined ? undefined : dataStyle(code);
    const f = s.font;
    let text = '';
    if (f) {
      if (f.bold) text += ' fo:font-weight="bold" style:font-weight-asian="bold" style:font-weight-complex="bold"';
      if (f.italic) text += ' fo:font-style="italic" style:font-style-asian="italic" style:font-style-complex="italic"';
      if (f.underline) text += ` style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"${f.underline === 'double' || f.underline === 'doubleAccounting' ? ' style:text-underline-type="double"' : ''}`;
      if (f.strike) text += ' style:text-line-through-style="solid"';
      const c = rgb(f.color);
      if (c) text += ` fo:color="${c}"`;
      if (f.size !== undefined && f.size !== defaultFont.size) text += ` fo:font-size="${f.size}pt"`;
      if (f.name !== undefined && f.name !== defaultFont.name) {
        fonts.add(f.name);
        text += ` style:font-name="${attr(f.name)}"`;
      }
    }
    const fill = s.fill;
    const bg = fill?.type === 'solid' ? rgb(fill.color) : fill?.type === 'pattern' && fill.pattern === 'solid' ? rgb(fill.fgColor) : undefined;
    const al = s.alignment;
    let cellProps = bg ? ` fo:background-color="${bg}"` : '';
    if (al?.wrapText) cellProps += ' fo:wrap-option="wrap"';
    if (al?.vertical === 'top' || al?.vertical === 'center' || al?.vertical === 'bottom') cellProps += ` style:vertical-align="${al.vertical === 'center' ? 'middle' : al.vertical}"`;
    const h = al?.horizontal;
    const ta = h === 'left' ? 'start' : h === 'right' ? 'end' : h === 'center' || h === 'justify' ? h : h === 'centerContinuous' ? 'center' : undefined;
    if (!ds && !text && !cellProps && !ta) {
      cellStyles.set(key, '');
      return undefined;
    }
    const name = `ce${cellXml.length + 1}`;
    cellXml.push(
      `<style:style style:name="${name}" style:family="table-cell" style:parent-style-name="Default"${ds ? ` style:data-style-name="${ds}"` : ''}>` +
        (cellProps ? `<style:table-cell-properties${cellProps}/>` : '') +
        (ta ? `<style:paragraph-properties fo:text-align="${ta}"/>` : '') +
        (text ? `<style:text-properties${text}/>` : '') +
        '</style:style>',
    );
    cellStyles.set(key, name);
    return name;
  };

  const colStyle = (width: number): string => {
    let name = colStyles.get(width);
    if (!name) {
      name = `co${colStyles.size + 1}`;
      colStyles.set(width, name);
      autoXml.push(`<style:style style:name="${name}" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="${((width * 7 + 5) / 96).toFixed(4)}in"/></style:style>`);
    }
    return name;
  };
  const rowStyle = (height: number): string => {
    let name = rowStyles.get(height);
    if (!name) {
      name = `ro${rowStyles.size + 1}`;
      rowStyles.set(height, name);
      autoXml.push(`<style:style style:name="${name}" style:family="table-row"><style:table-row-properties style:row-height="${height}pt" style:use-optimal-row-height="false" fo:break-before="auto"/></style:style>`);
    }
    return name;
  };

  const cellXmlOf = (v: CellValue | undefined, sid: number): string => {
    let date: '' | 'd' | 'dt' = '';
    const scalar = isFormula(v) ? v.result : v;
    if (scalar instanceof Date) date = (utc ? scalar.getUTCHours() + scalar.getUTCMinutes() + scalar.getUTCSeconds() : scalar.getHours() + scalar.getMinutes() + scalar.getSeconds()) ? 'dt' : 'd';
    const ce = cellStyle(sid, date);
    const st = ce ? ` table:style-name="${ce}"` : '';
    if (v === undefined || v === null) return `<table:table-cell${st}/>`;
    if (isFormula(v)) {
      const r = v.result === undefined ? undefined : scalarAttrs(v.result, utc);
      return `<table:table-cell table:formula="${attr(excelFormulaToOds(v.formula))}"${r ? r.attrs : ''}${st}>${r ? textParagraphs(r.text) : ''}</table:table-cell>`;
    }
    if (isRichText(v)) return `<table:table-cell office:value-type="string"${st}>${textParagraphs(v.richText.map((r) => r.text).join(''))}</table:table-cell>`;
    if (isHyperlink(v)) {
      return `<table:table-cell office:value-type="string"${st}><text:p><text:a xlink:type="simple" xlink:href="${attr(v.hyperlink)}">${esc(v.text)}</text:a></text:p></table:table-cell>`;
    }
    if (isCellError(v)) return `<table:table-cell table:formula="of:=${attr(v.error)}" office:value-type="float" office:value="0"${st}><text:p>${esc(v.error)}</text:p></table:table-cell>`;
    const { attrs, text } = scalarAttrs(v, utc);
    return `<table:table-cell${attrs}${st}>${textParagraphs(text)}</table:table-cell>`;
  };

  const sheetXml = (ws: Worksheet): string => {
    // Merges: per row, [left, right, master?, rowSpan].
    const merged = new Map<number, [number, number, boolean, number][]>();
    let maxCol = 1;
    for (const m of ws.mergeRanges()) {
      maxCol = Math.max(maxCol, m.right);
      for (let r = m.top; r <= m.bottom; r++) {
        const list = merged.get(r) ?? [];
        list.push([m.left, m.right, r === m.top, m.bottom - m.top + 1]);
        merged.set(r, list);
      }
    }
    const dims = ws.dimensions;
    if (dims) maxCol = Math.max(maxCol, dims.right);
    const colEntries = ws.columnEntries();
    // Columns
    let cols = '';
    const lastCol = Math.max(maxCol, colEntries.length ? (colEntries[colEntries.length - 1] as [number, unknown])[0] : 0);
    const colDef = new Map(colEntries);
    let prev = '';
    let run = 0;
    for (let c = 1; c <= lastCol + 1; c++) {
      const d = c <= lastCol ? colDef.get(c) : undefined;
      const x = c > lastCol ? '\0' : `${d?.width !== undefined ? ` table:style-name="${colStyle(d.width)}"` : ''}${d?.hidden ? ' table:visibility="collapse"' : ''}`;
      if (x === prev) run++;
      else {
        if (run) cols += `<table:table-column${prev}${run > 1 ? ` table:number-columns-repeated="${run}"` : ''}/>`;
        prev = x;
        run = 1;
      }
    }
    // Rows
    const rowNums = new Set<number>(ws.sortedRowNumbers());
    for (const r of merged.keys()) rowNums.add(r);
    const sorted = [...rowNums].sort((a, b) => a - b);
    let rows = '';
    let next = 1;
    let pendingXml = '';
    let pendingN = 0;
    const flush = (): void => {
      if (pendingN) rows += pendingN > 1 ? pendingXml.replace('<table:table-row', `<table:table-row table:number-rows-repeated="${pendingN}"`) : pendingXml;
      pendingN = 0;
    };
    const emit = (xml: string, n: number): void => {
      if (xml === pendingXml && pendingN) pendingN += n;
      else {
        flush();
        pendingXml = xml;
        pendingN = n;
      }
    };
    const emptyRow = `<table:table-row><table:table-cell table:number-columns-repeated="${maxCol}"/></table:table-row>`;
    for (const r of sorted) {
      if (r > next) emit(emptyRow, r - next);
      next = r + 1;
      const data = ws.rowData(r);
      const spans = merged.get(r) ?? [];
      let len = data ? Math.max(data.values.length, data.styles.length) : 0;
      for (const s of spans) len = Math.max(len, s[1]);
      let cells = '';
      let emptyRun = 0;
      let coveredRun = 0;
      const flushRuns = (): void => {
        if (emptyRun) cells += `<table:table-cell${emptyRun > 1 ? ` table:number-columns-repeated="${emptyRun}"` : ''}/>`;
        if (coveredRun) cells += `<table:covered-table-cell${coveredRun > 1 ? ` table:number-columns-repeated="${coveredRun}"` : ''}/>`;
        emptyRun = coveredRun = 0;
      };
      for (let c = 1; c <= len; c++) {
        const span = spans.find((s) => c >= s[0] && c <= s[1]);
        if (span && !(span[2] && c === span[0])) {
          if (emptyRun) flushRuns();
          coveredRun++;
          continue;
        }
        const v = data?.values[c - 1];
        const sid = data?.styles[c - 1] ?? 0;
        let xml = v === undefined || v === null ? (sid ? cellXmlOf(undefined, sid) : '') : cellXmlOf(v, sid);
        if (span) {
          xml = (xml || '<table:table-cell/>').replace(/^<table:table-cell/, `<table:table-cell table:number-columns-spanned="${span[1] - span[0] + 1}" table:number-rows-spanned="${span[3]}"`);
        }
        if (xml === '' || xml === '<table:table-cell/>') {
          if (coveredRun) flushRuns();
          emptyRun++;
          continue;
        }
        flushRuns();
        cells += xml;
      }
      flushRuns();
      if (len < maxCol) cells += `<table:table-cell${maxCol - len > 1 ? ` table:number-columns-repeated="${maxCol - len}"` : ''}/>`;
      const rs = data?.height !== undefined ? ` table:style-name="${rowStyle(data.height)}"` : '';
      emit(`<table:table-row${rs}${data?.hidden ? ' table:visibility="collapse"' : ''}>${cells}</table:table-row>`, 1);
    }
    flush();
    if (!rows) rows = emptyRow;
    const style = ws.state === 'visible' ? 'ta1' : 'ta2';
    return `<table:table table:name="${attr(ws.name)}" table:style-name="${style}">${cols}${rows}</table:table>`;
  };

  const tables = wb.worksheets.map(sheetXml).join('');
  const fontDecls = `<office:font-face-decls>${[...fonts].map((f) => `<style:font-face style:name="${attr(f)}" svg:font-family="${attr(f.includes(' ') ? `'${f}'` : f)}"/>`).join('')}</office:font-face-decls>`;
  const tableStyle = (name: string, display: boolean): string =>
    `<style:style style:name="${name}" style:family="table" style:master-page-name="Default"><style:table-properties table:display="${display}" style:writing-mode="lr-tb"/></style:style>`;
  const content =
    `${HEAD}<office:document-content ${NS}>${fontDecls}<office:automatic-styles>${dataXml.join('')}${autoXml.join('')}${cellXml.join('')}` +
    `${tableStyle('ta1', true)}${tableStyle('ta2', false)}</office:automatic-styles><office:body><office:spreadsheet>` +
    (wb.date1904 ? '<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>' : '') +
    `${tables}</office:spreadsheet></office:body></office:document-content>`;

  const fontProps = `<style:text-properties style:font-name="${attr(defaultFont.name ?? 'Calibri')}" fo:font-size="${defaultFont.size ?? 11}pt"/>`;
  const styles =
    `${HEAD}<office:document-styles ${NS}>${fontDecls}<office:styles>` +
    `<style:default-style style:family="table-cell">${fontProps}</style:default-style>` +
    `<style:style style:name="Default" style:family="table-cell">${fontProps}</style:style></office:styles>` +
    '<office:automatic-styles><style:page-layout style:name="pm1"/></office:automatic-styles>' +
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>';

  const p = wb.properties;
  const iso = (d: Date): string => d.toISOString().replace(/\.\d{3}Z$/, 'Z');
  const metaEl = (tag: string, v: string | undefined): string => (v ? `<${tag}>${esc(v)}</${tag}>` : '');
  const meta =
    `${HEAD}<office:document-meta ${NS}><office:meta><meta:generator>excel-forge</meta:generator>` +
    metaEl('dc:title', p.title) + metaEl('dc:subject', p.subject) + metaEl('dc:description', p.description) +
    metaEl('meta:keyword', p.keywords) + metaEl('meta:initial-creator', p.creator) + metaEl('dc:creator', p.lastModifiedBy ?? p.creator) +
    metaEl('meta:creation-date', p.created && iso(p.created)) + metaEl('dc:date', p.modified && iso(p.modified)) +
    '</office:meta></office:document-meta>';

  const manifest =
    `${HEAD}<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">` +
    `<manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="${ODS_MIME}"/>` +
    ['content.xml', 'styles.xml', 'meta.xml'].map((f) => `<manifest:file-entry manifest:full-path="${f}" manifest:media-type="text/xml"/>`).join('') +
    '</manifest:manifest>';

  return writeZip(
    [
      { name: 'mimetype', data: utf8Encode(ODS_MIME) }, // 46 bytes: the zip writer stores entries ≤ 64 bytes uncompressed
      { name: 'META-INF/manifest.xml', data: utf8Encode(manifest) },
      { name: 'content.xml', data: utf8Encode(content) },
      { name: 'styles.xml', data: utf8Encode(styles) },
      { name: 'meta.xml', data: utf8Encode(meta) },
    ],
    options.compression ? { compression: options.compression } : {},
  );
}
