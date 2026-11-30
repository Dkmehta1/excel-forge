/**
 * `excel-forge/rows` — the lightweight path for the two most common jobs: export a table to .xlsx
 * and read the rows out of an .xlsx. Plain arrays in, plain arrays out; no object model, so the
 * bundle stays small and both directions are fast. Same ZIP/XML engine and safety limits as the
 * full reader/writer. Use `excel-forge` + `excel-forge/writer` when you need rich formatting.
 */
import { columnToLetters, refColumn } from '../core/address';
import { serialToDate } from '../core/date';
import type { DateMode } from '../core/date';
import { InvalidFileError } from '../core/errors';
import type { CellError, ErrorCode } from '../core/types';
import { RelType, isRelType, relsPathFor, resolveTarget } from '../opc/relationships';
import { toBytes } from '../platform/bytes';
import type { BinaryInput } from '../platform/bytes';
import { inlineStringText, scanSheetData } from '../reader/sheet-data-fast';
import type { FastSink } from '../reader/sheet-data-fast';
import { readPlainSharedStrings, streamSheetXml } from '../reader/xml-stream';
import { BUILTIN_NUMFMTS, isBuiltinDateId, isDateFormat } from '../styles/builtin-numfmts';
import { decodeXstring } from '../xml/escape';
import { END, OPEN, XmlTokenizer } from '../xml/tokenizer';
import { XmlSink } from '../xml/writer';
import { resolveLimits } from '../zip/limits';
import type { ReaderLimits } from '../zip/limits';
import { openZip } from '../zip/reader';
import { assembleZip, compressEntry } from '../zip/writer';
import type { PreparedEntry, ZipWriteOptions } from '../zip/writer';
import { StringTable, StyleRegistry, checkSheetName, packageParts, rowXml, sheetHead, sheetTail } from './serialize';
import type { CellContext, RowValue, SheetLayout } from './serialize';

export type { RowValue, SheetLayout } from './serialize';

export interface RowsSheet extends SheetLayout {
  readonly name?: string;
  readonly rows: readonly (readonly RowValue[])[];
}

export interface WriteRowsOptions {
  readonly compression?: 'deflate' | 'store';
  /** Format for Date cells without a column format. Default "yyyy-mm-dd". */
  readonly dateFormat?: string;
  readonly date1904?: boolean;
  readonly dateMode?: DateMode;
}

const enc: TextEncoder = /* @__PURE__ */ new TextEncoder();

function isRows(x: unknown): x is readonly (readonly RowValue[])[] {
  return Array.isArray(x) && (x.length === 0 || Array.isArray(x[0]));
}

/** Write one or more sheets of plain rows to .xlsx bytes. */
export async function writeRows(
  input: RowsSheet | readonly RowsSheet[] | readonly (readonly RowValue[])[],
  options: WriteRowsOptions = {},
): Promise<Uint8Array> {
  const sheets: readonly RowsSheet[] = isRows(input) ? [{ rows: input }] : Array.isArray(input) ? (input as readonly RowsSheet[]) : [input as RowsSheet];
  const zip: ZipWriteOptions = options.compression ? { compression: options.compression } : {};
  const ctx: CellContext = {
    styles: new StyleRegistry(),
    strings: new StringTable(),
    dateFormat: options.dateFormat ?? 'yyyy-mm-dd',
    date: { date1904: options.date1904 ?? false, mode: options.dateMode ?? 'utc' },
  };
  const taken = new Set<string>();
  const names = sheets.map((s, i) => checkSheetName(s.name ?? `Sheet${i + 1}`, taken));

  function* sheetXml(s: RowsSheet): Generator<Uint8Array, void, undefined> {
    const x = new XmlSink();
    let maxCol = 0;
    for (const r of s.rows) if (r.length > maxCol) maxCol = r.length;
    x.raw(sheetHead(s, s.rows.length && maxCol ? `A1:${columnToLetters(maxCol)}${s.rows.length}` : undefined));
    for (let r = 0; r < s.rows.length; r++) {
      x.raw(rowXml(r + 1, s.rows[r] as readonly RowValue[], s, ctx, !!s.header && r === 0));
      if (x.hasChunks) yield* x.drain();
    }
    x.raw(sheetTail(s, s.rows.length, maxCol));
    yield* x.drainAll();
  }

  const sheetEntries: PreparedEntry[] = [];
  for (const [i, s] of sheets.entries()) sheetEntries.push(await compressEntry(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s), zip));
  const strings = ctx.strings as StringTable;
  const parts: [string, string][] = [...packageParts(names, strings.size > 0, ctx.date.date1904), ['xl/styles.xml', ctx.styles.xml()]];
  if (strings.size) parts.push(['xl/sharedStrings.xml', strings.xml()]);
  const prepared = await Promise.all(parts.map(([n, x]) => compressEntry(n, enc.encode(x), zip)));
  return assembleZip([...prepared, ...sheetEntries], zip);
}
// ------------------------------------------------------------------------------------- reading

/** Locate <sheetData> (optionally prefixed) without regex: returns its prefix and content start. */
export type ReadValue = string | number | boolean | Date | CellError | null;

export interface ReadRowsOptions {
  /** Only this sheet (name or 0-based index). Default: every worksheet. */
  readonly sheet?: string | number;
  /** Convert numbers with a date format into Date objects (default true). */
  readonly cellDates?: boolean;
  readonly dateMode?: DateMode;
  readonly limits?: Partial<ReaderLimits>;
}

export interface RowsResult {
  readonly name: string;
  readonly state: 'visible' | 'hidden' | 'veryHidden';
  /** rows[0] is row 1; cells[0] is column A. Missing cells are null. Formulas give their cached result. */
  readonly rows: ReadValue[][];
}

/** Read the values of an .xlsx (all sheets or one) as plain arrays. */
export async function readRows(input: BinaryInput, options: ReadRowsOptions = {}): Promise<RowsResult[]> {
  const limits = resolveLimits(options.limits);
  const zip = await openZip(await toBytes(input), limits);
  const dec = new TextDecoder();
  const text = async (p: string): Promise<string> => dec.decode(await zip.read(p));
  const rels = async (part: string): Promise<Map<string, { type: string; target: string }>> => {
    const out = new Map<string, { type: string; target: string }>();
    const path = relsPathFor(part);
    if (!zip.has(path)) return out;
    const t = new XmlTokenizer(await text(path), limits);
    for (let k = t.next(); k !== END; k = t.next()) {
      const a = t.attrs;
      if (k === OPEN && t.name === 'Relationship' && a['Id'] && a['Type'] && a['Target'] !== undefined && a['TargetMode'] !== 'External') {
        out.set(a['Id'], { type: a['Type'], target: resolveTarget(part, a['Target']) });
      }
    }
    return out;
  };
  const find = (m: Map<string, { type: string; target: string }>, type: string): string | undefined => {
    for (const r of m.values()) if (isRelType(r.type, type) && zip.has(r.target)) return r.target;
    return undefined;
  };

  const wbPath = find(await rels(''), RelType.officeDocument) ?? 'xl/workbook.xml';
  if (!zip.has(wbPath)) throw new InvalidFileError('Not an XLSX workbook (xl/workbook.xml missing)');
  const wbRels = await rels(wbPath);
  const sheets: { name: string; state: RowsResult['state']; target: string | undefined }[] = [];
  let date1904 = false;
  const wt = new XmlTokenizer(await text(wbPath), limits);
  for (let k = wt.next(); k !== END; k = wt.next()) {
    if (k !== OPEN) continue;
    const a = wt.attrs;
    if (wt.name === 'workbookPr') date1904 = a['date1904'] === '1' || a['date1904'] === 'true';
    else if (wt.name === 'sheet' && a['name'] !== undefined) {
      const rel = wbRels.get(a['r:id'] ?? a['id'] ?? '');
      sheets.push({
        name: a['name'],
        state: a['state'] === 'hidden' || a['state'] === 'veryHidden' ? a['state'] : 'visible',
        target: rel && isRelType(rel.type, RelType.worksheet) ? rel.target : undefined,
      });
    }
  }

  // Date detection only needs each cellXfs entry's number format.
  const xfDate: boolean[] = [];
  const stylesPath = find(wbRels, RelType.styles);
  if (stylesPath && options.cellDates !== false) {
    const fmts = new Map<number, string>(BUILTIN_NUMFMTS);
    const st = new XmlTokenizer(await text(stylesPath), limits);
    let inXfs = false;
    for (let k = st.next(); k !== END; k = st.next()) {
      if (k === OPEN && st.name === 'numFmt') {
        const id = Number(st.attrs['numFmtId']);
        if (Number.isInteger(id) && st.attrs['formatCode'] !== undefined) fmts.set(id, st.attrs['formatCode']);
      } else if (k === OPEN && st.name === 'cellXfs') inXfs = !st.selfClosing;
      else if (k === OPEN && st.name === 'xf' && inXfs) {
        const id = Number(st.attrs['numFmtId'] ?? 0);
        const code = fmts.get(id);
        xfDate.push(code !== undefined ? isDateFormat(code) : isBuiltinDateId(id));
        if (!st.selfClosing) st.skip();
      } else if (k !== OPEN && st.name === 'cellXfs') inXfs = false;
    }
  }

  // Shared strings as plain text (rich text runs joined, phonetic runs skipped).
  const sstPath = find(wbRels, RelType.sharedStrings);
  const sst: string[] = sstPath ? await readPlainSharedStrings(zip.stream(sstPath), limits) : [];

  const dateOpts = { date1904, mode: options.dateMode ?? 'utc' };
  const out: RowsResult[] = [];
  for (const [index, sh] of sheets.entries()) {
    if (options.sheet !== undefined && options.sheet !== index && options.sheet !== sh.name) continue;
    const rows: ReadValue[][] = [];
    if (sh.target) {
      {
        let r = 0;
        let c = 0;
        let cur: ReadValue[] = [];
        const sink: FastSink = {
          row(ref) {
            r = ref !== undefined ? Number(ref) : r + 1;
            if (!Number.isInteger(r) || r < 1 || r > 1_048_576) throw new InvalidFileError(`Row number ${ref} out of range`);
            c = 0;
            while (rows.length < r) rows.push([]);
            cur = rows[r - 1] as ReadValue[];
          },
          cell(ref, s, t, v, f, is) {
            c = ref !== undefined ? refColumn(ref) : c + 1;
            let value: ReadValue = null;
            if (t === 's') {
              if (v !== undefined) {
                const e = sst[Number(v)];
                if (e === undefined) throw new InvalidFileError(`Shared string index ${v} out of range`);
                value = e;
              }
            } else if (t === 'str') value = v === undefined ? null : decodeXstring(v);
            else if (t === 'inlineStr') value = is === undefined ? null : inlineStringText(is, limits);
            else if (t === 'b') value = v === undefined ? null : v === '1' || v === 'true';
            else if (t === 'e') value = v === undefined ? null : { error: v as ErrorCode };
            else if (t === 'd') value = v === undefined ? null : new Date(v);
            else if (v !== undefined && v !== '') {
              const num = Number(v);
              value = Number.isFinite(num) ? (s !== undefined && xfDate[Number(s)] ? serialToDate(num, dateOpts) : num) : null;
            }
            void f; // values only: formulas yield their cached result
            while (cur.length < c - 1) cur.push(null);
            cur[c - 1] = value;
          },
        };
        await streamSheetXml(zip.stream(sh.target), {
          head: () => undefined,
          rows: (src, to, prefix) => scanSheetData(src, 0, to, sink, limits.maxTextLength, prefix),
        });
      }
    }
    out.push({ name: sh.name, state: sh.state, rows });
  }
  return out;
}

