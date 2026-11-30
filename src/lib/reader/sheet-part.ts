/** Worksheet part parser. */
import { columnToLetters, parseRange, refColumn } from '../core/address';
import { serialToDate } from '../core/date';
import { removeFunctionPrefixes } from '../core/formula-names';
import type { DateOptions } from '../core/date';
import { InvalidFileError } from '../core/errors';
import type { ReaderFeature } from '../core/extensions';
import { MAX_COLS, MAX_ROWS } from '../core/limits';
import type { CellValue, ErrorCode, FormulaValue, ScalarValue } from '../core/types';
import { isRichText } from '../core/types';
import type { Worksheet } from '../core/worksheet';
import { decodeXstring } from '../xml/escape';
import { END, OPEN, XmlTokenizer, forEachChild } from '../xml/tokenizer';
import type { TokenizerLimits } from '../xml/tokenizer';
import { parseBool, parseIntOr, parseNumberOr, parseOptionalNumber } from '../xml/values';
import { shiftFormula } from './formula';
import { scanSheetData } from './sheet-data-fast';
import type { FastFormula, FastSink } from './sheet-data-fast';
import type { SharedString } from './shared-strings';
import { parseStringItem } from './shared-strings';
import { parseColor } from './styles-part';
import type { ParsedStyles } from './styles-part';

export interface SheetReadEnv {
  readonly limits: TokenizerLimits;
  readonly sst: readonly SharedString[];
  readonly styles: ParsedStyles | null;
  readonly date: DateOptions;
  readonly cellDates: boolean;
  /** Relationship id → external target (hyperlinks). */
  readonly rels: ReadonlyMap<string, string>;
  readonly features: ReadonlyMap<string, ReaderFeature>;
  /** All relationships of the sheet part (for features). */
  readonly sheetRels: ReadonlyMap<string, { readonly type: string; readonly target: string; readonly external: boolean }>;
  readonly readPart: (path: string) => Promise<string>;
  readonly readBinary: (path: string) => Promise<Uint8Array>;
  readonly defer: (task: () => Promise<void>) => void;
}

interface SharedFormula {
  readonly formula: string;
  readonly row: number;
  readonly col: number;
}

export interface SheetReadResult {
  readonly tabSelected: boolean;
}

export interface SheetReader {
  /** Feed complete rows: `src.slice(from, to)` is sheetData content. Rows must arrive in document order. */
  scan(src: string, from: number, to: number, prefix: string): void;
  /** Parse worksheet XML (sheetData included or already streamed via `scan`). Callable more than once. */
  parse(text: string): SheetReadResult;
}

/** Cell writer + element parser for one worksheet, shared by the string and streaming paths. */
export function createSheetReader(ws: Worksheet, env: SheetReadEnv): SheetReader {
  const xfId = (s: string | undefined): number => {
    if (s === undefined || !env.styles) return 0;
    return env.styles.xfToId[parseIntOr(s, 0)] ?? 0;
  };
  const xfDate = (s: string | undefined): boolean =>
    s !== undefined && env.styles !== null && (env.styles.xfIsDate[parseIntOr(s, 0)] ?? false);
  const shared = new Map<string, SharedFormula>();
  let tabSelected = false;

  // ---- shared emitters (generic tokenizer path and fast scanner path produce identical results)
  let rowNum = 0;
  let colNum = 0;
  // Cache: style attribute string → [pool id, is-date]
  const styleCache = new Map<string, number>();
  const styleOf = (s: string | undefined): number => {
    if (s === undefined) return 0;
    let id = styleCache.get(s);
    if (id === undefined) {
      id = xfId(s);
      styleCache.set(s, id);
    }
    return id;
  };

  const beginRow = (r: string | undefined, get: (name: string) => string | undefined, hasExtra: boolean): void => {
    rowNum = r !== undefined ? parseIntOr(r, rowNum + 1) : rowNum + 1;
    if (rowNum < 1 || rowNum > MAX_ROWS) throw new InvalidFileError(`Row number ${rowNum} out of range`);
    colNum = 0;
    if (!hasExtra) return;
    const ht = get('ht');
    const hasRowAttrs =
      ht !== undefined || get('hidden') !== undefined || get('outlineLevel') !== undefined ||
      get('collapsed') !== undefined || parseBool(get('customFormat'));
    if (!hasRowAttrs) return;
    const row = ws.getRow(rowNum);
    if (ht !== undefined && parseBool(get('customHeight'))) row.height = parseNumberOr(ht, 15);
    if (parseBool(get('hidden'))) row.hidden = true;
    const ol = parseIntOr(get('outlineLevel'), 0);
    if (ol > 0 && ol <= 7) row.outlineLevel = ol;
    if (parseBool(get('collapsed'))) row.collapsed = true;
    const rs = get('s');
    if (parseBool(get('customFormat')) && rs !== undefined) {
      const id = xfId(rs);
      if (id) row.style = ws.workbook.styles.get(id);
    }
  };

  const formulaOf = (ft: string | undefined, si: string | undefined, ref: string | undefined, body: string): FormulaValue | undefined => {
    const ftext = removeFunctionPrefixes(body);
    if (ft === 'shared' && si !== undefined) {
      if (ftext) {
        shared.set(si, { formula: ftext, row: rowNum, col: colNum });
        return ref && ref.includes(':') ? { formula: ftext, kind: 'shared', ref } : { formula: ftext };
      }
      const master = shared.get(si);
      return master ? { formula: shiftFormula(master.formula, rowNum - master.row, colNum - master.col), kind: 'shared' } : undefined;
    }
    if (ft === 'array' && ftext) return { formula: ftext, kind: 'array', ...(ref ? { ref } : {}) };
    return ftext ? { formula: ftext } : undefined;
  };

  const emitCell = (
    r: string | undefined,
    t: string | undefined,
    s: string | undefined,
    raw: string | undefined,
    inline: SharedString | undefined,
    ff: FastFormula | undefined,
    cm?: string,
    vm?: string,
  ): void => {
    colNum = r !== undefined ? refColumn(r) : colNum + 1;
    if (colNum > MAX_COLS) throw new InvalidFileError(`Column ${colNum} out of range`);
    let f = ff ? formulaOf(ff.t, ff.si, ff.ref, ff.text) : undefined;
    if (cm !== undefined && f?.kind === 'array') f = { ...f, kind: 'dynamic' };
    let value: CellValue | undefined;
    switch (t) {
      case 's': {
        if (raw === undefined) break;
        const entry = env.sst[parseIntOr(raw, -1)];
        if (entry === undefined) throw new InvalidFileError(`Shared string index ${raw} out of range`);
        value = entry;
        break;
      }
      case 'str':
        value = raw === undefined ? undefined : decodeXstring(raw);
        break;
      case 'inlineStr':
        value = inline;
        break;
      case 'b':
        value = raw === undefined ? undefined : raw === '1' || raw === 'true';
        break;
      case 'e':
        value = raw === undefined ? undefined : { error: raw as ErrorCode };
        break;
      case 'd': {
        if (raw === undefined) break;
        const d = new Date(raw);
        value = Number.isNaN(d.getTime()) ? raw : d;
        break;
      }
      default: {
        if (raw === undefined || raw === '') break;
        const num = Number(raw);
        if (!Number.isFinite(num)) break;
        value = env.cellDates && xfDate(s) ? serialToDate(num, env.date) : num;
      }
    }
    if (f) {
      const result = value !== undefined && value !== null && !isRichText(value) ? (value as ScalarValue) : undefined;
      value = result !== undefined ? { ...f, result } : f;
    }
    if (vm !== undefined && t === 'e') (ws.cellVm ??= new Map()).set(`${columnToLetters(colNum)}${rowNum}`, parseIntOr(vm, 0));
    ws.setCellRaw(rowNum, colNum, value, styleOf(s));
  };

  const inlineOf = (innerXml: string): SharedString => {
    // Prefixed children (x:t) are fine: the tokenizer matches local names.
    const t = new XmlTokenizer(`<is>${innerXml}</is>`, env.limits);
    t.next();
    return parseStringItem(t);
  };

  const sink: FastSink = {
    row: (r, extra) => beginRow(r, (n) => extra?.[n], extra !== null),
    cell: (r, s, t, v, f, is, cm, vm) =>
      emitCell(r, t, s, v, is !== undefined ? inlineOf(is) : undefined, f, cm, vm),
  };
  const scan = (src: string, from: number, to: number, prefix: string): void =>
    scanSheetData(src, from, to, sink, env.limits.maxTextLength, prefix);

  const parse = (text: string): SheetReadResult => {
    const tok = new XmlTokenizer(text, env.limits);
    const readCells = (): void => {
      if (tok.selfClosing) return;
      const prefix = tok.qname.slice(0, tok.qname.length - 'sheetData'.length); // '' or e.g. 'x:'
      const src = tok.source;
      const from = tok.position;
      const end = src.indexOf(`</${tok.qname}>`, from);
      if (end < 0) throw new InvalidFileError('Unterminated <sheetData>');
      scan(src, from, end, prefix);
      tok.seek(end);
      tok.next(); // the </sheetData> close
    };
    for (let tt = tok.next(); tt !== END; tt = tok.next()) {
      if (tt !== OPEN) continue;
      const name = tok.name;
      // mc:AlternateContent (Strict files wrap legacyDrawing in it): read the Choice, skip the Fallback.
      if (name === 'worksheet' || name === 'AlternateContent' || name === 'Choice') continue;
      if (name === 'Fallback') {
        tok.skip();
        continue;
      }
      const feature = env.features.get(name);
      if (feature) {
        const depth = tok.depth;
        feature.readSheet({
          sheet: ws, xml: tok, rels: env.sheetRels, readPart: env.readPart, readBinary: env.readBinary, defer: env.defer,
          dxf: (i) => env.styles?.dxfs[i],
        });
        if (!tok.selfClosing && tok.depth >= depth) tok.skipTo(depth - 1);
        continue;
      }
      switch (name) {
        case 'sheetPr':
          forEachChild(tok, (child) => {
            if (child === 'tabColor') {
              const c = parseColor(tok.attrs);
              if (c !== undefined) ws.tabColor = c;
            } else if (child === 'pageSetUpPr' && parseBool(tok.attrs['fitToPage'])) ws.fitToPage = true;
          });
          break;
        case 'sheetViews':
          forEachChild(tok, (child) => {
            if (child !== 'sheetView') return;
            const a = tok.attrs;
            if (parseBool(a['tabSelected'])) tabSelected = true;
            if (a['showGridLines'] !== undefined && !parseBool(a['showGridLines'], true)) ws.view.showGridLines = false;
            if (a['showRowColHeaders'] !== undefined && !parseBool(a['showRowColHeaders'], true)) ws.view.showRowColHeaders = false;
            if (parseBool(a['rightToLeft'])) ws.view.rightToLeft = true;
            const zoom = parseOptionalNumber(a['zoomScale']);
            if (zoom !== undefined && zoom !== 100) ws.view.zoomScale = zoom;
            forEachChild(tok, (v) => {
              const va = tok.attrs;
              if (v === 'pane' && (va['state'] === 'frozen' || va['state'] === 'frozenSplit')) {
                ws.freeze({ rows: parseIntOr(va['ySplit'], 0), cols: parseIntOr(va['xSplit'], 0) });
              }
            });
          });
          break;
        case 'sheetFormatPr': {
          const a = tok.attrs;
          if (parseBool(a['customHeight'])) ws.defaultRowHeight = parseNumberOr(a['defaultRowHeight'], 15);
          const dcw = parseOptionalNumber(a['defaultColWidth']);
          if (dcw !== undefined) ws.defaultColWidth = dcw;
          tok.skip();
          break;
        }
        case 'cols':
          forEachChild(tok, (child) => {
            if (child !== 'col') return;
            const a = tok.attrs;
            const min = Math.max(1, parseIntOr(a['min'], 1));
            const max = Math.min(MAX_COLS, parseIntOr(a['max'], min));
            const width = parseOptionalNumber(a['width']);
            const custom = parseBool(a['customWidth']);
            const hidden = parseBool(a['hidden']);
            const ol = parseIntOr(a['outlineLevel'], 0);
            const styleId = xfId(a['style']);
            if (max - min > 1024 && !hidden && !ol && !custom) {
              // "whole sheet" style column spans: only keep the style.
              if (!styleId) return;
            }
            for (let c = min; c <= max; c++) {
              const col = ws.getColumn(c);
              if (width !== undefined && (custom || width !== ws.defaultColWidth)) col.width = Math.min(255, width);
              if (hidden) col.hidden = true;
              if (ol > 0 && ol <= 7) col.outlineLevel = ol;
              if (parseBool(a['collapsed'])) col.collapsed = true;
              if (styleId) col.style = ws.workbook.styles.get(styleId);
            }
          });
          break;
        case 'sheetData':
          readCells();
          break;
        case 'autoFilter': {
          const ref = tok.attrs['ref'];
          if (ref) ws.autoFilter = ref;
          tok.skip();
          break;
        }
        case 'mergeCells':
          forEachChild(tok, (child) => {
            const ref = tok.attrs['ref'];
            if (child !== 'mergeCell' || !ref) return;
            try {
              ws.mergeCells(ref);
            } catch {
              // Overlapping / single-cell merges in a malformed file are dropped (Excel repairs them too).
            }
          });
          break;
        case 'hyperlinks':
          forEachChild(tok, (child) => {
            if (child !== 'hyperlink') return;
            const a = tok.attrs;
            if (!a['ref']) return;
            const target = a['r:id'] !== undefined ? env.rels.get(a['r:id']) : undefined;
            const link = target ?? (a['location'] !== undefined ? `#${a['location']}` : undefined);
            if (!link) return;
            const { top, left } = parseRange(a['ref']);
            const current = ws.getValueAt(top, left);
            const text = typeof current === 'string' ? current : (a['display'] ?? link);
            ws.setCellRaw(
              top, left,
              a['tooltip'] !== undefined ? { text, hyperlink: link, tooltip: a['tooltip'] } : { text, hyperlink: link },
              ws.getStyleIdAt(top, left),
            );
          });
          break;
        default:
          tok.skip();
      }
    }
    return { tabSelected };
  };
  return { scan, parse };
}

export function parseSheet(text: string, ws: Worksheet, env: SheetReadEnv): SheetReadResult {
  return createSheetReader(ws, env).parse(text);
}
