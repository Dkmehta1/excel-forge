/**
 * Printing (`excel-forge/print`): page setup, margins, print options, headers/footers, manual page
 * breaks, print area and print titles. Each OOXML element is its own tiny handler so it lands in
 * the right CT_Worksheet slot.
 */
import { columnToLetters, parseRange, quoteSheetName } from '../core/address';
import type { RangeRef } from '../core/address';
import type { FeatureHandler, ReaderFeature, WorksheetSlot } from '../core/extensions';
import { MAX_COLS, MAX_ROWS } from '../core/limits';
import type { Worksheet } from '../core/worksheet';
import { escapeText } from '../xml/escape';
import { formatAttrs } from '../xml/writer';
import { forEachChild } from '../xml/tokenizer';
import { parseBool, parseIntOr, parseNumberOr, parseOptionalNumber } from '../xml/values';

/** Common paper sizes (ECMA-376 ST_PaperSize). Any other numeric id is accepted too. */
export const PaperSize: Readonly<Record<'Letter' | 'Legal' | 'A3' | 'A4' | 'A5' | 'B4' | 'B5', number>> = {
  Letter: 1, Legal: 5, A3: 8, A4: 9, A5: 11, B4: 12, B5: 13,
};

export interface PageMargins {
  /** Inches. Excel "Normal": left/right 0.7, top/bottom 0.75, header/footer 0.3. */
  readonly left: number;
  readonly right: number;
  readonly top: number;
  readonly bottom: number;
  readonly header: number;
  readonly footer: number;
}

export interface HeaderFooterText {
  /**
   * Excel header/footer codes: &L &C &R (sections), &P page, &N pages, &D date, &T time,
   * &F file, &A sheet, &B bold, &I italic, &"Font,Style", &12 (size).
   */
  readonly odd?: string;
  readonly even?: string;
  readonly first?: string;
}

export interface PageSetupOptions {
  readonly orientation?: 'portrait' | 'landscape';
  readonly paperSize?: number;
  /** 10–400 percent (ignored when fitting to pages). */
  readonly scale?: number;
  /** Fit to N pages wide / tall (0 = automatic). Turns on sheetPr/fitToPage. */
  readonly fitToWidth?: number;
  readonly fitToHeight?: number;
  readonly firstPageNumber?: number;
  readonly blackAndWhite?: boolean;
  readonly draft?: boolean;
  readonly pageOrder?: 'downThenOver' | 'overThenDown';
  readonly horizontalCentered?: boolean;
  readonly verticalCentered?: boolean;
  readonly printGridLines?: boolean;
  readonly printHeadings?: boolean;
  readonly margins?: Partial<PageMargins>;
  readonly header?: HeaderFooterText;
  readonly footer?: HeaderFooterText;
}

type Setup = { -readonly [K in keyof PageSetupOptions]: PageSetupOptions[K] };
interface BreakData {
  rows: number[];
  cols: number[];
}

const DEFAULT_MARGINS: PageMargins = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };

function slotHandler(slot: WorksheetSlot, isEmpty: (s: Setup) => boolean, write: (s: Setup) => string): FeatureHandler<Setup> {
  return {
    key: `print:${slot}`,
    slot,
    create: (): Setup => ({}),
    isEmpty,
    writeSheet(ctx): void {
      ctx.xml.raw(write(ctx.sheet.extension(pageSetupHandler)));
    },
  };
}

/** Owns the shared page-setup data; writes `<pageSetup>`. */
export const pageSetupHandler: FeatureHandler<Setup> = {
  key: 'print:pageSetup',
  slot: 'pageSetup',
  create: (): Setup => ({}),
  isEmpty: (s: Setup): boolean =>
    s.orientation === undefined && s.paperSize === undefined && s.scale === undefined &&
    s.fitToWidth === undefined && s.fitToHeight === undefined && s.firstPageNumber === undefined &&
    !s.blackAndWhite && !s.draft && s.pageOrder === undefined,
  writeSheet(ctx, s: Setup): void {
    ctx.xml.raw(
      `<pageSetup${formatAttrs({
        paperSize: s.paperSize,
        scale: s.scale,
        firstPageNumber: s.firstPageNumber,
        fitToWidth: s.fitToWidth,
        fitToHeight: s.fitToHeight,
        pageOrder: s.pageOrder,
        orientation: s.orientation,
        blackAndWhite: s.blackAndWhite,
        draft: s.draft,
        useFirstPageNumber: s.firstPageNumber !== undefined,
      })}/>`,
    );
  },
};

// Secondary handlers read the shared data from pageSetupHandler; their own data is unused.
const printOptionsHandler = slotHandler(
  'printOptions',
  () => false,
  (s) =>
    s.horizontalCentered || s.verticalCentered || s.printGridLines || s.printHeadings
      ? `<printOptions${formatAttrs({
          horizontalCentered: s.horizontalCentered,
          verticalCentered: s.verticalCentered,
          headings: s.printHeadings,
          gridLines: s.printGridLines,
        })}/>`
      : '',
);

const pageMarginsHandler = slotHandler('pageMargins', () => false, (s) => {
  const m = { ...DEFAULT_MARGINS, ...s.margins };
  return `<pageMargins left="${m.left}" right="${m.right}" top="${m.top}" bottom="${m.bottom}" header="${m.header}" footer="${m.footer}"/>`;
});

const headerFooterHandler = slotHandler('headerFooter', () => false, (s) => {
  const h = s.header ?? {};
  const f = s.footer ?? {};
  if (!h.odd && !h.even && !h.first && !f.odd && !f.even && !f.first) return '';
  const el = (tag: string, v: string | undefined): string => (v ? `<${tag}>${escapeText(v)}</${tag}>` : '');
  return (
    `<headerFooter${formatAttrs({
      differentOddEven: h.even !== undefined || f.even !== undefined,
      differentFirst: h.first !== undefined || f.first !== undefined,
    })}>` +
    el('oddHeader', h.odd) + el('oddFooter', f.odd) + el('evenHeader', h.even) + el('evenFooter', f.even) +
    el('firstHeader', h.first) + el('firstFooter', f.first) +
    '</headerFooter>'
  );
});

export const pageBreaksHandler: FeatureHandler<BreakData> = {
  key: 'print:rowBreaks',
  slot: 'rowBreaks',
  create: (): BreakData => ({ rows: [], cols: [] }),
  isEmpty: (d: BreakData): boolean => d.rows.length === 0,
  writeSheet(ctx, d: BreakData): void {
    const rows = [...new Set(d.rows)].sort((a, b) => a - b);
    ctx.xml.raw(`<rowBreaks count="${rows.length}" manualBreakCount="${rows.length}">`);
    for (const r of rows) ctx.xml.raw(`<brk id="${r}" max="${MAX_COLS - 1}" man="1"/>`);
    ctx.xml.raw('</rowBreaks>');
  },
};

const colBreaksHandler: FeatureHandler<null> = {
  key: 'print:colBreaks',
  slot: 'colBreaks',
  create: (): null => null,
  isEmpty: (): boolean => false,
  writeSheet(ctx): void {
    const cols = [...new Set(ctx.sheet.extension(pageBreaksHandler).cols)].sort((a, b) => a - b);
    if (!cols.length) return;
    ctx.xml.raw(`<colBreaks count="${cols.length}" manualBreakCount="${cols.length}">`);
    for (const c of cols) ctx.xml.raw(`<brk id="${c}" max="${MAX_ROWS - 1}" man="1"/>`);
    ctx.xml.raw('</colBreaks>');
  },
};

/** Configure printing for a sheet. Calls merge with earlier settings. */
export function setPageSetup(sheet: Worksheet, options: PageSetupOptions): void {
  const s = sheet.extension(pageSetupHandler);
  Object.assign(s, options);
  if (options.margins) s.margins = { ...s.margins, ...options.margins };
  sheet.extension(printOptionsHandler);
  sheet.extension(pageMarginsHandler);
  sheet.extension(headerFooterHandler);
  if (options.fitToWidth !== undefined || options.fitToHeight !== undefined) sheet.fitToPage = true;
}

export function getPageSetup(sheet: Worksheet): PageSetupOptions {
  return sheet.extension(pageSetupHandler);
}

/** Manual page break *after* the given row (1-based). */
export function addRowBreak(sheet: Worksheet, row: number): void {
  sheet.extension(pageBreaksHandler).rows.push(row);
}

/** Manual page break *after* the given column (1-based). */
export function addColumnBreak(sheet: Worksheet, col: number): void {
  sheet.extension(pageBreaksHandler).cols.push(col);
  sheet.extension(colBreaksHandler);
}

export function getPageBreaks(sheet: Worksheet): { readonly rows: readonly number[]; readonly cols: readonly number[] } {
  return sheet.extension(pageBreaksHandler);
}

function absRange(r: RangeRef): string {
  if (r.left === 1 && r.right === MAX_COLS) return `$${r.top}:$${r.bottom}`;
  if (r.top === 1 && r.bottom === MAX_ROWS) return `$${columnToLetters(r.left)}:$${columnToLetters(r.right)}`;
  return `$${columnToLetters(r.left)}$${r.top}:$${columnToLetters(r.right)}$${r.bottom}`;
}

function setBuiltinName(sheet: Worksheet, name: string, ref: string): void {
  const wb = sheet.workbook;
  wb.removeDefinedName(name, sheet);
  wb.addDefinedName(name, ref, { scope: sheet });
}

/** Print area, e.g. "A1:F40" (multiple areas separated by commas). */
export function setPrintArea(sheet: Worksheet, ranges: string): void {
  const q = quoteSheetName(sheet.name);
  const ref = ranges.split(',').map((r) => `${q}!${absRange(parseRange(r.trim()))}`).join(',');
  setBuiltinName(sheet, '_xlnm.Print_Area', ref);
}

/** Rows and/or columns repeated on every printed page, e.g. { rows: '1:2', columns: 'A:A' }. */
export function setPrintTitles(sheet: Worksheet, titles: { readonly rows?: string; readonly columns?: string }): void {
  const q = quoteSheetName(sheet.name);
  const parts: string[] = [];
  if (titles.columns) parts.push(`${q}!${absRange(parseRange(titles.columns))}`);
  if (titles.rows) parts.push(`${q}!${absRange(parseRange(titles.rows))}`);
  if (parts.length) setBuiltinName(sheet, '_xlnm.Print_Titles', parts.join(','));
}

/** Reader feature: `readXlsx(bytes, { features: [printReader] })`. */
export const printReader: ReaderFeature = {
  key: 'print',
  elements: ['printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks'],
  readSheet({ sheet, xml }): void {
    const a = xml.attrs;
    switch (xml.name) {
      case 'printOptions':
        setPageSetup(sheet, {
          ...(parseBool(a['horizontalCentered']) ? { horizontalCentered: true } : {}),
          ...(parseBool(a['verticalCentered']) ? { verticalCentered: true } : {}),
          ...(parseBool(a['gridLines']) ? { printGridLines: true } : {}),
          ...(parseBool(a['headings']) ? { printHeadings: true } : {}),
        });
        break;
      case 'pageMargins':
        setPageSetup(sheet, {
          margins: {
            left: parseNumberOr(a['left'], DEFAULT_MARGINS.left),
            right: parseNumberOr(a['right'], DEFAULT_MARGINS.right),
            top: parseNumberOr(a['top'], DEFAULT_MARGINS.top),
            bottom: parseNumberOr(a['bottom'], DEFAULT_MARGINS.bottom),
            header: parseNumberOr(a['header'], DEFAULT_MARGINS.header),
            footer: parseNumberOr(a['footer'], DEFAULT_MARGINS.footer),
          },
        });
        break;
      case 'pageSetup': {
        const o: Setup = {};
        if (a['orientation'] === 'landscape' || a['orientation'] === 'portrait') o.orientation = a['orientation'];
        const paper = parseOptionalNumber(a['paperSize']);
        if (paper !== undefined) o.paperSize = paper;
        const scale = parseOptionalNumber(a['scale']);
        if (scale !== undefined && scale !== 100) o.scale = scale;
        if (sheet.fitToPage) {
          o.fitToWidth = parseIntOr(a['fitToWidth'], 1);
          o.fitToHeight = parseIntOr(a['fitToHeight'], 1);
        }
        if (parseBool(a['useFirstPageNumber'])) o.firstPageNumber = parseIntOr(a['firstPageNumber'], 1);
        if (parseBool(a['blackAndWhite'])) o.blackAndWhite = true;
        if (parseBool(a['draft'])) o.draft = true;
        if (a['pageOrder'] === 'overThenDown') o.pageOrder = 'overThenDown';
        setPageSetup(sheet, o);
        break;
      }
      case 'headerFooter': {
        const header: { odd?: string; even?: string; first?: string } = {};
        const footer: { odd?: string; even?: string; first?: string } = {};
        forEachChild(xml, (name) => {
          const text = xml.readText();
          const m = /^(odd|even|first)(Header|Footer)$/.exec(name);
          if (!m || !text) return;
          const target = m[2] === 'Header' ? header : footer;
          target[m[1] as 'odd' | 'even' | 'first'] = text;
        });
        setPageSetup(sheet, { header, footer });
        break;
      }
      case 'rowBreaks':
      case 'colBreaks': {
        const isRow = xml.name === 'rowBreaks';
        forEachChild(xml, (name) => {
          if (name !== 'brk' || !parseBool(xml.attrs['man'])) return;
          const id = parseIntOr(xml.attrs['id'], 0);
          if (id > 0) (isRow ? addRowBreak : addColumnBreak)(sheet, id);
        });
        break;
      }
    }
  },
};
