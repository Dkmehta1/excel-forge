/**
 * Worksheet part serializer. Child elements are emitted in CT_Worksheet order; optional
 * features are written at their slot through the extension registry.
 */
import { columnToLetters, formatAddress, formatRange, parseRange } from '../core/address';
import { dateToSerial } from '../core/date';
import type { SheetWriteContext, WorksheetSlot } from '../core/extensions';
import { isCellError, isFormula, isHyperlink, isRichText } from '../core/types';
import type { CellValue, ScalarValue } from '../core/types';
import type { Worksheet } from '../core/worksheet';
import type { ContentTypes } from '../opc/content-types';
import type { PartRegistry } from '../opc/part-names';
import { R_NS, RelType } from '../opc/relationships';
import type { RelationshipSet } from '../opc/relationships';
import { colorAttrs } from '../styles/colors';
import { MAIN_NS } from '../styles/serialize';
import { encodeXstring, escapeAttr, escapeText, textElement } from '../xml/escape';
import { XmlSink } from '../xml/writer';
import { richTextXml } from './shared-strings';
import type { SharedStrings } from './shared-strings';

export const DEFAULT_DATE_FORMAT = 'yyyy-mm-dd';

export interface SheetWriterEnv {
  readonly sst: SharedStrings | null;
  readonly parts: PartRegistry;
  readonly contentTypes: ContentTypes;
  /** base style id → same style + default date format (when the base has no numFmt). */
  readonly dateStyles: Map<number, number>;
  /** Set when a sheet wrote a dynamic-array formula (needs xl/metadata.xml). */
  readonly meta?: { dynamic: boolean };
  /** Omit the r attribute on cells that directly follow the previous cell of their row. */
  readonly compactRefs?: boolean;
  /**
   * Adds `_xlfn.` prefixes to function names. Loaded on demand by the caller, so it is required
   * whenever the sheet contains formulas.
   */
  readonly prefix?: ((formula: string) => string) | undefined;
}

interface PendingLink {
  readonly ref: string;
  readonly target: string;
  readonly tooltip?: string;
  readonly display: string;
}

const letterCache: string[] = [];
function letters(col: number): string {
  return (letterCache[col] ??= columnToLetters(col));
}

function numberText(n: number): string {
  return Object.is(n, -0) ? '0' : String(n);
}

const SLOTS_AFTER_FILTER_MERGE: readonly WorksheetSlot[] = ['conditionalFormatting', 'dataValidations'];
const SLOTS_AFTER_HYPERLINKS: readonly WorksheetSlot[] = [
  'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
  'drawing', 'legacyDrawing', 'tableParts',
];

/**
 * Serialize a worksheet part as a stream of UTF-8 chunks (a generator), so the ZIP writer can
 * compress chunk N while chunk N+1 is generated. Relationships are added to els.
 */
export function* writeSheetPart(
  ws: Worksheet,
  sheetIndex: number,
  isActive: boolean,
  env: SheetWriterEnv,
  rels: RelationshipSet,
): Generator<Uint8Array, void, undefined> {
  const wb = ws.workbook;
  const pool = wb.styles;
  const dateOpts = { date1904: wb.date1904, mode: wb.dateMode };
  const xml = new XmlSink();
  const links: PendingLink[] = [];
  const sharedGroups: { top: number; left: number; bottom: number; right: number }[] = [];
  const vmOf = ws.cellVm;

  const dateStyle = (base: number): number => {
    let id = env.dateStyles.get(base);
    if (id === undefined) {
      id = pool.get(base).numFmt === undefined ? pool.merge(base, { numFmt: DEFAULT_DATE_FORMAT }) : base;
      env.dateStyles.set(base, id);
    }
    return id;
  };

  xml.raw(`<worksheet xmlns="${MAIN_NS}" xmlns:r="${R_NS}">`);

  // sheetPr
  if (ws.tabColor !== undefined || ws.fitToPage) {
    xml.raw(
      `<sheetPr>${ws.tabColor !== undefined ? `<tabColor${colorAttrs(ws.tabColor)}/>` : ''}` +
        `${ws.fitToPage ? '<pageSetUpPr fitToPage="1"/>' : ''}</sheetPr>`,
    );
  }

  // dimension
  const dim = ws.dimensions;
  xml.raw(`<dimension ref="${dim ? formatRange(dim) : 'A1'}"/>`);

  // sheetViews
  const v = ws.view;
  xml.raw('<sheetViews>');
  xml.open('sheetView', {
    tabSelected: isActive,
    showGridLines: v.showGridLines === false ? '0' : undefined,
    showRowColHeaders: v.showRowColHeaders === false ? '0' : undefined,
    rightToLeft: v.rightToLeft,
    zoomScale: v.zoomScale,
    workbookViewId: '0',
  });
  const frozen = ws.frozen;
  let pane = '';
  let activePane: string | undefined;
  if (frozen) {
    activePane = frozen.rows && frozen.cols ? 'bottomRight' : frozen.rows ? 'bottomLeft' : 'topRight';
    pane =
      `<pane${frozen.cols ? ` xSplit="${frozen.cols}"` : ''}${frozen.rows ? ` ySplit="${frozen.rows}"` : ''}` +
      ` topLeftCell="${formatAddress(frozen.rows + 1, frozen.cols + 1)}" activePane="${activePane}" state="frozen"/>`;
  }
  const active = v.activeCell ?? (frozen ? formatAddress(frozen.rows + 1, frozen.cols + 1) : undefined);
  const selection = active
    ? `<selection${activePane ? ` pane="${activePane}"` : ''} activeCell="${escapeAttr(active)}" sqref="${escapeAttr(active)}"/>`
    : activePane
      ? `<selection pane="${activePane}"/>`
      : '';
  xml.raw(`${pane}${selection}</sheetView></sheetViews>`);

  // sheetFormatPr (outline levels computed from rows/cols)
  let maxRowOutline = 0;
  let maxColOutline = 0;
  const colEntries = ws.columnEntries();
  for (const [, c] of colEntries) maxColOutline = Math.max(maxColOutline, c.outlineLevel ?? 0);
  for (const n of ws.sortedRowNumbers()) maxRowOutline = Math.max(maxRowOutline, ws.rowData(n)?.outlineLevel ?? 0);
  xml.empty('sheetFormatPr', {
    defaultColWidth: ws.defaultColWidth,
    defaultRowHeight: ws.defaultRowHeight ?? 15,
    customHeight: ws.defaultRowHeight !== undefined,
    outlineLevelRow: maxRowOutline || undefined,
    outlineLevelCol: maxColOutline || undefined,
  });

  // cols
  const usedCols = colEntries.filter(
    ([, c]) => c.width !== undefined || c.hidden || c.outlineLevel || c.styleId !== undefined || c.collapsed,
  );
  if (usedCols.length) {
    xml.raw('<cols>');
    for (const [n, c] of usedCols) {
      xml.empty('col', {
        min: n,
        max: n,
        width: c.width ?? ws.defaultColWidth ?? 9.140625,
        style: c.styleId,
        hidden: c.hidden,
        customWidth: c.width !== undefined,
        outlineLevel: c.outlineLevel,
        collapsed: c.collapsed,
      });
    }
    xml.raw('</cols>');
  }

  // sheetData
  xml.raw('<sheetData>');
  const sst = env.sst;
  for (const r of ws.sortedRowNumbers()) {
    const d = ws.rowData(r);
    if (!d) continue;
    const len = Math.max(d.values.length, d.styles.length);
    const hasAttrs =
      d.height !== undefined || d.hidden || d.outlineLevel || d.collapsed || d.styleId !== undefined;
    if (len === 0 && !hasAttrs) continue;
    let rowXml = `<row r="${r}"`;
    if (d.styleId !== undefined) rowXml += ` s="${d.styleId}" customFormat="1"`;
    if (d.height !== undefined) rowXml += ` ht="${d.height}" customHeight="1"`;
    if (d.hidden) rowXml += ' hidden="1"';
    if (d.outlineLevel) rowXml += ` outlineLevel="${d.outlineLevel}"`;
    if (d.collapsed) rowXml += ' collapsed="1"';
    xml.raw(len === 0 ? `${rowXml}/>` : `${rowXml}>`);
    if (len === 0) continue;

    let cells = '';
    // The r attribute is optional when a cell directly follows the previous one in its row
    // (ECMA-376 18.3.1.4). compactRefs omits it: ~25% less XML to deflate, ~45% smaller files.
    // Off by default: some readers (e.g. ExcelJS) need r on every cell.
    const compact = env.compactRefs === true;
    let last = -2; // first cell of a row (and any cell after a gap) always carries r
    for (let i = 0; i < len; i++) {
      const value: CellValue | undefined = d.values[i];
      let sid = d.styles[i] ?? 0;
      if (value === undefined || value === null) {
        if (d.styles[i] !== undefined) {
          cells += `<c${compact && i === last + 1 ? '' : ` r="${letters(i + 1)}${r}"`} s="${sid}"/>`;
          last = i;
        }
        continue;
      }
      const ref = `${letters(i + 1)}${r}`;
      const ra = compact && i === last + 1 ? '' : ` r="${ref}"`;
      const before = cells.length;
      if (typeof value === 'string') {
        cells += stringCell(ra, sid, value, sst);
      } else if (typeof value === 'number') {
        cells += `<c${ra}${sid ? ` s="${sid}"` : ''}><v>${numberText(value)}</v></c>`;
      } else if (typeof value === 'boolean') {
        cells += `<c${ra}${sid ? ` s="${sid}"` : ''} t="b"><v>${value ? 1 : 0}</v></c>`;
      } else if (value instanceof Date) {
        sid = dateStyle(sid);
        cells += `<c${ra} s="${sid}"><v>${numberText(dateToSerial(value, dateOpts))}</v></c>`;
      } else if (isFormula(value)) {
        const res: ScalarValue | undefined = value.result;
        let t = '';
        let cached = '';
        if (res instanceof Date) {
          sid = dateStyle(sid);
          cached = `<v>${numberText(dateToSerial(res, dateOpts))}</v>`;
        } else if (typeof res === 'number') cached = `<v>${numberText(res)}</v>`;
        else if (typeof res === 'string') {
          t = ' t="str"';
          cached = `<v>${escapeText(encodeXstring(res))}</v>`;
        } else if (typeof res === 'boolean') {
          t = ' t="b"';
          cached = `<v>${res ? 1 : 0}</v>`;
        } else if (res !== undefined && isCellError(res)) {
          t = ' t="e"';
          cached = `<v>${escapeText(res.error)}</v>`;
        }
        // Never silently skip prefixes: a missing table fails loudly here (TypeError).
        const body = escapeText((env.prefix as (f: string) => string)(value.formula));
        let f = `<f>${body}</f>`;
        let cm = '';
        if (value.kind === 'array') f = `<f t="array" ref="${value.ref ?? ref}">${body}</f>`;
        else if (value.kind === 'dynamic') {
          f = `<f t="array" ref="${value.ref ?? ref}" aca="false">${body}</f>`;
          cm = ' cm="1"';
          if (env.meta) env.meta.dynamic = true;
        } else if (value.kind === 'shared') {
          if (value.ref) {
            const g = parseRange(value.ref);
            f = `<f t="shared" ref="${formatRange(g)}" si="${sharedGroups.length}">${body}</f>`;
            sharedGroups.push(g);
          } else {
            const col = i + 1;
            for (let k = sharedGroups.length - 1; k >= 0; k--) {
              const g = sharedGroups[k] as (typeof sharedGroups)[number];
              if (r >= g.top && r <= g.bottom && col >= g.left && col <= g.right) {
                f = `<f t="shared" si="${k}"/>`;
                break;
              }
            }
          }
        }
        cells += `<c${ra}${sid ? ` s="${sid}"` : ''}${t}${cm}>${f}${cached}</c>`;
      } else if (isRichText(value)) {
        cells += sst
          ? `<c${ra}${sid ? ` s="${sid}"` : ''} t="s"><v>${sst.addRich(value)}</v></c>`
          : `<c${ra}${sid ? ` s="${sid}"` : ''} t="inlineStr"><is>${richTextXml(value)}</is></c>`;
      } else if (isHyperlink(value)) {
        cells += stringCell(ra, sid, value.text, sst);
        links.push(
          value.tooltip !== undefined
            ? { ref, target: value.hyperlink, tooltip: value.tooltip, display: value.text }
            : { ref, target: value.hyperlink, display: value.text },
        );
      } else if (isCellError(value)) {
        const vm = vmOf?.get(ref);
        cells += `<c${ra}${sid ? ` s="${sid}"` : ''} t="e"${vm ? ` vm="${vm}"` : ''}><v>${escapeText(value.error)}</v></c>`;
      }
      if (cells.length !== before) last = i;
    }
    xml.raw(cells);
    xml.raw('</row>');
    if (xml.hasChunks) yield* xml.drain();
  }
  xml.raw('</sheetData>');

  const ctx: SheetWriteContext = { sheet: ws, xml, rels, parts: env.parts, contentTypes: env.contentTypes, sheetIndex };
  const writeSlot = (slot: WorksheetSlot): void => {
    for (const { handler, data } of ws.extensionEntries()) {
      if (handler.slot === slot && !handler.isEmpty(data)) handler.writeSheet(ctx, data);
    }
  };

  writeSlot('sheetProtection');

  const filterExt = ws.extensionEntries().some(({ handler, data }) => handler.slot === 'autoFilter' && !handler.isEmpty(data));
  if (filterExt) writeSlot('autoFilter');
  else if (ws.autoFilter) xml.raw(`<autoFilter ref="${ws.autoFilter}"/>`);

  const merges = ws.mergeRanges();
  if (merges.length) {
    xml.raw(`<mergeCells count="${merges.length}">`);
    for (const m of merges) xml.raw(`<mergeCell ref="${formatRange(m)}"/>`);
    xml.raw('</mergeCells>');
  }

  for (const slot of SLOTS_AFTER_FILTER_MERGE) writeSlot(slot);

  if (links.length) {
    xml.raw('<hyperlinks>');
    for (const l of links) {
      if (l.target.startsWith('#')) {
        xml.empty('hyperlink', { ref: l.ref, location: l.target.slice(1), tooltip: l.tooltip, display: l.display });
      } else {
        const id = rels.add(RelType.hyperlink, l.target, true);
        xml.empty('hyperlink', { ref: l.ref, 'r:id': id, tooltip: l.tooltip, display: l.display });
      }
    }
    xml.raw('</hyperlinks>');
  }

  for (const slot of SLOTS_AFTER_HYPERLINKS) writeSlot(slot);
  if (ws.extensionEntries().some(({ handler, data }) => handler.slot === 'extLst' && !handler.isEmpty(data))) {
    xml.raw('<extLst>');
    writeSlot('extLst');
    xml.raw('</extLst>');
  }

  xml.raw('</worksheet>');
  for (const r of ws.extraRels) rels.add(r.type, r.target);
  yield* xml.drainAll();
}

function stringCell(ra: string, sid: number, text: string, sst: SharedStrings | null): string {
  const s = sid ? ` s="${sid}"` : '';
  return sst
    ? `<c${ra}${s} t="s"><v>${sst.add(text)}</v></c>`
    : `<c${ra}${s} t="inlineStr"><is>${textElement('t', text)}</is></c>`;
}
