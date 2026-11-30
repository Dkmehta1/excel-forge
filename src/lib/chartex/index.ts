/**
 * Excel 2016+ chart types (`excel-forge/chartex`): waterfall, treemap, sunburst, funnel, histogram,
 * pareto and box & whisker. Written as a chartEx part inside mc:AlternateContent, so older Excel
 * versions show a placeholder box instead of failing.
 *
 *   addChartEx(ws, { type: 'waterfall', anchor: { from: 'D2', to: 'K18' }, categories: 'Data!$A$2:$A$8',
 *                    values: 'Data!$B$2:$B$8', subtotals: [0, 6], title: 'Cash flow' });
 */
import { parseRange } from '../core/address';
import { InvalidValueError } from '../core/errors';
import type { ReaderFeature } from '../core/extensions';
import { valueToText } from '../core/types';
import type { Worksheet } from '../core/worksheet';
import { R_NS, relsPathFor, resolveTarget } from '../opc/relationships';
import { utf8Encode } from '../platform/bytes';
import { toArgb } from '../styles/colors';
import { escapeAttr, escapeText } from '../xml/escape';
import { CLOSE, END, OPEN, XmlTokenizer } from '../xml/tokenizer';
import { XML_DECLARATION } from '../xml/writer';
import { A_NS, addDrawingObject, checkAnchor, drawingObjects } from '../drawings/index';
import type { DrawingAnchor, DrawingObject } from '../drawings/index';

export type ChartExType = 'waterfall' | 'treemap' | 'sunburst' | 'funnel' | 'histogram' | 'pareto' | 'boxWhisker';

export interface ChartExOptions {
  readonly type: ChartExType;
  readonly anchor: DrawingAnchor;
  /** Pixels for one-cell / absolute anchors (default 480 × 288). */
  readonly size?: { readonly width: number; readonly height: number };
  readonly title?: string;
  /** Category labels. Treemap / sunburst: several columns, outermost level first (e.g. "Data!$A$2:$C$20"). */
  readonly categories?: string;
  readonly values: string;
  /** Series name: text or a cell reference. */
  readonly name?: string;
  /** "#RRGGBB" series colour. */
  readonly color?: string;
  /** Waterfall: 0-based points drawn as totals (bars from zero). */
  readonly subtotals?: readonly number[];
  /** Histogram / pareto: number of bins (default automatic). */
  readonly bins?: number;
  readonly dataLabels?: boolean;
  readonly legend?: 'top' | 'bottom' | 'left' | 'right' | false;
}

const CX_NS = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const CHARTEX_CT = 'application/vnd.ms-office.chartex+xml';
const CHARTEX_REL = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
const LAYOUT: Record<ChartExType, string> = {
  waterfall: 'waterfall', treemap: 'treemap', sunburst: 'sunburst', funnel: 'funnel', histogram: 'clusteredColumn', pareto: 'clusteredColumn', boxWhisker: 'boxWhisker',
};
const TYPE_OF_LAYOUT: Record<string, ChartExType> = { waterfall: 'waterfall', treemap: 'treemap', sunburst: 'sunburst', funnel: 'funnel', clusteredColumn: 'histogram', boxWhisker: 'boxWhisker' };
const LEGEND_POS = { top: 't', bottom: 'b', left: 'l', right: 'r' } as const;
const CS_NS = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';

/** Chart style part (Excel requires one per chartEx): every entry of CT_ChartStyle, minimal. */
function styleXml(): string {
  const entries = ['axisTitle', 'categoryAxis', 'chartArea', 'dataLabel', 'dataPoint', 'dataPoint3D', 'dataPointLine', 'dataPointMarker', 'dataPointWireframe', 'dataTable', 'downBar', 'dropLine', 'errorBar', 'floor', 'gridlineMajor', 'gridlineMinor', 'hiLoLine', 'leaderLine', 'legend', 'plotArea', 'plotArea3D', 'seriesAxis', 'seriesLine', 'title', 'trendline', 'trendlineLabel', 'upBar', 'valueAxis', 'wall'];
  const grey = '<a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr>';
  const body = entries.map((n) => {
    const point = n.startsWith('dataPoint');
    const extra =
      n === 'chartArea' ? '<cs:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="25000"/><a:lumOff val="75000"/></a:schemeClr></a:solidFill></a:ln></cs:spPr><cs:defRPr sz="1330"/>'
      : n === 'gridlineMajor' ? '<cs:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill></a:ln></cs:spPr>'
      : point ? '<cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></cs:spPr>'
      : n === 'title' ? '<cs:defRPr sz="1862"/>'
      : '<cs:defRPr sz="1197"/>';
    return `<cs:${n}><cs:lnRef idx="0"/><cs:fillRef idx="0">${point ? '<cs:styleClr val="auto"/>' : ''}</cs:fillRef><cs:effectRef idx="0"/><cs:fontRef idx="minor">${grey}</cs:fontRef>${extra}</cs:${n}>`;
  });
  return `${XML_DECLARATION}<cs:chartStyle xmlns:cs="${CS_NS}" xmlns:a="${A_NS}" id="395">${body.join('')}</cs:chartStyle>`;
}

const COLORS_XML =
  `<cs:colorStyle xmlns:cs="${CS_NS}" xmlns:a="${A_NS}" meth="cycle" id="10">` +
  [1, 2, 3, 4, 5, 6].map((i) => `<a:schemeClr val="accent${i}"/>`).join('') +
  '<cs:variation/><cs:variation><a:lumMod val="60000"/></cs:variation><cs:variation><a:lumMod val="80000"/><a:lumOff val="20000"/></cs:variation></cs:colorStyle>';

/** Cell values of a range reference ("Sheet!$A$1:$B$9"), row-major, plus its column count. */
function cells(sheet: Worksheet, ref: string): { rows: unknown[][]; cols: number } {
  const bang = ref.lastIndexOf('!');
  const name = bang < 0 ? sheet.name : ref.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
  const ws = sheet.workbook.getWorksheet(name);
  const r = parseRange(ref.slice(bang + 1));
  const rows: unknown[][] = [];
  if (!ws) return { rows, cols: r.right - r.left + 1 };
  for (let row = r.top; row <= r.bottom && rows.length < 100_000; row++) {
    const line: unknown[] = [];
    for (let col = r.left; col <= r.right; col++) {
      let v: unknown = ws.getValueAt(row, col);
      if (v && typeof v === 'object' && 'formula' in v) v = (v as { result?: unknown }).result;
      line.push(v);
    }
    rows.push(line);
  }
  return { rows, cols: r.right - r.left + 1 };
}

/**
 * chartEx parts reference data through hidden workbook names (`_xlchart.v1.N`), as Excel does.
 * An existing name for the same range is reused, so writing twice does not add names.
 */
function chartName(sheet: Worksheet, ref: string): string {
  const wb = sheet.workbook;
  const target = ref.includes('!') ? ref : `${sheet.name.includes(' ') ? `'${sheet.name}'` : sheet.name}!${ref}`;
  const hit = wb.definedNames.find((d) => d.name.startsWith('_xlchart.') && d.ref === target && !d.scope);
  if (hit) return hit.name;
  let n = 0;
  while (wb.getDefinedName(`_xlchart.v1.${n}`)) n++;
  return wb.addDefinedName(`_xlchart.v1.${n}`, target, { hidden: true }).name;
}

function dataXml(sheet: Worksheet, o: ChartExOptions): string {
  let x = '<cx:data id="0">';
  if (o.categories) {
    const { rows, cols } = cells(sheet, o.categories);
    // chartEx lists hierarchy levels leaf first.
    let lvls = '';
    for (let c = cols - 1; c >= 0; c--) {
      const pts = rows.map((r, i) => (r[c] === null || r[c] === undefined ? '' : `<cx:pt idx="${i}">${escapeText(valueToText(r[c] as never))}</cx:pt>`)).join('');
      lvls += `<cx:lvl ptCount="${rows.length}">${pts}</cx:lvl>`;
    }
    x += `<cx:strDim type="cat"><cx:f dir="col">${chartName(sheet, o.categories)}</cx:f>${lvls}</cx:strDim>`;
  }
  const { rows } = cells(sheet, o.values);
  const pts = rows.map((r, i) => (typeof r[0] === 'number' ? `<cx:pt idx="${i}">${r[0]}</cx:pt>` : '')).join('');
  x += `<cx:numDim type="${o.type === 'treemap' || o.type === 'sunburst' ? 'size' : 'val'}"><cx:f>${chartName(sheet, o.values)}</cx:f><cx:lvl ptCount="${rows.length}" formatCode="General">${pts}</cx:lvl></cx:numDim>`;
  return `${x}</cx:data>`;
}

function chartExXml(sheet: Worksheet, o: ChartExOptions): string {
  const tx = (text: string): string =>
    /^('[^']+'|[A-Za-z_][\w.]*)!\$?[A-Z]{1,3}\$?\d+$/.test(text)
      ? `<cx:tx><cx:txData><cx:f>${chartName(sheet, text)}</cx:f><cx:v>${escapeText(valueToText((cells(sheet, text).rows[0]?.[0] ?? '') as never))}</cx:v></cx:txData></cx:tx>`
      : `<cx:tx><cx:txData><cx:v>${escapeText(text)}</cx:v></cx:txData></cx:tx>`;
  const fill = o.color ? `<cx:spPr><a:solidFill><a:srgbClr val="${toArgb(o.color).slice(2)}"/></a:solidFill></cx:spPr>` : '';
  const labels = o.dataLabels ? `<cx:dataLabels pos="${o.type === 'treemap' || o.type === 'sunburst' ? 'ctr' : 'outEnd'}"><cx:visibility seriesName="0" categoryName="${o.type === 'treemap' || o.type === 'sunburst' ? 1 : 0}" value="1"/></cx:dataLabels>` : '';
  let layoutPr = '';
  if (o.type === 'waterfall') layoutPr = `<cx:layoutPr>${o.subtotals?.length ? `<cx:subtotals>${o.subtotals.map((i) => `<cx:idx val="${i}"/>`).join('')}</cx:subtotals>` : ''}</cx:layoutPr>`;
  else if (o.type === 'histogram' || o.type === 'pareto') layoutPr = `<cx:layoutPr><cx:binning intervalClosed="r">${o.bins ? `<cx:binCount val="${o.bins}"/>` : ''}</cx:binning></cx:layoutPr>`;
  else if (o.type === 'boxWhisker') layoutPr = '<cx:layoutPr><cx:visibility meanLine="0" meanMarker="1" nonoutliers="0" outliers="1"/><cx:statistics quartileMethod="exclusive"/></cx:layoutPr>';
  else if (o.type === 'treemap') layoutPr = '<cx:layoutPr><cx:parentLabelLayout val="overlapping"/></cx:layoutPr>';
  let series = `<cx:series layoutId="${LAYOUT[o.type]}" uniqueId="{00000000-0001-0000-0000-000000000000}">${o.name ? tx(o.name) : ''}${fill}${labels}<cx:dataId val="0"/>${layoutPr}</cx:series>`;
  if (o.type === 'pareto') series += '<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="{00000000-0002-0000-0000-000000000000}"><cx:axisId val="2"/></cx:series>';
  const noAxes = o.type === 'treemap' || o.type === 'sunburst';
  const axes = noAxes
    ? ''
    : o.type === 'funnel'
      ? '<cx:axis id="0"><cx:catScaling gapWidth="0.06"/><cx:tickLabels/></cx:axis>'
      : `<cx:axis id="0"><cx:catScaling gapWidth="${o.type === 'histogram' || o.type === 'pareto' ? 0 : 0.5}"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>` +
        (o.type === 'pareto' ? '<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>' : '');
  const title = o.title ? `<cx:title pos="t" align="ctr" overlay="0">${tx(o.title)}</cx:title>` : '';
  const legend = o.legend ? `<cx:legend pos="${LEGEND_POS[o.legend]}" align="ctr" overlay="0"/>` : '';
  return (
    `${XML_DECLARATION}<cx:chartSpace xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:cx="${CX_NS}"><cx:chartData>${dataXml(sheet, o)}</cx:chartData>` +
    `<cx:chart>${title}<cx:plotArea><cx:plotAreaRegion>${series}</cx:plotAreaRegion>${axes}</cx:plotArea>${legend}</cx:chart></cx:chartSpace>`
  );
}

function chartExObject(sheet: Worksheet, o: ChartExOptions): DrawingObject {
  const size = o.size ?? { width: 480, height: 288 };
  return {
    anchor: o.anchor,
    size,
    payload: { kind: 'chartex', chart: o } as { kind: string },
    render(ctx): string {
      const part = ctx.parts.allocate('xl/charts/chartEx', '.xml');
      ctx.parts.add(part, utf8Encode(chartExXml(sheet, o)));
      ctx.contentTypes.addOverride(part, CHARTEX_CT);
      const n = part.slice('xl/charts/chartEx'.length, -4);
      ctx.parts.add(`xl/charts/style${n}.xml`, utf8Encode(styleXml()));
      ctx.parts.add(`xl/charts/colors${n}.xml`, utf8Encode(XML_DECLARATION + COLORS_XML));
      ctx.contentTypes.addOverride(`xl/charts/style${n}.xml`, 'application/vnd.ms-office.chartstyle+xml');
      ctx.contentTypes.addOverride(`xl/charts/colors${n}.xml`, 'application/vnd.ms-office.chartcolorstyle+xml');
      ctx.parts.add(
        relsPathFor(part),
        utf8Encode(
          `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
            `<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style${n}.xml"/>` +
            `<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors${n}.xml"/></Relationships>`,
        ),
      );
      const rid = ctx.addRel(CHARTEX_REL, `../charts/${part.slice('xl/charts/'.length)}`);
      const name = escapeAttr(o.title ?? `Chart ${ctx.shapeId - 1}`);
      // Funnel needs the 2015/10 chartEx revision (Excel 2019+); the rest the 2015/9 one (Excel 2016+).
      const req = o.type === 'funnel' ? 'xmlns:cx2="http://schemas.microsoft.com/office/drawing/2015/10/21/chartex" Requires="cx2"' : 'xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1"';
      return (
        `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice ${req}>` +
        `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${ctx.shapeId}" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
        '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
        `<a:graphic><a:graphicData uri="${CX_NS}"><cx:chart xmlns:cx="${CX_NS}" xmlns:r="${R_NS}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>` +
        `<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${ctx.shapeId}" name="${name}"/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr>` +
        `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${size.width * 9525}" cy="${size.height * 9525}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr>` +
        '<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>This chart isn\'t available in your version of Excel.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>'
      );
    },
  };
}

/** Add a waterfall, treemap, sunburst, funnel, histogram, pareto or box & whisker chart. */
export function addChartEx(sheet: Worksheet, options: ChartExOptions): ChartExOptions {
  if (!(options.type in LAYOUT)) throw new InvalidValueError(`Unknown chart type "${options.type}"`);
  parseRange(options.values.slice(options.values.lastIndexOf('!') + 1));
  if (options.categories) parseRange(options.categories.slice(options.categories.lastIndexOf('!') + 1));
  checkAnchor(options.anchor);
  addDrawingObject(sheet, chartExObject(sheet, options));
  return options;
}

export function getChartExs(sheet: Worksheet): readonly ChartExOptions[] {
  const out: ChartExOptions[] = [];
  for (const o of drawingObjects(sheet)) if (o.payload.kind === 'chartex') out.push((o.payload as unknown as { chart: ChartExOptions }).chart);
  return out;
}

const colName = (col: number): string => {
  let s = '';
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};

/** Charts read from a file whose references are still `_xlchart.*` names (resolved in readPackage). */
const unresolved = new WeakMap<object, Record<string, unknown>[]>();

/** Reader feature: chartEx charts (type, title, data references). */
export const chartExReader: ReaderFeature = {
  key: 'chartex',
  elements: ['drawing'],
  readSheet(ctx): void {
    const id = ctx.xml.attrs['r:id'] ?? ctx.xml.attrs['id'];
    const rel = id !== undefined ? ctx.rels.get(id) : undefined;
    if (!rel || rel.external) return;
    const drawingPath = rel.target;
    ctx.defer(async () => {
      const limits = { maxXmlDepth: 128, maxAttributes: 200, maxTextLength: 1 << 24 };
      const targets = new Map<string, string>();
      try {
        const rt = new XmlTokenizer(await ctx.readPart(relsPathFor(drawingPath)), limits);
        for (let k = rt.next(); k !== END; k = rt.next()) {
          const a = rt.attrs;
          if (k === OPEN && rt.name === 'Relationship' && a['Id'] && a['Target'] && a['Type'] === CHARTEX_REL) targets.set(a['Id'], resolveTarget(drawingPath, a['Target']));
        }
      } catch {
        return;
      }
      if (!targets.size) return;
      const dt = new XmlTokenizer(await ctx.readPart(drawingPath), limits);
      const found: { anchor: DrawingAnchor; rid: string }[] = [];
      let from: string | undefined;
      let to: string | undefined;
      let mark: 'from' | 'to' | undefined;
      let col = 0;
      for (let k = dt.next(); k !== END; k = dt.next()) {
        if (k === CLOSE) {
          if (dt.name === 'from' || dt.name === 'to') mark = undefined;
          continue;
        }
        if (k !== OPEN) continue;
        const n = dt.name;
        if (n === 'twoCellAnchor' || n === 'oneCellAnchor' || n === 'absoluteAnchor') from = to = undefined;
        else if (n === 'from' || n === 'to') mark = n;
        else if (mark && n === 'col') col = Number(dt.readText());
        else if (mark && n === 'row') {
          const ref = `${colName(col)}${Number(dt.readText()) + 1}`;
          if (mark === 'from') from = ref;
          else to = ref;
        } else if (n === 'chart' && targets.has(dt.attrs['r:id'] ?? dt.attrs['id'] ?? '')) {
          found.push({ anchor: from && to ? { from, to } : (from ?? 'A1'), rid: (dt.attrs['r:id'] ?? dt.attrs['id']) as string });
        }
      }
      for (const { anchor, rid } of found) {
        const t = new XmlTokenizer(await ctx.readPart(targets.get(rid) as string), limits);
        const o: Record<string, unknown> = { anchor };
        let dim = '';
        let inTitle = false;
        let inSeries = false;
        const subtotals: number[] = [];
        for (let k = t.next(); k !== END; k = t.next()) {
          const n = t.name;
          if (k === CLOSE) {
            if (n === 'title') inTitle = false;
            else if (n === 'series') inSeries = false;
            else if (n === 'strDim' || n === 'numDim') dim = '';
            continue;
          }
          if (k !== OPEN) continue;
          const a = t.attrs;
          if (n === 'strDim' || n === 'numDim') dim = t.selfClosing ? '' : n;
          else if (n === 'title' && !t.selfClosing) inTitle = true;
          else if (n === 'series' && a['layoutId'] !== 'paretoLine') {
            inSeries = !t.selfClosing;
            const type = TYPE_OF_LAYOUT[a['layoutId'] ?? ''];
            if (type && !o['type']) o['type'] = type;
          } else if (n === 'series' && a['layoutId'] === 'paretoLine') o['type'] = 'pareto';
          else if (n === 'f' && !t.selfClosing) {
            const f = t.readText();
            if (dim === 'strDim') o['categories'] = f;
            else if (dim === 'numDim') o['values'] = f;
            else if (inTitle) o['title'] = f;
            else if (inSeries) o['name'] = f;
          } else if (n === 'v' && !t.selfClosing) {
            const v = t.readText();
            if (inTitle && o['title'] === undefined && v) o['title'] = v;
            else if (inSeries && o['name'] === undefined && v) o['name'] = v;
          } else if (n === 'idx' && inSeries) subtotals.push(Number(a['val']));
          else if (n === 'binCount') o['bins'] = Number(a['val']);
          else if (n === 'dataLabels') o['dataLabels'] = true;
          else if (n === 'srgbClr' && inSeries && a['val']) o['color'] = `#${a['val'].toUpperCase()}`;
          else if (n === 'legend') o['legend'] = ({ t: 'top', b: 'bottom', l: 'left', r: 'right' } as Record<string, string>)[a['pos'] ?? 'b'] ?? 'bottom';
        }
        if (subtotals.length) o['subtotals'] = subtotals;
        if (!o['type'] || !o['values']) continue;
        let pending = unresolved.get(ctx.sheet.workbook);
        if (!pending) unresolved.set(ctx.sheet.workbook, (pending = []));
        pending.push(o);
        addDrawingObject(ctx.sheet, chartExObject(ctx.sheet, o as unknown as ChartExOptions));
      }
    });
  },
  readPackage(ctx): Promise<void> {
    for (const o of unresolved.get(ctx.workbook) ?? []) {
      for (const k of ['categories', 'values', 'name', 'title']) {
        const v = o[k];
        if (typeof v === 'string' && v.startsWith('_xlchart.')) {
          const ref = ctx.workbook.getDefinedName(v)?.ref;
          if (ref) o[k] = ref;
        }
      }
    }
    unresolved.delete(ctx.workbook);
    return Promise.resolve();
  },
};
