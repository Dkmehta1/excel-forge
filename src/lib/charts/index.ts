/**
 * Charts (`excel-forge/charts`): column, bar, line, area, pie, doughnut, scatter, radar, bubble and stock
 * charts, combo charts (per-series type) and a secondary value axis, with
 * title, legend, axis titles/number formats/min-max, stacking, data labels, series colors and
 * smooth lines. Series reference worksheet ranges; cached values are written from the workbook so
 * viewers that do not recalculate still show the chart.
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
import { END, OPEN, XmlTokenizer } from '../xml/tokenizer';
import { XML_DECLARATION } from '../xml/writer';
import { A_NS, addDrawingObject, checkAnchor, drawingObjects } from '../drawings/index';
import type { DrawingAnchor, DrawingObject } from '../drawings/index';

export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'radar' | 'bubble' | 'stock';

export interface ChartSeries {
  /** Series name: literal text, or a cell reference like "Data!$B$1". */
  readonly name?: string;
  /** Category labels (x values for scatter / bubble), e.g. "Data!$A$2:$A$13". */
  readonly categories?: string;
  /** Values, e.g. "Data!$B$2:$B$13". */
  readonly values: string;
  /** Bubble sizes (bubble charts), e.g. "Data!$D$2:$D$13". */
  readonly sizes?: string;
  /** "#RRGGBB" fill / line colour. */
  readonly color?: string;
  /** Draw this series as another type (combo chart), e.g. a line over columns. */
  readonly type?: ChartType;
  /** Plot this series against the secondary (right-hand) value axis. */
  readonly secondaryAxis?: boolean;
}

export interface ChartAxis {
  readonly title?: string;
  readonly numFmt?: string;
  readonly min?: number;
  readonly max?: number;
  readonly gridlines?: boolean;
}

export interface ChartOptions {
  readonly type: ChartType;
  /** Stock charts: series in order High, Low, Close — or Open, High, Low, Close (adds up/down bars). */
  readonly series: readonly ChartSeries[];
  /** Cell anchor ("H2"), two-cell range ({ from, to }) or absolute position. */
  readonly anchor: DrawingAnchor;
  /** Size in pixels for one-cell / absolute anchors (default 480 × 288). */
  readonly size?: { readonly width: number; readonly height: number };
  readonly title?: string;
  /** Legend position, or false to hide. Default bottom. */
  readonly legend?: 'right' | 'left' | 'top' | 'bottom' | 'topRight' | false;
  readonly stacked?: boolean | 'percent';
  readonly dataLabels?: boolean;
  readonly smooth?: boolean;
  /** Doughnut hole size in percent (default 50). */
  readonly holeSize?: number;
  /** Radar: lines with markers (default) or filled areas. */
  readonly radarStyle?: 'marker' | 'filled';
  /** Bubble size scale in percent (default 100). */
  readonly bubbleScale?: number;
  readonly xAxis?: ChartAxis;
  readonly yAxis?: ChartAxis;
  /** Secondary value axis (used by series with `secondaryAxis: true`). */
  readonly y2Axis?: ChartAxis;
  /** Chart style 1–48 (default 2). */
  readonly style?: number;
}
const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const CHART_CT = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const PALETTE = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '264478', '9E480E'];
const LEGEND: Record<string, string> = { right: 'r', left: 'l', top: 't', bottom: 'b', topRight: 'tr' };

/** Resolve "Sheet!$A$1:$A$9" against the workbook and return the cell values (cache). */
function cache(sheet: Worksheet, ref: string): { values: unknown[]; numeric: boolean } {
  const bang = ref.lastIndexOf('!');
  const sheetName = bang < 0 ? sheet.name : ref.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
  const ws = sheet.workbook.getWorksheet(sheetName);
  if (!ws) return { values: [], numeric: false };
  const r = parseRange(ref.slice(bang + 1));
  const values: unknown[] = [];
  for (let row = r.top; row <= r.bottom; row++) {
    for (let col = r.left; col <= r.right; col++) {
      let v: unknown = ws.getValueAt(row, col);
      if (v && typeof v === 'object' && 'formula' in (v as object)) v = (v as { result?: unknown }).result;
      if (v instanceof Date) v = (v.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000;
      values.push(v);
      if (values.length > 100_000) return { values, numeric: false };
    }
  }
  return { values, numeric: values.every((v) => v === null || v === undefined || typeof v === 'number') };
}

function numRef(sheet: Worksheet, f: string, fmt = 'General'): string {
  const { values } = cache(sheet, f);
  const pts = values.map((v, i) => (typeof v === 'number' ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : '')).join('');
  return `<c:numRef><c:f>${escapeText(f)}</c:f><c:numCache><c:formatCode>${escapeText(fmt)}</c:formatCode><c:ptCount val="${values.length}"/>${pts}</c:numCache></c:numRef>`;
}

function strRef(sheet: Worksheet, f: string): string {
  const { values } = cache(sheet, f);
  const pts = values.map((v, i) => (v === null || v === undefined ? '' : `<c:pt idx="${i}"><c:v>${escapeText(valueToText(v as never))}</c:v></c:pt>`)).join('');
  return `<c:strRef><c:f>${escapeText(f)}</c:f><c:strCache><c:ptCount val="${values.length}"/>${pts}</c:strCache></c:strRef>`;
}

function categories(sheet: Worksheet, f: string): string {
  return cache(sheet, f).numeric ? numRef(sheet, f) : strRef(sheet, f);
}

function seriesName(sheet: Worksheet, name: string | undefined): string {
  if (!name) return '';
  return /^('[^']+'|[A-Za-z_][\w.]*)!\$?[A-Z]{1,3}\$?\d+$/.test(name) ? `<c:tx>${strRef(sheet, name)}</c:tx>` : `<c:tx><c:v>${escapeText(name)}</c:v></c:tx>`;
}

function richText(text: string, size = 1400, bold = true): string {
  return `<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="${bold ? 1 : 0}"/></a:pPr><a:r><a:rPr lang="en-US" sz="${size}" b="${bold ? 1 : 0}"/><a:t>${escapeText(text)}</a:t></a:r></a:p></c:rich></c:tx>`;
}

function titleXml(text: string | undefined, size?: number): string {
  return text ? `<c:title>${richText(text, size)}<c:overlay val="0"/></c:title>` : '';
}

const dLbls = (pie: boolean): string =>
  `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${pie ? 0 : 1}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="${pie ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>`;

function axisXml(
  kind: 'cat' | 'val',
  id: number,
  cross: number,
  pos: string,
  axis: ChartAxis | undefined,
  opts: { gridlines?: boolean; between?: string; deleted?: boolean; crosses?: 'max' | 'autoZero' },
): string {
  const scaling = `<c:scaling><c:orientation val="minMax"/>${axis?.max !== undefined ? `<c:max val="${axis.max}"/>` : ''}${axis?.min !== undefined ? `<c:min val="${axis.min}"/>` : ''}</c:scaling>`;
  const grid = (axis?.gridlines ?? opts.gridlines) ? '<c:majorGridlines/>' : '';
  const t = axis?.title ? `<c:title>${richText(axis.title, 1000, false)}<c:overlay val="0"/></c:title>` : '';
  const fmt = `<c:numFmt formatCode="${escapeAttr(axis?.numFmt ?? 'General')}" sourceLinked="${axis?.numFmt ? 0 : 1}"/>`;
  const common = `<c:axId val="${id}"/>${scaling}<c:delete val="${opts.deleted ? 1 : 0}"/><c:axPos val="${pos}"/>${grid}${t}${fmt}<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="${opts.crosses ?? 'autoZero'}"/>`;
  return kind === 'cat'
    ? `<c:catAx>${common}<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`
    : `<c:valAx>${common}<c:crossBetween val="${opts.between ?? 'between'}"/></c:valAx>`;
}

const XY = new Set<ChartType>(['scatter', 'bubble']);
const NO_AXES = new Set<ChartType>(['pie', 'doughnut']);
const AX1 = [500000001, 500000002] as const;
const AX2 = [500000003, 500000004] as const;
const noLine = '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>';

function seriesXml(sheet: Worksheet, o: ChartOptions, type: ChartType, s: ChartSeries, i: number): string {
  const color = s.color ? toArgb(s.color).slice(2) : (PALETTE[i % PALETTE.length] as string);
  const head = `<c:idx val="${i}"/><c:order val="${i}"/>${seriesName(sheet, s.name)}`;
  const fill = `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>`;
  const line = `<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:round/></a:ln></c:spPr>`;
  const marker = (size: number): string => `<c:marker><c:symbol val="circle"/><c:size val="${size}"/></c:marker>`;
  const cat = s.categories ? `<c:cat>${categories(sheet, s.categories)}</c:cat>` : '';
  const fmt = s.secondaryAxis ? o.y2Axis?.numFmt : o.yAxis?.numFmt;
  const val = `<c:val>${numRef(sheet, s.values, fmt)}</c:val>`;
  const xy = `${s.categories ? `<c:xVal>${numRef(sheet, s.categories)}</c:xVal>` : ''}<c:yVal>${numRef(sheet, s.values)}</c:yVal>`;
  switch (type) {
    case 'column': case 'bar':
      return `<c:ser>${head}${fill}<c:invertIfNegative val="0"/>${cat}${val}</c:ser>`;
    case 'line':
      return `<c:ser>${head}${line}${marker(5)}${cat}${val}<c:smooth val="${o.smooth ? 1 : 0}"/></c:ser>`;
    case 'area':
      return `<c:ser>${head}${fill}${cat}${val}</c:ser>`;
    case 'pie': case 'doughnut':
      return `<c:ser>${head}${cat}${val}</c:ser>`;
    case 'radar':
      return `<c:ser>${head}${o.radarStyle === 'filled' ? fill : `${line}${marker(5)}`}${cat}${val}</c:ser>`;
    case 'scatter':
      return `<c:ser>${head}${line}${marker(6)}${xy}<c:smooth val="${o.smooth ? 1 : 0}"/></c:ser>`;
    case 'bubble':
      return `<c:ser>${head}${fill}<c:invertIfNegative val="0"/>${xy}<c:bubbleSize>${s.sizes ? numRef(sheet, s.sizes) : numRef(sheet, s.values)}</c:bubbleSize><c:bubble3D val="0"/></c:ser>`;
    case 'stock':
      return `<c:ser>${head}${noLine}<c:marker><c:symbol val="none"/></c:marker>${cat}${val}<c:smooth val="0"/></c:ser>`;
  }
}

/** One chart group (`<c:barChart>`, `<c:lineChart>`…) holding the series of one type on one axis pair. */
function groupXml(sheet: Worksheet, o: ChartOptions, type: ChartType, list: readonly { s: ChartSeries; i: number }[], axes: readonly number[]): string {
  const series = list.map(({ s, i }) => seriesXml(sheet, o, type, s, i)).join('');
  const labels = o.dataLabels ? dLbls(type === 'pie' || type === 'doughnut') : '';
  const ax = axes.map((a) => `<c:axId val="${a}"/>`).join('');
  const grouping = o.stacked === 'percent' ? 'percentStacked' : o.stacked ? 'stacked' : type === 'line' || type === 'area' ? 'standard' : 'clustered';
  switch (type) {
    case 'column': case 'bar':
      return `<c:barChart><c:barDir val="${type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}${labels}<c:gapWidth val="${o.stacked ? 60 : 150}"/>${o.stacked ? '<c:overlap val="100"/>' : ''}${ax}</c:barChart>`;
    case 'line':
      return `<c:lineChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}${labels}<c:marker val="1"/>${ax}</c:lineChart>`;
    case 'area':
      return `<c:areaChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}${labels}${ax}</c:areaChart>`;
    case 'pie':
      return `<c:pieChart><c:varyColors val="1"/>${series}${labels}<c:firstSliceAng val="0"/></c:pieChart>`;
    case 'doughnut':
      return `<c:doughnutChart><c:varyColors val="1"/>${series}${labels}<c:firstSliceAng val="0"/><c:holeSize val="${Math.min(90, Math.max(10, o.holeSize ?? 50))}"/></c:doughnutChart>`;
    case 'radar':
      return `<c:radarChart><c:radarStyle val="${o.radarStyle === 'filled' ? 'filled' : 'marker'}"/><c:varyColors val="0"/>${series}${labels}${ax}</c:radarChart>`;
    case 'scatter':
      return `<c:scatterChart><c:scatterStyle val="${o.smooth ? 'smoothMarker' : 'lineMarker'}"/><c:varyColors val="0"/>${series}${labels}${ax}</c:scatterChart>`;
    case 'bubble':
      return `<c:bubbleChart><c:varyColors val="0"/>${series}${labels}<c:bubbleScale val="${o.bubbleScale ?? 100}"/><c:showNegBubbles val="0"/>${ax}</c:bubbleChart>`;
    case 'stock': {
      const bars = list.length >= 4
        ? '<c:upDownBars><c:gapWidth val="150"/><c:upBars><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></c:spPr></c:upBars><c:downBars><c:spPr><a:solidFill><a:srgbClr val="404040"/></a:solidFill></c:spPr></c:downBars></c:upDownBars>'
        : '';
      return `<c:stockChart>${series}${labels}<c:hiLowLines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:ln></c:spPr></c:hiLowLines>${bars}${ax}</c:stockChart>`;
    }
  }
}

function axesXml(o: ChartOptions, type: ChartType, ids: readonly number[], secondary: boolean): string {
  const [x, y] = ids as [number, number];
  if (secondary) {
    return XY.has(type)
      ? axisXml('val', x, y, 'b', undefined, { deleted: true, between: 'midCat' }) + axisXml('val', y, x, 'r', o.y2Axis, { crosses: 'max', between: 'midCat' })
      : axisXml('cat', x, y, 'b', undefined, { deleted: true }) + axisXml('val', y, x, 'r', o.y2Axis, { crosses: 'max' });
  }
  if (XY.has(type)) return axisXml('val', x, y, 'b', o.xAxis, { between: 'midCat' }) + axisXml('val', y, x, 'l', o.yAxis, { gridlines: true, between: 'midCat' });
  const bar = type === 'bar';
  return axisXml('cat', x, y, bar ? 'l' : 'b', o.xAxis, {}) + axisXml('val', y, x, bar ? 'b' : 'l', o.yAxis, { gridlines: true });
}

export function chartXml(sheet: Worksheet, o: ChartOptions): string {
  // Group series by (type, axis). Stock charts keep all series together in their own group.
  const groups = new Map<string, { type: ChartType; secondary: boolean; list: { s: ChartSeries; i: number }[] }>();
  o.series.forEach((s, i) => {
    const type = o.type === 'stock' ? 'stock' : (s.type ?? o.type);
    const secondary = !!s.secondaryAxis && !NO_AXES.has(type);
    const key = `${type}|${secondary}`;
    let g = groups.get(key);
    if (!g) groups.set(key, (g = { type, secondary, list: [] }));
    g.list.push({ s, i });
  });
  const all = [...groups.values()].sort((a, b) => Number(a.secondary) - Number(b.secondary));
  let plot = all.map((g) => groupXml(sheet, o, g.type, g.list, NO_AXES.has(g.type) ? [] : g.secondary ? AX2 : AX1)).join('');
  const primary = all.find((g) => !g.secondary && !NO_AXES.has(g.type));
  const secondary = all.find((g) => g.secondary);
  if (primary) plot += axesXml(o, primary.type, AX1, false);
  if (secondary) plot += axesXml(o, secondary.type, AX2, true);
  const legend = o.legend === false ? '' : `<c:legend><c:legendPos val="${LEGEND[o.legend ?? 'bottom']}"/><c:overlay val="0"/></c:legend>`;
  return (
    `${XML_DECLARATION}<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}"><c:roundedCorners val="0"/><c:style val="${o.style ?? 2}"/>` +
    `<c:chart>${titleXml(o.title)}<c:autoTitleDeleted val="${o.title ? 0 : 1}"/><c:plotArea><c:layout/>${plot}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    '<c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>'
  );
}
function chartObject(sheet: Worksheet, options: ChartOptions): DrawingObject {
  return {
    anchor: options.anchor,
    size: options.size ?? { width: 480, height: 288 },
    payload: { kind: 'chart', chart: options } as { kind: string },
    render(ctx): string {
      const part = ctx.parts.allocate('xl/charts/chart', '.xml');
      ctx.parts.add(part, utf8Encode(chartXml(sheet, options)));
      ctx.contentTypes.addOverride(part, CHART_CT);
      const rid = ctx.addRel(`${R_NS}/chart`, `../charts/${part.slice('xl/charts/'.length)}`);
      return (
        `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${ctx.shapeId}" name="${escapeAttr(options.title ?? `Chart ${ctx.shapeId - 1}`)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
        '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
        `<a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" xmlns:r="${R_NS}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>`
      );
    },
  };
}

/** Add a chart to a worksheet. */
export function addChart(sheet: Worksheet, options: ChartOptions): ChartOptions {
  if (options.series.length === 0) throw new InvalidValueError('A chart needs at least one series');
  for (const s of options.series) {
    const bang = s.values.lastIndexOf('!');
    parseRange(s.values.slice(bang + 1));
    if (s.categories) parseRange(s.categories.slice(s.categories.lastIndexOf('!') + 1));
    if (s.sizes) parseRange(s.sizes.slice(s.sizes.lastIndexOf('!') + 1));
  }
  if (options.type === 'stock' && (options.series.length < 3 || options.series.length > 4)) throw new InvalidValueError('A stock chart needs 3 series (high, low, close) or 4 (open, high, low, close)');
  checkAnchor(options.anchor);
  addDrawingObject(sheet, chartObject(sheet, options));
  return options;
}

export function getCharts(sheet: Worksheet): readonly ChartOptions[] {
  const out: ChartOptions[] = [];
  for (const o of drawingObjects(sheet)) if (o.payload.kind === 'chart') out.push((o.payload as unknown as { chart: ChartOptions }).chart);
  return out;
}

const TYPE_BY_ELEMENT: Record<string, ChartType> = {
  barChart: 'column', bar3DChart: 'column', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area',
  pieChart: 'pie', pie3DChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', radarChart: 'radar', bubbleChart: 'bubble', stockChart: 'stock',
};

/** Reader feature: chart type, title and series references (`readXlsx(bytes, { features: [chartsReader] })`). */
export const chartsReader: ReaderFeature = {
  key: 'charts',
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
        for (let t = rt.next(); t !== END; t = rt.next()) {
          const a = rt.attrs;
          if (t === OPEN && rt.name === 'Relationship' && a['Id'] && a['Target'] && (a['Type'] ?? '').endsWith('/chart')) targets.set(a['Id'], resolveTarget(drawingPath, a['Target']));
        }
      } catch {
        return;
      }
      const dt = new XmlTokenizer(await ctx.readPart(drawingPath), limits);
      const anchors: { anchor: DrawingAnchor; rid: string }[] = [];
      let from: string | undefined;
      let to: string | undefined;
      let mark: 'from' | 'to' | undefined;
      let col = 0;
      for (let t = dt.next(); t !== END; t = dt.next()) {
        if (t !== OPEN) {
          if (dt.name === 'from' || dt.name === 'to') mark = undefined;
          continue;
        }
        if (dt.name === 'twoCellAnchor' || dt.name === 'oneCellAnchor' || dt.name === 'absoluteAnchor') from = to = undefined;
        else if (dt.name === 'from' || dt.name === 'to') mark = dt.name;
        else if (mark && dt.name === 'col') col = Number(dt.readText());
        else if (mark && dt.name === 'row') {
          const row = Number(dt.readText());
          let s = '';
          for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
          if (mark === 'from') from = `${s}${row + 1}`;
          else to = `${s}${row + 1}`;
        } else if (dt.name === 'chart' && (dt.attrs['r:id'] ?? dt.attrs['id'])) {
          anchors.push({ anchor: from && to ? { from, to } : from ?? 'A1', rid: (dt.attrs['r:id'] ?? dt.attrs['id']) as string });
        }
      }
      for (const { anchor, rid } of anchors) {
        const path = targets.get(rid);
        if (!path) continue;
        const ct = new XmlTokenizer(await ctx.readPart(path), limits);
        let title = '';
        let inTitle = 0;
        type Ser = { name?: string; categories?: string; values: string; sizes?: string; group: number };
        const series: Ser[] = [];
        const groups: { type: ChartType; axis?: string }[] = [];
        let cur: Ser | undefined;
        let part: 'tx' | 'cat' | 'val' | 'size' | undefined;
        let grouping = '';
        let radarStyle = '';
        for (let t = ct.next(); t !== END; t = ct.next()) {
          const n = ct.name;
          if (t !== OPEN) {
            if (n === 'title') inTitle--;
            else if (n === 'ser' && cur) {
              series.push(cur);
              cur = undefined;
            } else if (n === 'tx' || n === 'cat' || n === 'val' || n === 'xVal' || n === 'yVal' || n === 'bubbleSize') part = undefined;
            continue;
          }
          const g = groups[groups.length - 1];
          if (TYPE_BY_ELEMENT[n]) groups.push({ type: TYPE_BY_ELEMENT[n] });
          else if (n === 'barDir' && g && ct.attrs['val'] === 'bar') g.type = 'bar';
          else if (n === 'grouping' && !grouping) grouping = ct.attrs['val'] ?? '';
          else if (n === 'radarStyle') radarStyle = ct.attrs['val'] ?? '';
          else if (n === 'axId' && g && !cur && g.axis === undefined) g.axis = ct.attrs['val'] ?? '';
          else if (n === 'title' && !cur && !ct.selfClosing) inTitle++;
          else if (n === 't' && inTitle > 0 && !ct.selfClosing) title += ct.readText();
          else if (n === 'ser') cur = { values: '', group: groups.length - 1 };
          else if (cur && (n === 'tx' || n === 'cat' || n === 'xVal')) part = n === 'xVal' ? 'cat' : n;
          else if (cur && (n === 'val' || n === 'yVal')) part = 'val';
          else if (cur && n === 'bubbleSize') part = 'size';
          else if (cur && n === 'f' && part && !ct.selfClosing) {
            const f = ct.readText();
            if (part === 'tx') cur.name = f;
            else if (part === 'cat') cur.categories = f;
            else if (part === 'size') cur.sizes = f;
            else cur.values = f;
          } else if (cur && n === 'v' && part === 'tx' && cur.name === undefined && !ct.selfClosing) cur.name = ct.readText();
        }
        const first = groups[0];
        if (!first) continue;
        const type = first.type;
        const stacked = grouping === 'stacked' ? true : grouping === 'percentStacked' ? 'percent' : undefined;
        const chart: ChartOptions = {
          type,
          anchor,
          series: series.filter((s) => s.values).map((s) => {
            const g = groups[s.group] ?? first;
            return {
              values: s.values,
              ...(s.name ? { name: s.name } : {}),
              ...(s.categories ? { categories: s.categories } : {}),
              ...(s.sizes && type === 'bubble' ? { sizes: s.sizes } : {}),
              ...(g.type !== type ? { type: g.type } : {}),
              ...(g.axis !== undefined && first.axis !== undefined && g.axis !== first.axis ? { secondaryAxis: true } : {}),
            };
          }),
          ...(title ? { title } : {}),
          ...(stacked !== undefined ? { stacked } : {}),
          ...(radarStyle === 'filled' ? { radarStyle: 'filled' as const } : {}),
        };
        if (chart.series.length) addDrawingObject(ctx.sheet, chartObject(ctx.sheet, chart));
      }
    });
  },
};
