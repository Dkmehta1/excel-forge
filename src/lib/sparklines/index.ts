/**
 * Sparklines (`excel-forge/sparklines`): tiny line, column and win/loss charts inside cells
 * (Excel 2010+ x14 extension). One group shares type and colours; each sparkline maps a data
 * range to a location cell.
 */
import { formatAddress, parseRange, quoteSheetName } from '../core/address';
import { InvalidValueError } from '../core/errors';
import type { FeatureHandler, ReaderFeature } from '../core/extensions';
import type { Worksheet } from '../core/worksheet';
import { toArgb } from '../styles/colors';
import { escapeText } from '../xml/escape';
import { forEachChild } from '../xml/tokenizer';
import { parseBool } from '../xml/values';

export interface SparklineGroupOptions {
  readonly type?: 'line' | 'column' | 'winLoss';
  /**
   * Either explicit pairs, or `dataRange` + `locationRange` split row by row (or column by column):
   * dataRange "B2:M10" with locationRange "N2:N10" makes 9 sparklines.
   */
  readonly sparklines?: readonly { readonly data: string; readonly location: string }[];
  readonly dataRange?: string;
  readonly locationRange?: string;
  readonly color?: string;
  readonly negativeColor?: string;
  readonly markersColor?: string;
  readonly markers?: boolean;
  readonly high?: boolean;
  readonly low?: boolean;
  readonly first?: boolean;
  readonly last?: boolean;
  readonly negative?: boolean;
  /** Line weight in points (line sparklines). */
  readonly lineWeight?: number;
}

export interface SparklineGroup {
  readonly type: 'line' | 'column' | 'winLoss';
  readonly sparklines: readonly { readonly data: string; readonly location: string }[];
  readonly color?: string;
  readonly negativeColor?: string;
  readonly markersColor?: string;
  readonly markers?: boolean;
  readonly high?: boolean;
  readonly low?: boolean;
  readonly first?: boolean;
  readonly last?: boolean;
  readonly negative?: boolean;
  readonly lineWeight?: number;
}

const EXT_URI = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}';
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';

function qualify(sheet: Worksheet, ref: string): string {
  return ref.includes('!') ? ref : `${quoteSheetName(sheet.name)}!${ref}`;
}

function color(tag: string, c: string): string {
  return `<x14:${tag} rgb="${toArgb(c)}"/>`;
}

export const sparklinesHandler: FeatureHandler<SparklineGroup[]> = {
  key: 'sparklines',
  slot: 'extLst',
  create: (): SparklineGroup[] => [],
  isEmpty: (d: SparklineGroup[]): boolean => d.length === 0,
  writeSheet(ctx, groups: SparklineGroup[]): void {
    let x = `<ext uri="${EXT_URI}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">`;
    for (const g of groups) {
      const attrs =
        (g.type === 'column' ? ' type="column"' : g.type === 'winLoss' ? ' type="stacked"' : '') +
        (g.lineWeight ? ` lineWeight="${g.lineWeight}"` : '') +
        ' displayEmptyCellsAs="gap"' +
        (g.markers ? ' markers="1"' : '') + (g.high ? ' high="1"' : '') + (g.low ? ' low="1"' : '') +
        (g.first ? ' first="1"' : '') + (g.last ? ' last="1"' : '') + (g.negative ? ' negative="1"' : '');
      const accent = g.markersColor ?? '#D00000';
      x += `<x14:sparklineGroup${attrs}>` +
        color('colorSeries', g.color ?? '#376092') + color('colorNegative', g.negativeColor ?? '#D00000') + color('colorAxis', '#000000') +
        color('colorMarkers', accent) + color('colorFirst', accent) + color('colorLast', accent) + color('colorHigh', accent) + color('colorLow', accent) +
        '<x14:sparklines>' +
        g.sparklines.map((s) => `<x14:sparkline><xm:f>${escapeText(qualify(ctx.sheet, s.data))}</xm:f><xm:sqref>${escapeText(s.location)}</xm:sqref></x14:sparkline>`).join('') +
        '</x14:sparklines></x14:sparklineGroup>';
    }
    ctx.xml.raw(`${x}</x14:sparklineGroups></ext>`);
  },
};

/** Add a group of sparklines that share type and colours. */
export function addSparklines(sheet: Worksheet, options: SparklineGroupOptions): SparklineGroup {
  let list = options.sparklines ? [...options.sparklines] : [];
  if (options.dataRange && options.locationRange) {
    const data = parseRange(options.dataRange);
    const loc = parseRange(options.locationRange);
    const byRow = loc.left === loc.right;
    const cells = byRow ? loc.bottom - loc.top + 1 : loc.right - loc.left + 1;
    const lines = byRow ? data.bottom - data.top + 1 : data.right - data.left + 1;
    if (cells !== lines) throw new InvalidValueError(`locationRange has ${cells} cells but dataRange has ${lines} ${byRow ? 'rows' : 'columns'}`);
    for (let i = 0; i < cells; i++) {
      const d = byRow ? { ...data, top: data.top + i, bottom: data.top + i } : { ...data, left: data.left + i, right: data.left + i };
      list.push({
        data: `${formatAddress(d.top, d.left)}:${formatAddress(d.bottom, d.right)}`,
        location: byRow ? formatAddress(loc.top + i, loc.left) : formatAddress(loc.top, loc.left + i),
      });
    }
  }
  if (list.length === 0) throw new InvalidValueError('addSparklines needs sparklines or dataRange + locationRange');
  list = list.map((s) => {
    parseRange(s.data.slice(s.data.lastIndexOf('!') + 1));
    parseRange(s.location);
    return s;
  });
  const o = options;
  const group: SparklineGroup = {
    type: o.type ?? 'line',
    sparklines: list,
    ...(o.color ? { color: o.color } : {}),
    ...(o.negativeColor ? { negativeColor: o.negativeColor } : {}),
    ...(o.markersColor ? { markersColor: o.markersColor } : {}),
    ...(o.lineWeight ? { lineWeight: o.lineWeight } : {}),
    ...(o.markers ? { markers: true } : {}), ...(o.high ? { high: true } : {}), ...(o.low ? { low: true } : {}),
    ...(o.first ? { first: true } : {}), ...(o.last ? { last: true } : {}), ...(o.negative ? { negative: true } : {}),
  };
  sheet.extension(sparklinesHandler).push(group);
  return group;
}

export function getSparklines(sheet: Worksheet): readonly SparklineGroup[] {
  return sheet.extension(sparklinesHandler);
}

/** Reader feature: `readXlsx(bytes, { features: [sparklinesReader] })`. Other extLst content is ignored. */
export const sparklinesReader: ReaderFeature = {
  key: 'sparklines',
  elements: ['extLst'],
  readSheet({ sheet, xml }): void {
    forEachChild(xml, (name) => {
      if (name !== 'ext') return;
      forEachChild(xml, (n) => {
        if (n !== 'sparklineGroups') return;
        forEachChild(xml, (g) => {
          if (g !== 'sparklineGroup') return;
          const a = xml.attrs;
          const colors: Record<string, string> = {};
          const lines: { data: string; location: string }[] = [];
          forEachChild(xml, (child) => {
            if (child.startsWith('color') && xml.attrs['rgb']) colors[child] = `#${xml.attrs['rgb'].slice(-6)}`;
            else if (child === 'sparklines') {
              forEachChild(xml, (s) => {
                if (s !== 'sparkline') return;
                let f = '';
                let ref = '';
                forEachChild(xml, (k) => {
                  if (k === 'f') f = xml.readText();
                  else if (k === 'sqref') ref = xml.readText();
                });
                if (f && ref) lines.push({ data: f, location: ref });
              });
            }
          });
          if (!lines.length) return;
          const type = a['type'] === 'column' ? 'column' : a['type'] === 'stacked' ? 'winLoss' : 'line';
          const flag = (k: string): Record<string, true> => (parseBool(a[k]) ? { [k]: true } : {});
          sheet.extension(sparklinesHandler).push({
            type,
            sparklines: lines,
            ...(colors['colorSeries'] ? { color: colors['colorSeries'] } : {}),
            ...(colors['colorNegative'] ? { negativeColor: colors['colorNegative'] } : {}),
            ...flag('markers'), ...flag('high'), ...flag('low'), ...flag('first'), ...flag('last'), ...flag('negative'),
          });
        });
      });
    });
  },
};

