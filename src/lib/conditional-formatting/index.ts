/**
 * Conditional formatting (`excel-forge/conditional-formatting`): cell-value, expression, text,
 * date-period, blanks/errors, duplicates/unique, top/bottom, above/below average rules with a
 * style, plus color scales, data bars and icon sets.
 */
import { formatAddress, formatRange, parseRange } from '../core/address';
import type { RangeRef } from '../core/address';
import { InvalidValueError } from '../core/errors';
import type { FeatureHandler, ReaderFeature } from '../core/extensions';
import type { Worksheet } from '../core/worksheet';
import { colorAttrs } from '../styles/colors';
import type { Color, Style } from '../styles/model';
import { escapeText } from '../xml/escape';
import { forEachChild } from '../xml/tokenizer';
import { parseBool, parseIntOr } from '../xml/values';
import { formatAttrs } from '../xml/writer';

export type CfOperator =
  | 'between' | 'notBetween' | 'equal' | 'notEqual' | 'greaterThan' | 'lessThan' | 'greaterThanOrEqual' | 'lessThanOrEqual';

export type TimePeriod =
  | 'today' | 'yesterday' | 'tomorrow' | 'last7Days' | 'thisWeek' | 'lastWeek' | 'nextWeek' | 'thisMonth' | 'lastMonth' | 'nextMonth';

export type IconSetName =
  | '3Arrows' | '3ArrowsGray' | '3Flags' | '3TrafficLights1' | '3TrafficLights2' | '3Signs' | '3Symbols' | '3Symbols2'
  | '4Arrows' | '4ArrowsGray' | '4RedToBlack' | '4Rating' | '4TrafficLights' | '5Arrows' | '5ArrowsGray' | '5Rating' | '5Quarters';

/** Value object of color scales, data bars and icon sets. */
export interface Cfvo {
  readonly type: 'min' | 'max' | 'num' | 'percent' | 'percentile' | 'formula';
  readonly value?: number | string;
}

interface Styled {
  readonly style: Style;
  readonly stopIfTrue?: boolean;
}

export type CfRule =
  | (Styled & { readonly type: 'cellIs'; readonly operator: CfOperator; readonly formulae: readonly (number | string)[] })
  | (Styled & { readonly type: 'expression'; readonly formula: string })
  | (Styled & { readonly type: 'containsText' | 'notContainsText' | 'beginsWith' | 'endsWith'; readonly text: string })
  | (Styled & { readonly type: 'timePeriod'; readonly timePeriod: TimePeriod })
  | (Styled & { readonly type: 'containsBlanks' | 'notContainsBlanks' | 'containsErrors' | 'notContainsErrors' })
  | (Styled & { readonly type: 'duplicateValues' | 'uniqueValues' })
  | (Styled & { readonly type: 'top10'; readonly rank: number; readonly percent?: boolean; readonly bottom?: boolean })
  | (Styled & { readonly type: 'aboveAverage'; readonly below?: boolean; readonly equalAverage?: boolean; readonly stdDev?: number })
  | { readonly type: 'colorScale'; readonly colors: readonly Color[]; readonly cfvo?: readonly Cfvo[] }
  | { readonly type: 'dataBar'; readonly color: Color; readonly cfvo?: readonly [Cfvo, Cfvo]; readonly showValue?: boolean }
  | { readonly type: 'iconSet'; readonly iconSet?: IconSetName; readonly cfvo?: readonly Cfvo[]; readonly reverse?: boolean; readonly showValue?: boolean };

interface Stored {
  readonly ranges: RangeRef[];
  readonly rule: CfRule;
}

const TEXT_OPERATOR: Record<string, string> = {
  containsText: 'containsText', notContainsText: 'notContains', beginsWith: 'beginsWith', endsWith: 'endsWith',
};

function quote(text: string): string {
  return `"${text.replace(/"/g, '""')}"`;
}

/** Formula Excel itself writes for the text/date/blank rule types (relative to the top-left cell). */
function impliedFormula(rule: CfRule, a: string): string | undefined {
  switch (rule.type) {
    case 'containsText': return `NOT(ISERROR(SEARCH(${quote(rule.text)},${a})))`;
    case 'notContainsText': return `ISERROR(SEARCH(${quote(rule.text)},${a}))`;
    case 'beginsWith': return `LEFT(${a},LEN(${quote(rule.text)}))=${quote(rule.text)}`;
    case 'endsWith': return `RIGHT(${a},LEN(${quote(rule.text)}))=${quote(rule.text)}`;
    case 'containsBlanks': return `LEN(TRIM(${a}))=0`;
    case 'notContainsBlanks': return `LEN(TRIM(${a}))>0`;
    case 'containsErrors': return `ISERROR(${a})`;
    case 'notContainsErrors': return `NOT(ISERROR(${a}))`;
    case 'timePeriod': {
      const d = `FLOOR(${a},1)`;
      const r = `ROUNDDOWN(${a},0)`;
      switch (rule.timePeriod) {
        case 'today': return `${d}=TODAY()`;
        case 'yesterday': return `${d}=TODAY()-1`;
        case 'tomorrow': return `${d}=TODAY()+1`;
        case 'last7Days': return `AND(TODAY()-${d}<=6,${d}<=TODAY())`;
        case 'thisMonth': return `AND(MONTH(${a})=MONTH(TODAY()),YEAR(${a})=YEAR(TODAY()))`;
        case 'lastMonth': return `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0-1)),YEAR(${a})=YEAR(EDATE(TODAY(),0-1)))`;
        case 'nextMonth': return `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0+1)),YEAR(${a})=YEAR(EDATE(TODAY(),0+1)))`;
        case 'thisWeek': return `AND(TODAY()-${r}<=WEEKDAY(TODAY())-1,${r}-TODAY()<=7-WEEKDAY(TODAY()))`;
        case 'lastWeek': return `AND(TODAY()-${r}>=(WEEKDAY(TODAY())),TODAY()-${r}<(WEEKDAY(TODAY())+7))`;
        case 'nextWeek': return `AND(${r}-TODAY()>(7-WEEKDAY(TODAY())),${r}-TODAY()<(15-WEEKDAY(TODAY())))`;
      }
    }
  }
  return undefined;
}

function cfvoXml(c: Cfvo): string {
  return `<cfvo${formatAttrs({ type: c.type, val: c.value === undefined ? undefined : String(c.value) })}/>`;
}

const ICON_COUNT = (name: IconSetName | undefined): number => (name ? Number(name[0]) : 3);

export const conditionalFormattingHandler: FeatureHandler<Stored[]> = {
  key: 'conditionalFormatting',
  slot: 'conditionalFormatting',
  create: (): Stored[] => [],
  isEmpty: (d: Stored[]): boolean => d.length === 0,
  writeSheet(ctx, list: Stored[]): void {
    const pool = ctx.sheet.workbook.styles;
    list.forEach(({ ranges, rule }, i) => {
      const priority = i + 1;
      const first = ranges[0] as RangeRef;
      const a = formatAddress(first.top, first.left);
      let attrs: Record<string, string | number | boolean | undefined> = { type: rule.type, priority };
      let body = '';
      if ('style' in rule) {
        attrs['dxfId'] = pool.internDxf(rule.style);
        if (rule.stopIfTrue) attrs['stopIfTrue'] = true;
      }
      switch (rule.type) {
        case 'cellIs':
          attrs['operator'] = rule.operator;
          body = rule.formulae.slice(0, 2).map((f) => `<formula>${escapeText(typeof f === 'number' ? String(f) : f.replace(/^=/, ''))}</formula>`).join('');
          break;
        case 'expression':
          body = `<formula>${escapeText(rule.formula.replace(/^=/, ''))}</formula>`;
          break;
        case 'containsText': case 'notContainsText': case 'beginsWith': case 'endsWith':
          attrs = { ...attrs, operator: TEXT_OPERATOR[rule.type], text: rule.text };
          body = `<formula>${escapeText(impliedFormula(rule, a) ?? '')}</formula>`;
          break;
        case 'timePeriod':
          attrs['timePeriod'] = rule.timePeriod;
          body = `<formula>${escapeText(impliedFormula(rule, a) ?? '')}</formula>`;
          break;
        case 'containsBlanks': case 'notContainsBlanks': case 'containsErrors': case 'notContainsErrors':
          body = `<formula>${escapeText(impliedFormula(rule, a) ?? '')}</formula>`;
          break;
        case 'top10':
          attrs = { ...attrs, percent: rule.percent, bottom: rule.bottom, rank: rule.rank };
          break;
        case 'aboveAverage':
          attrs = {
            ...attrs,
            aboveAverage: rule.below ? '0' : undefined,
            equalAverage: rule.equalAverage,
            stdDev: rule.stdDev,
          };
          break;
        case 'colorScale': {
          const n = Math.min(3, Math.max(2, rule.colors.length));
          const cfvo = rule.cfvo ?? (n === 3 ? [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }] : [{ type: 'min' }, { type: 'max' }]);
          body = `<colorScale>${cfvo.slice(0, n).map(cfvoXml).join('')}${rule.colors.slice(0, n).map((c) => `<color${colorAttrs(c)}/>`).join('')}</colorScale>`;
          break;
        }
        case 'dataBar': {
          const cfvo = rule.cfvo ?? [{ type: 'min' }, { type: 'max' }];
          body = `<dataBar${rule.showValue === false ? ' showValue="0"' : ''}>${cfvo.map(cfvoXml).join('')}<color${colorAttrs(rule.color)}/></dataBar>`;
          break;
        }
        case 'iconSet': {
          const n = ICON_COUNT(rule.iconSet);
          const cfvo = rule.cfvo ?? Array.from({ length: n }, (_, k) => ({ type: 'percent' as const, value: Math.round((100 * k) / n) }));
          body = `<iconSet${formatAttrs({
            iconSet: rule.iconSet && rule.iconSet !== '3TrafficLights1' ? rule.iconSet : undefined,
            showValue: rule.showValue === false ? '0' : undefined,
            reverse: rule.reverse,
          })}>${cfvo.map(cfvoXml).join('')}</iconSet>`;
          break;
        }
      }
      ctx.xml.raw(
        `<conditionalFormatting sqref="${ranges.map((r) => formatRange(r)).join(' ')}"><cfRule${formatAttrs(attrs)}>${body}</cfRule></conditionalFormatting>`,
      );
    });
  },
};

/** Add a rule to one or more ranges ("A2:A100" or "A2:A100 C2:C100"). Earlier rules have priority. */
export function addConditionalFormat(sheet: Worksheet, ranges: string, rule: CfRule): void {
  const refs = ranges.split(/\s+/).filter(Boolean).map(parseRange);
  if (refs.length === 0) throw new InvalidValueError('addConditionalFormat needs a range');
  if (rule.type === 'cellIs' && rule.formulae.length < (rule.operator === 'between' || rule.operator === 'notBetween' ? 2 : 1)) {
    throw new InvalidValueError(`cellIs ${rule.operator} needs ${rule.operator.includes('etween') ? 2 : 1} value(s)`);
  }
  sheet.extension(conditionalFormattingHandler).push({ ranges: refs, rule });
}

export function getConditionalFormats(sheet: Worksheet): { readonly ranges: string; readonly rule: CfRule }[] {
  return sheet.extension(conditionalFormattingHandler).map(({ ranges, rule }) => ({ ranges: ranges.map((r) => formatRange(r)).join(' '), rule }));
}

/** Reader feature: `readXlsx(bytes, { features: [conditionalFormattingReader] })`. */
export const conditionalFormattingReader: ReaderFeature = {
  key: 'conditionalFormatting',
  elements: ['conditionalFormatting'],
  readSheet(ctx): void {
    const { xml, sheet } = ctx;
    const sqref = xml.attrs['sqref'];
    if (!sqref) return;
    forEachChild(xml, (name) => {
      if (name !== 'cfRule') return;
      const a = { ...xml.attrs };
      const formulas: string[] = [];
      const cfvo: Cfvo[] = [];
      const colors: Color[] = [];
      let iconAttrs: Record<string, string | undefined> = {};
      let showValue = true;
      forEachChild(xml, (child) => {
        if (child === 'formula') formulas.push(xml.readText());
        else if (child === 'colorScale' || child === 'dataBar' || child === 'iconSet') {
          if (child === 'iconSet') iconAttrs = { ...xml.attrs };
          if (xml.attrs['showValue'] !== undefined && !parseBool(xml.attrs['showValue'], true)) showValue = false;
          forEachChild(xml, (g) => {
            const ga = xml.attrs;
            if (g === 'cfvo') {
              const t = (ga['type'] ?? 'num') as Cfvo['type'];
              const v = ga['val'];
              cfvo.push(v === undefined ? { type: t } : { type: t, value: v.trim() !== '' && Number.isFinite(Number(v)) ? Number(v) : v });
            } else if (g === 'color') {
              if (ga['rgb']) colors.push(`#${ga['rgb'].toUpperCase()}`);
              else if (ga['theme'] !== undefined) colors.push({ theme: parseIntOr(ga['theme'], 0) });
            }
          });
        }
      });
      const style = a['dxfId'] !== undefined ? ctx.dxf(parseIntOr(a['dxfId'], -1)) ?? {} : {};
      const base = { style, ...(parseBool(a['stopIfTrue']) ? { stopIfTrue: true } : {}) };
      const type = a['type'];
      let rule: CfRule | undefined;
      switch (type) {
        case 'cellIs':
          rule = { ...base, type, operator: (a['operator'] ?? 'equal') as CfOperator, formulae: formulas.map((f) => (Number.isFinite(Number(f)) && f.trim() !== '' ? Number(f) : f)) };
          break;
        case 'expression':
          rule = { ...base, type, formula: formulas[0] ?? '' };
          break;
        case 'containsText': case 'notContainsText': case 'beginsWith': case 'endsWith':
          rule = { ...base, type, text: a['text'] ?? '' };
          break;
        case 'timePeriod':
          rule = { ...base, type, timePeriod: (a['timePeriod'] ?? 'today') as TimePeriod };
          break;
        case 'containsBlanks': case 'notContainsBlanks': case 'containsErrors': case 'notContainsErrors':
        case 'duplicateValues': case 'uniqueValues':
          rule = { ...base, type };
          break;
        case 'top10':
          rule = { ...base, type, rank: parseIntOr(a['rank'], 10), ...(parseBool(a['percent']) ? { percent: true } : {}), ...(parseBool(a['bottom']) ? { bottom: true } : {}) };
          break;
        case 'aboveAverage':
          rule = { ...base, type, ...(a['aboveAverage'] !== undefined && !parseBool(a['aboveAverage'], true) ? { below: true } : {}), ...(parseBool(a['equalAverage']) ? { equalAverage: true } : {}), ...(a['stdDev'] ? { stdDev: Number(a['stdDev']) } : {}) };
          break;
        case 'colorScale':
          rule = { type, colors, cfvo };
          break;
        case 'dataBar':
          rule = { type, color: colors[0] ?? '#FF638EC6', ...(cfvo.length === 2 ? { cfvo: [cfvo[0] as Cfvo, cfvo[1] as Cfvo] as const } : {}), ...(showValue ? {} : { showValue: false }) };
          break;
        case 'iconSet':
          rule = {
            type,
            ...(iconAttrs['iconSet'] ? { iconSet: iconAttrs['iconSet'] as IconSetName } : {}),
            cfvo,
            ...(parseBool(iconAttrs['reverse']) ? { reverse: true } : {}),
            ...(showValue ? {} : { showValue: false }),
          };
          break;
      }
      if (rule) addConditionalFormat(sheet, sqref, rule);
    });
  },
};
