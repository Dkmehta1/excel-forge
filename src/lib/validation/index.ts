/**
 * Data validation (`excel-forge/validation`). Plugged in through the extension registry: apps that
 * never call `addDataValidation` don't ship this code.
 *
 * Identical rules are merged into one `<dataValidation>` with a multi-range `sqref`
 * (avoids the "one rule per cell" XML blow-up), and list literals over 255 characters are
 * rejected with guidance to use a range reference instead.
 */
import { formatRange, parseRange } from '../core/address';
import type { RangeRef } from '../core/address';
import { dateToSerial } from '../core/date';
import { InvalidValueError } from '../core/errors';
import type { ValidationIssue } from '../core/errors';
import type { FeatureHandler, ReaderFeature } from '../core/extensions';
import { MAX_VALIDATION_LIST } from '../core/limits';
import type { Worksheet } from '../core/worksheet';
import { stableKey } from '../styles/intern';
import { escapeText } from '../xml/escape';
import { formatAttrs } from '../xml/writer';
import { forEachChild } from '../xml/tokenizer';
import { parseBool } from '../xml/values';

export type ValidationOperator =
  | 'between' | 'notBetween' | 'equal' | 'notEqual' | 'greaterThan' | 'lessThan'
  | 'greaterThanOrEqual' | 'lessThanOrEqual';

export interface ValidationMessage {
  readonly title?: string;
  readonly message: string;
}

interface RuleBase {
  readonly allowBlank?: boolean;
  /** Input message shown when the cell is selected. */
  readonly prompt?: ValidationMessage;
  /** Error alert; `style` defaults to "stop". */
  readonly error?: ValidationMessage & { readonly style?: 'stop' | 'warning' | 'information' };
}

export interface ListRule extends RuleBase {
  readonly type: 'list';
  /** Literal items (joined with commas, max 255 characters in total)… */
  readonly values?: readonly string[];
  /** …or a range / formula source, e.g. "Lists!$A$1:$A$20". */
  readonly source?: string;
  /** Hide the in-cell dropdown arrow. */
  readonly hideDropdown?: boolean;
}

export interface CompareRule extends RuleBase {
  readonly type: 'whole' | 'decimal' | 'date' | 'time' | 'textLength';
  readonly operator?: ValidationOperator;
  /** Number or formula ("=TODAY()"). Dates may be given as Date. */
  readonly formula1: number | string | Date;
  readonly formula2?: number | string | Date;
}

export interface CustomRule extends RuleBase {
  readonly type: 'custom';
  readonly formula: string;
}

export type ValidationRule = ListRule | CompareRule | CustomRule;

interface StoredRule {
  readonly rule: ValidationRule;
  readonly ranges: RangeRef[];
}

type ValidationData = Map<string, StoredRule>;

function formulaText(v: number | string | Date, sheet: Worksheet): string {
  if (typeof v === 'number') return String(v);
  if (v instanceof Date) {
    const wb = sheet.workbook;
    return String(dateToSerial(v, { date1904: wb.date1904, mode: wb.dateMode }));
  }
  return v.startsWith('=') ? v.slice(1) : v;
}

function listFormula(rule: ListRule): string {
  if (rule.source !== undefined) return rule.source.startsWith('=') ? rule.source.slice(1) : rule.source;
  const items = rule.values ?? [];
  for (const item of items) {
    if (item.includes(',')) throw new InvalidValueError(`List item "${item}" contains a comma; use a range source instead`);
  }
  return `"${items.join(',').replace(/"/g, '""')}"`;
}

export const dataValidationHandler: FeatureHandler<ValidationData> = {
  key: 'dataValidations',
  slot: 'dataValidations',
  create: (): ValidationData => new Map(),
  isEmpty: (data: ValidationData): boolean => data.size === 0,
  validate(sheet: Worksheet, data: ValidationData): readonly ValidationIssue[] {
    const issues: ValidationIssue[] = [];
    for (const { rule } of data.values()) {
      if (rule.type === 'list' && rule.source === undefined) {
        const len = (rule.values ?? []).join(',').length;
        if (len > MAX_VALIDATION_LIST) {
          issues.push({
            code: 'VALIDATION_LIST_TOO_LONG',
            sheet: sheet.name,
            message: `Validation list on "${sheet.name}" is ${len} characters (limit ${MAX_VALIDATION_LIST}); put the items in cells and use { source: "Sheet!$A$1:$A$n" }`,
          });
        }
      }
    }
    return issues;
  },
  writeSheet(ctx, data: ValidationData): void {
    const { xml, sheet } = ctx;
    xml.raw(`<dataValidations count="${data.size}">`);
    for (const { rule, ranges } of data.values()) {
      const attrs: Record<string, string | boolean | undefined> = {
        type: rule.type,
        errorStyle: rule.error?.style && rule.error.style !== 'stop' ? rule.error.style : undefined,
        operator: rule.type !== 'list' && rule.type !== 'custom' && rule.operator && rule.operator !== 'between' ? rule.operator : undefined,
        allowBlank: rule.allowBlank,
        showDropDown: rule.type === 'list' && rule.hideDropdown ? true : undefined, // inverted in OOXML
        showInputMessage: rule.prompt !== undefined,
        showErrorMessage: rule.error !== undefined || rule.type === 'list',
        errorTitle: rule.error?.title,
        error: rule.error?.message,
        promptTitle: rule.prompt?.title,
        prompt: rule.prompt?.message,
        sqref: ranges.map((r) => formatRange(r)).join(' '),
      };
      let body: string;
      if (rule.type === 'list') body = `<formula1>${escapeText(listFormula(rule))}</formula1>`;
      else if (rule.type === 'custom') body = `<formula1>${escapeText(formulaText(rule.formula, sheet))}</formula1>`;
      else {
        body = `<formula1>${escapeText(formulaText(rule.formula1, sheet))}</formula1>`;
        if (rule.formula2 !== undefined) body += `<formula2>${escapeText(formulaText(rule.formula2, sheet))}</formula2>`;
      }
      xml.raw(`<dataValidation${formatAttrs(attrs)}>${body}</dataValidation>`);
    }
    xml.raw('</dataValidations>');
  },
};

/** Add a validation rule to one or more ranges ("A2:A100" or "A2:A100 C2:C100" or "B:B"). */
export function addDataValidation(sheet: Worksheet, ranges: string, rule: ValidationRule): void {
  const data = sheet.extension(dataValidationHandler);
  const refs = ranges.split(/\s+/).filter(Boolean).map(parseRange);
  const key = stableKey(rule);
  const hit = data.get(key);
  if (hit) for (const r of refs) hit.ranges.push(r);
  else data.set(key, { rule, ranges: refs });
}

/** Rules currently attached to a sheet. */
export function getDataValidations(sheet: Worksheet): { readonly ranges: string; readonly rule: ValidationRule }[] {
  const out: { ranges: string; rule: ValidationRule }[] = [];
  for (const { rule, ranges } of sheet.extension(dataValidationHandler).values()) {
    out.push({ ranges: ranges.map((r) => formatRange(r)).join(' '), rule });
  }
  return out;
}

function stripQuotesList(f: string): string[] | undefined {
  if (!f.startsWith('"') || !f.endsWith('"')) return undefined;
  return f.slice(1, -1).replace(/""/g, '"').split(',');
}

/** Reader feature: `readXlsx(bytes, { features: [validationReader] })`. */
export const validationReader: ReaderFeature = {
  key: 'dataValidations',
  elements: ['dataValidations'],
  readSheet({ sheet, xml }): void {
    forEachChild(xml, (name) => {
      if (name !== 'dataValidation') return;
      const a = xml.attrs;
      const type = a['type'] ?? 'none';
      const sqref = a['sqref'];
      let f1: string | undefined;
      let f2: string | undefined;
      forEachChild(xml, (child) => {
        if (child === 'formula1') f1 = xml.readText();
        else if (child === 'formula2') f2 = xml.readText();
      });
      if (!sqref || type === 'none') return;
      const errorStyle = a['errorStyle'];
      const base: RuleBase = {
        ...(parseBool(a['allowBlank']) ? { allowBlank: true } : {}),
        ...(a['prompt'] !== undefined && parseBool(a['showInputMessage'])
          ? { prompt: { message: a['prompt'], ...(a['promptTitle'] ? { title: a['promptTitle'] } : {}) } }
          : {}),
        ...(a['error'] !== undefined && parseBool(a['showErrorMessage'])
          ? {
              error: {
                message: a['error'],
                ...(a['errorTitle'] ? { title: a['errorTitle'] } : {}),
                ...(errorStyle === 'warning' || errorStyle === 'information' ? { style: errorStyle as 'warning' | 'information' } : {}),
              },
            }
          : {}),
      };
      let rule: ValidationRule | undefined;
      if (type === 'list' && f1 !== undefined) {
        const values = stripQuotesList(f1);
        rule = {
          type: 'list',
          ...base,
          ...(values ? { values } : { source: f1 }),
          ...(parseBool(a['showDropDown']) ? { hideDropdown: true } : {}),
        };
      } else if (type === 'custom' && f1 !== undefined) {
        rule = { type: 'custom', ...base, formula: f1 };
      } else if (
        (type === 'whole' || type === 'decimal' || type === 'date' || type === 'time' || type === 'textLength') &&
        f1 !== undefined
      ) {
        const num = (s: string): number | string => (s.trim() !== '' && Number.isFinite(Number(s)) ? Number(s) : s);
        rule = {
          type,
          ...base,
          ...(a['operator'] ? { operator: a['operator'] as ValidationOperator } : {}),
          formula1: num(f1),
          ...(f2 !== undefined ? { formula2: num(f2) } : {}),
        };
      }
      if (rule) addDataValidation(sheet, sqref, rule);
    });
  },
};
