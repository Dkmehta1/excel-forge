/**
 * Pre-write validation: catches combinations that make Excel show "We found a problem with
 * some content…" and reports them as typed issues instead of writing a broken file.
 */
import { rangesOverlap } from '../core/address';
import type { ValidationIssue } from '../core/errors';
import { WorkbookValidationError } from '../core/errors';
import { MAX_HYPERLINKS_PER_SHEET } from '../core/limits';
import { isFormula, isHyperlink } from '../core/types';
import type { Workbook } from '../core/workbook';
import { parseRange } from '../core/address';

export function collectIssues(wb: Workbook): ValidationIssue[] {
  return inspect(wb).issues;
}

/** True when any cell holds a formula (the writer then loads the `_xlfn.` prefix table). */
export function hasFormulas(wb: Workbook): boolean {
  for (const ws of wb.worksheets) {
    for (const row of ws.sortedRowNumbers()) {
      const d = ws.rowData(row);
      if (d) for (const v of d.values) if (isFormula(v)) return true;
    }
  }
  return false;
}

/** Validation issues, plus whether a formula was seen (same pass over the cells, no extra cost). */
function inspect(wb: Workbook): { issues: ValidationIssue[]; formulas: boolean } {
  const issues: ValidationIssue[] = [];
  let formulas = false;
  if (wb.worksheets.length === 0) {
    issues.push({ code: 'NO_SHEETS', message: 'A workbook needs at least one worksheet' });
    return { issues, formulas };
  }
  if (!wb.worksheets.some((s) => s.state === 'visible')) {
    issues.push({ code: 'NO_VISIBLE_SHEET', message: 'At least one worksheet must be visible' });
  }

  for (const ws of wb.worksheets) {
    let links = 0;
    for (const row of ws.sortedRowNumbers()) {
      const d = ws.rowData(row);
      if (!d) continue;
      for (const v of d.values) {
        if (v === undefined || v === null || typeof v !== 'object') continue;
        if (isHyperlink(v)) links++;
        else if (isFormula(v)) formulas = true;
      }
    }
    if (links > MAX_HYPERLINKS_PER_SHEET) {
      issues.push({
        code: 'TOO_MANY_HYPERLINKS',
        sheet: ws.name,
        message: `Sheet "${ws.name}" has ${links} hyperlinks (Excel limit ${MAX_HYPERLINKS_PER_SHEET})`,
      });
    }
    const af = ws.autoFilter;
    if (af) {
      const r = parseRange(af);
      for (const m of ws.mergeRanges()) {
        if (rangesOverlap(r, m) && r.top >= m.top && r.top <= m.bottom && m.top !== m.bottom) {
          issues.push({
            code: 'FILTER_HEADER_MERGED',
            sheet: ws.name,
            message: `AutoFilter header row of "${ws.name}" crosses a vertically merged range`,
          });
          break;
        }
      }
    }
    for (const { handler, data } of ws.extensionEntries()) {
      if (handler.validate) for (const issue of handler.validate(ws, data)) issues.push(issue);
    }
  }
  return { issues, formulas };
}

export function validateWorkbook(wb: Workbook): void {
  checkWorkbook(wb);
}

/** @internal Throws like `validateWorkbook`; returns whether any cell holds a formula. */
export function checkWorkbook(wb: Workbook): boolean {
  const { issues, formulas } = inspect(wb);
  if (issues.length) throw new WorkbookValidationError(issues);
  return formulas;
}
