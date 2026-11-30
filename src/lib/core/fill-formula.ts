/**
 * `fillFormula(ws, 'C2:C1000', 'A2*B2')` — fill a formula over a range the way Excel's fill handle
 * does: relative references shift per cell, `$` references stay. Written as one shared formula
 * (Excel's own compact form): the file stores the text once instead of once per cell.
 */
import { formatAddress, parseRange } from './address';
import { shiftFormula } from '../reader/formula';
import type { Worksheet } from './worksheet';

export function fillFormula(sheet: Worksheet, range: string, formula: string): void {
  const r = parseRange(range);
  const base = formula.startsWith('=') ? formula.slice(1) : formula;
  const ref = r.top === r.bottom && r.left === r.right ? undefined : `${formatAddress(r.top, r.left)}:${formatAddress(r.bottom, r.right)}`;
  for (let row = r.top; row <= r.bottom; row++) {
    for (let col = r.left; col <= r.right; col++) {
      const cell = sheet.getCell(formatAddress(row, col));
      if (row === r.top && col === r.left) cell.value = ref ? { formula: base, kind: 'shared', ref } : { formula: base };
      else cell.value = { formula: shiftFormula(base, row - r.top, col - r.left), kind: 'shared' };
    }
  }
}
