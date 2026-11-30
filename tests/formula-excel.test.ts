import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { dateToSerial, isCellError, isFormula } from 'excel-forge';
import type { ScalarValue } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { evaluateWorkbook } from 'excel-forge/formula';

// Built by tests/fixtures/formula-golden.ps1 with Excel 2016 (formulas listed in formula-golden.txt).
const fixture = new Uint8Array(readFileSync(new URL('./fixtures/formula-golden.xlsx', import.meta.url)));
const VOLATILE = /\b(?:TODAY|NOW|RAND|RANDBETWEEN)\s*\(/i;

/** Known differences from Excel 2016 that are intentional (documented in the engine). */
const KNOWN: Readonly<Record<string, string>> = {};

function norm(v: ScalarValue | undefined): string | number | boolean | undefined {
  if (v instanceof Date) return dateToSerial(v);
  if (isCellError(v)) return v.error;
  return v;
}

function same(a: ReturnType<typeof norm>, b: ReturnType<typeof norm>): boolean {
  if (typeof a === 'number' && typeof b === 'number') {
    return a === b || Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
  }
  return a === b;
}

describe('formula evaluation vs Excel (golden file)', () => {
  it('reproduces the values Excel cached for every formula', async () => {
    const wb = await readXlsx(fixture);
    const expected = new Map<string, { formula: string; value: ReturnType<typeof norm> }>();
    for (const ws of wb.worksheets) {
      for (const row of ws.rows()) {
        row.eachCell((cell) => {
          const v = cell.value;
          if (!isFormula(v)) return;
          expected.set(`${ws.name}!${cell.address}`, { formula: v.formula, value: norm(v.result) });
          // drop Excel's cached value so nothing can leak into the evaluation
          cell.value = { formula: v.formula, ...(v.kind ? { kind: v.kind } : {}), ...(v.ref ? { ref: v.ref } : {}) };
        });
      }
    }
    expect(expected.size).toBeGreaterThan(1000);

    const result = evaluateWorkbook(wb);
    expect(result.evaluated).toBe(expected.size);
    expect(result.cycles).toEqual([]);
    expect(result.unknownFunctions).toEqual([]);

    let compared = 0;
    const mismatches: string[] = [];
    for (const [key, exp] of expected) {
      if (VOLATILE.test(exp.formula)) continue;
      const [sheet, addr] = key.split('!') as [string, string];
      const got = wb.getWorksheet(sheet)!.getCell(addr).value;
      const actual = isFormula(got) ? norm(got.result) : undefined;
      compared++;
      if (!same(actual, exp.value) && KNOWN[exp.formula] === undefined) {
        mismatches.push(`${key} =${exp.formula}  excel=${JSON.stringify(exp.value)}  ours=${JSON.stringify(actual)}`);
      }
    }
    const rate = ((compared - mismatches.length) / compared) * 100;
    console.log(`golden: ${compared - mismatches.length}/${compared} match (${rate.toFixed(2)}%)`);
    if (mismatches.length) console.log(mismatches.join('\n'));
    expect(mismatches).toEqual([]);
  });
});
