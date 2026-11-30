import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { filtersReader, getAutoFilter, setAutoFilter } from 'excel-forge/filters';
import { partText } from './helpers';

function data() {
  const wb = createWorkbook();
  const ws = wb.addWorksheet('Orders');
  ws.addRow(['Region', 'Amount', 'Product']);
  ws.addRows([['North', 120, 'Desk'], ['South', 80, 'Chair'], ['East', 300, 'Desk lamp'], ['North', 45, 'Mouse'], ['West', 510, 'Desk'], ['South', 260, 'Monitor']]);
  return { wb, ws };
}

describe('filters', () => {
  it('values filter hides non-matching rows and writes filterColumn', async () => {
    const { wb, ws } = data();
    setAutoFilter(ws, 'A1:C7', { columns: [{ column: 0, values: ['North', 'South'] }] });
    expect([2, 3, 4, 5, 6, 7].map((r) => ws.getRow(r).hidden)).toEqual([false, false, true, false, true, false]);
    const xml = await partText(await writeXlsx(wb), 'xl/worksheets/sheet1.xml');
    expect(xml).toContain('<autoFilter ref="A1:C7"><filterColumn colId="0"><filters><filter val="North"/><filter val="South"/></filters></filterColumn></autoFilter>');
    expect(xml.match(/<autoFilter/g)?.length).toBe(1);
  });

  it('custom conditions with wildcards, top 10 and sort state', async () => {
    const { wb, ws } = data();
    setAutoFilter(ws, 'A1:C7', {
      columns: [
        { column: 1, custom: { and: true, conditions: [{ operator: 'greaterThan', value: 50 }, { operator: 'lessThanOrEqual', value: 400 }] } },
        { column: 2, custom: { conditions: [{ operator: 'equal', value: 'desk*' }] } },
      ],
      sort: [{ column: 1, descending: true }],
    });
    expect([2, 3, 4, 5, 6, 7].map((r) => ws.getRow(r).hidden)).toEqual([false, true, false, true, true, true]);
    const xml = await partText(await writeXlsx(wb), 'xl/worksheets/sheet1.xml');
    expect(xml).toContain('<customFilters and="1"><customFilter operator="greaterThan" val="50"/><customFilter operator="lessThanOrEqual" val="400"/></customFilters>');
    expect(xml).toContain('<sortState ref="A2:C7"><sortCondition descending="1" ref="B2:B7"/></sortState>');
    const top = data();
    setAutoFilter(top.ws, 'A1:C7', { columns: [{ column: 1, top10: { value: 2 } }] });
    expect([2, 3, 4, 5, 6, 7].map((r) => top.ws.getRow(r).hidden)).toEqual([true, true, false, true, false, true]);
  });

  it('round-trips through filtersReader', async () => {
    const { wb, ws } = data();
    setAutoFilter(ws, 'A1:C7', { columns: [{ column: 0, values: ['East'], blanks: true }, { column: 1, top10: { value: 10, percent: true, bottom: true } }], sort: [{ column: 0 }] });
    const back = await readXlsx(await writeXlsx(wb), { features: [filtersReader] });
    const s = back.getWorksheet('Orders')!;
    expect(s.autoFilter).toBe('A1:C7');
    expect(getAutoFilter(s)).toEqual({
      range: 'A1:C7',
      columns: [{ column: 0, values: ['East'], blanks: true }, { column: 1, top10: { value: 10, bottom: true, percent: true } }],
      sort: [{ column: 0 }],
    });
    expect(s.getRow(2).hidden).toBe(true);
  });
});
