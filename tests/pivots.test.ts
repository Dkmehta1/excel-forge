import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Workbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addPivotTable } from 'excel-forge/pivots';
import { passthrough } from 'excel-forge/passthrough';
import { partNames, partText } from './helpers';

function sales(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('Sales');
  ws.getRow(1).values = ['Region', 'Product', 'Year', 'Units', 'Revenue'];
  const regions = ['North', 'South', 'East', 'West'];
  const products = ['Apples', 'Pears', 'Plums'];
  for (let i = 0; i < 200; i++) {
    const units = 5 + ((i * 37) % 50);
    ws.getRow(i + 2).values = [regions[i % 4], products[i % 3], 2024 + (i % 2), units, units * 3.5];
  }
  return wb;
}

describe('pivot table creation', () => {
  it('writes cache definition, pivot table and workbook entries', async () => {
    const wb = sales();
    const report = wb.addWorksheet('Report');
    addPivotTable(report, { source: 'Sales!$A$1:$E$201', anchor: 'A3', rows: ['Region'], values: [{ field: 'Revenue', numFmt: '#,##0.00' }], name: 'ByRegion' });
    addPivotTable(report, { source: 'Sales!$A$1:$E$201', anchor: 'E3', rows: ['Product'], columns: ['Year'], filters: ['Region'], values: [{ field: 'Units', summary: 'sum' }] });
    addPivotTable(report, { source: 'Sales!$A$1:$E$201', anchor: 'A20', rows: ['Region', 'Product'], values: [{ field: 'Units', summary: 'average' }, { field: 'Revenue', summary: 'max' }] });

    const out = await writeXlsx(wb);
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/pivots.xlsx', import.meta.url), out);
    const names = await partNames(out);
    expect(names.filter((n) => /^xl\/pivotCache\/pivotCacheDefinition\d\.xml$/.test(n))).toHaveLength(3);
    expect(names.filter((n) => /^xl\/pivotTables\/pivotTable\d\.xml$/.test(n))).toHaveLength(3);
    const wbXml = await partText(out, 'xl/workbook.xml');
    expect(wbXml).toMatch(/<pivotCaches><pivotCache cacheId="1" r:id="rId\d+"\/><pivotCache cacheId="2" r:id="rId\d+"\/><pivotCache cacheId="3" r:id="rId\d+"\/><\/pivotCaches>/);
    const cache = await partText(out, 'xl/pivotCache/pivotCacheDefinition1.xml');
    expect(cache).toContain('<cacheField name="Region" numFmtId="0"><sharedItems count="4"><s v="North"/><s v="South"/><s v="East"/><s v="West"/></sharedItems></cacheField>');
    const t1 = await partText(out, 'xl/pivotTables/pivotTable1.xml');
    expect(t1).toContain('<location ref="A3:B8"');
    expect(t1).toContain('<rowItems count="5">');
    expect(t1).toMatch(/<dataField name="Sum of Revenue" fld="4" baseField="0" baseItem="0" numFmtId="\d+"\/>/);
    const t2 = await partText(out, 'xl/pivotTables/pivotTable2.xml');
    expect(t2).toContain('<pageFields count="1"><pageField fld="0" hier="-1"/></pageFields>');
    expect(t2).toContain('rowPageCount="1"');
    expect(await partText(out, 'xl/pivotTables/pivotTable3.xml')).toContain('<colFields count="1"><field x="-2"/></colFields>');
  });

  it('adds new pivots next to preserved ones without cacheId clashes', async () => {
    const fixture = new Uint8Array(readFileSync(new URL('./fixtures/pivot-extlink.xlsx', import.meta.url)));
    const wb = await readXlsx(fixture, { features: [passthrough] });
    const data = wb.getWorksheet('Data')!;
    const range = 'Data!$A$1:$C$5';
    addPivotTable(wb.addWorksheet('New pivot'), { source: range, anchor: 'A1', rows: [String(data.getCell('A1').value)], values: [{ field: String(data.getCell('C1').value) }] });
    const wbXml = await partText(await writeXlsx(wb), 'xl/workbook.xml');
    const ids = [...wbXml.matchAll(/cacheId="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect(wbXml.match(/<pivotCaches>/g)).toHaveLength(1);
  });

  it('validates fields', () => {
    const wb = sales();
    expect(() => addPivotTable(wb.addWorksheet('R'), { source: 'Sales!$A$1:$E$201', anchor: 'A1', rows: ['Nope'], values: [{ field: 'Units' }] })).toThrow(/not a column/);
  });
});
