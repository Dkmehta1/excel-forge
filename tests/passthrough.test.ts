import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { passthrough } from 'excel-forge/passthrough';
import { partNames, partText } from './helpers';

const fixture = new Uint8Array(readFileSync(new URL('./fixtures/pivot-extlink.xlsx', import.meta.url)));

describe('passthrough (keep parts we do not model)', () => {
  it('keeps pivot tables, pivot caches, external links and the theme through read → edit → write', async () => {
    const wb = await readXlsx(fixture, { features: [passthrough] });
    wb.getWorksheet('Data')!.getCell('C2').value = 999;
    const out = await writeXlsx(wb);
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/pivot-roundtrip.xlsx', import.meta.url), out);
    const names = await partNames(out);
    expect(names.some((n) => n.startsWith('xl/pivotTables/pivotTable'))).toBe(true);
    expect(names.some((n) => n.startsWith('xl/pivotCache/pivotCacheDefinition'))).toBe(true);
    expect(names.some((n) => n.startsWith('xl/externalLinks/externalLink'))).toBe(true);
    expect(names).toContain('xl/theme/theme1.xml');
    const wbXml = await partText(out, 'xl/workbook.xml');
    expect(wbXml).toMatch(/<externalReferences><externalReference r:id="rId\d+"\/><\/externalReferences><definedNames>|<externalReferences><externalReference r:id="rId\d+"\/><\/externalReferences><calcPr/);
    expect(wbXml).toMatch(/<pivotCaches><pivotCache cacheId="\d+" r:id="rId\d+"\/><\/pivotCaches>/);
    // every r:id in the fragments points at a real relationship
    const rels = await partText(out, 'xl/_rels/workbook.xml.rels');
    for (const id of wbXml.match(/r:id="(rId\d+)"/g) ?? []) expect(rels).toContain(`Id="${id.slice(6, -1)}"`);
    expect(await partText(out, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain('pivotTable');
    expect(await partText(out, '[Content_Types].xml')).toContain('pivotTable+xml');
    const back = await readXlsx(out);
    expect(back.getWorksheet('Data')!.getCell('C2').value).toBe(999);
  });

  it('without the feature, unknown parts are dropped (and the file is still valid)', async () => {
    const out = await writeXlsx(await readXlsx(fixture));
    expect((await partNames(out)).some((n) => n.includes('pivot'))).toBe(false);
  });
});
