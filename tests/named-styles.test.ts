import { mkdirSync, writeFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Workbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addNamedStyle, builtinStyleNames, checkbox, addBuiltinStyles } from 'excel-forge/styles';
import { partNames, partText } from './helpers';

describe('named cell styles + checkboxes', () => {
  it('writes cellStyleXfs / cellStyles and links cell formats to them', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('Styles');
    addBuiltinStyles(wb, 'good', 'Heading 1', '20% - Accent1');
    addNamedStyle(wb, 'Brand', { font: { bold: true, color: '#1F4E79' } });
    ws.getCell('A1').value = 'Report';
    ws.getCell('A1').style = { name: 'Heading 1' };
    ws.getCell('A2').value = 'ok';
    ws.getCell('A2').style = { name: 'Good' };
    ws.getCell('A3').value = 'brand';
    ws.getCell('A3').style = { name: 'Brand', numFmt: '0.00' };
    ws.getCell('A4').value = 'accent';
    ws.getCell('A4').style = { name: '20% - Accent1' };
    checkbox(ws.getCell('B2'), true);
    checkbox(ws.getCell('B3'));

    const out = await writeXlsx(wb);
    mkdirSync(new URL('./output/', import.meta.url), { recursive: true });
    writeFileSync(new URL('./output/named-styles.xlsx', import.meta.url), out);

    const styles = await partText(out, 'xl/styles.xml');
    expect(styles).toContain('<cellStyleXfs count="5">');
    expect(styles).toContain('<cellStyle name="Good" xfId="1" builtinId="26"/>');
    expect(styles).toContain('<cellStyle name="Heading 1" xfId="2" builtinId="16"/>');
    expect(styles).toContain('<cellStyle name="Brand" xfId="4"/>');
    expect(styles).toMatch(/xfId="1"/);
    expect(styles).toContain('{C7286773-470A-42A8-94C5-96B5CB345126}');
    const names = await partNames(out);
    expect(names).toContain('xl/featurePropertyBag/featurePropertyBag.xml');
    expect(await partText(out, '[Content_Types].xml')).toContain('application/vnd.ms-excel.featurepropertybag+xml');
    expect(await partText(out, 'xl/_rels/workbook.xml.rels')).toContain('relationships/FeaturePropertyBag');

    const back = await readXlsx(out);
    const s = back.getWorksheet('Styles')!;
    expect(s.getCell('A2').style.name).toBe('Good');
    expect(s.getCell('A2').style.fill).toEqual({ type: 'solid', color: '#FFC6EFCE' });
    expect(s.getCell('A3').style.name).toBe('Brand');
    expect(s.getCell('A3').style.numFmt).toBe('0.00');
    expect(s.getCell('B2').style.checkbox).toBe(true);
    expect(s.getCell('B2').value).toBe(true);
    expect(s.getCell('B3').value).toBe(false);
    // and it writes again identically shaped
    const again = await partText(await writeXlsx(back), 'xl/styles.xml');
    expect(again).toContain('<cellStyle name="Brand" xfId="4"/>');
  });

  it('rejects unknown names and lists the built-ins', () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    expect(() => (ws.getCell('A1').style = { name: 'Nope' })).toThrow(/Unknown named style/);
    expect(() => addBuiltinStyles(wb, 'Nope')).toThrow(RangeError);
    expect(builtinStyleNames()).toContain('60% - Accent6');
    expect(builtinStyleNames().length).toBe(48);
  });

  it('does not add any style parts when unused', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    const out = await writeXlsx(wb);
    expect(await partNames(out)).not.toContain('xl/featurePropertyBag/featurePropertyBag.xml');
    expect(await partText(out, 'xl/styles.xml')).toContain('<cellStyles count="1">');
  });
});
