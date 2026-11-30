import { describe, expect, it } from 'vitest';
import { WorkbookValidationError, createWorkbook } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { addDataValidation, getDataValidations, validationReader } from 'excel-forge/validation';
import { partText } from './helpers';

describe('RT-DV: data validation', () => {
  it('merges identical rules into one multi-range sqref', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    for (let r = 2; r <= 500; r++) addDataValidation(ws, `C${r}`, { type: 'list', values: ['Active', 'Paused'] });
    addDataValidation(ws, 'E:E', { type: 'whole', operator: 'greaterThan', formula1: 0, error: { message: 'Positive only' } });
    const xml = await partText(await writeXlsx(wb), 'xl/worksheets/sheet1.xml');
    expect(xml.match(/<dataValidation /g)?.length).toBe(2);
    expect(xml).toContain('sqref="C2 C3 C4');
    expect(xml).toContain('sqref="E1:E1048576"');
    // dataValidations must come after mergeCells/autoFilter and before hyperlinks
    expect(xml.indexOf('<dataValidations')).toBeGreaterThan(xml.indexOf('</sheetData>'));
  });

  it('rejects list literals over 255 characters', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    addDataValidation(ws, 'A1', { type: 'list', values: Array.from({ length: 100 }, (_, i) => `item${i}`) });
    await expect(writeXlsx(wb)).rejects.toBeInstanceOf(WorkbookValidationError);
  });

  it('round-trips through validationReader', async () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    addDataValidation(ws, 'A2:A10', {
      type: 'list', values: ['Yes', 'No'], allowBlank: true,
      prompt: { title: 'Pick', message: 'Choose one' },
    });
    addDataValidation(ws, 'B2:B10', { type: 'decimal', operator: 'between', formula1: 0, formula2: 100 });
    addDataValidation(ws, 'C2:C10', { type: 'list', source: 'Lists!$A$1:$A$5' });
    addDataValidation(ws, 'D2', { type: 'custom', formula: 'LEN(D2)<10', error: { message: 'Too long', style: 'warning' } });
    const back = await readXlsx(await writeXlsx(wb), { features: [validationReader] });
    const rules = getDataValidations(back.getWorksheet('S')!);
    expect(rules).toEqual([
      { ranges: 'A2:A10', rule: { type: 'list', values: ['Yes', 'No'], allowBlank: true, prompt: { title: 'Pick', message: 'Choose one' } } },
      // 'between' is the OOXML default operator, so it is not written and reads back as absent
      { ranges: 'B2:B10', rule: { type: 'decimal', formula1: 0, formula2: 100 } },
      { ranges: 'C2:C10', rule: { type: 'list', source: 'Lists!$A$1:$A$5' } },
      { ranges: 'D2', rule: { type: 'custom', formula: 'LEN(D2)<10', error: { message: 'Too long', style: 'warning' } } },
    ]);
  });
});
