import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Workbook, EncryptedWorkbookError } from 'our-excel';
import { readXlsx } from 'our-excel/reader';
import { writeXlsx } from 'our-excel/writer';
import { encryptWorkbook } from 'our-excel/crypto';

describe('readXlsx({ password })', () => {
  it('opens Excel-encrypted and our encrypted workbooks', async () => {
    const excel = new Uint8Array(readFileSync(new URL('./fixtures/enc-agile-excel.xlsx', import.meta.url)));
    await expect(readXlsx(excel)).rejects.toBeInstanceOf(EncryptedWorkbookError);
    expect((await readXlsx(excel, { password: 'secret' })).getWorksheet('Data')!.getCell('A1').value).toBe(42);
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('B2').value = 'top secret';
    const enc = await encryptWorkbook(await writeXlsx(wb), 'pw');
    expect((await readXlsx(enc, { password: 'pw' })).getWorksheet('S')!.getCell('B2').value).toBe('top secret');
    await expect(readXlsx(enc, { password: 'nope' })).rejects.toThrow(/Wrong password/);
    const direct = await writeXlsx(wb, { password: 'pw2' });
    expect((await readXlsx(direct, { password: 'pw2' })).getWorksheet('S')!.getCell('B2').value).toBe('top secret');
  });
});
