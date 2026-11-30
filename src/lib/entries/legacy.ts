/** `excel-forge/legacy` — OpenDocument (.ods read/write), Excel binary (.xlsb) and Excel 97-2003 (.xls) readers. */
export { readOds } from '../legacy/ods';
export { writeOds } from '../legacy/ods-write';
export type { OdsWriteOptions } from '../legacy/ods-write';
export { readXlsb } from '../legacy/xlsb';
export { readXls } from '../legacy/xls';
export { readSpreadsheet, sniffSpreadsheet } from '../legacy/sniff';
export type { SpreadsheetFormat } from '../legacy/sniff';
export type { LegacyReadOptions } from '../legacy/common';
export { excelFormulaToOds, odsFormulaToExcel } from '../legacy/ods-formula';
