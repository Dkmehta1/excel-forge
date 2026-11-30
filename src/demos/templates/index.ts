/** Template builders, keyed by catalog id. Imported by the Web Worker and the tests only. */
import type { Workbook } from 'excel-forge';
import type { ReaderFeature } from 'excel-forge';
import { validationReader } from 'excel-forge/validation';
import { tablesReader } from 'excel-forge/tables';
import { protectionReader } from 'excel-forge/protection';
import { printReader } from 'excel-forge/print';
import { conditionalFormattingReader } from 'excel-forge/conditional-formatting';
import { notesReader } from 'excel-forge/comments';
import { imagesReader } from 'excel-forge/images';
import { chartsReader } from 'excel-forge/charts';
import { filtersReader } from 'excel-forge/filters';
import { sparklinesReader } from 'excel-forge/sparklines';
import { shapesReader } from 'excel-forge/shapes';
import { chartExReader } from 'excel-forge/chartex';
import { cellImagesReader } from 'excel-forge/cell-images';
import * as S from './small';
import { largeImport, largeOrders, largeStyledReport, streamingExport } from './huge';
import { companyLogo, inventoryAlert, performanceReport, productCatalog } from './visual';
import { dashboard, monthlyRevenue, productPerformance, salesChart } from './charts';
import { advancedCharts, collaboration, encryptedWorkbook, modernCharts, modernFormulas, pivotReport } from './advanced';
import { CATALOG } from './catalog';
import type { TemplateMeta } from './catalog';

export type { Category, TemplateMeta } from './catalog';

export interface TemplateDef extends TemplateMeta {
  /** Huge templates accept a row count override. */
  readonly build?: (rows?: number) => Workbook;
  /** Alternative to `build`: produce the bytes directly (streaming writer). */
  readonly stream?: (rows?: number) => Promise<Uint8Array>;
}

/** All reader features, for previews and round-trip checks. */
export const ALL_READERS: readonly ReaderFeature[] = [
  validationReader, tablesReader, protectionReader, printReader, conditionalFormattingReader, notesReader, imagesReader,
  chartsReader, filtersReader, sparklinesReader, shapesReader, chartExReader, cellImagesReader,
];

const BUILDERS: Readonly<Record<string, Pick<TemplateDef, 'build' | 'stream'>>> = {
  '01': { build: S.basicWorkbook },
  '02': { build: S.multipleSheets },
  '03': { build: S.customerList },
  '04': { build: S.productList },
  '05': { build: S.styledReport },
  '06': { build: S.financialReport },
  '07': { build: S.invoice },
  '08': { build: S.employeeReport },
  '09': { build: S.salesCalculation },
  '10': { build: S.expenseCalculation },
  '11': { build: S.monthlySummary },
  '12': { build: S.dashboardData },
  '13': { build: S.salesTable },
  '14': { build: S.inventoryTable },
  '15': { build: S.employeeTable },
  '16': { build: S.dataValidation },
  '17': { build: S.dropdownForm },
  '18': { build: performanceReport },
  '19': { build: inventoryAlert },
  '20': { build: companyLogo },
  '21': { build: productCatalog },
  '22': { build: salesChart },
  '23': { build: monthlyRevenue },
  '24': { build: productPerformance },
  '25': { build: dashboard },
  '26': { build: S.freezeFilterReport },
  '27': { build: S.hiddenSheet },
  '28': { build: S.protectedSheet },
  '29': { build: S.printableReport },
  '30': { build: S.namedRanges },
  '31': { build: (n = 10_000) => largeOrders(n, '10k') },
  '32': { build: (n = 100_000) => largeOrders(n, '100k') },
  '33': { build: (n = 50_000) => largeStyledReport(n) },
  '34': { stream: (n = 250_000) => streamingExport(n) },
  '35': { build: (n = 200_000) => largeImport(n) },
  '36': { build: advancedCharts },
  '37': { build: modernCharts },
  '38': { build: () => pivotReport() },
  '39': { build: collaboration },
  '40': { build: modernFormulas },
  '41': { stream: encryptedWorkbook },
};

export const TEMPLATES: readonly TemplateDef[] = CATALOG.map((m) => ({ ...m, ...BUILDERS[m.id] }));

/** Planned templates that need modules not built yet (reported, never faked). */
export const PENDING_TEMPLATES: readonly { readonly file: string; readonly needs: string }[] = [];