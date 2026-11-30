/**
 * Template metadata only (no builder code), so the page bundle stays small. Builders live in
 * ./index.ts, which only the Web Worker and the tests import.
 */
export type Category = 'Basics' | 'Styling' | 'Formulas' | 'Tables' | 'Validation' | 'Visual' | 'Charts' | 'Advanced' | 'Layout & protection' | 'Large data';

export interface TemplateMeta {
  /** "01" … — matches the planned template list. */
  readonly id: string;
  readonly file: string;
  readonly title: string;
  readonly category: Category;
  readonly size: 'small' | 'huge';
  /** Data rows (approximate for multi-sheet workbooks). */
  readonly rows: number;
  readonly features: readonly string[];
  readonly description: string;
}

export const CATALOG: readonly TemplateMeta[] = [
  { id: '01', file: '01-basic-workbook.xlsx', title: 'Basic workbook', category: 'Basics', size: 'small', rows: 17, features: ['all value types', 'number formats', 'hyperlinks', 'rich text'], description: 'Every cell value type with its number format.' },
  { id: '02', file: '02-multiple-sheets.xlsx', title: 'Multiple sheets', category: 'Basics', size: 'small', rows: 280, features: ['4 sheets', 'tab colors', 'cross-sheet formulas'], description: 'Customers, products and orders with a summary of cross-sheet formulas.' },
  { id: '03', file: '03-customer-list.xlsx', title: 'Customer list', category: 'Basics', size: 'small', rows: 250, features: ['mailto links', 'dates', 'currency', 'freeze', 'filter'], description: '250 customers with contact links and lifetime value.' },
  { id: '04', file: '04-product-list.xlsx', title: 'Product list', category: 'Basics', size: 'small', rows: 150, features: ['margin %', 'IF', 'stock value'], description: '150 products with margin and reorder formulas.' },
  { id: '05', file: '05-styled-report.xlsx', title: 'Styled report', category: 'Styling', size: 'small', rows: 6, features: ['merged title', 'fills', 'gradients', 'borders', 'rotation', 'rich text'], description: 'Regional sales report plus a style showcase column.' },
  { id: '06', file: '06-financial-report.xlsx', title: 'Financial report', category: 'Styling', size: 'small', rows: 12, features: ['P&L', 'red negatives', 'margins', 'landscape print'], description: '12-month profit and loss statement with margin formulas.' },
  { id: '07', file: '07-invoice.xlsx', title: 'Invoice', category: 'Styling', size: 'small', rows: 8, features: ['invoice layout', 'ROUND', 'tax', 'print area'], description: 'Printable invoice with line items, tax and total due.' },
  { id: '08', file: '08-employee-report.xlsx', title: 'Employee report', category: 'Styling', size: 'small', rows: 180, features: ['COUNTIF', 'AVERAGEIF', 'SUMIF', 'COUNTIFS'], description: '180 employees with a department summary.' },
  { id: '09', file: '09-sales-calculation.xlsx', title: 'Sales calculation', category: 'Formulas', size: 'small', rows: 300, features: ['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'IF', 'AND', 'OR', 'NOT', 'ROUND'], description: '300 order lines with per-row and summary formulas.' },
  { id: '10', file: '10-expense-calculation.xlsx', title: 'Expense calculation', category: 'Formulas', size: 'small', rows: 400, features: ['SUMIF', 'COUNTIF', 'COUNTIFS', 'share %'], description: '400 expenses summarised by category.' },
  { id: '11', file: '11-monthly-summary.xlsx', title: 'Monthly summary', category: 'Formulas', size: 'small', rows: 36, features: ['growth %', 'running YTD', 'net adds', 'sparklines'], description: '36 months of revenue, margin and customer metrics.' },
  { id: '12', file: '12-dashboard-data.xlsx', title: 'Dashboard data', category: 'Formulas', size: 'small', rows: 500, features: ['INDEX/MATCH', 'VLOOKUP', 'HLOOKUP', 'LEFT/RIGHT/MID/LEN', 'CONCAT', 'TODAY', 'NOW'], description: 'KPI sheet of live lookups over 500 orders.' },
  { id: '13', file: '13-sales-table.xlsx', title: 'Sales table', category: 'Tables', size: 'small', rows: 120, features: ['table', 'totals row', 'TableStyleMedium2'], description: 'Excel table with sum/average totals.' },
  { id: '14', file: '14-inventory-table.xlsx', title: 'Inventory table', category: 'Tables', size: 'small', rows: 100, features: ['banded columns', 'first column', 'count/sum totals'], description: 'Inventory table with stock status formulas.' },
  { id: '15', file: '15-employee-table.xlsx', title: 'Employee table', category: 'Tables', size: 'small', rows: 60, features: ['table below a title', 'min/average/max totals'], description: 'Team directory table starting at row 3.' },
  { id: '16', file: '16-data-validation.xlsx', title: 'Data validation', category: 'Validation', size: 'small', rows: 7, features: ['list', 'whole', 'decimal', 'date', 'time', 'text length', 'custom'], description: 'One cell per validation rule type with messages.' },
  { id: '17', file: '17-dropdown-form.xlsx', title: 'Dropdown form', category: 'Validation', size: 'small', rows: 50, features: ['named-range dropdowns', 'hidden lists sheet', 'VLOOKUP'], description: 'Order entry form with dropdowns fed from a hidden sheet.' },
  { id: '18', file: '18-performance-report.xlsx', title: 'Performance report', category: 'Visual', size: 'small', rows: 40, features: ['data bars', 'color scale', 'icon sets', 'top 5', 'expression rule', 'notes'], description: 'Sales attainment with live conditional formatting.' },
  { id: '19', file: '19-inventory-alert.xlsx', title: 'Inventory alert', category: 'Visual', size: 'small', rows: 120, features: ['row highlight rules', 'duplicates', 'contains text', 'last 7 days'], description: 'Stock board: out of stock, low stock and duplicate SKUs flagged.' },
  { id: '20', file: '20-company-logo.xlsx', title: 'Company logo', category: 'Visual', size: 'small', rows: 5, features: ['PNG logo', 'cell anchor', 'absolute anchor', 'alt text'], description: 'Letterhead with an embedded logo above a summary table.' },
  { id: '21', file: '21-product-catalog.xlsx', title: 'Product catalog', category: 'Visual', size: 'small', rows: 40, features: ['40 thumbnails', 'per-row anchors', 'image deduplication'], description: 'Catalog with one thumbnail per product row.' },
  { id: '22', file: '22-sales-chart.xlsx', title: 'Sales chart', category: 'Charts', size: 'small', rows: 5, features: ['clustered column', 'pie with % labels', 'cached values'], description: 'Regional sales with a column chart and a pie chart.' },
  { id: '23', file: '23-monthly-revenue.xlsx', title: 'Monthly revenue', category: 'Charts', size: 'small', rows: 12, features: ['smooth line', 'stacked area', 'axis number formats'], description: 'Year-over-year revenue trend and stacked cost/profit.' },
  { id: '24', file: '24-product-performance.xlsx', title: 'Product performance', category: 'Charts', size: 'small', rows: 15, features: ['horizontal bar', 'scatter', 'data bars', 'axis titles'], description: 'Top sellers and price vs volume.' },
  { id: '25', file: '25-dashboard.xlsx', title: 'Dashboard', category: 'Charts', size: 'small', rows: 19, features: ['KPI tiles', '4 charts', 'doughnut', 'logo'], description: 'Executive dashboard: KPIs, four charts and a logo over a data sheet.' },
  { id: '26', file: '26-freeze-filter-report.xlsx', title: 'Freeze & filter report', category: 'Layout & protection', size: 'small', rows: 1500, features: ['freeze rows+cols', 'AutoFilter', 'zoom'], description: '1,500 orders with frozen panes and filter buttons.' },
  { id: '27', file: '27-hidden-sheet.xlsx', title: 'Hidden sheet', category: 'Layout & protection', size: 'small', rows: 12, features: ['hidden', 'very hidden', 'lookups into hidden data'], description: 'Quote that reads rates from hidden and very hidden sheets.' },
  { id: '28', file: '28-protected-sheet.xlsx', title: 'Protected sheet', category: 'Layout & protection', size: 'small', rows: 7, features: ['sheet protection', 'unlocked inputs', 'workbook structure lock'], description: 'Budget form: only yellow cells are editable (password: demo).' },
  { id: '29', file: '29-printable-report.xlsx', title: 'Printable report', category: 'Layout & protection', size: 'small', rows: 300, features: ['landscape A4', 'fit to width', 'header/footer', 'print titles', 'page breaks'], description: 'Order report set up for printing.' },
  { id: '30', file: '30-named-ranges.xlsx', title: 'Named ranges', category: 'Layout & protection', size: 'small', rows: 24, features: ['workbook names', 'sheet-scoped names', 'names in formulas'], description: 'Same name on two sheets, plus workbook-wide inputs.' },
  { id: '31', file: '31-10k-rows.xlsx', title: '10k rows', category: 'Large data', size: 'huge', rows: 10_000, features: ['12 columns', 'formats', 'freeze', 'filter'], description: '10,000 orders.' },
  { id: '32', file: '32-100k-rows.xlsx', title: '100k rows', category: 'Large data', size: 'huge', rows: 100_000, features: ['1.2M cells', 'formats', 'freeze', 'filter'], description: '100,000 orders.' },
  { id: '33', file: '33-large-styled-report.xlsx', title: 'Large styled report', category: 'Large data', size: 'huge', rows: 50_000, features: ['every cell styled', 'banding', 'status colours', 'formula per row'], description: '50,000 styled rows; style interning keeps ~20 style records.' },
  { id: '34', file: '34-streaming-export.xlsx', title: 'Streaming export', category: 'Large data', size: 'huge', rows: 250_000, features: ['streaming writer', 'constant memory', 'inline strings'], description: '250,000 rows written row-by-row to a ZIP stream — memory stays flat.' },
  { id: '36', file: '36-advanced-charts.xlsx', title: 'Advanced charts', category: 'Advanced', size: 'small', rows: 12, features: ['combo chart', 'secondary axis', 'radar', 'bubble', 'stock OHLC'], description: 'Revenue columns with a margin line on a second axis, plus radar, bubble and candlestick charts.' },
  { id: '37', file: '37-excel-2016-charts.xlsx', title: 'Excel 2016+ charts', category: 'Advanced', size: 'small', rows: 80, features: ['waterfall', 'treemap', 'sunburst', 'funnel', 'histogram', 'pareto', 'box & whisker'], description: 'Every chartEx type; older Excel shows a placeholder box.' },
  { id: '38', file: '38-pivot-report.xlsx', title: 'Pivot report', category: 'Advanced', size: 'small', rows: 2_000, features: ['pivot tables', 'row/column fields', 'report filter', 'sum/avg/max'], description: 'Three pivot tables over 2,000 sales rows, refreshed by Excel on open.' },
  { id: '39', file: '39-review-workbook.xlsx', title: 'Review workbook', category: 'Advanced', size: 'small', rows: 5, features: ['named styles', 'checkboxes', 'threaded comments', 'shapes', 'text box'], description: 'Budget review using gallery styles (Good/Bad/Input), checkbox cells and comment threads.' },
  { id: '40', file: '40-modern-formulas.xlsx', title: 'Modern formulas', category: 'Advanced', size: 'small', rows: 200, features: ['images in cells', 'shared formulas', 'dynamic arrays', 'durations'], description: 'Product photos placed in cells, a filled formula column, spilling SORT/UNIQUE and [h]:mm times.' },
  { id: '41', file: '41-encrypted.xlsx', title: 'Encrypted workbook', category: 'Advanced', size: 'small', rows: 4, features: ['password to open', 'AES-256'], description: 'Opens in Excel with the password "demo".' },
  { id: '35', file: '35-large-import.xlsx', title: 'Large import file', category: 'Large data', size: 'huge', rows: 200_000, features: ['2M cells', 'reader benchmark input'], description: '200,000 raw rows to test reading.' },
];