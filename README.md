<div align="center">

<img src="./.github/assets/banner.svg" alt="excel-forge — read, write and calculate Excel files. Fast, small, zero dependencies." width="100%">

**The fast, tiny, zero-dependency Excel library for Node.js and browsers.**

![dependencies](https://img.shields.io/badge/dependencies-0-brightgreen)
![types](https://img.shields.io/badge/types-TypeScript-blue)
![tests](https://img.shields.io/badge/tests-309%20passing-brightgreen)
![license](https://img.shields.io/badge/license-MIT-lightgrey)

[Install](#-install) · [Quick start](#-quick-start) · [Compare](#-how-it-compares) · [Common tasks](#-common-tasks) · [Usage](#-usage) · [Templates](#-ready-made-templates) · [Contributing](#-contributing)

</div>

---

## ✨ Why excel-forge?

<table align="center">
<tr>
<td align="center" width="33%"><h3>🚀 6.7×</h3>faster writes<br><sub>than ExcelJS</sub></td>
<td align="center" width="33%"><h3>🪶 7 KB</h3>smallest bundle<br><sub>ExcelJS is 276 KB</sub></td>
<td align="center" width="33%"><h3>📦 0</h3>dependencies<br><sub>nothing extra to install</sub></td>
</tr>
</table>

<table>
<tr>
<td width="50%" valign="top">

**⚡ Fast**<br>
4.7× faster reads and 6.7× faster writes than ExcelJS — the fastest of 10 libraries we measured.

</td>
<td width="50%" valign="top">

**🧠 Low memory**<br>
Writes 100,000 rows with 11× less memory than ExcelJS. Huge files can stream.

</td>
</tr>
<tr>
<td valign="top">

**🧩 Import what you need**<br>
28 small entry points. Use charts only if you need charts — the rest stays out of your app.

</td>
<td valign="top">

**🧮 Real formulas**<br>
A built-in engine with 245 Excel functions gives you results without opening Excel.

</td>
</tr>
<tr>
<td valign="top">

**🧰 Full Excel features**<br>
Styles, charts, pivot tables, comments, images and more — the most complete of the 10 libraries we compared.

</td>
<td valign="top">

**🔒 Safe**<br>
Password-protected files (AES-256), no `eval`, and protection against broken or harmful files.

</td>
</tr>
<tr>
<td valign="top">

**🌍 Runs anywhere**<br>
Node.js 20.19+, modern browsers and Web Workers — the same code everywhere.

</td>
<td valign="top">

**✅ Excel-verified**<br>
All 41 demo workbooks open in Microsoft Excel with no repair prompt. 309 tests pass.

</td>
</tr>
</table>

---

## 📥 Install

```bash
npm install excel-forge
```

---

## 🚀 Quick start

**Create a file**

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';

const wb = createWorkbook();
const ws = wb.addWorksheet('Sales');

ws.addRow(['Product', 'Qty', 'Price', 'Total']);
ws.addRow(['Keyboard', 2, 49.5, { formula: 'B2*C2' }]);
ws.addRow(['Mouse', 5, 19.9, { formula: 'B3*C3' }]);

ws.getRow(1).style = { font: { bold: true } };
ws.getColumn('A').width = 20;
ws.freeze({ rows: 1 }); // keep the header visible

const bytes = await writeXlsx(wb); // the .xlsx file
```

**Open a file**

```ts
import { readXlsx } from 'excel-forge/reader';

const wb = await readXlsx(bytes);
const ws = wb.getWorksheet('Sales');

console.log(ws?.getCell('A2').value); // "Keyboard"
```

**Only need plain rows? Use the 7 KB rows API**

The rows API is a smaller, faster way to work with simple tables of values.

```ts
import { writeRows, readRows } from 'excel-forge/rows';

const file = await writeRows([
  {
    name: 'People',
    rows: [['Name', 'Age'], ['Ada', 36], ['Linus', 29]],
  },
]);

const [sheet] = await readRows(file, { sheet: 0 });
console.log(sheet.rows);
// [['Name', 'Age'], ['Ada', 36], ['Linus', 29]]
```

---

## 🆚 How it compares

| Feature | excel-forge | ExcelJS | SheetJS | hucre |
|---|:-:|:-:|:-:|:-:|
| Read & write | ✅ | ✅ | ✅ | ✅ |
| Styles | ✅ | ✅ | ❌ | ✅ |
| Formula engine | ✅ | ❌ | ❌ | ❔ |
| Charts | ✅ | ❌ | ❌ | ✅ |
| Modern charts | ✅ | ❌ | ❌ | ❔ |
| Pivot tables | ✅ | ❌ | ❌ | 🟡 |
| Images | ✅ | ✅ | ❌ | ✅ |
| Cell pictures | ✅ | 🟡 | ❌ | 🟡 |
| Comment threads | ✅ | ❌ | ✅ | 🟡 |
| Sparklines | ✅ | ❌ | ❌ | ✅ |
| Passwords | ✅ | ❌ | 🟡 | 🟡 |
| Streaming | ✅ | ✅ | ❌ | ✅ |
| .xls / .ods | ✅ | ❌ | ✅ | 🟡 |
| Zero deps | ✅ | ❌ | ❌ | ✅ |
| No eval (CSP) | ✅ | ❌ | ✅ | ✅ |

<sub>✅ yes · 🟡 partly · ❌ no · ❔ not checked. Marks for other libraries come from reading their published
source code in November 2026 — see [docs/COMPARISON.md](./docs/COMPARISON.md) for all 85 features and 10 libraries.</sub>

---

## ⚡ Performance

Every library got the same data: 100,000 rows × 12 columns (1.2 million cells).
**rows API** is the plain-values API shown above.

### Write 100,000 rows

| Library | Time | Memory |
|---|---:|---:|
| **excel-forge · rows API** | **1.79 s** | **90 MB** |
| **excel-forge** | **1.96 s** | **128 MB** |
| hucre | 2.60 s | 386 MB |
| @office-kit/xlsx | 4.99 s | 198 MB |
| SheetJS | 7.66 s | 405 MB |
| ExcelJS | 13.14 s | 1,406 MB |

### Read 100,000 rows

| Library | Time | Memory |
|---|---:|---:|
| **excel-forge · rows API** | **0.89 s** | **156 MB** |
| **excel-forge** | **1.00 s** | **201 MB** |
| hucre | 1.85 s | 223 MB |
| ExcelJS | 4.68 s | 860 MB |
| SheetJS | 5.07 s | 408 MB |
| @office-kit/xlsx | 11.12 s | 312 MB |

<details>
<summary><b>How much faster than each library?</b></summary>

| Compared with | Write | Read |
|---|---:|---:|
| ExcelJS | 6.7× | 4.7× |
| xlsx-populate | 5.8× | 9.1× |
| SheetJS | 3.9× | 5.1× |
| write-excel-file | 3.5× | — |
| xlsx-js-style | 3.2× | — |
| excel-bridge | 3.1× | 3.6× |
| @office-kit/xlsx | 2.6× | 11.1× |
| hucre | 1.3× | 1.9× |

</details>

> Measured on Windows 11 with Node.js 26, median of 5 runs, each library in a fresh process.
> Full results: [docs/COMPARISON.md](./docs/COMPARISON.md).

---

## 🪶 Size

### In the browser (minified + gzip)

| Library | Write | Read |
|---|---:|---:|
| **excel-forge · rows API** | **7.3 KB** | **10.3 KB** |
| **excel-forge** | **25.8 KB** | **28.0 KB** |
| hucre | 49.1 KB | 43.6 KB |
| @office-kit/xlsx | 66.1 KB | 83.5 KB |
| SheetJS | 99.3 KB | 119.4 KB |
| ExcelJS | 276.4 KB | 276.4 KB |

### On your disk after `npm install`

| Library | Total size | Extra packages |
|---|---:|---:|
| **excel-forge** | **1.4 MB** | **none** |
| hucre | 2.8 MB | none |
| @office-kit/xlsx | 4.9 MB | 3 |
| SheetJS | 13.4 MB | 8 |
| ExcelJS | 33.3 MB | 169 |

---

## 🧰 Features

**The most complete feature set** of the 10 Excel libraries we compared.

| Area | What you get |
|---|---|
| 📄 Cells | text, numbers, dates, true/false, errors, rich text, links |
| 🎨 Styles | fonts, colours, gradients, borders, alignment, number formats, 48 built-in styles |
| 🧮 Formulas | formulas with saved results, shared and array formulas, dynamic arrays, calculation engine |
| 📊 Charts | column, bar, line, area, pie, doughnut, scatter, radar, bubble, stock, combo |
| 📈 Modern charts | waterfall, treemap, sunburst, funnel, histogram, pareto, box & whisker |
| 🔄 Pivot tables | rows, columns, filters, sum, count, average, max, min… |
| 📋 Tables | styled tables with filter buttons and totals rows |
| ✔️ Validation | dropdown lists, number, date and text-length rules, custom rules |
| 🌈 Conditional formats | colour scales, data bars, icon sets, rules, top 10, duplicates |
| 💬 Comments | notes and comment threads with replies |
| 🖼️ Images | floating pictures and pictures inside cells |
| 🔷 Shapes | ready-made shapes and text boxes |
| ✨ Sparklines | tiny line, column and win/loss charts inside cells |
| 🔒 Security | password to open (AES-256), sheet and workbook protection |
| 🖨️ Printing | page setup, margins, headers and footers, print area, page breaks |
| 🌊 Streaming | write and read huge files with very little memory |
| 📁 Formats | .xlsx, .xltx, .xlsm; read .xls, .xlsb, .ods; write .ods; CSV |

---

## 📚 Examples

Tap an example to open it.

<details>
<summary><b>🎨 Styles</b></summary>

```ts
ws.getCell('A1').style = {
  font: { bold: true, color: '#FFFFFF', size: 14 },
  fill: { type: 'solid', color: '#4472C4' },
  alignment: { horizontal: 'center' },
  border: {
    bottom: { style: 'thin', color: '#000000' },
  },
  numFmt: '#,##0.00',
};
ws.mergeCells('A1:D1');
```

</details>

<details>
<summary><b>🧮 Calculate formulas</b></summary>

```ts
import {
  evaluateWorkbook,
  evaluateFormula,
} from 'excel-forge/formula';

// fill in the result of every formula
evaluateWorkbook(wb);
console.log(ws.getCell('D2').value);
// { formula: 'B2*C2', result: 99 }

evaluateFormula(wb, 'Sales', 'SUM(B2:B3)'); // 7
```

245 functions, including XLOOKUP, FILTER, SORT, UNIQUE, LET, TEXTJOIN and SUMIFS —
checked against real Excel results.

</details>

<details>
<summary><b>📊 Charts</b></summary>

```ts
import { addChart } from 'excel-forge/charts';

addChart(ws, {
  type: 'column',
  title: 'Quantity by product',
  anchor: 'F2',
  series: [{
    name: 'Qty',
    categories: 'Sales!$A$2:$A$3',
    values: 'Sales!$B$2:$B$3',
  }],
});
```

</details>

<details>
<summary><b>🔄 Pivot tables</b></summary>

```ts
import { addPivotTable } from 'excel-forge/pivots';

const report = wb.addWorksheet('Report');
addPivotTable(report, {
  source: 'Sales!$A$1:$D$3',
  anchor: 'A3',
  rows: ['Product'],
  values: [{ field: 'Qty', summary: 'sum' }],
});
```

</details>

<details>
<summary><b>📋 Tables, dropdowns and colour rules</b></summary>

```ts
import { addTable } from 'excel-forge/tables';
import { addDataValidation } from 'excel-forge/validation';
import {
  addConditionalFormat,
} from 'excel-forge/conditional-formatting';

addTable(ws, { name: 'SalesTable', ref: 'A1:D3' });

// only whole numbers from 0 to 1000
addDataValidation(ws, 'B2:B100', {
  type: 'whole',
  operator: 'between',
  formula1: 0,
  formula2: 1000,
});

// a bar inside each price cell
addConditionalFormat(ws, 'C2:C100', {
  type: 'dataBar',
  color: '#638EC6',
});
```

</details>

<details>
<summary><b>💬 Comments</b></summary>

```ts
import {
  addNote,
  addThreadedComment,
} from 'excel-forge/comments';

addNote(ws, 'A2', 'Best seller');

addThreadedComment(ws, 'C3', {
  author: 'Ada',
  text: 'Can we lower this price?',
  replies: [
    { author: 'Linus', text: 'Yes, from next month.' },
  ],
});
```

</details>

<details>
<summary><b>🔒 Password protection</b></summary>

```ts
const locked = await writeXlsx(wb, {
  password: 'secret',
});

const opened = await readXlsx(locked, {
  password: 'secret',
});
```

</details>

<details>
<summary><b>🌊 Huge files (streaming)</b></summary>

```ts
import {
  createStreamingWriter,
  streamRows,
} from 'excel-forge/streaming';

const writer = createStreamingWriter();
writer.addWorksheet('Big');
for (let i = 1; i <= 1_000_000; i++) {
  await writer.addRow([i, `Item ${i}`]);
}
const file = await writer.finalize();

// read back one row at a time
for await (const { row, values } of streamRows(file)) {
  console.log(row, values);
}
```

</details>

<details>
<summary><b>🌐 Download in the browser · 🟢 Save in Node.js</b></summary>

```ts
// Browser
import { downloadWorkbook } from 'excel-forge/browser';
await downloadWorkbook(bytes, 'report.xlsx');
```

```ts
// Node.js
import {
  readXlsxFile,
  writeXlsxFile,
} from 'excel-forge/node';

await writeXlsxFile(wb, 'report.xlsx');
const again = await readXlsxFile('report.xlsx');
```

</details>

<details>
<summary><b>📁 CSV and older Excel files</b></summary>

```ts
import { worksheetToCsv } from 'excel-forge/csv';
import { readSpreadsheet } from 'excel-forge/legacy';

const csv = worksheetToCsv(ws);

// works with .xlsx, .xls, .xlsb and .ods
const old = await readSpreadsheet(fileBytes);
```

</details>

---

## 🍳 Common tasks

Short, copy-ready answers to the questions people ask most.

<details>
<summary><b>📤 Open a file the user picks (browser)</b></summary>

```ts
import { readFileBytes } from 'excel-forge/browser';
import { readXlsx } from 'excel-forge/reader';

// <input type="file" id="file" accept=".xlsx">
const input = document.querySelector('#file');

input.addEventListener('change', async () => {
  const bytes = await readFileBytes(input.files[0]);
  const wb = await readXlsx(bytes);
  console.log(wb.worksheets.map((s) => s.name));
});
```

Works the same with drag-and-drop: pass the dropped `File` to `readFileBytes`.

</details>

<details>
<summary><b>🌐 Open a file from a URL</b></summary>

```ts
import { readXlsx } from 'excel-forge/reader';

const res = await fetch('/reports/sales.xlsx');
const wb = await readXlsx(await res.arrayBuffer());
```

</details>

<details>
<summary><b>✏️ Edit an existing file</b></summary>

```ts
const wb = await readXlsx(bytes);
const ws = wb.getWorksheet('People');

ws.getCell('B2').value = 37;            // change a cell
ws.addRow(['Grace', 85, 'New York']);   // add a row

const updated = await writeXlsx(wb);
```

Styles, formulas and sheets you did not touch are kept.

</details>

<details>
<summary><b>🧾 Turn JSON into a sheet</b></summary>

```ts
const people = [
  { name: 'Ada', age: 36, city: 'London' },
  { name: 'Linus', age: 29, city: 'Helsinki' },
];

const wb = createWorkbook();
const ws = wb.addWorksheet('People');

ws.addRow(['Name', 'Age', 'City']);
ws.addRows(people.map((p) => [p.name, p.age, p.city]));

const bytes = await writeXlsx(wb);
```

</details>

<details>
<summary><b>⚛️ Use with React</b></summary>

```tsx
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { downloadWorkbook } from 'excel-forge/browser';

export function ExportButton({ rows }) {
  async function exportFile() {
    const wb = createWorkbook();
    wb.addWorksheet('Data').addRows(rows);
    await downloadWorkbook(await writeXlsx(wb), 'data.xlsx');
  }
  return <button onClick={exportFile}>Download Excel</button>;
}
```

The same code works in Vue, Svelte, Angular or plain JavaScript —
the library has no framework code.

</details>

<details>
<summary><b>🚨 Handle errors</b></summary>

Every error has a `code` you can check:

```ts
try {
  const wb = await readXlsx(bytes, { password });
} catch (err) {
  if (err.code === 'ENCRYPTED_OR_LEGACY') {
    // needs a password
  } else if (err.code === 'INVALID_VALUE') {
    // wrong password
  } else if (err.code === 'INVALID_FILE') {
    // not Excel, or damaged
  }
}
```

</details>

---

## 🔁 Switching from ExcelJS or SheetJS

Most code maps one to one.

<details>
<summary><b>From ExcelJS</b></summary>

Red lines are ExcelJS, green lines are excel-forge, unmarked lines stay the same.

```diff
- const wb = new ExcelJS.Workbook();
+ const wb = createWorkbook();

  const ws = wb.addWorksheet('Sales');
  ws.addRow(['Product', 'Qty']);
  ws.mergeCells('A1:B1');

- ws.getCell('A1').font = { bold: true };
+ ws.getCell('A1').style = { font: { bold: true } };

- ws.views = [{ state: 'frozen', ySplit: 1 }];
+ ws.freeze({ rows: 1 });

- const bytes = await wb.xlsx.writeBuffer();
+ const bytes = await writeXlsx(wb);

- await wb.xlsx.load(data);
+ const wb2 = await readXlsx(data);

- await wb.xlsx.writeFile('report.xlsx');
+ await writeXlsxFile(wb, 'report.xlsx');
```

</details>

<details>
<summary><b>From SheetJS</b></summary>

Red lines are SheetJS, green lines are excel-forge.

```diff
- const wb = XLSX.read(data);
- const rows = XLSX.utils.sheet_to_json(
-   wb.Sheets[wb.SheetNames[0]], { header: 1 });
+ const [{ rows }] = await readRows(data);

- const ws = XLSX.utils.aoa_to_sheet(rows);
- const wb = XLSX.utils.book_new();
- XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
- const bytes = XLSX.write(wb, { type: 'array' });
+ const bytes = await writeRows([{ name: 'Sheet1', rows }]);

- XLSX.writeFile(wb, 'report.xlsx');  // browser
+ await downloadWorkbook(bytes, 'report.xlsx');
```

</details>

---

## 🌍 Browser support & TypeScript

| Where | Works on |
|---|---|
| 🟢 Node.js | 20.19 and newer |
| 🌐 Browsers | any modern browser with `CompressionStream` — Chrome & Edge 80+, Firefox 113+, Safari 16.4+ |
| 🧵 Web Workers | yes — keeps big exports off the main thread |
| 🔷 TypeScript | types are built in, nothing extra to install |

---

## 📘 Usage

The complete guide to every part of the library — each function, option and value, with a working example.
Tap a topic to open it.

- **[🧱 Core: workbooks, sheets and cells](#-core-workbooks-sheets-and-cells)** — createWorkbook(options) · Workbook · Worksheet · Row, Column and Cell · Cell values · Dates, times and durations · fillFormula · Styles · Addresses · Errors
- **[💾 Reading and writing files](#-reading-and-writing-files)** — writeXlsx · readXlsx · Rows API · Streaming · CSV · Number formats · Browser and Node helpers · Other formats · Encryption · Pass-through
- **[🧩 Feature modules](#-feature-modules)** — Tables · Data validation · Conditional formatting · Comments and notes · Images · Cell images · Charts · Excel 2016+ charts · Shapes and text boxes · Sparklines · Filters · Protection · Printing · Pivot tables · Named styles and checkboxes · Formula engine

### 🧱 Core: workbooks, sheets and cells

The core model lives in the main entry `excel-forge`. It holds a whole spreadsheet in memory: a **workbook** (the file) contains **worksheets** (the tabs), and each worksheet holds **rows**, **columns** and **cells**. Saving and loading files happens in `excel-forge/writer` and `excel-forge/reader`.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';

const wb = createWorkbook({ creator: 'Ana' });
const ws = wb.addWorksheet('Sales');

ws.addRow(['Product', 'Qty', 'Price']);
ws.addRow(['Apples', 3, 1.25]);
ws.getCell('D2').value = { formula: 'B2*C2' };

const bytes = await writeXlsx(wb); // Uint8Array
```

<details>
<summary><b>📘 createWorkbook(options)</b> — start a new, empty workbook</summary>

`createWorkbook(options?)` returns a `Workbook`. `new Workbook(options?)` does the same thing. Every option is optional.

| Option | What it does |
|---|---|
| `date1904`<br><sub>Default: `false`</sub> | Use the 1904 date system (older Mac files). `false` uses the 1900 system. |
| `dateMode`<br><sub>Default: `'utc'`</sub> | How a JS `Date` maps to an Excel date: `'utc'` reads its UTC parts, `'local'` its local-time parts. |
| `creator` | Author shown in File → Info. `string` |
| `lastModifiedBy` | Last editor's name. `string` |
| `title` | Document title. `string` |
| `subject` | Document subject. `string` |
| `keywords` | Tags. `string` |
| `description` | Comments field. `string` |
| `category` | Category. `string` |
| `company` | Company. `string` |
| `manager` | Manager. `string` |
| `created`<br><sub>Default: write time</sub> | Creation time. `Date` |
| `modified`<br><sub>Default: write time</sub> | Last-saved time. `Date` |
| `custom` | Custom properties (File → Info → Properties → Advanced → Custom). `Record<string, string \| number \| boolean \| Date>` |

Everything except `date1904` and `dateMode` becomes `wb.properties`. Add at least one visible sheet before saving.

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook({
  title: 'Q3 report',
  creator: 'Ana',
  company: 'Acme',
  created: new Date('2024-07-01T09:00:00Z'),
  custom: { Approved: true, Version: 3 },
  date1904: false,
  dateMode: 'utc',
});

console.log(wb.properties.title); // 'Q3 report'
console.log(wb.dateMode);         // 'utc'
```

</details>

<details>
<summary><b>📗 Workbook</b> — the file: its sheets, names and settings</summary>

**Properties**

| Property | What it does |
|---|---|
| `worksheets`<br><sub>Default: `[]`</sub> | All sheets in tab order (array of `Worksheet`). |
| `activeSheet`<br><sub>Default: `0`</sub> | 0-based index of the tab shown when the file opens. |
| `properties`<br><sub>Default: from options</sub> | Document properties (`DocumentProperties`, same fields as the options above). Edit freely. |
| `calc`<br><sub>Default: `{ fullCalcOnLoad: true }`</sub> | `fullCalcOnLoad: true` asks Excel to recalculate every formula when the file opens. |
| `date1904`<br><sub>Default: `false`</sub> | 1904 date system on/off. |
| `dateMode`<br><sub>Default: `'utc'`</sub> | `'utc'` or `'local'` (see Dates). |
| `definedNames`<br><sub>Default: `[]`</sub> | All named ranges and constants (array of `DefinedName`). |
| `protection`<br><sub>Default: `undefined`</sub> | Workbook structure lock (`WorkbookProtection`, see below). |
| `vbaProject`<br><sub>Default: `undefined`</sub> | Macro code (`Uint8Array`) kept from a read `.xlsm`. When set, the writer makes a macro-enabled file: save it as `.xlsm`. |
| `styles`<br><sub>Default: new pool</sub> | The shared style pool (see Styles → advanced). |

**Sheet methods**

| Method | What it does |
|---|---|
| `addWorksheet(name?, options?)`<br><sub>Returns: `Worksheet`</sub> | Adds a sheet at the end. With no name you get `Sheet1`, `Sheet2`… |
| `getWorksheet(nameOrPos)`<br><sub>Returns: `Worksheet \| undefined`</sub> | Finds a sheet by name (any letter case) or by 1-based position. |
| `removeWorksheet(sheetOrName)`<br><sub>Returns: `void`</sub> | Removes a sheet and the names scoped to it. Keeps `activeSheet` in range. |
| `moveWorksheet(sheet, index)`<br><sub>Returns: `void`</sub> | Moves a sheet to a 0-based tab position. |
| `assertSheetName(name, self?)`<br><sub>Returns: `void`</sub> | Throws if `name` is an invalid or taken sheet name. |

Sheet names: 1–31 characters, without `: \ / ? * [ ]`, without an apostrophe at the start or end, different from `History`, and unique (letter case ignored).

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const a = wb.addWorksheet();          // 'Sheet1'
const b = wb.addWorksheet('Data');
wb.addWorksheet('Notes');

wb.getWorksheet('data');              // b (any case)
wb.getWorksheet(1);                   // a (1-based)

wb.moveWorksheet(b, 0);               // Data is first
wb.removeWorksheet('Notes');
wb.activeSheet = 1;                   // open on Sheet1

console.log(wb.worksheets.map((s) => s.name));
// [ 'Data', 'Sheet1' ]
```

**Defined names** — a *defined name* is a label for a cell, range or constant that formulas can use (`=SUM(Sales)`).

| Method | What it does |
|---|---|
| `addDefinedName(name, ref, options?)`<br><sub>Returns: `DefinedName`</sub> | Adds a name. `ref` is formula text; a leading `=` is dropped. |
| `getDefinedName(name, scope?, exact?)`<br><sub>Returns: `DefinedName \| undefined`</sub> | Looks a name up in a sheet scope, then in the workbook scope (unless `exact` is `true`). |
| `removeDefinedName(name, scope?)`<br><sub>Returns: `void`</sub> | Removes the name from that scope. |

| Option (`DefinedNameOptions`) | What it does |
|---|---|
| `scope`<br><sub>Default: workbook</sub> | A `Worksheet`: the name then belongs to that sheet. |
| `hidden`<br><sub>Default: `false`</sub> | Hides the name in Excel's Name Manager. |
| `comment` | Note shown in the Name Manager. |

Name rules: 1–255 characters, starts with a letter, `_` or `\`, then letters, digits, `_`, `.`, `\` or `?`, and different from a cell address like `A1` or `R1C1`. Names are unique per scope (letter case ignored).

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Data');

wb.addDefinedName('Sales', 'Data!$B$2:$B$20');
wb.addDefinedName('TaxRate', '0.2', {
  comment: 'VAT',
});
wb.addDefinedName('Local', 'Data!$A$1', {
  scope: ws,
  hidden: true,
});

ws.getCell('D1').value = { formula: 'SUM(Sales)' };

console.log(wb.getDefinedName('taxrate')?.ref);
// '0.2'
wb.removeDefinedName('Local', ws);
console.log(wb.definedNames.length); // 2
```

**Workbook protection** (`wb.protection`) locks the sheet structure: adding, deleting, moving, hiding and renaming sheets.

| Field | What it does |
|---|---|
| `lockStructure` | Locks the sheet structure. |
| `lockWindows` | Locks the workbook window layout. |
| `password` | Plain password, hashed with Excel's legacy 16-bit hash on write. It deters edits; it is a light lock, separate from file encryption. |
| `passwordHash` | An already-hashed password (hex), as read from a file. |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
wb.addWorksheet('Data');

wb.protection = {
  lockStructure: true,
  password: 'secret',
};
wb.calc.fullCalcOnLoad = false;
wb.properties.lastModifiedBy = 'Build bot';
```

</details>

<details>
<summary><b>📄 Worksheet</b> — one tab: cells, rows, merges, freeze and filter</summary>

Create sheets with `wb.addWorksheet(name, options)`.

**Options at creation** (`WorksheetOptions`)

| Option | What it does |
|---|---|
| `state`<br><sub>Default: `'visible'`</sub> | `'visible'`, `'hidden'` (unhide from Excel's menu) or `'veryHidden'` (unhide by code). |
| `tabColor` | Tab colour. A `Color` (see Styles → colours). |
| `view`<br><sub>Default: `{}`</sub> | Display settings (`SheetView`, below). |
| `frozen` | `{ rows, cols }` to freeze at the top / left. |
| `defaultRowHeight`<br><sub>Default: Excel's</sub> | Height for rows without their own height (points). |
| `defaultColWidth`<br><sub>Default: Excel's</sub> | Width for columns without their own width (characters). |

**View** (`SheetView`, on `ws.view`)

| Field | What it does |
|---|---|
| `showGridLines`<br><sub>Default: Excel's (`true`)</sub> | Shows the grey grid. |
| `showRowColHeaders`<br><sub>Default: Excel's (`true`)</sub> | Shows the 1, 2, 3 / A, B, C headers. |
| `zoomScale`<br><sub>Default: Excel's (`100`)</sub> | Zoom in percent, 10–400. |
| `rightToLeft`<br><sub>Default: Excel's (`false`)</sub> | Lays the sheet out right to left. |
| `activeCell` | Selected cell, e.g. `'B2'`. |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Report', {
  tabColor: '#4472C4',
  frozen: { rows: 1 },
  view: { showGridLines: false, zoomScale: 120 },
  defaultRowHeight: 18,
  defaultColWidth: 12,
});
wb.addWorksheet('Lookup', { state: 'hidden' });
```

**Properties**

| Property | What it does |
|---|---|
| `name`<br><sub>Default: given name</sub> | Sheet name. Assigning renames it (same rules as `addWorksheet`). |
| `workbook` | The owning `Workbook` (getter). |
| `state`<br><sub>Default: `'visible'`</sub> | `'visible'`, `'hidden'` or `'veryHidden'`. |
| `tabColor`<br><sub>Default: `undefined`</sub> | Tab colour (`Color`). |
| `view`<br><sub>Default: `{}`</sub> | `SheetView` settings (table above). |
| `defaultRowHeight`<br><sub>Default: `undefined`</sub> | Default row height in points. |
| `defaultColWidth`<br><sub>Default: `undefined`</sub> | Default column width in characters. |
| `fitToPage`<br><sub>Default: `false`</sub> | Print scaling uses fit-to-width/height from page setup. |
| `rowCount`<br><sub>Default: `0`</sub> | Highest row number that ever got a value, style or setting (getter). |
| `columnCount`<br><sub>Default: `0`</sub> | Highest column number holding a value or style (getter). |
| `dimensions`<br><sub>Default: `null`</sub> | Used range as `{ top, left, bottom, right }`, or `null` for an empty sheet. |
| `merges`<br><sub>Default: `[]`</sub> | Merged ranges as A1 strings, e.g. `['A1:C1']`. |
| `frozen`<br><sub>Default: `null`</sub> | `{ rows, cols }` when panes are frozen, else `null`. |
| `autoFilter`<br><sub>Default: `null`</sub> | Filter range like `'A1:D100'`. Assign a range to add filter buttons, `null` to clear. |

**Cell and row methods**

| Method | What it does |
|---|---|
| `getCell('B3')` / `getCell(3, 2)` / `getCell(3, 'B')`<br><sub>Returns: `Cell`</sub> | A cell by address or 1-based row and column. |
| `getValueAt(row, col)`<br><sub>Returns: `CellValue`</sub> | Fast value read, `null` when empty. |
| `setValueAt(row, col, value)`<br><sub>Returns: `void`</sub> | Fast value write; `null` clears the value. |
| `getStyleIdAt(row, col)`<br><sub>Returns: `number`</sub> | Effective style id: cell, then row default, then column default, then `0`. |
| `setStyleIdAt(row, col, id)`<br><sub>Returns: `void`</sub> | Sets a cell's style id from `wb.styles`. |
| `addRow(values?)`<br><sub>Returns: `Row`</sub> | Adds a row after the last used row. Index 0 = column A. |
| `addRows(rows)`<br><sub>Returns: `Row[]`</sub> | `addRow` for each array. |
| `getRow(n)`<br><sub>Returns: `Row`</sub> | Row `n` (1-based), created on first use. |
| `findRow(n)`<br><sub>Returns: `Row \| undefined`</sub> | Row `n` when it already exists. |
| `rows()`<br><sub>Returns: iterator</sub> | Existing rows in ascending order. |
| `getColumn(3)` / `getColumn('C')`<br><sub>Returns: `Column`</sub> | A column by number or letters. |

```ts
import { createWorkbook, formatRange } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Data');

ws.addRows([
  ['Name', 'Score'],
  ['Ana', 91],
  ['Ben', 78],
]);
ws.getCell('C1').value = 'Pass?';
ws.getCell(2, 3).value = true;
ws.getCell(3, 'C').value = false;
ws.setValueAt(5, 1, 'Total');

console.log(ws.getValueAt(2, 2)); // 91
console.log(ws.rowCount);         // 5
console.log(ws.columnCount);      // 3
console.log(formatRange(ws.dimensions)); // 'A1:C5'
console.log(ws.findRow(4));       // undefined

for (const row of ws.rows()) {
  console.log(row.number, row.values);
}
```

**Merges** — a *merged range* shows several cells as one big cell. The top-left cell (the *master*) holds the value.

| Method | What it does |
|---|---|
| `mergeCells('A1:C2')` / `mergeCells(top, left, bottom, right)`<br><sub>Returns: `void`</sub> | Merges a range of two or more cells. |
| `unmergeCells('A1:C2')`<br><sub>Returns: `void`</sub> | Removes that exact merge. |
| `getMergeAt(row, col)`<br><sub>Returns: `RangeRef \| undefined`</sub> | The merge that covers a cell. |

**Freeze and filter**

| Method | What it does |
|---|---|
| `freeze({ rows?, cols? })`<br><sub>Returns: `void`</sub> | Keeps the top `rows` rows and left `cols` columns in view while scrolling. |
| `unfreeze()`<br><sub>Returns: `void`</sub> | Scrolls everything again. |
| `extension(handler)`<br><sub>Returns: data</sub> | Per-sheet storage used by add-on modules (tables, charts…). |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Data');
ws.addRow(['Region', 'Q1', 'Q2']);

ws.mergeCells('A10:C10');
ws.mergeCells(12, 1, 13, 2);       // A12:B13
ws.getCell('B10').value = 'Notes'; // goes to A10
console.log(ws.merges);  // [ 'A10:C10', 'A12:B13' ]
ws.unmergeCells('A12:B13');

ws.freeze({ rows: 1, cols: 1 });
console.log(ws.frozen);  // { rows: 1, cols: 1 }
ws.autoFilter = 'A1:C9';

ws.name = 'Regions';     // rename
ws.state = 'visible';
ws.tabColor = { theme: 5 };
ws.view.activeCell = 'B2';
```

</details>

<details>
<summary><b>↔️ Row, Column and Cell</b> — every property of the building blocks</summary>

**Row** (from `ws.getRow(n)`, `ws.addRow()`, `ws.rows()`)

| Property | What it does |
|---|---|
| `number` | 1-based row number (getter). |
| `worksheet` | The owning sheet (getter). |
| `values`<br><sub>Default: `[]`</sub> | Values as an array, index 0 = column A, gaps are `null`. Assigning replaces the whole row. |
| `cellCount`<br><sub>Default: `0`</sub> | Last column holding a value or style (getter). |
| `height`<br><sub>Default: `undefined`</sub> | Height in points, 0–409. `undefined` = sheet default. |
| `hidden`<br><sub>Default: `false`</sub> | Hides the row. |
| `outlineLevel`<br><sub>Default: `0`</sub> | Group level 0–7 (Data → Group). |
| `collapsed`<br><sub>Default: `false`</sub> | Marks the group below as collapsed. |
| `style`<br><sub>Default: `{}`</sub> | Row default style, see Styles → defaults. |

| Method | What it does |
|---|---|
| `getCell(col)`<br><sub>Returns: `Cell`</sub> | Cell by column number or letters. |
| `eachCell(fn)`<br><sub>Returns: `void`</sub> | Calls `fn(cell, col)` for each non-empty cell, left to right. |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Data');
const row = ws.addRow(['a', null, 'c']);

row.height = 24;
row.outlineLevel = 1;
row.hidden = false;
row.getCell('B').value = 'b';
row.eachCell((cell, col) => {
  console.log(col, cell.value); // 1 a, 2 b, 3 c
});

row.values = ['x', 'y'];
console.log(row.values);     // [ 'x', 'y' ]
console.log(row.cellCount);  // 2
```

**Column** (from `ws.getColumn(n | 'B')`)

| Property | What it does |
|---|---|
| `number` | 1-based column number (getter). |
| `letter` | Column letters, e.g. `'B'` (getter). |
| `worksheet` | The owning sheet (getter). |
| `width`<br><sub>Default: `undefined`</sub> | Width 0–255, in characters of the default font's widest digit. |
| `hidden`<br><sub>Default: `false`</sub> | Hides the column. |
| `outlineLevel`<br><sub>Default: `0`</sub> | Group level 0–7. |
| `collapsed`<br><sub>Default: `false`</sub> | Marks the group as collapsed. |
| `style`<br><sub>Default: `{}`</sub> | Column default style, see Styles → defaults. |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Data');

const col = ws.getColumn('C');
col.width = 18;
col.outlineLevel = 1;
col.collapsed = true;
ws.getColumn(4).hidden = true;

console.log(col.number, col.letter); // 3 'C'
```

**Cell** (from `ws.getCell()` or `row.getCell()`) — a light view onto one position, so creating many is cheap.

| Property | What it does |
|---|---|
| `row` / `col` | 1-based position (getter). |
| `worksheet` | The owning sheet (getter). |
| `address` | A1 address, e.g. `'B3'`. |
| `value`<br><sub>Default: `null`</sub> | The value (any `CellValue`). Inside a merge, reads and writes go to the master cell. |
| `type`<br><sub>Default: `'empty'`</sub> | Kind of value: `'empty'`, `'string'`, `'number'`, `'boolean'`, `'date'`, `'error'`, `'richText'`, `'hyperlink'`, `'formula'`. |
| `text`<br><sub>Default: `''`</sub> | Plain text of the value, without number formatting. |
| `isMerged`<br><sub>Default: `false`</sub> | `true` inside a merged range. |
| `master`<br><sub>Default: itself</sub> | Top-left cell of its merge, else the cell itself. |
| `style`<br><sub>Default: `{}`</sub> | Full style. Assigning replaces the whole style. |
| `font` / `fill` / `border`<br><sub>Default: `undefined`</sub> | One part of the style. Assigning replaces that part and keeps the others. |
| `alignment` / `protection`<br><sub>Default: `undefined`</sub> | Same, for alignment and protection. |
| `numFmt`<br><sub>Default: `undefined`</sub> | Number format code, e.g. `'0.00%'`. |
| `styleId`<br><sub>Default: `0`</sub> | Id of the style in `wb.styles` (getter). |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Data');
ws.mergeCells('A1:B1');

const c = ws.getCell('B1');
c.value = 'Title';
console.log(c.address);        // 'B1'
console.log(c.isMerged);       // true
console.log(c.master.address); // 'A1'
console.log(c.type, c.text);   // 'string' 'Title'

const p = ws.getCell('C2');
p.value = 0.256;
p.numFmt = '0.0%';
p.font = { bold: true };
console.log(p.style);
// { font: { name: 'Calibri', size: 11,
//           family: 2, bold: true },
//   numFmt: '0.0%' }
```

</details>

<details>
<summary><b>🔢 Cell values</b> — text, numbers, dates, errors, rich text, links and formulas</summary>

A cell value (`CellValue`) is one of these shapes:

| Kind | `cell.type` |
|---|---|
| Empty<br><sub>Shape: `null`</sub> | `'empty'` |
| Text<br><sub>Shape: `string` (up to 32,767 characters)</sub> | `'string'` |
| Number<br><sub>Shape: `number` (finite)</sub> | `'number'` |
| Boolean<br><sub>Shape: `true` / `false`</sub> | `'boolean'` |
| Date<br><sub>Shape: `Date`</sub> | `'date'` |
| Error<br><sub>Shape: `{ error: '#N/A' }`</sub> | `'error'` |
| Rich text<br><sub>Shape: `{ richText: [{ text, font? }] }`</sub> | `'richText'` |
| Hyperlink<br><sub>Shape: `{ text, hyperlink, tooltip? }`</sub> | `'hyperlink'` |
| Formula<br><sub>Shape: `{ formula, result?, kind?, ref? }`</sub> | `'formula'` |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Values');
const set = (a, v) => (ws.getCell(a).value = v);

set('A1', 'Hello');               // text
set('A2', 42.5);                  // number
set('A3', true);                  // boolean
set('A4', new Date('2024-03-15'));// date
set('A5', null);                  // empty
set('A6', { error: '#DIV/0!' });  // error
```

A `Date` without a number format is saved with `yyyy-mm-dd`, so it shows as a date in Excel. Set `numFmt` to choose another look.

**Error values** — `ERROR_VALUES` lists every code you can store: `#NULL!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A`, `#GETTING_DATA`, `#SPILL!`, `#CALC!`.

**Rich text** — one cell, several fonts. Each run takes a `Font` (see Styles).

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Rich');

ws.getCell('A1').value = {
  richText: [
    { text: 'Total: ' },
    { text: '42', font: { bold: true } },
    { text: ' units', font: { color: '#C00000' } },
  ],
};
console.log(ws.getCell('A1').text); // 'Total: 42 units'
```

**Hyperlinks** — `hyperlink` is a web address, a `mailto:` address, or `#Sheet!Cell` for a place inside the workbook. `tooltip` shows on hover.

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Links');
wb.addWorksheet('Sheet2');

ws.getCell('A1').value = {
  text: 'Our site',
  hyperlink: 'https://example.com',
  tooltip: 'Opens the browser',
};
ws.getCell('A2').value = {
  text: 'Email us',
  hyperlink: 'mailto:team@example.com',
};
ws.getCell('A3').value = {
  text: 'Go to Sheet2',
  hyperlink: '#Sheet2!A1',
};
```

**Formulas** — write the text without `=` (a leading `=` is removed for you). `result` is the cached answer that viewers show before Excel recalculates.

| Field | What it does |
|---|---|
| `formula` | Formula text, up to 8,192 characters. Newer functions (`XLOOKUP`, `FILTER`…) are written plainly; the writer adds Excel's `_xlfn.` prefixes. |
| `result` | Cached result: string, number, boolean, `Date` or error. |
| `kind`<br><sub>Default: `'normal'`</sub> | `'normal'`, `'array'` (classic Ctrl+Shift+Enter array formula over `ref`), `'dynamic'` (Excel 365 formula that spills over `ref`, e.g. `SORT`, `FILTER`, `UNIQUE`) or `'shared'` (one formula filled over `ref`, see `fillFormula`). |
| `ref`<br><sub>Default: own cell</sub> | Range the array, dynamic or shared formula covers. |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Calc');
ws.addRows([[3, 4], [1, 2], [5, 6]]);

// normal, with a cached result
ws.getCell('C1').value = {
  formula: 'A1*B1',
  result: 12,
};
// classic array formula in one cell
ws.getCell('D1').value = {
  formula: 'SUM(A1:A3*B1:B3)',
  kind: 'array',
  ref: 'D1',
};
// dynamic array that spills down E1:E3
ws.getCell('E1').value = {
  formula: 'SORT(A1:A3)',
  kind: 'dynamic',
  ref: 'E1:E3',
};
```

**Value helpers**

| Helper | What it does |
|---|---|
| `getValueType(v)`<br><sub>Returns: `CellType`</sub> | Same names as `cell.type`. |
| `valueToText(v)`<br><sub>Returns: `string`</sub> | Plain text: rich text joined, hyperlink → its text, formula → its result, `Date` → ISO string. |
| `isFormula(v)`<br><sub>Returns: `boolean`</sub> | `true` for a formula object. |
| `isHyperlink(v)`<br><sub>Returns: `boolean`</sub> | `true` for a hyperlink object. |
| `isRichText(v)`<br><sub>Returns: `boolean`</sub> | `true` for a rich-text object. |
| `isCellError(v)`<br><sub>Returns: `boolean`</sub> | `true` for an error object. |
| `ERROR_VALUES`<br><sub>Returns: `string[]`</sub> | All error codes. |

```ts
import {
  ERROR_VALUES, getValueType, isCellError, isFormula,
  isHyperlink, isRichText, valueToText,
} from 'excel-forge';

const f = { formula: 'A1+1', result: 5 };
console.log(getValueType(f));        // 'formula'
console.log(valueToText(f));         // '5'
console.log(isFormula(f));           // true
console.log(isHyperlink({ text: 'x', hyperlink: '#A1' }));
// true
console.log(isRichText({ richText: [] })); // true
console.log(isCellError({ error: '#N/A' })); // true
console.log(ERROR_VALUES.includes('#SPILL!')); // true
```

</details>

<details>
<summary><b>📅 Dates, times and durations</b> — how Excel stores time and how to convert it</summary>

Excel stores a date as a **serial number**: whole days since a start date, plus a fraction for the time of day (`0.5` = noon).

- **1900 system** (default): serial `1` = 1 Jan 1900. Serial `60` is Excel's famous made-up 29 Feb 1900; the converters account for it.
- **1904 system** (`date1904: true`): serial `0` = 1 Jan 1904.

**UTC or local mode** decides which parts of a JS `Date` become the Excel date and time:

- `'utc'` (default): the `Date`'s UTC parts. `new Date('2024-03-15')` is 15 Mar 2024 00:00 in Excel on every machine.
- `'local'`: the `Date`'s local-time parts. `new Date(2024, 2, 15)` is 15 Mar 2024 00:00 in Excel.

The workbook's `date1904` and `dateMode` are used when cells are written and read.

| Function | What it does |
|---|---|
| `dateToSerial(date, options?)`<br><sub>Returns: `number`</sub> | `Date` → serial. Options: `{ date1904?, mode? }` (defaults `false`, `'utc'`). |
| `serialToDate(serial, options?)`<br><sub>Returns: `Date`</sub> | Serial → `Date`, same options. |
| `timeToSerial(h, m?, s?, ms?)`<br><sub>Returns: `number`</sub> | Time or duration → day fraction. |
| `durationToSerial(ms)`<br><sub>Returns: `number`</sub> | Milliseconds → day fraction. |
| `serialToDuration(serial)`<br><sub>Returns: `number`</sub> | Day fraction → milliseconds. |
| `setDuration(cell, ms, format?)`<br><sub>Returns: `void`</sub> | Stores a duration with an elapsed-time format (default `'[h]:mm:ss'`, hours keep counting past 24). |
| `getDuration(cell)`<br><sub>Returns: `number \| undefined`</sub> | A cell's duration in ms (numbers, formula results, and dates read with an elapsed-time format). |
| `isDateFormat(code)`<br><sub>Returns: `boolean`</sub> | `true` when a number format shows a date or time. |

```ts
import {
  createWorkbook, dateToSerial, serialToDate,
  timeToSerial, durationToSerial, serialToDuration,
  setDuration, getDuration, isDateFormat,
} from 'excel-forge';

const d = new Date('2024-01-01T00:00:00Z');
console.log(dateToSerial(d));                     // 45292
console.log(dateToSerial(d, { date1904: true })); // 43830
console.log(serialToDate(45292.5).toISOString());
// '2024-01-01T12:00:00.000Z'

const local = new Date(2024, 0, 1, 9, 30);
console.log(dateToSerial(local, { mode: 'local' }));
// 45292.395833333336 (9:30 on any machine)

console.log(timeToSerial(36, 30));     // 1.5208333333333333
console.log(durationToSerial(3_600_000));
// 0.041666666666666664
console.log(serialToDuration(0.5));   // 43200000

const wb = createWorkbook();
const ws = wb.addWorksheet('Times');
setDuration(ws.getCell('B2'), 90 * 60_000); // 1:30:00
console.log(ws.getCell('B2').numFmt);       // '[h]:mm:ss'
console.log(getDuration(ws.getCell('B2'))); // 5400000

console.log(isDateFormat('dd/mm/yyyy')); // true
console.log(isDateFormat('[h]:mm'));     // true
console.log(isDateFormat('#,##0.00'));   // false
```

</details>

<details>
<summary><b>🧮 fillFormula</b> — one formula filled down a range, like Excel's fill handle</summary>

`fillFormula(sheet, range, formula)` puts a formula in every cell of `range`. Relative references shift per cell (`A2` becomes `A3`, `A4`…), and `<div align="center">

<img src="./.github/assets/banner.svg" alt="excel-forge — read, write and calculate Excel files. Fast, small, zero dependencies." width="100%">

**The fast, tiny, zero-dependency Excel library for Node.js and browsers.**

![dependencies](https://img.shields.io/badge/dependencies-0-brightgreen)
![types](https://img.shields.io/badge/types-TypeScript-blue)
![tests](https://img.shields.io/badge/tests-309%20passing-brightgreen)
![license](https://img.shields.io/badge/license-MIT-lightgrey)

[Install](#-install) · [Quick start](#-quick-start) · [Compare](#-how-it-compares) · [Common tasks](#-common-tasks) · [Templates](#-ready-made-templates) · [Contributing](#-contributing)

</div>

---

## ✨ Why excel-forge?

<table align="center">
<tr>
<td align="center" width="33%"><h3>🚀 6.7×</h3>faster writes<br><sub>than ExcelJS</sub></td>
<td align="center" width="33%"><h3>🪶 7 KB</h3>smallest bundle<br><sub>ExcelJS is 276 KB</sub></td>
<td align="center" width="33%"><h3>📦 0</h3>dependencies<br><sub>nothing extra to install</sub></td>
</tr>
</table>

<table>
<tr>
<td width="50%" valign="top">

**⚡ Fast**<br>
4.7× faster reads and 6.7× faster writes than ExcelJS — the fastest of 10 libraries we measured.

</td>
<td width="50%" valign="top">

**🧠 Low memory**<br>
Writes 100,000 rows with 11× less memory than ExcelJS. Huge files can stream.

</td>
</tr>
<tr>
<td valign="top">

**🧩 Import what you need**<br>
28 small entry points. Use charts only if you need charts — the rest stays out of your app.

</td>
<td valign="top">

**🧮 Real formulas**<br>
A built-in engine with 245 Excel functions gives you results without opening Excel.

</td>
</tr>
<tr>
<td valign="top">

**🧰 Full Excel features**<br>
Styles, charts, pivot tables, comments, images and more — the most complete of the 10 libraries we compared.

</td>
<td valign="top">

**🔒 Safe**<br>
Password-protected files (AES-256), no `eval`, and protection against broken or harmful files.

</td>
</tr>
<tr>
<td valign="top">

**🌍 Runs anywhere**<br>
Node.js 20.19+, modern browsers and Web Workers — the same code everywhere.

</td>
<td valign="top">

**✅ Excel-verified**<br>
All 41 demo workbooks open in Microsoft Excel with no repair prompt. 309 tests pass.

</td>
</tr>
</table>

---

## 📥 Install

```bash
npm install excel-forge
```

---

## 🚀 Quick start

**Create a file**

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';

const wb = createWorkbook();
const ws = wb.addWorksheet('Sales');

ws.addRow(['Product', 'Qty', 'Price', 'Total']);
ws.addRow(['Keyboard', 2, 49.5, { formula: 'B2*C2' }]);
ws.addRow(['Mouse', 5, 19.9, { formula: 'B3*C3' }]);

ws.getRow(1).style = { font: { bold: true } };
ws.getColumn('A').width = 20;
ws.freeze({ rows: 1 }); // keep the header visible

const bytes = await writeXlsx(wb); // the .xlsx file
```

**Open a file**

```ts
import { readXlsx } from 'excel-forge/reader';

const wb = await readXlsx(bytes);
const ws = wb.getWorksheet('Sales');

console.log(ws?.getCell('A2').value); // "Keyboard"
```

**Only need plain rows? Use the 7 KB rows API**

The rows API is a smaller, faster way to work with simple tables of values.

```ts
import { writeRows, readRows } from 'excel-forge/rows';

const file = await writeRows([
  {
    name: 'People',
    rows: [['Name', 'Age'], ['Ada', 36], ['Linus', 29]],
  },
]);

const [sheet] = await readRows(file, { sheet: 0 });
console.log(sheet.rows);
// [['Name', 'Age'], ['Ada', 36], ['Linus', 29]]
```

---

## 🆚 How it compares

| Feature | excel-forge | ExcelJS | SheetJS | hucre |
|---|:-:|:-:|:-:|:-:|
| Read & write | ✅ | ✅ | ✅ | ✅ |
| Styles | ✅ | ✅ | ❌ | ✅ |
| Formula engine | ✅ | ❌ | ❌ | ❔ |
| Charts | ✅ | ❌ | ❌ | ✅ |
| Modern charts | ✅ | ❌ | ❌ | ❔ |
| Pivot tables | ✅ | ❌ | ❌ | 🟡 |
| Images | ✅ | ✅ | ❌ | ✅ |
| Cell pictures | ✅ | 🟡 | ❌ | 🟡 |
| Comment threads | ✅ | ❌ | ✅ | 🟡 |
| Sparklines | ✅ | ❌ | ❌ | ✅ |
| Passwords | ✅ | ❌ | 🟡 | 🟡 |
| Streaming | ✅ | ✅ | ❌ | ✅ |
| .xls / .ods | ✅ | ❌ | ✅ | 🟡 |
| Zero deps | ✅ | ❌ | ❌ | ✅ |
| No eval (CSP) | ✅ | ❌ | ✅ | ✅ |

<sub>✅ yes · 🟡 partly · ❌ no · ❔ not checked. Marks for other libraries come from reading their published
source code in November 2026 — see [docs/COMPARISON.md](./docs/COMPARISON.md) for all 85 features and 10 libraries.</sub>

---

## ⚡ Performance

Every library got the same data: 100,000 rows × 12 columns (1.2 million cells).
**rows API** is the plain-values API shown above.

### Write 100,000 rows

| Library | Time | Memory |
|---|---:|---:|
| **excel-forge · rows API** | **1.79 s** | **90 MB** |
| **excel-forge** | **1.96 s** | **128 MB** |
| hucre | 2.60 s | 386 MB |
| @office-kit/xlsx | 4.99 s | 198 MB |
| SheetJS | 7.66 s | 405 MB |
| ExcelJS | 13.14 s | 1,406 MB |

### Read 100,000 rows

| Library | Time | Memory |
|---|---:|---:|
| **excel-forge · rows API** | **0.89 s** | **156 MB** |
| **excel-forge** | **1.00 s** | **201 MB** |
| hucre | 1.85 s | 223 MB |
| ExcelJS | 4.68 s | 860 MB |
| SheetJS | 5.07 s | 408 MB |
| @office-kit/xlsx | 11.12 s | 312 MB |

<details>
<summary><b>How much faster than each library?</b></summary>

| Compared with | Write | Read |
|---|---:|---:|
| ExcelJS | 6.7× | 4.7× |
| xlsx-populate | 5.8× | 9.1× |
| SheetJS | 3.9× | 5.1× |
| write-excel-file | 3.5× | — |
| xlsx-js-style | 3.2× | — |
| excel-bridge | 3.1× | 3.6× |
| @office-kit/xlsx | 2.6× | 11.1× |
| hucre | 1.3× | 1.9× |

</details>

> Measured on Windows 11 with Node.js 26, median of 5 runs, each library in a fresh process.
> Full results: [docs/COMPARISON.md](./docs/COMPARISON.md).

---

## 🪶 Size

### In the browser (minified + gzip)

| Library | Write | Read |
|---|---:|---:|
| **excel-forge · rows API** | **7.3 KB** | **10.3 KB** |
| **excel-forge** | **25.8 KB** | **28.0 KB** |
| hucre | 49.1 KB | 43.6 KB |
| @office-kit/xlsx | 66.1 KB | 83.5 KB |
| SheetJS | 99.3 KB | 119.4 KB |
| ExcelJS | 276.4 KB | 276.4 KB |

### On your disk after `npm install`

| Library | Total size | Extra packages |
|---|---:|---:|
| **excel-forge** | **1.4 MB** | **none** |
| hucre | 2.8 MB | none |
| @office-kit/xlsx | 4.9 MB | 3 |
| SheetJS | 13.4 MB | 8 |
| ExcelJS | 33.3 MB | 169 |

---

## 🧰 Features

**The most complete feature set** of the 10 Excel libraries we compared.

| Area | What you get |
|---|---|
| 📄 Cells | text, numbers, dates, true/false, errors, rich text, links |
| 🎨 Styles | fonts, colours, gradients, borders, alignment, number formats, 48 built-in styles |
| 🧮 Formulas | formulas with saved results, shared and array formulas, dynamic arrays, calculation engine |
| 📊 Charts | column, bar, line, area, pie, doughnut, scatter, radar, bubble, stock, combo |
| 📈 Modern charts | waterfall, treemap, sunburst, funnel, histogram, pareto, box & whisker |
| 🔄 Pivot tables | rows, columns, filters, sum, count, average, max, min… |
| 📋 Tables | styled tables with filter buttons and totals rows |
| ✔️ Validation | dropdown lists, number, date and text-length rules, custom rules |
| 🌈 Conditional formats | colour scales, data bars, icon sets, rules, top 10, duplicates |
| 💬 Comments | notes and comment threads with replies |
| 🖼️ Images | floating pictures and pictures inside cells |
| 🔷 Shapes | ready-made shapes and text boxes |
| ✨ Sparklines | tiny line, column and win/loss charts inside cells |
| 🔒 Security | password to open (AES-256), sheet and workbook protection |
| 🖨️ Printing | page setup, margins, headers and footers, print area, page breaks |
| 🌊 Streaming | write and read huge files with very little memory |
| 📁 Formats | .xlsx, .xltx, .xlsm; read .xls, .xlsb, .ods; write .ods; CSV |

---

## 📚 Examples

Tap an example to open it.

<details>
<summary><b>🎨 Styles</b></summary>

```ts
ws.getCell('A1').style = {
  font: { bold: true, color: '#FFFFFF', size: 14 },
  fill: { type: 'solid', color: '#4472C4' },
  alignment: { horizontal: 'center' },
  border: {
    bottom: { style: 'thin', color: '#000000' },
  },
  numFmt: '#,##0.00',
};
ws.mergeCells('A1:D1');
```

</details>

<details>
<summary><b>🧮 Calculate formulas</b></summary>

```ts
import {
  evaluateWorkbook,
  evaluateFormula,
} from 'excel-forge/formula';

// fill in the result of every formula
evaluateWorkbook(wb);
console.log(ws.getCell('D2').value);
// { formula: 'B2*C2', result: 99 }

evaluateFormula(wb, 'Sales', 'SUM(B2:B3)'); // 7
```

245 functions, including XLOOKUP, FILTER, SORT, UNIQUE, LET, TEXTJOIN and SUMIFS —
checked against real Excel results.

</details>

<details>
<summary><b>📊 Charts</b></summary>

```ts
import { addChart } from 'excel-forge/charts';

addChart(ws, {
  type: 'column',
  title: 'Quantity by product',
  anchor: 'F2',
  series: [{
    name: 'Qty',
    categories: 'Sales!$A$2:$A$3',
    values: 'Sales!$B$2:$B$3',
  }],
});
```

</details>

<details>
<summary><b>🔄 Pivot tables</b></summary>

```ts
import { addPivotTable } from 'excel-forge/pivots';

const report = wb.addWorksheet('Report');
addPivotTable(report, {
  source: 'Sales!$A$1:$D$3',
  anchor: 'A3',
  rows: ['Product'],
  values: [{ field: 'Qty', summary: 'sum' }],
});
```

</details>

<details>
<summary><b>📋 Tables, dropdowns and colour rules</b></summary>

```ts
import { addTable } from 'excel-forge/tables';
import { addDataValidation } from 'excel-forge/validation';
import {
  addConditionalFormat,
} from 'excel-forge/conditional-formatting';

addTable(ws, { name: 'SalesTable', ref: 'A1:D3' });

// only whole numbers from 0 to 1000
addDataValidation(ws, 'B2:B100', {
  type: 'whole',
  operator: 'between',
  formula1: 0,
  formula2: 1000,
});

// a bar inside each price cell
addConditionalFormat(ws, 'C2:C100', {
  type: 'dataBar',
  color: '#638EC6',
});
```

</details>

<details>
<summary><b>💬 Comments</b></summary>

```ts
import {
  addNote,
  addThreadedComment,
} from 'excel-forge/comments';

addNote(ws, 'A2', 'Best seller');

addThreadedComment(ws, 'C3', {
  author: 'Ada',
  text: 'Can we lower this price?',
  replies: [
    { author: 'Linus', text: 'Yes, from next month.' },
  ],
});
```

</details>

<details>
<summary><b>🔒 Password protection</b></summary>

```ts
const locked = await writeXlsx(wb, {
  password: 'secret',
});

const opened = await readXlsx(locked, {
  password: 'secret',
});
```

</details>

<details>
<summary><b>🌊 Huge files (streaming)</b></summary>

```ts
import {
  createStreamingWriter,
  streamRows,
} from 'excel-forge/streaming';

const writer = createStreamingWriter();
writer.addWorksheet('Big');
for (let i = 1; i <= 1_000_000; i++) {
  await writer.addRow([i, `Item ${i}`]);
}
const file = await writer.finalize();

// read back one row at a time
for await (const { row, values } of streamRows(file)) {
  console.log(row, values);
}
```

</details>

<details>
<summary><b>🌐 Download in the browser · 🟢 Save in Node.js</b></summary>

```ts
// Browser
import { downloadWorkbook } from 'excel-forge/browser';
await downloadWorkbook(bytes, 'report.xlsx');
```

```ts
// Node.js
import {
  readXlsxFile,
  writeXlsxFile,
} from 'excel-forge/node';

await writeXlsxFile(wb, 'report.xlsx');
const again = await readXlsxFile('report.xlsx');
```

</details>

<details>
<summary><b>📁 CSV and older Excel files</b></summary>

```ts
import { worksheetToCsv } from 'excel-forge/csv';
import { readSpreadsheet } from 'excel-forge/legacy';

const csv = worksheetToCsv(ws);

// works with .xlsx, .xls, .xlsb and .ods
const old = await readSpreadsheet(fileBytes);
```

</details>

---

## 🍳 Common tasks

Short, copy-ready answers to the questions people ask most.

<details>
<summary><b>📤 Open a file the user picks (browser)</b></summary>

```ts
import { readFileBytes } from 'excel-forge/browser';
import { readXlsx } from 'excel-forge/reader';

// <input type="file" id="file" accept=".xlsx">
const input = document.querySelector('#file');

input.addEventListener('change', async () => {
  const bytes = await readFileBytes(input.files[0]);
  const wb = await readXlsx(bytes);
  console.log(wb.worksheets.map((s) => s.name));
});
```

Works the same with drag-and-drop: pass the dropped `File` to `readFileBytes`.

</details>

<details>
<summary><b>🌐 Open a file from a URL</b></summary>

```ts
import { readXlsx } from 'excel-forge/reader';

const res = await fetch('/reports/sales.xlsx');
const wb = await readXlsx(await res.arrayBuffer());
```

</details>

<details>
<summary><b>✏️ Edit an existing file</b></summary>

```ts
const wb = await readXlsx(bytes);
const ws = wb.getWorksheet('People');

ws.getCell('B2').value = 37;            // change a cell
ws.addRow(['Grace', 85, 'New York']);   // add a row

const updated = await writeXlsx(wb);
```

Styles, formulas and sheets you did not touch are kept.

</details>

<details>
<summary><b>🧾 Turn JSON into a sheet</b></summary>

```ts
const people = [
  { name: 'Ada', age: 36, city: 'London' },
  { name: 'Linus', age: 29, city: 'Helsinki' },
];

const wb = createWorkbook();
const ws = wb.addWorksheet('People');

ws.addRow(['Name', 'Age', 'City']);
ws.addRows(people.map((p) => [p.name, p.age, p.city]));

const bytes = await writeXlsx(wb);
```

</details>

<details>
<summary><b>⚛️ Use with React</b></summary>

```tsx
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { downloadWorkbook } from 'excel-forge/browser';

export function ExportButton({ rows }) {
  async function exportFile() {
    const wb = createWorkbook();
    wb.addWorksheet('Data').addRows(rows);
    await downloadWorkbook(await writeXlsx(wb), 'data.xlsx');
  }
  return <button onClick={exportFile}>Download Excel</button>;
}
```

The same code works in Vue, Svelte, Angular or plain JavaScript —
the library has no framework code.

</details>

<details>
<summary><b>🚨 Handle errors</b></summary>

Every error has a `code` you can check:

```ts
try {
  const wb = await readXlsx(bytes, { password });
} catch (err) {
  if (err.code === 'ENCRYPTED_OR_LEGACY') {
    // needs a password
  } else if (err.code === 'INVALID_VALUE') {
    // wrong password
  } else if (err.code === 'INVALID_FILE') {
    // not Excel, or damaged
  }
}
```

</details>

---

## 🔁 Switching from ExcelJS or SheetJS

Most code maps one to one.

<details>
<summary><b>From ExcelJS</b></summary>

Red lines are ExcelJS, green lines are excel-forge, unmarked lines stay the same.

```diff
- const wb = new ExcelJS.Workbook();
+ const wb = createWorkbook();

  const ws = wb.addWorksheet('Sales');
  ws.addRow(['Product', 'Qty']);
  ws.mergeCells('A1:B1');

- ws.getCell('A1').font = { bold: true };
+ ws.getCell('A1').style = { font: { bold: true } };

- ws.views = [{ state: 'frozen', ySplit: 1 }];
+ ws.freeze({ rows: 1 });

- const bytes = await wb.xlsx.writeBuffer();
+ const bytes = await writeXlsx(wb);

- await wb.xlsx.load(data);
+ const wb2 = await readXlsx(data);

- await wb.xlsx.writeFile('report.xlsx');
+ await writeXlsxFile(wb, 'report.xlsx');
```

</details>

<details>
<summary><b>From SheetJS</b></summary>

Red lines are SheetJS, green lines are excel-forge.

```diff
- const wb = XLSX.read(data);
- const rows = XLSX.utils.sheet_to_json(
-   wb.Sheets[wb.SheetNames[0]], { header: 1 });
+ const [{ rows }] = await readRows(data);

- const ws = XLSX.utils.aoa_to_sheet(rows);
- const wb = XLSX.utils.book_new();
- XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
- const bytes = XLSX.write(wb, { type: 'array' });
+ const bytes = await writeRows([{ name: 'Sheet1', rows }]);

- XLSX.writeFile(wb, 'report.xlsx');  // browser
+ await downloadWorkbook(bytes, 'report.xlsx');
```

</details>

---

## 🌍 Browser support & TypeScript

| Where | Works on |
|---|---|
| 🟢 Node.js | 20.19 and newer |
| 🌐 Browsers | any modern browser with `CompressionStream` — Chrome & Edge 80+, Firefox 113+, Safari 16.4+ |
| 🧵 Web Workers | yes — keeps big exports off the main thread |
| 🔷 TypeScript | types are built in, nothing extra to install |

---

 references stay put. The file stores the text once as a *shared formula*, Excel's own compact form, so a 100,000-row column stays small.

```ts
import { createWorkbook, fillFormula } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Calc');
ws.addRow(['Qty', 'Price', 'Total']);
ws.addRows([[2, 5], [3, 4], [10, 1.5]]);
ws.getCell('E1').value = 0.2; // tax

fillFormula(ws, 'C2:C4', 'A2*B2*(1+$E$1)');

console.log(ws.getCell('C2').value);
// { formula: 'A2*B2*(1+$E$1)', kind: 'shared',
//   ref: 'C2:C4' }
console.log(ws.getCell('C4').value);
// { formula: 'A4*B4*(1+$E$1)', kind: 'shared' }
```

</details>

<details>
<summary><b>🎨 Styles</b> — fonts, fills, borders, alignment, protection, number formats and colours</summary>

A **style** is a plain object. Every field is optional. Equal styles are stored once, so a million cells with ten looks cost ten styles.

| Field | What it does |
|---|---|
| `font`<br><sub>Default: Calibri 11</sub> | Text look (`Font`). |
| `fill`<br><sub>Default: none</sub> | Background (`Fill`). |
| `border`<br><sub>Default: none</sub> | Cell edges (`Border`). |
| `alignment`<br><sub>Default: Excel's</sub> | Position and wrapping (`Alignment`). |
| `protection`<br><sub>Default: locked</sub> | Locking when the sheet is protected (`Protection`). |
| `numFmt`<br><sub>Default: `'General'`</sub> | Number format code, e.g. `'0.00'`, `'yyyy-mm-dd'`, `'#,##0 "USD"'`. |
| `name`<br><sub>Default: `'Normal'`</sub> | Named cell style this one builds on (e.g. `'Good'`); register it first with `excel-forge/styles`. Other fields override it. |
| `checkbox`<br><sub>Default: `false`</sub> | Shows a TRUE/FALSE value as a checkbox (Excel 365 / 2024). |

Ways to apply a style:

- `cell.style = {...}` replaces the cell's whole style.
- `cell.font = {...}` (or `fill`, `border`, `alignment`, `protection`, `numFmt`) replaces that one part and keeps the rest.
- `row.style` and `column.style` set defaults (below).

**Font**

| Field | What it does |
|---|---|
| `name`<br><sub>Default: `'Calibri'`</sub> | Font name. |
| `size`<br><sub>Default: `11`</sub> | Size in points. |
| `bold`<br><sub>Default: `false`</sub> | Bold. |
| `italic`<br><sub>Default: `false`</sub> | Italic. |
| `underline`<br><sub>Default: `false`</sub> | `true` (= `'single'`), `'single'`, `'double'`, `'singleAccounting'`, `'doubleAccounting'`. |
| `strike`<br><sub>Default: `false`</sub> | Strikethrough. |
| `color`<br><sub>Default: automatic</sub> | Text colour (`Color`). |
| `vertAlign` | `'superscript'` or `'subscript'`. |
| `family`<br><sub>Default: `2` for Calibri</sub> | Font class: 1 Roman, 2 Swiss, 3 Modern, 4 Script, 5 Decorative. |
| `scheme` | `'major'` (heading) or `'minor'` (body) theme font. |
| `outline`<br><sub>Default: `false`</sub> | Outline effect (Mac Excel). |
| `shadow`<br><sub>Default: `false`</sub> | Shadow effect (Mac Excel). |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Fonts');

ws.getCell('A1').value = 'Heading';
ws.getCell('A1').font = {
  name: 'Arial',
  size: 16,
  bold: true,
  italic: true,
  underline: 'double',
  color: '#1F4E79',
};
ws.getCell('A2').value = 'H2O';
ws.getCell('A2').font = { strike: true, family: 2 };
ws.getCell('A3').value = 'x2';
ws.getCell('A3').font = { vertAlign: 'superscript' };
```

**Fill** — three kinds, picked by `type`.

| Kind | What it does |
|---|---|
| `'solid'`<br><sub>Fields: `color`</sub> | One flat colour. |
| `'pattern'`<br><sub>Fields: `pattern`, `fgColor?`, `bgColor?`</sub> | A dot or line pattern: `fgColor` for the pattern, `bgColor` behind it. |
| `'gradient'`<br><sub>Fields: `gradient?`, `degree?`, `left?`, `right?`, `top?`, `bottom?`, `stops`</sub> | A colour blend. |

Pattern names: `none`, `solid`, `mediumGray`, `darkGray`, `lightGray`, `darkHorizontal`, `darkVertical`, `darkDown`, `darkUp`, `darkGrid`, `darkTrellis`, `lightHorizontal`, `lightVertical`, `lightDown`, `lightUp`, `lightGrid`, `lightTrellis`, `gray125`, `gray0625`.

Gradient fields:

| Field | What it does |
|---|---|
| `gradient`<br><sub>Default: `'linear'`</sub> | `'linear'` blends along a line; `'path'` blends outward from a box. |
| `degree`<br><sub>Default: `0`</sub> | Angle of a linear blend (`90` = top to bottom). |
| `left` / `right` / `top` / `bottom`<br><sub>Default: `0`</sub> | Inner box of a path blend, each 0–1. |
| `stops` | `[{ position: 0–1, color }]`, at least two. |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Fills');

ws.getCell('A1').fill = {
  type: 'solid',
  color: '#FFF2CC',
};
ws.getCell('A2').fill = {
  type: 'pattern',
  pattern: 'lightTrellis',
  fgColor: '#808080',
  bgColor: '#FFFFFF',
};
ws.getCell('A3').fill = {
  type: 'gradient',
  gradient: 'linear',
  degree: 90,
  stops: [
    { position: 0, color: '#FFFFFF' },
    { position: 1, color: '#4472C4' },
  ],
};
ws.getCell('A4').fill = {
  type: 'gradient',
  gradient: 'path',
  left: 0.5, right: 0.5, top: 0.5, bottom: 0.5,
  stops: [
    { position: 0, color: '#FFFFFF' },
    { position: 1, color: { theme: 4 } },
  ],
};
```

**Border** — each side is `{ style, color? }`.

| Field | What it does |
|---|---|
| `left` / `right` / `top` / `bottom` | One edge. |
| `diagonal` | The diagonal line(s). |
| `diagonalUp`<br><sub>Default: `false`</sub> | Draws the diagonal from bottom-left to top-right. |
| `diagonalDown`<br><sub>Default: `false`</sub> | Draws the diagonal from top-left to bottom-right. |

Line styles: `thin`, `medium`, `thick`, `dashed`, `dotted`, `double`, `hair`, `mediumDashed`, `dashDot`, `mediumDashDot`, `dashDotDot`, `mediumDashDotDot`, `slantDashDot`. Without `color` the line uses Excel's automatic colour (black).

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Borders');
const thin = { style: 'thin', color: '#BFBFBF' };

ws.getCell('B2').border = {
  top: thin,
  left: thin,
  right: thin,
  bottom: { style: 'double' },
};
ws.getCell('B4').border = {
  diagonal: { style: 'dashed', color: '#FF0000' },
  diagonalUp: true,
  diagonalDown: true,
};
```

**Alignment**

| Field | What it does |
|---|---|
| `horizontal`<br><sub>Default: `'general'`</sub> | `'general'`, `'left'`, `'center'`, `'right'`, `'fill'`, `'justify'`, `'centerContinuous'`, `'distributed'`. |
| `vertical`<br><sub>Default: `'bottom'`</sub> | `'top'`, `'center'`, `'bottom'`, `'justify'`, `'distributed'`. |
| `wrapText`<br><sub>Default: `false`</sub> | Wraps long text onto more lines. |
| `shrinkToFit`<br><sub>Default: `false`</sub> | Shrinks text to fit the width. |
| `indent`<br><sub>Default: `0`</sub> | Indent steps from the aligned edge. |
| `textRotation`<br><sub>Default: `0`</sub> | `0`–`90` turns text counter-clockwise, `91`–`180` clockwise (`90 + degrees`), `255` stacks letters vertically. |
| `readingOrder`<br><sub>Default: `'context'`</sub> | `'context'`, `'ltr'` or `'rtl'`. |

**Protection** — takes effect when the sheet is protected (see `excel-forge/protection`).

| Field | What it does |
|---|---|
| `locked`<br><sub>Default: `true`</sub> | Blocks editing the cell. |
| `hidden`<br><sub>Default: `false`</sub> | Hides the formula in the formula bar. |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Align');

ws.getCell('A1').value = 'Long text that wraps';
ws.getCell('A1').alignment = {
  horizontal: 'center',
  vertical: 'top',
  wrapText: true,
};
ws.getCell('A2').alignment = {
  indent: 2,
  textRotation: 45,
  readingOrder: 'ltr',
  shrinkToFit: true,
};
ws.getCell('A3').protection = {
  locked: false,
  hidden: true,
};
```

**Number formats** — `numFmt` takes any Excel format code. These codes map to Excel's built-in ids; any other code gets a custom id from 164 upward.

| Id | Code |
|---|---|
| 0<br><sub>Code: `General`</sub><br><sub>Id: 20</sub> | `h:mm` |
| 1<br><sub>Code: `0`</sub><br><sub>Id: 21</sub> | `h:mm:ss` |
| 2<br><sub>Code: `0.00`</sub><br><sub>Id: 22</sub> | `m/d/yy h:mm` |
| 3<br><sub>Code: `#,##0`</sub><br><sub>Id: 37</sub> | `#,##0 ;(#,##0)` |
| 4<br><sub>Code: `#,##0.00`</sub><br><sub>Id: 38</sub> | `#,##0 ;[Red](#,##0)` |
| 9<br><sub>Code: `0%`</sub><br><sub>Id: 39</sub> | `#,##0.00;(#,##0.00)` |
| 10<br><sub>Code: `0.00%`</sub><br><sub>Id: 40</sub> | `#,##0.00;[Red](#,##0.00)` |
| 11<br><sub>Code: `0.00E+00`</sub><br><sub>Id: 45</sub> | `mm:ss` |
| 12<br><sub>Code: `# ?/?`</sub><br><sub>Id: 46</sub> | `[h]:mm:ss` |
| 13<br><sub>Code: `# ??/??`</sub><br><sub>Id: 47</sub> | `mmss.0` |
| 14<br><sub>Code: `mm-dd-yy`</sub><br><sub>Id: 48</sub> | `##0.0E+0` |
| 15<br><sub>Code: `d-mmm-yy`</sub><br><sub>Id: 49</sub> | `@` (text) |
| 16<br><sub>Code: `d-mmm`</sub> |  |
| 17<br><sub>Code: `mmm-yy`</sub> |  |
| 18<br><sub>Code: `h:mm AM/PM`</sub> |  |
| 19<br><sub>Code: `h:mm:ss AM/PM`</sub> |  |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Formats');
const put = (a, v, f) => {
  ws.getCell(a).value = v;
  ws.getCell(a).numFmt = f;
};

put('A1', 1234.5, '#,##0.00');         // 1,234.50
put('A2', 0.075, '0.0%');              // 7.5%
put('A3', 42, '#,##0 "USD"');          // 42 USD
put('A4', -5, '#,##0;[Red]-#,##0');    // red -5
put('A5', new Date('2024-03-15'), 'd mmm yyyy');
put('A6', '00123', '@');               // keep as text
```

**Colours** (`Color`) — used by fonts, fills, borders and tab colours.

| Form | What it does |
|---|---|
| Hex string<br><sub>Example: `'#4472C4'`, `'#F00'`, `'#804472C4'`, `'4472C4'`</sub> | RGB, short RGB, or ARGB with alpha first; the `#` is optional. Read back as `'#FFRRGGBB'` (upper case). |
| Theme<br><sub>Example: `{ theme: 4 }`</sub> | A colour from the workbook theme; `4`–`9` are Accent 1–6. |
| Theme + tint<br><sub>Example: `{ theme: 4, tint: 0.4 }`</sub> | Theme colour made lighter (`tint` > 0, up to 1) or darker (< 0, down to -1). |
| Indexed<br><sub>Example: `{ indexed: 10 }`</sub> | Colour from Excel's legacy 64-colour palette. |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Colors');
const c = ws.getCell('A1');

c.font = { color: '#f00' };
console.log(c.font.color);    // '#FFFF0000'
c.font = { color: { theme: 4, tint: -0.25 } };
c.fill = { type: 'solid', color: { indexed: 22 } };
ws.tabColor = '#00B050';
```

**Row and column default styles** — `row.style` and `column.style` set a default for new cells in that row or column. Setting one also merges its fields into every existing cell there, so `row.style = { font: { bold: true } }` keeps each cell's number format. A cell's own style wins over its row's, and a row's wins over its column's.

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Defaults');
ws.addRow(['Name', 'Amount']);
ws.getCell('B2').value = 9.5;
ws.getCell('B2').numFmt = '0.00';

ws.getRow(1).style = {
  font: { bold: true },
  fill: { type: 'solid', color: '#DDEBF7' },
};
ws.getColumn('B').style = {
  font: { color: '#1F4E79' },
};

ws.getCell('B3').value = 12; // gets column B style
console.log(ws.getCell('B2').numFmt); // '0.00'
console.log(ws.getCell('B3').font.color);
// '#FF1F4E79'
```

**Advanced: the style pool** (`wb.styles`) — every distinct style gets a number id. You rarely need it; it helps when you style millions of cells and want to reuse one id.

| Member | What it does |
|---|---|
| `intern(style)`<br><sub>Returns: `number`</sub> | Id for a style (`0` = default). Equal styles share an id. |
| `get(id)`<br><sub>Returns: `Style`</sub> | The frozen style for an id. |
| `merge(id, patch)`<br><sub>Returns: `number`</sub> | Id of style `id` with top-level fields replaced (`null` removes one). |
| `size`<br><sub>Returns: `number`</sub> | Number of distinct cell styles. |

```ts
import { createWorkbook } from 'excel-forge';

const wb = createWorkbook();
const ws = wb.addWorksheet('Fast');
const bold = wb.styles.intern({ font: { bold: true } });

for (let r = 1; r <= 1000; r++) {
  ws.setValueAt(r, 1, r);
  ws.setStyleIdAt(r, 1, bold);
}
console.log(wb.styles.size); // 2 (default + bold)
```

</details>

<details>
<summary><b>🧭 Addresses</b> — convert between A1 text and numbers</summary>

| Function | What it does |
|---|---|
| `columnToLetters(n)`<br><sub>Returns: `string`</sub> | `1` → `'A'`, `28` → `'AB'`, `16384` → `'XFD'`. |
| `lettersToColumn(s)`<br><sub>Returns: `number`</sub> | `'AB'` → `28` (any case). |
| `parseAddress(a)`<br><sub>Returns: `{ row, col }`</sub> | `'B3'` or `'$B$3'` → `{ row: 3, col: 2 }`. |
| `formatAddress(row, col, abs?)`<br><sub>Returns: `string`</sub> | `(3, 2)` → `'B3'`; `abs: true` → `'$B$3'`. |
| `parseRange(r)`<br><sub>Returns: `{ top, left, bottom, right }`</sub> | `'A1:C3'`, `'A1'`, `'A:C'` (whole columns), `'2:5'` (whole rows). Reversed corners are put in order. |
| `formatRange(r, abs?)`<br><sub>Returns: `string`</sub> | The reverse of `parseRange`. |
| `quoteSheetName(name)`<br><sub>Returns: `string`</sub> | Adds quotes for formulas when needed: `My Sheet` → `'My Sheet'`. |

```ts
import {
  columnToLetters, lettersToColumn, parseAddress,
  formatAddress, parseRange, formatRange,
  quoteSheetName,
} from 'excel-forge';

console.log(columnToLetters(28));      // 'AB'
console.log(lettersToColumn('xfd'));   // 16384
console.log(parseAddress('$B$3'));     // { row: 3, col: 2 }
console.log(formatAddress(3, 2, true)); // '$B$3'
console.log(parseRange('C3:A1'));
// { top: 1, left: 1, bottom: 3, right: 3 }
console.log(formatRange({
  top: 1, left: 1, bottom: 3, right: 3,
}));                                   // 'A1:C3'
console.log(quoteSheetName('My Sheet')); // "'My Sheet'"
```

</details>

<details>
<summary><b>🚨 Errors</b> — typed errors with a stable <code>code</code></summary>

Every error the library throws on purpose extends `ExcelForgeError`. Each has a stable `code` string and a `name` equal to its class name, so you can branch with `instanceof` or on `err.code`. All classes are exported from `excel-forge`.

| Class | Thrown when |
|---|---|
| `ExcelForgeError`<br><sub>`code`: (varies)</sub> | Base class of all the errors below. |
| `InvalidAddressError`<br><sub>`code`: `INVALID_ADDRESS`</sub> | An A1 address, range or column letters is malformed or outside the sheet (1,048,576 rows × 16,384 columns), e.g. `getCell('1A')`. |
| `InvalidSheetNameError`<br><sub>`code`: `INVALID_SHEET_NAME`</sub> | A sheet name breaks the naming rules (`addWorksheet`, `ws.name = …`). |
| `DuplicateNameError`<br><sub>`code`: `DUPLICATE_NAME`</sub> | A sheet name is already taken, or a defined name already exists in that scope. |
| `InvalidValueError`<br><sub>`code`: `INVALID_VALUE`</sub> | A value or setting is outside what Excel stores: `NaN`/`Infinity`, text over 32,767 characters, an invalid `Date` or one before the date-system start, an unknown error code, an empty or over-8,192-character formula, an empty hyperlink, a row/column outside the sheet, row height outside 0–409, column width outside 0–255, outline level outside 0–7, a one-cell merge, a bad freeze, a bad colour string, an unregistered named style, or a `moveWorksheet` position out of range. Add-on modules use it for their own checks too. |
| `OverlappingMergeError`<br><sub>`code`: `OVERLAPPING_MERGE`</sub> | `mergeCells` overlaps an existing merge. |
| `InvalidDefinedNameError`<br><sub>`code`: `INVALID_DEFINED_NAME`</sub> | A defined name breaks the naming rules, looks like a cell address, or has an empty reference. |
| `TooManyStylesError`<br><sub>`code`: `TOO_MANY_STYLES`</sub> | The workbook passes Excel's 64,000 distinct cell styles. |
| `WorkbookValidationError`<br><sub>`code`: `WORKBOOK_INVALID`</sub> | The pre-write check in `writeXlsx` / `validateWorkbook` finds problems. `err.issues` lists `{ code, message, sheet? }` with codes such as `NO_SHEETS`, `NO_VISIBLE_SHEET`, `TOO_MANY_HYPERLINKS` (over 65,530 on a sheet) and `FILTER_HEADER_MERGED`. |
| `InvalidFileError`<br><sub>`code`: `INVALID_FILE`</sub> | A file being read is a damaged ZIP or XLSX package. |
| `LimitExceededError`<br><sub>`code`: `LIMIT_EXCEEDED`</sub> | A reader safety limit is passed (zip bomb, too many entries, XML nested too deep…). |
| `SecurityError`<br><sub>`code`: `SECURITY`</sub> | A file being read tries something unsafe (path traversal, a DTD, duplicate ZIP entries…). |
| `XmlParseError`<br><sub>`code`: `XML_PARSE`</sub> | A part of the file holds malformed XML; the message gives the offset. |
| `EncryptedWorkbookError`<br><sub>`code`: `ENCRYPTED_OR_LEGACY`</sub> | The file is a password-protected workbook or a legacy `.xls`. Pass `{ password }` to `readXlsx`, or read `.xls` with `excel-forge/legacy`. |
| `UnsupportedFeatureError`<br><sub>`code`: `UNSUPPORTED`</sub> | The input uses a variant outside the library's range, e.g. an unusual encryption type or ZIP compression method. |

```ts
import {
  createWorkbook, ExcelForgeError, InvalidValueError,
  DuplicateNameError, OverlappingMergeError,
} from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';

const wb = createWorkbook();
const ws = wb.addWorksheet('Data');

try {
  wb.addWorksheet('data');
} catch (e) {
  console.log(e instanceof DuplicateNameError); // true
  console.log(e.code); // 'DUPLICATE_NAME'
}

try {
  ws.getCell('A1').value = NaN;
} catch (e) {
  console.log(e instanceof InvalidValueError); // true
}

ws.mergeCells('A1:B2');
try {
  ws.mergeCells('B2:C3');
} catch (e) {
  console.log(e instanceof OverlappingMergeError);
}

ws.state = 'hidden';
try {
  await writeXlsx(wb);
} catch (e) {
  if (e instanceof ExcelForgeError) {
    console.log(e.code); // 'WORKBOOK_INVALID'
    console.log(e.issues[0].code);
    // 'NO_VISIBLE_SHEET'
  }
}
```

</details>

---

### 💾 Reading and writing files

Every file format has its own small entry point, so your bundle carries just the code you import.

| Import | What you get |
| --- | --- |
| `excel-forge/writer` | `writeXlsx`, `validateWorkbook`, `collectIssues` |
| `excel-forge/reader` | `readXlsx`, `DEFAULT_LIMITS`, `SAFE_LIMITS`, `NO_LIMITS` |
| `excel-forge/rows` | `writeRows`, `readRows` (plain arrays) |
| `excel-forge/streaming` | `createStreamingWriter`, `streamRows`, `listSheets` |
| `excel-forge/csv` | `parseCsv`, `toCsv`, `worksheetToCsv`, `addWorksheetFromCsv` |
| `excel-forge/number-format` | `formatValue`, `resolveFormat` |
| `excel-forge/browser` | `downloadWorkbook`, `readFileBytes`, `XLSX_MIME` |
| `excel-forge/node` | `readXlsxFile`, `writeXlsxFile` |
| `excel-forge/legacy` | `.xls`, `.xlsb` and `.ods` readers, `.ods` writer |
| `excel-forge/crypto` | `encryptWorkbook`, `decryptWorkbook`, `isEncrypted` |
| `excel-forge/passthrough` | `passthrough` (keeps extra parts on round trips) |

<details>
<summary><b>📝 writeXlsx</b> — turn a workbook into .xlsx bytes</summary>

`writeXlsx(workbook, options?)` returns a `Promise<Uint8Array>` holding a complete `.xlsx` file. Save it, send it, or hand it to `downloadWorkbook`.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';

const wb = createWorkbook();
const ws = wb.addWorksheet('Sales');
ws.addRow(['Product', 'Qty']);
ws.addRow(['Keyboard', 2]);

const bytes = await writeXlsx(wb, {
  compression: 'deflate',
  now: new Date('2024-01-01T00:00:00Z'),
});
// bytes is a Uint8Array: a ready .xlsx file
```

| Option | What it does |
|---|---|
| `compression`<br><sub>Default: `'deflate'`</sub> | `'deflate'` or `'store'`. Deflate uses the platform's `CompressionStream`; elsewhere the file is stored. |
| `sharedStrings`<br><sub>Default: `true`</sub> | `true` writes a shared strings table; `false` writes inline strings. |
| `validate`<br><sub>Default: `true`</sub> | Runs `validateWorkbook` first and throws on problems. |
| `now`<br><sub>Default: current time</sub> | `Date` used for document properties the workbook leaves unset. |
| `template`<br><sub>Default: `false`</sub> | `true` writes a template (`.xltx`; `.xltm` with macros). |
| `zip64`<br><sub>Default: `false`</sub> | Forces ZIP64 records. They are added automatically when the file needs them. |
| `password` | Password-to-open (Agile AES-256). The encryption code loads on demand. |
| `compactRefs`<br><sub>Default: `false`</sub> | Skips the cell reference on cells that follow their neighbour. Smaller, faster files for big sheets, read by Excel and this library. Keep `false` for readers such as ExcelJS that expect a reference on every cell. |

**Before writing: validation.** `writeXlsx` checks the workbook for combinations that make Excel show a repair prompt. You can run the same check yourself:

- `collectIssues(wb)` returns an array of `{ code, message, sheet? }`.
- `validateWorkbook(wb)` throws a `WorkbookValidationError` (code `WORKBOOK_INVALID`) with the list in `error.issues`.

```ts
import { createWorkbook } from 'excel-forge';
import {
  collectIssues,
  validateWorkbook,
} from 'excel-forge/writer';

const wb = createWorkbook();
console.log(collectIssues(wb));
// → [{ code: 'NO_SHEETS', message: '…' }]

try {
  validateWorkbook(wb);
} catch (err) {
  console.log(err.code); // → 'WORKBOOK_INVALID'
  console.log(err.issues[0].code); // → 'NO_SHEETS'
}
```

| Issue code | Raised when |
| --- | --- |
| `NO_SHEETS` | The workbook has zero worksheets. |
| `NO_VISIBLE_SHEET` | Every worksheet is hidden. |
| `TOO_MANY_HYPERLINKS` | A sheet holds more than 65,530 hyperlinks. |
| `FILTER_HEADER_MERGED` | The AutoFilter header row crosses a vertically merged range. |
| `VALIDATION_LIST_TOO_LONG` | A data-validation list is over 255 characters (move the items into cells and use `source`). |

</details>

<details>
<summary><b>📖 readXlsx</b> — open .xlsx / .xlsm files as a workbook</summary>

`readXlsx(input, options?)` returns a `Promise<Workbook>`. `input` can be a `Uint8Array` (a Node `Buffer` works too), an `ArrayBuffer`, any `ArrayBufferView`, or a `Blob` / `File`.

```ts
import { readXlsx } from 'excel-forge/reader';

const wb = await readXlsx(bytes, {
  sheets: ['Sales'],
  cellDates: true,
  dateMode: 'utc',
});
const ws = wb.getWorksheet('Sales');
console.log(ws.getCell('A2').value); // → 'Keyboard'
```

| Option | What it does |
|---|---|
| `password` | Opens a password-protected workbook. The decryption code loads on demand. |
| `limits`<br><sub>Default: `DEFAULT_LIMITS`</sub> | `Partial<ReaderLimits>` safety caps (see below). |
| `features`<br><sub>Default: `[]`</sub> | Extra parsers to run, e.g. `[tablesReader]`. |
| `dateMode`<br><sub>Default: `'utc'`</sub> | `'utc'` or `'local'`: how date serials become JS `Date`s. |
| `cellDates`<br><sub>Default: `true`</sub> | Numbers with a date format become `Date` objects. `false` keeps the serial number. |
| `sheets`<br><sub>Default: every sheet</sub> | Sheet names to load; the rest are skipped. |

**Reader features.** Cell values, styles, merges, hyperlinks, columns and rows load every time. Richer objects load when you pass their reader in `features`, so their parsing code stays out of your bundle until you ask for it:

| Reader | Loads |
|---|---|
| `tablesReader`<br><sub>Import from: `excel-forge/tables`</sub> | Tables |
| `validationReader`<br><sub>Import from: `excel-forge/validation`</sub> | Data validation |
| `conditionalFormattingReader`<br><sub>Import from: `excel-forge/conditional-formatting`</sub> | Conditional formats |
| `notesReader`<br><sub>Import from: `excel-forge/comments`</sub> | Notes and threaded comments |
| `filtersReader`<br><sub>Import from: `excel-forge/filters`</sub> | AutoFilter and sort state |
| `imagesReader`<br><sub>Import from: `excel-forge/images`</sub> | Floating images |
| `cellImagesReader`<br><sub>Import from: `excel-forge/cell-images`</sub> | Images placed in cells |
| `chartsReader`<br><sub>Import from: `excel-forge/charts`</sub> | Chart type, title, series |
| `chartExReader`<br><sub>Import from: `excel-forge/chartex`</sub> | chartEx charts (waterfall, funnel…) |
| `shapesReader`<br><sub>Import from: `excel-forge/shapes`</sub> | Shapes and text boxes |
| `sparklinesReader`<br><sub>Import from: `excel-forge/sparklines`</sub> | Sparklines |
| `printReader`<br><sub>Import from: `excel-forge/print`</sub> | Page setup, print area, breaks |
| `protectionReader`<br><sub>Import from: `excel-forge/protection`</sub> | Sheet protection |
| `passthrough`<br><sub>Import from: `excel-forge/passthrough`</sub> | Keeps pivots, theme, links… (see below) |

```ts
import { readXlsx, SAFE_LIMITS } from 'excel-forge/reader';
import {
  tablesReader,
  getTables,
} from 'excel-forge/tables';
import { notesReader } from 'excel-forge/comments';

const wb = await readXlsx(upload, {
  limits: SAFE_LIMITS,
  features: [tablesReader, notesReader],
});
const ws = wb.worksheets[0];
console.log(getTables(ws).length);
```

**Safety limits.** By default a file is read as long as memory allows, just like Excel. Integrity checks (CRC, declared sizes, safe paths, DTD blocking) run every time. For untrusted uploads on a server, pass `SAFE_LIMITS` or your own numbers; a file over a limit throws `LimitExceededError`.

| Limit | Values |
|---|---|
| `maxEntries` | `SAFE_LIMITS`: 10,000<br>`NO_LIMITS` / `DEFAULT_LIMITS`: `Infinity` |
| `maxUncompressedBytes` | `SAFE_LIMITS`: 1 GiB<br>`NO_LIMITS` / `DEFAULT_LIMITS`: `Infinity` |
| `maxEntryBytes` | `SAFE_LIMITS`: 256 MiB<br>`NO_LIMITS` / `DEFAULT_LIMITS`: `Infinity` |
| `maxCompressionRatio` | `SAFE_LIMITS`: 1000<br>`NO_LIMITS` / `DEFAULT_LIMITS`: `Infinity` |
| `ratioThresholdBytes` | `SAFE_LIMITS`: 1 MiB<br>`NO_LIMITS` / `DEFAULT_LIMITS`: `0` |
| `maxXmlDepth` | `SAFE_LIMITS`: 256<br>`NO_LIMITS` / `DEFAULT_LIMITS`: `Infinity` |
| `maxAttributes` | `SAFE_LIMITS`: 1000<br>`NO_LIMITS` / `DEFAULT_LIMITS`: `Infinity` |
| `maxTextLength` | `SAFE_LIMITS`: 32 MiB<br>`NO_LIMITS` / `DEFAULT_LIMITS`: `Infinity` |
| `maxSharedStrings` | `SAFE_LIMITS`: 10,000,000<br>`NO_LIMITS` / `DEFAULT_LIMITS`: `Infinity` |

`DEFAULT_LIMITS` is the same object as `NO_LIMITS`. When you pass a partial object, the fields you leave out stay unlimited, and `0` or a negative number also means unlimited:

```ts
import { readXlsx } from 'excel-forge/reader';

const wb = await readXlsx(upload, {
  limits: { maxUncompressedBytes: 50 * 1024 * 1024 },
});
```

</details>

<details>
<summary><b>📋 Rows API</b> — plain arrays in, plain arrays out</summary>

The smallest way to make or read a sheet: plain arrays, straight to and from bytes.

**`writeRows(input, options?)`** returns `Promise<Uint8Array>`. `input` is one of:

- an array of rows: `[['a', 1], ['b', 2]]` (one sheet named `Sheet1`)
- one sheet object: `{ name, rows, widths, formats, header }`
- an array of sheet objects (one sheet each)

A cell (`RowValue`) is a `string`, `number`, `boolean`, `Date`, `null`, `undefined`, an error value, or `{ formula, result? }`.

| Sheet field | What it does |
|---|---|
| `rows` | The rows (index 0 = column A). |
| `name`<br><sub>Default: `Sheet1`, `Sheet2`…</sub> | Sheet name. |
| `widths` | Column widths in characters. |
| `formats` | Number format per column, e.g. `'#,##0.00'`. |
| `header`<br><sub>Default: `false`</sub> | Row 1 is bold and frozen, with filter buttons. |

| Option | What it does |
|---|---|
| `compression`<br><sub>Default: `'deflate'`</sub> | `'deflate'` or `'store'`. |
| `dateFormat`<br><sub>Default: `'yyyy-mm-dd'`</sub> | Default format for `Date` cells (a column's `formats` entry wins). |
| `date1904`<br><sub>Default: `false`</sub> | Use the 1904 date system. |
| `dateMode`<br><sub>Default: `'utc'`</sub> | `'utc'` or `'local'` when turning `Date`s into serials. |

```ts
import { writeRows, readRows } from 'excel-forge/rows';

const file = await writeRows({
  name: 'People',
  header: true,
  widths: [20, 8],
  formats: [undefined, '0', 'dd mmm yyyy'],
  rows: [
    ['Name', 'Age', 'Born'],
    ['Ada', 36, new Date('1985-12-10T00:00:00Z')],
    ['Total', { formula: 'SUM(B2)', result: 36 }],
  ],
});

const [people] = await readRows(file, { sheet: 'People' });
console.log(people.name); // → 'People'
console.log(people.rows[1]);
// → ['Ada', 36, 1985-12-10T00:00:00.000Z]
console.log(people.rows[2]); // → ['Total', 36]
```

**`readRows(input, options?)`** returns `Promise<RowsResult[]>`, one entry per sheet: `{ name, state, rows }`. `state` is `'visible'`, `'hidden'` or `'veryHidden'`. `rows[0]` is row 1 and `rows[0][0]` is cell A1. Each row ends at its last filled cell, empty cells in between are `null`, and formula cells give their cached result.

| Option | What it does |
|---|---|
| `sheet`<br><sub>Default: every sheet</sub> | Sheet name or 0-based index. |
| `cellDates`<br><sub>Default: `true`</sub> | Date-formatted numbers become `Date`s. |
| `dateMode`<br><sub>Default: `'utc'`</sub> | `'utc'` or `'local'`. |
| `limits`<br><sub>Default: `DEFAULT_LIMITS`</sub> | Reader safety limits. |

</details>

<details>
<summary><b>🌊 Streaming</b> — huge files with steady memory use</summary>

**`createStreamingWriter(options?)`** writes rows straight into the ZIP as you add them, so memory stays flat for millions of rows.

| Option | What it does |
|---|---|
| `sink` | A `WritableStream<Uint8Array>` or a `(chunk) => void \| Promise<void>` function that receives the bytes. Leave it out and `finalize()` returns the whole file. |
| `compression`<br><sub>Default: `'deflate'`</sub> | `'deflate'` or `'store'`. |
| `sharedStrings`<br><sub>Default: `false`</sub> | `true` builds a shared strings table: smaller files, memory grows with unique strings. `false` writes inline strings. |
| `dateFormat`<br><sub>Default: `'yyyy-mm-dd'`</sub> | Default format for `Date` cells (a column's `formats` entry wins). |
| `date1904`<br><sub>Default: `false`</sub> | Use the 1904 date system. |
| `dateMode`<br><sub>Default: `'utc'`</sub> | `'utc'` or `'local'`. |

The writer object:

- `addWorksheet(name, layout?)` starts a sheet (and finishes the previous one). `layout` takes the same `widths`, `formats` and `header` fields as the Rows API. It returns a sheet with `name`, `addRow(values)` and `commit()`.
- `addRow(values)` appends to the current sheet. Await it to respect the sink's backpressure.
- `finalize()` writes the remaining parts. It resolves to the file bytes, or to `undefined` when a sink received them.
- `bytesWritten` counts the bytes produced so far.

```ts
import {
  createStreamingWriter,
} from 'excel-forge/streaming';

const writer = createStreamingWriter();
const log = writer.addWorksheet('Log', {
  header: true,
  widths: [12, 30],
  formats: ['yyyy-mm-dd'],
});
await log.addRow(['Date', 'Message']);
await writer.addRow([new Date(), 'started']);

const file = await writer.finalize(); // Uint8Array
console.log(writer.bytesWritten === file.length); // → true
```

Streaming to a file in Node:

```ts
import { createWriteStream } from 'node:fs';
import { Writable } from 'node:stream';
import {
  createStreamingWriter,
} from 'excel-forge/streaming';

const out = createWriteStream('big.xlsx');
const writer = createStreamingWriter({
  sink: Writable.toWeb(out),
  sharedStrings: false,
});
writer.addWorksheet('Data');
for (let i = 1; i <= 100_000; i++) {
  await writer.addRow([i, `row ${i}`, i * 1.5]);
}
await writer.finalize();
// → undefined (the bytes went to the sink)
```

**`streamRows(input, options?)`** is an async generator that walks one sheet row by row. Each item is `{ row, values }`: `row` is the 1-based row number, `values[0]` is column A, empty cells are `null`, and formulas give their cached result.

| Option | What it does |
|---|---|
| `sheet`<br><sub>Default: first sheet</sub> | Sheet name or 0-based index. |
| `cellDates`<br><sub>Default: `true`</sub> | Date-formatted numbers become `Date`s. |
| `dateMode`<br><sub>Default: `'utc'`</sub> | `'utc'` or `'local'`. |
| `limits`<br><sub>Default: `DEFAULT_LIMITS`</sub> | Reader safety limits. |

**`listSheets(input, options?)`** gives the sheet names and visibility (`[{ name, state }]`) in workbook order, reading zero cell data. Its one option is `limits`.

```ts
import {
  listSheets,
  streamRows,
} from 'excel-forge/streaming';

console.log(await listSheets(file));
// → [{ name: 'Log', state: 'visible' }]

for await (const { row, values } of streamRows(file, {
  sheet: 'Log',
})) {
  console.log(row, values);
}
// → 1 ['Date', 'Message']
// → 2 [2024-…T…Z, 'started']
```

</details>

<details>
<summary><b>🧾 CSV</b> — parse, write and convert sheets</summary>

The CSV module follows RFC 4180: quoted fields, doubled quotes, CR / LF / CRLF line endings, line breaks inside quotes, and a leading UTF-8 BOM.

**`parseCsv(text, options?)`** returns rows of fields (`(string | number | boolean)[][]`).

| Option | What it does |
|---|---|
| `delimiter`<br><sub>Default: auto</sub> | Field separator. Auto-detects `,` `;` tab or `\|` from the first line. |
| `inferTypes`<br><sub>Default: `false`</sub> | Numeric text becomes numbers; `TRUE` / `FALSE` become booleans. |
| `maxLength`<br><sub>Default: 256 MB</sub> | Largest input accepted, in characters. |

**`toCsv(rows, options?)`** turns rows of cell values into CSV text. Dates become ISO 8601 and formulas give their cached result.

| Option | What it does |
|---|---|
| `delimiter`<br><sub>Default: `','`</sub> | Field separator. |
| `eol`<br><sub>Default: `'\r\n'`</sub> | Line ending: `'\r\n'` or `'\n'`. |
| `bom`<br><sub>Default: `false`</sub> | Adds a UTF-8 BOM so Excel shows accented text correctly. |
| `escapeFormulas`<br><sub>Default: `false`</sub> | Prefixes fields starting with `=` `+` `-` `@` tab or CR with `'` (guards against CSV injection). |

```ts
import { parseCsv, toCsv } from 'excel-forge/csv';

parseCsv('name;qty\nPens;12');
// → [['name', 'qty'], ['Pens', '12']]

parseCsv('a,b\n"x, y",TRUE\n3,4.5', {
  inferTypes: true,
});
// → [['a', 'b'], ['x, y', true], [3, 4.5]]

toCsv([['Name', 'Note'], ['Ada', 'says "hi"']], {
  eol: '\n',
});
// → 'Name,Note\nAda,"says ""hi"""\n'

toCsv([['=1+1']], { escapeFormulas: true });
// → "'=1+1\r\n"
```

**`addWorksheetFromCsv(workbook, name, text, options?)`** adds a new sheet filled from CSV and returns it. It takes the `parseCsv` options, with `inferTypes` on by default.

**`worksheetToCsv(sheet, options?)`** returns the CSV text of a sheet's used range (values). It takes the `toCsv` options.

```ts
import { createWorkbook } from 'excel-forge';
import {
  addWorksheetFromCsv,
  worksheetToCsv,
} from 'excel-forge/csv';

const wb = createWorkbook();
const ws = addWorksheetFromCsv(
  wb,
  'Imported',
  'id,amount\n1,9.5\n2,12',
);
console.log(ws.getCell('B2').value); // → 9.5 (a number)

const csv = worksheetToCsv(ws, {
  delimiter: ';',
  bom: true,
});
// → '﻿id;amount\r\n1;9.5\r\n2;12\r\n'
```

</details>

<details>
<summary><b>🔢 Number formats</b> — show values the way Excel does</summary>

- **`formatValue(value, format?, options?)`** returns the text Excel displays for `value` under `format`. `format` is a format code string or a built-in format id (0–49). Leave `format` out to get `General`. The one option is `date1904`.
- **`resolveFormat(format)`** returns the format code string for a built-in id, passes a code string through, and gives `'General'` for `undefined`.

```ts
import {
  formatValue,
  resolveFormat,
} from 'excel-forge/number-format';

const d = new Date(Date.UTC(2024, 2, 5, 14, 30));

formatValue(d, 'yyyy-mm-dd'); // → '2024-03-05'
formatValue(d, 'dd mmm yyyy h:mm AM/PM');
// → '05 Mar 2024 2:30 PM'
formatValue(45000, 14); // → '03-15-23' (serial)
formatValue(1.5, '[h]:mm'); // → '36:00'

formatValue(1234.5, '$#,##0.00'); // → '$1,234.50'
formatValue(-1234.5, '$#,##0.00;[Red]($#,##0.00)');
// → '($1,234.50)'
formatValue(1234.5, '[$€-407] #,##0.00');
// → '€ 1,234.50'

formatValue(0.256, '0.0%'); // → '25.6%'
formatValue(0.256, 9); // → '26%'
formatValue(1234567.891, '#,##0'); // → '1,234,568'

resolveFormat(14); // → 'mm-dd-yy'
resolveFormat(4); // → '#,##0.00'
resolveFormat(undefined); // → 'General'
```

</details>

<details>
<summary><b>🌐 Browser and Node helpers</b> — download, upload, files on disk</summary>

**Browser** (`excel-forge/browser`):

- `downloadWorkbook(bytes, fileName, options?)` saves the bytes as a file through a Blob and an object URL with the right MIME type. With `{ share: true }` it opens the Web Share sheet first where the browser can share files (handy on iOS Safari). `share` defaults to `false`.
- `readFileBytes(file)` reads a `File` / `Blob` from `<input type="file">` or drag-and-drop into a `Uint8Array`.
- `XLSX_MIME` is `'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'`.

```ts
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  downloadWorkbook,
  readFileBytes,
} from 'excel-forge/browser';

// Save
const bytes = await writeXlsx(wb);
await downloadWorkbook(bytes, 'report.xlsx', {
  share: true,
});

// Open
input.addEventListener('change', async () => {
  const data = await readFileBytes(input.files[0]);
  const book = await readXlsx(data);
});
```

**Node** (`excel-forge/node`):

- `readXlsxFile(path, options?)` reads a file from disk; it takes every `readXlsx` option.
- `writeXlsxFile(workbook, path, options?)` writes a file to disk; it takes every `writeXlsx` option.

```ts
import { createWorkbook } from 'excel-forge';
import {
  readXlsxFile,
  writeXlsxFile,
} from 'excel-forge/node';

const wb = createWorkbook();
wb.addWorksheet('Notes').addRow(['Hello']);
await writeXlsxFile(wb, 'notes.xlsx', {
  compression: 'deflate',
});

const back = await readXlsxFile('notes.xlsx', {
  sheets: ['Notes'],
});
console.log(back.worksheets[0].getCell('A1').value);
// → 'Hello'
```

</details>

<details>
<summary><b>🗂️ Other formats</b> — .xls, .xlsb and .ods</summary>

`excel-forge/legacy` reads older and neighbouring formats into the same `Workbook` model, so everything else in this guide works on the result.

| Function | Reads / writes |
| --- | --- |
| `readSpreadsheet(bytes, options?)` | Detects the format and reads `.xlsx` / `.xlsm`, `.xlsb`, `.ods` or `.xls`. |
| `sniffSpreadsheet(bytes)` | Resolves to `'xlsx'`, `'xlsb'`, `'ods'`, `'xls'`, `'encrypted'` or `'unknown'`. |
| `readXls(bytes, options?)` | Excel 97-2003 (BIFF8): sheets, values, cached formula results, merges, column widths, number formats, bold/italic. |
| `readXlsb(bytes, options?)` | Excel binary: sheets, values, cached formula results, merges, column widths, number formats, bold/italic. |
| `readOds(bytes, options?)` | OpenDocument: values, formulas (converted to Excel syntax), merges, visibility, column widths, basic styles. |
| `writeOds(workbook, options?)` | Workbook → `.ods`: values, formulas, merges, hidden sheets/rows/columns, sizes, basic styles. |
| `excelFormulaToOds(formula)` | `'SUM(A1:B2)'` → `'of:=SUM([.A1:.B2])'` |
| `odsFormulaToExcel(raw)` | `'of:=SUM([.A1:.B2])'` → `'SUM(A1:B2)'` |

The readers take these options (`LegacyReadOptions`):

| Option | What it does |
|---|---|
| `limits`<br><sub>Default: `DEFAULT_LIMITS`</sub> | Reader safety limits, as for `readXlsx`. |
| `dateMode`<br><sub>Default: `'utc'`</sub> | `'utc'` or `'local'`. |
| `cellDates`<br><sub>Default: `true`</sub> | Date-formatted numbers become `Date`s. |

`writeOds` takes `compression` (`'deflate'` by default, or `'store'`).

```ts
import { readFile } from 'node:fs/promises';
import {
  readSpreadsheet,
  sniffSpreadsheet,
  writeOds,
  excelFormulaToOds,
} from 'excel-forge/legacy';

const bytes = await readFile('old-report.xls');
console.log(await sniffSpreadsheet(bytes)); // → 'xls'

const wb = await readSpreadsheet(bytes);
console.log(wb.worksheets.map((s) => s.name));

const ods = await writeOds(wb, { compression: 'deflate' });
console.log(excelFormulaToOds('=Sheet2!A1*2'));
// → 'of:=[$Sheet2.A1]*2'
```

For `.xls` and `.xlsb`, formula cells hold their cached value.

</details>

<details>
<summary><b>🔐 Encryption</b> — password-to-open workbooks</summary>

Password-protected workbooks use the same standard as Excel: Agile encryption with AES-256-CBC, SHA-512, a spin count of 100,000 and an HMAC integrity check. Reading also handles Standard encryption from Excel 2007. It runs on WebCrypto (Node 20+ and browsers).

The quick way is the `password` option on both sides:

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';

const wb = createWorkbook();
wb.addWorksheet('Secret').addRow(['42']);

const locked = await writeXlsx(wb, { password: 's3cret' });
const opened = await readXlsx(locked, {
  password: 's3cret',
});
```

Reading an encrypted file asks for its password by throwing `EncryptedWorkbookError` (code `ENCRYPTED_OR_LEGACY`). A wrong password throws `InvalidValueError`.

`excel-forge/crypto` works on raw bytes when you need the steps apart:

| Function | Returns |
| --- | --- |
| `isEncrypted(bytes)` | `true` for a password-protected workbook. |
| `encryptWorkbook(xlsx, password)` | `Promise<Uint8Array>`: the encrypted file Excel opens with that password. |
| `decryptWorkbook(bytes, password)` | `Promise<Uint8Array>`: plain `.xlsx` bytes, ready for `readXlsx`. |

```ts
import {
  encryptWorkbook,
  decryptWorkbook,
  isEncrypted,
} from 'excel-forge/crypto';

const locked = await encryptWorkbook(xlsx, 's3cret');
console.log(isEncrypted(locked)); // → true

const plain = await decryptWorkbook(locked, 's3cret');
console.log(isEncrypted(plain)); // → false
```

</details>

<details>
<summary><b>🔁 Pass-through</b> — keep everything on read → edit → write</summary>

Add `passthrough` to `features` and the parts of a file that the model leaves alone travel through untouched, so editing a few cells keeps the rest of the workbook intact.

It keeps:

- pivot tables and pivot caches
- external links
- the theme
- data connections
- custom XML and XML maps
- slicer and timeline caches
- the thumbnail

Parts are copied byte for byte together with their relationships, and the `workbook.xml` entries that point at them (`<externalReferences>`, `<pivotCaches>`) are kept with remapped ids. The calculation chain is left for Excel to rebuild.

```ts
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { passthrough } from 'excel-forge/passthrough';

const wb = await readXlsx(bytes, {
  features: [passthrough],
});
wb.getWorksheet('Data').getCell('B2').value = 42;

const updated = await writeXlsx(wb);
// pivots, links and theme are still in `updated`
```

</details>

---

### 🧩 Feature modules

Each feature has its own import path, so your bundle carries just the features you use. The pattern is the same everywhere:

- an **`add*` / `set*` function** puts the feature on a sheet while you build the workbook,
- a **`get*` function** lists what a sheet holds,
- a **`*Reader`** loads the feature back when you open a file: `readXlsx(bytes, { features: [tablesReader] })`.

Exports named `*Handler` (for example `tablesHandler`) are the hooks the writer calls behind the scenes; your code works with the functions listed in each block.

<details>
<summary><b>📋 Tables</b> — turn a range into an Excel table with a header, stripes, filter buttons and a totals row</summary>

An Excel **table** (Insert → Table) is a named range with a styled header row, banded rows, filter buttons and an optional totals row. Formulas can refer to it by name, e.g. `=SUM(Sales[Qty])`.

**Import:** `excel-forge/tables`

| Function | What it does |
| --- | --- |
| `addTable(sheet, options): Table` | Adds a table. Writes the column names into the header cells and `SUBTOTAL` formulas into the totals row. |
| `getTables(sheet): readonly Table[]` | Tables on the sheet. |
| `tablesReader` | Reader feature that loads tables from a file. |

**`TableOptions`**

| Option | What it does |
|---|---|
| `name`<br><sub>Default: required</sub> | Table name, unique in the workbook. |
| `ref`<br><sub>Default: required</sub> | Whole range incl. header and totals rows, e.g. `"A1:E21"`. |
| `headerRow`<br><sub>Default: `true`</sub> | First row of `ref` is the header. |
| `totalsRow`<br><sub>Default: `false`</sub> | Last row of `ref` becomes the totals row. |
| `columns`<br><sub>Default: header cells</sub> | `TableColumnOptions[]`, one per column. |
| `style`<br><sub>Default: see below</sub> | `TableStyleOptions`. |
| `autoFilter`<br><sub>Default: `true`</sub> | Filter buttons on the header row. |

**`TableColumnOptions`**

| Option | What it does |
|---|---|
| `name`<br><sub>Default: required</sub> | Column name (written to the header cell). |
| `totalsRowFunction` | Function for this column's totals cell. |
| `totalsRowLabel` | Text for the totals cell, e.g. `"Total"`. |

**`TableStyleOptions`**

| Option | What it does |
|---|---|
| `theme`<br><sub>Default: `"TableStyleMedium2"`</sub> | Built-in table style name. |
| `showRowStripes`<br><sub>Default: `true`</sub> | Banded rows. |
| `showColumnStripes`<br><sub>Default: `false`</sub> | Banded columns. |
| `showFirstColumn`<br><sub>Default: `false`</sub> | Bold first column. |
| `showLastColumn`<br><sub>Default: `false`</sub> | Bold last column. |

**Style names** follow Excel's gallery: `TableStyleLight1`…`TableStyleLight21`, `TableStyleMedium1`…`TableStyleMedium28`, `TableStyleDark1`…`TableStyleDark11`.

**Totals functions:** `sum`, `average`, `count`, `countNums`, `max`, `min`, `stdDev`, `var`, `none`.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addTable,
  getTables,
  tablesReader,
} from 'excel-forge/tables';

const wb = createWorkbook();
const ws = wb.addWorksheet('Sales');
ws.addRows([
  ['Item', 'Qty', 'Price'],
  ['Pens', 10, 1.5],
  ['Paper', 4, 6],
]);

addTable(ws, {
  name: 'SalesTable',
  ref: 'A1:C4', // header + 2 rows + totals row
  totalsRow: true,
  columns: [
    { name: 'Item', totalsRowLabel: 'Total' },
    { name: 'Qty', totalsRowFunction: 'sum' },
    { name: 'Price', totalsRowFunction: 'average' },
  ],
  style: { theme: 'TableStyleMedium9' },
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [tablesReader],
});
const [t] = getTables(back.getWorksheet('Sales'));
console.log(t.name, t.ref, t.totalsRow);
// SalesTable A1:C4 true
```

</details>

<details>
<summary><b>✅ Data validation</b> — dropdown lists and input rules for cells</summary>

**Data validation** (Data → Data Validation) checks what people type into a cell: pick from a dropdown, a whole number in a range, a date after today, and so on. You can show a hint when the cell is selected and an alert when the value breaks the rule.

**Import:** `excel-forge/validation`

| Function | What it does |
| --- | --- |
| `addDataValidation(sheet, ranges, rule): void` | Attaches a rule to one or more ranges. |
| `getDataValidations(sheet)` | Returns `{ ranges, rule }[]` for the sheet. |
| `validationReader` | Reader feature that loads rules from a file. |

`ranges` takes one range (`"A2:A100"`), several separated by spaces (`"A2:A100 C2:C100"`) or whole columns (`"B:B"`).

**Rule types** (`type`): `list`, `whole`, `decimal`, `date`, `time`, `textLength`, `custom`.

**Options for every rule**

| Option | What it does |
|---|---|
| `allowBlank` | `true` lets the cell stay empty. |
| `prompt` | Hint on select: `{ title?, message }`. |
| `error` | Alert: `{ title?, message, style? }`. |

**Error styles** (`error.style`): `stop` (default, blocks the value), `warning` (asks to confirm), `information` (just informs).

**`list` rule**

| Option | What it does |
|---|---|
| `values` | Literal items, up to 255 characters in total. |
| `source` | Range or name, e.g. `"Lists!$A$1:$A$20"`. |
| `hideDropdown`<br><sub>Default: `false`</sub> | Hides the in-cell arrow. |

**`whole` / `decimal` / `date` / `time` / `textLength` rule**

| Option | What it does |
|---|---|
| `operator`<br><sub>Default: `between`</sub> | How to compare. |
| `formula1`<br><sub>Default: required</sub> | `number`, formula text (`"=TODAY()"`) or `Date`. |
| `formula2` | Upper bound for `between` / `notBetween`. |

**Operators:** `between`, `notBetween`, `equal`, `notEqual`, `greaterThan`, `lessThan`, `greaterThanOrEqual`, `lessThanOrEqual`.

**`custom` rule:** `formula` — a formula that returns TRUE for valid input, e.g. `'ISNUMBER(SEARCH("@",B2))'`.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addDataValidation,
  getDataValidations,
  validationReader,
} from 'excel-forge/validation';

const wb = createWorkbook();
const ws = wb.addWorksheet('Form');

addDataValidation(ws, 'A2:A50', {
  type: 'list',
  values: ['Active', 'Paused', 'Closed'],
  prompt: { title: 'Status', message: 'Pick one' },
});
addDataValidation(ws, 'B2:B50', {
  type: 'whole',
  operator: 'between',
  formula1: 1,
  formula2: 100,
  error: {
    title: 'Out of range',
    message: 'Enter 1 to 100',
    style: 'warning',
  },
});
addDataValidation(ws, 'C2:C50', {
  type: 'date',
  operator: 'greaterThanOrEqual',
  formula1: '=TODAY()',
});
addDataValidation(ws, 'D2:D50', {
  type: 'custom',
  formula: 'ISNUMBER(SEARCH("@",D2))',
  allowBlank: true,
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [validationReader],
});
const rules = getDataValidations(back.getWorksheet('Form'));
for (const r of rules) console.log(r.ranges, r.rule.type);
// A2:A50 list · B2:B50 whole · C2:C50 date · D2:D50 custom
```

</details>

<details>
<summary><b>🎨 Conditional formatting</b> — colour cells by their values: highlights, color scales, data bars, icons</summary>

**Conditional formatting** (Home → Conditional Formatting) styles cells based on their values, and Excel re-applies it whenever the numbers change.

**Import:** `excel-forge/conditional-formatting`

| Function | What it does |
| --- | --- |
| `addConditionalFormat(sheet, ranges, rule): void` | Adds a rule to one or more ranges (`"A2:A100"` or `"A2:A100 C2:C100"`). Rules added first win. |
| `getConditionalFormats(sheet)` | Returns `{ ranges, rule }[]`. |
| `conditionalFormattingReader` | Reader feature that loads rules from a file. |

**Highlight rules** take a `style` (the same `Style` object you give cells: `font`, `fill`, `border`, `numFmt`) and an optional `stopIfTrue` (`true` skips lower rules for that cell).

| `type` | Highlights cells that… |
|---|---|
| `cellIs`<br><sub>Extra options: `operator`, `formulae`</sub> | compare with 1 or 2 values |
| `expression`<br><sub>Extra options: `formula`</sub> | make the formula TRUE |
| `containsText`<br><sub>Extra options: `text`</sub> | contain the text |
| `notContainsText`<br><sub>Extra options: `text`</sub> | cells without the text |
| `beginsWith`<br><sub>Extra options: `text`</sub> | start with the text |
| `endsWith`<br><sub>Extra options: `text`</sub> | end with the text |
| `timePeriod`<br><sub>Extra options: `timePeriod`</sub> | hold a date in that period |
| `containsBlanks` | are empty |
| `notContainsBlanks` | hold a value |
| `containsErrors` | hold an error |
| `notContainsErrors` | hold a non-error value |
| `duplicateValues` | repeat in the range |
| `uniqueValues` | appear once |
| `top10`<br><sub>Extra options: `rank`, `percent?`, `bottom?`</sub> | rank in the top (or bottom) N / N % |
| `aboveAverage`<br><sub>Extra options: `below?`, `equalAverage?`, `stdDev?`</sub> | sit above (or below) the average |

**`cellIs` operators:** `between`, `notBetween`, `equal`, `notEqual`, `greaterThan`, `lessThan`, `greaterThanOrEqual`, `lessThanOrEqual`. Text values go in quotes: `formulae: ['"OK"']`.

**Time periods:** `today`, `yesterday`, `tomorrow`, `last7Days`, `thisWeek`, `lastWeek`, `nextWeek`, `thisMonth`, `lastMonth`, `nextMonth`.

**Visual rules** (they draw on the cell themselves, so they skip `style`):

| `type` | What it does |
|---|---|
| `colorScale`<br><sub>Option: `colors`</sub><br><sub>Default: required</sub> | 2 or 3 colours, low → high. |
| <br><sub>Option: `cfvo`</sub><br><sub>Default: min, (50th pct), max</sub> | Where each colour sits. |
| `dataBar`<br><sub>Option: `color`</sub><br><sub>Default: required</sub> | Bar colour. |
| <br><sub>Option: `cfvo`</sub><br><sub>Default: min, max</sub> | Bar start and end. |
| <br><sub>Option: `showValue`</sub><br><sub>Default: `true`</sub> | `false` shows the bar alone. |
| `iconSet`<br><sub>Option: `iconSet`</sub><br><sub>Default: `3TrafficLights1`</sub> | Icon set name. |
| <br><sub>Option: `cfvo`</sub><br><sub>Default: equal % steps</sub> | Threshold per icon. |
| <br><sub>Option: `reverse`</sub><br><sub>Default: `false`</sub> | Flips icon order. |
| <br><sub>Option: `showValue`</sub><br><sub>Default: `true`</sub> | `false` shows the icon alone. |

A **`Cfvo`** ("conditional format value object") marks a threshold: `{ type, value? }` where `type` is `min`, `max`, `num`, `percent`, `percentile` or `formula`.

**Icon sets:** `3Arrows`, `3ArrowsGray`, `3Flags`, `3TrafficLights1`, `3TrafficLights2`, `3Signs`, `3Symbols`, `3Symbols2`, `4Arrows`, `4ArrowsGray`, `4RedToBlack`, `4Rating`, `4TrafficLights`, `5Arrows`, `5ArrowsGray`, `5Rating`, `5Quarters`.

Colours are `"#RRGGBB"` strings or theme colours `{ theme, tint? }`.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addConditionalFormat as cf,
  getConditionalFormats,
  conditionalFormattingReader,
} from 'excel-forge/conditional-formatting';

const wb = createWorkbook();
const ws = wb.addWorksheet('Scores');
ws.addRow(['Name', 'Score', 'Due', 'Note']);
ws.addRow(['Ann', 91, new Date(), 'late']);
ws.addRow(['Bob', 47, new Date(), '']);
ws.addRow(['Cy', 75, new Date(), 'ok']);

const red = {
  font: { color: '#9C0006' },
  fill: { type: 'solid', color: '#FFC7CE' },
};
const bold = { font: { bold: true } };

cf(ws, 'B2:B4', {
  type: 'cellIs', operator: 'lessThan',
  formulae: [50], style: red, stopIfTrue: true,
});
cf(ws, 'A2:D4', {
  type: 'expression', formula: '$B2>=90', style: bold,
});
cf(ws, 'D2:D4', {
  type: 'containsText', text: 'late', style: red,
});
cf(ws, 'A2:A4', {
  type: 'beginsWith', text: 'A', style: bold,
});
cf(ws, 'C2:C4', {
  type: 'timePeriod', timePeriod: 'today', style: bold,
});
cf(ws, 'D2:D4', { type: 'containsBlanks', style: red });
cf(ws, 'A2:A4', { type: 'duplicateValues', style: red });
cf(ws, 'B2:B4', {
  type: 'top10', rank: 1, bottom: true, style: red,
});
cf(ws, 'B2:B4', {
  type: 'aboveAverage', style: bold,
});
cf(ws, 'B2:B4', {
  type: 'colorScale',
  colors: ['#F8696B', '#FFEB84', '#63BE7B'],
});
cf(ws, 'B2:B4', { type: 'dataBar', color: '#5B9BD5' });
cf(ws, 'B2:B4', {
  type: 'iconSet',
  iconSet: '3Arrows',
  cfvo: [
    { type: 'num', value: 0 },
    { type: 'num', value: 50 },
    { type: 'num', value: 80 },
  ],
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [conditionalFormattingReader],
});
const rules = getConditionalFormats(
  back.getWorksheet('Scores'),
);
console.log(rules.map((r) => r.rule.type).join(', '));
// cellIs, expression, containsText, beginsWith, …
```

</details>

<details>
<summary><b>💬 Comments and notes</b> — classic notes, threaded comments, replies</summary>

Excel has two kinds of cell comments:

- a **note** — the classic yellow box that pops up when you hover a cell with a red corner,
- a **threaded comment** — the Excel 365 conversation with replies and a "resolved" state. Older Excel versions and other apps show it as a note.

**Import:** `excel-forge/comments`

| Function | What it does |
| --- | --- |
| `addNote(sheet, address, note): Note` | Adds a note to a cell (`"B2"`). `note` is text or `NoteOptions`. Replaces an earlier note there. |
| `removeNote(sheet, address): void` | Removes the note or comment from the cell. |
| `getNotes(sheet): readonly Note[]` | All notes and threaded comments. |
| `addThreadedComment(sheet, address, comment): Note` | Adds a threaded comment with optional replies. |
| `replyToComment(sheet, address, reply): Note` | Adds a reply to the thread on that cell. |
| `getThreadedComments(sheet): readonly Note[]` | Threaded comments of the sheet. |
| `notesReader` | Reader feature that loads notes and threads. |

**`NoteOptions`**

| Option | What it does |
|---|---|
| `text`<br><sub>Default: required</sub> | Plain text or rich text runs. |
| `author` | Author name. |
| `width`<br><sub>Default: `108`</sub> | Box width in points. |
| `height`<br><sub>Default: `59.25`</sub> | Box height in points. |
| `visible`<br><sub>Default: `false`</sub> | `true` keeps the box always shown. |

**`ThreadedCommentOptions`** (also the shape of each reply, minus `replies` and `done`)

| Option | What it does |
|---|---|
| `text`<br><sub>Default: required</sub> | Comment text. |
| `author`<br><sub>Default: required</sub> | Person's display name. |
| `date` | `Date` of the comment. |
| `id`<br><sub>Default: generated</sub> | GUID `"{…}"`; stable when omitted. |
| `replies` | `ThreadEntry[]` replies. |
| `done`<br><sub>Default: `false`</sub> | Marks the thread resolved. |

A read-back `Note` has `address`, `text`, `author`, and for threads `thread` (first entry = the comment, then the replies) and `done`.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addNote,
  removeNote,
  addThreadedComment,
  replyToComment,
  getNotes,
  getThreadedComments,
  notesReader,
} from 'excel-forge/comments';

const wb = createWorkbook();
const ws = wb.addWorksheet('Budget');
ws.getCell('B2').value = 71200;

addNote(ws, 'A1', 'Figures in USD');
addNote(ws, 'B1', {
  text: 'Actual spend.\nUpdated monthly.',
  author: 'Finance',
  width: 160,
  height: 60,
});
addNote(ws, 'C1', 'Temporary');
removeNote(ws, 'C1');

addThreadedComment(ws, 'B2', {
  author: 'Finance',
  text: 'Over budget. Why?',
  date: new Date('2026-11-02T09:00:00Z'),
});
replyToComment(ws, 'B2', {
  author: 'Marketing',
  text: 'Two extra campaigns.',
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [notesReader],
});
const sheet = back.getWorksheet('Budget');
console.log(getNotes(sheet).length); // 3
const [c] = getThreadedComments(sheet);
console.log(c.address, c.thread.length); // B2 2
```

</details>

<details>
<summary><b>🖼️ Images</b> — pictures floating over the sheet (logos, photos, stamps)</summary>

Places a PNG, JPEG, GIF or SVG picture on the sheet's drawing layer, positioned by an **anchor**.

**Import:** `excel-forge/images`

| Function | What it does |
| --- | --- |
| `addImage(sheet, options): SheetImage` | Inserts an image; returns it with its resolved type and size. |
| `getImages(sheet): readonly SheetImage[]` | Images on the sheet. |
| `detectImageType(bytes)` | `'png'`, `'jpeg'`, `'gif'`, `'svg'` or `undefined`, from the file's first bytes. |
| `imageSize(bytes, type)` | `{ width, height }` in pixels from the image header (PNG, GIF, JPEG). |
| `imagesReader` | Reader feature that loads images. |

**Anchors** — where a drawing sits. Images, charts, Excel 2016+ charts and shapes all use the same three forms:

- **one cell:** `'B2'` or `{ from: 'B2' }` or `{ from: { cell: 'B2', offsetX: 6, offsetY: 4 } }` — top-left corner at that cell (offsets in pixels), size from `size`. The object keeps its size when rows and columns resize.
- **two cells:** `{ from: 'B2', to: 'H20' }` — stretches from one cell to another and resizes with them. `from` and `to` also accept `{ cell, offsetX, offsetY }`.
- **absolute:** `{ x: 520, y: 260 }` — pixels from the sheet's top-left corner, size from `size`.

**`ImageOptions`**

| Option | What it does |
|---|---|
| `data`<br><sub>Default: required</sub> | Image bytes (`Uint8Array`). |
| `anchor`<br><sub>Default: required</sub> | One of the anchor forms above. |
| `type`<br><sub>Default: detected</sub> | `png`, `jpeg`, `gif`, `svg`. |
| `size`<br><sub>Default: natural × `scale`</sub> | `{ width, height }` in pixels (one-cell and absolute anchors). |
| `scale`<br><sub>Default: `1`</sub> | Multiplies the natural size. |
| `fallback` | PNG/JPEG bytes that older Excel versions show in place of an SVG; required with SVG. |
| `name`<br><sub>Default: `"Picture N"`</sub> | Object name in Excel's selection pane. |
| `description` | Alt text for screen readers. |

```ts
import { readFile } from 'node:fs/promises';
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addImage,
  getImages,
  detectImageType,
  imageSize,
  imagesReader,
} from 'excel-forge/images';

const logo = await readFile('logo.png');
const type = detectImageType(logo); // 'png'
console.log(type, imageSize(logo, type));
// png { width: 64, height: 64 }

const wb = createWorkbook();
const ws = wb.addWorksheet('Letter');

// one cell, with an offset inside the cell
addImage(ws, {
  data: logo,
  anchor: {
    from: { cell: 'A1', offsetX: 8, offsetY: 8 },
  },
  size: { width: 48, height: 48 },
  description: 'Company logo',
});
// two cells: fills B5 to E12
addImage(ws, {
  data: logo,
  anchor: { from: 'B5', to: 'E12' },
});
// absolute position, half the natural size
addImage(ws, {
  data: logo,
  anchor: { x: 520, y: 260 },
  scale: 0.5,
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [imagesReader],
});
const imgs = getImages(back.getWorksheet('Letter'));
console.log(imgs.length, imgs[0].type); // 3 png
```

</details>

<details>
<summary><b>🧱 Cell images</b> — a picture inside a cell, as its value</summary>

Excel 365's **Place in Cell** puts a picture *into* a cell: it sorts, filters and moves with the row like any value.

**Import:** `excel-forge/cell-images`

| Function | What it does |
| --- | --- |
| `addCellImage(sheet, address, data, options?): CellImage` | Puts PNG, JPEG or GIF bytes into the cell as its value. `options.alt` sets alt text. |
| `getCellImages(sheetOrWorkbook)` | Cell images of a sheet, or of the whole workbook. Each has `sheet`, `address`, `data`, `alt`. |
| `cellImagesReader` | Reader feature that loads cell images. |

```ts
import { readFile } from 'node:fs/promises';
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addCellImage,
  getCellImages,
  cellImagesReader,
} from 'excel-forge/cell-images';

const photo = await readFile('logo.png');
const wb = createWorkbook();
const ws = wb.addWorksheet('Catalog');
ws.addRow(['SKU', 'Photo']);
ws.addRow(['SKU-1000']);

addCellImage(ws, 'B2', photo, { alt: 'Product photo' });

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [cellImagesReader],
});
for (const img of getCellImages(back)) {
  console.log(img.sheet.name, img.address, img.alt);
}
// Catalog B2 Product photo
```

</details>

<details>
<summary><b>📊 Charts</b> — column, bar, line, area, pie, doughnut, scatter, radar, bubble and stock charts</summary>

Native Excel charts that point at cell ranges: change a number and the chart redraws.

**Import:** `excel-forge/charts`

| Function | What it does |
| --- | --- |
| `addChart(sheet, options): ChartOptions` | Adds a chart. |
| `getCharts(sheet): readonly ChartOptions[]` | Charts on the sheet. |
| `chartsReader` | Reader feature: chart type, title and series references. |
| `chartXml(sheet, options): string` | The chart's XML, handy for debugging. |

**Chart types:** `column`, `bar` (horizontal), `line`, `area`, `pie`, `doughnut`, `scatter`, `radar`, `bubble`, `stock`.

**`ChartOptions`**

| Option | What it does |
|---|---|
| `type`<br><sub>Default: required</sub> | Chart type. |
| `series`<br><sub>Default: required</sub> | `ChartSeries[]`, one or more. |
| `anchor`<br><sub>Default: required</sub> | Same forms as images (cell, two-cell, absolute). |
| `size`<br><sub>Default: `480 × 288`</sub> | Pixels, for one-cell and absolute anchors. |
| `title` | Chart title. |
| `legend`<br><sub>Default: `bottom`</sub> | `right`, `left`, `top`, `bottom`, `topRight`, or `false` to hide. |
| `stacked`<br><sub>Default: `false`</sub> | `true` stacks; `'percent'` stacks to 100 %. |
| `dataLabels`<br><sub>Default: `false`</sub> | Values on points (percentages on pie / doughnut). |
| `smooth`<br><sub>Default: `false`</sub> | Curved lines (line, scatter). |
| `holeSize`<br><sub>Default: `50`</sub> | Doughnut hole, percent (10–90). |
| `radarStyle`<br><sub>Default: `marker`</sub> | Radar: `marker` (lines) or `filled`. |
| `bubbleScale`<br><sub>Default: `100`</sub> | Bubble size scale, percent. |
| `xAxis` | `ChartAxis` for the category / x axis. |
| `yAxis` | `ChartAxis` for the value axis. |
| `y2Axis` | `ChartAxis` for the secondary (right) axis. |
| `style`<br><sub>Default: `2`</sub> | Excel chart style 1–48. |

**`ChartSeries`**

| Option | What it does |
|---|---|
| `values`<br><sub>Default: required</sub> | Numbers, e.g. `"Data!$B$2:$B$13"`. |
| `categories` | Labels (x values for scatter / bubble). |
| `name` | Text, or a cell like `"Data!$B$1"`. |
| `color`<br><sub>Default: palette</sub> | `"#RRGGBB"` fill / line colour. |
| `type`<br><sub>Default: chart type</sub> | Draws this series as another type (combo chart). |
| `secondaryAxis`<br><sub>Default: `false`</sub> | Plots against the right-hand axis. |
| `sizes`<br><sub>Default: `values`</sub> | Bubble sizes (bubble charts). |

**`ChartAxis`**

| Option | What it does |
|---|---|
| `title` | Axis title. |
| `numFmt`<br><sub>Default: from cells</sub> | Number format for labels, e.g. `'$#,##0'`. |
| `min` / `max`<br><sub>Default: automatic</sub> | Axis bounds. |
| `gridlines`<br><sub>Default: value axis on</sub> | Major gridlines. |

**Special shapes of data**

- **pie / doughnut:** one series; each category gets its own colour.
- **scatter:** `categories` are the x values, `values` the y values.
- **bubble:** x = `categories`, y = `values`, bubble size = `sizes`.
- **stock:** 3 series in order High, Low, Close — or 4: Open, High, Low, Close (adds up/down bars).
- **combo:** give one series `type: 'line'` on a column chart; add `secondaryAxis: true` to give it its own right-hand scale (`y2Axis`).

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addChart,
  getCharts,
  chartsReader,
} from 'excel-forge/charts';

const wb = createWorkbook();
const ws = wb.addWorksheet('Data');
ws.addRows([
  ['Month', 'Revenue', 'Cost', 'Margin'],
  ['Jan', 120, 80, 0.33],
  ['Feb', 150, 90, 0.4],
  ['Mar', 170, 95, 0.44],
]);
const cats = 'Data!$A$2:$A$4';

// clustered columns, two-cell anchor
addChart(ws, {
  type: 'column',
  title: 'Revenue vs cost',
  anchor: { from: 'F2', to: 'N18' },
  series: [
    {
      name: 'Data!$B$1',
      categories: cats,
      values: 'Data!$B$2:$B$4',
      color: '#1F4E79',
    },
    {
      name: 'Data!$C$1',
      categories: cats,
      values: 'Data!$C$2:$C$4',
    },
  ],
  yAxis: { title: 'USD', numFmt: '$#,##0', min: 0 },
  legend: 'top',
});

// stacked area
addChart(ws, {
  type: 'area',
  stacked: true,
  anchor: 'F20',
  size: { width: 400, height: 240 },
  series: [
    { categories: cats, values: 'Data!$B$2:$B$4' },
    { categories: cats, values: 'Data!$C$2:$C$4' },
  ],
});

// combo: columns + a line on a secondary axis
addChart(ws, {
  type: 'column',
  title: 'Revenue and margin',
  anchor: { x: 40, y: 400 },
  series: [
    {
      name: 'Revenue',
      categories: cats,
      values: 'Data!$B$2:$B$4',
    },
    {
      name: 'Margin',
      categories: cats,
      values: 'Data!$D$2:$D$4',
      type: 'line',
      secondaryAxis: true,
    },
  ],
  y2Axis: { numFmt: '0%' },
});

// doughnut with labels, legend hidden
addChart(ws, {
  type: 'doughnut',
  anchor: { from: 'P2', to: 'V16' },
  series: [{ categories: cats, values: 'Data!$B$2:$B$4' }],
  holeSize: 60,
  dataLabels: true,
  legend: false,
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [chartsReader],
});
for (const c of getCharts(back.getWorksheet('Data'))) {
  console.log(c.type, c.series.length);
}
// column 2 · area 2 · column 2 · doughnut 1
```

</details>

<details>
<summary><b>📈 Excel 2016+ charts</b> — waterfall, treemap, sunburst, funnel, histogram, pareto, box & whisker</summary>

The newer chart family Excel added in 2016 (stored as "chartEx"). Excel 2016 and later draw them.

**Import:** `excel-forge/chartex`

| Function | What it does |
| --- | --- |
| `addChartEx(sheet, options): ChartExOptions` | Adds one of these charts. |
| `getChartExs(sheet): readonly ChartExOptions[]` | These charts on the sheet. |
| `chartExReader` | Reader feature: type, title and data references. |

**Types:** `waterfall`, `treemap`, `sunburst`, `funnel`, `histogram`, `pareto`, `boxWhisker`.

**`ChartExOptions`**

| Option | What it does |
|---|---|
| `type`<br><sub>Default: required</sub> | One of the types above. |
| `values`<br><sub>Default: required</sub> | Numbers, e.g. `"Data!$B$2:$B$9"`. |
| `anchor`<br><sub>Default: required</sub> | Same forms as images. |
| `size`<br><sub>Default: `480 × 288`</sub> | Pixels, for one-cell and absolute anchors. |
| `title` | Chart title. |
| `categories` | Labels. Treemap / sunburst: several columns, outermost level first. |
| `name` | Series name: text or a cell reference. |
| `color` | `"#RRGGBB"` series colour. |
| `subtotals` | Waterfall: 0-based points drawn as totals (bars from zero). |
| `bins`<br><sub>Default: automatic</sub> | Histogram / pareto: number of bins. |
| `dataLabels`<br><sub>Default: `false`</sub> | Values on the points. |
| `legend` | `top`, `bottom`, `left`, `right`, or `false`. |

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addChartEx,
  getChartExs,
  chartExReader,
} from 'excel-forge/chartex';

const wb = createWorkbook();
const ws = wb.addWorksheet('Data');
ws.addRows([
  ['Step', 'Amount', 'Region', 'Country', 'Sales'],
  ['Opening', 120, 'Europe', 'France', 40],
  ['Sales', 86, 'Europe', 'Spain', 20],
  ['Refunds', -9, 'Asia', 'Japan', 60],
  ['Closing', 197, 'Asia', 'India', 45],
]);

addChartEx(ws, {
  type: 'waterfall',
  title: 'Cash flow',
  anchor: { from: 'G2', to: 'N16' },
  categories: 'Data!$A$2:$A$5',
  values: 'Data!$B$2:$B$5',
  subtotals: [0, 3], // Opening and Closing
  dataLabels: true,
});
addChartEx(ws, {
  type: 'treemap',
  title: 'Sales by country',
  anchor: { from: 'G18', to: 'N32' },
  categories: 'Data!$C$2:$D$5', // region, country
  values: 'Data!$E$2:$E$5',
});
addChartEx(ws, {
  type: 'histogram',
  anchor: 'P2',
  values: 'Data!$E$2:$E$5',
  bins: 3,
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [chartExReader],
});
const list = getChartExs(back.getWorksheet('Data'));
console.log(list.map((c) => c.type).join(', '));
// waterfall, treemap, histogram
```

</details>

<details>
<summary><b>🔷 Shapes and text boxes</b> — rectangles, arrows, callouts and free text on the sheet</summary>

Drawing shapes (Insert → Shapes) with optional text, and **text boxes** — plain boxes of text that float over the grid.

**Import:** `excel-forge/shapes`

| Function | What it does |
| --- | --- |
| `addShape(sheet, options): ShapeOptions` | Adds a preset shape with optional text. |
| `addTextBox(sheet, options): ShapeOptions` | Adds a text box (same options as `addShape`; `textBox` is set for you). |
| `getShapes(sheet): readonly ShapeOptions[]` | Shapes and text boxes on the sheet. |
| `shapesReader` | Reader feature that loads shapes and text boxes. |
| `shapeXml(options, id): string` | The shape's XML, handy for debugging. |

**`ShapeOptions`**

| Option | What it does |
|---|---|
| `anchor`<br><sub>Default: required</sub> | Same forms as images. |
| `size`<br><sub>Default: `192 × 96`</sub> | Pixels, for one-cell and absolute anchors. |
| `type`<br><sub>Default: `rect`</sub> | Preset shape name (list below). |
| `text` | Text; `"\n"` starts a new paragraph. |
| `fill`<br><sub>Default: `#4472C4` (box: `#FFFFFF`)</sub> | `"#RRGGBB"` or `"none"`. |
| `line`<br><sub>Default: thin outline</sub> | `{ color?, width?, dash? }`; `false` removes the outline. |
| `font`<br><sub>Default: 11 pt, white (box: black)</sub> | `{ name?, size?, bold?, italic?, underline?, color? }`. |
| `align`<br><sub>Default: `center` (box: `left`)</sub> | `left`, `center`, `right`. |
| `verticalAlign`<br><sub>Default: `middle` (box: `top`)</sub> | `top`, `middle`, `bottom`. |
| `rotation`<br><sub>Default: `0`</sub> | Clockwise, in degrees. |
| `name`<br><sub>Default: `"Shape N"`</sub> | Object name in Excel's selection pane. |
| `textBox`<br><sub>Default: `false`</sub> | `true` makes it a text box. |

`line.width` is in points; **`line.dash`:** `solid`, `dash`, `sysDot`, `lgDash`.

**Shape names:** `rect`, `roundRect`, `ellipse`, `triangle`, `rtTriangle`, `diamond`, `parallelogram`, `trapezoid`, `pentagon`, `hexagon`, `octagon`, `star5`, `star6`, `heart`, `cloud`, `sun`, `moon`, `smileyFace`, `rightArrow`, `leftArrow`, `upArrow`, `downArrow`, `leftRightArrow`, `chevron`, `homePlate`, `wedgeRectCallout`, `wedgeRoundRectCallout`, `wedgeEllipseCallout`, `cloudCallout`, `flowChartProcess`, `flowChartDecision`, `flowChartTerminator`, `flowChartDocument`, `can`, `cube`, `line` — plus any other DrawingML preset name (`ST_ShapeType`).

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addShape,
  addTextBox,
  getShapes,
  shapesReader,
} from 'excel-forge/shapes';

const wb = createWorkbook();
const ws = wb.addWorksheet('Review');

addShape(ws, {
  type: 'wedgeRoundRectCallout',
  anchor: { from: 'B2', to: 'E6' },
  text: 'Totals match the ledger',
  fill: '#FFF2CC',
  line: { color: '#BF9000', dash: 'dash' },
  font: { color: '#7F6000', bold: true },
});
addShape(ws, {
  type: 'rightArrow',
  anchor: 'B8',
  size: { width: 160, height: 60 },
  text: 'Next step',
  rotation: 15,
});
addTextBox(ws, {
  anchor: { x: 400, y: 40 },
  text: 'Reviewer notes\nChecked on Monday',
  font: { size: 10, italic: true },
  line: false,
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [shapesReader],
});
for (const s of getShapes(back.getWorksheet('Review'))) {
  console.log(s.type, s.textBox ?? false, s.text);
}
```

</details>

<details>
<summary><b>〰️ Sparklines</b> — tiny charts inside a single cell</summary>

A **sparkline** is a mini chart drawn inside one cell, showing the trend of a row or column of numbers.

**Import:** `excel-forge/sparklines`

| Function | What it does |
| --- | --- |
| `addSparklines(sheet, options): SparklineGroup` | Adds a group of sparklines that share type and colours. |
| `getSparklines(sheet): readonly SparklineGroup[]` | Sparkline groups on the sheet. |
| `sparklinesReader` | Reader feature that loads sparklines. |

**Types:** `line`, `column`, `winLoss` (up / down blocks).

**`SparklineGroupOptions`**

| Option | What it does |
|---|---|
| `type`<br><sub>Default: `line`</sub> | Sparkline type. |
| `sparklines` | Explicit pairs: `[{ data: 'B2:M2', location: 'N2' }]`. |
| `dataRange` | With `locationRange`: one sparkline per row (or column). |
| `locationRange` | Cells that get the sparklines, e.g. `"N2:N10"`. |
| `color`<br><sub>Default: `#376092`</sub> | Line / bar colour. |
| `negativeColor`<br><sub>Default: `#D00000`</sub> | Colour of negative points. |
| `markersColor`<br><sub>Default: `#D00000`</sub> | Colour of markers and highlighted points. |
| `markers`<br><sub>Default: `false`</sub> | Dot on every point (line). |
| `high` / `low`<br><sub>Default: `false`</sub> | Highlights the highest / lowest point. |
| `first` / `last`<br><sub>Default: `false`</sub> | Highlights the first / last point. |
| `negative`<br><sub>Default: `false`</sub> | Highlights negative points. |
| `lineWeight`<br><sub>Default: Excel's</sub> | Line width in points (line type). |

`dataRange: "B2:M10"` with `locationRange: "N2:N10"` makes 9 sparklines, one per row.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addSparklines,
  getSparklines,
  sparklinesReader,
} from 'excel-forge/sparklines';

const wb = createWorkbook();
const ws = wb.addWorksheet('Trend');
ws.addRows([
  ['North', 5, 8, 6, 9, 12],
  ['South', 7, 4, -2, 3, 6],
  ['West', 2, 3, 5, 4, 7],
]);

// one line sparkline per row, in column G
addSparklines(ws, {
  dataRange: 'B1:F3',
  locationRange: 'G1:G3',
  high: true,
  low: true,
  color: '#1F4E79',
});
// an explicit column sparkline in H2
addSparklines(ws, {
  type: 'column',
  sparklines: [{ data: 'B2:F2', location: 'H2' }],
  negative: true,
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [sparklinesReader],
});
for (const g of getSparklines(back.getWorksheet('Trend'))) {
  console.log(g.type, g.sparklines.length);
}
// line 3 · column 1
```

</details>

<details>
<summary><b>🔽 Filters</b> — AutoFilter buttons with saved criteria and sort</summary>

**AutoFilter** (Data → Filter) puts dropdown buttons on a header row. With criteria, the matching rows stay visible and the rest are hidden when the file opens.

**Import:** `excel-forge/filters`

| Function | What it does |
| --- | --- |
| `setAutoFilter(sheet, range, options?): void` | Sets the filter range (header row included), criteria and sort state. |
| `getAutoFilter(sheet)` | `{ range, columns, sort }`, or `null`. |
| `filtersReader` | Reader feature that loads the filter. |

For plain filter buttons, `ws.autoFilter = 'A1:D100'` from the core works too.

**`AutoFilterOptions`**

| Option | What it does |
|---|---|
| `columns` | `FilterColumn[]` criteria. |
| `sort` | `SortCondition[]`: `{ column, descending? }`. |
| `apply`<br><sub>Default: `true`</sub> | Hides the rows that fail the criteria. |

**`FilterColumn`** — pick one kind of criterion per column:

| Option | What it does |
|---|---|
| `column`<br><sub>Default: required</sub> | 0-based column inside the range. |
| `values` | Keeps rows whose displayed text is in this list. |
| `blanks`<br><sub>Default: `false`</sub> | With `values`: also keeps blank cells. |
| `custom` | `{ and?, conditions }`: one or two conditions. |
| `top10` | `{ value, bottom?, percent? }`: top / bottom N or N %. |

`custom.and` is `false` by default (either condition matches); set `true` to need both. Each condition is `{ operator, value }`, and text values accept `*` and `?` wildcards.

**Filter operators:** `equal`, `notEqual`, `greaterThan`, `greaterThanOrEqual`, `lessThan`, `lessThanOrEqual`.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  setAutoFilter,
  getAutoFilter,
  filtersReader,
} from 'excel-forge/filters';

const wb = createWorkbook();
const ws = wb.addWorksheet('Orders');
ws.addRows([
  ['Region', 'Product', 'Qty'],
  ['North', 'Pens', 12],
  ['South', 'Paper', 3],
  ['North', 'Ink', 40],
  ['East', 'Pens', 7],
]);

setAutoFilter(ws, 'A1:C5', {
  columns: [
    { column: 0, values: ['North', 'East'] },
    {
      column: 2,
      custom: {
        and: true,
        conditions: [
          { operator: 'greaterThan', value: 5 },
          { operator: 'lessThan', value: 50 },
        ],
      },
    },
  ],
  sort: [{ column: 2, descending: true }],
});

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [filtersReader],
});
const f = getAutoFilter(back.getWorksheet('Orders'));
console.log(f.range, f.columns.length, f.sort);
// A1:C5 2 [ { column: 2, descending: true } ]
```

</details>

<details>
<summary><b>🔒 Protection</b> — lock a sheet's cells, lock the workbook's sheet structure</summary>

**Sheet protection** (Review → Protect Sheet) locks cells so people can edit just the cells you unlocked. A cell is editable on a protected sheet when its style has `protection: { locked: false }`. The password uses Excel's classic hash: it guards against accidental edits.

**Import:** `excel-forge/protection`

| Function | What it does |
| --- | --- |
| `protectSheet(sheet, options?): void` | Protects the sheet. |
| `unprotectSheet(sheet): void` | Removes the protection. |
| `getSheetProtection(sheet)` | The options in effect, or `null`. |
| `protectionReader` | Reader feature that loads sheet protection. |

**`SheetProtectionOptions`** — each permission is something users may still do on the protected sheet:

| Option | What it does |
|---|---|
| `password` | Password to unprotect. |
| `passwordHash` | Ready-made hash (kept when you read and re-save a file). |
| `selectLockedCells`<br><sub>Default: `true`</sub> | Select locked cells. |
| `selectUnlockedCells`<br><sub>Default: `true`</sub> | Select unlocked cells. |
| `formatCells`<br><sub>Default: `false`</sub> | Change cell formats. |
| `formatColumns`<br><sub>Default: `false`</sub> | Resize / hide columns. |
| `formatRows`<br><sub>Default: `false`</sub> | Resize / hide rows. |
| `insertColumns`<br><sub>Default: `false`</sub> | Insert columns. |
| `insertRows`<br><sub>Default: `false`</sub> | Insert rows. |
| `insertHyperlinks`<br><sub>Default: `false`</sub> | Insert links. |
| `deleteColumns`<br><sub>Default: `false`</sub> | Delete columns. |
| `deleteRows`<br><sub>Default: `false`</sub> | Delete rows. |
| `sort`<br><sub>Default: `false`</sub> | Sort. |
| `autoFilter`<br><sub>Default: `false`</sub> | Use filter buttons. |
| `pivotTables`<br><sub>Default: `false`</sub> | Use pivot tables. |
| `editObjects`<br><sub>Default: `false`</sub> | Edit shapes, charts, notes. |
| `editScenarios`<br><sub>Default: `false`</sub> | Edit scenarios. |

**Workbook protection** (Review → Protect Workbook) is a core property — set `wb.protection`, part of the core `excel-forge` import. The core reader loads it back.

| Option | What it does |
|---|---|
| `lockStructure`<br><sub>Default: `false`</sub> | Blocks adding, deleting, moving, hiding or renaming sheets. |
| `lockWindows`<br><sub>Default: `false`</sub> | Locks the window layout. |
| `password` | Password to unprotect. |
| `passwordHash` | Ready-made hash (hex), as read from a file. |

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  protectSheet,
  unprotectSheet,
  getSheetProtection,
  protectionReader,
} from 'excel-forge/protection';

const wb = createWorkbook();
const ws = wb.addWorksheet('Budget');
ws.getCell('A1').value = 'Amount';
ws.getCell('B1').value = 500;
// B1 stays editable
ws.getCell('B1').style = {
  protection: { locked: false },
};

protectSheet(ws, {
  password: 'demo',
  formatColumns: true,
  sort: true,
});
wb.protection = { lockStructure: true, password: 'demo' };

const draft = wb.addWorksheet('Draft');
protectSheet(draft);
unprotectSheet(draft); // Draft is open again

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [protectionReader],
});
const p = getSheetProtection(back.getWorksheet('Budget'));
console.log(p.formatColumns, p.sort); // true true
console.log(back.protection.lockStructure); // true
```

</details>

<details>
<summary><b>🖨️ Printing</b> — page setup, margins, headers and footers, print area, titles, page breaks</summary>

Everything from Excel's **Page Layout** tab: paper and orientation, scaling, margins, headers and footers, which cells to print, rows to repeat on every page, and manual page breaks.

**Import:** `excel-forge/print`

| Function | What it does |
| --- | --- |
| `setPageSetup(sheet, options): void` | Sets print options; later calls merge with earlier ones. |
| `getPageSetup(sheet): PageSetupOptions` | Current print options. |
| `setPrintArea(sheet, ranges): void` | Cells to print, e.g. `"A1:F40"` (several areas separated by commas). |
| `setPrintTitles(sheet, { rows?, columns? }): void` | Rows / columns repeated on every page, e.g. `{ rows: '1:2', columns: 'A:A' }`. |
| `addRowBreak(sheet, row): void` | Page break after this row (1-based). |
| `addColumnBreak(sheet, col): void` | Page break after this column (1-based). |
| `getPageBreaks(sheet)` | `{ rows, cols }` lists of breaks. |
| `PaperSize` | Named paper size ids (below). |
| `printReader` | Reader feature that loads print settings. |

**`PageSetupOptions`**

| Option | What it does |
|---|---|
| `orientation`<br><sub>Default: `portrait`</sub> | `portrait` or `landscape`. |
| `paperSize` | Paper id, e.g. `PaperSize.A4`. |
| `scale` | Zoom 10–400 %; fitting to pages takes priority. |
| `fitToWidth` | Fit to N pages wide (`0` = automatic). |
| `fitToHeight` | Fit to N pages tall (`0` = automatic). |
| `firstPageNumber` | Number on the first page. |
| `blackAndWhite`<br><sub>Default: `false`</sub> | Prints in black and white. |
| `draft`<br><sub>Default: `false`</sub> | Draft quality. |
| `pageOrder` | `downThenOver` or `overThenDown`. |
| `horizontalCentered`<br><sub>Default: `false`</sub> | Centers on the page horizontally. |
| `verticalCentered`<br><sub>Default: `false`</sub> | Centers on the page vertically. |
| `printGridLines`<br><sub>Default: `false`</sub> | Prints the grid lines. |
| `printHeadings`<br><sub>Default: `false`</sub> | Prints row numbers and column letters. |
| `margins` | Inches: `left`, `right`, `top`, `bottom`, `header`, `footer`. |
| `header` | `{ odd?, even?, first? }` header text. |
| `footer` | `{ odd?, even?, first? }` footer text. |

A `—` default means Excel's own setting applies. Excel's "Normal" margins are left / right 0.7, top / bottom 0.75, header / footer 0.3 inches. Setting `fitToWidth` or `fitToHeight` switches the sheet to fit-to-page printing.

**`PaperSize`:** `Letter` (1), `Legal` (5), `A3` (8), `A4` (9), `A5` (11), `B4` (12), `B5` (13). Any other Excel paper id number works too.

**Header and footer codes**

| Code | Meaning |
| --- | --- |
| `&L` `&C` `&R` | Start the left / center / right section |
| `&P` / `&N` | Page number / total pages |
| `&D` / `&T` | Date / time of printing |
| `&F` / `&A` | File name / sheet name |
| `&B` / `&I` | Bold / italic on-off |
| `&"Font,Style"` | Font, e.g. `&"Arial,Bold"` |
| `&12` | Font size in points |
| `&&` | A literal `&` |

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  PaperSize,
  setPageSetup,
  getPageSetup,
  setPrintArea,
  setPrintTitles,
  addRowBreak,
  addColumnBreak,
  getPageBreaks,
  printReader,
} from 'excel-forge/print';

const wb = createWorkbook();
const ws = wb.addWorksheet('Report');
ws.addRow(['Order', 'Date', 'Customer', 'Total']);
for (let i = 1; i <= 120; i++) {
  ws.addRow([`SO-${i}`, new Date(), 'Acme', i * 10]);
}

setPageSetup(ws, {
  orientation: 'landscape',
  paperSize: PaperSize.A4,
  fitToWidth: 1,
  fitToHeight: 0,
  horizontalCentered: true,
  margins: { left: 0.4, right: 0.4 },
  header: { odd: '&L&"Calibri,Bold"Acme&R&D' },
  footer: { odd: '&CPage &P of &N' },
});
setPrintArea(ws, 'A1:D121');
setPrintTitles(ws, { rows: '1:1' });
addRowBreak(ws, 60);
addColumnBreak(ws, 2);

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes, {
  features: [printReader],
});
const sheet = back.getWorksheet('Report');
const setup = getPageSetup(sheet);
console.log(setup.orientation, setup.paperSize);
// landscape 9
console.log(getPageBreaks(sheet));
// { rows: [ 60 ], cols: [ 2 ] }
```

</details>

<details>
<summary><b>🔄 Pivot tables</b> — summarise a data range by rows, columns and filters</summary>

A **pivot table** groups and totals a data range — for example revenue per region per year. The file is saved with "refresh on open", so Excel computes the numbers when it opens the workbook.

**Import:** `excel-forge/pivots`

| Function | What it does |
| --- | --- |
| `addPivotTable(sheet, options): PivotTableOptions` | Creates a pivot table on `sheet` from a source range. |
| `getPivotTables(sheet): readonly PivotTableOptions[]` | Pivot tables added to the sheet. |

**`PivotTableOptions`**

| Option | What it does |
|---|---|
| `source`<br><sub>Default: required</sub> | Range with its header row, e.g. `"Data!$A$1:$E$500"`. |
| `anchor`<br><sub>Default: required</sub> | Top-left cell of the pivot table, e.g. `"A3"`. |
| `values`<br><sub>Default: required</sub> | `PivotValue[]`, one or more. |
| `rows` | Header names to group rows by. |
| `columns` | One header name to spread across columns. |
| `filters` | Header names offered as report filters above the table. |
| `name`<br><sub>Default: `"PivotTableN"`</sub> | Pivot table name. |
| `style`<br><sub>Default: `PivotStyleLight16`</sub> | Built-in pivot style name. |
| `grandTotals`<br><sub>Default: `true`</sub> | Grand total row and column. |

**`PivotValue`**

| Option | What it does |
|---|---|
| `field`<br><sub>Default: required</sub> | Source column header. |
| `summary`<br><sub>Default: `sum`</sub> | How to combine values. |
| `name`<br><sub>Default: e.g. `"Sum of Revenue"`</sub> | Caption. |
| `numFmt` | Number format, e.g. `'$#,##0'`. |

**Summary functions:** `sum`, `count`, `average`, `max`, `min`, `product`, `countNums`, `stdDev`, `var`.

**Pivot style names** follow Excel's gallery: `PivotStyleLight1`…`PivotStyleLight28`, `PivotStyleMedium1`…`PivotStyleMedium28`, `PivotStyleDark1`…`PivotStyleDark28`.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import {
  addPivotTable,
  getPivotTables,
} from 'excel-forge/pivots';

const wb = createWorkbook();
const data = wb.addWorksheet('Sales');
data.addRows([
  ['Region', 'Product', 'Year', 'Units', 'Revenue'],
  ['North', 'Pens', 2025, 10, 150],
  ['South', 'Ink', 2025, 4, 320],
  ['North', 'Ink', 2026, 7, 560],
  ['South', 'Pens', 2026, 12, 180],
]);
const report = wb.addWorksheet('Report');

addPivotTable(report, {
  source: 'Sales!$A$1:$E$5',
  anchor: 'A3',
  name: 'RevenueByRegion',
  rows: ['Region'],
  columns: ['Year'],
  filters: ['Product'],
  values: [
    { field: 'Revenue', numFmt: '$#,##0' },
    { field: 'Units', summary: 'average' },
  ],
});

console.log(getPivotTables(report).length); // 1
const bytes = await writeXlsx(wb);
```

</details>

<details>
<summary><b>🏷️ Named styles and checkboxes</b> — Excel's cell style gallery ("Good", "Heading 1", …), your own styles, checkbox cells</summary>

**Named styles** are the entries in Excel's Home → Cell Styles gallery. A cell that uses one shows it highlighted in the gallery, and changing the style in Excel updates every cell that uses it. **Checkbox cells** (Excel 365 / 2024, Insert → Checkbox) show TRUE / FALSE as a tickable box; other Excel versions show TRUE / FALSE.

**Import:** `excel-forge/styles`

| Function | What it does |
| --- | --- |
| `builtinStyleNames(): string[]` | Names of Excel's built-in styles (48). |
| `addBuiltinStyles(wb, ...names): void` | Registers built-in styles so cells can use `{ name }`. Case-insensitive. |
| `addNamedStyle(wb, name, style): void` | Registers your own style (shown under "Custom" in the gallery). |
| `checkbox(cell, checked?): void` | Makes the cell a checkbox, ticked when `checked` is `true`. |

Use a registered style with `cell.style = { name: 'Good' }`. You can add more formatting on top, e.g. `{ name: 'Input', numFmt: '$#,##0' }`. Styles you register are the ones written to the file.

**Built-in style names:** `Comma`, `Currency`, `Percent`, `Comma [0]`, `Currency [0]`, `Hyperlink`, `Followed Hyperlink`, `Note`, `Warning Text`, `Title`, `Heading 1`, `Heading 2`, `Heading 3`, `Heading 4`, `Input`, `Output`, `Calculation`, `Check Cell`, `Linked Cell`, `Total`, `Good`, `Bad`, `Neutral`, `Explanatory Text`, and for each of `Accent1`…`Accent6`: `AccentN`, `20% - AccentN`, `40% - AccentN`, `60% - AccentN`.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { readXlsx } from 'excel-forge/reader';
import {
  addBuiltinStyles,
  addNamedStyle,
  builtinStyleNames,
  checkbox,
} from 'excel-forge/styles';

console.log(builtinStyleNames().length); // 48

const wb = createWorkbook();
const ws = wb.addWorksheet('Review');
addBuiltinStyles(wb, 'Title', 'Good', 'Bad', 'Input');
addNamedStyle(wb, 'Approved', {
  font: { bold: true, color: '#FFFFFF' },
  fill: { type: 'solid', color: '#375623' },
});

ws.getCell('A1').value = 'Budget review';
ws.getCell('A1').style = { name: 'Title' };
ws.getCell('A2').value = 'On track';
ws.getCell('A2').style = { name: 'Good' };
ws.getCell('B2').value = 1200;
ws.getCell('B2').style = {
  name: 'Input',
  numFmt: '$#,##0',
};
ws.getCell('C2').value = 'OK';
ws.getCell('C2').style = { name: 'Approved' };
checkbox(ws.getCell('D2'), true);

const bytes = await writeXlsx(wb);
const back = await readXlsx(bytes);
const cell = back.getWorksheet('Review').getCell('A2');
console.log(cell.style.name); // Good
```

</details>

<details>
<summary><b>🧮 Formula engine</b> — calculate formulas in JavaScript, 245 built-in functions</summary>

The formula engine computes the workbook's formulas in JavaScript and stores each result next to its formula. Apps that read the file as-is (previews, other libraries, your own `readXlsx` code) then see the right values.

**Import:** `excel-forge/formula`

| Function | What it does |
| --- | --- |
| `evaluateWorkbook(wb, options?): EvaluateResult` | Computes every formula in dependency order and stores the results. |
| `evaluateCell(wb, sheetName, address, options?)` | Recomputes one cell (and the formulas it depends on), stores and returns its value. |
| `evaluateFormula(wb, sheetName, formula, options?)` | Computes formula text (e.g. `'SUM(A1:A9)'`) in the context of a sheet and returns the value; the workbook stays as it is. |
| `supportedFunctions(): string[]` | Names of all built-in functions, sorted. |

Results (`CellResult`) are a `number`, `string`, `boolean` or an error value like `{ error: '#DIV/0!' }`. A blank result becomes `0`; an array result gives its top-left value. After evaluation, a formula cell's value holds the result: `cell.value.result`.

**`EvaluateOptions`**

| Option | What it does |
|---|---|
| `functions` | Extra or replacement functions: `{ NAME: (...args) => value }` (name case-insensitive). |
| `maxIterations` | Turns on iterative calculation for circular references: up to N passes, stopping once every value moves by 0.001 or less. |

Custom function arguments arrive as numbers, strings, booleans, `null`, `Date`s, error values, or 2-D arrays (rows of values) for ranges.

**`EvaluateResult`**

| Field | What it holds |
| --- | --- |
| `evaluated` | Number of formula cells computed. |
| `errors` | `FormulaIssue[]`: `{ sheet, address, formula, error, message? }` for cells whose result is an error. |
| `cycles` | Circular references, as lists like `["Sheet1!A1", "Sheet1!B1"]`. With `maxIterations` unset, these cells become `#CALC!`. |
| `unknownFunctions` | Function names outside the built-in set; those cells become `#NAME?`. |

**Built-in functions — 245 in total**

- **Math (60):** `SUM`, `SUMIF(S)`, `SUMPRODUCT`, `ROUND`/`ROUNDUP`/`ROUNDDOWN`, `MROUND`, `CEILING`/`FLOOR` (and `.MATH`, `.PRECISE`), `MOD`, `POWER`, `SQRT`, `ABS`, `INT`, `TRUNC`, `RAND`, `RANDBETWEEN`, trigonometry, `LOG`/`LN`/`EXP`, `GCD`/`LCM`, `COMBIN`/`PERMUT`, `BASE`/`DECIMAL`, …
- **Statistics (56):** `AVERAGE(IF/IFS)`, `COUNT`/`COUNTA`/`COUNTBLANK`, `COUNTIF(S)`, `MIN`/`MAX(IFS)`, `MEDIAN`, `MODE`, `LARGE`/`SMALL`, `RANK`, `PERCENTILE`, `QUARTILE`, `STDEV`, `VAR`, `CORREL`, `SLOPE`, `INTERCEPT`, `SUBTOTAL`, `AGGREGATE`, …
- **Lookup & dynamic arrays (31):** `XLOOKUP`, `XMATCH`, `VLOOKUP`, `HLOOKUP`, `INDEX`, `MATCH`, `LOOKUP`, `OFFSET`, `INDIRECT`, `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `TAKE`, `DROP`, `VSTACK`, `HSTACK`, `TOCOL`, `TOROW`, `TRANSPOSE`, `CHOOSECOLS`, `CHOOSEROWS`, …
- **Text (31):** `CONCAT`, `TEXTJOIN`, `TEXT`, `LEFT`/`MID`/`RIGHT`, `LEN`, `FIND`/`SEARCH`, `SUBSTITUTE`, `REPLACE`, `TRIM`, `UPPER`/`LOWER`/`PROPER`, `TEXTBEFORE`/`TEXTAFTER`, `VALUE`, `NUMBERVALUE`, `HYPERLINK`, …
- **Date & time (25):** `DATE`, `TODAY`, `NOW`, `YEAR`/`MONTH`/`DAY`, `EDATE`, `EOMONTH`, `DATEDIF`, `NETWORKDAYS(.INTL)`, `WORKDAY(.INTL)`, `WEEKDAY`, `WEEKNUM`, `ISOWEEKNUM`, `YEARFRAC`, …
- **Information (17):** `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISNA`, `ISFORMULA`, `ISREF`, `TYPE`, `ERROR.TYPE`, `NA`, `SHEET`, …
- **Logical (13):** `IF`, `IFS`, `IFERROR`, `IFNA`, `SWITCH`, `CHOOSE`, `AND`, `OR`, `XOR`, `NOT`, `LET`, `TRUE`, `FALSE`.
- **Financial (12):** `PMT`, `IPMT`, `PPMT`, `PV`, `FV`, `NPV`, `IRR`, `RATE`, `NPER`, `EFFECT`, `NOMINAL`, `SLN`.

Call `supportedFunctions()` for the full list.

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import {
  evaluateWorkbook,
  evaluateCell,
  evaluateFormula,
  supportedFunctions,
} from 'excel-forge/formula';

console.log(supportedFunctions().length); // 245

const wb = createWorkbook();
const ws = wb.addWorksheet('Calc');
ws.addRows([
  ['Qty', 'Price'],
  [2, 1.5],
  [3, 2.5],
]);
ws.getCell('C2').value = { formula: 'A2*B2' };
ws.getCell('C3').value = { formula: 'A3*B3' };
ws.getCell('C4').value = { formula: 'SUM(C2:C3)' };
ws.getCell('D4').value = { formula: 'TAX(C4)' };
ws.getCell('E4').value = { formula: 'C4/0' };

const result = evaluateWorkbook(wb, {
  functions: { TAX: (x) => x * 0.2 },
});
console.log(result.evaluated); // 5
console.log(result.errors[0].address); // E4
console.log(ws.getCell('C4').value.result); // 10.5
console.log(ws.getCell('D4').value.result); // 2.1

ws.getCell('A2').value = 4;
console.log(evaluateCell(wb, 'Calc', 'C4')); // 13.5
console.log(
  evaluateFormula(wb, 'Calc', 'AVERAGE(A2:A3)'),
); // 3.5

// circular reference, solved by iteration
ws.getCell('G1').value = { formula: 'H1/2+1' };
ws.getCell('H1').value = { formula: 'G1' };
const loop = evaluateWorkbook(wb, { maxIterations: 100 });
console.log(loop.cycles.length); // 1

// results are saved with the formulas
const bytes = await writeXlsx(wb);
```

</details>

---

## 📂 Ready-made templates

**41 real workbooks, each with the code that builds it.**
Download a file to see the result, then open its code to see how it was made.

**How to use:** pick a group below → tap it to open → **📊 File** downloads the workbook,
**💻 Code** opens the exact function that builds it.

<details>
<summary><b>📄 Basics</b> — your first workbook <sub>(4)</sub></summary>

Put text, numbers, dates and web links into cells, and spread data over several sheets (the tabs at the bottom of Excel).

| Template | Open |
|---|---|
| **01 · Basic workbook**<br>Every kind of cell value: text, numbers, dates, true/false, links and coloured text. | [📊&nbsp;File](./examples/templates/01-basic-workbook.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L18) |
| **02 · Multiple sheets**<br>Four linked sheets — customers, products, orders — and a summary sheet that adds them up. | [📊&nbsp;File](./examples/templates/02-multiple-sheets.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L54) |
| **03 · Customer list**<br>250 customers with clickable email links, sign-up dates and money columns. | [📊&nbsp;File](./examples/templates/03-customer-list.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L101) |
| **04 · Product list**<br>150 products that work out profit margin and when to reorder stock. | [📊&nbsp;File](./examples/templates/04-product-list.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L115) |

</details>

<details>
<summary><b>🎨 Styling</b> — make it look professional <sub>(4)</sub></summary>

Bold headers, background colours, borders, a big merged title, and numbers shown as money or percentages.

| Template | Open |
|---|---|
| **05 · Styled report**<br>A sales report with a big title, coloured headers, borders and colour fades. | [📊&nbsp;File](./examples/templates/05-styled-report.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L136) |
| **06 · Financial report**<br>A 12-month profit & loss statement, with negative numbers shown in red. | [📊&nbsp;File](./examples/templates/06-financial-report.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L184) |
| **07 · Invoice**<br>A ready-to-print invoice with line items, tax and the total due. | [📊&nbsp;File](./examples/templates/07-invoice.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L217) |
| **08 · Employee report**<br>180 employees with a summary for each department. | [📊&nbsp;File](./examples/templates/08-employee-report.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L287) |

</details>

<details>
<summary><b>🧮 Formulas</b> — let Excel do the maths <sub>(4)</sub></summary>

Totals, averages, IF rules ("if overdue, show Late") and lookups that find a value by its code.

| Template | Open |
|---|---|
| **09 · Sales calculation**<br>300 order lines with a total on every row plus overall sum, average, min and max. | [📊&nbsp;File](./examples/templates/09-sales-calculation.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L322) |
| **10 · Expense calculation**<br>400 expenses added up by category. | [📊&nbsp;File](./examples/templates/10-expense-calculation.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L365) |
| **11 · Monthly summary**<br>Three years of monthly revenue with growth % and year-to-date totals. | [📊&nbsp;File](./examples/templates/11-monthly-summary.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L397) |
| **12 · Dashboard data**<br>Key numbers that look up values from 500 orders (VLOOKUP, INDEX/MATCH). | [📊&nbsp;File](./examples/templates/12-dashboard-data.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L426) |

</details>

<details>
<summary><b>📋 Tables</b> — striped tables with filters and totals <sub>(3)</sub></summary>

An Excel table gives your data striped rows, a filter button on every column and a totals row.

| Template | Open |
|---|---|
| **13 · Sales table**<br>Orders as an Excel table with a totals row (sum and average). | [📊&nbsp;File](./examples/templates/13-sales-table.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L491) |
| **14 · Inventory table**<br>A stock list table that shows the stock status of every item. | [📊&nbsp;File](./examples/templates/14-inventory-table.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L515) |
| **15 · Employee table**<br>A team directory table placed under a title. | [📊&nbsp;File](./examples/templates/15-employee-table.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L540) |

</details>

<details>
<summary><b>✔️ Validation</b> — dropdowns and typing rules <sub>(2)</sub></summary>

Control what people can type: pick from a dropdown list, or allow only values such as "whole numbers from 1 to 100".

| Template | Open |
|---|---|
| **16 · Data validation**<br>One example of every input rule, each with a help message. | [📊&nbsp;File](./examples/templates/16-data-validation.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L564) |
| **17 · Dropdown form**<br>An order form where you choose customer and product from dropdown lists. | [📊&nbsp;File](./examples/templates/17-dropdown-form.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L590) |

</details>

<details>
<summary><b>🌈 Visual</b> — automatic colours, icons and pictures <sub>(4)</sub></summary>

Colour cells by their value (red when stock is low, green when a target is met), add bars and icons, or insert pictures and logos.

| Template | Open |
|---|---|
| **18 · Performance report**<br>Sales against target with data bars, colour scales and traffic-light icons. | [📊&nbsp;File](./examples/templates/18-performance-report.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/visual.ts#L15) |
| **19 · Inventory alert**<br>Out-of-stock and low-stock rows light up, and duplicate product codes are flagged. | [📊&nbsp;File](./examples/templates/19-inventory-alert.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/visual.ts#L44) |
| **20 · Company logo**<br>A letterhead with a company logo above a summary table. | [📊&nbsp;File](./examples/templates/20-company-logo.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/visual.ts#L73) |
| **21 · Product catalog**<br>A product catalog with a picture on every row. | [📊&nbsp;File](./examples/templates/21-product-catalog.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/visual.ts#L102) |

</details>

<details>
<summary><b>📊 Charts</b> — column, pie and line charts <sub>(4)</sub></summary>

Turn numbers into charts — from a single chart to a full dashboard.

| Template | Open |
|---|---|
| **22 · Sales chart**<br>Sales by region as a column chart and a pie chart. | [📊&nbsp;File](./examples/templates/22-sales-chart.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/charts.ts#L11) |
| **23 · Monthly revenue**<br>A revenue trend line plus stacked cost and profit. | [📊&nbsp;File](./examples/templates/23-monthly-revenue.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/charts.ts#L44) |
| **24 · Product performance**<br>Top sellers as a bar chart, and price against sales as a scatter chart. | [📊&nbsp;File](./examples/templates/24-product-performance.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/charts.ts#L82) |
| **25 · Dashboard**<br>A one-page dashboard: key numbers, four charts and a logo. | [📊&nbsp;File](./examples/templates/25-dashboard.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/charts.ts#L114) |

</details>

<details>
<summary><b>🔒 Layout & protection</b> — freeze, hide, lock and print <sub>(5)</sub></summary>

Keep the header visible while scrolling, add filters, hide or lock sheets, name cells and set up pages for printing.

| Template | Open |
|---|---|
| **26 · Freeze & filter report**<br>1,500 orders where the header stays visible and every column has a filter button. | [📊&nbsp;File](./examples/templates/26-freeze-filter-report.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L634) |
| **27 · Hidden sheet**<br>A price quote that reads its rates from hidden sheets. | [📊&nbsp;File](./examples/templates/27-hidden-sheet.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L647) |
| **28 · Protected sheet**<br>A budget form where only the yellow cells can be changed (password: demo). | [📊&nbsp;File](./examples/templates/28-protected-sheet.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L668) |
| **29 · Printable report**<br>A report set up for printing: landscape, one page wide, with header and footer. | [📊&nbsp;File](./examples/templates/29-printable-report.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L699) |
| **30 · Named ranges**<br>Cells with friendly names that formulas can use instead of addresses. | [📊&nbsp;File](./examples/templates/30-named-ranges.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/small.ts#L729) |

</details>

<details>
<summary><b>🚀 Large data</b> — big files, fast <sub>(5)</sub></summary>

Export from 10,000 to 250,000+ rows. Streaming writes rows one by one, so even huge files use very little memory.

| Template | Open |
|---|---|
| **31 · 10k rows**<br>10,000 formatted orders with the header row frozen. | [📊&nbsp;File](./examples/templates/31-10k-rows.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/huge.ts#L12) |
| **32 · 100k rows**<br>100,000 orders — 1.2 million cells. | [📊&nbsp;File](./examples/templates/32-100k-rows.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/huge.ts#L12) |
| **33 · Large styled report**<br>50,000 rows where every single cell is styled. | [📊&nbsp;File](./examples/templates/33-large-styled-report.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/huge.ts#L32) |
| **34 · Streaming export**<br>250,000 rows written one by one, using very little memory. | [📊&nbsp;File](./examples/templates/34-streaming-export.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/huge.ts#L88) |
| **35 · Large import file**<br>200,000 rows for testing how fast files open. | [📊&nbsp;File](./examples/templates/35-large-import.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/huge.ts#L76) |

</details>

<details>
<summary><b>⭐ Advanced</b> — pivot tables, comments and more <sub>(6)</sub></summary>

Pivot tables (automatic summaries such as "sales per region"), modern charts, comment threads, checkboxes, pictures in cells and encryption.

| Template | Open |
|---|---|
| **36 · Advanced charts**<br>A combo chart with a second axis, plus radar, bubble and stock charts. | [📊&nbsp;File](./examples/templates/36-advanced-charts.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/advanced.ts#L16) |
| **37 · Excel 2016+ charts**<br>Waterfall, treemap, sunburst, funnel, histogram and box & whisker charts. | [📊&nbsp;File](./examples/templates/37-excel-2016-charts.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/advanced.ts#L42) |
| **38 · Pivot report**<br>Three pivot tables that summarise 2,000 sales rows. | [📊&nbsp;File](./examples/templates/38-pivot-report.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/advanced.ts#L74) |
| **39 · Review workbook**<br>A budget review with ready-made cell styles, checkboxes and comment threads. | [📊&nbsp;File](./examples/templates/39-review-workbook.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/advanced.ts#L95) |
| **40 · Modern formulas**<br>Product photos inside cells, formulas that spill their results (SORT, UNIQUE) and time durations. | [📊&nbsp;File](./examples/templates/40-modern-formulas.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/advanced.ts#L131) |
| **41 · Encrypted workbook**<br>A password-protected file — the password is `demo`. | [📊&nbsp;File](./examples/templates/41-encrypted.xlsx)<br>[💻&nbsp;Code](./src/demos/templates/advanced.ts#L155) |

</details>

<details>
<summary><b>👀 See a full example — the sales table</b></summary>

This is the code behind [13-sales-table.xlsx](./examples/templates/13-sales-table.xlsx),
written out in plain form so you can copy it:

```ts
import { createWorkbook } from 'excel-forge';
import { writeXlsx } from 'excel-forge/writer';
import { addTable } from 'excel-forge/tables';

const wb = createWorkbook();
const ws = wb.addWorksheet('Sales');

ws.addRow(['Order', 'Customer', 'Qty', 'Price', 'Revenue']);
const orders = [
  ['SO-1001', 'Ada Lovelace', 3, 49.5],
  ['SO-1002', 'Linus Torvalds', 1, 120],
  ['SO-1003', 'Grace Hopper', 5, 19.9],
];
orders.forEach((o, i) => {
  const r = i + 2; // Excel row number
  ws.addRow([...o, { formula: `C${r}*D${r}` }]);
});

addTable(ws, {
  name: 'SalesData',
  ref: `A1:E${ws.rowCount + 1}`, // +1 row for totals
  totalsRow: true,
  columns: [
    { name: 'Order', totalsRowLabel: 'Total' },
    { name: 'Customer' },
    { name: 'Qty', totalsRowFunction: 'sum' },
    { name: 'Price', totalsRowFunction: 'average' },
    { name: 'Revenue', totalsRowFunction: 'sum' },
  ],
  style: { theme: 'TableStyleMedium2', showRowStripes: true },
});

ws.getColumn('B').width = 20;
ws.freeze({ rows: 1 });

const bytes = await writeXlsx(wb);
```

</details>

> 💡 The template code uses a few small helpers for colours, column widths and number formats,
> found in [`kit.ts`](./src/demos/templates/kit.ts). To rebuild every template run `npm run templates`.

---

## 🧩 Entry points

Import only what you need — everything else stays out of your app.

<details>
<summary><b>See all 28 entry points</b></summary>

| Import | What it is for |
|---|---|
| `excel-forge` | workbook, sheets, rows, cells |
| `excel-forge/writer` | save `.xlsx` |
| `excel-forge/reader` | open `.xlsx` |
| `excel-forge/rows` | small and fast plain-values API |
| `excel-forge/streaming` | huge files |
| `excel-forge/formula` | calculate formulas |
| `excel-forge/styles` | named styles, checkboxes |
| `excel-forge/charts` | charts |
| `excel-forge/chartex` | modern charts |
| `excel-forge/pivots` | pivot tables |
| `excel-forge/tables` | tables |
| `excel-forge/validation` | dropdowns and input rules |
| `excel-forge/conditional-formatting` | colour rules |
| `excel-forge/comments` | notes and threads |
| `excel-forge/images` | pictures |
| `excel-forge/cell-images` | pictures in cells |
| `excel-forge/shapes` | shapes and text boxes |
| `excel-forge/sparklines` | sparklines |
| `excel-forge/filters` | filter buttons |
| `excel-forge/protection` | sheet protection |
| `excel-forge/print` | page setup |
| `excel-forge/crypto` | encryption |
| `excel-forge/passthrough` | keep parts it does not edit |
| `excel-forge/legacy` | .xls, .xlsb, .ods |
| `excel-forge/csv` | CSV |
| `excel-forge/number-format` | show values as Excel does |
| `excel-forge/browser` | download helpers |
| `excel-forge/node` | file helpers |

</details>

---

## 🛡️ Safe by default

- No `eval` or `new Function` — works with a strict Content Security Policy.
- Hardened ZIP reader with path, checksum and size checks.
- XML parser that never loads external entities.
- Extra limits for files you do not trust: `readXlsx(bytes, { limits: SAFE_LIMITS })`.

---

## ✅ Quality

| Check | Result |
|---|---|
| Automated tests | 309 passing |
| TypeScript | strict mode |
| Lint | clean |
| Opened in Microsoft Excel | 41 / 41 files |
| Formula results | match Excel |

---

## 💡 Compatibility tips

- Checkboxes, pictures in cells, comment threads and spilling formulas are **Excel 365** features — open those files in Excel 365 to see them in full.
- Funnel charts are an **Excel 2019+** chart type.
- When reading older `.xls` / `.xlsb` files you get each formula's calculated value.

---

## 🤝 Contributing

Ideas, bug reports and pull requests are welcome.

1. Fork the repository and create a branch.
2. Install and check that everything passes:

```bash
npm install
npm run check       # lint + types + tests + build
```

3. Make your change and add a test for it.
4. Open a pull request describing what changed and why.

<details>
<summary><b>Useful commands</b></summary>

```bash
npm test            # tests
npm run build:lib   # build
npm run size        # sizes
npm run templates   # templates
npm run compare     # benchmarks
npm run dev         # demo app
```

</details>

---

## 👥 Authors

- **Darshit Mehta** — creator and maintainer
- **Kanha Vishwakarma** — collaborator

---

## 📄 License

[MIT](./LICENSE) © 2026 Darshit Mehta and Kanha Vishwakarma
