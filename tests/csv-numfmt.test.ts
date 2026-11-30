import { describe, expect, it } from 'vitest';
import { createWorkbook } from 'excel-forge';
import { addWorksheetFromCsv, parseCsv, toCsv, worksheetToCsv } from 'excel-forge/csv';
import { formatValue } from 'excel-forge/number-format';

describe('csv', () => {
  it('parses RFC 4180: quotes, escaped quotes, CRLF, newlines in fields, BOM', () => {
    const text = '﻿name,note,qty\r\n"Doe, Jane","said ""hi""\nthen left",3\r\nBob,,\n';
    expect(parseCsv(text)).toEqual([
      ['name', 'note', 'qty'],
      ['Doe, Jane', 'said "hi"\nthen left', '3'],
      ['Bob', '', ''],
    ]);
  });

  it('detects delimiters and infers types without mangling IDs', () => {
    expect(parseCsv('a;b;c\n1;2.5;TRUE\n007;12345678901234567890123;x', { inferTypes: true })).toEqual([
      ['a', 'b', 'c'],
      [1, 2.5, true],
      ['007', '12345678901234567890123', 'x'],
    ]);
    expect(parseCsv('a\tb\n1\t2')).toEqual([['a', 'b'], ['1', '2']]);
  });

  it('writes CSV with quoting, ISO dates and optional formula escaping', () => {
    const rows = [['a,b', 'q"q', new Date(Date.UTC(2026, 0, 2)), 1.5, true, null, '=SUM(A1)']];
    expect(toCsv(rows)).toBe('"a,b","q""q",2026-01-02,1.5,true,,=SUM(A1)\r\n');
    expect(toCsv(rows, { escapeFormulas: true, eol: '\n', bom: true })).toBe('﻿"a,b","q""q",2026-01-02,1.5,true,,\'=SUM(A1)\n');
  });

  it('round-trips a worksheet', () => {
    const wb = createWorkbook();
    const ws = addWorksheetFromCsv(wb, 'Imported', 'id,name,amount\n1,Ada,10.5\n2,"Lee, Kim",-3');
    expect(ws.getCell('C3').value).toBe(-3);
    expect(worksheetToCsv(ws)).toBe('id,name,amount\r\n1,Ada,10.5\r\n2,"Lee, Kim",-3\r\n');
  });
});

describe('number-format renderer', () => {
  const d = new Date(Date.UTC(2026, 10, 23, 14, 5, 9));
  it.each([
    [1234.5, 'General', '1234.5'],
    [0.1 + 0.2, 'General', '0.3'],
    [123456789012, 'General', '1.23457E+11'],
    [1234.567, '0', '1235'],
    [1234.567, '0.00', '1234.57'],
    [1234567.891, '#,##0', '1,234,568'],
    [1234567.891, '#,##0.00', '1,234,567.89'],
    [0.5, '#.##', '.5'],
    [5, '0.0#', '5.0'],
    [5.25, '0.0#', '5.25'],
    [0.1234, '0%', '12%'],
    [0.1234, '0.00%', '12.34%'],
    [12345.678, '0.00E+00', '1.23E+04'],
    [0.000123, '0.00E+00', '1.23E-04'],
    [12345, '##0.0E+0', '12.3E+3'],
    [-1234.5, '#,##0.00', '-1,234.50'],
    [-1234.5, '#,##0.00;(#,##0.00)', '(1,234.50)'],
    [-5, '#,##0;[Red]-#,##0', '-5'],
    [0, '#,##0;-#,##0;"zero"', 'zero'],
    [1500, '"$"#,##0', '$1,500'],
    [1500, '[$€-407] #,##0.00', '€ 1,500.00'],
    [1234567, '#,##0,"K"', '1,235K'],
    [1234567, '0.0,,"M"', '1.2M'],
    [5551234567, '000-000-0000', '555-123-4567'],
    [42, '00000', '00042'],
    [1.5, '# ?/?', '1 1/2'],
    [0.75, '?/4', '3/4'],
    [3.14159, '# ??/??', '3 14/99'], // 14/99 is closer than 1/7 within two-digit denominators
    [150, '[>=100]"big";"small"', 'big'],
    [50, '[>=100]"big";"small"', 'small'],
    [7, '0_);(0)', '7 '],
  ] as const)('%s with %s → %s', (v, f, out) => {
    expect(formatValue(v, f)).toBe(out);
  });

  it.each([
    ['yyyy-mm-dd', '2026-11-23'],
    ['d mmm yyyy', '23 Nov 2026'],
    ['dddd, mmmm d, yyyy', 'Monday, November 23, 2026'],
    ['mm/dd/yy', '11/23/26'],
    ['mmmmm', 'N'],
    ['h:mm', '14:05'],
    ['h:mm AM/PM', '2:05 PM'],
    ['hh:mm:ss', '14:05:09'],
    ['yyyy-mm-dd hh:mm', '2026-11-23 14:05'],
    ['m/d/yy h:mm', '11/23/26 14:05'],
  ])('date %s → %s', (f, out) => {
    expect(formatValue(d, f)).toBe(out);
  });

  it('handles elapsed time, fractional seconds, text sections, built-in ids', () => {
    expect(formatValue(1.5208333333, '[h]:mm')).toBe('36:30');
    expect(formatValue(0.000011574 * 90.25, 'mm:ss.00')).toBe('01:30.25');
    expect(formatValue('Ada', '0;-0;0;"Name: "@')).toBe('Name: Ada');
    expect(formatValue('Ada', '0.00')).toBe('Ada');
    expect(formatValue(0.25, 10)).toBe('25.00%');
    expect(formatValue(46349, 14)).toBe('11-23-26');
    expect(formatValue(true, '0')).toBe('TRUE');
    expect(formatValue({ formula: 'A1', result: 3 }, '0.0')).toBe('3.0');
    expect(formatValue(null, '0')).toBe('');
  });
});
