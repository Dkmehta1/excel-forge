import { describe, expect, it } from 'vitest';
import {
  InvalidAddressError,
  InvalidSheetNameError,
  InvalidValueError,
  OverlappingMergeError,
  DuplicateNameError,
  columnToLetters,
  createWorkbook,
  dateToSerial,
  lettersToColumn,
  parseAddress,
  parseRange,
  serialToDate,
} from 'excel-forge';

describe('addresses', () => {
  it('converts columns both ways', () => {
    for (const [n, s] of [[1, 'A'], [26, 'Z'], [27, 'AA'], [52, 'AZ'], [703, 'AAA'], [16384, 'XFD']] as const) {
      expect(columnToLetters(n)).toBe(s);
      expect(lettersToColumn(s)).toBe(n);
    }
    expect(() => columnToLetters(16385)).toThrow(InvalidAddressError);
    expect(() => lettersToColumn('XFE')).toThrow(InvalidAddressError);
  });

  it('parses cell and range addresses', () => {
    expect(parseAddress('B3')).toEqual({ row: 3, col: 2 });
    expect(parseAddress('$B$3')).toEqual({ row: 3, col: 2 });
    expect(parseRange('C3:A1')).toEqual({ top: 1, left: 1, bottom: 3, right: 3 });
    expect(parseRange('B:C')).toEqual({ top: 1, left: 2, bottom: 1048576, right: 3 });
    expect(parseRange('$2:$5')).toEqual({ top: 2, left: 1, bottom: 5, right: 16384 });
    for (const bad of ['', 'A0', 'A', '1', 'A1048577', 'ABCD1', 'A1:', '1A']) {
      expect(() => parseAddress(bad), bad).toThrow(InvalidAddressError);
    }
  });
});

describe('RT-DATE: Excel serial dates', () => {
  const cases: [string, number][] = [
    ['1900-01-01T00:00:00Z', 1],
    ['1900-02-28T00:00:00Z', 59],
    ['1900-03-01T00:00:00Z', 61],
    ['1904-01-01T00:00:00Z', 1462],
    ['1970-01-01T00:00:00Z', 25569],
    ['2000-02-29T00:00:00Z', 36585],
    ['2026-11-23T00:00:00Z', 46349],
    ['2026-11-23T12:00:00Z', 46349.5],
    ['9999-12-31T00:00:00Z', 2958465],
  ];
  it.each(cases)('%s ↔ %d (1900 system)', (iso, serial) => {
    expect(dateToSerial(new Date(iso))).toBeCloseTo(serial, 9);
    expect(serialToDate(serial).toISOString()).toBe(new Date(iso).toISOString());
  });

  it('handles the 1904 system', () => {
    expect(dateToSerial(new Date('1904-01-01T00:00:00Z'), { date1904: true })).toBe(0);
    expect(dateToSerial(new Date('2026-11-23T00:00:00Z'), { date1904: true })).toBe(46349 - 1462);
    expect(serialToDate(46349 - 1462, { date1904: true }).toISOString()).toBe('2026-11-23T00:00:00.000Z');
  });

  it('round-trips milliseconds without float drift', () => {
    const d = new Date('2026-06-15T13:45:30.123Z');
    expect(serialToDate(dateToSerial(d)).getTime()).toBe(d.getTime());
  });

  it('rejects invalid and pre-epoch dates', () => {
    expect(() => dateToSerial(new Date('nope'))).toThrow(InvalidValueError);
    expect(() => dateToSerial(new Date('1899-01-01T00:00:00Z'))).toThrow(InvalidValueError);
  });

  it('local mode uses local components', () => {
    const local = new Date(2026, 10, 23, 8, 30);
    expect(dateToSerial(local, { mode: 'local' })).toBeCloseTo(46349 + (8.5 / 24), 9);
    const back = serialToDate(46349 + 8.5 / 24, { mode: 'local' });
    expect([back.getFullYear(), back.getMonth(), back.getDate(), back.getHours(), back.getMinutes()]).toEqual([2026, 10, 23, 8, 30]);
  });
});

describe('workbook model', () => {
  it('validates sheet names', () => {
    const wb = createWorkbook();
    wb.addWorksheet('Data');
    expect(() => wb.addWorksheet('data')).toThrow(DuplicateNameError);
    for (const bad of ['', 'a'.repeat(32), 'a/b', 'x[1]', "'quoted'", 'History', 'what?']) {
      expect(() => wb.addWorksheet(bad), bad).toThrow(InvalidSheetNameError);
    }
    expect(wb.addWorksheet().name).toBe('Sheet2');
  });

  it('getCell by address and by row/col point to the same storage', () => {
    const ws = createWorkbook().addWorksheet('S');
    ws.getCell('C2').value = 42;
    expect(ws.getCell(2, 3).value).toBe(42);
    expect(ws.getCell(2, 'C').value).toBe(42);
    expect(ws.getRow(2).getCell('C').value).toBe(42);
    expect(ws.getCell('C2').type).toBe('number');
  });

  it('RT-NUMBER-PRECISION: rejects NaN/Infinity, keeps big numbers', () => {
    const ws = createWorkbook().addWorksheet('S');
    expect(() => (ws.getCell('A1').value = NaN)).toThrow(InvalidValueError);
    expect(() => (ws.getCell('A1').value = Infinity)).toThrow(InvalidValueError);
    ws.getCell('A1').value = 123456789.12345679;
    expect(ws.getCell('A1').value).toBe(123456789.12345679);
  });

  it('enforces text and formula limits', () => {
    const ws = createWorkbook().addWorksheet('S');
    expect(() => (ws.getCell('A1').value = 'x'.repeat(32768))).toThrow(InvalidValueError);
    expect(() => (ws.getCell('A1').value = { formula: 'A'.repeat(8193) })).toThrow(InvalidValueError);
    ws.getCell('A1').value = { formula: '=SUM(B1:B2)' };
    expect(ws.getCell('A1').value).toEqual({ formula: 'SUM(B1:B2)' });
  });

  it('addRow appends after the last used row', () => {
    const ws = createWorkbook().addWorksheet('S');
    ws.addRow(['a', 'b']);
    ws.getCell('A5').value = 'x';
    const r = ws.addRow([1, 2, 3]);
    expect(r.number).toBe(6);
    expect(r.values).toEqual([1, 2, 3]);
    expect(ws.rowCount).toBe(6);
    expect([...ws.rows()].map((x) => x.number)).toEqual([1, 5, 6]);
  });

  it('RT-MERGE: merged cells redirect to the master and reject overlaps', () => {
    const ws = createWorkbook().addWorksheet('S');
    ws.mergeCells('B2:D4');
    ws.getCell('C3').value = 'hello';
    expect(ws.getCell('B2').value).toBe('hello');
    expect(ws.getCell('D4').text).toBe('hello');
    expect(ws.getCell('D4').isMerged).toBe(true);
    expect(ws.getCell('D4').master.address).toBe('B2');
    expect(() => ws.mergeCells('D4:E5')).toThrow(OverlappingMergeError);
    expect(() => ws.mergeCells('A1:A1')).toThrow(InvalidValueError);
    ws.unmergeCells('B2:D4');
    expect(ws.getCell('C3').value).toBeNull();
    ws.mergeCells('D4:E5');
    expect(ws.merges).toEqual(['D4:E5']);
  });

  it('RT-NAMES-SCOPE: same name in different scopes', () => {
    const wb = createWorkbook();
    const a = wb.addWorksheet('A');
    const b = wb.addWorksheet('B');
    wb.addDefinedName('Rate', 'A!$B$1', { scope: a });
    wb.addDefinedName('Rate', 'B!$B$1', { scope: b });
    wb.addDefinedName('Rate', '0.2');
    expect(wb.getDefinedName('Rate', a)?.ref).toBe('A!$B$1');
    expect(wb.getDefinedName('Rate', b)?.ref).toBe('B!$B$1');
    expect(wb.getDefinedName('Rate')?.ref).toBe('0.2');
    expect(() => wb.addDefinedName('rate', '1')).toThrow(DuplicateNameError);
    for (const bad of ['A1', 'R1C1', 'has space', '1abc', 'a-b']) {
      expect(() => wb.addDefinedName(bad, '1'), bad).toThrow();
    }
  });
});
