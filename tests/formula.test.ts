import { describe, expect, it } from 'vitest';
import { createWorkbook, isFormula } from 'excel-forge';
import type { CellValue, Workbook, Worksheet } from 'excel-forge';
import { readXlsx } from 'excel-forge/reader';
import { writeXlsx } from 'excel-forge/writer';
import { evaluateCell, evaluateFormula, evaluateWorkbook, supportedFunctions } from 'excel-forge/formula';

/** Fill a sheet: strings starting with "=" become formulas. */
function fill(ws: Worksheet, cells: Record<string, CellValue | string>): Worksheet {
  for (const [addr, v] of Object.entries(cells)) {
    ws.getCell(addr).value = typeof v === 'string' && v.startsWith('=') ? { formula: v.slice(1) } : (v as CellValue);
  }
  return ws;
}

function book(cells: Record<string, CellValue | string> = {}): Workbook {
  const wb = createWorkbook();
  fill(wb.addWorksheet('S'), cells);
  return wb;
}

/** Cached result of a formula cell after evaluation. */
function result(wb: Workbook, ref: string): unknown {
  const [sheet, addr] = ref.includes('!') ? ref.split('!') : ['S', ref];
  const v = wb.getWorksheet(sheet as string)!.getCell(addr as string).value;
  return isFormula(v) ? v.result : v;
}

const DATA = {
  A1: 10, A2: 20, A3: 30, A4: null, A5: 'x', A6: '5', A7: true,
  B1: 'apple', B2: 'Banana', B3: 'cherry', B4: 'apple', B5: 'kiwi',
  C1: 1, C2: 2, C3: 3, C4: 4, C5: 5,
};

describe('parser and operators', () => {
  const wb = book(DATA);
  const f = (x: string): unknown => evaluateFormula(wb, 'S', x);

  it('follows Excel precedence', () => {
    expect(f('1+2*3')).toBe(7);
    expect(f('=(1+2)*3')).toBe(9);
    expect(f('-2^2')).toBe(4);
    expect(f('2^3^2')).toBe(64);
    expect(f('2^-1')).toBe(0.5);
    expect(f('10%')).toBe(0.1);
    expect(f('50%*2')).toBe(1);
    expect(f('"a"&1+1')).toBe('a2');
    expect(f('1+1=2')).toBe(true);
    expect(f('-A1%')).toBe(-0.1);
  });

  it('applies implicit conversions', () => {
    expect(f('"3"+1')).toBe(4);
    expect(f('TRUE+1')).toBe(2);
    expect(f('A4+1')).toBe(1);
    expect(f('A4&"x"')).toBe('x');
    expect(f('"abc"+1')).toEqual({ error: '#VALUE!' });
    expect(f('"1,000"*2')).toBe(2000);
    expect(f('"50%"+0')).toBe(0.5);
    expect(f('1/3&""')).toBe('0.333333333333333');
    expect(f('1E+20&""')).toBe('1E+20');
    expect(f('0.1+0.2=0.3')).toBe(true);
    expect(f('0.1+0.2-0.3')).toBe(0);
  });

  it('compares text case-insensitively and orders numbers < text < logicals', () => {
    expect(f('"abc"="ABC"')).toBe(true);
    expect(f('"a"<"B"')).toBe(true);
    expect(f('1<"a"')).toBe(true);
    expect(f('"z"<TRUE')).toBe(true);
    expect(f('A4=0')).toBe(true);
    expect(f('A4=""')).toBe(true);
    expect(f('EXACT("a","A")')).toBe(false);
  });

  it('propagates errors (left operand first)', () => {
    expect(f('1/0')).toEqual({ error: '#DIV/0!' });
    expect(f('1/0+NA()')).toEqual({ error: '#DIV/0!' });
    expect(f('#N/A&"x"')).toEqual({ error: '#N/A' });
    expect(f('SQRT(-1)')).toEqual({ error: '#NUM!' });
    expect(f('nosuch!A1')).toEqual({ error: '#REF!' });
    expect(f('A1:A3 C1:C2')).toEqual({ error: '#NULL!' });
    expect(f('NOSUCHNAME')).toEqual({ error: '#NAME?' });
  });

  it('strips _xlfn. / _xlws. prefixes', () => {
    expect(f('_xlfn.XLOOKUP("kiwi",B1:B5,C1:C5)')).toBe(5);
    expect(f('_xlfn._xlws.SORT({3;1;2})')).toBe(1);
    expect(f('_xlfn.CONCAT("a","b")')).toBe('ab');
  });

  it('supports unions, intersections and the range operator', () => {
    expect(f('SUM((A1:A2,C1:C3))')).toBe(36);
    expect(f('SUM(A1:C3 B2:C5)')).toBe(5);
    expect(f('SUM(A1:INDEX(A1:A3,2))')).toBe(30);
    expect(f('SUM(C1:OFFSET(C1,2,0))')).toBe(6);
    expect(f('AREAS((A1,B1:C2))')).toBe(2);
  });

  it('treats invalid formulas as #NAME? with a message', () => {
    const w = book({ A1: '=1+', A2: '=SUM(1,2', A3: '=FOO(1)' });
    const res = evaluateWorkbook(w);
    expect(result(w, 'A1')).toEqual({ error: '#NAME?' });
    expect(res.errors.find((e) => e.address === 'A1')?.message).toMatch(/Invalid formula/);
    expect(res.errors.find((e) => e.address === 'A2')?.message).toMatch(/Invalid formula/);
    expect(res.unknownFunctions).toEqual(['FOO']);
  });
});

describe('references and names', () => {
  it('resolves cross-sheet, quoted, absolute, whole-column and whole-row references', () => {
    const wb = createWorkbook();
    fill(wb.addWorksheet('Data'), { A1: 1, A2: 2, A3: 3, B2: 10, C2: 20 });
    fill(wb.addWorksheet('My Sheet'), { A1: 100, B3: 7 });
    const ws = fill(wb.addWorksheet('Calc'), {
      A1: '=Data!A1+Data!$A$2',
      A2: "=SUM('My Sheet'!A1:B3)",
      A3: '=SUM(Data!A:A)',
      A4: '=SUM(Data!2:2)',
      A5: "='my sheet'!B3*2",
      A6: '=SUM(Data!$A1:A$3)',
    });
    evaluateWorkbook(wb);
    expect(result(wb, 'Calc!A1')).toBe(3);
    expect(result(wb, 'Calc!A2')).toBe(107);
    expect(result(wb, 'Calc!A3')).toBe(6);
    expect(result(wb, 'Calc!A4')).toBe(32);
    expect(result(wb, 'Calc!A5')).toBe(14);
    expect(result(wb, 'Calc!A6')).toBe(6);
    expect(ws.getCell('A1').value).toEqual({ formula: 'Data!A1+Data!$A$2', result: 3 });
  });

  it('copied formulas with relative references evaluate per cell', () => {
    const wb = book();
    const ws = wb.getWorksheet('S')!;
    for (let r = 1; r <= 50; r++) {
      ws.getCell(r, 1).value = r;
      ws.getCell(r, 2).value = { formula: `A${r}*2+$A$1` };
      ws.getCell(r, 3).value = { formula: `SUM($A$1:A${r})` };
    }
    evaluateWorkbook(wb);
    expect(result(wb, 'B7')).toBe(15);
    expect(result(wb, 'C10')).toBe(55);
    expect(result(wb, 'C50')).toBe(1275);
  });

  it('uses workbook- and sheet-scoped defined names', () => {
    const wb = createWorkbook();
    const s1 = fill(wb.addWorksheet('S1'), { A1: 5, A2: 6, B1: '=Rate*100', B2: '=SUM(Nums)', B3: '=Local', B4: '=S2!Local' });
    const s2 = fill(wb.addWorksheet('S2'), { A1: '=Local', A2: '=Rate' });
    wb.addDefinedName('Rate', '0.25');
    wb.addDefinedName('Nums', 'S1!$A$1:$A$2');
    wb.addDefinedName('Local', '1');
    wb.addDefinedName('Local', '2', { scope: s2 });
    evaluateWorkbook(wb);
    expect(s1.getCell('B1').value).toMatchObject({ result: 25 });
    expect(result(wb, 'S1!B2')).toBe(11);
    expect(result(wb, 'S1!B3')).toBe(1);
    expect(result(wb, 'S1!B4')).toBe(2);
    expect(result(wb, 'S2!A1')).toBe(2);
    expect(s2.getCell('A2').value).toMatchObject({ result: 0.25 });
  });

  it('evaluates INDIRECT (A1 and R1C1) and OFFSET, including formula targets', () => {
    const wb = book({ A1: 1, A2: '=A1*10', A3: 3, B1: '=INDIRECT("A"&2)+1', B2: '=SUM(OFFSET(A1,0,0,3,1))', B3: '=INDIRECT("R2C1",FALSE)', B4: '=INDIRECT("bad ref")' });
    evaluateWorkbook(wb);
    expect(result(wb, 'B1')).toBe(11);
    expect(result(wb, 'B2')).toBe(14);
    expect(result(wb, 'B3')).toBe(10);
    expect(result(wb, 'B4')).toEqual({ error: '#REF!' });
  });
});

describe('dependency graph', () => {
  it('evaluates in dependency order regardless of position (long chains, no recursion limits)', () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    const other = wb.addWorksheet('T');
    const n = 20_000;
    ws.getCell(n, 1).value = 1;
    for (let r = n - 1; r >= 1; r--) ws.getCell(r, 1).value = { formula: `A${r + 1}+1` };
    other.getCell('A1').value = { formula: 'S!A1*2' };
    const res = evaluateWorkbook(wb);
    expect(res.evaluated).toBe(n);
    expect(result(wb, 'A1')).toBe(n);
    expect(result(wb, 'T!A1')).toBe(2 * n);
  });

  it('reports circular references as #CALC! and lists the cycles', () => {
    const wb = book({ A1: '=B1+1', B1: '=A1+1', C1: '=C1+1', D1: '=A1*2', E1: 5, E2: '=E1*2' });
    const res = evaluateWorkbook(wb);
    expect(result(wb, 'A1')).toEqual({ error: '#CALC!' });
    expect(result(wb, 'B1')).toEqual({ error: '#CALC!' });
    expect(result(wb, 'C1')).toEqual({ error: '#CALC!' });
    expect(result(wb, 'D1')).toEqual({ error: '#CALC!' });
    expect(result(wb, 'E2')).toBe(10);
    expect(res.cycles.map((c) => [...c].sort())).toEqual(expect.arrayContaining([['S!A1', 'S!B1'], ['S!C1']]));
    expect(res.errors.find((e) => e.address === 'A1')?.message).toBe('Circular reference');
  });

  it('does not flag references that only look circular statically', () => {
    const wb = book({ A1: 4, A2: 5, A3: '=INDEX(A1:A3,2)*2', B1: '=ROWS(B1:B5)', B2: '=IF(TRUE,1,B2)' });
    const res = evaluateWorkbook(wb);
    expect(result(wb, 'A3')).toBe(10);
    expect(result(wb, 'B1')).toBe(5);
    expect(result(wb, 'B2')).toBe(1);
    expect(res.cycles).toEqual([]);
  });

  it('iterates circular references with maxIterations', () => {
    const wb = book({ A1: '=A1/2+1', B1: '=A1*10' });
    const res = evaluateWorkbook(wb, { maxIterations: 100 });
    expect(result(wb, 'A1') as number).toBeCloseTo(2, 2);
    expect(result(wb, 'B1') as number).toBeCloseTo(20, 1);
    expect(res.cycles.length).toBe(1);
  });

  it('evaluateCell recomputes one cell and its precedents only', () => {
    const wb = book({ A1: 2, A2: '=A1*3', A3: '=A2+1', B1: '=A1*100' });
    expect(evaluateCell(wb, 'S', 'A3')).toBe(7);
    expect(result(wb, 'A2')).toBe(6);
    expect(result(wb, 'A3')).toBe(7);
    expect(result(wb, 'B1')).toBeUndefined();
    expect(evaluateCell(wb, 'S', 'A1')).toBe(2);
  });

  it('evaluateFormula does not store anything', () => {
    const wb = book({ A1: 2, A2: '=A1*3' });
    expect(evaluateFormula(wb, 'S', '=A2+1')).toBe(7);
    expect(result(wb, 'A2')).toBeUndefined();
    expect(() => evaluateFormula(wb, 'Nope', '1')).toThrow();
  });
});

describe('results and files', () => {
  it('stores results that the writer saves and readers see', async () => {
    const wb = book({ A1: 2, A2: '=A1*21', A3: '="n="&A2', A4: '=A2>40', A5: '=1/0', A6: '=SEQUENCE(3)' });
    evaluateWorkbook(wb);
    const back = await readXlsx(await writeXlsx(wb));
    const ws = back.getWorksheet('S')!;
    expect(ws.getCell('A2').value).toEqual({ formula: 'A1*21', result: 42 });
    expect(ws.getCell('A3').value).toEqual({ formula: '"n="&A2', result: 'n=42' });
    expect(ws.getCell('A4').value).toEqual({ formula: 'A2>40', result: true });
    expect(ws.getCell('A5').value).toEqual({ formula: '1/0', result: { error: '#DIV/0!' } });
    expect(ws.getCell('A6').value).toEqual({ formula: 'SEQUENCE(3)', result: 1 });
  });

  it('keeps Date results as Dates and respects the 1904 date system', () => {
    const wb = book({ A1: new Date(Date.UTC(2024, 0, 15)) });
    wb.getWorksheet('S')!.getCell('A2').value = { formula: 'A1+1', result: new Date(Date.UTC(2000, 0, 1)) };
    evaluateWorkbook(wb);
    expect(result(wb, 'A2')).toEqual(new Date(Date.UTC(2024, 0, 16)));

    const w4 = createWorkbook({ date1904: true });
    fill(w4.addWorksheet('S'), { A1: new Date(Date.UTC(1904, 0, 2)) });
    expect(evaluateFormula(w4, 'S', 'A1')).toBe(1);
    expect(evaluateFormula(w4, 'S', 'DATE(1904,1,3)')).toBe(2);
    expect(evaluateFormula(w4, 'S', 'YEAR(0)')).toBe(1904);
    expect(evaluateFormula(w4, 'S', 'TEXT(0,"yyyy-mm-dd")')).toBe('1904-01-01');
    expect(evaluateFormula(w4, 'S', 'DATEVALUE("1904-01-05")')).toBe(4);
    // and back to the 1900 system afterwards
    expect(evaluateFormula(book(), 'S', 'DATE(1900,1,1)')).toBe(1);
  });

  it('accepts custom functions (scalars and ranges as 2-D arrays)', () => {
    const wb = book({ A1: 1, A2: 2, A3: 3, B1: '=DOUBLE(A2)', B2: '=RANGESUM(A1:A3)', B3: '=PI()', B4: '=BOOM()' });
    evaluateWorkbook(wb, {
      functions: {
        double: (x) => (x as number) * 2,
        RANGESUM: (r) => (r as number[][]).flat().reduce((s, v) => s + v, 0),
        PI: () => 3,
        BOOM: () => {
          throw new Error('x');
        },
      },
    });
    expect(result(wb, 'B1')).toBe(4);
    expect(result(wb, 'B2')).toBe(6);
    expect(result(wb, 'B3')).toBe(3);
    expect(result(wb, 'B4')).toEqual({ error: '#VALUE!' });
  });

  it('lists 100+ built-in functions', () => {
    const names = supportedFunctions();
    expect(names.length).toBeGreaterThan(200);
    for (const n of ['SUM', 'XLOOKUP', 'FILTER', 'TEXTJOIN', 'NETWORKDAYS', 'IRR', 'LET']) expect(names).toContain(n);
  });
});

describe('functions newer than Excel 2016 (not in the golden file)', () => {
  const wb = book(DATA);
  const f = (x: string): unknown => evaluateFormula(wb, 'S', x);

  it('XLOOKUP / XMATCH', () => {
    expect(f('XLOOKUP("cherry",B1:B5,C1:C5)')).toBe(3);
    expect(f('XLOOKUP("APPLE",B1:B5,C1:C5,,0,-1)')).toBe(4);
    expect(f('XLOOKUP("zzz",B1:B5,C1:C5)')).toEqual({ error: '#N/A' });
    expect(f('XLOOKUP("zzz",B1:B5,C1:C5,"none")')).toBe('none');
    expect(f('XLOOKUP(2.5,C1:C5,B1:B5,,-1)')).toBe('Banana');
    expect(f('XLOOKUP(2.5,C1:C5,B1:B5,,1)')).toBe('cherry');
    expect(f('XLOOKUP("ch*",B1:B5,C1:C5,,2)')).toBe(3);
    expect(f('XLOOKUP(4,C1:C5,C1:C5,,0,2)')).toBe(4);
    expect(f('SUM(XLOOKUP(2,C1:C5,A1:C5))')).toBe(22);
    expect(f('XMATCH("kiwi",B1:B5)')).toBe(5);
    expect(f('XMATCH(3.5,C1:C5,1)')).toBe(4);
    expect(f('XMATCH("apple",B1:B5,0,-1)')).toBe(4);
  });

  it('FILTER / SORT / SORTBY / UNIQUE / SEQUENCE / TRANSPOSE (top-left stored)', () => {
    expect(f('SUM(FILTER(C1:C5,C1:C5>2))')).toBe(12);
    expect(f('FILTER(B1:B5,C1:C5>3)')).toBe('apple');
    expect(f('FILTER(C1:C5,C1:C5>10,"none")')).toBe('none');
    expect(f('FILTER(C1:C5,C1:C5>10)')).toEqual({ error: '#CALC!' });
    expect(f('SORT(B1:B5)')).toBe('apple');
    expect(f('SORT(C1:C5,1,-1)')).toBe(5);
    expect(f('INDEX(SORT(B1:C5,2,-1),1,1)')).toBe('kiwi');
    expect(f('SORTBY(B1:B5,C1:C5,-1)')).toBe('kiwi');
    expect(f('ROWS(UNIQUE(B1:B5))')).toBe(4); // B1 and B4 are both "apple"
    expect(f('ROWS(UNIQUE({"a";"A";"b"}))')).toBe(2);
    expect(f('ROWS(UNIQUE({1;1;2;3},FALSE,TRUE))')).toBe(2);
    expect(f('SUM(SEQUENCE(4))')).toBe(10);
    expect(f('INDEX(SEQUENCE(2,3,10,5),2,3)')).toBe(35);
    expect(f('TRANSPOSE(C1:C3)')).toBe(1);
    expect(f('COLUMNS(TRANSPOSE(C1:C3))')).toBe(3);
  });

  it('TEXTJOIN / CONCAT / TEXTBEFORE / TEXTAFTER', () => {
    expect(f('TEXTJOIN(",",TRUE,A1:A5)')).toBe('10,20,30,x');
    expect(f('TEXTJOIN(",",FALSE,A1:A5)')).toBe('10,20,30,,x');
    expect(f('TEXTJOIN({"-","+"},TRUE,1,2,3)')).toBe('1-2+3');
    expect(f('CONCAT(B1:B2,"!")')).toBe('appleBanana!');
    expect(f('TEXTBEFORE("a-b-c","-")')).toBe('a');
    expect(f('TEXTBEFORE("a-b-c","-",-1)')).toBe('a-b');
    expect(f('TEXTAFTER("a-b-c","-",2)')).toBe('c');
    expect(f('TEXTAFTER("aXbxc","x",1,1)')).toBe('bxc');
    expect(f('TEXTAFTER("abc","-")')).toEqual({ error: '#N/A' });
    expect(f('TEXTAFTER("abc","-",1,0,0,"none")')).toBe('none');
    expect(f('TEXTBEFORE("abc","-",1,0,1)')).toBe('abc');
  });

  it('IFS / SWITCH / LET / MAXIFS / MINIFS', () => {
    expect(f('IFS(A1>15,"a",A1>5,"b")')).toBe('b');
    expect(f('IFS(A1>50,"a")')).toEqual({ error: '#N/A' });
    expect(f('SWITCH(C2,1,"one",2,"two","other")')).toBe('two');
    expect(f('SWITCH(9,1,"one","other")')).toBe('other');
    expect(f('SWITCH(9,1,"one")')).toEqual({ error: '#N/A' });
    expect(f('LET(x,A1*2,y,x+1,x*y)')).toBe(420);
    expect(f('LET(r,C1:C5,SUM(r)/COUNT(r))')).toBe(3);
    expect(f('MAXIFS(C1:C5,B1:B5,"apple")')).toBe(4);
    expect(f('MINIFS(C1:C5,B1:B5,"<>apple")')).toBe(2);
    expect(f('MAXIFS(C1:C5,B1:B5,"none")')).toBe(0);
  });

  it('TAKE / DROP / VSTACK / HSTACK / CHOOSECOLS / TOCOL', () => {
    expect(f('SUM(TAKE(C1:C5,2))')).toBe(3);
    expect(f('SUM(TAKE(C1:C5,-2))')).toBe(9);
    expect(f('SUM(DROP(C1:C5,3))')).toBe(9);
    expect(f('ROWS(VSTACK(C1:C2,C1:C3))')).toBe(5);
    expect(f('COLUMNS(HSTACK(A1:A2,C1:C2))')).toBe(2);
    expect(f('CHOOSECOLS(A1:C1,3)')).toBe(1);
    expect(f('ROWS(TOCOL(A1:C2))')).toBe(6);
  });

  it('lifts scalar functions over ranges without CSE (dynamic arrays)', () => {
    expect(f('SUM(LEN(B1:B5))')).toBe(26);
    expect(f('SUM(--(C1:C5>2))')).toBe(3);
    expect(f('SUM(IF(C1:C5>2,C1:C5,0))')).toBe(12);
    expect(f('SUMPRODUCT((B1:B5="apple")*C1:C5)')).toBe(5);
    expect(f('C1:C3*10')).toBe(10);
    expect(f('SUM(C1:C3*{1;2;3})')).toBe(14);
  });
});

describe('criteria (*IF / *IFS)', () => {
  const wb = book({
    A1: 1, A2: '2', A3: true, A4: null, A5: 'x', A6: 5, A7: '=""', A8: 'a*b', A9: 'apple', A10: 0,
    B1: 1, B2: 2, B3: 3, B4: 4, B5: 5, B6: 6, B7: 7, B8: 8, B9: 9, B10: 10,
  });
  const f = (x: string): unknown => evaluateFormula(wb, 'S', x);

  it('matches numbers, text numbers, logicals, blanks and wildcards like Excel', () => {
    expect(f('COUNTIF(A1:A10,2)')).toBe(1);
    expect(f('COUNTIF(A1:A10,"2")')).toBe(1);
    expect(f('COUNTIF(A1:A10,">1")')).toBe(1);
    expect(f('COUNTIF(A1:A10,"<=1")')).toBe(2);
    expect(f('COUNTIF(A1:A10,"")')).toBe(2);
    expect(f('COUNTIF(A1:A10,"=")')).toBe(1);
    expect(f('COUNTIF(A1:A10,"<>")')).toBe(9);
    expect(f('COUNTIF(A1:A10,TRUE)')).toBe(1);
    expect(f('COUNTIF(A1:A10,"a*")')).toBe(2);
    expect(f('COUNTIF(A1:A10,"a~*b")')).toBe(1);
    expect(f('COUNTIF(A1:A10,"?????")')).toBe(1);
    expect(f('COUNTIF(A1:A10,"<>x")')).toBe(9);
    expect(f('COUNTIF(A1:A10,A4)')).toBe(1);
    expect(f('SUMIF(A1:A10,"<>x",B1:B10)')).toBe(50);
    expect(f('SUMIFS(B1:B10,A1:A10,">=0",B1:B10,"<10")')).toBe(7);
    expect(f('COUNTIFS(A1:A10,"*",B1:B10,">5")')).toBe(3); // text in A7:A9 with B>5 (A6 is a number)
    expect(f('SUM(COUNTIF(A1:A10,{"x","apple"}))')).toBe(2);
    expect(f('AVERAGEIF(B1:B10,">5")')).toBe(8);
    expect(f('SUMIFS(B1:B10,A1:A9,"x")')).toEqual({ error: '#VALUE!' });
  });
});

describe('performance', () => {
  it('evaluates 100k simple formulas quickly', () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    const n = 100_000;
    for (let r = 1; r <= n; r++) {
      ws.getCell(r, 1).value = r;
      ws.getCell(r, 2).value = r % 7;
      ws.getCell(r, 3).value = { formula: `A${r}*2+B${r}` };
    }
    const t = performance.now();
    const res = evaluateWorkbook(wb);
    const ms = performance.now() - t;
    console.log(`100k simple formulas: ${ms.toFixed(0)} ms`);
    expect(res.evaluated).toBe(n);
    expect(result(wb, 'C100000')).toBe(200_000 + (100_000 % 7));
    expect(ms).toBeLessThan(12000);
  });

  it('is not quadratic when many formulas aggregate the same large range', () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    const n = 100_000;
    for (let r = 1; r <= n; r++) ws.getCell(r, 1).value = r;
    for (let r = 1; r <= 2000; r++) {
      ws.getCell(r, 2).value = { formula: `SUM($A$1:$A$${n})+AVERAGE(A:A)+COUNTIF($A$1:$A$${n},">50000")+MAX(A:A)` };
    }
    const t = performance.now();
    evaluateWorkbook(wb);
    const ms = performance.now() - t;
    console.log(`2000 aggregates over a 100k range: ${ms.toFixed(0)} ms`);
    expect(result(wb, 'B2000')).toBe(5_000_050_000 + 50_000.5 + 50_000 + 100_000);
    expect(ms).toBeLessThan(12000);
  });

  it('reports a circular lookup range quickly instead of re-reading it at every nesting level', () => {
    // The lookup table B1:C20000 contains the formulas themselves: every C cell depends on itself.
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    const n = 20_000;
    for (let r = 1; r <= n; r++) {
      ws.getCell(r, 2).value = `k${r}`;
      ws.getCell(r, 3).value = { formula: `VLOOKUP("k${((r * 7) % n) + 1}",$B$1:$C$${n},2,FALSE)` };
    }
    const t = performance.now();
    const res = evaluateWorkbook(wb);
    const ms = performance.now() - t;
    console.log(`circular 20k lookup: ${ms.toFixed(0)} ms`);
    expect(res.cycles.length).toBeGreaterThan(0);
    expect(res.errors.length).toBeGreaterThan(0);
    expect(res.errors.some((e) => e.message === 'Circular reference')).toBe(true);
    expect(result(wb, 'C5')).toEqual(expect.objectContaining({ error: expect.stringMatching(/^#/) }));
    expect(ms).toBeLessThan(5000);
  });

  it('handles a 100k-long dependency chain and 20k exact lookups', () => {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('S');
    ws.getCell(1, 1).value = 1;
    for (let r = 2; r <= 100_000; r++) ws.getCell(r, 1).value = { formula: `A${r - 1}+1` };
    for (let r = 1; r <= 20_000; r++) {
      ws.getCell(r, 2).value = `k${r}`;
      ws.getCell(r, 3).value = { formula: `VLOOKUP("k${((r * 7) % 20_000) + 1}",$B$1:$B$20000,1,FALSE)&MATCH("k${r}",B:B,0)` };
    }
    const t = performance.now();
    evaluateWorkbook(wb);
    const ms = performance.now() - t;
    console.log(`100k chain + 20k lookups: ${ms.toFixed(0)} ms`);
    expect(result(wb, 'A100000')).toBe(100_000);
    expect(result(wb, 'C1')).toBe('k81');
    expect(ms).toBeLessThan(20000);
  });
});
