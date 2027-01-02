import { describe, expect, it } from 'vitest';
import { compileCf, evaluateCf } from './conditional-format.js';
import { evaluateFormula } from './formula-fixture.js';
import type { Cell, CellValue, CfRule, DefinedName, Dxf, Worksheet } from './types.js';

// #1547: the reference forms, coercions and functions that a conditional-formatting
// formula may use beyond the common ones. The expected results are those of
// ECMA-376 Part 1 §18.17, [MS-OI29500] 2.1.859 ff. and Microsoft's function pages.

type Raw = number | string | boolean | null | { error: string };
const value = (v: Raw): CellValue => (v === null ? { type: 'empty' }
  : typeof v === 'number' ? { type: 'number', number: v } : typeof v === 'string' ? { type: 'text', text: v }
  : typeof v === 'boolean' ? { type: 'bool', bool: v } : { type: 'error', error: v.error });
const cellsOf = (rows: Raw[][]): Cell[] => rows.flatMap((values, r) => values.map((v, c) => (
  { row: r + 1, col: c + 1, value: value(v), styleIndex: 0 })));

const ROWS: Raw[][] = [[1, 'x', true, 10], [2, 'y', null, 20], [2, 'x', false, 30], [null, 'z', 't', 40]];
const LISTS = { name: 'My lists', ranges: [{ top: 1, left: 1, bottom: 1_048_576, right: 1 }], cells: cellsOf([['x'], ['q'], [7]]) };
const TABLE = {
  name: 'Sales', range: { top: 1, left: 1, bottom: 4, right: 2 }, headerRowCount: 1, totalsRowCount: 1, columns: [{ name: 'Qty' }, { name: "It's [A]" }],
};
const NAMES = {
  Union: 'Data!$A$1:$A$2,Data!$D$1:$D$2', Inter: 'Data!$A$1:$D$2 Data!$B$2:$D$4', Const: '{1,2;3,"a"}',
  Qty: 'Sales[Qty]', Both: 'Sales[#All]', Body: 'Sales[]', Text: "Sales[It''s '[A']]", Total: 'Sales[[#Totals],[Qty]]', Own: 'Sales[@Qty]',
  List: "'My lists'!$A$1:$A$3", Dynamic: "OFFSET('My lists'!$A$1,0,0,COUNTA('My lists'!$A:$A),1)", Growing: 'Data!$A$1:INDEX(Data!$A:$A,3)',
};

function context(row = 2, col = 1) {
  return {
    row, col, anchorRow: row, anchorCol: col, sheetName: 'Data', sheets: [LISTS], tables: [TABLE] as never, hiddenRows: [2, 4],
    filters: [{ top: 1, left: 1, bottom: 3, right: 4 }],
    cellIndex: new Map(cellsOf(ROWS).map((cell) => [`${cell.row}:${cell.col}`, cell])),
    definedNames: new Map<string, DefinedName>(Object.entries(NAMES).map(([name, formula]) => [name, { name, formula }])),
  };
}
function result(formula: string, ctx = context()): unknown {
  const r = evaluateFormula.withErrorCode(formula, ctx);
  return r.kind === 'value' ? r.value : r.kind === 'error' ? r.code : r.kind;
}
const cases = (all: [string, unknown][]) => it.each(all)('%s', (formula, expected) => {
  const actual = result(formula);
  if (typeof expected === 'number' && typeof actual === 'number') expect(actual).toBeCloseTo(expected, 12);
  else expect(actual).toEqual(expected);
});

describe('reference forms', () => {
  cases([
    // [MS-XLSX] 2.2.2.2 keeps structured references out of a rule, 2.2.2.5 allows them in a name.
    ['SUM(Union)', 'unsupported'], ['SUM(Inter)', 'unsupported'], ['SUM(Const)', 'unsupported'],     ['SUM((A1:A2,D1:D2))', 'invalid'], ['SUM({1,2})', 'unsupported'], ['SUM(Sales[Qty])', 'unsupported'], ['SUM(A1:INDEX(A:A,3))', 5],
    ['SUM(Qty)', 4], ['ROWS(Both)', 4], ['COLUMNS(Both)', 2], ['COUNTBLANK(Total)', 'unsupported'], ['COUNTA(Text)', 2], ['ROWS(Body)', 2], ['SUM(Own)', 'unsupported'],
    ['SUM(Growing)', 5], ['COUNTIF(Growing,A2)', 2],
    // Another sheet, in a rule or a name.
    ["'My lists'!$A2", 'q'], ["SUM('my lists'!A1:A9)", 7], ["SUM('My lists'!A1:'My lists'!A3)", 7], ['COUNTIF(List,B1)', 1], ['COUNTIF(List,B2)', 0],
    ["MATCH(7,'My lists'!$A:$A,0)", 3], ["VLOOKUP(\"q\",'My lists'!$A$1:$A$3,1,FALSE)", 'q'], ['COUNTIF(Dynamic,"q")', 1], ['ROWS(Dynamic)', 3],
    ["ISBLANK('My lists'!A9)", true], ["ISBLANK('My lists'!B1)", 'unsupported'], ['COUNTIF(Nowhere!A1:A3,1)', 'unsupported'], ["'My lists'!Qty", 'unsupported'], ["SUM(A1:'My lists'!A3)", 'unsupported'],
    ['OFFSET(A1,1,3)', 20], ['SUM(OFFSET(A2,0,0,-2,1))', 3], ['SUM(OFFSET(A1,0,0,3))', 5], ['OFFSET(A1,-1,0)', '#REF!'], ['SUM(OFFSET(A1,0,0,0))', '#REF!'],
    ['SUM(OFFSET($A$1,0,0,ROW(),1))', 3],
    ['INDIRECT("A"&ROW())', 2], ['SUM(INDIRECT("A1:A3"))', 5], ['INDIRECT("R2C4",FALSE)', 20], ['INDIRECT("R[1]C[3]",FALSE)', 30], ['COUNTIF(INDIRECT("List"),"q")', 1],
    ["SUM(INDIRECT(\"'My lists'!A\"&ROW()+1))", 7], ['SUM(INDIRECT("Sales[Qty]"))', 4], ['INDIRECT("1+A1")', '#REF!'], ['INDIRECT("unknown")', 'unsupported'], ['INDIRECT("RC4",FALSE)', 20], ['INDIRECT("R2",FALSE)', 'unsupported'],
      ]);

  it('reads what INDIRECT and OFFSET name at each cell', () => {
    for (const [row, qty] of [[1, 1], [2, 2], [3, 2]] as const) {
      expect(result('INDIRECT("A"&ROW())', context(row))).toBe(qty);
      expect(result('OFFSET($A$1,ROW()-1,0)', context(row))).toBe(qty);
    }
  });
});

describe('operators and coercion', () => {
  cases([
    // Comparisons run left to right: TRUE is more than any number.
    ['1<2<3', false], ['3>2=TRUE', true], ['"3"+1', 4], ['"5%"*1', 0.05], ['"1,234"+0', 1234], ['"12x"+0', '#VALUE!'], ['TRUE+1', 2],
    ['A4+1', 1], ['A4=""', true], ['A4=0', true], ['""=0', false],
  ]);
});

describe('functions', () => {
  cases([
    // Logical and information.
    ['XOR(TRUE,TRUE,TRUE)', true], ['XOR(A1>0,A2>0)', false], ['_xlfn.SWITCH(2,1,"a",2,"b","c")', 'b'], ['_xlfn.SWITCH(9,1,"a","c")', 'c'], ['_xlfn.SWITCH(9,1,"a")', '#N/A'],
    ['TYPE(A1)', 1], ['TYPE(B1)', 2], ['TYPE(C1)', 4], ['TYPE(NA())', 16], ['ISFORMULA(A1)', false],
    // Rounding and arithmetic.
    ['MROUND(7,3)', 6], ['MROUND(-7,-3)', -6], ['MROUND(7,-3)', '#NUM!'], ['CEILING(7,-3)', '#NUM!'], ['CEILING(-7,3)', -6],
    ['_xlfn.CEILING.MATH(-7,3)', -6], ['_xlfn.CEILING.MATH(-7,3,1)', -9], ['_xlfn.FLOOR.MATH(-7,3)', -9], ['_xlfn.FLOOR.MATH(-7,3,1)', -6],     ['QUOTIENT(-7,2)', -3], ['QUOTIENT(1,0)', '#DIV/0!'],
    ['PRODUCT(A1:A4)', 4],     // Text.
    ['SUBSTITUTE("aaa","a","b")', 'bbb'], ['SUBSTITUTE("aaa","a","b",2)', 'aba'], ['SUBSTITUTE("aaa","a","b",0)', '#VALUE!'],         ['PROPER("ab cd\'e")', "Ab Cd'E"], ['CHAR(65)', 'A'], ['CHAR(0)', '#VALUE!'],
    ['TEXT(1234.5,"#,##0.00")', '1,234.50'], ['TEXT(39591,"yyyy-mm")', '2008-05'], ['TEXT(39591,"ddd")', 'Fri'], ['TEXT(39591,"aaa")', '金'], ['TEXT("x","0")', 'x'], ['TEXT(0.256,"0%")', '26%'],
    ['ADDRESS(3,2)', '$B$3'], ['ADDRESS(0,1)', '#VALUE!'], ['ADDRESS(12,28)', '$AB$12'],
    // Dates and times; 39591 is Friday, 2008-05-23.
    ['HOUR(0.5)', 12], ['MINUTE(39591.53125)', 45], ['SECOND(0.0001)', 9], ['TIME(25,30,0)', 1.5 / 24], ['TIME(0,-1,0)', '#NUM!'],
    ['DATEVALUE("2008-05-23")', 39591], ['DATEVALUE("2008-05-23 10:00")', 39591], ['DATEVALUE("10:30")', 0], ['DATEVALUE("none")', '#VALUE!'], ['DATEVALUE("23/5/2008")', 'unsupported'],
    ['TIMEVALUE("2008-05-23 12:00")', 0.5], ['_xlfn.DAYS(39591,39448)', 143],
    ['DATEDIF(39448,39591,"d")', 143], ['DATEDIF(39448,39591,"M")', 4], ['DATEDIF(39448,39591,"Y")', 0], ['DATEDIF(39479,39838,"YM")', 11], ['DATEDIF(39448,39447,"D")', '#NUM!'], ['DATEDIF(39448,39591,"MD")', 'unsupported'],
                // Lookup.
    ['_xlfn.XLOOKUP("y",B1:B4,A1:A4)', 2], ['_xlfn.XLOOKUP("no",B1:B4,A1:A4,"-")', '-'], ['_xlfn.XLOOKUP("no",B1:B4,A1:A4)', '#N/A'],     ['_xlfn.XLOOKUP("?",B1:B4,D1:D4)', '#N/A'], ['_xlfn.XLOOKUP("?",B1:B4,D1:D4,,2)', 10], ['_xlfn.XMATCH("x",B1:B4,0,2)', 'unsupported'], ['_xlfn.XMATCH(25,D1:D4,1)', 'unsupported'], ['_xlfn.XMATCH(30,D1:D4)', 3],
                    // Row 2 is filtered out, row 4 hidden by hand.
    ['SUBTOTAL(9,D1:D4)', 80], ['SUBTOTAL(109,D1:D4)', 40], ['SUBTOTAL(3,B1:B4)', 3], ['SUBTOTAL(103,B1:B4)', 2], ['SUBTOTAL(12,D1:D4)', '#VALUE!'], ['SUBTOTAL(9,List)', 'unsupported'],
    // Logicals and texts of numbers count as arguments, and not in cells.
    ['SUM(A1>0,A2>0)', 2], ['SUM(A1:A4,"3")', 8], ['SUM(C1)', 0], ['SUM(IF(TRUE,C1))', 0], ['SUM(IF(TRUE,B1))', 0], ['SUM(IF(TRUE,B1,0),1)', 1], ['AVERAGE(IF(TRUE,A4,0),2)', 2], ['SUM(CHOOSE(1,B1,0),1)', 1], ['SUM(SWITCH(1,1,B1),1)', 1], ['SUM(IF(TRUE,C1,C2))', 0], ['SUM(IF(TRUE,"3",C2),1)', 'unsupported'], ['SUM(IF(TRUE,"3","4"),1)', 4],
    ['SUM(XLOOKUP(2,A1:A3,B1:B3),1)', 1], ['SUM(IFS(TRUE,B1),1)', 1], ['SUM(IFERROR(A4,0),1)', 1], ['SUM(XLOOKUP(2,A1:A3,B1:B3,0),1)', 1], ['SUM(IFERROR(B1,""),1)', '#VALUE!'], ['SUM(IFERROR(A1,0),1)', 2], ['SUM(IFERROR(VLOOKUP(20,D1:E4,2,0),0),1)', 1], ['IFERROR(VLOOKUP(20,D1:E4,2,0),0)+1', 1], ['IFERROR(A4,0)=""', true], ['SUM(IF(TRUE,B1,A1*2),1)', 1], ['SUM("x")', '#VALUE!'], ['MAX(TRUE,0)', 1], ['AVERAGE(TRUE,3)', 2], ['COUNT(TRUE,"3","x",A1:C1)', 3],
    ['PRODUCT(A1>0,A2>0)', 1], ['PRODUCT("3",2)', 6], ['TYPE(A1:A2)', 64], ['TYPE(A1)', 1],     ['CEILING.MATH(-5.5,,1)', -6], ['CEILING.MATH(-5.5,1,1)', -6],
    ['TEXT("2024-01-05","yyyy")', '2024'], ['TEXT("$5","0.00")', 'unsupported'], ['TEXT("Jan 5","d")', 'unsupported'], ['TEXT("A12","@")', 'A12'], ['TEXT(-5,"yyyy")', '#VALUE!'],
    ['ADDRESS(C2,2)', '#VALUE!'], ['ADDRESS(1,C2)', '#VALUE!'],     ['HOUR("10:30")', 10], ['MINUTE("10:30")', 30], ['HOUR("noon")', '#VALUE!'],     ["COUNTIFS($A:$A,1,'My lists'!$A:$A,\"x\")", 1], ["COUNTIFS($A$1:$A$3,2,'My lists'!$A$1:$A$3,\"q\")", 1],
          ]);

  // Whole columns keep the rows down to the last value of their own sheet.
  describe('whole columns of sheets with data of different lengths', () => {
    const sheets = (data: Raw[][], more: Raw[][] = []) => {
      const cells = [...cellsOf(data), ...cellsOf(more).map((cell) => ({ ...cell, col: cell.col + 3 }))];
      const ranges = [{ top: 1, left: 1, bottom: 1_048_576, right: 6 }];
      return { ...context(), sheetName: 'Main', cellIndex: new Map(cellsOf([[1, 10], [2, 20], [3, 30]]).map((cell) => [`${cell.row}:${cell.col}`, cell])), sheets: [{ name: 'Data', ranges, cells }] };
    };
    const SHORT: Raw[][] = [[1, 100]];
    const LONG: Raw[][] = [[1, 100], [1, 200], [null, 300], [4, 400], [1, 500]];
    it.each<[string, unknown, unknown]>([
      ['COUNTIFS($A:$A,1,Data!$A:$A,1)', 1, 1], ['COUNTIFS(Data!$A:$A,1,$A:$A,"<>2")', 1, 2],
      ['COUNTIFS($A:$A,"",Data!$A:$A,"")', 1_048_573, 1_048_571],
      ['SUMIF($A:$A,">1",Data!$B:$B)', 0, 500], ['SUMIF(Data!$A:$A,1,$B:$B)', 10, 30], ['SUMIF(Data!$A:$A,1,$B$1)', 10, 30],
      ['AVERAGEIF($A:$A,"<3",Data!$B:$B)', 100, 150], ['AVERAGEIF(Data!$A:$A,1,$B:$B)', 10, 15],
      ['SUMIFS(Data!$B:$B,$A:$A,"<3")', 100, 300], ['SUMIFS($B:$B,Data!$A:$A,1,$A:$A,">1")', 0, 20], ['AVERAGEIFS($B:$B,Data!$A:$A,1)', 10, 15],
      ['MAXIFS(Data!$B:$B,$A:$A,">0")', 100, 300], ['SUMIF(INDEX(Data!$A:$B,0,1),1,INDEX($A:$B,0,2))', 10, 30],
      ['SUMIF(INDIRECT("Data!A:A"),1,INDIRECT("B1"))', 10, 30], ['SUMIF($A:$A*1,1,Data!$B:$B)', 100, 100],
    ])('%s', (formula, short, long) => {
      expect([result(formula, sheets(SHORT)), result(formula, sheets(LONG))]).toEqual([short, long]);
      // Nor does it matter what else is loaded of the other sheet.
      const more = Array.from({ length: 9 }, () => [7]);
      expect([result(formula, sheets(SHORT, more)), result(formula, sheets(LONG, more))]).toEqual([short, long]);
    });
  });

  it('leaves the cells that are subtotals themselves out of SUBTOTAL', () => {
    const ctx = { ...context(), hiddenRows: [] };
    const total = { ...ctx.cellIndex.get('4:4')!, formula: 'SUBTOTAL(9,D1:D3)' };
    ctx.cellIndex.set('4:4', total);
    expect(result('SUBTOTAL(9,D1:D4)', ctx)).toBe(60);
    expect(result('ISFORMULA(D4)', ctx)).toBe(true);
  });
});

describe('rules of a worksheet', () => {
  const RED = { font: null, fill: { patternType: 'solid', fgColor: '#FF0000', bgColor: null }, border: null } as unknown as Dxf;
  const fills = (rule: Partial<CfRule> & { dxf?: Dxf }, more = {}) => {
    const worksheet = {
      name: 'Data', rows: ROWS.map((_, i) => ({ index: i + 1, height: null, hidden: i === 1, cells: cellsOf(ROWS).filter((cell) => cell.row === i + 1) })),
      colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15, mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
      conditionalFormats: [{ sqref: [{ top: 1, left: 1, bottom: 4, right: 1 }], rules: [{ dxfId: null, priority: 1, stopIfTrue: false, ...rule } as CfRule] }],
      ...more,
    } as unknown as Worksheet;
    const cf = compileCf(worksheet, undefined, []);
    return [1, 2, 3, 4].filter((row) => evaluateCf(cf.cellIndex.get(`${row}:1`), row, 1, cf, []).fill?.fgColor === '#FF0000');
  };

  it('applies the own format of an x14 rule that refers to another sheet', () => {
    const sources = { formulaSheets: [{ name: LISTS.name, ranges: LISTS.ranges, source: { cells: LISTS.cells, grids: new Map(), textBytes: 0 } }] };
    expect(fills({ type: 'expression', formula: "COUNTIF('My lists'!$A$1:$A$3,B1)>0", dxf: RED }, sources)).toEqual([1, 3]);
    expect(fills({ type: 'cellIs', operator: 'lessThan', formulas: ["'My lists'!$A$3-5"], dxf: RED }, sources)).toEqual([1, 4]);
    // Its cells were not read.
    expect(fills({ type: 'expression', formula: "COUNTIF('My lists'!$A$1:$A$3,B1)=0", dxf: RED })).toEqual([]);
  });

  it('knows the tables, the hidden rows and the filters of the worksheet', () => {
    const names = { definedNames: [{ name: 'Qty', formula: 'Sales[Qty]' }], tables: [TABLE] };
    expect(fills({ type: 'expression', formula: 'AND(A1=MAX(Qty),ROW()>1)', dxf: RED }, names)).toEqual([2, 3]);
    const subtotal = { type: 'expression', formula: 'SUBTOTAL(9,$D$1:$D$4)=80', dxf: RED } as const;
    // Nothing says what hid the row.
    expect(fills(subtotal)).toEqual([]);
    expect(fills({ ...subtotal, formula: 'SUBTOTAL(109,$D$1:$D$4)=80' })).toEqual([1, 2, 3, 4]);
    expect(fills({ ...subtotal, formula: 'SUBTOTAL(9,$D$1:$D$4)=100' }, { activeFilters: [] })).toEqual([1, 2, 3, 4]);
    expect(fills(subtotal, { activeFilters: [{ top: 1, left: 1, bottom: 4, right: 4 }] })).toEqual([1, 2, 3, 4]);
  });
});

// Each measured in Excel for Windows (Japanese) as the formula of a rule and in a cell.
describe('results measured in Excel', () => {
  const at = (x: Raw) => {
    const ctx = context();
    ctx.cellIndex.set('1:1', { row: 1, col: 1, value: value(x), styleIndex: 0 });
    return ctx;
  };
  it.each<[Raw, string, unknown]>([
    // The days before March 1900.
    [null, 'TEXT(A1,"mmm")', 'Jan'], [null, 'TEXT(A1,"ddd")', 'Sat'], [null, 'TEXT(A1,"yyyy-mm-dd")', '1900-01-00'],
    [60, 'TEXT(A1,"yyyy-mm-dd")', '1900-02-29'], [1, 'TEXT(A1,"ddd")', 'Sun'], [null, 'DATEDIF(A1,TODAY(),"Y")>65', true],
    [45296, 'TEXT(A1,"aaa")', '金'], [45296, 'TEXT(A1,"ggge")', '令和6'], [45296, 'TEXT(A1,"ddd")', 'Fri'],
    // 15 significant digits.
    [1, '0.1+0.2=0.3', true], [1, '(0.1+0.2)-0.3=0', false],
    ...[0.15, 0.35, 1.15, 2.4, 0.3, 0.7, 9.95].map((x): [Raw, string, unknown] => [x, 'MROUND(A1,0.05)<>A1', false]),
    ...['FLOOR.MATH', 'FLOOR', 'CEILING', 'CEILING.MATH'].map((f): [Raw, string, unknown] => [0.3, `${f}(A1,0.1)=A1`, true]),
    [0.15, 'FLOOR.MATH(A1,0.1)=A1', false], [1.15, 'FLOOR.MATH(A1,0.1)=A1', false],
    ...([[6.05, 6], [7.05, 7.1], [1.05, 1.1], [2.25, 2.3], [0.25, 0.3], [0.35, 0.4], [8.15, 8.2]] as const)
      .map(([x, y]): [Raw, string, unknown] => [x, `MROUND(A1,0.1)=${y}`, true]),
    ...([['0.3/0.1', 3, 3, 3], ['1.15*100', 115, 115, 115], ['0.29*100', 29, 29, 29], ['0.7*10', 7, 7, 7], ['1.2-0.2', 1, 1, 1], ['1.1*3', 3, 4, 3]] as const)
      .flatMap(([x, down, up, near]) => [`TRUNC(${x})=${down}`, `ROUNDDOWN(${x},0)=${down}`, `INT(${x})=${down}`, `ROUNDUP(${x},0)=${up}`, `ROUND(${x},0)=${near}`])
      .concat('TRUNC(0.3,1)=0.3', 'ROUNDDOWN(0.3-0.1,1)=0.2', 'ROUNDUP(1.1,1)=1.1', 'ROUNDUP(0.1+0.2,1)=0.3', 'ISERROR(CEILING(2.5,-1))')
      .map((formula): [Raw, string, unknown] => [1, formula, true]),
    [1, 'INT(0.3/0.1)=3', true], [1, 'QUOTIENT(0.3,0.1)=2', true], [1, 'MOD(0.3,0.1)=0', false],
    // What counts in a sum.
    [1, 'SUM(A1>0,A1>0)>1', true], ['5', 'SUM(IFERROR(A1,0))', 5], ['a', 'SUM(IFERROR(A1,0))', '#VALUE!'], ['5', 'SUM(IFS(TRUE,A1))', 0],
    // Texts of constants.
    [1, '"2024-01-05"+0', 45296], [1, 'ISERROR("2024-01-05"+0)', false], [1, '"5%"+0', 0.05], [1, '"1,234"+0', 1234],
    [1, 'SWITCH("x","X",1)', 1], [null, 'SWITCH(A1,0,1,2)', 1], [null, 'SWITCH(A1,"",1,2)', 2], [null, 'TYPE(A1)', 1],
    [1, 'CEILING.MATH(2.5,)', 3], [1, 'PERCENTILE(E1:E4,0.5)', '#NUM!'],
  ])('%j: %s', (x, formula, expected) => expect(result(formula, at(x))).toEqual(expected));

  it.each(['TEXT(1,"General")', 'TEXT(1,"Short Date")', 'TEXT(1,"TT.MM.JJJJ")', 'ISERROR("5/1/2024"+0)', 'ISERROR("$5"+0)', 'ISERROR("Jan 5"+0)', 'ISERROR("5 PM"+0)', 'DATEDIF(45322,45352,"MD")'])(
    'leaves %s to Excel', (formula) => expect(result(formula)).toBe('unsupported'));

  it('compares a column by 15 digits as it does one cell', () => {
    for (const [x, y] of [[0.1 + 0.2, 0.3], [0.3, 0.1 + 0.2], [0.1 + 0.2, 0.1 + 0.2], [0.3, 0.3]]) {
      expect(result(`SUMPRODUCT(--(A1:A4=${y}))`, at(x!))).toBe(1);
    }
  });

  const painted = (formula: string) => {
    const ctx = context(1);
    for (let r = 1; r <= 6; r++) {
      ctx.cellIndex.set(`${r}:2`, { row: r, col: 2, value: value(r % 2 ? 'x' : 'y'), styleIndex: 0 });
      ctx.cellIndex.set(`${r}:3`, { row: r, col: 3, value: value(r * 10 - 5), styleIndex: 0 });
    }
    return [1, 2, 3, 4, 5, 6].filter((row) => result(formula, { ...ctx, row, anchorRow: row }) === true);
  };
  it.each<[string, number[]]>([
    ...['INDIRECT("B"&ROW())="x"', 'OFFSET($B$1,ROW()-1,0)="x"', 'INDIRECT("R"&ROW()&"C2",FALSE)="x"', 'INDIRECT("RC2",FALSE)="x"', 'INDIRECT(ADDRESS(ROW(),2))="x"',
      'INDEX($B$1:$B$6,ROW())="x"', 'AND(INDEX($B$1:$B$6,ROW())="x",TRUE)', 'AND(MOD(ROW(),2)=1,TRUE)'].map((f): [string, number[]] => [f, [1, 3, 5]]),
    ['SUM(OFFSET($C$1,0,0,ROW(),1))>=30', [3, 4, 5, 6]], ['SUM(INDIRECT("C1:C"&ROW()))>=30', [3, 4, 5, 6]], ['COUNTIF(INDIRECT("B1:B"&ROW()),"x")=2', [3, 4]],
    // An array of references: AND, OR and IF do not read it.
    ...['AND(INDIRECT("B"&ROW())="x",TRUE)', 'OR(INDIRECT("B"&ROW())="x",FALSE)', 'IF(INDIRECT("B"&ROW())="x",TRUE,FALSE)', 'AND(OFFSET($B$1,ROW()-1,0)="x",TRUE)'].map((f): [string, number[]] => [f, []]),
  ])('%s', (formula, rows) => expect(painted(formula)).toEqual(rows));

  it('does not guess at other functions of such an array', () => {
    for (const f of ['ISERROR(INDIRECT("B"&ROW()))', 'NOT(AND(INDIRECT("B"&ROW())="x",TRUE))', 'SUM(INDIRECT("C"&ROW())*1)', 'COUNTIF($B$1:$B$6,INDIRECT("B"&ROW()))', 'LEN(OFFSET($B$1,COLUMN(),0))']) expect(result(f)).toBe('unsupported');
  });
});

describe('texts and formats from cells', () => {
  const at = (x: Raw) => {
    const ctx = context();
    ctx.cellIndex.set('1:1', { row: 1, col: 1, value: value(x), styleIndex: 0 });
    return ctx;
  };
  it.each(['12 pcs', 'M12', 'Marketing 2024', '3 apples', '100 Main St.', 'S100', 'T1', 'A1', 'P5', 'Decision 4', 'Maybe 3', 'Mark 1', '03-1234-5678', '100-200', '192.168.1.1', '090 1234 5678', 'Jan', '-'])(
    '%s is no number in any locale', (x) => expect(result('ISERROR(A1+0)', at(x))).toBe(true));
  it.each(['5/1', '1.2.2024', 'Jan 5', '5 January 2024', '5 PM', '5p', '$5', '(5)', '5 €', '1 1/2', 'R6.1.5', '令和6年1月5日', '令和元年5月1日', '１月５日', '12:30:15.5', '1-2'])(
    '%s may be one', (x) => expect(result('ISERROR(A1+0)', at(x))).toBe('unsupported'));

  it.each<[number, string, unknown]>([
    [5, '0" days"', '5 days'], [5, String.raw`0\y`, '5y'], [5, '[Yellow]0', '5'], [5, '0;-0', '5'], [0, 'm"月"', '1月'], [1.5, '[h]:mm', '36:00'], [2, '[m]', '2880'], [2, '[mm]:ss', '2880:00'], [5.75, 'd [h]:mm', 'unsupported'], [45296.52, 'h"時"mm"分"', '12時28分'], [45296.52, 'mm"m"ss', '28m48'], [45296.52, 'hh mmm', '12 Jan'], [5.52, 'd h"時"mm"分"', '5 12時28分'],
    [45296.52, 'h:mm:ss', '12:28:48'], [45296.52, 'mm:ss', '28:48'], [45296.52, String.raw`h\:mm\:ss`, '12:28:48'], [40, 'ddd, d', 'Thu, 9'], [45296.52, 'h:mm m/d', '12:28 1/5'], [45296.52, 'd mmm, hh:mm', '5 Jan, 12:28'], [45296.52, String.raw`h\:mm`, '12:28'], [45296, 'yyyy"年"m"月"d"日"', '2024年1月5日'], [45296.5, 'yyyy-mm-dd hh:mm:ss', '2024-01-05 12:00:00'], [5, '[>=3]d', 'unsupported'], [1.5, 'h:mm', '12:00'],
    [40, 'mmm d', 'Feb 9'], [40, 'h:mm m', '0:00 2'], [5, '0;yyyy', 'unsupported'], [70, '0;yyyy', '70'], [5, '[DBNum1]0', 'unsupported'], [1e10, 'yyyy', '#VALUE!'], [1e10, '#', '10000000000'],
  ])('TEXT(%d, %s)', (x, format, expected) => expect(result(`TEXT(A1,"${format.replaceAll('"', '""')}")`, at(x))).toBe(expected));

  it('passes a text through', () => expect(result('TEXT("#","0")')).toBe('#'));

  it('tests long texts in linear time', () => {
    const start = performance.now();
    for (const x of ['y', 'aaa', '\\1', ' ', '1 ', 'm', '%  ']) for (const before of ['', '1']) {
      const ctx = at(before + x.repeat(32_000 / x.length) + 'x');
      result('ISERROR(A1+0)', ctx);
      result('TEXT(5,A1)', ctx);
      result(`TEXT(5,"${x.repeat(240 / x.length)}z")`, ctx);
    }
    expect(performance.now() - start).toBeLessThan(2000);
  });

  it('finds whole numbers of more than 15 digits in a column', () => {
    for (const x of [1234567890123456, 2 ** 53]) expect(result('SUMPRODUCT(--(A1:A4=A1))', at(x))).toBe(1);
  });

  it('does not read a long name for each text of INDIRECT', () => {
    const ctx = context();
    ctx.definedNames.set('Big', { name: 'Big', formula: '+1'.repeat(200) } as never);
    expect(result('INDIRECT("Big"&IF(ROW()>0,"",""))=1', ctx)).toBe('unsupported');
  });
});

it('applies a rule with a growing reference to all its cells or to none', () => {
  const painted = (bottom: number, formula: string, rows = 2000, step = 1) => {
    const cells = cellsOf(Array.from({ length: rows }, () => [1]));
    const cf = compileCf({
      name: 'Data', rows: cells.map((cell) => ({ index: cell.row, height: null, cells: [cell] })),
      conditionalFormats: [{ sqref: [{ top: 1, left: 1, bottom, right: 1 }], rules: [{ type: 'expression', formula, dxfId: null, priority: 1, stopIfTrue: false, dxf: { fill: { patternType: 'solid', fgColor: '#FF0000', bgColor: null } } }] }],
    } as unknown as Worksheet, undefined, []);
    return cells.filter((cell, i) => i % step === 0 && evaluateCf(cell, cell.row, 1, cf, []).fill).map((cell) => cell.row);
  };
  for (const formula of ['SUM(OFFSET($A$1,0,0,ROW(),1))>=1000', 'SUM(INDIRECT("A1:A"&ROW()))>=1000']) {
    expect(painted(2000, formula)).toEqual(Array.from({ length: 1001 }, (_, i) => i + 1000));
    expect(painted(1_048_576, formula)).toHaveLength(1001);
  }
  expect(painted(1_048_576, 'INDIRECT("A"&ROW())=1')).toHaveLength(2000);
  for (const formula of ['SUM(OFFSET($A$1,0,0,ROW(),1))>5', 'SUM($A$1:INDEX($A:$A,ROW()))>5', 'SUM(INDIRECT("A1:A"&ROW()))>5', 'COUNTIF(OFFSET($A$1,0,0,ROW(),1),1)>5']) {
    expect(painted(10_000, formula, 10_000, 1000)).toEqual([1001, 2001, 3001, 4001, 5001, 6001, 7001, 8001, 9001]);
  }
  for (const area of ['OFFSET($A$1,0,0,ROW(),1)', 'INDIRECT("A1:A"&ROW())', '$A$1:INDEX($A:$A,ROW())']) {
    expect(painted(200, `COUNTIF(${area},$A1)>=1`, 100)).toHaveLength(100);
  }
  for (const formula of ['COUNTIF($A$1:INDEX($A:$A,ROW()),">0")>0', 'COUNTIF(INDIRECT("A1:A"&ROW()),"<>3")>0', 'MEDIAN(OFFSET($A3,0,0,-3,1))=1',
    'LARGE(OFFSET($A1,0,0,$A$1,1),1)=1', 'MEDIAN($A1:OFFSET($A1,2,0))=1', 'MATCH(1,INDIRECT("$A:$A"),0)=1']) {
    expect(painted(40, formula, 40).length).toBeGreaterThanOrEqual(38);
  }
  // A blank height is 0, and no such area is left.
  expect(painted(40, 'SUM(OFFSET($A1,0,0,$H$9,1))>0', 40)).toEqual([]);
  expect(painted(40, 'ISERROR(OFFSET($A1,1,0,$H$9,1))', 40)).toHaveLength(40);
  // Here only the place changes, or a number is an error in all cells.
  for (const formula of ['OFFSET(INDIRECT("A"&$A1),0,0)=1', 'OFFSET(INDEX($A:$A,MATCH($A1,$A:$A,0)),0,0)=1', 'OFFSET(OFFSET($A$1,$A1,0),1,0)=1', 'ISERROR(SUM(OFFSET($A1,0,0,"abc"&$A$1,1)))']) {
    expect(painted(40, formula, 40)).toHaveLength(40);
  }
  // Only functions that take an area of any size get one: here it is refused, also
  // in the cells where it is small.
  for (const formula of ['SUMPRODUCT(--(OFFSET($A$1,0,0,$A1,300)=1))>0', 'ISEVEN(OFFSET($A$1,0,0,$A1,1))=FALSE', 'MATCH(1,$A$1:INDEX($A:$A,ROW()),0)=1']) {
    expect(painted(2000, formula)).toEqual([]);
  }
  expect(painted(2000, 'SUM(OFFSET($A$1,0,0,ROW(),6))>0')).toHaveLength(2000);
});

it('leaves out only the cells whose text a count of a whole sheet cannot look up', () => {
  const cells = cellsOf(Array.from({ length: 100 }, (_, i) => [i < 70 ? `Why ${i}?` : 1]));
  for (const formula of ['COUNTIF($1:$1048576,A1)>1', 'COUNTIFS($A:$XFD,A1)>1', 'SUMIF($A$1:$XFD$100,A1)>1', 'COUNTIF($A:$XFD,A1&"")>1', 'COUNTIF($A:$XFD,IF(A1="","-",A1))>1', 'SUMIF($A:$XFD,A1&"")>1', 'COUNTIF(A:XFD,A1)>1']) {
    const cf = compileCf({
      name: 'Data', rows: cells.map((cell) => ({ index: cell.row, height: null, cells: [cell] })),
      conditionalFormats: [{ sqref: [{ top: 1, left: 1, bottom: 100, right: 1 }], rules: [{ type: 'expression', formula, dxfId: null, priority: 1, stopIfTrue: false, dxf: { fill: { patternType: 'solid', fgColor: '#FF0000', bgColor: null } } }] }],
    } as unknown as Worksheet, undefined, []);
    expect(cells.filter((cell) => evaluateCf(cell, cell.row, 1, cf, []).fill)).toHaveLength(30);
  }
});
