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
const LISTS = { name: 'My lists', cells: cellsOf([['x'], ['q'], [7]]) };
const TABLE = {
  name: 'Sales', range: { top: 1, left: 1, bottom: 4, right: 2 }, headerRowCount: 1, totalsRowCount: 1, columns: [{ name: 'Qty' }, { name: "It's [A]" }],
};
const NAMES = {
  Union: 'Data!$A$1:$A$2,Data!$D$1:$D$2', Inter: 'Data!$A$1:$D$2 Data!$B$2:$D$4', NoCell: 'Data!$A$1 Data!$B$2', Const: '{1,2;3,"a"}',
  Qty: 'Sales[Qty]', Both: "Sales[[#All],[Qty]:[It''s '[A']]]", Head: 'Sales[#Headers]', Total: 'Sales[[#Totals],[Qty]]', Own: 'Sales[@Qty]',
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
    // [MS-XLSX] 2.2.2.2 keeps these out of a rule, 2.2.2.5 allows them in a name.
    ['SUM(Union)', 33], ['COUNT(Union)', 4], ['SUM(Inter)', 20], ['SUM(NoCell)', '#NULL!'], ['SUM(Const)', 6], ['COUNTA(Const)', 4],
    ['SUM((A1:A2,D1:D2))', 'invalid'], ['SUM({1,2})', 'invalid'], ['SUM(Sales[Qty])', 'unsupported'], ['SUM(A1:INDEX(A:A,3))', 5],
    ['SUM(Qty)', 4], ['ROWS(Both)', 4], ['COLUMNS(Both)', 2], ['COUNTA(Head)', 2], ['COUNTBLANK(Total)', 1], ['SUM(Own)', 'unsupported'],
    ['SUM(Growing)', 5], ['COUNTIF(Growing,A2)', 2],
    // Another sheet, in a rule or a name.
    ["'My lists'!$A2", 'q'], ["SUM('my lists'!A1:A9)", 7], ["SUM('My lists'!A1:'My lists'!A3)", 7], ['COUNTIF(List,B1)', 1], ['COUNTIF(List,B2)', 0],
    ["MATCH(7,'My lists'!$A:$A,0)", 3], ["VLOOKUP(\"q\",'My lists'!$A$1:$B$3,1,FALSE)", 'q'], ['COUNTIF(Dynamic,"q")', 1], ['ROWS(Dynamic)', 3],
    ["ISBLANK('My lists'!B1)", true], ['COUNTIF(Nowhere!A1:A3,1)', 'unsupported'], ["'My lists'!Qty", 'unsupported'], ["SUM(A1:'My lists'!A3)", 'unsupported'],
    ['OFFSET(A1,1,3)', 20], ['SUM(OFFSET(A2,0,0,-2,1))', 3], ['SUM(OFFSET(A1,0,0,3))', 5], ['OFFSET(A1,-1,0)', '#REF!'], ['SUM(OFFSET(A1,0,0,0))', '#REF!'],
    ['SUM(OFFSET($A$1,0,0,ROW(),1))', 3],
    ['INDIRECT("A"&ROW())', 2], ['SUM(INDIRECT("A1:A3"))', 5], ['INDIRECT("R2C4",FALSE)', 20], ['INDIRECT("R[1]C[3]",FALSE)', 30], ['COUNTIF(INDIRECT("List"),"q")', 1],
    ["SUM(INDIRECT(\"'My lists'!A\"&ROW()+1))", 7], ['SUM(INDIRECT("Sales[Qty]"))', 4], ['INDIRECT("1+A1")', '#REF!'], ['INDIRECT("unknown")', 'unsupported'], ['INDIRECT(REPT("A",256))', '#VALUE!'],
    ['ISREF(A1)', true], ['ISREF(1)', false],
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
    ['TYPE(A1)', 1], ['TYPE(B1)', 2], ['TYPE(C1)', 4], ['TYPE(NA())', 16], ['ERROR.TYPE(NA())', 7], ['ERROR.TYPE(1)', '#N/A'], ['ISFORMULA(A1)', false],
    // Rounding and arithmetic.
    ['MROUND(7,3)', 6], ['MROUND(-7,-3)', -6], ['MROUND(7,-3)', '#NUM!'], ['CEILING(7,-3)', '#NUM!'], ['CEILING(-7,3)', -6],
    ['_xlfn.CEILING.MATH(-7,3)', -6], ['_xlfn.CEILING.MATH(-7,3,1)', -9], ['_xlfn.FLOOR.MATH(-7,3)', -9], ['_xlfn.FLOOR.MATH(-7,3,1)', -6], ['ISO.CEILING(4.3)', 5],
    ['ODD(0)', 1], ['ODD(-2)', -3], ['EVEN(-3)', -4], ['EVEN(2)', 2], ['QUOTIENT(-7,2)', -3], ['QUOTIENT(1,0)', '#DIV/0!'],
    ['LOG(8,2)', 3], ['LOG(100)', 2], ['LOG(8,1)', '#DIV/0!'], ['LOG(0)', '#NUM!'], ['PRODUCT(A1:A4)', 4], ['SUMSQ(A1:A4)', 9], ['STANDARDIZE(5,3,2)', 1],
    // Text.
    ['SUBSTITUTE("aaa","a","b")', 'bbb'], ['SUBSTITUTE("aaa","a","b",2)', 'aba'], ['SUBSTITUTE("aaa","a","b",0)', '#VALUE!'], ['REPLACE("abcd",2,2,"-")', 'a-d'], ['REPLACE("a",0,1,"")', '#VALUE!'],
    ['REPT("ab",2)', 'abab'], ['REPT("a",-1)', '#VALUE!'], ['REPT("a",32768)', '#VALUE!'], ['_xlfn.TEXTJOIN(",",TRUE,A1:B4)', '1,x,2,y,2,x,z'], ['_xlfn.TEXTJOIN(",",FALSE,A3:A4)', '2,'],
    ['PROPER("ab cd\'e")', "Ab Cd'E"], ['CLEAN("a"&_xlfn.UNICHAR(133)&CHAR(7)&"b")', 'ab'], ['CODE("A")', 65], ['_xlfn.UNICODE("あ")', 0x3042], ['CHAR(65)', 'A'], ['CHAR(0)', '#VALUE!'],
    ['TEXT(1234.5,"#,##0.00")', '1,234.50'], ['TEXT(39591,"yyyy-mm")', '2008-05'], ['TEXT(39591,"ddd")', 'Fri'], ['TEXT(39591,"aaa")', '金'], ['TEXT("x","0")', 'x'], ['TEXT(0.256,"0%")', '26%'],
    ['ADDRESS(3,2)', '$B$3'], ['ADDRESS(3,2,4,TRUE,"My s")', "'My s'!B3"], ['ADDRESS(0,1)', '#VALUE!'], ['ADDRESS(1,1,5)', '#VALUE!'],
    // Dates and times; 39591 is Friday, 2008-05-23.
    ['HOUR(0.5)', 12], ['MINUTE(39591.53125)', 45], ['SECOND(0.0001)', 9], ['TIME(25,30,0)', 1.5 / 24], ['TIME(0,-1,0)', '#NUM!'],
    ['DATEVALUE("2008-05-23")', 39591], ['DATEVALUE("2008-05-23 10:00")', 39591], ['DATEVALUE("10:30")', 0], ['DATEVALUE("none")', '#VALUE!'], ['DATEVALUE("23/5/2008")', 'unsupported'],
    ['TIMEVALUE("2008-05-23 12:00")', 0.5], ['_xlfn.DAYS(39591,39448)', 143],
    ['DATEDIF(39448,39591,"d")', 143], ['DATEDIF(39448,39591,"M")', 4], ['DATEDIF(39448,39591,"Y")', 0], ['DATEDIF(39479,39838,"YM")', 11], ['DATEDIF(39448,39447,"D")', '#NUM!'], ['DATEDIF(39448,39591,"MD")', 'unsupported'],
    ['YEARFRAC(39448,39591)', 142 / 360], ['YEARFRAC(39448,39591,2)', 143 / 360], ['YEARFRAC(39448,39591,3)', 143 / 365], ['YEARFRAC(39448,39591,5)', '#NUM!'], ['YEARFRAC(39448,39591,1)', 'unsupported'],
    ['NETWORKDAYS.INTL(39591,39593)', 1], ['NETWORKDAYS.INTL(39591,39593,7)', 1], ['NETWORKDAYS.INTL(39591,39593,"0000001")', 2], ['NETWORKDAYS.INTL(39591,39593,"1111111")', 0], ['NETWORKDAYS.INTL(1,2,"0000012")', '#VALUE!'],
    ['WORKDAY.INTL(39591,1)', 39594], ['WORKDAY.INTL(39591,1,11)', 39592], ['WORKDAY.INTL(39591,1,1,39594)', 39595], ['NETWORKDAYS(39591,39593,-1)', 'unsupported'],
    // Lookup.
    ['_xlfn.XLOOKUP("y",B1:B4,A1:A4)', 2], ['_xlfn.XLOOKUP("no",B1:B4,A1:A4,"-")', '-'], ['_xlfn.XLOOKUP("no",B1:B4,A1:A4)', '#N/A'], ['_xlfn.XLOOKUP("x",B1:B4,D1:D4,,0,-1)', 30],
    ['_xlfn.XLOOKUP(25,D1:D4,A1:A4,,-1)', 2], ['_xlfn.XLOOKUP("?",B1:B4,D1:D4)', '#N/A'], ['_xlfn.XLOOKUP("?",B1:B4,D1:D4,,2)', 10], ['_xlfn.XMATCH(25,D1:D4,1)', 3], ['_xlfn.XMATCH("x",B1:B4,0,2)', 'unsupported'],
    // Statistics.
    ['MODE(A1:A4)', 2], ['MODE(D1:D4)', '#N/A'], ['GEOMEAN(A1:A2)', Math.SQRT2], ['GEOMEAN(0,1)', '#NUM!'], ['HARMEAN(1,3)', 1.5], ['HARMEAN(0,1)', '#NUM!'],
    ['AVEDEV(D1:D4)', 10], ['DEVSQ(D1:D4)', 500], ['DEVSQ(B1:B3)', '#NUM!'], ['TRIMMEAN(D1:D4,0.5)', 25], ['TRIMMEAN(D1:D4,1)', '#NUM!'],
    ['AVERAGEA(B1:C4)', 1 / 7], ['MAXA(C1:C4)', 1], ['MINA(A1:B4)', 0],
    ['PERCENTRANK(D1:D4,20)', 0.333], ['PERCENTRANK(D1:D4,25)', 0.5], ['PERCENTRANK(D1:D4,20,1)', 0.3], ['PERCENTRANK(D1:D4,50)', '#N/A'], ['PERCENTRANK(D1:D4,20,309)', '#DIV/0!'], ['PERCENTRANK.EXC(D1:D4,20)', 0.4],
    // Row 2 is filtered out, row 4 hidden by hand.
    ['SUBTOTAL(9,D1:D4)', 80], ['SUBTOTAL(109,D1:D4)', 40], ['SUBTOTAL(3,B1:B4)', 3], ['SUBTOTAL(103,B1:B4)', 2], ['SUBTOTAL(12,D1:D4)', '#VALUE!'], ['SUBTOTAL(9,List)', 'unsupported'],
    // Logicals and texts of numbers count as arguments, and not in cells.
    ['SUM(A1>0,A2>0)', 2], ['SUM(A1:A4,"3")', 8], ['SUM(C1)', 0], ['SUM(IF(TRUE,C1))', 0], ['SUM(IF(TRUE,B1))', 0], ['SUM(IF(TRUE,B1,0),1)', 1], ['AVERAGE(IF(TRUE,A4,0),2)', 2], ['SUM(CHOOSE(1,B1,0),1)', 1], ['SUM(SWITCH(1,1,B1),1)', 1], ['SUM(IF(TRUE,C1,C2))', 0], ['SUM(IF(TRUE,"3",C2),1)', 'unsupported'], ['SUM(IF(TRUE,"3","4"),1)', 4],
    ['SUM(XLOOKUP(2,A1:A3,B1:B3),1)', 1], ['SUM(IFS(TRUE,B1),1)', 1], ['SUM(IFERROR(A4,0),1)', 1], ['SUM(XLOOKUP(2,A1:A3,B1:B3,0),1)', 1], ['SUM(IFERROR(B1,""),1)', 'unsupported'], ['SUM(IFERROR(A1,0),1)', 2], ['SUM(IFERROR(VLOOKUP(20,D1:E4,2,0),0),1)', 1], ['IFERROR(VLOOKUP(20,D1:E4,2,0),0)+1', 1], ['IFERROR(A4,0)=""', true], ['SUM(IF(TRUE,B1,A1*2),1)', 1], ['SUM("x")', '#VALUE!'], ['MAX(TRUE,0)', 1], ['AVERAGE(TRUE,3)', 2], ['COUNT(TRUE,"3","x",A1:C1)', 3],
    ['PRODUCT(A1>0,A2>0)', 1], ['PRODUCT("3",2)', 6], ['SUMSQ(TRUE,2)', 5], ['TYPE(A1:A2)', 64], ['TYPE(A1)', 1], ['ISREF(OFFSET(A1,-1,0))', false],
    ['CEILING.MATH(-5.5,,1)', 'unsupported'], ['CEILING.MATH(-5.5,1,1)', -6],
    ['TEXT("2024-01-05","yyyy")', 'unsupported'], ['TEXT("$5","0.00")', 'unsupported'], ['TEXT("Jan 5","d")', 'unsupported'], ['TEXT("A12","@")', 'A12'], ['TEXT(-5,"yyyy")', '#VALUE!'],
    ['ADDRESS(C2,2)', '#VALUE!'], ['ADDRESS(1,C2)', '#VALUE!'], ['ADDRESS(1,1,1,TRUE,"Sheet1")', 'Sheet1!$A$1'], ['ADDRESS(1,1,1,TRUE,"AB12")', "'AB12'!$A$1"],
    ['HOUR("10:30")', 10], ['MINUTE("10:30")', 30], ['HOUR("noon")', '#VALUE!'], ['YEARFRAC(44985,45016,4)', 'unsupported'], ['UNICHAR(55296)', '#N/A'],
    ["COUNTIFS($A:$A,1,'My lists'!$A:$A,\"x\")", 'unsupported'], ["COUNTIFS($A$1:$A$3,2,'My lists'!$A$1:$A$3,\"q\")", 1],
    // D1:D4 is 10, 20, 30, 40 with rows 2 and 4 hidden.
    ['AGGREGATE(9,4,D1:D4)', 100], ['AGGREGATE(9,5,D1:D4)', 40], ['AGGREGATE(14,5,D1:D4,1)', 30], ['AGGREGATE(15,6,D1:D4/(A1:A4=2),1)', 20],
    ['AGGREGATE(9,6,D1:D4/0)', 'unsupported'], ['AGGREGATE(14,6,D1:D4)', '#VALUE!'], ['AGGREGATE(9,8,D1:D4)', '#VALUE!'], ['AGGREGATE(20,4,D1:D4)', '#VALUE!'],
  ]);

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
    const sources = { formulaSheets: [LISTS] };
    expect(fills({ type: 'expression', formula: "COUNTIF('My lists'!$A$1:$A$3,B1)>0", dxf: RED }, sources)).toEqual([1, 3]);
    expect(fills({ type: 'cellIs', operator: 'lessThan', formulas: ["'My lists'!$A$3-5"], dxf: RED }, sources)).toEqual([1, 4]);
    // Its cells were not sent.
    expect(fills({ type: 'expression', formula: "COUNTIF('My lists'!$A$1:$A$3,B1)=0", dxf: RED })).toEqual([]);
  });

  it('knows the tables, the hidden rows and the filters of the worksheet', () => {
    const names = { definedNames: [{ name: 'Qty', formula: 'Sales[Qty]' }], tables: [TABLE] };
    expect(fills({ type: 'expression', formula: 'AND(A1=MAX(Qty),ROW()>1)', dxf: RED }, names)).toEqual([2, 3]);
    const subtotal = { type: 'expression', formula: 'SUBTOTAL(9,$D$1:$D$4)=80', dxf: RED } as const;
    expect(fills(subtotal)).toEqual([]);
    expect(fills(subtotal, { activeFilters: [{ top: 1, left: 1, bottom: 4, right: 4 }] })).toEqual([1, 2, 3, 4]);
  });
});

it.each([[1, 5, 6], [2, 6, 0], [3, 0, 1], [7, 4, 5], [11, 6], [12, 0], [15, 3], [17, 5]])('takes the days of weekend %i off', (code, ...off) => {
  // 45292 is a Monday.
  for (let d = 0; d < 7; d++) expect(result(`NETWORKDAYS.INTL(${45292 + d},${45292 + d},${code})`)).toBe(off.includes(d) ? 0 : 1);
});

it('decides on a rule with a growing reference for all its cells', () => {
  const cells = cellsOf(Array.from({ length: 2000 }, () => [1]));
  const painted = (bottom: number, formula: string) => {
    const cf = compileCf({
      name: 'Data', rows: cells.map((cell) => ({ index: cell.row, height: null, cells: [cell] })),
      conditionalFormats: [{ sqref: [{ top: 1, left: 1, bottom, right: 1 }], rules: [{ type: 'expression', formula, dxfId: null, priority: 1, stopIfTrue: false, dxf: { fill: { patternType: 'solid', fgColor: '#FF0000', bgColor: null } } }] }],
    } as unknown as Worksheet, undefined, []);
    return cells.filter((cell) => evaluateCf(cell, cell.row, 1, cf, []).fill).map((cell) => cell.row);
  };
  for (const formula of ['SUM(OFFSET($A$1,0,0,ROW(),1))>=1000', 'SUM(INDIRECT("A1:A"&ROW()))>=1000']) {
    expect(painted(2000, formula)).toEqual(Array.from({ length: 1001 }, (_, i) => i + 1000));
    expect(painted(1_048_576, formula)).toHaveLength(1001);
  }
  for (const formula of ['INDIRECT("A"&ROW())=1', 'COUNTA(INDIRECT("A"&ROW()&":F"&ROW()))=1', 'SUM(INDIRECT("A"&ROW()):INDIRECT("C"&ROW()))=1']) expect(painted(1_048_576, formula)).toHaveLength(2000);
  // Finding its largest area would take more than the rule may.
  const count = '--($A$1:$A$1048576<=$A1)';
  expect(painted(2000, `SUM(OFFSET($A$1,0,0,SUMPRODUCT(${Array(12).fill(count).join()}),1))>3`)).toEqual([]);
});
