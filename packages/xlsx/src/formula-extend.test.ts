import { afterEach, expect, it, vi } from 'vitest';
import { evaluateFormula } from './formula-fixture.js';
import type { Cell } from './types.js';

const cells: Cell[] = [
  { row: 1, col: 1, styleIndex: 0, value: { type: 'number', number: 2 } },
  { row: 2, col: 1, styleIndex: 0, value: { type: 'number', number: -3 } },
  { row: 3, col: 1, styleIndex: 0, value: { type: 'text', text: 'Apple' } },
  { row: 4, col: 1, styleIndex: 0, value: { type: 'text', text: 'a*' } },
  { row: 5, col: 1, styleIndex: 0, value: { type: 'text', text: '' } },
  { row: 6, col: 1, styleIndex: 0, value: { type: 'error', error: '#N/A' } },
];
const ctx = {
  row: 1, col: 1, anchorRow: 1, anchorCol: 1, depth: 0,
  cellIndex: new Map(cells.map(cell => [`${cell.row}:${cell.col}`, cell])),
  definedNames: new Map([
    ['Block', { name: 'Block', formula: '$A$1:$B$3' }],
    ['Limit', { name: 'Limit', formula: 'SUM(Block)+5' }],
  ]),
};

afterEach(() => vi.useRealTimers());

// Golden results captured from origin/main (2ce6efeb5) with the context above.
// Entries whose main result was a heuristic that #1547 stage 2 replaced are
// in `replacedHeuristics` below, with the specified result.
const error = Symbol('Excel error');
const baseline = [
  ['AND(TRUE,A1)', true],
  ['OR(FALSE,0)', false],
  ['NOT("FALSE")', true],
  ['IF(TRUE,7,1/0)', 7],
  ['IF(FALSE,7)', false],
  ['IFERROR(A6,3)', 3],
  ['TRUE()', true],
  ['FALSE()', false],
  ['ISBLANK(B1)', true],
  ['ISNUMBER("2")', false],
  ['ISTEXT(A5)', true],
  ['ISNONTEXT(A6)', true],
  ['ISERROR(A6)', true],
  ['ISERR(A6)', false],
  ['ISNA(A6)', true],
  ['ISLOGICAL(TRUE)', true],
  ['ROUNDDOWN(-1.29,1)', -1.2],
  ['ROUNDUP(-1.21,1)', -1.3],
  ['ROUND(-1.475,2)', -1.48],
  ['INT(-2.8)', -3],
  // The binary quotient, just under 3, as no control of Excel says otherwise.
  ['TRUNC(0.3/0.1)', 2], ['ROUNDDOWN(0.3/0.1,0)', 2],
  ['TRUNC(-2.89)', -2],
  ['TRUNC(-2.89,1)', -2.8],
  ['CEILING(4.2,1)', 5],
  ['FLOOR(-2.5,-2)', -2],
  ['MOD(-5,3)', 1],
  ['POWER(0,0)', error],
  ['SQRT(-1)', error],
  ['ABS(-7)', 7],
  ['SIGN(-1)', -1],
  ['EXP(1)', 2.718281828459045],
  ['LN(1)', 0],
  ['LOG10(100)', 2],
  ['MIN(A1:A5)', -3],
  ['MAX(Block)', 2],
  ['SUM(Block)', -1],
  ['AVERAGE(A1:A5)', -0.5],
  ['COUNT(A1:A6)', 2],
  ['COUNTA(A1:A7)', 6],
  ['COUNTBLANK(A1:A7)', 2],
  ['COUNTIF(A1:A7,"APPLE")', 1],
  ['COUNTIF(A1:A7,"<>apple")', 6],
  ['COUNTIF(A1:A7,"#N/A")', 1],
  ['SUMIF(A1:A5,">0")', 2],
  ['AVERAGEIF(A1:A2,">9")', error],
  ['LEN(" a ")', 3],
  ['LEFT("abc")', "a"],
  ['RIGHT("abc",2)', "bc"],
  ['MID("abc",2,4)', "bc"],
  ['UPPER("aBc")', "ABC"],
  ['LOWER("AbC")', "abc"],
  ['TRIM("  a  b  ")', "a b"],
  ['EXACT("A","a")', false],
  ['FIND("b","abc")', 2],
  ['SEARCH("B","abc")', 2],
  ['FIND("B","abc")', error],
  ['CONCATENATE(TRUE,B1,"x")', "TRUEx"],
  ['CONCAT(A1:A5)', "2-3Applea*"],
  ['T(A3)', "Apple"],
  ['N(A3)', 0],
  ['VALUE(" 1e2 ")', 100],
  ['ROW()', 1],
  ['COLUMN()', 1],
  ['ROW($A$4)', 4],
  ['COLUMN(B1)', 2],
  ['DAY(TODAY())>=14', true],
  ['DATE(2024,2,29)', 45351],
  ['YEAR(60)', 1900],
  ['MONTH(60)', 2],
  ['DAY(60)', 28],
  // A blank cell is day 0, which Excel shows as January 0, 1900.
  ['YEAR(ZZ1)', 1900],
  ['MONTH(ZZ1)', 1],
  ['DAY(0.5)', 0],
  ['MONTH(1)', 1],
  // The serial count, which Excel keeps before March 1900 (KB 214326).
  ['WEEKDAY(1)', 1],
  ['WEEKDAY(1,2)', 7],
  ['WEEKDAY(1,3)', 6],
  ['A1', 2],
  ['$A$2', -3],
  ['A1:B2', Object.assign([2, null, -3, null], { cols: 2, more: 0 })],
  ['B1', null],
  ['A5', ""],
  ['A6', error],
  ['Limit', 4],
  ['limit+1', 5],
  ['=TRUE', true],
  ['1+2*3', 7],
  ['(1+2)*3', 9],
  ['1/0', error],
  ['#REF!', error],
  ['#N/A', error],
  ['1E308*10', error],
  ['+"2"', 2],
  ['--A1', 2],
  ['TRUE+1', 2],
  ['B1+3', 3],
  ['"2x"+1', error],
  ['" +2.5e1 "-1', 24],
  ['"-.5"*4', -2],
  ['2&TRUE', "2TRUE"],
  ['B1&"x"', "x"],
  ['B1=0', true],
  ['A1<>A2', true],
  ['A2>A1', false],
  ['.5+1e-2', 0.51],
  ['ISERROR(SUM(A1:A6))', true],
  ['ISNA(SUM(A1:A6))', true],
  ['COUNT(1/0)', 0],
  ['COUNTA(1/0)', 1],
  ['COUNTBLANK(A5)', 1],
  ['ISBLANK(A5)', false],
  ['ISBLANK(IFERROR(B1,2))', false],
  ['IFERROR(B1,2)', ""],
  ['IFERROR(1/0,A6)', error],
  ['IFS(FALSE,1)', error],
  ['ISNA(IFS(FALSE,1))', true],
  ['IF(FALSE,1/0,8)', 8],
  ['AND(FALSE,A6)', error],
  ['OR(TRUE,A6)', error],
  ['INT(-0.1)', -1],
  ['ROUND(9.995,2)', 10],
  ['ROUND(5.7118551805615425,15)', 5.711855180561543],
  ['ROUND(999,-2)', 1000],
  ['MOD(10,0)', error],
  ['CEILING(1E308,0.1)>100', true],
  ['ROUNDDOWN(1E307,2)>100', true],
  ['LOG10(0)', error],
  ['POWER(-1,0.5)', error],
  ['EXP(1000)', error],
  ['AVERAGE(B1)', error],
  ['SUM(TRUE,"3")', 4],
  ['AVERAGE(TRUE,"3")', 2],
  ['MIN(B1)', 0],
  ['MAX(A2,B1)', -3],
  ['SUMIF(A1:A2,2,A1:B1)', 2],
  ['SUMIF(IF(TRUE,A1:A2,B1:B2),2,A1)', 2],
  ['AVERAGEIF(A1:A2,2,B1)', error],
  ['LEFT("abc",-1)', error],
  ['RIGHT("abc",0)', ""],
  ['MID("abc",0,1)', error],
  ['SEARCH("","abc",4)', error],
  ['SEARCH("","abc",3)', 3],
  ['FIND("a","abc",0)', error],
  ['LEN("😀")', 2],
  ['"A""B"', "A\"B"],
  ['T(TRUE)', ""],
  ['N(TRUE)', 1],
  ['VALUE("5%")', 0.05],
  ['DATE(1900,1,1)', 1],
  ['DATE(1900,2,28)', 59],
  ['DATE(1900,3,1)', 61],
  ['DATE(2019,13,1)', 43831],
  ['DAY(59)', 28],
  ['DAY(61)', 1],
  ['WEEKDAY(45292,3)', 0],
] as const;

// Stage 2 of #1547: main's result, then the specified one (or `unsupported`
// where Excel's result is not documented).
const unsupported = Symbol('unsupported');
const replacedHeuristics = [
  // IFS: an error in an argument the result does not depend on is unsettled
  // (eager propagation was a guess).
  ['IFS(TRUE,1,FALSE,1/0)', unsupported],
  // Criteria wildcards * ? ~ (ECMA-376 §18.17.7.55; Microsoft COUNTIF).
  ['COUNTIF(A1:A7,"a*")', 2],
  ['COUNTIF(A1:A7,"a~*")', 1],
  ['COUNTIF(A1:A7,"a?p*")', 1],
  // A numeric criterion ignores text cells (Microsoft COUNTIF).
  ['COUNTIF(A1:A7,">0")', 1],
  ['SUMIF(A3:A4,"a*",A1)', -1],
  ['AVERAGEIF(A3:A4,"a*",A1)', -0.5],
  // SEARCH wildcards (§18.17.7.285).
  ['SEARCH("a*","abc")', 1],
  // Values of different types are never equal; text compares without case;
  ['A1="2x"', false],
  ['"Apple"="apple"', true],
  ['"10"<"2"', true],
  // Numbers precede text, and text the logicals, as in a sorted lookup table.
  ['TRUE>=1', true],
  // Punctuation precedes letters.
  ['A3<=A4', false],
  // Only "" matches a cell that holds empty text.
  ['COUNTIF(A1:A7,"")', 2],
  ['COUNTIF(A1:A7,"=")', 1],
  ['COUNTIF(A1:A7,"<>")', 6],
] as const;

it.each(replacedHeuristics)('replaces the heuristic result of %s', (formula, expected) => {
  expect(evaluateFormula(formula, ctx)).toEqual(expected === unsupported
    ? { kind: 'unsupported' }
    : { kind: 'value', value: expected });
});

it('reads NOW() as the local wall-clock time', () => {
  vi.useFakeTimers();
  vi.setSystemTime(new Date(2024, 4, 15, 12));
  expect(evaluateFormula('NOW()', ctx)).toEqual({ kind: 'value', value: 45427.5 });
});

it.each(baseline)('preserves the 1900-system result of %s', (formula, expected) => {
  vi.useFakeTimers();
  vi.setSystemTime(new Date('2024-05-15T12:00:00Z'));
  expect(evaluateFormula(formula, ctx)).toEqual(expected === error
    ? { kind: 'error' }
    : { kind: 'value', value: expected });
});

it.each([
  ['EDATE(DATE(2006,1,31),5)', 38898, 37436],
  ['EDATE(DATE(2004,2,29),12)', 38411, 36949],
  ['EDATE(DATE(2004,2,28),12)', 38411, 36949],
  ['EDATE(DATE(2004,1,15),-23.75)', 37302, 35840],
  ['EOMONTH(DATE(2006,1,31),5)', 38898, 37436],
  ['EOMONTH(DATE(2004,1,15),-23)', 37315, 35853],
  ['EOMONTH(DATE(2024,2,1)+0.5,0.9)', 45351, 43889],
  ['EDATE(DATE(9999,12,31),0)', 2958465, 2957003],
  ['EOMONTH(DATE(9999,12,1),0)', 2958465, 2957003],
] as const)('%s uses the workbook epoch', (formula, windows, mac) => {
  expect(evaluateFormula(formula, ctx)).toEqual({ kind: 'value', value: windows });
  expect(evaluateFormula(formula, { ...ctx, date1904: true })).toEqual({ kind: 'value', value: mac });
});

it.each([
  ['ISNA(NA())', true],
  ['IFNA(A6,4)', 4],
  ['_xlfn.IfNa(NA(),7)', 7],
  ['IFNA(3,SUM(A1:A5000))', 3],
  ['IFNA(B1,5)', ''],
  ['IFNA(B1:B1,5)', ''],
  ['IFNA(NA(),B1)', ''],
  ['ISERR(IFNA(1/0,1))', true],
  ['ISNA(IFNA(NA(),NA()))', true],
  ['ISEVEN(12.456)', true],
  ['ISODD(-15.9)', true],
  ['ISODD(-2.9)', false],
  ['ISEVEN(A1)', true],
  ['ISNA(ISEVEN(A6))', true],
  ['ISERR(ISODD("word"))', true],
  ['ROWS($E$16:$G$18)', 3],
  ['COLUMNS($F$16:$E$16)', 2],
  ['ROWS(A6)', 1],
  ['COLUMNS(Block)', 2],
  ['ROWS(A1:XFD1048576)', 1048576],
  ['ISNA(ROWS(NA()))', true],
  ['ISEVEN("200%")', true],
  ['ISODD("3")', true],
  ['ISEVEN("2.5")', true],
  ['ISEVEN("-1E2")', true],
  ['EDATE("45000","100%")', 45031],
  ['EOMONTH("4500000%","0")', 45016],
  ['EOMONTH(1,0)', 31],
  ['EDATE(1,1)', 32],
  ['EOMONTH(31,0)', 31],
  ['EDATE(61,-1)', 32],
  ['EDATE(59,1)', 88],
  ['COLUMNS(5)', 1],
  ['COLUMNS("abc")', 1],
  ['ROWS(FALSE)', 1],
  ['ROWS(1+2)', 1],
  ['ROWS(IF(TRUE,A1:B2,A1))', 2],
] as const)('%s', (formula, value) => {
  expect(evaluateFormula(formula, ctx)).toEqual({ kind: 'value', value });
});

it.each([
  ['DATE(1904,1,1)', 0],
  ['YEAR(0)', 1904],
  ['MONTH(59)', 2],
  ['DAY(59)', 29],
  ['WEEKDAY(0)', 6],
  ['EDATE(0,0)', 0],
  ['EOMONTH(0,0)', 30],
  ['EDATE(0,-1)', -31],
  ['EOMONTH(0,-1)', -1],
] as const)('evaluates %s in the 1904 system', (formula, value) => {
  expect(evaluateFormula(formula, { ...ctx, date1904: true })).toEqual({ kind: 'value', value });
});

it('preserves the local calendar day and the clock fraction across epochs', () => {
  vi.useFakeTimers();
  vi.setSystemTime(new Date(2024, 4, 15, 12));
  expect(evaluateFormula('TODAY()', { ...ctx, date1904: true })).toEqual({ kind: 'value', value: 43965 });
  expect(evaluateFormula('NOW()', { ...ctx, date1904: true })).toEqual({ kind: 'value', value: 43965.5 });
});

it.each([
  'EDATE(60,1)', 'EOMONTH(60.5,1)', 'EOMONTH(1,1)', 'EDATE(31,1)',
  'EDATE(TRUE,1)', 'EDATE("1/2/24",0)', 'EOMONTH(45000,"1,000")',
  'ISODD("1/2/24")', 'ISEVEN("$42")', 'ISODD("1,5")', 'ISEVEN("2%%")', 'ISEVEN("2 %")',
  'ISEVEN(A1:A2)', 'EDATE(A1:A2,1)', 'EOMONTH(45000,A1:A2)',
  'ISEVEN(TRUE)', '_xlfn.SUM(2)',
])('leaves %s unsupported', formula => {
  expect(evaluateFormula(formula, ctx)).toEqual({ kind: 'unsupported' });
});

it.each([
  ['EDATE(-1,1)', false, '#NUM!'],
  ['EDATE(DATE(2000,1,1),-1300)', false, '#NUM!'],
  ['EOMONTH(2958466,0)', false, '#NUM!'],
  ['EOMONTH(2958465,1)', false, '#NUM!'],
  ['EDATE(-0.5,1)', true, '#NUM!'],
  ['EDATE(2957004,0)', true, '#NUM!'],
  ['ISODD("abc")', false, '#VALUE!'],
] as const)('reports the Excel error for %s', (formula, date1904, code) => {
  expect(evaluateFormula.withErrorCode(formula, { ...ctx, date1904 })).toEqual({ kind: 'error', code });
});

it('leaves earlier 1904-system result months unsupported', () => {
  expect(evaluateFormula('EDATE(0,-2)', { ...ctx, date1904: true })).toEqual({ kind: 'unsupported' });
});

it.each([
  ['ROWS(IF(A1,Block,A6))', 3],
  ['ROWS(IFS(FALSE,A6,TRUE,A1:XFD1048576))', 1048576],
] as const)('%s measures the chosen reference', (formula, value) => {
  const cellIndex = new Map([...ctx.cellIndex].filter(([, cell]) => cell.value.type !== 'error'));
  expect(evaluateFormula(formula, { ...ctx, cellIndex })).toEqual({ kind: 'value', value });
});

// IFERROR/IFNA return values, not references: a selected single cell's
// error propagates (observed: ROWS(IFNA(NA(),H1)) with H1=#N/A is #N/A), and
// an array result has the shape of its operands (observed:
// ROWS(IFNA(H4:H5,I1:I4)) is 4).
it.each([
  ['ROWS(IFNA(NA(),A6))', '#N/A'],
  ['ROWS(IFERROR(1/0,A6))', '#N/A'],
] as const)('%s propagates the selected value error', (formula, code) => {
  expect(evaluateFormula.withErrorCode(formula, ctx)).toEqual({ kind: 'error', code });
});

it.each([
  ['ROWS(IFNA(A1:A2,A1:A4))', 4],
  ['ROWS(IFERROR(A1:A2,A1:A4))', 4],
  ['COLUMNS(IFERROR(A6,Block))', 2],
  ['ROWS(IFNA(NA(),Block))', 3],
  ['COLUMNS(_xlfn.IFNA(Block,NA()))', 2],
  ['ROWS(IF($A$1:$A$2>0,1,0))', 2],
  ['ROWS(IF($A$1:$A$2+0,1,0))', 2],
  ['COLUMNS(IF($A$1:$B$1>0,1,0))', 2],
] as const)('%s counts the shape of an array result', (formula, value) => {
  expect(evaluateFormula(formula, ctx)).toEqual({ kind: 'value', value });
});
