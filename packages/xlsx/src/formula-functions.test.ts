import { describe, expect, it, vi } from 'vitest';
import { evaluateFormula } from './formula-fixture.js';
import type { Cell, CellValue, DefinedName } from './types.js';

// #1547: references, operators, element-wise evaluation, lookup, statistical
// and calendar functions.

type Raw = number | string | boolean | null | { error: string };

function cellValue(v: Raw): CellValue {
  switch (typeof v) {
    case 'number': return { type: 'number', number: v };
    case 'string': return { type: 'text', text: v };
    case 'boolean': return { type: 'bool', bool: v };
    default: return v === null ? { type: 'empty' } : { type: 'error', error: v.error };
  }
}

/** Cells from rows of values starting at A1. */
function sheet(rows: Raw[][], options: { row?: number; col?: number; names?: Record<string, string> } = {}) {
  const cells: Cell[] = rows.flatMap((values, r) => values.map((v, c) => (
    { row: r + 1, col: c + 1, value: cellValue(v), styleIndex: 0 })));
  return {
    row: options.row ?? 1, col: options.col ?? 1, anchorRow: 1, anchorCol: 1, depth: 0, sheetName: 'Data',
    cellIndex: new Map(cells.map(cell => [`${cell.row}:${cell.col}`, cell])),
    definedNames: new Map<string, DefinedName>(Object.entries(options.names ?? {})
      .map(([name, formula]) => [name, { name, formula }])),
  };
}

function result(formula: string, ctx: ReturnType<typeof sheet>): unknown {
  const r = evaluateFormula.withErrorCode(formula, ctx);
  if (r.kind === 'value') return Array.isArray(r.value) ? [...r.value] : r.value;
  return r.kind === 'error' ? r.code : r.kind;
}

describe('references', () => {
  const data = sheet([[1, 'x'], [2, 'y'], [2, 'x'], [null, 'z']], {
    names: { Own: 'Data!$A$1:$A$3', Other: 'Lists!$A$1:$A$3', Quoted: "'Data'!$B$1" },
  });

  it.each([
    ['SUM($A:$A)', 5], ['COUNTIF($A:$A,2)', 2], ['COUNTIF(B:B,"x")', 2], ['SUM($1:$2)', 3], ['ROWS(A:A)', 1048576],
    ['COLUMNS(1:1)', 16384], ['COUNTBLANK($A:$A)', 1048573], ['COUNTA($A:$B)', 7], ['COUNT($A:$A)', 3],
    ['COUNTIFS($A:$A,2,$B:$B,"x")', 1], ['COUNTIFS($A:$A,"<>x",$B:$B,"<>x")', 1048574], ['SUMIFS($A:$A,$B:$B,"x")', 3], ['SUMIF($B:$B,"x",$A:$A)', 3], ['MAX($A:$A)', 2], ['MIN($A:$A)', 1],
    ['AVERAGE($A:$A)', 5 / 3], ['SUM($A$1:$A$100000)', 5], ['COUNTIF($A:$A,"<>x")', 1048576],
  ])('%s', (formula, expected) => expect(result(formula, data)).toEqual(expected));

  it('reads its own sheet through a qualified reference and never another sheet', () => {
    expect(result('SUM(Own)', data)).toBe(5);
    expect(result("SUM('Data'!A1:A2)", data)).toBe(3);
    expect(result('sum(data!A1:A2)', data)).toBe(3);
    expect(result('Quoted', data)).toBe('x');
    expect(result('SUM(Other)', data)).toBe('unsupported');
    expect(result('COUNTIF(Lists!$A$1:$A$9,1)', data)).toBe('unsupported');
    expect(result("SUM('[Book.xlsx]Data'!A1)", data)).toBe('unsupported');
  });

  it('continues a shifted reference from the opposite sheet edge', () => {
    // A rule anchored in row 1 that compares with the cell above it.
    const at = (row: number) => ({ ...data, row });
    expect(result('A1=A1048576', at(3))).toBe(true);
    expect(result('A1=A1048576', at(2))).toBe(false);
    expect(result('XFD1', { ...data, col: 2 })).toBe(1);
  });
});

describe('operators', () => {
  const data = sheet([[1]]);
  it.each([
    ['2^3', 8], ['2^3^2', 64], ['-2^2', 4], ['50%', 0.5], ['2*10%', 0.2], ['10%^2', 0.1 ** 2], ['0^-1', '#DIV/0!'], ['0^0', '#NUM!'],
    ['(-1)^0.5', '#NUM!'], ['IF(TRUE,,1)', null], ['IF(TRUE,,1)=0', true], ['IF(TRUE,,1)=""', true], ['SUM(1,)', 'unsupported'], ['A1%', 0.01], ['200%%', 0.02], ['-3%', -0.03],
  ])('%s', (formula, expected) => expect(result(formula, data)).toEqual(expected));

  it('gives the element a percentile falls on exactly', () => {
    // 0.7 * 90 is 62.99999999999999 in binary arithmetic.
    const rows = sheet(Array.from({ length: 91 }, (_, i): Raw[] => [i * 1.1 + 0.37]));
    expect(result('PERCENTILE($A$1:$A$91,0.7)', rows)).toBe(63 * 1.1 + 0.37);
  });

  it('evaluates a long run of percent signs', () => {
    expect(result(`A1${'%'.repeat(2000)}`, data)).toBe(0);
    expect(result(`A1${'%'.repeat(100_000)}`, data)).not.toBe(1);
  });
});

describe('element-wise evaluation', () => {
  const data = sheet([[1, 'apple', 10], [2, 'pear', 20], [3, 'fig', null], [2, 'pear', 40]]);

  it.each([
    ['OR(A1=$A$2:$A$4)', false], ['OR(A2=$A$2:$A$4)', true],
    ['SUM(($A$1:$A$4=A2)*1)', 2], ['SUM(--($A$1:$A$4=2))', 2], ['AND($A$1:$A$4>0)', true],
    ['MAX(IF($A$1:$A$4=2,$C$1:$C$4))', 40], ['MIN(IF($A$1:$A$4>1,$C$1:$C$4))', 0],
    ['OR(ISNUMBER(SEARCH($B$1:$B$4,"a ripe pear")))', true],
    ['SUM(LEN($B$1:$B$4))', 16], ['SUM(1/COUNTIF($B$1:$B$4,$B$1:$B$4))', 3],
    ['SUM(IFERROR(10/($A$1:$A$4-1),0))', 25], ['SUM(ROW($A$1:$A$4))', 10], ['SUM(COLUMN($A$1:$C$1))', 6],
    ['SUM($A$1:$A$2*$A$1:$C$1)', '#VALUE!'], ['SUM($A$1:$A$4*$A$1:$A$2)', '#N/A'],
    ['ISERROR($A$1:$A$2/0)', [true, true]], ['SUM(($A:$A=2)*$C:$C)', 60],
    // The rows a whole column leaves out are blank; a value there cannot be
    // counted from the kept ones.
    ['COUNT(($A:$A=2)*1)', 'unsupported'], ['SUM(($A:$A="")*1)', 'unsupported'],
    ['IFS($A$1:$A$2=1,1)', 'unsupported'],
  ])('%s', (formula, expected) => expect(result(formula, data)).toEqual(expected));
});

describe('lookup functions', () => {
  // A: ascending numbers, B: text, C: descending numbers, D: unsorted keys, E: values.
  const data = sheet([
    [10, 'Ant', 30, 'pear', 1], [20, 'bee', 20, 'Apple', 2], [30, 'cat', 10, 'a*c', 3], [40, 'dog', 5, 'apple', 4],
    [null, null, null, null, null], [true, false, { error: '#N/A' }, 7, 'seven'],
  ]);

  it.each([
    ['MATCH(20,$A$1:$A$4,0)', 2], ['MATCH(25,$A$1:$A$4)', 2], ['MATCH(25,$A$1:$A$4,1)', 2], ['MATCH(5,$A$1:$A$4)', '#N/A'],
    ['MATCH(25,$A$1:$A$4,0)', '#N/A'], ['MATCH(15,$C$1:$C$4,-1)', 2], ['MATCH(20,$C$1:$C$4,-1)', 2], ['MATCH(31,$C$1:$C$4,-1)', '#N/A'],
    ['MATCH("APPLE",$D$1:$D$6,0)', 2], ['MATCH("a~*c",$D$1:$D$6,0)', 3], ['MATCH("p*",$D$1:$D$6,0)', 1], ['MATCH("?at",$B$1:$B$4,0)', 3],
    ['MATCH("cow",$B$1:$B$4)', 3], ['MATCH(TRUE,$A$1:$A$6,0)', 6], ['MATCH(7,$D:$D,0)', 6], ['MATCH("20",$A$1:$A$4,0)', '#N/A'],
    ['MATCH(1,$A$1:$B$4,0)', '#N/A'], ['MATCH(30,$A$1:$E$1,0)', 3], ['MATCH(NA(),$A$1:$A$4,0)', '#N/A'], ['MATCH(REPT("x",256),$B:$B,0)', 'unsupported'],
    ['MATCH(20,$A$1:$A$4,)', 2],
    ['VLOOKUP(20,$A$1:$C$4,3,FALSE)', 20], ['VLOOKUP(25,$A$1:$C$4,2)', 'bee'], ['VLOOKUP(25,$A$1:$C$4,2,TRUE)', 'bee'], ['VLOOKUP(20,$A:$C,2,0)', 'bee'],
    ['VLOOKUP("apple",$D$1:$E$4,2,FALSE)', 2], ['VLOOKUP(1,$A$1:$C$4,2,FALSE)', '#N/A'], ['VLOOKUP(20,$A$1:$C$4,4,FALSE)', '#REF!'],
    ['VLOOKUP(20,$A$1:$C$4,0,FALSE)', '#VALUE!'], ['ISNA(VLOOKUP("x",$D:$E,2,0))', true], ['VLOOKUP(7,$D$1:$E$6,2,0)', 'seven'],
    ['HLOOKUP(30,$A$1:$E$4,3,FALSE)', 10], ['HLOOKUP("PEAR",$A$1:$E$4,2,FALSE)', 'Apple'], ['HLOOKUP(30,$A$1:$C$4,5,0)', '#REF!'],
    ['LOOKUP(25,$A$1:$A$4)', 20], ['LOOKUP(25,$A$1:$A$4,$B$1:$B$4)', 'bee'], ['LOOKUP(25,$A$1:$B$4)', 'bee'], ['LOOKUP(1,$A$1:$A$4)', '#N/A'],
    ['LOOKUP(2,1/($D$1:$D$4="apple"),$E$1:$E$4)', 4], ['LOOKUP(2,1/($D:$D="apple"),$E:$E)', 4], ['LOOKUP(99,$A:$A)', 40],
    ['INDEX($A$1:$C$4,2,3)', 20], ['INDEX($A$1:$A$4,3)', 30], ['INDEX($A$1:$E$1,4)', 'pear'], ['SUM(INDEX($A$1:$C$4,0,1))', 100], ['SUM(INDEX($A$1:$C$4,,3))', 65],
    ['SUM(INDEX($A:$C,0,3))', '#N/A'], ['INDEX($A$1:$A$4,5)', '#REF!'], ['INDEX($A$1:$A$4,-1)', '#VALUE!'], ['ROW(INDEX($A$2:$A$4,2))', 3], ['ROWS(INDEX($A$1:$C$4,0,1))', 4],
    ['INDEX($E$1:$E$6,MATCH("a~*c",$D$1:$D$6,0))', 3], ['INDEX($A$1:$A$4*2,2)', 40], ['INDEX($A$1:$C$4,2,3,2)', '#REF!'], ['ISBLANK(INDEX($A:$A,5))', true],
    ['CHOOSE(2,1/0,"b")', 'b'], ['CHOOSE(3,1,2)', '#VALUE!'], ['CHOOSE(1.9,"a","b")', 'a'], ['SUM(CHOOSE(2,$A$1:$A$2,$A$3:$A$4))', 70],
    ['SUM(VLOOKUP($A$1:$A$2,$A$1:$C$4,3,0))', 50], ['ISNUMBER(MATCH(A2,$A$1:$A$4,0))', true],
  ])('%s', (formula, expected) => expect(result(formula, data)).toEqual(expected));

  it('finds a value by scan and by index alike', () => {
    for (const range of ['$D$1:$D$6', 'D1:D6']) {
      expect(result(`MATCH("apple",${range},0)`, data)).toBe(2);
      expect(result(`COUNTIF(${range},"apple")`, data)).toBe(2);
      expect(result(`COUNTIF(${range},7)`, data)).toBe(1);
    }
  });
});

describe('statistical functions', () => {
  // A: 7, 3.5, 3.5, 1, 2 (§18.17.7.269); B: numbers with a text, a logical and a blank; C: an error.
  const data = sheet([
    [7, 1, 2], [3.5, 'x', { error: '#N/A' }], [3.5, true, 4], [1, null, 5], [2, 4, 6],
  ]);

  it.each([
    ['SUMPRODUCT($A$1:$A$5,$A$1:$A$5)', 49 + 12.25 * 2 + 5], ['SUMPRODUCT($B$1:$B$5)', 5], ['SUMPRODUCT($A$1:$A$5,$A$1:$A$4)', '#VALUE!'],
    ['SUMPRODUCT($A$1:$A$2,$A$1:$B$1)', '#VALUE!'], ['SUMPRODUCT(($A$1:$A$5>2)*($B$1:$B$5<>""))', 3], ['SUMPRODUCT($C$1:$C$5)', '#N/A'],
    ['SUMPRODUCT(--ISNUMBER(SEARCH($B$2,"ax")))', 1], ['SUMPRODUCT(($A:$A=3.5)*1)', 2], ['SUMPRODUCT($A:$A,$B:$B)', 15], ['SUMPRODUCT(($A$1:$A$5>2)*1,$A$1:$A$5)', 14],
    ['SUMPRODUCT(($A:$A="")*1)', 1_048_571], ['SUMPRODUCT($A$1:$A$5>2)', 0],
    ['LARGE($A$1:$A$5,1)', 7], ['LARGE($A$1:$A$5,3)', 3.5], ['SMALL($A$1:$A$5,2)', 2], ['LARGE($A$1:$A$5,6)', '#NUM!'], ['SMALL($A$1:$A$5,0)', '#NUM!'],
    ['LARGE($A$1:$A$5,1.5)', 3.5], ['LARGE($A$1:$A$5,4.2)', 1], ['LARGE($A$1:$A$5,0.5)', '#NUM!'], ['SMALL($A$1:$A$5,1.5)', 1], ['LARGE($B$1:$B$5,2)', 1], ['SMALL($C$1:$C$5,1)', '#N/A'], ['SMALL($A:$A,1)', 1], ['SUM(LARGE($A$1:$A$5,ROW($A$1:$A$2)))', 10.5],
    ['RANK(A2,$A$1:$A$5,1)', 3], ['RANK(A1,$A$1:$A$5,1)', 5], ['RANK(A2,$A$1:$A$5)', 2], ['RANK(9,$A$1:$A$5)', '#N/A'],
    ['_xlfn.RANK.EQ(1,$A$1:$A$5)', 5], ['_xlfn.RANK.AVG(A2,$A$1:$A$5)', 2.5], ['RANK(A4,$A:$A,0)', 5],
    ['MEDIAN(10,20)', 15], ['MEDIAN(-3.5,1.4,6.9,-4.5)', expect.closeTo(-1.05)], ['MEDIAN($A$1:$A$5)', 3.5], ['MEDIAN($B$1:$B$5)', 2.5], ['MEDIAN($B$2)', '#NUM!'], ['MEDIAN("4",TRUE)', 2.5],
    ['PERCENTILE($A$1:$A$5,0.25)', 2], ['PERCENTILE($A$1:$A$5,0.9)', expect.closeTo(5.6)], ['PERCENTILE($A$1:$A$5,1.1)', '#NUM!'], ['_xlfn.PERCENTILE.INC($A$1:$A$5,1)', 7],
    ['_xlfn.PERCENTILE.EXC($A$1:$A$5,0.25)', 1.5], ['_xlfn.PERCENTILE.EXC($A$1:$A$5,0.1)', '#NUM!'],
    ['QUARTILE($A$1:$A$5,1)', 2], ['QUARTILE($A$1:$A$5,1.9)', 2], ['QUARTILE($A$1:$A$5,4)', 7], ['QUARTILE($A$1:$A$5,5)', '#NUM!'], ['_xlfn.QUARTILE.EXC($A$1:$A$5,3)', 5.25],
    ['_xlfn.QUARTILE.EXC($A$1:$A$5,0)', '#NUM!'], ['PERCENTILE($B$2:$B$3,0.5)', '#NUM!'], ['PERCENTILE($A$1:$A$1,2)', '#NUM!'], ['PERCENTILE($A$1:$A$1,-0.1)', '#NUM!'], ['PERCENTILE($A$1:$A$1,1)', 7], ['QUARTILE($A$1:$A$1,5)', '#NUM!'], ['QUARTILE($B$2:$B$3,1)', '#NUM!'],
    ['VAR($B$1:$B$5)', 4.5], ['VARP($B$1:$B$5)', 2.25], ['_xlfn.STDEV.P($B$1:$B$5)', 1.5], ['STDEV($B$1)', '#DIV/0!'], ['STDEVP($B$1)', 0], ['STDEV(2,4,4,4,5,5,7,9)^2', expect.closeTo(32 / 7)],
    ['STDEV.S(1,2)', expect.closeTo(Math.SQRT1_2)],
  ])('%s', (formula, expected) => expect(result(formula, data)).toEqual(expected));
});

// A PDF export of Excel for Windows settles these forms of SUMPRODUCT, COUNTIFS,
// SUMIF, SUMIFS, LOOKUP and HLOOKUP.
describe('areas longer than the data', () => {
  // A: 3 and 5 in rows 2 and 3, B: 2 and 4 in rows 1 and 2.
  const data = [[null, 2], [3, 4], [5]];
  // D to H: a table of two rows, wider than the rows that hold data.
  const table = [[1, 10, 20, 30, 40], [2, 11, 21, 31, 41]];
  // A cell that no formula but the last LOOKUP names, in or below the last row of the areas.
  const strays = [0, 101, 5001, 60_000].map((row) => {
    const at = sheet(data.map((values, r) => [values[0]!, values[1] ?? null, null, ...table[r] ?? []]));
    if (row) at.cellIndex.set(`${row}:9`, { row, col: 9, styleIndex: 0, value: cellValue(1) });
    return at;
  });

  it.each([
    // Areas of one size that begin in different rows.
    ['SUMPRODUCT($A$2:$A$5001,$B$1:$B$5000)', 26], ['SUMPRODUCT(($A$2:$A$5001=3)*($B$1:$B$5000=2))', 1],
    ['COUNTIFS($A$2:$A$5001,3,$B$1:$B$5000,2)', 1], ['COUNTIFS($A$2:$A$5001,"<>3",$B$1:$B$5000,"<>x")', 4999],
    ['SUMIFS($A$2:$A$5001,$B$1:$B$5000,2)', 3], ['_xlfn.MAXIFS($A$2:$A$5001,$B$1:$B$5000,">1")', 5],
    ['AVERAGEIFS($A$2:$A$5001,$B$1:$B$5000,2)', 3], ['SUMIF($A$2:$A$5001,3,$B$1:$B$5000)', 2], ['SUMIF($A$2:$A$5001,3,$B$1)', 2],
    // Of one height, of which one is wider or an array of numbers.
    ['SUMPRODUCT(($A$1:$A$3000>0)*($A$1:$B$3000>0))', 3], ['SUMPRODUCT((MOD(ROW($A$1:$A$5000),2)=0)*($A$1:$A$5000>0))', 1],
    ['SUMPRODUCT($A$1:$A$5000,ROW($A$1:$A$5000))', 21], ['SUM(INDEX($A$1:$B$3000,0,1)*($A$1:$B$3000>0))', 11],
    // The rows left out count.
    ['SUMPRODUCT(--($A$1:$A$5000=""))', 4998], ['SUMPRODUCT(($B$7000:$B$99000="")*1)', 92_001], ['SUMPRODUCT($A$1:$A$5000,1/(ROW($A$1:$A$5000)<>5000))', '#DIV/0!'],
    ['SUMPRODUCT($A$1:$A$5000,$B$1:$B$4999)', '#VALUE!'],
    // An area wider than high is searched along its first row.
    ['LOOKUP(2,$D:$H)', 41], ['LOOKUP(25,$D:$H)', 41], ['LOOKUP(15,$D$1:$F$2)', 11], ['LOOKUP(15,$D$1:$F$3)', 21], ['LOOKUP(15,$1:$4000)', null],
    ['HLOOKUP(10,$D:$F,2,FALSE)', 11], ['HLOOKUP(10,$D:$F,4000,FALSE)', null], ['HLOOKUP(10,$D$1:$F$3000,3001,FALSE)', '#REF!'],
  ])('%s, whatever else the sheet holds', (formula, expected) => {
    expect(strays.map((at) => result(formula, at))).toEqual(strays.map(() => expected));
  });
});

describe('calendar functions', () => {
  // A: 2006-01-02 and 2006-01-16 as holidays, a Saturday, text.
  const data = sheet([[38719, 'x'], [38733, null], [38724, null], [null, null]]);

  it.each([
    // §18.17.7.226/347 examples.
    ['NETWORKDAYS(DATE(2006,1,1),DATE(2006,1,31))', 22], ['NETWORKDAYS(DATE(2006,1,31),DATE(2006,1,1))', -22],
    ['NETWORKDAYS(DATE(2006,1,1),DATE(2006,2,1),$A$1:$A$4)', 21], ['NETWORKDAYS(DATE(2006,1,7),DATE(2006,1,8))', 0], ['NETWORKDAYS(DATE(2006,1,2),DATE(2006,1,2))', 1],
    ['NETWORKDAYS(DATE(2006,1,2)+0.9,DATE(2006,1,3)+0.1)', 2], ['NETWORKDAYS(-1,5)', '#NUM!'], ['NETWORKDAYS(1,5,$B$1:$B$2)', 'unsupported'],
    ['WORKDAY(DATE(2006,1,1),0)', 38718], ['WORKDAY(DATE(2006,1,1),1)', 38719], ['WORKDAY(DATE(2006,1,1),1,$A$1:$A$4)', 38720],
    ['WORKDAY(DATE(2006,1,6),1)', 38726], ['WORKDAY(DATE(2006,1,9),-1)', 38723], ['WORKDAY(DATE(2006,1,7),-1)', 38723], ['WORKDAY(DATE(2006,1,17),-1,$A$1:$A$4)', 38730],
    ['WORKDAY(DATE(2006,1,2),10,$A$1:$A$4)', 38734], ['WORKDAY(1,-10)', '#NUM!'],
    ['WEEKNUM(DATE(2006,1,1))', 1], ['WEEKNUM(DATE(2006,1,1),1)', 1], ['WEEKNUM(DATE(2006,1,2),2)', 2], ['WEEKNUM(DATE(2006,1,1),21)', 52], ['WEEKNUM(DATE(2024,12,30),21)', 1],
    ['_xlfn.ISOWEEKNUM(DATE(2020,12,31))', 53], ['WEEKNUM(DATE(2006,1,7),16)', 2], ['WEEKNUM(DATE(2006,12,31),17)', 53], ['WEEKNUM(DATE(2006,1,1),18)', '#NUM!'],
    ['WEEKDAY(DATE(2006,2,1),11)', 3], ['WEEKDAY(DATE(2006,2,1),12)', 2], ['WEEKDAY(DATE(2006,2,1),3)', 2], ['WEEKDAY(DATE(2006,2,1),17)', 4], ['WEEKDAY(DATE(2006,2,1),4)', '#NUM!'], ['WEEKDAY(-1)', '#NUM!'],
  ])('%s', (formula, expected) => expect(result(formula, data)).toEqual(expected));

  it('agrees with a day-by-day count in both date systems', () => {
    for (const date1904 of [false, true]) {
      const ctx = { ...sheet([]), date1904 };
      const isWorkday = (serial: number) => (result(`WEEKDAY(${serial},2)`, ctx) as number) < 6;
      for (let start = 100; start < 107; start++) {
        let count = isWorkday(start) ? 1 : 0;
        for (let end = start + 1; end < start + 20; end++) {
          if (isWorkday(end)) {
            count++;
            expect(result(`WORKDAY(${start},${count - (isWorkday(start) ? 1 : 0)})`, ctx)).toBe(end);
          }
          expect(result(`NETWORKDAYS(${start},${end})`, ctx)).toBe(count);
          if (isWorkday(start)) {
            expect(result(`WORKDAY(${end},${-(count - (isWorkday(end) ? 1 : 0))})`, ctx)).toBe(count - (isWorkday(end) ? 1 : 0) ? start : end);
          }
        }
      }
    }
  });
});

it("evaluates the formulas Excel writes for its date-occurring presets", () => {
  vi.useFakeTimers();
  // Wednesday 2024-05-15.
  vi.setSystemTime(new Date(2024, 4, 15, 12));
  const presets: Record<string, string> = {
    yesterday: 'FLOOR(A1,1)=TODAY()-1',
    today: 'FLOOR(A1,1)=TODAY()',
    tomorrow: 'FLOOR(A1,1)=TODAY()+1',
    last7Days: 'AND(TODAY()-FLOOR(A1,1)<=6,FLOOR(A1,1)<=TODAY())',
    lastWeek: 'AND(TODAY()-ROUNDDOWN(A1,0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(A1,0)<(WEEKDAY(TODAY())+7))',
    thisWeek: 'AND(TODAY()-ROUNDDOWN(A1,0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(A1,0)-TODAY()<=7-WEEKDAY(TODAY()))',
    nextWeek: 'AND(ROUNDDOWN(A1,0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(A1,0)-TODAY()<(15-WEEKDAY(TODAY())))',
    lastMonth: 'AND(MONTH(A1)=MONTH(EDATE(TODAY(),0-1)),YEAR(A1)=YEAR(EDATE(TODAY(),0-1)))',
    thisMonth: 'AND(MONTH(A1)=MONTH(TODAY()),YEAR(A1)=YEAR(TODAY()))',
    nextMonth: 'AND(MONTH(A1)=MONTH(EDATE(TODAY(),0+1)),YEAR(A1)=YEAR(EDATE(TODAY(),0+1)))',
  };
  const today = 45427;
  const matching = (offset: number) => Object.keys(presets)
    .filter((name) => result(presets[name]!, sheet([[today + offset + 0.25]])) === true);
  expect(matching(0)).toEqual(['today', 'last7Days', 'thisWeek', 'thisMonth']);
  expect(matching(-1)).toEqual(['yesterday', 'last7Days', 'thisWeek', 'thisMonth']);
  expect(matching(-4)).toEqual(['last7Days', 'lastWeek', 'thisMonth']);
  expect(matching(4)).toEqual(['nextWeek', 'thisMonth']);
  expect(matching(-30)).toEqual(['lastMonth']);
  expect(matching(20)).toEqual(['nextMonth']);
  vi.useRealTimers();
});
