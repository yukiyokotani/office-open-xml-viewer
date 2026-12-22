import { describe, expect, it } from 'vitest';
import { createFormulaWorkBudget, evaluateFormula } from './formula.js';
import type { Cell, CellValue, DefinedName } from './types.js';

// #1547: references, operators, element-wise evaluation and lookups.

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

  it('charges a scan of a stored range, and an indexed count once', () => {
    const rows = Array.from({ length: 5000 }, (_, i): Raw[] => [i, `t${i}`]);
    const spent = (formula: string) => {
      const budget = createFormulaWorkBudget();
      const before = budget.remaining;
      evaluateFormula(formula, { ...sheet(rows), budget });
      return before - budget.remaining;
    };
    expect(spent('COUNTIF($A:$A,">"&A1)')).toBeGreaterThan(5000);
    expect(spent('COUNTIF($A:$A,A1)')).toBeLessThan(100);
    expect(spent('MATCH(B1,$B:$B,0)')).toBeLessThan(100);
  });
});

describe('operators', () => {
  const data = sheet([[1]]);
  it.each([
    ['2^3', 8], ['2^3^2', 64], ['-2^2', 4], ['50%', 0.5], ['2*10%', 0.2], ['10%^2', 0.1 ** 2], ['0^-1', '#DIV/0!'],
    ['(-1)^0.5', '#NUM!'], ['A1%', 0.01], ['200%%', 0.02], ['-3%', -0.03],
  ])('%s', (formula, expected) => expect(result(formula, data)).toEqual(expected));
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
