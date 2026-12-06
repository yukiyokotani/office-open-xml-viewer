import { describe, it, expect } from 'vitest';
import { evaluateFormula, formulaEvaluationToBool } from './formula.js';
import type { Cell } from './types.js';

/** The conditional-formatting match: evaluate, then convert the evaluation. */
const evalFormulaToBool = (
  formula: string,
  ctx: Parameters<typeof evaluateFormula>[1],
): boolean =>
  formulaEvaluationToBool(evaluateFormula(formula, ctx));

function numCell(row: number, col: number, n: number): Cell {
  return { row, col, value: { type: 'number', number: n }, styleIndex: 0 };
}

function ctx(opts: { cells?: Cell[]; row?: number; col?: number } = {}) {
  const cellIndex = new Map<string, Cell>();
  for (const c of opts.cells ?? []) cellIndex.set(`${c.row}:${c.col}`, c);
  return {
    row: opts.row ?? 1,
    col: opts.col ?? 1,
    anchorRow: 1,
    anchorCol: 1,
    cellIndex,
    definedNames: new Map(),
    depth: 0,
  };
}

const ev = (f: string, c = ctx()) => evalFormulaToBool(f, c);

describe('CF1547 supported text functions', () => {
  it('TRIM normalizes ASCII spaces while preserving nonbreaking spaces and controls', () => {
    const trim = (text: string) => evaluateFormula(`TRIM("${text.replace(/"/g, '""')}")`, ctx());
    expect(trim('')).toEqual({ kind: 'value', value: '' });
    expect(trim('   ')).toEqual({ kind: 'value', value: '' });
    expect(trim('  alpha   beta  ')).toEqual({ kind: 'value', value: 'alpha beta' });
    expect(trim(' \u00a0alpha\u00a0 ')).toEqual({ kind: 'value', value: '\u00a0alpha\u00a0' });
    expect(trim('\talpha\n')).toEqual({ kind: 'value', value: '\talpha\n' });
    expect(trim(' alpha \n ')).toEqual({ kind: 'value', value: 'alpha \n' });
  });

  it('LEFT and RIGHT return an error for negative counts, preserving valid boundaries', () => {
    for (const name of ['LEFT', 'RIGHT']) {
      expect(evaluateFormula(`${name}("abc",-1)`, ctx())).toMatchObject({ kind: 'error' });
      expect(evaluateFormula(`${name}("abc",0)`, ctx())).toEqual({ kind: 'value', value: '' });
      expect(evaluateFormula(`${name}("abc",5)`, ctx())).toEqual({ kind: 'value', value: 'abc' });
    }
    expect(ev('ISERROR(LEFT("abc",-1))')).toBe(true);
    expect(evaluateFormula('IFERROR(RIGHT("abc",-1),7)', ctx())).toEqual({ kind: 'value', value: 7 });
  });

  it('FIND and MID reject invalid positions or counts instead of clamping', () => {
    for (const formula of ['FIND("a","abc",0)', 'FIND("a","abc",-1)', 'MID("abc",0,1)', 'MID("abc",1,-1)']) {
      expect(evaluateFormula(formula, ctx()), formula).toMatchObject({ kind: 'error' });
    }
    // Excel truncates a fractional start-pos: 0.5 is 0, and 1.5 is 1.
    expect(evaluateFormula('FIND("a","abc",0.5)', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(evaluateFormula('FIND("a","ab",1.5)', ctx())).toEqual({ kind: 'value', value: 1 });
    expect(evaluateFormula('FIND("b","abc",2)', ctx())).toEqual({ kind: 'value', value: 2 });
    expect(evaluateFormula('MID("abc",2,5)', ctx())).toEqual({ kind: 'value', value: 'bc' });
    expect(evaluateFormula('MID("abc",4,1)', ctx())).toEqual({ kind: 'value', value: '' });
  });

  it('matches ASCII text equality criteria without case distinctions in each consumer', () => {
    const textCell = (row: number, text: string): Cell => ({ row, col: 1, value: { type: 'text', text }, styleIndex: 0 });
    const c = ctx({ cells: [textCell(1, 'Apples'), textCell(2, 'APPLES'), textCell(3, 'pears'), numCell(1, 2, 2), numCell(2, 2, 4), numCell(3, 2, 9)] });
    expect(evaluateFormula('COUNTIF(A1:A3,"apples")', c)).toEqual({ kind: 'value', value: 2 });
    expect(evaluateFormula('COUNTIF(A1:A3,"=APPLES")', c)).toEqual({ kind: 'value', value: 2 });
    expect(evaluateFormula('COUNTIF(A1:A3,"<>apples")', c)).toEqual({ kind: 'value', value: 1 });
    expect(evaluateFormula('SUMIF(A1:A3,"apples",B1:B3)', c)).toEqual({ kind: 'value', value: 6 });
    expect(evaluateFormula('AVERAGEIF(A1:A3,"APPLES",B1:B3)', c)).toEqual({ kind: 'value', value: 3 });
  });
});

describe('CF1547 existing scalar error and count results', () => {
  it('SEARCH rejects established invalid start positions while preserving literal search', () => {
    for (const start of [0, -1]) {
      expect(evaluateFormula(`SEARCH("A","abc",${start})`, ctx())).toMatchObject({ kind: 'error' });
    }
    expect(evaluateFormula('SEARCH("B","abc",2)', ctx())).toEqual({ kind: 'value', value: 2 });
    expect(ev('ISERROR(SEARCH("A","abc",0))')).toBe(true);
    // Excel: SEARCH finds an empty needle only within the text, FIND up to
    // the position just past it.
    expect(evaluateFormula('SEARCH("","abc",4)', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(evaluateFormula('FIND("","abc",4)', ctx())).toEqual({ kind: 'value', value: 4 });
    expect(evaluateFormula('SEARCH("","abc",5)', ctx())).toMatchObject({ kind: 'error' });
    expect(evaluateFormula('SEARCH("","abc",3)', ctx())).toEqual({ kind: 'value', value: 3 });
    expect(evaluateFormula('SEARCH("b","abc",4)', ctx())).toMatchObject({ kind: 'error' });
    expect(evaluateFormula('SEARCH("","İ",3)', ctx())).toMatchObject({ kind: 'error' });
  });

  it('COUNTA counts cached empty text but excludes blank and absent cells', () => {
    const c = ctx({ cells: [
      { row: 1, col: 1, value: { type: 'text', text: '' }, styleIndex: 0 },
      { row: 2, col: 1, value: { type: 'empty' }, styleIndex: 0 },
      numCell(3, 1, 0),
      { row: 4, col: 1, value: { type: 'error', error: '#N/A' }, styleIndex: 0 },
    ] });
    expect(evaluateFormula('COUNTA(A1:A5)', c)).toEqual({ kind: 'value', value: 3 });
    expect(evaluateFormula('COUNTA("")', c)).toEqual({ kind: 'value', value: 1 });
    expect(ev('ISBLANK(A1)', c)).toBe(false);
    expect(evaluateFormula('COUNTBLANK(A1:A5)', c)).toEqual({ kind: 'value', value: 3 });
  });

  it('reports primitive overflow and math domain failures before CF error consumers', () => {
    for (const formula of ['EXP(1000)', 'POWER(-1,0.5)', '1E308*10']) {
      expect(evaluateFormula(formula, ctx()), formula).toMatchObject({ kind: 'error' });
      expect(ev(formula), formula).toBe(false);
      expect(ev(`ISERROR(${formula})`), formula).toBe(true);
      expect(evaluateFormula(`IFERROR(${formula},7)`, ctx()), formula).toEqual({ kind: 'value', value: 7 });
    }
    expect(ev('EXP(1000)>0')).toBe(false);
    expect(ev('NOT(POWER(-1,0.5)=1)')).toBe(false);
    expect(ev('ISNUMBER(EXP(1000))')).toBe(false);
    expect(ev('ISERR(EXP(1000))')).toBe(true);
    expect(ev('ISNA(EXP(1000))')).toBe(false);
    expect(evaluateFormula('POWER(0,0)', ctx())).toMatchObject({ kind: 'error', code: '#NUM!' });
    // §18.17.7.55: cell-range is a reference, never a computed value.
    expect(evaluateFormula('COUNTIF(POWER(0,0),"#NUM!")', ctx())).toMatchObject({ kind: 'error', code: '#NUM!' });
    expect(evaluateFormula('POWER(0,2)', ctx())).toEqual({ kind: 'value', value: 0 });
    expect(evaluateFormula('IF(FALSE,EXP(1000),2)', ctx())).toEqual({ kind: 'value', value: 2 });
    expect(ev('ISNA(#N/A)')).toBe(true);
    expect(ev('ISNA(1/0)')).toBe(false);
  });
});

describe('CF valid math results beyond internal intermediate range', () => {
  it('preserves valid rounding comparisons while limiting new numeric-error checks', () => {
    // Both mathematical results are finite and >100. A blanket conversion of
    // legacy Math helper intermediates to errors must not make these rules false.
    expect(ev('ROUNDDOWN(1E307,2)>100')).toBe(true);
    // A quotient past 2^53 (here infinite) has no established Excel result.
    expect(evaluateFormula('CEILING(1E308,0.1)>100', ctx())).toMatchObject({ kind: 'unsupported', reason: 'numericTolerance' });
  });
});

describe('CF formula evaluation boundary', () => {
  it('distinguishes a valid false/zero from unsupported, invalid and error results', () => {
    expect(evaluateFormula('FALSE', ctx())).toEqual({ kind: 'value', value: false });
    expect(evaluateFormula('0', ctx())).toEqual({ kind: 'value', value: 0 });
    expect(evaluateFormula('NOT(UNKNOWN())', ctx())).toMatchObject({ kind: 'unsupported' });
    expect(evaluateFormula('1+', ctx())).toEqual({ kind: 'invalid' });
    expect(evaluateFormula('#REF!', ctx())).toMatchObject({ kind: 'error' });
  });

  it('retains decimal/exponent literals, escaped strings and nested defined names', () => {
    const c = ctx();
    c.definedNames.set('Limit', { name: 'Limit', formula: 'Base+1' });
    c.definedNames.set('Base', { name: 'Base', formula: '2' });
    expect(ev('Limit=3', c)).toBe(true);
    expect(ev('.5+1e-2=0.51')).toBe(true);
    expect(ev('1.E2=100')).toBe(true);
    expect(ev('"a""b"="a""b"')).toBe(true);
    expect(ev('=TRUE()')).toBe(true);
    expect(ev('=FALSE()')).toBe(false);
    // A workbook's names never change; another definition is another map.
    const other = ctx();
    other.definedNames.set('Limit', { name: 'Limit', formula: 'Base+1' });
    other.definedNames.set('Base', { name: 'Base', formula: 'UNKNOWN()' });
    expect(evaluateFormula('Limit=1', other)).toEqual({ kind: 'unsupported', reason: 'function', detail: 'UNKNOWN' });
  });

  it('rejects excessive nesting without aborting rendering, including name expansion', () => {
    const nested = (body: string, count: number) => '('.repeat(count) + body + ')'.repeat(count);
    const c = ctx();
    expect(ev(nested('1', 30), c)).toBe(true);
    expect(evaluateFormula(nested('1', 1000), c)).toMatchObject({ kind: 'unsupported' });
    expect(ev('-'.repeat(1000) + '1', c)).toBe(false);
    c.definedNames.set('Inner', { name: 'Inner', formula: nested('1', 40) });
    expect(ev(nested('Inner', 40), c)).toBe(false);
    expect(ev('Inner', c)).toBe(true);
    // A long left-associative operator chain is not nesting: evaluating it
    // must not recurse once per operator.
    expect(ev('1' + '+1'.repeat(4000) + '=4001', c)).toBe(true);
    // Excel's formula contents end at 8,192 characters.
    expect(evaluateFormula('1' + '+1'.repeat(5000), c)).toMatchObject({ kind: 'unsupported', reason: 'resource' });
  });

  it('reads cell-like spellings outside the grid or before "(" as names, not cells', () => {
    const c = ctx({ cells: [numCell(1, 1, 5)] });
    c.definedNames.set('Limit1', { name: 'Limit1', formula: '10' });
    // LIMIT is past column XFD, so Limit1 is the name, not a blank cell.
    expect(ev('A1<Limit1', c)).toBe(true);
    expect(ev('A1>Limit1', c)).toBe(false);
    expect(ev('ISBLANK(XFD1048576)', c)).toBe(true);
    // Outside the grid the spelling is a name; an undefined name is #NAME?
    // (§18.17.3), never a blank cell.
    for (const f of ['XFE1', 'A1048577', 'A0']) {
      expect(evaluateFormula(f, c), f).toEqual({ kind: 'error', code: '#NAME?' });
      expect(evaluateFormula(`ISBLANK(${f})`, c), f).toEqual({ kind: 'value', value: false });
    }
    // LOG is a column in the grid; followed by "(" it is a function name.
    expect(evaluateFormula('LOG10(100)', c)).toEqual({ kind: 'value', value: 2 });
  });

  it('resolves defined names ASCII case-insensitively, later case variants shadowing', () => {
    const c = ctx();
    c.definedNames.set('Limit', { name: 'Limit', formula: '3' });
    expect(ev('LIMIT=3', c)).toBe(true);
    expect(ev('limit=3', c)).toBe(true);
    // A case variant is the same name, so it shadows like an exact duplicate.
    const shadowed = ctx();
    shadowed.definedNames.set('Rate', { name: 'Rate', formula: '1' });
    shadowed.definedNames.set('RATE', { name: 'RATE', formula: '2' });
    expect(ev('Rate=2', shadowed)).toBe(true);
    // Only ASCII letters fold: KELVIN SIGN lowercases to "k" under Unicode
    // rules, but it is not the name "k" here.
    const kelvinSign = String.fromCodePoint(0x212a);
    const kelvin = ctx();
    kelvin.definedNames.set(kelvinSign, { name: kelvinSign, formula: '1' });
    expect(evaluateFormula('k', kelvin)).toEqual({ kind: 'error', code: '#NAME?' });
  });

  it('bounds retained expansion of branching defined names', () => {
    const c = ctx();
    c.definedNames.set('Layer_0', { name: 'Layer_0', formula: '1' });
    for (let level = 1; level <= 3; level++) {
      const name = `Layer_${level}`;
      c.definedNames.set(name, { name, formula: `SUM(${Array(20).fill(`Layer_${level - 1}`).join(',')})` });
    }
    expect(ev('Layer_2=400', c)).toBe(true);
    // A tiny workbook name graph can otherwise retain exponentially many
    // copies of its parsed bodies before evaluating a single CF cell.
    expect(evaluateFormula('Layer_3', c)).toMatchObject({ kind: 'unsupported' });
  });
});

describe('evalFormulaToBool — comparisons', () => {
  it('numeric comparisons', () => {
    expect(ev('1>0')).toBe(true);
    expect(ev('1<0')).toBe(false);
    expect(ev('2>=2')).toBe(true);
    expect(ev('2<=1')).toBe(false);
    expect(ev('3=3')).toBe(true);
    expect(ev('3<>3')).toBe(false);
    expect(ev('3<>4')).toBe(true);
  });

  it('arithmetic before comparison', () => {
    expect(ev('2+2=4')).toBe(true);
    expect(ev('10-3*2=4')).toBe(true);
    expect(ev('(10-2)/4=2')).toBe(true);
  });

  it('string comparison', () => {
    expect(ev('"a"="a"')).toBe(true);
    expect(ev('"a"="b"')).toBe(false);
  });
});

describe('evalFormulaToBool — logical functions', () => {
  it('AND / OR / NOT', () => {
    expect(ev('AND(1>0,2>1)')).toBe(true);
    expect(ev('AND(1>0,2>3)')).toBe(false);
    expect(ev('OR(1>2,3>2)')).toBe(true);
    expect(ev('OR(1>2,3>4)')).toBe(false);
    expect(ev('NOT(1>2)')).toBe(true);
    expect(ev('NOT(1>0)')).toBe(false);
  });

  it('IF', () => {
    expect(ev('IF(1>0,1>0,1<0)')).toBe(true);
    expect(ev('IF(1<0,1>0,1<0)')).toBe(false);
  });

  it('nested logic', () => {
    expect(ev('AND(OR(1>2,2>1),NOT(3>4))')).toBe(true);
  });
});

describe('evalFormulaToBool — cell references', () => {
  it('reads a referenced cell (relative shift from anchor)', () => {
    // anchor A1, evaluated at A1 → A1 resolves to the cell at (1,1)
    const c = ctx({ cells: [numCell(1, 1, 90)], row: 1, col: 1 });
    expect(evalFormulaToBool('A1>=90', c)).toBe(true);
    expect(evalFormulaToBool('A1>90', c)).toBe(false);
  });
});

describe('evalFormulaToBool — numeric functions', () => {
  it('ABS / INT / MOD', () => {
    expect(ev('ABS(-5)=5')).toBe(true);
    expect(ev('INT(5.9)=5')).toBe(true);
    expect(ev('INT(-5.1)=-6')).toBe(true); // Excel INT rounds toward -infinity
    expect(ev('MOD(7,3)=1')).toBe(true);
  });
  it('CEILING / FLOOR', () => {
    expect(ev('CEILING(4.2,1)=5')).toBe(true);
    expect(ev('FLOOR(4.8,1)=4')).toBe(true);
    expect(ev('FLOOR(-2.5,2)=-4')).toBe(true);
    expect(ev('FLOOR(-2.5,-2)=-2')).toBe(true);
    expect(ev('FLOOR(0,-2)=0')).toBe(true);
  });
  it('propagates FLOOR positive-number/negative-significance errors to existing error consumers', () => {
    expect(evaluateFormula('FLOOR(2.5,-2)', ctx())).toMatchObject({ kind: 'error' });
    expect(ev('FLOOR(2.5,-2)>0')).toBe(false);
    expect(ev('ISERROR(FLOOR(2.5,-2))')).toBe(true);
    expect(evaluateFormula('IFERROR(FLOOR(2.5,-2),-1)', ctx())).toEqual({ kind: 'value', value: -1 });
  });
});

describe('evalFormulaToBool — IS / text functions', () => {
  it('ISBLANK', () => {
    const c = ctx({ cells: [numCell(1, 1, 0)], row: 1, col: 1 });
    expect(evalFormulaToBool('ISBLANK(B1)', c)).toBe(true);  // B1 absent → blank
    expect(evalFormulaToBool('ISBLANK(A1)', c)).toBe(false); // A1 present
  });
  it('EXACT', () => {
    expect(ev('EXACT("abc","abc")')).toBe(true);
    expect(ev('EXACT("abc","abC")')).toBe(false);
  });
});

describe('evalFormulaToBool — conditional aggregates', () => {
  it('COUNTIF over a range', () => {
    // A1:A3 = 90, 50, 95 ; count of >=90 is 2
    const cells = [numCell(1, 1, 90), numCell(2, 1, 50), numCell(3, 1, 95)];
    const c = ctx({ cells, row: 1, col: 1 });
    expect(evalFormulaToBool('COUNTIF(A1:A3,">=90")=2', c)).toBe(true);
  });

  it('AVERAGEIF averages matched numeric cells, ignoring matched blanks', () => {
    // A1:A4 = 1, 1, 1, 2 ; B1 = 4, B2 blank, B3 = 0, B4 = 100 ; C1:C4 blank
    const cells = [
      numCell(1, 1, 1), numCell(2, 1, 1), numCell(3, 1, 1), numCell(4, 1, 2),
      numCell(1, 2, 4), numCell(3, 2, 0), numCell(4, 2, 100),
    ];
    const c = ctx({ cells });
    // The matched 0 counts; the matched blank and the unmatched 100 do not.
    expect(evaluateFormula('AVERAGEIF(A1:A4,1,B1:B4)', c)).toEqual({ kind: 'value', value: 2 });
    expect(evalFormulaToBool('AVERAGEIF(A1:A4,1,B1:B4)=2', c)).toBe(true);
    // Every matched cell is blank: no qualifying value is #DIV/0!, not 0.
    expect(evaluateFormula('AVERAGEIF(A1:A4,1,C1:C4)', c)).toMatchObject({ kind: 'error' });
    expect(evalFormulaToBool('AVERAGEIF(A1:A4,1,C1:C4)=0', c)).toBe(false);
    // A shorter average_range is resized from B1 to B1:B4, so B2 is a real
    // blank and is excluded rather than counted.
    expect(evaluateFormula('AVERAGEIF(A1:A4,1,B1:B1)', c)).toEqual({ kind: 'value', value: 2 });
  });

  it('preserves computed range evaluation for conditional aggregates', () => {
    const c = ctx({ cells: [numCell(1, 1, 1), numCell(2, 1, 1),
      numCell(1, 2, 10), numCell(2, 2, 20), numCell(1, 3, 100)] });
    for (const target of ['IF(TRUE,B1:B2,C1:C2)', '_xlfn.IFS(TRUE,B1:B2)', 'IF(TRUE,B1:B2,C1:C5000)']) {
      expect(evaluateFormula(`SUMIF(A1:A2,1,${target})`, c), target).toEqual({ kind: 'value', value: 30 });
      expect(evaluateFormula(`AVERAGEIF(A1:A2,1,${target})`, c), target).toEqual({ kind: 'value', value: 15 });
    }
    expect(evaluateFormula('SUMIF(IF(TRUE,A1:A2,C1:C2),1,B1:B2)', c)).toEqual({ kind: 'value', value: 30 });
    expect(evaluateFormula('AVERAGEIF(IF(TRUE,A1:A2,C1:C2),1,B1:B2)', c)).toEqual({ kind: 'value', value: 15 });
    c.definedNames.set('Pick', { name: 'Pick', formula: 'IF(TRUE,$B$1:$B$2,$C$1:$C$2)' });
    expect(evaluateFormula('SUMIF(A1:A2,1,Pick)', c)).toEqual({ kind: 'value', value: 30 });
  });

  it('rejects a resized target whose top-left is outside the worksheet grid', () => {
    const c = { ...ctx({ cells: [numCell(1, 1, 1), numCell(2, 1, 1), numCell(1, 2, 10)] }), anchorRow: 2 };
    expect(evaluateFormula('SUMIF($A$1:$A$2,1,$B1)', c)).toMatchObject({ kind: 'unsupported' });
    const left = { ...c, anchorRow: 1, anchorCol: 2 };
    expect(evaluateFormula('SUMIF($A$1:$A$2,1,A$1)', left)).toMatchObject({ kind: 'unsupported' });
  });

  it('SUMIF resizes sum_range from its top-left cell to the criteria range dimensions', () => {
    // Criteria A1:B2 = [1, 2; 2, 1]; D1:E2 = [10, 20; 30, 40] ; D3 = 1000.
    const cells = [
      numCell(1, 1, 1), numCell(1, 2, 2), numCell(2, 1, 2), numCell(2, 2, 1),
      numCell(1, 4, 10), numCell(1, 5, 20), numCell(2, 4, 30), numCell(2, 5, 40),
      numCell(3, 4, 1000),
    ];
    const c = ctx({ cells });
    // D1 and D1:D5000 both start at D1 and are read as D1:E2 (A1 and B2 match).
    expect(evaluateFormula('SUMIF(A1:B2,1,D1)', c)).toEqual({ kind: 'value', value: 50 });
    expect(evaluateFormula('SUMIF(A1:B2,1,D1:D5000)', c)).toEqual({ kind: 'value', value: 50 });
    c.definedNames.set('Crit', { name: 'Crit', formula: 'Sheet1!$A$1:$B$2' });
    expect(evaluateFormula('SUMIF(Crit,1,D1)', { ...c, sheetName: 'Sheet1' })).toEqual({ kind: 'value', value: 50 });
    // A name on another sheet needs that sheet's cached values.
    expect(evaluateFormula('SUMIF(Crit,1,D1)', { ...c, sheetName: 'Other' })).toEqual({ kind: 'unsupported', reason: 'reference' });
    // The resized rectangle would extend past column XFD.
    expect(evaluateFormula('SUMIF(A1:B2,1,XFD1)', c)).toMatchObject({ kind: 'unsupported' });
  });
});

describe('evalFormulaToBool — DATE', () => {
  it('builds an Excel serial', () => {
    expect(ev('DATE(2024,1,1)=45292')).toBe(true);
    expect(ev('DATE(2024,1,15)=45306')).toBe(true);
  });

  it('maps the 1900 leap-bug boundary to serials 1/59/61 (never the phantom 60)', () => {
    // Now that DATE delegates to the shared excel-date module, the 1900 Lotus
    // leap-year-bug compensation is honoured: 1900-01-01 → 1, 1900-02-28 → 59,
    // and 1900-03-01 → 61. Serial 60 (the non-existent 1900-02-29) is skipped.
    expect(ev('DATE(1900,1,1)=1')).toBe(true);
    expect(ev('DATE(1900,2,28)=59')).toBe(true);
    expect(ev('DATE(1900,3,1)=61')).toBe(true);
  });
});

describe('evalFormulaToBool — YEAR / MONTH / DAY', () => {
  it('reads a modern serial (45292 → 2024-01-01)', () => {
    expect(ev('YEAR(45292)=2024')).toBe(true);
    expect(ev('MONTH(45292)=1')).toBe(true);
    expect(ev('DAY(45292)=1')).toBe(true);
  });

  it('reads serial 1 as 1900-01-01 (1900 leap-bug compensation)', () => {
    // Before routing through the shared module the formula engine had no
    // leap-bug correction and read serial 1 as 1899-12-31 (YEAR → 1899). It
    // must now return the Excel value 1900-01-01.
    expect(ev('YEAR(1)=1900')).toBe(true);
    expect(ev('MONTH(1)=1')).toBe(true);
    expect(ev('DAY(1)=1')).toBe(true);
  });

  it('reads the leap-bug boundary serials 59 and 61', () => {
    // Serial 59 = 1900-02-28 (last day before the phantom leap day); serial 61
    // = 1900-03-01 (first day after it).
    expect(ev('MONTH(59)=2')).toBe(true);
    expect(ev('DAY(59)=28')).toBe(true);
    expect(ev('MONTH(61)=3')).toBe(true);
    expect(ev('DAY(61)=1')).toBe(true);
  });
});

describe('evalFormulaToBool — WEEKDAY', () => {
  it('returns Sun=1..Sat=7 by default (2024-01-01 is a Monday → 2)', () => {
    expect(ev('WEEKDAY(45292)=2')).toBe(true);
    expect(ev('WEEKDAY(45292,1)=2')).toBe(true);
  });

  it('honours return-type 2 (Mon=1..Sun=7) and 3 (Mon=0..Sun=6)', () => {
    // Monday: type 2 → 1, type 3 → 0.
    expect(ev('WEEKDAY(45292,2)=1')).toBe(true);
    expect(ev('WEEKDAY(45292,3)=0')).toBe(true);
  });

  it('numbers weekdays from the serial, as Excel does before March 1900', () => {
    // Excel's 1900 system counts a 29 February 1900, so its serial 1
    // (1 January 1900) is a Sunday; from serial 61 the calendar is real.
    expect(evaluateFormula('WEEKDAY(1)', ctx())).toEqual({ kind: 'value', value: 1 });
    expect(evaluateFormula('WEEKDAY(0)', ctx())).toEqual({ kind: 'value', value: 7 });
    expect(evaluateFormula('WEEKDAY(61)', ctx())).toEqual({ kind: 'value', value: 5 });
  });
});

describe('evalFormulaToBool — error literals', () => {
  it('an error literal makes the rule not apply instead of reading as 0', () => {
    const c = ctx({ cells: [numCell(1, 2, 46180)] });
    expect(evalFormulaToBool('MONTH(#REF!)<>MONTH(B1)', c)).toBe(false);
    expect(evalFormulaToBool('#N/A=1', c)).toBe(false);
    expect(evalFormulaToBool('MONTH(B1)=6', c)).toBe(true);
  });
});

function errCell(row: number, col: number, error: string): Cell {
  return { row, col, value: { type: 'error', error }, styleIndex: 0 };
}

describe('CF formula error values and lazy evaluation', () => {
  it('produces and propagates error values instead of blank or zero placeholders', () => {
    // A1=5, B1 blank, A2=#N/A (cached), A3=7.
    const c = ctx({ cells: [numCell(1, 1, 5), errCell(2, 1, '#N/A'), numCell(3, 1, 7)] });
    expect(evaluateFormula('A1/B1', c)).toMatchObject({ kind: 'error' });
    expect(ev('A1/B1<0.5', c)).toBe(false);
    expect(ev('MOD(A1,B1)=0', c)).toBe(false);
    expect(ev('A2=0', c)).toBe(false);
    expect(ev('A3>AVERAGE(A1:A3)', c)).toBe(false);
    expect(ev('A3>A1', c)).toBe(true);
  });

  it('evaluates only the selected IF branch and catches errors only in IFERROR/IS*', () => {
    const c = ctx({ cells: [numCell(1, 1, 5), errCell(2, 1, '#N/A'), errCell(3, 1, '#DIV/0!')] });
    expect(ev('IF(B1=0,TRUE,A1/B1>1)', c)).toBe(true);
    expect(ev('IF(A1>0,TRUE,#N/A)', c)).toBe(true);
    expect(ev('IF(A2,TRUE,TRUE)', c)).toBe(false);
    // Whether IFS evaluates arguments after the selected one is not
    // documented, so an error there leaves the result undetermined.
    expect(evaluateFormula('_xlfn.IFS(A1>0,TRUE,TRUE,#N/A)', c)).toEqual({ kind: 'unsupported', reason: 'argument', detail: 'IFS' });
    expect(evaluateFormula('_xlfn.IFS(A1>0,TRUE,TRUE,FALSE)', c)).toEqual({ kind: 'value', value: true });
    expect(ev('ISNA(_xlfn.IFS(A1<0,TRUE))', c)).toBe(true);
    expect(ev('IFERROR(A1/B1,-1)=-1', c)).toBe(true);
    expect(ev('IFERROR(B1,"x")="x"', c)).toBe(false); // blank is not an error
    expect(ev('IFERROR(UNKNOWN(),TRUE)', c)).toBe(false); // unsupported is not caught
    expect(ev('ISERROR(B1)', c)).toBe(false);
    expect(ev('ISNA(A2)', c)).toBe(true);
    expect(ev('ISERR(A2)', c)).toBe(false);
    expect(ev('ISERR(A3)', c)).toBe(true);
    expect(ev('ISBLANK("")', c)).toBe(false);
    // Compound errors remain values that type/count functions can inspect.
    expect(ev('NOT(ISNUMBER(1/0+1))', c)).toBe(true);
    expect(ev('COUNT(1/0+1)=0', c)).toBe(true);
    expect(ev('COUNTA(1/0+1)=1', c)).toBe(true);
    // Observed: IFERROR passes an empty value on as empty.
    expect(ev('ISBLANK(IFERROR(B1,TRUE))', c)).toBe(true);
    expect(ev('ISTEXT(IFERROR(B1,TRUE))', c)).toBe(false);
    expect(ev('SUM(IFERROR(B1,0),3)=3', c)).toBe(true);
  });

  it('checks support for the whole formula before selecting an IF branch', () => {
    const c = ctx();
    c.definedNames.set('Hidden', { name: 'Hidden', formula: 'UNKNOWN()' });
    for (const formula of ['IF(TRUE,TRUE,UNKNOWN())', 'IF(TRUE,TRUE,Hidden)']) {
      expect(evaluateFormula(formula, c), formula).toMatchObject({ kind: 'unsupported' });
    }
    // An undefined name is the #NAME? error value, which a lazy IF skips.
    expect(ev('IF(TRUE,TRUE,Missing)', c)).toBe(true);
    // A supported Excel error value can still be ignored by a lazy IF.
    expect(ev('IF(TRUE,TRUE,#NAME?)', c)).toBe(true);
  });

  it('enforces supported-function arity and reads ROW/COLUMN of a reference argument', () => {
    expect(evaluateFormula('NOT()', ctx())).toEqual({ kind: 'invalid' });
    expect(evaluateFormula('IF(TRUE)', ctx())).toEqual({ kind: 'invalid' });
    expect(evaluateFormula('ROUND(1.5)', ctx())).toEqual({ kind: 'invalid' });
    // CONCAT is a later Excel function with a 253-text-argument limit.
    const concat = (count: number) => `_xlfn.CONCAT(${Array(count).fill('""').join(',')})`;
    expect(evaluateFormula(concat(253), ctx())).toEqual({ kind: 'value', value: '' });
    expect(evaluateFormula(concat(254), ctx())).toEqual({ kind: 'invalid' });
    const c = ctx({ row: 5, col: 3 });
    expect(ev('ROW($A$1)=1', c)).toBe(true);
    expect(ev('COLUMN(B1)=4', c)).toBe(true); // relative B1 shifts by +2 columns
    expect(ev('MOD(ROW()-ROW($A$2),2)=1', c)).toBe(true);
  });

  it('rejects ranges larger than the evaluation cap instead of truncating them', () => {
    const c = ctx({ cells: [numCell(4500, 1, 1)] });
    expect(evaluateFormula('COUNTIF($A$1:$A$5000,1)', c)).toMatchObject({ kind: 'unsupported' });
  });
});

describe('scalar coercion and comparison types', () => {
  const textCell = (row: number, col: number, text: string): Cell =>
    ({ row, col, value: { type: 'text', text }, styleIndex: 0 });

  it('converts only a whole numeric text operand; other text is #VALUE!', () => {
    expect(evaluateFormula('" 1.5e1 "+1', ctx())).toEqual({ kind: 'value', value: 16 });
    expect(evaluateFormula('"-.5"*2', ctx())).toEqual({ kind: 'value', value: -1 });
    for (const f of ['"abc"+1', '""+1', '-"abc"', 'ROUND("x",0)']) {
      expect(evaluateFormula(f, ctx()), f).toMatchObject({ kind: 'error', code: '#VALUE!' });
    }
    expect(evaluateFormula('"1x"+1', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
    // Text with a digit may be a locale number, date or percent spelling.
    for (const f of ['"50%"+0', '"1,000"+0', '"2024/1/1"+0']) {
      expect(evaluateFormula(f, ctx()), f).toEqual({ kind: 'unsupported', reason: 'textToNumber' });
    }
    // A text cell must not read as 0 and make the rule match.
    const c = ctx({ cells: [textCell(1, 1, 'pending')] });
    expect(evalFormulaToBool('A1+0=0', c)).toBe(false);
  });

  it('keeps the arithmetic #VALUE! rule out of comparison operands', () => {
    // Comparison coercion is unchanged by the strict arithmetic conversion; a
    // digit-led text cell must still equal the identical text.
    const c = ctx({ cells: [textCell(1, 1, '2024 Q1')] });
    expect(evaluateFormula('A1="2024 Q1"', c)).toEqual({ kind: 'value', value: true });
  });
});


describe('existing ROUND numeric semantics', () => {
  it('ROUND rounds the decimal digits of x half away from zero (§18.17.7.278)', () => {
    const round = (f: string) => evaluateFormula(f, ctx());
    // The standard's own examples.
    expect(round('ROUND(2.15,1)')).toEqual({ kind: 'value', value: 2.2 });
    expect(round('ROUND(2.149,1)')).toEqual({ kind: 'value', value: 2.1 });
    expect(round('ROUND(-1.475,2)')).toEqual({ kind: 'value', value: -1.48 });
    expect(round('ROUND(21.5,-1)')).toEqual({ kind: 'value', value: 20 });
    // A negative tie rounds away from zero (Math.round gives -2).
    expect(round('ROUND(-2.5,0)')).toEqual({ kind: 'value', value: -3 });
    // A written 5 is a tie even when its binary product falls below it.
    expect(round('ROUND(1.005,2)')).toEqual({ kind: 'value', value: 1.01 });
    // Exponent-form magnitudes and out-of-range digit counts stay finite.
    expect(round('ROUND(1.5E-7,7)')).toEqual({ kind: 'value', value: 2e-7 });
    expect(round('ROUND(1.5,400)')).toEqual({ kind: 'value', value: 1.5 });
    expect(round('ROUND(123,-400)')).toEqual({ kind: 'value', value: 0 });
  });

  it('ROUND reports unrepresentable numbers and fractional digit counts', () => {
    const round = (f: string) => evaluateFormula(f, ctx());
    // §18.17.3 #NUM! range error: the rounded maximum double overflows.
    expect(round('ROUND(1.7976931348623157E308,-308)')).toMatchObject({ kind: 'error' });
    // An overflowed or NaN operand is not a number Excel can hold.
    expect(round('ROUND(1E308*10,0)')).toMatchObject({ kind: 'error' });
    expect(round('ROUND(1.5,1E308*10-1E308*10)')).toMatchObject({ kind: 'error' });
    // Excel truncates a fractional num_digits (observed for ROUNDUP and TRUNC).
    expect(round('ROUND(1.25,1.5)')).toEqual({ kind: 'value', value: 1.3 });
  });
});

describe('typed numeric failures in existing error predicates', () => {
  it('supports error predicates and IFERROR around numeric coercion', () => {
    expect(evaluateFormula('ISERROR("x"+1)', ctx())).toEqual({ kind: 'value', value: true });
    expect(evaluateFormula('ISNA("x"+1)', ctx())).toEqual({ kind: 'value', value: false });
    expect(evaluateFormula('IFERROR(ROUND(1E308*10,0),7)', ctx())).toEqual({ kind: 'value', value: 7 });
  });
});

describe('decimal ROUND conversion stability', () => {
  it('preserves an operand when the requested precision discards no written digit', () => {
    // Excel keeps 15 significant digits of a written number.
    for (const [n, places, kept] of [[9.320345665328205, 18, 9.3203456653282], [4.1432000626809895, 25, 4.14320006268098], [1.25, 18, 1.25]]) {
      expect(evaluateFormula(`ROUND(${n},${places})`, ctx())).toEqual({ kind: 'value', value: kept });
    }
  });
  it('carries decimal digits without an intermediate floating-point shift', () => {
    expect(evaluateFormula('ROUND(9.995,2)', ctx())).toEqual({ kind: 'value', value: 10 });
    expect(evaluateFormula('ROUND(5.71185518056155,13)', ctx())).toEqual({ kind: 'value', value: 5.7118551805616 });
    expect(evaluateFormula('ROUND(23.5453296685595,13)', ctx())).toEqual({ kind: 'value', value: 23.5453296685595 });
    expect(evaluateFormula('ROUND(-0.0005,3)', ctx())).toEqual({ kind: 'value', value: -0.001 });
    // A rounded result below 2.2251E-308 has no established Excel value.
    expect(evaluateFormula('ROUND(4.9406564584124654E-324,323)', ctx())).toEqual({ kind: 'unsupported', reason: 'numericTolerance' });
  });
});
