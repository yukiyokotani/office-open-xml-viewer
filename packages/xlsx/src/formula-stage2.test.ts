import { describe, expect, it } from 'vitest';
import { beginCfPass, compileCf, evaluateCf } from './conditional-format.js';
import { createFormulaWorkBudget, evaluateFormula, formulaEvaluationToBool } from './formula.js';
import type { Cell, CellValue, Dxf, Worksheet } from './types.js';

// Stage 2 of #1547: specified comparison, coercion and criteria semantics,
// the *IFS functions, IFS, AND/OR, SEARCH wildcards and the render budget.

const at = (row: number, col: number, value: CellValue): Cell => ({ row, col, value, styleIndex: 0 });
const n = (row: number, col: number, number: number) => at(row, col, { type: 'number', number });
const t = (row: number, col: number, text: string) => at(row, col, { type: 'text', text });
const b = (row: number, col: number, bool: boolean) => at(row, col, { type: 'bool', bool });
const e = (row: number, col: number, error: string) => at(row, col, { type: 'error', error });

function ctx(cells: Cell[] = []) {
  return {
    row: 1, col: 1, anchorRow: 1, anchorCol: 1, depth: 0,
    cellIndex: new Map(cells.map(cell => [`${cell.row}:${cell.col}`, cell])),
    definedNames: new Map(),
  };
}

const value = (v: unknown) => ({ kind: 'value', value: v });
const unsupported = { kind: 'unsupported' };
const evalIn = (cells: Cell[]) => (formula: string) => evaluateFormula(formula, ctx(cells));
const codeIn = (cells: Cell[]) => (formula: string) => evaluateFormula.withErrorCode(formula, ctx(cells));

describe('comparison operators', () => {
  // A1=2, A2="2", A3=TRUE, A4 blank, A5="Straße", A6="ÉCOLE", A7="a b".
  const ev = evalIn([n(1, 1, 2), t(2, 1, '2'), b(3, 1, true), t(5, 1, 'Straße'), t(6, 1, 'ÉCOLE'), t(7, 1, 'a b')]);

  it.each([
    ['A1=A2', false], ['A1<>A2', true], ['A3=1', false], ['A3<>1', true], ['"TRUE"=A3', false],
    ['A4=0', true], ['A4=""', true], ['A4=FALSE', true], ['A4=A4', true], ['A4<1', true],
    ['"abc"="ABC"', true], ['"abc"<>"ABC"', false], ['A6="école"', true],
    ['"a"<"B"', true], ['"Zeta"<"alpha"', false], ['"10"<"9"', true], ['"9"<"A"', true],
    ['TRUE>FALSE', true], ['1<2', true],
    // Numbers precede text and text the logicals (§18.17.7.204).
    ['A1<A2', true], ['A3>1', true], ['"a">1', true], ['""<1', false], ['A2<A3', true],
    // A blank orders as empty text, before any other.
    ['A4<"0"', true], ['A7>A4', true],
  ] as const)('%s', (formula, expected) => {
    expect(ev(formula)).toEqual(value(expected));
  });

  it.each([
    // Undocumented case mappings and orders with punctuation or spaces.
    'A5="STRASSE"', '"ς"="Σ"', 'A7<"ab"', '"a-b">"a"', '"é"<"f"',
    // Compatibility capitals that share a lowering with another letter
    // (Kelvin, Ohm and angstrom signs) and the long s.
    '"\u212a"="k"', '"\u2126"="\u03c9"', '"\u212b"="\u00e5"', '"\u017f"="s"',
    'ISNUMBER(SEARCH("k","\u212a"))',
  ])('%s is unsupported', (formula) => {
    expect(ev(formula)).toEqual(unsupported);
  });

  it('keeps an unordered intermediate unequal to everything', () => {
    expect(evaluateFormula('ROUNDDOWN(1,400)=0', ctx())).toEqual(value(false));
    expect(evaluateFormula('ROUNDUP(1,400)>=1', ctx())).toEqual(value(false));
    expect(evaluateFormula('ROUNDUP(1,400)<>1', ctx())).toEqual(value(true));
  });

  it('propagates an error operand', () => {
    expect(codeIn([e(1, 1, '#N/A')])('A1=1')).toEqual({ kind: 'error', code: '#N/A' });
  });
});

describe('text to logical', () => {
  const ev = evalIn([t(1, 1, 'pending'), t(2, 1, 'True')]);

  it('reads only the logical constant spellings', () => {
    expect(ev('IF(A2,1,2)')).toEqual(value(1));
    expect(ev('NOT("false")')).toEqual(value(true));
    expect(ev('IF(A1,1,2)')).toEqual(unsupported);
    expect(ev('NOT("")')).toEqual(unsupported);
  });

  it('does not apply a rule whose result is other text', () => {
    const result = ev('A1');
    expect(result).toEqual(value('pending'));
    expect(formulaEvaluationToBool(result)).toBe(false);
    expect(formulaEvaluationToBool(ev('A2'))).toBe(true);
  });
});

describe('number to text', () => {
  it.each([
    ['0.1+0.2&""', '0.3'], ['1/3&""', '0.333333333333333'], ['2/3&""', '0.666666666666667'],
    ['123456789012345&""', '123456789012345'], ['0.000001&""', '0.000001'], ['-1.5&"x"', '-1.5x'],
    ['LEN(0.1+0.2)', 3], ['CONCATENATE(1/3)', '0.333333333333333'],
  ] as const)('%s', (formula, expected) => {
    expect(evaluateFormula(formula, ctx())).toEqual(value(expected));
  });

  it.each(['1E15&""', '1E21&""', '1E-7&""', '-1E16&""', 'LEN(POWER(2,60))'])('%s is unsupported', (formula) => {
    expect(evaluateFormula(formula, ctx())).toEqual(unsupported);
  });
});

describe('criteria', () => {
  // A1:A8 = "apples", "oranges", "grapes", "melons", 10, "a*c", TRUE, blank;
  // B1:B8 = 3, 10, 7, 10, "10", "x", #N/A, blank.
  const cells = [
    t(1, 1, 'apples'), t(2, 1, 'oranges'), t(3, 1, 'grapes'), t(4, 1, 'melons'), n(5, 1, 10), t(6, 1, 'a*c'), b(7, 1, true),
    n(1, 2, 3), n(2, 2, 10), n(3, 2, 7), n(4, 2, 10), t(5, 2, '10'), t(6, 2, 'x'), e(7, 2, '#N/A'),
  ];
  const ev = evalIn(cells);

  // ECMA-376 §18.17.7.55 examples.
  it.each([
    ['COUNTIF(B1:B4,"=10")', 2], ['COUNTIF(B1:B4,">5")', 3], ['COUNTIF(B1:B4,"<>10")', 2],
    ['COUNTIF(A1:A4,"*es")', 3], ['COUNTIF(A1:A4,"??a*")', 2], ['COUNTIF(A1:A4,"*l*")', 2],
  ] as const)('specification example %s', (formula, expected) => {
    expect(ev(formula)).toEqual(value(expected));
  });

  it.each([
    ['COUNTIF(A1:A6,"APPLES")', 1], ['COUNTIF(A1:A6,"a~*c")', 1], ['COUNTIF(A1:A6,"a*c")', 1],
    ['COUNTIF(A1:A6,"*")', 5], ['COUNTIF(A1:A6,"?????")', 0], ['COUNTIF(A1:A6,"<>*es")', 3],
    ['COUNTIF(A1:A4,">M")', 2], ['COUNTIF(A1:A4,"<=grapes")', 2],
    ['COUNTIF(B1:B4,10)', 2], ['COUNTIF(A1:A6,"x?")', 0],
    // Blank, text and error cells are not a number; only <> matches them.
    ['COUNTIF(B6:B8,"<>5")', 3], ['COUNTIF(B6:B8,"<5")', 0],
    // An error code as written, and the logical spellings as written.
    ['COUNTIF(B1:B7,"#N/A")', 1], ['COUNTIF(A7:A8,"TRUE")', 1], ['COUNTIF(A7:A8,TRUE)', 1],
    ['SUMIF(A1:A4,"*es",B1:B4)', 20], ['AVERAGEIF(B1:B4,">5")', 9],
  ] as const)('%s', (formula, expected) => {
    expect(ev(formula)).toEqual(value(expected));
  });

  it.each([
    // Numeric text against a numeric criterion.
    'COUNTIF(B1:B5,"=10")', 'COUNTIF(B5,">1")',
    // A logical against an ordered number criterion, or another spelling.
    'COUNTIF(A7,">0")', 'COUNTIF(A7,"true")', 'COUNTIF(B7,"#n/a")', 'COUNTIF(A1:A7,"<m")',
    // Locale-dependent operands, a stray tilde, and long criteria.
    'COUNTIF(B1:B4,"5%")', 'COUNTIF(B1:B4,">1,000")', 'COUNTIF(B1:B4,"1/2/2024")',
    'COUNTIF(A1:A4,"a~b")', 'COUNTIF(A1:A4,"a~")', `COUNTIF(A1:A4,"${'x'.repeat(256)}")`,
    // An empty-cell criterion for COUNTIF/SUMIF.
    'COUNTIF(B1:B4,A8)', 'SUMIF(B1:B4,A8)',
    // A non-ASCII case mapping that changes length.
    'COUNTIF(A1:A4,"ß")',
  ])('%s is unsupported', (formula) => {
    expect(ev(formula)).toEqual(unsupported);
  });

  it('limits the criterion, not the cell values, to 255 characters', () => {
    expect(evalIn([t(1, 1, 'a'.repeat(256))])('COUNTIF(A1,"<>x")')).toEqual(value(1));
    expect(evalIn([t(1, 1, 'a'.repeat(256))])('COUNTIF(A1,"a*")')).toEqual(value(1));
  });

  it('leaves a matched text AVERAGEIF target unsupported', () => {
    expect(evalIn([t(1, 1, 'apples')])('AVERAGEIF(A1,"a*")')).toEqual(unsupported);
  });

  it('reads an empty AVERAGEIF criterion as 0 and ignores logical and empty cells', () => {
    const ev2 = evalIn([n(1, 1, 0), n(2, 1, 5), n(1, 2, 4), n(2, 2, 6)]);
    expect(ev2('AVERAGEIF(A1:A2,C1,B1:B2)')).toEqual(value(4));
    const ev3 = evalIn([b(1, 1, true), n(2, 1, 5), n(1, 2, 4), n(2, 2, 6)]);
    // A1 (TRUE) and A3 (blank) are ignored; only A2 is tested.
    expect(ev3('AVERAGEIF(A1:A3,"<>5",B1:B3)')).toEqual({ kind: 'error' });
    expect(evalIn([b(1, 1, true), n(2, 1, 6), n(1, 2, 100), n(2, 2, 20)])('AVERAGEIF(A1:A2,"<>5",B1:B2)')).toEqual(value(20));
    expect(ev3('AVERAGEIF(A1:A2,5,B1:B2)')).toEqual(value(6));
  });
});

describe('COUNTIFS, SUMIFS, AVERAGEIFS, MAXIFS, MINIFS', () => {
  // ECMA-376 §18.17.7.21 data: B2:D5 quiz grades.
  const grades = [
    n(2, 2, 75), n(2, 3, 85), n(2, 4, 87),
    n(3, 2, 94), n(3, 3, 80), n(3, 4, 88),
    n(4, 2, 86), n(4, 3, 93), t(4, 4, 'Incomplete'),
    t(5, 2, 'Incomplete'), n(5, 3, 75), n(5, 4, 75),
  ];
  const ev = evalIn(grades);

  it.each([
    ['AVERAGEIFS(B2:B5,B2:B5,">70",B2:B5,"<90")', 80.5],
    ['AVERAGEIFS(D2:D5,D2:D5,"<>Incomplete",D2:D5,">80")', 87.5],
    ['COUNTIFS(B2:B5,">80",C2:C5,">=80")', 2],
    ['COUNTIFS(D2:D5,"incomplete")', 1],
    ['SUMIFS(C2:C5,B2:B5,">80")', 173],
    ['SUMIFS(D2:D5,C2:C5,">=80")', 175],
    ['_xlfn.MAXIFS(C2:C5,B2:B5,">80")', 93],
    ['_xlfn.MINIFS(C2:C5,B2:B5,">80")', 80],
    ['MAXIFS(C2:C5,B2:B5,">100")', 0],
    ['MINIFS(C2:C5,B2:B5,"<>x",D2:D5,"<>Incomplete")', 75],
  ] as const)('%s', (formula, expected) => {
    expect(ev(formula)).toEqual(value(expected));
  });

  it('reports #VALUE! for MAXIFS/MINIFS ranges of different shapes', () => {
    expect(codeIn(grades)('MAXIFS(C2:C5,B2:B4,">1")')).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(codeIn(grades)('MINIFS(C2:C5,B2:B5,">1",C2:D2,">1")')).toEqual({ kind: 'error', code: '#VALUE!' });
  });

  it('reports #DIV/0! when AVERAGEIFS matches no number', () => {
    expect(codeIn(grades)('AVERAGEIFS(B2:B5,B2:B5,">100")')).toEqual({ kind: 'error', code: '#DIV/0!' });
  });

  it.each([
    // Shapes Microsoft and ECMA-376 disagree on, computed ranges.
    'COUNTIFS(B2:B5,">1",C2:C4,">1")', 'SUMIFS(C2:D5,B2:B5,">1")', 'COUNTIFS(IF(TRUE,B2:B5),">1")',
    // Matched text in an AVERAGEIFS target, logical targets.
    'AVERAGEIFS(D2:D5,B2:B5,">80")', 'SUMIFS(A1:A2,B2:B3,">1")',
    // The empty-as-0 reading of a criteria range changes the result.
    'COUNTIFS(A2:A5,"<1")', 'COUNTIFS(A2:A5,"")',
    // A matched empty target that could be read as 0 in MAXIFS.
    'MAXIFS(E2:E3,B2:B3,">1",B2:B3,"<>75")',
  ])('%s is unsupported', (formula) => {
    const cells = [...grades, b(1, 1, true), b(2, 1, false)];
    if (formula.startsWith('SUMIFS(A1')) {
      expect(evalIn([n(2, 2, 5), n(3, 2, 6), b(1, 1, true), b(2, 1, false)])(formula)).toEqual(unsupported);
      return;
    }
    if (formula.startsWith('MAXIFS(E2')) {
      expect(evalIn([n(2, 2, 5), n(3, 2, 6), n(3, 5, -4)])(formula)).toEqual(unsupported);
      return;
    }
    expect(evalIn(cells)(formula)).toEqual(unsupported);
  });

  it('keeps a result both readings of empty criteria cells agree on', () => {
    expect(ev('COUNTIFS(A2:A5,">5")')).toEqual(value(0));
    expect(ev('COUNTIFS(A2:A5,"<>5")')).toEqual(value(4));
    // An empty criterion cell reads as 0.
    expect(evalIn([n(1, 1, 0), n(2, 1, 1)])('COUNTIFS(A1:A2,C1)')).toEqual(value(1));
  });

  it('requires criteria pairs', () => {
    expect(ev('COUNTIFS(B2:B5)')).toEqual({ kind: 'invalid' });
    expect(ev('SUMIFS(B2:B5,B2:B5)')).toEqual({ kind: 'invalid' });
    expect(ev('AVERAGEIFS(B2:B5,B2:B5,">1",C2:C5)')).toEqual({ kind: 'invalid' });
  });
});

describe('IFS', () => {
  const ev = evalIn([n(1, 1, 5), e(2, 1, '#N/A'), t(3, 1, 'yes')]);
  const code = codeIn([n(1, 1, 5), e(2, 1, '#N/A'), t(3, 1, 'yes')]);

  it('returns the value of the first TRUE condition, else #N/A', () => {
    expect(ev('IFS(A1>9,1,A1>4,2,TRUE,3)')).toEqual(value(2));
    expect(ev('_xlfn.IFS(FALSE,1,TRUE,A1)')).toEqual(value(5));
    expect(code('IFS(FALSE,1)')).toEqual({ kind: 'error', code: '#N/A' });
    expect(ev('IFS(TRUE,A2)')).toEqual({ kind: 'error' });
  });

  it('reports the error of a condition reached first and #VALUE! for text', () => {
    expect(code('IFS(A2,1,TRUE,2)')).toEqual({ kind: 'error', code: '#N/A' });
    expect(code('IFS(A3,1,TRUE,2)')).toEqual({ kind: 'error', code: '#VALUE!' });
  });

  it('keeps the error of a selected range', () => {
    expect(evalIn([n(1, 1, 1), e(2, 1, '#N/A')])('ISNUMBER(IFS(TRUE,A1:A2))')).toEqual(value(false));
  });

  it.each([
    'IFS(1,1)', 'IFS(B1,1,TRUE,2)', 'IFS("TRUE",1)', 'IFS(A1:A2,1)',
    'IFS(TRUE,1,A2,2)', 'IFS(FALSE,1/0,TRUE,2)',
  ])('%s is unsupported', (formula) => {
    expect(ev(formula)).toEqual(unsupported);
  });
});

describe('AND and OR', () => {
  // A1 TRUE, A2 "text", A3 blank, A4 10, A5 FALSE.
  const ev = evalIn([b(1, 1, true), t(2, 1, 'text'), n(4, 1, 10), b(5, 1, false)]);
  const code = codeIn([b(1, 1, true), t(2, 1, 'text'), n(4, 1, 10), b(5, 1, false)]);

  it.each([
    ['AND(TRUE)', true], ['AND(TRUE,FALSE)', false], ['AND(10>5,3=1+2,5)', true],
    ['AND(A1:A4)', true], ['AND(A1,A2,A3)', true], ['OR(A2:A3,A5)', false], ['OR(A1:A5)', true],
  ] as const)('%s', (formula, expected) => {
    expect(ev(formula)).toEqual(value(expected));
  });

  it('evaluates every AND/OR argument before an error decides', () => {
    expect(evaluateFormula('ISERROR(AND(#N/A,LEN(1E15)))', ctx())).toEqual(unsupported);
  });

  it('propagates IFS condition errors through ROWS', () => {
    expect(evaluateFormula.withErrorCode('ROWS(IFS("pending",A1:A2,TRUE,A1))', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
  });

  it('is #VALUE! without a logical value and unsupported for direct text', () => {
    expect(code('AND(A2:A3)')).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(code('OR(A2)')).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(ev('AND(TRUE,"text")')).toEqual(unsupported);
  });
});

describe('SEARCH wildcards', () => {
  it.each([
    ['SEARCH("de","abcdEF")', 4], ['SEARCH("?c*e","abcdEF")', 2], ['SEARCH("~?","a?b")', 2],
    ['SEARCH("~*","a*b")', 2], ['SEARCH("~~","a~b")', 2], ['SEARCH("b*","abcb",3)', 4],
    ['SEARCH("*","abc",2)', 2], ['SEARCH("B?","abcb")', 2],
  ] as const)('%s', (formula, expected) => {
    expect(evaluateFormula(formula, ctx())).toEqual(value(expected));
  });

  it.each(['SEARCH("b?","abcb",4)', 'SEARCH("x*","abc")'])('%s is #VALUE!', (formula) => {
    expect(evaluateFormula.withErrorCode(formula, ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
  });

  it('does not match past the end of the text', () => {
    expect(evaluateFormula('SEARCH("*?","a",3.1)', ctx())).toEqual(unsupported);
    expect(evaluateFormula('SEARCH("*","a",2.1)', ctx())).toEqual(unsupported);
  });

  it('starts at the first occurrence of the text before the first star', () => {
    expect(evaluateFormula('SEARCH("ab*c","aab abc")', ctx())).toEqual(value(2));
    expect(evaluateFormula('SEARCH("a?c*z","abd abc xz")', ctx())).toEqual(value(5));
    expect(evaluateFormula.withErrorCode('SEARCH("ab*z","ab ab ab")', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
  });

  it('bounds one wildcard evaluation linearly, whatever the pass budget', () => {
    const c = ctx([t(1, 1, 'a'.repeat(4000))]);
    const start = performance.now();
    for (let i = 0; i < 100; i++) {
      expect(evaluateFormula.withErrorCode(`SEARCH("${'a*'.repeat(30)}b",A1)`, c)).toEqual({ kind: 'error', code: '#VALUE!' });
      expect(evaluateFormula(`COUNTIF(A1,"${'*a'.repeat(30)}b")`, c)).toEqual(value(0));
    }
    expect(performance.now() - start).toBeLessThan(1000);
  });

  it.each(['SEARCH("~a","abc")', 'SEARCH("i","İ")', 'SEARCH("?","😀")'])('%s is unsupported', (formula) => {
    expect(evaluateFormula(formula, ctx())).toEqual(unsupported);
  });
});

describe('render-wide work budget', () => {
  const cells = Array.from({ length: 4000 }, (_, i) => n(i + 1, 1, i));

  it('leaves a formula unsupported once the shared budget is spent', () => {
    const budget = createFormulaWorkBudget(10_000);
    const c = { ...ctx(cells), budget };
    expect(evaluateFormula('COUNTIF($A$1:$A$4000,">"&5+B1)>0', c)).toEqual(value(true));
    expect(evaluateFormula('COUNTIF($A$1:$A$4000,">"&5+B1)>0', c)).toEqual(value(true));
    expect(evaluateFormula('COUNTIF($A$1:$A$4000,">"&5+B1)>0', c)).toEqual(unsupported);
    expect(evaluateFormula('TRUE', c)).toEqual(unsupported);
  });

  it('validates an ordered text criterion once, not per cell', () => {
    const c = { ...ctx(Array.from({ length: 4000 }, (_, i) => t(i + 1, 1, ''))), budget: createFormulaWorkBudget(1 << 23) };
    const criterion = `<${'A'.repeat(254)}`;
    const start = performance.now();
    for (let i = 0; i < 50; i++) {
      expect(evaluateFormula(`COUNTIF($A$1:$A$4000,"${criterion}")`, c)).toEqual(value(4000));
    }
    expect(performance.now() - start).toBeLessThan(2000);
    expect(evaluateFormula(`COUNTIF($A$1:$A$4000,"${criterion}")`, ctx(Array.from({ length: 4000 }, (_, i) => t(i + 1, 1, ''))))).toEqual(value(4000));
  });

  it('compares a long cached error string by length before folding', () => {
    const code = '#' + 'X'.repeat(32_000);
    expect(evalIn([e(1, 1, code)])('COUNTIF(A1,"#n/a")')).toEqual(value(0));
  });

  it('classifies a cell text for a numeric criterion from a bounded prefix', () => {
    const c = ctx(Array.from({ length: 1000 }, (_, i) => t(i + 1, 1, 'x' + '1'.repeat(32_000) + i)));
    const start = performance.now();
    for (let i = 0; i < 30; i++) {
      expect(evaluateFormula('COUNTIF($A$1:$A$1000,1+B1)=0', c)).toEqual(value(true));
    }
    expect(performance.now() - start).toBeLessThan(500);
    // A long text that could still be a number is not settled.
    expect(evalIn([t(1, 1, '1'.repeat(32_000) + 'x')])('COUNTIF(A1,1)')).toEqual(value(0));
    expect(evalIn([t(1, 1, '1'.repeat(16_000) + 'x' + '1'.repeat(16_000))])('COUNTIF(A1,1)')).toEqual(unsupported);
    // Up to 64 characters are classified whole; beyond that, from 32 at each end.
    expect(evalIn([t(1, 1, '1'.repeat(30) + 'x' + '1'.repeat(33))])('COUNTIF(A1,1)')).toEqual(value(0));
    expect(evalIn([t(1, 1, '1'.repeat(32) + 'x' + '1'.repeat(32))])('COUNTIF(A1,1)')).toEqual(unsupported);
    expect(evalIn([t(1, 1, '1'.repeat(65))])('COUNTIF(A1,1)')).toEqual(unsupported);
    expect(evalIn([t(1, 1, '1'.repeat(64) + 'x')])('COUNTIF(A1,1)')).toEqual(value(0));
  });

  it('never refunds the budget from SEARCH past the end of empty text', () => {
    const budget = createFormulaWorkBudget(100);
    expect(evaluateFormula.withErrorCode('SEARCH("*","",10000)', { ...ctx(), budget })).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(budget.remaining).toBeLessThanOrEqual(100);
    expect(evaluateFormula.withErrorCode('SEARCH("*","")', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(evaluateFormula.withErrorCode('SEARCH("*","abc",4)', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
  });

  it('charges the steps of a long near-matching head and a long suffix', () => {
    const near = 'ab'.repeat(2000);
    const spent = (formula: string, text = near) => {
      const budget = createFormulaWorkBudget(1 << 20);
      evaluateFormula(formula, { ...ctx([t(1, 1, text)]), budget });
      return (1 << 20) - budget.remaining;
    };
    // The same formula shape with a head or suffix that fails at once
    // isolates the step debit of the scan and of the matcher (both below
    // their local step limit).
    const head = `${'ab'.repeat(5)}c*`;
    expect(spent(`ISERROR(SEARCH("${head}",A1))`) - spent(`ISERROR(SEARCH("${'zb'.repeat(5)}c*",A1))`)).toBeGreaterThan(4 * near.length);
    const bs = 'b'.repeat(4000);
    const suffix = `b*${'b'.repeat(5)}c`;
    expect(spent(`ISERROR(SEARCH("${suffix}",A1))`, bs) - spent(`ISERROR(SEARCH("b*z${'b'.repeat(4)}c",A1))`, bs)).toBeGreaterThan(4 * bs.length);
  });

  it('charges a numeric criterion the same on every evaluation', () => {
    const c = ctx(Array.from({ length: 128 }, (_, i) => t(i + 1, 1, 'x'.repeat(510) + i + 'y')));
    const spent = () => {
      const budget = createFormulaWorkBudget(1 << 24);
      expect(evaluateFormula('COUNTIF($A$1:$A$128,1+B1)=0', { ...c, budget })).toEqual(value(true));
      return (1 << 24) - budget.remaining;
    };
    const first = spent();
    expect(spent()).toBe(first);
    expect(evaluateFormula('COUNTIF(A1,1)', ctx([t(1, 1, '1'.repeat(63) + '2')]))).toEqual(unsupported);
    expect(evaluateFormula('COUNTIF(A1,1)', ctx([t(1, 1, '1'.repeat(1000))]))).toEqual(unsupported);
  });

  it('stops a wildcard scan at the remaining budget', () => {
    const budget = createFormulaWorkBudget(40_000);
    const start = performance.now();
    expect(evaluateFormula(`SEARCH("${'b'.repeat(5)}c*",A1)`, { ...ctx([t(1, 1, 'b'.repeat(32_000))]), budget })).toEqual(unsupported);
    expect(budget.remaining).toBeGreaterThanOrEqual(-1);
    expect(performance.now() - start).toBeLessThan(50);
  });

  it('orders mixed-case cell text with the native fold', () => {
    const cells = Array.from({ length: 4 }, (_, i) => t(i + 1, 1, i % 2 ? 'Ab' : 'aB'));
    expect(evalIn(cells)('COUNTIF($A$1:$A$4,"<z")')).toEqual(value(4));
    expect(evalIn(cells)('COUNTIF($A$1:$A$4,">AB")')).toEqual(value(0));
  });

  it('charges and limits CONCAT output', () => {
    const big = 'x'.repeat(16_384);
    const cells = [t(1, 1, big), t(2, 1, big)];
    expect(evaluateFormula.withErrorCode('_xlfn.CONCAT(A1:A2)', ctx(cells))).toEqual({ kind: 'error', code: '#VALUE!' });
    const budget = createFormulaWorkBudget(20_000);
    expect(evaluateFormula('LEN(CONCATENATE(A1,A2))', { ...ctx(cells), budget })).toEqual(unsupported);
  });

  it('collapses consecutive stars', () => {
    expect(evaluateFormula('SEARCH("a***b","xaYYb")', ctx())).toEqual(value(2));
  });

  it('parses nothing once the budget is spent', () => {
    const budget = createFormulaWorkBudget(0);
    expect(evaluateFormula('UNKNOWN(', { ...ctx(), budget })).toEqual(unsupported);
  });

  it('charges wildcard matching to the shared budget', () => {
    const long = 'a'.repeat(4000);
    const c = { ...ctx([t(1, 1, long)]), budget: createFormulaWorkBudget(20_000) };
    for (let i = 0; i < 3; i++) evaluateFormula(`ISERROR(SEARCH("${'a*'.repeat(30)}b",A1))`, c);
    expect(evaluateFormula(`ISERROR(SEARCH("${'a*'.repeat(30)}b",A1))`, c)).toEqual(unsupported);
  });

  it('gives each render pass a fresh budget', () => {
    const dxf: Dxf = { font: null, fill: { patternType: 'solid', fgColor: '#FF0000', bgColor: '#FF0000' }, border: null };
    const ws: Worksheet = {
      name: 'Sheet1', rows: cells.map(c => ({ index: c.row, height: null, cells: [c] })),
      colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
      mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
      conditionalFormats: [{
        sqref: [{ top: 1, left: 2, bottom: 4000, right: 2 }],
        rules: [{ type: 'expression', formula: 'COUNTIF($A$1:$A$4000,">-1"&C1)=4000', dxfId: 0, priority: 1, stopIfTrue: false }],
      }],
    };
    const cf = compileCf(ws);
    const paint = (row: number) => evaluateCf(undefined, row, 2, cf, [dxf]).fill?.fgColor;
    beginCfPass(cf);
    expect(paint(1)).toBe('#FF0000');
    // A pass that has spent its budget leaves the rule unapplied...
    cf.formulaBudget.remaining = 5_000;
    expect(paint(2)).toBe('#FF0000');
    expect(paint(3)).toBeUndefined();
    // ...and the next pass evaluates it again.
    beginCfPass(cf);
    expect(paint(3)).toBe('#FF0000');
  });
});
