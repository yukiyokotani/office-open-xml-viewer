import { describe, expect, it } from 'vitest';
import { formulaEvaluationToBool } from './formula.js';
import { evaluateFormula } from './formula-fixture.js';
import type { Cell, CellValue } from './types.js';

// Stage 2 of #1547: specified comparison, coercion and criteria semantics,
// the *IFS functions, IFS, AND/OR, and SEARCH wildcards.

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
    // Orders with punctuation, spaces, accents and other scripts.
    ['A7<"ab"', true], ['"a-b">"a"', true], ['"é"<"f"', true], ['"é">"e"', true], ['"山"<"z"', false],
    // A character without a partner of its own in the other case equals only itself.
    ['A5="STRASSE"', false], ['A5="straße"', true], ['"ΟΔΟς"="οδος"', true], ['"ς"="Σ"', false], ['"İx"="İX"', true],
    // Compatibility capitals that share a lowering with another letter
    // (Kelvin, Ohm and angstrom signs) and the long s.
    ['"\u212a"="k"', false], ['"\u2126"="\u03c9"', false], ['"\u212b"="\u00e5"', false], ['"\u017f"="s"', false],
    ['ISNUMBER(SEARCH("k","\u212a"))', false], ['SEARCH("X","İx")', 2],
  ] as const)('%s with other than plain letters', (formula, expected) => {
    expect(ev(formula)).toEqual(value(expected));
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
    // Only `=` reads a text that spells a number.
    ['COUNTIF(B1:B5,"=10")', 3], ['COUNTIF(B1:B5,10)', 3], ['COUNTIF(B1:B5,"<>10")', 3], ['COUNTIF(B1:B5,">1")', 4],
    ['SUMIF(B1:B5,10)', 20], ['SUMIF(B1:B5,"10",B1:B5)', 20], ['AVERAGEIF(B4:B5,10,B1)', 6.5],
    ['COUNTIFS(B1:B5,10)', 3], ['SUMIFS(B1:B5,B1:B5,"10")', 20], ['_xlfn.MAXIFS(B1:B4,B2:B5,10)', 10],
    // MATCH does not.
    ['MATCH("10",B1:B5,0)', 5], ['MATCH(10,B5:B5,0)', '#N/A'],
  ] as const)('reads numeric text in %s', (formula, expected) => {
    expect(codeIn(cells)(formula)).toEqual(expected === '#N/A' ? { kind: 'error', code: expected } : value(expected));
  });

  it('counts the spellings of a number together, through the index and in a scan', () => {
    const texts = ['7', '07', '7.0', ' 7', '70E-1', '8', 'x7', '1234567890123456', '1234567890123457', '1234567890123400', ''];
    const count = evalIn([...texts.map((text, i) => t(i + 1, 1, text)), n(12, 1, 7), n(13, 1, 8)]);
    for (const area of ['A1:A20', 'IF(TRUE,A1:A20)']) {
      for (const [criterion, expected] of [
        ['A1', 6], ['A12', 6], ['"=7"', 6], ['"<>7"', 19], ['A6', 2], ['"x7"', 1], ['">7"', 1],
        // 15 digits are significant.
        ['A8', 2], ['A10', 1], ['""', 8], ['"="', 7], ['"<>"', 13],
      ] as const) expect([area, criterion, count(`COUNTIF(${area},${criterion})`)]).toEqual([area, criterion, value(expected)]);
    }
  });

  it.each(['1/2/2024', '5%', '1,234', '$7', '555-1234', '1'.repeat(70), 'Straße', '山田'])('finds duplicates of %s', (text) => {
    const cells = [t(1, 1, text), n(2, 1, 7), t(3, 1, text), t(4, 1, '3/4/2024'), t(5, 1, '7'), n(1, 2, 1), n(3, 2, 3)];
    const code = codeIn(cells);
    for (const area of ['A1:A9', 'IF(TRUE,A1:A9)']) {
      for (const [formula, expected] of [
        [`COUNTIF(${area},A1)`, 2], [`COUNTIF(${area},"${text}")`, 2], [`COUNTIF(${area},"="&A1)`, 2], [`COUNTIF(${area},"<>"&A1)`, /^[\d,%]+$/u.test(text) ? 9 : 7],
        [`COUNTIF(${area},7)`, 2], [`COUNTIF(${area},">6")`, 1], [`SUMIF(${area},A1,B1:B9)`, 4], [`AVERAGEIF(${area},A1,B1:B9)`, 2],
      ] as const) expect([formula, code(formula)]).toEqual([formula, value(expected)]);
    }
    expect(code('COUNTIFS(A1:A9,A1)')).toEqual(value(2));
    expect(code('SUMIFS(B1:B9,A1:A9,A1)')).toEqual(value(4));
    expect(code('MATCH(A1,A2:A9,0)')).toEqual(value(2));
  });

  it.each([
    // An empty cell as a criterion is 0.
    ['COUNTIF(B1:B4,A8)', 0], ['SUMIF(B1:B4,A8)', 0],
    // A logical or an error in any case; an order ignores cells of another type.
    ['COUNTIF(A7,"true")', 1], ['COUNTIF(B7,"#n/a")', 1], ['COUNTIF(A1:A7,">0")', 1], ['COUNTIF(A1:A7,"<m")', 3],
    ['COUNTIF(B1:B4,"5%")', 0], ['COUNTIF(B1:B4,">1,000")', 0], ['COUNTIF(B1:B4,"1/2/2024")', 0], ['COUNTIF(A1:A4,"ß")', 0],
    ['COUNTIF(B1:B8,">")', 0], ['COUNTIF(B1:B8,"<")', 0],
  ] as const)('answers %s', (formula, expected) => {
    expect(ev(formula)).toEqual(value(expected));
  });

  it.each([
    // The order of a locale-dependent operand, a stray tilde, and long criteria.
    'COUNTIF(B1:B4,">$1")', 'COUNTIF(B1:B4,"<=1/2/2024")', 'COUNTIF(A1:A4,"a~b*")', 'COUNTIF(A1:A4,"a?~")', `COUNTIF(A1:A4,"${'x'.repeat(256)}")`,
  ])('%s is unsupported', (formula) => {
    expect(ev(formula)).toEqual(unsupported);
  });

  it('limits the criterion, not the cell values, to 255 characters', () => {
    expect(evalIn([t(1, 1, 'a'.repeat(256))])('COUNTIF(A1,"<>x")')).toEqual(value(1));
    expect(evalIn([t(1, 1, 'a'.repeat(256))])('COUNTIF(A1,"a*")')).toEqual(value(1));
  });

  it('averages only numbers in AVERAGEIF', () => {
    expect(codeIn([t(1, 1, 'apples')])('AVERAGEIF(A1,"a*")')).toEqual({ kind: 'error', code: '#DIV/0!' });
    expect(evalIn([n(1, 1, 7), t(2, 1, '7')])('AVERAGEIF(A1:A2,7)')).toEqual(value(7));
    expect(evalIn([n(1, 1, 7), e(1, 2, '#N/A')])('AVERAGEIF(A1,7,B1)')).toEqual(unsupported);
    expect(evalIn([n(1, 1, 7), n(1, 2, 2), n(2, 2, 4), t(3, 1, ''), n(3, 2, 6)])('AVERAGEIF(A1:A3,"",B1:B3)')).toEqual(value(5));
  });

  it('reads an empty AVERAGEIF criterion as 0 and ignores empty targets', () => {
    const ev2 = evalIn([n(1, 1, 0), n(2, 1, 5), n(1, 2, 4), n(2, 2, 6)]);
    expect(ev2('AVERAGEIF(A1:A2,C1,B1:B2)')).toEqual(value(4));
    const ev3 = evalIn([b(1, 1, true), n(2, 1, 5), n(1, 2, 4), n(2, 2, 6)]);
    // A1 (TRUE) counts as in Excel; the target of A3 is blank.
    expect(ev3('AVERAGEIF(A1:A3,"<>5",B1:B3)')).toEqual(value(4));
    expect(evalIn([b(1, 1, true), n(2, 1, 6), n(1, 2, 100), n(2, 2, 20)])('AVERAGEIF(A1:A2,"<>5",B1:B2)')).toEqual(value(60));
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
    // Logical targets.
    'SUMIFS(A1:A2,B2:B3,">1")',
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

  it('reads blank and logical cells of a range as COUNTIF does', () => {
    // C1:C6 = 0, blank, "", TRUE, "x", blank.
    const mixed = evalIn([n(1, 3, 0), t(3, 3, ''), b(4, 3, true), t(5, 3, 'x')]);
    for (const [criterion, expected] of [
      ['""', 3], ['"="', 2], ['"<>"', 4], ['0', 1], ['"<>0"', 5], ['"<1"', 1], ['1', 0], ['TRUE', 1], ['E1', 1], ['"<>x"', 5],
    ] as const) {
      for (const name of ['COUNTIF', 'COUNTIFS']) expect([name, criterion, mixed(`${name}(C1:C6,${criterion})`)]).toEqual([name, criterion, value(expected)]);
    }
    expect(mixed('COUNTIFS(C:C,"",C:C,"<>x")')).toEqual(value(1048573));
    expect(ev('AVERAGEIFS(D2:D5,B2:B5,">80")')).toEqual(value(88));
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

  it('evaluates a pattern of many parts in linear time', () => {
    const c = ctx([t(1, 1, 'a'.repeat(4000))]);
    const start = performance.now();
    for (let i = 0; i < 100; i++) {
      expect(evaluateFormula.withErrorCode(`SEARCH("${'a*'.repeat(30)}b",A1)`, c)).toEqual({ kind: 'error', code: '#VALUE!' });
      expect(evaluateFormula(`COUNTIF(A1,"${'*a'.repeat(30)}b")`, c)).toEqual(value(0));
    }
    expect(performance.now() - start).toBeLessThan(1000);
  });

  it('leaves a stray tilde unsupported, and counts UTF-16 units', () => {
    expect(evaluateFormula('SEARCH("~a","abc")', ctx())).toEqual(unsupported);
    expect(evaluateFormula('SEARCH("?b","😀b")', ctx())).toEqual(value(2));
  });
});

describe('long texts', () => {
  it('compares a long cached error string by length before folding', () => {
    const code = '#' + 'X'.repeat(32_000);
    expect(evalIn([e(1, 1, code)])('COUNTIF(A1,"#n/a")')).toEqual(value(0));
  });

  it('reads a long text against a number', () => {
    expect(evalIn([t(1, 1, '1'.repeat(32_000) + 'x')])('COUNTIF(A1,1)')).toEqual(value(0));
    expect(evalIn([t(1, 1, '1'.repeat(16_000) + 'x' + '1'.repeat(16_000))])('COUNTIF(A1,1)')).toEqual(value(0));
    for (const digits of [65, 1000]) expect(evalIn([t(1, 1, '1'.repeat(digits))])('COUNTIF(A1,1)')).toEqual(value(0));
  });

  it('finds nothing past the end of a text', () => {
    expect(evaluateFormula.withErrorCode('SEARCH("*","",10000)', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(evaluateFormula.withErrorCode('SEARCH("*","")', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(evaluateFormula.withErrorCode('SEARCH("*","abc",4)', ctx())).toEqual({ kind: 'error', code: '#VALUE!' });
  });

  it('searches a long text for repeated parts', () => {
    const text = 'b'.repeat(32_000);
    expect(evaluateFormula(`SEARCH("${'b'.repeat(200)}?c*",A1)`, ctx([t(1, 1, text)]))).toEqual({ kind: 'error' });
    expect(evaluateFormula(`ISERROR(SEARCH("${'b*'.repeat(100)}c",A1))`, ctx([t(1, 1, text)]))).toEqual(value(true));
  });

  it('takes the first error of an element-wise operation', () => {
    const cells = [e(1, 1, '#N/A'), t(2, 1, 'x'), t(3, 1, '3'), n(4, 1, 4), e(1, 2, '#REF!')];
    const codes = (op: string) => [1, 2, 3, 4].map((i) => {
      const result = evalIn(cells)(`INDEX(A1:A4${op}B1,${i})`);
      return result.kind === 'value' ? result.value : evaluateFormula.withErrorCode(`INDEX(A1:A4${op}B1,${i})`, ctx(cells)).code;
    });
    expect(codes('*')).toEqual(['#N/A', '#VALUE!', '#REF!', '#REF!']);
    expect(codes('=')).toEqual(['#N/A', '#REF!', '#REF!', '#REF!']);
    expect(codes('&')).toEqual(['#N/A', '#REF!', '#REF!', '#REF!']);
  });

  it.each(['INT(X)', 'VALUE(X)', 'MONTH(X)', 'WEEKDAY(X,Y)', 'ROUND(X,Y)', 'MOD(X,Y)', 'DATE(2024,X,Y)', 'LEFT(X,Y)', 'FIND("x",X,Y)', 'IF(X=1,1,7)', 'ISERR(X)', '-X', 'X^Y'])(
    'gives the elements of %s the results and errors of single cells', (formula) => {
      const kinds = [n(1, 1, -3), n(1, 1, 45_000), t(1, 1, 'x'), t(1, 1, '3'), t(1, 1, ''), b(1, 1, true), at(1, 1, { type: 'empty' }), e(1, 1, '#N/A'), e(1, 1, '#REF!')];
      const cells = kinds.flatMap((x, i) => kinds.map((y, j) => [i * kinds.length + j + 1, x, y] as const)).flatMap(([row, x, y]) => [{ ...x, row }, { ...y, row, col: 2 }]);
      const of = (x: string, y: string) => codeIn(cells)(formula.replace('X', x).replace('Y', y));
      for (let r = 1; r <= kinds.length ** 2; r++) {
        const single = of(`A${r}`, `B${r}`);
        expect([r, codeIn(cells)(`INDEX(${formula.replace('X', `A${r}:A${r + 1}`).replace('Y', `B${r}`)},1)`)]).toEqual([r, single]);
      }
    });

  it('orders mixed-case cell text with the native fold', () => {
    const cells = Array.from({ length: 4 }, (_, i) => t(i + 1, 1, i % 2 ? 'Ab' : 'aB'));
    expect(evalIn(cells)('COUNTIF($A$1:$A$4,"<z")')).toEqual(value(4));
    expect(evalIn(cells)('COUNTIF($A$1:$A$4,">AB")')).toEqual(value(0));
  });

  it('limits CONCAT output', () => {
    const big = 'x'.repeat(16_384);
    const cells = [t(1, 1, big), t(2, 1, big)];
    expect(evaluateFormula.withErrorCode('_xlfn.CONCAT(A1:A2)', ctx(cells))).toEqual({ kind: 'error', code: '#VALUE!' });
    expect(evaluateFormula('LEN(CONCATENATE(A1,A2))', ctx(cells))).toEqual(value(32_768));
  });

  it('collapses consecutive stars', () => {
    expect(evaluateFormula('SEARCH("a***b","xaYYb")', ctx())).toEqual(value(2));
  });
});
