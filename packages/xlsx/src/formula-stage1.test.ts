import { describe, expect, it } from 'vitest';
import { cfFormulaOutcome, evaluateFormula, type EvalCtx } from './formula.js';
import type { Cell, CellValue, DefinedName } from './types.js';

type Raw = number | string | boolean | null | { error: string };

/** Cells from a map of A1 addresses. */
function ctx(cells: Record<string, Raw> = {}, over: Partial<EvalCtx> = {}): EvalCtx {
  const cellIndex = new Map<string, Cell>();
  for (const [address, raw] of Object.entries(cells)) {
    const m = /^([A-Z]+)(\d+)$/u.exec(address)!;
    let col = 0;
    for (const ch of m[1]!) col = col * 26 + ch.charCodeAt(0) - 64;
    const row = Number(m[2]);
    const value: CellValue = raw === null ? { type: 'empty' }
      : typeof raw === 'number' ? { type: 'number', number: raw }
        : typeof raw === 'boolean' ? { type: 'bool', bool: raw }
          : typeof raw === 'string' ? { type: 'text', text: raw }
            : { type: 'error', error: raw.error };
    cellIndex.set(`${row}:${col}`, { row, col, value, styleIndex: 0 });
  }
  return { row: 1, col: 1, anchorRow: 1, anchorCol: 1, cellIndex, definedNames: new Map(), depth: 0, sheetName: 'Sheet1', ...over };
}

const value = (formula: string, c = ctx()) => evaluateFormula(formula, c);
const v = (formula: string, c = ctx()) => {
  const r = evaluateFormula(formula, c);
  if (r.kind !== 'value') throw new Error(`${formula}: ${JSON.stringify(r)}`);
  return r.value;
};
const errorOf = (formula: string, c = ctx()) => {
  const r = evaluateFormula(formula, c);
  return r.kind === 'error' ? r.code : `not an error: ${JSON.stringify(r)}`;
};
const reasonOf = (formula: string, c = ctx()) => {
  const r = evaluateFormula(formula, c);
  return r.kind === 'unsupported' ? r.reason : `supported: ${JSON.stringify(r)}`;
};

describe('grammar (§18.17.2)', () => {
  it('applies §18.17.2.2 precedence: unary minus, %, ^, * /, + -, &, comparison', () => {
    expect(v('-2^2')).toBe(4);
    expect(v('2^-1')).toBe(0.5);
    expect(v('2^3^2')).toBe(64); // left-associative
    expect(v('10%')).toBe(0.1);
    expect(v('4^50%')).toBe(2);
    expect(v('-10%')).toBe(-0.1);
    expect(v('200%%')).toBe(0.02);
    expect(v('1+2*3')).toBe(7);
    expect(v('(1+2)*3')).toBe(9);
    expect(v('1&2+3')).toBe('15');
    expect(v('"a"&1=1&""')).toBe(false);
    expect(v('((-1+4^2)*3-2)/2')).toBe(21.5); // §18.17.2.2 example with E38=4, F38=2
    expect(v('+5')).toBe(5);
    expect(v('=1+1')).toBe(2);
  });

  it('chains comparisons left to right', () => {
    // (1<2)<3 is TRUE<3: a logical sorts after every number.
    expect(v('1<2<3')).toBe(false);
    expect(v('3>2>1')).toBe(true);
    expect(v('1=1=TRUE')).toBe(true);
  });

  it('reads constants', () => {
    expect(v('.5')).toBe(0.5);
    expect(v('1.E2')).toBe(100);
    expect(v('1e-2')).toBe(0.01);
    expect(v('"ab""cd"')).toBe('ab"cd');
    expect(v('true')).toBe(true);
    expect(errorOf('#N/A')).toBe('#N/A');
    expect(errorOf('#GETTING_DATA')).toBe('#GETTING_DATA');
  });

  it('refuses forms [MS-XLSB] 2.5.98.6 excludes from CF formulas', () => {
    const c = ctx({ A1: 1, B1: 2 });
    for (const formula of ['SUM((A1,B1))', 'SUM(A1:B1 B1:C1)', 'SUM({1,2})', 'SUM(Table1[Col])',
      '[1]Sheet1!A1', 'A1:B2', '1+', '(1', '1)', '"open', '#BAD!', '']) {
      expect(value(formula, c), formula).toEqual({ kind: 'invalid' });
    }
  });

  it('checks arity', () => {
    for (const formula of ['NOT()', 'IF(TRUE)', 'ROUND(1)', 'IFS(TRUE,1,FALSE)']) {
      expect(value(formula), formula).toEqual({ kind: 'invalid' });
    }
  });

  it('reports a function outside Stage 1 by name, even in an untaken branch', () => {
    expect(value('SUMPRODUCT(A1:A2)')).toEqual({ kind: 'unsupported', reason: 'function', detail: 'SUMPRODUCT' });
    expect(value('IF(TRUE,1,VLOOKUP(1,A1:B2,2))')).toEqual({ kind: 'unsupported', reason: 'function', detail: 'VLOOKUP' });
    expect(value('_xlfn.XLOOKUP(1,A1:A2,B1:B2)')).toEqual({ kind: 'unsupported', reason: 'function', detail: '_XLFN.XLOOKUP' });
  });

  it('accepts later functions under the _xlfn. prefix Excel writes', () => {
    expect(v('_xlfn.IFNA(#N/A,1)')).toBe(1);
    expect(v('CONCAT("a","b")="ab"')).toBe(true);
    expect(v('_XLFN.CONCAT("a","b")')).toBe('ab');
    expect(reasonOf('IFNA(#N/A,1)')).toBe('function');
    expect(reasonOf('_xlfn.SUM(1)')).toBe('function');
  });

  it('allows omitted arguments only where §18.17.7.147 defines them', () => {
    expect(v('IF(10>5,"Yes",)')).toBe('Yes');
    expect(v('IF(10<5,"Yes",)')).toBe(0);
    expect(v('IF(10>5,,"No")')).toBe(0);
    expect(v('IF(10>5,,)')).toBe(0);
    expect(v('IF(10<5,"Yes")')).toBe(false);
    expect(value('ROUND(1.5,)')).toEqual({ kind: 'unsupported', reason: 'syntax', detail: 'ROUND' });
  });
});

describe('references', () => {
  it('shifts relative references from the anchor and keeps $ anchors', () => {
    const c = ctx({ A1: 1, A2: 2, B2: 20, B3: 30 }, { row: 3, col: 3, anchorRow: 2, anchorCol: 2 });
    expect(v('A1', c)).toBe(20); // one row and one column on: B2
    expect(v('$A$1', c)).toBe(1);
    expect(v('$A1', c)).toBe(2);
    expect(v('A$1', c)).toBe(null);
    expect(v('SUM(A1:A2)', c)).toBe(50);
  });

  it('allows whitespace around a range colon and keeps intersections invalid', () => {
    const definedNames = new Map([['Block', { name: 'Block', formula: "'Sheet1'!$A$1 : $A$2" }]]);
    const c = ctx({ A1: 2, A2: 3 }, { definedNames });
    for (const formula of ['SUM($A$1 : $A$2)=5', 'COUNTIF($A$1 : $A$2,">0")=2',
      'SUM($A$1 :$A$2)=5', 'SUM($A$1: $A$2)=5', 'SUM(Sheet1!$A$1 : $A$2)=5', 'SUM(Block)=5',
      'COLUMNS($A : $B)=2', 'ROWS($1 : $2)=2']) {
      expect(v(formula, c), formula).toBe(true);
    }
    expect(value('A1:A2 A2:A3', c)).toEqual({ kind: 'invalid' });
  });

  it('reads whole columns and rows within the range bound', () => {
    const c = ctx({ A1: 1, B1: 2, A2: 3 });
    expect(v('ROWS(A:A)', c)).toBe(1_048_576);
    expect(v('COLUMNS($A:$C)', c)).toBe(3);
    expect(v('COLUMNS(1:1)', c)).toBe(16_384);
    expect(reasonOf('SUM(A:A)', c)).toBe('rangeSize');
  });

  it('resolves a sheet-qualified reference only on the formula\'s own sheet', () => {
    const c = ctx({ A1: 7 });
    expect(v('Sheet1!A1', c)).toBe(7);
    expect(v('sheet1!$A$1', c)).toBe(7);
    expect(v("'Sheet1'!A1", c)).toBe(7);
    expect(reasonOf('Sheet2!A1', c)).toBe('reference');
    expect(reasonOf("'My ''Q'' sheet'!A1", c)).toBe('reference');
    expect(value('Sheet1:Sheet3!A1', c)).toEqual({ kind: 'invalid' }); // Ptg3d
    expect(reasonOf('Sheet1!Name', c)).toBe('reference');
    expect(reasonOf('Sheet1!A1', ctx({}, { sheetName: undefined }))).toBe('reference');
  });

  it('refuses a relative reference shifted off the grid', () => {
    expect(reasonOf('A1', ctx({}, { row: 1, anchorRow: 2 }))).toBe('reference');
    expect(reasonOf('XFD1', ctx({}, { col: 2 }))).toBe('reference');
  });

  it('refuses a multi-cell range where one value is needed', () => {
    const c = ctx({ A1: 1, A2: 2 });
    expect(reasonOf('A1:A2>0', c)).toBe('arrayContext');
    expect(reasonOf('ISBLANK(A1:A2)', c)).toBe('arrayContext');
    expect(reasonOf('ROW(A1:A2)', c)).toBe('arrayContext');
    expect(v('ROW(A1:C1)', c)).toBe(1);
    expect(v('COLUMN(A1:A3)', c)).toBe(1);
    expect(v('A1:A1+1', c)).toBe(2);
  });

  it('resolves a defined name qualified with the current sheet in a different case', () => {
    const definedNames = new Map([['Limit', { name: 'Limit', formula: "'équipe'!$A$1" }]]);
    expect(v('Limit=7', ctx({ A1: 7 }, { sheetName: 'Équipe', definedNames }))).toBe(true);
  });

  it('reads defined names, case-insensitively and anchored at A1', () => {
    const names = new Map<string, DefinedName>();
    const c = ctx({ A1: 1, B5: 9 }, { row: 5, col: 2, anchorRow: 5, anchorCol: 2, definedNames: names });
    names.set('Rate', { name: 'Rate', formula: '0.5' });
    names.set('Cell', { name: 'Cell', formula: 'Sheet1!$A$1' });
    names.set('Here', { name: 'Here', formula: 'Sheet1!A1' });
    names.set('税率', { name: '税率', formula: '0.1' });
    expect(v('RATE*2', c)).toBe(1);
    expect(v('Cell', c)).toBe(1);
    // A name's relative reference counts from A1: at B5 it is B5.
    expect(v('Here', c)).toBe(9);
    expect(v('税率', c)).toBe(0.1);
    expect(errorOf('Undefined', c)).toBe('#NAME?');
  });

  it('keeps an unresolved cell value out of the result', () => {
    const c = ctx();
    (c.cellIndex as Map<string, Cell>).set('1:1', { row: 1, col: 1, value: { type: 'shared', si: 0 }, styleIndex: 0 });
    expect(reasonOf('A1=1', c)).toBe('cellValue');
  });
});

describe('coercion', () => {
  it('reads an empty cell as 0, "" or FALSE', () => {
    const c = ctx({ B1: 'x' });
    expect(v('A1+1', c)).toBe(1);
    expect(v('A1&"x"', c)).toBe('x');
    expect(v('NOT(A1)', c)).toBe(true);
    expect(v('A1=0', c)).toBe(true);
    expect(v('A1=""', c)).toBe(true);
    expect(v('A1=FALSE', c)).toBe(true);
    expect(v('A1=C1', c)).toBe(true);
    expect(v('A1<B1', c)).toBe(true);
  });

  it('converts logicals to numbers and numbers to logicals', () => {
    expect(v('TRUE+1')).toBe(2);
    expect(v('-FALSE')).toBe(0);
    expect(v('AND(1,2)')).toBe(true);
    expect(v('IF(0,1,2)')).toBe(2);
  });

  it('converts text to a number only for the locale-independent spelling', () => {
    expect(v('" 1.5e1 "+1')).toBe(16);
    expect(v('"-.5"*2')).toBe(-1);
    expect(errorOf('"abc"+1')).toBe('#VALUE!');
    expect(errorOf('"abc"/0')).toBe('#VALUE!'); // §18.17.2.2 example
    expect(errorOf('""*1')).toBe('#VALUE!');
    for (const f of ['"50%"+0', '"$5"+0', '"1,000"+0', '"2024-01-01"+0', '"１"+0']) {
      expect(reasonOf(f), f).toBe('textToNumber');
    }
  });

  it('reads "TRUE"/"FALSE" text as a logical, rejects other text', () => {
    expect(v('IF("TRUE",1,2)')).toBe(1);
    expect(v('NOT("false")')).toBe(true);
    expect(errorOf('IF("yes",1,2)')).toBe('#VALUE!');
    expect(errorOf('AND("x")')).toBe('#VALUE!');
    expect(v('OR(1,"bogus")')).toBe(true);
    expect(v('NOT(AND(0,"bogus"))')).toBe(true);
    expect(v('AND(TRUE,"bogus")')).toBe(true); // direct non-logical text is ignored
    expect(v('NOT(OR(0,""))')).toBe(true);
  });

  it('converts numbers to text with at most 15 significant digits', () => {
    expect(v('0.1+0.2&""')).toBe('0.3');
    expect(v('1/3&""')).toBe('0.333333333333333');
    expect(v('-2.5&""')).toBe('-2.5');
    expect(v('123456789012345&""')).toBe('123456789012345');
    expect(v('0.001&""')).toBe('0.001');
    expect(v('TRUE&FALSE')).toBe('TRUEFALSE');
    expect(v('LEN(0.1+0.2)')).toBe(3);
    expect(v('LEN(1E15)')).toBe(16);
    expect(v('LEN(0.0001)')).toBe(6);
    expect(v('LEN(1E16)')).toBe(17);
  });

  it('retains the earlier number spelling outside the verified decimal range', () => {
    expect(v('LEN(0.00001)=7')).toBe(true);
    expect(v('SEARCH("0",0.00001&"")=1')).toBe(true);
    expect(v('EXACT(1E17,"100000000000000000")')).toBe(true);
    for (const n of [1.2345678901234567e-8, 10000000000000002, 0.00009999999999999999]) {
      expect(v('A1&""', ctx({ A1: n }))).toBe(String(n));
    }
  });

  it('propagates the left operand\'s error first and turns overflow into #NUM!', () => {
    expect(errorOf('#N/A+#DIV/0!')).toBe('#N/A');
    expect(errorOf('1/0')).toBe('#DIV/0!');
    expect(errorOf('1E308*10')).toBe('#NUM!');
    expect(errorOf('0^0')).toBe('#NUM!'); // [MS-OI29500] overrides §18.17.7.255
    expect(errorOf('0^-1')).toBe('#DIV/0!');
    expect(errorOf('(-8)^(1/3)')).toBe('#NUM!');
  });
});

describe('comparison', () => {
  it('orders numbers < text < logicals, FALSE < TRUE', () => {
    expect(v('1<"a"')).toBe(true);
    expect(v('"a"<TRUE')).toBe(true);
    expect(v('99999<"0"')).toBe(true);
    expect(v('"1"=1')).toBe(false);
    expect(v('TRUE=1')).toBe(false);
    expect(v('FALSE<TRUE')).toBe(true);
  });

  it('compares text case-insensitively', () => {
    expect(v('"abc"="ABC"')).toBe(true);
    expect(v('"Ä"="ä"')).toBe(true);
    expect(v('"𐐀A"="𐐨a"')).toBe(true);
    expect(v('"K"="k"')).toBe(true);
    expect(v('"a"<"B"')).toBe(true);
    expect(v('"1"<"a"')).toBe(true);
    expect(v('"ab">"a"')).toBe(true);
    expect(v('"a"<="A"')).toBe(true);
    expect(v('"A-1">="A-1"')).toBe(true);
    expect(v('"Ä-1"<="ä-1"')).toBe(true);
    expect(v('"A-1"<"A-1"')).toBe(false);
    expect(v('"A-1">"a-1"')).toBe(false);
    expect(v('"完了"="完了"')).toBe(true);
    expect(v('"完了"="未完了"')).toBe(false);
    expect(v('"a-b"="ab-c"')).toBe(false);
  });

  it('bounds warm comparison cost for early and late differences in full-length cells', () => {
    const accent = 'é'.repeat(32_766);
    for (const [formula, a, b] of [
      ['$A$1<>$B$1', 'B' + accent, 'C' + accent],
      ['$A$1<>$B$1', 'aB' + 'Σ'.repeat(32_765), 'Ac' + 'Σ'.repeat(32_765)],
      ['$A$1<>$B$1', accent + 'a', accent + 'b'],
      ['$A$1=$B$1', accent + 'a', accent + 'A'],
      ['$A$1=$B$1', 'Σ'.repeat(32_766) + 'a', 'Σ'.repeat(32_766) + 'A'],
    ] as const) {
      const c = ctx({ A1: a, B1: b });
      expect(v(formula, c)).toBe(true);
      let matches = 0;
      const start = performance.now();
      for (let row = 1; row <= 1000; row++) {
        if (v(formula, { ...c, row }) === true) matches++;
      }
      expect(performance.now() - start, formula).toBeLessThan(200);
      expect(matches).toBe(1000);
    }
  });

  it('preserves the previous pairwise comparison over mixed Unicode strings', () => {
    function foldChar(ch: string): string | null {
      if (ch === 'ς') return 'σ';
      const lower = ch.toLowerCase();
      const upper = ch.toUpperCase();
      return lower.length === ch.length && upper.length === ch.length && upper.toLowerCase() === lower
        ? lower : null;
    }
    function loose(s: string): string {
      return s.normalize('NFKD').replace(/[\p{M}'-]/gu, '').toLowerCase().replace(/ς/gu, 'σ')
        .replace(/ß/gu, 'ss').replace(/æ/gu, 'ae').replace(/œ/gu, 'oe')
        .replace(/[ぁ-ゖ]/gu, ch => String.fromCharCode(ch.charCodeAt(0) + 0x60));
    }
    function previousResult(a: string, b: string) {
      function strict(s: string): string | null {
        let key = '';
        for (const ch of s) {
          const folded = foldChar(ch);
          if (folded === null) return null;
          key += folded;
        }
        return key;
      }
      const key = strict(a);
      if (a === b || (key !== null && key === strict(b))) return { kind: 'value', value: true };
      return loose(a) === loose(b) ? { kind: 'unsupported', reason: 'textComparison' } : { kind: 'value', value: false };
    }

    function check(a: string, b: string) {
      expect(value('$A$1=$A$2', ctx({ A1: a, A2: b })), JSON.stringify([a, b])).toEqual(previousResult(a, b));
    }
    const accent = 'é'.repeat(32_766);
    check(accent + 'a', accent + 'b');
    check(accent + 'a', accent + 'A');
    check(accent, accent.toUpperCase());
    for (const ch of 'µßẞİıſΣσςﬃᾀ𐐀') {
      for (const [before, after] of [['', 'éa'], ['é', 'a'], ['éa', '']]) {
        const a = before + ch + after;
        check(a, before.toUpperCase() + ch + after.toUpperCase());
        check(a, before + ch.toLowerCase() + after);
      }
    }

    // Verify the native strict-fold class against the previous mapping for
    // every BMP character, including valid characters adjacent to its ranges.
    let valid = '';
    for (let code = 0; code <= 0xffff; code++) {
      const ch = String.fromCharCode(code);
      if (foldChar(ch) === null) check(ch + 'a', ch + 'A');
      else valid += ch;
      if (valid.length >= 4096 || code === 0xffff) {
        check(valid + 'a', valid + 'A');
        valid = '';
      }
    }

    let seed = 1547;
    const pick = (limit: number) => {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      return Math.floor(seed / 2 ** 32 * limit);
    };
    const chars = [..."abZ0-'ééあアｱＡßæœςσΣıiİ𐐀𐐨😀ﷺ\u0315\u0300\ud801\udc00"];
    const sample = () => Array.from({ length: pick(9) }, () => chars[pick(chars.length)]).join('');
    for (let i = 0; i < 12_000; i++) {
      const base = sample();
      const [a, b] = [
        [base, base], [base, base.toUpperCase()], [base, loose(base)], [base, base.normalize('NFKD')],
        ['b' + base, 'c' + base], [base + 'b', base + 'c'], [base, sample()],
        [base + 'あ', base + 'ア'], [base + 'A', base + 'Ａ'], [base + '-', base],
        [base + '\u0315\u0300', base + '\u0300\u0315'], [base + '\ud801-\udc00', base + '𐐨'],
      ][i % 12]!;
      check(a, b);
    }
  });

  it('refuses text whose equality depends on undocumented folding', () => {
    for (const f of ['"Ａ"="A"', '"ｱ"="ア"', '"あ"="ア"', '"é"="e"', '"a-b"="ab"', '"ß"="ss"', '"ßA"="ßa"']) {
      expect(reasonOf(f), f).toBe('textComparison');
    }
  });

  it('retains earlier ordering for punctuation, spaces, and numeric prefixes', () => {
    for (const f of ['"ACME, Inc."<"Baker, Inc."', '"A-1"<"A-2"', '"a b"<"ab"', '"a-b"<"ab"',
      '"あ"<"い"', '"10!">"2?"', '"2!"<="2?"']) expect(v(f), f).toBe(true);
    expect(v('A1<"-1!"')).toBe(false);
    expect(v('""<"-1!"')).toBe(true);
    for (const f of ['"é"<"f"', '"2!"<"2?"']) expect(v(f), f).toBe(false);
  });

  it('refuses numbers equal only within 15 significant digits', () => {
    expect(reasonOf('0.1+0.2=0.3')).toBe('numericTolerance');
    expect(reasonOf('0.1+0.2>0.3')).toBe('numericTolerance');
    expect(v('0.1+0.2=0.4')).toBe(false);
    expect(v('1E-20=0')).toBe(false);
  });

  it('propagates errors through comparisons', () => {
    expect(errorOf('#N/A=1', ctx())).toBe('#N/A');
    expect(errorOf('A1=1', ctx({ A1: { error: '#DIV/0!' } }))).toBe('#DIV/0!');
  });
});

describe('logical functions', () => {
  it('AND/OR ignore text and empty cells in references, convert direct arguments', () => {
    const c = ctx({ A1: true, A2: 'x', A3: 10, B1: 'x', C1: false });
    expect(v('AND(TRUE)', c)).toBe(true);
    expect(v('AND(TRUE,FALSE)', c)).toBe(false);
    expect(v('AND(10>5,3=1+2,5)', c)).toBe(true);
    expect(v('AND(A1:A4)', c)).toBe(true); // §18.17.7.9 example: TRUE and 10
    expect(v('OR(C1,A2)', c)).toBe(false);
    expect(errorOf('AND(B1:B2)', c)).toBe('#VALUE!'); // no logical value
    expect(errorOf('OR(A1,#N/A)', c)).toBe('#N/A');
    expect(errorOf('AND(D1:D2)', ctx({ D1: true, D2: { error: '#REF!' } }))).toBe('#REF!');
  });

  it('IF evaluates only the selected branch', () => {
    const c = ctx({ A1: 5 });
    expect(v('IF(B1=0,TRUE,A1/B1>1)', c)).toBe(true);
    expect(errorOf('IF(#N/A,1,2)', c)).toBe('#N/A');
    expect(v('IF(TRUE,1,A1:A2)', c)).toBe(1);
  });

  it('IFERROR and IFNA trap errors and pass an empty value on', () => {
    const c = ctx({ A1: { error: '#N/A' }, A2: { error: '#VALUE!' } });
    expect(v('IFERROR(1/0,"e")', c)).toBe('e');
    expect(v('IFERROR(B1,1)', c)).toBe(null);
    expect(v('IFERROR(A1,B1)', c)).toBe(null);
    expect(v('_xlfn.IFNA(A1,2)', c)).toBe(2);
    expect(errorOf('_xlfn.IFNA(A2,2)', c)).toBe('#VALUE!');
    expect(v('_xlfn.IFNA(3,2)', c)).toBe(3);
  });

});

describe('information functions', () => {
  const c = ctx({ A1: 1, A2: 'x', A3: true, A4: { error: '#N/A' }, A5: { error: '#DIV/0!' }, A6: '' });

  it('IS functions inspect without conversion', () => {
    expect(v('ISBLANK(B1)', c)).toBe(true);
    expect(v('ISBLANK(A6)', c)).toBe(false);
    expect(v('ISBLANK("")', c)).toBe(false);
    expect(v('ISNUMBER(A1)', c)).toBe(true);
    expect(v('ISNUMBER("1")', c)).toBe(false);
    expect(v('ISTEXT(A2)', c)).toBe(true);
    expect(v('ISNONTEXT(B1)', c)).toBe(true);
    expect(v('ISLOGICAL(A3)', c)).toBe(true);
    expect(v('ISERROR(A4)', c)).toBe(true);
    expect(v('ISERR(A4)', c)).toBe(false);
    expect(v('ISERR(A5)', c)).toBe(true);
    expect(v('ISNA(A4)', c)).toBe(true);
    expect(v('ISNA(NA())', c)).toBe(true);
  });

  it('ISEVEN/ISODD truncate numbers; logical and text arguments are refused', () => {
    expect(v('ISEVEN(12.456)', c)).toBe(true);
    expect(v('ISODD(-15)', c)).toBe(true);
    expect(v('ISEVEN(B1)', c)).toBe(true);
    expect(reasonOf('ISEVEN(TRUE)', c)).toBe('argument');
    expect(reasonOf('ISODD("3")', c)).toBe('argument');
  });

  it('N and T follow §18.17.7.223/315', () => {
    expect(v('N(10.5)', c)).toBe(10.5);
    expect(v('N(TRUE)', c)).toBe(1);
    expect(v('N("ABC")', c)).toBe(0);
    expect(v('N(A2)', c)).toBe(0);
    expect(errorOf('N(A4)', c)).toBe('#N/A');
    expect(v('T("Hello")', c)).toBe('Hello');
    expect(v('T(123)', c)).toBe('');
  });
});

describe('text functions', () => {
  it('LEN/LEFT/RIGHT/MID follow §18.17.7 examples and bounds', () => {
    const c = ctx({ A10: 'xyz123' });
    expect(v('LEN("abc")', c)).toBe(3);
    expect(v('LEFT("abcdef",2)', c)).toBe('ab');
    expect(v('LEFT(A10,4)', c)).toBe('xyz1');
    expect(v('LEFT("abc")', c)).toBe('a');
    expect(v('RIGHT("abc",5)', c)).toBe('abc');
    expect(v('MID("abcdef",3,2)', c)).toBe('cd');
    expect(v('MID("abcdef",4,5)', c)).toBe('def');
    expect(v('MID(A10,4,1)', c)).toBe('1');
    expect(errorOf('LEFT("a",-1)', c)).toBe('#VALUE!');
    expect(errorOf('MID("a",0,1)', c)).toBe('#VALUE!');
    expect(v('LEFT("abc",1.5)', c)).toBe('a'); // Excel truncates
    expect(v('MID("abcdef",2.9,2.9)', c)).toBe('bc');
  });

  it('TRIM, UPPER, LOWER, EXACT', () => {
    expect(v('TRIM("         abc    def     ")')).toBe('abc def');
    expect(v('UPPER("AbCd123#$%^")')).toBe('ABCD123#$%^');
    expect(v('LOWER("ÀB")')).toBe('àb');
    expect(reasonOf('UPPER("ß")')).toBe('textComparison');
    expect(v('EXACT("Abc","aBC")')).toBe(false);
    expect(v('EXACT("","")')).toBe(true);
  });

  it('FIND is case-sensitive', () => {
    expect(v('FIND("de","abcdef")')).toBe(4);
    expect(errorOf('FIND("D","abcdef")')).toBe('#VALUE!');
    expect(v('FIND("","abc",2)')).toBe(2);
    expect(v('FIND("","abc",4)')).toBe(4);
  });

  it('CONCATENATE needs single values; CONCAT joins ranges', () => {
    const c = ctx({ A10: 43, B1: 'x', B2: 'y' });
    expect(v('CONCATENATE("The total is ",A10," units")', c)).toBe('The total is 43 units');
    expect(v('CONCATENATE(3," + ",4," = ",3+4)', c)).toBe('3 + 4 = 7');
    expect(v('_xlfn.CONCAT(B1:B3,"!")', c)).toBe('xy!');
    expect(reasonOf('CONCATENATE(B1:B2)', c)).toBe('arrayContext');
  });

  it('VALUE converts numeric text', () => {
    expect(v('VALUE("123.456")')).toBe(123.456);
    expect(v('VALUE(A1)')).toBe(0);
    expect(errorOf('VALUE(TRUE)')).toBe('#VALUE!');
    expect(reasonOf('VALUE("$1,000")')).toBe('textToNumber');
  });
});

describe('math functions', () => {
  it('rounds decimal digits per §18.17.7.278-280 and 332', () => {
    expect(v('ROUND(2.15,1)')).toBe(2.2);
    expect(v('ROUND(-1.475,2)')).toBe(-1.48);
    expect(v('ROUND(21.5,-1)')).toBe(20);
    expect(v('ROUNDDOWN(3.14159,3)')).toBe(3.141);
    expect(v('ROUNDDOWN(-3.14159,1)')).toBe(-3.1);
    expect(v('ROUNDDOWN(31415.92654,-2)')).toBe(31400);
    expect(v('ROUNDUP(3.2,0)')).toBe(4);
    expect(v('ROUNDUP(76.9,0)')).toBe(77);
    expect(v('ROUNDUP(3.14159,3)')).toBe(3.142);
    expect(v('ROUNDUP(-3.14159,1)')).toBe(-3.2);
    expect(v('ROUNDUP(0.1,-1)')).toBe(10);
    expect(v('TRUNC(3.14159,3)')).toBe(3.141);
    expect(v('TRUNC(-8.9)')).toBe(-8);
    expect(v('INT(-8.9)')).toBe(-9);
    expect(reasonOf('ROUNDUP(0.1+0.2,1)')).toBe('numericTolerance');
  });

  it('MOD takes the divisor\'s sign; a zero divisor is #DIV/0!', () => {
    expect(v('MOD(3,2)')).toBe(1);
    expect(v('MOD(-3,2)')).toBe(1);
    expect(v('MOD(3,-2)')).toBe(-1);
    expect(v('MOD(-3,-2)')).toBe(-1);
    expect(errorOf('MOD(1,0)')).toBe('#DIV/0!');
  });

  it('CEILING and FLOOR follow the Microsoft sign rules', () => {
    expect(v('CEILING(2.5,1)')).toBe(3);
    expect(v('CEILING(-2.5,-2)')).toBe(-4);
    expect(v('CEILING(-2.5,2)')).toBe(-2);
    expect(v('CEILING(1.5,0.1)')).toBe(1.5);
    expect(v('CEILING(0.234,0.01)')).toBe(0.24);
    expect(v('CEILING(5,0)')).toBe(0);
    expect(errorOf('CEILING(2.5,-2)')).toBe('#NUM!');
    expect(v('FLOOR(2.5,1)')).toBe(2);
    expect(v('FLOOR(-2.5,-2)')).toBe(-2);
    expect(v('FLOOR(-2.5,2)')).toBe(-4);
    expect(v('FLOOR(1.5,0.1)')).toBe(1.5);
    expect(v('FLOOR(0.234,0.01)')).toBe(0.23);
    expect(errorOf('FLOOR(2.5,-2)')).toBe('#NUM!');
    expect(reasonOf('FLOOR(2.5,0)')).toBe('argument');
  });

  it('domain errors', () => {
    expect(errorOf('SQRT(-1)')).toBe('#NUM!');
    expect(errorOf('LN(0)')).toBe('#NUM!');
    expect(errorOf('LOG10(-1)')).toBe('#NUM!');
    expect(errorOf('EXP(1000)')).toBe('#NUM!');
    expect(errorOf('POWER(0,-1)')).toBe('#DIV/0!');
    expect(v('POWER(2,10)')).toBe(1024);
    expect(v('SIGN(-3)')).toBe(-1);
    expect(v('ABS(-10.5)')).toBe(10.5);
  });
});

describe('aggregate functions', () => {
  const c = ctx({ A1: 1, A2: '2', A3: true, A4: 4, B1: { error: '#N/A' } });

  it('count only numbers inside references and convert direct arguments', () => {
    expect(v('SUM(A1:A5)', c)).toBe(5);
    expect(v('SUM(A1:A5,"3",TRUE)', c)).toBe(9);
    expect(errorOf('SUM("x")', c)).toBe('#VALUE!');
    expect(errorOf('SUM(A1:B1)', c)).toBe('#N/A');
    expect(v('AVERAGE(A1:A5)', c)).toBe(2.5);
    expect(v('AVERAGE(1,2,3,4,5)', c)).toBe(3);
    expect(errorOf('AVERAGE(C1:C3)', c)).toBe('#DIV/0!');
    expect(v('MIN(A1:A5)', c)).toBe(1);
    expect(v('MAX(A1:A5,10)', c)).toBe(10);
    expect(v('MAX(C1:C3)', c)).toBe(0);
  });

  it('COUNT, COUNTA, COUNTBLANK follow §18.17.7.52-54', () => {
    expect(v('COUNT(1,2,3,4,5)', c)).toBe(5);
    expect(v('COUNT(A1:B1)', c)).toBe(1);
    expect(v('COUNT(10,C1)', c)).toBe(1);
    expect(v('COUNT(TRUE,"7",1/0)', c)).toBe(2);
    expect(v('COUNTA(A1:A4,B1:C1)', c)).toBe(5);
    expect(v('COUNTA(10,"",C1)', c)).toBe(2); // direct empty text counts, an empty cell not
    expect(v('COUNTBLANK(A1:C2)', ctx({ A1: '', B1: 0 }))).toBe(5);
  });
});

describe('date functions', () => {
  const d1904 = ctx({}, { date1904: true });

  it('DATE follows §18.17.7.74 in both date systems', () => {
    expect(v('DATE(0,1,1)')).toBe(1);
    expect(v('DATE(1899,1,1)')).toBe(693_598);
    expect(v('DATE(1900,1,1)')).toBe(1);
    expect(v('DATE(9999,12,31)')).toBe(2_958_465);
    expect(v('DATE(4,1,1)', d1904)).toBe(0);
    expect(v('DATE(1899,1,1)', d1904)).toBe(692_136);
    expect(v('DATE(1904,1,1)', d1904)).toBe(0);
    expect(v('DATE(9999,12,31)', d1904)).toBe(2_957_003);
    expect(v('DATE(2007,12,32)')).toBe(v('DATE(2008,1,1)'));
    expect(v('DATE(2007,13,1)')).toBe(v('DATE(2008,1,1)'));
    expect(v('DATE(2024,1,1)')).toBe(45_292);
    expect(v('DATE(2024.9,1.9,1.9)')).toBe(45_292);
    expect(errorOf('DATE(-1,1,1)')).toBe('#NUM!');
    expect(errorOf('DATE(10000,1,1)')).toBe('#NUM!');
    expect(errorOf('DATE(9999,12,32)')).toBe('#NUM!');
  });

  it('counts the 1900 system\'s 29 February 1900 (serial 60)', () => {
    expect(v('DATE(1900,2,28)')).toBe(59);
    expect(v('DATE(1900,2,29)')).toBe(60);
    expect(v('DATE(1900,3,1)')).toBe(61);
    expect(v('DATE(1900,1,0)')).toBe(0);
    expect(v('MONTH(60)*100+DAY(60)')).toBe(229);
    expect(v('DAY(0)')).toBe(0);
    expect(v('MONTH(0)')).toBe(1);
    expect(v('YEAR(0)')).toBe(1900);
    expect(v('DAY(61)')).toBe(1);
  });

  it('YEAR/MONTH/DAY follow §18.17.7 examples and range', () => {
    expect(v('DAY(DATE(2006,1,2))')).toBe(2);
    expect(v('DAY(DATE(2006,0,2))')).toBe(2);
    expect(v('DAY(DATE(2013,9,0))')).toBe(31);
    expect(v('MONTH(DATE(2006,0,2))')).toBe(12);
    expect(v('DAY(30000)')).toBe(18);
    expect(v('DAY(30000)', d1904)).toBe(19);
    expect(v('MONTH(30000)')).toBe(2);
    expect(v('MONTH(30000)', d1904)).toBe(2);
    expect(v('YEAR(45292.75)')).toBe(2024);
    expect(errorOf('YEAR(-1)')).toBe('#NUM!');
    expect(errorOf('YEAR(2958466)')).toBe('#NUM!');
    expect(reasonOf('DAY("2006/1/2 10:45 AM")')).toBe('textToNumber');
  });

  it('WEEKDAY follows §18.17.7.344', () => {
    expect(v('WEEKDAY(DATE(2006,2,1))')).toBe(4);
    expect(v('WEEKDAY(DATE(2006,2,1),11)')).toBe(3);
    expect(v('WEEKDAY(DATE(2006,2,1),12)')).toBe(2);
    expect(v('WEEKDAY(DATE(2006,2,1),3)')).toBe(2);
    expect(v('WEEKDAY(DATE(2006,2,1),2)')).toBe(3);
    expect(v('WEEKDAY(DATE(2006,2,1),17)')).toBe(4);
    expect(v('WEEKDAY(DATE(2006,2,1),16)')).toBe(5);
    expect(v('WEEKDAY(DATE(2006,2,1),1.9)')).toBe(4);
    expect(v('WEEKDAY(DATE(2006,2,1))', d1904)).toBe(4);
    expect(errorOf('WEEKDAY(1,4)')).toBe('#NUM!');
  });

  it('EDATE and EOMONTH follow §18.17.7.105/107', () => {
    expect(v('EDATE(DATE(2006,1,31),5)')).toBe(38_898);
    expect(v('EDATE(DATE(2004,2,29),12)')).toBe(38_411);
    expect(v('EDATE(DATE(2004,2,28),12)')).toBe(38_411);
    expect(v('EDATE(DATE(2004,1,15),-23)')).toBe(37_302);
    expect(v('EDATE(DATE(2006,1,31),5)', d1904)).toBe(37_436);
    expect(v('EOMONTH(DATE(2006,1,31),5)')).toBe(38_898);
    expect(v('EOMONTH(DATE(2004,1,15),-23)')).toBe(37_315);
    expect(v('EOMONTH(DATE(2004,1,15),-23)', d1904)).toBe(35_853);
    expect(v('_xlfn.IFNA(EOMONTH(45292.5,0.9),0)')).toBe(45_322);
    expect(errorOf('EDATE(-1,1)')).toBe('#NUM!');
    expect(errorOf('EDATE(DATE(2000,1,1),-1300)')).toBe('#NUM!');
    expect(reasonOf('EOMONTH(1,0)')).toBe('argument');
    expect(reasonOf('EDATE(TRUE,1)')).toBe('argument');
  });

  it('TODAY and NOW read the local calendar of the evaluation clock', () => {
    const now = new Date(2024, 0, 15, 18, 0, 0).getTime();
    expect(v('TODAY()', ctx({}, { now }))).toBe(45_306);
    expect(v('NOW()', ctx({}, { now }))).toBe(45_306.75);
    expect(v('TODAY()', ctx({}, { now, date1904: true }))).toBe(45_306 - 1462);
  });
});

describe('ROW / COLUMN / ROWS / COLUMNS', () => {
  it('read positions and dimensions', () => {
    const c = ctx({}, { row: 16, col: 4 });
    expect(v('ROW()', c)).toBe(16);
    expect(v('COLUMN()', c)).toBe(4);
    expect(v('ROW($E$17:$G$17)', c)).toBe(17);
    expect(v('COLUMN($E$17:$E$19)', c)).toBe(5);
    expect(v('ROWS($E$16:$G$18)', c)).toBe(3);
    expect(v('COLUMNS($E$16:$F$16)', c)).toBe(2);
    expect(v('ROWS(5)', c)).toBe(1);
    expect(reasonOf('ROW(5)', c)).toBe('argument');
  });
});

describe('CF outcome', () => {
  it('applies a format for TRUE or a nonzero number only', () => {
    const outcome = (f: string, c = ctx({ A1: 'x' })) => cfFormulaOutcome(evaluateFormula(f, c));
    expect(outcome('TRUE')).toBe('match');
    expect(outcome('2')).toBe('match');
    expect(outcome('0')).toBe('noMatch');
    expect(outcome('B1')).toBe('noMatch');
    expect(outcome('#N/A')).toBe('noMatch');
    expect(outcome('A1')).toBe('undetermined');
    expect(outcome('SUMPRODUCT(1)')).toBe('undetermined');
    expect(outcome('1+')).toBe('undetermined');
  });
});

describe('bounds and boundary cases', () => {
  it('reads text with digits but no number spelling as text', () => {
    const c = ctx({ A1: 'SKU123', A2: 'sku123', A3: 'Other', B1: 5 });
    expect(errorOf('"SKU123"+1', c)).toBe('#VALUE!');
    expect(v('COUNT("SKU1")', c)).toBe(0);
  });

  it('evaluates a long run of postfix percent signs iteratively', () => {
    expect(v(`1${'%'.repeat(8000)}=0`)).toBe(true);
    expect(v('5%%')).toBe(0.0005);
  });

  it('flushes results below the smallest normal number to zero', () => {
    expect(v('POWER(0.1,310)=0')).toBe(true);
    // Numeric text outside Excel's entry range does not convert.
    // Below 2.2251E-308 Excel reads "1E-309" as 0 but rejects "1E-320".
    expect(errorOf('"1E-320"+0')).toBe('#VALUE!');
    expect(v('IFERROR("1E-999"+0,42)')).toBe(42);
    expect(v('"1E-309"+0')).toBe(0);
    expect(reasonOf('"1E-315"+0')).toBe('textToNumber');
    expect(v('"0E-300"+0')).toBe(0);
    expect(errorOf('VALUE("0E309")')).toBe('#VALUE!');
    expect(errorOf('VALUE("0E-9999")')).toBe('#VALUE!');
    expect(v('VALUE("12345678901234567")-12345678901234500')).toBe(0);
    expect(v('ROUND(1.2345678901234567,16)&""')).toBe('1.23456789012345');
    expect(errorOf('VALUE("1E308")')).toBe('#VALUE!');
    expect(v('VALUE("9.99999999999999E307")')).toBe(9.99999999999999e307);
    expect(reasonOf('ROUNDDOWN(2.22507385850721E-308,309)=0')).toBe('numericTolerance');
  });

  it('COUNT does not count text outside the number range', () => {
    expect(v('COUNT("1E999")')).toBe(0);
    expect(v('COUNT("1E-320")')).toBe(0);
    expect(v('COUNT("1E-999")')).toBe(0);
    expect(v('COUNT("1E-309")')).toBe(1);
    expect(v('COUNT("1E308")')).toBe(0);
  });

  it('CONCAT reports a result over 32,767 characters as #VALUE!', () => {
    const long = 'x'.repeat(32_767);
    const cells: Record<string, Raw> = {};
    for (let r = 1; r <= 100; r++) cells[`A${r}`] = long;
    const c = ctx(cells);
    expect(errorOf('_xlfn.CONCAT($A$1:$A$100,$A$1:$A$100)', c)).toBe('#VALUE!');
    expect(reasonOf('_xlfn.CONCAT($A$1:$A$2,#N/A)', c)).toBe('argument');
    expect(errorOf('_xlfn.CONCAT(#N/A,$A$1:$A$2)', c)).toBe('#N/A');
  });

  it('shares parsed defined-name bodies between formulas', () => {
    const names = new Map<string, DefinedName>();
    names.set('BaseNums', { name: 'BaseNums', formula: `SUM(${Array(100).fill(1).join(',')})` });
    names.set('RepeatA', { name: 'RepeatA', formula: `SUM(${Array(20).fill('BaseNums').join(',')})` });
    names.set('RepeatB', { name: 'RepeatB', formula: `SUM(${Array(15).fill('RepeatA').join(',')})` });
    const c = ctx({}, { definedNames: names });
    for (let n = 0; n < 64; n++) expect(v(`RepeatB+${n}=${30_000 + n}`, c)).toBe(true);
  });

  it('counts UTF-16 code units as Compatibility Version 1 does', () => {
    expect(v('LEN("😀")')).toBe(2);
    expect(v('LEFT("😀",1)')).toBe('\ud83d');
    expect(v('RIGHT("😀",1)')).toBe('\ude00');
    expect(v('MID("a😀b",2,2)')).toBe('😀');
    expect(v('FIND("a","😀a")')).toBe(3);
    expect(v('UPPER("😀a")')).toBe('😀A');
  });

  it('changes case over the whole string', () => {
    expect(v('EXACT(LOWER("ΟΣ"),"ος")')).toBe(true);
    expect(reasonOf('UPPER("straße")')).toBe('textComparison');
  });

  it('MOD refuses a remainder the two documented readings disagree on', () => {
    expect(reasonOf('MOD(1,0.1)=0')).toBe('numericTolerance');
    expect(v('MOD(7.5,2)')).toBe(1.5);
    expect(v('MOD(-7.5,2)')).toBe(0.5);
  });

});

describe('review round 3 boundaries', () => {
  it('refuses an oversized defined name before parsing it', () => {
    const names = new Map<string, DefinedName>();
    names.set('Oversized', { name: 'Oversized', formula: `${'1+'.repeat(100_000)}1` });
    expect(reasonOf('Oversized=1', ctx({}, { definedNames: names }))).toBe('resource');
  });

  it('evaluates repeated comparisons of full-length cells', () => {
    const c = ctx({ A1: 'a'.repeat(32_767), B1: 'b'.repeat(32_767) });
    expect(v(`AND(${Array(17).fill('$A$1<>$B$1').join(',')})`, c)).toBe(true);
  });

  it('folds compatibility characters on demand across comparisons', () => {
    const prefix = '\uFDFA'.repeat(32_766);
    const c = ctx({ A1: prefix + 'a', B1: prefix + 'b', C1: prefix + 'c', D1: prefix + 'd' });
    expect(v('AND(A1<>"x",B1<>"x",C1<>"x",D1<>"x")', c)).toBe(true);
  });

  it('evaluates a full COUNTIF range 257 times through nested names', () => {
    const names = new Map<string, DefinedName>();
    names.set('Hits', { name: 'Hits', formula: 'COUNTIF($A$1:$A$4096,"x")' });
    names.set('Batch', { name: 'Batch', formula: Array(16).fill('Hits').join('+') });
    const c = ctx({ A4096: 'x' }, { definedNames: names });
    expect(v(`${Array(16).fill('Batch').join('+')}+Hits=257`, c)).toBe(true);
  });

  it('keeps legacy criteria results for long text within the range limit', () => {
    const cells: Record<string, Raw> = {};
    for (let r = 1; r <= 64; r++) cells[`A${r}`] = 'x'.repeat(32_767);
    const c = ctx(cells);
    for (const criteria of ['<>1', '>' + 'x'.repeat(32_766)]) {
      const withCriterion = ctx({ ...cells, B1: criteria });
      expect(v('COUNTIF(A1:A64,B1)', withCriterion)).toBe(64);
    }
    expect(v('COUNTIF(A1,"x")', c)).toBe(0);
    expect(v(`COUNTIF(B1:B4096,"${'x'.repeat(300)}")`, c)).toBe(0);
  });

  it('a negative count is #VALUE! even when fractional', () => {
    expect(errorOf('LEFT("abc",-0.5)')).toBe('#VALUE!');
    expect(errorOf('RIGHT("abc",-0.5)')).toBe('#VALUE!');
    expect(errorOf('MID("abc",1,-0.5)')).toBe('#VALUE!');
  });

  it('DATE floors negative fractions', () => {
    expect(v('DATE(2024,-0.5,1)')).toBe(45_231);
    expect(v('DATE(2024,1,-0.5)')).toBe(45_290);
    expect(errorOf('DATE(-0.5,1,1)')).toBe('#NUM!');
    expect(reasonOf('EDATE(45292,-0.5)')).toBe('argument');
  });

  it('EXP keeps a subnormal result', () => {
    expect(v('EXP(-710)>0')).toBe(true);
  });

  it('text with letters other than number-spelling letters is not a number', () => {
    expect(v('IFERROR("1x"+1,42)')).toBe(42);
  });

  it('MOD of safe integers is exact at any size', () => {
    expect(v('MOD(134217728,1)')).toBe(0);
    expect(v('MOD(-134217729,2)')).toBe(1);
  });
});

describe('review round 4 boundaries', () => {

  it('keeps an input subnormal for the consuming function', () => {
    expect(v('SIGN(EXP(-710))=1')).toBe(true);
    expect(v('ISNUMBER(LOG10(EXP(-710)))')).toBe(true);
  });

  it('does not fold dotless i with i', () => {
    expect(v('"i"="ı"')).toBe(false);
  });

  it('decides a comparison both 15-digit readings agree on', () => {
    expect(v('0.1+0.2>=0.3')).toBe(true);
    expect(v('0.1+0.2<>0.4')).toBe(true);
    expect(reasonOf('0.1+0.2>0.3')).toBe('numericTolerance');
  });

  it('truncates fractional rounding digits', () => {
    expect(v('ROUNDUP(12.34,1.5)')).toBe(12.4);
    expect(v('TRUNC(-23.456,-1.5)')).toBe(-20);
    expect(v('ROUNDUP(0,1.5)')).toBe(0);
  });

  it.each(['CEILING', 'FLOOR'])('%s preserves large exact multiples', fn => {
    for (const sig of [0.1, 0.5, 0.25, 1, 2, 4]) {
      expect(v(`${fn}(1E16,${sig})=1E16`)).toBe(true);
      expect(v(`${fn}(-1E16,${sig})=-1E16`)).toBe(true);
      expect(v(`${fn}(-1E16,-${sig})=-1E16`)).toBe(true);
      expect(errorOf(`${fn}(1E16,-${sig})`)).toBe('#NUM!');
    }
  });

  it('preserves a finite ROUND result when the 15-digit approximation overflows', () => {
    const c = ctx({ A1: Number.MAX_VALUE });
    expect(v('ROUND($A$1,-1)', c)).toBe(Number.MAX_VALUE);
    expect(v('IFERROR(ROUND($A$1,-1)>0,TRUE)', c)).toBe(true);
    expect(errorOf('ROUND($A$1,-308)', c)).toBe('#NUM!');
  });

  it.each(['ROUND', 'ROUNDUP', 'ROUNDDOWN', 'TRUNC', 'CEILING', 'FLOOR', 'MOD'])(
    '%s returns a typed result throughout the decimal exponent range', fn => {
      for (const x of [Number.MAX_VALUE, -Number.MAX_VALUE, Number.MIN_VALUE, -Number.MIN_VALUE]) {
        const c = ctx({ A1: x });
        for (let d = -400; d <= 400; d++) {
          const result = evaluateFormula(`${fn}($A$1,${d})`, c);
          if (result.kind === 'value') expect(Number.isFinite(result.value)).toBe(true);
          else expect(['error', 'unsupported']).toContain(result.kind);
        }
      }
    },
  );

  it('refuses a non-exact CEILING/FLOOR quotient past 2^53', () => {
    expect(reasonOf('CEILING(1,3E-17)=1')).toBe('numericTolerance');
    expect(reasonOf('FLOOR(1,3E-17)<1')).toBe('numericTolerance');
  });

  it('MID rejects a count of 2^31 or more', () => {
    expect(errorOf('MID("abc",1,2147483648)')).toBe('#VALUE!');
    expect(v('MID("abc",1,2147483647)')).toBe('abc');
  });

  it('bounds the parse cache by source size', () => {
    for (let n = 0; n < 256; n++) {
      expect(v(`${'1+'.repeat(4000)}0>=${4000 + n}`)).toBe(n === 0);
    }
  });
});

describe('review round 5 boundaries', () => {
  it('unary plus passes a single value with its type', () => {
    expect(v('SUM(+B1,2)=3', ctx({ B1: true }))).toBe(true);
    expect(v('SUM(B1,2)=2', ctx({ B1: true }))).toBe(true);
  });

  it('LEFT and RIGHT take a count past 2^31 as the whole text', () => {
    expect(v('LEFT("abc",2147483648)')).toBe('abc');
    expect(v('RIGHT("abc",2147483648)')).toBe('abc');
  });

  it('EXP keeps EXP(-710) and flushes EXP(-744); a rounded subnormal is unsupported', () => {
    expect(v('SIGN(EXP(-744))')).toBe(0);
    expect(reasonOf('EXP(-720)>0')).toBe('numericTolerance');
    expect(reasonOf('ROUND(EXP(-710),315)>0')).toBe('numericTolerance');
    expect(v('ROUND(EXP(-710),400)>0')).toBe(true);
  });

  it('refuses digit counts of 2^31 or more', () => {
    for (const f of ['ROUND(1.25,2147483648)', 'ROUNDUP(1.25,2147483648)', 'ROUNDDOWN(1.25,2147483648)', 'TRUNC(1.25,2147483648)']) {
      expect(reasonOf(f), f).toBe('argument');
    }
  });

  it('converts the left operand before the right operand\'s error wins', () => {
    expect(v('ISNA("x"+NA())')).toBe(false);
    expect(errorOf('"x"+NA()')).toBe('#VALUE!');
    expect(errorOf('NA()+"x"')).toBe('#N/A');
  });
});


describe('compatibility with the c22169a68 evaluator', () => {
  const cells = ctx({
    A1: 'Apple', A2: 'APPLE', A3: '*', A4: '~?', A5: 2, A6: '2', A7: true,
    A8: null, A9: '', A10: { error: '#N/A' }, A11: 'Ä', A12: '02', A13: '?',
    B1: 10, B2: '5', B3: 2, B4: true, B5: { error: '#REF!' }, B6: 12,
    B8: 0, B9: 8, B10: 11, C2: '',
  });
  const longRange = ctx(Object.fromEntries(Array.from({ length: 4096 }, (_, i) =>
    [`A${i + 1}`, i === 0 ? 'x' : 'Z'.repeat(300)])));

  const searchNames = new Map([
    ['P', { name: 'P', formula: 'SEARCH("x",DataText)' }],
    ['DataText', { name: 'DataText', formula: '$A$1' }],
  ]);
  const longSearch = ctx({ A1: 'x' + 'z'.repeat(32_766) }, { definedNames: searchNames });

  it.each([
    [`SUM(${Array(33).fill('P').join(',')})=33`, true, longSearch],
    ['SEARCH("p","aPple")', 2],
    ['SEARCH("*","Apple")', 'error'],
    ['SEARCH("?","a?b")', 2],
    ['SEARCH("~?","a~?b")', 2],
    ['SEARCH("~*","a*b")', 'error'],
    ['SEARCH("","")', 1],
    ['SEARCH("","abc",4)', 'error'],
    ['SEARCH("","abc",4.5)', 4],
    ['SEARCH("b","abc"," 2 ")', 2],
    ['SEARCH(TRUE,"untrue")', 3],
    ['SEARCH(2,"102")', 3],
    ['SEARCH("x","xx","1x")', 'error'],
    ['SEARCH("a","İa")', 3],
    ['SEARCH("x",#N/A)', 'error'],
    ['SEARCH(A1:A2,"APPLE")', 1],
    ['SEARCH("","a",A8)', 1],
    ['SEARCH("","a",A8:A9)', 'error'],
    ['COUNTIF(A1:A13,"apple")', 2],
    ['COUNTIF(A1:A13,"A*")', 0],
    ['COUNTIF(A1:A13,"*")', 1],
    ['COUNTIF(A1:A13,"?")', 1],
    ['COUNTIF(A1:A13,"~?")', 1],
    ['COUNTIF(A1:A13,"~*")', 0],
    ['COUNTIF(A1:A13,"<>Apple")', 11],
    ['COUNTIF(A1:A13,">=2")', 8],
    ['COUNTIF(A1:A13,"<=2")', 7],
    ['COUNTIF(A1:A13,">2")', 6],
    ['COUNTIF(A1:A13,"<2")', 5],
    ['COUNTIF(A1:A13,2)', 1],
    ['COUNTIF(A1:A13,"02")', 2],
    ['COUNTIF(A1:A13,"=2")', 2],
    ['COUNTIF(A1:A13,TRUE)', 1],
    ['COUNTIF(A1:A13,"TRUE")', 1],
    ['COUNTIF(A1:A13,"")', 2],
    ['COUNTIF(A1:A13,"=")', 2],
    ['COUNTIF(A1:A13,"<>")', 11],
    ['COUNTIF(A1:A13,A8)', 1],
    ['COUNTIF($A$1:$A$4096,"x")=1', true, longRange],
    ['COUNTIF($C$1:$C$2,IFERROR($D$1,"x"))=2', true],
    ['COUNTIF($C$1:$C$2,IFERROR(#N/A,$D$1))', 2],
    ['COUNTIF(A1:A13,A8:A9)', 0],
    ['COUNTIF(A1:A13,"#N/A")', 1],
    ['COUNTIF(A1:A13,"#n/a")', 0],
    ['COUNTIF(A1:A13,#N/A)', 'unsupported'],
    ['COUNTIF(A1:A13,"ä")', 0],
    ['SUMIF(A1:A13,"apple",B1)', 10],
    ['SUMIF(A1:A13,2,B1)', 0],
    ['SUMIF(A1:A13,"2",B1)', 12],
    ['SUMIF(A1:A13,"~?",B1)', 0],
    ['SUMIF(A1:A13,"",B1)', 8],
    ['SUMIF(A1:A13,"#N/A",B1)', 11],
    ['SUMIF(A1:A13,"missing",B1)', 0],
    ['SUMIF(A1:A2,"apple",IF(TRUE,B1,B3))', 10],
    ['AVERAGEIF(A1:A13,"apple",B1)', 5],
    ['AVERAGEIF(A1:A13,2,B1)', 0],
    ['AVERAGEIF(A1:A13,"2",B1)', 6],
    ['AVERAGEIF(A1:A13,"~?",B1)', 0],
    ['AVERAGEIF(A1:A13,"",B1)', 4],
    ['AVERAGEIF(A1:A13,"#N/A",B1)', 11],
    ['AVERAGEIF(A1:A13,"missing",B1)', 'error'],
    ['AVERAGEIF(A1:A2,"apple",IF(TRUE,B1,B3))', 5],
    ['COUNTIFS(A1:A13,"apple")', 'unsupported'],
    ['COUNTIFS(A1:A13,2,B1:B13,">0")', 'unsupported'],
    ['SUMIFS(B1:B13,A1:A13,"*")', 'unsupported'],
    ['AVERAGEIFS(B1:B13,A1:A13,"<>")', 'unsupported'],
    ['IFS("no",7,TRUE,9)', 7],
    ['IFS(TRUE,1,FALSE,#REF!)', 'error'],
    ['IFS(FALSE,1)', 'error'],
    ['IFS(FALSE,B1:B6,TRUE,9)', 'error'],
    ['IFS(TRUE,#N/A,FALSE,A1:A5000)', 'unsupported'],
    ['COUNTIF(IFERROR(A1:A2,8),"apple")', 1],
  ] as const)('%s', (formula, expected, context = cells) => {
    const result = evaluateFormula(formula, context);
    expect(result.kind === 'value' ? result.value : result.kind).toBe(expected);
  });
});
