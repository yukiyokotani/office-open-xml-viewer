import { describe, expect, it } from 'vitest';
import { cfFormulaOutcome, evaluateFormula, FormulaPass, type EvalCtx } from './formula.js';
import { applyAutoRowHeights, derivedAutoRowHeights, hasPreparedAutoRowHeights } from './renderer.js';
import { worksheetWithAutoRowHeights } from './render-orchestrator.js';
import type { Cell, CellValue, DefinedName, Styles, Worksheet } from './types.js';

// Stage 1 of #1547: every rule below is fixed by ECMA-376 §18.17, the
// Microsoft function documentation or [MS-XLSB] 2.5.98.6; inputs whose Excel
// result no document fixes are typed `unsupported`.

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

describe('formula pass work budget', () => {
  it('bounds wildcard backtracking across cells and nested passes', () => {
    const cells = ctx({ A1: 'a'.repeat(32767), B1: '*' + 'A'.repeat(255) + 'B' });
    const short = 'SEARCH("a?c","xabc")';
    const pass = new FormulaPass();
    const start = performance.now();
    pass.run(() => {
      for (let row = 1; row <= 64; row++) {
        expect(reasonOf('ISERROR(SEARCH($B$1,$A$1))', { ...cells, row })).toBe('resource');
        if (row === 1) expect(v(short)).toBe(2); // one refusal leaves work for later cells
      }
      expect(new FormulaPass().run(reasonOf, short)).toBe('resource');
      expect(v('2+2')).toBe(4);
    });
    // The pass stops after eight cell budgets (~0.45 s idle); 64 per-cell
    // budgets would take several seconds. The margin covers a loaded runner.
    expect(performance.now() - start).toBeLessThan(4000);
    expect(v(short)).toBe(2);
    expect(pass.run(reasonOf, short)).toBe('resource');
    expect(pass.exhausted).toBe(true);
    expect(new FormulaPass().run(v, short)).toBe(2);
  });

  it('matches a 4096-cell SUM across 600 cells in one pass', () => {
    const cells = ctx({ A1: 1 });
    new FormulaPass().run(() => {
      for (let row = 1; row <= 600; row++) {
        expect(cfFormulaOutcome(value('SUM($A$1:$A$4096)>0', { ...cells, row }))).toBe('match');
      }
    });
  });

  it('matches a full-length ASCII literal SEARCH across 100 cells in one pass', () => {
    const cells = ctx({ A1: 'x' + 'a'.repeat(32766) });
    new FormulaPass().run(() => {
      for (let row = 1; row <= 100; row++) {
        expect(cfFormulaOutcome(value('SEARCH("x",$A$1)=1', { ...cells, row }))).toBe('match');
      }
    });
  });

  it('bounds repeated COUNTIFS range reads across a viewport', () => {
    const cells = ctx({ Z1: 0 });
    const pairs = Array(127).fill('$Z$1:$Z$4096,0').join(',');
    const formula = `COUNTIFS(${pairs})=1`;
    const pass = new FormulaPass();
    const start = performance.now();
    pass.run(() => {
      for (let row = 1; row <= 128; row++) {
        const result = value(formula, { ...cells, row });
        if (pass.exhausted) expect(result).toMatchObject({ kind: 'unsupported', reason: 'resource' });
        else expect(cfFormulaOutcome(result)).toBe('match');
        if (row === 1) expect(pass.exhausted).toBe(false);
      }
    });
    expect(pass.exhausted).toBe(true);
    expect(performance.now() - start).toBeLessThan(1500);
  });

  it('refits provisional row heights when measurement exhausts the pass', () => {
    const pairs = Array(127).fill('$Z$1:$Z$4096,0').join(',');
    const sheet: Worksheet = {
      name: 'CF', colWidths: {}, rowHeights: {}, defaultColWidth: 8, defaultRowHeight: 15,
      mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
      rows: Array.from({ length: 24 }, (_, i) => ({
        index: i + 1, height: null,
        cells: [{ row: i + 1, col: 1, styleIndex: 0, value: { type: 'text', text: 'one\ntwo' } }],
      })),
      conditionalFormats: [{
        sqref: [{ top: 1, bottom: 24, left: 1, right: 1 }],
        rules: [{ type: 'expression', formula: `COUNTIFS(${pairs})=0`, priority: 1, dxfId: null, stopIfTrue: false }],
      }],
    };
    const styles: Styles = { fonts: [], fills: [], borders: [], cellXfs: [], numFmts: [], dxfs: [] };
    const canvas = {
      canvas: { width: 1, height: 1 }, save() {}, restore() {},
      measureText: (text: string) => ({ width: text.length * 7 }),
    } as unknown as CanvasRenderingContext2D;
    const pass = new FormulaPass();
    pass.run(applyAutoRowHeights, canvas, sheet, styles);
    expect(pass.exhausted).toBe(true);
    expect(sheet.rowHeights[24]).toBeGreaterThan(sheet.defaultRowHeight);
    expect(derivedAutoRowHeights(sheet).size).toBe(0);
    expect(hasPreparedAutoRowHeights(sheet)).toBe(false);
    const projection = worksheetWithAutoRowHeights(canvas, sheet, styles);
    expect(projection).not.toBe(sheet);
    expect(projection.rowHeights[24]).toBeGreaterThan(sheet.defaultRowHeight);
    expect(hasPreparedAutoRowHeights(projection)).toBe(false);
    expect(worksheetWithAutoRowHeights(canvas, sheet, styles)).not.toBe(projection);
  });

  it('evaluates ordinary wildcard SEARCH and COUNTIF throughout a pass', () => {
    const cells = ctx({ A1: 'apples', A2: 'pears', A3: 'grapes' });
    new FormulaPass().run(() => {
      for (let row = 1; row <= 100; row++) {
        const cell = { ...cells, row };
        expect(v('SEARCH("p?l",$A$1)', cell)).toBe(2);
        expect(v('COUNTIF($A$1:$A$3,"*es")', cell)).toBe(2);
      }
    });
  });
});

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

  it('checks arity, including pairs', () => {
    for (const formula of ['NOT()', 'IF(TRUE)', 'ROUND(1)', 'COUNTIFS(A1:A2,1,A1:A2)', 'SUMIFS(A1:A2,A1:A2)']) {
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
    expect(reasonOf('1E17&""')).toBe('numberToText');
    expect(reasonOf('0.00001&""')).toBe('numberToText');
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

  it('refuses text whose equality or order depends on undocumented folding', () => {
    for (const f of ['"Ａ"="A"', '"ｱ"="ア"', '"あ"="ア"', '"é"="e"', '"a-b"="ab"', '"ß"="ss"']) {
      expect(reasonOf(f), f).toBe('textComparison');
    }
    for (const f of ['"a b"<"ab"', '"a-b"<"ab"', '"é"<"f"', '"あ"<"い"']) {
      expect(reasonOf(f), f).toBe('textComparison');
    }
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

  it('IFS returns the first TRUE branch or #N/A', () => {
    expect(v('_xlfn.IFS(FALSE,1,TRUE,2)')).toBe(2);
    expect(errorOf('_xlfn.IFS(FALSE,1)')).toBe('#N/A');
    expect(reasonOf('_xlfn.IFS(FALSE,1/0,TRUE,2)')).toBe('argument');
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

  it('FIND is case-sensitive; SEARCH is case-insensitive with wildcards', () => {
    expect(v('FIND("de","abcdef")')).toBe(4);
    expect(errorOf('FIND("D","abcdef")')).toBe('#VALUE!');
    expect(v('FIND("","abc",2)')).toBe(2);
    expect(v('SEARCH("de","abcdEF")')).toBe(4);
    expect(v('SEARCH("?c*e","abcdEF")')).toBe(2);
    expect(v('SEARCH("x~","x~")')).toBe(1);
    expect(v('SEARCH("~*","a*b")')).toBe(2);
    expect(v('SEARCH("~?","a?b")')).toBe(2);
    expect(errorOf('SEARCH("x?","ax")')).toBe('#VALUE!');
    expect(v('SEARCH("完了","作業（完了）")')).toBe(4);
    expect(reasonOf('SEARCH("a","Ａ")')).toBe('textComparison');
    expect(v('SEARCH("~a","x~a")')).toBe(2); // a tilde before another character is itself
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

describe('criteria functions', () => {
  // §18.17.7.55 examples.
  const nums = ctx({ A1: 3, B1: 10, C1: 7, D1: 10 });
  const fruit = ctx({ A2: 'apples', B2: 'oranges', C2: 'grapes', D2: 'melons' });

  it('compares with an optional operator', () => {
    expect(v('COUNTIF(A1:D1,"=10")', nums)).toBe(2);
    expect(v('COUNTIF(A1:D1,10)', nums)).toBe(2);
    expect(v('COUNTIF(A1:D1,">5")', nums)).toBe(3);
    expect(v('COUNTIF(A1:D1,"<>10")', nums)).toBe(2);
    expect(v('SUMIF(A1:D1,">5")', nums)).toBe(27);
    expect(v('SUMIF(A1:D1,"<>10")', nums)).toBe(10);
  });

  it('matches text case-insensitively with wildcards', () => {
    expect(v('COUNTIF(A2:D2,"*es")', fruit)).toBe(3);
    expect(v('COUNTIF(A2:D2,"??a*")', fruit)).toBe(2);
    expect(v('COUNTIF(A2:D2,"*l*")', fruit)).toBe(2);
    expect(v('COUNTIF(A2:D2,"APPLES")', fruit)).toBe(1);
    expect(v('COUNTIF(A2:D2,"<>apples")', fruit)).toBe(3);
    expect(v('COUNTIF(A2:D2,">m")', fruit)).toBe(2);
    expect(v('SUMIF(A2:B2,"*es",C3:D3)', ctx({ A2: 'apples', B2: 'melons', C3: 10, D3: 15 }))).toBe(10);
  });

  it('handles empty, wildcard-only and error criteria', () => {
    const c = ctx({ A1: 'x', A2: '', A4: 5, A5: { error: '#N/A' } });
    expect(v('COUNTIF(A1:A5,"")', c)).toBe(2); // empty text and empty cell
    expect(v('COUNTIF(A1:A1,"<>")', c)).toBe(1);
    expect(v('COUNTIF(A3:A4,"<>")', c)).toBe(1);
    expect(reasonOf('COUNTIF(A1:A4,"<>")', c)).toBe('argument'); // empty text
    expect(v('COUNTIF(A1:A5,"*")', c)).toBe(2); // text cells only
    expect(v('COUNTIF(A1:A5,"#N/A")', c)).toBe(1);
    expect(reasonOf('COUNTIF(A1:A4,"=")', c)).toBe('argument');
    expect(v('COUNTIF(A1:A5,"<>x")', c)).toBe(4); // the error cell counts
  });

  it('matches quoted Boolean equality criteria only against the corresponding logical', () => {
    const c = ctx({ B1: true, B2: false, B3: 'TRUE', B4: 'FALSE', B5: 1, B6: 0 });
    for (const criterion of ['TRUE', 'true', '=TRUE', 'FALSE', '=false']) {
      const row = criterion.toUpperCase().endsWith('TRUE') ? 1 : 2;
      expect(v(`COUNTIF($B${row},"${criterion}")`, c)).toBe(1);
      expect(v(`COUNTIF(B1:B6,"${criterion}")`, c)).toBe(1);
    }
  });

  it('refuses criteria and cells whose matching is not documented', () => {
    const c = ctx({ A1: '5', A2: 5, A3: true, B1: 1 });
    expect(reasonOf('COUNTIF(A1:A2,5)', c)).toBe('argument'); // numeric text cell
    expect(reasonOf('COUNTIF(A2:A3,"<>TRUE")', c)).toBe('argument');
    expect(reasonOf('COUNTIF(A2:A3,">FALSE")', c)).toBe('argument');
    expect(reasonOf('COUNTIF(A2:A3,">1/1/2024")', c)).toBe('argument');
    expect(reasonOf('COUNTIF(A2:A3,C1)', c)).toBe('argument'); // empty criteria cell
    expect(reasonOf('COUNTIF(A2:A3,#N/A)', c)).toBe('argument');
    expect(reasonOf('COUNTIF(1,1)', c)).toBe('argument');
    expect(v('COUNTIF(A2:A3,TRUE)', c)).toBe(1);
  });

  it('resizes sum and average ranges from their top-left cell', () => {
    const c = ctx({ A1: 1, B1: 2, A2: 2, B2: 1, D1: 10, E1: 20, D2: 30, E2: 40, D3: 1000 });
    expect(v('SUMIF(A1:B2,1,D1)', c)).toBe(50);
    expect(v('SUMIF(A1:B2,1,D1:D5000)', c)).toBe(50);
    expect(v('AVERAGEIF(A1:B2,1,D1)', c)).toBe(25);
    expect(reasonOf('SUMIF(A1:B2,1,XFD1)', c)).toBe('reference');
  });

  it('AVERAGEIF ignores empty cells and reports no match as #DIV/0!', () => {
    const c = ctx({ A2: 10, A3: 20, A4: 30, B2: 'x' });
    expect(v('AVERAGEIF(A2:A4,">15")', c)).toBe(25);
    expect(errorOf('AVERAGEIF(A2:A4,">99")', c)).toBe('#DIV/0!');
    expect(errorOf('AVERAGEIF(A2:A4,">15",C2)', c)).toBe('#DIV/0!');
    expect(errorOf('AVERAGEIF(A2:A4,10,B2)', c)).toBe('#DIV/0!'); // matched text is ignored
    expect(v('AVERAGEIF(A2:A3,10,B2:B3)', ctx({ A2: 10, A3: 10, B2: 'x', B3: 0 }))).toBe(0);
    expect(reasonOf('AVERAGEIF(A2:A2,10,B2)', ctx({ A2: 10, B2: true }))).toBe('argument');
  });

  it('the IFS forms need equal-sized ranges', () => {
    // §18.17.7.56 example.
    const c = ctx({ B2: 'Yes', C2: 'No', D2: 'No', B3: 'Yes', C3: 'Yes', D3: 'No',
      B4: 'Yes', C4: 'Yes', D4: 'Yes', B5: 'No', C5: 'Yes', D5: 'Yes', E2: 1, E3: 2, E4: 3, E5: 4 });
    expect(v('COUNTIFS(B2:D2,"=Yes")', c)).toBe(1);
    expect(v('COUNTIFS(B2:B5,"=Yes",C2:C5,"=Yes")', c)).toBe(2);
    expect(v('COUNTIFS(B5:D5,"=Yes",B3:D3,"=Yes")', c)).toBe(1);
    expect(v('SUMIFS(E2:E5,B2:B5,"Yes",C2:C5,"Yes")', c)).toBe(5);
    expect(v('AVERAGEIFS(E2:E5,B2:B5,"Yes")', c)).toBe(2);
    expect(errorOf('COUNTIFS(B2:B5,"Yes",C2:C4,"Yes")', c)).toBe('#VALUE!');
    expect(errorOf('SUMIFS(E2:E4,B2:B5,"Yes")', c)).toBe('#VALUE!');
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
    expect(v('COUNTIF($A$1:$A$3,"SKU123")', c)).toBe(2);
    expect(v('COUNTIF($A$1:$A$3,"<>SKU123")', c)).toBe(1);
    expect(v('COUNTIF($A$1:$B$1,5)', c)).toBe(1);
    expect(errorOf('"SKU123"+1', c)).toBe('#VALUE!');
    expect(v('COUNT("SKU1")', c)).toBe(0);
    for (const f of ['COUNTIF($A$1:$A$3,"Jan 2024")', 'COUNTIF($A$1:$A$3,"2024年1月")', 'COUNTIF($A$1:$A$3,"R6.1.1")', 'COUNTIF($A$1:$A$3,"3pm")']) {
      expect(reasonOf(f, c), f).toBe('argument');
    }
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

  it('bounds wildcard matching work', () => {
    // A leading * needs only the first start position.
    const lead = ctx({ A1: `*${'a'.repeat(50)}b`, B1: 'a'.repeat(2000), C1: `${'a'.repeat(1990)}${'a'.repeat(50)}b` });
    expect(errorOf('SEARCH($A$1,$B$1)', lead)).toBe('#VALUE!');
    expect(v('SEARCH($A$1,$C$1)', lead)).toBe(1);
    // Otherwise every SEARCH and criteria range of one evaluation shares
    // one bounded budget.
    const c = ctx({ A1: `a*${'a'.repeat(50)}b`, B1: 'a'.repeat(2000) });
    const t0 = Date.now();
    expect(value(`SUM(${Array(60).fill('SEARCH($A$1,$B$1)').join(',')})`, c)).toMatchObject({ kind: 'unsupported', reason: 'resource' });
    expect(Date.now() - t0).toBeLessThan(1000);
    expect(v('SEARCH("*b","aab")')).toBe(1);
    expect(v('SEARCH("a?c","xabc")')).toBe(2);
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
    expect(v('FIND("a","😀a")')).toBe(3);
    expect(reasonOf('COUNTIF($A$1,"??")', ctx({ A1: '😀' }))).toBe('textComparison');
    expect(v('SEARCH("𐐀","𐐨")')).toBe(1);
    expect(v('ISNUMBER(SEARCH("σ","ς"))')).toBe(true);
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

  it('reads a wildcard criterion with digits as text', () => {
    expect(v('COUNTIF($A$1:$A$2,"*123")', ctx({ A1: 'SKU123', A2: 123 }))).toBe(1);
  });

  it('refuses matched logical targets in SUMIFS and AVERAGEIFS', () => {
    const cells = ctx({ A1: true, A2: false, A3: 7, B1: 1, B2: 2, B3: 3 });
    for (const fn of ['SUMIFS', 'AVERAGEIFS']) {
      for (const criterion of [1, 2]) {
        expect(reasonOf(`${fn}(A1:A3,B1:B3,${criterion})`, cells)).toBe('argument');
      }
      expect(v(`${fn}(A1:A3,B1:B3,3)`, cells)).toBe(7);
    }
    expect(v('SUMIF(B1:B3,1,A1:A3)', cells)).toBe(0);
  });

  it('AVERAGEIFS refuses an empty criteria cell whose reading as 0 matters', () => {
    const c = ctx({ A1: 10, A2: 20, B2: 'x' });
    expect(reasonOf('AVERAGEIFS(A1:A1,B1:B1,0)', c)).toBe('argument');
    expect(v('AVERAGEIFS(A1:A2,B1:B2,"x")', c)).toBe(20);
    expect(v('AVERAGEIF(A1:A2,">5")', c)).toBe(15);
  });
});

describe('review round 3 boundaries', () => {
  it('refuses an oversized defined name before parsing it', () => {
    const names = new Map<string, DefinedName>();
    names.set('Oversized', { name: 'Oversized', formula: `${'1+'.repeat(100_000)}1` });
    expect(reasonOf('Oversized=1', ctx({}, { definedNames: names }))).toBe('resource');
  });

  it('bounds repeated criteria scans of long text', () => {
    const cells: Record<string, Raw> = {};
    const long = 'x'.repeat(32_767);
    for (let r = 1; r <= 4096; r++) cells[`A${r}`] = long;
    const c = ctx(cells);
    const pairs = Array(127).fill('$A$1:$A$4096,"<>1"').join(',');
    const t0 = Date.now();
    expect(reasonOf(`COUNTIFS(${pairs})>0`, c)).toBe('resource');
    expect(Date.now() - t0).toBeLessThan(2000);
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

  it('finds a long ASCII literal without exhausting the budget', () => {
    const c = ctx({ A1: `${'a'.repeat(140)}b`, B1: `${'a'.repeat(8192)}b` });
    expect(v('SEARCH($A$1,$B$1)', c)).toBe(8053);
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
  it('bounds relational criteria scans of long text', () => {
    const cells: Record<string, Raw> = {};
    const long = 'X'.repeat(32_767);
    for (let r = 1; r <= 4096; r++) cells[`A${r}`] = long;
    const pairs = Array(127).fill('$A$1:$A$4096,">a"').join(',');
    const t0 = Date.now();
    expect(reasonOf(`COUNTIFS(${pairs})>0`, ctx(cells))).toBe('resource');
    expect(Date.now() - t0).toBeLessThan(2000);
  });

  it('keeps an input subnormal for the consuming function', () => {
    expect(v('SIGN(EXP(-710))=1')).toBe(true);
    expect(v('ISNUMBER(LOG10(EXP(-710)))')).toBe(true);
  });

  it('does not fold dotless i with i', () => {
    expect(v('ISERROR(SEARCH("i","ı"))')).toBe(true);
    expect(v('"i"="ı"')).toBe(false);
    expect(v('COUNTIF($A$1,"i")', ctx({ A1: 'ı' }))).toBe(0);
  });

  it('counts an error cell under a numeric "<>" criterion', () => {
    expect(v('COUNTIF($A$1,"<>1")', ctx({ A1: { error: '#N/A' } }))).toBe(1);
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

  it('refuses a CEILING/FLOOR quotient past 2^53', () => {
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

  it('matches error criteria case-insensitively and a literal tilde', () => {
    expect(v('COUNTIF($D$1,"#n/a")', ctx({ D1: { error: '#N/A' } }))).toBe(1);
    expect(v('COUNTIF($H$2,"x~")', ctx({ H2: 'x~' }))).toBe(1);
    expect(v('COUNTIF($C$3,"x~z")', ctx({ C3: 'x~z' }))).toBe(1);
  });

  it('converts the left operand before the right operand\'s error wins', () => {
    expect(v('ISNA("x"+NA())')).toBe(false);
    expect(errorOf('"x"+NA()')).toBe('#VALUE!');
    expect(errorOf('NA()+"x"')).toBe('#N/A');
  });
});

