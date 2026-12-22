import { describe, expect, it } from 'vitest';
import { beginCfPass, compileCf, evaluateCf, textRules } from './conditional-format.js';
import { evaluateFormula, workDone, workKept } from './formula-fixture.js';
import { FormulaFailure } from './formula-values.js';
import type { CellValue, CfRule, Dxf, Worksheet } from './types.js';

// The cost of conditional-formatting formulas (#1547): a rule is drawn for all
// its matching cells or for none, whatever other rules cost and wherever and
// however often the sheet was painted, and work is not repeated for each cell.

type Raw = number | string | boolean | null;
const cellValue = (v: Raw): CellValue => (v === null ? { type: 'empty' }
  : typeof v === 'number' ? { type: 'number', number: v }
  : typeof v === 'string' ? { type: 'text', text: v } : { type: 'bool', bool: v });

const DXFS: Dxf[] = ['#111111', '#222222'].map((fgColor) => (
  { font: null, fill: { patternType: 'solid', fgColor, bgColor: fgColor }, border: null }));
const BOLD = { font: { bold: true }, fill: null, border: null } as unknown as Dxf;

const COLS = 8;
/** `rows` rows of `row(r)` under a header, with one rule on them per formula. */
function sheet(rows: number, row: (r: number) => Raw[], formulas: string[], rule: Partial<CfRule> = {}, dxfs = DXFS) {
  const worksheet: Worksheet = {
    name: 'Sheet1',
    rows: Array.from({ length: rows }, (_, i) => ({
      index: i + 1, height: null,
      cells: row(i + 1).map((v, c) => ({ row: i + 1, col: c + 1, styleIndex: 0, value: cellValue(v) })),
    })),
    colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
    conditionalFormats: formulas.map((formula, i) => ({
      sqref: [{ top: 2, left: 1, bottom: rows, right: COLS }],
      rules: [{ type: 'expression', formula, dxfId: i, priority: i + 1, stopIfTrue: false, ...rule } as CfRule],
    })),
  };
  return compileCf(worksheet, undefined, dxfs);
}

/** The work done for one cell of a sheet with one rule. */
const work = (cf: ReturnType<typeof compileCf>, row: number, col = 1) => {
  const before = workKept(cf.sheet!);
  evaluateCf(cf.cellIndex.get(`${row}:${col}`), row, col, cf, DXFS);
  return workDone(cf.compiled[0]!.formulas![0]!, cf.sheet!) + workKept(cf.sheet!) - before;
};
/** How many results were computed and kept. */
const results = (cf: ReturnType<typeof compileCf>) => [...cf.sheet!.store.results.values()].reduce((sum, all) => sum + all.size, 0);
const refused = (cf: ReturnType<typeof compileCf>) => cf.compiled.map(({ formulas }) => formulas![0]!.node instanceof FormulaFailure);

/** The formatted cells of each rule in the 50 rows from `top`. */
function paint(cf: ReturnType<typeof compileCf>, top: number): number[] {
  beginCfPass(cf);
  const counts = DXFS.map(() => 0);
  for (let row = top; row < top + 50; row++) {
    for (let col = 1; col <= COLS; col++) {
      const color = evaluateCf(cf.cellIndex.get(`${row}:${col}`), row, col, cf, DXFS).fill?.fgColor;
      DXFS.forEach((dxf, i) => { if (color === dxf.fill!.fgColor) counts[i]!++; });
    }
  }
  return counts;
}

const ROWS = 5000;
// Column B repeats A's pair every 1,000 rows from row 3,001 on; C is "Late" in every row.
const orders = (r: number): Raw[] => [r > 3000 ? `n${r % 1000}` : `u${r}`, r > 3000 ? `m${r % 1000}` : r, 'Late', (r * 7919) % 5003];

const COSTLY = `SUMPRODUCT(${'ABCDEFGHABCDEFGH'.split('').map((c) => `(${c}$2:${c}$${ROWS}<=${c}2)`).join('*')})>0`;

describe('conditional-formatting cost', { timeout: 30_000 }, () => {
  it.each([
    `SUMPRODUCT(($A$2:$A$${ROWS}=$A2)*($B$2:$B$${ROWS}=$B2))>99`,
    `SUMPRODUCT((A$2:A$${ROWS}=A2)*(B$2:B$${ROWS}=B2))>9999`,
    `$D2<PERCENTILE($D$2:$D$${ROWS},0.5)-9999`,
    `$D2>LARGE($D$2:$D$${ROWS},1)`,
    'COUNTIFS($A:$A,$A2,$B:$B,$B2)>99',
    `COUNTIF($A$2:$D$${ROWS},A2)>9999`,
    'COUNTIF($A$2:$A2,$A2)>99',
    // More than any viewport may cost: the rule itself is left out.
    COSTLY,
  ])('draws a simple rule in every row beside %s', (formula) => {
    const cf = sheet(ROWS, orders, [formula, '$C2="Late"']);
    for (const top of [2, 1500, 3700, ROWS - 49]) expect([top, paint(cf, top)]).toEqual([top, [0, 50 * COLS]]);
  });

  it('draws an expensive rule for each matching cell at every scroll position', () => {
    const cf = sheet(ROWS, orders, [`SUMPRODUCT(($A$2:$A$${ROWS}=$A2)*($B$2:$B$${ROWS}=$B2))>1`, '$C2="Late"']);
    const all = 50 * COLS;
    for (const [top, duplicates] of [[2, 0], [2976, 25], [3500, 50], [ROWS - 49, 50], [2, 0]] as const) {
      expect([top, paint(cf, top)]).toEqual([top, [duplicates * COLS, all - duplicates * COLS]]);
    }
  });

  it('leaves out a rule above the limit in every cell and keeps cheaper ones of any priority', () => {
    const cf = sheet(ROWS, orders, [COSTLY, '$C2="Late"']);
    expect(refused(cf)).toEqual([true, false]);
    for (const top of [2, ROWS - 49]) expect(paint(cf, top)).toEqual([0, 50 * COLS]);
    // The same test over a few rows is admitted.
    expect(paint(sheet(60, orders, [COSTLY.replaceAll(String(ROWS), '60')]), 2)[0]).toBeGreaterThan(0);
  });

  // An item list of which every name occurs in some description.
  const DESCRIPTIONS = (r: number): Raw[] => [`item${r}`, `${'pump valve motor filter gasket '.repeat(2)}item${r}`, r];
  const contains = (rows: number) => `COUNTIF($B$2:$B$${rows},"*"&$A2&"*")>0`;

  it.each([[1000, 60], [3000, 12]])('formats the same cells in every paint of %d rows with %d rules', (rows, count) => {
    const cf = sheet(rows, DESCRIPTIONS, [contains(rows), ...Array.from({ length: count - 1 }, (_, i) => `$C2=-${i + 1}`)]);
    for (const top of [2, 2, rows - 49, 2]) expect([top, paint(cf, top)]).toEqual([top, [50 * COLS, 0]]);
  });

  it('decides about a rule without regard to other expensive ones', () => {
    const cf = sheet(1000, DESCRIPTIONS, Array.from({ length: 40 }, (_, i) => `COUNTIF($B$2:$B$1000,"*"&$A2&"*")>${40 - i}-40`));
    expect(refused(cf)).not.toContain(true);
    expect(paint(cf, 2)).toEqual([50 * COLS, 0]);
  });

  /** The bold rows of `cf` as the row-height sweep finds them. */
  const sweep = (cf: ReturnType<typeof compileCf>, rows: number) => {
    beginCfPass(cf);
    const rules = textRules(cf, [BOLD]);
    let bold = 0;
    for (let row = 2; row <= rows; row++) if (evaluateCf(cf.cellIndex.get(`${row}:1`), row, 1, cf, [BOLD], rules).fontBold) bold++;
    return bold;
  };

  it('formats in a sweep what it formats in a paint', () => {
    const cf = sheet(2000, DESCRIPTIONS, [contains(2000)], {}, [BOLD]);
    expect(sweep(cf, 2000)).toBe(1999);
    // Too expensive for every row: neither, while a colour is painted.
    const rows = 20_000;
    const twice = `SUMPRODUCT(($A$2:$A$${rows}<=$A2)*($B$2:$B$${rows}<=$B2))>0`;
    const heavy = sheet(rows, orders, [twice], {}, [BOLD]);
    expect(refused(heavy)).toEqual([true]);
    expect(sweep(heavy, 50)).toBe(0);
    beginCfPass(heavy);
    expect(evaluateCf(heavy.cellIndex.get('2:1'), 2, 1, heavy, [BOLD]).fontBold).toBeUndefined();
    expect(paint(sheet(rows, orders, [twice]), 2)).toEqual([50 * COLS, 0]);
  });

  it.each([
    ['VLOOKUP($A2,$A:$Z,5,FALSE)>4000', 60], ['COUNTIF($A:$A,$A2)>1', 60], ['COUNTIF(A:A,A2)>1', 60], ['MATCH($A2,$A:$A,0)<9', 60],
    ['$B2=INDEX($C:$C,MATCH($A2,$A:$A,0))+1', 60], ['COUNTIFS($A:$A,$A2,$B:$B,">0")>1', 60],
    // One unit for each value there is, and none for the blanks below.
    ['SUM($B:$B)>0', 20_100],
  ])('reads %s off an index, without the blank cells', (formula, most) => {
    const cf = sheet(20_000, (r) => [`ID${r % 19_980}`, r, r, r, r % 5000, r, r, r], [formula]);
    for (const row of [2, 10_000, 19_990]) expect(work(cf, row)).toBeLessThan(most);
  });

  it('admits a count of each whole row', () => {
    const cf = sheet(1000, orders, ['COUNTA(2:2)>3', 'COUNTA(2:2)>4'], {}, [BOLD]);
    expect(refused(cf)).toEqual([false, false]);
    expect(paint(cf, 900)).toEqual([50 * COLS, 0]);
  });

  // A wildcard in a cell cannot be seen beforehand.
  const WILD = (r: number): Raw[] => [r === 40 ? '*x*' : 'x', `${'text '.repeat(110)}${r}`, 0, 'Late'];
  const FEW = 'COUNTIF($B$2:$B$5000,$A2)=0';

  it('gives up a rule for good at a cell that needs far too much work', () => {
    for (const formulas of [[FEW], [FEW, '$D2="Late"', `${FEW}+0`]]) {
      const cf = sheet(5000, WILD, formulas, { stopIfTrue: true });
      expect(evaluateCf(cf.cellIndex.get('39:1'), 39, 1, cf, DXFS).fill?.fgColor).toBe('#111111');
      expect(evaluateCf(cf.cellIndex.get('40:1'), 40, 1, cf, DXFS).fill?.fgColor).not.toBe('#111111');
      for (let i = 0; i < 2; i++) expect(paint(cf, 2)[0]).toBe(0);
    }
  });

  it('gives up the same rules whether a result was kept before or not', () => {
    // The first rule may do more for a cell than the second, which has to
    // evaluate the whole sheet.
    for (const order of [[0, 1], [1, 0]]) {
      const cf = sheet(5000, WILD, [FEW, FEW], {}, [DXFS[0]!, BOLD]);
      for (const i of order) evaluateCf(cf.cellIndex.get('40:1'), 40, 1, cf, [DXFS[0]!, BOLD], [cf.compiled[i]!]);
      expect(refused(cf)).toEqual([false, true]);
    }
  });

  it('admits rules in the order of their priorities until the sheet has its share', () => {
    const cf = sheet(ROWS, orders, Array.from({ length: 200 }, (_, i) => `SUMPRODUCT(($A$2:$A$${ROWS}<=$A2)*($D$2:$D$${ROWS}<=$D2))>${i}`));
    const out = refused(cf);
    const first = out.indexOf(true);
    expect(first).toBeGreaterThan(20);
    expect(out.slice(first)).not.toContain(false);
    // A paint does not change that.
    paint(cf, 2);
    expect(refused(cf)).toEqual(out);
    expect(refused(sheet(ROWS, orders, Array.from({ length: 200 }, (_, i) => `$D2>${i}`)))).not.toContain(true);
  });

  it('does the work of a constant part once, however long the inputs of others are', () => {
    // Every row has a key of 30,000 characters, more than is kept in all.
    const cf = sheet(700, (r) => ['k'.repeat(30_000) + r, r],
      ['AND(SUMPRODUCT(LEN($B$1:$B$300)*1)>0,SUMPRODUCT(--(LEFT($A$1:$A$9,3)=LEFT($A2,3)))>=0)']);
    const constant = [...cf.sheet!.store.results].find(([call]) => call.includes('LEN'))![1];
    evaluateCf(cf.cellIndex.get('2:1'), 2, 1, cf, DXFS);
    const [kept] = constant.values();
    expect(kept).toBeDefined();
    for (let row = 3; row <= 700; row++) evaluateCf(cf.cellIndex.get(`${row}:1`), row, 1, cf, DXFS);
    expect([...constant.values()][0]).toBe(kept);
  });

  it('does not repeat work for a paint of the same rows', () => {
    const cf = sheet(ROWS, orders, [`SUMPRODUCT((LEN($A$2:$A$${ROWS})=LEN($A2))*($D$2:$D$${ROWS}>$D2))<0`]);
    for (let i = 0; i < 2; i++) {
      paint(cf, 2);
      expect(results(cf)).toBe(50);
    }
  });

  it('evaluates a clock function again in each pass', () => {
    const today = Math.floor(Date.now() / 86_400_000) + 25569;
    const cf = sheet(10, () => [today + 40], ['COUNTIF($A$1:$A$10,"<"&TODAY()+30)=10']);
    const RealDate = Date;
    expect(paint(cf, 2)[0]).toBe(0);
    globalThis.Date = class extends RealDate {
      constructor(...args: []) { if (args.length) super(...args); else super(RealDate.now() + 30 * 86_400_000); }
      static now() { return RealDate.now() + 30 * 86_400_000; }
    } as DateConstructor;
    try {
      expect(paint(cf, 2)[0]).toBeGreaterThan(0);
    } finally {
      globalThis.Date = RealDate;
    }
  });

  it('selects the rows of the same criteria once', () => {
    const cf = sheet(20_000, (r) => [r % 2 ? 'Open' : 'Late', ['North', 'South', 'East'][r % 3]!],
      ['COUNTIFS($A:$A,$A2,$B:$B,$B2)=3333', 'COUNTIFS($A:$A,$A2,$B:$B,$B2)=3334']);
    for (const top of [2, 502, 1002]) paint(cf, top);
    // One for each pair of values, which the two rules share.
    expect(results(cf)).toBe(6);
    const total = (state: number, region: number) => Array.from({ length: 20_000 }, (_, i) => i + 1)
      .filter((r) => r % 2 === state && r % 3 === region).length;
    const expected = [0, 0];
    for (let r = 2; r < 52; r++) expected[total(r % 2, r % 3) - 3333]! += COLS;
    expect(paint(cf, 2)).toEqual(expected);
  });

  it('evaluates in a sweep only the rules that can change a text or its size', () => {
    const dxfs = [DXFS[0]!, BOLD, DXFS[1]!];
    const formulas = [`COUNTIF($D$2:$D$${ROWS},">"&D2)<0`, '$A2="n1"', '$C2="Late"'];
    expect(textRules(sheet(20, orders, formulas), dxfs).map((entry) => entry.rule.priority)).toEqual([2]);
    // A rule that stops lower ones decides whether they apply.
    expect(textRules(sheet(20, orders, formulas, { stopIfTrue: true }), dxfs).map((entry) => entry.rule.priority)).toEqual([1, 2]);
  });

  it('keeps a duplicate check of 5,000 rows in a sweep', () => {
    const cf = sheet(ROWS, orders, [`SUMPRODUCT(($A$2:$A$${ROWS}=$A2)*($B$2:$B$${ROWS}=$B2))>1`], {}, [BOLD]);
    expect(refused(cf)).toEqual([false]);
    expect(textRules(cf, [BOLD])).toHaveLength(1);
  });

});

describe('the index of a column', () => {
  const ids = ['Straße', 'b', 'B', '7', 7, null, true, 'a', 7, 'strasse', 1, 'b', ...Array.from({ length: 90 }, (_, i) => i + 100)];
  const cells = new Map(ids.flatMap((v, i) => (v === null ? [] : [[`${i + 1}:1`, { row: i + 1, col: 1, styleIndex: 0, value: cellValue(v) }] as const])));
  const at = (formula: string, row = 1) => evaluateFormula.withErrorCode(formula,
    { row, col: 1, anchorRow: 1, anchorCol: 1, depth: 0, cellIndex: cells, definedNames: new Map() });

  it.each([
    ['COUNTIF($A$1:$A$102,"b")', 'unsupported'], ['COUNTIF($A$2:$A$9,"b")', 2], ['COUNTIF($A$2:A9,"b")', 2],
    ['COUNTIF($A$2:$A$102,7)', 'unsupported'], ['COUNTIF($A$5:$A$102,7)', 2], ['COUNTIFS($A$5:$A$102,1)', 'unsupported'],
    ['COUNTIF($A$5:$A$102,1)', 1], ['COUNTIFS($A$2:$A$102,7,$A$2:$A$102,">6")', 'unsupported'],
    ['MATCH("b",$A$1:$A$102,0)', 2], ['MATCH("strasse",$A$1:$A$102,0)', 10], ['MATCH("b",A3:A102,0)', 1],
    ['MATCH("straSSe",$A$2:$A$102,0)', 9], ['MATCH(7,$A$1:$A$102,0)', 5], ['MATCH(101,A20:A102,0)', '#N/A'],
    ['SUMPRODUCT(--($A$2:$A$102="B"))', 3], ['SUMPRODUCT(--($A$2:$A$102<>7))', 99], ['SUMPRODUCT(--(A5:A102=7))', 2],
    ['SUMPRODUCT(--($A$1:$A$102="b"))', 'unsupported'],
    ['LARGE($A$1:$A$102,1)', 189], ['SMALL(A9:A102,2)', 7], ['RANK(100,$A$1:$A$102,1)', 4],
    // One row of one column is not its whole column.
    ['HLOOKUP("a",$A$2:$A$102,1,FALSE)', '#N/A'],
  ])('%s is %s, first and again', (formula, expected) => {
    for (let i = 0; i < 2; i++) {
      const result = at(formula);
      expect(result.kind === 'value' ? result.value : result.kind === 'error' ? result.code : result.kind).toBe(expected);
    }
  });

  // The index against a cell-by-cell test, on columns of mixed content.
  it('selects what a scan selects', () => {
    let seed = 7;
    const pick = <T>(list: readonly T[]): T => list[(seed = (seed * 48271) % 2147483647) % list.length]!;
    const pool: Raw[] = [0, 1, 2, 2.5, -1, 'ann', 'Bob', 'BOB', 'bob ', 'éa', 'ÉA', '', true, false, null, null, 'a*', 'x?'];
    const same = (a: Raw, b: Raw) => (typeof a === 'string' && typeof b === 'string' ? a.toUpperCase() === b.toUpperCase() : a === b);
    for (let round = 0; round < 60; round++) {
      const column = Array.from({ length: 40 }, () => pick(pool));
      const error = round % 3 ? -1 : 11;
      const sheetCells = new Map(column.flatMap((v, i) => (v === null && i !== error ? [] : [[`${i + 1}:1`, {
        row: i + 1, col: 1, styleIndex: 0, value: i === error ? { type: 'error', error: '#N/A' } as const : cellValue(v),
      }] as const])));
      const [from, to] = [1 + round % 9, 40 - round % 7];
      const held = column.map((v, i) => (i === error ? undefined : v)).slice(from - 1, to);
      for (const key of [0, 1, 2, 2.5, 'ann', 'boB', 'Éa', 'none'] as const) {
        const run = (formula: string) => {
          const result = evaluateFormula.withErrorCode(formula,
            { row: 1, col: 1, anchorRow: 1, anchorCol: 1, cellIndex: sheetCells, definedNames: new Map() });
          return result.kind === 'value' ? result.value : result.code;
        };
        const text = typeof key === 'string' ? `"${key}"` : String(key);
        const area = `A$${from}:A$${to}`;
        const matches = held.flatMap((v, i) => (v !== undefined && same(v, key) ? [i] : []));
        expect([key, run(`COUNTIF(${area},${text})`)]).toEqual([key, matches.length]);
        expect([key, run(`MATCH(${text},${area},0)`)]).toEqual([key, matches.length ? matches[0]! + 1 : '#N/A']);
        expect([key, run(`VLOOKUP(${text},A$${from}:B$${to},2,FALSE)`)]).toEqual([key, matches.length ? null : '#N/A']);
        // A blank equals 0 here, and an error stays one.
        expect([key, run(`COUNT(1/(${area}=${text}))`)]).toEqual([key, matches.length + (key === 0 ? held.filter((v) => v === null).length : 0)]);
        expect([key, run(`COUNT(1/(${text}<>${area}))`)]).toEqual([key,
          held.filter((v) => v !== undefined && !same(v, key) && !(key === 0 && v === null)).length]);
      }
    }
  });

  it('counts numbers written as text, and leaves a blank criterion undecided', () => {
    const list: Raw[] = [1, '2', true, null, 'b', 1, null, 0];
    const mixed = new Map(list.flatMap((v, i) => (v === null ? [] : [[`${i + 1}:1`, { row: i + 1, col: 1, styleIndex: 0, value: cellValue(v) }] as const])));
    const run = (formula: string) => {
      const result = evaluateFormula(formula, { row: 1, col: 1, anchorRow: 1, anchorCol: 1, cellIndex: mixed, definedNames: new Map() });
      return result.kind === 'value' ? result.value : result.kind;
    };
    expect(run('COUNTIF(A3:A8,"1")')).toBe(1);
    expect(run('COUNTIF(A5:A8,1)')).toBe(1);
    expect(run('COUNTIF(A5:A8,B1)')).toBe('unsupported');
    expect(run('COUNTIF(A5:A8,"")')).toBe(1);
    expect(run('COUNTIF(A3:A8,TRUE)')).toBe(1);
    // Excel's answer for a text that reads as the number is not established.
    expect(run('COUNTIF(A1:A8,1)')).toBe('unsupported');
  });
});
