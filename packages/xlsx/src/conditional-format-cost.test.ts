import { describe, expect, it } from 'vitest';
import { beginCfPass, compileCf, evaluateCf, textRules } from './conditional-format.js';
import { createFormulaWorkBudget, evaluateFormula } from './formula.js';
import type { CellValue, CfRule, Dxf, Worksheet } from './types.js';

// The cost of conditional-formatting formulas (#1547): a rule is drawn for all
// its matching cells or for none, wherever the sheet is scrolled to and
// whatever other rules cost, and work is not repeated for each cell and paint.

type Raw = number | string | boolean | null;
const cellValue = (v: Raw): CellValue => (v === null ? { type: 'empty' }
  : typeof v === 'number' ? { type: 'number', number: v }
  : typeof v === 'string' ? { type: 'text', text: v } : { type: 'bool', bool: v });

const DXFS: Dxf[] = ['#111111', '#222222'].map((fgColor) => (
  { font: null, fill: { patternType: 'solid', fgColor, bgColor: fgColor }, border: null }));
const BOLD = { font: { bold: true }, fill: null, border: null } as unknown as Dxf;

const COLS = 8;
/** `rows` rows of `row(r)` under a header, with one rule on them per formula. */
function sheet(rows: number, row: (r: number) => Raw[], formulas: string[], rule: Partial<CfRule> = {}) {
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
  return compileCf(worksheet);
}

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

const COSTLY = `SUMPRODUCT(${'ABCDEFGH'.split('').map((c) => `(${c}$2:${c}$${ROWS}<=${c}2)`).join('*')})>0`;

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
    expect(cf.compiled.map((entry) => entry.refused)).toEqual(['paint', undefined]);
    for (const top of [2, ROWS - 49]) expect(paint(cf, top)).toEqual([0, 50 * COLS]);
    // The same test over a few rows is admitted.
    expect(paint(sheet(60, orders, [COSTLY.replaceAll(String(ROWS), '60')]), 2)[0]).toBeGreaterThan(0);
  });

  it('admits the cheapest rules first when all together exceed the limit of a sheet', () => {
    const rule = (i: number) => `SUMPRODUCT((A$2:A$${ROWS}<A2)*(B$2:B$${ROWS}<B${2 + i}))<0`;
    const cf = sheet(ROWS, orders, [...Array.from({ length: 24 }, (_, i) => rule(i)), '$C2="Late"', 'COUNTIF($A:$A,$A2)>1']);
    const refused = cf.compiled.map((entry) => entry.refused === 'paint');
    expect(refused.slice(-2)).toEqual([false, false]);
    expect(refused.filter(Boolean).length).toBeGreaterThan(0);
    expect(refused.filter(Boolean).length).toBeLessThan(24);
  });

  it('does not repeat work for a paint of the same rows', () => {
    const cf = sheet(ROWS, orders, [`SUMPRODUCT((LEN($A$2:$A$${ROWS})=LEN($A2))*($D$2:$D$${ROWS}>$D2))<0`]);
    const { get } = Map.prototype;
    let reads = 0;
    const index = cf.cellIndex as Map<string, unknown>;
    index.get = (key) => { reads++; return get.call(index, key); };
    paint(cf, 2);
    const first = reads;
    paint(cf, 2);
    // The second paint reads only the painted cells themselves.
    expect(first).toBeGreaterThan(2 * ROWS);
    expect(reads - first).toBe(50 * COLS);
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
    // Counted for every row again, these would be 20 million tested cells.
    const start = performance.now();
    for (let top = 2; top <= 3002; top += 50) paint(cf, top);
    expect(performance.now() - start).toBeLessThan(1000);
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
    const cf = sheet(ROWS, orders, [`SUMPRODUCT(($A$2:$A$${ROWS}=$A2)*($B$2:$B$${ROWS}=$B2))>1`]);
    expect(textRules(cf, [BOLD])).toHaveLength(1);
  });

  it('leaves a rule that is too expensive for every row out of a sweep, not of a paint', () => {
    const rows = 20_000;
    const cf = sheet(rows, orders, [`SUMPRODUCT(($A$2:$A$${rows}=$A2)*($B$2:$B$${rows}=$B2))>1`]);
    expect(cf.compiled[0]!.refused).toBe('sweep');
    expect(textRules(cf, [BOLD])).toEqual([]);
    expect(paint(cf, 3500)[0]).toBe(50 * COLS);
  });
});

describe('indexes and sorted copies of an area', () => {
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

  it('charges SUMPRODUCT for each element it multiplies', () => {
    const budget = createFormulaWorkBudget();
    const before = budget.remaining;
    const context = { row: 1, col: 1, anchorRow: 1, anchorCol: 1, depth: 0, cellIndex: cells, definedNames: new Map(), budget };
    evaluateFormula('SUMPRODUCT($A$1:$A$1000,$B$1:$B$1000)', context);
    expect(before - budget.remaining).toBeGreaterThan(2000);
  });
});
