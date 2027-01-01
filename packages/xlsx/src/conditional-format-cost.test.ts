import { describe, expect, it } from 'vitest';
import { beginCfPass, compileCf, evaluateCf, textRules } from './conditional-format.js';
import { compileRuleFormula, evaluateRule, type SheetCtx, sheetContext } from './formula.js';
import { evaluateFormula } from './formula-fixture.js';
import { EvalArray, filled, FormulaFailure } from './formula-values.js';
import type { Cell, CellValue, CfRule, Dxf, Worksheet } from './types.js';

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
const column = (c: number): string => (c < 26 ? '' : String.fromCharCode(64 + Math.floor(c / 26))) + String.fromCharCode(65 + c % 26);
/** `rows` rows of `row(r)` under a header, with one rule on them per formula, down to `bottom`. */
function sheet(rows: number, row: (r: number) => Raw[], formulas: string[], rule: Partial<CfRule> = {}, dxfs = DXFS, bottom = rows) {
  const worksheet: Worksheet = {
    name: 'Sheet1',
    rows: Array.from({ length: rows }, (_, i) => ({
      index: i + 1, height: null,
      cells: row(i + 1).map((v, c) => ({ row: i + 1, col: c + 1, styleIndex: 0, value: cellValue(v) })),
    })),
    colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
    conditionalFormats: formulas.map((formula, i) => ({
      sqref: [{ top: 2, left: 1, bottom, right: COLS }],
      rules: [{ type: 'expression', formula, dxfId: i, priority: i + 1, stopIfTrue: false, ...rule } as CfRule],
    })),
  };
  return compileCf(worksheet, undefined, dxfs);
}

/** How many elements of areas and arrays `step` reads. Not a spy, which keeps every call. */
function readsOf(step: () => void): number {
  let reads = 0;
  const own = Object.getOwnPropertyDescriptors(EvalArray.prototype);
  const get = own.values.get!;
  const at = own.at.value!;
  Object.defineProperties(EvalArray.prototype, {
    at: { ...own.at, value(this: EvalArray, i: number) { reads++; return at.call(this, i); } },
    values: { ...own.values, get(this: EvalArray) { reads += this.length; return get.call(this); } },
  });
  try { step(); } finally { Object.defineProperties(EvalArray.prototype, { at: own.at, values: own.values }); }
  return reads;
}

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

/** The bold cells of `cf`'s first `cols` columns as the row-height sweep finds them. */
function sweep(cf: ReturnType<typeof compileCf>, rows: number, cols = 1): number {
  beginCfPass(cf);
  const dxfs = cf.compiled.map(() => BOLD);
  const rules = textRules(cf, dxfs);
  let bold = 0;
  for (let row = 2; row <= rows; row++) {
    for (let col = 1; col <= cols; col++) if (evaluateCf(cf.cellIndex.get(`${row}:${col}`), row, col, cf, dxfs, rules).fontBold) bold++;
  }
  return bold;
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

  it('formats in a sweep what it formats in a paint', () => {
    const cf = sheet(1000, DESCRIPTIONS, [contains(1000)], {}, [BOLD]);
    expect(sweep(cf, 1000)).toBe(999);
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
    'VLOOKUP($A2,$A:$Z,5,FALSE)>4000', 'COUNTIF($A:$A,$A2)>1', 'COUNTIF(A:A,A2)>1', 'COUNTIF($A$2:$A2,$A2)>1', 'MATCH($A2,$A:$A,0)<9',
    '$B2=INDEX($C:$C,MATCH($A2,$A:$A,0))+1', 'COUNTIFS($A:$A,$A2,$B:$B,">0")>1', 'SUMIF($A:$A,$A2,$B:$B)>1', 'COUNTIF($F$2:$F2,$F2)>1',
    'COUNTIFS($F$2:$F2,$F2,$A$2:$A2,$A2)>1', 'COUNTIF($G$2:$G2,$G2)>1', 'COUNTIF($H$2:$H2,$H2)>1',
  ])('reads %s off an index in a sweep, without the blank cells', (formula) => {
    const cf = sheet(20_000, (r) => [`ID${r % 19_980}`, r, r, r, r % 5000, r % 2 ? 0 : r, r % 2 > 0, r % 2 ? '#N/A' : ''], [formula], {}, [BOLD]);
    expect(refused(cf)).toEqual([false]);
    expect(readsOf(() => {
      for (const row of [2, 10_000, 19_990]) evaluateCf(cf.cellIndex.get(`${row}:1`), row, 1, cf, DXFS);
    })).toBeLessThan(60);
  });

  it('admits a count of each whole row', () => {
    const cf = sheet(1000, orders, ['COUNTA(2:2)>3', 'COUNTA(2:2)>4'], {}, [BOLD]);
    expect(refused(cf)).toEqual([false, false]);
    expect(paint(cf, 900)).toEqual([50 * COLS, 0]);
  });

  // One cell with a text as long as Excel admits, among short ones.
  const NOTES = (r: number): Raw[] => [`status${r % 20}`, 'short', r === 20 ? 'word '.repeat(6553) : 'x', r];

  it.each([[1, 'a colour', {}, DXFS], [5, 'a colour', {}, DXFS], [1, 'bold', {}, [BOLD]], [5, 'bold', {}, [BOLD]], [1, 'stopIfTrue', { stopIfTrue: true }, DXFS]] as const)(
    'applies 20 "contains" rules of %d words with %s beside a very long text', (words, _, rule, dxfs) => {
      const formulas = Array.from({ length: 20 }, (_, i) => (
        `OR(${Array.from({ length: words }, (_, w) => `ISNUMBER(SEARCH("status${i}${w ? `-${w}` : ''}",A2))`).join()})`));
      const cf = sheet(500, NOTES, formulas, rule, Array.from({ length: 20 }, () => dxfs[0]!));
      expect(refused(cf)).not.toContain(true);
      const applied = (row: number) => {
        const effect = evaluateCf(cf.cellIndex.get(`${row}:1`), row, 1, cf, Array.from({ length: 20 }, () => dxfs[0]!));
        return effect.fill != null || effect.fontBold === true;
      };
      for (let draw = 0; draw < 2; draw++) {
        beginCfPass(cf);
        for (let row = 2; row <= 500; row++) if (!applied(row)) expect([draw, row]).toEqual('formatted');
      }
    });

  it('does not look at the sheet for a formula of single cells', () => {
    const cf = sheet(100, NOTES, ['NOT(ISERROR(SEARCH("status1",$A2)))', '$D2>5']);
    paint(cf, 2);
    expect(cf.sheet!.store.grids.size).toBe(0);
  });

  it.each([['viewport', 0, DXFS, 2 ** 27], ['whole sheet', 1, [BOLD], 2 ** 28]] as const)('admits a formula up to the limit of a %s, and all up to twice that', (_, kind, dxfs, limit) => {
    const rows = 1000;
    const used = (formulas: string[]) => sheet(rows, orders, formulas, {}, formulas.map(() => dxfs[0]!)).sheet!.store.admitted[kind];
    const terms = (n: number, i = 0) => `SUMPRODUCT(${Array.from({ length: n }, () => `($D$2:$D$${rows}<=$D2)`).join('*')})>${i}`;
    const largest = Math.max(...Array.from({ length: 40 }, (_, n) => (kind ? 1 : 6) * (n + 1)).map((n) => used([terms(n)])));
    expect(largest).toBeLessThanOrEqual(limit);
    expect(largest).toBeGreaterThan(0.9 * limit);
    const all = used(Array.from({ length: 100 }, (_, i) => terms(kind ? 5 : 40, i)));
    expect(all).toBeLessThanOrEqual(2 * limit);
    expect(all).toBeGreaterThan(1.8 * limit);
  });

  it('charges a rule on whole columns for the rows that hold data', () => {
    const formula = `SUMPRODUCT(($A$2:$A$1000<=$A2)*($D$2:$D$1000<=$D2))>0`;
    const [short, long] = [1000, 1_048_576].map((bottom) => sheet(1000, orders, [formula], {}, [BOLD], bottom).sheet!.store.admitted[1]);
    expect(short).toBeGreaterThan(0);
    expect(long).toBe(short);
  });

  it('never counts work in proportion to the cells of the sheet', () => {
    const cf = sheet(2000, orders, Array.from({ length: 300 }, (_, i) => `COUNTIF($A2:$D2,"x${i}*")+SUM($A2:$D2)>0`), { stopIfTrue: true });
    expect(refused(cf)).not.toContain(true);
    expect(cf.sheet!.store.admitted).toEqual([0, 0]);
  });

  it.each([
    ['one pattern', (r: number) => (r === 40 ? 'why?' : `n${r % 19_990}`), 'COUNTIF($A$2:$A$20000,$A2)>1'],
    ['one pattern in an expanding range', (r: number) => (r === 40 ? 'why?' : `n${r % 19_990}`), 'COUNTIF($A$2:$A2,$A2)>1'],
    ['one pattern in a computed criterion', (r: number) => (r === 40 ? 'why?' : `n${r % 19_990}`), 'COUNTIF($A$2:$A$20000,TRIM($A2))>1'],
    ['one pattern repeated in many rows', (r: number) => (r % 3 ? '?' : `n${r % 19_990}`), 'COUNTIF($A$2:$A$20000,$A2)>1'],
  ])('checks 20,000 rows for duplicates in spite of %s', (_, id, formula) => {
    const rows = 20_000;
    const cf = sheet(rows, (r) => [id(r), r], [formula], {}, [BOLD]);
    expect(refused(cf)).toEqual([false]);
    const counts = new Map<string, number>();
    let duplicates = 0;
    for (let r = 2; r <= rows; r++) counts.set(id(r), (counts.get(id(r)) ?? 0) + 1);
    counts.forEach((n) => { if (n > 1) duplicates += formula.includes('$A2,') ? n - 1 : n; });
    // `why?` matches itself only.
    expect(sweep(cf, rows)).toBe(duplicates);
  });

  it('leaves out a check of which every other criterion is a pattern, in every cell', () => {
    const cf = sheet(20_000, (r) => [r % 2 ? `*${r}*` : `n${r}`], ['COUNTIF($A$2:$A$20000,$A2)>0'], {}, [BOLD]);
    expect(refused(cf)).toEqual([true]);
    expect(sweep(cf, 50)).toBe(0);
  });

  it('leaves out a search that takes far more than linear time, in every cell', () => {
    // Every start of the pattern has to be compared for a long way.
    const search = (rows: number, needle: string) => sheet(rows, () => ['b'.repeat(30_000), needle], ['ISNUMBER(SEARCH($B2,$A2))'], {}, [BOLD]);
    const slow = `${'b'.repeat(200)}?c`;
    expect(refused(search(1000, slow))).toEqual([true]);
    expect(refused(search(1000, slow.replace('?', 'b')))).toEqual([false]);
    expect(refused(search(1000, 'b'.repeat(2000)))).toEqual([true]);
    expect(refused(sheet(1000, () => ['b'.repeat(30_000), 'b'.repeat(200)], ['ISNUMBER(SEARCH($B2&"?c",$A2))'], {}, [BOLD]))).toEqual([true]);
    // Among short texts it is not that much, whatever else is long.
    const long = 'b'.repeat(32_000);
    for (const formula of ['ISNUMBER(SEARCH($B2,$A2))', 'ISNUMBER(SEARCH($A2,$B2))', 'SUMPRODUCT(--ISNUMBER(SEARCH($B2,$A$2:$A$500)))>0']) {
      const notes = sheet(2000, (r) => [r === 7 ? long : `note ${r}`, r === 9 ? slow : r === 7 ? long : 'no?e'], [formula], {}, [BOLD]);
      expect([formula, refused(notes)]).toEqual([formula, [false]]);
    }
    expect(refused(sheet(20_000, (r) => [r === 7 ? long : `note ${r}`, 'no?e'], ['ISNUMBER(SEARCH($B2,$A2))'], {}, [BOLD]))).toEqual([false]);
    // The longest of both columns in one row.
    const one = sheet(300, (r) => (r === 7 ? [long, `${long.slice(16_000)}?c`] : ['x', 'y']), ['ISNUMBER(SEARCH($B2,$A2))'], {}, [BOLD]);
    expect(one.sheet!.store.admitted[1]).toBeGreaterThan(16_000 * 16_000 / 8);
  });

  it('charges the texts of a cell for the row they are in', () => {
    const joined = (cell: string, text: (r: number) => string) => sheet(1000, (r) => [text(r), 'x'], [`SUMPRODUCT(--(${cell}&$B$2:$B$1000="x"))>0`], {}, [BOLD]);
    expect(refused(joined('$A2', (r) => (r === 9 ? 'k'.repeat(32_000) : 'k')))).toEqual([false]);
    expect(refused(joined('$A2', () => 'k'.repeat(32_000)))).toEqual([true]);
    // Two rows above, which is the last row of the sheet for the first cell.
    const [cost, above] = ['$A2', '$A1048576'].map((cell) => joined(cell, () => 'k'.repeat(300)).sheet!.store.admitted[1]);
    expect(cost).toBeGreaterThan(1000 * 1000 * 300 / 4);
    expect(above! / cost!).toBeCloseTo(1, 1);
  });

  it('charges a pattern with ? for the length of both texts', () => {
    const cost = (pattern: string) => sheet(200, () => ['b'.repeat(300)], [`COUNTIF($A$2:$A2,"${pattern}")>0`], {}, [BOLD]).sheet!.store.admitted[1];
    expect(cost(`*${'b'.repeat(50)}?c*`)).toBeGreaterThan(5 * cost(`*${'b'.repeat(50)}c*`));
  });

  it('charges for texts of a length that is not hashed', () => {
    const check = (rows: number) => sheet(rows, (r) => ['k'.repeat(20_000) + (r % 200)], [`SUMPRODUCT(--($A$2:$A$${rows}=$A2))>1`], {}, [BOLD]);
    // 1 and 200 stand once in rows 2 to 400.
    expect(sweep(check(400), 400)).toBe(398);
    expect(refused(check(3000))).toEqual([true]);
    const looked = sheet(3000, (r) => [`${'k'.repeat(20_000)}${r}`, 'k'], ['COUNTIF($A$2:$A$3000,$B2)>1'], {}, [BOLD]);
    expect(refused(looked)).toEqual([true]);
  });

  it('charges ROUND for spelling numbers out', () => {
    const cost = (name: string) => sheet(1000, () => [1.5, 1], [`SUMPRODUCT(--(${name}($A$2:$A$1000,2)=$B2))>0`], {}, [BOLD]).sheet!.store.admitted[1];
    expect(cost('ROUND')).toBeGreaterThan(100 * 999 * 999);
    expect(cost('MOD')).toBeLessThan(30 * 999 * 999);
  });

  it('admits a rule that stops others by the cells painted if no later one changes a text', () => {
    const rows = 5000;
    const stop = (formats: Dxf[]) => refused(sheet(rows, DESCRIPTIONS, [contains(rows), '$C2=-1'], { stopIfTrue: true }, formats))[0];
    expect(refused(sheet(rows, DESCRIPTIONS, [contains(rows)], { stopIfTrue: true }))).toEqual([false]);
    expect(stop(DXFS)).toBe(false);
    expect(stop([DXFS[0]!, BOLD])).toBe(true);
    // One before it does not depend on it.
    const cf = sheet(rows, DESCRIPTIONS, ['$C2=-1', contains(rows)], { stopIfTrue: true }, [BOLD, DXFS[0]!]);
    expect(refused(cf)).toEqual([false, false]);
    expect(textRules(cf, [BOLD, DXFS[0]!])).toHaveLength(1);
  });

  it('compiles a formula of 130,000 references', () => {
    const cf = sheet(3, orders, [`SUM($B$1:$B$3)${'+B2'.repeat(130_000)}>0`]);
    expect(refused(cf)).toEqual([false]);
  });

  it('charges a scan of an area without an index beside an indexed one', () => {
    const cf = sheet(20_000, orders, ['COUNTIFS(INDEX($A$2:$D$20000,0,1),"<>"&$A2,$C$2:$C$20000,"Late")>0'], {}, [BOLD]);
    expect(refused(cf)).toEqual([true]);
  });

  it('charges a lookup without an exact match for the whole line', () => {
    const formulas = ['MATCH($A2,$B$2:$B$20000,0)>0', 'MATCH($A2,$B$2:$B$20000)>0', 'MATCH($A2,$B$2:$B$20000,-1)>0', 'VLOOKUP($A2,$B:$C,2)>0'];
    expect(formulas.map((formula) => refused(sheet(20_000, orders, [formula], {}, [BOLD]))[0])).toEqual([false, true, true, true]);
  });

  it('charges a lookup in a column for the cells that hold a value, however far down', () => {
    // Columns A and D hold a pattern and a text in 5,000 rows, column B a text in every `step`th row down to `last`.
    const context = (last: number, step: number) => {
      const cells = new Map<string, Cell>();
      const add = (row: number, col: number, v: Raw) => cells.set(`${row}:${col}`, { row, col, styleIndex: 0, value: cellValue(v) });
      for (let i = 0; i < 5000; i++) { add(i + 1, 1, `x${i}*`); add(i + 1, 4, `x${i}`); }
      for (let row = last; row > 0; row -= step) add(row, 2, row === last ? 'x1' : 'a');
      return sheetContext({ cellIndex: cells, definedNames: new Map() });
    };
    const looked = (formula: string, at: SheetCtx) => {
      const rule = compileRuleFormula(formula, at, [{ top: 1, left: 1, bottom: 5000, right: 1 }], true);
      if (rule.node instanceof FormulaFailure) return 'refused';
      let result;
      const reads = readsOf(() => { result = evaluateRule(rule, at, 2, 1); });
      return [result, reads < 100];
    };
    const [dense, sparse] = [context(600_000, 1), context(1_000_000, 400_000)];
    for (const [formula, value] of [
      ['MATCH($A1,$B:$B,0)', 1_000_000], ['MATCH($D1,$B:$B)', 1_000_000], ['IFNA(MATCH($D1,$B:$B,-1),0)', 0],
      ['VLOOKUP($D1,$B:$C,1)', 'x1'], ['LOOKUP($D1,$B:$B)', 'x1'],
    ] as const) {
      expect([formula, looked(formula, dense)]).toEqual([formula, 'refused']);
      expect([formula, looked(formula, sparse)]).toEqual([formula, [{ kind: 'value', value }, true]]);
    }
  });

  it('charges a lookup in a moving column for the fullest one it reaches', () => {
    // A to C: sizes with a wildcard character, checked against the lists in E, F and G, of which the first is short.
    const compiled = (formula: string, right = 3) => {
      const cells = new Map<string, Cell>();
      const add = (row: number, col: number, v: Raw) => cells.set(`${row}:${col}`, { row, col, styleIndex: 0, value: cellValue(v) });
      for (let row = 1; row <= 5000; row++) {
        for (let col = 1; col <= 3; col++) add(row, col, `${100 + row * col % 997}*${row % 50}`);
        if (row <= 20) add(row, 5, `L${row}`);
        for (const col of [6, 7]) add(row, col, `${100 + row * col % 991}*${row % 49}x`);
        add(row, 8, row);
      }
      const at = sheetContext({ cellIndex: cells, definedNames: new Map() });
      return !(compileRuleFormula(formula, at, [{ top: 2, left: 1, bottom: 5000, right }], true).node instanceof FormulaFailure);
    };
    for (const [formula, admitted] of [
      ['ISNA(MATCH(A2,E:E,0))', false], ['ISNA(MATCH(A2,E$2:E$5000,0))', false], ['ISNA(VLOOKUP(A2,E:F,1,FALSE))', false],
      // The left edge moves towards a fixed one.
      ['ISNA(VLOOKUP(A2,E:$G,1,FALSE))', false],
      // Only the first column of a table is searched.
      ['ISNA(MATCH($A2,$E:$E,0))', true], ['ISNA(VLOOKUP(A2,$E:$G,1,FALSE))', true], ['ISNA(VLOOKUP($A2,$E:G,1,FALSE))', true],
    ] as const) expect([formula, compiled(formula)]).toEqual([formula, admitted]);
    // One column of numbers in order, beside the full lists.
    expect(compiled('MATCH($H2,$H:$H,1)>0', 1)).toBe(true);
  });

  it('admits a count of a computed text in a whole column', () => {
    const cf = sheet(20_000, (r) => [`n${r % 19_990}`], ['COUNTIF($A:$A,$A2&"")>1'], {}, [BOLD]);
    expect(refused(cf)).toEqual([false]);
    // The first ten names occur again.
    expect(sweep(cf, 20)).toBe(9);
  });

  it('charges for the texts a function returns', () => {
    const count = (code: (r: number) => string) => (
      sheet(20_000, (r) => [`n${r}`, `c${r}`, code(r)], ['COUNTIF($A$2:$A$20000,VLOOKUP($B2,$B$2:$C$20000,2,FALSE))>0'], {}, [BOLD]));
    expect(refused(count((r) => `n${r}`))).toEqual([false]);
    // Every row may look up the only pattern.
    expect(refused(count((r) => (r === 9 ? '*9' : `n${r}`)))).toEqual([true]);
    const joined = (last: string) => sheet(1000, () => Array.from({ length: 9 }, () => 'k'.repeat(200)),
      [`SUMPRODUCT(--(LEFT($I$2:$I$1000,1)<CONCAT($A2:$${last}2)))>0`], {}, [BOLD]);
    expect(refused(joined('B'))).toEqual([false]);
    expect(refused(joined('H'))).toEqual([true]);
  });

  it.each([
    ['SUMPRODUCT(--(INDEX($A$2:$D$20000,0,1)<=$A2))>0', true], ['SUMPRODUCT(--(INDEX($A$2:$D$20000,$D2+1,1)<=$A2))>0', false],
    ['SUMPRODUCT(ROUND($D$2:$D$5000,$D2),$D$2:$D$5000)>0', true], ['SUM($D$2:$D$5000,$D2)>0', false],
    [`SUMPRODUCT(--($D$2:$D$2000${'%'.repeat(400)}<=$D2))>0`, true], ['SUMPRODUCT(--($D$2:$D$2000%<=$D2))>0', false],
    // Only the cells that hold a value.
    ['SUM($D$2:$Z2)>0', false], ['SUM($A$2:$D2,$A$2:$D2)>0', true],
  ])('leaves out %s: %s', (formula, expected) => {
    expect(refused(sheet(formula.includes('20000') ? 20_000 : 5000, orders, [formula], {}, [BOLD]))).toEqual([expected]);
  });

  it('leaves out a computed 0 as a place in INDEX', () => {
    const cf = sheet(20, orders, ['SUM(INDEX($B$1:$B$20,$B2-$B2))>0', 'SUM(INDEX($B$1:$B$20,0))>0']);
    expect(paint(cf, 2)).toEqual([0, 19 * COLS]);
  });

  // The estimate against the elements an evaluation of all cells reads, on data
  // that defeats an index or a guess.
  const DATA: Record<string, (r: number) => Raw> = {
    different: (r) => `n${r}`, few: (r) => `c${r % 3}`, skewed: (r) => (r % 10 ? 'big' : `u${r}`), zeros: (r) => (r % 2 ? 0 : r), blanks: (r) => (r % 2 ? null : r),
    'blanks and zeros': (r) => (r % 3 ? null : 0), 'a zero for a blank': (r) => (r === 9 ? null : 0), logicals: (r) => r % 2 > 0, 'spelled logicals': (r) => (r % 2 ? 'TRUE' : r % 4 > 0),
    'numbers as text': (r) => `0${r}`, 'no case fold': (r) => (r % 2 ? `ß${r}` : `x${r}`), 'empty texts': (r) => (r % 2 ? '' : `a${r}`),
    patterns: (r) => (r % 5 ? `n${r}` : `*${r}`), 'one pattern': (r) => (r % 3 ? '?' : `n${r}`), orders: (r) => (r % 4 ? `n${r}` : `<n${r}`),
    all: (r) => [r, `t${r}`, null, true, '', 0, '0'][r % 7]!,
  };
  const LAST = 400;
  it.each(Object.keys(DATA))('reads no more than estimated on %s', (name) => {
    const value = DATA[name]!;
    const row = (r: number) => [value(r), value((r * 7) % LAST + 1), `x${r}`];
    const [a, b] = [`$A$2:$A$${LAST}`, `$B$2:$B$${LAST}`];
    for (const formula of [
      `COUNTIF(${a},$A2)>1`, 'COUNTIF($A$2:$A2,$A2)>1', 'COUNTIF($A:$A,$A2)>1', `COUNTIF(${a},$A2&"")>1`, `COUNTIF(${a},$C2)>1`,
      `COUNTIFS(${a},$A2,${b},$B2)>1`, 'COUNTIFS($A$2:$A2,$A2,$B$2:$B2,$B2)>1', 'COUNTIFS($B$2:$B2,"<>x",$A$2:$A2,$A2)>1', 'COUNTIFS($A:$A,$A2-$A2)>1',
      `SUMIF(${a},$A2,${b})>1`, 'SUMIF($A$2:$A2,$A2,$B$2:$B2)>1', `SUMIFS(${b},${a},$A2)>1`, `COUNTIF(${a},"*"&$A2)>1`, `COUNTIF(${a},"<"&$A2)>1`,
      `MATCH($A2,${a},0)>1`, 'MATCH($A2,$B$2:$B2,0)>1', `MATCH($A2,${a})>1`, 'VLOOKUP($A2,$A:$B,2,FALSE)>1', 'VLOOKUP($A2,$A:$B,2)>1', `HLOOKUP($A2,${a},1,FALSE)>1`,
      `SUMPRODUCT((${a}=$A2)*(${b}<>$B2))>1`, `SUMPRODUCT(--(${a}<=$A2))>1`, `SUMPRODUCT(--ISNUMBER(SEARCH($A2,${b})))>0`, `SUM(IF(${a}=$A2,1,0))>1`,
      `SUMPRODUCT(1/COUNTIF($A$2:$A2,$A$2:$A2&""))>5`, `$A2>LARGE(${a},2)`, 'SUM($A$2:$B2)>5', 'COUNTBLANK($A$2:$A2)>5', `SUM(INDEX($A$2:$B$${LAST},2)*1)>0`,
      `_xlfn.XLOOKUP($A2,${a},${b})>1`, '_xlfn.XLOOKUP($A2,$B$2:$B2,$A$2:$A2,0)>1', `_xlfn.XLOOKUP($A2,${a},${b},0,-1,-1)>1`, `_xlfn.XMATCH($A2,${a},2)>1`,
      `MODE(${a},$A2)>1`, `PERCENTRANK(${a},$A2)>0.5`, 'GEOMEAN($A$2:$A2)>1', 'TRIMMEAN($A$2:$A2,0.2)>1', 'AVERAGEA($A$2:$A2)>1', 'DEVSQ($A$2:$A2)>1', `SUBTOTAL(9,${a})>$A2`,
      'LEN(_xlfn.TEXTJOIN(",",TRUE,$A$2:$A2))>5', `SUMPRODUCT(--(SUBSTITUTE(${a},"n",$C2)=$B2))>1`, `SUMPRODUCT(--(TEXT(${a},"0")=$A2))>1`,
      'SUM(OFFSET($A$1,0,0,ROW(),1))>1', 'COUNTIF(OFFSET($A$1,1,0,ROW()-1,1),$A2)>1', 'SUM(OFFSET($A2,0,0,7,2))>1', 'SUM(INDIRECT("A"&ROW()&":C"&ROW()+9))>1', 'INDIRECT("B"&ROW())=$A2',
      // Areas longer than the data, which keep different numbers of rows.
      'SUMPRODUCT((MOD(ROW($A$1:$A$5000),2)=0)*($A$1:$A$5000=$A2))>1', 'SUMPRODUCT(--(INDEX($A$2:$D$3000,0,1)<=$A2))>1',
    ]) {
      const cf = sheet(LAST, row, [formula], {}, [BOLD]);
      // Hundreds of patterns for each row.
      if (formula.includes('1/COUNTIF') && refused(cf)[0]) continue;
      expect([formula, refused(cf)]).toEqual([formula, [false]]);
      const read = readsOf(() => { for (let r = 2; r <= LAST; r++) evaluateCf(cf.cellIndex.get(`${r}:1`), r, 1, cf, [BOLD]); });
      const estimated = Math.max(cf.sheet!.store.admitted[1], 64 * (cf.cellIndex.size + LAST));
      if (read > estimated) expect([formula, read]).toEqual([formula, `at most ${estimated}`]);
    }
  });

  // Ten values far apart in columns E to G, wherever the rule has got to.
  const SPARSE = (r: number): Raw[] => [44000 + r, 44400 + 2 * r, `x${r}`, null, ...(r % 390 === 8 ? [44100 + r, 7, 44300 + r] : [])];
  it.each(['$E:$E', '$E$1:$E$3900', '$E$1:$G$1300', '$E:$G'])('reads the filled cells of %s for every function that ignores blanks', (area) => {
    const calls = ['NETWORKDAYS($A2,$B2,@)', 'WORKDAY($A2,9,@)', 'SUM(@,$A2)', 'AVERAGE(@,$A2)', 'MIN(@,$A2)', 'MAX(@,$A2)', 'COUNT(@,$A2)', 'COUNTA(@,$A2)',
      'COUNTBLANK(@)+$A2', 'RANK(7,@,$A2)', 'LARGE(@,$A2-$A2+1)', 'SMALL(@,$A2-$A2+1)', 'MEDIAN(@,$A2)', 'PERCENTILE(@,1/$A2)', 'QUARTILE(@,$A2-$A2)', 'STDEV(@,$A2)', 'VAR(@,$A2)',
      'MODE(@,$A2)', 'PERCENTRANK(@,$A2)', 'GEOMEAN(@,$A2)', 'DEVSQ(@,$A2)', 'TRIMMEAN(@,1/$A2)', 'MAXA(@,$A2)', 'PRODUCT(@,1/$A2)', 'SUMSQ(@,$A2)', 'XOR(@,$A2>0)', 'SUBTOTAL(9,@)+$A2',
      'AND(@,$A2>0)', 'OR(@,$A2>0)'];
    for (const call of calls) {
      const cf = sheet(3900, SPARSE, [`${call.replace('@', area)}>0`], {}, [BOLD]);
      expect([call, refused(cf)]).toEqual([call, [false]]);
      const { sheet: at, compiled: [{ formulas: [rule] }] } = cf as never as { sheet: SheetCtx; compiled: [{ formulas: [Parameters<typeof evaluateRule>[0]] }] };
      evaluateRule(rule, at, 2, 1);
      const read = readsOf(() => { for (let row = 3; row < 103; row++) evaluateRule(rule, at, row, 1); });
      expect([call, read < 100 * 64]).toEqual([call, true]);
    }
  });

  it('formats every row by holidays in a whole column', () => {
    // 2024-01-01 is a Monday, and the only holiday in E that falls between A and B is the one two days on.
    const cf = sheet(2000, (r) => [45292 + 7 * r, 45296 + 7 * r, null, null, r % 200 ? null : 45294 + 7 * r],
      ['NETWORKDAYS($A2,$B2,$E:$E)=4', 'WORKDAY($A2,4,$E:$E)>$B2'], {}, [BOLD, BOLD]);
    for (const rules of cf.compiled) {
      const bold = [];
      for (let row = 2; row <= 2000; row++) if (evaluateCf(undefined, row, 1, cf, [BOLD, BOLD], [rules]).fontBold) bold.push(row);
      expect(bold).toEqual(Array.from({ length: 10 }, (_, i) => 200 * (i + 1)));
    }
  });

  it('reads an area row by row, however few of its cells are filled', () => {
    for (const step of [1, 7, 90, 700]) {
      const cells = new Map<string, Cell>();
      for (let i = step; i < 3000; i += step) cells.set(`${1 + Math.floor(i / 3)}:${1 + i % 3}`, { row: 1 + Math.floor(i / 3), col: 1 + i % 3, styleIndex: 0, value: cellValue(i % 2 ? i : `t${i}`) });
      const { value } = evaluateRule(compileRuleFormula('$A$1:$C$1000', sheetContext({ cellIndex: cells, definedNames: new Map() }), [{ top: 1, left: 1, bottom: 1, right: 1 }], true),
        sheetContext({ cellIndex: cells, definedNames: new Map() }), 1, 1) as { value: EvalArray };
      expect(filled(value).filter((v) => v !== null)).toEqual(value.values.filter((v) => v !== null));
    }
  });

  it('charges a row of many columns for looking at each of them', () => {
    // A header of 4,000 columns over rows that fill one.
    const wide = (rows: number) => sheet(rows, (r) => (r === 1 ? Array.from({ length: 4000 }, (_, c) => c) : [r]), ['COUNTA($B2:$EWV2)=0'], {}, [BOLD]);
    expect(wide(5000).sheet!.store.admitted[1]).toBeGreaterThanOrEqual(4 * 3999 * 4999);
    expect(refused(wide(20_000))).toEqual([true]);
  });

  it('holds the numbers of one block at a time', () => {
    // 30 blocks of overlapping ranges, each below the one before, their priorities mixed.
    const value = (r: number) => (r * 7919) % 1009;
    const { worksheet } = sheet(300, (r) => [value(r)], []);
    const range = (b: number) => [{ top: b + 1, left: 1, bottom: 300, right: 1 }];
    const rules = (b: number): CfRule[] => [
      { type: 'top10', top: true, percent: false, rank: 3, dxfId: 0, priority: (b * 13) % 30 },
      { type: 'colorScale', stops: ['min', 'max', 'num'].map((kind) => ({ kind, value: kind === 'num' ? 'SUM($A$1:$A$9)' : null, color: '#111111' })), priority: 30 + (b * 7) % 30 },
      { type: 'aboveAverage', aboveAverage: true, dxfId: 0, priority: 60 + (b * 11) % 30 },
    ];
    let reads = 0;
    const order: number[] = [];
    worksheet.conditionalFormats = Array.from({ length: 30 }, (_, b) => ({ sqref: range(b), rules: rules(b) }));
    // The rows are gone through once for each block, and its rules follow before the next time.
    const { sort } = Array.prototype;
    const rows = worksheet.rows;
    Object.defineProperty(worksheet, 'rows', { get() { reads++; return rows; } });
    Array.prototype.sort = function (compare) { if (this.length > 200) order.push(reads); return sort.call(this, compare); };
    let compiled;
    try { compiled = compileCf(worksheet, new Map(rows.map((row) => [`${row.index}:1`, row.cells[0]!])), DXFS).compiled; } finally { Array.prototype.sort = sort; }
    expect(order).toEqual(Array.from({ length: 30 }, (_, b) => order[0]! + b));
    expect(reads).toBe(order.at(-1));
    for (const { rule, sqref, top10Threshold, scaleStops, avgValue } of compiled) {
      const own = Array.from({ length: 301 - sqref[0]!.top }, (_, i) => value(sqref[0]!.top + i)).sort((a, b) => b - a);
      const first = Array.from({ length: 9 }, (_, i) => value(i + 1)).reduce((a, b) => a + b);
      if (rule.type === 'top10') expect(top10Threshold).toBe(own[2]);
      else if (rule.type === 'colorScale') expect(scaleStops).toEqual([own.at(-1), own[0], first]);
      else expect(avgValue).toBeCloseTo(own.reduce((a, b) => a + b) / own.length, 9);
    }
  });

  it('charges the numbers that ROW writes out', () => {
    const node = (formula: string) => refused(sheet(5000, orders, [formula], {}, [BOLD]))[0];
    expect(node('INDEX(ROW($A$1:$A$500000),$D2+1)=0')).toBe(true);
    expect(node('INDEX(ROW($A$1:$A$500),$D2+1)=0')).toBe(false);
    // The whole column is unsupported where it is evaluated, not where it is not.
    expect(node('IF($D2<0,INDEX(ROW($A:$A),1),TRUE)')).toBe(false);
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

  it('keeps results by the cell of a long text, not by the text', () => {
    const cf = sheet(700, (r) => ['k'.repeat(30_000) + r, r], ['SUMPRODUCT(--(LEFT($A$1:$A$90,3)=LEFT($A2,3)))>0']);
    for (let row = 2; row <= 700; row++) evaluateCf(cf.cellIndex.get(`${row}:1`), row, 1, cf, DXFS);
    const [keys] = [...cf.sheet!.store.results.values()].map((all) => [...all.keys()]);
    expect(keys).toHaveLength(699);
    expect(Math.max(...keys!.map((key) => key.length))).toBeLessThan(40);
  });

  it('bounds the memory of the kept results', () => {
    const cf = sheet(1000, (r) => Array.from({ length: 100 }, (_, c) => 'k'.repeat(240) + r + c),
      [`COUNTIF($A$1:$B$50,LEFT(${Array.from({ length: 100 }, (_, c) => `$${column(c)}2`).join('&')},9))>0`]);
    sweep(cf, 1000);
    // A key of 100 texts takes some 1,600 of 2^20 units.
    expect(results(cf)).toBeGreaterThan(100);
    expect(results(cf)).toBeLessThan(700);
  });

  it('counts the texts among the kept results', () => {
    // 32,000 characters for each row, 2,000 units.
    const cf = sheet(1000, (r) => [r, 'k'.repeat(32_000)], ['LEN(_xlfn.CONCAT($B$1:$B$1,$A2))<9', 'LEN(_xlfn.CONCAT($B$1:$B$1,"same"))>9'], {}, [BOLD, BOLD]);
    for (let row = 2; row <= 1000; row++) evaluateCf(undefined, row, 1, cf, [BOLD, BOLD]);
    expect(results(cf)).toBeGreaterThan(100);
    expect(results(cf)).toBeLessThan(525);
    // The result of the second rule outlives the others and stays counted.
    expect(cf.sheet!.store.held).toBeGreaterThanOrEqual(2000 * results(cf));
  });

  it('finds the first of many equal values without listing them', () => {
    const cf = sheet(20_000, () => ['same'], ['MATCH($A2,$A$2:$A2,0)=1']);
    paint(cf, 2);
    const { push } = Array.prototype;
    let pushed = 0;
    let fill;
    Array.prototype.push = function (...items) { pushed++; return push.apply(this, items); };
    try {
      fill = evaluateCf(cf.cellIndex.get('9000:1'), 9000, 1, cf, DXFS).fill;
    } finally {
      Array.prototype.push = push;
    }
    expect(fill).not.toBeNull();
    expect(pushed).toBeLessThan(50);
  });

  it.each([['SUM', (r: number): Raw => r], ['COUNTIF', (r: number): Raw => `n${r % 300}`]] as const)(
    'compiles a growing range of %s in every row without reading each one again', (name, value) => {
      const rows = 2048;
      let reads = 0;
      const at = sheetContext({ cellIndex: new Map(), definedNames: new Map() });
      const values = new Proxy(Array.from({ length: rows }, (_, i) => value(i + 1)), {
        get(target, key) { if (typeof key === 'string' && key !== 'length' && !Number.isNaN(Number(key))) reads++; return Reflect.get(target, key); },
      });
      at.store.grids.set(undefined, { columns: new Map([[1, { rows: Array.from({ length: rows }, (_, i) => i + 1), values }]]), lastRow: rows, lastCol: 1 });
      const formula = (r: number) => (name === 'SUM' ? `SUM($A$1:$A$${r})>10000` : `COUNTIF($A$1:$A$${r},$A$${r})>1`);
      // The latest rule comes first in a file that Excel wrote.
      for (let r = rows; r > 0; r--) compileRuleFormula(formula(r), at, [{ top: r, left: 2, bottom: r, right: 2 }], false);
      // All of them together hold two million.
      expect(reads).toBeLessThan(40 * rows);
    });

  it('keeps the results of one rule per row within the limit', () => {
    const limit = 1 << 20;
    const text = 'k'.repeat(8192);
    const rows = 1100;
    const cells = new Map<string, Cell>();
    for (let row = 1; row <= rows; row++) for (const col of [1, 2]) cells.set(`${row}:${col}`, { row, col, styleIndex: 0, value: cellValue(text) });
    const at = sheetContext({ cellIndex: cells, definedNames: new Map() });
    const rules = Array.from({ length: rows }, (_, i) => (
      compileRuleFormula(`LEN(_xlfn.CONCAT($A${i + 1}:$B${i + 1}))>16000`, at, [{ top: i + 1, left: 3, bottom: i + 1, right: 3 }], false)));
    let sweeps = 0;
    const all = at.store.results;
    const { values } = all;
    all.values = function () { sweeps++; return values.call(this); };
    for (const [i, rule] of rules.entries()) {
      expect(evaluateRule(rule, at, i + 1, 3)).toEqual({ kind: 'value', value: true });
      if (at.store.held > limit) expect([i, at.store.held]).toEqual([i, `at most ${limit}`]);
    }
    let held = 0;
    for (const results of values.call(all)) for (const [key, value] of results) held += 1 + ((key.length + String(value).length) >> 4);
    expect(at.store.held).toBe(held);
    expect(sweeps).toBeLessThan(5);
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
    ['COUNTIF($A$1:$A$102,"b")', 3], ['COUNTIF($A$2:$A$9,"b")', 2], ['COUNTIF($A$2:A9,"b")', 2],
    ['COUNTIF($A$2:$A$102,7)', 3], ['COUNTIF($A$5:$A$102,7)', 2], ['COUNTIFS($A$5:$A$102,1)', 1],
    ['COUNTIF($A$5:$A$102,1)', 1], ['COUNTIFS($A$2:$A$102,7,$A$2:$A$102,">6")', 2],
    ['MATCH("b",$A$1:$A$102,0)', 2], ['MATCH("strasse",$A$1:$A$102,0)', 10], ['MATCH("b",A3:A102,0)', 1],
    ['MATCH("straSSe",$A$2:$A$102,0)', 9], ['MATCH(7,$A$1:$A$102,0)', 5], ['MATCH(101,A20:A102,0)', '#N/A'],
    ['SUMPRODUCT(--($A$2:$A$102="B"))', 3], ['SUMPRODUCT(--($A$2:$A$102<>7))', 99], ['SUMPRODUCT(--(A5:A102=7))', 2],
    ['SUMPRODUCT(--($A$1:$A$102="b"))', 3],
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

  it('paints a stopping rule before hidden values that is too costly for every cell', () => {
    const rows = 6000;
    const cf = sheet(rows, (r) => [r], [`COUNTIF($A$1:$A$${rows},">"&$A2)>${rows - 30}`], { stopIfTrue: true });
    const { worksheet } = cf;
    const bar = { type: 'dataBar', color: '#638EC6', min: { kind: 'min', value: '' }, max: { kind: 'max', value: '' }, gradient: true,
      priority: 2, hideValue: true } as unknown as CfRule;
    const both = compileCf({ ...worksheet, conditionalFormats: [
      ...worksheet.conditionalFormats, { sqref: worksheet.conditionalFormats[0]!.sqref, rules: [bar] },
    ] } as Worksheet, undefined, DXFS);
    expect(paint(cf, 2)[0]).toBeGreaterThan(0);
    expect(paint(both, 2)).toEqual(paint(cf, 2));
    // The search leaves the rule out.
    expect(textRules(both, DXFS).map(({ rule }) => rule.type)).toEqual(['dataBar']);
  });

  it('counts numbers written as text, and reads a blank criterion as 0', () => {
    const list: Raw[] = [1, '2', true, null, 'b', 1, null, 0];
    const mixed = new Map(list.flatMap((v, i) => (v === null ? [] : [[`${i + 1}:1`, { row: i + 1, col: 1, styleIndex: 0, value: cellValue(v) }] as const])));
    const run = (formula: string) => {
      const result = evaluateFormula(formula, { row: 1, col: 1, anchorRow: 1, anchorCol: 1, cellIndex: mixed, definedNames: new Map() });
      return result.kind === 'value' ? result.value : result.kind;
    };
    expect(run('COUNTIF(A3:A8,"1")')).toBe(1);
    expect(run('COUNTIF(A5:A8,1)')).toBe(1);
    expect(run('COUNTIF(A5:A8,B1)')).toBe(1);
    expect(run('COUNTIF(A5:A8,"")')).toBe(1);
    expect(run('COUNTIF(A3:A8,TRUE)')).toBe(1);
    expect(run('COUNTIF(A1:A8,2)')).toBe(1);
    expect(run('COUNTIF(A1:A8,1)')).toBe(2);
  });
});
