import { describe, expect, it, vi } from 'vitest';
import { compileCf, evaluateCf } from './conditional-format.js';
import { FormulaCells, type FormulaCellsRequest, type FormulaSheet, formulaSheetsOf } from './formula-cells.js';
import { getSheetRenderCache } from './render/sheet-render-cache.js';
import type { Cell, Dxf, Worksheet, WorksheetCellRange } from './types.js';

const RED = { font: null, fill: { patternType: 'solid', fgColor: '#FF0000', bgColor: null }, border: null } as unknown as Dxf;
const area = (top: number, left: number, bottom: number, right: number): WorksheetCellRange => ({ top, left, bottom, right });
const named = (name: string, ...ranges: WorksheetCellRange[]): FormulaSheet => ({ name, ranges });
/** One cell with the value 2 and a rule. */
const sheet = (name: string, formula: string, ...formulaSheets: FormulaSheet[]): Worksheet => ({
  name, rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, value: { type: 'number', number: 2 }, styleIndex: 0 }] }],
  colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15, mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
  conditionalFormats: [{ sqref: [area(1, 1, 1, 1)], rules: [{ type: 'expression', formula, dxf: RED, dxfId: null, priority: 1, stopIfTrue: false }] }],
  formulaSheets,
}) as unknown as Worksheet;
const red = (worksheet: Worksheet) => evaluateCf(worksheet.rows[0]!.cells[0]!, 1, 1, getSheetRenderCache(worksheet).cfContext, []).fill !== undefined;
const cellsOf = (worksheet: Worksheet, i = 0) => formulaSheetsOf(worksheet)[i]!.source?.cells;

/** A workbook whose sheets hold the row number in each of some columns. The `damaged` one
 * cannot be read to its end. */
function book(maxCells: number, sizes: Record<string, [rows: number, cols: number]>, lent = false, damaged = '') {
  const cells = new FormulaCells({ maxCells, maxOwnedUtf8Bytes: 1000 }, lent);
  const reads: string[] = [];
  const formulaCells = (...[name, areas, all, room]: FormulaCellsRequest): unknown => {
    reads.push(name);
    if (!sizes[name] || (all && name === damaged)) return null;
    const [rows, cols] = sizes[name];
    const every: Cell[] = [];
    for (let row = 1; row <= rows; row += 1) for (let col = 1; col <= cols; col += 1) every.push({ row, col, value: { type: 'number', number: row } } as Cell);
    if (all && every.length <= room) return { cells: every, textBytes: 0, all };
    const inAreas = every.filter(({ row, col }) => {
      for (let i = 0; i < areas.length; i += 4) if (areas[i]! <= row && areas[i + 1]! <= col && areas[i + 2]! >= row && areas[i + 3]! >= col) return true;
      return false;
    });
    return { ...(inAreas.length <= room && { cells: inAreas }), textBytes: 0, all: false };
  };
  const load = (worksheet: Worksheet): number => {
    const before = reads.length;
    for (let request; (request = cells.request(worksheet));) cells.add(worksheet, new TextEncoder().encode(JSON.stringify(formulaCells(...request))));
    return reads.length - before;
  };
  return { load, reads };
}

describe('the cells of other sheets that formulas name', () => {
  it('are read once for all worksheets that name them, which share them', () => {
    const { load, reads } = book(1000, { Data: [10, 3] });
    const sheets = Array.from({ length: 30 }, (_, i) => sheet(`S${i}`, 'COUNTIF(Data!$A$1:$A$10,A1)=1', named('Data', area(1, 1, 10, 1))));
    for (const worksheet of sheets) load(worksheet);
    expect(reads).toEqual(['Data']);
    expect(new Set(sheets.map((worksheet) => cellsOf(worksheet))).size).toBe(1);
    expect(cellsOf(sheets[0]!)).toHaveLength(10);
    expect(sheets.every(red)).toBe(true);
    // A part of them needs no reading, nor is anything copied with the model.
    expect(load(sheet('T', 'TRUE', named('Data', area(2, 1, 3, 1))))).toBe(0);
    expect(JSON.stringify(sheets[0])).not.toContain('textBytes');
  });

  it('are read a second and last time for a worksheet that names others', () => {
    const { load } = book(1000, { Data: [30, 3] });
    const one = sheet('A', 'COUNTA(Data!$A$1:$A$10)=10', named('Data', area(1, 1, 10, 1)));
    const two = sheet('B', 'COUNTA(Data!$A$1:$B$30)=60', named('Data', area(1, 1, 30, 2)));
    const three = sheet('C', 'COUNTA(Data!$C$1:$C$30)=30', named('Data', area(1, 3, 30, 3)));
    expect(load(one)).toBe(1);
    expect(red(one)).toBe(true);
    expect([load(two), load(three), load(one)]).toEqual([1, 0, 0]);
    expect([one, two, three].map(red)).toEqual([true, true, true]);
    // What others name changes no formula that does not name it.
    one.conditionalFormats[0]!.rules[0] = { ...one.conditionalFormats[0]!.rules[0]!, formula: 'COUNTA(Data!$A$1:$B$30)=60' } as never;
    expect(evaluateCf(one.rows[0]!.cells[0]!, 1, 1, compileCf(one, undefined, []), []).fill).toBeUndefined();
  });

  it('are compiled in again when they arrive, and when they are given up', () => {
    const { load } = book(15, { Data: [10, 1], More: [10, 1] });
    const a = sheet('A', 'COUNTIF(Data!$A$1:$A$10,A1)=1', named('Data', area(1, 1, 10, 1)));
    const b = sheet('B', 'COUNTIF(More!$A$1:$A$10,A1)=1', named('More', area(1, 1, 10, 1)));
    expect(red(a)).toBe(false);
    load(a);
    expect(red(a)).toBe(true);
    const held = cellsOf(a)!;
    // No room for both: the one used last stays, and the other is read again.
    load(b);
    expect([red(a), red(b), held.length]).toEqual([false, true, 0]);
    expect([load(a), load(a), red(a)]).toEqual([1, 0, true]);
  });

  it('that were given up stay with a worksheet that others hold', () => {
    const { load } = book(15, { Data: [10, 1], More: [10, 1] }, true);
    const a = sheet('A', 'COUNTIF(Data!$A$1:$A$10,A1)=1', named('Data', area(1, 1, 10, 1)));
    const b = sheet('B', 'COUNTIF(More!$A$1:$A$10,A1)=1', named('More', area(1, 1, 10, 1)));
    load(a);
    load(b);
    expect([red(a), red(b)]).toEqual([true, true]);
    // A second reading for other cells does not add them to what was given out.
    const c = sheet('C', 'TRUE', named('More', area(1, 2, 10, 2)));
    const held = JSON.stringify(b);
    load(c);
    expect([JSON.stringify(b) === held, held.includes('"cells"')]).toEqual([true, true]);
  });

  it('are read alone where the whole sheet has no room', () => {
    const { load } = book(25, { Data: [10, 9], More: [10, 9] });
    const names = (name: string, col: number) => named(name, area(1, col, 10, col));
    const of = (...sheets: FormulaSheet[]) => sheet('S', 'TRUE', ...sheets);
    expect(load(of(names('Data', 1)))).toBe(1);
    // With the ones read before.
    expect(load(of(names('Data', 2)))).toBe(1);
    expect(load(of(names('Data', 1)))).toBe(0);
    // All three columns have no room, but the two that this one names do.
    const two = of(names('Data', 3), names('More', 1));
    load(two);
    expect([cellsOf(two)!.length, cellsOf(two, 1)!.length]).toEqual([10, 10]);
    expect(load(two)).toBe(0);
  });

  it.each([true, false])('do not change what another worksheet has read, if both name too many areas (lent: %s)', (lent) => {
    const { load } = book(100, { Data: [3, 60] }, lent);
    const of = (name: string, from: number) => sheet(name, 'COUNTA(Data!$A$1:$BH$3)=60', named('Data', ...Array.from({ length: 20 }, (_, i) => area(1, from + i, 3, from + i))));
    const held = (worksheet: Worksheet) => cellsOf(worksheet)?.length;
    const [one, two] = [of('A', 1), of('B', 21)];
    load(one);
    load(two);
    // Others keep what they have; in the browser it is read again before the next paint.
    expect([held(one), held(two)]).toEqual([lent ? 60 : undefined, 60]);
    load(one);
    expect(cellsOf(one)!.every(({ col }) => col <= 20)).toBe(true);
  });

  it('are read on demand where the sheet can only be read in part', () => {
    const { load } = book(100, { Data: [10, 3] }, false, 'Data');
    const of = (name: string, col: number) => sheet('S', `COUNTA(Data!$${name}$1:$${name}$9)=9`, named('Data', area(1, col, 9, col)));
    for (const worksheet of [of('A', 1), of('B', 2), of('A', 1)]) {
      load(worksheet);
      expect(red(worksheet)).toBe(true);
    }
  });

  it('have at most four indexes, whatever number of worksheets names different parts', () => {
    const { load } = book(1000, { Data: [30, 1] });
    const sheets = Array.from({ length: 12 }, (_, i) => sheet(`S${i}`, `COUNTA(Data!$A$1:$A$${30 - i})=${30 - i}`, named('Data', area(1, 1, 30 - i, 1))));
    for (const worksheet of sheets) load(worksheet);
    const set = vi.spyOn(Map.prototype, 'set');
    expect(sheets.every(red)).toBe(true);
    const indexes = new Set(set.mock.calls.flatMap(([key], i) => (String(key).startsWith('[{"top"') ? [set.mock.contexts[i] as Map<unknown, unknown>] : [])));
    set.mockRestore();
    expect([...indexes].map(({ size }) => size)).toEqual([4]);
    expect(sheets.every(red)).toBe(true);
  });

  it('that cannot be read or have no room are not asked for again', () => {
    const { load } = book(15, { Data: [20, 1], Small: [10, 1] });
    const a = sheet('A', 'COUNTIF(Data!$A$1:$A$20,A1)=1', named('Missing', area(1, 1, 1, 1)), named('Data', area(1, 1, 20, 1)), named('Small', area(1, 1, 10, 1)));
    load(a);
    expect([cellsOf(a), cellsOf(a, 1), cellsOf(a, 2)?.length]).toEqual([undefined, undefined, 10]);
    expect(red(a)).toBe(false);
    expect(load(a)).toBe(0);
    // Another worksheet may need less of it.
    const b = sheet('B', 'COUNTIF(Data!$A$1:$A$9,A1)=1', named('Data', area(1, 1, 9, 1)));
    load(b);
    expect(red(b)).toBe(true);
  });
});
