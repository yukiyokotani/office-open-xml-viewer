import { describe, expect, it } from 'vitest';
import { compileCf, evaluateCf } from './conditional-format.js';
import type { CellValue, CfRule, Dxf, Worksheet, WorksheetCellRange } from './types.js';

// Results Excel for Windows gave for the same rules in a PDF export (#1547),
// where the specification leaves them open.

type Raw = number | string | boolean | null;
const cellValue = (v: Raw): CellValue => (v === null ? { type: 'empty' }
  : typeof v === 'number' ? { type: 'number', number: v }
  : typeof v === 'string' ? { type: 'text', text: v } : { type: 'bool', bool: v });
const RED: Dxf = { font: null, fill: { patternType: 'solid', fgColor: '#FF0000', bgColor: '#FF0000' }, border: null };

function matches(cells: Record<string, Raw>, sqref: WorksheetCellRange[], rule: CfRule) {
  const byRow = new Map<number, { row: number; col: number; styleIndex: number; value: CellValue }[]>();
  for (const [ref, v] of Object.entries(cells)) {
    const row = Number(ref.slice(1));
    const list = byRow.get(row) ?? [];
    list.push({ row, col: ref.charCodeAt(0) - 64, styleIndex: 0, value: cellValue(v) });
    byRow.set(row, list);
  }
  const worksheet: Worksheet = {
    name: 'Sheet1', rows: [...byRow].map(([index, list]) => ({ index, height: null, cells: list })),
    colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
    conditionalFormats: [{ sqref, rules: [rule] }],
  };
  const cf = compileCf(worksheet);
  return (row: number, col: number) => evaluateCf(cf.cellIndex.get(`${row}:${col}`), row, col, cf, [RED]).fill !== undefined;
}

describe('cellIs compares as a formula does', () => {
  // K1 is blank, I1 text and J1 a logical.
  it.each<[string, string[], Raw, boolean]>([
    ['equal', ['0'], null, true], ['lessThan', ['1'], null, true], ['between', ['-1', '1'], null, true],
    ['notEqual', ['5'], null, true], ['equal', ['""'], null, true],
    ['greaterThan', ['5'], 'abc', true], ['lessThan', ['5'], 'abc', false], ['notEqual', ['5'], 'abc', true],
    ['greaterThan', ['5'], true, true], ['equal', ['1'], true, false], ['equal', ['TRUE'], true, true],
    ['greaterThan', ['5'], '9', true], ['greaterThan', ['$K$1'], 5, true], ['greaterThan', ['$J$1'], 5, false],
    ['lessThan', ['$I$1'], 5, true], ['between', ['9', '1'], 5, true],
  ])('%s %j on %j is %j', (operator, formulas, probe, expected) => {
    const rule: CfRule = { type: 'cellIs', operator, formulas, dxfId: 0, priority: 1, stopIfTrue: false };
    expect(matches({ B3: probe, I1: 'pear', J1: true }, [{ top: 3, left: 2, bottom: 3, right: 2 }], rule)(3, 2)).toBe(expected);
  });
});

describe('a rule over several areas', () => {
  it('anchors its references at the top of all areas, not of the first', () => {
    const cells = Object.fromEntries([3, 4, 5, 6, 7, 8].map((r) => [`H${r}`, r]));
    const at = matches(cells, [{ top: 6, left: 2, bottom: 8, right: 2 }, { top: 3, left: 2, bottom: 5, right: 2 }],
      { type: 'expression', formula: '$H3=ROW()', dxfId: 0, priority: 1, stopIfTrue: false });
    expect([3, 4, 5, 6, 7, 8].map((row) => at(row, 2))).toEqual([true, true, true, true, true, true]);
  });
});
