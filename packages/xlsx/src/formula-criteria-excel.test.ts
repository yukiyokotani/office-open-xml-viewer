import { describe, expect, it } from 'vitest';
import { criterionNumber } from './formula-values.js';
import { evaluateFormula } from './formula-fixture.js';
import type { Cell } from './types.js';

// The rows that COUNTIF, COUNTIFS, SUMIF and AVERAGEIF select and the position that
// MATCH(…,0) finds in control workbooks calculated by Excel for Windows with a
// Japanese locale. `but(…)` stands for all rows except these.

type Raw = string | number | true | null;
type Rows = number[] | { but: number[] };
const but = (...rows: number[]): Rows => ({ but: rows });
const NA = '#N/A';

const FIRST: Raw[] = [7, '7', '007', '555-1234', '1/2/2024', 45293, '5%', 0.05, '', null, '1234567890123456', '1234567890123457', 'a~b', 'p*r', 'pear', 0, 'TRUE', true];
const FIRST_ROWS: [criterion: string, rows: Rows][] = [
  ['""', [9, 10]], ['"="', [10]], ['"<>"', but(10)], ['">"', []], ['">="', []], ['"7"', [1, 2, 3]], ['7', [1, 2, 3]], ['"555-1234"', [4]],
  ['"1/2/2024"', [5]], ['"5%"', [7, 8]], ['"1234567890123456"', [11, 12]], ['"a~b"', [13]], ['"a~~b"', []], ['"p*r"', [14, 15]],
  ['">1/2/2024"', [2, 4, 7, 11, 12, 13, 14, 15, 17]], ['"<>7"', but(1)], ['TRUE', [18]], ['"TRUE"', [18]], ['Z1', [16]], ['"=0"', [16]],
  ['"<=10"', [1, 8, 16]],
];

const SECOND: Raw[] = [
  7, '7', '007', '0.05', '5%', 0.05, '1,234', 1234, '1E3', 1000, ' 7', '+7', 'a~b', 'a~~b', 'a*b', 'axb', 'a~', 0, 'TRUE', true, 'FALSE', '', null,
  '$5', 5, '2024/1/2', 45293, '１２', 12, 'Éa', 'éa', 'straße', 'strasse', '-7', -7,
];
const SECOND_ROWS: [criterion: string, rows: Rows, match: number | string][] = [
  ['"5%"', [4, 5, 6], 5], ['"0.05"', [4, 5, 6], 4], ['0.05', [4, 5, 6], 6], ['"<>5%"', but(6), NA], ['"1,234"', [7, 8], 7], ['1234', [7, 8], 8],
  ['"1E3"', [9, 10], 9], ['1000', [9, 10], 10], ['" 7"', [1, 2, 3, 11, 12], 11], ['"a~b"', [13], NA], ['"a~~b"', [14], 13], ['"a~*b"', [15], 15],
  ['"a~~*"', [13, 14, 17], 13], ['"a~b*"', [], NA], ['"a?b"', [13, 15, 16], 13], ['"a~"', [17], NA], ['"<>a~b"', but(13), NA],
  ['"<>a?b"', but(13, 15, 16), NA], ['"=TRUE"', [20], NA], ['"<>TRUE"', but(20), NA], ['FALSE', [], NA], ['"FALSE"', [], 21], ['"$5"', [24, 25], 24],
  ['5', [24, 25], 25], ['"2024/1/2"', [26, 27], 26], ['45293', [26, 27], 27], ['"<>45293"', but(27), NA], ['"１２"', [28, 29], 28],
  ['"éa"', [30, 31], 30], ['"strasse"', [32, 33], 33], ['"straße"', [32, 33], 32], ['"<>"&N1', but(1), NA], ['"="&N2', [1, 2, 3, 11, 12], NA],
  ['N3', [1, 2, 3, 11, 12], 3], ['N5', [4, 5, 6], 5], ['N19', [20], 19], ['N20', [20], 20], ['"-7"', [34, 35], 34], ['">6"', [1, 8, 10, 27, 29], NA],
  ['">a"', [13, 14, 15, 16, 17, 19, 21, 30, 31, 32, 33], NA], ['"<b"', but(1, 6, 8, 10, 18, 19, 20, 21, 23, 25, 27, 29, 30, 31, 32, 33, 35), NA],
  ['">=a~b"', [13, 16, 19, 21, 30, 31, 32, 33], NA], ['"<>007"', but(1), NA], ['"<>"&N3', but(1), NA],
];

/** Where the result here differs: a currency, a date and the order of what may be
 *  a date depend on the locale, ß equals only itself, and a stray `~` in a
 *  pattern is unsupported, for MATCH in every text. */
const DIFFERENT: Record<string, number[] | 'unsupported'> = {
  '">1/2/2024"': 'unsupported', '"$5"': [24], '5': [25], '"2024/1/2"': [26], '45293': [27], '"strasse"': [33], '"straße"': [32],
  '"a~b*"': 'unsupported',
};

describe.each([['first', FIRST, FIRST_ROWS], ['second', SECOND, SECOND_ROWS]] as const)('criteria of the %s control workbook', (_, values, rows) => {
  const last = values.length;
  const cells = new Map<string, Cell>();
  values.forEach((v, i) => {
    const row = i + 1;
    if (v !== null) cells.set(`${row}:14`, { row, col: 14, styleIndex: 0,
      value: typeof v === 'number' ? { type: 'number', number: v } : typeof v === 'string' ? { type: 'text', text: v } : { type: 'bool', bool: v } });
    cells.set(`${row}:15`, { row, col: 15, styleIndex: 0, value: { type: 'number', number: 2 ** row } });
  });
  const run = (formula: string) => {
    const result = evaluateFormula.withErrorCode(formula, { row: 1, col: 1, anchorRow: 1, anchorCol: 1, cellIndex: cells, definedNames: new Map() });
    return result.kind === 'value' ? result.value : result.kind === 'error' ? result.code : result.kind;
  };

  it.each([...rows])('%s', (criterion, excel, match?: number | string) => {
    const all = values.map((_, i) => i + 1);
    const selected = DIFFERENT[criterion] ?? (Array.isArray(excel) ? excel : all.filter((row) => !excel.but.includes(row)));
    const known = selected !== 'unsupported';
    const sum = known ? selected.reduce((total, row) => total + 2 ** row, 0) : selected;
    const [area, weights] = [`$N$1:$N$${last}`, `$O$1:$O$${last}`];
    // Through the index of the column, and element by element.
    for (const source of [area, `IF(TRUE,${area})`]) {
      expect([source, run(`COUNTIF(${source},${criterion})`), run(`SUMIF(${source},${criterion},${weights})`)])
        .toEqual([source, known ? selected.length : selected, sum]);
    }
    expect(run(`COUNTIFS(${area},${criterion})`)).toBe(known ? selected.length : selected);
    expect(run(`SUMIFS(${weights},${area},${criterion})`)).toBe(sum);
    expect(run(`AVERAGEIF(${area},${criterion},${weights})`))
      .toBe(!known ? selected : selected.length ? sum as number / selected.length : '#DIV/0!');
    if (match !== undefined) expect(run(`MATCH(${criterion},${area},0)`)).toBe(criterion.replace(/~[*?~]/gu, '').includes('~') ? 'unsupported' : match);
  });
});

it('reads no grouping after a leading zero', () => {
  expect(['1,234', ' 12,345.5', '0,005', '0,123', '1,23', '1,2345'].map(criterionNumber)).toEqual([1234, 12345.5, null, null, null, null]);
});
