import { describe, it, expect } from 'vitest';
import { XlsxFindController, type FindCell, type FindSheetCells } from './find.js';
import { cellDisplayTexts, formatCellValueWithColor, formatGeneralNumber, type CellDisplayTexts } from './number-format.js';
import type { Styles, Worksheet } from './types.js';
import { XlsxWorkbook, xlsxCellDisplayTexts } from './workbook.js';

/** Minimal Styles carrying a single custom numFmt at style index 0. */
function makeStyles(formatCode: string): Styles {
  return {
    fonts: [], fills: [], borders: [], dxfs: [],
    cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 164, alignH: null, alignV: null, wrapText: false }],
    numFmts: [{ numFmtId: 164, formatCode }],
  };
}

/**
 * IX2 xlsx find controller. Cell-based: each non-empty cell's rendered text is
 * searched; a match lands wholly in one cell and reports `{ sheet, sheetName,
 * ref, row, col }`. Every occurrence within a cell counts (browser find-count).
 */
function controllerFor(sheets: { name: string; cells: FindCell[] }[]): XlsxFindController {
  return new XlsxFindController(
    () => sheets.length,
    (sheet) => sheets[sheet]?.name ?? '',
    (sheet) => Promise.resolve(sheets[sheet]?.cells ?? []),
  );
}

const cell = (row: number, col: number, text: string): FindCell => ({ row, col, text });

describe('XlsxFindController.find', () => {
  it('searches several terms at once, and treats an all-empty list as a clear', async () => {
    const c = controllerFor([{ name: 'S', cells: [cell(1, 1, 'cat'), cell(1, 2, 'concatenate'), cell(2, 1, 'dog')] }]);
    const matches = await c.find(['dog', 'cat'], { wholeWord: true });
    expect(matches.map((m) => m.location.ref)).toEqual(['A1', 'A2']);
    expect(await c.find([''])).toEqual([]);
    expect(c.matches()).toEqual([]);
  });

  it("carries each term's colour into the matches and the highlights", async () => {
    const c = controllerFor([{ name: 'S', cells: [cell(1, 1, 'cat'), cell(2, 1, 'dog')] }]);
    const matches = await c.find([{ text: 'dog', color: 'red' }, 'cat']);
    expect(matches.map((m) => [m.location.ref, m.color])).toEqual([['A1', undefined], ['A2', 'red']]);
    expect(c.sheetHighlights(0).map((h) => h.color)).toEqual([undefined, 'red']);
    c.next();
    expect(c.next()?.color).toBe('red');
  });

  it('boxes a cell once, in the colour of its first match, active if any of its matches is', async () => {
    const c = controllerFor([{ name: 'S', cells: [cell(1, 1, 'cat, dog, cat'), cell(1, 2, 'dog')] }]);
    expect(await c.find([{ text: 'dog', color: 'red' }, { text: 'cat', color: 'blue' }])).toHaveLength(4);
    expect(c.sheetHighlights(0)).toEqual([
      { row: 1, col: 1, active: false, color: 'blue' }, { row: 1, col: 2, active: false, color: 'red' },
    ]);
    c.next(); c.next();
    expect(c.sheetHighlights(0).map((h) => h.active)).toEqual([true, false]);
  });

  it('asks for the other texts of a cell with each term until one can contain it', async () => {
    const asked: (string | undefined)[] = [];
    const shortened: FindCell = { ...cell(1, 1, '0.33333'), alternates: (query) => {
      asked.push(query);
      return query === '0.3' ? [] : ['0.333', '0.33'];
    } };
    const c = controllerFor([{ name: 'S', cells: [shortened] }]);
    const wholeCell = { wholeWord: true };
    const matches = await c.find(['0.3', '0.33', 'x'], wholeCell);
    expect(matches.map((m) => [m.text, m.term])).toEqual([['0.33', 1]]);
    expect(asked).toEqual(['0.3', '0.33']);
  });

  it("takes each term's matches from the first text of the cell that has any", async () => {
    const shown: FindCell = { ...cell(1, 1, '0.6666666666'), alternates: () => ['0.66667', '0.67'] };
    const c = controllerFor([{ name: 'S', cells: [shown] }]);
    expect((await c.find(['0.67', '0.6'])).map((m) => [m.text, m.term])).toEqual([['0.6', 1], ['0.67', 0]]);
    expect((await c.find('0.67')).map((m) => m.text)).toEqual(['0.67']);
    // A term that a longer match covers is not looked for in another text.
    expect((await c.find(['0.6666666666', '0.6'])).map((m) => m.term)).toEqual([0]);
  });

  it('commits only the latest overlapping search', async () => {
    const pending: Array<(cells: FindCell[]) => void> = [];
    const c = new XlsxFindController(
      () => 1,
      () => 'S',
      () => new Promise<FindCell[]>((resolve) => pending.push(resolve)),
    );

    const stale = c.find('old');
    const current = c.find('new');
    pending[1]([cell(1, 1, 'new')]);
    await expect(current).resolves.toHaveLength(1);
    pending[0]([cell(1, 1, 'old')]);
    await expect(stale).resolves.toEqual([]);
    expect(c.matches().map((match) => match.text)).toEqual(['new']);
  });

  it('does not commit a search invalidated while collecting cells', async () => {
    let resolveCells: (cells: FindCell[]) => void = () => undefined;
    const c = new XlsxFindController(
      () => 1,
      () => 'S',
      () => new Promise<FindCell[]>((resolve) => { resolveCells = resolve; }),
    );

    const stale = c.find('old');
    c.invalidate();
    resolveCells([cell(1, 1, 'old')]);
    await expect(stale).resolves.toEqual([]);
    expect(c.matches()).toEqual([]);
  });

  it('suppresses a stale collection rejection after invalidation', async () => {
    let rejectCells: (reason: Error) => void = () => undefined;
    const c = new XlsxFindController(
      () => 1,
      () => 'S',
      () => new Promise<FindCell[]>((_resolve, reject) => { rejectCells = reject; }),
    );

    const stale = c.find('old');
    c.invalidate();
    rejectCells(new Error('old workbook closed'));

    await expect(stale).resolves.toEqual([]);
  });

  it('propagates a collection rejection for the current query', async () => {
    const c = new XlsxFindController(
      () => 1,
      () => 'S',
      () => Promise.reject(new Error('current workbook failed')),
    );

    await expect(c.find('current')).rejects.toThrow('current workbook failed');
  });

  it('finds a match in a cell and reports its A1 ref + row/col', async () => {
    const c = controllerFor([{ name: 'Sales', cells: [cell(7, 2, 'Revenue')] }]);
    const matches = await c.find('rev');
    expect(matches).toHaveLength(1);
    expect(matches[0].location).toMatchObject({
      sheet: 0,
      sheetName: 'Sales',
      ref: 'B7',
      row: 7,
      col: 2,
    });
    // Reported text is the matched substring in the cell's original case.
    expect(matches[0].text).toBe('Rev');
  });

  it('counts every occurrence within a cell', async () => {
    const c = controllerFor([{ name: 'S', cells: [cell(1, 1, 'the cat and the dog')] }]);
    const matches = await c.find('the');
    expect(matches).toHaveLength(2);
    expect(matches.every((m) => m.location.ref === 'A1')).toBe(true);
  });

  it('searches across sheets in document order', async () => {
    const c = controllerFor([
      { name: 'One', cells: [cell(1, 1, 'apple')] },
      { name: 'Two', cells: [cell(2, 3, 'grape')] },
    ]);
    const matches = await c.find('ap'); // "apple" and "grape" both contain "ap"
    expect(matches).toHaveLength(2);
    expect(matches[0].location.sheet).toBe(0);
    expect(matches[1].location.sheet).toBe(1);
    expect(matches[1].location.ref).toBe('C2');
  });

  it('is case-insensitive by default; caseSensitive honored', async () => {
    const ci = await controllerFor([{ name: 'S', cells: [cell(1, 1, 'FOO foo')] }]).find('foo');
    expect(ci).toHaveLength(2);
    const cs = await controllerFor([{ name: 'S', cells: [cell(1, 1, 'FOO foo')] }]).find('foo', {
      caseSensitive: true,
    });
    expect(cs).toHaveLength(1);
  });

  it('returns [] for an empty query', async () => {
    const c = controllerFor([{ name: 'S', cells: [cell(1, 1, 'x')] }]);
    expect(await c.find('')).toEqual([]);
  });

  it('matches a query against the number-format display string (XL3)', async () => {
    // findText searches the *rendered* text (the same string the grid draws via
    // formatCellValue), so a value stored as 1234.5 but formatted with a yen
    // currency + grouping code is found by its displayed grouping — "1,234" —
    // and by the currency glyph, but NOT by the raw "1234.5".
    const fc = formatCellValueWithColor(
      { row: 5, col: 3, value: { type: 'number', number: 1234.5 }, styleIndex: 0 },
      makeStyles('[$¥-411]#,##0.00'),
    );
    expect(fc.text).toBe('¥1,234.50'); // the display string
    const c = controllerFor([{ name: 'S', cells: [cell(5, 3, fc.text)] }]);
    expect(await c.find('1,234')).toHaveLength(1);
    expect(await c.find('¥')).toHaveLength(1);
    expect(await c.find('1234.5')).toHaveLength(0); // raw value is not searchable
  });
});

describe('XlsxFindController cursor + highlights', () => {
  it('cycles the active match across sheets with wrap-around', async () => {
    const c = controllerFor([
      { name: 'A', cells: [cell(1, 1, 'x')] },
      { name: 'B', cells: [cell(1, 1, 'x')] },
    ]);
    await c.find('x');
    expect(c.next()?.matchIndex).toBe(0);
    expect(c.activeLocation()?.sheet).toBe(0);
    expect(c.next()?.matchIndex).toBe(1);
    expect(c.activeLocation()?.sheet).toBe(1);
    expect(c.next()?.matchIndex).toBe(0); // wrap
    expect(c.prev()?.matchIndex).toBe(1); // wrap back
  });

  it('sheetHighlights scopes to sheet and marks active', async () => {
    const c = controllerFor([{ name: 'S', cells: [cell(1, 1, 'a'), cell(2, 1, 'a')] }]);
    await c.find('a');
    c.next(); // active = match 0 (A1)
    const hl = c.sheetHighlights(0);
    expect(hl).toHaveLength(2);
    expect(hl.find((h) => h.row === 1)?.active).toBe(true);
    expect(hl.find((h) => h.row === 2)?.active).toBe(false);
    expect(c.sheetHighlights(1)).toHaveLength(0);
  });

  it('finds a General number by the shortened form paint shows (issue #2179)', async () => {
    const general = makeStyles('General');
    const pi = { row: 2, col: 3, styleIndex: 0, value: { type: 'number' as const, number: Math.PI } };
    const c = controllerFor([{ name: 'S', cells: [{ row: 2, col: 3, ...cellDisplayTexts(pi, general) }] }]);
    // The width-fitted text (e.g. an 8-character column) and the full text both match.
    const shown = formatGeneralNumber(Math.PI, (form) => form.length <= 8);
    expect(shown).toBe('3.141593');
    const fitted = await c.find('3.141593');
    expect(fitted).toHaveLength(1);
    expect(fitted[0].text).toBe('3.141593');
    expect(fitted[0].location).toMatchObject({ ref: 'C2', row: 2, col: 3 });
    // A query every form contains still counts the cell once.
    expect(await c.find('3.14')).toHaveLength(1);
    expect(await c.find('3.141592654')).toHaveLength(1);
    // The highlight is the whole matched cell, independent of which form matched.
    c.next();
    expect(c.sheetHighlights(0)).toEqual([{ row: 2, col: 3, active: true }]);
  });

  it('indexes the forms of a General format chosen by conditional formatting', async () => {
    // Base 0.00 shows 3.14; a matched rule whose dxf selects General paints a
    // width-fitted General form such as 3.14159, which find must locate.
    const styles: Styles = {
      ...makeStyles('0.00'),
      dxfs: [{ font: null, fill: null, border: null, numFmt: { numFmtId: 0, formatCode: 'General' } }],
    };
    const pi = { row: 1, col: 1, styleIndex: 0, value: { type: 'number' as const, number: Math.PI } };
    const ws = {
      name: 'S', rows: [{ index: 1, height: null, cells: [pi] }],
      colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
      mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
      conditionalFormats: [{
        sqref: [{ top: 1, left: 1, bottom: 1, right: 1 }],
        rules: [{ type: 'expression', formula: 'TRUE', dxfId: 0, priority: 1, stopIfTrue: false }],
      }],
    } as unknown as Worksheet;
    const hook = XlsxWorkbook.prototype[xlsxCellDisplayTexts] as
      (this: unknown, ws: Worksheet) => (cell: typeof pi) => CellDisplayTexts;
    const display = hook.call({ parsedWorkbook: { styles } }, ws)(pi);
    expect(display.text).toBe('3.141592654');
    const c = controllerFor([{ name: 'S', cells: [{ row: 1, col: 1, ...display }] }]);
    expect(await c.find('3.14159')).toHaveLength(1);
    // Without the rule the base format alone applies.
    const plain = hook.call({ parsedWorkbook: { styles } }, { ...ws, conditionalFormats: [] } as Worksheet)(pi);
    expect(plain).toEqual({ text: '3.14' });
  });

  it('finds no value that a bar or an icon stands in for', () => {
    const hook = XlsxWorkbook.prototype[xlsxCellDisplayTexts] as
      (this: unknown, ws: Worksheet) => (cell: Worksheet['rows'][number]['cells'][number]) => CellDisplayTexts;
    const styles = {
      fonts: [], fills: [], borders: [], numFmts: [], cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 }],
      dxfs: [{ font: null, fill: null, border: null }],
    } as unknown as Styles;
    const cells = [12345, 5].map((number, i) => ({ row: i + 1, col: 1, styleIndex: 0, value: { type: 'number' as const, number } }));
    const bound = (kind: string, value: string) => ({ kind, value });
    const bar = { type: 'dataBar', color: '#638EC6', min: bound('min', ''), max: bound('max', ''), gradient: true, priority: 2 };
    const icons = { type: 'iconSet', iconSet: '3Arrows', reverse: false, cfvos: [0, 33, 67].map((n) => bound('percent', String(n))), priority: 2 };
    const texts = (...rules: object[]) => {
      const ws = { name: 'S', rows: cells.map((cell) => ({ index: cell.row, height: null, cells: [cell] })),
        conditionalFormats: [{ sqref: [{ top: 1, left: 1, bottom: 2, right: 1 }], rules }] } as unknown as Worksheet;
      const display = hook.call({ parsedWorkbook: { styles }, regionalFormat: 'en-US' }, ws);
      return cells.map((cell) => { const { text, alternates } = display(cell); return [text, ...alternates?.() ?? []][0]; });
    };
    for (const rule of [bar, icons]) {
      expect(texts(rule)).toEqual(['12345', '5']);
      expect(texts({ ...rule, hideValue: true })).toEqual(['', '']);
      // A rule before it that stops keeps the value.
      const stop = { type: 'expression', formula: '$A1<10', dxfId: 0, priority: 1, stopIfTrue: true };
      expect(texts(stop, { ...rule, hideValue: true })).toEqual(['', '5']);
      expect(texts({ ...stop, stopIfTrue: false }, { ...rule, hideValue: true })).toEqual(['', '']);
    }
  });

  it('invalidate clears matches + cursor', async () => {
    const c = controllerFor([{ name: 'S', cells: [cell(1, 1, 'a')] }]);
    await c.find('a');
    c.invalidate();
    expect(c.matches()).toHaveLength(0);
    expect(c.activeLocation()).toBeNull();
    expect(c.next()).toBeNull();
  });
});

describe('the cost of a search', () => {
  it('asks for the shorter forms only where the text has no match, up to the first that has one', async () => {
    let asked = 0;
    let read = 0;
    const forms = ['12345.68', '12345.7', '12346', '1E+04'];
    const cells: FindCell[] = [{
      row: 1, col: 1, text: '12345.678',
      *alternates() {
        asked++;
        for (const form of forms) {
          read++;
          yield form;
        }
      },
    }];
    const c = controllerFor([{ name: 'S', cells }]);
    expect(await c.find('5.678')).toHaveLength(1);
    expect(asked).toBe(0);
    expect((await c.find('5.7')).map((match) => match.text)).toEqual(['5.7']);
    expect([asked, read]).toEqual([1, 2]);
  });

  it('looks up the number format of each cell without reading the others', () => {
    // One format per cell: a search of the format list per cell reads
    // cells × formats / 2 ids.
    const count = 500;
    let reads = 0;
    const styles: Styles = {
      fonts: [], fills: [], borders: [], dxfs: [],
      cellXfs: Array.from({ length: count }, (_, i) => (
        { fontId: 0, fillId: 0, borderId: 0, numFmtId: 164 + i, alignH: null, alignV: null, wrapText: false }
      )),
      numFmts: Array.from({ length: count }, (_, i) => ({
        get numFmtId() { reads++; return 164 + i; },
        formatCode: `0"u${i}"`,
      })),
    };
    const hook = XlsxWorkbook.prototype[xlsxCellDisplayTexts] as
      (this: unknown, ws: Worksheet) => (cell: Worksheet['rows'][number]['cells'][number]) => CellDisplayTexts;
    const display = hook.call({ parsedWorkbook: { styles }, regionalFormat: 'en-US' }, {} as Worksheet);
    const texts = Array.from({ length: count }, (_, i) => (
      display({ row: i + 1, col: 1, styleIndex: i, value: { type: 'number', number: i } } as never).text
    ));
    expect([texts[0], texts[count - 1]]).toEqual(['0u0', '499u499']);
    expect(reads).toBeLessThan(10 * count);
  });

  it('reads every form of a large sheet in bounded time', () => {
    // 150 000 numbers under a text format, as a search without a match reads
    // them: every form of every cell. Producing each form from a fresh pass
    // over all eleven character budgets took over a second here.
    const styles: Styles = {
      fonts: [], fills: [], borders: [], dxfs: [], numFmts: [],
      cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 49, alignH: null, alignV: null, wrapText: false }],
    };
    const collected = Array.from({ length: 150_000 }, (_, i) => cellDisplayTexts(
      { row: i + 1, col: 1, styleIndex: 0, value: { type: 'number' as const, number: i * 1.37 + 0.123 } },
      styles, null, false, 'en-US',
    ));
    let forms = 0;
    const read = (): number => {
      const start = performance.now();
      forms = 0;
      for (const display of collected) for (const _ of display.alternates?.() ?? []) forms++;
      return performance.now() - start;
    };
    const fastest = Math.min(read(), read(), read());
    expect(forms).toBeGreaterThan(3 * collected.length);
    expect(fastest).toBeLessThan(800);
  });

  // A search that finds nothing in 150 000 numbers, against the time it
  // takes to format them: both are measured here, so a slow machine moves
  // both. Indexing every text, and every shorter form of every number, took
  // over ten times the formatting.
  it.each([
    ['built-in 49', 49, null],
    ['General', 0, null],
    ['a General section with literals', 164, '"USD "General'],
  ] as const)('searches the numbers of a sheet under %s in a small multiple of formatting them', async (_name, numFmtId, formatCode) => {
    const styles: Styles = {
      fonts: [], fills: [], borders: [], dxfs: [], numFmts: formatCode ? [{ numFmtId, formatCode }] : [],
      cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId, alignH: null, alignV: null, wrapText: false }],
    };
    const cells = Array.from({ length: 150_000 }, (_, i) => (
      { row: i + 1, col: 1, styleIndex: 0, value: { type: 'number' as const, number: i * 1.37 + 0.123 } }
    ));
    let asked = 0;
    const source: FindSheetCells = {
      *[Symbol.iterator]() {
        for (const c of cells) {
          const { text, alternates } = cellDisplayTexts(c, styles, null, false, 'en-US');
          yield {
            row: c.row, col: c.col, text,
            alternates: alternates && ((query?: string) => {
              const forms = [...alternates(query)];
              asked += forms.length;
              return forms;
            }),
          };
        }
      },
    };
    const c = new XlsxFindController(() => 1, () => 'S', () => Promise.resolve(source));
    const best = async (run: () => unknown): Promise<number> => {
      let fastest = Infinity;
      for (let i = 0; i < 3; i++) {
        const start = performance.now();
        await run();
        fastest = Math.min(fastest, performance.now() - start);
      }
      return fastest;
    };
    const formatting = await best(() => {
      for (const cell of cells) formatCellValueWithColor(cell, styles, null, false, undefined, 'en-US');
    });
    // A word is in no form of a number: none is produced.
    const word = await best(async () => expect(await c.find('zzz')).toEqual([]));
    expect(asked).toBe(0);
    expect(word).toBeLessThan(5 * formatting + 20);
    // A query a number could show reads the forms of every cell.
    const digits = await best(async () => expect(await c.find('777777')).toEqual([]));
    expect(asked).toBeGreaterThan(cells.length);
    expect(digits).toBeLessThan(8 * formatting + 20);
  }, 60_000);

  it('matches a text whose lowercase changes its length as the index does', async () => {
    // U+0130 lowercases to two code units: such a text and such a query are
    // left to the index, which folds them by code point.
    const c = controllerFor([{ name: 'S', cells: [cell(1, 1, '\u0130stanbul STAN'), cell(2, 1, 'plain')] }]);
    expect((await c.find('stan')).map((match) => match.text)).toEqual(['stan', 'STAN']);
    expect((await c.find('\u0130')).map((match) => match.location.ref)).toEqual(['A1']);
    expect(await c.find('STAN', { caseSensitive: true })).toHaveLength(1);
  });

  it('takes its turns of the host between cells that show nothing', async () => {
    const cells = Array.from({ length: 4096 }, (_, i) => cell(i + 1, 1, ''));
    let clock = 0;
    let pauses = 0;
    const c = new XlsxFindController(() => 1, () => 'S', () => Promise.resolve(cells), {
      now: () => (clock += 5),
      pause: async () => { pauses++; },
    });
    expect(await c.find('value')).toEqual([]);
    expect(pauses).toBeGreaterThan(2);
  });

  it('asks a number for its shorter forms only for a query they can contain', () => {
    const forms = (formatCode: string, query: string, number = 12345.678): string[] => [...cellDisplayTexts(
      { row: 1, col: 1, styleIndex: 0, value: { type: 'number', number } },
      makeStyles(formatCode), null, false, 'en-US',
    ).alternates?.(query) ?? []];
    expect(forms('General', 'total')).toEqual([]);
    expect(forms('General', '5.7')).toContain('12345.7');
    expect(forms('General', 'E+')).toContain('12345.7');
    // The literals of the section are in every form.
    expect(forms('"USD "General', 'usd 1e')).toContain('USD 1E+04');
    expect(forms('"USD "General', 'eur 1')).toEqual([]);
    expect(forms('General%', '57%')).toContain('1234568%');
    expect(forms('General;(General)', '(1', -12345.678)).toContain('(12346)');
    // No form is longer than the text: a longer query is not even read.
    expect(forms('General', '1'.repeat(10))).toEqual([]);
    expect(forms('General', '12345.678')).not.toEqual([]);
  });

  // The fold of a search is not the lowercase of each part: a sigma at the
  // end of a word and a character whose lowercase is longer fold by their
  // context, so a query with such characters is left to the search.
  it.each([
    ['General"\u0130\u03a3"', '46\u0130\u03c3', {}, '46\u0130\u03a3'],
    ['General"\u0130\u03a3"', '46\u0130\u03a3', { caseSensitive: true }, '46\u0130\u03a3'],
    ['"\u039f\u03a3"General"\u0391"', '\u03bf\u03c212346', {}, '\u039f\u03a312346'],
    ['"\u212a "General', 'k 12346', {}, '\u212a 12346'],
  ] as const)('finds a shorter form between literals a search folds by context (%s, %s)', async (formatCode, query, opts, found) => {
    const styles = makeStyles(formatCode);
    const number = { row: 1, col: 1, styleIndex: 0, value: { type: 'number' as const, number: 12345.678 } };
    const c = controllerFor([{ name: 'S', cells: [{ row: 1, col: 1, ...cellDisplayTexts(number, styles, null, false, 'en-US') }] }]);
    expect((await c.find(query, opts)).map((match) => match.text)).toEqual([found]);
  });

  it('keeps nothing of one question about the forms of a number for the next', () => {
    const forms = (formatCode: string, query: string): string[] => [...cellDisplayTexts(
      { row: 1, col: 1, styleIndex: 0, value: { type: 'number', number: 12345.678 } },
      makeStyles(formatCode), null, false, 'en-US',
    ).alternates?.(query) ?? []];
    // The same query, ruled in by one section's literals and out by the
    // next one's, in either order and after a question that was ruled out.
    expect(forms('General" kg"', 'kg')).not.toEqual([]);
    expect(forms('General" lb"', 'kg')).toEqual([]);
    expect(forms('General" kg"', 'kg')).not.toEqual([]);
    expect(forms('General" lb"', 'kb')).toEqual([]);
    expect(forms('General" kg"', 'b')).toEqual([]);
    expect(forms('General', 'kg')).toEqual([]);
  });

  it('answers a question about the forms of a number whatever became of another', () => {
    const alternates = (formatCode: string) => cellDisplayTexts(
      { row: 1, col: 1, styleIndex: 0, value: { type: 'number', number: 12345.678 } },
      makeStyles(formatCode), null, false, 'en-US',
    ).alternates!;
    // A query read through `charCodeAt`, which here fails or asks another
    // question at its second character.
    const query = (text: string, atSecond: () => void): string => new Proxy(new String(text), {
      get(target, key) {
        if (key === 'charCodeAt') return (i: number) => { if (i === 1) atSecond(); return text.charCodeAt(i); };
        const value = Reflect.get(target, key);
        return typeof value === 'function' ? value.bind(text) : value;
      },
    }) as unknown as string;
    // A question that fails after it noted a character it looks for.
    expect(() => [...alternates('General" lb"')(query('kg', () => { throw new Error('fault'); }))]).toThrow('fault');
    expect([...alternates('General" kg"')('kg')]).toContain('12346 kg');
    expect([...alternates('General" lb"')('kg')]).toEqual([]);
    // A question asked while another is being read.
    let inner: string[] | undefined;
    const outer = [...alternates('General" kg"')(query('kg', () => { inner = [...alternates('General" lb"')('kg')]; }))];
    expect(inner).toEqual([]);
    expect(outer).toContain('12346 kg');
    let innerFound: string[] | undefined;
    expect([...alternates('General" lb"')(query('kg', () => { innerFound = [...alternates('General" kg"')('kg')]; }))]).toEqual([]);
    expect(innerFound).toContain('12346 kg');
  });

  it('asks about a query between long literals in time linear in their length', () => {
    // A section of n literal characters whose last is the only one the
    // query is made of, and a query of n of it: every query character is a
    // literal, so nothing is ruled out early. 256 numbers each time.
    const ask = (n: number): number => {
      const styles = makeStyles(`General"${'q'.repeat(n - 1)}x"`);
      const asked = Array.from({ length: 256 }, (_, i) => cellDisplayTexts(
        { row: i + 1, col: 1, styleIndex: 0, value: { type: 'number' as const, number: i + 0.5 } }, styles, null, false, 'en-US',
      ).alternates!);
      const query = 'x'.repeat(n);
      let best = Infinity;
      for (let round = 0; round < 3; round++) {
        const start = performance.now();
        for (const alternates of asked) expect([...alternates(query)].length).toBeGreaterThan(0);
        best = Math.min(best, performance.now() - start);
      }
      return best;
    };
    // `General"…"` of the longest code that is read (1024 characters).
    ask(1015); // warm up
    const [small, , large] = [254, 508, 1015].map(ask);
    // Four times the literals: about four times the work, where a scan of
    // the literals per query character took sixteen times (and seconds).
    expect(large).toBeLessThan(8 * small + 50);
    expect(large).toBeLessThan(1500);
  });

  it('reads a query longer than any text in time independent of its length', async () => {
    const styles: Styles = {
      fonts: [], fills: [], borders: [], dxfs: [], numFmts: [],
      cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 49, alignH: null, alignV: null, wrapText: false }],
    };
    const cells = Array.from({ length: 2048 }, (_, i) => (
      { row: i + 1, col: 1, styleIndex: 0, value: { type: 'number' as const, number: i * 1.37 + 0.123 } }
    ));
    // The characters of the query read: each is asked for through a proxy of
    // the string the forms are asked with.
    let read = 0;
    const query = '1'.repeat(32_767);
    for (const cell of cells) {
      const counted = new Proxy(new String(query), {
        get(target, key) {
          if (typeof key === 'string' && /^\d+$/.test(key)) read++;
          const value = Reflect.get(target, key);
          return typeof value === 'function' ? value.bind(query) : value;
        },
      }) as unknown as string;
      expect([...cellDisplayTexts(cell, styles, null, false, 'en-US').alternates?.(counted) ?? []]).toEqual([]);
    }
    expect(read).toBe(0);
  });

  it('gives the host a turn while it matches a large sheet, and stops once replaced', async () => {
    const cells = Array.from({ length: 4096 }, (_, i) => cell(i + 1, 1, `value ${i}`));
    let clock = 0;
    let pauses = 0;
    let onPause = (): void => undefined;
    const c = new XlsxFindController(() => 1, () => 'S', () => Promise.resolve(cells), {
      // Every reading of the clock is 5 ms after the last.
      now: () => (clock += 5),
      pause: async () => {
        pauses++;
        onPause();
      },
    });
    expect(await c.find('value')).toHaveLength(4096);
    expect(pauses).toBeGreaterThan(2);
    expect(pauses).toBeLessThan(4096 / 256 + 1);
    // A search replaced during a turn of the host commits nothing.
    pauses = 0;
    onPause = () => c.invalidate();
    expect(await c.find('value')).toEqual([]);
    expect(pauses).toBe(1);
    expect(c.matches()).toEqual([]);
  });

  // A source that produces a cell's text as the search reads it, as the
  // viewer's does: formatting is part of what a search has to interrupt.
  function lazySheet(count: number): { source: FindSheetCells; formatted: () => number; released: () => number } {
    let formatted = 0;
    let released = 0;
    return {
      source: {
        *[Symbol.iterator]() {
          for (let i = 0; i < count; i++) {
            formatted++;
            yield cell(i + 1, 1, `value ${i}`);
          }
        },
        release: () => { released++; },
      },
      formatted: () => formatted,
      released: () => released,
    };
  }
  const steppingClock = (onPause: () => void) => ({
    now: (() => { let clock = 0; return () => (clock += 5); })(),
    pause: async () => onPause(),
  });

  it('stops formatting a sheet when a newer query replaces the search', async () => {
    const sheets = [lazySheet(100_000), lazySheet(100_000)];
    let opened = 0;
    let pauses = 0;
    let newer: Promise<unknown> | undefined;
    const c: XlsxFindController = new XlsxFindController(
      () => 1, () => 'S', () => Promise.resolve(sheets[opened++].source),
      steppingClock(() => {
        if (++pauses === 1) newer = c.find('value 7');
      }),
    );
    expect(await c.find('value')).toEqual([]);
    // The replaced search read up to its first turn of the host and no further.
    expect(sheets[0].formatted()).toBeLessThan(2_000);
    expect(sheets[0].released()).toBe(1);
    await newer;
    expect(sheets[1].formatted()).toBe(100_000);
    expect(sheets[1].released()).toBe(1);
    expect(c.matches()[0].location.ref).toBe('A8');
  });

  it('stops formatting a sheet when the search is cancelled, and releases it', async () => {
    const sheet = lazySheet(100_000);
    const c: XlsxFindController = new XlsxFindController(
      () => 1, () => 'S', () => Promise.resolve(sheet.source),
      steppingClock(() => c.invalidate()),
    );
    expect(await c.find('value')).toEqual([]);
    expect(sheet.formatted()).toBeLessThan(2_000);
    expect(sheet.released()).toBe(1);
    expect(c.matches()).toEqual([]);
  });

  it('releases a sheet whose search was replaced before reading it, or failed in it', async () => {
    const unread = lazySheet(10);
    let open: (source: FindSheetCells) => void = () => undefined;
    const c = new XlsxFindController(
      () => 1, () => 'S', () => new Promise<FindSheetCells>((resolve) => { open = resolve; }),
    );
    const stale = c.find('value');
    c.invalidate();
    open(unread.source);
    expect(await stale).toEqual([]);
    expect([unread.formatted(), unread.released()]).toEqual([0, 1]);

    let released = 0;
    const failing = new XlsxFindController(() => 1, () => 'S', () => Promise.resolve({
      *[Symbol.iterator](): Iterator<FindCell> {
        yield cell(1, 1, 'value');
        throw new Error('worksheet unreadable');
      },
      release: () => { released++; },
    }));
    await expect(failing.find('value')).rejects.toThrow('worksheet unreadable');
    expect(released).toBe(1);
  });
});
