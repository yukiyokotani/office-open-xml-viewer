import { describe, expect, it } from 'vitest';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import type { ParagraphLayout, TableLayout } from './layout/types.js';
import type { DocxDocumentModel, SectionProps } from './types';

// WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY in whole documents. Every line is
// 10pt high and the body band holds 200pt.
const FACES: Record<string, ResolvedFontMetric> = { 'row face': {
  family: 'Row Face', requestedFamily: 'Row Face', sourceIdentity: 'test-resource:row', farEastCodePage: false,
  lineHeightRatio: 1, designAscentRatio: 0.8, designDescentRatio: 0.2,
} };
const SECTION = {
  pageWidth: 300, pageHeight: 240, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;
const NO_BORDERS = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
const run = (value: string, extra: object = {}) => ({
  type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize: 10, color: null, fontFamily: 'Row Face', isLink: false, background: null,
  vertAlign: null, hyperlink: null, ...extra,
});
const para = (value: string, extra: readonly object[] = []) => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
  runs: [run(value), ...extra], defaultFontSize: 10, defaultFontFamily: 'Row Face', widowControl: false,
});
const paras = (name: string, count: number) => Array.from({ length: count }, (_, index) => para(`${name}${index + 1}`));
const cell = (content: readonly object[]) => ({
  content, colSpan: 1, vMerge: null, borders: NO_BORDERS, background: null, vAlign: 'top', widthPt: 100,
});
const row = (contents: readonly (readonly object[])[], minimumPt?: number, isHeader = false) => ({
  cells: contents.map(cell), rowHeight: minimumPt ?? null, rowHeightRule: minimumPt ? 'atLeast' : 'auto', isHeader,
});
const table = (...rows: ReturnType<typeof row>[]) => ({
  type: 'table', colWidths: rows[0]!.cells.map(() => 100), rows, borders: NO_BORDERS,
  cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0, jc: 'left',
});
type Block = ParagraphLayout | TableLayout;
const textOf = (block: Block): string[] => (block.kind === 'table'
  ? block.rows.flatMap((item) => item.cells.flatMap((entry) => entry.blocks.flatMap((child) => textOf(child.layout as Block))))
  : block.lines.map((line) => line.placements.map((item) => (item.kind === 'text' ? item.text : '')).join('')));
const NO_STORY = { default: null, first: null, even: null };
const layout = (
  body: readonly object[], compatibilityMode: number, footnotes: readonly object[] = [], options: object = {},
  section: object = {},
) => {
  const model = {
    body, section: { ...SECTION, ...section }, headers: NO_STORY, footers: NO_STORY, footnotes, endnotes: [], fontFamilyClasses: {},
    settings: { compatibilityMode },
  } as unknown as DocxDocumentModel;
  return layoutDocument(model, createLayoutServices(model, { measureContext: canvas(), localMetrics: FACES, ...options }),
    { currentDateMs: 0 });
};
const pagesOf = (body: readonly object[], mode: number) => layout(body, mode).pages
  .map((page) => page.layers.body.flatMap((node) => textOf(node as Block)));

describe('a row whose minimum height does not fit the rest of the page', () => {
  const lead = paras('p', 15);
  const lines = paras('l', 7);
  const six = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_, index) => `l${index + from}`);

  it.each([12, 14, 15])('moves where it is longer than a page too (mode %d)', (mode) => {
    const long = (minimumPt: number) => pagesOf([...paras('p', 16), table(row([paras('a', 25)], minimumPt))], mode);
    expect(long(60).map((page) => page.length)).toEqual([16, 20, 5]);
    expect(long(30).map((page) => page.length)).toEqual([20, 20, 1]);
    // The first page of the document, and a row above it in the table.
    expect(pagesOf([table(row([paras('a', 25)], 60))], mode).map((page) => page.length)).toEqual([20, 5]);
    expect(pagesOf([...paras('p', 15), table(row([paras('h', 1)]), row([paras('a', 25)], 60))], mode)
      .map((page) => page.length)).toEqual([16, 20, 5]);
  });

  it.each([14, 15])('holds for each part of a row that is cut (mode %d)', (mode) => {
    const parts = (rowOf: ReturnType<typeof row>, before = 14) => layout([...paras('p', before), table(rowOf), para('z')], mode).pages
      .flatMap((page) => page.layers.body.filter((node) => node.kind === 'table')
        .map((node) => (node as TableLayout).rows[0]!.heightPt));
    // 60pt left: six lines, then one; four lines fill neither part of 50pt.
    expect(parts(row([lines], 50))).toEqual([60, 50]);
    expect(parts(row([lines]))).toEqual([60, 10]);
    // A part longer than the minimum keeps its own height.
    expect(parts(row([paras('l', 16)], 50))).toEqual([60, 100]);
    // A cell at the bottom is aligned in the first part only.
    const bottom = row([lines, [para('b')]], 50);
    const shifts = layout([...paras('p', 14), table({ ...bottom, cells: bottom.cells.map((entry) => ({ ...entry, vAlign: 'bottom' })) })], mode)
      .pages.map((page) => (page.layers.body.at(-1) as TableLayout).rows[0]!.cells
        .map((entry) => entry.blockShiftPt ?? 0));
    expect(shifts).toEqual([[0, 50], [0, 0]]);
  });

  it('takes the first header rows along in compatibility mode 15 only', () => {
    const body = [...lead, table(row([[para('h')]], undefined, true), row([lines], 60)), para('z')];
    const above = lead.map((_, index) => `p${index + 1}`);
    expect(pagesOf(body, 15)).toEqual([above, ['h', ...six(1, 7), 'z']]);
    for (const mode of [12, 14]) expect(pagesOf(body, mode)).toEqual([[...above, 'h'], ['h', ...six(1, 7), 'z']]);
  });

  it.each([
    ['longer than a page', 25, 60, 15, 19],
    ['of automatic height', 7, undefined, 19, 7],
  ] as const)('takes them along above a row %s too', (_, count, minimumPt, before, first) => {
    const pages = (repeated: readonly boolean[], mode: number) => pagesOf([
      ...paras('p', before),
      table(...repeated.map((value, index) => row([[para(`h${index + 1}`)]], undefined, value)), row([paras('a', count)], minimumPt)),
    ], mode).slice(0, 2).map((page) => [page.filter((text) => text[0] === 'h').join(), page.filter((text) => text[0] === 'a').length]);
    expect(pages([true], 15)).toEqual([['', 0], ['h1', first]]);
    for (const mode of [12, 14]) expect(pages([true], mode)).toEqual([['h1', 0], ['h1', first]]);
    // A row that is not repeated stays, and so does a header row above it.
    expect(pages([false], 15)).toEqual([['h1', 0], ['', minimumPt ? 20 : first]]);
    if (minimumPt) expect(pages([true, false], 15)).toEqual([['h1,h2', 0], ['h1', first]]);
  });

  it('moves them once where no page holds them and the minimum of the row', () => {
    const body = [...paras('p', 5), table(row([[para('h')]], 80, true), row([paras('a', 5)], 150))];
    expect(pagesOf(body, 15)).toEqual([['p1', 'p2', 'p3', 'p4', 'p5'], ['h'], ['a1', 'a2', 'a3', 'a4', 'a5']]);
  });

  it('holds the row around its table in mode 15 and is cut before it', () => {
    const body = [...lead, table(row([[para('a')], [table(row([lines], 60)), para('e')]])), para('z')];
    const above = lead.map((_, index) => `p${index + 1}`);
    expect(pagesOf(body, 15)).toEqual([above, ['a', ...six(1, 7), 'e', 'z']]);
    for (const mode of [12, 14]) {
      expect(pagesOf(body, mode)).toEqual([[...above, 'a', ...six(1, 5)], [...six(6, 7), 'e', 'z']]);
    }
  });

  describe('kept with the next paragraph', () => {
    const kept = (value: string) => ({ ...para(value), keepNext: true });
    const starts = (body: readonly object[], mode = 15) => pagesOf(body, mode)
      .map((page) => [...new Set(page.map((text) => text[0]))].map((name) => name + page.filter((text) => text[0] === name).length).join());

    it.each([12, 14, 15])('leaves a heading above the lines of the first row that fit (mode %d)', (mode) => {
      const after = (left: number, ...rows: ReturnType<typeof row>[]) => starts([...paras('p', 19 - left / 10), kept('k'), table(...rows)], mode);
      const six = [paras('l', 6)];
      expect(after(10, row(six))).toEqual(['p18,k1,l1', 'l5']);
      expect(after(0, row(six))).toEqual(['p19', 'k1,l6']);
      expect(after(50, row(six, 60))).toEqual(['p14', 'k1,l6']);
      expect(after(60, row([paras('l', 8)], 60))).toEqual(['p13,k1,l6', 'l2']);
      expect(after(50, { ...row(six), cantSplit: true } as ReturnType<typeof row>)).toEqual(['p14', 'k1,l6']);
      expect(after(0, row([paras('l', 25)]))).toEqual(['p19', 'k1,l19', 'l6']);
      const header = after(10, row([[para('h')]], undefined, true), row(six));
      expect(header).toEqual(mode === 15 ? ['p18', 'k1,h1,l6'] : ['p18,k1,h1', 'h1,l6']);
    });

    it.each([12, 14, 15])('moves rows whose first paragraph is kept with the next row (mode %d)', (mode) => {
      const first = [kept('a1'), ...paras('b', 5)];
      const rows = (left: number, ...items: ReturnType<typeof row>[]) => starts([...paras('p', 20 - left / 10), table(...items)], mode);
      const next = row([paras('n', 2)]);
      expect(rows(40, row([first]), next)).toEqual(['p16', 'a1,b5,n2']);
      expect(rows(60, row([first]), next)).toEqual(['p14', 'a1,b5,n2']);
      expect(rows(70, row([first]), next)).toEqual(['p13,a1,b5,n1', 'n1']);
      // Another paragraph of the row does not keep it.
      expect(rows(40, row([[para('a1'), ...paras('b', 4), kept('b5')]]), next)).toEqual(['p16,a1,b3', 'b2,n2']);
      expect(rows(40, row([[para('a1'), ...paras('b', 5)], [kept('c')]]), next)).toEqual(['p16,a1,b3,c1', 'b2,n2']);
      // The row above them stays; so do rows that start a page.
      expect(rows(60, row([[para('o')]]), row([first]), next)).toEqual(['p14,o1', 'a1,b5,n2']);
      expect(rows(40, row([[kept('a1'), ...paras('b', 24)]]), next)).toEqual(['p16', 'a1,b19', 'b5,n2']);
    });

    it('does not move rows from the top of a column for the note of the next row', () => {
      const noteRef = run('', { noteRef: { kind: 'footnote', id: 'n1' }, vertAlign: 'super' });
      const notes = [{ id: 'n1', text: '', content: paras('f', 4) }];
      const rows = table(row([[kept('a')]], 90, true), row([[kept('b'), ...paras('c', 3), para('d', [noteRef])]], 80), row([paras('e', 9)]));
      const section = { columns: { count: 2, spacePt: 20, equalWidth: true, cols: [] } };
      const { pages } = layout([...paras('p', 12), rows, para('z')], 12, notes, { allowFootnoteContinuation: true }, section);
      const texts = pages.flatMap((page) => page.layers.body.flatMap((node) => textOf(node as Block))).filter((text) => text !== 'a');
      expect(texts).toEqual([...paras('p', 12).map((_, index) => `p${index + 1}`), 'b', 'c1', 'c2', 'c3', 'd1',
        ...Array.from({ length: 9 }, (_, index) => `e${index + 1}`), 'z']);
    });

    it('moves the last rows, and the heading above them, with the text after the table', () => {
      const last = table(row([[para('o')]]), row([[kept('a'), ...paras('b', 2)]]));
      expect(starts([...paras('p', 16), last, para('z')])).toEqual(['p16,o1', 'a1,b2,z1']);
      expect(starts([...paras('p', 15), last, para('z')])).toEqual(['p15,o1,a1,b2,z1']);
      const whole = table(row([[kept('a'), ...paras('b', 2)]]));
      expect(starts([...paras('p', 16), kept('k'), whole, para('z')])).toEqual(['p16', 'k1,a1,b2,z1']);
      expect(starts([...paras('p', 16), kept('k'), whole])).toEqual(['p16,k1,a1,b2']);
    });

    it.each([12, 14, 15])('does not part headings that start a page (mode %d)', (mode) => {
      const heads = (count: number) => Array.from({ length: count }, () => kept('h'));
      const rows = (count: number, last = true) => table(...Array.from({ length: count }, (_, index) => row([[last || index < count - 1 ? kept('a') : para('a')]])));
      // Rows that do not fit below the headings leave them in mode 15 and are cut there before it.
      const below = (count: number, left: number, last: string) => mode === 15 ? [`h${count}`, 'a20', `a2,${last}`] : [`h${count},a${left}`, `a${22 - left},${last}`];
      expect(starts([...heads(1), rows(22), para('z')], mode)).toEqual(below(1, 19, 'z1'));
      expect(starts([...heads(2), rows(22), para('z')], mode)).toEqual(below(2, 18, 'z1'));
      expect(starts([...heads(3), rows(22), para('z')], mode)).toEqual(below(3, 17, 'z1'));
      expect(starts([...heads(2), rows(22, false), para('z')], mode)).toEqual(below(2, 18, 'z1'));
      expect(starts([...paras('p', 5), ...heads(2), rows(22), para('z')], mode)).toEqual(['p5', ...below(2, 18, 'z1')]);
      expect(starts([...heads(2), rows(19), para('z')], mode)).toEqual(mode === 15 ? ['h2', 'a19,z1'] : ['h2,a18', 'a1,z1']);
      expect(starts([...heads(2), rows(18), para('z')], mode)).toEqual(['h2,a18', 'z1']);
      expect(starts([...paras('p', 5), ...heads(2), rows(17), para('z')], mode)).toEqual(['p5', 'h2,a17,z1']);
    });

    const twoColumns = { count: 2, spacePt: 20, equalWidth: true, cols: [] };
    const inColumns = (body: readonly object[], mode: number, section: object) => layout(body, mode, [], {}, section).pages
      .map((page) => [0, 1].map((column) => {
        const texts = page.layers.body.filter((node) => (node.flowBounds.xPt < 150 ? 0 : 1) === column).flatMap((node) => textOf(node as Block));
        return [...new Set(texts)].map((text) => `${text}${texts.filter((other) => other === text).length}`).join();
      }));
    const lines = (count: number, text = 'p') => Array.from({ length: count }, () => para(text));
    const rows = (count: number, keptCount = count) => table(...Array.from({ length: count }, (_, index) => row([[index < keptCount ? kept('a') : para('a')]])));

    it.each([12, 14, 15])('keeps rows together in columns of equal height before a continuous section (mode %d)', (mode) => {
      const columns = (...body: readonly object[]) => inColumns([...body, { type: 'sectionBreak', kind: 'nextPage', columns: twoColumns }, para('u')],
        mode, { sectionStart: 'continuous' });
      expect(columns(rows(6), ...lines(4, 'q'))).toEqual([['a6,q1,u1', 'q3']]);
      expect(columns(kept('h'), rows(6), ...lines(4, 'q'))).toEqual([['h1,a6,q1,u1', 'q3']]);
      expect(columns(rows(6, 2), ...lines(4, 'q'))).toEqual([['a5,u1', 'a1,q4']]);
      // Rows longer than a column are cut before mode 15.
      if (mode < 15) expect(columns(rows(26), ...lines(4, 'q'))).toEqual([['a15,u1', 'a11,q4']]);
    });

    it.each([12, 14, 15])('keeps headings and rows longer than a column together on a page in two columns (mode %d)', (mode) => {
      const columns = (body: readonly object[]) => inColumns(body, mode, { columns: twoColumns });
      const heads = [kept('h'), kept('h')];
      // Mode 15 leaves the other columns empty; earlier modes go on there.
      expect(columns([...lines(5), ...heads, rows(30), para('z')])).toEqual(mode === 15
        ? [['p5', ''], ['h2', ''], ['a20', ''], ['a10,z1', '']] : [['p5', 'h2,a18'], ['a12,z1', '']]);
      expect(columns([...lines(5), rows(30), para('z')])).toEqual(mode === 15
        ? [['p5', ''], ['a20', ''], ['a10,z1', '']] : [['p5', 'a20'], ['a10,z1', '']]);
      expect(columns([rows(45), para('z')])).toEqual(mode === 15
        ? [['a20', ''], ['a20', ''], ['a5,z1', '']] : [['a20', 'a20'], ['a5,z1', '']]);
      // What one column holds moves to the next one in every mode.
      expect(columns([...lines(5), ...heads, rows(17), para('z')])).toEqual([['p5', 'h2,a17,z1']]);
      expect(columns([...lines(5), ...heads, rows(30, 15), para('z')])).toEqual([['p5', 'h2,a18'], ['a12,z1', '']]);
    });

    it.each([12, 14, 15])('moves headings and tables that are all kept only where one page holds them (mode %d)', (mode) => {
      const units = (count: number) => Array.from({ length: count }, () => [kept('k'), table(row([[kept('a')]]), row([[kept('b')]]))]).flat();
      expect(starts([...paras('p', 16), ...units(2), para('z')], mode)).toEqual(['p16', 'k2,a2,b2,z1']);
      expect(starts([...paras('p', 13), ...units(2), para('z')], mode)).toEqual(['p13,k2,a2,b2,z1']);
      expect(starts([...paras('p', 16), ...units(2)], mode)).toEqual(['p16', 'k2,a2,b2']);
      // Thirty paragraphs alone fill the page (WORD_LONG_KEEP_NEXT_RUN); with
      // tables, the part that one page holds moves there.
      expect(starts([...Array.from({ length: 30 }, () => kept('k')), para('z')], mode)).toEqual(['k20', 'k10,z1']);
      expect(starts([...units(10), para('z')], mode)).toEqual(['k4,a4,b4', 'k6,a6,b6,z1']);
      expect(starts([...units(20), para('z')], mode)).toEqual(['k6,a6,b6', 'k6,a6,b6', 'k2,a2,b2', 'k6,a6,b6,z1']);
    });
  });

  // The row fits the page and its minimum does too, but not beside the note.
  it.each([[0], [1]])('is cut above the note it refers to on a page of its own (%d rows before it)', (before) => {
    const noteRef = run('', { noteRef: { kind: 'footnote', id: 'n1' }, vertAlign: 'super' });
    const body = [table(
      ...Array.from({ length: before }, (_, index) => row([[para(`q${index + 1}`)]])),
      row([[para('l1', [noteRef]), ...paras('m', 18)]], 180),
    )];
    const { pages } = layout(body, 15, [{ id: 'n1', text: '', content: paras('n', 4) }]);
    const lines = pages.flatMap((page) => page.layers.body.flatMap((node) => textOf(node as Block)));
    expect(lines).toHaveLength(before + 19);
    const owner = pages[before]!;
    expect(owner.layers.notes.length).toBeGreaterThan(0);
    const bottom = Math.max(...owner.layers.body.map((node) => node.flowBounds.yPt + node.flowBounds.heightPt));
    const noteTop = Math.min(...owner.layers.notes.map((node) => node.flowBounds.yPt));
    expect(bottom).toBeLessThanOrEqual(noteTop + 1e-6);
    expect(Math.max(...owner.layers.notes.map((node) => node.flowBounds.yPt + node.flowBounds.heightPt)))
      .toBeLessThanOrEqual(220 + 1e-6);
  });

  // WORD_ROW_FOOTNOTE_START
  describe('beside the start of the note it refers to', () => {
    const noteRef = run('', { noteRef: { kind: 'footnote', id: 'n1' }, vertAlign: 'super' });
    // A row of nine lines and a 60pt minimum, `leftPt` above the end of the page, with an eight-line note
    // below a separator of 6pt: per page, the lines of the row and of the note.
    const pages = (leftPt: number, mode: number, refLine = 1, noteLines = 8) => {
      const content = paras('l', 9).map((entry, index) => (
        index + 1 === refLine ? { ...entry, runs: [...entry.runs, noteRef] } : entry));
      return layout([...paras('p', 20 - leftPt / 10), table(row([content], 60)), para('z')], mode,
        [{ id: 'n1', text: '', content: paras('n', noteLines) }], { allowFootnoteContinuation: true }).pages.map((page) => {
        const lines = page.layers.body.flatMap((node) => textOf(node as Block)).filter((value) => value.startsWith('l'));
        return [lines.length, Math.max(0, page.layers.notes.reduce((sum, node) => sum + node.flowBounds.heightPt, -6) / 10)];
      });
    };

    it('is cut at its minimum in compatibility mode 15, and the note goes on below', () => {
      expect(pages(100, 15)).toEqual([[6, 3], [3, 5]]);
      expect(pages(80, 15)).toEqual([[6, 1], [3, 7]]);
    });

    // A row of three lines and a 60pt minimum, 0 or 2 rows of a line above it.
    it.each([[0, 4], [2, 3]])('keeps a bordered row whose text ends above its minimum, and the note goes on below (%d rows above)', (above, first) => {
      const line = { width: 2, color: null, style: 'single' };
      const borders = { top: line, bottom: line, left: line, right: line, insideH: line, insideV: line };
      const content = paras('l', 3).map((entry, index) => (index ? entry : { ...entry, runs: [...entry.runs, noteRef] }));
      const result = (leftPt: number) => {
        const { pages: laid } = layout([...paras('p', 20 - above - leftPt / 10),
          { ...table(...paras('q', above).map((entry) => row([[entry]])), row([content], 60)), borders }, para('z')], 15,
        [{ id: 'n1', text: '', content: paras('n', 8) }], { allowFootnoteContinuation: true });
        return laid.map((page) => [page.layers.body.flatMap((node) => textOf(node as Block)).filter((value) => value.startsWith('l')).length,
          Math.max(0, page.layers.notes.reduce((sum, node) => sum + node.flowBounds.heightPt, -6) / 10)]);
      };
      expect(result(110)).toEqual([[3, first], [0, 8 - first]]);
      expect(result(70)).toEqual([[0, 0], [3, 8]]);
      // Only without the borders of the rows is there room for the whole note.
      if (above) expect(result(150)).toEqual([[3, 7], [0, 1]]);
    });

    // Per page, the lines of the rows and the end of the lowest note; the page ends at 220pt.
    const shape = (body: readonly object[], notes: readonly object[], section = {}) => layout(body, 15, notes,
      { allowFootnoteContinuation: true }, section).pages.map((page) => [
      page.layers.body.flatMap((node) => textOf(node as Block)).filter((value) => value.startsWith('l')).length,
      Math.max(0, ...page.layers.notes.map((node) => node.flowBounds.yPt + node.flowBounds.heightPt))]);
    const referring = (id: string) => run('', { noteRef: { kind: 'footnote', id }, vertAlign: 'super' });

    it('fills the page with the lines of a row and the note of each', () => {
      const content = paras('l', 18).map((entry, index) => ({ ...entry, runs: [...entry.runs, referring(`n${index + 1}`)] }));
      expect(shape([table(row([content], 180))],
        content.map((_, index) => ({ id: `n${index + 1}`, text: '', content: [para('n')] })))).toEqual([[9, 220], [9, 220]]);
    });

    it('keeps the notes of two rows on the page', () => {
      const rows = [1, 2].map((id) => row([[para('l', [referring(`n${id}`)])]], 90));
      const notes = [1, 2].map((id) => ({ id: `n${id}`, text: '', content: paras('n', 15) }));
      expect(shape([table(...rows)], notes)).toEqual([[1, 220], [1, 220], [0, 220]]);
    });

    it.each([0, 3])('cuts a row of a page in two columns where its notes leave less than its minimum (%d lines above)', (above) => {
      const content = paras('l', 12).map((entry, index) => (
        index % 6 ? entry : { ...entry, runs: [...entry.runs, referring(`n${index / 6 + 1}`)] }));
      const notes = [1, 2].map((id) => ({ id: `n${id}`, text: '', content: paras('n', 25) }));
      const columns = { count: 2, spacePt: 10, equalWidth: true, cols: [] };
      expect(shape([...paras('p', above), table(row([content], 180))], notes, { columns }))
        .toEqual([...above ? [[0, 0]] : [], [8, 220], [4, 220]]);
    });

    describe('on a page in two columns', () => {
      const columns = { count: 2, spacePt: 10, equalWidth: true, cols: [] };
      /** `count` rows of `size` lines, each with notes of `noteLines` lines at the lines `refs`. */
      const rowsWithNotes = (count: number, size: number, refs: readonly number[], noteLines: number, minimumPt?: number) => {
        const ids = (index: number) => refs.map((_, at) => `n${index * refs.length + at + 1}`);
        return {
          rows: Array.from({ length: count }, (_, index) => row([paras('l', size).map((entry, line) => ({
            ...entry, runs: [...entry.runs, ...refs.flatMap((ref, at) => (ref === line ? [referring(ids(index)[at]!)] : []))],
          }))], minimumPt)),
          notes: Array.from({ length: count }, (_, index) => ids(index)).flat()
            .map((id) => ({ id, text: '', content: paras('n', noteLines) })),
        };
      };

      it('keeps every reference and its note where the balanced notes leave the rows other room', () => {
        const { rows, notes } = rowsWithNotes(2, 3, [0, 1], 3);
        expect(shape([...paras('p', 16), table(...rows)], notes, { columns })).toEqual([[4, 220], [2, 220]]);
      });

      it('places the rows whose notes fit, and the next rows with theirs on the next page', () => {
        const { rows, notes } = rowsWithNotes(6, 6, [0, 1, 2], 3);
        expect(shape([table(...rows)], notes, { columns })).toEqual([[13, 220], [14, 220], [9, 220]]);
      });

      it.each([0, 5])('goes on after each line whose notes fill the page (%d lines above)', (above) => {
        const { rows, notes } = rowsWithNotes(2, 4, [0, 1, 2, 3], 20, 80);
        expect(shape([...paras('p', above), table(...rows)], notes, { columns }))
          .toEqual([...above ? [[0, 0]] : [], [2, 220], [2, 220], [2, 220], [2, 220], [0, 220]]);
      });
    });

    it('leaves the note of a row before it whole', () => {
      const first = para('q', [noteRef]);
      const result = layout([...paras('p', 8), table(row([[first]]), row([paras('l', 9)], 60)), para('z')], 15,
        [{ id: 'n1', text: '', content: paras('n', 5) }], { allowFootnoteContinuation: true });
      expect(result.pages[0]!.layers.notes.reduce((sum, node) => sum + node.flowBounds.heightPt, 0)).toBeCloseTo(56, 6);
      expect(result.pages[0]!.layers.body.flatMap((node) => textOf(node as Block)).at(-1)).toBe('q1');
    });

    it('moves where not one line of the note fits beside its minimum', () => {
      expect(pages(70, 15)).toEqual([[0, 0], [9, 8]]);
    });

    it('moves before mode 15 unless the whole note fits beside its minimum', () => {
      for (const mode of [12, 14]) {
        expect(pages(100, mode)).toEqual([[0, 0], [9, 8]]);
        expect(pages(110, mode, 1, 4)).toEqual([[6, 4], [3, 0]]);
      }
    });

    it.each([12, 14, 15])('starts the note of a reference that follows its minimum, or is cut above it (mode %d)', (mode) => {
      expect(pages(100, mode, 8)).toEqual([[8, 1], [1, 7]]);
      expect(pages(90, mode, 8)).toEqual([[7, 0], [2, 8]]);
    });

    describe('without a minimum height that decides it', () => {
      const edge = { width: 1, color: null, style: 'single' };
      const ruled = { top: edge, bottom: edge, left: edge, right: edge, insideH: edge, insideV: edge };
      /** Per page, the lines of the rows and of the notes, `leftPt` above the end of the page. Each row: its
       * lines, the lines that refer to a note, more of the row. The first note has `noteLines[0]` lines, and so on. */
      const kept = (leftPt: number, mode: number, rows: readonly (readonly [number, readonly number[], object?])[],
        noteLines: readonly number[], more: object = {}, section: object = {}) => {
        let id = 0;
        const body = table(...rows.map(([size, refs, more]) => ({ ...row([paras('l', size).map((entry, index) => (refs.includes(index + 1)
          ? { ...entry, runs: [...entry.runs, referring(`n${++id}`)] } : entry))]), ...more })));
        const { pages: laid } = layout([...paras('p', 20 - Math.ceil(leftPt / 10)), { ...body, ...more }, para('z')], mode,
          noteLines.map((count, index) => ({ id: `n${index + 1}`, text: '', content: paras('n', count) })), { allowFootnoteContinuation: true }, section);
        return laid.map((page) => [page.layers.body.flatMap((node) => textOf(node as Block)).filter((value) => value.startsWith('l')).length,
          Math.max(0, page.layers.notes.reduce((sum, node) => sum + node.flowBounds.heightPt, -6) / 10)]);
      };

      it.each([14, 15])('keeps the line of the reference, and its note takes the rest of the page (mode %d)', (mode) => {
        expect(kept(70, mode, [[1, [1]], [1, []], [1, []]], [8])).toEqual([[1, 5], [2, 3]]);
        expect(kept(70, mode, [[5, [3]], [1, []]], [8])).toEqual([[3, 3], [3, 5]]);
      });

      it.each([14, 15])('keeps a row that is not cut whole (mode %d)', (mode) => {
        expect(kept(80, mode, [[5, [1], { cantSplit: true }], [1, []]], [8])).toEqual([[5, 2], [1, 6]]);
        expect(kept(50, mode, [[5, [1], { cantSplit: true }], [1, []]], [8])).toEqual([[0, 0], [6, 8]]);
      });

      it('keeps a header row alone before mode 15, and then with the first line of the next row', () => {
        const rows = [[1, [1], { isHeader: true }], [4, []], [1, []]] as const;
        expect(kept(70, 14, rows, [8])[0]).toEqual([1, 5]);
        expect(kept(70, 15, rows, [8])[0]).toEqual([2, 4]);
      });

      it('leaves the lines above a reference whose note cannot start', () => {
        expect(kept(50, 15, [[5, [5]], [1, []]], [8])).toEqual([[4, 0], [2, 8]]);
        expect(kept(50, 14, [[5, [5]], [1, []]], [8])).toEqual([[4, 0], [2, 8]]);
        // The rule below the cut row has no room beside the last of them before mode 15.
        expect(kept(50, 15, [[5, [4]], [1, []]], [8], { borders: ruled })).toEqual([[3, 0], [3, 8]]);
        expect(kept(50, 14, [[5, [4]], [1, []]], [8], { borders: ruled })).toEqual([[2, 0], [4, 8]]);
      });

      it.each([12, 14, 15])('cuts a row beside an upright cell like any other row (mode %d)', (mode) => {
        const upright = { ...cell([para('u1 u2')]), textDirection: 'btLr' };
        const pages = (left: number, count: number, refs: readonly number[], noteLines: readonly number[]) => {
          const lines = paras('l', count).map((entry, index) => (refs.includes(index + 1)
            ? { ...entry, runs: [...entry.runs, referring(`n${refs.indexOf(index + 1) + 1}`)] } : entry));
          const { pages: laid } = layout([...paras('p', 20 - left / 10), table({ ...row([lines]), cells: [upright, cell(lines)] }), para('z')], mode,
            noteLines.map((size, index) => ({ id: `n${index + 1}`, text: '', content: paras('n', size) })), { allowFootnoteContinuation: true });
          const texts = laid.map((page) => page.layers.body.flatMap((node) => textOf(node as Block)));
          expect(texts.flat().filter((text) => text.startsWith('u')).join(' ')).toBe('u1 u2');
          return texts.map((page) => page.filter((text) => text.startsWith('l')).length);
        };
        expect(pages(110, 6, [3], [8])).toEqual([3, 3]);
        // The next page has to cut the row too: this one is not left empty.
        expect(pages(180, 23, [2, 14], [2, 9])[0]).toBeGreaterThan(12);
      });

      it.each([14, 15])('cuts a row that starts a page above its second reference (mode %d)', (mode) => {
        // No page holds the first note, and the row does not go below its minimum height for it.
        expect(kept(200, mode, [[25, [1, 3], { rowHeight: 60, rowHeightRule: 'atLeast' }], [1, []]], [22, 3])[0]).toEqual([2, 17]);
      });

      it('is not cut below what the whole notes above the cut leave', () => {
        const at = (name: string, count: number, notes: Readonly<Record<number, string>>) => paras(name, count).map((entry, index) => (
          notes[index + 1] ? { ...entry, runs: [...entry.runs, run('', { noteRef: { kind: 'footnote', id: notes[index + 1] }, vertAlign: 'super' })] } : entry));
        const cells = [{ ...cell(at('l', 11, { 5: 'n1' })), vAlign: 'center' },
          { ...cell(at('l', 9, { 2: 'n2', 9: 'n3' })), vAlign: 'bottom' }, cell(paras('l', 7))];
        const { pages: laid } = layout([...paras('p', 15), table({ ...row([[]], 90), cells }), para('z')], 15,
          [9, 4, 1].map((count, index) => ({ id: `n${index + 1}`, text: '', content: paras('n', count) })), { allowFootnoteContinuation: true });
        expect(laid.map((page) => page.layers.body.flatMap((node) => textOf(node as Block)).filter((text) => text.startsWith('l')).length))
          .toEqual([0, 18, 9]);
      });

      it('keeps a line before mode 15 also where its note starts on the next page', () => {
        // The note of the line above it takes the room: Windows Word, mode 14, 17 cases.
        expect(kept(40, 14, [[1, [1]], [1, [1]], [1, []]], [1, 8])).toEqual([[2, 1], [1, 8]]);
        expect(kept(50, 14, [[5, [1, 3]], [1, []]], [1, 8])).toEqual([[3, 1], [3, 8]]);
        expect(kept(40, 15, [[1, [1]], [1, [1]], [1, []]], [1, 8])[0]).toEqual([1, 1]);
        // Also in a table that starts the page.
        expect(kept(200, 15, [[22, [10, 13]]], [6, 3])[0]).toEqual([12, 6]);
        expect(kept(200, 14, [[22, [10, 13]]], [6, 3])[0]).toEqual([13, 6]);
      });

      it.each([14, 15])('starts the note where the rule of the cut takes its last line (mode %d)', (mode) => {
        const rows = Array.from({ length: 12 }, (_, index) => [1, index === 3 ? [1] : []] as const);
        expect(kept(200, mode, rows, [15], { borders: ruled })[0]).toEqual([4, 14]);
      });

      it('keeps the line of the left cell and moves the note of a line above it in the right one', () => {
        // Windows Word, modes 12 to 15: the notes come in the order of the cells.
        const at = (name: string, line: number, id: string) => paras(name, 8).map((entry, index) => (
          index + 1 === line ? { ...entry, runs: [...entry.runs, referring(id)] } : entry));
        const { pages: laid } = layout([...paras('p', 9), table(row([at('l', 5, 'n1'), at('r', 1, 'n2')])), para('z')], 14,
          [14, 3].map((count, index) => ({ id: `n${index + 1}`, text: '', content: paras('n', count) })), { allowFootnoteContinuation: true });
        expect(laid.map((page) => page.layers.body.flatMap((node) => textOf(node as Block)).filter((text) => text.startsWith('l')).length))
          .toEqual([5, 3]);
      });

      it.each([12, 14, 15])('moves an exact row whose reference is hidden as a whole (mode %d)', (mode) => {
        // The row shows six of its nine lines; the note does not fit beside it.
        const rows = [...Array.from({ length: 10 }, () => [1, []] as const),
          [9, [9], { rowHeight: 60, rowHeightRule: 'exact' }], [1, []]] as const;
        expect(kept(170, mode, rows, [8])[0]).toEqual([10, 0]);
        // The row would fit without its note: the rule below the last row above has no room before mode 15.
        expect(kept(180, mode, rows, [8], { borders: ruled })[0]).toEqual([mode === 15 ? 10 : 9, 0]);
      });

      it.each([12, 14, 15])('cuts a nested table with an exact row that refers to a note like one that is not nested (mode %d)', (mode) => {
        const pages = (nested: boolean, count: number, every: number, noteLines: number, lead = 0) => {
          let id = 0;
          const refer = (entry: ReturnType<typeof para>) => ({ ...entry, runs: [...entry.runs, referring(`n${++id}`)] });
          const rows = table(row([paras('l', count).map((entry, index) => (index % every === 0 ? refer(entry) : entry))]),
            { ...row([[refer(para('l'))]]), rowHeight: 20, rowHeightRule: 'exact' });
          const around = lead ? table(row([paras('l', lead)]), { ...row([[rows]]), rowHeight: 100, rowHeightRule: 'exact' }) : table(row([[rows]]));
          const { pages: laid } = layout([nested ? around : rows, para('z')], mode,
            Array.from({ length: id }, (_, index) => ({ id: `n${index + 1}`, text: '', content: paras('n', noteLines) })), { allowFootnoteContinuation: true });
          return laid.map((page) => [page.layers.body.flatMap((node) => textOf(node as Block)).filter((value) => value.startsWith('l')).length,
            Math.max(0, page.layers.notes.reduce((sum, node) => sum + node.flowBounds.heightPt, -6) / 10)]);
        };
        for (const [count, every, noteLines] of [[8, 2, 3], [12, 3, 2], [24, 3, 2], [24, 6, 4]] as const) {
          expect(pages(true, count, every, noteLines)).toEqual(pages(false, count, every, noteLines));
        }
        // The last lines stay together: none of the pages between is left without a line.
        expect(pages(true, 24, 3, 4)).toEqual([[7, 12], [9, 10], [8, 10], [1, 4]]);
        // An exact row around it is not cut either.
        expect(pages(true, 1, 1, 9, 10)).toEqual([[10, 0], [2, 9], [0, 9]]);
      });

      // Windows Word, tables of three and four rows with one or two notes (WORD_FOOTNOTED_LINE_KEPT).
      it('counts the notes of the rows that stay for a positioned table in mode 14', () => {
        const at = { leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0, vertAnchor: 'text', horzAnchor: 'text',
          horzSpecified: true, tblpX: 0, tblpY: 0, tblpXSpec: null, tblpYSpec: null };
        const positioned = (leftPt: number, rows: Parameters<typeof kept>[2], notes: number[]) => kept(leftPt, 14, rows, notes, { tblpPr: at });
        // The notes of all rows together leave no room. The second row has none beside its own note.
        expect(positioned(200, [[6, [2]], [6, [3]], [6, [3]]], [8, 8, 8])).toEqual([[6, 8], [6, 8], [6, 8]]);
        // The first line of the second row stays: its reference lies below the page's room.
        expect(positioned(160, [[6, [2]], [6, [3]]], [8, 8])[0]).toEqual([7, 8]);
        // The note counts although its line goes on; a row without room beside it goes on whole.
        expect(positioned(70, [[8, [5]]], [3])[0]).toEqual([3, 0]);
        expect(positioned(70, [[8, [5]]], [8])[0]).toEqual([0, 0]);
        expect(positioned(100, [[8, [7]], [1, []]], [25])[0]).toEqual([0, 0]);
        // Without the reference in the lines that fit, it does not.
        expect(positioned(40, [[8, [5]]], [8])[0]).toEqual([4, 0]);
      });

      // Windows Word, a table of four rows, 33 lines: in two columns no line and no note stay on the first page.
      it('does not divide the note of a table positioned at the margin in several columns (mode 14)', () => {
        const at = { leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0, vertAnchor: 'margin', horzAnchor: 'text',
          horzSpecified: true, tblpX: 0, tblpY: 140, tblpXSpec: null, tblpYSpec: null };
        const rows: Parameters<typeof kept>[2] = [[8, [2]], [8, []], [8, []], [9, []]];
        // The table starts in the last column of the page, with 60pt left.
        const pages = (count: number) => kept(60 - (count - 1) * 200, 14, rows, [6], { tblpPr: at },
          { columns: { count, spacePt: 20, equalWidth: true, cols: [] } });
        expect(pages(1)[0]).toEqual([2, 3]);
        expect(pages(2)).toEqual([[0, 0], [33, 6]]);
      });

      // Windows Word, rows of 14 and 30 lines at the top of a page, notes of 14 and 16 lines (WORD_FOOTNOTED_LINE_KEPT).
      it.each([12, 14])('goes on with a positioned row beside room for its whole note (mode %d)', (mode) => {
        const at = { leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0, vertAnchor: 'text', horzAnchor: 'text',
          horzSpecified: true, tblpX: 0, tblpY: 0, tblpXSpec: null, tblpYSpec: null };
        const pages = (size: number, ref: number, note: number) => kept(20, mode, [[size, [ref]], [1, []]], [note], { tblpPr: at });
        expect(pages(14, 12, 14)).toEqual([[2, 0], [5, 0], [5, 14], [3, 0]]);
        expect(pages(30, 12, 14)).toEqual([[2, 0], [5, 0], [5, 14], [19, 0]]);
        expect(pages(14, 5, 16)).toEqual([[2, 0], [3, 16], [10, 0]]);
        // Room for one line: no page takes one line after another.
        expect(pages(14, 12, 18).map(([lines]) => lines)).toEqual([2, 10, 3]);
      });

      it('cuts a row at the top of a page like one of another table where the page does not hold it with its notes (mode 14)', () => {
        const at = { leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0, vertAnchor: 'text', horzAnchor: 'text',
          horzSpecified: true, tblpX: 0, tblpY: 0, tblpXSpec: null, tblpYSpec: null };
        // Beside the whole note, page after page would take one line.
        const cases: [Parameters<typeof kept>[2], number[]][] = [
          [[[14, [12]]], [18]], [[[30, [12]]], [18]], [[[30, [25]]], [18]], [[[14, [3, 12]]], [9, 9]],
          [[[40, [10, 20, 30]]], [15, 15, 15]], [[[14, [12]], [6, [3]]], [18, 8]],
          [[[1, [], { isHeader: true }], [30, [12]]], [18]], [[[1, [], { isHeader: true }], [30, [12]]], [22]],
        ];
        for (const [rows, notes] of cases) for (const leftPt of [20, 200]) {
          const pages = kept(leftPt, 14, rows, notes, { tblpPr: at });
          const lines = rows.reduce((sum, [size]) => sum + size, 0);
          const units = lines + notes.reduce((sum, count) => sum + count, 0);
          // A header row is on every page.
          expect(pages.reduce((sum, [count]) => sum + count!, 0)).toBe(lines + (rows[0]![2] ? pages.length - 1 : 0));
          expect(pages.length, JSON.stringify([rows, leftPt, pages])).toBeLessThanOrEqual(Math.ceil(units / 16) + 1);
        }
        // The line of the reference stays with the start of its note.
        expect(kept(20, 14, [[14, [12]]], [18], { tblpPr: at }).map(([lines]) => lines)).toEqual([2, 10, 2]);
      });

      it.each([14, 15])('keeps the rows above an exact row of a nested table (mode %d)', (mode) => {
        const exact = { ...row([[{ ...para('x'), runs: [run('x'), referring('n1')] }]], 40), rowHeightRule: 'exact' };
        const body = [...paras('p', 8), table(row([[table(row([paras('l', 8)]), exact), para('e')]])), para('z')];
        const { pages: laid } = layout(body, mode, [{ id: 'n1', text: '', content: paras('n', 3) }], { allowFootnoteContinuation: true });
        expect(laid.map((page) => page.layers.body.flatMap((node) => textOf(node as Block)).length)).toEqual([16, 3]);
      });

      it.each([14, 15])('keeps the lines of a positioned table like those of another table in mode 15 only (mode %d)', (mode) => {
        // Its rows add no flow advance, but the start of the note is laid out below them.
        // Mode 14 does not divide its note (WORD_FOOTNOTED_LINE_KEPT).
        const at = { leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0, vertAnchor: 'text', horzAnchor: 'text',
          horzSpecified: true, tblpX: 0, tblpY: 0, tblpXSpec: null, tblpYSpec: null };
        const rows: Parameters<typeof kept>[2] = [[1, [1]], [1, []], [1, []], [1, []]];
        expect(kept(50, mode, rows, [8], { tblpPr: at })).toEqual(mode === 15 ? [[1, 3], [3, 5]] : [[0, 0], [4, 8]]);
        expect(kept(50, mode, rows, [8])).toEqual([[1, 3], [3, 5]]);
        // The whole note leaves the table two lines, also with rules.
        const long: typeof rows = [[5, [3]], [1, []]];
        expect(kept(50, 14, long, [2], { tblpPr: at, borders: ruled })).toEqual([[2, 0], [4, 2]]);
      });

      it('does not cut the note of an earlier line', () => {
        expect(kept(120, 15, [[5, [1, 3]], [1, []]], [8, 2])[0]).toEqual([2, 8]);
        expect(kept(80, 14, [[5, [1, 3]], [1, []]], [1, 8])[0]).toEqual([3, 4]);
      });
    });

    it('is cut above a reference whose note cannot start, in mode 15', () => {
      expect(pages(70, 15, 4)).toEqual([[3, 0], [6, 8]]);
      expect(pages(70, 14, 4)).toEqual([[0, 0], [9, 8]]);
    });

    it('is cut above its second note, and the first one goes on below', () => {
      const second = run('', { noteRef: { kind: 'footnote', id: 'n2' }, vertAlign: 'super' });
      const content = paras('l', 9).map((entry, index) => (
        index === 0 || index === 4 ? { ...entry, runs: [...entry.runs, index ? second : noteRef] } : entry));
      const result = layout([...paras('p', 11), table(row([content], 60)), para('z')], 15,
        [{ id: 'n1', text: '', content: paras('n', 8) }, { id: 'n2', text: '', content: paras('o', 2) }],
        { allowFootnoteContinuation: true });
      expect(result.pages.map((page) => page.layers.body.flatMap((node) => textOf(node as Block))
        .filter((value) => value.startsWith('l')).length)).toEqual([4, 5]);
      expect(result.pages[0]!.layers.notes.reduce((sum, node) => sum + node.flowBounds.heightPt, 0)).toBeCloseTo(26, 6);
    });

    it('is not cut above its second reference where it starts the page', () => {
      const second = run('', { noteRef: { kind: 'footnote', id: 'n2' }, vertAlign: 'super' });
      const content = paras('l', 17).map((entry, index) => (
        index === 0 || index === 8 ? { ...entry, runs: [...entry.runs, index ? second : noteRef] } : entry));
      const { pages: [first] } = layout([table(row([content], 180))], 15,
        [{ id: 'n1', text: '', content: paras('n', 1) }, { id: 'n2', text: '', content: paras('o', 1) }],
        { allowFootnoteContinuation: true });
      expect(first!.layers.body.flatMap((node) => textOf(node as Block)).length).toBeGreaterThan(8);
    });

    it('needs two lines of a note paragraph of several, unless its widow control is off', () => {
      const note = (widowControl: boolean) => [{ ...para('n1', [
        { type: 'break', breakType: 'line' }, run('n2'), { type: 'break', breakType: 'line' }, run('n3'),
        { type: 'break', breakType: 'line' }, run('n4')]), widowControl }];
      const linesOf = (leftPt: number, widowControl: boolean) => layout(
        [...paras('p', 20 - leftPt / 10), table(row([[para('l1', [noteRef]), ...paras('m', 8)]], 60)), para('z')], 15,
        [{ id: 'n1', text: '', content: note(widowControl) }], { allowFootnoteContinuation: true },
      ).pages[0]!.layers.body.flatMap((node) => textOf(node as Block)).filter((value) => /^[lm]/.test(value)).length;
      expect(linesOf(80, false)).toBe(6);
      expect(linesOf(80, true)).toBe(0);
      expect(linesOf(90, true)).toBe(6);
    });
  });
});
