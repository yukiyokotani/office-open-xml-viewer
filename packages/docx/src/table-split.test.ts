import { setFlagsFromString } from 'node:v8';
import { runInNewContext } from 'node:vm';
import { describe, expect, it, vi } from 'vitest';
import type { RetainedTableAcquisition } from './layout/table-acquisition.js';
import {
  startTableFragmentCursor,
  takeTableFragment,
  type TableFragmentCursor,
  type TableFragmentLayout,
} from './layout/table-pagination.js';
import { layoutParagraph } from './layout/paragraph-slice.js';
import { layoutTable } from './layout/table.js';
import type {
  AcquiredParagraphLayoutInput,
  LayoutServices,
  ParagraphLayout,
  TableEdgeInputs,
  TableLayoutInput,
  TableRowLayoutInput,
} from './layout/types.js';

// The row each continuation of a merged cell starts with, as its table keeps it
// (table-pagination.ts carriedMergeSource): the rest of the merge is laid out.
const carriedRows = vi.hoisted((): WeakRef<object>[] => []);
vi.mock('./layout/table.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./layout/table.js')>();
  return {
    ...actual,
    layoutTable: (...args: Parameters<typeof actual.layoutTable>) => {
      if (args[0].id.includes(':carried-merge:')) carriedRows.push(new WeakRef(args[0].rows[0]!));
      return actual.layoutTable(...args);
    },
  };
});
setFlagsFromString('--expose-gc');
const collectGarbage = runInNewContext('gc') as () => void;

const noBorders: TableEdgeInputs = {
  top: null,
  right: null,
  bottom: null,
  left: null,
  insideH: null,
  insideV: null,
};

function paragraph(id: string, lineHeightsPt: readonly number[]): ParagraphLayout {
  let yPt = 0;
  const lines = lineHeightsPt.map((heightPt, lineIndex) => {
    const line = {
      range: { start: lineIndex, end: lineIndex + 1 },
      bounds: { xPt: 0, yPt, widthPt: 80, heightPt },
      baselinePt: yPt + heightPt * 0.8,
      advancePt: heightPt,
      placements: [],
    };
    yPt += heightPt;
    return line;
  });
  return layoutParagraph({
    kind: 'paragraph',
    id,
    source: { story: 'body', storyInstance: 'body', path: [0] },
    flowDomainId: 'cell',
    ordinaryFlow: true,
    flowBounds: { xPt: 0, yPt: 0, widthPt: 80, heightPt: yPt },
    inkBounds: { xPt: 0, yPt: 0, widthPt: 80, heightPt: yPt },
    spacing: { beforePt: 0, afterPt: 0 },
    contextualSpacing: false,
    lines,
    borders: [],
    resources: [],
    drawings: [],
    textBoxes: [],
    events: [],
    exclusions: [],
  } satisfies AcquiredParagraphLayoutInput);
}

function row(
  logicalRowIndex: number,
  lineHeightsPt: readonly number[],
  options: {
    cantSplit?: boolean;
    repeatedHeader?: boolean;
    verticalMerge?: 'none' | 'restart' | 'continue';
    exactHeightPt?: number;
    atLeastHeightPt?: number;
  } = {},
): TableRowLayoutInput {
  const verticalMerge = options.verticalMerge ?? 'none';
  return {
    id: `row-${logicalRowIndex}`,
    source: { story: 'body', storyInstance: 'body', path: [0, logicalRowIndex] },
    logicalRowIndex,
    cantSplit: options.cantSplit ?? false,
    heightPt: options.exactHeightPt ?? options.atLeastHeightPt ?? null,
    heightRule: options.exactHeightPt !== undefined ? 'exact'
      : options.atLeastHeightPt !== undefined ? 'atLeast' : 'auto',
    cellSpacingPt: 0,
    exceptionBorders: null,
    alignment: 'left',
    indentPt: 0,
    repeatedHeader: options.repeatedHeader ?? false,
    cells: [{
      id: `cell-${logicalRowIndex}`,
      source: { story: 'body', storyInstance: 'body', path: [0, logicalRowIndex, 0] },
      columnStart: 0,
      columnSpan: 1,
      verticalMerge,
      margins: { topPt: 0, rightPt: 0, bottomPt: 0, leftPt: 0 },
      vAlign: 'top',
      borders: noBorders,
      blocks: verticalMerge === 'continue' ? [] : [{
        layout: paragraph(`paragraph-${logicalRowIndex}`, lineHeightsPt),
        sourceBlockIndex: 0,
      }],
    }],
  };
}

function parallelRow(
  logicalRowIndex: number,
  cellLineHeightsPt: readonly (readonly number[])[],
): TableRowLayoutInput {
  return {
    ...row(logicalRowIndex, []),
    cells: cellLineHeightsPt.map((lineHeightsPt, cellIndex) => ({
      id: `cell-${logicalRowIndex}-${cellIndex}`,
      source: { story: 'body', storyInstance: 'body', path: [0, logicalRowIndex, cellIndex] },
      columnStart: cellIndex,
      columnSpan: 1,
      verticalMerge: 'none',
      margins: { topPt: 0, rightPt: 0, bottomPt: 0, leftPt: 0 },
      vAlign: 'top',
      borders: noBorders,
      blocks: [{
        layout: paragraph(`paragraph-${logicalRowIndex}-${cellIndex}`, lineHeightsPt),
        sourceBlockIndex: 0,
      }],
    })),
  };
}

function acquisition(rows: readonly TableRowLayoutInput[]): RetainedTableAcquisition {
  const columnCount = Math.max(1, ...rows.map((item) => item.cells.reduce(
    (max, cell) => Math.max(max, cell.columnStart + cell.columnSpan), 0,
  )));
  const input: TableLayoutInput = {
    kind: 'table',
    id: 'table',
    source: { story: 'body', storyInstance: 'body', path: [0] },
    flowDomainId: 'body',
    ordinaryFlow: true,
    alignment: 'left',
    indentPt: 0,
    bidiVisual: false,
    columnWidthsPt: Array.from({ length: columnCount }, () => 100 / columnCount),
    borders: noBorders,
    rows,
  };
  const placement = {
    container: {
      id: 'body',
      kind: 'body' as const,
      bounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 10_000 },
    },
    cursor: { xPt: 0, yPt: 0 },
    availableBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 10_000 },
  };
  return Object.freeze({
    input,
    layout: layoutTable(input, placement, {} as LayoutServices).layout,
    nestedById: Object.freeze({}),
    floatingTables: Object.freeze([]),
  });
}

function paginate(
  source: RetainedTableAcquisition,
  firstPageHeightPt: number,
  freshPageHeightPt: number,
  compatibility: 'word' | 'standard' = 'standard',
): readonly (TableFragmentLayout | null)[] {
  const pages: Array<TableFragmentLayout | null> = [];
  let cursor: TableFragmentCursor | null = startTableFragmentCursor();
  let availableHeightPt = firstPageHeightPt;
  let guard = 0;
  while (cursor) {
    guard += 1;
    if (guard > 100) throw new Error('table pagination did not make progress');
    const pageIndex = pages.length;
    const result = takeTableFragment(source, cursor, {
      availableHeightPt,
      freshPageHeightPt,
      placement: {
        container: {
          id: `page-${pageIndex}`,
          kind: 'body',
          bounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: availableHeightPt },
        },
        cursor: { xPt: 0, yPt: 0 },
        availableBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: availableHeightPt },
      },
      services: {} as LayoutServices,
      compatibility,
      page: {
        physicalPageIndex: pageIndex,
        displayPageNumber: pageIndex + 1,
        occurrenceId: `page-${pageIndex}`,
      },
    });
    if (!result.fragment && !result.requiresFreshPage) {
      throw new Error('table pagination returned no fragment or fresh-page request');
    }
    pages.push(result.fragment);
    cursor = result.nextCursor;
    availableHeightPt = freshPageHeightPt;
  }
  return pages;
}

function sourceRows(pages: readonly (TableFragmentLayout | null)[]) {
  return pages.flatMap((page) => page?.rows
    .filter((item) => item.ownership === 'source')
    .map((item) => [item.logicalRowIndex, item.fragmentIndex] as const) ?? []);
}

describe('retained table pagination across pages', () => {
  it('emits the largest fitting whole-row prefix on each page without loss or duplication', () => {
    const source = acquisition(Array.from({ length: 10 }, (_, index) => row(index, [100])));

    const pages = paginate(source, 350, 350);

    expect(pages.map((page) => page?.rows.length)).toEqual([3, 3, 3, 1]);
    expect(pages.every((page) => page !== null && page.advancePt <= 350)).toBe(true);
    expect(sourceRows(pages)).toEqual(Array.from(
      { length: 10 },
      (_, index) => [index, 0],
    ));
  });

  it('relocates a cantSplit row that fits a fresh page', () => {
    // ECMA-376 §17.4.6 requires relocation when the row fits a fresh page but
    // not the remaining page band.
    const source = acquisition([
      row(0, [100], { cantSplit: true }),
      row(1, [100]),
      row(2, [100]),
      row(3, [100]),
    ]);

    const pages = paginate(source, 50, 350);

    expect(pages[0]).toBeNull();
    expect(pages.slice(1).map((page) => page?.rows.length)).toEqual([3, 1]);
    expect(sourceRows(pages)).toEqual([[0, 0], [1, 0], [2, 0], [3, 0]]);
  });

  it('relocates an authored row-height floor before splitting its content in Word mode', () => {
    const lines = [12, 12, 12, 12, 12];
    for (const sourceRow of [
      row(0, lines, { exactHeightPt: 90 }),
      row(0, lines, { atLeastHeightPt: 90 }),
    ]) {
      const pages = paginate(acquisition([sourceRow]), 45, 120, 'word');
      expect(pages[0]).toBeNull();
      expect(sourceRows(pages)).toEqual([[0, 0]]);
      expect(pages[1]?.rows[0]?.cells[0]?.contentRanges).toEqual([
        { kind: 'whole', blockIndex: 0 },
      ]);
    }
  });

  it('still splits an atLeast row whose minimum fits the remaining band', () => {
    const source = acquisition([row(0, [12, 12, 12, 12, 12], { atLeastHeightPt: 30 })]);
    const pages = paginate(source, 45, 120, 'word');
    expect(sourceRows(pages)).toEqual([[0, 0], [0, 1]]);
    expect(pages[0]?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 3 },
    ]);
    expect(sourceRows(paginate(
      acquisition([row(0, [12, 12, 12, 12, 12], { atLeastHeightPt: 90 })]),
      45, 120, 'standard',
    ))).toEqual([[0, 0], [0, 1]]);
  });

  it('relocates an atLeast row by its minimum when content grows beyond it', () => {
    const at = (minimumPt: number, availablePt: number) => sourceRows(paginate(
      acquisition([row(0, Array(9).fill(12), { atLeastHeightPt: minimumPt })]), availablePt, 120, 'word',
    ));
    expect(at(90, 45)).toEqual([[0, 0]]);
    expect(at(60, 58)).toEqual([[0, 0]]);
    expect(at(50, 58)).toEqual([[0, 0], [0, 1]]);
  });

  it('repeats only the consecutive leading tblHeader rows', () => {
    // ECMA-376 §17.4.49 limits repetition to the leading header prefix; a later
    // authored tblHeader after a body row does not restart that prefix.
    const source = acquisition([
      row(0, [100], { repeatedHeader: true }),
      row(1, [100]),
      row(2, [100]),
      row(3, [100], { repeatedHeader: true }),
      row(4, [100]),
      row(5, [100]),
    ]);

    const pages = paginate(source, 250, 250);

    expect(pages.map((page) => page?.rows.map((item) => (
      [item.logicalRowIndex, item.ownership]
    )))).toEqual([
      [[0, 'source'], [1, 'source']],
      [[0, 'repeated-header'], [2, 'source']],
      [[0, 'repeated-header'], [3, 'source']],
      [[0, 'repeated-header'], [4, 'source']],
      [[0, 'repeated-header'], [5, 'source']],
    ]);
    expect(sourceRows(pages)).toEqual([[0, 0], [1, 0], [2, 0], [3, 0], [4, 0], [5, 0]]);
  });

  it('continues an over-tall splittable row at retained line boundaries', () => {
    const source = acquisition([row(0, [60, 60, 60])]);

    const pages = paginate(source, 100, 100);

    expect(sourceRows(pages)).toEqual([[0, 0], [0, 1], [0, 2]]);
    expect(pages.map((page) => page?.rows[0]?.cells[0]?.contentRanges)).toEqual([
      [{ kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 }],
      [{ kind: 'paragraph', blockIndex: 0, lineStart: 1, lineEnd: 2 }],
      [{ kind: 'paragraph', blockIndex: 0, lineStart: 2, lineEnd: 3 }],
    ]);
  });

  it('relocates a parallel one-line row when no common legal cut fits the remaining band', () => {
    // Word-verified: when only the shorter one-line cell fits, Word relocates
    // both cells instead of emitting the short cell alone on the first page.
    const source = acquisition([parallelRow(0, [[20], [30]])]);

    const pages = paginate(source, 25, 100, 'word');

    expect(pages[0]).toBeNull();
    expect(sourceRows(pages)).toEqual([[0, 0]]);
    expect(pages[1]?.rows[0]?.cells.map((cell) => cell.contentRanges)).toEqual([
      [{ kind: 'whole', blockIndex: 0 }],
      [{ kind: 'whole', blockIndex: 0 }],
    ]);
  });

  it('still splits a parallel row when every unfinished cell reaches a legal cut', () => {
    // Word-verified: both cells own a first-line boundary in the retained band,
    // so the longer cell may continue while the shorter cell is complete.
    const source = acquisition([parallelRow(0, [[20, 20, 20], [20]])]);

    const pages = paginate(source, 25, 100, 'word');

    expect(sourceRows(pages)).toEqual([[0, 0], [0, 1]]);
    expect(pages[0]?.rows[0]?.cells.map((cell) => cell.contentRanges)).toEqual([
      [{ kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 }],
      [{ kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 }],
    ]);
    expect(pages[1]?.rows[0]?.cells.map((cell) => cell.contentRanges)).toEqual([
      [{ kind: 'paragraph', blockIndex: 0, lineStart: 1, lineEnd: 3 }],
      [],
    ]);
  });

  it('relocates when one cell completes but another cannot reach its first boundary', () => {
    // Word-verified: completing one multi-line cell is insufficient when the
    // parallel cell's first indivisible line crosses the page cut.
    const source = acquisition([parallelRow(0, [[10, 10], [30]])]);

    const pages = paginate(source, 25, 100, 'word');

    expect(pages[0]).toBeNull();
    expect(sourceRows(pages)).toEqual([[0, 0]]);
    expect(pages[1]?.rows[0]?.cells.map((cell) => cell.contentRanges)).toEqual([
      [{ kind: 'whole', blockIndex: 0 }],
      [{ kind: 'whole', blockIndex: 0 }],
    ]);
  });

  it('does not apply the Word-observed common row cut in standard mode', () => {
    const source = acquisition([parallelRow(0, [[20], [30]])]);

    const pages = paginate(source, 25, 100, 'standard');

    expect(sourceRows(pages)).toEqual([[0, 0], [0, 1]]);
    expect(pages[0]?.rows[0]?.cells.map((cell) => cell.contentRanges)).toEqual([
      [{ kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 }],
      [],
    ]);
  });

  it('keeps vMerge semantics immutable when a page boundary crosses the span', () => {
    // ECMA-376 §17.4.84 defines restart/continue semantics but does not make a
    // vertical merge page-atomic; only page-local visual ownership is derived.
    const source = acquisition([
      row(0, [100]),
      row(1, [100], { verticalMerge: 'restart' }),
      row(2, [], { verticalMerge: 'continue', exactHeightPt: 100 }),
      row(3, [100]),
    ]);

    const pages = paginate(source, 200, 200);

    expect(sourceRows(pages)).toEqual([[0, 0], [1, 0], [2, 0], [3, 0]]);
    expect(pages[0]?.rows[1]?.cells[0]?.verticalMerge).toBe('restart');
    expect(pages[1]?.rows[0]?.cells[0]?.verticalMerge).toBe('continue');
    expect(pages[1]?.rows[0]?.cells[0]?.visualMergeOwnership).toBe('continuation');
    expect(source.input.rows[1]?.cells[0]?.verticalMerge).toBe('restart');
    expect(source.input.rows[2]?.cells[0]?.verticalMerge).toBe('continue');
  });
});

// WORD_MERGED_CELL_PAGE_CUT
describe('a page end in the rows of a vertical merge', () => {
  type RowOptions = Parameters<typeof row>[2];
  /** `mergedLines` of 20pt beside rows of `rowLines[i]` lines, then `tail` plain rows. */
  const mergedRows = (
    mergedLines: number,
    rowLines: readonly number[],
    options: (rowIndex: number) => RowOptions = () => ({}),
    tail = 0,
  ): RetainedTableAcquisition => acquisition([...rowLines, ...Array<number>(tail).fill(1)].map((count, rowIndex) => {
    const merge = rowIndex >= rowLines.length ? 'none' : rowIndex === 0 ? 'restart' : 'continue';
    const cells = parallelRow(rowIndex, [Array<number>(rowIndex === 0 ? mergedLines : 1).fill(20), Array<number>(count).fill(20)]).cells;
    return {
      ...row(rowIndex, [], options(rowIndex)),
      cells: [{ ...cells[0]!, verticalMerge: merge, blocks: merge === 'continue' ? [] : cells[0]!.blocks }, cells[1]!],
    };
  }));
  /** Per page: the lines of the merged cell, and `row:lines` of its rows. */
  const shown = (pages: ReturnType<typeof paginate>) => pages.map((page) => {
    const count = (blocks: readonly { layout: { kind: string } }[]) => blocks.reduce((sum, { layout }) => (
      sum + (layout.kind === 'paragraph' ? (layout as ParagraphLayout).lines.length : 0)), 0);
    return {
      merged: count(page!.rows.flatMap((item) => item.cells[0]!.blocks)),
      rows: page!.rows.map((item) => `${item.logicalRowIndex}:${count(item.cells[1]!.blocks)}`).join(' '),
      heightPt: page!.advancePt,
    };
  });

  it('keeps every row whose own cells fit and cuts the merged cell at the page end', () => {
    expect(shown(paginate(mergedRows(12, [1, 1, 1, 1]), 128, 648, 'word'))).toEqual([
      { merged: 6, rows: '0:1 1:1 2:1 3:1', heightPt: 120 },
      { merged: 6, rows: '3:0', heightPt: 120 },
    ]);
  });

  it('starts the next page with the first row that does not fit', () => {
    expect(shown(paginate(mergedRows(12, [1, 1, 1, 1], undefined, 1), 68, 648, 'word'))).toEqual([
      { merged: 3, rows: '0:1 1:1 2:1', heightPt: 60 },
      { merged: 10, rows: '3:1 4:1', heightPt: 200 },
    ]);
  });

  it('cuts a middle row between its lines beside the merged cell', () => {
    expect(shown(paginate(mergedRows(12, [2, 2, 2, 2]), 108, 648, 'word'))).toEqual([
      { merged: 5, rows: '0:2 1:2 2:1', heightPt: 100 },
      { merged: 7, rows: '2:1 3:2', heightPt: 140 },
    ]);
  });

  it('cuts the first row of the merge between its lines beside the merged cell', () => {
    expect(shown(paginate(mergedRows(12, [4, 1]), 48, 648, 'word'))).toEqual([
      { merged: 2, rows: '0:2', heightPt: 40 },
      { merged: 10, rows: '0:2 1:1', heightPt: 200 },
    ]);
  });

  it('moves a last row with cantSplit whole, with the rest of the merged cell', () => {
    expect(shown(paginate(mergedRows(12, [1, 1, 1, 1], () => ({ cantSplit: true })), 128, 648, 'word'))).toEqual([
      { merged: 3, rows: '0:1 1:1 2:1', heightPt: 60 },
      { merged: 9, rows: '3:1', heightPt: 180 },
    ]);
  });

  it('admits atLeast rows by their minimum height', () => {
    const atLeast = (atLeastHeightPt: number) => () => ({ atLeastHeightPt });
    expect(shown(paginate(mergedRows(10, [1, 1], atLeast(40)), 128, 648, 'word'))).toEqual([
      { merged: 6, rows: '0:1 1:1', heightPt: 120 },
      { merged: 4, rows: '1:0', heightPt: 80 },
    ]);
    expect(shown(paginate(mergedRows(10, [1, 1], atLeast(60)), 108, 648, 'word'))).toEqual([
      { merged: 3, rows: '0:1', heightPt: 60 },
      { merged: 7, rows: '1:1', heightPt: 140 },
    ]);
  });

  it('goes on over several pages, each line once', () => {
    const pages = shown(paginate(mergedRows(45, [1, 1, 1, 1], undefined, 1), 48, 208, 'word'));
    expect(pages.map((page) => page.rows)).toEqual(['0:1 1:1', '2:1 3:1', '3:0', '3:0', '3:0', '3:0 4:1']);
    expect(pages.reduce((sum, page) => sum + page.merged, 0)).toBe(46);
    for (const page of pages.slice(1)) expect(page.heightPt).toBeLessThanOrEqual(208);
  });

  it('fills a page whose rows outlast the rest of the merged cell', () => {
    const rowsOf = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_v, index) => `${from + index}:1`).join(' ');
    const forty = Array<number>(40).fill(1);
    for (const mergedLines of [20, 34]) {
      expect(shown(paginate(mergedRows(mergedLines, forty), 120, 620, 'word'))).toEqual([
        { merged: 6, rows: rowsOf(0, 5), heightPt: 120 },
        { merged: mergedLines - 6, rows: rowsOf(6, 36), heightPt: 620 },
        { merged: 0, rows: rowsOf(37, 39), heightPt: 60 },
      ]);
    }
    // The merge ends on the second page and other rows follow it there.
    expect(shown(paginate(mergedRows(20, forty.slice(20), undefined, 40), 120, 620, 'word'))).toEqual([
      { merged: 6, rows: rowsOf(0, 5), heightPt: 120 },
      { merged: 14 + 17, rows: rowsOf(6, 36), heightPt: 620 },
      { merged: 23, rows: rowsOf(37, 59), heightPt: 460 },
    ]);
  });

  it('counts the text of a merge that ends on the page once', () => {
    const rowsOf = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_v, index) => `${from + index}:1`).join(' ');
    // Eight rows with twelve merged lines take 240pt, and thirteen rows follow.
    expect(shown(paginate(mergedRows(12, Array<number>(8).fill(1), undefined, 40), 500, 620, 'word'))).toEqual([
      { merged: 12 + 13, rows: rowsOf(0, 20), heightPt: 500 },
      { merged: 27, rows: rowsOf(21, 47), heightPt: 540 },
    ]);
    // Merges one after another: the last one goes on over the page end.
    const groups = Array.from({ length: 4 }, () => mergedRows(3, [1, 1, 1, 1, 1]).input.rows).flat()
      .map((item, index) => ({ ...item, logicalRowIndex: index }));
    expect(shown(paginate(acquisition(groups), 340, 620, 'word'))).toEqual([
      { merged: 11, rows: rowsOf(0, 16), heightPt: 340 },
      { merged: 1, rows: rowsOf(17, 19), heightPt: 60 },
    ]);
  });

  it('places a merged cell once where a page between keeps the earlier cut', () => {
    // Six merged lines over rows 0 to 2; a merge with an exact row opens in row 2.
    const roles = [['restart', 'none'], ['continue', 'none'], ['continue', 'restart'], ['none', 'continue']] as const;
    const pages = shown(paginate(acquisition(roles.map((merges, rowIndex) => ({
      ...row(rowIndex, [], rowIndex === 3 ? { exactHeightPt: 20 } : {}),
      cells: parallelRow(rowIndex, [Array<number>(rowIndex === 0 ? 6 : 1).fill(20), [20], [20]]).cells
        .map((cell, column) => {
          const verticalMerge = merges[column] ?? 'none';
          return { ...cell, verticalMerge, blocks: verticalMerge === 'continue' ? [] : cell.blocks };
        }),
    }))), 30, 50, 'word'));
    expect(pages.reduce((sum, page) => sum + page.merged, 0)).toBe(7);
  });

  it('keeps one continuation of a table, not one for every page', async () => {
    // Ten rows a page, each page beside ten more lines of the merged cell.
    const source = mergedRows(100, Array<number>(100).fill(1));
    carriedRows.length = 0;
    expect(paginate(source, 200, 200, 'word')).toHaveLength(10);
    expect(carriedRows).toHaveLength(9);
    // A WeakRef keeps its target until the job that made it ends.
    await new Promise((resolve) => setTimeout(resolve, 0));
    collectGarbage();
    expect(carriedRows.filter((row) => row.deref() !== undefined).length).toBeLessThanOrEqual(1);
    expect(source.input.rows).toHaveLength(100);
  });

  it('does not read the rows of later pages again on every page', () => {
    const readsOfLastRow = (merges: number) => {
      const rows = Array.from({ length: merges }, () => mergedRows(10, Array<number>(10).fill(1)).input.rows).flat()
        .map((item, index) => ({ ...item, logicalRowIndex: index }));
      const { cells, ...last } = rows.pop()!;
      let reads = 0;
      const source = acquisition([...rows, Object.defineProperty(last, 'cells', {
        enumerable: true,
        get: () => { reads += 1; return cells; },
      }) as TableRowLayoutInput]);
      reads = 0;
      // Three merges fill two pages, the one in the middle on both.
      expect(paginate(source, 300, 300, 'word')).toHaveLength(merges / 3 * 2);
      return reads;
    };
    expect(readsOfLastRow(24)).toBe(readsOfLastRow(6));
  });

  it('keeps the earlier cut for a merge with an exact row', () => {
    const pages = shown(paginate(
      mergedRows(12, [1, 1, 1], (rowIndex) => (rowIndex === 1 ? { exactHeightPt: 20 } : {})), 128, 648, 'word',
    ));
    expect(pages.reduce((sum, page) => sum + page.merged, 0)).toBe(12);
  });
});
