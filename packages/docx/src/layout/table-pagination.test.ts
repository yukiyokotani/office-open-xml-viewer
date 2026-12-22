import { partitionFootnoteTable, registerFootnoteTable } from './footnote-table-fragmentation.js';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as tableModule from './table.js';
import type { RetainedTableAcquisition } from './table-acquisition.js';
import {
  completedPartialRowWindowEnd,
  startTableFragmentCursor,
  takeTableFragment,
  type TableFragmentContext,
} from './table-pagination.js';
import { layoutTable } from './table.js';
import type {
  AcquiredParagraphLayoutInput,
  LayoutServices,
  ParagraphLayout,
  TableCellLayoutInput,
  TableEdgeInputs,
  TableLayoutInput,
  TableRowLayoutInput,
} from './types.js';
import { gapParagraph } from '../test-support/gap-paragraph.test-support.js';
import { layoutParagraph } from './paragraph.js';
import { isProcessedPlainDataRoot } from './plain-data.js';
import { validateFloatingTableRegistryDelta } from './floating-table-transaction.js';

const noBorders: TableEdgeInputs = {
  top: null, right: null, bottom: null, left: null, insideH: null, insideV: null,
};

function paragraph(
  id: string,
  lineHeights: readonly number[],
  lineXPt = 0,
): ParagraphLayout {
  let yPt = 0;
  const lines = lineHeights.map((heightPt, index) => {
    const line = {
      range: { start: index, end: index + 1 },
      bounds: { xPt: lineXPt, yPt, widthPt: 20, heightPt },
      baselinePt: yPt + heightPt * 0.8,
      advancePt: heightPt,
      placements: [],
    };
    yPt += heightPt;
    return line;
  });
  return layoutParagraph({
    kind: 'paragraph', id,
    source: { story: 'body', storyInstance: 'body', path: [0] },
    flowDomainId: 'cell', ordinaryFlow: true,
    flowBounds: { xPt: 0, yPt: 0, widthPt: 20, heightPt: yPt },
    inkBounds: { xPt: 0, yPt: 0, widthPt: 20, heightPt: yPt },
    spacing: { beforePt: 0, afterPt: 0 },
    contextualSpacing: false,
    lines,
    borders: [], resources: [], drawings: [], textBoxes: [], events: [], exclusions: [],
  } satisfies AcquiredParagraphLayoutInput);
}

function row(
  logicalRowIndex: number,
  heightPt: number,
  options: {
    cantSplit?: boolean;
    repeatedHeader?: boolean;
    heightRule?: 'auto' | 'atLeast' | 'exact';
    paragraph?: ParagraphLayout;
    verticalMerge?: 'none' | 'restart' | 'continue';
  } = {},
): TableRowLayoutInput {
  const p = options.paragraph ?? paragraph(`p-${logicalRowIndex}`, [heightPt]);
  return {
    id: `row-${logicalRowIndex}`,
    source: { story: 'body', storyInstance: 'body', path: [0, logicalRowIndex] },
    logicalRowIndex,
    cantSplit: options.cantSplit ?? false,
    heightPt: options.heightRule === 'auto' || options.heightRule === undefined ? null : heightPt,
    heightRule: options.heightRule ?? 'auto',
    cellSpacingPt: 0,
    exceptionBorders: null,
    alignment: 'left', indentPt: 0,
    repeatedHeader: options.repeatedHeader ?? false,
    cells: [{
      id: `cell-${logicalRowIndex}`,
      source: { story: 'body', storyInstance: 'body', path: [0, logicalRowIndex, 0] },
      columnStart: 0, columnSpan: 1,
      verticalMerge: options.verticalMerge ?? 'none',
      margins: { topPt: 0, rightPt: 0, bottomPt: 0, leftPt: 0 },
      vAlign: 'top', borders: noBorders,
      blocks: options.verticalMerge === 'continue' ? [] : [{
        layout: p,
        sourceBlockIndex: 0,
      }],
    }],
  };
}

function acquisition(
  rows: readonly TableRowLayoutInput[],
  id = 'table-0',
  /** A nested table is acquired at its cell's content origin, (0, 0). */
  origin: Readonly<{ xPt: number; yPt: number }> = { xPt: 10, yPt: 20 },
): RetainedTableAcquisition {
  const columnCount = Math.max(1, ...rows.flatMap((item) => item.cells.map(
    (cell) => cell.columnStart + cell.columnSpan,
  )));
  const input: TableLayoutInput = {
    kind: 'table', id,
    source: { story: 'body', storyInstance: 'body', path: [0] },
    flowDomainId: 'body', ordinaryFlow: true,
    alignment: 'left', indentPt: 0, bidiVisual: false,
    columnWidthsPt: Array.from({ length: columnCount }, () => 100), borders: noBorders, rows,
  };
  const placement = {
    container: {
      id: 'body', kind: 'body' as const,
      bounds: { ...origin, widthPt: 100, heightPt: 500 },
    },
    cursor: origin,
    availableBounds: { ...origin, widthPt: 100, heightPt: 500 },
  };
  return Object.freeze({
    input,
    layout: layoutTable(input, placement, {} as LayoutServices).layout,
    nestedById: Object.freeze({}),
    floatingTables: Object.freeze([]),
  });
}

function withNestedFloatingTable(
  source: RetainedTableAcquisition,
  nested: RetainedTableAcquisition,
  rowIndex = 0,
): RetainedTableAcquisition {
  const sourceRow = source.input.rows[rowIndex]!;
  const hostCellId = sourceRow.cells[0]!.id;
  // The floating table occupied source block 0 before acquisition removed it;
  // retain the following paragraph's original source identity as block 1.
  const input = {
    ...source.input,
    rows: source.input.rows.map((item, index) => index === rowIndex ? {
      ...item,
      cells: item.cells.map((cell, cellIndex) => cellIndex === 0 ? {
        ...cell,
        blocks: cell.blocks.map((block) => ({ ...block, sourceBlockIndex: 1 })),
      } : cell),
    } : item),
  };
  return Object.freeze({
    ...source,
    input,
    nestedById: Object.freeze({ [nested.layout.id]: nested }),
    floatingTables: Object.freeze([Object.freeze({
      hostCellId,
      sourceBlockIndex: 0,
      anchorBlockIndex: 1,
      tableId: nested.layout.id,
      overlap: 'never' as const,
      positioning: Object.freeze({
        leftFromTextPt: 1,
        rightFromTextPt: 2,
        topFromTextPt: 3,
        bottomFromTextPt: 4,
        horzAnchor: 'text',
        horzSpecified: true,
        vertAnchor: 'text',
        xPt: 5,
        yPt: 6,
      }),
    })]),
  });
}

function withFloatingTableAfterLeadingBlock(
  nested: RetainedTableAcquisition,
): RetainedTableAcquisition {
  const baseRow = row(0, 60);
  const hostCell = baseRow.cells[0]!;
  const inputRow: TableRowLayoutInput = {
    ...baseRow,
    cells: [{
      ...hostCell,
      blocks: [
        { layout: paragraph('leading-block', [30]), sourceBlockIndex: 0 },
        { layout: paragraph('later-anchor', [30]), sourceBlockIndex: 2 },
      ],
    }],
  };
  const base = acquisition([inputRow]);
  return Object.freeze({
    ...base,
    nestedById: Object.freeze({ [nested.layout.id]: nested }),
    floatingTables: Object.freeze([Object.freeze({
      hostCellId: hostCell.id,
      sourceBlockIndex: 1,
      anchorBlockIndex: 2,
      tableId: nested.layout.id,
      overlap: 'never' as const,
      positioning: Object.freeze({
        leftFromTextPt: 0,
        rightFromTextPt: 0,
        topFromTextPt: 0,
        bottomFromTextPt: 0,
        horzAnchor: 'page',
        horzSpecified: true,
        vertAnchor: 'text',
        xPt: 5,
        yPt: 0,
      }),
    })]),
  });
}

function take(
  source: RetainedTableAcquisition,
  availableHeightPt: number,
  cursor = startTableFragmentCursor(),
  overrides: Partial<TableFragmentContext> = {},
) {
  return takeTableFragment(source, cursor, {
    availableHeightPt,
    freshPageHeightPt: 100,
    placement: {
      container: {
        id: 'body', kind: 'body',
        bounds: { xPt: 10, yPt: 20, widthPt: 100, heightPt: availableHeightPt },
      },
      cursor: { xPt: 10, yPt: 20 },
      availableBounds: { xPt: 10, yPt: 20, widthPt: 100, heightPt: availableHeightPt },
    },
    services: {} as LayoutServices,
    compatibility: 'word',
    page: { physicalPageIndex: 0, displayPageNumber: 1, occurrenceId: 'page-0' },
    ...overrides,
  });
}

/** A row of cells, each holding the given paragraphs as its blocks. */
const cellsRow = (
  logicalRowIndex: number,
  cells: readonly (readonly ParagraphLayout[])[],
  options: { repeatedHeader?: boolean } = {},
): TableRowLayoutInput => {
  const template = row(logicalRowIndex, 10, options);
  return {
    ...template,
    cells: cells.map((paragraphs, columnStart) => ({
      ...template.cells[0]!,
      id: `cell-${logicalRowIndex}.${columnStart}`,
      columnStart,
      blocks: paragraphs.map((layout, sourceBlockIndex) => ({ layout, sourceBlockIndex })),
    })),
  };
};

/** The paragraph with a layoutInCell drawing whose containment interval
 * (ECMA-376 §20.4.2.3) is `drawingBounds`, in the paragraph's coordinates. */
const withContainedDrawing = (
  plain: ParagraphLayout,
  drawingBounds: Readonly<{ xPt: number; yPt: number; widthPt: number; heightPt: number }>,
): ParagraphLayout => layoutParagraph({
  ...plain,
  lines: plain.lines.map((line, index) => index > 0 ? line : {
    ...line,
    placements: [{
      kind: 'drawing' as const, range: line.range, drawingId: `${plain.id}:drawing`,
      bounds: drawingBounds, advancePt: 0,
    }],
  }),
  drawings: [{
    kind: 'drawing', id: `${plain.id}:drawing`, source: plain.source,
    flowDomainId: plain.flowDomainId, ordinaryFlow: false,
    flowBounds: drawingBounds, inkBounds: drawingBounds,
    advancePt: 0, commands: [],
    anchorLayer: {
      occurrenceId: `${plain.id}:drawing`, behindDoc: false, relativeHeight: 1, sourceOrder: 0,
      horizontalOwnership: 'host', verticalOwnership: 'host',
      layoutInCell: true, cellContainment: true,
    },
  }],
  cellContainmentBounds: drawingBounds,
});

const bottomAlignedSecondCell = (input: TableRowLayoutInput): TableRowLayoutInput => ({
  ...input,
  cells: input.cells.map((cell, index) => index === 1 ? { ...cell, vAlign: 'bottom' as const } : cell),
});

describe('retained table pagination', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('splits a cell only after every gap of its admitted physical line', () => {
    const p = gapParagraph().paragraph;
    const result = take(acquisition([row(0, 30, { paragraph: p })]), 10);
    const cell = result.fragment?.rows[0]?.cells[0];
    expect(cell?.contentRanges).toEqual([{ kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 }]);
    const retained = cell?.blocks[0]?.layout;
    if (retained?.kind !== 'paragraph') throw new Error('missing cell paragraph');
    expect(retained.lines[0]?.placements).toHaveLength(2);
    expect(retained.advancePt).toBe(10);
  });

  it('applies cell widow control to physical lines rather than gap count', () => {
    const p = gapParagraph().paragraph;
    const original = row(0, 30, { paragraph: p });
    const source = acquisition([{ ...original, cells: [{ ...original.cells[0]!,
      blocks: [{ layout: p, sourceBlockIndex: 0, widowControl: true }],
    }] }]);
    expect(take(source, 20, startTableFragmentCursor(), { freshPageHeightPt: 30 }).requiresFreshPage).toBe(true);
  });

  it('charges a completed partial row from a bounded row window, not the whole suffix', () => {
    const original = tableModule.layoutTable;
    const completedPartialRowCounts: number[] = [];
    vi.spyOn(tableModule, 'layoutTable').mockImplementation((input, ...rest) => {
      if (input.id.includes(':completed-partial:')) {
        completedPartialRowCounts.push(input.rows.length);
      }
      return original(input, ...rest);
    });
    // 100pt pages split the 120pt rows, so several pages complete a partial
    // row with more rows following — the case that used to re-lay-out the
    // whole remaining table (id suffix ':completed-partial:').
    const source = acquisition(Array.from({ length: 6 }, (_, index) => row(index, 120, {
      paragraph: paragraph(`p-${index}`, [40, 40, 40]),
    })));
    let cursor: ReturnType<typeof startTableFragmentCursor> | null = startTableFragmentCursor();
    let guard = 0;
    while (cursor) {
      guard += 1;
      if (guard > 20) throw new Error('table pagination did not make progress');
      const result = take(source, 100, cursor);
      cursor = result.nextCursor;
    }

    expect(completedPartialRowCounts.length).toBeGreaterThan(0);
    // No vertical merge: only the completed row and the following row (whose
    // top borders and spacing close its bottom boundary) are relevant.
    expect(Math.max(...completedPartialRowCounts)).toBeLessThanOrEqual(2);
  });

  it('keeps the completed-partial window bounded in a table with a vMerge span', () => {
    const original = tableModule.layoutTable;
    const completedPartialRowCounts: number[] = [];
    vi.spyOn(tableModule, 'layoutTable').mockImplementation((input, ...rest) => {
      if (input.id.includes(':completed-partial:')) {
        completedPartialRowCounts.push(input.rows.length);
      }
      return original(input, ...rest);
    });
    // The split plain row 0 completes on this page while a vMerge group sits
    // later in the table; the span cannot influence row 0's track, so the
    // completed-partial layout must stay within row 0's own window even
    // though the old code laid out all four rows.
    const source = acquisition([
      row(0, 160, { paragraph: paragraph('split-row', [40, 40, 40, 40]) }),
      row(1, 40, {
        verticalMerge: 'restart',
        paragraph: paragraph('merged-owner', [30, 30, 30, 30]),
      }),
      row(2, 40, { verticalMerge: 'continue' }),
      row(3, 40),
    ]);
    const tailCursor = Object.freeze({
      rowIndex: 0,
      rowFragmentIndex: 1,
      cells: Object.freeze([
        Object.freeze({ blockIndex: 0, paragraphLineStart: 2, nestedCursor: null, nestedFragmentIndex: 0 }),
      ]),
    });

    const result = take(source, 200, tailCursor, { freshPageHeightPt: 200 });

    expect(result.fragment).not.toBeNull();
    expect(completedPartialRowCounts).toEqual([2]);
  });

  describe('completedPartialRowWindowEnd', () => {
    const mergedCell = (
      logicalRowIndex: number,
      columnStart: number,
      verticalMerge: 'none' | 'restart' | 'continue',
    ): TableCellLayoutInput => ({
      id: `cell-${logicalRowIndex}-${columnStart}`,
      source: { story: 'body', storyInstance: 'body', path: [0, logicalRowIndex, columnStart] },
      columnStart, columnSpan: 1,
      verticalMerge,
      margins: { topPt: 0, rightPt: 0, bottomPt: 0, leftPt: 0 },
      vAlign: 'top' as const, borders: noBorders,
      blocks: [],
    });
    const mergedRow = (
      logicalRowIndex: number,
      cells: readonly TableCellLayoutInput[],
    ): TableRowLayoutInput => ({
      ...row(logicalRowIndex, 40),
      cells,
    });

    it('stays on the completed row when nothing is vertically merged', () => {
      const rows = [row(0, 40), row(1, 40), row(2, 40)];
      expect(completedPartialRowWindowEnd(rows[0]!, rows, 0)).toBe(0);
      expect(completedPartialRowWindowEnd(rows[1]!, rows, 1)).toBe(1);
    });

    it('covers the merge interval opened by the completed row', () => {
      const rows = [
        mergedRow(0, [mergedCell(0, 0, 'restart')]),
        mergedRow(1, [mergedCell(1, 0, 'continue')]),
        mergedRow(2, [mergedCell(2, 0, 'continue')]),
        mergedRow(3, [mergedCell(3, 0, 'none')]),
      ];
      expect(completedPartialRowWindowEnd(rows[0]!, rows, 0)).toBe(2);
    });

    it('closes transitively over intervals opening inside the window', () => {
      const rows = [
        mergedRow(0, [mergedCell(0, 0, 'restart'), mergedCell(0, 1, 'none')]),
        mergedRow(1, [mergedCell(1, 0, 'continue'), mergedCell(1, 1, 'restart')]),
        mergedRow(2, [mergedCell(2, 0, 'none'), mergedCell(2, 1, 'continue')]),
        mergedRow(3, [mergedCell(3, 0, 'none'), mergedCell(3, 1, 'continue')]),
        mergedRow(4, [mergedCell(4, 0, 'none'), mergedCell(4, 1, 'none')]),
      ];
      // The column-0 interval ends at row 1, but the column-1 interval opening
      // at row 1 reaches row 3, so the window must extend to row 3.
      expect(completedPartialRowWindowEnd(rows[0]!, rows, 0)).toBe(3);
    });

    it('covers the interval a projected segment-opening continuation opens', () => {
      // A cell-owner segment whose first own row (logical row 1) opens with a
      // continuation: in the window's grid it is a projected empty owner
      // (table.ts projectedMergeRole) reaching the continuations below it.
      const rows = [
        mergedRow(1, [mergedCell(1, 0, 'none'), mergedCell(1, 1, 'continue')]),
        mergedRow(2, [mergedCell(2, 0, 'none'), mergedCell(2, 1, 'continue')]),
        mergedRow(3, [mergedCell(3, 0, 'none'), mergedCell(3, 1, 'continue')]),
        mergedRow(4, [mergedCell(4, 0, 'none'), mergedCell(4, 1, 'none')]),
      ];
      expect(completedPartialRowWindowEnd(rows[0]!, rows, 0, 1)).toBe(2);
      // Without the segment fact the window is not extended: a fragment's
      // continuation holds no content, and following it from every row of a
      // long merge would lay out the merge's rest again for each of them.
      expect(completedPartialRowWindowEnd(rows[0]!, rows, 0)).toBe(0);
      const long = Array.from({ length: 200 }, (_unused, index) =>
        mergedRow(index, [mergedCell(index, 0, 'none'), mergedCell(index, 1, index === 0 ? 'restart' : 'continue')]));
      const followed = long.slice(1).reduce((sum, row, index) =>
        sum + completedPartialRowWindowEnd(row, long, index + 1) - (index + 1), 0);
      expect(followed).toBe(0);
    });
  });

  it('keeps placed table geometry self-contained and clone-safe', () => {
    const layout = acquisition([row(0, 20)]).layout;
    const placement = Object.freeze({
      fragment: layout,
      columnIndex: 0,
      xPt: 5,
      yPt: 7,
      widthPt: 100,
      heightPt: layout.advancePt,
    });

    expect(placement.fragment).toBe(layout);
    expect(placement).toEqual(expect.objectContaining({
      xPt: 5, yPt: 7, widthPt: 100, heightPt: 20,
    }));
    expect(() => structuredClone(placement)).not.toThrow();
  });

  it.each(['page', 'margin'] as const)(
    'reflows a %s-relative nested float before committing row selection',
    (anchor) => {
    const nested = acquisition([row(0, 30)]);
    const initial = acquisition([
      row(0, 20, {
        cantSplit: true,
        paragraph: paragraph('page-anchor', [20]),
      }),
    ]);
    const source = withNestedFloatingTable(initial, nested);
    const positioning = {
      ...source.floatingTables[0]!.positioning,
      horzAnchor: anchor,
      vertAnchor: anchor,
      xPt: 10,
      yPt: 20,
    };
    const pageRelative = Object.freeze({
      ...source,
      floatingTables: Object.freeze([Object.freeze({
        ...source.floatingTables[0]!, positioning: Object.freeze(positioning),
      })]),
    });
    const committed: unknown[] = [];
    const wrapped = paragraph('page-anchor-wrapped', [20, 20, 20]);
    const finalFloatContext = {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 180, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points',
        flowDomainId: pageRelative.input.flowDomainId,
        entries: Object.freeze([]),
        nextParagraphId: 0,
      },
      finalPlacementTranslationPt: { xPt: 0, yPt: 0 },
      reacquirePageDependentBlock: (request: {
        acquired: ParagraphLayout | TableLayoutInput;
        floatingTableExclusions?: readonly unknown[];
      }) => request.floatingTableExclusions?.length ? wrapped : request.acquired,
    } as unknown as Partial<TableFragmentContext>;

    const rejected = take(pageRelative, 50, startTableFragmentCursor(), finalFloatContext);

    expect(rejected.fragment).toBeNull();
    expect(rejected.requiresFreshPage).toBe(true);
    committed.push(...(rejected.floatingTablePlacements ?? []));
    expect(committed).toEqual([]);

    const accepted = take(pageRelative, 100, startTableFragmentCursor(), finalFloatContext);
    expect(accepted.fragment?.advancePt).toBe(60);
    expect(accepted.fragment?.rows[0]?.cells[0]?.blocks[0]?.layout).toMatchObject({
      id: wrapped.id,
      lines: { length: 3 },
    });
    committed.push(...(accepted.floatingTablePlacements ?? []));
    expect(committed).toHaveLength(1);
    expect(accepted.fragment?.floatingTables).toEqual([]);
    expect(accepted.fragment?.resolvedFloatingTables[0]).toBe(
      accepted.floatingTablePlacements?.[0],
    );
    expect(Object.isFrozen(accepted.floatingTablePlacements?.[0]?.bounds)).toBe(true);
    expect(JSON.parse(JSON.stringify(accepted.fragment))).toEqual(accepted.fragment);
    },
  );

  it('does not resolve or commit a final-frame float on a paragraph continuation', () => {
    const nested = acquisition([row(0, 10)]);
    const source = withNestedFloatingTable(acquisition([
      row(0, 40, { paragraph: paragraph('continued-anchor', [20, 20]) }),
    ]), nested);
    const pageRelative = Object.freeze({
      ...source,
      floatingTables: Object.freeze([Object.freeze({
        ...source.floatingTables[0]!,
        positioning: Object.freeze({
          ...source.floatingTables[0]!.positioning,
          horzAnchor: 'page', vertAnchor: 'page', xPt: 10, yPt: 20,
        }),
      })]),
    });
    const context = {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 180, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points',
        flowDomainId: pageRelative.input.flowDomainId,
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      finalPlacementTranslationPt: { xPt: 0, yPt: 0 },
      reacquirePageDependentBlock: (
        request: Parameters<NonNullable<TableFragmentContext['reacquirePageDependentBlock']>>[0],
      ) => request.acquired,
    } as unknown as Partial<TableFragmentContext>;

    const first = take(pageRelative, 20, startTableFragmentCursor(), context);
    const continuation = take(pageRelative, 20, first.nextCursor!, context);

    expect(first.floatingTablePlacements).toHaveLength(1);
    expect(continuation.floatingTablePlacements).toEqual([]);
    expect(continuation.fragment?.floatingTables).toEqual([]);
    expect(continuation.fragment?.resolvedFloatingTables).toEqual([]);
  });

  it('returns a sequence-stable zero-entry delta for an idempotent base occurrence', () => {
    const nested = acquisition([row(0, 10)]);
    const retained = withNestedFloatingTable(acquisition([row(0, 20)]), nested);
    const source = Object.freeze({
      ...retained,
      floatingTables: Object.freeze(retained.floatingTables.map((placement) => Object.freeze({
        ...placement,
        positioning: Object.freeze({
          ...placement.positioning,
          horzAnchor: 'page', vertAnchor: 'page', xPt: 10, yPt: 10,
        }),
      }))),
    });
    const occurrenceId = `page-0:${source.input.rows[0]!.cells[0]!.id}:0:${nested.layout.id}`;
    const baseEntry = Object.freeze({
      kind: 'table' as const,
      overlap: 'never' as const,
      occurrenceId,
      paragraphId: 7,
      bounds: Object.freeze({ xPt: 10, yPt: 10, widthPt: 100, heightPt: 10 }),
      exclusionBounds: Object.freeze({ xPt: 9, yPt: 7, widthPt: 103, heightPt: 17 }),
    });
    const snapshot = Object.freeze({
      coordinateSpace: 'logical-page-points' as const,
      flowDomainId: 'logical-page:0',
      entries: Object.freeze([baseEntry]),
      nextParagraphId: 8,
    });

    const result = take(source, 100, startTableFragmentCursor(), {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 180, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: snapshot,
      reacquirePageDependentBlock: (
        request: Parameters<NonNullable<TableFragmentContext['reacquirePageDependentBlock']>>[0],
      ) => request.acquired,
    });

    expect(result.floatingTableRegistryDelta).toMatchObject({
      baseNextParagraphId: 8,
      nextParagraphId: 8,
      entries: [],
    });
    expect(() => validateFloatingTableRegistryDelta(
      result.floatingTableRegistryDelta!,
      {
        coordinateSpace: snapshot.coordinateSpace,
        flowDomainId: snapshot.flowDomainId,
        entries: snapshot.entries,
        nextParagraphId: snapshot.nextParagraphId,
      },
    )).not.toThrow();
  });

  it('commits only a new occurrence after an idempotent owned base occurrence', () => {
    const nested = acquisition([row(0, 10)]);
    const baseRow = row(0, 40);
    const host = baseRow.cells[0]!;
    const inputRow: TableRowLayoutInput = {
      ...baseRow,
      cells: [{
        ...host,
        blocks: [
          { layout: paragraph('base-anchor', [20]), sourceBlockIndex: 1 },
          { layout: paragraph('new-anchor', [20]), sourceBlockIndex: 3 },
        ],
      }],
    };
    const base = acquisition([inputRow]);
    const source: RetainedTableAcquisition = Object.freeze({
      ...base,
      nestedById: Object.freeze({ [nested.layout.id]: nested }),
      floatingTables: Object.freeze([0, 2].map((sourceBlockIndex, index) => Object.freeze({
        hostCellId: host.id,
        sourceBlockIndex,
        anchorBlockIndex: index === 0 ? 1 : 3,
        tableId: nested.layout.id,
        overlap: 'never' as const,
        positioning: Object.freeze({
          leftFromTextPt: 0, rightFromTextPt: 0, topFromTextPt: 0, bottomFromTextPt: 0,
          horzAnchor: 'page', horzSpecified: true, vertAnchor: 'page',
          xPt: index === 0 ? 10 : 120, yPt: 10,
        }),
      }))),
    });
    const baseOccurrenceId = `page-0:${host.id}:0:${nested.layout.id}`;
    const baseBounds = Object.freeze({ xPt: 10, yPt: 10, widthPt: 100, heightPt: 10 });
    const baseExclusionBounds = Object.freeze({ ...baseBounds });
    const snapshot = Object.freeze({
      coordinateSpace: 'logical-page-points' as const,
      flowDomainId: 'logical-page:0',
      entries: Object.freeze([Object.freeze({
        kind: 'table' as const,
        overlap: 'never' as const,
        occurrenceId: baseOccurrenceId,
        paragraphId: 7,
        bounds: baseBounds,
        exclusionBounds: baseExclusionBounds,
      })]),
      nextParagraphId: 8,
    });

    const result = take(source, 100, startTableFragmentCursor(), {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 300, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 280, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: snapshot,
      reacquirePageDependentBlock: (request) => request.acquired,
    });

    expect(result.floatingTablePlacements?.[0]?.bounds).toBe(baseBounds);
    expect(result.floatingTablePlacements?.[0]?.exclusionBounds).toBe(baseExclusionBounds);
    expect(result.floatingTableRegistryDelta).toMatchObject({
      baseNextParagraphId: 8,
      nextParagraphId: 9,
      entries: [{ paragraphId: 8, occurrenceId: `page-0:${host.id}:2:${nested.layout.id}` }],
    });
    expect(() => validateFloatingTableRegistryDelta(
      result.floatingTableRegistryDelta!,
      {
        coordinateSpace: snapshot.coordinateSpace,
        flowDomainId: snapshot.flowDomainId,
        entries: snapshot.entries,
        nextParagraphId: snapshot.nextParagraphId,
      },
    )).not.toThrow();
  });

  it('defers a final-frame float until the fragment that owns a later anchor start', () => {
    const source = withFloatingTableAfterLeadingBlock(acquisition([row(0, 10)]));
    const context = {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 180, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points',
        flowDomainId: source.input.flowDomainId,
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      finalPlacementTranslationPt: { xPt: 0, yPt: 0 },
      reacquirePageDependentBlock: (
        request: Parameters<NonNullable<TableFragmentContext['reacquirePageDependentBlock']>>[0],
      ) => request.acquired,
    } as unknown as Partial<TableFragmentContext>;

    const beforeAnchor = take(source, 30, startTableFragmentCursor(), context);

    expect(beforeAnchor.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 },
    ]);
    expect(beforeAnchor.floatingTablePlacements).toEqual([]);
    expect(beforeAnchor.floatingTableRegistryDelta).toEqual({
      coordinateSpace: 'logical-page-points',
      flowDomainId: source.input.flowDomainId,
      baseEntries: [],
      baseNextParagraphId: 0,
      nextParagraphId: 0,
      entries: [],
    });
    expect(beforeAnchor.fragment?.resolvedFloatingTables).toEqual([]);

    const atAnchor = take(source, 30, beforeAnchor.nextCursor!, context);
    expect(atAnchor.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'paragraph', blockIndex: 2, lineStart: 0, lineEnd: 1 },
    ]);
    expect(atAnchor.floatingTablePlacements).toHaveLength(1);
    expect(atAnchor.floatingTablePlacements?.[0]?.source.anchorBounds.yPt).toBe(20);
    const clonedDelta = structuredClone(atAnchor.floatingTableRegistryDelta!);
    expect(() => validateFloatingTableRegistryDelta(clonedDelta, {
      coordinateSpace: atAnchor.floatingTableRegistryDelta!.coordinateSpace,
      flowDomainId: atAnchor.floatingTableRegistryDelta!.flowDomainId,
      entries: atAnchor.floatingTableRegistryDelta!.baseEntries,
      nextParagraphId: atAnchor.floatingTableRegistryDelta!.baseNextParagraphId,
    })).toThrow('base/domain mismatch');
    expect(atAnchor.floatingTableRegistryDelta).toMatchObject({
      coordinateSpace: 'logical-page-points',
      flowDomainId: source.input.flowDomainId,
      baseNextParagraphId: 0,
      nextParagraphId: 1,
      entries: [{ paragraphId: 0 }],
    });
  });

  it('recomputes later mixed-axis placements after earlier anchor reflow', () => {
    const nested = acquisition([row(0, 10)]);
    const baseRow = row(0, 40);
    const host = baseRow.cells[0]!;
    const inputRow: TableRowLayoutInput = {
      ...baseRow,
      cells: [{
        ...host,
        blocks: [
          { layout: paragraph('first-anchor', [20]), sourceBlockIndex: 1 },
          { layout: paragraph('second-anchor', [20]), sourceBlockIndex: 3 },
        ],
      }],
    };
    const base = acquisition([inputRow]);
    const positioning = Object.freeze({
      leftFromTextPt: 0, rightFromTextPt: 0, topFromTextPt: 0, bottomFromTextPt: 0,
      horzAnchor: 'page', horzSpecified: true, vertAnchor: 'text', xPt: 10, yPt: 0,
    });
    const source: RetainedTableAcquisition = Object.freeze({
      ...base,
      nestedById: Object.freeze({ [nested.layout.id]: nested }),
      floatingTables: Object.freeze([0, 2].map((sourceBlockIndex, index) => Object.freeze({
        hostCellId: host.id,
        sourceBlockIndex,
        anchorBlockIndex: index === 0 ? 1 : 3,
        tableId: nested.layout.id,
        overlap: 'never' as const,
        positioning,
      }))),
    });
    const context = {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 120 },
        margin: { xPt: 10, yPt: 10, widthPt: 180, heightPt: 100 },
        column: { xPt: 10, yPt: 20, widthPt: 100, heightPt: 100 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points', flowDomainId: 'logical-page:0',
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      reacquirePageDependentBlock: (request: { sourceBlockIndex: number; acquired: ParagraphLayout }) => (
        request.sourceBlockIndex === 1 ? paragraph('first-anchor-wrapped', [20, 20]) : request.acquired
      ),
    } as unknown as Partial<TableFragmentContext>;

    const result = take(source, 100, startTableFragmentCursor(), context);

    expect(result.floatingTablePlacements).toHaveLength(2);
    expect(result.floatingTablePlacements?.map((item) => item.source.anchorBounds.yPt)).toEqual([
      20, 60,
    ]);
    expect(result.floatingTablePlacements?.[1]?.yPt).toBe(60);
    expect(result.floatingTableRegistryDelta?.entries.map((entry) => entry.paragraphId)).toEqual([
      0, 1,
    ]);
  });

  it('converges final-frame reflow without an arbitrary pass limit', () => {
    const nested = acquisition([row(0, 10)]);
    const retained = withNestedFloatingTable(acquisition([row(0, 20)]), nested);
    const source = Object.freeze({
      ...retained,
      floatingTables: Object.freeze(retained.floatingTables.map((placement) => Object.freeze({
        ...placement,
        positioning: Object.freeze({
          ...placement.positioning,
          horzAnchor: 'page', vertAnchor: 'text', xPt: 10, yPt: 0,
        }),
      }))),
    });
    let pass = 0;

    const result = take(source, 100, startTableFragmentCursor(), {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 180, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points', flowDomainId: 'logical-page:0',
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      reacquirePageDependentBlock: () => {
        pass += 1;
        const settledLineCount = Math.min(pass + 1, 6);
        return paragraph(
          `settling-${settledLineCount}`,
          Array.from({ length: settledLineCount }, () => 10),
        );
      },
    });

    expect(pass).toBe(6);
    expect(result.fragment?.rows[0]?.cells[0]?.blocks[0]?.layout).toMatchObject({
      lines: { length: 6 },
    });
  });

  it('rejects a deterministic final-frame cycle when retained line state changes', () => {
    const nested = acquisition([row(0, 10)]);
    const retained = withNestedFloatingTable(acquisition([row(0, 20)]), nested);
    const source = Object.freeze({
      ...retained,
      floatingTables: Object.freeze(retained.floatingTables.map((placement) => Object.freeze({
        ...placement,
        positioning: Object.freeze({
          ...placement.positioning,
          horzAnchor: 'page', vertAnchor: 'text', xPt: 10, yPt: 0,
        }),
      }))),
    });
    const cycle = [
      paragraph('cycle-a', [20], 1),
      paragraph('cycle-b', [20], 2),
    ] as const;
    let pass = 0;

    expect(() => take(source, 100, startTableFragmentCursor(), {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 180, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points', flowDomainId: 'logical-page:0',
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      reacquirePageDependentBlock: () => cycle[pass++ % cycle.length]!,
    })).toThrow(/NON_CONVERGENCE.*floating table final-frame reflow did not converge/i);
    expect(pass).toBe(3);
  });

  it('resolves an owned float independently of an earlier unowned occurrence', () => {
    const nested = acquisition([row(0, 10)]);
    const firstCell = row(0, 60).cells[0]!;
    const inputRow: TableRowLayoutInput = {
      ...row(0, 60),
      cells: [
        {
          ...firstCell,
          id: 'slow-cell',
          blocks: [
            { layout: paragraph('slow-leading', [30]), sourceBlockIndex: 0 },
            { layout: paragraph('slow-anchor', [30]), sourceBlockIndex: 2 },
          ],
        },
        {
          ...firstCell,
          id: 'fast-cell',
          columnStart: 1,
          blocks: [{ layout: paragraph('fast-anchor', [30]), sourceBlockIndex: 2 }],
        },
      ],
    };
    const base = acquisition([inputRow]);
    const positioning = Object.freeze({
      leftFromTextPt: 0, rightFromTextPt: 0, topFromTextPt: 0, bottomFromTextPt: 0,
      horzAnchor: 'page', horzSpecified: true, vertAnchor: 'page', xPt: 10, yPt: 10,
    });
    const source: RetainedTableAcquisition = Object.freeze({
      ...base,
      nestedById: Object.freeze({ [nested.layout.id]: nested }),
      floatingTables: Object.freeze(['slow-cell', 'fast-cell'].map((hostCellId, index) => (
        Object.freeze({
          hostCellId,
          sourceBlockIndex: index === 0 ? 1 : 3,
          anchorBlockIndex: 2,
          tableId: nested.layout.id,
          overlap: 'never' as const,
          positioning,
        })
      ))),
    });
    const result = take(source, 30, startTableFragmentCursor(), {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 300, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 280, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 200, heightPt: 80 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points', flowDomainId: 'logical-page:0',
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      reacquirePageDependentBlock: (request) => request.acquired,
    });

    expect(result.fragment?.rows[0]?.cells.map((cell) => cell.contentRanges)).toEqual([
      [{ kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 }],
      [{ kind: 'paragraph', blockIndex: 2, lineStart: 0, lineEnd: 1 }],
    ]);
    expect(result.floatingTablePlacements).toHaveLength(1);
    expect(result.floatingTablePlacements?.[0]).toMatchObject({
      xPt: 10,
      yPt: 10,
      source: { hostCellId: 'fast-cell' },
    });
    expect(result.floatingTableRegistryDelta?.entries).toMatchObject([
      { paragraphId: 0 },
    ]);
    expect(result.floatingTableRegistryDelta?.nextParagraphId).toBe(1);
  });

  it('restarts from the base when reflow shrinks the selected owner set', () => {
    const nested = acquisition([row(0, 10)]);
    const baseRow = row(0, 40);
    const host = baseRow.cells[0]!;
    const inputRow: TableRowLayoutInput = {
      ...baseRow,
      cells: [{
        ...host,
        blocks: [
          { layout: paragraph('first-selected-anchor', [20]), sourceBlockIndex: 1 },
          { layout: paragraph('later-removed-anchor', [20]), sourceBlockIndex: 3 },
        ],
      }],
    };
    const base = acquisition([inputRow]);
    const positioning = Object.freeze({
      leftFromTextPt: 0, rightFromTextPt: 0, topFromTextPt: 0, bottomFromTextPt: 0,
      horzAnchor: 'page', horzSpecified: true, vertAnchor: 'page', xPt: 10, yPt: 10,
    });
    const source: RetainedTableAcquisition = Object.freeze({
      ...base,
      nestedById: Object.freeze({ [nested.layout.id]: nested }),
      floatingTables: Object.freeze([0, 2].map((sourceBlockIndex, index) => Object.freeze({
        hostCellId: host.id,
        sourceBlockIndex,
        anchorBlockIndex: index === 0 ? 1 : 3,
        tableId: nested.layout.id,
        overlap: 'never' as const,
        positioning,
      }))),
    });
    const reacquired: number[] = [];

    const result = take(source, 40, startTableFragmentCursor(), {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 300, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 280, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points', flowDomainId: 'logical-page:0',
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      reacquirePageDependentBlock: (request) => {
        reacquired.push(request.sourceBlockIndex);
        return request.sourceBlockIndex === 1
          ? paragraph('first-selected-wrapped', [20, 20])
          : request.acquired;
      },
    });

    expect(reacquired).toContain(3);
    expect(reacquired.slice(-2)).toEqual([1, 1]);
    expect(result.floatingTablePlacements).toHaveLength(1);
    expect(result.floatingTablePlacements?.[0]?.source.anchorBlockIndex).toBe(1);
    expect(result.floatingTableRegistryDelta).toMatchObject({
      baseNextParagraphId: 0,
      nextParagraphId: 1,
      entries: [{ paragraphId: 0 }],
    });
  });

  it('emits the largest fitting row prefix and preserves one column authority', () => {
    const source = acquisition([row(0, 30), row(1, 30), row(2, 30)]);

    const first = take(source, 65);
    expect(first.requiresFreshPage).toBe(false);
    expect(first.fragment?.rows.map((item) => item.logicalRowIndex)).toEqual([0, 1]);
    expect(first.fragment?.columnWidthsPt).toBe(source.layout.columnWidthsPt);
    expect(first.fragment?.advancePt).toBe(60);
    expect(first.nextCursor).toMatchObject({ rowIndex: 2, rowFragmentIndex: 0 });

    const second = take(source, 65, first.nextCursor!);
    expect(second.fragment?.rows.map((item) => item.logicalRowIndex)).toEqual([2]);
    expect(second.nextCursor).toBeNull();
  });

  it('advances past zero-line cell paragraphs and keeps the following row after a short continuation', () => {
    const template = row(0, 60);
    const makeCell = (
      id: string,
      columnStart: number,
      blocks: TableRowLayoutInput['cells'][number]['blocks'],
    ) => ({
      ...template.cells[0]!,
      id,
      columnStart,
      blocks,
    });
    const source = acquisition([{
      ...template,
      cells: [
        makeCell('deferred-cell-a', 0, [
          { layout: paragraph('zero-line-a', []), sourceBlockIndex: 0 },
          { layout: paragraph('deferred-a', [60]), sourceBlockIndex: 1 },
        ]),
        makeCell('deferred-cell-b', 1, [
          { layout: paragraph('zero-line-b', []), sourceBlockIndex: 0 },
          { layout: paragraph('deferred-b', [60]), sourceBlockIndex: 1 },
        ]),
        makeCell('completed-sibling', 2, Array.from({ length: 5 }, (_, index) => ({
          layout: paragraph(`sibling-${index}`, [10]),
          sourceBlockIndex: index,
        }))),
      ],
    }, row(1, 20)]);

    const first = take(source, 50);
    const second = take(source, 100, first.nextCursor!);

    expect(first.fragment?.advancePt).toBe(50);
    expect(first.nextCursor).toMatchObject({
      rowIndex: 0,
      rowFragmentIndex: 1,
      cells: [
        { blockIndex: 1 },
        { blockIndex: 1 },
        { blockIndex: 5 },
      ],
    });
    expect(second.fragment?.advancePt).toBe(80);
    expect(second.fragment?.rows.map((item) => item.logicalRowIndex)).toEqual([0, 1]);
    expect(second.nextCursor).toBeNull();
    expect(second.requiresFreshPage).toBe(false);
  });

  it('retains an over-page indivisible unit, clipped, on a fresh page', () => {
    // Moving on cannot gain space, so the first unit is kept and clipped to
    // the band (ECMA-376 §17.4.6 lets the row continue) instead of failing.
    const retained = paragraph('unplaceable-zero-line', []);
    const unplaceable = {
      ...retained,
      flowBounds: { ...retained.flowBounds, heightPt: 120 },
      inkBounds: { ...retained.inkBounds, heightPt: 120 },
      advancePt: 120,
    };
    const source = acquisition([row(0, 120, { paragraph: unplaceable })]);

    const result = take(source, 100, startTableFragmentCursor(), { freshPageHeightPt: 100 });
    expect(result.requiresFreshPage).toBe(false);
    expect(result.nextCursor).toBeNull();
    expect(result.fragment?.advancePt).toBe(100);
    expect(result.fragment?.clipBounds?.heightPt).toBe(100);
    expect(result.fragment?.unpaintedOverflowPt).toBe(20);
  });

  it('cuts a page-end-clipped fragment at the page bottom only, keeping edge-centred side borders', () => {
    // Vertical table borders straddle the table edge; the page-end clip must
    // not shave their outer half off the continued fragment.
    const rule = { widthPt: 4, color: '000000', authoredStyle: 'single' };
    const ruledRow = row(0, 120, { paragraph: paragraph('over-page-line', [120]) });
    const source = acquisition([{
      ...ruledRow,
      cells: ruledRow.cells.map((cell) => ({
        ...cell, borders: { ...noBorders, left: rule, right: rule },
      })),
    }]);

    const fragment = take(source, 100).fragment!;
    // Content, fills and cell-anchored drawings keep the flow-box clip.
    expect(fragment.clipBounds).toEqual(fragment.flowBounds);
    const clip = fragment.borderClipBounds!;
    expect(clip.yPt + clip.heightPt).toBe(fragment.flowBounds.yPt + 100);
    const sides = fragment.borders.filter((border) => border.from.xPt === border.to.xPt);
    expect(sides.length).toBeGreaterThan(0);
    for (const border of sides) {
      expect(clip.xPt).toBeLessThanOrEqual(border.from.xPt - border.widthPt / 2);
      expect(clip.xPt + clip.widthPt).toBeGreaterThanOrEqual(border.from.xPt + border.widthPt / 2);
    }
  });

  // LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP: fresh-band recovery of cell units
  // that no page can hold.
  const rangesOf = (result: ReturnType<typeof take>, rowIndex = 0) =>
    result.fragment?.rows[rowIndex]?.cells.map((cell) => cell.contentRanges);

  it('clips an over-page first cell line on a fresh page and continues the cell on the next page', () => {
    const source = acquisition([cellsRow(0, [[
      paragraph('over-page-line', [120]),
      paragraph('following', [10, 10]),
    ]])]);

    const first = take(source, 100);
    expect(first.requiresFreshPage).toBe(false);
    expect(rangesOf(first)).toEqual([[{ kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 }]]);
    expect(first.fragment?.advancePt).toBe(100);
    expect(first.fragment?.clipBounds?.heightPt).toBe(100);
    expect(first.fragment?.unpaintedOverflowPt).toBe(20);
    expect(first.nextCursor).toMatchObject({ rowIndex: 0, rowFragmentIndex: 1, cells: [{ blockIndex: 1 }] });

    const second = take(source, 100, first.nextCursor!);
    expect(rangesOf(second)).toEqual([[{ kind: 'paragraph', blockIndex: 1, lineStart: 0, lineEnd: 2 }]]);
    expect(second.fragment?.advancePt).toBe(20);
    expect(second.fragment?.clipBounds).toBeUndefined();
    expect(second.nextCursor).toBeNull();
  });

  type PaintedTable = Readonly<{
    flowBounds: { yPt: number; heightPt: number };
    clipBounds?: { yPt: number; heightPt: number };
    rows: readonly Readonly<{ cells: readonly Readonly<{
      contentBounds: { yPt: number };
      blocks: readonly Readonly<{ offsetPt: number; layout: ParagraphLayout | PaintedTable & { kind: 'table' } }>[];
    }>[] }>[];
  }>;
  /** Every cell line painted inside its table's clip, nested fragments
   * included, as `paragraph:line`. A nested fragment counts only when its own
   * clipped box lies inside the enclosing band. */
  const paintedLines = (table: PaintedTable): string[] => {
    const clip = table.clipBounds ?? table.flowBounds;
    const bottomPt = clip.yPt + clip.heightPt + 1e-6;
    return table.rows.flatMap((item) => item.cells.flatMap((cell) => cell.blocks.flatMap((block) => {
      const layout = block.layout;
      const originPt = cell.contentBounds.yPt + block.offsetPt;
      if (layout.kind === 'table') {
        const nestedClip = layout.clipBounds ?? layout.flowBounds;
        return originPt >= clip.yPt - 1e-6 && originPt + nestedClip.heightPt <= bottomPt
          ? paintedLines(layout) : [];
      }
      return layout.lines.flatMap((line) => {
        const topPt = originPt + line.bounds.yPt - layout.flowBounds.yPt;
        // Slices extend the source paragraph id.
        return topPt >= clip.yPt - 1e-6 && topPt + line.advancePt <= bottomPt
          ? [`${layout.id.split(':')[0]}:${line.range.start}`] : [];
      });
    })));
  };
  const visibleLines = (result: ReturnType<typeof take>): string[] =>
    result.fragment ? paintedLines(result.fragment as unknown as PaintedTable) : [];
  /** Take fragments on fresh 100pt pages until the table ends. */
  const takeAll = (
    source: RetainedTableAcquisition,
    overrides: Partial<TableFragmentContext> = {},
  ): ReturnType<typeof take>[] => {
    const results: ReturnType<typeof take>[] = [];
    let cursor: ReturnType<typeof take>['nextCursor'] = startTableFragmentCursor();
    while (cursor && results.length < 4) {
      const result = take(source, 100, cursor, overrides);
      expect(result.requiresFreshPage).toBe(false);
      results.push(result);
      cursor = result.nextCursor;
    }
    expect(cursor).toBeNull();
    return results;
  };

  it('admits cell text past a layoutInCell containment no fresh band can hold', () => {
    // The drawing's containment ends 120pt below its paragraph top, past any
    // 100pt band. It stops charging admission only on a fresh band; the text
    // keeps flowing instead of one line per page.
    const anchored = withContainedDrawing(
      paragraph('contained-anchor', [10, 10, 10]),
      { xPt: 0, yPt: 90, widthPt: 20, heightPt: 30 },
    );
    const source = acquisition([cellsRow(0, [[anchored, paragraph('after-anchor', [10])]])]);

    // Relocating can still gain space: the containment keeps charging.
    expect(take(source, 60).requiresFreshPage).toBe(true);

    const fresh = take(source, 100);
    expect(rangesOf(fresh)).toEqual([[
      { kind: 'whole', blockIndex: 0 },
      { kind: 'whole', blockIndex: 1 },
    ]]);
    expect(fresh.nextCursor).toBeNull();
    // The drawing itself (30pt) fits a band, so the left-out interval does
    // not grow the row; the drawing is clipped with the fragment.
    expect(fresh.fragment?.advancePt).toBe(40);
    expect(fresh.fragment?.clipBounds?.heightPt).toBe(40);
    expect(visibleLines(fresh)).toHaveLength(4);
  });

  it('paints every recovered line once beside a drawing that starts above its text', () => {
    // Containment from -20pt to +120pt of its paragraph: no 100pt band holds
    // it. Materialization must not move the admitted text down by the 20pt
    // above it, and a bottom-aligned sibling must not align against the
    // over-band row; otherwise admitted lines are clipped with the cursor
    // already past them.
    const anchored = withContainedDrawing(
      paragraph('raised-anchor', Array.from({ length: 12 }, () => 10)),
      { xPt: 0, yPt: -20, widthPt: 20, heightPt: 140 },
    );
    const source = acquisition([bottomAlignedSecondCell(
      cellsRow(0, [[anchored], [paragraph('bottom-aligned', [10])]]),
    )]);
    const seen = takeAll(source).flatMap(visibleLines);
    expect(seen.sort()).toEqual([
      ...Array.from({ length: 12 }, (_, line) => `raised-anchor:${line}`),
      'bottom-aligned:0',
    ].sort());
  });

  it('anchors a floating table to the recovered placement of its paragraph', () => {
    // Materialization puts the recovered text at the cell top, not 20pt below
    // the drawing that starts above it; a text-relative float follows it.
    const anchored = withContainedDrawing(
      paragraph('float-anchor', [10, 10, 10, 10]),
      { xPt: 0, yPt: -20, widthPt: 20, heightPt: 140 },
    );
    const floating = acquisition([row(0, 10)], 'floating-table');
    const source = withNestedFloatingTable(acquisition([cellsRow(0, [[anchored]])]), floating);

    const results = takeAll(source, {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 120 },
        margin: { xPt: 10, yPt: 20, widthPt: 100, heightPt: 100 },
        column: { xPt: 10, yPt: 20, widthPt: 100, heightPt: 100 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points', flowDomainId: 'logical-page:1',
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      reacquirePageDependentBlock: (request: { acquired: ParagraphLayout }) => request.acquired,
    } as unknown as Partial<TableFragmentContext>);
    expect(results).toHaveLength(1);
    const fragment = results[0]!.fragment!;
    const cell = fragment.rows[0]!.cells[0]!;
    const paintedTopPt = cell.contentBounds.yPt + cell.blocks[0]!.offsetPt;
    const [placement] = results[0]!.floatingTablePlacements ?? [];
    expect(placement?.source.anchorBounds.yPt).toBe(paintedTopPt);
    // The text-relative float (6pt below its anchor) stays inside the band.
    expect(placement?.yPt).toBe(paintedTopPt + 6);
    // take() places the fragment at y=20 in a 100pt band.
    expect(placement!.bounds.yPt + placement!.bounds.heightPt).toBeLessThanOrEqual(120);
    expect(results.flatMap(visibleLines).sort()).toEqual([
      'float-anchor:0', 'float-anchor:1', 'float-anchor:2', 'float-anchor:3',
    ]);
  });

  it.each([
    // word-parallel-paragraph-row-cut rejects the short cell's progress alone;
    // the recovery is decided after it, so both cells share one clipped page.
    ['word', 1],
    // No such rule: the short cell goes first, the tall one is recovered next.
    ['standard', 2],
  ] as const)(
    'recovers a blocked cell beside a progressing cell on a fresh page (%s)',
    (compatibility, expectedPages) => {
      const source = acquisition([cellsRow(0, [
        [paragraph('tall', [120])],
        [paragraph('short', [10])],
      ])]);
      let cursor: ReturnType<typeof take>['nextCursor'] = startTableFragmentCursor();
      const tallPages: number[] = [];
      let pages = 0;
      while (cursor && pages < 3) {
        const result = take(source, 100, cursor, { compatibility });
        expect(result.requiresFreshPage).toBe(false);
        if (rangesOf(result)?.[0]?.length) tallPages.push(pages);
        pages += 1;
        cursor = result.nextCursor;
        if (!cursor) {
          expect(result.fragment?.clipBounds?.heightPt).toBe(100);
          expect(result.fragment?.unpaintedOverflowPt).toBe(20);
        }
      }
      expect(cursor).toBeNull();
      expect(pages).toBe(expectedPages);
      expect(tallPages).toEqual([expectedPages - 1]);
    },
  );

  it('recovers a body row continued below a repeated header on a fresh page', () => {
    const header = cellsRow(0, [[paragraph('header', [20])]], { repeatedHeader: true });
    const body = cellsRow(1, [[paragraph('body', [10, 120, 10])]]);
    const source = acquisition([header, body]);

    const first = take(source, 100);
    expect(rangesOf(first, 1)).toEqual([[{ kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 }]]);
    expect(first.fragment?.clipBounds).toBeUndefined();

    const second = take(source, 100, first.nextCursor!);
    expect(second.fragment?.rows.map((item) => item.ownership)).toEqual(['repeated-header', 'source']);
    expect(rangesOf(second, 1)).toEqual([[{ kind: 'paragraph', blockIndex: 0, lineStart: 1, lineEnd: 2 }]]);
    expect(second.fragment?.advancePt).toBe(100);
    expect(second.fragment?.clipBounds?.heightPt).toBe(100);

    const third = take(source, 100, second.nextCursor!);
    expect(third.fragment?.rows.map((item) => item.ownership)).toEqual(['repeated-header', 'source']);
    expect(rangesOf(third, 1)).toEqual([[{ kind: 'paragraph', blockIndex: 0, lineStart: 2, lineEnd: 3 }]]);
    expect(third.fragment?.advancePt).toBe(30);
    expect(third.nextCursor).toBeNull();
  });

  it('requests a fresh page for an unbreakable row that fits the fresh band', () => {
    const source = acquisition([row(0, 70, { cantSplit: true })]);
    const cursor = startTableFragmentCursor();

    const result = take(source, 40, cursor);

    expect(result.fragment).toBeNull();
    expect(result.requiresFreshPage).toBe(true);
    expect(result.nextCursor).toEqual(cursor);
  });

  it('defers a split row when its cell-owned anchor would paint beyond the page', () => {
    const first = paragraph('anchored', [20]);
    const anchored = layoutParagraph({
      ...first,
      lines: first.lines.map((line) => ({
        ...line,
        placements: [...line.placements, {
          kind: 'drawing' as const,
          range: line.range,
          drawingId: 'cell-owned-anchor',
          bounds: { xPt: 0, yPt: 10, widthPt: 20, heightPt: 70 },
          advancePt: 0,
        }],
      })),
      drawings: [{
        kind: 'drawing', id: 'cell-owned-anchor', source: first.source,
        flowDomainId: first.flowDomainId, ordinaryFlow: false,
        flowBounds: { xPt: 0, yPt: 10, widthPt: 20, heightPt: 70 },
        inkBounds: { xPt: 0, yPt: 10, widthPt: 20, heightPt: 70 },
        advancePt: 0, commands: [],
        anchorLayer: {
          occurrenceId: 'cell-owned-anchor', behindDoc: false,
          relativeHeight: 1, sourceOrder: 0,
          horizontalOwnership: 'host', verticalOwnership: 'host',
          layoutInCell: true,
        },
      }],
    });
    const base = row(0, 49, { heightRule: 'atLeast', paragraph: anchored });
    const source = acquisition([{
      ...base,
      cells: [{
        ...base.cells[0]!,
        blocks: [anchored, paragraph('trailing-1', [20]), paragraph('trailing-2', [20]),
          paragraph('trailing-3', [20]), paragraph('trailing-4', [20])]
          .map((layout, sourceBlockIndex) => ({
            layout, sourceBlockIndex,
          })),
      }],
    }]);

    const constrained = take(source, 60, startTableFragmentCursor(), {
      freshPageHeightPt: 150,
    });
    expect(constrained.fragment).toBeNull();
    expect(constrained.requiresFreshPage).toBe(true);

    const stillVisible = take(source, 90, startTableFragmentCursor(), {
      freshPageHeightPt: 150,
    });
    expect(stillVisible.fragment?.rows[0]?.fragmentIndex).toBe(0);
    expect(stillVisible.nextCursor?.rowFragmentIndex).toBe(1);

    const fresh = take(source, 150, startTableFragmentCursor(), {
      freshPageHeightPt: 150,
    });
    expect(fresh.fragment?.rows).toHaveLength(1);
    expect(fresh.nextCursor).toBeNull();

    const preceding = row(0, 20);
    const following = { ...base, logicalRowIndex: 1, cells: source.input.rows[0]!.cells };
    const withPrecedingRow = acquisition([preceding, following]);
    const cut = take(withPrecedingRow, 80, startTableFragmentCursor(), {
      freshPageHeightPt: 150,
    });
    expect(cut.fragment?.rows.map((item) => item.logicalRowIndex)).toEqual([0]);
    expect(cut.nextCursor?.rowIndex).toBe(1);
    expect(cut.nextCursor?.rowFragmentIndex).toBe(0);

    // The drawing of a centred or low cell is measured where it is painted:
    // the shift of the content counts once. The 100pt cell holds one 20pt
    // line, so the drawing ends at 40 + 80 or at 80 + 80.
    const aligned = (vAlign: 'center' | 'bottom', availablePt: number) => take(acquisition([{
      ...base,
      heightPt: 100,
      cells: [{ ...base.cells[0]!, vAlign, blocks: [{ layout: anchored, sourceBlockIndex: 0 }] }],
    }]), availablePt, startTableFragmentCursor(), { freshPageHeightPt: 300 }).fragment;
    expect(aligned('center', 121)?.rows).toHaveLength(1);
    expect(aligned('center', 119)).toBeNull();
    expect(aligned('bottom', 161)?.rows).toHaveLength(1);
    expect(aligned('bottom', 159)).toBeNull();

    // The blocks of a turned cell run along its turned axis, so they say
    // nothing about the end of the page.
    const turned = take(acquisition([preceding, {
      ...base,
      logicalRowIndex: 1,
      heightPt: 60,
      cells: [{
        ...base.cells[0]!,
        verticalText: { mode: 'vert' as const, lineLengthPt: 60, requiredLineLengthPt: 60 },
        blocks: [{ layout: anchored, sourceBlockIndex: 0 }],
      }],
    }]), 90, startTableFragmentCursor(), { freshPageHeightPt: 300 }).fragment;
    expect(turned?.rows).toHaveLength(2);
  });

  it('keeps a table-cell paragraph widow off the next page', () => {
    const original = row(0, 30, { paragraph: paragraph('cell-widow', [10, 10, 10]) });
    const source = acquisition([{
      ...original,
      cells: [{
        ...original.cells[0]!,
        blocks: [{
          layout: original.cells[0]!.blocks[0]!.layout,
          sourceBlockIndex: 0,
          widowControl: true,
        }],
      }],
    }]);

    const result = take(source, 20, startTableFragmentCursor(), {
      freshPageHeightPt: 30,
    });

    expect(result.fragment).toBeNull();
    expect(result.requiresFreshPage).toBe(true);
  });

  it('moves a keepLines cell paragraph while allowing an ordinary row to split', () => {
    const original = row(0, 30, { paragraph: paragraph('cell-lines', [10, 10, 10]) });
    const withPolicy = (keepLines: boolean) => acquisition([{
      ...original,
      cells: [{
        ...original.cells[0]!,
        blocks: [{
          layout: original.cells[0]!.blocks[0]!.layout,
          sourceBlockIndex: 0,
          keepLines,
          widowControl: false,
        }],
      }],
    }]);

    const kept = take(withPolicy(true), 20, startTableFragmentCursor(), {
      freshPageHeightPt: 30,
    });
    const ordinary = take(withPolicy(false), 20, startTableFragmentCursor(), {
      freshPageHeightPt: 30,
    });

    expect(kept.requiresFreshPage).toBe(true);
    expect(kept.fragment).toBeNull();
    expect(ordinary.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 2 },
    ]);
  });

  it('moves a fully retained exact-height row instead of discarding its authored box', () => {
    const source = acquisition([row(0, 90, {
      heightRule: 'exact',
      paragraph: paragraph('complete-content', [20]),
    })]);
    const cursor = startTableFragmentCursor();

    const constrained = take(source, 80, cursor);

    expect(constrained.fragment).toBeNull();
    expect(constrained.requiresFreshPage).toBe(true);
    expect(constrained.nextCursor).toEqual(cursor);

    const fresh = take(source, 100, cursor);
    expect(fresh.fragment?.advancePt).toBe(90);
    expect(fresh.nextCursor).toBeNull();
  });

  it('clips overflowing content to a fitting exact row instead of creating continuations', () => {
    const retainedContent = paragraph('overflowing-exact-content', [30, 30, 30]);
    const source = acquisition([row(0, 40, {
      heightRule: 'exact',
      paragraph: retainedContent,
    })]);

    expect(source.layout.rows[0]).toMatchObject({
      heightPt: 40,
      contentHeightPt: 90,
    });

    const result = take(source, 50, startTableFragmentCursor(), {
      freshPageHeightPt: 50,
    });

    expect(result.requiresFreshPage).toBe(false);
    expect(result.fragment?.advancePt).toBe(40);
    expect(result.fragment?.flowBounds.heightPt).toBe(40);
    expect(result.fragment?.rows).toHaveLength(1);
    expect(result.fragment?.rows[0]?.flowBounds.heightPt).toBe(40);
    expect(result.fragment?.rows[0]?.cells[0]?.flowBounds.heightPt).toBe(40);
    const retainedBlock = result.fragment?.rows[0]?.cells[0]?.blocks[0]?.layout;
    expect(retainedBlock).toMatchObject({
      id: retainedContent.id,
      kind: 'paragraph',
      flowBounds: { heightPt: 90 },
      lines: [{}, {}, {}],
    });
    expect(retainedBlock?.kind === 'paragraph' ? retainedBlock.continuation : null)
      .toBeUndefined();
    expect(result.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'whole', blockIndex: 0 },
    ]);
    expect(result.nextCursor).toBeNull();
    expect(source.input.rows[0]).toMatchObject({ heightPt: 40, heightRule: 'exact' });
  });

  it('fits exact rows by the resolved track including Word bottom padding', () => {
    const exact = row(0, 40, {
      heightRule: 'exact',
      paragraph: paragraph('padded-exact-content', [30, 30, 30]),
    });
    const source = acquisition([{
      ...exact,
      cells: exact.cells.map((cell) => ({
        ...cell,
        margins: { ...cell.margins, bottomPt: 5 },
      })),
    }]);

    expect(source.input.rows[0]?.heightPt).toBe(40);
    expect(source.layout.rows[0]).toMatchObject({
      heightPt: 45,
      contentHeightPt: 95,
    });

    const result = take(source, 45, startTableFragmentCursor(), {
      freshPageHeightPt: 45,
    });

    expect(result.fragment?.advancePt).toBe(45);
    expect(result.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'whole', blockIndex: 0 },
    ]);
    expect(result.nextCursor).toBeNull();
  });

  it('still splits an exact row whose authored box exceeds the fresh page band', () => {
    const source = acquisition([row(0, 120, {
      heightRule: 'exact',
      paragraph: paragraph('over-page-exact', [40, 40, 40]),
    })]);

    const first = take(source, 100, startTableFragmentCursor(), {
      freshPageHeightPt: 100,
      compatibility: 'standard',
    });

    expect(first.requiresFreshPage).toBe(false);
    expect(first.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 2 },
    ]);
    expect(first.nextCursor).toMatchObject({ rowIndex: 0, rowFragmentIndex: 1 });
    expect(source.input.rows[0]).toMatchObject({ heightPt: 120, heightRule: 'exact' });
  });

  it('keeps the largest fitting exact-row prefix before considering a fresh page', () => {
    const source = acquisition([
      row(0, 50, { heightRule: 'exact', paragraph: paragraph('first', [20]) }),
      row(1, 50, { heightRule: 'exact', paragraph: paragraph('second', [20]) }),
    ]);

    const result = take(source, 90);

    expect(result.requiresFreshPage).toBe(false);
    expect(result.fragment?.rows.map((item) => item.logicalRowIndex)).toEqual([0]);
    expect(result.fragment?.advancePt).toBe(50);
    expect(result.nextCursor).toMatchObject({ rowIndex: 1, rowFragmentIndex: 0 });
  });

  it('splits an over-page cantSplit row in standard mode', () => {
    const source = acquisition([row(0, 120, {
      cantSplit: true,
      paragraph: paragraph('standard-over-page', [40, 40, 40]),
    })]);

    const result = take(source, 100, startTableFragmentCursor(), {
      compatibility: 'standard',
    });

    expect(result.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 2 },
    ]);
    expect(result.nextCursor).toMatchObject({ rowIndex: 0, rowFragmentIndex: 1 });
  });

  it('cuts a producer row that overflows only by the appended bottom rule', () => {
    const rule = { widthPt: 12, color: '000000', authoredStyle: 'single' };
    const ruled = (index: number, cutsInPlace: boolean) => {
      const base = row(index, 40, { paragraph: paragraph(`ruled-${index}`, [10, 10, 10, 10]) });
      return {
        ...base,
        ...(cutsInPlace ? { cutsInPlace: true as const } : {}),
        cells: base.cells.map((cell) => ({
          ...cell,
          borders: { ...noBorders, top: index > 0 ? rule : null, bottom: rule },
        })),
      };
    };
    // 40 + (12 + 40) of rows fit 97 pt, but not with the 12 pt rule a page
    // slice appends below its last row (the table's own last row, row 2,
    // counts it in its height).
    const deferred = take(acquisition([ruled(0, false), ruled(1, false), ruled(2, false)]), 97);
    expect(deferred.fragment?.rows.map((item) => item.logicalRowIndex)).toEqual([0]);
    const cut = take(acquisition([ruled(0, true), ruled(1, true), ruled(2, true)]), 97);
    expect(cut.fragment?.rows.map((item) => [item.logicalRowIndex, item.fragmentIndex]))
      .toEqual([[0, 0], [1, 0]]);
    expect(cut.fragment?.rows[1]?.cells[0]?.contentRanges).toEqual([
      { kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 3 },
    ]);
    expect(cut.fragment!.advancePt).toBeLessThanOrEqual(97);
    expect(cut.nextCursor).toMatchObject({ rowIndex: 1, rowFragmentIndex: 1 });
  });

  it('clips an over-page cantSplit row to the fresh Word page band without continuation', () => {
    const source = acquisition([row(0, 120, {
      cantSplit: true,
      paragraph: paragraph('word-over-page', [40, 40, 40]),
    })]);

    const result = take(source, 100);

    expect(result.fragment?.advancePt).toBe(100);
    expect(result.fragment?.flowBounds.heightPt).toBe(100);
    expect(result.fragment?.clipBounds?.heightPt).toBe(100);
    expect(result.fragment?.unpaintedOverflowPt).toBe(20);
    expect(result.nextCursor).toBeNull();
  });

  it('splits a paragraph by retained line boundaries without reacquiring text', () => {
    const retained = paragraph('multi-line', [20, 20, 20]);
    const source = acquisition([row(0, 60, { paragraph: retained })]);

    const first = take(source, 45);
    const firstParagraph = first.fragment?.rows[0]?.cells[0]?.blocks[0]?.layout;
    expect(firstParagraph?.kind).toBe('paragraph');
    expect(firstParagraph && firstParagraph.kind === 'paragraph'
      ? firstParagraph.continuation : null).toEqual({
      lineStart: 0, lineEnd: 2, continuesFromPrevious: false, continuesOnNext: true,
    });
    expect(first.fragment?.rows[0]?.fragmentIndex).toBe(0);
    expect(first.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 2 },
    ]);

    const second = take(source, 45, first.nextCursor!);
    const secondParagraph = second.fragment?.rows[0]?.cells[0]?.blocks[0]?.layout;
    expect(secondParagraph && secondParagraph.kind === 'paragraph'
      ? secondParagraph.continuation : null).toEqual({
      lineStart: 2, lineEnd: 3, continuesFromPrevious: true, continuesOnNext: false,
    });
    expect(second.fragment?.rows[0]?.fragmentIndex).toBe(1);
    expect(second.nextCursor).toBeNull();
    expect(retained.continuation).toBeUndefined();
  });

  it('repeats only the leading header prefix without consuming source ownership twice', () => {
    const source = acquisition([
      row(0, 20, { repeatedHeader: true }),
      row(1, 20, { repeatedHeader: true }),
      row(2, 40),
      row(3, 40, { repeatedHeader: true }),
    ]);
    const first = take(source, 80);
    const second = take(source, 80, first.nextCursor!);

    expect(first.fragment?.rows.map((item) => [item.logicalRowIndex, item.ownership])).toEqual([
      [0, 'source'], [1, 'source'], [2, 'source'],
    ]);
    expect(second.fragment?.rows.map((item) => [item.logicalRowIndex, item.ownership])).toEqual([
      [0, 'repeated-header'], [1, 'repeated-header'], [3, 'source'],
    ]);
    expect(second.nextCursor).toBeNull();
  });

  it('keeps vMerge source roles immutable when a page boundary cuts the span', () => {
    const source = acquisition([
      row(0, 60, { verticalMerge: 'restart', heightRule: 'exact' }),
      row(1, 60, { verticalMerge: 'continue', heightRule: 'exact' }),
    ]);

    const first = take(source, 60);
    const second = take(source, 60, first.nextCursor!);

    expect(first.fragment?.rows[0]?.cells[0]?.verticalMerge).toBe('restart');
    expect(second.fragment?.rows[0]?.cells[0]?.verticalMerge).toBe('continue');
    expect(second.fragment?.rows[0]?.cells[0]?.visualMergeOwnership).toBe('continuation');
    expect(source.input.rows[1]?.cells[0]?.verticalMerge).toBe('continue');
  });

  it('admits a complete vMerge table by its resolved row tracks', () => {
    const source = acquisition([
      row(0, 20, {
        verticalMerge: 'restart',
        paragraph: paragraph('merged-owner', [20, 20, 20, 20]),
      }),
      row(1, 20, { verticalMerge: 'continue' }),
      row(2, 20, { verticalMerge: 'continue' }),
      row(3, 20, { verticalMerge: 'continue' }),
      row(4, 20),
    ]);

    const result = take(
      source,
      source.layout.advancePt,
      startTableFragmentCursor(),
      { freshPageHeightPt: source.layout.advancePt },
    );

    expect(result.fragment?.advancePt).toBeCloseTo(source.layout.advancePt, 6);
    expect(result.fragment?.rows).toHaveLength(source.input.rows.length);
    expect(result.nextCursor).toBeNull();
  });

  it('does not treat exact height or repeated-header as implicit cantSplit', () => {
    const exact = paragraph('exact', [30, 30]);
    const source = acquisition([
      row(0, 60, { heightRule: 'exact', paragraph: exact, repeatedHeader: true }),
    ]);

    const first = take(source, 35);

    expect(first.requiresFreshPage).toBe(false);
    expect(first.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'paragraph', blockIndex: 0, lineStart: 0, lineEnd: 1 },
    ]);
  });

  it('trims a trailing partial row when a vMerge owner deficit relocates into the truncated span', () => {
    const cell = (
      logicalRowIndex: number,
      columnStart: number,
      verticalMerge: 'none' | 'restart' | 'continue',
      layout: ParagraphLayout | null,
    ): TableCellLayoutInput => ({
      id: `cell-${logicalRowIndex}-${columnStart}`,
      source: { story: 'body', storyInstance: 'body', path: [0, logicalRowIndex, columnStart] },
      columnStart, columnSpan: 1,
      verticalMerge,
      margins: { topPt: 0, rightPt: 0, bottomPt: 0, leftPt: 0 },
      vAlign: 'top' as const, borders: noBorders,
      blocks: layout ? [{ layout, sourceBlockIndex: 0 }] : [],
    });
    const twoColumnRow = (
      logicalRowIndex: number,
      first: ReturnType<typeof cell>,
      second: ParagraphLayout,
    ): TableRowLayoutInput => ({
      id: `row-${logicalRowIndex}`,
      source: { story: 'body', storyInstance: 'body', path: [0, logicalRowIndex] },
      logicalRowIndex,
      cantSplit: false,
      heightPt: null,
      heightRule: 'auto',
      cellSpacingPt: 0,
      exceptionBorders: null,
      alignment: 'left', indentPt: 0,
      repeatedHeader: false,
      cells: [first, cell(logicalRowIndex, 1, 'none', second)],
    });
    // A split plain row's tail completes on this page, after which the vMerge
    // group is admitted by retained track heights. Materializing the
    // fragment-truncated span relocates the owner deficit into the trailing
    // partial row, so the fragment outgrows the page even though every
    // admission fit; pagination must trim back to a whole-row boundary
    // instead of returning an over-page fragment that cannot advance.
    const source = acquisition([
      twoColumnRow(0, cell(0, 0, 'none', paragraph('split-row', [40, 40, 40, 40])), paragraph('r0-side', [40])),
      twoColumnRow(1, cell(1, 0, 'restart', paragraph('merged-owner', [30, 30, 30, 30, 30])), paragraph('r1-side', [40])),
      twoColumnRow(2, cell(2, 0, 'continue', null), paragraph('r2-side', [40])),
      twoColumnRow(3, cell(3, 0, 'continue', null), paragraph('r3-side', [30, 30, 30, 30])),
    ]);
    const tailCursor = Object.freeze({
      rowIndex: 0,
      rowFragmentIndex: 1,
      cells: Object.freeze([
        Object.freeze({ blockIndex: 0, paragraphLineStart: 2, nestedCursor: null, nestedFragmentIndex: 0 }),
        Object.freeze({ blockIndex: 1, paragraphLineStart: 0, nestedCursor: null, nestedFragmentIndex: 0 }),
      ]),
    });

    const first = take(source, 200, tailCursor, { freshPageHeightPt: 200 });

    expect(first.requiresFreshPage).toBe(false);
    expect(first.fragment?.advancePt).toBeLessThanOrEqual(200);
    expect(first.fragment?.rows.map((item) => [item.logicalRowIndex, item.fragmentIndex])).toEqual([[0, 1]]);
    expect(first.nextCursor).toMatchObject({ rowIndex: 1, rowFragmentIndex: 0 });

    const rest = take(source, 200, first.nextCursor!, { freshPageHeightPt: 200 });
    expect(rest.requiresFreshPage).toBe(false);
    expect(rest.fragment?.rows.map((item) => item.logicalRowIndex)).toEqual([1, 2, 3]);
    expect(rest.nextCursor).toBeNull();
  });

  it('reacquires only page-dependent blocks with stable source indices per occurrence', () => {
    const header = row(0, 20, { repeatedHeader: true });
    const dependentHeader = {
      ...header,
      cells: header.cells.map((cell) => ({
        ...cell,
        blocks: cell.blocks.map((block) => ({ ...block, pageDependent: true })),
      })),
    };
    const source = acquisition([dependentHeader, row(1, 60), row(2, 60)]);
    const calls: Array<{
      rowIndex: number;
      cellIndex: number;
      blockIndex: number;
      ownership: string;
      occurrenceId: string;
    }> = [];
    const reacquire: NonNullable<TableFragmentContext['reacquirePageDependentBlock']> = (request) => {
      calls.push({
        rowIndex: request.logicalRowIndex,
        cellIndex: request.logicalCellIndex,
        blockIndex: request.sourceBlockIndex,
        ownership: request.ownership,
        occurrenceId: request.page.occurrenceId,
      });
      return paragraph(`page-${request.page.displayPageNumber}`, [20]);
    };

    const first = take(source, 80, startTableFragmentCursor(), {
      page: { physicalPageIndex: 0, displayPageNumber: 9, occurrenceId: 'page-9' },
      reacquirePageDependentBlock: reacquire,
    });
    const second = take(source, 80, first.nextCursor!, {
      page: { physicalPageIndex: 1, displayPageNumber: 10, occurrenceId: 'page-10' },
      reacquirePageDependentBlock: reacquire,
    });

    expect(calls).toEqual([
      { rowIndex: 0, cellIndex: 0, blockIndex: 0, ownership: 'source', occurrenceId: 'page-9' },
      { rowIndex: 0, cellIndex: 0, blockIndex: 0, ownership: 'repeated-header', occurrenceId: 'page-10' },
    ]);
    expect(first.fragment?.rows[0]?.cells[0]?.blocks[0]?.layout.id).toBe('page-9');
    expect(second.fragment?.rows[0]?.cells[0]?.blocks[0]?.layout.id).toBe('page-10');
    expect(second.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'whole', blockIndex: 0 },
    ]);
    expect(first.fragment?.rows[0]).toMatchObject({
      occurrenceId: 'page-9',
      physicalPageIndex: 0,
      displayPageNumber: 9,
    });
    expect(second.fragment?.rows[0]).toMatchObject({
      occurrenceId: 'page-10',
      physicalPageIndex: 1,
      displayPageNumber: 10,
      ownership: 'repeated-header',
    });
  });

  it('uses reacquired header geometry in the destination-page fit decision', () => {
    const header = row(0, 20, { repeatedHeader: true });
    const dependentHeader = {
      ...header,
      cells: header.cells.map((cell) => ({
        ...cell,
        blocks: cell.blocks.map((block) => ({ ...block, pageDependent: true })),
      })),
    };
    const body = row(1, 60, { paragraph: paragraph('body-lines', [20, 40]) });
    const source = acquisition([dependentHeader, body]);
    const first = take(source, 20);

    const second = take(source, 80, first.nextCursor!, {
      page: { physicalPageIndex: 1, displayPageNumber: 10, occurrenceId: 'page-10' },
      reacquirePageDependentBlock: () => paragraph('wide-page-number', [40]),
    });

    expect(second.fragment?.advancePt).toBe(60);
    expect(second.fragment?.rows.map((item) => [item.logicalRowIndex, item.advancePt])).toEqual([
      [0, 40], [1, 20],
    ]);
    expect(second.nextCursor).toMatchObject({ rowIndex: 1, rowFragmentIndex: 1 });
  });

  // #2495: header rows whose authored exact or atLeast heights exceed every
  // band of the section (the margin band, which a header or footer only
  // narrows) can be repeated on no page, at any width. They are left out of
  // an ordinary body table, below content as well. Header rows that some
  // page may hold (the bound allows them, or only their content exceeds it:
  // an auto row, whose lines may lay out shorter at another width) ask for a
  // fresh page while it offers a taller band (90pt left of 100pt) and are
  // left out of a band no fresh page enlarges (#2501), in any table context.
  it.each([
    ['exact header rows no page holds', 'exact', 100, 90, [1, 2]],
    ['atLeast header rows no page holds', 'atLeast', 100, 90, [1, 2]],
    ['exact header rows a page may hold, below content', 'exact', 130, 90, null],
    ['auto header rows whose content exceeds every band, below content', 'auto', 100, 90, null],
    ['exact header rows a page may hold, on a fresh band', 'exact', 130, 100, [1, 2]],
    ['auto header rows whose content exceeds every band, on a fresh band', 'auto', 100, 100, [1, 2]],
    ['auto header rows of a table outside the body, on a fresh band', 'auto', undefined, 100, [1, 2]],
  ] as const)('repeats %s accordingly', (_name, heightRule, pageBandBoundPt, availablePt, rows) => {
    const source = acquisition([row(0, 120, { repeatedHeader: true, heightRule }), row(1, 20), row(2, 20)]);
    const next = take(source, availablePt, Object.freeze({ rowIndex: 1, rowFragmentIndex: 0, cells: Object.freeze([]) }), {
      ...(pageBandBoundPt === undefined ? {} : { pageBandBoundPt }),
    });
    expect(next.requiresFreshPage).toBe(rows === null);
    expect(next.fragment?.rows.map((item) => item.logicalRowIndex) ?? null).toEqual(rows);
  });

  it('continues a nested retained table with its own immutable cursor', () => {
    const nested = acquisition([row(0, 30), row(1, 30)]);
    const outerRow = row(0, 60);
    const outerInput: TableLayoutInput = {
      ...acquisition([outerRow]).input,
      rows: [{
        ...outerRow,
        cells: [{
          ...outerRow.cells[0]!,
          blocks: [{ layout: nested.layout, sourceBlockIndex: 0 }],
        }],
      }],
    };
    const outer = acquisition(outerInput.rows);
    const source: RetainedTableAcquisition = Object.freeze({
      ...outer,
      input: outerInput,
      nestedById: Object.freeze({ [nested.layout.id]: nested }),
    });

    const first = take(source, 35);
    const second = take(source, 35, first.nextCursor!);

    expect(first.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'nested-table', blockIndex: 0, childFragmentIndex: 0 },
    ]);
    expect(second.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'nested-table', blockIndex: 0, childFragmentIndex: 1 },
    ]);
    expect(second.nextCursor).toBeNull();
  });

  it('probes a later float anchor after only the remaining nested-table fragment', () => {
    const inFlow = acquisition([row(0, 30), row(1, 30), row(2, 30)], 'in-flow-table');
    const floating = acquisition([row(0, 10)], 'floating-table');
    const outerRow = row(0, 80);
    const host = outerRow.cells[0]!;
    const inputRow: TableRowLayoutInput = {
      ...outerRow,
      cells: [{
        ...host,
        blocks: [
          { layout: inFlow.layout, sourceBlockIndex: 0 },
          { layout: paragraph('after-nested-anchor', [20]), sourceBlockIndex: 2 },
        ],
      }],
    };
    const base = acquisition([inputRow], 'outer-table');
    const source: RetainedTableAcquisition = Object.freeze({
      ...base,
      nestedById: Object.freeze({
        [inFlow.layout.id]: inFlow,
        [floating.layout.id]: floating,
      }),
      floatingTables: Object.freeze([Object.freeze({
        hostCellId: host.id,
        sourceBlockIndex: 1,
        anchorBlockIndex: 2,
        tableId: floating.layout.id,
        overlap: 'never' as const,
        positioning: Object.freeze({
          leftFromTextPt: 0, rightFromTextPt: 0, topFromTextPt: 0, bottomFromTextPt: 0,
          horzAnchor: 'page', horzSpecified: true, vertAnchor: 'text', xPt: 10, yPt: 0,
        }),
      })]),
    });
    const finalContext = {
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 180, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points', flowDomainId: 'logical-page:1',
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      reacquirePageDependentBlock: (request: { acquired: ParagraphLayout }) => request.acquired,
    } as unknown as Partial<TableFragmentContext>;

    const first = take(source, 30, startTableFragmentCursor(), finalContext);
    const continuation = take(source, 30, first.nextCursor!, {
      ...finalContext,
      page: { physicalPageIndex: 1, displayPageNumber: 2, occurrenceId: 'page-1' },
    });
    const second = take(source, 50, continuation.nextCursor!, {
      ...finalContext,
      page: { physicalPageIndex: 2, displayPageNumber: 3, occurrenceId: 'page-2' },
    });

    expect(first.fragment?.resolvedFloatingTables).toEqual([]);
    expect(continuation.fragment?.resolvedFloatingTables).toEqual([]);
    expect(continuation.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'nested-table', blockIndex: 0, childFragmentIndex: 1 },
    ]);
    expect(second.fragment?.rows[0]?.cells[0]?.contentRanges).toEqual([
      { kind: 'nested-table', blockIndex: 0, childFragmentIndex: 2 },
      { kind: 'paragraph', blockIndex: 2, lineStart: 0, lineEnd: 1 },
    ]);
    expect(second.fragment?.advancePt).toBe(50);
    expect(second.floatingTablePlacements?.[0]?.source.anchorBounds.yPt).toBe(50);
    expect(second.floatingTablePlacements?.[0]?.yPt).toBe(50);
  });

  it('projects a nested floating table only onto the split-row fragment owning its anchor start', () => {
    const nested = acquisition([row(0, 10)]);
    const source = withNestedFloatingTable(acquisition([
      row(0, 40, { paragraph: paragraph('split-anchor', [20, 20]) }),
    ]), nested);

    const first = take(source, 25, startTableFragmentCursor(), {
      page: { physicalPageIndex: 0, displayPageNumber: 1, occurrenceId: 'page-0' },
    });
    const second = take(source, 25, first.nextCursor!, {
      page: { physicalPageIndex: 1, displayPageNumber: 2, occurrenceId: 'page-1' },
    });

    expect(first.fragment?.floatingTables).toHaveLength(1);
    expect(second.fragment?.floatingTables).toEqual([]);
    const placement = first.fragment!.floatingTables[0]!;
    const anchorCell = first.fragment!.rows[0]!.cells[0]!;
    const anchorBlock = anchorCell.blocks[0]!;
    expect(placement).toMatchObject({
      kind: 'floating-table-placement',
      occurrenceId: `page-0:${source.input.rows[0]!.cells[0]!.id}:0:${nested.layout.id}`,
      ownership: 'source',
      physicalPageIndex: 0,
      displayPageNumber: 1,
      hostCellId: source.input.rows[0]!.cells[0]!.id,
      sourceBlockIndex: 0,
      anchorBlockIndex: 1,
      tableId: nested.layout.id,
      overlap: 'never',
      positioning: source.floatingTables[0]!.positioning,
      anchorBounds: {
        xPt: anchorCell.contentBounds.xPt,
        yPt: anchorCell.flowBounds.yPt + anchorBlock.offsetPt,
        widthPt: anchorBlock.layout.flowBounds.widthPt,
        heightPt: anchorBlock.layout.flowBounds.heightPt,
      },
    });
    expect(placement.child).toBe(nested.layout);
  });

  it('creates one page-local floating occurrence for each repeated-header occurrence', () => {
    const nested = acquisition([row(0, 10)]);
    const header = row(0, 20, { repeatedHeader: true });
    const retained = withNestedFloatingTable(acquisition([
      header,
      row(1, 60),
      row(2, 60),
    ]), nested);
    const source = Object.freeze({
      ...retained,
      floatingTables: Object.freeze(retained.floatingTables.map((placement) => Object.freeze({
        ...placement,
        positioning: Object.freeze({
          ...placement.positioning,
          horzAnchor: 'page', vertAnchor: 'page', xPt: 10, yPt: 20,
        }),
      }))),
    });
    const finalContext = (pageIndex: number) => ({
      floatingTableFrames: {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 100 },
        margin: { xPt: 10, yPt: 10, widthPt: 180, heightPt: 80 },
        column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
      },
      floatingTableRegistry: {
        coordinateSpace: 'logical-page-points',
        flowDomainId: `logical-page:${pageIndex}`,
        entries: Object.freeze([]), nextParagraphId: 0,
      },
      reacquirePageDependentBlock: (request: { acquired: ParagraphLayout }) => request.acquired,
    }) as unknown as Partial<TableFragmentContext>;

    const first = take(source, 80, startTableFragmentCursor(), {
      page: { physicalPageIndex: 0, displayPageNumber: 9, occurrenceId: 'page-9' },
      ...finalContext(0),
    });
    const second = take(source, 80, first.nextCursor!, {
      page: { physicalPageIndex: 1, displayPageNumber: 10, occurrenceId: 'page-10' },
      ...finalContext(1),
    });

    expect(first.fragment?.resolvedFloatingTables).toHaveLength(1);
    expect(second.fragment?.resolvedFloatingTables).toHaveLength(1);
    expect(first.fragment?.resolvedFloatingTables[0]?.source).toMatchObject({
      ownership: 'source',
      occurrenceId: expect.stringContaining('page-9:'),
      physicalPageIndex: 0,
      displayPageNumber: 9,
    });
    expect(second.fragment?.resolvedFloatingTables[0]?.source).toMatchObject({
      ownership: 'repeated-header',
      occurrenceId: expect.stringContaining('page-10:'),
      physicalPageIndex: 1,
      displayPageNumber: 10,
    });
    expect(first.fragment?.resolvedFloatingTables[0]?.child).toBe(nested.layout);
    expect(second.fragment?.resolvedFloatingTables[0]?.child).toBe(nested.layout);
    expect(first.floatingTableRegistryDelta?.entries).toHaveLength(1);
    expect(second.floatingTableRegistryDelta?.entries).toHaveLength(1);
  });

});


describe('oversized note table source work', () => {
  it.each([80, 160, 320])('bounds source row visits linearly for %i continued rows', count => {
    const original = acquisition(Array.from({ length: count }, (_, i) => row(i, 10)));
    let visits = 0;
    const counted = <T,>(rows: readonly T[]): readonly T[] => new Proxy(rows, {
      get(target, key, receiver) {
        if (typeof key === 'string' && /^\d+$/.test(key)) visits++;
        return Reflect.get(target, key, receiver);
      },
    });
    const source: RetainedTableAcquisition = { ...original,
      input: { ...original.input, rows: counted(original.input.rows) },
      layout: { ...original.layout, rows: counted(original.layout.rows) },
    };
    registerFootnoteTable(source.layout, source, {} as LayoutServices,
      { physicalPageIndex: 0, displayPageNumber: 1, occurrenceId: 'note' });
    let cursor: import('./table-pagination.js').TableFragmentCursor | undefined;
    const retained: number[] = [];
    let pages = 0;
    do {
      const part = partitionFootnoteTable(source.layout, cursor, 74, false)!;
      expect(part).not.toBeNull();
      retained.push(...part.fragment.rows.map(row => row.source.path[1]!));
      cursor = part.nextCursor ?? undefined;
      expect(++pages).toBeLessThanOrEqual(count);
    } while (cursor);
    expect(retained).toEqual(Array.from({ length: count }, (_, i) => i));
    // Includes registration, the nested-origin scan, suffix-height indexing
    // and actual row selection. A full-source scan per band exceeds this
    // source-sized budget at all three sizes; no wall-clock assertion.
    expect(visits).toBeLessThanOrEqual(20 * count);
  });
});

// The materialized fragment at every nesting depth is the selection admission
// accepted: nothing selected, cut, clipped or recovered is replaced by its
// source layout on the way out.
describe('table fragment selection conservation', () => {
  const BAND_TOP_PT = 20;
  const BAND_PT = 100;
  const NESTED_ORIGIN = { xPt: 0, yPt: 0 };
  /** Line length a rotated sibling cell requires of its row. */
  const ROTATED_PT = 30;
  type Leaf = 'flow' | 'recovery' | 'recoveryCut' | 'cantSplit';
  type Wrap = 'bare' | 'mixed' | 'blocked' | 'rotated';
  type Case = Readonly<{
    depth: number; leaf: Leaf; wrap: Wrap; floating: boolean; compatibility: 'word' | 'standard';
  }>;
  const lines = (count: number) => Array.from({ length: count }, () => 10);

  /** `depth` tables nested in one another, the leaf innermost. Returns every
   * source line as `paragraph:line` and the lines Word's over-page cantSplit
   * clip hides by rule. */
  const build = (item: Case) => {
    const expected: string[] = [];
    const text = (id: string, count: number): ParagraphLayout => {
      for (let line = 0; line < count; line += 1) expected.push(`${id}:${line}`);
      return paragraph(id, lines(count));
    };
    const origin = (level: number) => level === 1 ? undefined : NESTED_ORIGIN;
    const leafRow = (): TableRowLayoutInput => {
      switch (item.leaf) {
        // Ordinary continuation across pages, no recovery.
        case 'flow': return bottomAlignedSecondCell(
          cellsRow(0, [[text('flow', 25)], [text('leaf-side', 1)]]),
        );
        // A containment from -20pt to +120pt of its paragraph: no band holds
        // it. The recovered text fits one band (40pt), or is cut (120pt).
        case 'recovery':
        case 'recoveryCut': return bottomAlignedSecondCell(cellsRow(0, [
          [withContainedDrawing(
            text('raised', item.leaf === 'recovery' ? 4 : 12),
            { xPt: 0, yPt: -20, widthPt: 20, heightPt: 140 },
          )],
          [text('leaf-side', 1)],
        ]));
        // 120pt that may not split: Word clips it, the standard continues it.
        case 'cantSplit': return {
          ...cellsRow(0, [[text('cant', 12)], [text('leaf-side', 1)]]),
          cantSplit: true,
        };
      }
    };
    const floating = item.floating
      ? acquisition([row(0, 10, { paragraph: paragraph('floating', [10]) })], 'floating-table', NESTED_ORIGIN)
      : null;
    let table = acquisition([leafRow()], `table-${item.depth}`, origin(item.depth));
    if (floating) table = withNestedFloatingTable(table, floating);
    // `bare`: each enclosing cell holds only the nested table, beside a
    // bottom-aligned sibling, so every level can complete in one fragment.
    // `mixed`: paragraphs around the nested table, cell margins, a following
    // row and a repeated header on the outermost table, so levels are cut,
    // continued, and narrower than the page band.
    // `blocked`: the sibling is itself a unit no band holds, so every
    // enclosing row recovers around the nested table.
    // `rotated`: the sibling is a rotated cell (ECMA-376 §17.4.72), whose
    // content is never sliced: its row's first fragment owns it.
    const mixed = item.wrap === 'mixed';
    const INSET_PT = 7;
    const HEADER_PT = 20;
    for (let level = item.depth - 1; level >= 1; level -= 1) {
      const nested = table;
      const sibling = item.wrap === 'blocked'
        ? withContainedDrawing(text(`blocked-${level}`, 4), { xPt: 0, yPt: -20, widthPt: 20, heightPt: 140 })
        : text(`side-${level}`, 1);
      const body = bottomAlignedSecondCell(cellsRow(mixed && level === 1 ? 1 : 0, [
        [
          ...(mixed && level % 2 === 0 ? [text(`lead-${level}`, 1)] : []),
          nested.layout as unknown as ParagraphLayout,
          ...(mixed && level % 2 === 1 ? [text(`trail-${level}`, 2)] : []),
        ],
        [sibling],
      ]));
      const inset: TableRowLayoutInput = mixed ? {
        ...body,
        cells: body.cells.map((cell) => ({
          ...cell, margins: { topPt: 3, rightPt: 0, bottomPt: INSET_PT - 3, leftPt: 0 },
        })),
      } : item.wrap === 'rotated' ? {
        ...body,
        cells: body.cells.map((cell, index) => index === 1 ? {
          ...cell,
          vAlign: 'top' as const,
          verticalText: { mode: 'vert' as const, lineLengthPt: ROTATED_PT, requiredLineLengthPt: ROTATED_PT },
        } : cell),
      } : body;
      if (mixed && level === 1) expected.push('header:0');
      const rows = mixed && level === 1 ? [
        // A source row on the table's first page; its repetitions on later
        // pages are not source lines.
        cellsRow(0, [[paragraph('header', [HEADER_PT])]], { repeatedHeader: true }),
        inset,
        cellsRow(2, [[text('below', 1)]]),
      ] : [inset];
      table = Object.freeze({
        ...acquisition(rows, `table-${level}`, origin(level)),
        nestedById: Object.freeze({ [nested.layout.id]: nested }),
      });
    }
    // Word clips an over-page cantSplit row at its own fresh band and paints
    // nothing below it (word-over-page-cant-split-clip): the page band less
    // every enclosing inset.
    const cantSplitBandPt = BAND_PT
      - (mixed && item.depth > 1 ? HEADER_PT + INSET_PT * (item.depth - 1) : 0);
    const hidden = item.leaf === 'cantSplit' && item.compatibility === 'word'
      ? expected.filter((line) => {
        const [id, index] = line.split(':');
        return id === 'cant' && (Number(index) + 1) * 10 > cantSplitBandPt;
      }) : [];
    return { source: table, expected, hidden };
  };

  type Painted = Readonly<{
    kind: 'table';
    id: string;
    flowBounds: { yPt: number; heightPt: number };
    clipBounds?: { yPt: number; heightPt: number };
    resolvedFloatingTables?: readonly Readonly<{
      source: { tableId: string; anchorBounds: { yPt: number } };
    }>[];
    rows: readonly Readonly<{ ownership?: 'source' | 'repeated-header'; cells: readonly Readonly<{
      flowBounds: { yPt: number };
      verticalText?: object;
      blocks: readonly Readonly<{ offsetPt: number; layout: ParagraphLayout | Painted }>[];
    }>[] }>[];
  }>;
  type Seen = {
    materialized: string[];
    visible: string[];
    tables: { id: string; topPt: number; bottomPt: number }[];
    paragraphTops: Map<string, number>;
    floats: { tableId: string; anchorTopPt: number }[];
  };
  /** Walk a painted fragment in page coordinates. `originPt` is the page
   * position of the table's local y = 0; `clip` the intersection of every
   * enclosing clip and the page band. */
  const walk = (
    table: Painted,
    originPt: number,
    clip: Readonly<{ topPt: number; bottomPt: number }>,
    seen: Seen,
  ): void => {
    const topPt = originPt + table.flowBounds.yPt;
    seen.tables.push({ id: table.id, topPt, bottomPt: topPt + table.flowBounds.heightPt });
    const own = table.clipBounds ? {
      topPt: Math.max(clip.topPt, originPt + table.clipBounds.yPt),
      bottomPt: Math.min(clip.bottomPt, originPt + table.clipBounds.yPt + table.clipBounds.heightPt),
    } : clip;
    for (const placement of table.resolvedFloatingTables ?? []) {
      seen.floats.push({ tableId: placement.source.tableId, anchorTopPt: placement.source.anchorBounds.yPt });
    }
    for (const item of table.rows) for (const cell of item.cells) for (const block of cell.blocks) {
      if (item.ownership === 'repeated-header') continue;
      const blockTopPt = originPt + cell.flowBounds.yPt + block.offsetPt;
      const layout = block.layout;
      if (layout.kind === 'table') {
        walk(layout, blockTopPt, own, seen);
        continue;
      }
      // Slices extend the source paragraph id.
      const id = layout.id.split(':')[0]!;
      if (layout.lines[0]?.range.start === 0) seen.paragraphTops.set(id, blockTopPt);
      for (const line of layout.lines) {
        // A rotated cell's lines run along its row from the cell top; the
        // others stack down from their block.
        const lineTopPt = cell.verticalText
          ? originPt + cell.flowBounds.yPt
          : blockTopPt + line.bounds.yPt - layout.flowBounds.yPt;
        const lineExtentPt = cell.verticalText ? ROTATED_PT : line.advancePt;
        seen.materialized.push(`${id}:${line.range.start}`);
        if (lineTopPt >= own.topPt - 1e-6 && lineTopPt + lineExtentPt <= own.bottomPt + 1e-6) {
          seen.visible.push(`${id}:${line.range.start}`);
        }
      }
    }
  };

  it('fragments a chain of recovering nested tables in work linear in its depth', () => {
    // Single-row tables nested in one another, each holding its child beside
    // a paragraph no band holds, so every level re-selects (recovers) its
    // row. A level that fragments its child once per selection of its row,
    // and selects its row once, costs the same at every depth; one that
    // repeats either doubles the work per level. Source scans are counted,
    // not time.
    const scansAt = (depth: number): number => {
      const blocked = (id: string) => withContainedDrawing(
        paragraph(id, lines(4)), { xPt: 0, yPt: -20, widthPt: 20, heightPt: 140 },
      );
      let table = acquisition([cellsRow(0, [[blocked('leaf')]])], `chain-${depth}`, NESTED_ORIGIN);
      for (let level = depth - 1; level >= 1; level -= 1) {
        const nested = table;
        table = Object.freeze({
          ...acquisition([cellsRow(0, [
            [nested.layout as unknown as ParagraphLayout], [blocked(`blocked-${level}`)],
          ])], `chain-${level}`, level === 1 ? undefined : NESTED_ORIGIN),
          nestedById: Object.freeze({ [nested.layout.id]: nested }),
        });
      }
      let scans = 0;
      const result = take(table, BAND_PT, startTableFragmentCursor(), {
        chargeSourceScan: (units) => { scans += units; },
      });
      expect(result.nextCursor).toBeNull();
      expect(result.fragment?.advancePt).toBe(BAND_PT);
      return scans;
    };
    const [at4, at8, at16] = [4, 8, 16].map(scansAt) as [number, number, number];
    // Equal steps cost equal work: the per-level cost from 8 to 16 is that
    // from 4 to 8, not its sixteenfold.
    expect(at16 - at8).toBe(2 * (at8 - at4));
  });

  const cases: Case[] = [];
  for (const depth of [1, 2, 3, 4]) for (const leaf of ['flow', 'recovery', 'recoveryCut', 'cantSplit'] as const) {
    for (const wrap of (depth === 1 ? ['bare'] : ['bare', 'mixed', 'blocked', 'rotated']) as Wrap[]) {
      for (const floating of [false, true]) for (const compatibility of ['word', 'standard'] as const) {
        cases.push({ depth, leaf, wrap, floating, compatibility });
      }
    }
  }

  it.each(cases)(
    'paints every line once inside its band: depth $depth, $leaf, $wrap, floating $floating, $compatibility',
    (item) => {
      const { source, expected, hidden } = build(item);
      const anchorParagraph = item.leaf === 'flow' ? 'flow' : item.leaf === 'cantSplit' ? 'cant' : 'raised';
      const frames = {
        page: { xPt: 0, yPt: 0, widthPt: 200, heightPt: 140 },
        margin: { xPt: 10, yPt: BAND_TOP_PT, widthPt: 100, heightPt: BAND_PT },
      };
      const acquired = (request: { acquired: ParagraphLayout }) => request.acquired;
      const materialized: string[] = [];
      const visible: string[] = [];
      const floats: string[] = [];
      const advances: number[] = [];
      let cursor: ReturnType<typeof take>['nextCursor'] = startTableFragmentCursor();
      let pages = 0;
      while (cursor) {
        expect(pages += 1).toBeLessThanOrEqual(12);
        const result = take(source, BAND_PT, cursor, {
          compatibility: item.compatibility,
          page: { physicalPageIndex: pages, displayPageNumber: pages + 1, occurrenceId: `page-${pages}` },
          ...(item.floating ? {
            floatingTableFrames: { ...frames, column: frames.margin },
            floatingTableRegistry: {
              coordinateSpace: 'logical-page-points', flowDomainId: 'logical-page:1',
              entries: Object.freeze([]), nextParagraphId: 0,
            },
            finalPlacementTranslationPt: { xPt: 0, yPt: 0 },
            reacquirePageDependentBlock: acquired,
            pagePlacement: { frames, translationPt: { xPt: 0, yPt: 0 }, reacquireParagraph: acquired },
          } : {}),
        } as unknown as Partial<TableFragmentContext>);
        // A fresh band always makes progress.
        expect(result.requiresFreshPage).toBe(false);
        const fragment = result.fragment as unknown as Painted;
        const seen: Seen = { materialized: [], visible: [], tables: [], paragraphTops: new Map(), floats: [] };
        const band = { topPt: BAND_TOP_PT, bottomPt: BAND_TOP_PT + BAND_PT };
        walk(fragment, 0, band, seen);
        // No fragment at any depth exceeds its band: an over-band selection
        // is clipped, never left at (or restored to) its source extent.
        for (const table of seen.tables) {
          expect(table.topPt, `${table.id} top on page ${pages}`).toBeGreaterThanOrEqual(band.topPt - 1e-6);
          expect(table.bottomPt, `${table.id} bottom on page ${pages}`).toBeLessThanOrEqual(band.bottomPt + 1e-6);
        }
        // A positioned table is anchored where its paragraph is painted.
        for (const float of seen.floats) {
          expect(float.anchorTopPt).toBe(seen.paragraphTops.get(anchorParagraph));
          floats.push(float.tableId);
        }
        materialized.push(...seen.materialized);
        visible.push(...seen.visible);
        advances.push(result.fragment!.advancePt);
        cursor = result.nextCursor;
      }
      // Every source line is selected exactly once across the pages...
      expect([...materialized].sort()).toEqual([...expected].sort());
      // ...and painted inside every enclosing clip, except what Word's
      // over-page cantSplit clip hides by rule.
      expect([...visible].sort()).toEqual(expected.filter((line) => !hidden.includes(line)).sort());
      expect(floats).toEqual(item.floating ? ['floating-table'] : []);
      if (item.wrap === 'bare' && item.compatibility === 'word') {
        // Every level completes in its first fragment, so each enclosing
        // table keeps what the leaf selected: the recovered row grown to the
        // band by its over-band layoutInCell drawing (docx-085), or the
        // cantSplit row's 100pt clip. Neither returns to its source
        // extent (140pt, 120pt) under any number of enclosing tables.
        if (item.leaf === 'recovery') expect(advances).toEqual([BAND_PT]);
        if (item.leaf === 'cantSplit') expect(advances).toEqual([BAND_PT]);
      }
    },
  );
});

it('records the first page of each header row in an empty body band with bounded work per fragment', () => {
  // WORD_REPEATED_HEADER_ROW_FIELD_COPY: an empty body band places one row
  // per page and repeats no header rows. Each fragment appends the first page
  // of its own header row to a shared history: the continuation cursor holds
  // one record, whatever the number of pages before it, and nothing reads
  // the history until a repeated header row is prepared.
  const cursorSizes = (size: number) => {
    const source = acquisition(Array.from({ length: size }, (_, index) => row(index, 10, { repeatedHeader: true })));
    const sizes: number[] = [];
    let cursor = startTableFragmentCursor();
    for (let page = 0; page + 1 < size; page += 1) {
      const result = take(source, 0, cursor, {
        emptyBodyBand: true,
        repeatedHeaderRowFields: 'first-occurrence',
        page: { physicalPageIndex: page, displayPageNumber: page + 1, occurrenceId: String(page) },
      });
      expect(result.fragment?.rows.map((laidOut) => laidOut.logicalRowIndex)).toEqual([page]);
      cursor = result.nextCursor!;
      // The values the cursor carries, not their digits.
      sizes.push(JSON.stringify(cursor).match(/-?\d+(?:\.\d+)?/g)?.length ?? 0);
    }
    return sizes;
  };
  const small = cursorSizes(32);
  const large = cursorSizes(128);
  expect(Math.max(...large)).toBe(Math.max(...small));
});

describe('word-over-band-cell-unit work', () => {
  // Mode 15: a row whose cell holds a page-dependent paragraph is acquired
  // again for every page (rowForOccurrence), a new cell object each time.
  // The unit minimum of its other paragraphs is read once per immutable
  // layout, so line reads grow linearly with the lines.
  it('reads the unit minimum of a re-acquired cell once per paragraph layout', () => {
    const readsFor = (count: number) => {
      let reads = 0;
      const tall = paragraph('tall', Array.from({ length: count }, () => 150));
      const advances = tall.lines.map((line) => line.advancePt);
      const lines = tall.lines.map((line, index) => Object.defineProperty({ ...line }, 'advancePt', {
        // Only the unit-minimum scan is counted (other reads, a plain-data
        // copy of the layout among them, are not this rule's).
        enumerable: true, get: () => {
          if ((new Error().stack ?? '').includes('UnitMinimumPt')) reads += 1;
          return advances[index]!;
        },
      }));
      const template = cellsRow(0, [[paragraph('field', [10]), { ...tall, lines } as ParagraphLayout]]);
      const body = {
        ...template,
        cells: template.cells.map((cell) => ({
          ...cell,
          blocks: cell.blocks.map((block, index) => (index === 0 ? { ...block, pageDependent: true } : block)),
        })),
      } as TableRowLayoutInput;
      const source = acquisition([body]);
      let cursor = startTableFragmentCursor();
      for (let page = 0; page <= count + 2; page += 1) {
        const result = take(source, 100, cursor, {
          overBandCellUnit: 'unclipped',
          reacquirePageDependentBlock: (request) => request.acquired,
        } as Partial<TableFragmentContext>);
        if (result.nextCursor === null) break;
        cursor = result.nextCursor;
      }
      return reads;
    };
    const [at32, at128] = [32, 128].map(readsFor) as [number, number];
    expect(at128).toBeLessThan(6 * at32);
    expect(at128).toBeLessThanOrEqual(2 * 128);
  });
});

describe('table fragment plain-data sealing', () => {
  it('brands fragments from processed sources and preserves inner freezes without mutating unsealed sources', () => {
    const sealedSource = acquisition([row(0, 20)]);
    const sealedResult = take(sealedSource, 100, startTableFragmentCursor());
    expect(sealedResult.fragment).not.toBeNull();
    expect(isProcessedPlainDataRoot(sealedResult.fragment!)).toBe(true);
    expect(sealedResult.fragment!.columnWidthsPt).toBe(sealedSource.layout.columnWidthsPt);

    // Caller-supplied unsealed source with a mutable columnWidthsPt vector:
    // materializeFragment must leave caller inputs mutable, withhold the
    // processed root brand, and keep all fragment row/cell freezes intact.
    const mutableWidths = [100];
    const unsealedSource: RetainedTableAcquisition = {
      ...sealedSource,
      layout: { ...sealedSource.layout, columnWidthsPt: mutableWidths },
    };
    const unsealedResult = take(unsealedSource, 100, startTableFragmentCursor());
    const unsealed = unsealedResult.fragment!;
    expect(unsealed).not.toBeNull();
    expect(isProcessedPlainDataRoot(unsealed)).toBe(false);
    expect(Object.isFrozen(mutableWidths)).toBe(false);
    expect(Object.isFrozen(unsealed)).toBe(true);
    expect(Object.isFrozen(unsealed.rows)).toBe(true);
    expect(Object.isFrozen(unsealed.rows[0])).toBe(true);
    expect(Object.isFrozen(unsealed.rows[0]!.cells)).toBe(true);
    expect(Object.isFrozen(unsealed.rows[0]!.cells[0])).toBe(true);
    expect(Object.isFrozen(unsealed.rows[0]!.cells[0]!.contentRanges)).toBe(true);
  });

  it('withholds processed sealing on floating-table fragments so caller registry rectangles are never frozen or trusted', () => {
    const nested = acquisition([row(0, 10)], 'nested-float', { xPt: 0, yPt: 0 });
    const source = withNestedFloatingTable(acquisition([row(0, 30)]), nested);
    const hostCellId = source.input.rows[0]!.cells[0]!.id;
    const occurrenceId = `page-0:${hostCellId}:0:${nested.layout.id}`;
    const frames = {
      page: { xPt: 0, yPt: 0, widthPt: 300, heightPt: 100 },
      margin: { xPt: 10, yPt: 10, widthPt: 280, heightPt: 80 },
      column: { xPt: 10, yPt: 10, widthPt: 100, heightPt: 80 },
    };

    const runWithRegistryBounds = (
      bounds: { xPt: number; yPt: number; widthPt: number; heightPt: number },
      exclusionBounds: { xPt: number; yPt: number; widthPt: number; heightPt: number },
    ) => take(source, 100, startTableFragmentCursor(), {
      floatingTableFrames: frames,
      floatingTableRegistry: Object.freeze({
        coordinateSpace: 'logical-page-points' as const,
        flowDomainId: 'logical-page:0',
        entries: Object.freeze([Object.freeze({
          kind: 'table' as const,
          overlap: 'never' as const,
          occurrenceId,
          paragraphId: 1,
          bounds,
          exclusionBounds,
        })]),
        nextParagraphId: 2,
      }),
      reacquirePageDependentBlock: (request) => request.acquired,
    });

    // Caller-owned mutable registry rectangles must stay mutable and keep identity.
    const mutableBounds = { xPt: 10, yPt: 10, widthPt: 100, heightPt: 10 };
    const mutableExclusion = { ...mutableBounds };
    const mutableResult = runWithRegistryBounds(mutableBounds, mutableExclusion);
    expect(mutableResult.fragment).not.toBeNull();
    expect(isProcessedPlainDataRoot(mutableResult.fragment!)).toBe(false);
    expect(Object.isFrozen(mutableBounds)).toBe(false);
    expect(Object.isFrozen(mutableExclusion)).toBe(false);
    expect(mutableResult.floatingTablePlacements?.[0]?.bounds).toBe(mutableBounds);
    expect(mutableResult.floatingTablePlacements?.[0]?.exclusionBounds).toBe(mutableExclusion);

    // Shallow-frozen caller registry rectangles holding live getters or nested
    // mutable metadata must neither be trusted as processed roots nor have
    // their nested metadata frozen in place.
    let currentX = 10;
    const nestedMetadata = { tag: 'caller' };
    const shallowFrozenBounds = Object.freeze({
      get xPt() { return currentX; },
      yPt: 10,
      widthPt: 100,
      heightPt: 10,
      meta: nestedMetadata,
    });
    const shallowFrozenExclusion = Object.freeze({ xPt: 10, yPt: 10, widthPt: 100, heightPt: 10 });
    const shallowResult = runWithRegistryBounds(shallowFrozenBounds, shallowFrozenExclusion);
    expect(shallowResult.fragment).not.toBeNull();
    expect(isProcessedPlainDataRoot(shallowResult.fragment!)).toBe(false);
    expect(Object.isFrozen(nestedMetadata)).toBe(false);
    expect(shallowResult.floatingTablePlacements?.[0]?.bounds).toBe(shallowFrozenBounds);
    currentX = Number.POSITIVE_INFINITY;
    expect(isProcessedPlainDataRoot(shallowResult.fragment!)).toBe(false);
  });
});
