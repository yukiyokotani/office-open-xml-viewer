import { describe, expect, it, vi } from 'vitest';
import type { DocParagraph, DocTable, DocxDocumentModel, DocxTextRun, FramePr, SectionProps } from './types';

// #2443 (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP): a table in an empty body
// interval is laid out one row per page. Each fragment must cost work for its
// own row, not for the whole table: the work of laying out N rows grows
// linearly with N. Count the rows scanned, the members resolved, and the
// offers to measure each page and column.
const work = vi.hoisted(() => ({
  headerRows: 0,
  emptyBandHeaderRows: 0,
  headerPageRows: 0,
  footnoteRows: 0,
  ownerPrefixRows: 0,
  measuringEmptyBand: false,
  groupMemberReads: 0,
  requests: new Map<string, number>(),
}));

vi.mock(import('./layout/table.js'), async (importOriginal) => {
  const original = await importOriginal();
  return {
    ...original,
    leadingHeaderCount: (input: Parameters<typeof original.leadingHeaderCount>[0]) => {
      const count = original.leadingHeaderCount(input);
      work.headerRows += count + 1;
      if (work.measuringEmptyBand) work.emptyBandHeaderRows += count + 1;
      return count;
    },
  };
});

// The rows a caller outside the paginator (owner segments) offers
// withRepeatedHeaderPages as placed: from the row the fragment starts at to
// the continuation, which bounds the rows it reads.
vi.mock(import('./layout/table-pagination.js'), async (importOriginal) => {
  const original = await importOriginal();
  return {
    ...original,
    withRepeatedHeaderPages: (...args: Parameters<typeof original.withRepeatedHeaderPages>) => {
      const [table, from, , next] = args;
      const firstRow = from.rowIndex + (from.rowFragmentIndex > 0 ? 1 : 0);
      const placedEnd = Math.min(table.rows.length, next.rowIndex + (next.rowFragmentIndex > 0 ? 1 : 0));
      work.headerPageRows += Math.max(0, placedEnd - firstRow);
      return original.withRepeatedHeaderPages(...args);
    },
  };
});

vi.mock(import('./layout/note-reference-ownership.js'), async (importOriginal) => {
  const original = await importOriginal();
  return {
    ...original,
    footnoteIdsInRetainedSlice: (...args: Parameters<typeof original.footnoteIdsInRetainedSlice>) => {
      const [node] = args;
      if (node.kind === 'table') work.footnoteRows += node.rows.length;
      return original.footnoteIdsInRetainedSlice(...args);
    },
  };
});

vi.mock(import('./layout/table-owner-runs.js'), async (importOriginal) => {
  const original = await importOriginal();
  return {
    ...original,
    ownerSegmentHeaderPrefix: (...args: Parameters<typeof original.ownerSegmentHeaderPrefix>) => {
      const prefix = original.ownerSegmentHeaderPrefix(...args);
      if (work.measuringEmptyBand && args[1].kind === 'ordinary') work.ownerPrefixRows += prefix.length;
      return prefix;
    },
  };
});

vi.mock(import('./layout/body-table-measurement.js'), async (importOriginal) => {
  const original = await importOriginal();
  return {
    ...original,
    measureBodyTableEntry: (...[context, request, operations]: Parameters<typeof original.measureBodyTableEntry>) => {
      const { pageIndex, columnIndex } = request.location;
      const key = `${pageIndex}:${columnIndex}`;
      work.requests.set(key, (work.requests.get(key) ?? 0) + 1);
      work.measuringEmptyBand = request.emptyBodyInterval === true && request.availableBlockExtentPt <= 0;
      try {
        return original.measureBodyTableEntry(context, request, {
          ...operations,
          sourceElement: (store, ref) => {
            if (request.input.kind === 'adjacent-table-group') work.groupMemberReads += 1;
            return operations.sourceElement(store, ref);
          },
        });
      } finally {
        work.measuringEmptyBand = false;
      }
    },
  };
});

const { createLayoutServices } = await import('./layout-runtime.js');
const { layoutDocument } = await import('./document-layout.js');

function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(v: string) { font = v; },
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p,
        fontBoundingBoxAscent: p * 0.8,
        fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8,
        actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, fillText() {}, strokeText() {}, beginPath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fillRect() {}, drawImage() {},
  } as unknown as CanvasRenderingContext2D;
}

function paragraph(text: string, framePr?: FramePr): DocParagraph & { type: 'paragraph' } {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 10, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
  const value: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [{ type: 'text', ...run } as DocParagraph['runs'][number]],
    defaultFontSize: 10, defaultFontFamily: 'NotInMetrics',
    ...(framePr ? { framePr } : {}),
  };
  return { type: 'paragraph', ...value };
}

const noBorders = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };

// Page 200×140, margins 20, distances 10, 10pt lines; an 8-line header and
// an 8-line footer leave an empty body interval.
function layOut(rowCount: number, options: {
  allHeaders?: boolean;
  /** A PAGE field in the first row: the acquisition depends on its page. */
  pageField?: boolean;
  columns?: number;
  ownerSegments?: boolean;
  adjacentTables?: boolean;
  mergeAcrossOwnerBoundary?: boolean;
}) {
  const lines = (prefix: string) => Array.from({ length: 8 }, (_, index) => paragraph(`${prefix}${index + 1}`));
  const section: SectionProps = {
    pageWidth: 200, pageHeight: 140,
    marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
    headerDistance: 10, footerDistance: 10, titlePage: false, evenAndOddHeaders: false,
    ...(options.columns ? { columns: { count: options.columns, spacePt: 10, equalWidth: true, sep: false, cols: [] } } : {}),
  } as SectionProps;
  const framedRow = options.ownerSegments ? Math.floor(rowCount / 2) - 1 : -1;
  const frame: FramePr = {
    dropCap: 'none', lines: 1, wrap: 'around', hAnchor: 'page', vAnchor: 'page',
    x: 110, y: 0, hRule: 'auto', hSpace: 0, vSpace: 0,
  };
  const table: DocTable & { type: 'table' } = {
    type: 'table', colWidths: options.mergeAcrossOwnerBoundary ? [60, 30] : [60],
    rows: Array.from({ length: rowCount }, (_, index) => {
      const mainCell = {
        content: [paragraph(`r${index}`, index === framedRow ? frame : undefined)],
        colSpan: 1, vMerge: null, borders: noBorders,
        background: null, vAlign: 'top' as const, widthPt: 60,
      };
      if (options.pageField && index === 0) {
        mainCell.content[0]!.runs = [{
          ...mainCell.content[0]!.runs[0], type: 'field', fieldType: 'page', instruction: 'PAGE', fallbackText: '1',
        } as DocParagraph['runs'][number]];
      }
      const mergeCell = {
        ...mainCell, content: [paragraph('')], widthPt: 30,
        vMerge: index === framedRow ? true : index === framedRow + 1 ? false : null,
        background: index === framedRow ? '#ff0000' : null,
      };
      return {
        cells: options.mergeAcrossOwnerBoundary ? [mainCell, mergeCell] : [mainCell],
        // Keep the earlier headers short enough to fit when the framed row
        // legitimately repeats them inside its own page-anchored viewport.
        rowHeight: index < framedRow ? 0 : null,
        rowHeightRule: index < framedRow ? 'exact' : 'auto',
        isHeader: options.allHeaders === true || index <= framedRow,
      };
    }),
    borders: noBorders, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left', layout: 'fixed',
  };
  const tables = options.adjacentTables ? table.rows.map((row, index) => ({
    ...table,
    rows: [row],
    __tableLayout: {
      effectiveStyleId: 'Grid', ordinaryFlow: true,
      logicalSequenceId: 'table-sequence:0', logicalRowOffset: index, logicalTotalRows: rowCount,
      grid: { authored: true, columns: [{ width: '1200' }], requiredColumnCount: 1 },
      preferredWidth: null, layout: { kind: 'fixed' }, cellSpacing: null,
    },
  })) : [table];
  const model: DocxDocumentModel = {
    body: [...tables, paragraph('p')],
    section,
    headers: { default: { body: lines('h') }, first: null, even: null },
    footers: { default: { body: lines('f') }, first: null, even: null },
    footnotes: [],
    endnotes: [],
    fontFamilyClasses: {},
  };
  work.headerRows = 0;
  work.emptyBandHeaderRows = 0;
  work.headerPageRows = 0;
  work.footnoteRows = 0;
  work.ownerPrefixRows = 0;
  work.groupMemberReads = 0;
  work.requests.clear();
  const pages = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
  const sourceRowsByPage = pages.map((page) => page.layers.body.flatMap((node) =>
    node.kind === 'table' ? node.rows.filter((row) => 'ownership' in row && row.ownership === 'source') : []));
  return {
    ...work,
    requests: new Map(work.requests),
    pages: pages.length,
    sourceRowsByPage,
    rowPathsByPage: sourceRowsByPage.map((rows) => rows.map((row) => row.source.path)),
  };
}

describe('table work in an empty body interval', () => {
  it('does not walk the header rows for each row of a table whose rows are all headers', () => {
    const small = layOut(100, { allHeaders: true });
    const large = layOut(200, { allHeaders: true });
    expect([small.pages, large.pages]).toEqual([101, 201]);
    // Linear: twice the rows cost no more than about twice the reads.
    expect(large.headerRows).toBeLessThanOrEqual(2 * small.headerRows + 2 * 200);
    expect(large.headerRows).toBeLessThan(200 * 200 / 4);
  }, 60_000);

  it('does not walk the header rows for each row when a PAGE field makes the acquisition page-dependent', () => {
    // A page-dependent acquisition is a new table input on every page, so a
    // per-input cache of the header rows serves no later page. Recording
    // the first page of each header row (WORD_REPEATED_HEADER_ROW_FIELD_COPY)
    // reads only the rows of the fragment.
    const small = layOut(32, { allHeaders: true, pageField: true });
    const large = layOut(128, { allHeaders: true, pageField: true });
    expect([small.pages, large.pages]).toEqual([33, 129]);
    expect(large.emptyBandHeaderRows).toBeLessThanOrEqual(4 * small.emptyBandHeaderRows + 4 * 128);
  }, 60_000);

  it('records the header row pages of owner segments from the rows each fragment placed', () => {
    // WORD_REPEATED_HEADER_ROW_FIELD_COPY: a continuation into the next
    // owner segment is built only once a fragment ends its segment, never
    // ahead of the measurement as if the segment's remaining rows were
    // placed on this page, which in an empty band (one row per page) would
    // read the rest of the segment for every row.
    const small = layOut(32, { allHeaders: true, ownerSegments: true });
    const large = layOut(128, { allHeaders: true, ownerSegments: true });
    expect(small.headerPageRows).toBeGreaterThan(0);
    expect(large.headerPageRows).toBeLessThanOrEqual(4 * small.headerPageRows + 4 * 128);
  }, 60_000);

  it('bounds the measurement requests and footnote scans on two-column pages', () => {
    const small = layOut(100, { columns: 2 });
    const large = layOut(200, { columns: 2 });
    expect([small.pages, large.pages]).toEqual([101, 201]);
    for (const [rowCount, result] of [[100, small], [200, large]] as const) {
      const secondColumn = [...result.requests].filter(([key]) => key.endsWith(':1'));
      const secondColumnRequests = secondColumn.reduce((total, [, count]) => total + count, 0);
      // Column balancing can probe the second column on some pages.
      expect(secondColumnRequests).toBeLessThan(rowCount / 4);
      expect(Math.max(...result.requests.values())).toBeLessThanOrEqual(4);
      expect([...result.requests.values()].reduce((total, count) => total + count, 0)).toBeLessThan(3 * rowCount);
    }
    expect(large.footnoteRows).toBeLessThanOrEqual(2 * small.footnoteRows + 2 * 200);
    expect(large.footnoteRows).toBeLessThan(200 * 200 / 4);
  }, 60_000);

  it('does not rebuild the source header prefix for ordinary owner segments on each page', () => {
    const small = layOut(100, { ownerSegments: true });
    const large = layOut(200, { ownerSegments: true });
    for (const [rowCount, result] of [[100, small], [200, large]] as const) {
      expect(result.rowPathsByPage.flat()).toEqual(
        Array.from({ length: rowCount }, (_, index) => [0, index]),
      );
    }
    expect([small.ownerPrefixRows, large.ownerPrefixRows]).toEqual([0, 0]);
  }, 60_000);

  it('preserves the shading of a merge continued from a framed leading header', () => {
    const result = layOut(4, { ownerSegments: true, mergeAcrossOwnerBoundary: true });
    const continuation = result.sourceRowsByPage.flat().find((row) => row.source.path[1] === 2);
    expect(continuation?.cells[1]).toMatchObject({
      verticalMerge: 'continue',
      background: { color: '#ff0000' },
    });
  });

  it('does not walk every adjacent table member for each continuation page', () => {
    const small = layOut(100, { adjacentTables: true });
    const large = layOut(200, { adjacentTables: true });
    for (const [rowCount, result] of [[100, small], [200, large]] as const) {
      expect(result.rowPathsByPage).toEqual([
        ...Array.from({ length: rowCount }, (_, index) => [[index, 0]]),
        [],
      ]);
    }
    expect(large.groupMemberReads).toBeLessThanOrEqual(2 * small.groupMemberReads + 200);
    expect(large.groupMemberReads).toBeLessThanOrEqual(4 * 200);
  }, 60_000);
});
