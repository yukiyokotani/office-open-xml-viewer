import type { Cell, PageBreak, Row, Styles, Worksheet } from '../../types.js';
import { GridGeometry, MAX_WORKSHEET_COL, MAX_WORKSHEET_ROW } from '../grid-geometry.js';
import { rowHeightToPx } from '../grid-metrics.js';
import { DotAxis } from './dot-axis.js';
import { DOTS_PER_INCH, paperOf, type PaperDots } from './paper.js';
import { printNameRanges, type NamedRange, type Span } from './print-names.js';
import { usedRange } from './used-range.js';

/** Numbers that only a font can give. */
export interface PrintMetrics {
  /** Width of a digit of the default font in the CSS pixels of the screen layout. */
  readonly screenDigit: number;
  /** The same in dots, see {@link printDigitWidth}. */
  readonly printDigit: number;
  /** Height in points of an automatic row of the Normal font on the screen and in
   *  print. */
  readonly screenDefaultRow: number;
  readonly printDefaultRow: number;
  /** Height in points of a row that states none; absent means the default. */
  readonly rowHeight?: (row: Row) => number | undefined;
  /** Last column that the text of a cell reaches beyond its own. */
  readonly textReach?: (cell: Cell, row: Row) => number | undefined;
}

/** One printed range. Its pages are the product of its slices. */
export interface PrintRange {
  readonly rows: Span;
  readonly cols: Span;
  /** First row of each page down, first column of each page across. A slice ends
   *  before the next one, the last at the end of the range. */
  readonly rowStarts: readonly number[];
  readonly colStarts: readonly number[];
  /** Number of pages of the plan before this range. */
  readonly pagesBefore: number;
  /** Width of the row numbers, 0 if headings do not print. */
  readonly headingWidth: number;
}

/** Where everything of a sheet prints. Lengths are dots of 1/600 inch. */
export interface PrintPlan {
  readonly paper: PaperDots;
  readonly margins: { readonly left: number; readonly right: number; readonly top: number; readonly bottom: number };
  /** Per cent. */
  readonly scale: number;
  /** Sizes of the rows and columns at that scale. */
  readonly rowAxis: DotAxis;
  readonly colAxis: DotAxis;
  readonly titleRows?: Span;
  readonly titleCols?: Span;
  /** Height of the column letters, 0 if headings do not print. */
  readonly headingHeight: number;
  /** Grid lines go round the printed cells only, not round the free paper. */
  readonly gridLines: boolean;
  /** The first column stands rightmost, and the block at the right margin. */
  readonly rightToLeft: boolean;
  readonly overThenDown: boolean;
  readonly centered: { readonly across: boolean; readonly down: boolean };
  readonly ranges: readonly PrintRange[];
  readonly pageCount: number;
}

export interface PrintPage {
  readonly range: PrintRange;
  readonly rows: Span;
  readonly cols: Span;
  /** Title rows and columns repeated before the page's own. */
  readonly titleRows?: Span;
  readonly titleCols?: Span;
  /** The block of headings, titles and cells, from the corner of the paper. */
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

const DEFAULT_MARGINS = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75 };
const MIN_SCALE = 10;
const HEADING_PADDING = 32;
const MIN_HEADING_DIGITS = 3;
const CENTERING_LOSS = { across: 16, down: 15 };
/** Preliminary: whether headings take room when a scale is fitted. They take it on
 *  the pages either way, so without it a fitted sheet may need one page more. */
const HEADINGS_COUNT_IN_FIT = false;

/** Preliminary: the columns of a page may fill this much. */
const columnRoom = (available: number): number => available - 8;
/** Preliminary: the rows of a page stay below the available height. */
const rowRoom = (available: number): number => available - 1;

/** Width in dots of a digit that is `advance` em wide. */
export function printDigitWidth(advance: number, points: number): number {
  return Math.round(advance * Math.round((points * DOTS_PER_INCH) / 72));
}

/** Preliminary: a height prints larger or smaller than on the screen by the ratio
 *  of the default rows. */
function rowDots(points: number, metrics: PrintMetrics): number {
  return Math.round((points * DOTS_PER_INCH * metrics.printDefaultRow) / (72 * metrics.screenDefaultRow));
}

const atScale = (dots: number, scale: number): number => Math.round((dots * scale) / 100);

/** Divide a worksheet into pages. The result costs what the sheet states and the
 *  number of its slices, never one record per page; see {@link printPage}.
 *
 *  @param worksheet the sheet as parsed. A projection that the renderer has fitted
 *  states row heights that the file does not. A chart sheet has no cells to divide
 *  and gets no pages. */
export function planPrint(worksheet: Worksheet, styles: Styles, metrics: PrintMetrics): PrintPlan {
  const settings = worksheet.printSettings ?? {};
  const paper = paperOf(settings.pageSetup);
  const margin = (side: keyof typeof DEFAULT_MARGINS): number =>
    Math.round((settings.pageMargins?.[side] ?? DEFAULT_MARGINS[side]) * DOTS_PER_INCH);
  const margins = { left: margin('left'), right: margin('right'), top: margin('top'), bottom: margin('bottom') };
  const width = paper.width - margins.left - margins.right;
  const height = paper.height - margins.top - margins.bottom;

  const heights = statedHeights(worksheet, metrics);
  // The geometry is cached by worksheet. This copy leaves the screen's alone.
  const grid = GridGeometry.forWorksheet({ ...worksheet, rowHeights: {} }, metrics.screenDigit).col;
  const colPixels = DotAxis.of(MAX_WORKSHEET_COL, 0, columnPixels(grid));
  const colDots = colPixels.map((px) => Math.round((px * metrics.printDigit) / metrics.screenDigit));
  const rowDotsAxis = DotAxis.of(
    MAX_WORKSHEET_ROW, rowDots(worksheet.defaultRowHeight, metrics),
    heights.map(([index, points]) => [index, rowDots(points, metrics)] as const),
  );
  let rowPixels: DotAxis | undefined;
  const used = usedRange(worksheet, styles, metrics.textReach, () => ({
    cols: colPixels,
    rows: rowPixels ??= DotAxis.of(
      MAX_WORKSHEET_ROW, rowHeightToPx(worksheet.defaultRowHeight),
      heights.map(([index, points]) => [index, rowHeightToPx(points)] as const),
    ),
  }));

  const areas = printNameRanges(worksheet.definedNames, '_xlnm.Print_Area');
  // A whole row or column of a print area ends with the used range.
  const wanted = (worksheet.isChartSheet ? [] : areas.length > 0 ? areas : used.lastRow > 0 ? [{}] : []).map((area: NamedRange) => ({
    rows: area.rows ?? { first: 1, last: Math.max(1, used.lastRow) },
    cols: area.cols ?? { first: 1, last: Math.max(1, used.lastCol) },
  }));
  const titles = printNameRanges(worksheet.definedNames, '_xlnm.Print_Titles');
  const titleRows = titles.find((title) => title.rows && !title.cols)?.rows;
  const titleCols = titles.find((title) => title.cols && !title.rows)?.cols;

  const showHeadings = settings.printOptions?.headings === true;
  const headingHeight = (scale: number): number =>
    showHeadings ? atScale(rowDots(worksheet.defaultRowHeight || metrics.screenDefaultRow, metrics), scale) : 0;
  const headingWidth = (rows: Span, scale: number): number => showHeadings
    ? atScale(Math.max(MIN_HEADING_DIGITS, String(rows.last).length) * metrics.printDigit + HEADING_PADDING, scale)
    : 0;

  const fits = settings.fitToPage === true;
  const allowedCols = settings.pageSetup?.fitToWidth ?? 1;
  const allowedRows = settings.pageSetup?.fitToHeight ?? 1;
  const headingsInFit = (size: number): number => (HEADINGS_COUNT_IN_FIT ? size : 0);
  const scale = !fits ? settings.pageSetup?.scale ?? 100 : largestScale((candidate) => {
    const cols = colDots.map((dots) => atScale(dots, candidate));
    const rows = rowDotsAxis.map((dots) => atScale(dots, candidate));
    return wanted.every((area) =>
      (allowedCols === 0 || sliceStarts(cols, [area.cols], titleCols,
        columnRoom(width) - headingsInFit(headingWidth(area.rows, candidate)), allowedCols).length <= allowedCols)
      && (allowedRows === 0 || sliceStarts(rows, [area.rows], titleRows,
        rowRoom(height) - headingsInFit(headingHeight(candidate)), allowedRows).length <= allowedRows));
  });

  const colAxis = colDots.map((dots) => atScale(dots, scale));
  const rowAxis = rowDotsAxis.map((dots) => atScale(dots, scale));
  // A fitted direction has no manual breaks.
  const rowBreaks = fits && allowedRows !== 0 ? [] : settings.rowBreaks ?? [];
  const colBreaks = fits && allowedCols !== 0 ? [] : settings.colBreaks ?? [];
  const ranges: PrintRange[] = [];
  let pageCount = 0;
  for (const { rows, cols } of wanted) {
    const heading = headingWidth(rows, scale);
    const rowStarts = sliceStarts(rowAxis, segments(rows, cols, rowBreaks), titleRows, rowRoom(height) - headingHeight(scale));
    const colStarts = sliceStarts(colAxis, segments(cols, rows, colBreaks), titleCols, columnRoom(width) - heading);
    ranges.push({ rows, cols, rowStarts, colStarts, pagesBefore: pageCount, headingWidth: heading });
    pageCount += rowStarts.length * colStarts.length;
  }
  return {
    paper, margins, scale, rowAxis, colAxis, titleRows, titleCols,
    headingHeight: headingHeight(scale),
    gridLines: settings.printOptions?.gridLines === true,
    rightToLeft: worksheet.rightToLeft === true,
    overThenDown: settings.pageSetup?.pageOrder === 'overThenDown',
    centered: {
      across: settings.printOptions?.horizontalCentered === true,
      down: settings.printOptions?.verticalCentered === true,
    },
    ranges, pageCount,
  };
}

/** What stands on a page of the plan, counted from 0. */
export function printPage(plan: PrintPlan, page: number): PrintPage {
  const range = plan.ranges.find(({ pagesBefore, rowStarts, colStarts }) =>
    pagesBefore <= page && page < pagesBefore + rowStarts.length * colStarts.length);
  if (!range || !Number.isInteger(page)) throw new RangeError(`The plan has no page ${page}`);
  const index = page - range.pagesBefore;
  const perLine = plan.overThenDown ? range.colStarts.length : range.rowStarts.length;
  const [line, place] = [Math.floor(index / perLine), index % perLine];
  const rows = slice(range.rowStarts, range.rows, plan.overThenDown ? line : place);
  const cols = slice(range.colStarts, range.cols, plan.overThenDown ? place : line);
  const titleRows = titlesBefore(plan.titleRows, rows.first);
  const titleCols = titlesBefore(plan.titleCols, cols.first);
  const width = range.headingWidth + extent(plan.colAxis, titleCols) + extent(plan.colAxis, cols);
  const height = plan.headingHeight + extent(plan.rowAxis, titleRows) + extent(plan.rowAxis, rows);
  const { paper, margins, centered } = plan;
  const across = centered.across
    ? centering(paper.width - margins.left - margins.right, width, CENTERING_LOSS.across) : 0;
  const down = centered.down
    ? centering(paper.height - margins.top - margins.bottom, height, CENTERING_LOSS.down) : 0;
  return {
    range, rows, cols, titleRows, titleCols, width, height,
    x: plan.rightToLeft ? paper.width - margins.right - across - width : margins.left + across,
    y: margins.top + down,
  };
}

/** Distance from the margin to a centred block; one that is too large starts at
 *  the margin. */
function centering(available: number, content: number, loss: number): number {
  return Math.max(0, Math.floor((available - content - loss) / 2));
}

function slice(starts: readonly number[], range: Span, index: number): Span {
  return { first: starts[index], last: (starts[index + 1] ?? range.last + 1) - 1 };
}

function extent(axis: DotAxis, span: Span | undefined): number {
  return span ? axis.offsetOf(span.last + 1) - axis.offsetOf(span.first) : 0;
}

/** The titles that lie before the first row or column of a page. */
function titlesBefore(titles: Span | undefined, first: number): Span | undefined {
  return titles && titles.first < first
    ? { first: titles.first, last: Math.min(titles.last, first - 1) } : undefined;
}

/** The parts of a range between its manual breaks. `cross` is the other direction
 *  of the range: a break whose span does not touch it does not count. */
function segments(range: Span, cross: Span, breaks: readonly PageBreak[]): Span[] {
  const ends = breaks
    .filter(({ id, min = 0, max = 0, man }) => man === true
      && id >= range.first && id < range.last && min + 1 <= cross.last && max + 1 >= cross.first)
    .map(({ id }) => id)
    .sort((a, b) => a - b);
  const parts: Span[] = [];
  let first = range.first;
  for (const last of [...ends, range.last]) {
    if (last < first) continue;
    parts.push({ first, last });
    first = last + 1;
  }
  return parts;
}

/** First row or column of each page. A page takes what fits beside its titles,
 *  and at least one that is not hidden. A part with nothing but hidden ones gets
 *  no page. Stops once there are more than `enough` pages. */
function sliceStarts(
  axis: DotAxis, parts: readonly Span[], titles: Span | undefined, room: number, enough = Infinity,
): number[] {
  const starts: number[] = [];
  for (const part of parts) {
    const end = axis.offsetOf(part.last + 1);
    let first = part.first;
    while (first <= part.last && axis.offsetOf(first) < end) {
      starts.push(first);
      if (starts.length > enough) return starts;
      const offset = axis.offsetOf(first);
      const visible = axis.lastEndingBy(offset) + 1;
      const fitting = offset + room - extent(axis, titlesBefore(titles, first));
      first = axis.lastEndingBy(Math.max(fitting, axis.offsetOf(visible + 1))) + 1;
    }
  }
  return starts;
}

/** The largest whole per cent from 100 down to 10 that `fits`, or 10. A smaller
 *  scale never needs more pages: each row and column gets no larger, and a page
 *  that starts later repeats no more than the rows it no longer holds. So a
 *  binary search finds what trying every scale would. */
function largestScale(fits: (scale: number) => boolean): number {
  let low = MIN_SCALE;
  let high = 100;
  while (low < high) {
    const middle = Math.ceil((low + high) / 2);
    if (fits(middle)) low = middle;
    else high = middle - 1;
  }
  return low;
}

/** Heights in points of the rows that state one or are measured, by index. */
function statedHeights(
  worksheet: Worksheet, metrics: PrintMetrics,
): (readonly [index: number, points: number])[] {
  const heights: (readonly [number, number])[] = Object.entries(worksheet.rowHeights)
    .map(([index, points]) => [Number(index), points] as const);
  for (const row of worksheet.rows) {
    if (Object.hasOwn(worksheet.rowHeights, row.index)) continue;
    const points = row.hidden ? 0 : metrics.rowHeight?.(row);
    if (points !== undefined) heights.push([row.index, points]);
  }
  return heights.sort(([a], [b]) => a - b);
}

function* columnPixels(grid: GridGeometry['col']): Generator<readonly [number, number]> {
  for (let col = 1; col <= MAX_WORKSHEET_COL; col++) yield [col, grid.sizeOf(col)];
}
