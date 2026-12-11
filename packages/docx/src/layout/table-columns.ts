import type {
  TableColumnCellConstraint,
  TableColumnLayoutInput,
  TableColumnRowConstraint,
  TablePreferredWidthConstraint,
} from './types.js';
import { exactLengthKeyFromNumber, type ExactLengthKey } from './exact-length.js';

const EPSILON_PT = 1e-9;

export interface TableCellHorizontalSpacingInsets {
  readonly startPt: number;
  readonly endPt: number;
}

/** §17.4.43/.44/.45 spacing lives inside the table grid: an outer edge owns
 * the full spacing and two adjacent cells share one inner gap. This projection
 * is shared by intrinsic constraints, child acquisition, and final cell boxes
 * so each stage uses the same content width. WORD_TABLE_CELL_SPACING_GEOMETRY
 * doubles those insets only for the measured separated-box class. */
export function tableCellHorizontalSpacingInsets(
  spacingPt: number,
  columnStart: number,
  columnSpan: number,
  columnCount: number,
  separatedGeometry = false,
): TableCellHorizontalSpacingInsets {
  const spacing = Number.isFinite(spacingPt) ? Math.max(0, spacingPt) : 0;
  const start = Math.max(0, columnStart);
  const end = start + Math.max(1, columnSpan);
  return {
    startPt: (start === 0 ? spacing : spacing / 2) * (separatedGeometry && spacing > 0 ? 2 : 1),
    endPt: (end >= Math.max(0, columnCount) ? spacing : spacing / 2) * (separatedGeometry && spacing > 0 ? 2 : 1),
  };
}

function finiteNonNegative(value: number | null | undefined): number {
  return typeof value === 'number' && Number.isFinite(value)
    ? Math.max(0, value)
    : 0;
}

function cleanWidths(widths: readonly number[]): number[] {
  return widths.map((width) => (Math.abs(width) <= EPSILON_PT ? 0 : width));
}

function requiredColumnCount(input: TableColumnLayoutInput): number {
  let count = input.gridWidthsPt.length;
  for (const row of input.rows) {
    for (const cell of row.cells) {
      count = Math.max(count, cell.columnStart + Math.max(1, cell.columnSpan));
    }
    const lastCellEnd = row.cells.reduce(
      (maximum, cell) => Math.max(maximum, cell.columnStart + Math.max(1, cell.columnSpan)),
      row.before?.columnSpan ?? 0,
    );
    count = Math.max(count, lastCellEnd + (row.after?.columnSpan ?? 0));
  }
  return count;
}

function spanSum(widths: readonly number[], start: number, span: number): number {
  let total = 0;
  const end = Math.min(widths.length, start + Math.max(1, span));
  for (let column = Math.max(0, start); column < end; column += 1) {
    total += widths[column] ?? 0;
  }
  return total;
}

function preferredPoints(
  preferred: TablePreferredWidthConstraint | null,
  percentageBasePt: number,
): number | null {
  if (!preferred) return null;
  return preferred.kind === 'pct'
    ? finiteNonNegative(preferred.value) * percentageBasePt
    : finiteNonNegative(preferred.value);
}

function setFirstRowSpan(
  widths: number[],
  start: number,
  span: number,
  preferredPt: number,
): void {
  const safeStart = Math.max(0, start);
  const safeSpan = Math.max(1, Math.min(span, widths.length - safeStart));
  if (safeSpan <= 0) return;
  const currentPt = spanSum(widths, safeStart, safeSpan);
  if (currentPt <= EPSILON_PT) {
    widths[safeStart + safeSpan - 1] = preferredPt;
    return;
  }
  // The guidance does not assign a first-row spanning delta to an individual
  // grid track. Preserve the authored tblGrid proportions inside that span;
  // subsequent-row disagreements have a separately documented last-ending
  // column rule below.
  const scale = preferredPt / currentPt;
  for (let column = safeStart; column < safeStart + safeSpan; column += 1) {
    widths[column] = (widths[column] ?? 0) * scale;
  }
}

function growLaterRowSpan(
  widths: number[],
  start: number,
  span: number,
  preferredPt: number,
): void {
  const safeStart = Math.max(0, start);
  const safeSpan = Math.max(1, Math.min(span, widths.length - safeStart));
  if (safeSpan <= 0) return;
  const currentPt = spanSum(widths, safeStart, safeSpan);
  if (preferredPt <= currentPt + EPSILON_PT) return;
  // §17.18.87's fixed guidance assigns a later-row disagreement to the last
  // grid column ending at that boundary. Keeping that exact ownership avoids a
  // sample-dependent distribution rule for merged cells.
  widths[safeStart + safeSpan - 1] += preferredPt - currentPt;
}

function rowConstraints(
  row: TableColumnRowConstraint,
  columnCount: number,
): Array<Readonly<{
  start: number;
  span: number;
  preferred: TablePreferredWidthConstraint | null;
}>> {
  const constraints: Array<Readonly<{
    start: number;
    span: number;
    preferred: TablePreferredWidthConstraint | null;
  }>> = [];
  if (row.before && row.before.columnSpan > 0) {
    constraints.push({ start: 0, span: row.before.columnSpan, preferred: row.before.preferredWidth });
  }
  for (const cell of row.cells) {
    constraints.push({
      start: cell.columnStart,
      span: cell.columnSpan,
      preferred: cell.preferredWidth,
    });
  }
  if (row.after && row.after.columnSpan > 0) {
    constraints.push({
      start: Math.max(0, columnCount - row.after.columnSpan),
      span: row.after.columnSpan,
      preferred: row.after.preferredWidth,
    });
  }
  return constraints;
}

function fixedWidths(
  input: TableColumnLayoutInput,
  columnCount: number,
  remainderToUnsized = true,
  outcome?: { remainderApplied: boolean },
): number[] {
  const widths = Array.from({ length: columnCount }, (_unused, column) => (
    finiteNonNegative(input.gridWidthsPt[column] ?? 0)
  ));
  const initialTotalPt = widths.reduce((sum, width) => sum + width, 0);
  const percentageBasePt = input.tablePreferredWidthPt
    ?? (initialTotalPt > 0 ? initialTotalPt : finiteNonNegative(input.availableWidthPt));

  input.rows.forEach((row, rowIndex) => {
    for (const constraint of rowConstraints(row, columnCount)) {
      const preferredPt = preferredPoints(constraint.preferred, percentageBasePt);
      if (preferredPt === null) continue;
      if (rowIndex === 0) {
        setFirstRowSpan(widths, constraint.start, constraint.span, preferredPt);
      } else {
        growLaterRowSpan(widths, constraint.start, constraint.span, preferredPt);
      }
    }
  });

  if (input.tablePreferredWidthPt === null) {
    resolveSingleColumnPercentages(widths, input.rows);
  }

  const targetPt = input.tablePreferredWidthPt;
  const totalPt = widths.reduce((sum, width) => sum + width, 0);
  if (targetPt !== null && targetPt >= 0 && totalPt <= EPSILON_PT && widths.length > 0) {
    // tblW still defines the total table width when every declared grid track
    // has zero width. The standard supplies no internal ratio in that case, so
    // equal tracks are the only source-independent deterministic allocation.
    return widths.map(() => targetPt / widths.length);
  }
  if (remainderToUnsized && targetPt !== null && totalPt > EPSILON_PT && targetPt > totalPt + EPSILON_PT
    && widths.some((width) => width <= EPSILON_PT)) {
    // Tracks that hold a cell but that no tblGrid width and no cell
    // preference sizes take what tblW leaves after the sized tracks, in equal
    // shares as when every track is unsized. Scaling instead would hand the
    // whole table to the sized tracks and leave these at zero. A track every
    // row skips (gridBefore/gridAfter) holds no cell and stays as it is.
    // Word for Windows 16.0.20625, 100 % table, two `<w:gridCol/>` without
    // w:w, first cell 25 %: the columns are 25 % and 75 % under fixed,
    // autofit and absent tblLayout.
    // A zero track inside a span whose cell states a width is sized by that
    // cell (the span's width sits on its other tracks), not unsized.
    // Spans are marked at their ends and summed once over the grid.
    const unpreferred = new Int32Array(widths.length + 1);
    const preferred = new Int32Array(widths.length + 1);
    for (const row of input.rows) {
      for (const cell of row.cells) {
        const start = Math.max(0, cell.columnStart);
        const end = Math.min(widths.length, cell.columnStart + Math.max(1, cell.columnSpan));
        if (start >= end) continue;
        const marks = cell.preferredWidth ? preferred : unpreferred;
        marks[start]! += 1;
        marks[end]! -= 1;
      }
    }
    let open = 0;
    let sized = 0;
    let count = 0;
    const unsized = widths.map((width, column) => {
      open += unpreferred[column]!;
      sized += preferred[column]!;
      const track = width <= EPSILON_PT && open > 0 && sized === 0;
      if (track) count += 1;
      return track;
    });
    if (count > 0) {
      if (outcome) outcome.remainderApplied = true;
      const share = (targetPt - totalPt) / count;
      return widths.map((width, column) => (unsized[column] ? share : width));
    }
  }
  if (targetPt !== null && targetPt >= 0 && totalPt > EPSILON_PT) {
    if (input.layout === 'autofit' && targetPt < totalPt) {
      const cells = input.rows.flatMap((row) => row.cells);
      if (cells.some((cell) => cell.noWrap === true && cell.preferredWidth?.kind === 'dxa')) {
        // §17.4.29's dxa priority also applies to the initial tblW fit. Use
        // authored track geometry before proportional shrink loses it, and
        // reduce unprotected neighbours to their content minima first. Fixed
        // layout and AutoFit without dxa noWrap retain the proportional pass.
        const { minimums } = singleColumnBounds(input.rows, columnCount, totalPt);
        return fitToAvailableWidth(widths, minimums, cells, targetPt, 0);
      }
    }
    const scale = targetPt / totalPt;
    return widths.map((width) => width * scale);
  }
  return widths;
}

/**
 * tcW percentages are relative to the resulting table width (§17.4.71), so a
 * percentage cannot in general be converted from the initial tblGrid total.
 * For cells spanning one grid track, solve the minimal fixed point exactly:
 * each track is max(authored/requested points, percentage * final total).
 *
 * Spanning percentage constraints remain represented by their first fixed
 * pass because the standard does not prescribe how to distribute a span's
 * circular delta over its internal grid tracks.
 */
function resolveSingleColumnPercentages(
  widths: number[],
  rows: readonly TableColumnRowConstraint[],
): void {
  const percentages = new Array<number>(widths.length).fill(0);
  for (const row of rows) {
    for (const cell of row.cells) {
      if (cell.columnSpan !== 1 || cell.preferredWidth?.kind !== 'pct') continue;
      const column = cell.columnStart;
      if (column < 0 || column >= widths.length) continue;
      percentages[column] = Math.max(
        percentages[column] ?? 0,
        finiteNonNegative(cell.preferredWidth.value),
      );
    }
  }

  let totalPt = widths.reduce((sum, width) => sum + width, 0);
  let active = percentages.map((percentage, column) => (
    percentage * totalPt > widths[column]! + EPSILON_PT
  ));
  const visited = new Set<string>();

  while (active.some(Boolean)) {
    const signature = active.map((value) => (value ? '1' : '0')).join('');
    if (visited.has(signature)) return;
    visited.add(signature);

    let fixedPt = 0;
    let activeFraction = 0;
    for (let column = 0; column < widths.length; column += 1) {
      if (active[column]) activeFraction += percentages[column] ?? 0;
      else fixedPt += widths[column] ?? 0;
    }
    // A set of preferences at or above 100% is internally inconsistent unless
    // it already spans the whole table. Widths are preferred, so retain the
    // finite fixed-pass result instead of inventing an unbounded table size.
    if (activeFraction >= 1 - EPSILON_PT) return;

    totalPt = fixedPt / (1 - activeFraction);
    const next = percentages.map((percentage, column) => (
      percentage * totalPt > widths[column]! + EPSILON_PT
    ));
    if (next.every((value, column) => value === active[column])) {
      for (let column = 0; column < widths.length; column += 1) {
        if (active[column]) widths[column] = percentages[column]! * totalPt;
      }
      return;
    }
    active = next;
  }
}

function singleColumnBounds(
  rows: readonly TableColumnRowConstraint[],
  columnCount: number,
  percentageBasePt: number,
): Readonly<{ minimums: number[]; maximums: number[] }> {
  const minimums = new Array<number>(columnCount).fill(0);
  const maximums = new Array<number>(columnCount).fill(0);
  for (const row of rows) {
    for (const cell of row.cells) {
      if (cell.columnSpan !== 1 || cell.columnStart < 0 || cell.columnStart >= columnCount) continue;
      minimums[cell.columnStart] = Math.max(
        minimums[cell.columnStart] ?? 0,
        finiteNonNegative(cell.minContentWidthPt),
      );
      maximums[cell.columnStart] = Math.max(
        maximums[cell.columnStart] ?? 0,
        finiteNonNegative(cell.maxContentWidthPt),
      );
    }
  }

  // §17.18.87: the first preferred width in a one-column track overrides that
  // column's maximum content width. Minimum content remains a hard lower bound
  // until the final forced-line-break step.
  const preferredSeen = new Array<boolean>(columnCount).fill(false);
  for (const row of rows) {
    for (const cell of row.cells) {
      const column = cell.columnStart;
      if (
        cell.columnSpan !== 1
        || column < 0
        || column >= columnCount
        || preferredSeen[column]
        || cell.preferredWidth === null
      ) continue;
      const preferredPt = preferredPoints(cell.preferredWidth, percentageBasePt);
      if (preferredPt === null) continue;
      maximums[column] = Math.max(minimums[column] ?? 0, preferredPt);
      preferredSeen[column] = true;
    }
  }
  for (let column = 0; column < columnCount; column += 1) {
    maximums[column] = Math.max(minimums[column] ?? 0, maximums[column] ?? 0);
  }
  return { minimums, maximums };
}

function shrinkOutsideSpan(
  widths: number[],
  minimums: readonly number[],
  start: number,
  span: number,
  requestedPt: number,
): number {
  const end = Math.min(widths.length, start + span);
  const outside = widths.map((_width, column) => column).filter((column) => (
    column < start || column >= end
  ));
  const slack = outside.map((column) => Math.max(0, widths[column]! - (minimums[column] ?? 0)));
  const totalSlackPt = slack.reduce((sum, value) => sum + value, 0);
  const transferredPt = Math.min(requestedPt, totalSlackPt);
  if (transferredPt <= EPSILON_PT || totalSlackPt <= EPSILON_PT) return 0;
  outside.forEach((column, index) => {
    widths[column] -= transferredPt * ((slack[index] ?? 0) / totalSlackPt);
  });
  return transferredPt;
}

function growSpan(widths: number[], start: number, span: number, amountPt: number): void {
  if (amountPt <= EPSILON_PT || span <= 0) return;
  const currentPt = spanSum(widths, start, span);
  for (let offset = 0; offset < span; offset += 1) {
    const column = start + offset;
    // §17.18.87 requires all tracks in a multi-column span to be enlarged but
    // does not prescribe the distribution. Retain existing grid proportions;
    // an all-zero span has no authored ratio, so share the delta equally.
    const ratio = currentPt > EPSILON_PT
      ? (widths[column] ?? 0) / currentPt
      : 1 / span;
    widths[column] += amountPt * ratio;
  }
}

export interface TableIntrinsicWidths {
  readonly minWidthPt: number;
  readonly maxWidthPt: number;
}

export function contentResolutionIntrinsicWidths(input: TableColumnLayoutInput): TableIntrinsicWidths | null {
  if (input.contentResolution !== true) return null;
  const resolved = contentResolutionColumns(input, requiredColumnCount(input));
  if (!resolved) return null;
  // The nested table holds its content at least and, unconstrained, the
  // width it resolves to; a percentage of its container asks for nothing.
  const minWidthPt = resolved.minimums.reduce((sum, width) => sum + width, 0);
  const maxWidthPt = Math.max(minWidthPt, input.tablePreferredWidthRelative === true
    ? contentResolutionDesiredWidthPt(resolved)
    : input.tablePreferredWidthPt ?? contentResolutionDesiredWidthPt(resolved));
  // Percentages that exhaust the table may have no finite unconstrained
  // width. Use the grid-based intrinsic interval so a containing noWrap
  // cell can still measure the nested table as an unbroken piece of content.
  return Number.isFinite(maxWidthPt) ? Object.freeze({ minWidthPt, maxWidthPt }) : null;
}

/**
 * Measure only the content interval contributed by a table when it is nested
 * inside another cell. This deterministically applies the ECMA-376 §17.18.87
 * content min/max algorithm to nested content. tblW/tcW remain preferred-width
 * constraints; using a nested occurrence's final fitted width as its parent's
 * content minimum would create a circular width constraint, so recursion uses
 * the intrinsic interval instead.
 *
 * Fixed-layout tables do not acquire cell-content constraints (§17.18.87).
 * They remain one fixed-width atom using their already-projected preferred
 * width; only AutoFit tables expose recursively measured content min/max.
 */
export function measureTableIntrinsicWidths(
  input: TableColumnLayoutInput,
): TableIntrinsicWidths {
  const columnCount = requiredColumnCount(input);
  if (input.layout === 'fixed') {
    const widthsPt = fixedWidths(input, columnCount);
    const widthPt = widthsPt.reduce((sum, width) => sum + width, 0);
    return Object.freeze({ minWidthPt: widthPt, maxWidthPt: widthPt });
  }
  const minimums = new Array<number>(columnCount).fill(0);
  const maximums = new Array<number>(columnCount).fill(0);
  const cells = input.rows.flatMap((row) => row.cells)
    .sort((left, right) => left.columnSpan - right.columnSpan);
  const enforce = (widths: number[], cell: TableColumnCellConstraint, requiredPt: number): void => {
    const start = Math.max(0, cell.columnStart);
    const span = Math.max(1, Math.min(cell.columnSpan, widths.length - start));
    if (span <= 0) return;
    const deficitPt = finiteNonNegative(requiredPt) - spanSum(widths, start, span);
    if (deficitPt > EPSILON_PT) growSpan(widths, start, span, deficitPt);
  };
  for (const cell of cells) {
    enforce(minimums, cell, cell.minContentWidthPt);
    enforce(maximums, cell, Math.max(cell.minContentWidthPt, cell.maxContentWidthPt));
  }
  const minWidthPt = minimums.reduce((sum, width) => sum + width, 0);
  const maxWidthPt = Math.max(
    minWidthPt,
    maximums.reduce((sum, width) => sum + width, 0),
  );
  return Object.freeze({ minWidthPt, maxWidthPt });
}

function enforceContentConstraint(
  widths: number[],
  minimums: readonly number[],
  transferFloors: readonly number[],
  maximums: readonly number[],
  cell: TableColumnCellConstraint,
): void {
  const start = Math.max(0, cell.columnStart);
  const span = Math.max(1, Math.min(cell.columnSpan, widths.length - start));
  if (span <= 0) return;
  const requiredPt = finiteNonNegative(cell.minContentWidthPt);
  const currentPt = spanSum(widths, start, span);
  if (requiredPt <= currentPt + EPSILON_PT) return;
  const maximumPt = span === 1
    ? (maximums[start] ?? requiredPt)
    : Math.max(requiredPt, finiteNonNegative(cell.maxContentWidthPt));

  // The autofit guidance permits a deficient cell to grow anywhere from its
  // minimum through maximum while first reclaiming slack from other tracks.
  // Reclaim toward maximum, then expand the table only as far as its minimum.
  const transferredPt = shrinkOutsideSpan(
    widths,
    transferFloors,
    start,
    span,
    Math.max(0, maximumPt - currentPt),
  );
  growSpan(widths, start, span, transferredPt);

  const afterPreferredTransferPt = spanSum(widths, start, span);
  if (afterPreferredTransferPt < requiredPt - EPSILON_PT) {
    // Once other tracks have reached their absolute minima, §17.4.29 allows
    // reclaiming protected dxa width to satisfy this cell's own minimum, but
    // not to enlarge it toward its optional maximum.
    const minimumTransferPt = shrinkOutsideSpan(
      widths, minimums, start, span, requiredPt - afterPreferredTransferPt,
    );
    growSpan(widths, start, span, minimumTransferPt);
    const afterMinimumTransferPt = spanSum(widths, start, span);
    if (afterMinimumTransferPt < requiredPt - EPSILON_PT) {
      growSpan(widths, start, span, requiredPt - afterMinimumTransferPt);
    }
  }
}

function noWrapPreferredFloors(
  widths: readonly number[],
  minimums: readonly number[],
  cells: readonly TableColumnCellConstraint[],
): number[] {
  const floors = [...minimums];
  for (const cell of cells) {
    if (cell.noWrap !== true || cell.preferredWidth?.kind !== 'dxa') continue;
    const start = Math.max(0, cell.columnStart);
    const span = Math.max(1, Math.min(cell.columnSpan, widths.length - start));
    const currentPt = spanSum(widths, start, span);
    if (currentPt <= EPSILON_PT) continue;
    // The authored preference survives earlier fitting; a shrunken track
    // cannot redefine the protected width (§17.4.29).
    const protectedPt = finiteNonNegative(cell.preferredWidth.value);
    for (let column = start; column < start + span; column += 1) {
      // §17.4.29 protects the span's aggregate preferred width. Retain its
      // existing grid proportions because the rule does not assign that
      // preference to individual tracks within a merged cell.
      floors[column] = Math.max(
        floors[column] ?? 0,
        widths[column]! * protectedPt / currentPt,
      );
    }
  }
  return floors;
}

/** WORD_AUTOFIT_CONTENT_COLUMN_GROWTH (table-compatibility.ts): tblGrid is
 * initial geometry (§17.4.48), not a content maximum. The measured two-track
 * controls release an unpreferred short track's excess saved width. When both
 * tracks grow, Word interpolates their content minima toward their maxima,
 * rather than sharing deficits over the saved grid. Simultaneous growth with
 * more tracks or spans is unmeasured and keeps the existing solver result. */
function growUnpreferredColumns(
  widths: number[],
  minimums: readonly number[],
  maximums: readonly number[],
  cells: readonly TableColumnCellConstraint[],
  rows: readonly TableColumnRowConstraint[],
  availableWidthPt: number,
): void {
  // A saved track without a cell has no content maximum. In particular,
  // §17.4.85/.86 wAfter/wBefore constrain omitted row intervals; treating
  // their absent content as a zero maximum would discard the specified width.
  // Only actual unpreferred cells establish eligibility. An omitted interval
  // stays excluded even when another row has an auto cell in that track.
  const eligible = widths.map(() => false);
  for (const cell of cells) {
    if (cell.preferredWidth === null && cell.columnSpan === 1
      && cell.columnStart >= 0 && cell.columnStart < widths.length) {
      eligible[cell.columnStart] = true;
    }
  }
  for (const cell of cells) {
    if (cell.preferredWidth === null && cell.columnSpan === 1) continue;
    const start = Math.max(0, cell.columnStart);
    const end = Math.min(widths.length, start + Math.max(1, cell.columnSpan));
    for (let column = start; column < end; column += 1) eligible[column] = false;
  }
  // All omissions are prefixes/suffixes. Union them before walking tracks,
  // avoiding a repeated full-grid scan for each row.
  let beforeSpan = 0;
  let afterSpan = 0;
  for (const row of rows) {
    beforeSpan = Math.max(beforeSpan, row.before?.columnSpan ?? 0);
    afterSpan = Math.max(afterSpan, row.after?.columnSpan ?? 0);
  }
  for (let column = 0; column < Math.min(widths.length, beforeSpan); column += 1) eligible[column] = false;
  for (let column = Math.max(0, widths.length - afterSpan); column < widths.length; column += 1) eligible[column] = false;
  const twoUnpreferredTracks = widths.length === 2 && eligible.every(Boolean);
  if (twoUnpreferredTracks) {
    widths.forEach((width, column) => {
      widths[column] = Math.min(width, maximums[column] ?? width);
    });
  }
  const deficits = widths.map((width, column) => (eligible[column]
    ? Math.max(0, (maximums[column] ?? 0) - width)
    : 0));
  const totalDeficitPt = deficits.reduce((sum, deficit) => sum + deficit, 0);
  if (totalDeficitPt <= EPSILON_PT) return;
  if (deficits.filter((deficit) => deficit > EPSILON_PT).length > 1) {
    if (!twoUnpreferredTracks) return;
    const minimumPt = minimums.reduce((sum, width) => sum + width, 0);
    if (minimumPt > availableWidthPt) return;
    const intervals = maximums.map((maximum, column) => Math.max(0, maximum - (minimums[column] ?? 0)));
    const totalIntervalPt = intervals.reduce((sum, width) => sum + width, 0);
    if (totalIntervalPt <= EPSILON_PT) return;
    const fraction = Math.min(1, (availableWidthPt - minimumPt) / totalIntervalPt);
    widths.forEach((_width, column) => {
      widths[column] = (minimums[column] ?? 0) + fraction * intervals[column]!;
    });
    return;
  }
  const roomPt = availableWidthPt - widths.reduce((sum, width) => sum + width, 0);
  if (roomPt <= EPSILON_PT) return;
  const growPt = Math.min(roomPt, totalDeficitPt);
  deficits.forEach((deficit, column) => {
    widths[column] = (widths[column] ?? 0) + growPt * deficit / totalDeficitPt;
  });
}

function fitToAvailableWidth(
  widths: number[],
  minimums: readonly number[],
  cells: readonly TableColumnCellConstraint[],
  availableWidthPt: number,
  outerMarginAllowancePt: number,
): number[] {
  const totalPt = widths.reduce((sum, width) => sum + width, 0);
  if (totalPt <= availableWidthPt + EPSILON_PT || totalPt <= EPSILON_PT) return widths;

  const result = [...widths];
  // ECMA-376 §17.4.29: a noWrap dxa cell retains its preferred width while
  // other cells can still shrink to their absolute content minima. A later
  // pass may shrink that preference if those other minima exhaust the band.
  const protectedFloors = noWrapPreferredFloors(result, minimums, cells);
  const shrinkToFloors = (floors: readonly number[], requestedPt: number): number => {
    const slack = result.map((width, column) => Math.max(0, width - (floors[column] ?? 0)));
    const totalSlackPt = slack.reduce((sum, value) => sum + value, 0);
    const shrinkPt = Math.min(requestedPt, totalSlackPt);
    if (shrinkPt <= EPSILON_PT || totalSlackPt <= EPSILON_PT) return 0;
    result.forEach((_width, column) => {
      result[column] -= shrinkPt * ((slack[column] ?? 0) / totalSlackPt);
    });
    return shrinkPt;
  };
  const requestedShrinkPt = totalPt - availableWidthPt;
  const protectedShrinkPt = shrinkToFloors(protectedFloors, requestedShrinkPt);
  shrinkToFloors(minimums, requestedShrinkPt - protectedShrinkPt);

  // A proportional column shrink can violate an otherwise satisfiable minimum
  // on a spanning cell even though another track still has slack. Restore each
  // spanning minimum by transferring that outside slack before declaring that
  // forced line breaks are necessary.
  for (const cell of cells) {
    if (cell.columnSpan <= 1) continue;
    const start = Math.max(0, cell.columnStart);
    const span = Math.max(1, Math.min(cell.columnSpan, result.length - start));
    const deficitPt = finiteNonNegative(cell.minContentWidthPt) - spanSum(result, start, span);
    if (deficitPt <= EPSILON_PT) continue;
    const preferredTransferPt = shrinkOutsideSpan(result, protectedFloors, start, span, deficitPt);
    const transferredPt = preferredTransferPt + shrinkOutsideSpan(
      result, minimums, start, span, deficitPt - preferredTransferPt,
    );
    growSpan(result, start, span, transferredPt);
    if (transferredPt < deficitPt - EPSILON_PT) {
      growSpan(result, start, span, deficitPt - transferredPt);
    }
  }

  const afterSlackPt = result.reduce((sum, width) => sum + width, 0);
  if (afterSlackPt <= availableWidthPt + EPSILON_PT || afterSlackPt <= EPSILON_PT) {
    return cleanWidths(result);
  }
  const autoNoWrapCell = cells.find((cell) => cell.noWrap === true
    && cell.preferredWidth === null && cell.columnSpan === 1);
  if (
    outerMarginAllowancePt > EPSILON_PT
    && (autoNoWrapCell?.minContentWidthPt ?? 0)
      > availableWidthPt - outerMarginAllowancePt + EPSILON_PT
    && result.length === 2
    && cells.length === 2
    && cells.every((cell) => cell.columnSpan === 1)
    && cells.some((cell) => cell.columnStart === 0)
    && cells.some((cell) => cell.columnStart === 1)
    && autoNoWrapCell
    && cells.filter((cell) => cell.noWrap === true).length === 1
  ) {
    // WORD_AUTOFIT_NOWRAP_AUTO_FORCED_FIT (table-compatibility.ts): scale
    // content-only widths against the text band, then distribute the outer
    // margin allowance according to the OTHER cell's content width. §17.18.87
    // does not define the forced-break distribution; the recorded evidence in
    // that rule is limited to this two-cell case.
    const margins = [0, 0];
    for (const cell of cells) margins[cell.columnStart] = finiteNonNegative(cell.horizontalMarginsPt);
    const contentWidths = result.map((width, column) => Math.max(0, width - (margins[column] ?? 0)));
    const contentTotalPt = contentWidths.reduce((sum, width) => sum + width, 0);
    if (contentTotalPt > EPSILON_PT) {
      const contentBandPt = Math.max(0, availableWidthPt - outerMarginAllowancePt);
      const scaled = contentWidths.map((width) => width * contentBandPt / contentTotalPt);
      const noWrapColumn = autoNoWrapCell.columnStart;
      const ordinaryColumn = 1 - noWrapColumn;
      scaled[noWrapColumn] += outerMarginAllowancePt
        * (contentWidths[ordinaryColumn] ?? 0) / contentTotalPt;
      scaled[ordinaryColumn] += outerMarginAllowancePt
        * (contentWidths[noWrapColumn] ?? 0) / contentTotalPt;
      return cleanWidths(scaled);
    }
  }
  // The jointly retained minima do not fit, so §17.18.87 now permits forced
  // line breaks. It does not prescribe the final track distribution; reuse the
  // proportional reduction defined by its fixed-layout guidance as an explicit
  // deterministic solver policy, not as a compatibility constant.
  const scale = Math.max(0, availableWidthPt) / afterSlackPt;
  return cleanWidths(result.map((width) => width * scale));
}

/** Column facts of WORD_AUTOFIT_CONTENT_RESOLUTION. `minimums` hold content;
 * `maximums` are what a column takes when nothing constrains the table. */
export interface ContentResolutionColumns {
  readonly kinds: readonly ('dxa' | 'pct' | 'auto')[];
  readonly minimums: readonly number[];
  readonly maximums: readonly number[];
  /** Fractions of the table width, zero for a column that is not pct. */
  readonly fractions: readonly number[];
  /** What each column's minimum holds beside its content. */
  readonly insets: readonly number[];
  /** A column with a noWrap cell of preferred dxa width (§17.4.29). */
  readonly protectedColumns: boolean;
  /** The spanning cells, in the order their minima were placed. */
  readonly spans: readonly TableColumnCellConstraint[];
}

/**
 * WORD_AUTOFIT_CONTENT_RESOLUTION (table-compatibility.ts): the column
 * structure, or null outside the rule: rows that skip or fail to fill the grid,
 * columns covered only by spans, and spans with noWrap or percentage
 * preferences or crossing a percentage column.
 */
function contentResolutionStructure(
  input: TableColumnLayoutInput,
  // Every row must fill the same grid, so the first row suffices to size it
  // for the early admission check.
  columnCount = Math.max(input.gridWidthsPt.length,
    input.rows[0]?.cells.reduce((sum, cell) => sum + cell.columnSpan, 0) ?? 0),
) {
  if (input.layout !== 'autofit' || columnCount === 0) return null;
  const dxa = new Array<number | null>(columnCount).fill(null);
  const fractions = new Array<number>(columnCount).fill(0);
  const hasUnspannedCell = new Array<boolean>(columnCount).fill(false);
  let protectedColumns = false;
  const spans: TableColumnCellConstraint[] = [];
  for (const row of input.rows) {
    if (row.before !== null || row.after !== null) return null;
    // A row that leaves grid columns without a cell is outside the rule.
    if (row.cells.reduce((sum, cell) => sum + cell.columnSpan, 0) !== columnCount) return null;
    for (const cell of row.cells) {
      if (cell.columnStart < 0 || cell.columnStart + cell.columnSpan > columnCount) return null;
      // A noWrap cell without a dxa width already carries its unbroken
      // content as its minimum; with one, §17.4.29 protects that width.
      if (cell.noWrap === true && cell.preferredWidth?.kind === 'dxa') protectedColumns = true;
      if (cell.columnSpan !== 1) {
        if (cell.preferredWidth?.kind === 'pct' || cell.noWrap === true) return null;
        spans.push(cell);
        continue;
      }
      const column = cell.columnStart;
      hasUnspannedCell[column] = true;
      if (cell.preferredWidth?.kind === 'dxa') {
        dxa[column] = Math.max(dxa[column] ?? 0, finiteNonNegative(cell.preferredWidth.value));
      } else if (cell.preferredWidth?.kind === 'pct') {
        fractions[column] = Math.max(fractions[column]!, finiteNonNegative(cell.preferredWidth.value));
      }
    }
  }
  // The measured span rules start from the min/max of unspanned cells.
  // Without one in every column, use the grid-based solver.
  if (hasUnspannedCell.includes(false)) return null;
  const kinds = dxa.map((width, column) => (width !== null ? 'dxa' : fractions[column]! > 0 ? 'pct' : 'auto'));
  // §17.4.29 protects dxa noWrap widths until other cells reach their minima.
  // Percentage shares are assigned first here, so let the grid-based solver
  // handle tables where those shares can compete with a protected width.
  if (protectedColumns && kinds.includes('pct')) return null;
  for (const cell of spans) {
    if (kinds.slice(cell.columnStart, cell.columnStart + cell.columnSpan).includes('pct')) return null;
  }
  return { kinds, dxa, fractions, spans, protectedColumns };
}

/** Reject structural fallbacks before acquiring cell intrinsic widths. */
export function hasContentResolutionStructure(input: TableColumnLayoutInput): boolean {
  return contentResolutionStructure(input) !== null;
}

function contentResolutionColumns(
  input: TableColumnLayoutInput,
  columnCount: number,
): ContentResolutionColumns | null {
  if (input.contentResolution !== true) return null;
  const structure = contentResolutionStructure(input, columnCount);
  if (!structure) return null;
  const { kinds, dxa, fractions, spans, protectedColumns } = structure;
  const minimums = new Array<number>(columnCount).fill(0);
  const contentMaximums = new Array<number>(columnCount).fill(0);
  const insets = new Array<number>(columnCount).fill(0);
  for (const row of input.rows) {
    for (const cell of row.cells) {
      if (cell.columnSpan !== 1) continue;
      const column = cell.columnStart;
      const minimumPt = finiteNonNegative(cell.minContentWidthPt);
      insets[column] = Math.max(insets[column]!, finiteNonNegative(cell.horizontalMarginsPt));
      minimums[column] = Math.max(minimums[column]!, minimumPt);
      contentMaximums[column] = Math.max(contentMaximums[column]!, minimumPt, finiteNonNegative(cell.maxContentWidthPt));
    }
  }
  const maximums = kinds.map((kind, column) => (kind === 'dxa'
    ? Math.max(dxa[column]!, minimums[column]!)
    : contentMaximums[column]!));
  kinds.forEach((kind, column) => { if (kind !== 'pct') fractions[column] = 0; });
  spans.sort((left, right) => left.columnSpan - right.columnSpan);
  for (const cell of spans) {
    const start = cell.columnStart;
    const end = start + cell.columnSpan;
    // A preferred width beyond the spanned columns goes to the last of them.
    if (cell.preferredWidth?.kind === 'dxa') {
      const excessPt = finiteNonNegative(cell.preferredWidth.value) - spanSum(maximums, start, cell.columnSpan);
      if (excessPt > EPSILON_PT) maximums[end - 1] = maximums[end - 1]! + excessPt;
    }
    // Content beyond the spanned columns is shared by minimum plus maximum.
    const requiredPt = finiteNonNegative(cell.minContentWidthPt);
    if (requiredPt > spanSum(minimums, start, cell.columnSpan) + EPSILON_PT) {
      let weightPt = 0;
      for (let column = start; column < end; column += 1) weightPt += minimums[column]! + maximums[column]!;
      for (let column = start; column < end; column += 1) {
        const sharePt = weightPt > EPSILON_PT
          ? requiredPt * (minimums[column]! + maximums[column]!) / weightPt
          : requiredPt / cell.columnSpan;
        minimums[column] = Math.max(minimums[column]!, sharePt);
        maximums[column] = Math.max(maximums[column]!, minimums[column]!);
      }
    }
  }
  return { kinds, minimums, maximums, fractions, insets, protectedColumns, spans };
}

/** The width the table takes when nothing constrains it: every percentage
 * column holds its content at its share, and the others their maxima in the
 * share the percentages leave. */
function contentResolutionDesiredWidthPt(columns: ContentResolutionColumns): number {
  const { kinds, maximums, fractions } = columns;
  const fractionTotal = fractions.reduce((sum, fraction) => sum + fraction, 0);
  let otherPt = 0;
  let desiredPt = 0;
  kinds.forEach((kind, column) => {
    if (kind === 'pct') desiredPt = Math.max(desiredPt, maximums[column]! / fractions[column]!);
    else otherPt += maximums[column]!;
  });
  if (fractionTotal <= 0) return otherPt;
  if (otherPt <= 0) return desiredPt;
  // Percentages that leave no share for the other columns ask for all the
  // width there is.
  return fractionTotal >= 1 - EPSILON_PT ? Infinity : Math.max(desiredPt, otherPt / (1 - fractionTotal));
}

/** Minimum plus the same fraction of every interval to the maximum. */
function interpolateToward(
  widths: number[],
  columns: readonly number[],
  minimums: readonly number[],
  maximums: readonly number[],
  targetPt: number,
): void {
  const minimumPt = columns.reduce((sum, column) => sum + minimums[column]!, 0);
  const intervalPt = columns.reduce((sum, column) => sum + maximums[column]! - minimums[column]!, 0);
  const fraction = intervalPt > EPSILON_PT ? Math.max(0, Math.min(1, (targetPt - minimumPt) / intervalPt)) : 0;
  for (const column of columns) {
    widths[column] = minimums[column]! + fraction * (maximums[column]! - minimums[column]!);
  }
}

/**
 * The measured one-line share (docx-021): in a top-level table without a
 * preferred table width or a protected noWrap width, a span without a dxa
 * preferred width over columns that all have one asks for its content on
 * one line; what passes the maxima of its columns is shared by those
 * maxima. It reads the maxima left once every span's minimum is placed, so
 * neither the order of the rows nor another span's share changes it. Other
 * tables, spans and columns are unmeasured and keep the minimum share
 * alone. Returns the grown maxima, or null when no span grows any or the
 * share cannot stand: the grown maxima or the minima would pass the
 * ceiling. Growth only adds, so the first span that passes it ends the work.
 */
export function contentResolutionOneLineMaximums(
  input: TableColumnLayoutInput, columns: ContentResolutionColumns,
): number[] | null {
  if (input.contentResolutionSpanOneLine !== true || input.tablePreferredWidthPt !== null
    || columns.protectedColumns || columns.spans.length === 0) return null;
  const { kinds, maximums: placed, minimums } = columns;
  const ceilingPt = contentResolutionCeilingPt(input) + EPSILON_PT;
  // The desired width is at least the sum of the maxima outside percentage
  // columns, which the spanned dxa columns grow.
  let totalPt = 0;
  let minimumPt = 0;
  for (let column = 0; column < kinds.length; column += 1) {
    if (kinds[column] !== 'pct') totalPt += placed[column]!;
    minimumPt += minimums[column]!;
  }
  if (totalPt > ceilingPt || minimumPt > ceilingPt) return null;
  // Prefix counts of columns without a dxa width and prefix sums of the
  // placed maxima: each span is screened and summed in constant time.
  let otherKinds: number[] | null = null;
  let placedSums: number[] | null = null;
  let grown: number[] | null = null;
  for (const cell of columns.spans) {
    if (cell.preferredWidth?.kind === 'dxa') continue;
    if (!otherKinds || !placedSums) {
      otherKinds = [0];
      placedSums = [0];
      for (let column = 0; column < kinds.length; column += 1) {
        otherKinds.push(otherKinds[column]! + (kinds[column] === 'dxa' ? 0 : 1));
        placedSums.push(placedSums[column]! + placed[column]!);
      }
    }
    const start = cell.columnStart;
    const end = start + cell.columnSpan;
    if (otherKinds[end]! !== otherKinds[start]!) continue;
    const oneLinePt = finiteNonNegative(cell.maxContentWidthPt);
    const maximumPt = placedSums[end]! - placedSums[start]!;
    if (oneLinePt <= maximumPt + EPSILON_PT || maximumPt <= EPSILON_PT) continue;
    for (let column = start; column < end; column += 1) {
      const sharePt = oneLinePt * placed[column]! / maximumPt;
      // A column grows only by more than the solver's tolerance.
      if (sharePt <= (grown ?? placed)[column]! + EPSILON_PT) continue;
      grown ??= [...placed];
      totalPt += sharePt - grown[column]!;
      grown[column] = sharePt;
    }
    if (totalPt > ceilingPt) return null;
  }
  return grown;
}

/** WORD_AUTOFIT_CONTENT_RESOLUTION: column widths from content, preferred
 * cell widths and the table width; tblGrid takes no part. */
export function contentResolutionWidthsPt(
  input: TableColumnLayoutInput, columnCount = requiredColumnCount(input),
): number[] | null {
  const columns = contentResolutionColumns(input, columnCount);
  if (!columns) return null;
  // WORD_AUTOFIT_CONTENT_RESOLUTION scopes the one-line share of spans to
  // a table that takes its grown maxima unconstrained; where they would
  // bind the ceiling the table keeps the resolution without the share.
  const grownMaximums = contentResolutionOneLineMaximums(input, columns);
  if (grownMaximums) {
    const grown = { ...columns, maximums: grownMaximums };
    const ceilingPt = contentResolutionCeilingPt(input);
    const desiredPt = contentResolutionDesiredWidthPt(grown);
    if (Number.isFinite(desiredPt) && desiredPt <= ceilingPt + EPSILON_PT
      && columns.minimums.reduce((sum, width) => sum + width, 0) <= ceilingPt + EPSILON_PT) {
      const widths = resolveContentResolutionColumns(input, grown, columnCount);
      if (widths) return widths;
    }
  }
  return resolveContentResolutionColumns(input, columns, columnCount);
}

function contentResolutionCeilingPt(input: TableColumnLayoutInput): number {
  return input.availableWidthPt === null ? Infinity
    : Math.max(0, finiteNonNegative(input.availableWidthPt) - finiteNonNegative(input.contentResolutionCeilingInsetPt));
}

function resolveContentResolutionColumns(
  input: TableColumnLayoutInput, columns: ContentResolutionColumns, columnCount: number,
): number[] | null {
  const { kinds, minimums, maximums, fractions } = columns;
  const minimumPt = minimums.reduce((sum, width) => sum + width, 0);
  const ceilingPt = contentResolutionCeilingPt(input);
  const binds = minimumPt > ceilingPt + EPSILON_PT || (input.tablePreferredWidthPt === null
    && contentResolutionDesiredWidthPt(columns) > ceilingPt + EPSILON_PT);
  if (binds && input.contentResolutionCeilingEstablished === false) return null;
  if (minimumPt > ceilingPt + EPSILON_PT) {
    // The minima do not fit the ceiling: every column keeps what stands
    // beside its content, and the content shares the rest in proportion.
    const insetPt = columns.insets.reduce((sum, width, column) => sum + Math.min(width, minimums[column]!), 0);
    const contentPt = minimumPt - insetPt;
    if (contentPt <= EPSILON_PT || ceilingPt <= insetPt) {
      return cleanWidths(minimums.map((width) => width * ceilingPt / minimumPt));
    }
    return cleanWidths(minimums.map((width, column) => {
      const inset = Math.min(columns.insets[column]!, width);
      return inset + (ceilingPt - insetPt) * (width - inset) / contentPt;
    }));
  }
  // An absolute preferred width is kept past the ceiling where that was
  // measured; a share of the container and an automatic width are held.
  const preferredPt = input.tablePreferredWidthPt;
  const tableWidthPt = preferredPt !== null && input.tablePreferredWidthRelative !== true
    && input.contentResolutionAbsoluteWidthUnbounded === true
    ? Math.max(minimumPt, preferredPt)
    : Math.max(minimumPt, Math.min(ceilingPt, preferredPt ?? contentResolutionDesiredWidthPt(columns)));
  // §17.4.29: a protected width is the previous solver's to shrink.
  if (columns.protectedColumns && tableWidthPt < maximums.reduce((sum, width) => sum + width, 0) - EPSILON_PT) return null;
  if (!Number.isFinite(tableWidthPt)) return null;
  const widths = new Array<number>(columnCount).fill(0);
  const percentages = kinds.flatMap((kind, column) => (kind === 'pct' ? [column] : []));
  const others = kinds.flatMap((kind, column) => (kind === 'pct' ? [] : [column]));
  const fractionTotal = fractions.reduce((sum, fraction) => sum + fraction, 0);
  // Each percentage column takes its share in turn, as far as the table
  // reaches; percentage columns alone share what their percentages leave.
  const fractionScale = others.length === 0 && fractionTotal > 0 && fractionTotal < 1 ? 1 / fractionTotal : 1;
  let restPt = tableWidthPt;
  for (const column of percentages) {
    widths[column] = Math.max(0, Math.min(restPt, tableWidthPt * fractions[column]! * fractionScale));
    restPt -= widths[column]!;
  }
  // The other columns keep at least their content, and so does every
  // percentage column: what that takes comes off the shares above it.
  const othersMinimumPt = others.reduce((total, column) => total + minimums[column]!, 0);
  const shares = [...widths];
  for (const column of percentages) widths[column] = Math.max(widths[column]!, minimums[column]!);
  const percentagesPt = percentages.reduce((total, column) => total + widths[column]!, 0);
  if (percentagesPt > tableWidthPt - othersMinimumPt + EPSILON_PT) {
    interpolateToward(widths, percentages, minimums,
      shares.map((share, column) => Math.max(share, minimums[column]!)), tableWidthPt - othersMinimumPt);
  }
  restPt = tableWidthPt - percentages.reduce((total, column) => total + widths[column]!, 0);
  if (others.length === 0) return cleanWidths(widths);
  const sum = (set: readonly number[], values: readonly number[]) =>
    set.reduce((total, column) => total + values[column]!, 0);
  const autos = others.filter((column) => kinds[column] === 'auto');
  const fixed = others.filter((column) => kinds[column] === 'dxa');
  const othersMaximumPt = sum(others, maximums);
  if (restPt >= othersMaximumPt) {
    // Room beyond the maxima goes to the columns without a preferred
    // width, or to every column when all have one, by maximum.
    const growing = autos.length > 0 ? autos : fixed;
    const growingMaximumPt = sum(growing, maximums);
    const roomPt = restPt - othersMaximumPt;
    for (const column of others) widths[column] = maximums[column]!;
    for (const column of growing) {
      widths[column] = widths[column]! + (growingMaximumPt > EPSILON_PT
        ? roomPt * maximums[column]! / growingMaximumPt
        : roomPt / growing.length);
    }
    return cleanWidths(widths);
  }
  // Short of the maxima the columns without a preferred width give way
  // first; the preferred ones follow once those hold only their content.
  const autoTargetPt = restPt - sum(fixed, maximums);
  if (autoTargetPt >= sum(autos, minimums)) {
    for (const column of fixed) widths[column] = maximums[column]!;
    interpolateToward(widths, autos, minimums, maximums, autoTargetPt);
  } else {
    for (const column of autos) widths[column] = minimums[column]!;
    interpolateToward(widths, fixed, minimums, maximums, restPt - sum(autos, minimums));
  }
  return cleanWidths(widths);
}

/** WORD_TABLE_CELL_SPACING_GEOMETRY, AutoFit tables with a preferred table
 * or cell width. The gaps are not part of what AutoFit distributes: the cell
 * boxes are the widths the table resolves to in the width that is left for
 * them. Without a preferred table width that is whatever they resolve to,
 * the gaps widening the table, unless its border box would pass the width
 * ceiling; then, and with a preferred table width, the boxes are resolved in
 * that width less the gaps. Returns null for a content-sized table (its own
 * class below) and when the gaps leave no width. */
function spacedAutoFitPreferredBoxesPt(
  input: TableColumnLayoutInput,
  columnCount: number,
  spacingPt: number,
): readonly number[] | null {
  const preferred = input.tablePreferredWidthPt !== null || input.rows.some((row) =>
    row.before !== null || row.after !== null || row.cells.some((cell) => cell.preferredWidth !== null));
  if (!preferred) return null;
  const cellInput = { ...input, separatedCellSpacingPt: undefined, separatedBorderPt: undefined,
    separatedHostInsetPt: undefined };
  const gapBudgetPt = (columnCount + 1) * 2 * spacingPt;
  // Every box holds at least its own two rules; less is outside the rule.
  const rulesPt = 2 * finiteNonNegative(input.separatedBorderPt);
  const holdsRules = (boxes: readonly number[]): readonly number[] | null =>
    (boxes.every((width) => width > rulesPt + EPSILON_PT) ? boxes : null);
  // The table's border box, half a rule past the grid on either side, is
  // held to the ceiling.
  const ceilingPt = input.availableWidthPt === null
    ? null : finiteNonNegative(input.availableWidthPt) - finiteNonNegative(input.separatedBorderPt)
      - finiteNonNegative(input.separatedHostInsetPt);
  if (input.tablePreferredWidthPt === null) {
    const resolved = solveTableColumnWidths(cellInput);
    const totalPt = resolved.reduce((sum, width) => sum + width, 0);
    if (ceilingPt === null || totalPt + gapBudgetPt <= ceilingPt + EPSILON_PT) return holdsRules(resolved);
  }
  const targetPt = Math.min(input.tablePreferredWidthPt ?? Number.POSITIVE_INFINITY,
    ceilingPt ?? Number.POSITIVE_INFINITY) - gapBudgetPt;
  if (!Number.isFinite(targetPt) || targetPt <= EPSILON_PT) return null;
  return holdsRules(solveTableColumnWidths({
    ...cellInput,
    // A held automatic table stays automatic in the band the gaps leave.
    tablePreferredWidthPt: input.tablePreferredWidthPt === null ? null : targetPt,
    availableWidthPt: targetPt,
    ...(input.contentBandPt === undefined
      ? {} : { contentBandPt: Math.max(0, input.contentBandPt - gapBudgetPt) }),
  }));
}

/** WORD_TABLE_CELL_SPACING_GEOMETRY establishes only nonbinding content fits.
 * Use this same admission test before selecting the geometry and when solving
 * it. A binding table must retain its original constraints, ceiling and boxes,
 * rather than solving reduced constraints and adding a gap budget afterwards. */
export function spacedAutoFitContentWidthsPt(input: TableColumnLayoutInput): readonly number[] | null {
  const columnCount = requiredColumnCount(input);
  const spacingPt = input.separatedCellSpacingPt ?? 0;
  if (input.layout !== 'autofit' || spacingPt <= 0 || columnCount === 0) return null;
  const preferredBoxes = spacedAutoFitPreferredBoxesPt(input, columnCount, spacingPt);
  if (preferredBoxes) return preferredBoxes;
  if (input.growUnpreferredColumns !== 'nonbinding') return null;
  const allUnpreferred = input.rows.every((row) => row.before === null && row.after === null
    && row.cells.length === columnCount && row.cells.every((cell, index) =>
      cell.columnSpan === 1 && cell.columnStart === index && cell.preferredWidth === null));
  if (!allUnpreferred) return null;
  const { maximums } = singleColumnBounds(input.rows, columnCount, 0);
  const maximumPt = maximums.reduce((sum, width) => sum + width, 0);
  const gapBudgetPt = (columnCount + 1) * 2 * spacingPt;
  return maximumPt + gapBudgetPt <= (input.availableWidthPt ?? 0)
    && maximumPt + gapBudgetPt < (input.contentBandPt ?? 0) ? maximums : null;
}

/**
 * ECMA-376 §17.18.87 fixed/autofit guidance expressed as a deterministic,
 * parser-independent constraint solver. `tblGrid` seeds widths; it never
 * suppresses authored row/cell preferences.
 */
function solveTableColumnWidths(input: TableColumnLayoutInput): readonly number[] {
  const columnCount = requiredColumnCount(input);
  if (columnCount === 0) return Object.freeze([]);
  const spacingPt = input.separatedCellSpacingPt ?? 0;
  if (spacingPt > 0) {
    // WORD_TABLE_CELL_SPACING_GEOMETRY: solve cell boxes without gaps. Fixed
    // tracks carve the gap budget proportionally; AutoFit constraints already
    // contain cell borders and margins, and are admitted only when nonbinding.
    const gapBudgetPt = (columnCount + 1) * 2 * spacingPt;
    const cellInput = { ...input, separatedCellSpacingPt: undefined };
    let boxes: readonly number[];
    if (input.layout === 'fixed') {
      const resolved = solveTableColumnWidths(cellInput);
      const totalPt = resolved.reduce((sum, width) => sum + width, 0);
      // An impossible gap budget is not measured. Preserve the prior solve.
      if (totalPt <= gapBudgetPt) return resolved;
      boxes = resolved.map((width) => width * (totalPt - gapBudgetPt) / totalPt);
    } else {
      const contentWidths = spacedAutoFitContentWidthsPt(input);
      // Production eligibility rejects binding cases before changing any
      // constraints or acquisition geometry. Do not allocate unmeasured gaps
      // if a direct solver caller supplies an inapplicable spacing request.
      if (!contentWidths) return solveTableColumnWidths(cellInput);
      boxes = contentWidths;
    }
    // Retained grid tracks allocate half each shared gap and the entire outer
    // gap. Subtracting the same insets in acquisition/materialization leaves
    // the cell boxes; summing a span retains its interior 2s gaps.
    return Object.freeze(boxes.map((width, column) => {
      const insets = tableCellHorizontalSpacingInsets(spacingPt, column, 1, columnCount, true);
      return width + insets.startPt + insets.endPt;
    }));
  }

  // AutoFit takes the remainder grid only as measured: a grid without any
  // width. Any other AutoFit grid is scaled, as before.
  const unsizedGrid = !input.gridWidthsPt.some((width) => finiteNonNegative(width) > EPSILON_PT);
  const outcome = { remainderApplied: false };
  const widths = fixedWidths(input, columnCount, input.layout === 'fixed' || unsizedGrid, outcome);
  if (input.layout === 'fixed') {
    if (input.availableWidthPt === null) {
      return Object.freeze(widths);
    }
    const totalPt = widths.reduce((sum, width) => sum + width, 0);
    const maximumPt = finiteNonNegative(input.availableWidthPt);
    if (totalPt <= maximumPt + EPSILON_PT || totalPt <= EPSILON_PT) {
      return Object.freeze(widths);
    }
    // The caller supplies the physical width ceiling for this table occurrence.
    // §17.18.87 itself reduces fixed tracks to the preferred table width; the
    // containing page/story projection owns any additional physical ceiling.
    const scale = maximumPt / totalPt;
    return Object.freeze(cleanWidths(widths.map((width) => width * scale)));
  }

  const contentResolved = contentResolutionWidthsPt(input, columnCount);
  if (contentResolved) return Object.freeze(contentResolved);
  if (!outcome.remainderApplied) return Object.freeze(autoFitFromGrid(input, columnCount, widths));
  // The remainder grid is only a starting grid here. It must not cost any
  // cell its content minimum, or a noWrap cell its dxa width (§17.4.29),
  // where the scaled grid kept it; then the scaled grid's result stands.
  const scaled = fixedWidths(input, columnCount, false);
  // A track the remainder grid starts below a content minimum the scaled
  // grid starts above settles it without a second AutoFit.
  const startsShort = input.rows.some((row) => row.cells.some((cell) => (
    cell.columnSpan <= 1
    && (widths[cell.columnStart] ?? 0) < finiteNonNegative(cell.minContentWidthPt) - EPSILON_PT
    && (scaled[cell.columnStart] ?? 0) >= finiteNonNegative(cell.minContentWidthPt) - EPSILON_PT
  )));
  const previous = autoFitFromGrid(input, columnCount, scaled);
  if (startsShort) return Object.freeze(previous);
  const fitted = autoFitFromGrid(input, columnCount, widths);
  const loses = input.rows.some((row) => row.cells.some((cell) => {
    const before = spanSum(previous, cell.columnStart, cell.columnSpan);
    const after = spanSum(fitted, cell.columnStart, cell.columnSpan);
    const minimumPt = finiteNonNegative(cell.minContentWidthPt);
    const protectedPt = cell.noWrap === true && cell.preferredWidth?.kind === 'dxa'
      ? finiteNonNegative(cell.preferredWidth.value) : 0;
    return (after < minimumPt - EPSILON_PT && before >= minimumPt - EPSILON_PT)
      || (after < protectedPt - EPSILON_PT && before >= protectedPt - EPSILON_PT);
  }));
  return Object.freeze(loses ? previous : fitted);
}

/** AutoFit from a starting grid: content bounds, then the available width. */
function autoFitFromGrid(input: TableColumnLayoutInput, columnCount: number, widths: number[]): number[] {
  const percentageBasePt = widths.reduce((sum, width) => sum + width, 0);
  const { minimums, maximums } = singleColumnBounds(
    input.rows,
    columnCount,
    percentageBasePt,
  );
  const cells = input.rows.flatMap((row) => row.cells);
  // Single-column min/max bounds are established before spanning constraints.
  cells.sort((left, right) => left.columnSpan - right.columnSpan);
  const transferFloors = noWrapPreferredFloors(widths, minimums, cells);
  for (const cell of cells) {
    enforceContentConstraint(widths, minimums, transferFloors, maximums, cell);
  }
  const totalMaximumPt = maximums.reduce((sum, width) => sum + width, 0);
  const nonbinding = totalMaximumPt <= finiteNonNegative(input.availableWidthPt) + EPSILON_PT
    && input.contentBandPt !== undefined && totalMaximumPt < finiteNonNegative(input.contentBandPt) - EPSILON_PT;
  if ((input.growUnpreferredColumns === true || (input.growUnpreferredColumns === 'nonbinding' && nonbinding))
    && input.tablePreferredWidthPt === null) {
    growUnpreferredColumns(widths, minimums, maximums, cells, input.rows, finiteNonNegative(input.availableWidthPt));
  }
  return fitToAvailableWidth(
    widths,
    minimums,
    cells,
    finiteNonNegative(input.availableWidthPt),
    finiteNonNegative(input.outerMarginAllowancePt),
  );
}

export interface ResolvedTableColumnLayout {
  readonly widthsPt: readonly number[];
  readonly widthKeys: readonly (ExactLengthKey | null)[];
}

/** Preserve an unchanged authored track's identity state exactly. A hand-built
 * numeric track has no authored key array and therefore receives its numeric
 * definition; a solver-changed track likewise receives its final numeric
 * definition. Authored `null` is different: it means the exact identity is
 * unavailable and must remain unknown while its geometry is unchanged. */
export function resolveTableColumnLayout(input: TableColumnLayoutInput): ResolvedTableColumnLayout {
  const widthsPt = solveTableColumnWidths(input);
  const widthKeys = widthsPt.map((width, column) => {
    const changed = width !== input.gridWidthsPt[column];
    if (!changed && input.gridWidthKeys?.[column] === null) return null;
    if (!changed && input.gridWidthKeys?.[column] !== undefined) {
      return input.gridWidthKeys[column]!;
    }
    return exactLengthKeyFromNumber(width) ?? '0/1';
  });
  return Object.freeze({
    widthsPt: Object.freeze([...widthsPt]),
    widthKeys: Object.freeze(widthKeys),
  });
}

export function resolveTableColumnWidths(input: TableColumnLayoutInput): readonly number[] {
  return resolveTableColumnLayout(input).widthsPt;
}
