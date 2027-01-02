/** Viewport-independent indexes of a worksheet, built once and reused by every paint. */
import { inheritCellFontLanguage } from '../internal/cell-font-language.js';
import type { SparklineModel } from '@silurus/ooxml-core';
import { buildStructuredStyleMap, type StructuredCellFormat } from '../pivot-style.js';
import { buildMergeCoverageIndex } from '../merge-coverage-index.js';
import type { Worksheet, Styles, Cell, Dxf } from '../types.js';
import { type CfContext, compileCf, formulaCellsChanged } from '../conditional-format.js';
import { parseA1 } from '../a1.js';
import {
  addCoordinateIndexEntry, assertCoordinateRangeArea, buildCellCoordinateIndex,
  setCoordinateIndexValue, type CoordinateIndexIdentity,
} from '../renderer-coordinate-index.js';
import { getWorksheetPolicy, inheritWorksheetPolicy } from '../worksheet-policy-context.js';

/** Parse an A1-style cell reference to 1-based row/col. Aliased to the shared
 *  {@link parseA1} so the renderer, data-validation and the comment popup all
 *  agree on ref parsing (the shared form also tolerates `$`-absolute markers). */
const parseA1Ref = parseA1;

/** Flatten the worksheet's parsed `sparklineGroups` into a per-cell render
 *  model. Each Sparkline inherits its group's formatting; min/max are
 *  computed from the values when the group's `*AxisType` is `individual`,
 *  shared across the group when `group`, or taken from `manualMin/Max` when
 *  `custom`. The renderer can then look up `row:col` and call core's
 *  `renderSparkline` without further work. */
function buildSparklineMap(worksheet: Worksheet): Map<string, SparklineModel> {
  const map = new Map<string, SparklineModel>();
  const identity = coordinateIndexIdentity(
    worksheet,
    'worksheet-sparkline-index',
    'index-sparkline-coordinates',
  );
  for (const g of worksheet.sparklineGroups ?? []) {
    // Group-wide min/max if needed.
    let groupMin = Infinity, groupMax = -Infinity;
    if (g.minAxisType === 'group' || g.maxAxisType === 'group') {
      for (const sl of g.sparklines) {
        for (const v of sl.values) {
          if (typeof v === 'number') {
            if (v < groupMin) groupMin = v;
            if (v > groupMax) groupMax = v;
          }
        }
      }
      if (!isFinite(groupMin) || !isFinite(groupMax)) {
        groupMin = 0; groupMax = 1;
      }
    }
    for (const sl of g.sparklines) {
      const numeric = sl.values.filter((v): v is number => typeof v === 'number');
      const indMin = numeric.length ? Math.min(...numeric) : 0;
      const indMax = numeric.length ? Math.max(...numeric) : 1;
      const min = g.minAxisType === 'custom' && typeof g.manualMin === 'number'
        ? g.manualMin
        : g.minAxisType === 'group' ? groupMin : indMin;
      const max = g.maxAxisType === 'custom' && typeof g.manualMax === 'number'
        ? g.manualMax
        : g.maxAxisType === 'group' ? groupMax : indMax;
      setCoordinateIndexValue(map, `${sl.row}:${sl.col}`, {
        kind: g.kind,
        values: sl.values,
        min,
        max,
        displayEmptyCellsAs: (g.displayEmptyCellsAs === 'zero' || g.displayEmptyCellsAs === 'span')
          ? g.displayEmptyCellsAs
          : 'gap',
        displayXAxis: g.displayXAxis,
        lineWeight: g.lineWeight,
        markers: g.markers,
        high: g.high,
        low: g.low,
        first: g.first,
        last: g.last,
        negative: g.negative,
        colorSeries: g.colorSeries,
        colorNegative: g.colorNegative,
        colorAxis: g.colorAxis,
        colorMarkers: g.colorMarkers,
        colorFirst: g.colorFirst,
        colorLast: g.colorLast,
        colorHigh: g.colorHigh,
        colorLow: g.colorLow,
      }, identity);
    }
  }
  return map;
}

// ────────────────────────────────────────────────────────────────
// Main render function
// ────────────────────────────────────────────────────────────────
/** Viewport-independent lookups derived purely from a Worksheet. The workbook
 *  caches one Worksheet object per sheet, so this WeakMap hits on every scroll
 *  frame and only misses on a sheet switch / re-parse — avoiding a full-sheet
 *  cell-Map rebuild and a conditional-formatting recompile per frame. */
interface SheetRenderCache {
  rowCount: number;
  /** Workbook dxfs the structured style map resolved legacy table fields
   *  against (undefined when built without styles). */
  styleDxfs: readonly Dxf[] | undefined;
  /** Bound per-index entry limit these indexes were built under. */
  coordinateIndexLimit: number;
  cellMap: Map<string, Cell>;
  nonEmptyColsByRow: Map<number, readonly number[]>;
  cfContext: CfContext;
  mergeAnchorSet: Set<string>;
  mergeSkipSet: Set<string>;
  autoFilterCells: Set<string>;
  hyperlinkMap: Map<string, string>;
  commentCells: Set<string>;
  structuredStyleMap: Map<string, StructuredCellFormat>;
  sparklineMap: Map<string, SparklineModel>;
}
const sheetRenderCache = new WeakMap<Worksheet, SheetRenderCache>();
/** Worksheets whose current entry was shared from a source by
 * {@link inheritSheetRenderCache} rather than built from their own fields. */
const inheritedRenderCache = new WeakSet<Worksheet>();

/** @internal A provisional row graph grows between renders; its coordinate
 * indexes must be rebuilt after every accepted chunk. */
export function invalidateSheetRenderCache(worksheet: Worksheet): void {
  sheetRenderCache.delete(worksheet);
  inheritedRenderCache.delete(worksheet);
}

export function coordinateIndexIdentity(
  worksheet: Worksheet,
  resource: string,
  operation: string,
): CoordinateIndexIdentity {
  return {
    resource,
    operation,
    limit: getWorksheetPolicy(worksheet).maxCoordinateIndexEntries,
  };
}

export function getSheetRenderCache(worksheet: Worksheet, styles?: Styles): SheetRenderCache {
  const coordinateIndexLimit = getWorksheetPolicy(worksheet).maxCoordinateIndexEntries;
  const cached = sheetRenderCache.get(worksheet);
  if (
    cached &&
    cached.rowCount === worksheet.rows.length &&
    cached.coordinateIndexLimit === coordinateIndexLimit &&
    !formulaCellsChanged(cached.cfContext) &&
    (styles === undefined || cached.styleDxfs === styles.dxfs)
  ) {
    return cached;
  }
  if (cached) sheetRenderCache.delete(worksheet);
  inheritedRenderCache.delete(worksheet);

  const cellIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-cell-index',
    'index-worksheet-cells',
  );
  const cellMap = buildCellCoordinateIndex(worksheet.rows, cellIdentity);
  const nonEmptyColsByRow = new Map<number, readonly number[]>();
  for (const row of worksheet.rows) {
    const cols = row.cells
      .filter((cell) => cell.value.type !== 'empty')
      .map((cell) => cell.col)
      .sort((a, b) => a - b);
    if (cols.length > 0) nonEmptyColsByRow.set(row.index, cols);
  }

  // Merge skip-set is pure topology (no scaled sizes) so it is cacheable; the
  // anchor map's pixel sizes depend on cellScale and stay per-frame.
  const mergeAnchorIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-merge-anchor-index',
    'index-merge-anchor-coordinates',
  );
  const mergeIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-merge-skip-index',
    'expand-merged-cell-coordinates',
  );
  const { anchors: mergeAnchorSet, continuations: mergeSkipSet } = buildMergeCoverageIndex(
    worksheet.mergeCells ?? [],
    mergeAnchorIdentity,
    mergeIdentity,
  );

  const autoFilterCells = new Set<string>();
  if (worksheet.autoFilter) {
    const af = worksheet.autoFilter;
    const filterIdentity = coordinateIndexIdentity(
      worksheet,
      'worksheet-auto-filter-index',
      'expand-auto-filter-coordinates',
    );
    assertCoordinateRangeArea(
      { top: af.top, bottom: af.top, left: af.left, right: af.right },
      filterIdentity,
    );
    for (let c = af.left; c <= af.right; c++) {
      addCoordinateIndexEntry(autoFilterCells, `${af.top}:${c}`, filterIdentity);
    }
  }

  const hyperlinkMap = new Map<string, string>();
  const hyperlinkIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-hyperlink-index',
    'index-hyperlink-coordinates',
  );
  for (const hl of worksheet.hyperlinks ?? []) {
    if (hl.url) setCoordinateIndexValue(hyperlinkMap, `${hl.row}:${hl.col}`, hl.url, hyperlinkIdentity);
  }

  const commentCells = new Set<string>();
  const commentIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-comment-index',
    'index-comment-coordinates',
  );
  for (const ref of worksheet.commentRefs ?? []) {
    const parsed = parseA1Ref(ref);
    if (parsed) addCoordinateIndexEntry(commentCells, `${parsed.row}:${parsed.col}`, commentIdentity);
  }

  const entry: SheetRenderCache = {
    rowCount: worksheet.rows.length,
    coordinateIndexLimit,
    cellMap,
    nonEmptyColsByRow,
    cfContext: compileCf(worksheet, cellMap, styles?.dxfs),
    mergeAnchorSet,
    mergeSkipSet,
    autoFilterCells,
    hyperlinkMap,
    commentCells,
    structuredStyleMap: buildStructuredStyleMap(worksheet, styles?.dxfs),
    styleDxfs: styles?.dxfs,
    sparklineMap: buildSparklineMap(worksheet),
  };
  sheetRenderCache.set(worksheet, entry);
  return entry;
}

/** Worksheet fields a render-local size projection replaces
 * (createSizeOverriddenWorksheet, worksheetWithAutoRowHeights). None of them is
 * an input of {@link getSheetRenderCache}. */
const PROJECTION_SIZE_FIELDS: ReadonlySet<string> = new Set(['rowHeights', 'colWidths', 'colCollapsed']);

/** Whether `projection` holds exactly the source's render-index inputs: every
 * own field other than the size maps is the same value. A viewer-owned view
 * (copied rows, filtered comments) is not such a projection. */
function sharesRenderIndexInputs(source: Worksheet, projection: Worksheet): boolean {
  const a = source as unknown as Record<string, unknown>;
  const b = projection as unknown as Record<string, unknown>;
  for (const key of Object.keys(a)) {
    if (!PROJECTION_SIZE_FIELDS.has(key) && a[key] !== b[key]) return false;
  }
  for (const key of Object.keys(b)) {
    if (!PROJECTION_SIZE_FIELDS.has(key) && !Object.hasOwn(a, key)) return false;
  }
  return true;
}

/** Reuse viewport-independent indexes for a render-local worksheet projection.
 * Only a projection that differs from `source` in its size maps alone shares
 * the source index; any other worksheet keeps (or builds once) its own, which
 * then persists across frames like any other worksheet's.
 *
 * `styles` must be the workbook styles the projection is painted with: the
 * source entry is validated (and, when absent, built) against their `dxfs`,
 * exactly as {@link renderViewport} validates it. Without them the inherited
 * entry would carry no dxfs, fail that check and be rebuilt (a full-sheet
 * cell index) on every frame that re-inherits it. */
export function inheritSheetRenderCache(source: Worksheet, projection: Worksheet, styles: Styles): void {
  inheritCellFontLanguage(source, projection);
  inheritWorksheetPolicy(source, projection);
  if (sharesRenderIndexInputs(source, projection)) {
    sheetRenderCache.set(projection, getSheetRenderCache(source, styles));
    inheritedRenderCache.add(projection);
  } else if (inheritedRenderCache.delete(projection)) {
    sheetRenderCache.delete(projection);
  }
}
