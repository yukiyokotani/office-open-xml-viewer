// Float-wrap geometry for DOCX anchors (ECMA-376 §20.4.2.x).
//
// Pure layout math: given the floats active on a page (as FloatRect exclusion
// records) it answers "where may this line sit?". Object-to-object displacement
// policy lives in floats.ts. No canvas/drawing or document-model deps, so the
// geometry can be unit-reasoned and shared by the renderer and the paginator.
//
// Word gap order is measured by the issue #1670 controls; callers supply
// the next atom width, while this module owns geometry and numeric safety.

import {
  assertValidPolygonCompileInput,
  compilePolygonWrap,
  contourReadCount,
  polygonBandExactIntervalFunctions,
  polygonLineTopEventYPts,
  projectPolygonExactLineIntervals,
  type CompiledPolygonWrap,
} from './polygon-wrap.js';
import {
  compareExactRational,
  decodeBinary64,
  exactRationalToNumberDown,
  exactRationalToNumber,
  exactRationalToNumberUp,
  type ExactRational,
} from './exact-geometry.js';
import {
  axisAlignedRectsOverlap,
} from './axis-aligned-overlap.js';
import { FLOAT_OVERLAP_EPS } from './floats.js';

function unreducedExactFromNumber(value: number): ExactRational {
  const decoded = decodeBinary64(value);
  return decoded.exponent >= 0
    ? {
        numerator: decoded.coefficient << BigInt(decoded.exponent),
        denominator: 1n,
      }
    : {
        numerator: decoded.coefficient,
        denominator: 1n << BigInt(-decoded.exponent),
      };
}

function addUnreducedExact(left: ExactRational, right: ExactRational): ExactRational {
  return {
    numerator: left.numerator * right.denominator
      + right.numerator * left.denominator,
    denominator: left.denominator * right.denominator,
  };
}

function subtractUnreducedExact(left: ExactRational, right: ExactRational): ExactRational {
  return {
    numerator: left.numerator * right.denominator
      - right.numerator * left.denominator,
    denominator: left.denominator * right.denominator,
  };
}

function multiplyUnreducedExact(left: ExactRational, right: ExactRational): ExactRational {
  return {
    numerator: left.numerator * right.numerator,
    denominator: left.denominator * right.denominator,
  };
}

function divideUnreducedExact(left: ExactRational, right: ExactRational): ExactRational {
  const negative = right.numerator < 0n;
  return {
    numerator: (negative ? -left.numerator : left.numerator) * right.denominator,
    denominator: left.denominator * (negative ? -right.numerator : right.numerator),
  };
}

function exactBinary64Midpoint(left: number, right: number): number {
  const exactLeft = unreducedExactFromNumber(left);
  const exactRight = unreducedExactFromNumber(right);
  return exactRationalToNumber({
    numerator: exactLeft.numerator * exactRight.denominator
      + exactRight.numerator * exactLeft.denominator,
    denominator: 2n * exactLeft.denominator * exactRight.denominator,
  });
}

/**
 * Floating object that affects text wrap on the current page. `FloatRect` is a
 * historical name: tight/through records carry their authoritative polygon;
 * xLeft/xRight/yTop/yBottom are its padded acquisition bounds, not a replacement
 * rectangle for polygon line queries.
 */
interface FloatRectCore {
  /** Transitional registry kind projected into the typed displacement policy
   * in floats.ts. `shape` = DrawingML wp:anchor; `table` = floating table;
   * `frame` = <w:framePr> text frame. */
  mode: 'square' | 'topAndBottom';
  /** Exact retained wrap semantics; `mode` remains the coarse legacy routing key. */
  authoredWrap?: 'square' | 'tight' | 'through' | 'topAndBottom';
  anchorOccurrenceId?: string;
  acquisitionOccurrenceId?: string;
  wrapPolygon?: readonly Readonly<{ xPt: number; yPt: number }>[];
  /** WORD_MODE14_TIGHT_ANCHOR_TOP_TOUCH: a line starting at or below this Y
   * whose bottom lies exactly on this tight polygon's top also wraps around
   * the top edge. */
  topEdgeInclusiveFromYPt?: number;
  /** WORD_MODE14_TIGHT_ANCHOR_LINE_REWRAP: the line starting exactly at this
   * top ignores this float. */
  exemptLineTopPt?: number;
  /** A square rectangle that a line band also meets when it ends exactly at
   * yTop, that is on the half-open interval [yTop, yBottom)
   * (WrapExclusion.bandStartInclusive). */
  bandStartInclusive?: true;
  /** A free gap of a line band that this rectangle bounds on either side
   * holds text only when it is at least this wide
   * (WrapExclusion.leastBoundedGapPt). */
  leastBoundedGapPt?: number;
  /** A drop cap in the text (WrapExclusion.dropCap). */
  dropCap?: true;
  /** Hex key of the image bitmap (used to defer drawing until final Y is known). */
  imageKey: string;
  /** Absolute X of the object box in the consuming wrap context's linear unit
   * (canonical acquisition uses points; the legacy line-layout bridge may use
   * scaled units). */
  imageX: number;
  imageY: number;
  imageW: number;
  imageH: number;
  /** Padded exclusion rectangle for text wrap. */
  xLeft: number;
  xRight: number;
  yTop: number;
  yBottom: number;
  /** ST_WrapText: "bothSides" | "left" | "right" | "largest". */
  side: string;
  /** dist* padding in the same unit as the box — needed when displacing a float
   * to keep its exclusion padding when re-seating next to a blocking float
   * (ECMA-376 §20.4.2.x). */
  distLeft: number;
  distRight: number;
  distTop: number;
  distBottom: number;
  /** Identifier of the anchoring paragraph. Used only by the named
   *  compatibility rule under allowOverlap=true: floats with the SAME paraId
   *  never displace each other, while different-paragraph floats do. ECMA-376
   *  does not define this scoping; see compatibility.ts and floats.ts. */
  paraId: number;
}

export type FloatRect =
  | (FloatRectCore & {
      kind: 'table';
      /** Required §17.4.56 fact retained for tables placed later. */
      tableOverlap: 'never' | 'overlap';
    })
  | (FloatRectCore & {
      kind: 'shape';
    })
  | (FloatRectCore & {
      kind: 'frame';
    });

export type WrapSide = 'bothSides' | 'left' | 'right' | 'largest';

export function normalizeWrapSide(side: string | null | undefined): WrapSide {
  switch (side) {
    case 'left':
    case 'right':
    case 'largest':
    case 'bothSides': return side;
    default: return 'bothSides';
  }
}

/** A horizontal interval [l, r] in the consuming wrap context's linear unit. */
export interface Gap {
  l: number;
  r: number;
}

/** Minimum width, in the active wrap context's unit, that a polygon free gap
 * must have to hold a line start. It also floors a zero-width direct probe so
 *  a `requiredWidth === 0` call still rejects sub-pixel slivers between
 *  full-width floats. Square queries additionally apply the independently
 *  supplied compatibility width; tight/through deliberately do not. */
export const MIN_LINE_GAP = 1;

export function isWrapFloat(mode?: string | null): boolean {
  return mode === 'square' || mode === 'topAndBottom' || mode === 'tight' || mode === 'through';
}

/**
 * Does float `f`'s horizontal extent overlap the paragraph/column text band
 * [paraXLeft, paraXRight]? Touching edges (within FLOAT_OVERLAP_EPS) do not count.
 *
 * ECMA-376 §20.4.2.17 (wrapSquare) and §20.4.2.20 (wrapTopAndBottom) both exclude
 * text only where the object is horizontally placed ("text shall wrap around …
 * THIS OBJECT"). Floats are registered in ABSOLUTE page coordinates and the page
 * float set is shared across a section's newspaper columns (§17.6.4), so a float
 * anchored in one column must be filtered out for a line laid out in another
 * column that it does not horizontally overlap. Both wrap modes route through
 * this one predicate so they share identical column-scoping semantics.
 */
export function floatOverlapsColumnX(
  f: FloatRect,
  paraXLeft: number,
  paraXRight: number,
): boolean {
  return f.xRight > paraXLeft + FLOAT_OVERLAP_EPS && f.xLeft < paraXRight - FLOAT_OVERLAP_EPS;
}

/** Two exclusion rects intersect (strict overlap, touching edges allowed). */
export function rectsOverlap(
  aL: number, aR: number, aT: number, aB: number,
  bL: number, bR: number, bT: number, bB: number,
): boolean {
  return axisAlignedRectsOverlap(
    { left: aL, right: aR, top: aT, bottom: aB },
    { left: bL, right: bR, top: bT, bottom: bB },
    FLOAT_OVERLAP_EPS,
  );
}

interface PreparedFloatRect {
  readonly rect: Readonly<FloatRect>;
  readonly polygon: CompiledPolygonWrap | null;
  readonly wrapMaximumLeftPt: number;
  readonly wrapMaximumRightPt: number;
}

export interface PreparedFloatWrap {
  readonly floats: readonly PreparedFloatRect[];
}

export interface FloatWrapPreparationDiagnostics {
  polygonCompileCount: number;
  polygonCacheHitCount: number;
  polygonSnapshotPointCount: number;
}

const sweepEventCache = new WeakMap<PreparedFloatWrap, Map<number, SweepSchedule>>();

/** Whether any rectangle bounds its gaps with a least width
 * (FloatRect.leastBoundedGapPt): only then do objects outside the
 * paragraph's band take part in a line window. Read once per preparation. */
const leastGapPreparations = new WeakMap<PreparedFloatWrap, boolean>();
/** Whether a square rectangle bounds its gaps with a least width: only then
 * does a slab take the column-wide least-gap roots
 * (appendPhysicalLeastGapRoots). Read once per preparation. */
const squareLeastGapPreparations = new WeakMap<PreparedFloatWrap, boolean>();
function hasSquareLeastBoundedGap(prepared: PreparedFloatWrap): boolean {
  let known = squareLeastGapPreparations.get(prepared);
  if (known === undefined) {
    known = prepared.floats.some(({ rect }) => rect.mode === 'square' && (rect.leastBoundedGapPt ?? 0) > 0);
    squareLeastGapPreparations.set(prepared, known);
  }
  return known;
}
function hasLeastBoundedGap(prepared: PreparedFloatWrap): boolean {
  let known = leastGapPreparations.get(prepared);
  if (known === undefined) {
    known = prepared.floats.some(({ rect }) => (rect.leastBoundedGapPt ?? 0) > 0);
    leastGapPreparations.set(prepared, known);
  }
  return known;
}

interface CompiledPolygonMemo {
  readonly kind: 'tight' | 'through';
  readonly xLeftPt: number;
  readonly xRightPt: number;
  readonly yTopPt: number;
  readonly yBottomPt: number;
  readonly compiled: CompiledPolygonWrap;
}

/**
 * Realm-local derived geometry keyed by the authoritative retained point-array
 * identity. A small variant bound avoids alternating kind/bounds thrash while
 * keeping memory bounded by live immutable polygons; translated/scaled clones
 * intentionally compile under their own identities.
 */
const MAX_COMPILED_POLYGON_VARIANTS = 4;
const compiledPolygonMemo = new WeakMap<
  readonly Readonly<{ xPt: number; yPt: number }>[],
  readonly CompiledPolygonMemo[]
>();

function polygonIsDeepFrozen(
  points: readonly Readonly<{ xPt: number; yPt: number }>[],
): boolean {
  return Object.isFrozen(points) && points.every((point) => Object.isFrozen(point));
}

function memoMatches(
  memo: CompiledPolygonMemo,
  kind: 'tight' | 'through',
  xLeftPt: number,
  xRightPt: number,
  yTopPt: number,
  yBottomPt: number,
): boolean {
  return memo.kind === kind
    && Object.is(memo.xLeftPt, xLeftPt)
    && Object.is(memo.xRightPt, xRightPt)
    && Object.is(memo.yTopPt, yTopPt)
    && Object.is(memo.yBottomPt, yBottomPt);
}

function compiledPolygonFor(
  rect: Readonly<FloatRect>,
  sourcePoints: readonly Readonly<{ xPt: number; yPt: number }>[],
  diagnostics?: FloatWrapPreparationDiagnostics,
): CompiledPolygonWrap {
  const kind = rect.authoredWrap;
  if (kind !== 'tight' && kind !== 'through') {
    throw new Error('Polygon compilation requires tight or through wrap');
  }
  const compileInput = {
    kind,
    imageKey: rect.imageKey,
    points: rect.wrapPolygon,
    xLeftPt: rect.xLeft,
    xRightPt: rect.xRight,
    yTopPt: rect.yTop,
    yBottomPt: rect.yBottom,
  };
  // Validate the current FloatRect before lookup so a prior valid entry cannot
  // mask malformed geometry or replace its current imageKey in the error.
  assertValidPolygonCompileInput(compileInput);
  const cacheable = polygonIsDeepFrozen(sourcePoints);
  if (cacheable) {
    const memo = compiledPolygonMemo.get(sourcePoints)?.find((candidate) => memoMatches(
      candidate,
      kind,
      rect.xLeft,
      rect.xRight,
      rect.yTop,
      rect.yBottom,
    ));
    if (memo) {
      if (diagnostics) diagnostics.polygonCacheHitCount += 1;
      return memo.compiled;
    }
  }
  if (diagnostics) diagnostics.polygonCompileCount += 1;
  const compiled = compilePolygonWrap(compileInput);
  if (cacheable) {
    const memo = Object.freeze({
      kind,
      xLeftPt: rect.xLeft,
      xRightPt: rect.xRight,
      yTopPt: rect.yTop,
      yBottomPt: rect.yBottom,
      compiled,
    });
    compiledPolygonMemo.set(sourcePoints, Object.freeze([
      memo,
      ...(compiledPolygonMemo.get(sourcePoints) ?? [])
        .slice(0, MAX_COMPILED_POLYGON_VARIANTS - 1),
    ]));
  }
  return compiled;
}

interface ExactAttributedGap {
  readonly l: ExactRational;
  readonly r: ExactRational;
  readonly leftSquareBoundary: boolean;
  readonly rightSquareBoundary: boolean;
  /** FloatRect.leastBoundedGapPt of the object at each edge (0: none). */
  readonly leftLeastGapPt: number;
  readonly rightLeastGapPt: number;
}

/** Snapshot and compile geometry once at the line-wrap oracle boundary. */
export function prepareFloatWrap(
  floats: readonly FloatRect[],
  diagnostics?: FloatWrapPreparationDiagnostics,
): PreparedFloatWrap {
  const prepared = floats.map((float): PreparedFloatRect => {
    const sourcePoints = float.wrapPolygon;
    if (diagnostics && sourcePoints) {
      diagnostics.polygonSnapshotPointCount += sourcePoints.length;
    }
    const rect = Object.freeze({
      ...float,
      ...(sourcePoints
        ? { wrapPolygon: Object.freeze(sourcePoints.map((point) => Object.freeze({ ...point }))) }
        : {}),
    });
    const polygon = rect.authoredWrap === 'tight' || rect.authoredWrap === 'through'
      ? compiledPolygonFor(rect, sourcePoints ?? [], diagnostics)
      : null;
    return Object.freeze({
      rect,
      polygon,
      // §20.4.3.7 chooses "largest" from the positioned object, not from a
      // contour slice. Retain the full padded wrap extent so every line-band
      // projection observes one stable side even when the polygon is skewed.
      wrapMaximumLeftPt: polygon
        ? Math.min(rect.xLeft, polygon.polygonLeftPt)
        : rect.xLeft,
      wrapMaximumRightPt: polygon
        ? Math.max(rect.xRight, polygon.polygonRightPt)
        : rect.xRight,
    });
  });
  const result = Object.freeze({ floats: Object.freeze(prepared) });
  sweepEventCache.set(result, new Map());
  return result;
}

export interface LineFloatReference {
  readonly xLeftPt: number;
  readonly xRightPt: number;
  readonly readingDirection: 'ltr' | 'rtl';
  /** Compatibility policy projected by paragraph layout; generic geometry preserves continuous through-wrap search. */
  readonly stepThroughPolygons?: boolean;
  /** WORD_SQUARE_WRAP_GAP before mode 15 (`soleGapWindow`). */
  readonly soleGapHoldsLine?: boolean;
  /** The line starts with an equation, follows a clearing break or belongs to a
   * paragraph with a tab: `soleGapHoldsLine` does not apply. */
  readonly keepsHead?: boolean;
  /** The line starts with a drawing that a gap did not hold: with
   * `soleGapHoldsLine` it takes the first gap in reading order. */
  readonly drawingHead?: boolean;
}

function effectiveWrapSide(
  prepared: PreparedFloatRect,
  reference: LineFloatReference,
): Exclude<WrapSide, 'largest'> {
  const side = normalizeWrapSide(prepared.rect.side);
  if (side !== 'largest') return side;
  const leftWidth = subtractUnreducedExact(
    unreducedExactFromNumber(prepared.wrapMaximumLeftPt),
    unreducedExactFromNumber(reference.xLeftPt),
  );
  const rightWidth = subtractUnreducedExact(
    unreducedExactFromNumber(reference.xRightPt),
    unreducedExactFromNumber(prepared.wrapMaximumRightPt),
  );
  const widthComparison = compareExactRational(leftWidth, rightWidth);
  return widthComparison === 0
    ? (reference.readingDirection === 'ltr' ? 'left' : 'right')
    : widthComparison > 0 ? 'left' : 'right';
}

/**
 * The intervals of a line band that an object keeps text out of.
 *
 * Text that wraps on one side of an object only is also kept out of the
 * band from the object's other edge to the band's edge there. That part
 * holds no text, and the object's edge on the side text wraps on stays where
 * it is, so the object bounds the gap there with its own edge.
 *
 * `ownExtent`: the object lies outside the paragraph's band. It keeps no
 * text of the band out, whatever side text wraps on, and only bounds the gap
 * at the band's edge (FloatRect.leastBoundedGapPt): its intervals are its
 * own extent, both edges where they are.
 */
function floatBlockedIntervals(
  prepared: PreparedFloatRect,
  lineTopPt: number,
  probeHeightPt: number,
  paragraphLeftPt: number,
  paragraphRightPt: number,
  reference: LineFloatReference,
  ownExtent = false,
): ExactAttributedGap[] {
  const { rect: float, polygon } = prepared;
  const projected = polygon
    ? projectPolygonExactLineIntervals(polygon, lineTopPt, probeHeightPt)
    : [{
        l: unreducedExactFromNumber(float.xLeft),
        r: unreducedExactFromNumber(float.xRight),
      }];
  if (projected.length === 0) return [];
  const squareBoundary = polygon === null;
  const leastGapPt = float.leastBoundedGapPt ?? 0;
  const objectLeft = projected.reduce((minimum, interval) =>
    compareExactRational(interval.l, minimum) < 0 ? interval.l : minimum,
  projected[0]!.l);
  const objectRight = projected.reduce((maximum, interval) =>
    compareExactRational(interval.r, maximum) > 0 ? interval.r : maximum,
  projected[0]!.r);
  switch (ownExtent ? 'bothSides' : effectiveWrapSide(prepared, reference)) {
    case 'left': return [{
      l: objectLeft,
      r: unreducedExactFromNumber(paragraphRightPt),
      leftSquareBoundary: squareBoundary,
      rightSquareBoundary: false,
      leftLeastGapPt: leastGapPt,
      rightLeastGapPt: 0,
    }];
    case 'right': return [{
      l: unreducedExactFromNumber(paragraphLeftPt),
      r: objectRight,
      leftSquareBoundary: false,
      rightSquareBoundary: squareBoundary,
      leftLeastGapPt: 0,
      rightLeastGapPt: leastGapPt,
    }];
    case 'bothSides': return projected.map((interval) => ({
      ...interval,
      leftSquareBoundary: squareBoundary,
      rightSquareBoundary: squareBoundary,
      leftLeastGapPt: leastGapPt,
      rightLeastGapPt: leastGapPt,
    }));
  }
}

/**
 * Resolve where a single line box may sit relative to the page's active floats.
 *
 * Given the line's intended top Y and minimum horizontal width, this convenience
 * boundary compiles raw geometry and returns the earliest Y plus horizontal
 * window. Production line layout uses the prepared variant below so compilation
 * occurs once per oracle/acquisition rather than in the per-line hot path.
 *
 * Two ECMA-376 wrap rules are applied, in order:
 *   1. topAndBottom floats (§20.4.2.20): a line intersecting one is pushed below
 *      it — text never sits beside a topAndBottom object.
 *   2. square floats (§20.4.2.17): text wraps around the float's rect + dist
 *      padding; tight/through use their compiled polygons (§20.4.2.18/.19).
 *      Multiple objects are composed only after each `largest` object selects
 *      its own permitted side under §20.4.3.7. The first usable gap in reading order wins.
 *
 * The prepared API can receive distinct square/polygon requirements for
 * direct geometry probes; production supplies the next atom width to both.
 */
export function resolveLineFloatWindow(
  topY: number,
  requiredWidth: number,
  probeH: number,
  paraX: number,
  maxWidth: number,
  floats: FloatRect[],
  // The paragraph's RAW COLUMN band, distinct from the indented text band
  // [paraX, paraX + maxWidth]. Step 1 (topAndBottom) gates by the COLUMN band —
  // §20.4.2.20 blocks the FULL column where the object sits, including the
  // paragraph's indent margins — while step 2 (square side-gap) keeps gating by
  // the narrower indented text band (§20.4.2.17). Defaults to the indented band
  // so a direct unit caller that has no separate column band stays correct.
  columnXLeftPt: number = paraX,
  columnXRightPt: number = paraX + maxWidth,
  reference: LineFloatReference = {
    xLeftPt: paraX,
    xRightPt: paraX + maxWidth,
    readingDirection: 'ltr',
  },
): { topY: number; xOffset: number; maxWidth: number } {
  return computePreparedLineFloatWindow(
    topY,
    requiredWidth,
    probeH,
    paraX,
    maxWidth,
    prepareFloatWrap(floats),
    columnXLeftPt,
    columnXRightPt,
    reference,
    requiredWidth,
  );
}

interface SweepSchedule {
  readonly events: readonly number[];
  readonly contours: ReadonlyMap<PreparedFloatRect, readonly number[]>;
}

/** Each horizontal view owns one full order per probe height. Build both
 * global and contour orders once so disjoint searches never have to join
 * ranges or revisit geometry when their cursor or stop changes. */
function finiteStructuralEvents(
  probeH: number,
  prepared: PreparedFloatWrap,
  work: MutableLineFloatSweepDiagnostics,
): SweepSchedule {
  const cache = sweepEventCache.get(prepared);
  if (!cache) throw new Error('Prepared float geometry omitted its sweep cache');
  const cached = cache.get(probeH);
  if (cached) return cached;
  const candidates = new Set<number>();
  const contours = new Map<PreparedFloatRect, readonly number[]>();
  const compare = (left: number, right: number): number => {
    work.scheduleOperationCount += 1;
    return left - right;
  };
  for (const float of prepared.floats) {
    const { rect, polygon } = float;
    const local = new Set<number>();
    const appendY = (value: number): void => {
      work.scheduleOperationCount += 1;
      if (!Number.isFinite(value)) return;
      candidates.add(value);
      if (polygon && value <= rect.yBottom && value >= lower) local.add(value);
    };
    const lower = bandReachLowerBound(rect.yTop, probeH).lo;
    appendY(lower);
    appendY(rect.yBottom);
    if (rect.exemptLineTopPt !== undefined) appendY(rect.exemptLineTopPt);
    if (rect.topEdgeInclusiveFromYPt !== undefined) appendY(rect.topEdgeInclusiveFromYPt);
    if (!polygon) continue;
    for (const y of polygonLineTopEventYPts(polygon, probeH, work)) appendY(y);
    contours.set(float, [...local].sort(compare));
  }
  const schedule = { events: [...candidates].sort(compare), contours };
  cache.set(probeH, schedule);
  return schedule;
}

/** Bracket the binary search from the cursor so a distant suffix cannot
 * increase the cost of a short jump. Keep one boundary for the final slab. */
function eventWindow(order: readonly number[], from: number, stop: number, work: ClearSearchWork,
  firstPoint?: number) {
  const at = (index: number): number => {
    work.scheduleOperationCount += 1;
    return order[index]!;
  };
  const bound = (y: number, low: number, high: number, inclusive: boolean): number => {
    const past = (value: number) => inclusive ? value > y : value >= y;
    let right = low;
    for (let stride = 1; right < high && !past(at(right)); stride *= 2) {
      low = right + 1;
      right += stride;
    }
    high = Math.min(right, high);
    while (low < high) {
      const middle = (low + high) >>> 1;
      if (past(at(middle))) high = middle;
      else low = middle + 1;
    }
    return low;
  };
  const start = bound(from, 0, order.length, false);
  const end = start === order.length || stop >= at(order.length - 1)
    ? order.length : bound(stop, start, order.length, true);
  const prefix = firstPoint !== undefined && (start === end || at(start) !== firstPoint) ? 1 : 0;
  const limit = end - start + prefix;
  const boundary = end < order.length ? at(end) : Number.POSITIVE_INFINITY;
  const length = limit + Number(Number.isFinite(boundary) && boundary > stop);
  return {
    limit, length,
    at: (i: number) => i === limit ? boundary : i < prefix ? firstPoint! : at(start + i - prefix),
    upperBound: (y: number, low = 0) => bound(y, start + Math.max(0, low - prefix), end, true)
      - start + prefix,
  };
}

function mergeAttributedIntervals(
  intervals: readonly ExactAttributedGap[],
): ExactAttributedGap[] {
  const sorted = intervals
    .filter((interval) => compareExactRational(interval.r, interval.l) > 0)
    .slice()
    .sort((left, right) =>
      compareExactRational(left.l, right.l)
        || compareExactRational(left.r, right.r));
  const merged: Array<{
    l: ExactRational;
    r: ExactRational;
    leftSquareBoundary: boolean;
    rightSquareBoundary: boolean;
    leftLeastGapPt: number;
    rightLeastGapPt: number;
  }> = [];
  for (const interval of sorted) {
    const previous = merged.at(-1);
    if (!previous || compareExactRational(interval.l, previous.r) > 0) {
      merged.push({ ...interval });
      continue;
    }
    if (compareExactRational(interval.l, previous.l) === 0) {
      previous.leftSquareBoundary = previous.leftSquareBoundary
        && interval.leftSquareBoundary;
      previous.leftLeastGapPt = Math.max(previous.leftLeastGapPt, interval.leftLeastGapPt);
    }
    const rightComparison = compareExactRational(interval.r, previous.r);
    if (rightComparison > 0) {
      previous.r = interval.r;
      previous.rightSquareBoundary = interval.rightSquareBoundary;
      previous.rightLeastGapPt = interval.rightLeastGapPt;
    } else if (rightComparison === 0) {
      previous.rightSquareBoundary = previous.rightSquareBoundary
        && interval.rightSquareBoundary;
      previous.rightLeastGapPt = Math.max(previous.rightLeastGapPt, interval.rightLeastGapPt);
    }
  }
  return merged;
}

function firstUsableFreeGap(
  blocked: readonly ExactAttributedGap[],
  left: number,
  right: number,
  polygonRequiredWidth: number,
  squareRequiredWidth: number,
  readingDirection: 'ltr' | 'rtl',
  admitsGap?: (gap: Readonly<{ l: ExactRational; r: ExactRational }>) => boolean,
  /** The column edges: a least width (FloatRect.leastBoundedGapPt) is
   * measured on the whole gap between the objects (or the column's edge)
   * that bound it, not on its part inside the paragraph's indents. */
  physicalLeft: number = left,
  physicalRight: number = right,
  /** Intervals of the column's objects outside [left, right]: they only say
   * where the gaps at the band's edges end, and with what least width. */
  outside: readonly ExactAttributedGap[] = [],
): Readonly<{
  l: ExactRational;
  r: ExactRational;
  squareConstrained: boolean;
}> | null {
  const merged = mergeAttributedIntervals(blocked);
  const exactLeft = unreducedExactFromNumber(left);
  const exactRight = unreducedExactFromNumber(right);
  const gaps: Array<{
    l: ExactRational;
    r: ExactRational;
    squareConstrained: boolean;
    leastGapPt: number;
    physicalWidth: ExactRational;
  }> = [];
  const consider = (
    l: ExactRational,
    r: ExactRational,
    squareConstrained: boolean,
    leastGapPt: number,
    physicalL: ExactRational,
    physicalR: ExactRational,
  ): void => {
    const clippedLeft = compareExactRational(exactLeft, l) >= 0 ? exactLeft : l;
    const clippedRight = compareExactRational(exactRight, r) <= 0 ? exactRight : r;
    if (compareExactRational(clippedRight, clippedLeft) > 0) {
      gaps.push({
        l: clippedLeft, r: clippedRight, squareConstrained, leastGapPt,
        physicalWidth: subtractUnreducedExact(physicalR, physicalL),
      });
    }
  };
  // An unbounded column edge leaves the paragraph band as the gap's edge.
  const exactPhysicalLeft = unreducedExactFromNumber(
    Number.isFinite(physicalLeft) ? Math.min(physicalLeft, left) : left);
  const exactPhysicalRight = unreducedExactFromNumber(
    Number.isFinite(physicalRight) ? Math.max(physicalRight, right) : right);
  let cursor = exactLeft;
  let cursorSquareBoundary = false;
  // The least width an object bounding the gap at the cursor asks for, and
  // where that gap starts outside the paragraph band (an object before it).
  let cursorLeastGapPt = 0;
  let cursorPhysical = exactPhysicalLeft;
  // Where the gap at the band's far edge ends, and what bounds it there.
  let endPhysical = exactPhysicalRight;
  let endLeastGapPt = 0;
  for (const interval of outside) {
    if (compareExactRational(interval.r, exactLeft) <= 0) {
      const comparison = compareExactRational(interval.r, cursorPhysical);
      if (comparison > 0) { cursorPhysical = interval.r; cursorLeastGapPt = interval.rightLeastGapPt; }
      else if (comparison === 0) cursorLeastGapPt = Math.max(cursorLeastGapPt, interval.rightLeastGapPt);
    } else if (compareExactRational(interval.l, exactRight) >= 0) {
      const comparison = compareExactRational(interval.l, endPhysical);
      if (comparison < 0) { endPhysical = interval.l; endLeastGapPt = interval.leftLeastGapPt; }
      else if (comparison === 0) endLeastGapPt = Math.max(endLeastGapPt, interval.leftLeastGapPt);
    }
  }
  for (const interval of merged) {
    if (compareExactRational(interval.r, exactLeft) <= 0) {
      cursorSquareBoundary = interval.rightSquareBoundary;
      const comparison = compareExactRational(interval.r, cursorPhysical);
      if (comparison > 0) { cursorPhysical = interval.r; cursorLeastGapPt = interval.rightLeastGapPt; }
      else if (comparison === 0) cursorLeastGapPt = Math.max(cursorLeastGapPt, interval.rightLeastGapPt);
      continue;
    }
    if (compareExactRational(interval.l, exactRight) >= 0) {
      const nearer = compareExactRational(endPhysical, interval.l) < 0;
      consider(cursor, exactRight, cursorSquareBoundary,
        Math.max(cursorLeastGapPt, nearer ? endLeastGapPt : interval.leftLeastGapPt),
        cursorPhysical, nearer ? endPhysical : interval.l);
      cursor = exactRight;
      break;
    }
    if (compareExactRational(interval.l, cursor) > 0) {
      consider(
        cursor,
        interval.l,
        cursorSquareBoundary || interval.leftSquareBoundary,
        Math.max(cursorLeastGapPt, interval.leftLeastGapPt),
        cursorPhysical,
        interval.l,
      );
    }
    const rightComparison = compareExactRational(interval.r, cursor);
    if (rightComparison > 0) {
      cursor = interval.r;
      cursorSquareBoundary = interval.rightSquareBoundary;
      cursorLeastGapPt = interval.rightLeastGapPt;
      cursorPhysical = interval.r;
    } else if (rightComparison === 0) {
      cursorSquareBoundary = cursorSquareBoundary && interval.rightSquareBoundary;
      cursorLeastGapPt = Math.max(cursorLeastGapPt, interval.rightLeastGapPt);
    }
    if (compareExactRational(cursor, exactRight) >= 0) break;
  }
  if (compareExactRational(cursor, exactRight) < 0) {
    consider(cursor, exactRight, cursorSquareBoundary, Math.max(cursorLeastGapPt, endLeastGapPt),
      cursorPhysical, endPhysical);
  }
  // WORD_FLOAT_GAP_FLOW selects physical gaps in reading order;
  // width admission belongs to the next
  // indivisible text atom, not a universal one-inch threshold (#1670).
  for (const gap of readingDirection === 'rtl' ? gaps.reverse() : gaps) {
    const width = subtractUnreducedExact(gap.r, gap.l);
    // A gap an object bounds with a least width (FloatRect.leastBoundedGapPt)
    // holds no text below that width, whatever the text would need.
    const requirement = Math.max(
      MIN_LINE_GAP,
      gap.squareConstrained ? squareRequiredWidth : polygonRequiredWidth,
    );
    if (compareExactRational(width, unreducedExactFromNumber(requirement)) >= 0
      && compareExactRational(gap.physicalWidth, unreducedExactFromNumber(gap.leastGapPt)) >= 0
      && (admitsGap === undefined || admitsGap(gap))) {
      return {
        l: gap.l,
        r: gap.r,
        squareConstrained: gap.squareConstrained,
      };
    }
  }
  return null;
}

/** Whether the unpadded polygon `points` meets the rectangle
 * [leftPt, rightPt] x [topY, topY + heightPt). */
export function polygonMeetsRect(
  points: readonly Readonly<{ xPt: number; yPt: number }>[],
  topY: number,
  heightPt: number,
  leftPt: number,
  rightPt: number,
): boolean {
  if (points.length < 3 || !(heightPt > 0) || !(rightPt > leftPt)) return false;
  const xs = points.map((point) => point.xPt);
  const ys = points.map((point) => point.yPt);
  const compiled = compilePolygonWrap({
    kind: 'tight',
    imageKey: 'anchor-line-rewrap-probe',
    points,
    xLeftPt: Math.min(...xs),
    xRightPt: Math.max(...xs),
    yTopPt: Math.min(...ys),
    yBottomPt: Math.max(...ys),
  });
  const exactLeft = unreducedExactFromNumber(leftPt);
  const exactRight = unreducedExactFromNumber(rightPt);
  return projectPolygonExactLineIntervals(compiled, topY, heightPt).some((interval) =>
    compareExactRational(interval.l, exactRight) < 0
      && compareExactRational(interval.r, exactLeft) > 0);
}

/** Exact binary height of the probe that reads a tight polygon edge. */
const TIGHT_EDGE_PROBE_PT = 2 ** -10;

/** Line-top Y of the probe band that reads a tight polygon's touched edge, or
 * null when the line band does not touch one. WORD_TIGHT_WRAP_BOTTOM_EDGE: a
 * line whose top is exactly the polygon bottom wraps around the bottom edge.
 * WORD_MODE14_TIGHT_ANCHOR_TOP_TOUCH: a line whose bottom is exactly the top
 * of a polygon flagged `topEdgeInclusiveFromYPt`, starting at or below that
 * Y, wraps around the top edge. */
function tightEdgeTouch(
  float: PreparedFloatRect,
  exactTop: ExactRational,
  exactBottom: ExactRational,
): number | null {
  if (float.polygon?.kind !== 'tight') return null;
  const { rect } = float;
  if (compareExactRational(exactTop, unreducedExactFromNumber(rect.yBottom)) === 0) {
    return rect.yBottom - TIGHT_EDGE_PROBE_PT;
  }
  if (rect.topEdgeInclusiveFromYPt !== undefined
    && compareExactRational(exactTop, unreducedExactFromNumber(rect.topEdgeInclusiveFromYPt)) >= 0
    && compareExactRational(exactBottom, unreducedExactFromNumber(rect.yTop)) === 0) {
    return rect.yTop;
  }
  return null;
}

/** How far before a `bandStartInclusive` rectangle's block start a line band
 * may end and still meet it. The band's end and the rectangle's start are
 * the same block position reached by different sums (line advances against
 * a flow cursor), which agree only to within floating-point rounding; this
 * is far wider than that rounding and far narrower than any line. */
const BAND_START_TOLERANCE_PT = 1e-6;

/** Whether the line band [exactTop, exactBottom] meets a square rectangle's
 * block interval: a strict overlap, or for a `bandStartInclusive` rectangle a
 * band ending at its top (within BAND_START_TOLERANCE_PT) as well. */
function bandMeetsRectY(
  rect: Readonly<FloatRect>,
  exactTop: ExactRational,
  exactBottom: ExactRational,
): boolean {
  const fromBottom = compareExactRational(exactTop, unreducedExactFromNumber(rect.yBottom));
  if (rect.bandStartInclusive === true && rect.mode === 'square') {
    return fromBottom < 0 && compareExactRational(
      exactBottom, unreducedExactFromNumber(rect.yTop - BAND_START_TOLERANCE_PT),
    ) >= 0;
  }
  return fromBottom < 0 && compareExactRational(exactBottom, unreducedExactFromNumber(rect.yTop)) > 0;
}

/**
 * The vertical test `lineWindowAtY` uses to decide whether `float` affects a
 * line band [topY, topY + heightPt]: a strict overlap, or a touched tight
 * polygon edge (`tightEdgeTouch`), except on an exempt anchor line.
 * Pagination uses the same predicate to decide whether a carried drawing
 * can change an earlier line.
 */
export function createFloatLineBandPredicate(
  float: FloatRect,
): (topY: number, heightPt: number) => boolean {
  const prepared = prepareFloatWrap([float]).floats[0]!;
  const { rect } = prepared;
  return (topY, heightPt) => {
    const exactTop = unreducedExactFromNumber(topY);
    const exactBottom = addUnreducedExact(exactTop, unreducedExactFromNumber(heightPt));
    const overlaps = bandMeetsRectY(rect, exactTop, exactBottom);
    if (rect.mode === 'topAndBottom') return overlaps;
    if (rect.exemptLineTopPt === topY) return false;
    return overlaps || tightEdgeTouch(prepared, exactTop, exactBottom) !== null;
  };
}

/** Whether the line band [topY, topY + probeH] lies in a polygon's
 * line-step region (WORD_TIGHT_WRAP_LINE_STEP_ADVANCE and
 * WORD_THROUGH_WRAP_LINE_STEP_ADVANCE): it meets a tight polygon, or a through polygon when enabled,
 * including the touched tight edges of `tightEdgeTouch`. An exempt anchor line
 * (`exemptLineTopPt`) is still in the region; the exemption only changes that
 * line's own window. */
function bandMeetsTightPolygon(
  prepared: PreparedFloatWrap,
  topY: number,
  probeH: number,
  paraXLeft: number,
  paraXRight: number,
  stepThroughPolygons: boolean,
): boolean {
  return lowestMetTightBottom(prepared, topY, probeH, paraXLeft, paraXRight, stepThroughPolygons) !== null;
}

/** The lowest bottom of the tight and through polygons whose line-step
 * region contains the band [topY, topY + probeH] (see bandMeetsTightPolygon),
 * or null. */
function lowestMetTightBottom(
  prepared: PreparedFloatWrap,
  topY: number,
  probeH: number,
  paraXLeft: number,
  paraXRight: number,
  stepThroughPolygons: boolean,
): number | null {
  const exactTop = unreducedExactFromNumber(topY);
  const exactBottom = addUnreducedExact(exactTop, unreducedExactFromNumber(probeH));
  let lowest: number | null = null;
  for (const float of prepared.floats) {
    const { rect } = float;
    // WORD_THROUGH_WRAP_LINE_STEP_ADVANCE: a through polygon steps like a
    // tight one only within the projected policy; only tight polygons have
    // touched edges (tightEdgeTouch).
    if (!float.polygon || rect.mode !== 'square'
      || (float.polygon.kind !== 'tight' && !stepThroughPolygons)) continue;
    if (!floatOverlapsColumnX(rect as FloatRect, paraXLeft, paraXRight)) continue;
    const meets = tightEdgeTouch(float, exactTop, exactBottom) !== null
      || (compareExactRational(exactBottom, unreducedExactFromNumber(rect.yTop)) > 0
        && compareExactRational(exactTop, unreducedExactFromNumber(rect.yBottom)) < 0);
    if (meets) lowest = Math.max(lowest ?? Number.NEGATIVE_INFINITY, rect.yBottom);
  }
  return lowest;
}

/** How a line search on the band [paraXLeft, paraXRight] reads an object:
 * `band`, a square-mode object overlapping the band, keeps text out of it;
 * `outside`, one of the column beside the band, only bounds the gap the
 * band lies in, and counts only where a least width
 * (FloatRect.leastBoundedGapPt) is measured on that whole gap. Without such
 * a width nothing outside the band can change a window. Null: not read. */
function lineObjectRole(
  prepared: PreparedFloatWrap,
  rect: Readonly<FloatRect>,
  paraXLeft: number,
  paraXRight: number,
  columnXLeftPt: number,
  columnXRightPt: number,
): 'band' | 'outside' | null {
  if (rect.mode !== 'square') return null;
  if (floatOverlapsColumnX(rect as FloatRect, paraXLeft, paraXRight)) return 'band';
  return hasLeastBoundedGap(prepared) && floatOverlapsColumnX(rect as FloatRect, columnXLeftPt, columnXRightPt)
    ? 'outside' : null;
}

/** The intervals a square-mode object blocks on the line band
 * [exactTop, exactBottom] at `topY`: none on its exempt anchor line or
 * where the band neither meets its block extent (`bandMeetsRectY`) nor
 * touches a tight edge (`tightEdgeTouch`); else `floatBlockedIntervals`
 * on the band, or on the touched edge. */
function objectIntervalsAtTop(
  float: PreparedFloatRect,
  topY: number,
  exactTop: ExactRational,
  exactBottom: ExactRational,
  probeH: number,
  paraXLeft: number,
  paraXRight: number,
  reference: LineFloatReference,
  ownExtent: boolean,
): ExactAttributedGap[] {
  const { rect } = float;
  if (rect.exemptLineTopPt === topY) return [];
  const edge = tightEdgeTouch(float, exactTop, exactBottom);
  if (edge === null && !bandMeetsRectY(rect as FloatRect, exactTop, exactBottom)) return [];
  return edge === null
    ? floatBlockedIntervals(float, topY, probeH, paraXLeft, paraXRight, reference, ownExtent)
    : floatBlockedIntervals(float, edge, TIGHT_EDGE_PROBE_PT, paraXLeft, paraXRight, reference, ownExtent);
}

/** WORD_SQUARE_WRAP_GAP before mode 15: the column's gaps that can hold a
 * line of the band [topY, topY + probeH], where every object the band meets
 * is a square one with a least width (not an upright table); null elsewhere. */
function usableColumnGaps(
  prepared: PreparedFloatWrap,
  topY: number,
  probeH: number,
  paraXLeft: number,
  paraXRight: number,
  columnXLeftPt: number,
  columnXRightPt: number,
  reference: LineFloatReference,
): { l: number; r: number }[] | null {
  if (!Number.isFinite(columnXLeftPt) || !Number.isFinite(columnXRightPt)) return null;
  const blocked: { l: number; r: number }[] = [];
  let leastPt = 0;
  for (const float of prepared.floats) {
    const { rect } = float;
    if (!floatOverlapsColumnX(rect as FloatRect, columnXLeftPt, columnXRightPt)
      || rect.exemptLineTopPt === topY
      || !(topY + probeH > rect.yTop && topY < rect.yBottom)) continue;
    if (rect.mode !== 'square' || float.polygon || rect.bandStartInclusive || rect.leastBoundedGapPt === undefined) return null;
    leastPt = Math.max(leastPt, rect.leastBoundedGapPt);
    // Beside the paragraph's band an object only bounds a gap (lineObjectRole).
    const side = floatOverlapsColumnX(rect as FloatRect, paraXLeft, paraXRight)
      ? effectiveWrapSide(float, reference) : 'bothSides';
    blocked.push({
      l: side === 'right' ? columnXLeftPt : rect.xLeft,
      r: side === 'left' ? columnXRightPt : rect.xRight,
    });
  }
  if (blocked.length === 0) return null;
  const gaps: { l: number; r: number }[] = [];
  let cursor = columnXLeftPt;
  for (const { l, r } of [...blocked.sort((a, b) => a.l - b.l), { l: columnXRightPt, r: columnXRightPt }]) {
    if (l - cursor >= leastPt - FLOAT_OVERLAP_EPS) gaps.push({ l: cursor, r: l });
    cursor = Math.max(cursor, r);
  }
  return gaps;
}

/** WORD_KEEP_LINES_PICTURE_STRIPS: where the lines after the strip of the line
 * at `topY` start when the line after it, at `nextTopY`, is in another strip;
 * else null. */
export function pictureStripEnd(
  prepared: PreparedFloatWrap,
  topY: number,
  heightPt: number,
  nextTopY: number,
  nextHeightPt: number,
  columnXLeftPt: number,
  columnXRightPt: number,
  reference: LineFloatReference,
): number | null {
  let ends = false;
  let pictureBottomPt = Number.POSITIVE_INFINITY;
  for (const { rect } of prepared.floats) {
    if ((rect.mode === 'square' && rect.leastBoundedGapPt === undefined && !rect.dropCap)
      || !floatOverlapsColumnX(rect as FloatRect, columnXLeftPt, columnXRightPt)) continue;
    const beside = topY + heightPt > rect.yTop && topY < rect.yBottom;
    const besideNext = nextTopY + nextHeightPt > rect.yTop && nextTopY < rect.yBottom;
    if (beside) pictureBottomPt = Math.min(pictureBottomPt, rect.yBottom);
    if (beside !== besideNext || (!beside && rect.yTop >= topY && rect.yBottom <= nextTopY)) ends = true;
  }
  if (!ends) return null;
  const gaps = pictureBottomPt < nextTopY ? usableColumnGaps(prepared, topY, heightPt,
    columnXLeftPt, columnXRightPt, columnXLeftPt, columnXRightPt, reference) : null;
  return gaps !== null && gaps.length > 1 ? pictureBottomPt : nextTopY;
}

/** WORD_SQUARE_WRAP_GAP before mode 15: the window of a line in the column's
 * only usable gap, whatever the line needs. Where the paragraph's indents leave
 * no width in the gap, a window without width stands at the start of the later of
 * the two, gap or paragraph. */
function soleGapWindow(
  gaps: readonly Readonly<{ l: number; r: number }>[] | null,
  topY: number,
  paraXLeft: number,
  paraXRight: number,
  columnXLeftPt: number,
  columnXRightPt: number,
  reference: LineFloatReference,
): { topY: number; xOffset: number; maxWidth: number } | null {
  const gap = gaps?.at(reference.drawingHead && reference.readingDirection === 'rtl' ? -1 : 0);
  if (!gap || (gaps!.length > 1 && !reference.drawingHead)) return null;
  const { l, r } = gap;
  // A paragraph may reach out of its column.
  const left = l === columnXLeftPt ? paraXLeft : Math.max(l, paraXLeft);
  const right = r === columnXRightPt ? paraXRight : Math.min(r, paraXRight);
  return right > left ? { topY, xOffset: left - paraXLeft, maxWidth: right - left }
    : { topY, xOffset: (reference.readingDirection === 'rtl' ? right : left) - paraXLeft, maxWidth: 0 };
}

function lineWindowAtY(
  topY: number,
  probeH: number,
  paraXLeft: number,
  paraXRight: number,
  maxWidth: number,
  prepared: PreparedFloatWrap,
  columnXLeftPt: number,
  columnXRightPt: number,
  reference: LineFloatReference,
  polygonRequiredWidth: number,
  squareRequiredWidth: number,
  admitsWindow?: LineWindowAdmission,
): { topY: number; xOffset: number; maxWidth: number } | null {
  const exactTop = unreducedExactFromNumber(topY);
  const exactBottom = addUnreducedExact(
    exactTop,
    unreducedExactFromNumber(probeH),
  );
  const exactRectY = (value: number): ExactRational => unreducedExactFromNumber(value);
  if (prepared.floats.some(({ rect }) => rect.mode === 'topAndBottom'
    && floatOverlapsColumnX(rect as FloatRect, columnXLeftPt, columnXRightPt)
    && compareExactRational(exactBottom, exactRectY(rect.yTop)) > 0
    && compareExactRational(exactTop, exactRectY(rect.yBottom)) < 0)) return null;
  const blocked: ExactAttributedGap[] = [];
  const outside: ExactAttributedGap[] = [];
  for (const float of prepared.floats) {
    const role = lineObjectRole(prepared, float.rect, paraXLeft, paraXRight, columnXLeftPt, columnXRightPt);
    if (role === null) continue;
    const intervals = objectIntervalsAtTop(
      float, topY, exactTop, exactBottom, probeH, paraXLeft, paraXRight, reference, role === 'outside');
    (role === 'outside' ? outside : blocked).push(...intervals);
  }
  if (blocked.length === 0 && !outside.some((interval) =>
    interval.leftLeastGapPt > 0 || interval.rightLeastGapPt > 0)) return { topY, xOffset: 0, maxWidth };
  const best = firstUsableFreeGap(
    blocked,
    paraXLeft,
    paraXRight,
    polygonRequiredWidth,
    squareRequiredWidth,
    reference.readingDirection,
    admitsWindow === undefined
      ? undefined
      : (gap) => admitsWindow(gapLineWindow(gap, topY, paraXLeft, paraXRight)),
    columnXLeftPt,
    columnXRightPt,
    outside,
  );
  if (!best) return null;
  return gapLineWindow(best, topY, paraXLeft, paraXRight);
}

/** Extra structure a caller's admission test reads, for the line search to
 * schedule (a clearing break's search: see `clearSidesFree`). */
export interface LineSweepHints {
  /** Absolute x positions (band edges) whose crossing by an object's
   *  boundary can change the admission: each is a sweep event. */
  readonly edgeXPts?: readonly number[];
  /** Last candidate top. Equal to the starting top for a baseline-only
   *  probe, which signals a miss by returning a later top. */
  readonly stopYPt?: number;
  /** At the page end pagination needs a full band even on a miss. */
  readonly stopIsPageEnd?: boolean;
  /** Physical edges every window the caller admits reaches above the stop
   *  line (a clearing break's cleared band edges, `clearSidesFree`): its
   *  left edge `paraX + xOffset` is at most `reachLeftPt +
   *  CLEAR_EDGE_REACH_PT`, its right edge `paraX + xOffset + maxWidth` at
   *  least `reachRightPt - CLEAR_EDGE_REACH_PT`, as binary64 sums. Where
   *  they are the queried band's own edges, the search does not test the
   *  tops the objects' geometry refuses by them (`clearRefusalCover`). */
  readonly reachLeftPt?: number;
  readonly reachRightPt?: number;
}

/** How near a band edge a window's edge counts as reaching it: a window is
 * a free gap rounded inwards to binary64, and placement compares a window's
 * edge with its band's to within this (`clearSidesFree`). */
const CLEAR_EDGE_REACH_PT = 1e-9;

/** A set of binary64 line tops: those above `lo` (and `lo` itself when
 * `loClosed`) and below `hi` (and `hi` itself when `hiClosed`). */
interface TopInterval {
  readonly lo: number;
  readonly loClosed: boolean;
  readonly hi: number;
  readonly hiClosed: boolean;
}

function intersectTopIntervals(left: TopInterval, right: TopInterval): TopInterval | null {
  const lo = Math.max(left.lo, right.lo);
  const hi = Math.min(left.hi, right.hi);
  const loClosed = (left.lo < lo || left.loClosed) && (right.lo < lo || right.loClosed);
  const hiClosed = (left.hi > hi || left.hiClosed) && (right.hi > hi || right.hiClosed);
  return lo < hi || (lo === hi && loClosed && hiClosed) ? { lo, loClosed, hi, hiClosed } : null;
}

/** The union of `intervals` as disjoint intervals in top order. */
function mergeTopIntervals(intervals: readonly TopInterval[], work: ClearSearchWork): TopInterval[] {
  const sorted = intervals.slice().sort((left, right) => {
    work.coverSortComparisonCount += 1;
    return left.lo - right.lo || Number(right.loClosed) - Number(left.loClosed);
  });
  const merged: Array<{ lo: number; loClosed: boolean; hi: number; hiClosed: boolean }> = [];
  for (const interval of sorted) {
    const last = merged.at(-1);
    if (last && (interval.lo < last.hi || (interval.lo === last.hi && (interval.loClosed || last.hiClosed)))) {
      if (interval.hi > last.hi) {
        last.hi = interval.hi;
        last.hiClosed = interval.hiClosed;
      } else if (interval.hi === last.hi) {
        last.hiClosed = last.hiClosed || interval.hiClosed;
      }
    } else {
      merged.push({ ...interval });
    }
  }
  return merged;
}

/** The lower bound of the binary64 tops t whose band [t, t + probeH] ends
 * strictly below `y` in exact arithmetic (t + probeH > y): the tops above
 * `lo`, and `lo` itself when `loClosed`. */
function bandReachLowerBound(y: number, probeH: number): { lo: number; loClosed: boolean } {
  const exact = subtractUnreducedExact(unreducedExactFromNumber(y), unreducedExactFromNumber(probeH));
  const lo = exactRationalToNumberUp(exact);
  return { lo, loClosed: Number.isFinite(lo) && compareExactRational(unreducedExactFromNumber(lo), exact) > 0 };
}

/** The binary64 tops of `slab` at which the affine boundary `x(t)` lies
 * strictly left (`below`) or strictly right of `bound`, in exact arithmetic. */
function affineSideTops(
  boundary: AffineBoundary['exact'],
  bound: ExactRational,
  below: boolean,
  slab: TopInterval,
): TopInterval | null {
  const zero: ExactRational = { numerator: 0n, denominator: 1n };
  const direction = compareExactRational(boundary.slope, zero);
  if (direction === 0) {
    const side = compareExactRational(boundary.intercept, bound);
    return (below ? side < 0 : side > 0) ? slab : null;
  }
  const root = divideUnreducedExact(subtractUnreducedExact(bound, boundary.intercept), boundary.slope);
  const rootUp = exactRationalToNumberUp(root);
  // A binary64 t is below the root exactly when it is below the root
  // rounded up; it is above the root when it is above that value, or at it
  // when the rounding moved it.
  if (below === (direction > 0)) {
    return intersectTopIntervals(slab, { lo: Number.NEGATIVE_INFINITY, loClosed: false, hi: rootUp, hiClosed: false });
  }
  const moved = Number.isFinite(rootUp) && compareExactRational(unreducedExactFromNumber(rootUp), root) > 0;
  return intersectTopIntervals(slab, { lo: rootUp, loClosed: moved, hi: Number.POSITIVE_INFINITY, hiClosed: false });
}

/** The physical span every window a clearing break admits must hold free
 * (LineSweepHints.reachLeftPt / reachRightPt on the band's own edges): from
 * a reached edge (to within CLEAR_EDGE_REACH_PT, as the caller compares it)
 * to the other reached edge, or as far as the least width any window needs
 * (MIN_LINE_GAP, the polygon and square requirements). An admitted window
 * is one free gap, at least that wide, that reaches the required edges, so
 * a blocked interval overlapping this span leaves no such gap whatever else
 * stands on the band: every gap ends before the interval (short of a
 * reached right edge, or narrower than the least width) or starts after it
 * (past a reached left edge, or narrower than the least width). Null when
 * the edges are not the queried band's own (a band solved on the column,
 * `indentsFromFloats`) or no span remains. */
function clearRequiredSpan(
  paraXLeft: number,
  paraXRight: number,
  polygonRequiredWidth: number,
  squareRequiredWidth: number,
  hints: LineSweepHints,
): { left: ExactRational; right: ExactRational } | null {
  const reachLeft = hints.reachLeftPt !== undefined;
  const reachRight = hints.reachRightPt !== undefined;
  if (!reachLeft && !reachRight) return null;
  if ((reachLeft && hints.reachLeftPt !== paraXLeft) || (reachRight && hints.reachRightPt !== paraXRight)) {
    return null;
  }
  const least = Math.max(MIN_LINE_GAP, Math.min(polygonRequiredWidth, squareRequiredWidth));
  if (!(least >= MIN_LINE_GAP) || !Number.isFinite(least)
    || !Number.isFinite(paraXLeft) || !Number.isFinite(paraXRight)) return null;
  const left = reachLeft
    ? unreducedExactFromNumber(paraXLeft + CLEAR_EDGE_REACH_PT)
    : subtractUnreducedExact(unreducedExactFromNumber(paraXRight), unreducedExactFromNumber(least));
  const right = reachRight
    ? unreducedExactFromNumber(paraXRight - CLEAR_EDGE_REACH_PT)
    : addUnreducedExact(unreducedExactFromNumber(paraXLeft), unreducedExactFromNumber(least));
  return compareExactRational(right, left) > 0 ? { left, right } : null;
}

type ExactAffine = AffineBoundary['exact'];

const EXACT_ZERO: ExactRational = { numerator: 0n, denominator: 1n };

function constantAffine(value: ExactRational): ExactAffine {
  return { slope: EXACT_ZERO, intercept: value };
}

function subtractAffine(left: ExactAffine, right: ExactAffine): ExactAffine {
  return {
    slope: subtractUnreducedExact(left.slope, right.slope),
    intercept: subtractUnreducedExact(left.intercept, right.intercept),
  };
}

function negateAffine(fn: ExactAffine): ExactAffine {
  return subtractAffine(constantAffine(EXACT_ZERO), fn);
}

function topIntervalHoldsTops(interval: TopInterval): boolean {
  return interval.lo < interval.hi || (interval.lo === interval.hi && interval.loClosed && interval.hiClosed);
}

function intersectTopLists(left: readonly TopInterval[], right: readonly TopInterval[]): TopInterval[] {
  return left.flatMap((one) => right.flatMap((other) => intersectTopIntervals(one, other) ?? []));
}

/** The tops of `domain` outside `removed` (disjoint, in top order, inside
 * `domain`). */
function topsOutside(domain: TopInterval, removed: readonly TopInterval[]): TopInterval[] {
  const kept: TopInterval[] = [];
  let lo = domain.lo;
  let loClosed = domain.loClosed;
  for (const interval of removed) {
    const before: TopInterval = { lo, loClosed, hi: interval.lo, hiClosed: !interval.loClosed };
    if (topIntervalHoldsTops(before)) kept.push(before);
    lo = interval.hi;
    loClosed = !interval.hiClosed;
  }
  const last: TopInterval = { lo, loClosed, hi: domain.hi, hiClosed: domain.hiClosed };
  if (topIntervalHoldsTops(last)) kept.push(last);
  return kept;
}

/** The tops of `domain` at which one of `boundaries` lies strictly left
 * (`below`) or strictly right of `bound`. */
function anySideTops(
  boundaries: readonly ExactAffine[],
  bound: ExactRational,
  below: boolean,
  domain: TopInterval,
  work: ClearSearchWork,
): TopInterval[] {
  return mergeTopIntervals(boundaries.flatMap((boundary) => affineSideTops(boundary, bound, below, domain) ?? []), work);
}

/** One interval of a line band that an object keeps text out of, over a
 * set of line tops: from the least of `lefts` to the greatest of `rights`,
 * each affine in the top. */
interface TopBlockedInterval {
  readonly lefts: readonly ExactAffine[];
  readonly rights: readonly ExactAffine[];
  readonly leftLeastGapPt: number;
  readonly rightLeastGapPt: number;
}

/** The blocked intervals of one object at every top of `domain`. */
interface ObjectTopPiece {
  readonly domain: TopInterval;
  readonly intervals: readonly TopBlockedInterval[];
}

/**
 * What `lineWindowAtY` reads of one object at every line top
 * (`objectIntervalsAtTop`), as pieces over disjoint sets of tops, produced
 * one step at a time in top order: the intervals at a top of a piece's
 * domain are exactly that piece's, and at any other top the object has
 * none.
 *
 * - A rectangle blocks the same intervals (`floatBlockedIntervals`) at
 *   every top whose band meets its block extent (`bandMeetsRectY`), less
 *   its exempt line: one step.
 * - A tight or through contour: one step per structural event of its own
 *   (`polygonLineTopEventYPts`, its extent, its exempt and top-touch Ys),
 *   read from `objectIntervalsAtTop` itself, and one per open slab between
 *   two of them, where every contour span is affine in the top
 *   (`polygonBandExactIntervalFunctions`), composed as
 *   `floatBlockedIntervals` composes the projection (§20.4.2.18 each span
 *   by itself, §20.4.2.19 one interval between the extremes, one wrap side
 *   to the band edge). A step projects the contour on one band, as one
 *   line window does. Only the cached event order is needed before the
 *   first projection, and a slab is projected only up to `toY`.
 */
interface ObjectPieceStream {
  /** Where the next step's pieces start; null when none is left. Before a
   * contour's first step, where its first piece can start. */
  next: TopKey | null;
  /** The next step's pieces. */
  take(): readonly ObjectTopPiece[];
  /** Leave out the steps all of whose tops are below `y`, without reading
   * them. */
  advance(y: number): void;
}

function objectPieceStream(
  float: PreparedFloatRect,
  probeH: number,
  paraXLeft: number,
  paraXRight: number,
  reference: LineFloatReference,
  ownExtent: boolean,
  schedule: SweepSchedule,
  strict: { lo: number; loClosed: boolean },
  fromY: number,
  toY: number,
  work: ClearSearchWork,
): ObjectPieceStream {
  const { rect, polygon } = float;
  const constant = (gaps: readonly ExactAttributedGap[]): TopBlockedInterval[] => gaps.map((gap) => ({
    lefts: [constantAffine(gap.l)],
    rights: [constantAffine(gap.r)],
    leftLeastGapPt: gap.leftLeastGapPt,
    rightLeastGapPt: gap.rightLeastGapPt,
  }));
  if (!polygon) {
    // The tops whose band meets the block extent: t + probeH > yTop and
    // t < yBottom; a `bandStartInclusive` rectangle also from the band
    // that ends BAND_START_TOLERANCE_PT above its top (bandMeetsRectY).
    const lower = rect.bandStartInclusive === true
      ? { lo: exactRationalToNumberUp(subtractUnreducedExact(
          unreducedExactFromNumber(rect.yTop - BAND_START_TOLERANCE_PT), unreducedExactFromNumber(probeH))),
        loClosed: true }
      : strict;
    const extent: TopInterval = { ...lower, hi: rect.yBottom, hiClosed: false };
    const stream: ObjectPieceStream = {
      next: [extent.lo, extent.loClosed ? 0 : 1],
      take: () => {
        stream.next = null;
        const intervals = constant(floatBlockedIntervals(
          float, rect.yTop, probeH, paraXLeft, paraXRight, reference, ownExtent));
        const exempt = rect.exemptLineTopPt;
        const domains = intervals.length === 0 ? []
          : exempt === undefined || Number.isNaN(exempt)
            ? [extent]
            : topsOutside(extent, intersectTopLists([extent], [{ lo: exempt, loClosed: true, hi: exempt, hiClosed: true }]));
        return domains.map((domain) => ({ domain, intervals }));
      },
      advance: () => undefined,
    };
    return stream;
  }
  const side = ownExtent ? 'bothSides' : effectiveWrapSide(float, reference);
  const leastGapPt = rect.leastBoundedGapPt ?? 0;
  let events: ReturnType<typeof eventWindow> | null = null;
  // Step 2i is the event i, step 2i + 1 the open slab above it.
  let step = 0;
  // No top below it is asked for.
  let from = fromY;
  const settle = (): void => {
    stream.next = step >= 2 * events!.length - 1 ? null : [events!.at(step >>> 1), (step & 1) as 0 | 1];
  };
  /** Move on to the step holding `y`: the event at it, or the slab it lies in. */
  const seek = (y: number): void => {
    const low = events!.upperBound(y);
    if (low === 0) return;
    step = Math.max(step, events!.at(low - 1) === y ? 2 * (low - 1) : 2 * (low - 1) + 1);
  };
  const stream: ObjectPieceStream = {
    next: [strict.lo, 0],
    take: () => {
      if (events === null) {
        events = eventWindow(schedule.contours.get(float)!, fromY, toY, work,
          fromY > strict.lo && fromY <= rect.yBottom ? fromY : undefined);
        seek(from);
      }
      const index = step >>> 1;
      const slab = (step & 1) === 1;
      step += 1;
      settle();
      if (index >= events.length) return [];
      if (!slab) {
        const y = events.at(index);
        const exactTop = unreducedExactFromNumber(y);
        const gaps = objectIntervalsAtTop(
          float, y, exactTop, addUnreducedExact(exactTop, unreducedExactFromNumber(probeH)),
          probeH, paraXLeft, paraXRight, reference, ownExtent);
        return gaps.length === 0 ? []
          : [{ domain: { lo: y, loClosed: true, hi: y, hiClosed: true }, intervals: constant(gaps) }];
      }
      if (index + 1 >= events.length) return [];
      // The slab's tops up to the stop: which spans the band meets does
      // not change inside a slab.
      const domain: TopInterval = {
        lo: Math.max(events.at(index), fromY), loClosed: false, hi: Math.min(events.at(index + 1), toY), hiClosed: false,
      };
      const midpoint = exactBinary64Midpoint(domain.lo, domain.hi);
      if (!(midpoint > domain.lo && midpoint < domain.hi)) return [];
      const functions = polygonBandExactIntervalFunctions(polygon, probeH, domain.lo, domain.hi);
      if (functions.length === 0) return [];
      const lefts = functions.map(({ left }) => left);
      const rights = functions.map(({ right }) => right);
      return [{
        domain,
        intervals: side === 'left'
          ? [{ lefts, rights: [constantAffine(unreducedExactFromNumber(paraXRight))],
              leftLeastGapPt: leastGapPt, rightLeastGapPt: 0 }]
          : side === 'right'
            ? [{ lefts: [constantAffine(unreducedExactFromNumber(paraXLeft))], rights,
                leftLeastGapPt: 0, rightLeastGapPt: leastGapPt }]
            : polygon.kind === 'tight'
              ? [{ lefts, rights, leftLeastGapPt: leastGapPt, rightLeastGapPt: leastGapPt }]
              : functions.map(({ left, right }) => ({
                  lefts: [left], rights: [right], leftLeastGapPt: leastGapPt, rightLeastGapPt: leastGapPt,
                })),
      }];
    },
    advance: (y) => {
      if (stream.next === null || !(y > from)) return;
      from = y;
      if (rect.yBottom < y || y > toY) {
        stream.next = null;
      } else if (events !== null) {
        seek(y);
        settle();
      }
    },
  };
  return stream;
}

/** The tops of `domain` at which `interval` has a positive width: the only
 * ones at which a line window counts it (`mergeAttributedIntervals`). */
function positiveWidthTops(interval: TopBlockedInterval, domain: TopInterval, work: ClearSearchWork): TopInterval[] {
  const { lefts, rights } = interval;
  if (lefts.length === 1 || rights.length === 1) {
    return mergeTopIntervals(rights.flatMap((right) => lefts.flatMap((left) =>
      affineSideTops(subtractAffine(right, left), EXACT_ZERO, false, domain) ?? [])), work);
  }
  // The least left lies left of the greatest right unless every boundary
  // is at one x: everywhere, at one top, or nowhere.
  const first = lefts[0]!;
  let common: 'everywhere' | ExactRational = 'everywhere';
  for (const boundary of [...lefts.slice(1), ...rights]) {
    const root = exactAffineRoot(boundary, first, 0);
    if (root === null) {
      if (compareExactRational(boundary.intercept, first.intercept) !== 0) return [domain];
    } else if (common === 'everywhere') {
      common = root;
    } else if (compareExactRational(common, root) !== 0) {
      return [domain];
    }
  }
  if (common === 'everywhere') return [];
  const at = exactRationalToNumberUp(common);
  if (!Number.isFinite(at) || compareExactRational(unreducedExactFromNumber(at), common) !== 0) return [domain];
  return topsOutside(domain, intersectTopLists([domain], [{ lo: at, loClosed: true, hi: at, hiClosed: true }]));
}

/** A position in top order: the top `y` itself (0) or the tops just above
 * it (1). A `TopInterval` holds the positions from its start key up to its
 * end key. */
type TopKey = readonly [number, 0 | 1];

function compareTopKeys(left: TopKey, right: TopKey): number {
  return left[0] < right[0] ? -1 : left[0] > right[0] ? 1 : left[1] - right[1];
}

/** Walk two lists of disjoint intervals in top order together: `visit`
 * gets each maximal set of tops (one top, or an open interval) on which
 * the same interval of each list, or none, holds. O(|as| + |bs|). */
function sweepTopIntervals<A extends TopInterval, B extends TopInterval>(
  as: readonly A[],
  bs: readonly B[],
  visit: (domain: TopInterval, a: A | null, b: B | null) => void,
): void {
  const startKey = (interval: TopInterval): TopKey => [interval.lo, interval.loClosed ? 0 : 1];
  const endKey = (interval: TopInterval): TopKey => [interval.hi, interval.hiClosed ? 1 : 0];
  let i = 0;
  let j = 0;
  let position: TopKey | null = null;
  for (;;) {
    while (i < as.length && (!topIntervalHoldsTops(as[i]!)
      || (position !== null && compareTopKeys(endKey(as[i]!), position) <= 0))) i += 1;
    while (j < bs.length && (!topIntervalHoldsTops(bs[j]!)
      || (position !== null && compareTopKeys(endKey(bs[j]!), position) <= 0))) j += 1;
    const a = i < as.length ? as[i]! : null;
    const b = j < bs.length ? bs[j]! : null;
    if (a === null && b === null) return;
    const starts = [a, b].flatMap((interval) => interval === null ? [] : [startKey(interval)]);
    let from = starts.reduce((least, key) => compareTopKeys(key, least) < 0 ? key : least);
    if (position !== null && compareTopKeys(position, from) > 0) from = position;
    const inA = a !== null && compareTopKeys(startKey(a), from) <= 0;
    const inB = b !== null && compareTopKeys(startKey(b), from) <= 0;
    const bounds = [
      ...(a === null ? [] : [inA ? endKey(a) : startKey(a)]),
      ...(b === null ? [] : [inB ? endKey(b) : startKey(b)]),
    ];
    let to = bounds.reduce((least, key) => compareTopKeys(key, least) < 0 ? key : least);
    // One top, or the open interval up to the next top that starts or ends
    // an interval.
    if (from[1] === 0) to = [from[0], 1];
    else if (to[1] === 1) to = [to[0], 0];
    visit(
      from[1] === 0
        ? { lo: from[0], loClosed: true, hi: from[0], hiClosed: true }
        : { lo: from[0], loClosed: false, hi: to[0], hiClosed: false },
      inA ? a : null, inB ? b : null,
    );
    position = to;
  }
}

/** What bounds a gap at one of its ends: the boundary, the least width its
 * object asks of the gap (FloatRect.leastBoundedGapPt) and its precedence
 * among boundaries at the same x. */
interface GapBoundSource {
  readonly fn: ExactAffine;
  readonly leastGapPt: number;
  readonly rank: number;
}

interface GapBoundPiece extends TopInterval {
  readonly source: GapBoundSource;
}

/** The upper envelope of `pieces` as disjoint pieces in top order: at each
 * top the source with the greatest boundary there; among equal boundaries
 * the greatest rank, then the greatest least width. Divide and conquer
 * over exact crossings: O(N log N) for N pieces of objects whose
 * boundaries cross pairwise once (each level's pieces and sweep visits are
 * counted in `work.coverPassCount`). */
function gapBoundEnvelope(
  pieces: readonly GapBoundPiece[], work: ClearSearchWork, start = 0, end = pieces.length,
): GapBoundPiece[] {
  // Recurse on ranges so internal nodes never copy the input pieces.
  if (end - start <= 1) {
    work.coverPassCount += 1;
    return start < end && topIntervalHoldsTops(pieces[start]!) ? [pieces[start]!] : [];
  }
  const middle = (start + end) >>> 1;
  const envelope: Array<{ lo: number; loClosed: boolean; hi: number; hiClosed: boolean; source: GapBoundSource }> = [];
  const emit = (domain: TopInterval, source: GapBoundSource): void => {
    if (!topIntervalHoldsTops(domain)) return;
    const last = envelope.at(-1);
    // Adjacent pieces from different objects can impose exactly the same
    // bound. Preserve only the properties used by the next envelope level.
    if (last && last.hi === domain.lo && last.hiClosed !== domain.loClosed
      && (last.source === source || (last.source.rank === source.rank
        && last.source.leastGapPt === source.leastGapPt
        && compareExactRational(last.source.fn.slope, source.fn.slope) === 0
        && compareExactRational(last.source.fn.intercept, source.fn.intercept) === 0))) {
      last.hi = domain.hi;
      last.hiClosed = domain.hiClosed;
    } else {
      envelope.push({ ...domain, source });
    }
  };
  const preferred = (one: GapBoundSource, other: GapBoundSource): GapBoundSource =>
    other.rank > one.rank || (other.rank === one.rank && other.leastGapPt > one.leastGapPt) ? other : one;
  sweepTopIntervals(gapBoundEnvelope(pieces, work, start, middle), gapBoundEnvelope(pieces, work, middle, end), (domain, a, b) => {
    work.coverPassCount += 1;
    if (a === null || b === null) {
      emit(domain, (a ?? b)!.source);
      return;
    }
    const one = a.source;
    const other = b.source;
    if (domain.lo === domain.hi) {
      const comparison = compareExactRational(
        exactAffineValueAt({ exact: one.fn, square: false }, domain.lo),
        exactAffineValueAt({ exact: other.fn, square: false }, domain.lo));
      emit(domain, comparison > 0 ? one : comparison < 0 ? other : preferred(one, other));
      return;
    }
    const root = exactAffineRoot(one.fn, other.fn, 0);
    if (root === null) {
      const comparison = compareExactRational(one.fn.intercept, other.fn.intercept);
      emit(domain, comparison > 0 ? one : comparison < 0 ? other : preferred(one, other));
      return;
    }
    // Below the crossing the boundary with the lesser slope is the greater.
    const [before, after] = compareExactRational(one.fn.slope, other.fn.slope) < 0 ? [one, other] : [other, one];
    if (Number.isFinite(domain.lo) && compareExactRational(root, unreducedExactFromNumber(domain.lo)) <= 0) {
      emit(domain, after);
      return;
    }
    const at = Number.isFinite(domain.hi) && compareExactRational(root, unreducedExactFromNumber(domain.hi)) >= 0
      ? domain.hi : exactRationalToNumberUp(root);
    if (!(at < domain.hi)) {
      emit(domain, before);
      return;
    }
    // A binary64 top is below the crossing exactly when it is below the
    // crossing rounded up, and on it only when the rounding kept it.
    emit({ lo: domain.lo, loClosed: false, hi: at, hiClosed: false }, before);
    if (compareExactRational(unreducedExactFromNumber(at), root) === 0) {
      emit({ lo: at, loClosed: true, hi: at, hiClosed: true }, preferred(one, other));
      emit({ lo: at, loClosed: false, hi: domain.hi, hiClosed: false }, after);
    } else {
      emit({ lo: at, loClosed: true, hi: domain.hi, hiClosed: false }, after);
    }
  });
  return envelope;
}

/** The line tops a clearing break's search does not test
 * (`clearRefusalCover`). */
interface ClearRefusalCover {
  /** Whether the top `y` is known to be refused. */
  refuses(y: number): boolean;
  /** An upper bound of tops above `y` known to be refused without a
   * break: every top in (y, until(y)) is refused. `y` itself when the tops
   * just above it are not known to be. The stretch is followed, through
   * the pieces that start within it, no further than `limit`. No later
   * question is about a top below `y`. */
  until(y: number, limit: number): number;
}

/** The counters of a clearing break's search that its cover adds to
 * (LineFloatSweepDiagnostics). */
type ClearSearchWork = Pick<MutableLineFloatSweepDiagnostics,
  'steppingEntryCount' | 'activeFloatVisitCount' | 'coverHeapOperationCount' | 'coverSortComparisonCount' | 'coverPassCount' | 'coverTreeOperationCount' | 'scheduleOperationCount'>;

/** `items` in the order of `compare`, counting its comparisons. */
function sortedCounting<T>(items: T[], compare: (left: T, right: T) => number, work: ClearSearchWork): T[] {
  return items.sort((left, right) => {
    work.coverSortComparisonCount += 1;
    return compare(left, right);
  });
}

/** AVL updates visit one path even for reverse insertion order. Disjoint
 * refusals are keyed by lower endpoint. */
function orderedIntervals<T extends { lo: number }>(visit: () => void) {
  type Node = { value: T; height: number; left?: Node; right?: Node };
  let root: Node | undefined;
  const height = (node?: Node): number => node?.height ?? 0;
  const refresh = (node: Node): Node => {
    node.height = 1 + Math.max(height(node.left), height(node.right));
    return node;
  };
  const rotate = (node: Node, up: 'left' | 'right'): Node => {
    visit();
    const down = up === 'left' ? 'right' : 'left';
    const child = node[up]!;
    node[up] = child[down];
    child[down] = refresh(node);
    return refresh(child);
  };
  const update = (node: Node | undefined, key: number, value?: T): Node | undefined => {
    visit();
    if (!node) return value && { value, height: 1 };
    if (key < node.value.lo) node.left = update(node.left, key, value);
    else if (key > node.value.lo) node.right = update(node.right, key, value);
    else if (value) node.value = value;
    else {
      if (!node.left || !node.right) return node.left ?? node.right;
      let next = node.right;
      while (next.left) {
        visit();
        next = next.left;
      }
      node.value = next.value;
      node.right = update(node.right, next.value.lo);
    }
    const balance = height(node.left) - height(node.right);
    if (Math.abs(balance) <= 1) return refresh(node);
    const up = balance > 0 ? 'left' : 'right';
    const down = balance > 0 ? 'right' : 'left';
    const child = node[up]!;
    if (height(child[down]) > height(child[up])) node[up] = rotate(child, down);
    return rotate(node, up);
  };
  // Greatest start <= y, or (after) least start > y.
  const find = (y: number, after = false): T | undefined => {
    let result: T | undefined;
    for (let node = root; node;) {
      visit();
      const above = node.value.lo > y;
      if (above === after) result = node.value;
      node = above ? node.left : node.right;
    }
    return result;
  };
  return {
    find,
    put: (value: T) => { root = update(root, value.lo, value); },
    remove: (key: number) => { root = update(root, key); },
  };
}

/**
 * Where a clearing break's line is refused for a reason read from the
 * objects' own geometry, from what `lineWindowAtY` reads of each object
 * (`objectPieceStream`, `lineObjectRole`):
 *
 * - a topAndBottom object of the column: the tops whose band meets it;
 * - an object of the band one of whose blocked intervals, where it has a
 *   positive width, overlaps the required span (`clearRequiredSpan`);
 * - with `leastGaps` (an object of the column bounds its gaps with a least
 *   width, FloatRect.leastBoundedGapPt): the tops at which the gap at the
 *   cleared edge is narrower, between the objects (or column edges) that
 *   bound it, than the least width they ask for. At a top no interval
 *   refuses by the span, every blocked interval of the band lies wholly
 *   left or wholly right of the span, so the one gap that can reach the
 *   cleared edges runs from the rightmost boundary on the left to the
 *   leftmost on the right, the objects outside the band included, as
 *   `firstUsableFreeGap` measures it: the greatest right edge (the
 *   greatest least width among equal ones) and the least left edge (an
 *   interval of the band before one outside it, then the greatest least
 *   width). Both are envelopes of affine boundaries (`gapBoundEnvelope`),
 *   and between their breaks the gap's width is affine in the top.
 *
 * The intervals hold exactly the binary64 tops at which the stated exact
 * inequalities hold: nothing is sampled and no margin is added.
 *
 * The cover is built as the search asks, in top order, and never past
 * `toY`, where the search stops:
 *
 * - Only the objects whose tops meet [fromY, toY] take part, sorted once
 *   by where their pieces start: O(n log n).
 * - A question about a top takes the pieces that start at or below it.
 *   Rectangles and topAndBottom objects come first (O(1) each, once).
 *   A contour is then moved on to the step that holds the top asked
 *   about, or the end of the refused stretch that top stands in
 *   (`ObjectPieceStream.advance`): the steps before it are never read,
 *   and a contour with no step left is dropped where it stands, before it
 *   enters the heap of started contours. The projection budget also
 *   covers any steps taken ahead of the walk for least-width gaps.
 * - The refused tops are kept as disjoint intervals in top order; a new
 *   one is merged into an AVL tree.
 * - The least-width refusals are known only below the first piece not yet
 *   taken. Where a question reaches past that, they are computed again
 *   from live boundaries after doubling the cumulative work (pieces and
 *   projection reads) or exhausting the range. Only a search with
 *   `leastGaps` reads ahead to reach this goal.
 *
 * Cost per search, for n objects and E contour events and spans that can
 * meet [fromY, toY]: O((n + E) log (n + E)) for the order, the heap, the
 * merges and the envelopes. The projection budget below limits repeated
 * reads of the same spans to O(n + E) in total. Null when an extent
 * is not finite (the search then tests every top).
 */
function clearRefusalCover(
  scope: PreparedFloatWrap,
  probeH: number,
  paraXLeft: number,
  paraXRight: number,
  columnXLeftPt: number,
  columnXRightPt: number,
  reference: LineFloatReference,
  span: Readonly<{ left: ExactRational; right: ExactRational }>,
  fromY: number,
  toY: number,
  leastGaps: boolean,
  schedule: SweepSchedule,
  work: ClearSearchWork,
): ClearRefusalCover | null {
  if (!Number.isFinite(probeH)) return null;
  const exactLeft = unreducedExactFromNumber(paraXLeft);
  const exactRight = unreducedExactFromNumber(paraXRight);
  type Pending = { peakReads?: number; stream: ObjectPieceStream; role: 'column' | 'band' | 'outside' };
  // Rectangles and topAndBottom objects (one piece each), and contours not
  // yet started, in the order of where their pieces start.
  const flat: Pending[] = [];
  const unstarted: Pending[] = [];
  for (const float of scope.floats) {
    const { rect } = float;
    if (!Number.isFinite(rect.yTop) || !Number.isFinite(rect.yBottom)) return null;
    work.coverPassCount += 1;
    // No top in [fromY, toY] has a band that meets the object.
    if (rect.yBottom < fromY) continue;
    const lower = bandReachLowerBound(rect.yTop, probeH);
    if (lower.lo > toY) continue;
    if (rect.mode === 'topAndBottom') {
      if (!floatOverlapsColumnX(rect as FloatRect, columnXLeftPt, columnXRightPt)) continue;
      const domain: TopInterval = { ...lower, hi: rect.yBottom, hiClosed: false };
      const stream: ObjectPieceStream = {
        next: [domain.lo, domain.loClosed ? 0 : 1],
        take: () => {
          stream.next = null;
          return [{ domain, intervals: [] }];
        },
        advance: () => false,
      };
      flat.push({ stream, role: 'column' });
      continue;
    }
    const role = lineObjectRole(scope, rect, paraXLeft, paraXRight, columnXLeftPt, columnXRightPt);
    if (role === null || (role === 'outside' && !leastGaps)) continue;
    (float.polygon ? unstarted : flat).push({
      stream: objectPieceStream(
        float, probeH, paraXLeft, paraXRight, reference, role === 'outside', schedule, lower, fromY, toY, work),
      role,
    });
  }
  const byStart = (one: Pending, other: Pending): number => compareTopKeys(one.stream.next!, other.stream.next!);
  sortedCounting(flat, byStart, work);
  sortedCounting(unstarted, byStart, work);
  let flatIndex = 0;
  let unstartedIndex = 0;
  // The started contours with a step left, as a heap on where it starts.
  const started: Pending[] = [];
  const before = (one: Pending, other: Pending): boolean => {
    work.coverHeapOperationCount += 1;
    return byStart(one, other) < 0;
  };
  const sink = (from: number): void => {
    let index = from;
    for (;;) {
      let least = index;
      for (const child of [2 * index + 1, 2 * index + 2]) {
        if (child < started.length && before(started[child]!, started[least]!)) least = child;
      }
      if (least === index) return;
      [started[index], started[least]] = [started[least]!, started[index]!];
      index = least;
    }
  };
  const push = (entry: Pending): void => {
    let index = started.push(entry) - 1;
    while (index > 0) {
      const parent = (index - 1) >>> 1;
      if (!before(started[index]!, started[parent]!)) break;
      [started[index], started[parent]] = [started[parent]!, started[index]!];
      index = parent;
    }
  };
  /** Put the first started contour back where its `next` belongs, or drop it. */
  const settleFirst = (): void => {
    if (started[0]!.stream.next === null) {
      const last = started.pop()!;
      if (started.length === 0) return;
      started[0] = last;
    }
    sink(0);
  };
  // Tops refused whatever else stands on the band: disjoint, in top order.
  const refused = orderedIntervals<TopInterval>(() => { work.coverTreeOperationCount += 1; });
  // Tops refused by a least width, known only below `knownBelow`.
  let narrow: TopInterval[] = [];
  // The last of `intervals` (disjoint, in top order) starting at or below `y`.
  const lastStartingAtOrBelow = (intervals: readonly TopInterval[], y: number): number => {
    let low = 0;
    let high = intervals.length;
    while (low < high) {
      work.coverPassCount += 1;
      const middle = (low + high) >>> 1;
      if (intervals[middle]!.lo <= y) low = middle + 1;
      else high = middle;
    }
    return low - 1;
  };
  const holds = (interval: TopInterval | undefined, y: number): boolean => interval !== undefined
    && (y > interval.lo || interval.loClosed) && (y < interval.hi || (interval.hiClosed && y === interval.hi));
  /** Each interval joined pays for one tree removal at most. */
  const refuse = (interval: TopInterval): void => {
    if (!topIntervalHoldsTops(interval)) return;
    // Whether `other`, starting no earlier than `one`, starts within or right at its end.
    const touches = (one: TopInterval, other: TopInterval): boolean =>
      other.lo < one.hi || (other.lo === one.hi && (other.loClosed || one.hiClosed));
    const merged = { ...interval };
    const absorb = (joined: TopInterval): void => {
      work.coverPassCount += 1;
      if (joined.lo < merged.lo) {
        merged.lo = joined.lo;
        merged.loClosed = joined.loClosed;
      } else if (joined.lo === merged.lo) {
        merged.loClosed = merged.loClosed || joined.loClosed;
      }
      if (joined.hi > merged.hi) {
        merged.hi = joined.hi;
        merged.hiClosed = joined.hiClosed;
      } else if (joined.hi === merged.hi) {
        merged.hiClosed = merged.hiClosed || joined.hiClosed;
      }
    };
    // The last interval starting at or below the new one joins it when it
    // reaches its start; those starting later, while the union reaches them.
    const previous = refused.find(interval.lo);
    if (previous && touches(previous, interval)) {
      absorb(previous);
      if (merged.hi === previous.hi && merged.hiClosed === previous.hiClosed
        && merged.loClosed === previous.loClosed) return;
    }
    for (;;) {
      const next = refused.find(merged.lo, true);
      if (!next || !touches(merged, next)) break;
      absorb(next);
      refused.remove(next.lo);
    }
    refused.put(merged);
  };
  /** The end of the stretch of refused tops (not by a least width) that
   * `y` stands in; `y` when it is not refused. */
  const refusedThrough = (y: number): number => {
    const interval = refused.find(y);
    return holds(interval, y) ? interval!.hi : y;
  };
  // Boundaries on the left of the cleared gap (greatest wins) and, negated,
  // on its right (least wins).
  let leftBounds: GapBoundPiece[] = [];
  let rightBounds: GapBoundPiece[] = [];
  const everywhere: TopInterval = {
    lo: Number.NEGATIVE_INFINITY, loClosed: false, hi: Number.POSITIVE_INFINITY, hiClosed: false,
  };
  // The column edges bound the gap where no object does: an unbounded one
  // leaves the band's own edge (`firstUsableFreeGap`).
  const columnLeft: GapBoundPiece = { ...everywhere, source: { fn: constantAffine(unreducedExactFromNumber(
    Number.isFinite(columnXLeftPt) ? Math.min(columnXLeftPt, paraXLeft) : paraXLeft)), leastGapPt: 0, rank: 0 } };
  const columnRight: GapBoundPiece = { ...everywhere, source: { fn: negateAffine(constantAffine(unreducedExactFromNumber(
    Number.isFinite(columnXRightPt) ? Math.max(columnXRightPt, paraXRight) : paraXRight))), leastGapPt: 0, rank: 0 } };
  const bound = (
    pieces: GapBoundPiece[], domains: readonly TopInterval[], boundaries: readonly ExactAffine[],
    leastGapPt: number, rank: number, negated: boolean,
  ): void => {
    for (const boundary of boundaries) {
      const source: GapBoundSource = { fn: negated ? negateAffine(boundary) : boundary, leastGapPt, rank };
      for (const domain of domains) pieces.push({ ...domain, source });
    }
  };
  // A tall band can read many of the same spans on successive slabs.
  // Charge those reads to the doubling schedule, and bound their sum by
  // the objects, events traversed and one maximal projection per contour.
  // Once exhausted, leave the remaining candidates to the plain walk.
  let projectionReads = 0;
  let allowance = scope.floats.length;
  let exhausted = false;
  let taken = 0;
  const take = (entry: Pending): void => {
    work.activeFloatVisitCount += 1;
    taken += 1;
    for (const { domain, intervals } of entry.stream.take()) {
      if (entry.role === 'column') {
        refuse(domain);
        continue;
      }
      for (const interval of intervals) {
        if (entry.role === 'outside') {
          // `firstUsableFreeGap`: an object outside the band bounds the gap
          // at the band edge it lies beyond, whatever its width.
          bound(leftBounds, topsOutside(domain, anySideTops(interval.rights, exactLeft, false, domain, work)),
            interval.rights, interval.rightLeastGapPt, 0, false);
          bound(rightBounds, topsOutside(domain, anySideTops(interval.lefts, exactRight, true, domain, work)),
            interval.lefts, interval.leftLeastGapPt, 0, true);
          continue;
        }
        const positive = positiveWidthTops(interval, domain, work);
        if (positive.length === 0) continue;
        // Wholly left of the span (right edge at or before its left end),
        // wholly right of it, or overlapping it.
        const leftOfSpan = topsOutside(domain, anySideTops(interval.rights, span.left, false, domain, work));
        const rightOfSpan = topsOutside(domain, anySideTops(interval.lefts, span.right, true, domain, work));
        for (const tops of intersectTopLists(
          positive, topsOutside(domain, mergeTopIntervals([...leftOfSpan, ...rightOfSpan], work)))) refuse(tops);
        if (!leastGaps) continue;
        bound(leftBounds, intersectTopLists(positive, leftOfSpan),
          interval.rights, interval.rightLeastGapPt, 0, false);
        bound(rightBounds, intersectTopLists(positive, rightOfSpan),
          interval.lefts, interval.leftLeastGapPt, 1, true);
      }
    }
  };
  const due = (entry: Pending | undefined, to: number): boolean =>
    entry !== undefined && compareTopKeys(entry.stream.next!, [to, 1]) <= 0;
  // The last top asked about (not past the stop): no top below it is
  // asked about unless it is known to be refused.
  let sought = fromY;
  /** Take the steps of `entry` that start at or below `to`, from the step
   * holding `sought` or the end of the refused stretch `sought` stands in. */
  const takeContour = (entry: Pending, to: number): void => {
    entry.stream.advance(refusedThrough(sought));
    while (entry.stream.next !== null && due(entry, to)) {
      const before = contourReadCount();
      take(entry);
      const reads = contourReadCount() - before;
      taken += reads;
      projectionReads += reads;
      const peak = entry.peakReads ?? 0;
      entry.peakReads = Math.max(peak, reads);
      allowance += 1 + entry.peakReads - peak;
      // Allow one event and one adjacent slab at each end of a span.
      if (projectionReads > 4 * allowance) {
        exhausted = true;
        return;
      }
      if (entry.stream.next !== null) entry.stream.advance(refusedThrough(sought));
    }
  };
  /** Take every piece that starts at or below `to`. */
  const takeDue = (to: number): void => {
    while (due(flat[flatIndex], to)) take(flat[flatIndex++]!);
    while (due(started[0], to)) {
      takeContour(started[0]!, to);
      if (exhausted) return;
      settleFirst();
    }
    while (due(unstarted[unstartedIndex], to)) {
      const entry = unstarted[unstartedIndex++]!;
      takeContour(entry, to);
      if (exhausted) return;
      if (entry.stream.next !== null) push(entry);
    }
  };
  /** Where the first piece not taken yet starts. */
  const ahead = (): TopKey | null => {
    let first: TopKey | null = null;
    for (const entry of [flat[flatIndex], started[0], unstarted[unstartedIndex]]) {
      if (entry !== undefined && (first === null || compareTopKeys(entry.stream.next!, first) < 0)) first = entry.stream.next!;
    }
    return first;
  };
  // No top below it is asked about again.
  let floor = fromY;
  // Every piece starting at or below it was taken.
  let reached = Number.NEGATIVE_INFINITY;
  // Below this position every piece was taken when the least-width
  // refusals were last computed: they are known there and nowhere else.
  let knownBelow: TopKey = [Number.NEGATIVE_INFINITY, 0];
  // How much work (pieces and projection reads) is to be done before those refusals are computed
  // again: twice as many as the last time.
  let goal = 0;
  const extend = (asked: number): void => {
    const need = Math.min(asked, toY);
    if (exhausted || !(need > reached)) return;
    reached = need;
    sought = need;
    takeDue(need);
    if (exhausted || !leastGaps || compareTopKeys([need, 1], knownBelow) < 0) return;
    // Read ahead, in top order and up to the stop, to twice the work of
    // the last computation.
    for (let first = ahead(); taken < goal && first !== null && first[0] <= toY; first = ahead()) {
      reached = Math.max(reached, first[0]);
      takeDue(first[0]);
      if (exhausted) return;
    }
    const first = ahead();
    goal = 2 * taken;
    knownBelow = first === null || first[0] > toY ? [Number.POSITIVE_INFINITY, 1] : first;
    const known: TopInterval = {
      lo: Number.NEGATIVE_INFINITY, loClosed: false, hi: knownBelow[0], hiClosed: knownBelow[1] === 1,
    };
    const live = (interval: TopInterval): boolean => interval.hi >= floor;
    work.coverPassCount += leftBounds.length + rightBounds.length;
    leftBounds = leftBounds.filter(live);
    rightBounds = rightBounds.filter(live);
    const found: TopInterval[] = [];
    sweepTopIntervals(
      gapBoundEnvelope([columnLeft, ...leftBounds], work), gapBoundEnvelope([columnRight, ...rightBounds], work),
      (domain, left, right) => {
        work.coverPassCount += 1;
        if (left === null || right === null) return;
        const leastGapPt = Math.max(left.source.leastGapPt, right.source.leastGapPt);
        if (!(leastGapPt > 0) || !Number.isFinite(leastGapPt)) return;
        // The gap's width: its right boundary less its left one.
        const tops = affineSideTops(
          subtractAffine(negateAffine(right.source.fn), left.source.fn),
          unreducedExactFromNumber(leastGapPt), true, domain);
        const kept = tops && intersectTopIntervals(tops, known);
        if (kept) found.push(kept);
      });
    // In top order already: the sweep visits disjoint sets of tops in order.
    narrow = mergeTopIntervals(found, work);
  };
  const refuses = (y: number): boolean =>
    holds(refused.find(y), y) || holds(narrow[lastStartingAtOrBelow(narrow, y)], y);
  /** The end of the stretch of refused tops above `y`: every top in
   * (y, end) is refused. */
  // Questions move monotonically. Every open stretch already proved
  // remains refused: later pieces cannot change the known least widths
  // below their starts. Resume there, rechecking the endpoint itself.
  let certifiedEnd = Number.NEGATIVE_INFINITY;
  const stretchEnd = (y: number): number => {
    let end = Math.max(y, certifiedEnd);
    for (;;) {
      const candidates = [refused.find(end), narrow[lastStartingAtOrBelow(narrow, end)]]
        .filter((interval): interval is TopInterval => interval !== undefined && interval.hi > end);
      if (candidates.length === 0 || (end > y && !refuses(end))) {
        certifiedEnd = end;
        return end;
      }
      end = Math.max(...candidates.map(({ hi }) => hi));
    }
  };
  return {
    refuses: (y) => {
      extend(y);
      return !exhausted && refuses(y);
    },
    until: (y, limit) => {
      floor = y;
      extend(y);
      if (exhausted) return y;
      let end = stretchEnd(y);
      // The pieces starting within the stretch may carry it on.
      while (end > y && end < toY && end < limit && end > reached) {
        extend(end);
        if (exhausted) return y;
        end = stretchEnd(y);
      }
      return end;
    },
  };
}

/** Where the contours of a search take line steps
 * (WORD_TIGHT_WRAP_LINE_STEP_ADVANCE, WORD_THROUGH_WRAP_LINE_STEP_ADVANCE),
 * answered in O(log n) per query from the contours in top order: the same
 * answers as `bandMeetsTightPolygon` and `lowestMetTightBottom`. */
interface LineSteppingIndex {
  /** `lowestMetTightBottom` of the band at `y`. */
  lowestMetBottom(y: number): number | null;
  /** Whether a contour's block extent holds the tops just above `y`. */
  holdsAbove(y: number): boolean;
  /** The first structural event above `y` at which a contour's block
   * extent starts (its top less the probe, rounded up), or +Infinity. No
   * top in (y, onsetAfter(y)) enters a contour that does not hold the tops
   * just above `y`. */
  onsetAfter(y: number): number;
}

interface SteppingOrder {
  next: number;
  nextLower: number;
  readonly contours: Array<{ lo: number; loClosed: boolean }>;
  readonly touched: Map<number, number>;
  readonly greatestBottom: number[];
}
const steppingOrders = new WeakMap<PreparedFloatWrap, Map<string, SteppingOrder>>();

/** The line-stepping index of `scope` for a positive finite probe: the
 * contours `lowestMetTightBottom` admits (square mode, tight, or through
 * when enabled, overlapping the band), each as the tops whose band
 * strictly meets its block extent, plus its touched edges
 * (`tightEdgeTouch`). Sorted by lower bound with a running greatest
 * bottom: a contour holds `y` exactly when the greatest bottom of those
 * starting below `y` is above it. Extend in the active set's top order:
 * subtracting a common probe and rounding up preserves order, with closed
 * bounds before open ones on ties. Earlier cursors seek the same prefix. */
function lineSteppingIndex(
  scope: PreparedFloatWrap,
  probeH: number,
  paraXLeft: number,
  paraXRight: number,
  stepThroughPolygons: boolean,
  toY: number,
  work: ClearSearchWork,
): LineSteppingIndex | null {
  const order = floatTopOrders.get(scope);
  if (!order) return null;
  let cache = steppingOrders.get(scope);
  if (!cache) {
    cache = new Map();
    steppingOrders.set(scope, cache);
  }
  const key = [probeH, paraXLeft, paraXRight, stepThroughPolygons].join(',');
  let index = cache.get(key);
  if (!index) {
    index = { next: 0, nextLower: Number.NEGATIVE_INFINITY, contours: [], touched: new Map(), greatestBottom: [] };
    cache.set(key, index);
  }
  const { contours, touched, greatestBottom } = index;
  const touch = (y: number, bottom: number): void => {
    touched.set(y, Math.max(touched.get(y) ?? Number.NEGATIVE_INFINITY, bottom));
  };
  while (index.nextLower <= toY && index.next < order.length) {
    work.scheduleOperationCount += 1;
    const { rect, polygon } = scope.floats[order[index.next]!]!;
    if (!polygon || rect.mode !== 'square' || (polygon.kind !== 'tight' && !stepThroughPolygons)
      || !floatOverlapsColumnX(rect as FloatRect, paraXLeft, paraXRight)) {
      index.next += 1;
      continue;
    }
    if (!Number.isFinite(rect.yTop) || !Number.isFinite(rect.yBottom)) return null;
    const lower = bandReachLowerBound(rect.yTop, probeH);
    if (lower.lo > toY) {
      index.nextLower = lower.lo;
      break;
    }
    index.next += 1;
    work.steppingEntryCount += 1;
    work.scheduleOperationCount += 1;
    contours.push(lower);
    greatestBottom.push(Math.max(greatestBottom.at(-1) ?? Number.NEGATIVE_INFINITY, rect.yBottom));
    if (polygon.kind !== 'tight') continue;
    touch(rect.yBottom, rect.yBottom);
    // A band ending exactly on the top: its top is the lower bound itself.
    if (rect.topEdgeInclusiveFromYPt !== undefined && !lower.loClosed && Number.isFinite(lower.lo)
      && lower.lo >= rect.topEdgeInclusiveFromYPt) touch(lower.lo, rect.yBottom);
  }
  // The greatest bottom of the contours whose lower bound admits `y`
  // (`inclusive`: also those starting exactly at `y`, which hold the tops
  // just above it).
  const bottomOfStarted = (y: number, inclusive: boolean): number => {
    let low = 0;
    let high = contours.length;
    while (low < high) {
      work.scheduleOperationCount += 1;
      const middle = (low + high) >>> 1;
      const contour = contours[middle]!;
      if (contour.lo < y || (contour.lo === y && (inclusive || contour.loClosed))) low = middle + 1;
      else high = middle;
    }
    return low > 0 ? greatestBottom[low - 1]! : Number.NEGATIVE_INFINITY;
  };
  return {
    lowestMetBottom: (y) => {
      const held = bottomOfStarted(y, false);
      const lowest = Math.max(held > y ? held : Number.NEGATIVE_INFINITY, touched.get(y) ?? Number.NEGATIVE_INFINITY);
      return lowest === Number.NEGATIVE_INFINITY ? null : lowest;
    },
    holdsAbove: (y) => bottomOfStarted(y, true) > y,
    onsetAfter: (y) => {
      let low = 0;
      let high = contours.length;
      while (low < high) {
        work.scheduleOperationCount += 1;
        const middle = (low + high) >>> 1;
        if (contours[middle]!.lo <= y) low = middle + 1;
        else high = middle;
      }
      return low < contours.length ? contours[low]!.lo : Number.POSITIVE_INFINITY;
    },
  };
}

/** The first line-grid position (`lineGridAfter` from `originY`) at or
 * after `y`, reached from the grid position `from` in `steps` line steps,
 * or null when `from` is not on the grid or more than `budget` steps
 * separate them. The positions are the same sums `lineGridAfter` forms. */
function gridAtOrAfter(
  originY: number,
  pitchPt: number,
  from: number,
  y: number,
  budget: number,
): { y: number; steps: number } | null {
  const at = (k: number): number => originY + k * pitchPt;
  const start = Math.round((from - originY) / pitchPt);
  if (at(start) !== from) return null;
  let k = Math.max(start + 1, Math.ceil((y - originY) / pitchPt));
  while (at(k) < y) k += 1;
  while (k > start + 1 && at(k - 1) >= y) k -= 1;
  const steps = k - start;
  return steps <= budget ? { y: at(k), steps } : null;
}

/** Caller test of a candidate window beyond its width requirement (the
 * window as `lineWindowAtY` would return it). Used for a numbered first line,
 * whose body start depends on the window (WORD_NUMBERED_FIRST_LINE_GAP_FIT). */
export type LineWindowAdmission = (
  window: Readonly<{ topY: number; xOffset: number; maxWidth: number }>,
) => boolean;

/** The line window a free gap yields: the binary64 start rounded up into the
 * gap and the width rounded down, both contained in the exact gap clipped to
 * the paragraph band. */
function gapLineWindow(
  best: Readonly<{ l: ExactRational; r: ExactRational }>,
  topY: number,
  paraXLeft: number,
  paraXRight: number,
): { topY: number; xOffset: number; maxWidth: number } {
  const zero: ExactRational = { numerator: 0n, denominator: 1n };
  const xOffsetCandidate = subtractUnreducedExact(
    best.l,
    unreducedExactFromNumber(paraXLeft),
  );
  const xOffset = compareExactRational(xOffsetCandidate, zero) > 0
    ? xOffsetCandidate
    : zero;
  const exactParagraphLeft = unreducedExactFromNumber(paraXLeft);
  let xOffsetNumber = exactRationalToNumberUp(xOffset);
  let returnedStartNumber = paraXLeft + xOffsetNumber;
  let returnedStart = unreducedExactFromNumber(returnedStartNumber);
  if (compareExactRational(returnedStart, best.l) < 0) {
    const targetStartNumber = exactRationalToNumberUp(best.l);
    xOffsetNumber = exactRationalToNumberUp(subtractUnreducedExact(
      unreducedExactFromNumber(targetStartNumber),
      exactParagraphLeft,
    ));
    returnedStartNumber = paraXLeft + xOffsetNumber;
    returnedStart = unreducedExactFromNumber(returnedStartNumber);
  }
  if (compareExactRational(returnedStart, best.l) < 0) {
    throw new Error('Exact float window could not represent a contained start');
  }
  const exactParagraphRight = unreducedExactFromNumber(paraXRight);
  const exactAvailableEnd =
    compareExactRational(best.r, exactParagraphRight) <= 0
      ? best.r
      : exactParagraphRight;
  const returnedEndNumber = exactRationalToNumberDown(exactAvailableEnd);
  const availableWidth = subtractUnreducedExact(
    unreducedExactFromNumber(returnedEndNumber),
    returnedStart,
  );
  const nonnegativeWidth = compareExactRational(availableWidth, zero) > 0
    ? availableWidth
    : zero;
  const maxWidthNumber = exactRationalToNumberDown(nonnegativeWidth);
  const reconstructedEnd = unreducedExactFromNumber(
    returnedStartNumber + maxWidthNumber,
  );
  if (compareExactRational(reconstructedEnd, exactAvailableEnd) > 0) {
    throw new Error('Exact float window could not represent a contained end');
  }
  return {
    topY,
    xOffset: xOffsetNumber,
    maxWidth: maxWidthNumber,
  };
}

/**
 * Left edge of the first free horizontal gap of the band [topY, topY + probeH]
 * between `leftPt` and `rightPt`, around the square/tight/through exclusions of
 * `floats`, or null when the band is fully blocked (including by a
 * topAndBottom object). Gaps narrower than MIN_LINE_GAP are slivers.
 *
 * Used by WORD_MODE14_COLUMN_LINE_START_ORIGIN: in compatibility mode 14 a
 * column-relative horizontal offset is measured from this edge.
 */
export function firstFreeGapLeftPt(
  floats: readonly FloatRect[],
  topY: number,
  probeH: number,
  leftPt: number,
  rightPt: number,
): number | null {
  const prepared = prepareFloatWrap(floats);
  const exactTop = unreducedExactFromNumber(topY);
  const exactBottom = addUnreducedExact(exactTop, unreducedExactFromNumber(probeH));
  const reference: LineFloatReference = { xLeftPt: leftPt, xRightPt: rightPt, readingDirection: 'ltr' };
  const blocked: ExactAttributedGap[] = [];
  for (const float of prepared.floats) {
    const { rect } = float;
    if (compareExactRational(exactBottom, unreducedExactFromNumber(rect.yTop)) <= 0
      || compareExactRational(exactTop, unreducedExactFromNumber(rect.yBottom)) >= 0) continue;
    if (!floatOverlapsColumnX(rect as FloatRect, leftPt, rightPt)) continue;
    if (rect.mode === 'topAndBottom') return null;
    blocked.push(...floatBlockedIntervals(float, topY, probeH, leftPt, rightPt, reference));
  }
  let cursor = unreducedExactFromNumber(leftPt);
  const exactRight = unreducedExactFromNumber(rightPt);
  const minimum = unreducedExactFromNumber(MIN_LINE_GAP);
  for (const interval of mergeAttributedIntervals(blocked)) {
    if (compareExactRational(interval.r, cursor) <= 0) continue;
    const gapRight = compareExactRational(interval.l, exactRight) < 0 ? interval.l : exactRight;
    if (compareExactRational(subtractUnreducedExact(gapRight, cursor), minimum) >= 0) {
      return exactRationalToNumberUp(cursor);
    }
    cursor = interval.r;
    if (compareExactRational(cursor, exactRight) >= 0) return null;
  }
  return compareExactRational(subtractUnreducedExact(exactRight, cursor), minimum) >= 0
    ? exactRationalToNumberUp(cursor)
    : null;
}

interface AffineBoundary {
  readonly exact: Readonly<{
    slope: ExactRational;
    intercept: ExactRational;
  }>;
  readonly square: boolean;
  /** FloatRect.leastBoundedGapPt of the object this boundary belongs to;
   * an envelope takes the largest of its candidates' (it only adds sweep
   * candidates, which lineWindowAtY then decides). */
  readonly leastGapPt?: number;
}

interface AffineBlockedInterval {
  readonly left: AffineBoundary;
  readonly right: AffineBoundary;
}

export interface LineFloatSweepDiagnostics {
  readonly compiledIntersectionCount: number;
  readonly compiledContourSpanCount: number;
  readonly compileOrderComparisonCount: number;
  /** Edge-slot reads for complete vertex scans plus local intersection updates: O(V² + K). */
  readonly compilePairMembershipVisitCount: number;
  readonly structuralEventCount: number;
  readonly localRootCandidateCount: number;
  readonly localRootEventCount: number;
  readonly evaluatedYCount: number;
  /** Objects read by a hinted (clearing break) search: those handed to its
   *  per-candidate scans (the active sets of `activeFloats`) and, with
   *  cleared edges, each piece `clearRefusalCover` takes. Zero for an
   *  ordinary query, which reads the whole preparation. */
  readonly activeFloatVisitCount: number;
  /** Contour spans and span-index nodes the query read
   *  (`contourReadCount`), its cover's included. */
  readonly contourReadCount: number;
  /** Comparisons in the heap of a clearing break's cover. */
  readonly coverHeapOperationCount: number;
  /** Comparisons in the sorts of a clearing break's cover. */
  readonly coverSortComparisonCount: number;
  /** Items the cover passes over: objects filtered, binary-search steps,
   *  intervals merged, and the pieces and sweep visits of each envelope level. */
  readonly coverPassCount: number;
  /** Node visits and rotations in the ordered refusal union. */
  readonly coverTreeOperationCount: number;
  /** Scope, event, active-set and line-step index visits and comparisons. */
  readonly scheduleOperationCount: number;
  /** Subcounts of schedule work: exact event reads, stepping entries and horizontal scans. */
  readonly scheduleEventReadCount: number;
  readonly steppingEntryCount: number;
  readonly scopeVisitCount: number;
}

interface MutableLineFloatSweepDiagnostics {
  compiledIntersectionCount: number;
  compiledContourSpanCount: number;
  compileOrderComparisonCount: number;
  compilePairMembershipVisitCount: number;
  structuralEventCount: number;
  localRootCandidateCount: number;
  localRootEventCount: number;
  evaluatedYCount: number;
  activeFloatVisitCount: number;
  contourReadCount: number;
  coverHeapOperationCount: number;
  coverSortComparisonCount: number;
  coverPassCount: number;
  coverTreeOperationCount: number;
  scheduleOperationCount: number;
  scheduleEventReadCount: number;
  steppingEntryCount: number;
  scopeVisitCount: number;
}

function emptyLineFloatSweepDiagnostics(): MutableLineFloatSweepDiagnostics {
  return {
    compiledIntersectionCount: 0,
    compiledContourSpanCount: 0,
    compileOrderComparisonCount: 0,
    compilePairMembershipVisitCount: 0,
    structuralEventCount: 0,
    localRootCandidateCount: 0,
    localRootEventCount: 0,
    evaluatedYCount: 0,
    activeFloatVisitCount: 0,
    contourReadCount: 0,
    coverHeapOperationCount: 0,
    coverSortComparisonCount: 0,
    coverPassCount: 0,
    coverTreeOperationCount: 0,
    scheduleOperationCount: 0,
    scheduleEventReadCount: 0,
    steppingEntryCount: 0,
    scopeVisitCount: 0,
  };
}

function exactAffineValueAt(boundary: AffineBoundary, y: number): ExactRational {
  return addUnreducedExact(
    multiplyUnreducedExact(boundary.exact.slope, unreducedExactFromNumber(y)),
    boundary.exact.intercept,
  );
}

function sameAffine(left: AffineBoundary, right: AffineBoundary): boolean {
  return compareExactRational(left.exact.slope, right.exact.slope) === 0
    && compareExactRational(left.exact.intercept, right.exact.intercept) === 0;
}

function compareAtRight(left: AffineBoundary, right: AffineBoundary, y: number): number {
  return compareExactRational(
    exactAffineValueAt(left, y),
    exactAffineValueAt(right, y),
  ) || compareExactRational(left.exact.slope, right.exact.slope);
}

function exactAffineRoot(
  left: AffineBoundary['exact'],
  right: AffineBoundary['exact'],
  delta: number,
): ExactRational | null {
  const slope = subtractUnreducedExact(left.slope, right.slope);
  if (slope.numerator === 0n) return null;
  const intercept = subtractUnreducedExact(left.intercept, right.intercept);
  return divideUnreducedExact(
    subtractUnreducedExact(unreducedExactFromNumber(delta), intercept),
    slope,
  );
}

function appendLocalRoot(
  roots: number[],
  root: ExactRational | null,
  lower: number,
  upper: number,
  diagnostics: MutableLineFloatSweepDiagnostics | null,
): void {
  if (root === null
    || compareExactRational(root, unreducedExactFromNumber(lower)) <= 0
    || compareExactRational(root, unreducedExactFromNumber(upper)) >= 0) return;
  roots.push(exactRationalToNumberUp(root));
  if (diagnostics) diagnostics.localRootCandidateCount += 1;
}

function selectEnvelope(
  candidates: readonly AffineBoundary[],
  kind: 'min' | 'max',
  lower: number,
  upper: number,
  roots: number[],
  diagnostics: MutableLineFloatSweepDiagnostics | null,
): AffineBoundary {
  let winner = candidates[0]!;
  for (const candidate of candidates.slice(1)) {
    const comparison = compareAtRight(candidate, winner, lower);
    if ((kind === 'min' && comparison < 0) || (kind === 'max' && comparison > 0)) {
      winner = candidate;
    }
  }
  let square = winner.square;
  for (const candidate of candidates) {
    if (candidate === winner) continue;
    if (sameAffine(candidate, winner)) {
      square = square && candidate.square;
      continue;
    }
    const canTakeOver = kind === 'min'
      ? compareExactRational(candidate.exact.slope, winner.exact.slope) < 0
      : compareExactRational(candidate.exact.slope, winner.exact.slope) > 0;
    if (canTakeOver) {
      appendLocalRoot(
        roots,
        exactAffineRoot(candidate.exact, winner.exact, 0),
        lower,
        upper,
        diagnostics,
      );
    }
  }
  const leastGapPt = Math.max(0, ...candidates.map((candidate) => candidate.leastGapPt ?? 0));
  return { exact: winner.exact, square, ...(leastGapPt > 0 ? { leastGapPt } : {}) };
}

function constantBoundary(value: number, square = false): AffineBoundary {
  return {
    exact: {
      slope: { numerator: 0n, denominator: 1n },
      intercept: unreducedExactFromNumber(value),
    },
    square,
  };
}

function objectAffineIntervals(
  prepared: PreparedFloatRect,
  probeH: number,
  lower: number,
  upper: number,
  paragraphLeftPt: number,
  paragraphRightPt: number,
  reference: LineFloatReference,
  roots: number[],
  diagnostics: MutableLineFloatSweepDiagnostics | null,
  /** The object lies outside the paragraph's band and only bounds a gap
   * with its own extent (floatBlockedIntervals). */
  ownExtent = false,
): AffineBlockedInterval[] {
  const { rect, polygon } = prepared;
  const least = rect.leastBoundedGapPt !== undefined && rect.leastBoundedGapPt > 0
    ? { leastGapPt: rect.leastBoundedGapPt } : {};
  const midpoint = exactBinary64Midpoint(lower, upper);
  const exactMidpoint = unreducedExactFromNumber(midpoint);
  const exactMidpointBottom = addUnreducedExact(
    exactMidpoint,
    unreducedExactFromNumber(probeH),
  );
  if (compareExactRational(
    exactMidpointBottom,
    unreducedExactFromNumber(rect.yTop),
  ) <= 0 || compareExactRational(
    exactMidpoint,
    unreducedExactFromNumber(rect.yBottom),
  ) >= 0) return [];
  let intervals: AffineBlockedInterval[] = polygon
    ? polygonBandExactIntervalFunctions(polygon, probeH, lower, upper)
      .map((interval) => ({
        left: { exact: interval.left, square: false, ...least },
        right: { exact: interval.right, square: false, ...least },
      }))
    : [{
        left: { ...constantBoundary(rect.xLeft, true), ...least },
        right: { ...constantBoundary(rect.xRight, true), ...least },
      }];
  if (intervals.length === 0) return [];
  const objectLeft = selectEnvelope(
    intervals.map((interval) => interval.left),
    'min', lower, upper, roots, diagnostics,
  );
  const objectRight = selectEnvelope(
    intervals.map((interval) => interval.right),
    'max', lower, upper, roots, diagnostics,
  );
  if (polygon?.kind === 'tight') intervals = [{ left: objectLeft, right: objectRight }];
  switch (ownExtent ? 'bothSides' : effectiveWrapSide(prepared, reference)) {
    case 'left': return [{
      left: objectLeft,
      right: constantBoundary(paragraphRightPt),
    }];
    case 'right': return [{
      left: constantBoundary(paragraphLeftPt),
      right: objectRight,
    }];
    case 'bothSides': return intervals;
  }
}

function mergeAffineIntervalsAtRight(
  intervals: readonly AffineBlockedInterval[],
  lower: number,
  upper: number,
  roots: number[],
  diagnostics: MutableLineFloatSweepDiagnostics | null,
): AffineBlockedInterval[] {
  const sorted = intervals.slice().sort((left, right) =>
    compareAtRight(left.left, right.left, lower)
    || compareAtRight(left.right, right.right, lower));
  for (let index = 0; index + 1 < sorted.length; index += 1) {
    appendLocalRoot(
      roots,
      exactAffineRoot(
        sorted[index]!.left.exact,
        sorted[index + 1]!.left.exact,
        0,
      ),
      lower,
      upper,
      diagnostics,
    );
  }
  const merged: AffineBlockedInterval[] = [];
  for (const interval of sorted) {
    const previous = merged.at(-1);
    if (!previous) {
      merged.push(interval);
      continue;
    }
    appendLocalRoot(
      roots,
      exactAffineRoot(interval.left.exact, previous.right.exact, 0),
      lower,
      upper,
      diagnostics,
    );
    const contact = compareAtRight(interval.left, previous.right, lower);
    if (contact > 0) {
      merged.push(interval);
      continue;
    }
    const right = selectEnvelope(
      [previous.right, interval.right],
      'max', lower, upper, roots, diagnostics,
    );
    const left = sameAffine(previous.left, interval.left)
      ? {
          exact: previous.left.exact,
          square: previous.left.square && interval.left.square,
          ...(Math.max(previous.left.leastGapPt ?? 0, interval.left.leastGapPt ?? 0) > 0
            ? { leastGapPt: Math.max(previous.left.leastGapPt ?? 0, interval.left.leastGapPt ?? 0) } : {}),
        }
      : previous.left;
    merged[merged.length - 1] = { left, right };
  }
  return merged;
}

/** The line tops in (lower, upper) at which a gap of the column that an
 * object with a least width bounds reaches that width, measured between the
 * objects (or column edges) that bound it. */
function appendPhysicalLeastGapRoots(
  lower: number,
  upper: number,
  probeH: number,
  prepared: PreparedFloatWrap,
  paraXLeft: number,
  paraXRight: number,
  columnXLeftPt: number,
  columnXRightPt: number,
  reference: LineFloatReference,
  roots: number[],
  diagnostics: MutableLineFloatSweepDiagnostics | null,
): void {
  if (!hasSquareLeastBoundedGap(prepared)) return;
  const leftPt = Number.isFinite(columnXLeftPt) ? Math.min(columnXLeftPt, paraXLeft) : paraXLeft;
  const rightPt = Number.isFinite(columnXRightPt) ? Math.max(columnXRightPt, paraXRight) : paraXRight;
  const intervals: AffineBlockedInterval[] = [];
  for (const float of prepared.floats) {
    const { rect } = float;
    if (rect.mode !== 'square') continue;
    if (!floatOverlapsColumnX(rect as FloatRect, leftPt, rightPt)) continue;
    intervals.push(...objectAffineIntervals(
      float, probeH, lower, upper, leftPt, rightPt, reference, roots, diagnostics,
      !floatOverlapsColumnX(rect as FloatRect, paraXLeft, paraXRight),
    ));
  }
  if (intervals.length === 0) return;
  const merged = mergeAffineIntervalsAtRight(intervals, lower, upper, roots, diagnostics);
  let gapLeft = constantBoundary(leftPt);
  const gapRoot = (left: AffineBoundary, right: AffineBoundary): void => {
    const leastGapPt = Math.max(left.leastGapPt ?? 0, right.leastGapPt ?? 0);
    if (leastGapPt <= 0) return;
    const slope = subtractUnreducedExact(right.exact.slope, left.exact.slope);
    const widthAtLower = addUnreducedExact(
      multiplyUnreducedExact(slope, unreducedExactFromNumber(lower)),
      subtractUnreducedExact(right.exact.intercept, left.exact.intercept),
    );
    if (compareExactRational(widthAtLower, unreducedExactFromNumber(leastGapPt)) < 0 && slope.numerator > 0n) {
      appendLocalRoot(roots, exactAffineRoot(right.exact, left.exact, leastGapPt), lower, upper, diagnostics);
    }
  };
  for (const interval of merged) {
    gapRoot(gapLeft, interval.left);
    gapLeft = interval.right;
  }
  gapRoot(gapLeft, constantBoundary(rightPt));
}

function nextLocalSweepEvent(
  lower: number,
  upper: number,
  probeH: number,
  paraXLeft: number,
  paraXRight: number,
  prepared: PreparedFloatWrap,
  columnXLeftPt: number,
  columnXRightPt: number,
  reference: LineFloatReference,
  polygonRequiredWidth: number,
  squareRequiredWidth: number,
  diagnostics: MutableLineFloatSweepDiagnostics | null,
  edgeXPts: readonly number[] = [],
): number | null {
  const midpoint = exactBinary64Midpoint(lower, upper);
  const exactMidpoint = unreducedExactFromNumber(midpoint);
  const exactMidpointBottom = addUnreducedExact(
    exactMidpoint,
    unreducedExactFromNumber(probeH),
  );
  if (prepared.floats.some(({ rect }) => rect.mode === 'topAndBottom'
    && floatOverlapsColumnX(rect as FloatRect, columnXLeftPt, columnXRightPt)
    && compareExactRational(
      exactMidpointBottom,
      unreducedExactFromNumber(rect.yTop),
    ) > 0
    && compareExactRational(
      exactMidpoint,
      unreducedExactFromNumber(rect.yBottom),
    ) < 0)) return null;
  const roots: number[] = [];
  // A least width (FloatRect.leastBoundedGapPt) is measured on the whole gap
  // between the objects of the column that bound it, as lineWindowAtY
  // measures it: the same obstacles, also those outside the paragraph's
  // indented band, give the candidates where such a gap reaches it.
  appendPhysicalLeastGapRoots(
    lower, upper, probeH, prepared, paraXLeft, paraXRight, columnXLeftPt, columnXRightPt,
    reference, roots, diagnostics,
  );
  const intervals: AffineBlockedInterval[] = [];
  for (const float of prepared.floats) {
    const { rect } = float;
    if (rect.mode !== 'square') continue;
    if (!floatOverlapsColumnX(rect as FloatRect, paraXLeft, paraXRight)) continue;
    intervals.push(...objectAffineIntervals(
      float, probeH, lower, upper, paraXLeft, paraXRight,
      reference, roots, diagnostics,
    ));
  }
  // Where an object's boundary crosses a caller's edge (LineSweepHints):
  // the windows that reach that edge change there.
  if (edgeXPts.length > 0) for (const interval of intervals) {
    for (const edge of edgeXPts) {
      for (const boundary of [interval.left, interval.right]) {
        appendLocalRoot(roots, exactAffineRoot(boundary.exact, constantBoundary(edge).exact, 0),
          lower, upper, diagnostics);
      }
    }
  }
  if (intervals.length === 0) return roots.length === 0 ? null : Math.min(...roots);
  const merged = mergeAffineIntervalsAtRight(
    intervals, lower, upper, roots, diagnostics,
  );
  const pageLeft = constantBoundary(paraXLeft);
  const pageRight = constantBoundary(paraXRight);
  const gaps: Array<{ exactWidth: AffineBoundary['exact'] }> = [];
  const appendGapRoot = (
    left: AffineBoundary,
    right: AffineBoundary,
    squareConstrained: boolean,
  ): void => {
    const exactWidth = {
      slope: subtractUnreducedExact(right.exact.slope, left.exact.slope),
      intercept: subtractUnreducedExact(right.exact.intercept, left.exact.intercept),
    };
    gaps.push({ exactWidth });
    const baseRequirement = Math.max(
      MIN_LINE_GAP,
      squareConstrained ? squareRequiredWidth : polygonRequiredWidth,
    );
    const widthAtLower = addUnreducedExact(
      multiplyUnreducedExact(exactWidth.slope, unreducedExactFromNumber(lower)),
      exactWidth.intercept,
    );
    // The width at which the gap opens for the text, and the larger width
    // an object bounding it may ask for (firstUsableFreeGap).
    const leastGapPt = Math.max(left.leastGapPt ?? 0, right.leastGapPt ?? 0);
    for (const requirement of leastGapPt > baseRequirement ? [baseRequirement, leastGapPt] : [baseRequirement]) {
      if (compareExactRational(
        widthAtLower,
        unreducedExactFromNumber(requirement),
      ) < 0 && exactWidth.slope.numerator > 0n) {
        appendLocalRoot(
          roots,
          exactAffineRoot(right.exact, left.exact, requirement),
          lower,
          upper,
          diagnostics,
        );
      }
    }
  };
  let gapLeft = pageLeft;
  for (const interval of merged) {
    appendGapRoot(
      gapLeft,
      interval.left,
      gapLeft.square || interval.left.square,
    );
    gapLeft = interval.right;
  }
  appendGapRoot(gapLeft, pageRight, gapLeft.square);
  let widestGap = gaps[0];
  for (const gap of gaps.slice(1)) {
    const comparison = compareExactRational(
      addUnreducedExact(
        multiplyUnreducedExact(gap.exactWidth.slope, unreducedExactFromNumber(lower)),
        gap.exactWidth.intercept,
      ),
      addUnreducedExact(
        multiplyUnreducedExact(
          widestGap!.exactWidth.slope,
          unreducedExactFromNumber(lower),
        ),
        widestGap!.exactWidth.intercept,
      ),
    ) || compareExactRational(gap.exactWidth.slope, widestGap!.exactWidth.slope);
    if (comparison > 0) widestGap = gap;
  }
  if (widestGap) {
    for (const gap of gaps) {
      if (gap === widestGap
        || compareExactRational(
          gap.exactWidth.slope,
          widestGap.exactWidth.slope,
        ) <= 0) continue;
      appendLocalRoot(
        roots,
        exactAffineRoot(gap.exactWidth, widestGap.exactWidth, 0),
        lower,
        upper,
        diagnostics,
      );
    }
  }
  if (roots.length === 0) return null;
  return Math.min(...roots);
}

// Look up recurring bands before scanning. Different indents with the
// same membership can also share the preparation and its event indexes.
const horizontalScopes = new WeakMap<PreparedFloatWrap, Map<string, PreparedFloatWrap>>();
const bandViews = new WeakMap<PreparedFloatWrap, Map<string, PreparedFloatWrap>>();

/**
 * The objects of `prepared` that a line search on the band [paraXLeft,
 * paraXRight] of the column [columnXLeftPt, columnXRightPt] reads, by the
 * solver's own horizontal gates (`floatOverlapsColumnX`): a topAndBottom
 * object of the column (`lineWindowAtY`, `nextLocalSweepEvent`), a square
 * object overlapping the band, and, where a least width is measured on the
 * whole gap (`hasLeastBoundedGap`), one overlapping the column or the band
 * (`lineWindowAtY`, `appendPhysicalLeastGapRoots`). Every other object
 * changes no window, no line step and no local root of the search, so its
 * Ys are no events of it. The view keeps the preparation's least-gap facts.
 */
function bandScopedPreparation(
  prepared: PreparedFloatWrap,
  paraXLeft: number,
  paraXRight: number,
  columnXLeftPt: number,
  columnXRightPt: number,
  work: MutableLineFloatSweepDiagnostics,
): PreparedFloatWrap {
  const bounds = [paraXLeft, paraXRight, columnXLeftPt, columnXRightPt].join(',');
  let scopes = horizontalScopes.get(prepared);
  if (!scopes) {
    scopes = new Map();
    horizontalScopes.set(prepared, scopes);
  }
  const known = scopes.get(bounds);
  if (known) return known;
  work.scopeVisitCount += prepared.floats.length;
  const leastGap = hasLeastBoundedGap(prepared);
  const squareLeastGap = hasSquareLeastBoundedGap(prepared);
  const gapLeftPt = Number.isFinite(columnXLeftPt) ? Math.min(columnXLeftPt, paraXLeft) : paraXLeft;
  const gapRightPt = Number.isFinite(columnXRightPt) ? Math.max(columnXRightPt, paraXRight) : paraXRight;
  work.scheduleOperationCount += prepared.floats.length;
  const indices: number[] = [];
  prepared.floats.forEach(({ rect }, index) => {
    if (rect.mode === 'topAndBottom'
      ? floatOverlapsColumnX(rect as FloatRect, columnXLeftPt, columnXRightPt)
      : floatOverlapsColumnX(rect as FloatRect, paraXLeft, paraXRight)
        || (leastGap && (floatOverlapsColumnX(rect as FloatRect, columnXLeftPt, columnXRightPt)
          || floatOverlapsColumnX(rect as FloatRect, gapLeftPt, gapRightPt)))) indices.push(index);
  });
  if (indices.length === prepared.floats.length) {
    scopes.set(bounds, prepared);
    return prepared;
  }
  let views = bandViews.get(prepared);
  if (!views) {
    views = new Map();
    bandViews.set(prepared, views);
  }
  const key = indices.join(',');
  const cached = views.get(key);
  if (cached) {
    scopes.set(bounds, cached);
    return cached;
  }
  const floats = indices.map((index) => prepared.floats[index]!);
  const scoped: PreparedFloatWrap = { floats };
  sweepEventCache.set(scoped, new Map());
  leastGapPreparations.set(scoped, leastGap);
  squareLeastGapPreparations.set(scoped, squareLeastGap);
  views.set(key, scoped);
  scopes.set(bounds, scoped);
  return scoped;
}

/** How far past a band's block extent an object still joins the active
 * set (`activeFloats`). Wider than every vertical tolerance of the band
 * tests (BAND_START_TOLERANCE_PT, exact edge touches); an extra object is
 * tested as usual and changes nothing. */
const ACTIVE_FLOAT_MARGIN_PT = 1;

const floatTopOrders = new WeakMap<PreparedFloatWrap, readonly number[]>();

/**
 * The objects of `prepared` a line search with nondecreasing candidate tops
 * needs: `view(floor, y)` holds, in their prepared order, every object whose
 * block extent can meet a band [t, t + probeH] for floor <= t <= y. Objects
 * join in top order and leave once they end above `floor`, so a search's
 * total work is the objects each candidate meets, not all of them each time.
 * The view keeps the preparation's least-gap facts (hasLeastBoundedGap,
 * hasSquareLeastBoundedGap): they are properties of the whole column, not of
 * the objects a band meets. A preparation with an unordered (NaN) block
 * extent is used whole.
 */
function activeFloats(
  prepared: PreparedFloatWrap,
  probeH: number,
  diagnostics: MutableLineFloatSweepDiagnostics | null,
): (floor: number, y: number) => PreparedFloatWrap {
  let order = floatTopOrders.get(prepared);
  if (Number.isNaN(probeH) || (!order && prepared.floats.some(({ rect }) =>
    Number.isNaN(rect.yTop) || Number.isNaN(rect.yBottom)))) {
    return () => {
      if (diagnostics) diagnostics.activeFloatVisitCount += prepared.floats.length;
      return prepared;
    };
  }
  if (!order) {
    order = Object.freeze(prepared.floats.map((_, index) => index)
      .sort((left, right) => {
        if (diagnostics) diagnostics.scheduleOperationCount += 1;
        return prepared.floats[left]!.rect.yTop - prepared.floats[right]!.rect.yTop;
      }));
    floatTopOrders.set(prepared, order);
  }
  const leastGap = hasLeastBoundedGap(prepared);
  const squareLeastGap = hasSquareLeastBoundedGap(prepared);
  let next = 0;
  let members: number[] = [];
  let view: PreparedFloatWrap | null = null;
  return (floor, y) => {
    let changed = false;
    // A band [t, t + probeH] spans either way from t (a negative probe
    // reaches above it), so both bounds take the band's whole extent.
    const reach = y + Math.max(probeH, 0) + ACTIVE_FLOAT_MARGIN_PT;
    while (next < order.length && prepared.floats[order[next]!]!.rect.yTop <= reach) {
      members.push(order[next]!);
      next += 1;
      changed = true;
    }
    const kept = members.filter((index) =>
      prepared.floats[index]!.rect.yBottom >= floor + Math.min(probeH, 0) - ACTIVE_FLOAT_MARGIN_PT);
    if (kept.length !== members.length) changed = true;
    members = kept;
    if (!view || changed) {
      members.sort((left, right) => {
        if (diagnostics) diagnostics.scheduleOperationCount += 1;
        return left - right;
      });
      view = { floats: members.map((index) => prepared.floats[index]!) };
      leastGapPreparations.set(view, leastGap);
      squareLeastGapPreparations.set(view, squareLeastGap);
    }
    if (diagnostics) diagnostics.activeFloatVisitCount += view.floats.length;
    return view;
  };
}

/** Resource limit on ordinary tight line steps per line query (library
 * policy, not an OOXML rule). Within it every grid position is tested; past
 * it, a step jumps to the first grid position below the tight polygons the
 * failed band meets (see `computePreparedLineFloatWindowCore`). */
const TIGHT_LINE_STEP_LIMIT = 20_000;

/** Upper bound on the magnitude of line-top Ys the float line search visits.
 * DrawingML positions and extents are ST_CoordinateUnqualified (ECMA-376
 * §20.1.10.19), bounded by ±27,273,042,316,900 EMU = ±(2^31 − 1) pt, and a
 * page-relative line or object Y is a sum of a few such terms, so 2^33 pt is
 * past every page. Beyond it the search stops (see the domain contract in
 * `computePreparedLineFloatWindowCore`). */
export const LINE_SEARCH_Y_LIMIT_PT = 2 ** 33;
/** Finest retry pitch: one twip, the smallest positive integer
 * ST_SignedTwipsMeasure (§17.18.81) a w:spacing/@w:line exact or atLeast
 * value can express. Finer pitches (universal measures, small auto
 * multiples) retry at this pitch. */
export const LINE_SEARCH_MIN_PITCH_PT = 0.05;
/** Coarsest retry pitch: 1,584 pt (22 in), Word's largest page height and
 * its largest exact/atLeast line spacing. A taller line cannot sit on any
 * page, so a finer retry cannot move it onto one. */
export const LINE_SEARCH_MAX_PITCH_PT = 1584;

/** The line-retry pitch for a line of height `probeH`, clamped to the search
 * domain, or null when the line has no positive finite height (no retries). */
export function lineSearchPitch(probeH: number): number | null {
  if (!(probeH > 0) || !Number.isFinite(probeH)) return null;
  return Math.min(Math.max(probeH, LINE_SEARCH_MIN_PITCH_PT), LINE_SEARCH_MAX_PITCH_PT);
}

/**
 * The first line-grid position strictly below `y`: `originY + k * pitchPt`
 * for the smallest integer k >= 1 whose binary64 value exceeds `y`.
 *
 * Domain (asserted): |originY|, |y| <= LINE_SEARCH_Y_LIMIT_PT and pitchPt in
 * [LINE_SEARCH_MIN_PITCH_PT, LINE_SEARCH_MAX_PITCH_PT]. There every relevant
 * index is below 2^40, so k and k * pitchPt are exact integers times a pitch
 * at least 2^14 ulps of any coordinate: grid values strictly increase with k
 * and are finite. The quotient estimate is then off by at most one, so each
 * correction loop runs at most twice (asserted).
 */
export function lineGridAfter(originY: number, pitchPt: number, y: number): number {
  if (!(Math.abs(originY) <= LINE_SEARCH_Y_LIMIT_PT && Math.abs(y) <= LINE_SEARCH_Y_LIMIT_PT
    && pitchPt >= LINE_SEARCH_MIN_PITCH_PT && pitchPt <= LINE_SEARCH_MAX_PITCH_PT)) {
    throw new RangeError('Line grid query outside the float line-search domain');
  }
  const at = (k: number): number => originY + k * pitchPt;
  let k = Math.max(1, Math.floor((y - originY) / pitchPt) + 1);
  let corrections = 0;
  while (at(k) <= y) {
    k += 1;
    corrections += 1;
  }
  while (k > 1 && at(k - 1) > y) {
    k -= 1;
    corrections += 1;
  }
  if (corrections > 2) throw new Error('Line grid estimate violated its one-step error bound');
  return at(k);
}

/**
 * Hot line query over immutable, acquisition-compiled float geometry.
 *
 * Polygon vertices/intersections and rectangle edges form finite structural
 * top-Y slabs. Inside one slab, the compiled active contour pairs yield affine
 * boundaries. The local queue retains only current extrema, adjacent merged
 * boundaries, per-gap threshold roots, and roots where another
 * adjacent-boundary gap overtakes the current widest gap. A `largest` side is
 * invariant across these slabs because §20.4.3.7 selects it from the object's
 * retained maximum horizontal extent. After the earliest local root, the sweep
 * rebuilds that ordering. Every advance therefore consumes one event in a
 * finite affine arrangement. This proves termination without a global all-pairs
 * candidate set, sampling, bisection, or a pass cap.
 */
function computePreparedLineFloatWindowCore(
  topY: number,
  polygonRequiredWidth: number,
  probeH: number,
  paraX: number,
  maxWidth: number,
  prepared: PreparedFloatWrap,
  columnXLeftPt: number = paraX,
  columnXRightPt: number = paraX + maxWidth,
  reference: LineFloatReference = {
    xLeftPt: paraX,
    xRightPt: paraX + maxWidth,
    readingDirection: 'ltr',
  },
  squareRequiredWidth: number = polygonRequiredWidth,
  diagnostics: MutableLineFloatSweepDiagnostics | null = null,
  admitsWindow?: LineWindowAdmission,
  hints?: LineSweepHints,
): { topY: number; xOffset: number; maxWidth: number } {
  const paraXLeft = paraX;
  const paraXRight = paraX + maxWidth;
  const whole = prepared;
  const stop = hints?.stopYPt;
  if (stop !== undefined && topY >= stop) {
    // One candidate. lineWindowAtY tests block overlap before projecting a
    // contour. Don't build a scope or event order for each fragment band.
    if (diagnostics) {
      diagnostics.evaluatedYCount += 1;
      diagnostics.activeFloatVisitCount += whole.floats.length;
    }
    const window = lineWindowAtY(topY, probeH, paraXLeft, paraXRight, maxWidth, whole,
      columnXLeftPt, columnXRightPt, reference, polygonRequiredWidth, squareRequiredWidth, admitsWindow);
    if (window) return window;
    // Baseline callers discard a later top. Preserve that miss signal
    // without evaluating a second band or accepting a blocked full width.
    const missY = topY === stop && !hints?.stopIsPageEnd
      ? topY + Math.max(Math.abs(topY) * Number.EPSILON, Number.MIN_VALUE) : topY;
    return { topY: missY, xOffset: 0, maxWidth };
  }
  // A clearing break's search (the only caller with sweep hints) reads only
  // the objects its band and column can meet (`bandScopedPreparation`), so
  // objects beside the band add no candidates to it. Past the last event of
  // those objects it keeps the whole preparation's candidates (below).
  const counters = diagnostics ?? emptyLineFloatSweepDiagnostics();
  const scope = hints === undefined ? whole : bandScopedPreparation(
    whole, paraXLeft, paraXRight, columnXLeftPt, columnXRightPt, counters);
  const schedule = finiteStructuralEvents(probeH, scope, counters);
  if (diagnostics) {
    diagnostics.structuralEventCount = schedule.events.length;
    for (const { polygon } of whole.floats) {
      if (!polygon) continue;
      diagnostics.compiledIntersectionCount += polygon.intersectionCount;
      diagnostics.compiledContourSpanCount += polygon.contourSpans.length;
      diagnostics.compileOrderComparisonCount += polygon.compileOrderComparisonCount;
      diagnostics.compilePairMembershipVisitCount += polygon.compilePairMembershipVisitCount;
    }
  }
  // A clearing break's search (the only caller with sweep hints) may run
  // past every object of an unbounded table cell: there each candidate
  // reads only the objects whose block extent can meet the band it tests
  // (`activeFloats`), so the search costs O(n log n) for the order plus the
  // objects each candidate meets, not n per candidate. Candidates only move
  // down from `floor`. Both the candidates and the objects each one reads
  // come from `scope`, the objects the band and column can meet: objects
  // the solver does not read for this band cost O(n) once (the scope) and,
  // past the scope's last event, the few whole-preparation events before a
  // free band. Every other query reads `prepared` itself. With cleared
  // edges the search does not test the tops the objects' own geometry
  // refuses at all (`clearRefusalCover`, below).
  let floor = topY;
  const active = hints === undefined ? null : activeFloats(scope, probeH, counters);
  // A stop line (a later gap of the same line) judges each window itself.
  const usableGaps = reference.soleGapHoldsLine === true && !reference.keepsHead && hints === undefined
    && hasSquareLeastBoundedGap(whole)
    ? (y: number) => usableColumnGaps(
      whole, y, probeH, paraXLeft, paraXRight, columnXLeftPt, columnXRightPt, reference) : null;
  const evaluate = (candidateY: number) => {
    if (diagnostics) diagnostics.evaluatedYCount += 1;
    const sole = usableGaps && soleGapWindow(
      usableGaps(candidateY), candidateY, paraXLeft, paraXRight, columnXLeftPt, columnXRightPt, reference);
    if (sole) return sole;
    return lineWindowAtY(
      candidateY, probeH, paraXLeft, paraXRight, maxWidth, active === null ? scope : active(floor, candidateY),
      columnXLeftPt, columnXRightPt, reference,
      polygonRequiredWidth, squareRequiredWidth, admitsWindow,
    );
  };
  const current = evaluate(topY);
  if (current) return current;
  // A caller's stop line (LineSweepHints.stopYPt, the usable block end) ends
  // the search: it is tested before any candidate below it, and when no
  // window fits there the whole band at that line is returned, as past the
  // last event below. A line there does not fit the region, so pagination
  // moves it on; nothing below the stop line is scanned.
  const structuralEvents = eventWindow(schedule.events, topY, stop ?? Number.POSITIVE_INFINITY, counters);
  const stopped = (y: number) => evaluate(y) ?? { topY: y, xOffset: 0, maxWidth };
  // One candidate walk, WORD_TIGHT_WRAP_LINE_STEP_ADVANCE and
  // WORD_THROUGH_WRAP_LINE_STEP_ADVANCE included ("tight" below covers both
  // polygon kinds when enabled; tightEdgeTouch stays tight-only). Every
  // candidate is tested with the same predicate (`evaluate`, i.e.
  // `lineWindowAtY`); the first one that fits is the answer, so no returned
  // line collides with a wrap region. Candidates come from two sources:
  //   - line steps: while a failed candidate reached on the line grid
  //     (topY + k * probeH, the Word retry) still meets a tight polygon, or
  //     while the open structural slab ahead is a tight-region slab, the next
  //     candidate is the next grid position (`lineGridAfter`);
  //   - the exact event sweep elsewhere: the earliest local root of the slab
  //     ahead (`nextLocalSweepEvent`), else the slab's upper structural event.
  // Tight-region membership of a band changes only at structural events
  // (polygon top - probeH, bottom, exempt and top-touch Ys), so a slab
  // midpoint decides the whole open slab.
  //
  // Termination and bounds: every candidate is strictly greater than the
  // previous one (checked below). Ordinary line steps are capped by
  // TIGHT_LINE_STEP_LIMIT. Past the cap a line step jumps to the first grid
  // position below the lowest bottom of the tight polygons the failed band
  // meets, which leaves at least one polygon permanently behind (at most B
  // such jumps), or, when the band meets none (a tight slab entered from its
  // top edge), advances one grid position: that lands inside the slab, where
  // the next step is such a jump, or past the slab's upper event (at most E
  // such steps). Sweep candidates consume the finite
  // structural and local events. Each candidate costs one `lineWindowAtY`,
  // one O(B) region test and an O(1) grid search (`lineGridAfter`), so a
  // query is O((LIMIT + E + B + local events) * B log B) for every input in
  // the domain below. Grid positions skipped by a past-the-cap jump
  // are the only positions not tested; below the cap the walk never returns a
  // Y above the first usable candidate.
  //
  // Numeric domain of the line grid: retries use the pitch
  // `lineSearchPitch(probeH)` (1 twip to 1,584 pt; bands keep the line's own
  // height), and a line top takes part in tight retries only within
  // [-LIMIT, LIMIT] (LINE_SEARCH_Y_LIMIT_PT, past every page), where
  // `lineGridAfter` is exact, finite and O(1). "Earliest" is stated on that
  // grid. Beyond the domain (off every page) the exact sweep alone places the
  // line, so extreme binary64 inputs keep origin/main's behaviour.
  const pitch = Math.abs(topY) <= LINE_SEARCH_Y_LIMIT_PT ? lineSearchPitch(probeH) : null;
  const tightAt = (y: number): boolean =>
    pitch !== null && Math.abs(y) <= LINE_SEARCH_Y_LIMIT_PT
    && (stepping !== null ? stepping.lowestMetBottom(y) !== null
      : bandMeetsTightPolygon(active === null ? scope : active(floor, y), y, probeH, paraXLeft, paraXRight, reference.stepThroughPolygons === true));
  const gridAfter = (y: number): number =>
    lineGridAfter(topY, pitch!, Math.min(y, LINE_SEARCH_Y_LIMIT_PT));
  let stepBudget = TIGHT_LINE_STEP_LIMIT;
  const lineStepAfter = (y: number): number => {
    if (stepBudget > 0) {
      stepBudget -= 1;
      return gridAfter(y);
    }
    const bottom = stepping !== null ? stepping.lowestMetBottom(y)
      : lowestMetTightBottom(active === null ? scope : active(floor, y), y, probeH, paraXLeft, paraXRight, reference.stepThroughPolygons === true);
    return gridAfter(bottom === null ? y : Math.max(bottom, y));
  };
  let cursor = topY;
  // topY is grid position 0.
  let cursorOnGrid = true;
  let structuralIndex = 0;
  // A clearing break's search with its cleared edges (LineSweepHints
  // .reachLeftPt / reachRightPt) walks the same candidates in the same
  // order, but does not test those the cover refuses
  // (`clearRefusalCover`): the walk's path depends only on the structural
  // events, the line grid and where contours take line steps, never on a
  // refused window, so through a stretch of refused tops it is taken in
  // whole moves:
  //   - between line-step regions, to the last structural event of the
  //     stretch before the next contour's extent starts: the sweep reaches
  //     every structural event on the way (local roots lie strictly
  //     between two of them and are refused with the rest);
  //   - inside one, down the line grid to the first position at or past
  //     the end of the stretch or of the contour holding the band,
  //     whichever is first (within the step budget, `gridAtOrAfter`).
  // Each move costs O(log n) (`lineSteppingIndex`, binary searches) and
  // either ends the stretch, enters or leaves a contour's extent, uses up
  // the step budget, or passes a structural slab with no line top inside:
  // O(n + E) moves for n objects with E structural events, whatever
  // objects the bands on the way meet. Only the slab in which a stretch
  // ends is swept as ever, root by root, for the first candidate past it.
  //
  // Cost of such a search, for n objects and E contour events and spans
  // that can meet the tops from `topY` to the stop: O((n + E) log (n + E))
  // for the scope, the index, the moves and the cover's own order, heap,
  // merges, bounded projections and envelopes, plus the ordinary walk's
  // tests on the remaining candidates. If the projection budget runs out,
  // all further candidates take that ordinary test. While active, the
  // cover holds, as far as it was asked, every top at which an interval
  // overlaps the required span or the gap at the cleared edge is narrower
  // than a least width (FloatRect.leastBoundedGapPt) its bounding objects
  // ask for, so such a top restarts the text unless one of these refuses
  // it: a caller's admission beyond the cleared edges, a square
  // requirement unlike the polygon one (no caller passes one with cleared
  // edges; the least widths are then left to the ordinary test), or an
  // object edge within binary64 rounding of CLEAR_EDGE_REACH_PT of a
  // cleared edge (no position in twips or EMU is). Those tops cost what
  // they cost the ordinary line search on the same band.
  // A single rectangle has only its own constant number of events and
  // no contour steps to skip.
  const singleRect = scope.floats.length === 1 && !scope.floats[0]!.polygon;
  const span = hints === undefined || singleRect ? null
    : clearRequiredSpan(paraXLeft, paraXRight, polygonRequiredWidth, squareRequiredWidth, hints);
  const stepping: LineSteppingIndex | null = span === null ? null
    : pitch === null
      ? { lowestMetBottom: () => null, holdsAbove: () => false, onsetAfter: () => Number.POSITIVE_INFINITY }
      : lineSteppingIndex(
        scope, probeH, paraXLeft, paraXRight, reference.stepThroughPolygons === true,
        stop ?? Number.POSITIVE_INFINITY, counters);
  const refusals = span === null || stepping === null ? null : clearRefusalCover(
    scope, probeH, paraXLeft, paraXRight, columnXLeftPt, columnXRightPt, reference, span, topY,
    stop ?? Number.POSITIVE_INFINITY,
    hasLeastBoundedGap(scope) && polygonRequiredWidth === squareRequiredWidth, schedule, counters);
  // The first structural event of the whole preparation above `y`, or null.
  let wholeEvents: ReturnType<typeof eventWindow> | undefined;
  const wholeEventAfter = (y: number): number | null => {
    if (!wholeEvents) {
      const end = stop ?? Number.POSITIVE_INFINITY;
      const all = finiteStructuralEvents(probeH, whole, counters);
      wholeEvents = eventWindow(all.events, topY, end, counters);
    }
    const events = wholeEvents;
    const low = events.upperBound(y);
    return low < events.length ? events.at(low) : null;
  };
  // The last structural event of the search in (cursor, y], or null.
  const lastStructuralEventAtOrBefore = (y: number): number | null => {
    const low = structuralEvents.upperBound(y, structuralIndex);
    return low > structuralIndex ? structuralEvents.at(low - 1) : null;
  };
  for (;;) {
    if (structuralIndex < structuralEvents.limit && structuralEvents.at(structuralIndex) === cursor) {
      counters.scheduleOperationCount += 1;
      structuralIndex += 1;
    } else if (structuralIndex < structuralEvents.length && structuralEvents.at(structuralIndex) < cursor) {
      structuralIndex = structuralEvents.upperBound(cursor, structuralIndex);
    }
    let next: number;
    let nextOnGrid: boolean;
    const steppingHere: boolean = cursorOnGrid && (tightAt(cursor)
      || (pitch !== null && stepBudget > 0 && usableGaps !== null && (usableGaps(cursor)?.length ?? 0) > 1));
    // How far a refused stretch is of use to the move below: on the line
    // grid the next position is asked about by itself, so the stretch is
    // not followed; between line-step regions up to where a contour's
    // extent starts; under a contour's extent up to the next event.
    const refusedTo = refusals === null || stepping === null ? cursor : refusals.until(cursor,
      steppingHere ? cursor
        : !stepping.holdsAbove(cursor) ? stepping.onsetAfter(cursor)
          : structuralIndex < structuralEvents.length ? structuralEvents.at(structuralIndex) : cursor);
    let moved: number | null = null;
    if (refusals !== null && stepping !== null && refusedTo > cursor) {
      if (steppingHere) {
        const stepEnd = Math.min(refusedTo, stepping.lowestMetBottom(cursor) ?? cursor);
        const stepped = stepEnd > cursor && pitch !== null && Math.abs(stepEnd) <= LINE_SEARCH_Y_LIMIT_PT
          ? gridAtOrAfter(topY, pitch, cursor, stepEnd, stepBudget)
          : null;
        if (stepped !== null) {
          stepBudget -= stepped.steps;
          moved = stepped.y;
        }
      } else if (!stepping.holdsAbove(cursor)) {
        moved = lastStructuralEventAtOrBefore(Math.min(refusedTo, stepping.onsetAfter(cursor)));
      } else if (structuralIndex < structuralEvents.length) {
        // A contour holds the tops above, but the slab up to the next
        // structural event has no line top inside: the sweep takes that
        // event (below), with no local root to find before it.
        const upper = Math.min(structuralEvents.at(structuralIndex), stop ?? Number.POSITIVE_INFINITY);
        const midpoint = exactBinary64Midpoint(cursor, upper);
        if (!(midpoint > cursor && midpoint < upper) && upper <= refusedTo) moved = upper;
      }
    }
    if (moved !== null) {
      next = moved;
      nextOnGrid = steppingHere;
    } else if (steppingHere) {
      next = lineStepAfter(cursor);
      nextOnGrid = true;
    } else if (structuralIndex < structuralEvents.length) {
      const upper = Math.min(structuralEvents.at(structuralIndex), stop ?? Number.POSITIVE_INFINITY);
      const midpoint = exactBinary64Midpoint(cursor, upper);
      // An open slab with no binary64 value inside has no line tops.
      if (midpoint > cursor && midpoint < upper && tightAt(midpoint)) {
        next = lineStepAfter(cursor);
        nextOnGrid = true;
      } else {
        const localEvent = nextLocalSweepEvent(
          cursor, upper, probeH, paraXLeft, paraXRight, active === null ? scope : active(floor, upper),
          columnXLeftPt, columnXRightPt, reference,
          polygonRequiredWidth, squareRequiredWidth, diagnostics, hints?.edgeXPts,
        );
        if (localEvent !== null && diagnostics) diagnostics.localRootEventCount += 1;
        next = localEvent ?? upper;
        nextOnGrid = false;
      }
    } else if (scope !== whole && wholeEventAfter(cursor) !== null) {
      // Past the last event of the objects the band can meet, the search
      // takes the next event of the whole preparation, as the search over
      // it would: no object it reads meets a band there.
      next = wholeEventAfter(cursor)!;
      nextOnGrid = false;
    } else {
      // Past the last event no object meets a band that starts strictly
      // below every object. Keep layout total rather than throwing when the
      // last event itself is blocked (a line resting on a tight bottom edge).
      const lowest = Math.max(cursor, ...whole.floats.map(({ rect }) => rect.yBottom));
      let terminalY = pitch !== null && lowest <= LINE_SEARCH_Y_LIMIT_PT
        ? gridAfter(lowest)
        : lowest + Number.EPSILON * Math.max(1, Math.abs(lowest));
      if (!Number.isFinite(terminalY)) terminalY = lowest;
      if (stop !== undefined && terminalY > stop) return stopped(stop);
      return evaluate(terminalY) ?? { topY: terminalY, xOffset: 0, maxWidth };
    }
    if (stop !== undefined && next >= stop) return stopped(stop);
    if (!(next > cursor)) {
      throw new Error('Float line-window search violated strictly increasing candidate progress');
    }
    const window = refusals !== null && refusals.refuses(next) ? null : evaluate(next);
    if (window) return window;
    cursor = next;
    floor = next;
    cursorOnGrid = nextOnGrid;
  }
}

export function computePreparedLineFloatWindow(
  topY: number,
  polygonRequiredWidth: number,
  probeH: number,
  paraX: number,
  maxWidth: number,
  prepared: PreparedFloatWrap,
  columnXLeftPt: number = paraX,
  columnXRightPt: number = paraX + maxWidth,
  reference: LineFloatReference = {
    xLeftPt: paraX,
    xRightPt: paraX + maxWidth,
    readingDirection: 'ltr',
  },
  squareRequiredWidth: number = polygonRequiredWidth,
  admitsWindow?: LineWindowAdmission,
  hints?: LineSweepHints,
): { topY: number; xOffset: number; maxWidth: number } {
  return computePreparedLineFloatWindowCore(
    topY, polygonRequiredWidth, probeH, paraX, maxWidth, prepared,
    columnXLeftPt, columnXRightPt, reference, squareRequiredWidth, null, admitsWindow, hints,
  );
}

/** Internal instrumentation for deterministic solver-complexity regression tests. */
export function computePreparedLineFloatWindowWithDiagnostics(
  topY: number,
  polygonRequiredWidth: number,
  probeH: number,
  paraX: number,
  maxWidth: number,
  prepared: PreparedFloatWrap,
  columnXLeftPt: number = paraX,
  columnXRightPt: number = paraX + maxWidth,
  reference: LineFloatReference = {
    xLeftPt: paraX,
    xRightPt: paraX + maxWidth,
    readingDirection: 'ltr',
  },
  squareRequiredWidth: number = polygonRequiredWidth,
  admitsWindow?: LineWindowAdmission,
  hints?: LineSweepHints,
): Readonly<{
  window: { topY: number; xOffset: number; maxWidth: number };
  diagnostics: LineFloatSweepDiagnostics;
}> {
  const diagnostics = emptyLineFloatSweepDiagnostics();
  const contourReadsBefore = contourReadCount();
  const window = computePreparedLineFloatWindowCore(
    topY, polygonRequiredWidth, probeH, paraX, maxWidth, prepared,
    columnXLeftPt, columnXRightPt, reference, squareRequiredWidth, diagnostics, admitsWindow, hints,
  );
  diagnostics.contourReadCount = contourReadCount() - contourReadsBefore;
  return Object.freeze({ window, diagnostics: Object.freeze({ ...diagnostics }) });
}

/**
 * If y is inside a topAndBottom float that horizontally overlaps the paragraph's
 * column band [paraXLeft, paraXRight], return that float's bottom; otherwise
 * return y. Mirrors `resolveLineFloatWindow` step 1: §20.4.2.20 excludes text
 * only where THIS OBJECT is placed, so a float anchored in another newspaper
 * column (§17.6.4) — the page float set is shared across columns — is filtered
 * out via the shared `floatOverlapsColumnX` predicate.
 */
export function skipPastTopAndBottom(
  y: number,
  floats: FloatRect[],
  paraXLeft: number,
  paraXRight: number,
): number {
  const consumedBottoms = new Set<number>();
  for (;;) {
    let next = y;
    for (const f of floats) {
      if (f.mode !== 'topAndBottom') continue;
      if (!floatOverlapsColumnX(f, paraXLeft, paraXRight)) continue;
      if (y >= f.yTop && y < f.yBottom) next = Math.max(next, f.yBottom);
    }
    if (next === y) return y;
    if (!Number.isFinite(next) || next < y || consumedBottoms.has(next)) {
      throw new Error('Top-and-bottom solver violated strictly increasing finite-bottom progress');
    }
    consumedBottoms.add(next);
    y = next;
  }
}

/** ECMA-376 §17.18.3 ST_BrClear values that move text (`none` is absent). */
export type BreakClearSide = 'left' | 'right' | 'all';

/** The text-wrapping break (§17.3.3.1) that ended a line, in the wrap
 * context's linear unit. */
export interface ClearBreakQuery {
  readonly clear: BreakClearSide;
  /** Band of the physical line the break ends: its top, probe height and
   *  the horizontal band the line was placed on (a hanging first line's band
   *  reaches past the paragraph's start indent). */
  readonly breakLineTopYPt: number;
  readonly breakLineProbeHeightPt: number;
  readonly breakLineXPt: number;
  readonly breakLineWidthPt: number;
  /** Physical edges of the wrap window (text region) holding the break. */
  readonly breakRegionLeftPt: number;
  readonly breakRegionRightPt: number;
  /** The column band the line-window search measures objects against. */
  readonly columnXPt: number;
  readonly columnWidthPt: number;
}

/** What a clearing break does once its line closes: nothing beyond an
 * ordinary break (`none`), continue in the next text region of the same
 * line (`sameLine`), or restart on the first later line window whose cleared
 * side(s) no object interrupts (`nextLine`, see `clearSidesFree`). */
export type ClearBreakAction = 'none' | 'sameLine' | 'nextLine';

/**
 * ECMA-376 §17.3.3.1 `br@clear`, ST_BrClear §17.18.3, read on the break's own
 * line. A clear acts only on a line a floating object keeps from spanning the
 * full text extents; on any other line it is the ordinary break (`none`).
 *
 * - `all`: restart on the next line that no object interrupts.
 * - `left` / `right`, named by physical side. On the paragraph's start side
 *   (`left` left-to-right, `right` right-to-left) the break acts only in the
 *   first text region of its line: with an object on that side of the break
 *   the text restarts on the next line without an object on that side;
 *   without one it continues in the next region of the same line. On the end
 *   side the text restarts on the next line without an object on that side
 *   when one stands there beside the break. Every other case is `none`.
 *
 * "An object on a side of the break" is read with the line-window rules
 * (`lineWindowAtY` on the line's whole band: square, tight and through
 * exclusions with their contours and wrapText sides, touched tight edges,
 * the topAndBottom gate): the part of the band between the break's region
 * and that band edge is free when one free gap spans it. Where the text
 * restarts is not decided here: the ordinary line placement search finds it,
 * with `clearSidesFree` as one more condition on each window it would
 * accept. The objects are those of the break's own page and column: a line
 * that pagination moves on to the next one starts at its top.
 */
export function classifyClearBreak(
  prepared: PreparedFloatWrap,
  query: ClearBreakQuery,
  reference: LineFloatReference,
): ClearBreakAction {
  const top = query.breakLineTopYPt;
  const probeH = query.breakLineProbeHeightPt;
  const bandLeft = query.breakLineXPt;
  const bandRight = query.breakLineXPt + query.breakLineWidthPt;
  // Whether one free gap of the break's line spans [left, right]. The window
  // is the gap rounded inwards to binary64 (`gapLineWindow`), so its edges
  // are compared to within that rounding.
  const free = (left: number, right: number): boolean => {
    const slack = 4 * Number.EPSILON * Math.max(1, Math.abs(bandLeft), Math.abs(bandRight));
    const width = exactRationalToNumberDown(subtractUnreducedExact(
      unreducedExactFromNumber(right), unreducedExactFromNumber(left)));
    return lineWindowAtY(
      top, probeH, bandLeft, bandRight, query.breakLineWidthPt, prepared,
      query.columnXPt, query.columnXPt + query.columnWidthPt, reference, width, width,
      (window) => bandLeft + window.xOffset <= left + slack
        && bandLeft + window.xOffset + window.maxWidth >= right - slack,
    ) !== null;
  };
  if (free(bandLeft, bandRight)) return 'none';
  if (query.clear === 'all') return 'nextLine';
  const besideBreak = query.clear === 'left'
    ? query.breakRegionLeftPt > bandLeft && !free(bandLeft, query.breakRegionLeftPt)
    : query.breakRegionRightPt < bandRight && !free(query.breakRegionRightPt, bandRight);
  const startSide = reference.readingDirection === 'rtl' ? 'right' : 'left';
  if (query.clear === startSide) {
    // The first text region of the line is read from its wrap geometry, not
    // from the fragments text filled: a region before the break's one that
    // the text skipped (too narrow for its first word) still precedes it.
    // A region is a free gap a line could start in (MIN_LINE_GAP wide).
    const slack = 4 * Number.EPSILON * Math.max(1, Math.abs(bandLeft), Math.abs(bandRight));
    const earlierRegion = lineWindowAtY(
      top, probeH, bandLeft, bandRight, query.breakLineWidthPt, prepared,
      query.columnXPt, query.columnXPt + query.columnWidthPt, reference, MIN_LINE_GAP, MIN_LINE_GAP,
      (window) => startSide === 'left'
        ? bandLeft + window.xOffset + window.maxWidth <= query.breakRegionLeftPt + slack
        : bandLeft + window.xOffset >= query.breakRegionRightPt - slack,
    ) !== null;
    if (earlierRegion) return 'none';
    return besideBreak ? 'nextLine' : 'sameLine';
  }
  return besideBreak ? 'nextLine' : 'none';
}

/**
 * The condition a clearing break (`classifyClearBreak` → `nextLine`) adds to
 * the line placement search: a candidate window (absolute physical edges) of
 * a line whose band is [bandLeft, bandRight] restarts the text only when no
 * object stands on its cleared side(s), i.e. the window reaches that band
 * edge: the left edge for `left`, the right edge for `right`, both for `all`
 * (the line spans the full text extents). The window is a free gap rounded
 * inwards to binary64, so a reached edge is compared to within 1e-9 pt, as
 * placement compares a window's edge with its band's.
 */
export function clearSidesFree(
  clear: BreakClearSide,
  windowLeftPt: number,
  windowRightPt: number,
  bandLeftPt: number,
  bandRightPt: number,
): boolean {
  return (clear === 'right' || windowLeftPt <= bandLeftPt + CLEAR_EDGE_REACH_PT)
    && (clear === 'left' || windowRightPt >= bandRightPt - CLEAR_EDGE_REACH_PT);
}
