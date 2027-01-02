import type { ParagraphBoxSplit } from './compat-profile.js';
import type { ParagraphBorders, ParaBorderEdge } from '../types.js';
import type { ParagraphLayoutSource } from './text.js';
import { paragraphGapPt, type ParagraphGapFold } from './paragraph-spacing.js';
import {
  WORD_COMPOUND_BORDER_LINES,
  WORD_PARAGRAPH_BOX_GAP,
  WORD_PARAGRAPH_BORDER_FLOW_RESERVATION,
  WORD_PARAGRAPH_NONE_BORDER_SPACE,
} from './paint-compatibility.js';

export type ParagraphBorderEdges = Readonly<{
  top: 'top' | 'between' | 'none';
  bottom: 'bottom' | 'none';
  /** WORD_PARAGRAPH_BOX_GAP: how far the painted box reaches up from the
   * first line into the gap above, and down from the last line into the gap
   * below, besides the space of its own top or bottom edge. Absent when the
   * neighbour does not continue the box, or the gap is empty. */
  gapBeforePt?: number;
  gapAfterPt?: number;
}>;

export interface ParagraphBorderMerge {
  suppressTop?: boolean;
  suppressBottom?: boolean;
}

export interface ParagraphBorderSegment {
  side: 'top' | 'bottom' | 'left' | 'right';
  edge: ParaBorderEdge;
  x1: number;
  y1: number;
  x2: number;
  y2: number;
}

/** WORD_COMPOUND_BORDER_LINES: the lines of a thin/thick border of authored
 * stroke width `width` (w:sz / 8) and the gaps between them, in points, line
 * first, from the top or the left: the one the token names last comes first.
 * Undefined for any other style. */
export function wordCompoundBorderLinesPt(style: string, width: number): readonly number[] | undefined {
  void WORD_COMPOUND_BORDER_LINES;
  const match = /^(thinThick|thickThin|thinThickThin)(Small|Medium|Large)Gap$/.exec(style);
  if (!match) return undefined;
  const w = Math.max(0, width);
  const [thin, gap, thick] = match[2] === 'Small' ? [0.75, 0.75, w]
    : match[2] === 'Medium' ? [w / 2, w / 2, w]
      : [0.75, w, 1.5];
  return match[1] === 'thinThick' ? [thick, gap, thin]
    : match[1] === 'thickThin' ? [thin, gap, thick]
      : [thin, gap, thick, gap, thin];
}

/** WORD_PARAGRAPH_BORDER_FLOW_RESERVATION: the total thickness of a
 * paragraph border of ST_Border style `style` (§17.18.2) and authored stroke
 * width `width` (w:sz / 8): the sum of its strokes and the gaps between them. */
export function wordParagraphBorderThicknessPt(style: string, width: number): number {
  void WORD_PARAGRAPH_BORDER_FLOW_RESERVATION;
  const w = Math.max(0, width);
  const lines = wordCompoundBorderLinesPt(style, w);
  if (lines) return lines.reduce((sum, part) => sum + part, 0);
  switch (style) {
    case 'double': return 3 * w;
    case 'triple': return 5 * w;
    case 'threeDEmboss': case 'threeDEngrave': return w + 2 * Math.min(1.5, Math.max(0.75, w / 2));
    case 'wave': return w === 1.5 ? 3.75 : 3;
    case 'doubleWave': return 5.25;
    default: return w;
  }
}

/** The whole painted band reserved for a logical top, between or bottom
 * paragraph border. */
export function paragraphBorderStrokeOutsetPt(edge: ParaBorderEdge): number {
  return wordParagraphBorderThicknessPt(edge.style, edge.width ?? 0);
}

/** WORD_PARAGRAPH_BORDER_FLOW_RESERVATION: a wave paragraph border paints
 * hairline zigzags filling its band, whatever its w:sz: one for `wave`, two
 * stacked for `doubleWave`. */
export function wordParagraphWaveBorder(
  style: string,
  width: number,
): Readonly<{ bandPt: number; rows: 1 | 2; hairlinePt: number }> | undefined {
  void WORD_PARAGRAPH_BORDER_FLOW_RESERVATION;
  if (style !== 'wave' && style !== 'doubleWave') return undefined;
  return Object.freeze({
    bandPt: wordParagraphBorderThicknessPt(style, width),
    rows: style === 'wave' ? 1 : 2,
    hairlinePt: WORD_PARAGRAPH_WAVE_HAIRLINE_PT,
  });
}

const WORD_PARAGRAPH_WAVE_HAIRLINE_PT = 0.375;

/** Half the block extent a retained paragraph border segment paints about its
 * centre line: half its whole thickness (the stroke pattern is centred in it). */
export function paragraphBorderSegmentHalfExtentPt(
  border: Readonly<{ authoredStyle: string; widthPt: number }>,
): number {
  return wordParagraphBorderThicknessPt(border.authoredStyle, border.widthPt) / 2;
}

/** WORD_PARAGRAPH_NONE_BORDER_SPACE: a `none` edge that keeps a positive
 * w:space (the parser keeps it only for `none`, never for `nil`). It takes
 * flow and border-group identity like a zero-width border and paints
 * nothing. */
function spacedNoneEdge(edge: ParaBorderEdge | null | undefined): edge is ParaBorderEdge {
  void WORD_PARAGRAPH_NONE_BORDER_SPACE;
  return edge != null && edge.style === 'none' && (edge.space ?? 0) > 0;
}

/** A painted edge (any style other than none). */
function visibleEdge(edge: ParaBorderEdge | null | undefined): ParaBorderEdge | null {
  return edge == null || edge.style === 'none' ? null : edge;
}

/** Flow a top, between or bottom edge takes: its w:space plus the painted
 * band, which a `none` edge does not have. */
function edgeFlowExtentPt(edge: ParaBorderEdge, spaceBands: 1 | 2): number {
  const space = edge.space ?? 0;
  if (spacedNoneEdge(edge)) return spaceBands * space;
  return spaceBands * space + paragraphBorderStrokeOutsetPt(edge);
}

/** Vertical extent reserved below text for a bottom paragraph border
 * (WORD_PARAGRAPH_BORDER_FLOW_RESERVATION), including the w:space of a
 * `none` edge (WORD_PARAGRAPH_NONE_BORDER_SPACE). */
export function bottomBorderExtentPt(
  borders: ParagraphBorders | null | undefined,
  merge?: ParagraphBorderMerge,
): number {
  if (!borders || merge?.suppressBottom) return 0;
  const bottom = effectiveEdge(borders.bottom);
  return bottom ? edgeFlowExtentPt(bottom, 1) : 0;
}

/** Positioned frames retain the text gap plus the centered stroke's authored half-width. */
export function frameBottomBorderExtentPt(borders: ParagraphBorders | null | undefined): number {
  const bottom = borders?.bottom;
  if (!bottom || bottom.style === 'none') return 0;
  return (bottom.space ?? 0) + (bottom.width ?? 0) / 2;
}

/** Reserve the painted outer edge of a visible top paragraph border above its
 * text (WORD_PARAGRAPH_BORDER_FLOW_RESERVATION). A between border separating
 * two paragraphs of one border group takes its spacing on both sides of the
 * stroke: the previous paragraph's bottom edge is suppressed in the group.
 * A grouped paragraph whose top edge is suppressed reserves nothing. */
export function topBorderExtentPt(
  borders: ParagraphBorders | null | undefined,
  edge: ParagraphBorderEdges['top'],
): number {
  if (!borders || edge === 'none') return 0;
  const top = borders[edge];
  if (!top || top.style === 'nil') return 0;
  if (edge === 'between') {
    // resolveParagraphBorderEdges selects 'between' only for a painted rule.
    const between = visibleEdge(top);
    return between ? edgeFlowExtentPt(between, 2) : 0;
  }
  const effective = effectiveEdge(top);
  return effective ? edgeFlowExtentPt(effective, 1) : 0;
}

/** A top or bottom edge that takes part in flow and border grouping: a
 * painted edge or a `none` edge with w:space
 * (WORD_PARAGRAPH_NONE_BORDER_SPACE). A `none` edge without space is the
 * same as no edge. Left, right and between edges count only when painted
 * (visibleEdge): Word's `none` space was measured on top and bottom only. */
function effectiveEdge(edge: ParaBorderEdge | null | undefined): ParaBorderEdge | null {
  return visibleEdge(edge) ?? (spacedNoneEdge(edge) ? edge : null);
}

function sameParagraphEdge(
  a: ParaBorderEdge | null | undefined,
  b: ParaBorderEdge | null | undefined,
  edgeOf: (edge: ParaBorderEdge | null | undefined) => ParaBorderEdge | null,
): boolean {
  const left = edgeOf(a);
  const right = edgeOf(b);
  if (left == null || right == null) return left == null && right == null;
  return left.style === right.style
    && left.width === right.width
    && (left.space ?? 0) === (right.space ?? 0)
    && (left.color ?? null) === (right.color ?? null);
}

function sameParagraphBorders(
  a: ParagraphBorders | null | undefined,
  b: ParagraphBorders | null | undefined,
): boolean {
  if (!a || !b) return false;
  return sameParagraphEdge(a.top, b.top, effectiveEdge)
    && sameParagraphEdge(a.bottom, b.bottom, effectiveEdge)
    && sameParagraphEdge(a.left, b.left, visibleEdge)
    && sameParagraphEdge(a.right, b.right, visibleEdge)
    && sameParagraphEdge(a.between, b.between, visibleEdge);
}

/** Whether a paragraph's borders can form a border group: a painted edge or
 * a top or bottom `none` edge with w:space (WORD_PARAGRAPH_NONE_BORDER_SPACE). */
export function hasGroupingParagraphBorder(
  borders: ParagraphBorders | null | undefined,
): boolean {
  if (!borders) return false;
  return effectiveEdge(borders.top) != null
    || effectiveEdge(borders.bottom) != null
    || [borders.right, borders.left, borders.between].some((edge) => visibleEdge(edge) != null);
}

/** Half a twip: indents closer than this are one authored position (e.g.
 * w:leftChars resolved through a font size vs the same w:left in twips). */
const BORDER_BOX_EDGE_TOLERANCE_PT = 1 / 40;

/** How far a hanging indent (negative w:ind/@firstLine or @hanging) carries
 * the painted border box past the start indent, on the physical side it
 * lies (the left for LTR, the right under w:bidi). Shared by the paint box
 * (paragraphDecorationBox) and border grouping. */
export function paragraphBorderHangingOutsetPt(
  paragraph: Readonly<{ indentFirst?: number; bidi?: boolean }>,
): Readonly<{ leftPt: number; rightPt: number }> {
  const hanging = Math.max(0, -(paragraph.indentFirst ?? 0));
  return paragraph.bidi ? { leftPt: 0, rightPt: hanging } : { leftPt: hanging, rightPt: 0 };
}

/** Whether the paragraph's painted border box (paragraphDecorationBox) is
 * its w:ind insets less the hanging outset, give or take a term a neighbour
 * shares. Two later adjustments can move that box, and grouping runs before
 * either is known (it reserves the border extents line layout flows in):
 * - a numbering marker or picture bullet widens the box to its own bounds,
 *   which exist only after the lines are laid out;
 * - the §17.3.1.1 character-grid adjustment moves the right edge by a
 *   remainder of the section grid. It depends on the paragraph only through
 *   w:adjustRightInd, so paragraphs of one flow with the same setting get
 *   the same shift (see sameGridRightAdjustment). */
function paintedBoxFollowsIndents(paragraph: ParagraphLayoutSource): boolean {
  return paragraph.numbering == null;
}

function sameGridRightAdjustment(a: ParagraphLayoutSource, b: ParagraphLayoutSource): boolean {
  return (a.adjustRightInd !== false) === (b.adjustRightInd !== false);
}

/** The painted box's physical left and right insets from the container for
 * a paragraph paintedBoxFollowsIndents admits: w:ind start/end (swapped
 * under w:bidi) less the hanging outset. */
function paintedBoxInsets(paragraph: ParagraphLayoutSource): readonly [number, number] {
  const start = paragraph.indentLeft ?? 0;
  const end = paragraph.indentRight ?? 0;
  const [left, right] = paragraph.bidi ? [end, start] : [start, end];
  const outset = paragraphBorderHangingOutsetPt(paragraph);
  return [left - outset.leftPt, right - outset.rightPt];
}

function visibleBorderOnAllSides(borders: ParagraphBorders | null | undefined): boolean {
  return !!visibleEdge(borders?.top) && !!visibleEdge(borders?.bottom)
    && !!visibleEdge(borders?.left) && !!visibleEdge(borders?.right);
}

/** WORD_PARAGRAPH_BORDER_FLOW_RESERVATION: a box with visible borders on all
 * four sides splits where its painted left or right edge moves. The split
 * is decided only where both painted boxes are known from the paragraph
 * properties alone; any other pair keeps the §17.3.1.24 group, as does every
 * group that is not a four-sided box or that has a visible between border.
 * `everyBorder` leaves those two limits out. */
function boxEdgesSplitGroup(previous: ParagraphLayoutSource, current: ParagraphLayoutSource, everyBorder: boolean): boolean {
  if (!everyBorder && !visibleBorderOnAllSides(current.borders)) return false;
  // An authored w:between rule is the group's own separator (§17.3.1.7);
  // the split would replace it with a bottom and a top edge.
  if (!everyBorder && visibleEdge(current.borders?.between)) return false;
  if (!paintedBoxFollowsIndents(previous) || !paintedBoxFollowsIndents(current)) return false;
  if (!sameGridRightAdjustment(previous, current)) return false;
  return paintedBoxMoves(previous, current);
}

function paintedBoxMoves(previous: ParagraphLayoutSource, current: ParagraphLayoutSource): boolean {
  const [pl, pr] = paintedBoxInsets(previous);
  const [cl, cr] = paintedBoxInsets(current);
  return Math.abs(pl - cl) > BORDER_BOX_EDGE_TOLERANCE_PT
    || Math.abs(pr - cr) > BORDER_BOX_EDGE_TOLERANCE_PT;
}

/** Pure §17.3.1.7 matching predicate; callers supply actual flow adjacency.
 * §17.3.1.24 groups paragraphs with identical border settings; a four-sided
 * box also needs the same physical edges (see boxEdgesSplitGroup) where
 * `splitChangedBox` (DocxCompatProfile.paragraphBorderBoxSplitsOnEdgeChange)
 * selects that policy. */
export function paragraphsShareBorderBox(
  previous: ParagraphLayoutSource | null,
  current: ParagraphLayoutSource | null,
  splitChangedBox: ParagraphBoxSplit = false,
): boolean {
  if (!previous || !current || previous.framePr || current.framePr) return false;
  // WORD_PARAGRAPH_BOX_GAP: the box ends on the page the paragraph leaves.
  if (current.pageBreakBefore) return false;
  return hasGroupingParagraphBorder(previous.borders)
    && hasGroupingParagraphBorder(current.borders)
    && sameParagraphBorders(previous.borders, current.borders)
    && !(splitChangedBox && boxEdgesSplitGroup(previous, current, splitChangedBox === 'every-border'));
}

/** WORD_PARAGRAPH_BOX_GAP: whether two neighbours continue one shaded box:
 * no border on either, shading on both (of any colour) and the same painted
 * left and right edges. */
function continuesShading(
  previous: ParagraphLayoutSource,
  current: ParagraphLayoutSource,
  groupedFrameFlow: boolean,
): boolean {
  if (!previous.shading || !current.shading) return false;
  if (hasGroupingParagraphBorder(previous.borders) || hasGroupingParagraphBorder(current.borders)) return false;
  if (!groupedFrameFlow && (previous.framePr || current.framePr || current.pageBreakBefore)) return false;
  return !paintedBoxMoves(previous, current);
}

/** Resolves edge ownership once for any retained paragraph flow container. */
export function resolveParagraphBorderEdges(
  previous: ParagraphLayoutSource | null,
  current: ParagraphLayoutSource,
  next: ParagraphLayoutSource | null,
  groupedFrameFlow = false,
  splitChangedBox: ParagraphBoxSplit = false,
  fold: ParagraphGapFold = 'maximum',
): ParagraphBorderEdges {
  const shares = (left: ParagraphLayoutSource | null, right: ParagraphLayoutSource | null): boolean =>
    groupedFrameFlow
      ? !!left && !!right
        && !!left.framePr && !!right.framePr
        && hasGroupingParagraphBorder(left.borders)
        && hasGroupingParagraphBorder(right.borders)
        && sameParagraphBorders(left.borders, right.borders)
      : paragraphsShareBorderBox(left, right, splitChangedBox);
  const joinsPrevious = shares(previous, current);
  const joinsNext = shares(current, next);
  const between = visibleEdge(current.borders?.between);
  const top = joinsPrevious ? between ? 'between' as const : 'none' as const : 'top' as const;
  const bottom = joinsNext ? 'none' as const : 'bottom' as const;
  // WORD_PARAGRAPH_BOX_GAP. The gap of paragraphGapPt has two parts: the
  // space after of the upper paragraph, then what the lower one adds.
  void WORD_PARAGRAPH_BOX_GAP;
  const upperPartPt = (upper: ParagraphLayoutSource, lower: ParagraphLayoutSource): number =>
    paragraphGapPt(upper, lower, upper.spaceAfter ?? 0, 0, fold);
  const continues = (upper: ParagraphLayoutSource, lower: ParagraphLayoutSource, joined: boolean): boolean =>
    joined ? !paintedBoxMoves(upper, lower) : continuesShading(upper, lower, groupedFrameFlow);
  const gapBeforePt = previous && continues(previous, current, joinsPrevious)
    ? paragraphGapPt(previous, current, previous.spaceAfter ?? 0, current.spaceBefore ?? 0, fold)
      - upperPartPt(previous, current)
    : 0;
  const gapAfterPt = next && continues(current, next, joinsNext)
    // A between rule stands below the space after, its own w:space on both
    // sides; frame flow reserves no room for it.
    ? upperPartPt(current, next) + (joinsNext && !groupedFrameFlow ? between?.space ?? 0 : 0)
    : 0;
  return Object.freeze({
    top,
    bottom,
    ...(gapBeforePt > 0 ? { gapBeforePt } : {}),
    ...(gapAfterPt > 0 ? { gapAfterPt } : {}),
  });
}
