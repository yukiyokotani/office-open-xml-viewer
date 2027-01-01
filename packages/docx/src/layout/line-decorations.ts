// Underlines and the other text rules across the runs of a line.
import { visualClusters } from './visual-cluster-geometry.js';
import type { ParagraphMeasurementEnvironment } from '../paragraph-measure.js';
import { retainedWavePath, retainedWavePhase } from './retained-typography.js';
import { logicalBlockStartIsPhysicalRight } from './coordinate-space.js';
import type {
  LayoutRect,
  ParagraphPlacement,
  PointPt,
  TextDecorationLayout,
  TextPlacement,
} from './types.js';
import type { PaintSpanPlan } from './line-plan-input.js';

function sameDashPattern(
  left: readonly number[] | undefined,
  right: readonly number[] | undefined,
): boolean {
  if (left === undefined || right === undefined) return left === right;
  return left.length === right.length && left.every((value, index) => value === right[index]);
}

/** Decoration endpoints reconstruct the same retained run seam through
 * independent justification sums. Their combined binary64 roundoff is bounded
 * by the precision of both operands; this is not a visible layout tolerance. */
export function sameCoordinateWithinFloatingPrecision(left: number, right: number): boolean {
  if (left === right) return true;
  const roundoffBound = Number.EPSILON
    * Math.max(1, Math.abs(left) + Math.abs(right));
  return Math.abs(left - right) <= roundoffBound;
}

function sameContinuousStyle(
  left: TextDecorationLayout,
  right: TextDecorationLayout,
): boolean {
  return left.kind === 'underline'
    && left.kind === right.kind
    && left.authoredStyle === right.authoredStyle
    && left.style === right.style
    && left.color === right.color
    && left.widthPt === right.widthPt
    && sameDashPattern(left.dashPatternPt, right.dashPatternPt);
}

export function sameContinuousDecoration(
  left: TextDecorationLayout,
  right: TextDecorationLayout,
): boolean {
  return sameContinuousStyle(left, right)
    && sameCoordinateWithinFloatingPrecision(left.to.xPt, right.from.xPt);
}

export function mergedContinuousDecoration(
  left: TextDecorationLayout,
  right: TextDecorationLayout,
  overSide = false,
): TextDecorationLayout {
  // The merged rule takes the outermost run's offset: the lowest one below a
  // horizontal line, the highest one on the over side
  // (`word-vertical-underline-over-side`).
  const yPt = overSide
    ? Math.min(left.from.yPt, right.from.yPt)
    : Math.max(left.from.yPt, right.from.yPt);
  const from = { xPt: left.from.xPt, yPt };
  const to = { xPt: right.to.xPt, yPt };
  const { path: _discardedPath, ...withoutPath } = left;
  return {
    ...withoutPath,
    from,
    to,
    ...(left.style === 'wavy'
      ? { path: retainedWavePath(from, to, left.widthPt, retainedWavePhase(left)) }
      : {}),
  };
}

export function trimTerminalUnderline(
  decoration: TextDecorationLayout,
  trimPt: number,
): TextDecorationLayout {
  const retainedTrimPt = Math.min(
    trimPt,
    Math.max(0, decoration.to.xPt - decoration.from.xPt),
  );
  const from = decoration.from;
  const to = { ...decoration.to, xPt: decoration.to.xPt - retainedTrimPt };
  const { path: _discardedPath, ...withoutPath } = decoration;
  return {
    ...withoutPath,
    from,
    to,
    ...(decoration.style === 'wavy'
      ? { path: retainedWavePath(from, to, decoration.widthPt, retainedWavePhase(decoration)) }
      : {}),
  };
}

/** `placement` without decoration over its text after `visible` UTF-16
 * units: the hanging line-end spaces of WORD_LINE_END_SPACE_HANGS. */
export function withoutHangingSpaceDecoration(
  placement: TextPlacement,
  visible: number,
): TextPlacement {
  const trimPt = placement.clusters
    .filter((cluster) => cluster.range.start >= placement.range.start + visible)
    .reduce((sum, cluster) => sum + cluster.advancePt, 0)
    + (placement.ownedTrailingSlackPt ?? 0);
  if (trimPt <= 0) return placement;
  const kept = (decoration: TextDecorationLayout): boolean =>
    decoration.kind === 'overline';
  // A piece in several paints (paintSpans) holds a rule and a background per
  // stretch: each ends where the one rule of the same text in one run does.
  const endPt = placement.paintSpans
    ? placement.bounds.xPt + placement.advancePt + (placement.ownedTrailingSlackPt ?? 0) - trimPt
    : undefined;
  const decorations = visible === 0
    ? placement.decorations?.filter(kept)
    : endPt !== undefined
      ? placement.decorations?.filter((decoration) => kept(decoration) || decoration.from.xPt < endPt)
        .map((decoration) => kept(decoration) || decoration.to.xPt <= endPt
          ? decoration
          : trimTerminalUnderline(decoration, decoration.to.xPt - endPt))
      : placement.decorations?.map((decoration) => kept(decoration)
        ? decoration
        : trimTerminalUnderline(decoration, trimPt));
  const narrowed = (rect: LayoutRect): LayoutRect => endPt !== undefined && rect !== placement.highlightBounds
    ? { ...rect, widthPt: Math.max(0, Math.min(rect.xPt + rect.widthPt, endPt) - rect.xPt) }
    : { ...rect, widthPt: Math.max(0, rect.widthPt - trimPt) };
  // An empty list paints nothing; an absent one falls back to the bounds.
  const highlightFragments = visible === 0
    ? (placement.highlightFragments ? [] : undefined)
    : placement.highlightFragments?.map((fragment) => ({ ...fragment, rect: narrowed(fragment.rect) }));
  return {
    ...placement,
    ...(decorations ? { decorations } : {}),
    ...(highlightFragments ? { highlightFragments } : {}),
    ...(placement.highlightBounds ? { highlightBounds: narrowed(placement.highlightBounds) } : {}),
  };
}

/** `placement` with its decorations and highlight ending at `endPt` at the
 * latest: ulTrailSpace keeps hanging spaces decorated within the line's band
 * (WORD_LINE_END_SPACE_HANGS). */
export function withDecorationClippedAt(placement: TextPlacement, endPt: number): TextPlacement {
  const clipped = (rect: LayoutRect): LayoutRect => rect.xPt + rect.widthPt > endPt
    ? { ...rect, widthPt: Math.max(0, endPt - rect.xPt) }
    : rect;
  return {
    ...placement,
    ...(placement.decorations ? {
      // A decoration wholly past the edge is dropped: a zero-width wave
      // path would still paint a vertical stroke.
      decorations: placement.decorations
        .filter((decoration) => decoration.from.xPt < endPt)
        .map((decoration) => decoration.to.xPt > endPt
          ? trimTerminalUnderline(decoration, decoration.to.xPt - endPt)
          : decoration),
    } : {}),
    ...(placement.highlightFragments ? {
      highlightFragments: placement.highlightFragments.map((fragment) => ({ ...fragment, rect: clipped(fragment.rect) })),
    } : {}),
    ...(placement.highlightBounds ? { highlightBounds: clipped(placement.highlightBounds) } : {}),
  };
}

/** TextPlacement.paintSpans of `placement` for the paints `spans`, read off
 * the piece's retained clusters (nothing is measured). A cluster takes the
 * span that holds its first character.
 *
 * `stretches`: where the clusters of one span stand, in order along the
 * line, from `bounds.xPt`. They tile [0, extentPt]: a cluster's stretch runs
 * from where it is painted to where the next one along the line is, the
 * first from the piece's start and the last to its end. A span of mixed
 * direction has several.
 */
export function paintSpanStretches(
  placement: TextPlacement,
  spans: readonly Pick<PaintSpanPlan, 'range' | 'color' | 'background' | 'leadPt'>[],
  extentPt: number,
): Readonly<{
  stretches: readonly Readonly<{ span: number; fromPt: number; toPt: number }>[];
  /** By cluster: its span (ascending). */
  owners: readonly number[];
}> {
  const { clusters } = placement;
  const visual = visualClusters(placement);
  const shiftPt = placement.origin.xPt - placement.bounds.xPt;
  const owners: number[] = [];
  let span = 0;
  for (const cluster of clusters) {
    while (span < spans.length - 1 && spans[span]!.range.end <= cluster.range.start) span += 1;
    owners.push(span);
  }
  const startsPt = clusters.map((cluster, index) => {
    const startPt = visual ? visual.startsPt[index]! : cluster.offset.xPt + shiftPt;
    // (The lead lies on the left of a cluster painted left to right.)
    return index > 0 && owners[index - 1] !== owners[index] && visual?.odd[index] !== true
      ? startPt - (spans[owners[index]!]!.leadPt ?? 0)
      : startPt;
  });
  const alongLine = (left: number, right: number): number => startsPt[left]! - startsPt[right]! || left - right;
  const order = clusters.map((_, index) => index).sort(alongLine);
  const stretches: { span: number; fromPt: number; toPt: number }[] = [];
  order.forEach((cluster, at) => {
    const next = order[at + 1];
    const toPt = next === undefined ? extentPt : Math.max(0, Math.min(extentPt, startsPt[next]!));
    const last = stretches.at(-1);
    if (last?.span === owners[cluster]) last.toPt = Math.max(last.toPt, toPt);
    else stretches.push({ span: owners[cluster]!, fromPt: last?.toPt ?? 0, toPt: Math.max(last?.toPt ?? 0, toPt) });
  });
  return { stretches, owners };
}

/** `word-shifted-underline-geometry`: the underline of a superscript that
 * touches the underline of text on the baseline, in the same style, lies at
 * the place and has the thickness of that one, and keeps its colour.
 * `shifted`: the raised and lowered placements with an underline, by index.
 * `merged`: the rules were joined before and the adjacent ones have become one
 * since (coalesceAdjacentDecorations); a joined rule follows the height that
 * the one beside it took then. A rule that goes on past its superscript is the
 * line of the text after it and stays. */
export function joinRaisedUnderlines(
  placements: ParagraphPlacement[],
  shifted: ReadonlyMap<number, 'super' | 'sub'>,
  merged?: Readonly<{ overSide: boolean }>,
): void {
  if (![...shifted.values()].includes('super')) return;
  type Rule = { index: number; joins: boolean; carries: boolean; strokes: TextDecorationLayout[] };
  const rules: Rule[] = [];
  placements.forEach((placement, index) => {
    if (placement.kind !== 'text' && placement.kind !== 'tab') return;
    const own: Rule[] = [];
    for (const decoration of placement.decorations ?? []) {
      if (decoration.kind !== 'underline') continue;
      // (Strokes of one rule start together.)
      const rule = own.find(({ strokes }) => strokes[0]!.from.xPt === decoration.from.xPt);
      if (rule) {
        rule.strokes.push(decoration);
        continue;
      }
      const endPt = merged && placement.kind === 'text'
        ? placement.bounds.xPt + placement.advancePt + (placement.ownedTrailingSlackPt ?? 0) : Infinity;
      const goesOn = decoration.to.xPt > endPt && !sameCoordinateWithinFloatingPrecision(decoration.to.xPt, endPt);
      own.push({
        index, joins: shifted.get(index) === 'super' && !goesOn, carries: !shifted.has(index) || goesOn, strokes: [decoration],
      });
    }
    rules.push(...own);
  });
  const join = (rule: Rule, beside: Rule | undefined, seamPt: number, besideSeamPt: number | undefined): void => {
    if (!rule.joins || rule.carries || !beside?.carries || besideSeamPt === undefined
      || beside.strokes.length !== rule.strokes.length
      || beside.strokes[0]!.authoredStyle !== rule.strokes[0]!.authoredStyle
      || (merged && beside.strokes[0]!.widthPt !== rule.strokes[0]!.widthPt)
      || !sameCoordinateWithinFloatingPrecision(seamPt, besideSeamPt)) return;
    const joined = rule.strokes.map((stroke, at): TextDecorationLayout => {
      const { from, widthPt, dashPatternPt, path } = beside.strokes[at]!;
      const yPt = !merged ? from.yPt
        : merged.overSide ? Math.min(from.yPt, stroke.from.yPt) : Math.max(from.yPt, stroke.from.yPt);
      const start = { xPt: stroke.from.xPt, yPt };
      const end = { xPt: stroke.to.xPt, yPt };
      return {
        ...stroke, from: start, to: end, widthPt,
        ...(dashPatternPt ? { dashPatternPt } : {}),
        ...(path ? { path: retainedWavePath(start, end, widthPt, retainedWavePhase(beside.strokes[at]!)) } : {}),
      };
    });
    const placement = placements[rule.index] as TextPlacement;
    placements[rule.index] = {
      ...placement,
      decorations: placement.decorations!.map((decoration) => joined[rule.strokes.indexOf(decoration)] ?? decoration),
    };
    rule.strokes = joined;
    rule.carries = true;
  };
  rules.forEach((rule, at) => join(rule, rules[at - 1], rule.strokes[0]!.from.xPt, rules[at - 1]?.strokes[0]!.to.xPt));
  for (let at = rules.length - 2; at >= 0; at -= 1) {
    join(rules[at]!, rules[at + 1], rules[at]!.strokes[0]!.to.xPt, rules[at + 1]!.strokes[0]!.from.xPt);
  }
}

/** Adjacent underlined source runs form one visual rule. Use a common
 * clearance below every glyph in the contiguous span; acquiring each run in
 * isolation instead creates stepped solid rules and restarts dash/wave phase
 * at source seams. Normalize the span before paint while keeping authored
 * style, color, and thickness boundaries intact.
 * `word-contiguous-underline-geometry` */
export function coalesceAdjacentDecorations(placements: ParagraphPlacement[], overSide = false): void {
  type ActiveDecoration = Readonly<{
    placementIndex: number;
    decorationIndex: number;
    decoration: TextDecorationLayout;
  }>;
  let active: ActiveDecoration[] = [];
  placements.forEach((placement, placementIndex) => {
    if ((placement.kind !== 'text' && placement.kind !== 'tab') || !placement.decorations) {
      active = [];
      return;
    }
    const retained: TextDecorationLayout[] = [];
    const nextActive: ActiveDecoration[] = [];
    const consumed = new Set<ActiveDecoration>();
    const byY = (left: { from: PointPt }, right: { from: PointPt }) => left.from.yPt - right.from.yPt;
    for (const decoration of placement.decorations) {
      // Strokes of one multi-stroke rule (a double underline) continue
      // stroke by stroke: the n-th stroke across the line continues the n-th,
      // whatever the runs' offsets, and whichever side the rule lies on.
      // (Strokes of one rule start together: a piece in several paints may
      // hold the same rule again further along.)
      const rank = placement.decorations
        .filter((peer) => sameContinuousStyle(peer, decoration)
          && sameCoordinateWithinFloatingPrecision(peer.from.xPt, decoration.from.xPt))
        .sort(byY)
        .indexOf(decoration);
      const ranked = active
        .filter((candidate) => sameContinuousDecoration(candidate.decoration, decoration))
        .sort((left, right) => byY(left.decoration, right.decoration))[rank];
      const prior = ranked && !consumed.has(ranked) ? ranked : undefined;
      if (prior) {
        consumed.add(prior);
        const owner = placements[prior.placementIndex];
        if (!owner || (owner.kind !== 'text' && owner.kind !== 'tab') || !owner.decorations) {
          throw new Error('Continuous decoration owner left the retained line');
        }
        const ownerDecorations = [...owner.decorations];
        const merged = mergedContinuousDecoration(prior.decoration, decoration, overSide);
        ownerDecorations[prior.decorationIndex] = merged;
        placements[prior.placementIndex] = { ...owner, decorations: ownerDecorations };
        nextActive.push({ ...prior, decoration: merged });
      } else {
        const decorationIndex = retained.length;
        retained.push(decoration);
        nextActive.push({ placementIndex, decorationIndex, decoration });
      }
    }
    placements[placementIndex] = { ...placement, decorations: retained };
    active = nextActive;
  });
}

/**
 * Finalizes the parser-independent paragraph acquisition snapshot. All coordinates
 * are scale-1 points; subsequent Canvas paint is a pure viewport transform.
 */
/** `word-vertical-underline-over-side`: reflect each underline across the
 * centre of its own font box, onto the logical side that the line's paint
 * frame turns to the physical right (the over side of a vertical line).
 * Strikethrough and overline keep their geometry. */
export function overSideUnderlines(
  decorations: readonly TextDecorationLayout[] | undefined,
  centrePt: number,
): readonly TextDecorationLayout[] | undefined {
  return decorations?.map((decoration) => (
    decoration.kind !== 'underline' ? decoration : {
      ...decoration,
      from: { ...decoration.from, yPt: 2 * centrePt - decoration.from.yPt },
      to: { ...decoration.to, yPt: 2 * centrePt - decoration.to.yPt },
      ...(decoration.path ? {
        path: decoration.path.map((point) => ({ ...point, yPt: 2 * centrePt - point.yPt })),
      } : {}),
    }
  ));
}

/** `word-vertical-underline-over-side`: upright vertical lines whose paint
 * frame (section frame x line frame) turns the logical top to the physical
 * right. */
export function underlinesOverSide(
  environment: Pick<ParagraphMeasurementEnvironment, 'verticalCJK' | 'verticalPageFrame' | 'pageWritingMode'>,
): boolean {
  return environment.verticalCJK === true
    && logicalBlockStartIsPhysicalRight(environment.pageWritingMode, linesBlockReflected(environment));
}

/** Whether a paragraph's lines carry the block-reflected line frame
 * (`word-section-tblrv-line-strip`): those laid out in a vertical-lr page
 * frame. */
export function linesBlockReflected(
  environment: Pick<ParagraphMeasurementEnvironment, 'verticalPageFrame' | 'pageWritingMode'>,
): boolean {
  return environment.verticalPageFrame === true && environment.pageWritingMode === 'vertical-lr';
}
