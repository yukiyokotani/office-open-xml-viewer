import type {
  BorderSegment,
  LayoutRect,
  PointPt,
  RetainedGlyphPaintOperation,
  RetainedRunBorderFacts,
  TextClusterLayout,
  TextDecorationLayout,
} from './types.js';
import { DECORATION_LINE_WIDTH_EM, gridStepsWithin } from '@silurus/ooxml-core';
import { retainedBorderTreatment } from './border-treatment.js';
import type { GlyphInkBounds, GlyphMeasurement } from './text.js';

export interface ShapedLeaderInput extends Omit<RetainedGlyphPaintOperation, 'text' | 'origin'> {
  readonly interval: LayoutRect;
  readonly baselinePt: number;
  readonly glyph: string;
  readonly advancePt: number;
  /** WORD_TAB_LEADER_GRID: the glyphs stand at whole advances from x 0. */
  readonly onGrid?: boolean;
}

/** ECMA-376 §17.3.1.37 requires the selected leader character to repeat through
 * the tab interval. The selected-face advance is acquired before this function;
 * the unoccupied residual is split evenly at both ends, unless the glyphs
 * stand on the grid of {@link WORD_TAB_LEADER_GRID}. */
export function leaderGlyphOrigins(
  input: ShapedLeaderInput,
): readonly RetainedGlyphPaintOperation[] {
  if (!Number.isFinite(input.advancePt) || input.advancePt <= 0) {
    throw new RangeError('Tab leader glyph advance must be finite and positive');
  }
  const { xPt, widthPt } = input.interval;
  const glyphAt = leaderGlyphAt(input);
  if (input.onGrid) return gridStepsWithin(xPt, widthPt, input.advancePt).map(glyphAt);
  const count = Math.floor(widthPt / input.advancePt);
  const firstPt = xPt + (widthPt - count * input.advancePt) / 2;
  return Array.from({ length: count }, (_, index) => glyphAt(firstPt + index * input.advancePt));
}

/** One leader glyph of a tab, as a function of its x. */
export const leaderGlyphAt = (
  input: Omit<ShapedLeaderInput, 'interval' | 'advancePt' | 'onGrid'>,
) => (xPt: number): RetainedGlyphPaintOperation => ({
  text: input.glyph,
  origin: { xPt, yPt: input.baselinePt },
  fontRoute: input.fontRoute,
  fontSizePt: input.fontSizePt,
  fontWeight: input.fontWeight,
  fontStyle: input.fontStyle,
  color: input.color,
});

type RetainedInkMetric = Pick<GlyphMeasurement, 'ascentPt' | 'descentPt' | 'inkBounds'>;

function inkTop(metric: RetainedInkMetric): number {
  return -(metric.inkBounds?.ascentPt ?? metric.ascentPt);
}

function inkBottom(metric: RetainedInkMetric): number {
  return metric.inkBounds?.descentPt ?? metric.descentPt;
}

function inkStrokeWidth(metric: RetainedInkMetric): number {
  const inkHeight = metric.inkBounds
    ? metric.inkBounds.ascentPt + metric.inkBounds.descentPt
    : Math.min(metric.ascentPt, metric.descentPt);
  if (!Number.isFinite(inkHeight) || inkHeight <= 0) {
    throw new Error('Retained decoration probe requires positive selected-face ink');
  }
  return inkHeight;
}

/**
 * The ink of the glyph a rule is taken from (`_` or `-`) on an engine that
 * clamps ink extents at the baseline. WebKit reports the ink of every glyph
 * as reaching at least the baseline, so the far edge of the glyph is measured
 * and its near edge, and with it the thickness, is not. A hyphen whose ink
 * ends exactly on the baseline tells such an engine (a text face draws it
 * above the baseline).
 * The rule keeps the measured edge and takes the library's thickness for
 * rules whose own cannot be read.
 */
function clampedRuleProbe<Metric extends RetainedInkMetric>(
  glyph: '_' | '-',
  probe: Metric,
  hyphen: () => RetainedInkMetric,
  fontSizePt: number,
): Metric {
  const ink = probe.inkBounds;
  if (!ink || (glyph === '_' ? ink.ascentPt : ink.descentPt) !== 0
    || (glyph === '_' ? hyphen() : probe).inkBounds?.descentPt !== 0) return probe;
  const widthPt = fontSizePt * DECORATION_LINE_WIDTH_EM;
  const reachPt = glyph === '_' ? ink.descentPt : ink.ascentPt;
  if (!(reachPt > widthPt)) return probe;
  return { ...probe, inkBounds: { ...ink, ...(glyph === '_'
    ? { ascentPt: widthPt - reachPt } : { descentPt: widthPt - reachPt }) } };
}

/** The size `_` and `-` are measured at for a rule. Chromium gives the ink of
 * a glyph as the whole pixels that hold it (a low line of 0.45px under 9px
 * text as 2px, from the baseline down); measured large, the same rounding is
 * below a hundredth of the em. Above 256px it measures outlines and rounds
 * to 1/64 em instead. */
const RULE_PROBE_SIZE_PT = 200;

/** The ink a rule of text of `fontSizePt` is taken from: that of `_` or `-`
 * in the selected face. `measure` gives a glyph's metric at a font size. */
export function ruleProbe(
  glyph: '_' | '-',
  measure: (glyph: '_' | '-', fontSizePt: number) => RetainedInkMetric,
  fontSizePt: number,
): RetainedInkMetric {
  const large = clampedRuleProbe(glyph, measure(glyph, RULE_PROBE_SIZE_PT),
    () => measure('-', RULE_PROBE_SIZE_PT), RULE_PROBE_SIZE_PT);
  const scale = fontSizePt / RULE_PROBE_SIZE_PT;
  const ink = large.inkBounds;
  return {
    ascentPt: large.ascentPt * scale,
    descentPt: large.descentPt * scale,
    ...(ink ? { inkBounds: {
      xMinPt: ink.xMinPt * scale, xMaxPt: ink.xMaxPt * scale,
      ascentPt: ink.ascentPt * scale, descentPt: ink.descentPt * scale,
    } } : {}),
  };
}

function underlineStyle(authored: string | undefined): TextDecorationLayout['style'] {
  if (authored === 'double' || authored === 'dbl') return 'double';
  if (authored?.includes('dot')) return 'dotted';
  if (authored?.includes('dash')) return 'dashed';
  if (authored?.includes('wave')) return 'wavy';
  return 'solid';
}

export function retainedWavePath(
  from: PointPt,
  to: PointPt,
  strokeWidthPt: number,
  /** -1 starts the wave toward logical top (horizontal underline), 1 toward
   * logical bottom (an underline reflected to the over side). */
  phase: -1 | 1 = -1,
): readonly PointPt[] {
  const widthPt = Math.max(0, to.xPt - from.xPt);
  const stepPt = strokeWidthPt * 2;
  const count = Math.max(1, Math.ceil(widthPt / stepPt));
  return Array.from({ length: count + 1 }, (_, index) => ({
    xPt: from.xPt + widthPt * index / count,
    yPt: from.yPt + (index % 2 === 0 ? phase : -phase) * strokeWidthPt / 2,
  }));
}

/** The phase a retained wave path was generated with, so regenerating it
 * (merging, trimming) keeps a reflected wave reflected. */
export function retainedWavePhase(decoration: Readonly<{ from: PointPt; path?: readonly PointPt[] }>): -1 | 1 {
  const first = decoration.path?.[0];
  return first !== undefined && first.yPt > decoration.from.yPt ? 1 : -1;
}

/** Retains underline and strike geometry from selected-face glyph probes. `_`
 * supplies the face's low-line position/thickness
 * (`word-underline-face-position`); `-` supplies the strike
 * (`word-strike-geometry`). */
export function retainedTextDecorations(input: Readonly<{
  origin: PointPt;
  advancePt: number;
  color: string;
  underline?: Readonly<{ authoredStyle?: string; color: string; probe: RetainedInkMetric }>;
  strike?: Readonly<{
    double: boolean;
    probe: RetainedInkMetric;
  }>;
}>): readonly TextDecorationLayout[] {
  const decorations: TextDecorationLayout[] = [];
  const rightPt = input.origin.xPt + input.advancePt;
  if (input.underline) {
    const nativeWidthPt = inkStrokeWidth(input.underline.probe);
    // Half the distance from the baseline to the upper edge of the low line.
    const thickTopPt = input.underline.authoredStyle === 'thick'
      ? Math.max(0, inkTop(input.underline.probe) / 2) : undefined;
    // `word-thick-underline-geometry`
    const strokeWidthPt = thickTopPt === undefined
      ? nativeWidthPt : nativeWidthPt / 2 + Math.max(1, thickTopPt);
    const centerPt = input.origin.yPt + (thickTopPt === undefined
      ? (inkTop(input.underline.probe) + inkBottom(input.underline.probe)) / 2
      : thickTopPt + strokeWidthPt / 2);
    const style = underlineStyle(input.underline.authoredStyle);
    const common = {
      kind: 'underline' as const,
      ...(input.underline.authoredStyle === undefined
        ? {} : { authoredStyle: input.underline.authoredStyle }),
      color: input.underline.color,
      widthPt: strokeWidthPt,
    };
    if (style === 'double') {
      const secondCenterPt = centerPt + strokeWidthPt * 2;
      decorations.push(
        { ...common, style: 'solid', from: { xPt: input.origin.xPt, yPt: centerPt }, to: { xPt: rightPt, yPt: centerPt } },
        { ...common, style: 'solid', from: { xPt: input.origin.xPt, yPt: secondCenterPt }, to: { xPt: rightPt, yPt: secondCenterPt } },
      );
    } else {
      const from = { xPt: input.origin.xPt, yPt: centerPt };
      const to = { xPt: rightPt, yPt: centerPt };
      decorations.push({
        ...common,
        style,
        from,
        to,
        ...(style === 'wavy' ? { path: retainedWavePath(from, to, strokeWidthPt) } : {}),
        ...(style === 'dotted' ? { dashPatternPt: [strokeWidthPt, strokeWidthPt * 2] } : {}),
        ...(style === 'dashed' ? { dashPatternPt: [strokeWidthPt * 4, strokeWidthPt * 3] } : {}),
      });
    }
  }
  if (input.strike) {
    const strokeWidthPt = inkStrokeWidth(input.strike.probe);
    const centerPt = input.origin.yPt
      + (inkTop(input.strike.probe) + inkBottom(input.strike.probe)) / 2;
    const centersPt = input.strike.double
      ? [centerPt - strokeWidthPt, centerPt + strokeWidthPt] : [centerPt];
    for (const yPt of centersPt) decorations.push({
      kind: 'strikethrough', color: input.color, widthPt: strokeWidthPt, style: 'solid',
      from: { xPt: input.origin.xPt, yPt }, to: { xPt: rightPt, yPt },
    });
  }
  return decorations;
}

export interface RetainedEmphasisClusterInk {
  readonly text: string;
  readonly range: TextClusterLayout['range'];
  readonly ink: GlyphInkBounds;
}

export interface RetainedEmphasisMarkInput extends Omit<
  RetainedGlyphPaintOperation,
  'text' | 'origin'
> {
  readonly inkBounds: GlyphInkBounds;
}

/** ECMA-376 §17.18.24 leaves the emphasis glyph implementation-dependent.
 * Acquisition therefore retains the actual selected authored glyph once per
 * non-space source cluster. Ink is used only to place the selected glyph; its
 * outline (including ○'s hollow counter and ﹅'s comma shape) stays font-owned. */
export function retainedEmphasisGlyphs(input: Readonly<{
  authored: string;
  glyph: string;
  origin: PointPt;
  clusters: readonly TextClusterLayout[];
  clusterInk: readonly RetainedEmphasisClusterInk[];
  mark: RetainedEmphasisMarkInput;
  scaleX: number;
  /** The colour of the mark over the cluster at a source offset, where the
   * piece holds several (TextPlacement.paintSpans). */
  colorAt?: (offset: number) => RetainedEmphasisMarkInput['color'];
  /** By cluster: the left edge of the cluster's glyph where it is painted,
   * when that is not its logical pen from `origin` (a piece with
   * right-to-left text paints in visual order). */
  glyphStartsPt?: readonly number[];
}>): readonly RetainedGlyphPaintOperation[] {
  const markWidthPt = input.mark.inkBounds.xMaxPt - input.mark.inkBounds.xMinPt;
  const markHeightPt = input.mark.inkBounds.ascentPt + input.mark.inkBounds.descentPt;
  if (!(markWidthPt > 0) || !(markHeightPt > 0)) {
    throw new Error('Retained emphasis glyph requires positive selected-face ink bounds');
  }
  const operations: RetainedGlyphPaintOperation[] = [];
  for (const ink of input.clusterInk) {
    if (/^\s+$/u.test(ink.text)) continue;
    const index = input.clusters.findIndex((candidate) =>
      candidate.range.start === ink.range.start && candidate.range.end === ink.range.end);
    const cluster = input.clusters[index];
    if (!cluster) throw new Error('Retained emphasis cluster ink does not match shaped cluster geometry');
    // The ink is measured from the cluster's pen, which a cluster that is a
    // whole grid cell keeps inside its advance (glyphOffsetPt).
    const penPt = input.glyphStartsPt?.[index]
      ?? input.origin.xPt + cluster.offset.xPt + (cluster.glyphOffsetPt ?? 0);
    const baseLeftPt = penPt + ink.ink.xMinPt * input.scaleX;
    const baseRightPt = penPt + ink.ink.xMaxPt * input.scaleX;
    const markOriginXPt = (baseLeftPt + baseRightPt) / 2
      - (input.mark.inkBounds.xMinPt + input.mark.inkBounds.xMaxPt) / 2;
    const above = input.authored !== 'underDot';
    const markBaselinePt = above
      ? input.origin.yPt - ink.ink.ascentPt - input.mark.inkBounds.descentPt
      : input.origin.yPt + ink.ink.descentPt + input.mark.inkBounds.ascentPt;
    operations.push({
      text: input.glyph,
      origin: { xPt: markOriginXPt, yPt: markBaselinePt },
      fontRoute: input.mark.fontRoute,
      fontSizePt: input.mark.fontSizePt,
      fontWeight: input.mark.fontWeight,
      fontStyle: input.mark.fontStyle,
      color: input.colorAt?.(ink.range.start) ?? input.mark.color,
      inkBounds: input.mark.inkBounds,
    });
  }
  return operations;
}

export interface RunBorderFragmentInput {
  readonly bounds: LayoutRect;
  readonly trailingSlackPt: number;
  readonly border: RetainedRunBorderFacts;
}

function sameRunBorder(a: RetainedRunBorderFacts, b: RetainedRunBorderFacts): boolean {
  return a.val === b.val
    && a.color === b.color
    && a.widthPt === b.widthPt
    && a.spacePt === b.spacePt
    && a.themeColor === b.themeColor
    && a.themeTint === b.themeTint
    && a.themeShade === b.themeShade
    && a.shadow === b.shadow
    && a.frame === b.frame;
}

/** Builds one four-edge rectangle for each visually adjacent equal border group.
 * Callers pass the exact justification slack owned by each visual fragment. */
export function groupedRunBorderFragments(
  inputs: readonly RunBorderFragmentInput[],
): readonly BorderSegment[] {
  const output: BorderSegment[] = [];
  let index = 0;
  while (index < inputs.length) {
    const first = inputs[index]!;
    let end = index + 1;
    let rightPt = first.bounds.xPt + first.bounds.widthPt + first.trailingSlackPt;
    while (end < inputs.length) {
      const next = inputs[end]!;
      if (!sameRunBorder(first.border, next.border)
        || Math.abs(next.bounds.xPt - rightPt) > 1e-6
        || next.bounds.yPt !== first.bounds.yPt
        || next.bounds.heightPt !== first.bounds.heightPt) break;
      rightPt = next.bounds.xPt + next.bounds.widthPt + next.trailingSlackPt;
      end += 1;
    }
    const left = first.bounds.xPt - first.border.spacePt;
    const top = first.bounds.yPt - first.border.spacePt;
    const right = rightPt + first.border.spacePt;
    const bottom = first.bounds.yPt + first.bounds.heightPt + first.border.spacePt;
    const common = {
      color: first.border.color,
      widthPt: first.border.widthPt,
      ...retainedBorderTreatment(first.border.val, first.border.widthPt),
    } as const;
    output.push(
      { ...common, edge: 'top', from: { xPt: left, yPt: top }, to: { xPt: right, yPt: top } },
      { ...common, edge: 'right', from: { xPt: right, yPt: top }, to: { xPt: right, yPt: bottom } },
      { ...common, edge: 'bottom', from: { xPt: left, yPt: bottom }, to: { xPt: right, yPt: bottom } },
      { ...common, edge: 'left', from: { xPt: left, yPt: top }, to: { xPt: left, yPt: bottom } },
    );
    index = end;
  }
  return output;
}
