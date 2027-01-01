// The numbering marker of a paragraph: its plan, its window on the first line
// and its placements.
import { verticalGlyphFlow } from '../line-breaker/segment-builder.js';
import { compatOf } from './compat-profile.js';
import { WORD_NUMBERING_MARKER_POSITION } from './line-compatibility.js';
import type { ParagraphLayoutContext } from '../layout-context.js';
import type { MeasuredParagraph, ParagraphMeasurementEnvironment } from '../paragraph-measure.js';
import type { TrackChangeMarkup } from './track-changes.js';
import {
  numberingMarkerPhysicalLeft,
  numberingMarkerKerning,
  resolveNumberingMarkerGeometry,
  shapeNumberingMarkerText,
} from './numbering-marker.js';
import { clampedRuleProbe, retainedTextDecorations } from './retained-typography.js';
import type { ParagraphAcquisitionInput } from './text.js';
import type { LineLayout, TextDecorationLayout, TextPlacement } from './types.js';
import { overSideUnderlines, sameCoordinateWithinFloatingPrecision } from './line-decorations.js';
import { planLine } from './line-plan.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';

export interface RetainedNumberingPlan {
  readonly bodyOffsetPt: number;
  readonly markerText: string;
  readonly markerWidthPt: number;
  readonly markerShiftPt: number;
  readonly shape: NonNullable<ReturnType<typeof shapeNumberingMarkerText>>['shape'] | null;
  readonly lineBox?: import('./numbering-marker.js').NumberingMarkerLineBox;
  readonly verticalCells?: import('./numbering-marker.js').NumberingMarkerGeometry['verticalCells'];
}

export function retainedNumberingPlan(
  paragraph: ParagraphAcquisitionInput,
  context: ParagraphLayoutContext,
  options: Pick<ParagraphAcquisitionOptions, 'environment'>,
): RetainedNumberingPlan | undefined {
  const numbering = paragraph.numbering;
  if (!numbering) return undefined;
  if (context.numberingMarkerGeometry) return context.numberingMarkerGeometry;
  const markerInput = paragraph.numberingMarkerShapeInput;
  const service = options.environment.layoutServices?.text;
  if (!markerInput || !service) return undefined;
  return resolveNumberingMarkerGeometry(numbering, markerInput, {
    // Marker alignment is authored at the hanging-indent reference. The
    // context's firstIndentPt is already the resolved BODY offset.
    authoredFirstIndentPt: paragraph.indentFirst,
    leadingIndentPt: context.baseRtl ? context.physicalIndentRightPt : context.physicalIndentLeftPt,
    tabStops: paragraph.tabStops,
    defaultTabPt: context.defaultTabPt,
    ...(options.environment.compat ? { compat: options.environment.compat } : {}),
    verticalGlyphs: verticalGlyphFlow(options.environment) ? options.environment.verticalGlyphMeasurement : undefined,
  }, service);
}

/** An ordinary top-level paragraph of the main body, whatever environment its
 * caller carries. */
function ordinaryBodyRoot(options: Pick<ParagraphAcquisitionOptions,
  'source' | 'ordinaryFlow' | 'anchorCellBounds'>): boolean {
  return options.source.story === 'body' && options.source.storyInstance === 'body'
    && options.source.path.length === 1 && options.ordinaryFlow && options.anchorCellBounds === undefined;
}

/** WORD_AUTO_MULTIPLE_LINE_PAGE_FIT's measured story: an ordinary top-level
 * main-body paragraph, not framed, anchored in a cell or a text-frame group
 * member. The section's columns and page bottom are the paginator's. */
export function wordAutoMultipleOverhangScope(
  paragraph: Pick<ParagraphAcquisitionInput, 'framePr'>,
  options: Pick<ParagraphAcquisitionOptions,
    'source' | 'ordinaryFlow' | 'anchorCellBounds' | 'frameGroupMember'>,
): boolean {
  return ordinaryBodyRoot(options) && !paragraph.framePr && options.frameGroupMember !== true;
}

/** The measured frame belongs to ordinary root body paragraphs, never a
 * frame, story, table cell, compatibility shape or active document grid.
 * Keep this semantic admission identical in the reusable line-cache key. */
export function numberedWindowScopeEligible(options: Pick<ParagraphAcquisitionOptions,
  'source' | 'ordinaryFlow' | 'anchorCellBounds' | 'context'>): boolean {
  return options.source.story === 'body' && options.source.storyInstance === 'body'
    && options.source.path.length === 1 && options.ordinaryFlow
    && options.anchorCellBounds === undefined && !options.context.runDirectionUnauthored
    && !options.context.lineGrid.active && !options.context.characterGrid.active;
}

/** Body start for a numbered first line whose marker leading edge a float
 * moved (WrapLayoutCtx.numberingFirstLine; issue #1883). */
export function numberingFirstLineWindow(
  paragraph: ParagraphAcquisitionInput,
  context: ParagraphLayoutContext,
  options: Pick<ParagraphAcquisitionOptions, 'environment' | 'source' | 'ordinaryFlow' | 'anchorCellBounds' | 'context'>,
  ownsUnresolvedFloatFrame: boolean,
): NonNullable<import('../line-breaker/model.js').WrapLayoutCtx['numberingFirstLine']> | undefined {
  const numbering = paragraph.numbering;
  const markerInput = paragraph.numberingMarkerShapeInput;
  const service = options.environment.layoutServices?.text;
  // Same admission as applyNumberingBodyOffset (numbering-marker.ts).
  if (!numbering || !markerInput || !service
    || (numbering.text === '' && numbering.picBulletImagePath == null)) return undefined;
  // `word-numbered-window-frame` (modes absent/12/14): marker,
  // custom stops and automatic grid follow each actual column float window;
  // the implicit hanging stop remains at max(indent, window). This is NOT
  // Part4 §14.8.3.12's true-flag full-relative-indent rule. Preserve true,
  // modern, RTL, non-left markers/suffixes and unsupported geometry unchanged.
  // Part4 §14.8.3.16/.31 can remove the implicit stop; either true setting
  // therefore also stays outside this observed frame, not normalized to false.
  // Querying only the indented band loses an exclusion before/equal to its
  // first edge; one column-owned frame must drive admission AND retained paint.
  // Controls distinguish implicit/custom/grid stops, equality and pre-start
  // floats, narrow multi-gap heads and tight windows. Empty items, positive
  // first indents, non-left stops and out-of-column authored starts are outside
  // this observed class. Widths/heads/grid intervals stay source-measured.
  // Only self-owned, initially unresolved floats were measured. External/mixed
  // exclusions and pre-resolved wrap contexts retain the established frame.
  // East Asian hanging composition is unmeasured by this legacy Latin class.
  const numberedWindowFrameApplies = ownsUnresolvedFloatFrame && !context.hasEastAsianText && numberedWindowScopeEligible(options) && !context.baseRtl && !options.environment.verticalCJK
    && !options.environment.verticalPageFrame
    && compatOf(options.environment).numberedWindowFrame
    && (paragraph.alignment == null || paragraph.alignment === 'left' || paragraph.alignment === 'start')
    && (numbering.jc == null || numbering.jc === 'left') && (numbering.suff || 'tab') === 'tab'
    && !numbering.picBulletImagePath && paragraph.indentFirst <= 0
    && context.physicalIndentLeftPt + paragraph.indentFirst >= 0
    && paragraph.tabStops.every(stop => stop.alignment === 'left')
    && paragraph.runs.some(run => run.type === 'text' && run.text.trim().length > 0);
  return {
    authoredFirstIndentPx: paragraph.indentFirst,
    ...(numberedWindowFrameApplies ? { columnOriginInsetPx: context.physicalIndentLeftPt } : {}),
    bodyIndentAt: (markerLeadingEdgePx) => resolveNumberingMarkerGeometry(numbering, markerInput, {
      authoredFirstIndentPt: markerLeadingEdgePx,
      ...(numberedWindowFrameApplies ? { suffixFrameOriginPt: markerLeadingEdgePx - paragraph.indentFirst } : {}),
      // Tab stops are measured from the leading margin: the right one in RTL.
      leadingIndentPt: context.baseRtl ? context.physicalIndentRightPt : context.physicalIndentLeftPt,
      tabStops: paragraph.tabStops,
      defaultTabPt: context.defaultTabPt,
      ...(options.environment.compat ? { compat: options.environment.compat } : {}),
      verticalGlyphs: verticalGlyphFlow(options.environment) ? options.environment.verticalGlyphMeasurement : undefined,
    }, service).bodyOffsetPt,
  };
}

export function numberingAlignedLeadingEdgePt(
  plan: RetainedNumberingPlan,
  context: ParagraphLayoutContext,
  paragraphXPt: number,
  availableWidthPt: number,
  line: LineLayout,
  lineStartCompressionPt: number,
  moved?: Readonly<{ leadingEdgePx: number; authoredFirstIndentPt: number }>,
): number {
  // A float moved the marker's leading edge (numberingFirstLineWindow): the
  // aligned edge is chosen so that numberingMarkerPhysicalLeft puts the
  // marker's logical start at that edge.
  if (moved) {
    const offsetPt = moved.leadingEdgePx - moved.authoredFirstIndentPt;
    return context.baseRtl ? paragraphXPt + availableWidthPt - offsetPt : paragraphXPt + offsetPt;
  }
  // Non-empty lines retain their aligned body bounds. A numbering-only line has
  // zero width and therefore retains the paragraph frame origin instead of a
  // body origin with the resolved marker suffix offset applied.
  if (line.bounds.widthPt <= 0) {
    return context.baseRtl ? paragraphXPt + availableWidthPt : paragraphXPt;
  }
  // WORD_TOP_LINE_PUNCTUATION_COMPRESSION moves the text, not its label.
  return context.baseRtl
    ? line.bounds.xPt + line.bounds.widthPt + plan.bodyOffsetPt
    : line.bounds.xPt + lineStartCompressionPt - plan.bodyOffsetPt;
}

/** WORD_NUMBERING_MARKER_POSITION: how far the marker stands above the
 * baseline of its line. An upright vertical line keeps it on the axis. */
export function numberingMarkerPositionPt(
  paragraph: ParagraphAcquisitionInput,
  environment: Pick<ParagraphMeasurementEnvironment, 'verticalCJK' | 'verticalFrameLines'>,
): number {
  void WORD_NUMBERING_MARKER_POSITION;
  return environment.verticalCJK === true || environment.verticalFrameLines !== undefined
    ? 0 : paragraph.numberingMarkerShapeInput?.positionPt ?? 0;
}

export function numberingMarkerPlacements(
  plan: RetainedNumberingPlan,
  paragraph: ParagraphAcquisitionInput,
  context: ParagraphLayoutContext,
  paragraphXPt: number,
  availableWidthPt: number,
  line: LineLayout,
  lineStartCompressionPt: number,
  movedLeadingEdgePx?: number,
  markup?: TrackChangeMarkup,
  baselinePt = line.baselinePt,
): readonly TextPlacement[] {
  if (!plan.shape || plan.markerText === '') return [];
  // A hidden label (level rPr w:vanish) keeps its placement and geometry for
  // every consumer (borders, shading, line boxes); paint and the text layer skip it.
  const hidden = paragraph.numberingMarkerShapeInput?.hidden === true;
  const shape = plan.shape;
  const markerLeftPt = numberingMarkerPhysicalLeft({
    baseRtl: context.baseRtl,
    alignedLeadingEdgePt: numberingAlignedLeadingEdgePt(
      plan,
      context,
      paragraphXPt,
      availableWidthPt,
      line,
      lineStartCompressionPt,
      movedLeadingEdgePx === undefined ? undefined
        : { leadingEdgePx: movedLeadingEdgePx, authoredFirstIndentPt: paragraph.indentFirst },
    ),
    authoredFirstIndentPt: paragraph.indentFirst,
    markerShiftPt: plan.markerShiftPt,
    markerWidthPt: plan.markerWidthPt,
  });
  const rangeBase = -plan.markerText.length;
  const color: TextPlacement['color'] = markup
    ? { kind: 'explicit', color: markup.color }
    : paragraph.numbering?.color
    ? { kind: 'explicit', color: `#${paragraph.numbering.color}` }
    : paragraph.numbering?.colorAuto
      ? { kind: 'auto' }
      : paragraph.paragraphMarkColor
        ? { kind: 'explicit', color: `#${paragraph.paragraphMarkColor}` }
        : { kind: 'default' };
  let spanOffsetPt = 0;
  return shape.spans.map((span, spanIndex) => {
    const offsetPt = spanOffsetPt;
    const fontSizePt = paragraph.numberingMarkerShapeInput?.fontSizePt ?? span.ascentPt + span.descentPt;
    const kerning = numberingMarkerKerning(paragraph.numberingMarkerShapeInput, span.text);
    // WORD_VERTICAL_LINE_CENTRED_BOX: the label of an upright vertical line
    // paints the cells its text would: East Asian characters stand upright in
    // their vertical forms, others are turned, all centred on the axis.
    const cells = plan.verticalCells?.[spanIndex];
    const advancePt = cells ? cells.reduce((sum, cell) => sum + cell.advancePt, 0) : span.advancePt;
    spanOffsetPt += advancePt;
    const shaped = shape.clusters
      ?.filter((cluster) => cluster.range.start >= span.start && cluster.range.end <= span.end)
      .map((cluster) => ({
        range: { start: rangeBase + cluster.range.start, end: rangeBase + cluster.range.end },
        offset: { xPt: cluster.offsetPt - offsetPt, yPt: 0 },
        advancePt: cluster.advancePt,
      }));
    let penPt = 0;
    const clusters = cells
      ? cells.flatMap((cell) => {
          const startPt = penPt;
          penPt += cell.advancePt;
          const range = {
            start: rangeBase + span.start + cell.range.start, end: rangeBase + span.start + cell.range.end,
          };
          // A turned cell keeps its shaped graphemes, from the cell's pen.
          const turned = cell.orientation === 'sideways'
            ? shaped?.filter((cluster) => cluster.range.start >= range.start && cluster.range.end <= range.end) ?? []
            : [];
          return turned.length > 0
            ? turned.map((cluster) => ({
                ...cluster, offset: { xPt: startPt + cluster.offset.xPt - turned[0]!.offset.xPt, yPt: 0 },
              }))
            : [{ range, offset: { xPt: startPt, yPt: 0 }, advancePt: cell.advancePt }];
        })
      : shaped ?? [{
          range: { start: rangeBase + span.start, end: rangeBase + span.end },
          offset: { xPt: 0, yPt: 0 }, advancePt: span.advancePt,
        }];
    const xPt = markerLeftPt + offsetPt;
    const fontBox = {
      xPt, yPt: baselinePt - span.ascentPt,
      widthPt: advancePt, heightPt: span.ascentPt + span.descentPt,
    };
    return {
      kind: 'text', role: 'numbering-marker', text: span.text,
      ...(hidden ? { hidden: true as const } : {}),
      range: { start: rangeBase + span.start, end: rangeBase + span.end },
      origin: { xPt, yPt: baselinePt },
      bounds: cells ? { ...fontBox, yPt: baselinePt - fontBox.heightPt / 2 } : fontBox,
      ...(cells ? { highlightBounds: fontBox } : {}),
      advancePt, clusters,
      paintOps: cells ? cells.map((cell) => ({
        text: cell.text,
        range: { start: rangeBase + span.start + cell.range.start, end: rangeBase + span.start + cell.range.end },
        offset: { xPt: cell.originPt, yPt: 0 }, letterSpacingPt: 0, scaleX: 1,
        direction: context.baseRtl ? 'rtl' as const : 'ltr' as const, kerning,
        writingMode: 'vertical-rl' as const,
        glyphOrientation: cell.orientation,
        ...(cell.verticalFeature ? { verticalFeature: true as const } : {}),
        glyphOffsetPt: cell.drawOffsetPt,
      })) : [{
        text: span.text,
        range: { start: rangeBase + span.start, end: rangeBase + span.end },
        offset: { xPt: 0, yPt: 0 }, letterSpacingPt: 0, scaleX: 1,
        direction: context.baseRtl ? 'rtl' : 'ltr', kerning,
        writingMode: 'horizontal-tb',
      }],
      color, fontRoute: span.fontRoute, fontSizePt,
      fontWeight: span.font.weight, fontStyle: span.font.style,
      direction: context.baseRtl ? 'rtl' : 'ltr', decorations: [],
    } satisfies TextPlacement;
  });
}

/** `word-track-change-decoration`: `line` with the number of an inserted
 * paragraph (`markers`, already in the revision colour) before its text, and
 * the insertion's underline from the number through its suffix. Where the
 * insertion's own underline starts at the text, that rule is extended, so one
 * rule runs under both whatever the face of the number. */
export function lineWithInsertedNumber(
  line: LineLayout,
  markers: readonly TextPlacement[],
  markup: TrackChangeMarkup,
  plan: RetainedNumberingPlan,
  paragraph: ParagraphAcquisitionInput,
  options: Pick<ParagraphAcquisitionOptions, 'environment'>,
  baseRtl: boolean,
  overSide: boolean,
): LineLayout {
  const placements: LineLayout['placements'] = [...markers, ...line.placements];
  const first = markers[0]!;
  if (first.hidden) return { ...line, placements };
  const leftPt = first.bounds.xPt;
  const rightPt = leftPt + plan.markerWidthPt;
  const empty = line.bounds.widthPt <= 0;
  const suffixPt = plan.bodyOffsetPt - paragraph.indentFirst - plan.markerShiftPt - plan.markerWidthPt;
  const textEdgePt = baseRtl
    ? empty ? leftPt - suffixPt : line.bounds.xPt + line.bounds.widthPt
    : empty ? rightPt + suffixPt : line.bounds.xPt;
  const extended = placements.findIndex((placement) => (placement.kind === 'text' || placement.kind === 'tab')
    && placement.decorations?.some(continues));
  function continues(rule: TextDecorationLayout): boolean {
    return rule.kind === 'underline' && rule.style === 'solid' && rule.color === markup.color
      && sameCoordinateWithinFloatingPrecision(baseRtl ? rule.to.xPt : rule.from.xPt, textEdgePt);
  }
  if (extended >= 0) {
    return { ...line, placements: placements.map((placement, index) => index !== extended
      || (placement.kind !== 'text' && placement.kind !== 'tab') ? placement : {
        ...placement,
        decorations: placement.decorations!.map((rule) => !continues(rule) ? rule : baseRtl
          ? { ...rule, to: { ...rule.to, xPt: rightPt } }
          : { ...rule, from: { ...rule.from, xPt: leftPt } }),
      }) };
  }
  const input = paragraph.numberingMarkerShapeInput;
  const glyphProbe = (glyph: string) =>
    input && shapeNumberingMarkerText(input, glyph, 1, options.environment.layoutServices?.text)?.shape.spans[0];
  const measured = glyphProbe('_');
  const probe = measured && clampedRuleProbe('_', measured, () => glyphProbe('-') ?? measured, input!.fontSizePt);
  if (!probe || !plan.shape) return { ...line, placements };
  const fromPt = baseRtl ? Math.min(textEdgePt, leftPt) : leftPt;
  const rules = retainedTextDecorations({
    origin: { xPt: fromPt, yPt: first.origin.yPt },
    advancePt: (baseRtl ? rightPt : Math.max(textEdgePt, rightPt)) - fromPt,
    base: plan.shape,
    color: markup.color,
    underline: { color: markup.color, probe },
  });
  const decorations = overSide
    ? overSideUnderlines(rules, first.origin.yPt + (plan.shape.descentPt - plan.shape.ascentPt) / 2)! : rules;
  return { ...line, placements: [{ ...first, decorations }, ...placements.slice(1)] };
}

/** A mark-only paragraph still owns a real line box and baseline when numbering
 * paints there. Materializing that host through `planLine` keeps the marker on
 * the same retained geometry path as a marker followed by body text. */
export function numberingMarkerHostLine(
  measured: MeasuredParagraph,
  paragraph: ParagraphAcquisitionInput,
  paragraphXPt: number,
  availableWidthPt: number,
  context: ParagraphLayoutContext,
): LineLayout {
  const advancePt = measured.contentEndYPt - measured.contentStartYPt;
  return planLine({
    paragraphXPt,
    availableWidthPt,
    alignment: paragraph.alignment,
    baseRtl: context.baseRtl,
    isFirstLine: true,
    isLastLine: true,
    stretchLastLine: context.stretchLastLine,
    line: {
      range: { start: 0, end: 0 },
      topPt: measured.contentStartYPt,
      baselinePt: measured.markPictureBaselineOffsetPt === undefined
        ? measured.contentEndYPt - measured.lastLineBelowBaselinePt
        : measured.contentStartYPt + measured.markPictureBaselineOffsetPt,
      advancePt,
      xOffsetPt: 0,
      availableWidthPt,
      endsWithBreak: false,
      segments: [],
    },
  });
}
