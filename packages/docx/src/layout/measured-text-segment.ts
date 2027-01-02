// Turns a measured text segment into its planLine input: placement, paint,
// baseline, glyph plan and decorations.
import { paintKey } from '../line-breaker/text-sequence.js';
import {
  hasNativeUnitReceipt,
  hasNativeVisiblePrefix,
} from '../line-breaker/native-unit-contract.js';
import {
  rubyBaseOffsetPx,
  rubyCellOf,
  rubyGuideOriginsPx,
  rubyPieceWideningPx,
  rubyUsesVerticalLine,
} from '../line-breaker/ruby-cell.js';
import { symbolTextCenterPt, symbolTextTurns } from '../line-breaker/vertical-text.js';
import {
  countedSpacingAdvance,
  countSpacingCharacters,
  bidiLevelChanges,
  hasCursiveJoining,
} from '../character-spacing.js';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import {
  charSpacingDeltaPx,
  condensedCharacterAdjustments,
  condensedSpacingMayFloor,
  condensedUnitAdvancesPx,
  condensedUnitsFloor,
  contextualGraphemeAdvances,
  segmentCharacterGridDeltaPx,
  type CondensedAdvanceUnits,
} from '../line-breaker/advance.js';
import {
  wordArabicTextKerned,
  wordEarlierJustifiedSpaceMaximumPt,
  wordKerningApplies,
} from './line-compatibility.js';
import { canvasFontString, createCanvasFontRoute } from '@silurus/ooxml-core';
import { quoteCssFontFamily } from '@silurus/ooxml-core/internal/css-font-family';
import type { LayoutTextSeg, DocGridCtx } from '../line-layout.js';
import {
  effectiveCharacterSpacingPt,
  segLetterSpacingPx,
  widthBalanceSpaceAdjustmentForTextPt,
} from '../line-layout.js';
import {
  calcEffectiveFontPx,
  independentTextShapeRequest,
  sliceTextShapeRequest,
  sliceSemanticSlotSpans,
} from './text.js';
import { plannedCellOwners } from './vertical-glyph-orientation.js';
import { runRules, trackChangeMarkup } from './track-changes.js';
import { wordAutoTextColor, wordRunTextEffects } from './paint-compatibility.js';
import type { DocRun } from '../types.js';
import { ruleProbe, type RetainedEmphasisClusterInk } from './retained-typography.js';
import type { RunTypographyAcquisitionInput } from './typography-input.js';
import { paginationFieldDependency } from './pagination-fields.js';
import {
  wordRunVerticalAlignRaisePt,
  wordSnapToCharsEastAsianCellCount,
} from './line-compatibility.js';
import type { ParagraphLayoutSource } from './text.js';
import type { VerticalGlyphMeasurementService } from './measurement-capabilities.js';
import type { RetainedGlyphPaintOperation, TextClusterLayout, TextPlacement } from './types.js';
import type {
  MeasuredAnchorHostPlanSegment,
  MeasuredTextPlanSegment,
  PaintSpanPlan,
  RetainedInkMetric,
  RetainedTextGeometryPlan,
} from './line-plan-input.js';
import { retainedColorString } from './paragraph-decoration.js';

function retainedTypographyInput(
  run: import('./text.js').ParagraphLayoutRun | undefined,
): RunTypographyAcquisitionInput | undefined {
  if (!run || (run.type !== 'text' && run.type !== 'field')) return undefined;
  return (run as typeof run & Readonly<{
    typographyInput?: RunTypographyAcquisitionInput;
  }>).typographyInput;
}

/** Width of the cluster a floored operation draws, for anchoring the glyph's
 * trailing edge on the pen in RTL paint. Allocation uses the bounded
 * contextual advance instead. Floored operations are never cursive. */
function drawnGlyphAdvancePt(
  segment: LayoutTextSeg,
  drawnText: string,
  scaleX: number,
  fallbackPt: number,
): number {
  if (!segment.textLayoutService || !segment.textShapeRequest) return fallbackPt;
  return segment.textLayoutService.shape({
    ...independentTextShapeRequest(segment.textShapeRequest, drawnText),
    fontSizePt: calcEffectiveFontPx(segment, 1),
    measure: true,
    clusterGeometry: false,
  }).advancePt * scaleX;
}

/** WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH paint of a segment the rule
 * adjusted (LayoutTextSeg.balancedRunSpacingAdjusted). Canvas gives one
 * `fillText` one letterSpacing. Where every cluster's effective spacing is
 * the same (every adjustment, the final one included, is `uniformPt`), the
 * segment paints exactly as a uniformly spaced one does on main: its
 * contextual operation, at that spacing. Otherwise its spacing varies and it
 * paints in groups of equal spacing ({@link textPlanSegment}). */
function balancedPaintSpacing(
  segment: Readonly<Pick<LayoutTextSeg, 'punctuationCompressions'>>,
  clusterEnds: readonly number[],
): Readonly<{ uniformPt: number }> | 'varying' {
  const entries = segment.punctuationCompressions ?? [];
  let at = 0;
  let uniformPt: number | undefined;
  for (const end of clusterEnds) {
    // An entry that is no cluster's end cannot be painted by one spacing.
    if (at < entries.length && entries[at]!.end < end) return 'varying';
    const adjustmentPt = entries[at]?.end === end ? entries[at++]!.adjustmentPt : 0;
    if (uniformPt === undefined) uniformPt = adjustmentPt;
    else if (adjustmentPt !== uniformPt) return 'varying';
  }
  return at === entries.length ? { uniformPt: uniformPt ?? 0 } : 'varying';
}

export function fieldDependency(run: Extract<DocRun, { type: 'field' }>): TextPlacement['dependency'] {
  const paginationDependency = paginationFieldDependency(run);
  if (paginationDependency) return paginationDependency;
  if (/^date$/i.test(run.fieldType)) return 'date';
  if (/^time$/i.test(run.fieldType)) return 'time';
  return 'document';
}

export function sourceRunIndex(segment: { sourceRunIndex?: number }): number | undefined {
  return segment.sourceRunIndex;
}

function selectedFaceSourceMetrics(
  segment: LayoutTextSeg,
): Readonly<{ ascentPt: number; descentPt: number }> | undefined {
  if (!segment.textLayoutService || !segment.textShapeRequest) return undefined;
  // A native reserved-separator participant retains the sides of its bounded
  // probe, in points, at the same effective metric size as its line box
  // (pass-operations performTextSegmentBox); generic metric-only hosts keep
  // their existing request.
  const shape = segment.metricOnly && segment.metricProbeText
    ? segment.textLayoutService.shape({
        ...independentTextShapeRequest(segment.textShapeRequest, segment.metricProbeText),
        fontSizePt: segment.smallCaps && !segment.vertAlign
          ? segment.fontSize : calcEffectiveFontPx(segment, 1),
        measure: true,
        clusterGeometry: false,
      })
    : segment.textLayoutService.shape({
        ...segment.textShapeRequest,
        measure: true,
      });
  return { ascentPt: shape.ascentPt, descentPt: shape.descentPt };
}

const HIGHLIGHT_COLOR_HEX: Readonly<Record<string, string>> = Object.freeze({
  yellow: '#FFFF00', cyan: '#00FFFF', green: '#00FF00', magenta: '#FF00FF',
  blue: '#0000FF', red: '#FF0000', darkBlue: '#000080', darkCyan: '#008080',
  darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0',
  black: '#000000', white: '#FFFFFF',
});

function retainedHighlightColor(value: string): string {
  if (value.startsWith('#')) return value;
  return ownValue(HIGHLIGHT_COLOR_HEX, value) ?? '#FFFF00';
}

/** Canvas-space baseline offset for run-level vertical positioning.
 * ECMA-376 Part 1 §17.3.2.42 requires superscript/subscript above/below the
 * default baseline; the exact Office displacement is isolated as compatibility. */
function retainedBaselineOffsetPt(segment: LayoutTextSeg): number {
  const verticalAlignRaisePt = wordRunVerticalAlignRaisePt(
    segment.vertAlign,
    segment.fontSize,
  );
  const raisePt = verticalAlignRaisePt
    + (segment.lineRelativePosition ?? segment.position ?? 0);
  return raisePt === 0 ? 0 : -raisePt;
}

/** The paint of `run` as its segments carry it (segment-builder.ts
 * pushSegmentPiece assigns the same values): what text-sequence.ts paintKey
 * compares, and the markup of its revision. */
function runPaint(
  run: import('./text.js').ParagraphTextBearingRun,
  view: Parameters<typeof trackChangeMarkup>[1],
): Pick<LayoutTextSeg,
  'color' | 'colorAuto' | 'background' | 'highlight' | 'underline' | 'underlineStyle' | 'underlineColor'
  | 'strikethrough' | 'doubleStrikethrough' | 'trackChangesMarkup'> {
  return {
    trackChangesMarkup: trackChangeMarkup(run, view),
    color: run.color, colorAuto: run.colorAuto ?? false, background: run.background ?? null,
    highlight: run.highlight ?? null, underline: run.underline, underlineStyle: run.underlineStyle,
    underlineColor: run.underlineColor, strikethrough: run.strikethrough,
    doubleStrikethrough: run.doubleStrikethrough ?? false,
  };
}

/** FORMATTING_SEAM_NO_BREAK: the stretches of a segment's text that take
 * one paint each, from the runs that own its text (`owners`, in source
 * order): undefined where the segment's own run paints all of it. Runs
 * that differ only in paint are one text sequence, so the segment was
 * shaped, fitted and broken as one run's text; only here does each run's
 * text get its own paint back. */
function paintStretches(
  segment: LayoutTextSeg,
  paragraph: ParagraphLayoutSource,
  owners: TextPlacement['sourceRuns'],
  view: Parameters<typeof trackChangeMarkup>[1],
): Readonly<{ start: number; end: number; runIndex: number;
  run: import('./text.js').ParagraphTextBearingRun }>[] | undefined {
  if (!owners) return undefined;
  const own = sourceRunIndex(segment);
  const keyOf = (run: import('./text.js').ParagraphTextBearingRun): string => {
    const markup = trackChangeMarkup(run, view);
    return markup ? `${paintKey(run)}\n${JSON.stringify(markup)}` : paintKey(run);
  };
  const stretches: { start: number; end: number; runIndex: number; key: string | undefined;
    run: import('./text.js').ParagraphTextBearingRun }[] = [];
  for (const owner of owners) {
    if (owner.range.end <= owner.range.start) continue;
    const run = paragraph.runs[owner.sourceRunIndex];
    if (run?.type !== 'text' && run?.type !== 'field') return undefined;
    const last = stretches.at(-1);
    if (!last) {
      stretches.push({ ...owner.range, runIndex: owner.sourceRunIndex, key: undefined, run });
      continue;
    }
    // (Keys are built from the second owner on: most segments have one.)
    last.key ??= keyOf(last.run);
    const key = keyOf(run);
    if (key === last.key) last.end = owner.range.end;
    else stretches.push({ ...owner.range, runIndex: owner.sourceRunIndex, key, run });
  }
  return stretches.length > 1 || (stretches.length === 1 && stretches[0]!.runIndex !== own) ? stretches : undefined;
}

/** Automatic text contrasts with the colour actually visible behind it: a
 * highlight (§17.3.2.15) paints over the run shading (§17.3.2.32). A shown
 * revision replaces both (`word-track-change-decoration`). */
function retainedTextColor(
  segment: Pick<LayoutTextSeg, 'color' | 'colorAuto' | 'highlight' | 'background' | 'trackChangesMarkup'>,
  typography: RunTypographyAcquisitionInput | undefined,
): TextPlacement['color'] {
  if (segment.trackChangesMarkup) return { kind: 'explicit', color: segment.trackChangesMarkup.color };
  const autoBackground = segment.highlight
    ? retainedHighlightColor(segment.highlight)
    : segment.background ? `#${segment.background}` : undefined;
  // `word-auto-text-contrast-effective-background`: on an auto-fill pattern
  // composite (and nothing painted over it) automatic text takes Word's
  // docx-037 colour; every other background keeps the shared picker.
  const autoFillContrast = !segment.color && !segment.highlight
    && typography?.autoFillShading === true && autoBackground !== undefined;
  return segment.color
    ? { kind: 'explicit', color: `#${segment.color}` }
    : autoFillContrast
      ? { kind: 'explicit', color: wordAutoTextColor(autoBackground) }
      : segment.colorAuto
        ? { kind: 'auto', ...(autoBackground ? { background: autoBackground } : {}) }
        : { kind: 'default' };
}

function textPlacement(
  segment: LayoutTextSeg,
  paragraph: ParagraphLayoutSource,
  sourceOffset: number,
  xPt: number,
  baselinePt: number,
  topPt: number,
  heightPt: number,
  /** The line's pieces of the ruby run `segment` starts, as placed. */
  rubyPieces?: readonly LayoutTextSeg[],
  /** The run whose paint `segment` carries, where it is not the segment's
   * own (paintSpanPlan): the paint inputs retained typography holds are
   * read from it. */
  paintRunIndex?: number,
): TextPlacement | import('./types.js').AnchorHostPlacement {
  const runIndex = sourceRunIndex(segment);
  const run = runIndex === undefined ? undefined : paragraph.runs[runIndex];
  const typography = retainedTypographyInput(paintRunIndex === undefined ? run : paragraph.runs[paintRunIndex]);
  if (segment.metricOnly) {
    const sourceMetrics = selectedFaceSourceMetrics(segment);
    return {
      kind: 'anchor-host',
      ...(run?.type === 'text' && (run.noteRef?.kind === 'footnote' || run.noteRef?.kind === 'endnote')
        ? { noteReference: { kind: run.noteRef.kind, id: run.noteRef.id } } : {}),
      range: { start: sourceOffset, end: sourceOffset },
      bounds: { xPt, yPt: topPt, widthPt: 0, heightPt },
      baselinePt,
      ...(sourceMetrics ? { sourceMetrics } : {}),
    };
  }
  const color = retainedTextColor(segment, typography);
  const fontRoute = segment.fontRoute ?? createCanvasFontRoute(
    segment.fontFamily ? quoteCssFontFamily(segment.fontFamily) : 'sans-serif',
    segment.fontFamily ? 'native' : 'generic',
  );
  const rubyRaisePt = typography?.ruby?.raisePt.status === 'valid'
    ? typography.ruby.raisePt.value ?? undefined
    : segment.ruby?.hpsRaisePt;
  // WORD_RUBY_ALIGN_PLACEMENT: the guide paints from the ruby run's one cell
  // geometry, the same units and raise its line measured.
  const rubyCell = segment.ruby && segment.textLayoutService && segment.textShapeRequest
    ? rubyCellOf(segment)?.cell : undefined;
  const rubyScale = rubyCell?.scale ?? 1;
  const rubyOriginsPx = rubyCell && rubyGuideOriginsPx(rubyPieces ?? [segment], rubyCell);
  const baselineOffsetPt = retainedBaselineOffsetPt(segment);
  // The guide follows its positioned base (WORD_POSITIONED_RUN_LINE_BOX); a
  // horizontal guide does not follow the base's vertAlign.
  const rubyBaselineOffsetPt = rubyCell && rubyUsesVerticalLine(segment) ? baselineOffsetPt
    : 0 - (segment.lineRelativePosition ?? segment.position ?? 0);
  // WORD_RUBY_ALIGN_PLACEMENT: a rightVertical column stands at its axis,
  // its top half its length above the centre of the base's font box.
  const rubyColumn = rubyCell?.column;
  const rubyColumnBox = rubyColumn ? segment.selectedFaceFontBox : undefined;
  if (rubyColumn && !rubyColumnBox) {
    throw new Error('A rightVertical ruby column requires the base face font box');
  }
  const rubyColumnTopPt = rubyColumn && rubyColumnBox
    ? baselineOffsetPt - (rubyColumnBox.ascentPt - rubyColumnBox.descentPt) / 2 - rubyColumn.lengthPx / rubyScale / 2
    : 0;
  const rubyPaintOps: RetainedGlyphPaintOperation[] | undefined = rubyCell && rubyOriginsPx
    ? rubyCell.units.map((unit, index) => ({
        text: unit.text,
        origin: rubyColumn
          ? { xPt: rubyColumn.axisPx / rubyScale, yPt: rubyColumnTopPt + rubyOriginsPx[index]! / rubyScale }
          : { xPt: rubyOriginsPx[index]! / rubyScale, yPt: rubyBaselineOffsetPt - rubyCell.raisePx / rubyScale },
        ...(rubyColumn ? { turnedColumn: true as const } : {}),
        advancePt: unit.advancePx / rubyScale,
        fontRoute: unit.fontRoute,
        fontSizePt: segment.ruby!.fontSizePt,
        fontWeight: unit.fontWeight,
        fontStyle: unit.fontStyle,
        color,
        ...(unit.kerning ? { kerning: unit.kerning } : {}),
        ...(unit.faceBoxPx ? { faceBoxPt: {
          ascentPt: unit.faceBoxPx.ascentPx / rubyScale, descentPt: unit.faceBoxPx.descentPx / rubyScale,
        } } : {}),
        ...(unit.orientation ? { glyphOrientation: unit.orientation } : {}),
        ...(unit.verticalFeature ? { verticalFeature: true as const } : {}),
        ...(unit.drawOffsetPx ? { glyphOffsetPt: {
          xPt: unit.drawOffsetPx.xPt / rubyScale, yPt: unit.drawOffsetPx.yPt / rubyScale,
        } } : {}),
      }))
    : undefined;
  const sourceEnd = sourceOffset + logicalTextSegmentLength(segment);
  return {
    kind: 'text',
    text: segment.text,
    ...(segment.optionalHyphenGlyph ? { optionalHyphenGlyph: true as const } : {}),
    ...(segment.semanticSlotSpans ? { semanticSlotSpans: segment.semanticSlotRange
      ? sliceSemanticSlotSpans(segment.semanticSlotSpans,
        segment.semanticSlotRange.start, segment.semanticSlotRange.end)
      : segment.semanticSlotSpans } : {}),
    ...(runIndex === undefined ? {} : { sourceRunIndex: runIndex }),
    ...(run?.type === 'field' ? { role: 'field-result' as const, dependency: fieldDependency(run) } : {}),
    ...(run?.type === 'text'
      && (run.noteRef?.kind === 'footnote' || run.noteRef?.kind === 'endnote')
      ? { noteReference: { kind: run.noteRef.kind, id: run.noteRef.id } }
      : {}),
    range: { start: sourceOffset, end: sourceEnd },
    origin: { xPt, yPt: baselinePt + baselineOffsetPt },
    bounds: { xPt, yPt: topPt, widthPt: segment.measuredWidth, heightPt },
    advancePt: segment.measuredWidth,
    clusters: [{
      range: { start: sourceOffset, end: sourceEnd },
      offset: { xPt: 0, yPt: 0 },
      advancePt: segment.measuredWidth,
    }],
    color,
    fontRoute,
    fontSizePt: calcEffectiveFontPx(segment, 1),
    fontWeight: segment.bold ? 700 : 400,
    fontStyle: segment.italic ? 'italic' : 'normal',
    direction: segment.rtl ? 'rtl' : 'ltr',
    ...(segment.verticalRun ? { writingMode: 'vertical-rl' as const } : {}),
    ...(segment.charSpacing !== undefined ? { characterSpacingPt: segment.charSpacing } : {}),
    ...(segment.charScale !== undefined ? { characterScale: segment.charScale } : {}),
    ...(segment.fitTextRegionIndex !== undefined ? { fitText: {
      regionIndex: segment.fitTextRegionIndex,
      perGapPt: segment.fitTextPerGapPx ?? 0,
      trailingPadPt: segment.fitTextTrailingPadPx ?? 0,
    } } : {}),
    kerning: (segment.textShapeRequest?.kerning ?? wordKerningApplies(segment.fontSize, segment.kerning))
      || wordArabicTextKerned(segment.text),
    ...(segment.position !== undefined ? { positionPt: segment.position } : {}),
    ...(segment.vertAlign ? { verticalAlign: segment.vertAlign } : {}),
    ...(segment.tateChuYoko ? { tateChuYoko: true } : {}),
    ...(segment.tateChuYokoCompress ? { tateChuYokoCompress: true } : {}),
    ...(rubyCellOf(segment) ? { rubyBasePiece: true as const } : {}),
    ...(segment.ruby && rubyCell && rubyPaintOps ? { ruby: {
      text: segment.ruby.text,
      advancePt: rubyCell.guidePx / rubyScale,
      authored: {
        ...(typography?.ruby?.align.status === 'valid' && typography.ruby.align.value
          ? { align: typography.ruby.align.value } : {}),
        ...(typography?.ruby?.baseFontSizePt.status === 'valid'
          && typography.ruby.baseFontSizePt.value !== null
          ? { baseFontSizePt: typography.ruby.baseFontSizePt.value } : {}),
        ...(rubyRaisePt === undefined ? {} : { raisePt: rubyRaisePt }),
        ...(typography?.ruby?.language.status === 'valid' && typography.ruby.language.value
          ? { language: typography.ruby.language.value } : {}),
      },
      paintOps: rubyPaintOps,
    } } : {}),
    ...(segment.emphasisMark ? { emphasisMark: segment.emphasisMark } : {}),
    ...(segment.effects ? (() => {
      const textEffects = wordRunTextEffects(segment.effects, calcEffectiveFontPx(segment, 1));
      return textEffects ? { textEffects } : {};
    })() : {}),
    ...(segment.highlight ? {
      highlight: retainedHighlightColor(segment.highlight),
    } : {}),
    ...(segment.background ? { background: `#${segment.background}` } : {}),
    ...(segment.border ? { runBorder: {
      val: typography?.border?.val.value ?? segment.border.style,
      color: segment.border.color ? `#${segment.border.color}` : '#000000',
      widthPt: segment.border.width,
      spacePt: segment.border.space ?? 0,
      ...(typography?.border?.themeColor.value
        ? { themeColor: typography.border.themeColor.value } : {}),
      ...(typography?.border?.themeTint.value
        ? { themeTint: typography.border.themeTint.value } : {}),
      ...(typography?.border?.themeShade.value
        ? { themeShade: typography.border.themeShade.value } : {}),
      ...(typography?.border?.shadow.status === 'valid'
        && typography.border.shadow.value !== null
        ? { shadow: typography.border.shadow.value } : {}),
      ...(typography?.border?.frame.status === 'valid'
        && typography.border.frame.value !== null
        ? { frame: typography.border.frame.value } : {}),
    } } : {}),
    ...(segment.revision ? { revision: segment.revision } : {}),
    typography: {
      caps: typography?.caps ?? false,
      smallCaps: typography?.smallCaps ?? segment.smallCaps === true,
      strike: typography?.strike ?? segment.strikethrough,
      doubleStrike: typography?.doubleStrike ?? segment.doubleStrikethrough === true,
      verticalAlign: typography?.verticalAlign ?? {
        status: segment.vertAlign ? 'valid' : 'missing',
        raw: segment.vertAlign ?? null,
        value: segment.vertAlign ?? null,
      },
      positionPt: typography?.positionPt ?? {
        status: segment.position === undefined ? 'missing' : 'valid',
        raw: segment.position === undefined ? null : String(segment.position * 2),
        value: segment.position ?? null,
      },
      emphasis: typography?.emphasis ?? {
        status: segment.emphasisMark ? 'valid' : 'missing',
        raw: segment.emphasisMark ?? null,
        value: segment.emphasisMark ?? null,
      },
      ...(typography?.underline ? { underline: typography.underline } : {}),
    },
    decorations: [],
    paintOps: [{
      text: segment.text,
      range: { start: sourceOffset, end: sourceEnd },
      offset: { xPt: 0, yPt: baselineOffsetPt },
      letterSpacingPt: effectiveCharacterSpacingPt(segment),
      scaleX: segment.charScale ?? 1,
      direction: segment.rtl ? 'rtl' : 'ltr',
      kerning: (segment.textShapeRequest?.kerning ?? wordKerningApplies(segment.fontSize, segment.kerning))
        || wordArabicTextKerned(segment.text) ? 'normal' : 'none',
      writingMode: segment.verticalRun ? 'vertical-rl' : 'horizontal-tb',
    }],
    ...(segment.hyperlink ? { hyperlink: segment.hyperlink } : {}),
  };
}

function completeInkBounds(
  shape: import('./text.js').TextShapeResult,
): import('./text.js').GlyphInkBounds {
  return shape.inkBounds ?? {
    xMinPt: 0,
    xMaxPt: shape.advancePt,
    ascentPt: shape.ascentPt,
    descentPt: shape.descentPt,
  };
}

/** The glyph painted for one §17.18.24 ST_Em mark (implementation-dependent
 * per §17.18.24). Font-source demand reads it so the glyph's subset loads. */
export function emphasisGlyph(mark: string): string {
  if (mark === 'circle') return '○';
  if (mark === 'comma') return '﹅';
  return '•';
}

function retainedGeometryPlan(
  segment: LayoutTextSeg,
  sourceOffset: number,
  color: TextPlacement['color'],
): RetainedTextGeometryPlan | undefined {
  if (!(segment.highlight || segment.underline || segment.strikethrough
    || segment.doubleStrikethrough || segment.emphasisMark || segment.trackChangesMarkup)) return undefined;
  const rules = runRules(segment, segment.trackChangesMarkup, retainedColorString(color));
  const service = segment.textLayoutService;
  const request = segment.textShapeRequest;
  if (!service || !request) {
    throw new Error('Retained typography geometry requires TextLayoutService');
  }
  // Rules take the size raised or lowered text is painted at
  // (`word-strike-geometry`, `word-shifted-underline-geometry`).
  const fontSizePt = calcEffectiveFontPx({ fontSize: request.fontSizePt, vertAlign: segment.vertAlign }, 1);
  const glyphProbe = (text: string, fontSizePt: number): RetainedInkMetric => {
    const measured = service.shape({ ...independentTextShapeRequest(request, text), fontSizePt, measure: true });
    const span = measured.spans[0];
    if (!span || measured.spans.length !== 1 || span.start !== 0 || span.end !== text.length) {
      throw new Error('Retained decoration probe requires one selected-face span');
    }
    return {
      ascentPt: span.ascentPt,
      descentPt: span.descentPt,
      ...(span.inkBounds ? { inkBounds: span.inkBounds } : {}),
    };
  };
  const fontBox = segment.selectedFaceFontBox;
  if (!fontBox) {
    throw new Error('Retained typography geometry requires authoritative selected-face metrics');
  }
  const base: RetainedInkMetric = {
    ascentPt: fontBox.ascentPt,
    descentPt: fontBox.descentPt,
  };
  const underline = rules.underline ? {
    ...rules.underline,
    probe: ruleProbe('_', glyphProbe, fontSizePt),
    ...(segment.vertAlign ? { vertAlign: segment.vertAlign } : {}),
  } : undefined;
  const strike = rules.strike ? { ...rules.strike, probe: ruleProbe('-', glyphProbe, fontSizePt) } : undefined;
  const emphasis = segment.emphasisMark ? (() => {
    const glyph = emphasisGlyph(segment.emphasisMark);
    // The mark is generated text that is painted: its route language is
    // proved for the mark itself (named families must draw it), not taken
    // from the base piece's retained decision.
    const markShape = service.shape({
      ...independentTextShapeRequest(request, glyph), canvasLanguagePin: undefined, measure: true,
    });
    const markSpan = markShape.spans[0];
    if (!markSpan) throw new Error('Emphasis shaping produced no selected-face span');
    // §17.3.2.12 positions w:em against each base cluster's ink. Its font
    // selection must retain the same run range as the body placement.
    const clusterInk = (segment.shapedClusters ?? []).map((cluster): RetainedEmphasisClusterInk => {
      const text = segment.text.slice(cluster.range.start, cluster.range.end);
      return {
        text,
        range: {
          start: sourceOffset + cluster.range.start,
          end: sourceOffset + cluster.range.end,
        },
        ink: completeInkBounds(service.shape({
          ...sliceTextShapeRequest(request, cluster.range.start, cluster.range.end), measure: true,
        })),
      };
    });
    return {
      authored: segment.emphasisMark,
      glyph,
      mark: {
        inkBounds: completeInkBounds(markShape),
        fontRoute: markSpan.fontRoute,
        fontSizePt: request.fontSizePt,
        fontWeight: markSpan.font.weight,
        fontStyle: markSpan.font.style,
        color,
      },
      clusterInk,
    };
  })() : undefined;
  return {
    base,
    ...(underline ? { underline } : {}),
    ...(strike ? { strike } : {}),
    ...(emphasis ? { emphasis } : {}),
  };
}

export function textPlanSegment(
  segment: LayoutTextSeg,
  paragraph: ParagraphLayoutSource,
  sourceOffset: number,
  characterGrid: DocGridCtx | undefined,
  sourceRun?: import('./text.js').ParagraphLayoutRun & Readonly<{
    anchorOccurrenceId?: string;
  }>,
  verticalGlyphMeasurement?: VerticalGlyphMeasurementService,
  sourceRuns?: TextPlacement['sourceRuns'],
  rubyPieces?: readonly LayoutTextSeg[],
  /** The line may be painted in bidi order (a right-to-left base or
   * right-to-left text on it, segmentsHaveRtl). Read only for a balanced
   * segment whose spacing varies. */
  lineMayReorder = false,
  /** Whether and how the markup view shows revisions. */
  view: Parameters<typeof trackChangeMarkup>[1] = {},
): MeasuredTextPlanSegment | MeasuredAnchorHostPlanSegment {
  if (segment.metricOnly) {
    const sourceMetrics = selectedFaceSourceMetrics(segment);
    return {
      kind: 'anchor-host', measuredWidthPt: 0,
      ...(sourceRun?.type === 'text' && (sourceRun.noteRef?.kind === 'footnote' || sourceRun.noteRef?.kind === 'endnote')
        ? { noteReference: { kind: sourceRun.noteRef.kind, id: sourceRun.noteRef.id } } : {}),
      range: { start: sourceOffset, end: sourceOffset },
      ...(sourceMetrics ? { sourceMetrics } : {}),
      ...(sourceRun?.type === 'anchorHost' && sourceRun.anchorOccurrenceId
        ? { anchorOccurrenceId: sourceRun.anchorOccurrenceId }
        : {}),
    };
  }
  // FORMATTING_SEAM_NO_BREAK: `painted` is the segment in the paint of the
  // run that owns the start of its text. Geometry is read from `segment`.
  const stretches = paintStretches(segment, paragraph, sourceRuns, view);
  const painted: LayoutTextSeg = stretches ? { ...segment, ...runPaint(stretches[0]!.run, view) } : segment;
  const horizontalProjection = textPlacement(painted, paragraph, sourceOffset, 0, 0, 0, 0, rubyPieces,
    stretches?.[0]!.runIndex);
  if (horizontalProjection.kind !== 'text') throw new Error('Visible text segment projected as anchor host');
  const paintPlan = stretches && stretches.length > 1 ? stretches.map((stretch): PaintSpanPlan => {
    // (The emphasis mark is the segment's, planned once below.)
    const span: LayoutTextSeg = { ...segment, ...runPaint(stretch.run, view), emphasisMark: undefined };
    const color = retainedTextColor(span, retainedTypographyInput(stretch.run));
    const geometry = retainedGeometryPlan(span, sourceOffset, color);
    const background = span.highlight ? retainedHighlightColor(span.highlight)
      : span.background ? `#${span.background}` : undefined;
    return {
      range: { start: stretch.start, end: stretch.end },
      sourceRunIndex: stretch.runIndex,
      color,
      ...(background ? { background } : {}),
      ...(span.highlight ? { highlight: true as const } : {}),
      ...(geometry?.underline || geometry?.strike ? { geometry } : {}),
    };
  }) : undefined;
  // A vertical run's ruby guide was planned with its cell
  // (WORD_VERTICAL_RUBY_UPRIGHT_GUIDE).
  const projected = sourceRuns ? { ...horizontalProjection, sourceRuns } : horizontalProjection;
  const pitchPt = segLetterSpacingPx(segment, characterGrid, 1);
  // fitText replaces run tracking with its existing per-scalar allocation.
  const gridPt = segment.fitTextPerGapPx ?? segmentCharacterGridDeltaPx(segment, characterGrid, 1);
  const trackingPt = segment.fitTextPerGapPx !== undefined ? 0 : charSpacingDeltaPx(segment, 1);
  const scaleX = segment.charScale ?? 1;
  const baselineOffsetPt = retainedBaselineOffsetPt(segment);
  const ownsNativePrefix = hasNativeVisiblePrefix(segment);
  if (hasNativeUnitReceipt(segment) && segment.textShapeRequest?.baseDirection === 'rtl'
    && segment.text.endsWith(' ') && !ownsNativePrefix) {
    throw new TypeError('Selected native RTL suffix lost its visible-prefix authority');
  }
  // (Spans plan their own highlight, underline and strike.)
  const retainedGeometry = retainedGeometryPlan(paintPlan ? {
    ...segment, highlight: null, underline: false, strikethrough: false, doubleStrikethrough: false,
    trackChangesMarkup: undefined,
  } : painted, sourceOffset, projected.color);
  // (Any underlined stretch makes the line one that keeps its underlines.)
  const terminalUnderline = stretches ? stretches.some((stretch) => stretch.run.underline) : segment.underline;
  const candidateClusters = segment.shapedClusters;
  const shapedClusters = candidateClusters?.length
    && candidateClusters[0]?.range.start === 0
    && candidateClusters.at(-1)?.range.end === segment.text.length
    && candidateClusters.every((cluster, index) => index === 0
      || candidateClusters[index - 1]?.range.end === cluster.range.start)
    && candidateClusters.every((cluster) =>
      cluster.range.start < cluster.range.end
      && Number.isFinite(cluster.offsetPt)
      && Number.isFinite(cluster.advancePt))
      ? candidateClusters
      : undefined;
  if (segment.text.length > 0 && !shapedClusters) {
    throw new Error(
      'Visible text acquisition requires complete authoritative grapheme clusters from TextLayoutService',
    );
  }
  let precedingScalars = 0;
  let precedingPitchBearing = 0;
  // The compressions (ascending by end) are read with a running cursor over
  // the clusters (ascending, contiguous), not filtered per cluster: every
  // cluster of a run may carry one (WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH).
  // The sums add the same entries in the same order as a filtered reduce.
  const compressions = segment.punctuationCompressions;
  let compressionCursor = 0;
  let compressionBeforePt = 0;
  let lastClusterStart = -1;
  let clusters: TextClusterLayout[] = (shapedClusters ?? []).map((cluster, index): TextClusterLayout => {
    const prefix = segment.text.slice(0, cluster.range.start);
    const text = segment.text.slice(cluster.range.start, cluster.range.end);
    const counts = countSpacingCharacters(segment.text, cluster.range.start, cluster.range.end);
    const clusterSpacingPt = countedSpacingAdvance(counts, gridPt, trackingPt, pitchPt);
    const prefixSpacingPt = countedSpacingAdvance(
      { scalars: precedingScalars, pitchBearing: precedingPitchBearing }, gridPt, trackingPt, pitchPt,
    );
    precedingScalars += counts.scalars;
    precedingPitchBearing += counts.pitchBearing;
    const trailingFitPad = index === (shapedClusters?.length ?? 0) - 1
      ? segment.fitTextTrailingPadPx ?? 0
      : 0;
    let precedingPunctuationCompression = 0;
    let clusterPunctuationCompression = 0;
    if (compressions) {
      if (cluster.range.start < lastClusterStart) {
        compressionCursor = 0;
        compressionBeforePt = 0;
      }
      lastClusterStart = cluster.range.start;
      while (compressionCursor < compressions.length
        && compressions[compressionCursor]!.end <= cluster.range.start) {
        compressionBeforePt += compressions[compressionCursor]!.adjustmentPt;
        compressionCursor += 1;
      }
      precedingPunctuationCompression = compressionBeforePt;
      for (let next = compressionCursor;
        next < compressions.length && compressions[next]!.end <= cluster.range.end; next += 1) {
        clusterPunctuationCompression += compressions[next]!.adjustmentPt;
      }
    }
    const precedingWidthBalanceAdjustment =
      widthBalanceSpaceAdjustmentForTextPt(segment, prefix, characterGrid) * scaleX;
    const clusterWidthBalanceAdjustment =
      widthBalanceSpaceAdjustmentForTextPt(segment, text, characterGrid, cluster.range.start) * scaleX;
    return {
      range: {
        start: sourceOffset + cluster.range.start,
        end: sourceOffset + cluster.range.end,
      },
      offset: {
        xPt:
          cluster.offsetPt * scaleX
          + (segment.leadingWordBoundaryPx ?? 0)
          + (segment.autoSpaceLeadingPx ?? 0)
          + rubyBaseOffsetPx(segment)
          + prefixSpacingPt
          + precedingWidthBalanceAdjustment
          + precedingPunctuationCompression,
        yPt: baselineOffsetPt,
      },
      // The glyph as paint draws it: its font advance, scaled, without the
      // spacing, justification or padding added between glyphs.
      glyphAdvancePt: cluster.advancePt * scaleX,
      ...(cluster.joinedShiftPt ? { joinedShiftPt: cluster.joinedShiftPt * scaleX } : {}),
      advancePt:
        cluster.advancePt * scaleX
        + clusterSpacingPt
        + clusterWidthBalanceAdjustment
        + trailingFitPad
        + clusterPunctuationCompression,
    };
  });
  // WORD_CONDENSED_SPACING_ADVANCE_FLOOR, from the contextual-advance
  // authority line fitting measured (segAdvanceWidth): an over-condensed
  // grapheme advances zero and later graphemes follow the floored pen.
  // Vertical runs take the floor from their planned cells below.
  /** Natural (scaled, unspaced) advance of each floored cluster, by source start. */
  const flooredClusterNaturalPt = new Map<number, number>();
  if (!segment.verticalRun && condensedSpacingMayFloor(segment, characterGrid, 1)) {
    // Without a shaping service the retained clusters are the only authority.
    const units: CondensedAdvanceUnits = {
      kind: 'natural-clusters',
      clusters: segment.textLayoutService && segment.textShapeRequest
        ? contextualGraphemeAdvances(
            segment, 0, segment.text.length, calcEffectiveFontPx(segment, 1),
            () => {
              throw new Error('Condensed cluster acquisition requires TextLayoutService');
            },
            () => {},
          )
        : (shapedClusters ?? []).map((cluster) => ({
            text: segment.text.slice(cluster.range.start, cluster.range.end),
            advancePx: cluster.advancePt,
          })),
    };
    const advances = condensedUnitAdvancesPx(segment, characterGrid, 1, units);
    if (condensedUnitsFloor(units, advances)) {
      let penPt = clusters[0]?.offset.xPt ?? 0;
      let unitStart = sourceOffset;
      clusters = units.clusters.map((unit, index) => {
        const range = { start: unitStart, end: unitStart + unit.text.length };
        unitStart = range.end;
        const advancePt = advances[index]! > 0 ? advances[index]! : 0;
        if (advances[index]! < 0) flooredClusterNaturalPt.set(range.start, unit.advancePx * scaleX);
        const placed = {
          range, offset: { xPt: penPt, yPt: baselineOffsetPt }, advancePt, glyphAdvancePt: unit.advancePx * scaleX,
        };
        penPt += advancePt;
        return placed;
      });
    }
  }
  // Vertical runs paint planned glyph cells; with a floored cell, retained
  // clusters and measurement (CondensedAdvanceUnits 'vertical-cells') follow
  // those cells. A compression on a floored cell cannot pull later cells back.
  const verticalCells = segment.verticalRun && verticalGlyphMeasurement
    ? verticalGlyphMeasurement.planRun({
        turned: symbolTextTurns(segment.symbolFontText, segment.text),
        turnedCenterPt: symbolTextCenterPt(segment, projected.fontSizePt),
        text: segment.text,
        font: canvasFontString(
          projected.fontRoute,
          projected.fontSizePt,
          projected.fontWeight,
          projected.fontStyle,
        ),
        fontKerning: projected.paintOps[0]!.kerning,
        lang: projected.fontRoute.lang,
        fontSizePt: projected.fontSizePt,
        letterSpacingPt: pitchPt,
        characterGridDeltaPt: gridPt,
        charScale: scaleX,
        growTrRotateInk: true,
        writingMode: projected.paintOps[0]!.writingMode,
      })
    : undefined;
  // A floor-reachable vertical run is planned again with its per-character
  // adjustments inside the floor; that plan, whose advances and origins
  // already include them, replaces the ordinary one only when a cell floors.
  let flooredVerticalCells: typeof verticalCells;
  if (verticalCells && verticalGlyphMeasurement
    && condensedSpacingMayFloor(segment, characterGrid, 1)) {
    const planned = verticalGlyphMeasurement.planRun({
      turned: symbolTextTurns(segment.symbolFontText, segment.text),
      turnedCenterPt: symbolTextCenterPt(segment, projected.fontSizePt),
      text: segment.text,
      font: canvasFontString(
        projected.fontRoute,
        projected.fontSizePt,
        projected.fontWeight,
        projected.fontStyle,
      ),
      fontKerning: projected.paintOps[0]!.kerning,
      lang: projected.fontRoute.lang,
      fontSizePt: projected.fontSizePt,
      letterSpacingPt: pitchPt,
      characterGridDeltaPt: gridPt,
      charScale: scaleX,
      growTrRotateInk: true,
      writingMode: projected.paintOps[0]!.writingMode,
      characterAdjustmentPt: condensedCharacterAdjustments(segment, characterGrid, 1),
    });
    if (planned.some((cell) => cell.floored)) {
      flooredVerticalCells = planned;
      let penPt = clusters[0]?.offset.xPt ?? 0;
      clusters = planned.map((cell) => {
        const placed = {
          range: { start: sourceOffset + cell.range.start, end: sourceOffset + cell.range.end },
          offset: { xPt: penPt, yPt: baselineOffsetPt },
          advancePt: cell.advancePt,
        };
        penPt += cell.advancePt;
        return placed;
      });
    }
  }
  // An ordinary planned vertical run paints its cells at the planner's
  // advances (a `vert` form's cell, a rotated glyph's ink growth), which
  // differ from the horizontal shaping advances the clusters were built from.
  // Its clusters take the same advances, so caret and selection intervals
  // stay on the painted glyphs: each cell starts where its operation's pen
  // does (the planned advances before it and the punctuation compressions
  // ending before it) and an upright or rotated cell's clusters share its
  // advance. A sideways cell is one contextual operation whose graphemes
  // the line was fitted with: they keep their shaped places and their fitted
  // advances from the cell's start, with everything fitting gave them that
  // the plan does not carry (the width-balanced advance of an authored
  // space, contextual kerning), and the cells after it follow that fitted
  // extent. A snapToChars East Asian run is rebuilt from its grid cells
  // below instead, and a floored plan above already follows its cells.
  if (verticalCells && !flooredVerticalCells && clusters.length > 0
    && !(segment.snapGridClass === 'eastAsia' && segment.snapGridCellPitchPx)) {
    const owners = plannedCellOwners(verticalCells, clusters.map((cluster) => ({
      start: cluster.range.start - sourceOffset,
      end: cluster.range.end - sourceOffset,
    })));
    // Every cluster lies in one cell, or the shaped geometry is kept whole.
    if (owners.every((owner) => owner >= 0)) {
      const leadPt = clusters[0]!.offset.xPt;
      const compressions = segment.punctuationCompressions;
      let compressionIndex = 0;
      let compressedPt = 0;
      let cellStartPt = 0;
      let cellIndex = 0;
      // Fitted extent of the sideways cells so far beyond their planned one.
      let fittedExcessPt = 0;
      const placed: TextClusterLayout[] = [];
      for (let first = 0; first < clusters.length;) {
        const owner = owners[first]!;
        let end = first + 1;
        while (end < clusters.length && owners[end] === owner) end += 1;
        for (; cellIndex < owner; cellIndex += 1) cellStartPt += verticalCells[cellIndex]!.advancePt;
        const cell = verticalCells[owner]!;
        // Compressions are ordered by their end, as the cells are.
        while (compressions && compressionIndex < compressions.length
          && compressions[compressionIndex]!.end <= cell.range.start) {
          compressedPt += compressions[compressionIndex]!.adjustmentPt;
          compressionIndex += 1;
        }
        let withinPt = 0;
        for (let probe = compressionIndex; compressions && probe < compressions.length
          && compressions[probe]!.end <= cell.range.end; probe += 1) {
          withinPt += compressions[probe]!.adjustmentPt;
        }
        const startPt = leadPt + cellStartPt + compressedPt + fittedExcessPt;
        const advancePt = Math.max(0, cell.advancePt + withinPt)
          + (end === clusters.length ? segment.fitTextTrailingPadPx ?? 0 : 0);
        const shapedStartPt = clusters[first]!.offset.xPt;
        for (let index = first; index < end; index += 1) {
          const cluster = clusters[index]!;
          let offsetPt: number;
          let ownPt: number;
          if (cell.orientation === 'sideways') {
            offsetPt = startPt + (cluster.offset.xPt - shapedStartPt);
            ownPt = cluster.advancePt;
          } else {
            ownPt = advancePt / (end - first);
            offsetPt = startPt + (index - first) * ownPt;
          }
          // Where the plan and the shaping agree (most text), the shaped
          // cluster is kept as it is, to the last bit.
          placed.push(Math.abs(offsetPt - cluster.offset.xPt) <= 1e-9 && Math.abs(ownPt - cluster.advancePt) <= 1e-9
            ? cluster
            : { ...cluster, offset: { xPt: offsetPt, yPt: cluster.offset.yPt }, advancePt: ownPt });
        }
        if (cell.orientation === 'sideways' && end < clusters.length) {
          const last = clusters[end - 1]!;
          fittedExcessPt += last.offset.xPt + last.advancePt - shapedStartPt - advancePt;
        }
        first = end;
      }
      clusters = placed;
    }
  }
  if (segment.latinSpaceCompressionPx && segment.text.endsWith(' ') && clusters.length > 0) {
    // The fit projections remove only the segment's trailing invisible U+0020
    // advances, shrinking each by the same share: one space under
    // WORD_LATIN_INTERWORD_XAVG_FLOOR, possibly several consecutive ones under
    // WORD_COMPRESSED_SPACE_LINE_FIT. Take each share from the cluster owning
    // that space and move later clusters with it, so retained clusters and
    // source-owned fragments stay inside the same shortened segment box;
    // Canvas paint operations still draw the preceding visible glyph naturally.
    const spacesStart = sourceOffset + segment.text.replace(/ +$/u, '').length;
    const perSpacePt = segment.latinSpaceCompressionPx
      / (sourceOffset + segment.text.length - spacesStart);
    let removedPt = 0;
    clusters = clusters.map((cluster) => {
      const spaces = Math.max(0, cluster.range.end - Math.max(cluster.range.start, spacesStart));
      if (spaces === 0 && removedPt === 0) return cluster;
      const placed = {
        ...cluster,
        offset: { ...cluster.offset, xPt: cluster.offset.xPt - removedPt },
        advancePt: Math.max(0, cluster.advancePt - spaces * perSpacePt),
      };
      removedPt += spaces * perSpacePt;
      return placed;
    });
  }
  const snapLeadingPadPt = segment.snapGridLeadingPadPx ?? 0;
  let decorationTerminalAdvancePt = segment.measuredWidth
    - (segment.snapGridTrailingPadPx ?? 0);
  let griddedTerminalInkAdvancePt: number | undefined;
  // The snapped clusters are rebuilt from whole cells; like the unsnapped
  // ones they keep the segment's lead (the seam pair, the automatic East
  // Asian gap and the ruby base offset inside its cell), which every
  // projection of the clusters (an upright cell's paint, hit-testing) reads.
  //
  // A horizontal cluster stays a pen: its offset is where its glyph is drawn
  // from, centred in its cells, and its paint operation takes that offset. A
  // planned vertical cluster (verticalRun) is the cells themselves: its
  // offset is the fitted cell start and its advance the cells, so the cells
  // of one line tile and never overlap however their glyph advances differ,
  // and the pen it centres is kept apart (glyphOffsetPt). Its operation is
  // derived once from that cell below: an upright or rotated glyph is drawn
  // centred on its origin, so it takes the cell midpoint and the planner's
  // own offset from its planned cell centre.
  const snappedCells = segment.verticalRun === true;
  /** By source start: how far inside its cells a horizontal cluster's pen
   * stands (PaintSpanPlan.leadPt). */
  const cellLeadPt = new Map<number, number>();
  if (segment.snapGridClass === 'eastAsia' && segment.snapGridCellPitchPx) {
    const cellPitchPt = segment.snapGridCellPitchPx;
    const leadPt = (segment.leadingWordBoundaryPx ?? 0) + (segment.autoSpaceLeadingPx ?? 0)
      + rubyBaseOffsetPx(segment);
    let precedingCells = 0;
    // The fitter's per-cluster allocation (it counts a vertical glyph's ink
    // growth), walked with one forward cursor over the ordered ranges.
    const fittedCells = segment.snapGridClusterCells;
    let fittedIndex = 0;
    clusters = clusters.map((cluster, index) => {
      const relativeStart = cluster.range.start - sourceOffset;
      while (fittedCells && fittedIndex < fittedCells.length
        && fittedCells[fittedIndex]!.start < relativeStart) fittedIndex++;
      const fitted = fittedCells?.[fittedIndex];
      const cells = fitted && fitted.start === relativeStart
        && fitted.end === cluster.range.end - sourceOffset
        ? fitted.cells
        : wordSnapToCharsEastAsianCellCount(cluster.advancePt, cellPitchPt);
      const allocatedAdvancePt = cells * cellPitchPt;
      const cellStartPt = leadPt + precedingCells * cellPitchPt;
      const centringPt = (allocatedAdvancePt - cluster.advancePt) / 2;
      const centeredOffsetPt = cellStartPt + centringPt;
      if (index === clusters.length - 1) {
        decorationTerminalAdvancePt = centeredOffsetPt + cluster.advancePt;
        const naturalClusterOffsetPt = shapedClusters?.[index]?.offsetPt;
        if (
          segment.selectedFaceInkBounds
          && naturalClusterOffsetPt !== undefined
          && !/\s$/u.test(segment.text)
        ) {
          // The selected-face ink bounds describe the whole unsnapped segment.
          // Translate the terminal glyph's tight extent from its natural
          // cluster origin to the independently centered final grid cell.
          griddedTerminalInkAdvancePt = centeredOffsetPt + Math.max(
            0,
            (segment.selectedFaceInkBounds.xMaxPt - naturalClusterOffsetPt) * scaleX,
          );
        }
      }
      const placed = {
        ...cluster,
        offset: {
          xPt: snappedCells ? cellStartPt : centeredOffsetPt,
          yPt: cluster.offset.yPt,
        },
        advancePt: allocatedAdvancePt,
        ...(snappedCells && centringPt !== 0 ? { glyphOffsetPt: centringPt } : {}),
      };
      if (!snappedCells && centringPt !== 0) cellLeadPt.set(cluster.range.start, centringPt);
      precedingCells += cells;
      return placed;
    });
  } else if (snapLeadingPadPt !== 0) {
    clusters = clusters.map((cluster) => ({
      ...cluster,
      offset: {
        xPt: cluster.offset.xPt + snapLeadingPadPt,
        yPt: cluster.offset.yPt,
      },
    }));
  }
  const {
    origin: _origin, bounds: _bounds, advancePt: _advancePt,
    paintOps, clusters: _clusters, ...style
  } = projected;
  const tateChuYokoCell = segment.tateChuYokoLineCell;
  // The cell of WORD_TATE_CHU_YOKO_LINE_CELL has the room of the face's line
  // along the column, so nothing is compressed there. A run wider than the
  // line (four digits) is not narrowed across it (limit of that rule).
  const tateChuYokoScaleY = segment.tateChuYoko && segment.tateChuYokoCompress && !tateChuYokoCell
    ? (() => {
        if (!segment.textLayoutService || !segment.textShapeRequest) {
          throw new Error('Tate-chu-yoko compression requires TextLayoutService');
        }
        const shape = segment.textLayoutService.shape({
          ...segment.textShapeRequest,
          fontSizePt: projected.fontSizePt,
          measure: true,
          clusterGeometry: false,
        });
        const fontBoxHeightPt = shape.ascentPt + shape.descentPt;
        return fontBoxHeightPt > projected.fontSizePt && fontBoxHeightPt > 0
          ? projected.fontSizePt / fontBoxHeightPt
          : 1;
      })()
    : 1;
  const hasInternalPunctuationCompression = segment.punctuationCompressions
    ?.some((compression) => compression.end < segment.text.length) ?? false;
  // A floored cluster cannot share Canvas letterSpacing with its neighbours:
  // its pen must stop at the floor, so it paints from its own retained origin.
  // A cursive cluster stays in its contextual operation, whose joined forms
  // trackedCursivePieces places at the tracked pens (withJoinedPieces).
  const splitFlooredStarts = new Set<number>();
  if (flooredClusterNaturalPt.size > 0) {
    for (const cluster of clusters) {
      if (flooredClusterNaturalPt.has(cluster.range.start) && !hasCursiveJoining(
        segment.text.slice(cluster.range.start - sourceOffset, cluster.range.end - sourceOffset),
      )) splitFlooredStarts.add(cluster.range.start);
    }
  }
  const hasFlooredClusters = splitFlooredStarts.size > 0;
  // WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH (balancedPaintSpacing): a
  // segment the rule did not adjust takes main's paint unchanged; one of
  // uniform spacing paints as a uniformly spaced segment (no cluster-origin
  // operations, letterSpacing pitch plus that spacing); only one whose
  // spacing varies (or that has floored clusters) is grouped below.
  const balancedPaint = segment.balancedRunSpacingAdjusted === true && !segment.verticalRun && !segment.tateChuYoko
    ? hasFlooredClusters ? 'varying' as const
      : balancedPaintSpacing(segment, clusters.map((cluster) => cluster.range.end - sourceOffset))
    : undefined;
  const balancedVarying = balancedPaint === 'varying';
  const balancedUniformPt = typeof balancedPaint === 'object' ? balancedPaint.uniformPt : 0;
  // A varying segment on a line that may reorder is split where its own
  // levels change in the direction it paints and placed in bidi order at
  // paint (flooredVisualPaintOperations), as floored operations are.
  const balancedSplitAtLevels = balancedVarying && lineMayReorder;
  const clusterOriginPaintOps = !segment.verticalRun && !segment.tateChuYoko
    && (balancedVarying
      || (typeof balancedPaint !== 'object' && (hasInternalPunctuationCompression || hasFlooredClusters)));
  const unpaddedPaintOps = segment.verticalRun
    ? (() => {
        if (!verticalGlyphMeasurement) {
          throw new Error('Vertical glyph planning capability is required for vertical text');
        }
        const template = paintOps[0]!;
        return (flooredVerticalCells ?? verticalCells ?? []).map((cell) => ({
          ...template,
          text: cell.text,
          range: {
            start: sourceOffset + cell.range.start,
            end: sourceOffset + cell.range.end,
          },
          offset: {
            xPt: cell.originPt + (flooredVerticalCells ? 0 : (
              segment.punctuationCompressions
                ?.filter((compression) => compression.end <= cell.range.start)
                .reduce((sum, compression) => sum + compression.adjustmentPt, 0)
              ?? 0
            )),
            yPt: baselineOffsetPt,
          },
          letterSpacingPt: pitchPt,
          glyphOrientation: cell.orientation,
          ...(cell.verticalFeature ? { verticalFeature: true } : {}),
          ...(cell.naturalAdvancePt !== undefined ? { naturalAdvancePt: cell.naturalAdvancePt } : {}),
          ...(cell.blockAxisInkBounds ? { blockAxisInkBounds: cell.blockAxisInkBounds } : {}),
          ...(cell.drawOffsetPt.xPt !== 0 || cell.drawOffsetPt.yPt !== 0
            ? { glyphOffsetPt: cell.drawOffsetPt }
            : {}),
        }));
      })()
    : segment.tateChuYoko
      ? paintOps.map((operation) => ({
          ...operation,
          offset: {
            // Centred on its own base: the ruby cell's widening is outside
            // it, and the base offset applies once below.
            xPt: operation.offset.xPt
              + (segment.measuredWidth - rubyPieceWideningPx(segment, rubyCellOf(segment)?.cell)) / 2,
            yPt: operation.offset.yPt,
          },
          glyphOrientation: 'upright' as const,
          ...(tateChuYokoCell ? {
            glyphBaseline: 'alphabetic' as const,
            glyphOffsetPt: { xPt: 0, yPt: tateChuYokoCell.baselineBelowMiddleEm * projected.fontSizePt },
          } : {}),
          ...(tateChuYokoScaleY !== 1 ? { scaleY: tateChuYokoScaleY } : {}),
        }))
      : clusterOriginPaintOps
        ? (() => {
            const template = paintOps[0]!;
            // Split operations are placed in bidi order at paint, so each
            // floored one stays level-uniform whichever direction the line
            // resolves. A varying balanced segment is split at its levels at
            // paint, in the direction it paints (splitAtLevelChanges).
            const levelChanges = hasFlooredClusters ? bidiLevelChanges(segment.text) : undefined;
            // A varying balanced segment (balancedPaintSpacing): its second
            // spacing is spacing, not compression. Clusters of equal
            // effective spacing paint as one contextual operation and the
            // paint splits only where the spacing changes; a group that
            // begins at such a change takes more clusters only if its first
            // cluster paints at its contextual advance alone. A compressed
            // cluster keeps main's check.
            const balancedSpacingPt = segment.balancedRunSpacingPt;
            const spacingOnly = (adjustment: number | null) => adjustment === null
              || (balancedSpacingPt !== undefined && adjustment === balancedSpacingPt)
              || adjustment === segment.balancedGridAdjustmentPt;
            const groups: Array<{
              start: number;
              end: number;
              offset: typeof clusters[number]['offset'];
              adjustmentPt: number | null;
              floored: boolean;
              /** The group's first cluster paints at its contextual advance
               * alone (judged when a cluster would join it). */
              neutral?: boolean;
            }> = [];
            // One fillText shapes a group's glyphs together, so a pair the
            // platform kerns (Chrome's text-spacing-trim kerns 。） for
            // example) moves the second glyph off the retained origin, which
            // the contextual prefix measurement already gave that kerning
            // (retainHorizontalPunctuationInkClearance). A compressed cluster
            // therefore joins its predecessor's group only when its
            // contextual advance equals its isolated one; otherwise it paints
            // from its own retained origin. Only consecutive compressed
            // clusters with equal adjustments are probed.
            // A segment is one span: one route and one substitute decision
            // (LayoutTextSeg.substituteScope). Without language stretches a
            // cluster's isolated shape then depends on its text alone, so it
            // is shaped once per distinct text (a run whose every cluster is
            // adjusted, WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH, repeats few).
            const isolatedByText = segment.textShapeRequest?.languageRanges === undefined
              && segment.textShapeRequest?.canvasLanguagePin?.parts === undefined
              ? new Map<string, number>() : undefined;
            const joinsShapingNeutrally = (start: number, end: number): boolean => {
              // Shaped clusters are contiguous and ascending: binary search.
              let low = 0;
              let high = shapedClusters?.length ?? 0;
              while (low < high) {
                const middle = (low + high) >>> 1;
                if (shapedClusters![middle]!.range.start < start) low = middle + 1;
                else high = middle;
              }
              const shaped = shapedClusters?.[low]?.range.start === start
                && shapedClusters[low]!.range.end === end ? shapedClusters[low] : undefined;
              const service = segment.textLayoutService;
              const request = segment.textShapeRequest;
              if (!shaped || !service || !request) return false;
              const clusterText = request.text.slice(shaped.range.start, shaped.range.end);
              let isolated = isolatedByText?.get(clusterText);
              if (isolated === undefined) {
                isolated = service.shape({
                  ...sliceTextShapeRequest(request, shaped.range.start, shaped.range.end),
                  measure: true,
                  clusterGeometry: false,
                }).advancePt;
                isolatedByText?.set(clusterText, isolated);
              }
              return Number.isFinite(isolated)
                && Math.abs(isolated - shaped.advancePt) <= 1e-6 * Math.max(1, Math.abs(isolated));
            };
            // One adjustment per cluster end, read with a running cursor
            // (both lists ascend) rather than a search per cluster.
            const compressionList = segment.punctuationCompressions ?? [];
            let compressionAt = 0;
            for (const cluster of clusters) {
              const relativeEnd = cluster.range.end - sourceOffset;
              if (compressionAt > 0 && compressionList[compressionAt - 1]!.end > relativeEnd) compressionAt = 0;
              while (compressionAt < compressionList.length && compressionList[compressionAt]!.end < relativeEnd) {
                compressionAt += 1;
              }
              const adjustmentPt = compressionList[compressionAt]?.end === relativeEnd
                ? compressionList[compressionAt]!.adjustmentPt : null;
              const floored = splitFlooredStarts.has(cluster.range.start);
              const previous = groups.at(-1);
              if (previous && !floored && !previous.floored
                && previous.adjustmentPt === adjustmentPt
                && !levelChanges?.(cluster.range.start - sourceOffset)
                && (balancedVarying
                  // A group that begins with a context-dependent cluster
                  // (the second of a kerned pair) would draw it at its
                  // isolated advance and move every cluster after it, so
                  // nothing joins such a group; the segment's first group
                  // starts where its contextual measurement starts.
                  ? (previous === groups[0] || (previous.neutral ??= joinsShapingNeutrally(
                    previous.start - sourceOffset, previous.end - sourceOffset,
                  ))) && (spacingOnly(adjustmentPt) || joinsShapingNeutrally(
                    cluster.range.start - sourceOffset, relativeEnd,
                  ))
                  : adjustmentPt === null || joinsShapingNeutrally(
                    cluster.range.start - sourceOffset, relativeEnd,
                  ))) {
                previous.end = cluster.range.end;
              } else {
                groups.push({
                  start: cluster.range.start,
                  end: cluster.range.end,
                  offset: cluster.offset,
                  adjustmentPt,
                  floored,
                });
              }
            }
            return groups.map((group) => {
              const text = segment.text.slice(group.start - sourceOffset, group.end - sourceOffset);
              return {
                ...template,
                text,
                range: { start: group.start, end: group.end },
                offset: group.offset,
                // A floored operation draws one cluster: no internal pitch,
                // and its glyph stays on its own origin in either direction.
                letterSpacingPt: group.floored ? 0 : pitchPt + (group.adjustmentPt ?? 0),
                ...(group.floored
                  ? { naturalAdvancePt: drawnGlyphAdvancePt(
                      segment, text, scaleX, flooredClusterNaturalPt.get(group.start)!,
                    ) }
                  : {}),
              };
            });
          })()
        : paintOps;
  const basePaintOps = segment.snapGridClass === 'eastAsia'
    ? (() => {
        const template = unpaddedPaintOps[0];
        if (!template) return unpaddedPaintOps;
        const plannedCells = segment.verticalRun ? flooredVerticalCells ?? verticalCells : undefined;
        if (plannedCells && plannedCells.length === unpaddedPaintOps.length) {
          // A planned vertical run keeps each cell's own glyph (its vertical
          // form, orientation, `vert` feature and draw offset) in its snapped
          // grid cell (the cluster: cell start and cells). An upright or
          // rotated glyph is drawn centred on its origin: the cell midpoint
          // and its offset from its planned cell centre, each applied once.
          // A sideways piece is drawn from its pen, centred in the cell, with
          // its offset from its planned cell's leading edge.
          let startPt = 0;
          const placed = plannedCells.map((cell, index) => {
            const startOfCell = startPt;
            startPt += cell.advancePt;
            return { cell, operation: unpaddedPaintOps[index]!, startPt: startOfCell };
          });
          const owners = plannedCellOwners(plannedCells, clusters.map((cluster) => ({
            start: cluster.range.start - sourceOffset,
            end: cluster.range.end - sourceOffset,
          })));
          return clusters.map((cluster, clusterIndex) => {
            const start = cluster.range.start - sourceOffset;
            const end = cluster.range.end - sourceOffset;
            const owner = owners[clusterIndex]! >= 0 ? placed[owners[clusterIndex]!] : undefined;
            const penPt = cluster.offset.xPt + (cluster.glyphOffsetPt ?? 0);
            if (!owner) {
              return {
                ...template,
                text: segment.text.slice(start, end),
                range: cluster.range,
                offset: { xPt: penPt, yPt: cluster.offset.yPt },
              };
            }
            const { cell, operation, startPt: cellStartPt } = owner;
            const whole = cell.range.start === start && cell.range.end === end;
            const xPt = cell.orientation === 'sideways'
              ? penPt + (whole ? cell.originPt - cellStartPt : 0)
              : cluster.offset.xPt + cluster.advancePt / 2
                + (cell.originPt - (cellStartPt + cell.advancePt / 2));
            return {
              ...operation,
              text: whole ? operation.text : segment.text.slice(start, end),
              range: cluster.range,
              offset: { xPt, yPt: operation.offset.yPt },
            };
          });
        }
        return clusters.map((cluster) => ({
          ...template,
          text: segment.text.slice(
            cluster.range.start - sourceOffset,
            cluster.range.end - sourceOffset,
          ),
          range: cluster.range,
          offset: cluster.glyphOffsetPt
            ? { xPt: cluster.offset.xPt + cluster.glyphOffsetPt, yPt: cluster.offset.yPt }
            : cluster.offset,
        }));
      })()
    : snapLeadingPadPt === 0
      ? unpaddedPaintOps
      : unpaddedPaintOps.map((operation) => ({
          ...operation,
          offset: {
            xPt: operation.offset.xPt + snapLeadingPadPt,
            yPt: operation.offset.yPt,
          },
        }));
  const retainedDecorationTerminalAdvancePt =
    characterGrid?.type === 'snapToChars'
    && terminalUnderline
    && !segment.verticalRun
    && paragraph.bidi !== true
    && segment.selectedFaceInkBounds
      ? griddedTerminalInkAdvancePt ?? (
          basePaintOps.length === 1
            ? basePaintOps[0]!.offset.xPt
              + (basePaintOps[0]!.glyphOffsetPt?.xPt ?? 0)
              + segment.selectedFaceInkBounds.xMaxPt * (basePaintOps[0]!.scaleX ?? 1)
            : decorationTerminalAdvancePt
        )
      : decorationTerminalAdvancePt;
  return {
    ...style,
    kind: 'text', measuredWidthPt: segment.measuredWidth,
    ...(hasNativeUnitReceipt(segment) ? { nativeBaseDirection: segment.nativeLevelUnit!.baseDirection } : {}),
    ...(ownsNativePrefix ? { nativeVisiblePrefix: segment.nativeVisiblePrefix } : {}),
    ...(segment.leadingWordBoundaryPx ? { leadingSeamPairPt: segment.leadingWordBoundaryPx } : {}),
    ...(clusterOriginPaintOps && balancedSplitAtLevels ? { levelUniformSplitPaint: true as const } : {}),
    characterGridDeltaPt: gridPt,
    ...(segment.latinSpaceCompressionPx ? {
      trailingSpaceCompressionPt: segment.latinSpaceCompressionPx,
    } : {}),
    // A discretionary glyph has real ink and advance, but no source UTF-16
    // units. Keep its shaped geometry at the authored zero-length boundary.
    clusters: segment.optionalHyphenGlyph ? clusters.map(cluster => ({
      ...cluster, range: { start: sourceOffset, end: sourceOffset },
    })) : clusters,
    basePaintOps: basePaintOps.map((operation) => ({
      ...operation,
      ...(segment.optionalHyphenGlyph ? { range: { start: sourceOffset, end: sourceOffset } } : {}),
      offset: { ...operation.offset,
        // Cluster-origin groups (punctuation compression, condensed floor)
        // and snapped East Asian cells take their origins from the clusters,
        // which already hold the word boundary, the automatic East Asian gap
        // and the ruby base offset.
        xPt: clusterOriginPaintOps || segment.snapGridClass === 'eastAsia'
          ? operation.offset.xPt
          : operation.offset.xPt + (segment.leadingWordBoundaryPx ?? 0)
            + (segment.autoSpaceLeadingPx ?? 0) + rubyBaseOffsetPx(segment) },
      // Measurement resolves w:spacing, docGrid character pitch, and w:fitText
      // into one authoritative per-scalar pitch. A planned vertical upright or
      // rotate cell already owns that pitch in its retained origin and advance;
      // applying Canvas letterSpacing again would move a centered single glyph
      // on the physical cross axis. Contextual sideways text and horizontal
      // tate-chu-yoko retain Canvas spacing within their multi-glyph operation.
      letterSpacingPt:
        segment.verticalRun && operation.glyphOrientation !== 'sideways'
          ? 0
          : clusterOriginPaintOps
            ? operation.letterSpacingPt
            : pitchPt + balancedUniformPt,
      ...(!segment.verticalRun && segment.selectedFaceInkBounds
        ? { inkBounds: segment.selectedFaceInkBounds }
        : {}),
      ...(!segment.verticalRun && segment.selectedFaceInkBounds
        && operation.glyphOrientation === undefined
        ? {
            blockAxisInkBounds: {
              startPt: (operation.glyphOffsetPt?.yPt ?? 0)
                - segment.selectedFaceInkBounds.ascentPt,
              endPt: (operation.glyphOffsetPt?.yPt ?? 0)
                + segment.selectedFaceInkBounds.descentPt,
            },
          }
        : {}),
    })),
    breakBefore: segment.breakBefore !== false,
    rtl: segment.rtl,
    digitsAsAN: segment.digitsAsAN,
    ...(segment.runIsolate ? { runIsolate: segment.runIsolate } : {}),
    ...(segment.bidiSpan ? { bidiSpan: segment.bidiSpan } : {}),
    fixedPitch: segment.fitTextRegionIndex !== undefined || segment.snapGridClass !== undefined
      || segment.tateChuYoko === true,
    ...(segment.listLabel !== undefined ? { listLabel: true as const } : {}),
    ...(characterGrid?.type === 'snapToChars' && terminalUnderline
      ? { decorationTerminalAdvancePt: retainedDecorationTerminalAdvancePt }
      : {}),
    ...(retainedGeometry ? { retainedGeometry } : {}),
    ...(paintPlan ? { paintPlan: characterGrid?.type === 'snapToChars' ? (() => {
      let first = 0;
      return paintPlan.map((span, index) => {
        // The stretch's first cluster, for the lead of its cells.
        while (first < clusters.length - 1 && clusters[first]!.range.start < span.range.start) first += 1;
        const leadPt = index > 0 ? cellLeadPt.get(clusters[first]!.range.start) : undefined;
        const led = leadPt ? { ...span, leadPt } : span;
        if (index === paintPlan.length - 1 || !stretches![index]!.run.underline
          || !segment.textLayoutService || !segment.textShapeRequest) return led;
        // The stretch's final cluster, shaped alone for its glyph's ink.
        let last = clusters.length - 1;
        while (last > 0 && clusters[last]!.range.start >= span.range.end) last -= 1;
        const cluster = clusters[last]!;
        const start = cluster.range.start - sourceOffset;
        const end = cluster.range.end - sourceOffset;
        const shape = segment.textLayoutService.shape({
          ...sliceTextShapeRequest(segment.textShapeRequest, start, end), measure: true,
        });
        const inked = !segment.verticalRun && paragraph.bidi !== true && !/\s$/u.test(segment.text.slice(start, end));
        return { ...led, terminalAdvancePt: cluster.offset.xPt + (cluster.glyphOffsetPt ?? 0)
          + (inked ? completeInkBounds(shape).xMaxPt : shape.advancePt) * scaleX };
      });
    })() : paintPlan } : {}),
    // (Half-cell spaces, WORD_BALANCED_SPACE_CELL, do not widen first.)
    ...(segment.widthBalanceSpaceSequence ? { widestSpacePt: 0 } : segment.latinSpaceFloorRatio !== undefined
      ? { widestSpacePt: wordEarlierJustifiedSpaceMaximumPt(
          calcEffectiveFontPx(segment, 1) * segment.latinSpaceFloorRatio * scaleX, trackingPt + gridPt) } : {}),
    ...(segment.autoSpaceBeforePt !== undefined && (segment.autoSpaceLeadingPx ?? 0) > 0
      ? { autoSpace: { appliedPt: segment.autoSpaceLeadingPx!, naturalPt: segment.autoSpaceBeforePt } }
      : {}),
    ...(segment.selectedFaceFontBox ? { selectedFaceFontBox: segment.selectedFaceFontBox } : {}),
    ...(segment.textLayoutService ? { textLayoutService: segment.textLayoutService } : {}),
    ...(segment.textShapeRequest ? { textShapeRequest: segment.textShapeRequest } : {}),
  };
}

export function logicalTextSegmentLength(segment: LayoutTextSeg): number {
  return segment.metricOnly || segment.optionalHyphenGlyph ? 0 : segment.text.length;
}
