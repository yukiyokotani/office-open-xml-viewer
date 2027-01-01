import { createLineOrderResolver, type LineOrderResolver } from './bidi-line.js';
import type { TabStop } from './types';
import type { KinsokuRules } from '@silurus/ooxml-core';
import { resolveWordKinsokuRules } from '@silurus/ooxml-core';
import { prepareFloatWrap, type PreparedFloatWrap } from './float-layout.js';
import { cloneSegmentsForLinePass, convergeLineWrap } from './layout/line-wrap-convergence.js';
import type { MeasurementTextContext, VerticalGlyphMeasurementService } from './layout/measurement-capabilities.js';
import { type DocGridCtx, type LayoutLine, type LayoutSeg, type LineBoundary, type WrapLayoutCtx } from './line-breaker/model.js';
import { DEFAULT_TAB_PT, hasRtlDecimalTabCapability, type BidiTabOrderPolicy } from './line-breaker/tabs.js';
import { runLineBreakerPass, type LineFitWidth } from './line-breaker/pass-driver.js';
import type { CjkClosingMarkHang, OverflowPunctuation } from './layout/line-compatibility.js';
import type { JustifiedGapCharacters } from './text-distribute.js';
export { type LineBoundary, type LayoutTextSeg, type LayoutTabSeg, type LayoutImageSeg, type LayoutMathSeg, type LayoutLineBreak, type LayoutSeg, type LayoutLine, type WrapLayoutCtx, type DocGridCtx, type LineLayoutEnvironment } from './line-breaker/model.js';
export { gridCharDeltaPx, eaGlyphCount, gridSegDeltaPx, segmentCharacterGridDeltaPx, charSpacingDeltaPx, condensedSpacingMayFloor, condensedClusterFloorPx, type NaturalClusterAdvance, type CondensedAdvanceUnits, effectiveCharacterSpacingPt, punctuationCompressionTotalPt, widthBalanceSpaceAdjustmentTotalPt, widthBalanceSpaceAdjustmentForTextPt, slicedPunctuationCompressions, charScaleFactor, segLetterSpacingPx, segAdvanceWidth, type SnapToCharsClass, snapToCharsClass, snapToCharsAllocatedWidthPx, isGridLineRule } from './line-breaker/advance.js';
export { rubyAscentReservePx } from './line-breaker/ruby-metrics.js';
export { quoteAll, ARABIC_TAIL_SANS, sansTail, serifTail, fontFamilyNormalizeCache, fontFamilyPitchesByClasses, fontFamilyCharsetsByClasses, fontClassesWithPitches, normalizeFontFamily, normalizeFontFamilyUncached, normalizeFontFamilyStack, buildFont, segmentIntendedSingleLinePx, segmentEastAsiaFloorSingleLinePx, getDefaultFontSize, getDefaultFontFamily } from './line-breaker/font-routes.js';
export { docGridLineCells, eastAsianGridCountSinglePx, lineBoxHeight, emptyLineNaturalPx, type MarkLineMetrics, paragraphMarkLineMetrics, paragraphMarkLineHeight, lineBelowBaselinePx, paragraphMarkBelowBaselinePt } from './line-breaker/line-metrics.js';
export { splitSmallCapsCase, type NoteNumbering, formatNoteNumber, resolveFieldText, hasCJKBreakOpportunity, rtlNumbers, splitByComplexScript, splitByEastAsia, digitSlices, splitTextForLayout } from './line-breaker/text-runs.js';
export { fitCJKPrefix } from './line-breaker/fit-search.js';
export { KinsokuTablesUnsafeStop } from './line-breaker/pass-operations.js';
export { DEFAULT_TAB_PT, resolveDefaultTabPt, type BidiTabItem, type BidiTabResult, layoutBidiTabStops } from './line-breaker/tabs.js';
export { buildSegments, keepsWordLineBoxes } from './line-breaker/segment-builder.js';

/** WORD_JUSTIFIED_INTERWORD_COMPRESSION for the paragraph. */
export type JustifiedCompressionOption = boolean | Readonly<{
  /** No positive-expansion plan: acquire gap work only for contraction. */
  admissionOnly?: boolean;
  /** Lines with East Asian text follow WORD_MODE15_JUSTIFIED_SHARES; the
   * characters whose boundaries count there. */
  shares?: JustifiedGapCharacters;
  /** WORD_LATIN_LINE_END_ROOM: a mark hangs where the spaces take the rest. */
  marksHang?: boolean;
}>;

export function layoutLines(
  ctx: MeasurementTextContext,
  segs: LayoutSeg[],
  maxWidth: number,
  firstIndent: number,
  scale: number,
  tabStops?: TabStop[],
  wrapCtx?: WrapLayoutCtx,
  fontFamilyClasses?: Record<string, string>,
  tabOriginPx?: number,
  kinsoku?: KinsokuRules,
  characterGrid?: DocGridCtx,
  defaultTabPt?: number,
  marginRightPx?: number,
  baseRtl?: boolean,
  isJustified?: boolean,
  stretchLastLine?: boolean,
  startBoundary?: LineBoundary,
  widthPolicy?: 'bounded' | 'intrinsic' | 'unwrapped',
  verticalGlyphMeasurement?: VerticalGlyphMeasurementService,
  overflowPunct?: OverflowPunctuation,
  justifiedCompression?: JustifiedCompressionOption,
  lineFit?: LineFitWidth,
  cjkClosingMarkHang?: CjkClosingMarkHang,
  bidiOrdering?: BidiTabOrderPolicy,
  lineEdgeRules?: KinsokuRules,
  internalLimitScale?: number,
  kinsokuTablesStop?: boolean,
  lineEndIdeographicSpaceHangs?: boolean,
): LayoutLine[];

export function layoutLines(
  ctx: MeasurementTextContext,
  segs: LayoutSeg[],
  maxWidth: number,
  firstIndent: number,
  scale: number,
  tabStops: TabStop[] = [],
  wrapCtx?: WrapLayoutCtx,
  fontFamilyClasses: Record<string, string> = {},
  // Paragraph left-indent in px. Tab-stop positions are measured from the text
  // margin (ECMA-376 §17.3.1.37), but layout is paraX-relative, so subtract this.
  tabOriginPx: number = 0,
  // ECMA-376 §17.3.1.16 kinsoku (WORD_KINSOKU_TABLES). Default: on, with the
  // Word table of a document without an East Asian language; the CJK
  // overflow path retracts the break to a kinsoku-legal position.
  kinsoku: KinsokuRules = resolveWordKinsokuRules({}),
  // ECMA-376 §17.6.5 docGrid CHARACTER grid. The grid kind and pitch travel
  // together so measure, line breaking, and retained paint cannot disagree on
  // whether the delta applies to all characters or East Asian characters only.
  characterGrid: DocGridCtx | undefined = undefined,
  // ECMA-376 §17.15.1.25 — automatic tab-stop interval (pt). The automatic-stop
  // grid (`nextTabStop`) multiplies this by `scale`; defaults to the spec absent
  // value (720 twips = 36pt) for callers without document settings.
  defaultTabPt: number = DEFAULT_TAB_PT,
  // ECMA-376 §17.3.3.23 — paraX-relative X (px) of the TEXT-MARGIN right edge,
  // used only to resolve a `<w:ptab w:relativeTo="margin">`. Equals
  // `maxWidth + indentRightPx`; defaults to `maxWidth` (correct when the
  // paragraph has no right indent — the common footer case). The margin LEFT
  // edge is `-tabOriginPx`. `relativeTo="indent"` uses the content box
  // (`[0, maxWidth]`) and needs neither.
  marginRightPx: number = maxWidth,
  // ECMA-376 §17.3.1.6 `<w:bidi>` — the paragraph's base direction is RTL. Tab
  // stops mirror to the leading (right) edge in this case (§17.18.84 start/end
  // are logical edges): the tab widths are computed in the VISUAL frame by a
  // per-line post-pass (`layoutBidiTabStops`) instead of the LTR pen math, and
  // tabs do not trigger the LTR right/center/overflow wrap paths. Default false
  // ⇒ the LTR tab paths run unchanged (byte-identical output).
  baseRtl = false,
  // ECMA-376 §17.18.44 paragraph classification. The fit budget is gated per
  // prospective line with the same predicate the paint pass uses.
  isJustified = false,
  // `distribute`/`thaiDistribute` stretch the logical last line; `both` and
  // kashida modes leave true-last/manual-break lines non-justified.
  stretchLastLine = false,
  startBoundary?: LineBoundary,
  widthPolicy: 'bounded' | 'intrinsic' | 'unwrapped' = 'bounded',
  verticalGlyphMeasurement?: VerticalGlyphMeasurementService,
  overflowPunct: OverflowPunctuation = false,
  justifiedCompression: JustifiedCompressionOption = false,
  // WORD_KASHIDA_LINE_FIT: the part of each bounded line's width its text may
  // fill; retained paint still justifies to the full width.
  lineFit?: LineFitWidth,
  // WORD_JUSTIFICATION_PUNCTUATION_HANG, absent outside its measured scope.
  cjkClosingMarkHang?: CjkClosingMarkHang,
  bidiOrdering?: BidiTabOrderPolicy,
  lineEdgeRules?: KinsokuRules,
  internalLimitScale = 1,
  // WORD_KINSOKU_TABLES library policy: the caller lays the paragraph out
  // with the established rules once a line is unsafe under the tables
  // (paragraph-measure.ts), so the pass may stop there
  // (KinsokuTablesUnsafeStop). Only a pass no float exclusion reaches
  // stops: every pass of its wrap convergence breaks the same lines, where
  // with exclusions the final pass alone decides.
  kinsokuTablesStop = false,
  // WORD_IDEOGRAPHIC_SPACE_LINE_END: false where w:wordWrap is off.
  lineEndIdeographicSpaceHangs = true,
  passContext?: Readonly<{
    probeHeights: readonly number[] | null;
    decimalOrder?: LineOrderResolver;
    probeFloors?: readonly number[] | null;
    probeLeadings?: readonly number[] | null;
    preparedFloatWrap?: PreparedFloatWrap;
  }>,
): LayoutLine[] {
  if (passContext === undefined) {
    // Only RTL decimal acquisition can request the projection. This owner is
    // shared by convergence passes, never another paragraph or retained model.
    const decimalOrder = hasRtlDecimalTabCapability(baseRtl, tabStops)
      ? createLineOrderResolver() : undefined;
    // Keep the pass inside the existing declaration: extracting this root
    // implementation would widen the frozen migration boundary, while moving
    // it under layout/ would reverse that layer's dependency direction. The
    // public overload deliberately hides this pass-only context from .d.ts.
    const runPass = (
      probeHeights: readonly number[] | null,
      preparedFloatWrap?: PreparedFloatWrap,
      probeFloors: readonly number[] | null = null,
      probeLeadings: readonly number[] | null = null,
    ): LayoutLine[] => (layoutLines as unknown as (
      ...args: unknown[]
    ) => LayoutLine[])(
      ctx,
      cloneSegmentsForLinePass(segs),
      maxWidth,
      firstIndent,
      scale,
      tabStops,
      wrapCtx,
      fontFamilyClasses,
      tabOriginPx,
      kinsoku,
      characterGrid,
      defaultTabPt,
      marginRightPx,
      baseRtl,
      isJustified,
      stretchLastLine,
      startBoundary,
      widthPolicy,
      verticalGlyphMeasurement,
      overflowPunct,
      justifiedCompression,
      lineFit,
      cjkClosingMarkHang,
      bidiOrdering,
      lineEdgeRules,
      internalLimitScale,
      kinsokuTablesStop && wrapCtx?.hasExclusions !== true,
      lineEndIdeographicSpaceHangs,
      { probeHeights, probeFloors, probeLeadings, preparedFloatWrap, decimalOrder },
    );
    // DrawingML wrap=none (§21.1.2.1.1) removes only the automatic break at the
    // text-body edge; floats of the same story (e.g. a §17.3.1.11 frame host)
    // still exclude its lines. An unwrapped line with a wrap context therefore
    // takes the same exclusion fixed point and publishes the same allocation
    // provenance as a bounded one. Intrinsic measurement has no placement.
    if (!wrapCtx || widthPolicy === 'intrinsic') return runPass(null);
    const preparedFloatWrap = wrapCtx.lineWindow
      ? undefined
      : prepareFloatWrap(wrapCtx.floats);
    const lines = convergeLineWrap(
      (probeHeights, probeFloors, probeLeadings) => {
        const passLines = runPass(probeHeights, preparedFloatWrap, probeFloors, probeLeadings);
        return wrapCtx.resolveLines?.(passLines) ?? passLines;
      },
      (line) => wrapCtx.lineBoxH(
        line.ascent,
        line.descent,
        line.hasRuby,
        line.intendedSingle,
        line.eastAsian,
        line.gridCountSingle,
        line.positionAuto,
        line.inlinePictureTextSingle,
        line.latinGridCountSingle,
      ),
      wrapCtx.resolveLineAdvances,
      wrapCtx.probeTrailingLeading,
      internalLimitScale,
    );
    const advances = wrapCtx.resolveLineAdvances?.(lines);
    return lines.map((line, index) => ({
      ...line,
      // Publish provenance only after exact-state convergence confirms the
      // same physical partition, probes and tops, never on an exploratory pass.
      wrapAllocation: Object.freeze({
        physicalLineIndex: line.physicalLineIndex!,
        topYPt: line.topY!,
        advancePt: advances?.[index] ?? wrapCtx.lineBoxH(
          line.ascent, line.descent, line.hasRuby, line.intendedSingle,
          line.eastAsian, line.gridCountSingle, line.positionAuto,
          line.inlinePictureTextSingle, line.latinGridCountSingle,
        ),
      }),
    }));
  }
  return runLineBreakerPass({
    ctx, segs, maxWidth, firstIndent, scale, tabStops, wrapCtx,
    fontFamilyClasses, tabOriginPx, kinsoku, lineEdgeRules, characterGrid, defaultTabPt,
    marginRightPx, baseRtl, isJustified, stretchLastLine, startBoundary, bidiOrdering,
    widthPolicy, verticalGlyphMeasurement, overflowPunct,
    justifiedCompression: justifiedCompression !== false,
    justifiedCompressionAdmissionOnly: typeof justifiedCompression === 'object'
      && justifiedCompression.admissionOnly === true,
    justifiedShares: typeof justifiedCompression === 'object' ? justifiedCompression.shares : undefined,
    justifiedMarksHang: typeof justifiedCompression === 'object' && justifiedCompression.marksHang === true,
    lineEndIdeographicSpaceHangs,
    ...(lineFit ? { lineFit } : {}),
    ...(cjkClosingMarkHang ? { cjkClosingMarkHang } : {}), internalLimitScale, passContext,
    ...(kinsokuTablesStop ? { kinsokuTablesStop } : {}),
  });
}

/**
 * Scalars layout itself paints or measures that the document text need not
 * spell, for font-source subset demand (`font-source-load.ts`). Every
 * document's demand includes them, so a `unicode-range` subset holding any of
 * them loads whenever its family is claimed. Keep this next to the emitters:
 *
 * - ASCII U+0020–U+007E: PAGE / NUMPAGES results and automatic note numbers in
 *   the ASCII number formats (`resolveFieldText`, `formatNoteNumber`; other
 *   formats make demand `'all'`), DATE / TIME picture items (digits, English
 *   month and weekday names, AM/PM; `formatDateTimePicture`), tab leaders
 *   `.` `-` `_` (layout/measured-line-plan.ts), optional and automatic hyphens `-`
 *   (segment-builder.ts), the `x` metric probe, the underline probe `_`
 *   (measured-text-segment.ts, measured-line-plan.ts, paragraph-numbering.ts) and
 *   baseline probe `M` (measured-line-plan.ts), the reference-advance probe letters
 *   and digit (layout-runtime.ts), and the shared Canvas sentinels;
 * - U+00B7 MIDDLE DOT: the `middleDot` tab leader (layout/measured-line-plan.ts);
 * - U+3042 HIRAGANA LETTER A: the East Asian paragraph-mark probe
 *   (line-breaker/line-metrics.ts, segment-builder.ts) and the
 *   reference-advance probe (layout-runtime.ts);
 * - U+4E00 CJK UNIFIED IDEOGRAPH-4E00: the ideographic-cell probe of
 *   character-grid and full-width punctuation metrics (segment-builder.ts)
 *   and the reference-advance probe (layout-runtime.ts).
 *
 * `font-demand-coverage.test.ts` asserts that finite demand covers every
 * scalar layout measures or paints over a representative corpus.
 *
 * Emphasis-mark glyphs (§17.3.2.12) are demanded per run that carries one
 * (layout/measured-text-segment.ts `emphasisGlyph`), not here, so a document without them never
 * loads the subsets holding them.
 */
export const LAYOUT_SYNTHESIZED_SCALARS: readonly number[] = Object.freeze([
  ...Array.from({ length: 0x7e - 0x20 + 1 }, (_, index) => 0x20 + index),
  0x00b7,
  0x3042,
  0x4e00,
]);
