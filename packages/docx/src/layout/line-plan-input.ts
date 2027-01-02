// The input model of planLine: the measured segments of one line, and the checks
// of its lengths.
import type { LineGapModel } from '../line-breaker/line-gaps.js';
import type { LayoutTextSeg } from '../line-layout.js';
import type {
  RetainedEmphasisClusterInk,
  RetainedEmphasisMarkInput,
} from './retained-typography.js';
import type { TextPlacement } from './types.js';

export function finitePt(value: number, name: string): number {
  if (!Number.isFinite(value)) throw new RangeError(`${name} must be finite`);
  return value;
}

export function finiteNonNegative(value: number, name: string): number {
  if (!Number.isFinite(value) || value < 0) {
    throw new RangeError(`${name} must be finite and non-negative`);
  }
  return value;
}

export type MeasuredTextPlanSegment = Readonly<
  Omit<TextPlacement, 'origin' | 'bounds' | 'advancePt' | 'paintOps'> & {
    measuredWidthPt: number;
    /** Acquisition-only grid contribution, independent of run tracking. */
    characterGridDeltaPt?: number;
    basePaintOps: readonly import('./types.js').TextPaintOp[];
    /** Physical advance from the segment origin through the final glyph. Word
     * retains later grid slack for layout but excludes it from a terminal underline. */
    decorationTerminalAdvancePt?: number;
    /** False when this segment continues the preceding shaped grapheme. */
    breakBefore?: boolean;
    /** WordprocessingML bidi classification facts consumed by the shared UAX#9 seam. */
    rtl?: boolean;
    digitsAsAN?: boolean;
    runIsolate?: 'own' | 'ltr';
    bidiSpan?: LayoutTextSeg['bidiSpan'];
    /** A fitText region, a character-grid cell or a horizontal-in-vertical
     * cell is an atom for paragraph justification. */
    fixedPitch?: boolean;
    /** A list label emitted as leading runs (`LayoutSegSource.listLabel`):
     * its spaces take no justification. */
    listLabel?: true;
    /** The kashida plan's tatweel insertions (code point index, count) the
     * line applied to this segment's paint text. */
    kashidaInsertions?: readonly Readonly<{ beforeCp: number; count: number }>[];
    /** Acquisition-only authority used to shape the final contextual kashida string. */
    textLayoutService?: import('./text.js').TextLayoutService;
    textShapeRequest?: import('./text.js').TextShapeRequest;
    /** Private acquisition receipt, consumed before publishing paint. */
    nativeBaseDirection?: 'ltr' | 'rtl';
    nativeVisiblePrefix?: import('./text.js').NativeVisiblePrefixAuthority;
    /** Selected face's font box, retained independently of authored decoration
     * so application overlays can use the same character-height rectangle. */
    selectedFaceFontBox?: Readonly<{ ascentPt: number; descentPt: number }>;
    retainedGeometry?: RetainedTextGeometryPlan;
    /** WORD_JUSTIFIED_STRETCH_ORDER: the advance a U+0020 of this segment
     * reaches before any other gap widens, where it does not follow from the
     * space's own advance. */
    widestSpacePt?: number;
    /** WORD_EAST_ASIAN_AUTO_SPACE gap before this segment's first glyph:
     * the applied advance (already in `measuredWidthPt`) and its natural
     * quarter em. */
    autoSpace?: Readonly<{ appliedPt: number; naturalPt: number }>;
    /** WORD_KERNED_SPACE_PAIRS pair with the preceding piece, already in
     * `measuredWidthPt` and in the cluster offsets. */
    leadingSeamPairPt?: number;
    /** Its cluster-origin operations are split at bidi level changes
     * (balancedPaintSpacing, a varying segment on a line that may reorder),
     * so paint places them in bidi order. Private to the plan. */
    levelUniformSplitPaint?: true;
    /** FORMATTING_SEAM_NO_BREAK: the paints of the runs whose text this
     * segment holds, where they differ (paintSpanPlan). Private to the plan:
     * the placed piece publishes {@link TextPlacement.paintSpans}. */
    paintPlan?: readonly PaintSpanPlan[];
  }
>;

/** One run's paint over its stretch of a segment that holds the text of
 * several runs (source offsets, as the segment's clusters). */
export interface PaintSpanPlan {
  readonly range: import('./types.js').TextRange;
  readonly sourceRunIndex: number;
  readonly color: TextPlacement['color'];
  readonly background?: string;
  /** The background is a highlight (§17.3.2.15), not run shading. */
  readonly highlight?: true;
  /** The decoration geometry of the stretch. */
  readonly geometry?: Pick<RetainedTextGeometryPlan, 'base' | 'underline' | 'strike'>;
  /** `word-snap-to-chars-terminal-underline` for an underlined stretch that
   * another follows: the advance from the segment's origin through the ink
   * of the stretch's final glyph (MeasuredTextPlanSegment's
   * decorationTerminalAdvancePt is that of the segment's end). */
  readonly terminalAdvancePt?: number;
  /** How far before the pen of its first cluster the stretch begins: a
   * horizontal cluster on a §17.6.5 snapToChars grid is drawn centred in
   * its cells, and the stretch is the cells. */
  readonly leadPt?: number;
}

export type RetainedInkMetric = Pick<
  import('./text.js').GlyphMeasurement,
  'ascentPt' | 'descentPt' | 'inkBounds'
>;

export interface RetainedTextGeometryPlan {
  /** The font box of the text. */
  readonly base: Pick<RetainedInkMetric, 'ascentPt' | 'descentPt'>;
  readonly underline?: Readonly<{
    authoredStyle?: string;
    color: string;
    probe: RetainedInkMetric;
    /** Set on raised and lowered text (joinRaisedUnderlines). */
    vertAlign?: 'super' | 'sub';
  }>;
  readonly strike?: Readonly<{
    double: boolean;
    probe: RetainedInkMetric;
  }>;
  readonly emphasis?: Readonly<{
    authored: string;
    glyph: string;
    mark: RetainedEmphasisMarkInput;
    clusterInk: readonly RetainedEmphasisClusterInk[];
  }>;
}

export interface MeasuredTabPlanSegment {
  readonly kind: 'tab';
  readonly range: import('./types.js').TextRange;
  readonly sourceRunIndex?: number;
  readonly measuredWidthPt: number;
  /** WORD_ALIGNED_TAB_CELL_FIT_BACK: gap the tab may still take from the slack. */
  readonly alignedGapLimitPt?: number;
  readonly leader: import('./types.js').TabPlacement['leader'];
  readonly fontSizePt: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: Readonly<{
    readonly base: RetainedInkMetric;
    readonly authoredStyle?: string;
    readonly color: string;
    readonly probe: RetainedInkMetric;
  }>;
  readonly leaderShape?: Readonly<{
    glyph: string;
    advancePt: number;
    fontRoute: import('@silurus/ooxml-core').CanvasFontRoute;
    fontSizePt: number;
    fontWeight: number;
    fontStyle: 'normal' | 'italic';
    color: import('./types.js').TextColorPolicy;
  }>;
  /** w:position of the tab's run: the baseline of its leader and underline. */
  readonly raisePt?: number;
}

export interface MeasuredResourcePlanSegment {
  readonly kind: 'resource';
  readonly range: import('./types.js').TextRange;
  readonly sourceRunIndex?: number;
  readonly measuredWidthPt: number;
  readonly resourceKey: string;
  readonly resourceKind: import('./types.js').InlineResourceKind;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly topOffsetPt: number;
  /** Relative paint offset from the pen position (§20.4.2.6 inline effect
   * extent before the object, or a list label's inset); the advance is unchanged. */
  readonly leftOffsetPt?: number;
  readonly orientation?: import('./types.js').UprightResourceOrientation;
  /** WORD_INLINE_ROTATED_PICTURE_LINE_CLIP: paint clipped to the line box's
   * vertical extent. */
  readonly clipToLine?: true;
  /** WORD_CELL_CONTENT_CLIP: a VML picture is painted outside the cell clip. */
  readonly escapesCellClip?: true;
  /** Clockwise turn (degrees) the resource paints with about its box centre. */
  readonly rotationDeg?: number;
}

export interface MeasuredUnavailableResourcePlanSegment {
  readonly kind: 'unavailable-resource';
  readonly range: import('./types.js').TextRange;
  readonly measuredWidthPt: number;
  readonly resourceKind: 'image' | 'chart';
  readonly widthPt: number;
  readonly heightPt: number;
  readonly topOffsetPt: number;
  /** §20.4.2.6 inline effect extent before the object; the advance is unchanged. */
  readonly leftOffsetPt?: number;
  /** WORD_INLINE_OBJECT_EXACT_LINE: the placeholder is clipped to its line
   * like the picture it stands for. */
  readonly clipToLine?: true;
  /** WORD_CELL_CONTENT_CLIP: as the VML picture it stands for. */
  readonly escapesCellClip?: true;
  readonly drawingId: string;
  /** The run whose placeholder drawing this line owns. */
  readonly sourceRunIndex: number;
}

export interface MeasuredInlineDrawingPlanSegment {
  readonly kind: 'inline-drawing';
  readonly range: import('./types.js').TextRange;
  readonly measuredWidthPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly topOffsetPt: number;
  /** Relative paint offset from the pen position; the advance is unchanged. */
  readonly leftOffsetPt?: number;
  /** WORD_VML_HORIZONTAL_RULE_LINE: a horizontal rule overflows its table
   * cell, painted outside the cell content clip. */
  readonly escapesCellClip?: true;
  readonly drawingId: string;
  /** The run whose shape drawing this line owns. */
  readonly sourceRunIndex: number;
}

export interface MeasuredAnchorHostPlanSegment {
  readonly noteReference?: TextPlacement['noteReference'];
  readonly kind: 'anchor-host';
  readonly measuredWidthPt: 0;
  readonly range: import('./types.js').TextRange;
  readonly sourceMetrics?: Readonly<{ ascentPt: number; descentPt: number }>;
  readonly anchorOccurrenceId?: string;
}

export type MeasuredLinePlanSegment =
  | MeasuredTextPlanSegment
  | MeasuredTabPlanSegment
  | MeasuredResourcePlanSegment
  | MeasuredUnavailableResourcePlanSegment
  | MeasuredInlineDrawingPlanSegment
  | MeasuredAnchorHostPlanSegment;

export interface MeasuredLinePlanInput {
  readonly justifiedCompressionPt?: number;
  /** Advance of the mark that hangs past the band (LayoutLine.hangingMarkPx). */
  readonly hangingMarkPt?: number;
  readonly gapPlan?: LineGapModel;
  readonly range: import('./types.js').TextRange;
  readonly topPt: number;
  readonly baselinePt: number;
  readonly advancePt: number;
  readonly xOffsetPt: number;
  readonly availableWidthPt: number;
  /** Margin extension a tab cell added to this line's band (§17.3.1.37). */
  readonly marginExtensionPt?: number;
  readonly endsWithBreak: boolean;
  readonly segments: readonly MeasuredLinePlanSegment[];
}

export interface PlanLineInput {
  readonly paragraphXPt: number;
  readonly availableWidthPt: number;
  readonly alignment?: string;
  readonly baseRtl: boolean;
  /** The line of an unwrapped text box (ParagraphPlacement.noWrap), whose band
   * does not hold its lines: WORD_WIDE_LINE_STARTS_AT_EDGE is not for it. */
  readonly unwrapped?: boolean;
  readonly isFirstLine: boolean;
  /** Width an end- or centre-aligned list label starts before the label
   * position on this line (LayoutLine.listLabelShiftPx). */
  readonly listLabelShiftPt?: number;
  /** WORD_TOP_LINE_PUNCTUATION_COMPRESSION (LayoutLine.lineStartCompressionPx). */
  readonly lineStartCompressionPt?: number;
  readonly isLastLine: boolean;
  readonly stretchLastLine: boolean;
  /** Exact lines paint run shading through the authored line box. */
  readonly exactLineSpacing?: boolean;
  /** §17.15.3.8 ulTrailSpace: hanging line-end spaces keep their underline. */
  readonly ulTrailSpace?: boolean;
  /** §17.3.1.45 wordWrap off: line-end spaces do not hang. */
  readonly wordWrap?: false;
  /** §17.15.3.5 doNotExpandShiftReturn: a line ended by a manual line break
   * stays unjustified. */
  readonly doNotExpandShiftReturn?: boolean;
  /** compatibilityMode is not 15 (WORD_LINE_END_JUSTIFICATION). */
  readonly lineEndJustificationBeforeMode15?: boolean;
  /** DocxCompatProfile.justifiesWordSpacesOnly. */
  readonly justifiesWordSpacesOnly?: boolean;
  /** DocxCompatProfile.eastAsianDefaultFont. */
  readonly eastAsianDefaultFont?: boolean;
  /** Compatibility shape-text fallback preserves its prior ordering when
   * authoritative WordprocessingML direction provenance is unavailable. */
  readonly runDirectionUnauthored?: boolean;
  /** A thaiDistribute paragraph below mode 15 with no character grid
   *  (WORD_THAI_DISTRIBUTE_PROPORTIONAL_SPREAD). */
  readonly thaiProportionalSpread?: boolean;
  /** The paragraph piece ends at a page or column break (its last line). */
  readonly endsAtHardBreak?: boolean;
  /** The line's paint frame turns its logical top to the physical right in
   * an upright vertical section: underlines go to that over side
   * (`word-vertical-underline-over-side`). */
  readonly underlineOverSide?: true;
  readonly firstLineIndentPt?: number;
  readonly numbering?: Readonly<{
    /** Resolved logical-start offset of the first-line body after the marker;
     * negative when the body starts inside the hanging region. */
    bodyOffsetPt: number;
  }>;
  /** Decimal stop relative to paragraphXPt for Word's numeric no-tab alignment. */
  readonly decimalAutoTabPt?: number;
  /** Effective m:jc for a one-display-math line. Absolute, never bidi-flipped. */
  readonly displayMathJustification?: string;
  /** WORD_EQUATION_LINE_GROUP: the width of the widest `centerGroup` line. */
  readonly displayMathGroupWidthPt?: number;
  readonly line: MeasuredLinePlanInput;
}
