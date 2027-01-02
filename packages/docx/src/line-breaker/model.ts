import type { BreakClear, LineSpacing, TabStop, DocxRunBorder, DocxRunEffects, DocxTextRun, EmphasisMark } from '../types';
import type { CanvasFontRoute, HyperlinkTarget, KinsokuRules, NumberFormat, Duotone, ResolvedFontMetric } from '@silurus/ooxml-core';
import {
  type ClearBreakQuery, type ClearBreakAction, type FloatRect, type LineSweepHints, type LineWindowAdmission,
} from '../float-layout.js';
import type { LayoutServices } from '../layout/types.js';
import type { DocxCompatProfile } from '../layout/compat-profile.js';
import type { WordPunctuationOnDemand } from '../layout/line-compatibility.js';
import type { VerticalGlyphMeasurementService } from '../layout/measurement-capabilities.js';
import type { GlyphInkBounds, TextLayoutService, TextShapeRequest, FontScriptSlot } from '../layout/text.js';
import type { MathLayoutResource } from '../layout/resources.js';

/** Display format and first number of automatic note references for each
 * note kind (ECMA-376 §17.11.17/.18 numFmt, §17.11.20 numStart). */
export interface NoteNumbering {
  readonly footnote: Readonly<{ format: string; start: number }>;
  readonly endnote: Readonly<{ format: string; start: number }>;
  /** Per-note format (`kind:id`) of a note whose section numbers its notes
   * differently (§17.11.5/.11); the note number is then its display value. */
  readonly formats?: ReadonlyMap<string, string>;
}

/** The source an overlong text segment is read from (overlong-window.ts):
 * the piece whose text ends at `end` in `source.text` holds the rest. */
export interface OverlongWindow {
  readonly source: LayoutTextSeg;
  /** `source.src`, which locates every piece cut from it. */
  readonly sourceSegIndex: number;
  readonly sourceCharOffset: number;
  readonly end: number;
  /** The end no window starting at {@link minStart} falls short of, after a
   * split found its minimal unit reaching a window's end there
   * (overlong-window.ts). */
  readonly minEnd?: number;
  readonly minStart?: number;
}

export interface LineBoundary {
  segIndex: number;
  charOffset: number;
  /** Authoritative single-run UTF-16 anchor, independent of segment topology. */
  sourceTextStart?: number;
  /** Source END after consuming a terminal §17.3.3.1 break, before laying
   * out the empty line it opened. Bare END means that line is complete. */
  trailingEmptyLine?: true;
}


export interface LayoutSegSource {
  src?: LineBoundary;
  /** Complete unchanged single-source partition; minted before line splitting. */
  sourceCursorStart?: number;
  /** Parser-boundary run occurrence retained independently of mutable source
   * objects. Unlike `src.segIndex` (the flattened segment stream), this remains
   * the original paragraph run index through line splitting. */
  sourceRunIndex?: number;
  /** Original ownership is independent of the canonical text sequence. */
  sourceTextSequence?: readonly import('./text-sequence.js').TextSequenceSource[];
  sourceTextOffset?: number;
  /** The segment belongs to a list label that a producer other than DOCX
   * emits as the paragraph's leading runs (with its separator tab or space),
   * and the label's alignment at its start position. Label lines keep the
   * first-line indent, a label tab breaks before a stop at the line end and
   * has no width at a line start, a label-only line fits the next unit as an
   * empty line would, label segments take no justification, and an end or
   * centre label starts its width (or half of it) before that position. */
  listLabel?: 'start' | 'end' | 'center';
}


/** One w:rt run of a ruby guide: its text and the faces it selects. */
export interface RubyGuideRunFace {
  readonly text: string;
  readonly fonts: Readonly<{
    ascii?: string | null;
    highAnsi?: string | null;
    eastAsia?: string | null;
    complexScript?: string | null;
  }>;
  readonly bold: boolean;
  readonly italic: boolean;
  /** §17.3.2.2 bCs / §17.3.2.17 iCs: the weight and slant of the run's
   * complex-script text. */
  readonly boldCs: boolean;
  readonly italicCs: boolean;
  /** §17.3.2.30 rtl: the run's text runs right to left. */
  readonly rtl: boolean;
  /** The run's own script controls, which select among its slots: complex
   * script (§17.3.2.30 rtl or §17.3.2.7 cs) and §17.3.2.26 rFonts@hint. */
  readonly complexScript: boolean;
  readonly fontHint?: 'default' | 'eastAsia' | 'cs';
}

/** One placed unit of a ruby guide (WORD_RUBY_ALIGN_PLACEMENT): a grapheme,
 * a contextual span that paints whole (a joining or pair-kerned script), or a
 * planned vertical cell (WORD_VERTICAL_RUBY_UPRIGHT_GUIDE). */
export interface RubyGuideUnit {
  readonly text: string;
  /** UTF-16 range in the guide text. */
  readonly start: number;
  readonly end: number;
  /** Paint origin along the run from the cell start, with the alignment
   * spacing applied (an upright vertical cell's origin is its centre). */
  readonly originPx: number;
  /** The unit's pen along the guide before any alignment spacing. */
  readonly penPx: number;
  /** The unit's own advance along the run. */
  readonly advancePx: number;
  readonly fontRoute: CanvasFontRoute;
  readonly fontWeight: number;
  readonly fontStyle: 'normal' | 'italic';
  readonly kerning?: 'normal' | 'none';
  readonly orientation?: 'upright' | 'rotate' | 'sideways';
  readonly verticalFeature?: true;
  readonly drawOffsetPx?: Readonly<{ xPt: number; yPt: number }>;
  /** The selected face's box at the guide size (a horizontally shaped unit):
   * an upright frame turns the unit about it. */
  readonly faceBoxPx?: Readonly<{ ascentPx: number; descentPx: number }>;
}

/** The single geometry of a ruby run's cell, at the layout scale it was
 * computed for (WORD_RUBY_ALIGN_PLACEMENT, WORD_RUBY_LINE_ASCENT,
 * WORD_VERTICAL_RUBY_UPRIGHT_GUIDE). */
export interface RubyCellGeometry {
  readonly scale: number;
  /** The whole base's laid-out advance (all pieces). */
  readonly basePx: number;
  /** The guide's advance in its own orientation. */
  readonly guidePx: number;
  /** The cell: the base widened to a longer guide under an authored
   * alignment. */
  readonly advancePx: number;
  /** The base's offset inside the cell. */
  readonly baseOffsetPx: number;
  /** Guide units in paint order; empty without a shaping service. */
  readonly units: readonly RubyGuideUnit[];
  /** The guide baseline (vertical: its axis) above the base baseline. */
  readonly raisePx: number;
  /** The guide's extent past its baseline toward the line head. */
  readonly headPx: number;
  /** The guide units are planned as a vertical run. */
  readonly vertical: boolean;
  /** A rightVertical guide in a horizontal line (WORD_RUBY_ALIGN_PLACEMENT):
   * a vertical column right of the base. `axisPx` is the column's centre
   * from the cell start; the units' `originPx` run down the column from its
   * top, which is centred across the line on the base's font box. */
  readonly column?: Readonly<{ axisPx: number; lengthPx: number }>;
}

/** Consecutive segments placed on one line as one unit. */
export interface PlacedUnit {
  readonly members: readonly LayoutTextSeg[];
}

/** A ruby-annotated source run: every emitted piece shares this object. */
export interface RubyGroup {
  readonly ruby: NonNullable<LayoutTextSeg['ruby']>;
  readonly pieces: readonly LayoutTextSeg[];
  /** The paragraph's base direction is right to left (§17.3.1.6): the
   * embedding the cell's runs, and its guide's, are reordered in. */
  readonly baseRtl?: boolean;
  /** A rightVertical guide in a horizontal line flow: set as a column right
   * of a narrowed base (WORD_RUBY_ALIGN_PLACEMENT). */
  readonly rightVerticalColumn?: true;
  /** The single line of a face the guide selects for `text`, from the same
   * admitted face data as a base run's (`resolvedDesignAscentRatio` and
   * `resolvedDesignDescentRatio`, a Far East face's 1.3 included, with
   * `resolvedFarEastLineClass`); undefined when no data is admitted. */
  readonly guideFaceLine?: (
    font: import('../layout/font-service.js').FontResolution,
    text: string,
  ) => Readonly<{ boxPerEm?: number; farEast: boolean }> | undefined;
  cell?: RubyCellGeometry;
}

/** §17.6.5 snapToChars cells allocated to one East Asian cluster. */
export interface SnapGridClusterCells {
  readonly start: number;
  readonly end: number;
  readonly cells: number;
}

/** The cell of a tate-chu-yoko run set as a line across the column, in ems of
 * the run's font: its height, and how far the baseline of its text stands
 * below the cell's middle. */
export interface TateChuYokoLineCell {
  readonly heightEm: number;
  readonly baselineBelowMiddleEm: number;
}

export interface LayoutTextSeg extends LayoutSegSource {
  text: string;
  /** An authored zero-advance discretionary boundary. The retained glyph
   * has this source marker's own shaping/paint route; only a selected break
   * materializes it. The empty marker itself never paints or sizes a line. */
  optionalHyphen?: Readonly<LayoutTextSeg>;
  /** Styled authored opportunities inside uninterrupted, contextually shaped
   * text. Offsets are UTF-16 boundaries; the marker's source run owns the glyph. */
  // Acquisition, compatible merging and slicing preserve nondecreasing
  // source offsets (equal offsets retain consecutive owners). Endpoint
  // ownership is therefore decided by the final offset in constant time.
  optionalHyphenBreaks?: readonly Readonly<{ offset: number; glyph: Readonly<LayoutTextSeg> }>[];
  /** This joined word contains an authored discretionary marker. */
  optionalHyphenWord?: true;
  /** A selected authored marker owns visible '-' ink but no logical text.
   * This typed identity survives placement for source-based copy/find. */
  optionalHyphenGlyph?: true;
  semanticSlotSpans?: import('../layout/text.js').TextShapeSpan['semanticSlotSpans'];
  /** Shared immutable slot source plus this slice's window. Emergency suffixes
   * must not copy all remaining slots on every break. Retained placements
   * materialize only their overlapping slots, rebased to their own text. */
  semanticSlotRange?: Readonly<{ start: number; end: number }>;
  /** Authored family and selected source survive local FontFace aliases.
   * Compatibility metadata may distinguish an installed authored face from a
   * substitute without inspecting the CSS alias or changing its paint route. */
  authoredFontFamily?: string | null;
  fontSource?: import('../layout/font-service.js').FontResolutionSource;
  /** The resolution behind {@link fontRoute}, read where a rule needs the
   * parsed data of the resource that paints. */
  fontResolution?: import('../layout/font-service.js').FontResolution;
  /** §17.3.2.26 script slot selected by the authoritative shaping service. */
  script?: FontScriptSlot;
  /** The font of this text's own slot (`script`) is a symbol font: `text`
   * stands for its glyphs, also where it was mapped to Unicode letters. An
   * East Asian letter in such a slot is still that letter. */
  symbolFontText?: true;
  /** Internal §17.6.5 snapToChars allocation retained from measure to paint. */
  snapGridClass?: 'eastAsia' | 'latin' | 'complexScript';
  snapGridNaturalWidthPx?: number;
  snapGridLeadingPadPx?: number;
  snapGridTrailingPadPx?: number;
  snapGridCellPitchPx?: number;
  /** The whole cells the fitter allocated to each East Asian cluster
   * (offsets into `text`), for paint and hit testing. */
  snapGridClusterCells?: readonly SnapGridClusterCells[];
  /** Registered Word projection of ECMA-376 §17.15.3.3 onto a `linesAndChars`
   * grid: the share of `charSpace` the segment is set in, before the clusters
   * of its other class are adjusted. Present only when width balancing is
   * enabled. */
  widthBalanceGridDeltaFactor?: 0.5 | 1;
  /** Registered compatibility projection for a two-or-more authored U+0020 sequence.
   * The flag preserves sequence membership through source/split boundaries;
   * the adjustment replaces each selected route's natural space with half of
   * its East-Asian ideographic cell. */
  widthBalanceSpaceSequence?: true;
  widthBalanceSpaceAdjustmentPt?: number;
  /** A segment crossing language ranges ({@link languageRanges}) whose
   * spaces differ in natural advance: the adjustment of each run of spaces
   * of one range (ascending `end`, UTF-16 offsets of the request's run
   * context, substituteContext, so every slice reads it unchanged), each
   * replacing that range's own natural space with the owner's half cell.
   * {@link widthBalanceSpaceAdjustmentPt} is the first space's. Absent
   * otherwise (always, without languages). */
  widthBalanceSpaceAdjustmentParts?: readonly Readonly<{ end: number; adjustmentPt: number }>[];
  /** The source run's explicit U+0020 advance (pt, unchanged by horizontal
   * scaling), projected onto the same per-space adjustment. */
  spaceAdvancePt?: number;
  /** Zero-advance anchor-character placeholder: contributes run metrics to the
   * line box but paints no glyph. */
  metricOnly?: true;
  /** The anchor of a floating object: its metrics count only in a line that
   * holds nothing but such anchors (WORD_ANCHOR_LINE_HEIGHT). */
  floatingAnchor?: true;
  /** Reserved-separator participant only (rule control or
   * content mark): the bounded selected-face probe whose vertical metrics the
   * metric-only segment keeps. Never display text, glyph ownership, source
   * range length or inline width; other metric-only segments omit it. */
  metricProbeText?: string;
  /** The run participates in Far East line-grid metrics despite containing no
   * East Asian code point. This covers an East-Asian anchor host and the
   * w:useFELayout + rFonts@hint=eastAsia compatibility path. */
  metricEastAsian?: true;
  /** With {@link metricEastAsian}: the text is neither East Asian nor set in a
   * Far East face, so its grid cells are counted from this face's own single
   * line (WORD_USE_FE_LAYOUT_INHERITED_GRID_MINIMUM). */
  ownFaceGridCells?: true;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  /** ECMA-376 §17.3.2.40 `<w:u w:val>` — raw ST_Underline (§17.18.99) style;
   *  retained typography resolves its decoration geometry. Absent ⇒ plain
   *  single rule. */
  underlineStyle?: string;
  /** ECMA-376 §17.3.2.40 `<w:u w:color>` — underline-only colour (hex 6 or
   *  `auto`). Absent ⇒ the underline follows the glyph colour. */
  underlineColor?: string;
  strikethrough: boolean;
  fontSize: number;  // pt
  color: string | null;
  fontFamily: string | null;
  /** The selected span's route, the identity every later consumer compares,
   * caches and paints by; it carries the span's admitted §17.3.2.20 language
   * (CanvasFontRoute.lang). */
  fontRoute?: CanvasFontRoute;
  /** Selected-route line ratio. It may come from parsed font bytes or a bounded
   * Canvas measurement; the latter does not reveal OpenType table identity. */
  /** The face's line data carries its code-page class, so the design single
   * line of Latin text in it takes whole line-grid cells (#1674). */
  resolvedLatinGridCellAllocation?: boolean;
  /** The admitted resource or reference profile sets an OS/2 Far East
   * code-page bit (Word's 1.3 x usWin single-line class). */
  resolvedFarEastLineClass?: true;
  /** The run is set in a quarter-turned frame (LineLayoutEnvironment.verticalFrameLines). */
  verticalFrameRun?: 'rotated' | 'upright';
  resolvedLineHeightRatio?: number;
  /** A selected route supplied this ratio from measured or parsed geometry. */
  resolvedResourceVerticalMetric?: true;
  resolvedDesignAscentRatio?: number;
  resolvedDesignDescentRatio?: number;
  resolvedEastAsianLineHeightRatio?: number;
  /** Least advance of this segment's U+0020 on a Latin line, per unit of
   * font size (wordLatinSpaceFloorRatio); never a natural advance. Set where
   * the line fit or the justification of the paragraph reads it. */
  latinSpaceFloorRatio?: number;
  /** Set only when the document requests the registered compression mode. */
  latinSpaceCompressionEligible?: true;
  /** Retained paint advance is shorter than the natural space by this amount. */
  latinSpaceCompressionPx?: number;
  latinNaturalTrailingSpacePx?: number;
  /** Selected-face OS/2 xAvgCharWidth / unitsPerEm, set only where
   * WORD_COMPRESSED_SPACE_LINE_FIT may shrink this segment's U+0020 on a mixed
   * East Asian / Latin line. Independent of the Latin-only projection. */
  mixedSpaceAverageWidthRatio?: number;
  /** Natural advance and count of this segment's shrinkable trailing U+0020
   * under WORD_COMPRESSED_SPACE_LINE_FIT. */
  mixedNaturalTrailingSpacePx?: number;
  mixedNaturalTrailingSpaceCount?: number;
  vertAlign: 'super' | 'sub' | null;
  measuredWidth: number;  // px (set during layout)
  /** A2 text authority captured during segmentation; production text width and
   * metrics are resolved through this same service during line layout. */
  textLayoutService?: TextLayoutService;
  textShapeRequest?: TextShapeRequest;
  /** Source-owned native shaping unit. Not a word id or cache key. Author rtl
   * remains independent; only an exact request/source match carries this base. */
  nativeVisiblePrefix?: import('../layout/text.js').NativeVisiblePrefixAuthority;
  nativeLevelUnit?: Readonly<{ sourceText: string; start: number; end: number; baseDirection: 'ltr' | 'rtl' }>;
  /** Run-context substitute decision, including false for excluded spans;
   * intrinsic merging must preserve the context for either decision. */
  substituteScope?: boolean;
  /** Contextually shaped grapheme geometry from the authoritative text service. */
  shapedClusters?: readonly Readonly<{
    range: Readonly<{ start: number; end: number }>;
    offsetPt: number;
    advancePt: number;
    joinedShiftPt?: number;
  }>[];
  /** Same-line native boundary advance, and the blank a mark gives before its
   * ink (WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND); also shifts retained
   * glyph origins. */
  leadingWordBoundaryPx?: number;
  /** WORD_EAST_ASIAN_AUTO_SPACE gap (pt) owed before this segment's first
   * character when its partner across a §17.3.1.2-3 boundary precedes it on
   * the same line. Assigned once from the paragraph's text; kept only by a
   * slice that starts at offset 0. Negative between two adjoining marks that
   * close up (WORD_FIRST_OWNER_CLOSING_PAIR_ADVANCE), 0 between two that are
   * only shaped apart. */
  autoSpaceBeforePt?: number;
  /** The gap (layout px) this placement applies, resolved by the line breaker:
   * 0 at a line start, otherwise the scaled `autoSpaceBeforePt`, possibly
   * compressed by a line-fit rule or widened by justification. Absent means
   * not yet placed; measurement then assumes the same-line value. Included in
   * `measuredWidth`; shifts retained glyph origins like
   * {@link leadingWordBoundaryPx}. */
  autoSpaceLeadingPx?: number;
  /** The gap may shrink under WORD_COMPRESSED_SPACE_LINE_FIT (its document
   * gate holds for this paragraph). */
  autoSpaceCompressible?: true;
  /** Sparse, contextual U+0020 cluster geometry used only during gap fitting. */
  shapedSpaceClusters?: LayoutTextSeg['shapedClusters'];
  /** Tight selected-face ink retained by the authoritative shape call that
   * also produced `shapedClusters`. */
  selectedFaceInkBounds?: GlyphInkBounds;
  /** Selected-face font box retained by that same authoritative shape call.
   * Decorations and highlighting consume this instead of shaping the placed
   * run a second time. */
  selectedFaceFontBox?: Readonly<{ ascentPt: number; descentPt: number }>;
  /** False when this segment starts inside the preceding grapheme cluster. */
  breakBefore?: boolean;
  smallCaps?: boolean;
  /** This segment is GLUED to the preceding one (no inter-segment break): they
   *  are case-pieces of the same word emitted at different sizes for small caps
   *  (§17.3.2.33) — e.g. "I"(full)+"NTRODUCTION"(reduced). The line breaker must
   *  not start a new line before a glued segment; it retracts the whole glued
   *  group instead, so a small-caps word never splits across lines. */
  joinPrev?: boolean;
  /** Non-negotiable CT_R/noBreakHyphen seam. Unlike kinsoku/UAX glue, this
   * remains atomic even when either side otherwise exposes CJK/SEA breaks. */
  hardJoinPrev?: true;
  /** A note reference mark (§17.11.14 footnoteReference, §17.11.7
   * endnoteReference): one reference mark, however many characters its
   * number takes, so the line breaker never splits it. */
  noteMark?: true;
  doubleStrikethrough?: boolean;
  /** Run effects (§17.3.2.13/.18/.23/.31) of the source run. */
  effects?: DocxRunEffects;
  highlight?: string | null;
  /** ECMA-376 §17.3.2.12 `<w:em w:val>` — emphasis (boten / 圏点) mark stamped on
   *  every non-space character of this segment (§17.18.24 ST_Em). The renderer
   *  paints it per glyph after the text; it does not affect layout metrics. */
  emphasisMark?: EmphasisMark;
  /** ECMA-376 §17.3.2.32 `<w:shd w:fill>` — run shading fill (hex 6). Painted as
   *  a solid rect behind the glyphs; also the effective background that an
   *  automatic text color resolves against. */
  background?: string | null;
  /** ECMA-376 §17.18.78 foreground tile; background retains the fill color. */
  /** ECMA-376 §17.3.2.6 — run carries `<w:color w:val="auto"/>`. The glyph
   *  color is resolved from {@link LayoutTextSeg.background} for contrast
   *  (implementation-defined black/white pick; no normative algorithm). */
  colorAuto?: boolean;
  /** ECMA-376 §17.3.2.4 `<w:bdr>` — a run-level border (box) around the text. */
  border?: DocxRunBorder | null;
  /** Ruby annotation rendered in a small font directly above this segment. */
  ruby?: {
    text: string;
    fontSizePt: number;
    hpsRaisePt?: number;
    /** Valid authored §17.3.3.1 w:rubyAlign (ST_RubyAlign). */
    align?: string;
    /** The size of the run that holds a rightVertical w:ruby. */
    runFontSizePt?: number;
    /** The w:rt runs (§17.3.3.24) in order, whose texts make up `text`,
     * each with its own faces. */
    guideRuns?: readonly RubyGuideRunFace[];
    /** The guide's §17.3.2.20 Canvas languages (WORD_RUBY_GUIDE_LANGUAGE);
     * absent where it names none. */
    guideLanguages?: import('../layout/text.js').RubyGuideLanguages;
  };
  /** The ruby run this segment is a piece of, shared by every piece (the
   * first also carries `ruby`). Its cell geometry is computed once and read
   * by measurement, wrapping, grids, fitText and paint. */
  rubyGroup?: RubyGroup;
  /** This piece's index in {@link rubyGroup}'s pieces. */
  rubyPieceIndex?: number;
  /** The unit this segment is placed with whole (ruby-cell.ts placedUnitOf):
   * its ruby cell together with every fitText region (§17.3.2.14) that
   * shares a segment with it. Formed per pass by prepareBreakQueue. */
  placedUnit?: PlacedUnit;
  /** This segment's index in {@link placedUnit}'s members. */
  placedUnitIndex?: number;
  /** Track-changes revision attached to this run (insertion / deletion /
   *  moveFrom / moveTo). */
  revision?: { kind: 'insertion' | 'deletion' | string; author?: string };
  /** What the markup view shows of {@link revision}: set only when the layout
   *  variant has `showTrackedChanges`, and read only by retained paint
   *  (`word-track-change-decoration`). */
  trackChangesMarkup?: import('../layout/track-changes.js').TrackChangeMarkup;
  /** ECMA-376 §17.3.2.30 `<w:rtl>` — run carries right-to-left characteristics.
   *  When true the segment's text is treated as a strong-RTL embedding in the
   *  per-line bidi pass (so leading digits / neutrals resolve RTL). */
  rtl?: boolean;
  /** WORD_RTL_DIGITS: a number of a w:rtl run whose European digits are Arabic
   *  numbers (AN) in the per-line bidi pass, or the slash between two numbers
   *  that parts them, so that "1/2/2020" runs from right to left. */
  digitsAsAN?: boolean;
  /** The isolate of text that does not take the one of its `rtl`: the result
   *  of a PAGE or NUMPAGES field its own, a w:sym character that of the text
   *  without w:rtl (WORD_RUN_DIRECTION_ISOLATE). */
  runIsolate?: 'own' | 'ltr';
  /** LIBREOFFICE_PARAGRAPH_BIDI: where this text stands in the resolved levels
   *  of its paragraph (SegmentLineBidiOptions.paragraphLevels). */
  bidiSpan?: import('@silurus/ooxml-core/internal/bidi-line').ParagraphLevelSpan;
  /** ECMA-376 §17.3.2.26 eastAsia axis (`<w:rFonts w:eastAsia>`) DECLARED on the
   *  originating run, retained for a line-box design floor. The floor is read
   *  from the resolved font resource; the authored family name itself carries
   *  no geometry. */
  eaFloorFamily?: string | null;
  /** Exact Canvas route for the explicit East Asian design-line probe. */
  eaFloorRoute?: CanvasFontRoute;
  resolvedEaFloorLineHeightRatio?: number;
  resolvedEaFloorEastAsianLineHeightRatio?: number;
  /** This segment belongs to a DrawingML/WPS text body whose declared
   * eastAsia face contributes a design-line floor independent of glyph slot. */
  textBoxLineFloor?: boolean;
  textBoxVertical?: boolean;
  /** IX1 — the resolved hyperlink target of the originating run (ECMA-376
   *  §17.16.22 external `r:id` URL / §17.16.23 internal `w:anchor` bookmark),
   *  computed once per run in `buildSegments`. The text-layer consumes it for
   *  the clickable region. Absent for a non-link run. */
  hyperlink?: HyperlinkTarget;
  /** Parser-independent UTF-16 ranges occupied by authored
   * `<w:noBreakHyphen/>` glyphs, ascending by start. Neither edge is a legal
   * line boundary. */
  noBreakRanges?: readonly Readonly<{ start: number; end: number }>[];
  /** Legal ordinary-hyphen and registered URL breaks, as segment-local UTF-16 offsets. */
  explicitBreaks?: import('./text-break-window.js').TextBreakWindow;
  /** This source seam follows a legal ordinary-hyphen or URL break. */
  explicitBreakBefore?: true;
  /** WORD_KOREAN_WORD_BREAKS: the text holds characters that isCjkBreakChar
   * lets a line end between, but breaks as a Latin word does. */
  wholeWord?: true;
  /** The §17.3.2.20 language ranges of the text sequence this segment's
   * piece belongs to (text-sequence.ts SequenceLanguages), present only where
   * the piece crosses ranges. A language seam is never a segment boundary:
   * such a segment holds the contiguous text, its shape request carries the
   * ranges (TextShapeRequest.languageRanges) and retains one Canvas language
   * decision per stretch (CanvasLanguagePin.parts), and {@link fontRoute},
   * {@link eastAsiaLanguage} and {@link overflowPunctuationBidiLanguage} are
   * those of its first character. Offsets are in the request's run context
   * (language-parts.ts reads both). A closed line holds each stretch as its
   * own segment (splitLineLanguageParts). */
  languageRanges?: readonly import('./text-sequence.js').SequenceLanguageRange[];
  /** ECMA-376 §17.3.2.34 `<w:snapToGrid>` — false opts this run out of the
   *  section character grid without changing paragraph line-grid policy. */
  snapToCharacterGrid?: boolean;
  /** ECMA-376 §17.3.2.35 `<w:spacing>` — character-spacing pitch in POINTS
   *  (signed), added after every character of the run. Applied as a per-glyph
   *  layout pitch via textSpacingAdvance; paint uses native `ctx.letterSpacing`
   *  to preserve contextual shaping, on top of docGrid / justify. Absent ⇒ 0. */
  charSpacing?: number;
  /** ECMA-376 §17.15.1.18 document-level full-width character compression.
   * Each entry belongs to one shaped grapheme and adjusts the advance after its
   * UTF-16 end offset. Keeping the complete list preserves contextual shaping
   * for consecutive punctuation/kana while retained clusters, wrapping, and
   * paint all consume the same per-cluster geometry. Ascending by `end`
   * (every producer emits or sorts them so), which slicing
   * (slicedPunctuationCompressions) reads by binary search. */
  punctuationCompressions?: readonly Readonly<{
    end: number;
    adjustmentPt: number;
  }>[];
  /** WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH applies to this segment: the
   * run's authored §17.3.2.35 spacing (pt) that a double-width cluster takes
   * a second time, as an entry of {@link punctuationCompressions}
   * (balanced-run-spacing.ts). 0 where the run has none: its automatic East
   * Asian gap still follows the rule. Absent where the rule does not apply
   * (setting off, lines not horizontal, fitText, complex script). */
  balancedRunSpacingPt?: number;
  /** WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH added a second spacing to at
   * least one cluster of this segment (retainBalancedRunSpacing). Paint
   * reads it: a segment without it paints exactly as without the rule. */
  balancedRunSpacingAdjusted?: true;
  /** WORD_BALANCED_LINES_AND_CHARS_GRID_DELTA: the adjustment (pt) of a
   * cluster whose class is not the one the segment is set in, as an entry of
   * {@link punctuationCompressions}. */
  balancedGridAdjustmentPt?: number;
  /** WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: the compression each mark
   * may take (negative, as {@link punctuationCompressions}): exactly what the
   * unconditional path settled for it, deferred until a line is admitted with
   * overflow; the line breaker then moves its share into
   * {@link punctuationCompressions}. Ascending by `end`. */
  punctuationCompressionCapacities?: readonly Readonly<{
    end: number;
    adjustmentPt: number;
    /** WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH: the mark takes the run
     * spacing a second time, this much (its effective spacing is
     * {@link charSpacing} plus this). */
    balancedSpacingPt?: number;
    /** The share of the capacity that lies before the mark's ink; absent for
     * a mark that gives only after it. It counts only where text precedes the
     * mark on the line. */
    leadingShare?: number;
    /** What the mark counts beside one of half a cell; absent for 1. */
    weight?: number;
  }>[];
  /** WORD_LINE_END_PUNCTUATION_OVERHANG admits what the capacities keep, not
   * WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND. */
  punctuationOverhangs?: true;
  /** Effective `w:lang/@w:eastAsia` consumed by the isolated
   *  {@link wordIsOverflowPunctuation} compatibility projection. */
  eastAsiaLanguage?: string;
  /** WORD_TOP_LINE_PUNCTUATION_COMPRESSION may apply to this run: a
   * measured opening mark of a Chinese, Japanese or Korean left-to-right
   * range that starts a line loses the leading half of its cell. */
  topLinePunct?: true;
  /** The originating parent run contains East Asian-script content. When that
   * run has no effective East-Asian language, this provides the bounded union
   * fallback independently of the observed Latin-parent compatibility rule. */
  overflowPunctuationEastAsianRun?: true;
  /** Effective `w:lang/@w:bidi` from the originating parent run. */
  overflowPunctuationBidiLanguage?: string;
  /** ECMA-376 §17.3.2.43 `<w:w>` — horizontal glyph-width scale as a FRACTION
   *  (0.67 = 67%). Measured widths are multiplied by it and the paint pass draws
   *  under `ctx.scale(charScale, 1)`; decorations follow the scaled extent.
   *  Absent ⇒ 1 (100%). */
  charScale?: number;
  /** ECMA-376 §17.3.2.14 `<w:fitText>` — target width in TWIPS and optional
   *  link id (wire strings plus numeric synthetic inputs). All segments emitted
   *  from one tab-delimited source-run fragment retain the same fragment/region
   *  indices so script and small-caps splitting cannot create a new fit region. */
  fitTextVal?: number;
  fitTextId?: number | string;
  fitTextRegionIndex?: number;
  /** Flattened tab-delimited source-fragment index (historical field name). */
  fitTextRunIndex?: number;
  /** Scale-resolved gap shared by the canonical advance and paint paths. */
  fitTextPerGapPx?: number;
  /** Region residual carried after its final glyph; scale-resolved like the gap. */
  fitTextTrailingPadPx?: number;
  /** The authored §17.3.2.43 w:w scale before a compressing fit region
   *  multiplied its glyph scale into `charScale` (own key ⇒ resolved once). */
  fitTextAuthoredCharScale?: number;
  fitTextRegionStart?: boolean;
  fitTextRegionEnd?: boolean;
  /** ECMA-376 §17.3.2.24 `<w:position>` — baseline raise(+)/lower(−) in POINTS,
   *  applied as a y-offset to the glyphs and decorations without changing the
   *  font size. Absent ⇒ 0. */
  position?: number;
  /** `position` as placed: all of it, except that a vertical line whose text
   * shares one position stays on its axis (WORD_VERTICAL_LINE_CENTRED_BOX). */
  lineRelativePosition?: number;
  /** Whether shifted ink contributes to this retained segment's line extent.
   * False only for the fixed-line-count drop-cap compatibility projection. */
  positionExtendsLineBox?: boolean;
  /** ECMA-376 §17.3.2.19 `<w:kern>` — font-kerning threshold in POINTS (smallest
   *  kerned size). Sets `ctx.fontKerning` on measure and paint when the run's
   *  font size ≥ the threshold. Absent at every style level disables kerning
   *  regardless of `enableOpenTypeFeatures`. WORD_KERN_THRESHOLD_AUTHORITY
   *  additionally disables zero in mode 15; unmeasured modes retain the previous
   *  zero size comparison. Canvas `auto` is not the WordprocessingML default. */
  kerning?: number;
  /** ECMA-376 §17.3.2.10 `<w:eastAsianLayout w:vert>` — horizontal-in-vertical
   *  (縦中横). Set by {@link buildSegments} ONLY when the run declares `w:vert`
   *  AND the page is vertical (tbRl); the property is inert in a horizontal page,
   *  so the gate is folded in here at build time and the measure/paint passes just
   *  read this flag. When set, the whole segment occupies ONE cell along the
   *  vertical column (advance = 1em, NOT the per-glyph sideways width), with its
   *  characters drawn horizontally side by side across the column (§17.3.2.10,
   *  PDF comparison). Absent ⇒ normal per-glyph vertical advance. */
  tateChuYoko?: boolean;
  /** ECMA-376 §17.3.2.10 `<w:eastAsianLayout w:vertCompress>` — set alongside
   *  {@link tateChuYoko} when the run also declares `w:vertCompress`. Compresses
   *  the horizontally-laid-out run so it fits the line height. Only meaningful
   *  when {@link tateChuYoko} is set. */
  tateChuYokoCompress?: boolean;
  /** WORD_TATE_CHU_YOKO_LINE_CELL: the cell of a {@link tateChuYoko} run
   *  without East Asian characters along the column. Absent: one em. */
  tateChuYokoLineCell?: TateChuYokoLineCell;
  /** issue #1014 — set by {@link buildSegments} when this segment is drawn by the
   *  per-glyph upright-vertical (tbRl) path (`environment.verticalCJK`, and NOT a
   *  縦中横 cell). It gates the vo=Tr rotate-fallback INK-extent advance correction
   *  (`verticalRunInkExtraPx`) in the measure passes so the layout advance matches
   *  the ink-sized cell `drawVerticalRun` paints — measure == draw. Inert (0
   *  correction) for every font that does not under-report a rotate mark's advance,
   *  which is all of them except a Chrome substitute; absent on horizontal pages. */
  verticalRun?: boolean;
  /** Issue #797 — dictionary word-break offsets (seg-local UTF-16 indices, from
   *  core `seaWordBreakOffsets`) for a Thai/Lao/Khmer segment, which has no
   *  inter-word spaces. Populated by {@link layoutLines} for SEA text; the wrap
   *  path breaks such a segment only at one of these boundaries (never mid-word)
   *  and re-queues the tail with the offsets rebased. Absent ⇒ not SEA text, or
   *  Intl.Segmenter unavailable (falls back to grapheme-safe emergency split). */
  /** A window of an overlong segment (overlong-window.ts). */
  overlongWindow?: OverlongWindow;
  /** The ink bound (overlong-window.ts) the text, and so any piece cut from
   * it, was found to hold no more than: it is not searched for a window again
   * while the bound is no smaller. */
  withinWindowInk?: number;
  seaBreaks?: readonly number[];
}


/**
 * Horizontal tab. Width is resolved during layout against paragraph tab stops
 * (or the default 36pt interval if no explicit stop is configured).
 */
export interface LayoutTabSeg extends LayoutSegSource {
  isTab: true;
  fontSize: number;  // pt — for line-height purposes
  /** pt — w:position of the tab's run, which moves its box. */
  position?: number;
  /** `position` as placed on a horizontal line; moves leader and underline. */
  lineRelativePosition?: number;
  /** LIBREOFFICE_FONT_LINE_BOX: the tab takes its own face's sides below
   * instead of the synthetic em box. */
  textOwnedLineBox?: true;
  /** With it, the tab's own face's sides (em ratios). */
  lineBoxAscentRatio?: number;
  lineBoxDescentRatio?: number;
  /** A character of the tab's run as laid out in text, never placed: a line
   * holding only tabs takes its line box. */
  runCharacter?: () => LayoutTextSeg;
  measuredWidth: number;
  /** Queue-resolved reading-frame gap. The bidi post-pass must preserve the
   * same gap that ordinary text fitting consumed, including a collapsed
   * unreachable stop on an empty line. */
  readingGap?: number;
  /** tab leader to fill the gap (e.g. TOC dot leaders); set during layout. */
  leader?: TabStop['leader'];
  /** Alignment selected from the effective stop during layout. */
  resolvedAlignment?: TabStop['alignment'];
  /** Set when this aligned tab's cell was admitted past the paragraph's
   *  trailing indent into the line's exclusion-free margin extension. */
  marginAllocation?: boolean;
  /** WORD_ALIGNED_TAB_CELL_FIT_BACK: an end/center/decimal tab whose cell did
   *  not fit at its stop-aligned position was fitted with no gap; this is the
   *  stop-aligned gap it may still take from the slack of an unjustified line
   *  (retained paint resolves it once the line's justification is known). */
  alignedGapLimit?: number;
  /** WORD_ALIGNED_TAB_CELL_FIT_BACK in a bidi line: set at placement when the
   *  cell ends the paragraph or the line (not at a later tab), so the bidi walk
   *  defers a fitted-back end/center/decimal gap to retained paint as
   *  {@link alignedGapLimit}, as left-to-right placement does. */
  alignedFitBack?: boolean;
  /** Width of the complete cell after an {@link alignedFitBack} tab, to the
   *  paragraph end or line break (the bidi walk sees only the line's part). */
  alignedCellWidth?: number;
  /** Logical advance from that complete cell's start to its decimal point
   *  (the decimal stop's alignment point), when it has one. */
  alignedCellDecimal?: number;
  /** Physical left-to-decimal offset of the complete queued cell. */
  alignedCellPhysicalDecimal?: number;
  /** WORD_TAB_DISPLACED_READING_FRAME applies (compatibility mode absent or
   *  below 15): custom stops move with a float-displaced leading line edge and
   *  an out-of-window cell overflows instead of breaking the line. */
  displacedFloatTabFrame?: boolean;
  /** A tab of a source laid out as LibreOffice does (`libreOfficeLineBoxes`):
   * Word's rules for the end of the line do not apply
   * (WORD_TAB_STOP_PAST_LINE_END, WORD_ALIGNED_TAB_CELL_TRAILING_SPACES). */
  libreOffice?: true;
  /** Set at placement when WORD_TAB_DISPLACED_READING_FRAME let this tab's
   *  complete cell overflow the float window; the bidi walk keeps it there. */
  windowOverflow?: boolean;
  /** Bold/italic of the run carrying the tab (ECMA-376 §17.3.1.37 — the leader
   *  characters take the formatting of the tab's run, e.g. a bold TOC1 entry's
   *  dot leader is bold). Threaded so {@link drawTabLeader} can match the font. */
  bold?: boolean;
  italic?: boolean;
  /** ECMA-376 §17.3.3.23 `<w:ptab>` — when set, this is an ABSOLUTE-position tab.
   *  It ignores the paragraph's custom tab stops and the default-tab interval and
   *  advances to a position derived from `alignment` (§17.18.71) + `relativeTo`
   *  (§17.18.73). Absent ⇒ an ordinary `<w:tab>` resolved against tab stops. */
  ptab?: {
    alignment: 'left' | 'center' | 'right';
    relativeTo: 'margin' | 'indent';
  };
}


export interface LayoutImageSeg extends LayoutSegSource {
  /** Zip path of the blip — also the `'imagePath' in seg` discriminant that
   *  distinguishes an image segment from text/math/tab segments. */
  imagePath: string;
  /** MIME type of the blip at {@link LayoutImageSeg.imagePath}. */
  mimeType: string;
  widthPt: number;
  heightPt: number;
  /** WORD_INLINE_PICTURE_LINE_FIT: the width that has to fit the line, where
   * it is not `widthPt`. */
  lineFitWidthPt?: number;
  /** Participates in WORD_INLINE_PICTURE_AUTO_LEADING: an inline picture or
   * drawing shape (WPS/VML text box); chart boxes do not opt in. */
  inlinePicture?: true;
  /** ECMA-376 §17.3.2.24 raise (+) / lower (-) in pt of the hosting run: the
   * object box moves off the baseline like the run's text. */
  positionPt?: number;
  /** Paragraph mark's selected-face natural single line, measured once per paragraph. */
  paragraphMarkSinglePx?: number;
  /** Resolved outer-run minimum for baseline-aligned DrawingML: extra space
   * joins ascent, while only real text supplies descent. */
  objectRunBaselineMinimumPx?: number;
  /** Static VML textbox minimum changes physical advance, never visible
   * ascent/descent or baseline (its measured box-only class stays top-aligned). */
  objectRunAdvanceMinimumPx?: number;
  /** Inset [left, top, right, bottom] (pt) of the painted object inside
   *  widthPt/heightPt: the ECMA-376 §20.4.2.6 inline effect extent, plus the
   *  centring of a drawing laid out in its quarter-turned base box
   *  (WORD_INLINE_DRAWING_TURNED_FOOTPRINT). */
  effectExtent?: readonly [number, number, number, number];
  /** Authored object size (pt) when {@link effectExtent} is present; the
   *  object paints at this size even if a negative extent clamps the box. */
  objectSizePt?: readonly [number, number];
  /** A picture-bullet marker's height on the paragraph's first line: its
   * metrics join the line like an inline picture's, but it takes no width,
   * break opportunity or segment slot (the marker is painted separately). */
  markerMetric?: true;
  /** WORD_INLINE_ROTATED_PICTURE_LINE_CLIP applies: a turned DrawingML inline
   * picture paints clipped to its line box's vertical extent. */
  clipToLine?: true;
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  /** true = wp:anchor: skip inline flow, draw at absolute page coords */
  anchor: boolean;
  anchorXPt: number;
  anchorYPt: number;
  anchorXFromMargin: boolean;
  anchorYFromPara: boolean;
  /** When set, pixels matching this hex color are replaced with alpha=0 before drawing. */
  colorReplaceFrom?: string;
  /** ECMA-376 §20.1.8.23 `<a:duotone>` recolour (two endpoint colours). Part of
   *  the image cache key so the recoloured raster is looked up (draws through
   *  the same `imageKey(imagePath, colorReplaceFrom, duotone)` the prefetch used). */
  duotone?: Duotone;
  /** ECMA-376 §20.1.8.6 `<a:alphaModFix@amt>` opacity as 0..1. When < 1 the
   *  inline draw multiplies `globalAlpha` by it. `undefined` ⇒ fully opaque. */
  alpha?: number;
  /** ECMA-376 §20.1.8.55 `<a:srcRect>` source-rectangle crop (signed fractions of
   *  the decoded bitmap). When present the draw paths use the 9-arg
   *  `drawImage` to blit only `[l, t, 1−r, 1−b]` of the bitmap into the display
   *  box. `undefined` ⇒ draw the full bitmap. */
  srcRect?: { l: number; t: number; r: number; b: number };
  /** ECMA-376 §21.2 — when set, this "image" box is actually a DrawingML chart.
   *  The box is sized like a picture (via {@link LayoutImageSeg.widthPt}/
   *  {@link LayoutImageSeg.heightPt}) and painted with the shared `renderChart`
   *  instead of blitting a bitmap: an inline chart seg flows with the text and
   *  is drawn at its flow position; an anchored chart seg (`anchor: true`,
   *  §20.4.2.3) is zero-width in the flow and retained at its absolute page
   *  box by anchor acquisition. `imagePath`/`mimeType` are
   *  empty sentinels for a chart seg — no blip is fetched (the bitmap-prefetch
   *  walk keys off `run.type === 'image'` and never sees a chart run). */
  chart?: true;
  chartResourceKey?: string;
  /** ECMA-376 §17.3.2.24 position (pt) of an inline chart's hosting run. It
   * places the chart only in an exact line (WORD_INLINE_OBJECT_EXACT_LINE);
   * the chart's other line metrics stay unpositioned. */
  chartPositionPt?: number;
  /** ECMA-376 §20.4.2.8 — this image-shaped line segment reserves the inline
   * WPS shape's extent; paint is owned by the paragraph's retained drawing. */
  inlineShape?: true;
  /** Paint offset of an inline shape from its pen position (a VML
   * position:relative left/top); the line advance is unchanged. */
  inlineOffsetXPt?: number;
  inlineOffsetYPt?: number;
  /** Parser-private retained placeholder for a recognized payload whose
   * package part is unavailable. It participates in line/anchor geometry but
   * never enters the paint resource registry. */
  unavailableResourceKind?: 'image' | 'chart';
  measuredWidth: number;
}


/** An inline OMML equation. Measured + drawn via the core math engine. */
export interface LayoutMathSeg extends LayoutSegSource {
  math: true;
  mathResourceKey: string;
  mathMetadata?: MathLayoutResource;
  display: boolean;
  fontSize: number;  // pt
  color: string | null;
  /** Plain-text fallback used when the async math renderer has not prepared an image. */
  fallbackText: string;
  measuredWidth: number;
  /** px ascent/descent of the laid-out box at scale, cached during measurement. */
  mathAscent: number;
  mathDescent: number;
  /** ECMA-376 §22.1.2.88 `m:oMathPara/m:jc` — per-instance justification of a
   *  display equation (ST_Jc math). `undefined` for inline math; the renderer
   *  resolves the document default (`mathDefJc`, spec default `centerGroup`). */
  jc?: string;
}


/** Sentinel that forces a new line when encountered in layoutLines. */
export interface LayoutLineBreak extends LayoutSegSource {
  lineBreak: true;
  fontSize: number;  // pt — used to set line height on empty lines
  measuredWidth: 0;
  /** §17.3.3.1 `w:clear` (ST_BrClear, §17.18.3); absent for `none`. */
  clear?: BreakClear;
  /** A character of the break's run as laid out in text, never placed: a line
   * that holds only the break takes its line box. */
  runCharacter?: () => LayoutTextSeg;
}


export type LayoutSeg = LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutLineBreak | LayoutTabSeg;


export interface LayoutLine {
  /** Set by a pass under the per-language kinsoku tables when this line
   * overflows its band or cuts a Latin word (WORD_KINSOKU_TABLES,
   * pass-operations.ts kinsokuTablesUnsafe). The paragraph is then laid out
   * again with the established rules, which never set it. */
  kinsokuTablesUnsafe?: true;
  /** A list-label line (`LayoutSegSource.listLabel`) after the paragraph's
   * first: it still starts at the first-line indent because the body has
   * not begun on an earlier line. */
  listLabelFirstIndent?: true;
  /** WORD_EQUATION_NO_FIRST_LINE_INDENT: the paragraph's first line, broken
   * and placed without its first-line or hanging indent. */
  withoutFirstIndent?: true;
  /** Width an end- or centre-aligned list label starts before the label
   * position on this line (px). */
  listLabelShiftPx?: number;
  /** WORD_TOP_LINE_PUNCTUATION_COMPRESSION: the line starts this much (px)
   * before its start edge and has this much more room. */
  lineStartCompressionPx?: number;
  /** Present on a numbered first line whose leading edge a float moved:
   * the marker's logical leading edge and the body start, both logical px
   * from the paragraph's leading indent, and the body start from the line's
   * own window origin (the line's first-line indent). */
  numberingFirstLine?: Readonly<{ leadingEdgePx: number; bodyIndentPx: number; lineStartOffsetPx: number }>;
  /** Present (including zero) for the measured proportional gap policy. The
   * natural advances stay intact; layout applies this slack once to paint. */
  justifiedCompressionPx?: number;
  gapPlan?: import('./line-gaps.js').LineGapModel;
  /** Justified line whose final mark hangs past the band (§17.3.1.21): the
   * advance of that mark (px), which justification leaves outside the band
   * (WORD_JUSTIFIED_HANGING_MARK_OUTSIDE_BAND). */
  hangingMarkPx?: number;
  /** Pass-local physical identity: gap fragments share it even if vertical
   * rounding makes distinct physical lines have equal numeric tops. */
  physicalLineIndex?: number;
  segments: (LayoutTextSeg | LayoutImageSeg | LayoutMathSeg | LayoutTabSeg)[];
  height: number;  // pt — max fontSize on line (for empty-line sizing fallback)
  ascent: number;  // px — fontBoundingBoxAscent (font-metric, stable per font+size)
  descent: number; // px — fontBoundingBoxDescent
  /** Baseline box contributed by segments that paint inline ink. A floating
   *  anchor host can reserve the line's ascent/descent while contributing no
   *  glyph; in that mixed case these exclude the metric-only placeholder. */
  visibleAscent?: number;
  visibleDescent?: number;
  visibleIntendedSingle?: number;
  /** px — intended single-line height from admitted font geometry, if present. */
  intendedSingle: number;
  /** Text-face single line that supplies automatic leading to an inline picture. */
  inlinePictureTextSingle?: number;
  /** Admitted Latin design height; native fallback boxes do not establish grid cells. */
  latinGridCountSingle?: number;
  /** pt — the whole grid cells of a line whose height an inline object gives
   * (WORD_INLINE_OBJECT_GRID_LINE_ALLOCATION). */
  objectGridCellsPt?: number;
  /** What the w:position of the line's items adds to its single line: an
   * automatic multiple applies to the single line alone
   * (WORD_POSITIONED_RUN_LINE_BOX). */
  positionAuto?: Readonly<{ normalSinglePx: number; extraPx: number }>;
  /** Every item of the line has the same non-zero w:position. */
  sharedPosition?: true;
  /** px — DESIGN grid-count height: the max over segments of each run's
   *  format-policy single-line height (a resolved resource's design height,
   *  or the generic East Asian fallback). Feeds docGrid cell
   *  counting without depending on a substituted face's Canvas box
   *  (§17.6.5). */
  gridCountSingle: number;
  /** px — advance of the paragraph mark's line where the mark, not the
   * content, sizes this line (WORD_TAB_ONLY_LINE_MARK_HEIGHT). */
  markAdvance?: number;
  /** Additional horizontal offset (px) from paraX, caused by wrap-around floats. */
  xOffset: number;
  /** Effective available width (px) for this line after float exclusion. */
  availWidth: number;
  /** Width (px) past `availWidth` up to the text margin that this line's
   *  margin-allocated tab cell occupies as part of its band. */
  marginExtension?: number;
  /** When wrap context is active, the absolute canvas Y where this line begins. */
  topY?: number;
  /** A float narrowed, offset or moved this line (not merely an active wrap
   * context): the float-conditioned class of the exact-line rules. */
  wrapAffected?: true;
  /** Confirmed fixed-point allocation that owns topY, in the same units as
   * the wrap context. Never infer ownership from a numeric top alone. */
  wrapAllocation?: Readonly<{ physicalLineIndex: number; topYPt: number; advancePt: number }>;
  /** Set when at least one segment on this line carries a ruby annotation —
   *  enables docGrid pitch snapping in lineBoxHeight. */
  hasRuby?: boolean;
  /** §17.6.5 — a text segment on this line contains an East Asian code point
   *  (EAST_ASIAN_RE), enabling docGrid line-cell rounding. Undefined/false for
   *  synthesized textless lines. */
  eastAsian?: boolean;
  /** ECMA-376 §17.3.3.1 — this line is terminated by a MANUAL line break
   *  (`<w:br w:type="textWrapping"/>`). In a justified (`both`) paragraph it is
   *  the end of a logical line and must be left-aligned, not stretched — exactly
   *  like the paragraph's final line (§17.18.44). */
  endsWithBreak?: boolean;
  /** Issue #908 — the consumed-content END boundary of this line in the ORIGINAL
   *  `segs` stream of the layoutLines call that produced it (see LineBoundary).
   *  Break-aware: a manual-break-terminated line consumes its sentinel. Laying out
   *  the suffix from this boundary (same width, firstIndent 0) reproduces the
   *  following lines exactly; at a different width it re-wraps — the remainder
   *  re-measure seam. */
  consumedEnd?: LineBoundary;
}


/** Additional context passed to layoutLines so it can honor floats on the current page. */
export interface WrapLayoutCtx {
  hasExclusions?: boolean;
  /** Trailing grid leading a line's exclusion probe leaves out
   * (WORD_GRID_LINE_CONTENT_FIT_ADMISSION, compatibility mode 15). */
  probeTrailingLeading?: (line: LayoutLine, advancePx: number) => number;
  /** The paragraph's part of LineFloatReference.keepsHead. */
  keepsHead?: boolean;
  startPageY: number;   // absolute canvas Y where the first line should start
  paraX: number;        // absolute canvas X of the paragraph's INDENTED text left edge
  /** Absolute canvas X of the paragraph's raw COLUMN left edge. Distinct from
   *  `paraX` when the paragraph has a left indent: the topAndBottom wrap gate
   *  (§20.4.2.20 full-column block) is scoped to the COLUMN band, while the
   *  square side-gap math (§20.4.2.17) is scoped to the indented `paraX` band. */
  columnXPt: number;
  /** Absolute px width of the paragraph's raw COLUMN band. See columnXPt. */
  columnWidthPt: number;
  /** A model source's paragraph whose indents are measured from the edge of
   *  the area beside a floating object rather than from the column
   *  (LibreOffice; `__indentsFromFloats`). DOCX never sets it. */
  indentsFromFloats?: boolean;
  floats: FloatRect[];  // legacy float geometry supplied directly by renderer paths
  /** Minimum clear side-gap for an anchor-host-only paragraph mark. Such a
   *  zero-advance metric placeholder preserves the anchor character's line box,
   *  but is not inline content and therefore keeps the pilcrow-em threshold
   *  like visible content admitted by its next atom (#1670). */
  paragraphMarkLineStartWidth?: number;
  /** Placement-aware wrap boundary used by paragraph measurement. */
  lineWindow?: (input: {
    topYPt: number;
    minimumStartWidthPt: number;
    /** Required atomic start width for a square-constrained gap. */
    squareMinimumStartWidthPt?: number;
    probeHeightPt: number;
    paragraphXPt: number;
    maximumWidthPt: number;
    /** The paragraph's raw COLUMN band, scoping the topAndBottom gate
     *  (§20.4.2.20 / §17.6.4). Distinct from paragraphXPt/maximumWidthPt (the
     *  indented text band the square side-gap math uses). */
    columnXPt: number;
    columnWidthPt: number;
    /** Further admission test of a candidate window (see LineWindowAdmission). */
    admitsWindow?: LineWindowAdmission;
    /** Events and stop line that admission test needs (LineSweepHints). */
    sweepHints?: LineSweepHints;
    /** LineFloatReference.keepsHead of this line. */
    keepsHead?: boolean;
    /** LineFloatReference.drawingHead of this line. */
    drawingHead?: boolean;
  }) => {
    topYPt: number;
    xOffsetPt: number;
    maximumWidthPt: number;
  };
  /** What a clearing text-wrapping break (§17.3.3.1 `w:clear`) does on its
   *  own line; see `classifyClearBreak`. Paired with `lineWindow`. */
  clearBreak?: (query: ClearBreakQuery) => ClearBreakAction;
  /** Page/reference band used by ST_WrapText `largest` (§20.4.3.7). */
  referenceXPt?: number;
  referenceWidthPt?: number;
  /** Reading order of the first line intersecting a centered `largest` object. */
  readingDirection?: 'ltr' | 'rtl';
  /** Settles the metrics of a pass's lines before anything reads them: the
   * advances, the exclusion probes and the published lines. */
  resolveLines?: (lines: LayoutLine[]) => LayoutLine[];
  /** Paragraph-wide allocation (ruby, spacing, grid and inline objects).
   * Supplies both float probes and physical-line cursor advancement. */
  resolveLineAdvances?: (lines: readonly LayoutLine[]) => readonly number[];
  /** Per-line box-height resolver for isolated line-layout callers. Paragraph
   * measurement supplies resolveLineAdvances so origins and probes include its
   * paragraph-wide allocation rather than only this fragment's metrics. */
  lineBoxH: (ascentPx: number, descentPx: number, hasRuby?: boolean, intendedSinglePx?: number, eastAsian?: boolean, gridCountSinglePx?: number, positionAuto?: LayoutLine['positionAuto'], inlinePictureTextSingle?: number, latinGridCountSingle?: number) => number;
  /** The usable block end of the region (ParagraphPlacement.clearStopYPt):
   *  a clearing break's line search stops there and a line it places there
   *  ends the region (breakerState.regionExhausted). */
  pageH: number;
  /** Numbered paragraph whose first line may be narrowed by a float. The
   * marker occupies the authored first-line position, so the first-line
   * window is queried with the authored hanging indent; `bodyIndentAt`
   * resolves the body start (logical px from the indent) for a marker whose
   * leading edge the window moved. */
  numberingFirstLine?: Readonly<{
    authoredFirstIndentPx: number;
    /** Approved legacy frame queries the raw column, including exclusions
     * before/equal to the authored first-line edge. Distance from body origin. */
    columnOriginInsetPx?: number;
    bodyIndentAt: (markerLeadingEdgePx: number) => number;
  }>;
}


/** Document-grid context passed to line-box computation.  When the section's
 *  `w:docGrid` is "lines"/"linesAndChars" with a positive pitch (ECMA-376
 *  §17.6.5), auto line spacing multiplies against the grid pitch instead of
 *  the font's natural line height. Without this, a 56-pt heading with
 *  lineRule="auto" value=4.33 would claim 56×1.25×4.33 ≈ 303pt of vertical
 *  space; with this, it claims max(natural, 18pt × 4.33) ≈ 78pt — matching
 *  Word's rendering on grids typical of Japanese/Chinese templates. */
export interface DocGridCtx {
  /** "default" | "lines" | "linesAndChars" | "snapToChars" */
  type: string | null | undefined;
  /** Grid pitch in pt (already converted from twips in the parser). */
  linePitchPt: number | null | undefined;
  /** Full §17.6.5 character pitch in pt (Normal-style size + charSpace delta). */
  characterPitchPt?: number | null;
  /** ECMA-376 §17.6.5 `<w:docGrid w:charSpace>` divided by 4096. This is a
   *  flat-point character-pitch delta, independent of font size. `linesAndChars`
   *  adds it to every character. */
  charSpacePt?: number | null;
  /** LineGridPolicy.countsLineBoxes. */
  countsLineBoxes?: true;
}


/** Page/document values that can change segment text or vertical-text behavior.
 * Canvas/font measurement belongs to the caller's TextMeasurer instead. The
 * document-level East Asian flag is used only for content-less paragraph-mark
 * metrics; content lines use ParagraphLayoutContext.hasEastAsianText. */
export interface LineLayoutEnvironment {
  /** WORD_FIRST_OWNER_CLOSING_PAIR_ADVANCE applies to this paragraph's kerned marks. */
  readonly closingPairAdvanceAdmitted?: boolean;
  /** The paragraph's lines share the allocation of its ruby. */
  readonly paragraphHasRuby?: boolean;
  /** WORD_KOREAN_WORD_BREAKS keeps the paragraph's Korean words whole. */
  readonly koreanWords?: boolean;
  /** WORD_WRAP_OFF_CHARACTER_BREAKS: the paragraph turns w:wordWrap off. */
  readonly wordWrapOff?: boolean;
  /** The paragraph's own run properties, for a break in a paragraph without text. */
  readonly paragraphRun?: Pick<DocxTextRun, 'fontSize' | 'fontFamily' | 'fontFamilyEastAsia'>;
  /** WORD_MODE15_CHARACTER_SPACING_KEEPS_PUNCTUATION_CELLS for this
   * paragraph (wordCharacterSpacingKeepsPunctuationCells): characterSpacingControl
   * leaves full-width punctuation at its natural cell. Absent means false. */
  readonly characterSpacingKeepsPunctuationCells?: boolean;
  /** The rule for this paragraph's marks, which keep their natural cell and
   * carry compression capacities instead: WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND
   * or WORD_LINE_END_PUNCTUATION_OVERHANG. */
  readonly punctuationCompressionOnDemand?: WordPunctuationOnDemand;
  /** The paragraph is stretched under WORD_JUSTIFIED_STRETCH_ORDER with
   * spaces whose widest advance depends on their face
   * (wordJustifiedSpaceMaximumNeedsFace). */
  readonly justifiedSpaceMaximumNeedsFace?: boolean;
  /** WORD_TOP_LINE_PUNCTUATION_COMPRESSION is in scope for this paragraph
   * (ParagraphLayoutContext.topLinePunct). */
  readonly topLinePunct?: boolean;
  /** Private fixed plain-body capability. Presence is semantic admission, not
   * merely an available width; always reserves the original first indent. */
  readonly nativeUnitMinimumBandPt?: number;
  readonly pageIndex: number;
  readonly totalPages: number;
  /** Effective §17.3.1.33 paragraph spacing. The Word OpenType
   * projection supplies the normal box for automatic/atLeast spacing. */
  readonly lineSpacing?: LineSpacing | null;
  readonly displayPageNumber?: number;
  readonly pageNumberFormat?: NumberFormat;
  readonly currentDateMs?: number;
  /** ECMA-376 §17.13.5 tracked-change view. `true` = markup view: revision
   * content stays visible for its revision markup. Absent/false =
   * final view: deleted (`w:del`) and moved-away (`w:moveFrom`) runs produce
   * no segments, so line breaking sees the accepted document state. */
  readonly showTrackedChanges?: boolean;
  /** Markup-view author → stable palette colour (layout/track-changes.ts
   * first-appearance policy over the compatibility palette). Present only
   * when the markup variant is being built. */
  readonly revisionAuthorColor?: (author?: string) => string;
  readonly noteNumbers?: ReadonlyMap<string, number>;
  /** ECMA-376 §17.11.17/.18 numFmt and §17.11.20 numStart per note kind.
   * Absent means decimal numbering from 1. */
  readonly noteNumbering?: NoteNumbering;
  readonly noteReferenceNumber?: number;
  readonly verticalCJK?: boolean;
  /** The paragraph is laid out in a quarter-turned frame (a vertical text box
   * story or a vertical table cell): its lines take the vertical single line
   * of WORD_VERTICAL_LINE_CENTRED_BOX in their own horizontal partition. */
  readonly verticalFrameLines?: 'rotated' | 'upright';
  /** {@link verticalFrameLines} are those of a vertical table cell. */
  readonly verticalCellLines?: true;
  /** The paragraph's lines run in the physical horizontal direction: a
   * horizontal section's body, header, footer, note or table cell, in no
   * quarter-turned frame (WORD_RUBY_ALIGN_PLACEMENT: a rightVertical ruby
   * guide stands as a column right of its base there). */
  readonly horizontalLineFlow?: true;
  /** The paragraph stands in a rotated table cell of a horizontal section,
   * in no other quarter-turned frame. */
  readonly rotatedCellFlow?: true;
  /** The paragraph keeps Word's line boxes under a LibreOffice producer
   * (keepsWordLineBoxes). */
  readonly wordLineBoxes?: boolean;
  /** Owner section's counter-turn for upright inline graphics; maps their
   *  physical §20.4.2.6 effect edges onto the logical line axes. */
  readonly uprightResourceOrientation?: import('../layout/types.js').UprightResourceOrientation;
  /** Document compatibility profile (layout/compat-profile.ts): every
   *  document-level compatibility flag and compatibilityMode-derived gate.
   *  Absent means DEFAULT_DOCX_COMPAT_PROFILE. */
  readonly compat?: DocxCompatProfile;
  /** §17.6.5 effective line-grid gate after section type, paragraph opt-out,
   *  and §17.15.3.1 table-cell compatibility have been resolved. */
  readonly lineGridActive?: boolean;
  /** Explicit paragraph character-allocation fact; omission is unknown. */
  readonly characterGridActive?: boolean;
  /** §17.6.5 linesAndChars per-character delta of the paragraph's active
   * character grid, in points (absent without such a grid). Read by
   * WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH's automatic gap. */
  readonly linesAndCharsDeltaPt?: number;
  /** Paragraph base direction after inherited bidi resolution. */
  readonly paragraphRtl?: boolean;
  readonly resolvedLocalFonts?: Readonly<Record<string, ResolvedFontMetric>>;
  readonly layoutServices?: LayoutServices;
  readonly verticalGlyphMeasurement?: VerticalGlyphMeasurementService;
  /** ECMA-376 §17.15.1.18 document-wide full-width character compression. */
  readonly characterSpacingControl?: string;
  /** Paragraph §17.3.1.2-3 automatic East Asian/Latin and East Asian/number
   * spacing (absent means on), applied as WORD_EAST_ASIAN_AUTO_SPACE. */
  readonly autoSpaceDE?: boolean;
  readonly autoSpaceDN?: boolean;
  /** False only when `w:framePr` specifies a drop cap with a fixed `w:lines`;
   * the authored frame height remains authoritative even when glyph paint is
   * lowered beyond it. Folded into retained text segments during acquisition. */
  readonly positionExtendsLineBox?: boolean;
  /** The paragraph's resolved kinsoku rules (WORD_KINSOKU_TABLES). Their
   * per-character start table glues a non-starter that opens a segment to
   * the text before it; absent: the Word table of a document without an
   * East Asian language. */
  readonly kinsoku?: KinsokuRules;
}
