import type { NoteSourceContinuation } from './body-layout-kernel.js';
import type { LineBoundary } from '../line-layout.js';
import type { ParagraphFragmentCursor } from './paragraph-pagination.js';
import type { SectionLayoutContext } from '../layout-context.js';
import type { DocxDiagnostic, DocxDiagnosticCode, DocxStorySource, FramePr } from '../types.js';
import type {
  GlyphInkBounds,
  TextFontSlotPresence,
  TextFontSlots,
  TextLayoutService,
} from './text.js';
import type { ImageMetadataService, MathMetadataService } from './resources.js';
import type { AnchorFrameResult } from './anchor-frame.js';
import type {
  CanvasFontRoute,
  ChartModel,
  DrawingMLShapePaintPlan,
  Duotone,
  Fill,
  HyperlinkTarget,
  Stroke,
} from '@silurus/ooxml-core';

export type { TextLayoutService } from './text.js';
export type { ImageMetadataService, MathMetadataService } from './resources.js';
export type { HyperlinkTarget } from '@silurus/ooxml-core';
export type { MathRenderer } from '@silurus/ooxml-core';
export type { MathLayoutResource, MathOccurrence } from './resources.js';

export type LayoutNodeId = string;

export type SourceRef = Readonly<DocxStorySource>;

export type DeepReadonly<T> =
  T extends (...args: never[]) => unknown ? T
  : T extends readonly (infer U)[] ? readonly DeepReadonly<U>[]
  : T extends object ? { readonly [K in keyof T]: DeepReadonly<T[K]> }
  : T;

/* Retained-geometry primitives (`PointPt`, `LayoutRect`, `Matrix2DData`,
 * `ClipPathData`) stay DOCX-local on purpose. They are plain data of the
 * retained DOCX page result, with lengths in points, whereas
 * core/src/types/common.ts models authored cross-format OOXML values (mostly
 * EMU). `Matrix2DData` is a serialized affine result, not the DrawingML
 * group-transform parsing in ooxml-common. XLSX and PPTX do not use these
 * types; move them to core only when another format retains the same kind of
 * page result. */
export interface PointPt {
  readonly xPt: number;
  readonly yPt: number;
}

export interface LayoutRect extends PointPt {
  readonly widthPt: number;
  readonly heightPt: number;
}

export type LayoutCoordinateSpace =
  | 'column-local-logical'
  | 'logical-page-points'
  | 'upright-physical-page-points';

export type FlowDomainKind =
  | 'body'
  | 'header'
  | 'footer'
  | 'footnote'
  | 'endnote'
  | 'textbox'
  | 'tableCell';

export interface FlowDomain {
  readonly id: string;
  readonly kind: FlowDomainKind;
  /** Section-region coordinate owner for page-level stories. */
  readonly sectionRegionId?: string;
  /** logical-page-points; same space as retained node flowBounds/inkBounds. */
  readonly logicalBounds: LayoutRect;
  /** upright-physical-page-points. */
  readonly physicalBounds: LayoutRect;
}

export interface PageGeometry extends LayoutRect {
  readonly contentTopPt: number;
  readonly contentBottomPt: number;
}

export interface Matrix2DData {
  readonly a: number;
  readonly b: number;
  readonly c: number;
  readonly d: number;
  readonly e: number;
  readonly f: number;
}

export interface SectionRegionCoordinateSpace {
  readonly writingMode: WritingMode;
  readonly logicalToPhysical: Matrix2DData;
  readonly physicalToLogical: Matrix2DData;
}

export type ClipPathData =
  | Readonly<{ kind: 'rect'; rect: LayoutRect }>
  | Readonly<{ kind: 'polygon'; points: readonly PointPt[] }>;

export interface FlowOwnership {
  readonly flowDomainId: string;
  readonly flowBounds: LayoutRect;
  readonly inkBounds: LayoutRect;
  readonly clipBounds?: LayoutRect;
  readonly advancePt: number;
  readonly ordinaryFlow: boolean;
  readonly sectionFlowOwnership?: 'host-flow' | 'page';
}

interface LayoutNodeBase extends FlowOwnership {
  readonly id: LayoutNodeId;
  readonly source: SourceRef;
  /** Recoverable acquisition facts owned by this retained node. */
  readonly diagnostics?: readonly LayoutDiagnostic[];
}

export type DrawingPaintCommand =
  | Readonly<{
      kind: 'noop';
    }>
  | Readonly<{
      kind: 'drawingml-shape';
      insetStroke?: boolean;
      shadowPass?: boolean;
      concentricFill?: Readonly<{
        bounds?: LayoutRect;
        focus: Readonly<{ l: number; t: number; width: number; height: number }>;
        rings: readonly Readonly<{ outside: number; inside: number; color: string }>[];
        centerColor: string;
      }>;
      /** Retained VML fill/shadow pass opacity, independent of other passes. */
      opacity?: number;
      plan: DeepReadonly<DrawingMLShapePaintPlan & { readonly resolvedGeometry: NonNullable<DrawingMLShapePaintPlan['resolvedGeometry']> }>;
    }>
  | Readonly<{
      /** A retained image resource clipped to the authored DrawingML shape. */
      kind: 'drawingml-image-fill';
      strokeMask?: boolean;
      maskBounds?: LayoutRect;
      insetStroke?: boolean;
      plan: DeepReadonly<DrawingMLShapePaintPlan & { readonly resolvedGeometry: NonNullable<DrawingMLShapePaintPlan['resolvedGeometry']> }>;
      resourceKey: string;
      imageRotationDeg?: number;
      imageFlipH?: boolean;
      imageFlipV?: boolean;
      fillRect?: Readonly<{ l: number; t: number; r: number; b: number }>;
    }>
  | Readonly<{
      kind: 'fill-rect';
      rect: LayoutRect;
      fill: string;
    }>
  | Readonly<{
      kind: 'stroke-rect';
      rect: LayoutRect;
      stroke: string;
      lineWidthPt: number;
      dashPt: readonly number[];
    }>
  | Readonly<{
      kind: 'text';
      rect: LayoutRect;
      text: string;
      fill: string;
      fontRoute: CanvasFontRoute;
      fontSizePt: number;
      fontWeight: number;
      fontStyle: 'normal' | 'italic';
      align: 'start' | 'center' | 'end';
      baseline: 'top' | 'middle' | 'alphabetic' | 'bottom';
    }>
  | Readonly<{
      kind: 'watermark-text';
      rect: LayoutRect;
      text: string;
      fill: DeepReadonly<Fill> | null;
      opacity: number;
      rotationDeg: number;
      flipH?: boolean;
      flipV?: boolean;
      glyphTransform?: Matrix2DData;
      imageResourceKey?: string;
      maskBounds?: LayoutRect;
      imageRotationDeg?: number;
      imageFlipH?: boolean;
      imageFlipV?: boolean;
      /** Acquired glyph placements for §19.1.2.23 path fitting. */
      pathSlices?: readonly Readonly<{ sourceX: number; sourceWidth: number; xPt: number; yPt: number; a: number; b: number; c: number; d: number }>[];
      /** True applies §19.1.2.23 fitshape; false preserves authored font size. */
      fitShape: boolean;
      fontSizePt: number;
      /** Glyph source box relative to span origin x=0 / alphabetic baseline y=0. */
      sourceBounds: LayoutRect;
      spans: readonly Readonly<{
        text: string;
        advancePt: number;
        fontRoute: CanvasFontRoute;
        fontWeight: number;
        fontStyle: 'normal' | 'italic';
      }>[];
    }>
  | Readonly<{
      kind: 'resource';
      resourceKey: string;
      resourceKind: PaintResourceKind;
      rect: LayoutRect;
      /** Keep a non-text graphic upright after the enclosing section-logical
       * frame is rotated into a vertical physical page. */
      orientation?: UprightResourceOrientation;
    }>;

/** Closed local counter-turn that keeps a non-text graphic upright in its
 * owner section's physical page. `upright-physical` cancels the clockwise
 * vertical frame (local quarter turn counter-clockwise);
 * `upright-physical-counter-clockwise` cancels a native counter-clockwise
 * (`sideways-lr`) frame (local quarter turn clockwise);
 * `upright-physical-transposed` cancels the vertical-lr reflection of a
 * graphic placed directly in that frame (local transpose). */
export type UprightResourceOrientation =
  | 'upright-physical'
  | 'upright-physical-counter-clockwise'
  | 'upright-physical-transposed';

export interface DrawingLayout extends LayoutNodeBase {
  readonly kind: 'drawing';
  /** The commands and owned text boxes are authored in an upright, drawing-
   * local physical frame. `transform` maps that frame into section-logical
   * points, where the page's quarter turn cancels it during paint. */
  readonly orientation?: 'upright-physical';
  readonly transform?: Matrix2DData;
  readonly clip?: ClipPathData;
  readonly commands: readonly DrawingPaintCommand[];
  readonly anchorLayer?: Readonly<{
    occurrenceId: string;
    /** Stable identity from acquisition before occurrence-local re-keying. */
    acquisitionOccurrenceId?: string;
    behindDoc: boolean;
    relativeHeight: number;
    sourceOrder: number;
    horizontalOwnership: 'page' | 'host';
    verticalOwnership: 'page' | 'host';
    /** The resolved frame reads destination-page geometry even on host-owned axes. */
    pageDependent?: true;
    /** Placed from the page or its margins on both axes, so that it belongs to
     * the whole page (word-page-anchor-region-registration). */
    placedFromPage?: true;
    /** Authored §20.4.2.3 cell ownership, independent of row-height containment. */
    layoutInCell?: true;
    /** @internal This occurrence contributes to its owning table-cell extent. */
    cellContainment?: true;
    /** @internal `word-layout-in-cell-reference-box`: the block coordinate
     * of this overlay is stated from the cell content top
     * (TableCellLayout.blockShiftPt), not from its paragraph, which the
     * cell's vAlign and the paragraph spacing move. Its text box story, its
     * paint and its index entry all take that origin. */
    cellTopVertical?: true;
    /** @internal Present with `cellTopVertical`: the translation to the
     * place this overlay has without the cell box, which it takes in a row
     * split across pages (paragraph-slice.ts paragraphInSplitRow). */
    splitRowTranslationPt?: PointPt;
    /** @internal WORD_CELL_CONTENT_CLIP: in an exact row this drawing keeps
     * only the block interval of the cell clip
     * (wordExactRowDrawingKeepsBlockIntervalOnly). */
    exactRowBlockClip?: true;
    /** WORD_ROTATED_CELL_FLOATING_PICTURE: painted without the clip of its
     * rotated cell. */
    escapesRotatedCellClip?: true;
    /** A DOCX text-box story's VML shape placed from the page origin
     * (WORD_STORY_VML_PAGE_POSITION): its text box paints and indexes it in
     * the box's host frame, outside the box's transform and clip. */
    storyPagePosition?: true;
  }>;
  readonly textBoxIds?: readonly LayoutNodeId[];
}

/** Clone-safe transitional VML facts projected at the parser/model boundary.
 * Presence of the boolean controls distinguishes parser-created false defaults
 * from the stable public ShapeRun compatibility surface. */
export interface VmlTextPathAcquisitionInput {
  readonly string: string;
  readonly fontFamily?: string | null;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly textPathOk?: boolean;
  readonly on?: boolean;
  readonly fitShape?: boolean;
  readonly fitPath?: boolean;
  readonly trim?: boolean;
  readonly xScale?: boolean;
  readonly fontSizePt?: number;
}

export interface TextRange {
  readonly start: number;
  readonly end: number;
}

export type TextDirection = 'ltr' | 'rtl';
/** `sideways-lr` is the counter-clockwise frame (lines advance upward, later
 * lines to the right, every glyph rotated with the page). Only a native
 * {@link SectionFlow} selects it; no OOXML token does. */
export type WritingMode = 'horizontal-tb' | 'vertical-rl' | 'vertical-lr' | 'sideways-lr';

/** Canonical per-section semantics normalized once from a producer's flow
 * that no Transitional ST_TextDirection token expresses in this library:
 * bottom to top (upward, later lines rightward, glyph tops left). */
export type SectionFlow = 'bottomToTop';

export type TextDecorationLayout = Readonly<{
  kind: 'underline' | 'strikethrough' | 'overline';
  /** Original ECMA-376 ST_Underline token when this is a w:u operation. */
  authoredStyle?: string;
  from: PointPt;
  to: PointPt;
  color: string;
  widthPt: number;
  style: 'solid' | 'double' | 'dotted' | 'dashed' | 'wavy';
  /** Final acquired path. Multi-stroke/dash/wave expansion belongs to layout. */
  path?: readonly PointPt[];
  readonly dashPatternPt?: readonly number[];
}>;

export interface RetainedGlyphPaintOperation {
  readonly text: string;
  readonly origin: PointPt;
  readonly fontRoute: CanvasFontRoute;
  readonly fontSizePt: number;
  readonly fontWeight: number;
  readonly fontStyle: 'normal' | 'italic';
  readonly color: TextColorPolicy;
  /** Present when the operation paints a contextual span whose acquisition
   * set the kerning: 'normal' when it was pair-kerned
   * (WORD_ARABIC_PAIR_KERNING), 'none' for a planned vertical ruby guide
   * (WORD_VERTICAL_RUBY_UPRIGHT_GUIDE). Absent operations paint one grapheme
   * or keep the context's kerning. */
  readonly kerning?: 'normal' | 'none';
  /** The selected face's box (a horizontally shaped ruby guide unit): an
   * upright frame centres a turned unit's box on its axis. */
  readonly faceBoxPt?: Readonly<{ ascentPt: number; descentPt: number }>;
  /** Tight selected-face ink relative to this operation's baseline origin. */
  readonly inkBounds?: Readonly<{
    xMinPt: number;
    xMaxPt: number;
    ascentPt: number;
    descentPt: number;
  }>;
  /** A vertical ruby guide cell (WORD_VERTICAL_RUBY_UPRIGHT_GUIDE): painted
   * like a vertical base text cell of the same orientation. */
  readonly glyphOrientation?: 'sideways' | 'upright' | 'rotate';
  /** The unit belongs to a rightVertical guide column in a horizontal line
   * (WORD_RUBY_ALIGN_PLACEMENT): `origin` is its physical point and it is
   * painted in the frame of a tbRl line (turned a quarter clockwise about
   * that point), so its glyph orientation and offset read as in a vertical
   * section. */
  readonly turnedColumn?: true;
  readonly verticalFeature?: true;
  readonly glyphOffsetPt?: PointPt;
  /** A ruby guide unit's own advance along the run (WORD_RUBY_ALIGN_PLACEMENT). */
  readonly advancePt?: number;
}

export type RetainedMarkPath = Readonly<{
  kind: 'polyline';
  points: readonly PointPt[];
  fill: string | null;
  stroke: string | null;
  strokeWidthPt: number;
}>;

export interface RetainedRunBorderFacts {
  readonly val: string;
  readonly color: string;
  readonly widthPt: number;
  readonly spacePt: number;
  readonly themeColor?: string;
  readonly themeTint?: string;
  readonly themeShade?: string;
  readonly shadow?: boolean;
  readonly frame?: boolean;
}

export interface TextClusterLayout {
  readonly range: TextRange;
  readonly offset: PointPt;
  readonly advancePt: number;
  /** The advance paint draws the cluster's glyph at, from its pen: its font
   * advance with character scaling, without tracking, justification,
   * distribution, kashida or grid-cell padding (which belong to `advancePt`
   * and the pens). Absent where the glyph fills its advance. */
  readonly glyphAdvancePt?: number;
  /** Where the glyph's pen stands inside the advance, from `offset`, when
   * the cluster is a whole grid cell rather than a pen: a planned vertical
   * cluster on a §17.6.5 snapToChars grid, whose `offset` is the start of
   * its cells and whose `advancePt` is the cells. Absent where `offset` is
   * the pen. */
  readonly glyphOffsetPt?: number;
}

/** One joined form of a tracked cursive operation (trackedCursivePieces). */
export interface JoinedTextPiece {
  /** Source letters between the join controls that select their forms. */
  readonly text: string;
  /** Left edge along the line, from the operation's origin. */
  readonly offsetPt: number;
}

export interface TextPaintOp {
  readonly text: string;
  readonly range: TextRange;
  readonly offset: PointPt;
  readonly letterSpacingPt: number;
  readonly scaleX: number;
  /** Acquisition-retained glyph-local block-axis scale. Used by
   * `eastAsianLayout@vertCompress` so paint never remeasures font metrics. */
  readonly scaleY?: number;
  readonly direction: TextDirection;
  readonly kerning: 'auto' | 'normal' | 'none';
  readonly writingMode: WritingMode;
  readonly glyphOrientation?: 'sideways' | 'upright' | 'rotate';
  /** `glyphOffsetPt` places the alphabetic baseline of an upright operation
   * instead of Canvas's middle one (WORD_TATE_CHU_YOKO_LINE_CELL). */
  readonly glyphBaseline?: 'alphabetic';
  /** Acquisition proved that the selected face exposes this code point through
   * OpenType `vert`; paint applies the feature without probing or measuring. */
  readonly verticalFeature?: boolean;
  /** Glyph-local offset retained from vertical-form ink/corner geometry. */
  readonly glyphOffsetPt?: PointPt;
  /** `kashida` permits acquisition-inserted U+0640 glyphs over one source range. */
  readonly sourceMapping?: 'identity' | 'kashida';
  /** WORD_CONDENSED_SPACING_ADVANCE_FLOOR: this operation draws one cluster
   * whose advance took the zero floor; its glyph's natural advance. RTL paint
   * anchors the glyph's trailing (left) edge on the pen with it. */
  readonly naturalAdvancePt?: number;
  /** Paint alone: drawn without Canvas tracking in place of `text`, which
   * with its range, offset and spacing still describes the operation. */
  readonly joinedPieces?: readonly JoinedTextPiece[];
  /** Selected-face ink relative to this operation's alphabetic baseline.
   * Pagination may consume it, but paint must never reconstruct it. */
  readonly inkBounds?: GlyphInkBounds;
  /** Tight ink after applying this operation's retained glyph transform,
   * expressed on the paragraph's logical block axis relative to `offset.yPt`.
   * Vertical final-line admission consumes this instead of reinterpreting
   * alphabetic metrics for counter-rotated glyphs. */
  readonly blockAxisInkBounds?: Readonly<{
    startPt: number;
    endPt: number;
  }>;
}

export type TextColorPolicy =
  | Readonly<{ kind: 'explicit'; color: string }>
  | Readonly<{ kind: 'auto'; background?: string }>
  | Readonly<{ kind: 'default' }>;

export type RetainedTypographyValue<T> = Readonly<{
  status: 'missing' | 'invalid' | 'valid';
  raw: string | null;
  value: T | null;
}>;

export interface RetainedRunTypographyFacts {
  readonly caps: boolean;
  readonly smallCaps: boolean;
  readonly strike: boolean;
  readonly doubleStrike: boolean;
  readonly verticalAlign: RetainedTypographyValue<'super' | 'sub'>;
  readonly positionPt: RetainedTypographyValue<number>;
  readonly emphasis: RetainedTypographyValue<string>;
  readonly underline?: Readonly<{
    val: RetainedTypographyValue<string>;
    color: RetainedTypographyValue<string>;
    themeColor: RetainedTypographyValue<string>;
    themeTint: RetainedTypographyValue<string>;
    themeShade: RetainedTypographyValue<string>;
  }>;
}

/** Retained geometry of ECMA-376 §17.3.2.23 outline, §17.3.2.31 shadow and
 * §17.3.2.13 / §17.3.2.18 emboss / imprint (`word-run-text-effects`). Paint
 * takes every colour from the run's resolved colour. */
export interface RetainedTextEffects {
  /** Glyphs are stroked at this width instead of filled. */
  readonly outlineWidthPt?: number;
  /** A copy is painted first at `offset` from each glyph, in the run colour
   * carried `tint` of the way towards white. */
  readonly shadow?: Readonly<{ offset: PointPt; tint: number }>;
  /** Emboss: copies at the origin (the run colour carried `tint` of the way
   * towards white) and two steps up-left, the glyph one step up-left.
   * Imprint: the same towards down-right. */
  readonly relief?: Readonly<{ kind: 'emboss' | 'imprint'; stepPt: number; tint: number }>;
}

export interface TextPlacement {
  /** The kashida plan's tatweel insertions (code point index into `text`,
   * count) this piece paints: its one paint operation holds them while the
   * retained clusters keep their natural advances. Geometry derived from the
   * piece reads them (visual-cluster-geometry). */
  readonly kashidaInsertions?: readonly Readonly<{ beforeCp: number; count: number }>[];
  readonly kind: 'text';
  /** Authored discretionary '-' ink has an empty logical source owner.
   * Paint still consumes text/paintOps; copy and find consume the typed owner. */
  readonly optionalHyphenGlyph?: true;
  readonly text: string;
  /** Semantic rFonts ranges relative to this physical shape unit's text. */
  readonly semanticSlotSpans?: import('./text.js').TextShapeSpan['semanticSlotSpans'];
  /** Parsed run occurrence retained for destination-page field convergence. */
  readonly sourceRunIndex?: number;
  /** Formatting-only runs share one glyph sequence. Ownership ranges stay
   * separate so overlays/fields can address every original source occurrence. */
  readonly sourceRuns?: readonly Readonly<{
    range: TextRange;
    sourceRunIndex: number;
    role?: 'field-result';
    dependency?: TextPlacement['dependency'];
  }>[];
  readonly role?: 'content' | 'numbering-marker' | 'field-result';
  /** A numbering label hidden by its level rPr (§17.9.24 + §17.3.2.41 vanish):
   * it keeps its geometry for every layout consumer and is never painted or
   * exposed as text (canvas-text paint, text-index). */
  readonly hidden?: true;
  readonly dependency?: 'page' | 'total-pages' | 'date' | 'time' | 'document';
  readonly noteReference?: Readonly<{ kind: 'footnote' | 'endnote'; id: string }>;
  readonly range: TextRange;
  readonly origin: PointPt;
  readonly bounds: LayoutRect;
  /** Font-box rectangle used by WordprocessingML run highlighting. Unlike
   * {@link bounds}, this excludes extra line leading. */
  readonly highlightBounds?: LayoutRect;
  readonly advancePt: number;
  /** Shaped cluster geometry for selection/hit testing. Always covers `range`. */
  readonly clusters: readonly TextClusterLayout[];
  /** Final U+0020 advance removed by the registered Latin line-fit rule. The
   * transparent browser overlay must not hit-test beyond this retained box. */
  readonly trailingSpaceCompressionPt?: number;
  /** Immutable contextual paint operations. Normally one whole-run operation. */
  readonly paintOps: readonly TextPaintOp[];
  readonly color: TextColorPolicy;
  /** FORMATTING_SEAM_NO_BREAK: the text of runs that differ only in paint is
   * one shaped text, and this piece holds more than one of their paints.
   * Its geometry (clusters, operations, advances) is that of the one text,
   * never shaped or measured apart; each span is the stretch of it that
   * takes one run's paint. A cluster belongs to the span that holds its
   * first character (a ligature of two paints takes the first), and a span
   * names its clusters by their indices in `clusters` (`start` to `end`,
   * exclusive; the spans' together are all of them, in order): ownership
   * never depends on source offsets, which a continuation rebases.
   *
   * `intervals` are the stretches along the line the span's clusters stand
   * in, from `bounds.xPt`; all spans' together tile the piece, and
   * `decorations` and `highlightFragments` hold every span's over them.
   *
   * `color`, `highlight` and `background` are not read for such a piece;
   * paint fills its operations as paint-span-draws.ts paintSpanDraws reads
   * them off the placement it is given. */
  readonly paintSpans?: readonly Readonly<{
    clusters: Readonly<{ start: number; end: number }>;
    /** The first of the source runs whose paint this is. */
    sourceRunIndex: number;
    color: TextColorPolicy;
    /** The highlight, else the run shading, behind the span's text. */
    background?: string;
    intervals: readonly Readonly<{ fromPt: number; toPt: number }>[];
  }>[];
  /** The route the text was measured through; paint applies its shorthand
   * and its language ({@link CanvasFontRoute.lang}, §17.3.2.20 w:lang). */
  readonly fontRoute: CanvasFontRoute;
  readonly fontSizePt: number;
  readonly fontWeight: number;
  readonly fontStyle: 'normal' | 'italic';
  readonly direction: TextDirection;
  readonly writingMode?: WritingMode;
  readonly characterSpacingPt?: number;
  readonly characterScale?: number;
  readonly fitText?: Readonly<{ regionIndex: number; perGapPt: number; trailingPadPt: number }>;
  readonly kerning?: boolean;
  readonly positionPt?: number;
  readonly verticalAlign?: 'super' | 'sub';
  readonly tateChuYoko?: boolean;
  readonly tateChuYokoCompress?: boolean;
  /** A piece of a ruby base (§17.3.3.25): every piece of the cell carries
   * it, whether or not a guide could be shaped; the first piece also carries
   * the guide in `ruby`. */
  readonly rubyBasePiece?: true;
  readonly ruby?: Readonly<{
    text: string;
    advancePt: number;
    authored: Readonly<{
      align?: string;
      baseFontSizePt?: number;
      raisePt?: number;
      language?: string;
    }>;
    readonly paintOps: readonly RetainedGlyphPaintOperation[];
  }>;
  readonly emphasisMark?: string;
  readonly emphasis?: Readonly<{
    authored: string;
    /** Selected authored mark glyphs, one per non-space source cluster. */
    glyphs?: readonly RetainedGlyphPaintOperation[];
    /** Authoritative outline paths remain representable when supplied by a font service. */
    paths?: readonly RetainedMarkPath[];
  }>;
  readonly highlight?: string;
  readonly highlightFragments?: readonly Readonly<{ rect: LayoutRect; color: string }>[];
  readonly background?: string;
  /** Justification width owned after this visual fragment. */
  readonly ownedTrailingSlackPt?: number;
  readonly runBorder?: RetainedRunBorderFacts;
  readonly runBorderFragments?: readonly BorderSegment[];
  readonly revision?: Readonly<{ kind: string; author?: string }>;
  readonly typography?: RetainedRunTypographyFacts;
  readonly textEffects?: RetainedTextEffects;
  readonly unsupportedGeometry?: readonly (
    | 'underline'
    | 'strikethrough'
    | 'double-strikethrough'
    | 'emphasis'
  )[];
  readonly decorations: readonly TextDecorationLayout[];
  /** Resolved ECMA-376 §17.16.22/§17.16.23 external or bookmark target. */
  readonly hyperlink?: HyperlinkTarget;
}

export interface TabPlacement {
  readonly kind: 'tab';
  readonly range: TextRange;
  /** Parsed run occurrence of the tab character, for readers that address
   * content by source run (comment ranges). */
  readonly sourceRunIndex?: number;
  readonly bounds?: LayoutRect;
  readonly advancePt: number;
  readonly leader: 'none' | 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot';
  /** Repeated through the tab during acquisition, in the coordinates of this
   * line; paint never measures. */
  readonly leaderGlyphs?: readonly RetainedGlyphPaintOperation[];
  /** WORD_TAB_LEADER_GRID: the glyph to repeat, and the advance at whole numbers
   * of which, from the page edge, it stands. Cells keep their blocks in cell
   * coordinates, so `leaderGlyphs` counts from the cell there, and paint
   * repeats the glyph from the page edge instead. */
  readonly leaderGrid?: Readonly<{ advancePt: number; glyph: RetainedGlyphPaintOperation }>;
  /** Run formatting applies to the tab character itself (§17.3.1.37). */
  readonly decorations?: readonly TextDecorationLayout[];
}

export interface AnchorHostPlacement {
  /** A suppressed automatic note mark still anchors its note to this line. */
  readonly noteReference?: TextPlacement['noteReference'];
  readonly kind: 'anchor-host';
  readonly range: TextRange;
  readonly bounds: LayoutRect;
  readonly baselinePt: number;
  readonly sourceMetrics?: Readonly<{ ascentPt: number; descentPt: number }>;
  readonly anchorOccurrenceId?: string;
}

export type InlineResourceKind = 'image' | 'chart' | 'math' | 'picture-bullet';
export type PaintResourceKind = InlineResourceKind;

export type PaintResourceDescriptorKind = InlineResourceKind;

export type ImagePaintResourceDescriptor = Readonly<{
  kind: 'image' | 'picture-bullet';
  resourceKey: string;
  /** Authored image traversal order, retained across registry key sorting so
   * path-keyed decode deduplication preserves the first document occurrence. */
  documentOrder?: number;
  partPath: string;
  mimeType: string;
  intrinsicSize: Readonly<{ widthPt: number; heightPt: number }>;
  svgImagePath?: string;
  srcRect?: Readonly<{ l: number; t: number; r: number; b: number }>;
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  alpha?: number;
  colorReplaceFrom?: string;
  duotone?: DeepReadonly<Duotone>;
  /** Part 4 §19.1.2.21: clr1 replaces black, clr2 replaces coloured pixels. */
  vmlStrokePattern?: DeepReadonly<Duotone>;
  vmlFill?: DeepReadonly<Extract<import('../types.js').ShapeFill, { fillType: 'image' }>['vml']>;
  /** ECMA-376 §20.1.8.58 DrawingML tile of a shape picture fill, resolved
   * with the decoded image into a repeating brush registered against the
   * painted bounds (independent of `intrinsicSize`). */
  tile?: DeepReadonly<import('@silurus/ooxml-core').TileInfo>;
  blipEffects?: DeepReadonly<import('@silurus/ooxml-core').BlipEffect[]>;
  /** The geometry of `pic:spPr` that cuts the picture; absent for its box. */
  geometry?: import('@silurus/ooxml-core').DrawingMLShapeGeometry;
  /** `pic:spPr/a:ln`, painted outside the picture. */
  outline?: DeepReadonly<Stroke>;
  /** Host shape orientation for CT_Blip effects on a shape blip fill
   * (§20.1.8.45/.49 rotWithShape): the fill paints inside the rotated shape,
   * so the image itself carries no rotation but its page-fixed effects must
   * still be evaluated against the host's rotation and flips. */
  effectHost?: Readonly<{
    rotation?: number; flipH?: boolean; flipV?: boolean;
    /** Stretched fill insets (§20.1.8.56): with srcRect they define the full
     * source frame the chain's EMU measurements are evaluated on. */
    fillRect?: Readonly<{ l?: number; t?: number; r?: number; b?: number }>;
    /** A tiled fill samples its source at the fill DPI (§20.1.8.58). */
    tileDpi?: number;
  }>;
}>;

export type ChartPaintResourceDescriptor = Readonly<{
  kind: 'chart';
  resourceKey: string;
  intrinsicSize: Readonly<{ widthPt: number; heightPt: number }>;
  model: DeepReadonly<ChartModel>;
}>;

export type MathPaintResourceDescriptor = Readonly<{
  kind: 'math';
  resourceKey: string;
}>;

export type PaintResourceDescriptor =
  | ImagePaintResourceDescriptor
  | ChartPaintResourceDescriptor
  | MathPaintResourceDescriptor;

export interface PaintResourceRegistry {
  readonly keys: readonly string[];
  readonly descriptors: readonly DeepReadonly<PaintResourceDescriptor>[];
  resolve<K extends PaintResourceDescriptorKind>(
    resourceKey: string,
    expectedKind: K,
  ): DeepReadonly<Extract<PaintResourceDescriptor, { kind: K }>>;
}

export interface ResourcePlacement {
  readonly kind: 'resource';
  readonly range: TextRange;
  /** Parsed run occurrence retained for element-context source locators. */
  readonly sourceRunIndex?: number;
  readonly resourceKey: string;
  readonly resourceKind: InlineResourceKind;
  /** A hidden numbering picture label: geometry only, never painted. */
  readonly hidden?: true;
  /** Keep a non-text graphic upright after the enclosing section-logical frame
   * is rotated into a vertical physical page. Absent means flow-relative. */
  readonly orientation?: UprightResourceOrientation;
  readonly bounds: LayoutRect;
  /** WORD_INLINE_ROTATED_PICTURE_LINE_CLIP: top and bottom of the owning line
   * box relative to `bounds.yPt`; paint clips the resource to that horizontal
   * band (not horizontally). Relative, so translating `bounds` moves it. */
  readonly lineClip?: Readonly<{ topPt: number; bottomPt: number }>;
  /** Clockwise turn (degrees) the resource paints with about the centre of
   * `bounds` (its a:xfrm rot). `bounds` stays the authored paint box; hit
   * testing and element bounds use its turned, line-clipped outline
   * (`resourcePlacementOutline` in resource-outline.ts). */
  readonly rotationDeg?: number;
  /** WORD_CELL_CONTENT_CLIP: a VML picture, painted outside its table cell's
   * content clip. */
  readonly escapesCellClip?: true;
  readonly advancePt: number;
}

/** One raster-backed paint occurrence projected onto its final physical-page
 * axes. The source descriptor supplies bytes/effects; these retained dimensions
 * alone own display-resolution decode demand. */
export interface RasterPaintOccurrence {
  readonly resourceKey: string;
  readonly resourceKind: 'image' | 'chart' | 'picture-bullet';
  readonly widthPt: number;
  readonly heightPt: number;
}

export interface DrawingPlacement {
  readonly kind: 'drawing';
  readonly range: TextRange;
  readonly drawingId: LayoutNodeId;
  /** Parsed run occurrence of an inline drawing (shape or unavailable
   * picture placeholder) laid out on this line. The line owns that drawing:
   * a paragraph fragment acquires it from the lines it keeps. Absent on the
   * placements of drawings that are not line content. */
  readonly sourceRunIndex?: number;
  readonly bounds: LayoutRect;
  /** An unavailable picture's placeholder clipped to its line like the
   * picture (ResourcePlacement.lineClip): top and bottom of the line box
   * relative to `bounds.yPt`. */
  readonly lineClip?: Readonly<{ topPt: number; bottomPt: number }>;
  /** WORD_CELL_CONTENT_CLIP: the placeholder of a VML picture escapes the cell
   * content clip like that picture; WORD_VML_HORIZONTAL_RULE_LINE: so does a
   * horizontal rule, which overflows its cell. */
  readonly escapesCellClip?: true;
  readonly advancePt: number;
}

export type ParagraphPlacement =
  | TextPlacement
  | TabPlacement
  | AnchorHostPlacement
  | ResourcePlacement
  | DrawingPlacement;

/** One physical line for spacing, pagination, counters and source ownership.
 * Overlays/hit testing use placements, never the bounding rectangle spanning
 * the excluded area between disjoint gaps. */
export interface LineLayout {
  /** Disjoint float gaps retained only as horizontal shading allocations. */
  readonly wrapFragments?: readonly LayoutRect[];
  /** Occupied float gap, independent of alignment/text ink. Paint uses this
   * retained allocation for paragraph shading without filling the obstacle. */
  readonly wrapBounds?: LayoutRect;
  readonly range: TextRange;
  readonly bounds: LayoutRect;
  readonly baselinePt: number;
  readonly advancePt: number;
  /** Trailing grid leading eligible for page-edge admission. Only whitelisted
   * line content can use it, at unreserved body boundaries.
   * Placement and paint always retain the full advance. */
  readonly gridAfterLeadingPt?: number;
  /** Trailing part of the advance that a page or column bottom may cut
   * (LIBREOFFICE_PROPORTIONAL_LINE_PAGE_FIT: a producer's proportional extra
   * space below the natural line; WORD_AUTO_MULTIPLE_LINE_PAGE_FIT: an
   * automatic multiple's extra space below the single line). Placement and
   * paint keep the full advance. */
  readonly pageEdgeOverhangPt?: number;
  /** WORD_AUTO_MULTIPLE_LINE_PAGE_FIT: `pageEdgeOverhangPt` applies only at
   * the body bottom, physical or raised by the footer, without a footnote
   * area, existing or brought by the fragment. */
  readonly pageEdgeOverhangNoteFreeBottomOnly?: true;
  /** Width that justification (ECMA-376 §17.18.44 both/distribute, the
   * kashida types, thaiDistribute) added to the line beyond its natural
   * advances and seams; the natural automatic East Asian gaps stay natural.
   * Absent when nothing was added (a compressed line records nothing). Read
   * only to recover a line's natural length, never by placement or paint. */
  readonly justificationExpansionPt?: number;
  readonly placements: readonly ParagraphPlacement[];
  /** §17.18.84 bar-tab vertical rules acquired independently of tab advances. */
  readonly barTabRules?: readonly BorderSegment[];
}

export type InlineResourceLayout = Readonly<{
  kind: InlineResourceKind;
  resourceKey: string;
  intrinsicSize: Readonly<{ widthPt: number; heightPt: number }>;
}>;

export interface BorderSegment {
  readonly edge?: 'top' | 'right' | 'bottom' | 'left' | 'between';
  readonly from: PointPt;
  readonly to: PointPt;
  readonly color: string;
  readonly widthPt: number;
  /** Exact authored ST_Border token. Kept independently of paint normalization. */
  readonly authoredStyle: string;
  readonly style: 'solid' | 'double' | 'compound' | 'dotted' | 'dashed' | 'wavy';
  /** Final ST_Border cadence in point-space; empty for continuous/double rails. */
  readonly dashPatternPt?: readonly number[];
  /** Whole thickness of a paragraph border whose double or compound pattern
   * is wider than `widthPt` (WORD_PARAGRAPH_BORDER_FLOW_RESERVATION): flow
   * reserves it for top, between and bottom edges, and a side band lies
   * outside the box edge. Paint fills this band, centred on the segment,
   * instead of a pattern of total span `widthPt`. */
  readonly paragraphBandPt?: number;
  /** The lines of a thin/thick border that fill `paragraphBandPt` and the
   * gaps between them, line first, from the top or the left
   * (WORD_COMPOUND_BORDER_LINES). Without it the authored token gives paint
   * the relative widths. */
  readonly compoundLinesPt?: readonly number[];
  /** A paragraph wave border (`wordParagraphWaveBorder`): `rows` hairline
   * zigzags of `hairlinePt` filling a band of `bandPt` centred on the
   * segment, in place of a stroke of `widthPt`. */
  readonly wave?: Readonly<{ bandPt: number; rows: 1 | 2; hairlinePt: number }>;
}

export type FillPaint = Readonly<{ color: string }>;

export interface WrapExclusion {
  readonly id: string;
  readonly wrap: 'square' | 'tight' | 'through' | 'topAndBottom';
  readonly wrapSide?: 'bothSides' | 'left' | 'right' | 'largest';
  readonly bounds: LayoutRect;
  readonly polygon: readonly PointPt[];
  readonly anchorOccurrenceId?: string;
  readonly verticalOwnership?: 'page' | 'host';
  /** WORD_MODE14_TIGHT_ANCHOR_LINE_REWRAP: the anchor line starting at this
   * top does not wrap around its own object. Paragraph-local; the registry
   * entry seen by other paragraphs carries the full exclusion. */
  readonly anchorLineExemptTopPt?: number;
  /** WORD_MODE14_TIGHT_ANCHOR_TOP_TOUCH: a line starting at or below this Y
   * whose bottom lies exactly on this polygon's top wraps around it. Set only
   * on carried later anchors. */
  readonly topEdgeInclusiveFromYPt?: number;
  /** The drawing is wrapTight in a compatibility-mode-14 document; read by
   * WORD_MODE14_TIGHT_ANCHOR_TOP_TOUCH when pagination carries it. */
  readonly wordMode14TightAnchor?: boolean;
  /** `word-vertical-section-upright-block-table`: a line band that ends
   * exactly at this exclusion's block start wraps around it too. */
  readonly bandStartInclusive?: true;
  /** `word-vertical-section-upright-block-table`: a free gap of a line band
   * that this exclusion bounds on either side (the room below or above an
   * upright table, up to the column's edge or another exclusion) holds text
   * only when it is at least this wide. */
  readonly leastBoundedGapPt?: number;
  /** The frame of a drop cap (§17.3.1.11 w:dropCap): its edges bound strips
   * like those of a drawing (`word-keep-lines-picture-strips`). */
  readonly dropCap?: true;
}

/** @internal Occurrence-keyed DrawingML object bounds for §20.4.2.3.
 * Kept separate from text-wrap exclusions because wrapNone objects still
 * participate in object-to-object collision avoidance. */
export interface DrawingMLCollisionEntryPt {
  readonly occurrenceId: string;
  readonly bounds: LayoutRect;
  readonly horizontalOwnership: 'page' | 'host';
  readonly verticalOwnership: 'page' | 'host';
  /** Authored wp:anchor z-order, when the collision came from a retained
   * DrawingML anchor rather than a legacy compatibility float. */
  readonly relativeHeight?: number;
}

export interface ParagraphFlowEvent {
  readonly kind: 'break';
  readonly breakKind: 'line' | 'page' | 'column';
  readonly offset: number;
}

export interface ParagraphMarkLayout {
  readonly hidden: boolean;
  readonly wrapBounds?: LayoutRect;
  readonly bounds: LayoutRect;
  /** LineLayout.pageEdgeOverhangPt of the empty paragraph's mark line. */
  readonly pageEdgeOverhangPt?: number;
}

export interface LineNumberPaintOperation {
  readonly kind: 'text';
  readonly text: string;
  readonly origin: PointPt;
  readonly font: string;
  readonly color: string;
  readonly textAlign: 'right';
}

/** Markup-view tracked-change margin bar (`word-track-change-bar`): a
 * rule in the page margin beside a line that contains revision content, in
 * physical page points. Attached only to markup-variant layouts; paint reads
 * bounds only. */
export interface ChangeBarLayout {
  readonly bounds: LayoutRect;
}

/** ECMA-376 §17.6.8 retained line counter and its optional paint operation. */
export interface LineNumberLayout {
  readonly lineIndex: number;
  readonly counterValue: number;
  readonly bounds: LayoutRect;
  readonly paintOps: readonly LineNumberPaintOperation[];
}

export interface ParagraphSpacingLayout {
  readonly beforePt: number;
  readonly afterPt: number;
  /** The parts of `beforePt` and `afterPt` that a cell paragraph's top and
   * bottom border reserve (WORD_PARAGRAPH_BORDER_FLOW_RESERVATION). They are
   * inside the paragraph's own line geometry and take no part in the gap to
   * its neighbours (paragraph-spacing.ts authoredParagraphSpacing). */
  readonly borderBeforePt?: number;
  readonly borderAfterPt?: number;
}

export interface ParagraphLayout extends LayoutNodeBase {
  readonly kind: 'paragraph';
  /** Set on a paragraph painted through a vertical-lr (tbLrV) section frame.
   * That frame is a reflection (physical x = logical y), so each line's
   * content is reflected across its own block band (bounds.yPt …
   * bounds.yPt + bounds.heightPt) before the frame applies: glyphs, inline
   * objects, decorations, ruby and emphasis then keep the arrangement of a
   * tbRl line strip while the strips advance left to right
   * (`word-section-tblrv-line-strip`). */
  readonly lineFrame?: 'block-reflected';
  /** Source `w14:paraId`; identity only, never interpreted by layout or paint. */
  readonly paragraphId?: string;
  readonly styleId?: string | null;
  /**
   * ECMA-376 §17.13.6.2 bookmark starts owned by this retained paragraph
   * fragment. The parser currently preserves paragraph ownership rather than
   * an inline character offset, so only the first page slice carries them.
   */
  readonly bookmarkStarts?: readonly string[];
  readonly spacing: ParagraphSpacingLayout;
  readonly contextualSpacing: boolean;
  /** Present when the paragraph was acquired under a document whose spacing
   * adds instead of folding to the maximum (WORD_FIXED_PARAGRAPH_SPACING_ADDITIVE_GAP),
   * so retained folds such as table cells need no compatibility profile. */
  readonly additiveParagraphGap?: true;
  readonly lines: readonly LineLayout[];
  /** Note-flow acquisition retains source boundaries so another column can
   * shape the unconsumed suffix at its own width through the same paragraph engine. */
  readonly noteLineEndBoundaries?: readonly LineBoundary[];
  readonly noteSourceStart?: ParagraphFragmentCursor;
  /** A footnote paragraph that switches §17.3.1.44 widow control off. */
  readonly noteWidowControlOff?: true;
  readonly borders: readonly BorderSegment[];
  readonly shading?: FillPaint;
  readonly resources: readonly InlineResourceLayout[];
  readonly drawings: readonly DrawingLayout[];
  readonly textBoxes: readonly TextBoxLayout[];
  readonly events: readonly ParagraphFlowEvent[];
  readonly exclusions: readonly WrapExclusion[];
  /** @internal Union of layoutInCell drawing frames owned by this fragment. */
  readonly cellContainmentBounds?: LayoutRect;
  /** @internal */
  readonly anchorCollisions?: readonly DrawingMLCollisionEntryPt[];
  readonly anchorFrames?: readonly AnchorFrameResult[];
  /** @internal A header/footer story frame placed by a page or margin
   * vertical anchor (§17.3.1.11). It is stated in story coordinates through
   * the inverse of the story's band, but it is not story flow: it neither
   * extends nor positions the story's flow extent. */
  readonly pagePlacedStoryFrame?: true;
  readonly paragraphMark?: ParagraphMarkLayout;
  readonly lineNumbers?: readonly LineNumberLayout[];
  readonly continuation?: Readonly<{
    lineStart: number;
    lineEnd: number;
    continuesFromPrevious: boolean;
    continuesOnNext: boolean;
  }>;
}

export type ResolvedBorderSegment = BorderSegment;

/** An end of a {@link TableRuleRailLayout}: at `pt`, or at the outside of line
 * `rail` of the crossing rule centred on `pt`. */
export interface TableRuleRailEnd {
  readonly pt: number;
  readonly rail?: number;
  /** The crossing rule's lines are mirrored. */
  readonly mirrored?: true;
}

/** One line of a table rule of several lines, between two junctions. Lines
 * are counted from the top or the left. */
export interface TableRuleRailLayout {
  readonly horizontal: boolean;
  /** Centre line of the whole rule. */
  readonly acrossPt: number;
  readonly rail: number;
  /** The rule's lines run from the authored last to the first one. */
  readonly mirrored?: true;
  readonly start: TableRuleRailEnd;
  readonly end: TableRuleRailEnd;
}

/** Equal table rules of several lines that meet, painted in place of their
 * segments. Layout owns the joints (table-rule-rails.ts); paint owns only the
 * device-pixel projection. */
export interface JoinedTableRulesLayout {
  readonly border: Pick<BorderSegment, 'authoredStyle' | 'color' | 'widthPt' | 'style'>;
  readonly rails: readonly TableRuleRailLayout[];
  readonly segmentIndexes: readonly number[];
}

export interface TableCellBlockLayout {
  readonly layout: ParagraphLayout | TableLayout;
  /** Final block origin from the cell border-box top. */
  readonly offsetPt: number;
  readonly advancePt: number;
  /** WORD_NESTED_TABLE_CELL_CLIP: the clip of a nested table that its cell
   * cuts, relative to the cell's flowBounds origin; absent where it does not. */
  readonly cellClipBounds?: LayoutRect;
}

/** ECMA-376 §17.4.72 rotated cell text, expressed with the DrawingML text-box
 * vertical modes that share its paint semantics: `vert` (§17.18.93 tbRl),
 * `vert270` (btLr) and `eaVert` (tbRlV, East Asian glyphs upright). */
export type TableCellVerticalMode = 'vert' | 'vert270' | 'eaVert';

export interface TableCellVerticalTextLayout {
  readonly mode: TableCellVerticalMode;
  /** Maps the cell's local horizontal content frame (origin at the start of
   * the first line, x along the line, y across lines) to table points. */
  readonly transform: Matrix2DData;
}

export interface TableCellLayout extends LayoutNodeBase {
  readonly kind: 'table-cell';
  readonly contentBounds: LayoutRect;
  readonly verticalMerge: 'none' | 'restart' | 'continue';
  /** A paint role of a `continue` cell that owns its painted region: a
   * page-local merge continuation (table-pagination.ts) or a projected empty
   * owner (table.ts gridMergeRole). The source w:vMerge value is unchanged
   * and the cell's content stays suppressed. */
  readonly visualMergeOwnership?: 'continuation';
  readonly vAlign: 'top' | 'center' | 'bottom';
  readonly background?: FillPaint;
  readonly blocks: readonly TableCellBlockLayout[];
  /** WORD_CELL_CONTENT_CLIP: the box that clips the cell's own paragraphs
   * (nested tables, anchored drawings and VML pictures are outside it).
   * Absent for rotated cells, which clip all their blocks to the cell, and for
   * suppressed merge continuations. */
  readonly contentClipBounds?: LayoutRect;
  /** How far `contentBounds.yPt`, where the cell's blocks start, lies below
   * the cell content top (below the top rule and margin): a centered or
   * bottom vAlign (§17.4.84) or ink above the first block moved the blocks
   * down. Absent when 0 and for rotated cells. */
  readonly blockShiftPt?: number;
  /** Present for rotated cell text: blocks are in the local frame. */
  readonly verticalText?: TableCellVerticalTextLayout;
}

export interface TableRowLayout extends LayoutNodeBase {
  readonly kind: 'table-row';
  readonly cells: readonly TableCellLayout[];
  /** Resolved row track height. Kept explicit while the A5 page-slice adapter
   * still consumes the historical row-height projection. */
  readonly heightPt: number;
  readonly contentHeightPt: number;
  readonly repeatedHeader?: boolean;
  /** What the row needs below its advance where a fragment of the table ends
   * after it (its bottom rule, the outer cell spacing), for the balance of
   * columns; absent when none. */
  readonly closingRulePt?: number;
  /** What the row needs above its advance where a fragment of a table with
   * cell spacing starts with it; absent without cell spacing. */
  readonly openingSpacingPt?: number;
  /** {@link TableRowLayoutInput.keepNext}, for the balance of columns. */
  readonly keepNext?: true;
}

export interface TableLayout extends LayoutNodeBase {
  readonly kind: 'table';
  readonly columnWidthsPt: readonly number[];
  readonly rows: readonly TableRowLayout[];
  readonly borders: readonly ResolvedBorderSegment[];
  readonly joinedRules?: readonly JoinedTableRulesLayout[];
  /** Clip for the table's own border pass when it differs from `clipBounds`:
   * a page-end-clipped fragment keeps its edge-centred side strokes whole
   * while content stays under `clipBounds`. */
  readonly borderClipBounds?: LayoutRect;
  readonly floatingTables?: readonly FloatingTablePlacementLayout[];
  readonly resolvedFloatingTables?: readonly ResolvedFloatingTablePlacementLayout[];
  /** Point space already owned by `resolvedFloatingTables`; occurrence projection
   * must not translate those final frames a second time. */
  readonly resolvedFloatingTableCoordinateSpace?: FloatRegistryCoordinateSpace;
  /** @internal Cell-owner host (table-owner-runs.ts): a frame-placed
   * owner of source rows of a body, header or footer root table, never a
   * §17.4.57 positioned table. */
  readonly cellOwnerHost?: true;
  /** @internal Axes of a header/footer story-root cell-owner host already in
   * page coordinates (a page/margin frame result). Like a page-owned anchor
   * layer, story band and occurrence translation leave those axes in place. */
  readonly ownerHostPageAxes?: Readonly<{ horizontal: boolean; vertical: boolean }>;
  /** @internal A positioned table (§17.4.57) of a header or footer root, in
   * its story's coordinates (WORD_HEADER_FOOTER_POSITIONED_TABLE). It is not
   * story flow. `exclusionBounds` is its box with the distances from text;
   * body text of the page keeps clear of it. */
  readonly storyPositioned?: Readonly<{ exclusionBounds: LayoutRect; overlap: 'never' | 'overlap' }>;
}

/**
 * Page-local ownership of an out-of-flow nested table. Absolute page/margin
 * coordinates remain unresolved here; the wrapper retains the anchor fragment
 * bounds needed by the later placement stage and reuses the acquired child.
 */
export interface FloatingTablePlacementLayout {
  readonly kind: 'floating-table-placement';
  readonly occurrenceId: string;
  readonly ownership: 'source' | 'repeated-header';
  readonly physicalPageIndex: number;
  readonly displayPageNumber: number;
  readonly hostCellId: LayoutNodeId;
  readonly sourceBlockIndex: number;
  readonly anchorBlockIndex: number;
  readonly tableId: LayoutNodeId;
  readonly overlap: 'never' | 'overlap';
  readonly positioning: FloatingTablePositionInput;
  readonly acquiredTextOffsetPt?: Readonly<{ xPt: number; yPt: number }>;
  /** Final host-cell text column, distinct from the paragraph's vertical anchor. */
  readonly columnBounds?: LayoutRect;
  readonly anchorBounds: LayoutRect;
  readonly child: TableLayout;
}

/** Explicit point-space anchor frames supplied at the page/column adapter. */
export interface FloatingTableReferenceFramesPt {
  readonly page: LayoutRect;
  readonly margin: LayoutRect;
  readonly text: LayoutRect;
}

interface FloatRegistryEntryCorePt {
  /** Cell-start grid frame: its wrap moves flow, not an empty carrier's
   * paragraph-relative drawing insertion reference. */
  readonly paragraphAnchorReference?: 'unwrapped-empty-carrier';
  readonly occurrenceId: string;
  readonly paragraphId: number;
  readonly bounds: LayoutRect;
  readonly exclusionBounds: LayoutRect;
  /** DrawingML collision-axis ownership; present for parser-owned shapes. */
  readonly horizontalOwnership?: 'page' | 'host';
  readonly verticalOwnership?: 'page' | 'host';
  /** Stable retained-graph identity for exclusions owned by an accepted occurrence. */
  readonly exclusionId?: string;
  /** Parser-authored DrawingML wrap facts. Ordinary tables/frames omit these
   * and retain their established square exclusion semantics. */
  readonly wrap?: WrapExclusion['wrap'];
  readonly wrapSide?: string | null;
  readonly wrapDistances?: Readonly<{
    topPt: number;
    rightPt: number;
    bottomPt: number;
    leftPt: number;
  }>;
  readonly wrapPolygon?: readonly PointPt[];
  /** See WrapExclusion.topEdgeInclusiveFromYPt. */
  readonly topEdgeInclusiveFromYPt?: number;
  /** See WrapExclusion.anchorLineExemptTopPt. */
  readonly anchorLineExemptTopPt?: number;
}

/** Point-space snapshot used while final table-fragment float placement is
 * probed. A table entry must retain its §17.4.56 fact because a blocker-side
 * `never` constrains tables placed later in source order. */
export type FloatRegistryEntryPt =
  | Readonly<FloatRegistryEntryCorePt & {
      readonly kind: 'table';
      readonly overlap: 'never' | 'overlap';
    }>
  | Readonly<FloatRegistryEntryCorePt & {
      readonly kind: 'shape';
    }>
  | Readonly<FloatRegistryEntryCorePt & {
      readonly kind: 'frame';
      /** §17.18.104 framePr wrap projected by `frameWrapExclusionMode`.
       * Body paragraph frames and cell-owner row hosts always state it;
       * absent projects square. */
      readonly exclusionMode?: 'square' | 'topAndBottom';
      /** Body source index of a paragraph frame with a w:wrap other than
       * none, which a tblOverlap="never" table after it in the body avoids
       * (`word-never-table-page-displacement`). */
      readonly avoidedByTablesAfter?: number;
      /** WrapExclusion.dropCap. */
      readonly dropCap?: true;
    }>;

export type FloatRegistryCoordinateSpace = Exclude<
  LayoutCoordinateSpace,
  'column-local-logical'
>;

export interface FloatRegistrySnapshotPt {
  readonly coordinateSpace: FloatRegistryCoordinateSpace;
  readonly flowDomainId: string;
  readonly entries: readonly FloatRegistryEntryPt[];
  readonly nextParagraphId: number;
}

/** @internal Transaction-local delta. Cloned deltas intentionally lose lineage
 * and therefore cannot be committed. */
export interface FloatRegistryDeltaPt {
  readonly coordinateSpace: FloatRegistryCoordinateSpace;
  readonly flowDomainId: string;
  /** Exact immutable snapshot lineage; registry deltas never cross a clone boundary. */
  readonly baseEntries: FloatRegistrySnapshotPt['entries'];
  readonly baseNextParagraphId: number;
  readonly nextParagraphId: number;
  readonly entries: readonly FloatRegistryEntryPt[];
}

/** Accepted DrawingML object bounds in source-acceptance order.
 * Unlike the text float registry, this registry is never populated by page
 * prescan because §20.4.2.3 collision authority begins at source acceptance. */
export interface DrawingMLCollisionRegistrySnapshotPt {
  readonly coordinateSpace: FloatRegistryCoordinateSpace;
  readonly flowDomainId: string;
  readonly entries: readonly DrawingMLCollisionEntryPt[];
}

/** @internal Transaction-local delta. Cloned deltas intentionally lose lineage
 * and therefore cannot be committed. */
export interface DrawingMLCollisionRegistryDeltaPt {
  readonly coordinateSpace: FloatRegistryCoordinateSpace;
  readonly flowDomainId: string;
  /** Exact immutable snapshot lineage; registry deltas never cross a clone boundary. */
  readonly baseEntries: DrawingMLCollisionRegistrySnapshotPt['entries'];
  readonly baseEntryCount: number;
  readonly entries: readonly DrawingMLCollisionEntryPt[];
}

/** Page-local registries committed together after one body candidate is accepted.
 * The shared occurrence ID is a join key, not duplicate geometry authority. */
export interface BodyFlowRegistrySnapshotPt {
  readonly floats: FloatRegistrySnapshotPt;
  readonly drawingCollisions: DrawingMLCollisionRegistrySnapshotPt;
}

export interface BodyFlowRegistryDeltaPt {
  readonly floats?: FloatRegistryDeltaPt;
  readonly drawingCollisions?: DrawingMLCollisionRegistryDeltaPt;
}

/** Paint-ready result of resolving a page-local floating-table occurrence. */
export interface ResolvedFloatingTablePlacementLayout {
  readonly kind: 'resolved-floating-table-placement';
  readonly occurrenceId: string;
  readonly xPt: number;
  readonly yPt: number;
  readonly bounds: LayoutRect;
  readonly exclusionBounds: LayoutRect;
  readonly overlap: 'never' | 'overlap';
  readonly child: TableLayout;
  readonly source: FloatingTablePlacementLayout;
}

export interface TextBoxLayout extends LayoutNodeBase {
  readonly kind: 'textbox';
  readonly clipRects?: readonly LayoutRect[];
  readonly story: StoryLayout;
  /** DrawingML fontRef color inherited by runs without an explicit w:color. */
  readonly defaultTextColor?: string;
  /** Acquisition-local story coordinates to the containing page/shape frame. */
  readonly transform: Matrix2DData;
  readonly writingMode: WritingMode;
  readonly verticalMode?: 'vert' | 'vert270' | 'eaVert' | 'mongolianVert';
  readonly contentBounds?: LayoutRect;
  readonly insets: Readonly<{ topPt: number; rightPt: number; bottomPt: number; leftPt: number }>;
}

/** Parser-owned placeholder for schema-permitted CT_TxbxContent members that
 * are not yet layout-capable. The structural path keeps their authored order
 * observable without widening the public ShapeRun contract. */
export interface ParsedUnsupportedTextBoxBlock {
  readonly type: 'unsupportedTextBoxBlock';
  readonly qName: string;
  readonly sourcePath: readonly number[];
}

export type StoryBlockInput = FlowBlockInput | ParsedUnsupportedTextBoxBlock;

export interface StoryLayoutInput {
  readonly source: SourceRef;
  readonly container: FlowContainer;
  readonly blocks: readonly StoryBlockInput[];
}

export interface StoryLayout {
  readonly story: SourceRef['story'];
  readonly flowBounds: LayoutRect;
  readonly inkBounds: LayoutRect;
  readonly clipBounds?: LayoutRect;
  readonly blocks: readonly PaintNode[];
  readonly advancePt: number;
  readonly diagnostics: readonly LayoutDiagnostic[];
  /** @internal The story holds content only a page position places — a
   * page- or margin-anchored header/footer root cell-owner host
   * (table-owner-runs.ts), a page- or margin-anchored header/footer frame
   * paragraph laid out with its wrap,
   * §17.4.57 positioned tables of its tables, or a
   * text box whose story holds such content — so its geometry depends on the
   * placement its composer gives it
   * (`StoryLayoutAcquisitionInput.bandTranslationPt` / `pageFrames`). */
  readonly bandDependent?: true;
  /** @internal The story holds a header/footer frame paragraph placed by a
   * page or margin anchor (`pagePlacedStoryFrame`), or a positioned root table
   * whose place depends on the page (WORD_HEADER_FOOTER_POSITIONED_TABLE); a
   * footer then takes its band from its layout without them (body-paginator.ts
   * layoutBandStory, WORD_FOOTER_PAGE_FRAME_FIXED_BAND). */
  readonly pagePlacedFrames?: true;
  /** @internal The text of this header or footer wraps around a drawing placed
   * on the page (WORD_HEADER_ANCHOR_WRAP). */
  readonly pagePlacedDrawings?: true;
  /** @internal The layout serves every page that shows this content: the story
   * that it was laid out for. The page gives its blocks their ids
   * (shared-page-story.ts pageStoryOccurrence). */
  readonly sharedSource?: SourceRef;
}

/** Page-owned occurrence of one reserved separator story: the separator or
 * continuation separator leading a page's note band
 * (ECMA-376 §17.11.23 / §17.11.1), or the continuation notice ending a page on
 * which a note continues (§17.18.33). The canonical reserved source is shared
 * by every occurrence; geometry belongs to this destination page. */
export interface NoteSeparatorLayout {
  readonly role: 'separator' | 'continuationSeparator' | 'continuationNotice';
  readonly source: SourceRef;
  readonly flowBounds: LayoutRect;
  readonly advancePt: number;
  /** The story's acquired paragraph; it paints its own decorations only. */
  readonly paragraph?: ParagraphLayout;
  /** The story's later paragraphs, after {@link paragraph}, in order. */
  readonly followingParagraphs?: readonly ParagraphLayout[];
  /** Ink of the U+0003/U+0004 control, emitted only here. */
  readonly rule?: Readonly<{
    mark: 'short' | 'full';
    source: SourceRef;
    segment: BorderSegment;
  }>;
}

export interface NoteLayout extends LayoutNodeBase {
  /** One page-wide area: a common reserve and this column chunk's top offset. */
  readonly pageArea?: Readonly<{ heightPt: number; offsetPt: number }>;
  /** Acquisition origin for reusing equal-width shaped suffixes. */
  readonly acquisitionSourceStart?: NoteSourceContinuation;
  readonly kind: 'note';
  /** Scalar library rule of the modern/absent-native path. Empty when a
   * reserved {@link leading} occurrence owns the separator. */
  readonly separator: readonly BorderSegment[];
  readonly leading?: NoteSeparatorLayout;
  readonly story: StoryLayout;
  /** The page's continuation notice (§17.18.33), owned by the last note of a
   * band in which some note continues on a later page. */
  readonly trailing?: NoteSeparatorLayout;
}

export type PaintNode = ParagraphLayout | TableLayout | DrawingLayout | TextBoxLayout | NoteLayout;

export type PageLayerId =
  | 'background'
  | 'behindText'
  | 'header'
  | 'body'
  | 'notes'
  | 'front'
  | 'footer';

export interface PageLayerRoot {
  readonly layer: PageLayerId;
  readonly node: PaintNode;
  readonly coordinateSpace: 'section-logical' | 'upright-physical';
}

export type PagePaintFrame =
  | Readonly<{
      kind: 'transform';
      transform: Matrix2DData;
    }>
  | Readonly<{
      kind: 'clip';
      clip: LayoutRect;
    }>;

interface PagePaintEntryBase {
  /** Final semantic stacking layer. */
  readonly layer: PageLayerId;
  /** Story/root layer from which this paint operation was materialized. */
  readonly sourceLayer: PageLayerId;
  /** Top-level retained root represented by this operation. */
  readonly rootNodeId: LayoutNodeId;
  readonly coordinateSpace: 'section-logical' | 'upright-physical';
  /** Flow domain whose section-region transform owns this operation. */
  readonly flowDomainId: string;
}

export interface PagePaintNodeEntry extends PagePaintEntryBase {
  readonly kind: 'node';
  readonly node: PaintNode;
  /** Anchored drawings owned by this root are represented by drawing entries. */
  readonly omitAnchoredDrawings: boolean;
}

export interface PagePaintDrawingEntry extends PagePaintEntryBase {
  readonly kind: 'drawing';
  readonly layer: 'behindText' | 'front';
  readonly node: DrawingLayout;
  /** Diagnostic/ownership identity; paint does not traverse the owner graph. */
  readonly ownerNodeId?: LayoutNodeId;
  readonly textBoxes: readonly TextBoxLayout[];
  /** Plain-data Canvas frames from the root to the anchor encounter. */
  readonly frames: readonly PagePaintFrame[];
  /** Final host-paragraph clip, bypassed by page-positioned shapes in owned stories. */
  readonly hostParagraphClip?: LayoutRect;
  /** WORD_CELL_CONTENT_CLIP: the cell's whole exact-row clip, in the
   * coordinates `frames` end in, for the story anchors of a layoutInCell
   * floating drawing whose own frames carry only the block interval of that
   * clip (page-layers.ts). Applied before the drawing's own transforms. */
  readonly storyAnchorClip?: LayoutRect;
  /** Cumulative host placement used to undo page-owned anchor axes exactly once. */
  readonly layoutTranslationPt: PointPt;
}

export type PagePaintEntry = PagePaintNodeEntry | PagePaintDrawingEntry;

export interface PagePaintCapabilities {
  /** At least one retained text operation proved an OpenType `vert` form.
   * Canvas paint must therefore use an element-backed context when available,
   * because OffscreenCanvas cannot apply the proven feature. */
  readonly requiresElementBackedVerticalGlyphPaint: boolean;
  /** Resource identities reachable from this page's retained paint graph, in
   * stable retained-graph order. Paint uses this immutable projection to prepare only
   * resources the selected page can consume. */
  readonly resourceKeys?: readonly string[];
}

export interface PageLayers {
  /** Top-level retained story roots in composition order. This is graph and
   * reading-order authority, not paint-order authority. */
  readonly roots: readonly PageLayerRoot[];
  /** Completed layout-owned order. Paint consumes it without graph discovery,
   * sorting, callback collection, or callback re-entry. */
  readonly paintOrder: readonly PagePaintEntry[];
  /** Target requirements derived once from the immutable retained paint plan. */
  readonly capabilities: PagePaintCapabilities;
  readonly background: readonly PaintNode[];
  readonly behindText: readonly PaintNode[];
  readonly header: readonly PaintNode[];
  readonly body: readonly PaintNode[];
  readonly notes: readonly PaintNode[];
  readonly front: readonly PaintNode[];
  readonly footer: readonly PaintNode[];
}

/** One section-owned body-flow region on a physical page. A continuous section
 * may add another region below existing content without creating a new page;
 * an occurrence owning only out-of-flow content has an empty region. */
export interface PageSectionRegion {
  readonly id: string;
  readonly sectionOccurrenceId: string;
  /** Logical inline/block coordinates are retained independently of physical
   * x/y so vertical sections do not silently inherit horizontal Y-flow rules. */
  readonly coordinateSpace: SectionRegionCoordinateSpace;
  readonly blockStartPt: number;
  readonly blockEndPt: number;
  readonly columnFlowDirection: 'ltr' | 'rtl';
  /** Authored §17.6.4 column indexes owned by this physical region. */
  readonly columnIndexes: readonly number[];
  readonly flowDomainIds: readonly string[];
  readonly section: DeepReadonly<SectionLayoutContext>;
  /** §17.13.6.2 bookmarks of the mark that ends the section before and is not
   * laid out: they resolve to the start of this region. */
  readonly openingBookmarks?: readonly string[];
}

export interface PageBookmarkStart {
  readonly name: string;
  /** The paragraph that owns the bookmark, or the section region that opens
   * at it (PageSectionRegion.openingBookmarks). */
  readonly nodeId: LayoutNodeId;
  readonly sectionOccurrenceId: string;
}

export interface PageNumberMetadata {
  readonly displayNumber: number;
  readonly format: string;
  readonly sectionOccurrenceId: string;
}

/** Paint-ready §17.6.10 page-border geometry in its owning section's logical
 * point space. Visibility, reference-box geometry, and line treatment are
 * resolved during document layout; Canvas paint applies only the retained page
 * transform and front/back ordering. */
export interface PageBorderLayout {
  readonly zOrder: 'front' | 'back';
  readonly logicalToPhysical: Matrix2DData;
  readonly segments: readonly BorderSegment[];
}

/** ECMA-376 §17.2.1 document background of one page, in physical page
 * points. `color` is the page surface colour: whoever owns the page surface
 * paints it once in place of the default white page fill (same geometry, so
 * a white background is pixel-identical to no background). `commands` are the
 * full-page background shape fills replayed above it, before every other page
 * layer. */
export interface PageBackgroundLayout {
  readonly color: string | null;
  readonly commands: readonly Extract<
    DrawingPaintCommand,
    { kind: 'drawingml-shape' | 'drawingml-image-fill' }
  >[];
}

/** Physical page-space ink fixed during layout for ECMA-376 §17.6.4
 * `w:cols/@w:sep`. Paint may snap the retained endpoints to device pixels,
 * but it must not recover section-band geometry. */
export interface ColumnSeparatorLayout {
  readonly start: PointPt;
  readonly end: PointPt;
}

export interface LayoutPage {
  readonly pageIndex: number;
  readonly geometry: PageGeometry;
  readonly flowDomains: readonly FlowDomain[];
  readonly section: DeepReadonly<SectionLayoutContext>;
  readonly sectionOccurrenceId: string;
  readonly parityBlank: boolean;
  readonly bookmarkStarts: readonly PageBookmarkStart[];
  readonly pageNumber: PageNumberMetadata;
  readonly sectionRegions: readonly PageSectionRegion[];
  readonly columnSeparators: readonly ColumnSeparatorLayout[];
  readonly pageBorder: PageBorderLayout | null;
  /** §17.2.1 document background; absent when none is displayed. */
  readonly pageBackground?: PageBackgroundLayout;
  readonly layers: PageLayers;
  readonly readingOrder: readonly LayoutNodeId[];
  /** ECMA-376 §17.13.5 markup view only: one margin bar per line containing
   * tracked-change content (`word-track-change-bar`). Absent in the default
   * final view. */
  readonly changeBars?: readonly ChangeBarLayout[];
}

// Layout and resource acquisition share the public diagnostic value contract.
// Keeping aliases here does not expose the retained layout implementation.
export type LayoutDiagnosticCode = DocxDiagnosticCode;
export type LayoutDiagnostic = DocxDiagnostic;

export interface DocumentLayout {
  readonly pages: readonly LayoutPage[];
  readonly diagnostics: readonly LayoutDiagnostic[];
}

export type CompatibilityEvidence =
  | Readonly<{ kind: 'microsoft-note'; reference: string }>
  | Readonly<{ kind: 'regression-test'; reference: string }>
  /** Library policy with no Office measurement: the record's description must
   * give the rationale; `reference` names the DOCX test that pins it. */
  | Readonly<{ kind: 'library-policy'; reference: string }>
  | Readonly<{
      kind: 'office-observation';
      syntheticFixtureId: string;
      application: string;
      version: string;
      platform: string;
    }>;

export interface CompatibilityRule {
  readonly id: string;
  readonly evidence: CompatibilityEvidence;
  readonly description: string;
}

export interface LayoutServices {
  readonly text: TextLayoutService;
  readonly images: ImageMetadataService;
  readonly math: MathMetadataService;
  /** Immutable document-level capability for paragraph footnote continuation.
   * Unsupported cuts fail explicitly; this does not select another renderer. */
  readonly allowFootnoteContinuation?: boolean;
  /** Geometry-affecting vertical glyph acquisition capability. Kept separate
   * from horizontal text shaping so each service fingerprint stays truthful. */
  readonly verticalGlyphFingerprint?: string;
}

/** Plain, parser-independent input for shaping a numbering marker. The renderer
 * boundary snapshots effective level rPr facts into this contract before the
 * retained layout service sees them. */
export interface NumberingMarkerShapeInput {
  readonly fontSizePt: number;
  readonly fonts: TextFontSlots;
  readonly themeFonts?: TextFontSlots;
  readonly themeFontPresence?: TextFontSlotPresence;
  readonly weight: number;
  readonly style: 'normal' | 'italic';
  readonly complexScript: boolean;
  readonly fontHint?: 'default' | 'eastAsia' | 'cs';
  readonly eastAsiaLanguage?: string;
  /** The independent w:lang axes of numbering/paragraph-mark run properties. */
  readonly language?: string;
  readonly complexScriptLanguage?: string;
  /** TextShapeRequest.canvasEastAsiaLanguage of those run properties. */
  readonly canvasEastAsiaLanguage?: string | null;
  /** TextShapeRequest.scriptClassLanguage of those run properties. */
  readonly scriptClassLanguage?: string;
  readonly kerning?: boolean;
  /** The w:position of a paragraph mark (WORD_MARK_POSITION_LINE_HEIGHT) or a
   * numbering marker (WORD_NUMBERING_MARKER_POSITION). */
  readonly positionPt?: number;
  /** The level rPr is `w:vanish` (§17.9.6 + §17.3.2.41) on a tab-suffix label:
   * the label keeps its measured width and placement, but paint and the text
   * index skip it. Space/nothing suffixes never reach layout hidden — the
   * parser emits them as an empty label. */
  readonly hidden?: true;
  /** The paragraph mark is a tracked insertion (§17.13.5.18) by this author ("" if
   * none): the markup view shows the label as part of it. */
  readonly insertedBy?: string;
}

export interface ParagraphLayoutInput {
  readonly kind: 'paragraph';
  readonly source: SourceRef;
}

export interface AcquiredParagraphLayoutInput {
  readonly kind: 'paragraph';
  /** See {@link ParagraphLayout.lineFrame}. */
  readonly lineFrame?: 'block-reflected';
  readonly id: LayoutNodeId;
  readonly source: SourceRef;
  /** Source `w14:paraId`; retained for text-run projection. */
  readonly paragraphId?: string;
  readonly flowDomainId: string;
  readonly ordinaryFlow: boolean;
  readonly styleId?: string | null;
  readonly bookmarkStarts?: readonly string[];
  readonly flowBounds: LayoutRect;
  readonly inkBounds: LayoutRect;
  readonly clipBounds?: LayoutRect;
  readonly spacing: ParagraphSpacingLayout;
  readonly contextualSpacing?: boolean;
  readonly additiveParagraphGap?: true;
  readonly lines: readonly LineLayout[];
  readonly borders: readonly BorderSegment[];
  readonly shading?: FillPaint;
  readonly resources: readonly InlineResourceLayout[];
  readonly drawings: readonly DrawingLayout[];
  readonly textBoxes: readonly TextBoxLayout[];
  readonly events: readonly ParagraphFlowEvent[];
  readonly exclusions: readonly WrapExclusion[];
  /** @internal Union of layoutInCell drawing frames owned by this fragment. */
  readonly cellContainmentBounds?: LayoutRect;
  /** @internal */
  readonly anchorCollisions?: readonly DrawingMLCollisionEntryPt[];
  readonly anchorFrames?: readonly AnchorFrameResult[];
  readonly paragraphMark?: ParagraphMarkLayout;
  readonly continuation?: Readonly<{
    lineStart: number;
    lineEnd: number;
    continuesFromPrevious: boolean;
    continuesOnNext: boolean;
  }>;
}

export interface TableBorderInput {
  /** The whole painted band: strokes and the gaps between them. */
  readonly widthPt: number;
  /** The authored w:sz width, where a compound band is wider. It weighs the
   * border in a conflict (ECMA-376 §17.4.66). */
  readonly strokePt?: number;
  readonly color: string;
  readonly authoredStyle: string;
}

export interface TableEdgeInputs {
  readonly top: TableBorderInput | null;
  readonly right: TableBorderInput | null;
  readonly bottom: TableBorderInput | null;
  readonly left: TableBorderInput | null;
  readonly insideH: TableBorderInput | null;
  readonly insideV: TableBorderInput | null;
}

export interface TableCellBlockInput {
  readonly layout: ParagraphLayout | TableLayout;
  /** Stable source index; continuation slices must not renumber field ownership. */
  readonly sourceBlockIndex: number;
  /** Effective ECMA-376 §17.3.1.14 paragraph policy; absent for tables. */
  readonly keepLines?: boolean;
  /** Effective ECMA-376 §17.3.1.44 paragraph policy; absent for tables. */
  readonly widowControl?: boolean;
  /** True when destination-page context can change the acquired child geometry. */
  readonly pageDependent?: boolean;
  /** The paragraph owns no cell flow: no row-height ink, no spacing and no
   * paragraph neighbourhood (table-cell-blocks.ts cellParagraphOwnsNoFlow). */
  readonly ownsNoCellFlow?: boolean;
}

export type TablePreferredWidthConstraint = Readonly<{
  kind: 'dxa' | 'pct';
  /** Points for dxa; a fraction whose OOXML owner defines the pct base. */
  value: number;
}>;

export interface TableColumnCellConstraint {
  readonly columnStart: number;
  readonly columnSpan: number;
  readonly preferredWidth: TablePreferredWidthConstraint | null;
  /** §17.4.29 protects a dxa preference during AutoFit shrinking. */
  readonly noWrap?: boolean;
  /** Resolved §17.4.42 horizontal cell margins included in content widths. */
  readonly horizontalMarginsPt?: number;
  readonly minContentWidthPt: number;
  readonly maxContentWidthPt: number;
}

export interface TableSkippedColumnConstraint {
  readonly columnSpan: number;
  readonly preferredWidth: TablePreferredWidthConstraint | null;
}

export interface TableColumnRowConstraint {
  readonly before: TableSkippedColumnConstraint | null;
  readonly after: TableSkippedColumnConstraint | null;
  readonly cells: readonly TableColumnCellConstraint[];
}

/** Plain inputs for the §17.18.87 fixed/autofit column algorithm. */
export interface TableColumnLayoutInput {
  readonly layout: 'fixed' | 'autofit';
  /** Physical occurrence ceiling. `null` means the containing frame imposes
   * no width ceiling (for example, an authored fixed table nested in a cell). */
  readonly availableWidthPt: number | null;
  /** The outer-cell margin portion of the physical AutoFit ceiling. */
  readonly outerMarginAllowancePt?: number;
  /** WORD_AUTOFIT_CONTENT_COLUMN_GROWTH: let unpreferred content columns grow
   * past the saved grid toward their maximum content width; 'nonbinding'
   * only when every maximum fits the ceiling together. */
  readonly growUnpreferredColumns?: boolean | 'nonbinding';
  /** WORD_AUTOFIT_CONTENT_RESOLUTION: resolve the columns from content and
   * preferred widths, without the saved grid. */
  readonly contentResolution?: boolean;
  /** Half the table's outer rules, which the ceiling holds beside the grid
   * (compatibility mode 15). */
  readonly contentResolutionCeilingInsetPt?: number;
  /** Whether the ceiling of an automatic table is a measured one; a table
   * that would bind another ceiling is outside the rule. */
  readonly contentResolutionCeilingEstablished?: boolean;
  /** A top-level table (WORD_AUTOFIT_CONTENT_RESOLUTION): its spans may ask
   * for their content on one line, and an absolute preferred table width is
   * not held to the ceiling. */
  readonly contentResolutionTopLevel?: boolean;
  /** WORD_TABLE_CELL_SPACING_GEOMETRY: gaps are outside solver cell boxes. */
  readonly separatedCellSpacingPt?: number;
  /** Width of the uniform table border rule of the spaced geometry. */
  readonly separatedBorderPt?: number;
  /** The side-rule inset of the cell around a nested spaced table. */
  readonly separatedHostInsetPt?: number;
  /** The text band the intrinsic maxima were capped at; a 'nonbinding'
   * fit must stay strictly inside it, so no maximum was capped. */
  readonly contentBandPt?: number;
  readonly gridWidthsPt: readonly number[];
  readonly gridWidthKeys?: readonly (string | null)[];
  readonly tablePreferredWidthPt: number | null;
  /** The preferred table width is a share of its container. */
  readonly tablePreferredWidthRelative?: boolean;
  readonly rows: readonly TableColumnRowConstraint[];
}

/** Parser/model-normalized row height. Authored-presence and OOXML lexical
 * units are resolved before this value crosses into layout. */
export interface TableRowHeightInput {
  readonly rule: 'auto' | 'atLeast' | 'exact';
  readonly valuePt: number | null;
}

export interface TableCellMarginsInput {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
}

export interface TableRowExceptionInput {
  /** Whether tblPrEx/tblW was authored, including auto/nil/zero values which
   * deliberately shadow the parent table width without producing a length. */
  readonly preferredWidthAuthored: boolean;
  readonly preferredWidth: TablePreferredWidthConstraint | null;
  readonly layout: 'fixed' | 'autofit' | null;
  readonly justification: string | null;
  /** Whether tblPrEx/tblInd was authored. A nil/zero indent must suppress the
   * parent tblInd instead of being mistaken for omission. */
  readonly indentAuthored: boolean;
  readonly indentPt: number | null;
  readonly borders: import('../types.js').TableBorders | null;
}

export interface TableRowFormatInput {
  readonly height: TableRowHeightInput | null;
  /** Effective CT_OnOff values after table-style and direct row resolution. */
  readonly cantSplit: boolean;
  /** The row is cut at a page as LibreOffice cuts it (DOCX never sets it): a
   * row overflowing a fragment only by its appended bottom rule is cut so the
   * rule fits instead of moving whole. */
  readonly cutsInPlace?: true;
  readonly repeatedHeader: boolean;
  readonly cellSpacingPt: number;
  readonly justification: string | null;
  readonly exception: TableRowExceptionInput | null;
  readonly cells: readonly {
    readonly marginsPt: TableCellMarginsInput;
    /** Null unless the effective margin comes from an authored/inherited
     * legacy left element. Defaults and logical margins are unmeasured. */
    readonly originLeftMarginPt?: number | null;
    /** True only when parser provenance shows that no cell, exception, table
     * or style layer authors a left/right margin. */
    readonly horizontalMarginsOmitted?: boolean;
    /** True only when parser provenance shows that every layer authors its
     * horizontal margins, if at all, as dxa legacy left/right elements. */
    readonly dxaHorizontalMarginsOnly?: boolean;
  }[];
}

/** Immutable parser/model projection consumed by table acquisition. */
export interface TableFormatInput {
  readonly effectiveStyleId: string | null;
  readonly ordinaryFlow: boolean;
  /** The producer supplies the indent as the physical outer table edge. */
  readonly outerEdgeIndent?: boolean;
  /** Parser-owned ECMA-376 §17.4.37 logical table membership. */
  readonly logicalSequenceId?: string | null;
  readonly logicalRowOffset?: number;
  readonly logicalTotalRows?: number;
  readonly positioning: FloatingTablePositionInput | null;
  readonly rows: readonly TableRowFormatInput[];
  readonly firstRowException: TableRowExceptionInput | null;
}

/** Parser-independent positioning facts from §17.4.57 `<w:tblpPr>` or an
 * acquired homogeneous cell-owned grid frame. */
export interface FloatingTablePositionInput {
  /** A grid frame at its host cell's insertion cursor. The following paragraph
   * may select its page, but its before-spacing is not this vertical anchor. */
  readonly textAnchor?: 'cell-start';
  /** Bounded acquired grid-frame policy: the host content band determines
   * alignment independently of fixed grid ink. Not a general AUTO-width rule. */
  readonly widthBasis?: 'host-cell-content';
  readonly leftFromTextPt: number;
  readonly rightFromTextPt: number;
  readonly topFromTextPt: number;
  readonly bottomFromTextPt: number;
  readonly horzAnchor: string;
  readonly horzSpecified: boolean;
  readonly vertAnchor: string;
  readonly xPt: number;
  readonly yPt: number;
  readonly xAlign?: string;
  readonly yAlign?: string;
  /** WORD_POSITIONED_TABLE_MARGIN_HANG or, in mode 15,
   * WORD_TABLE_SIDE_RULE_SHIFT, added to the resolved left edge. */
  readonly hangPt?: number;
}

export interface TableCellLayoutInput {
  readonly id: LayoutNodeId;
  readonly source: SourceRef;
  /** For a continuation that opens its merge in a page fragment: the row
   * exception borders of the row that opens the merge in the source, which
   * govern its rules in place of its own row's. */
  readonly mergeOpenerExceptionBorders?: TableEdgeInputs | null;
  readonly columnStart: number;
  readonly columnSpan: number;
  /** @internal The content height of the cell box its layoutInCell anchors
   * position against (table-acquisition.ts layoutInCellAnchorCellHeightPt),
   * carried to page-dependent block reacquisition. Absent when 0; null when
   * the cell has no cell box. */
  readonly anchorCellContentHeightPt?: number | null;
  /** @internal A cell of a fragment of a row split across pages
   * (table-pagination.ts partialRow): its overlays keep the frames they had
   * before `word-layout-in-cell-reference-box`. */
  readonly splitRowFragment?: true;
  readonly verticalMerge: 'none' | 'restart' | 'continue';
  readonly margins: Readonly<{
    topPt: number;
    rightPt: number;
    bottomPt: number;
    leftPt: number;
  }>;
  readonly vAlign: 'top' | 'center' | 'bottom';
  readonly background?: FillPaint;
  readonly borders: TableEdgeInputs;
  /** ECMA-376 §17.4.73 / §17.4.79 cell diagonals (outside edge conflict
   * resolution). Absent when the cell authors neither. */
  readonly diagonalBorders?: Readonly<{
    tl2br: TableBorderInput | null;
    tr2bl: TableBorderInput | null;
  }>;
  readonly blocks: readonly TableCellBlockInput[];
  /** LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP: set only on the cells of a
   * recovered fragment. A layoutInCell containment interval whose own extent
   * exceeds it shapes neither the fragment's admission nor this cell's flow
   * (no downward text offset; the row still grows to the limit); its drawing keeps its position
   * and is clipped with the fragment. */
  readonly recoveryContainmentLimitPt?: number;
  /** ECMA-376 §17.4.72 rotated cell text. Blocks were acquired with
   * `lineLengthPt` as their line width; the cell requires
   * `requiredLineLengthPt` of physical content height. */
  readonly verticalText?: Readonly<{
    mode: TableCellVerticalMode;
    lineLengthPt: number;
    requiredLineLengthPt: number;
  }>;
}

export interface TableRowLayoutInput {
  readonly id: LayoutNodeId;
  readonly source: SourceRef;
  readonly logicalRowIndex: number;
  readonly cantSplit: boolean;
  /** See {@link TableRowFormatInput.cutsInPlace}. */
  readonly cutsInPlace?: true;
  /** §17.4.80 trHeight; of an atLeast row its least height with the cell
   * margins (WORD_AT_LEAST_ROW_HEIGHT_CELL_MARGINS). */
  readonly heightPt: number | null;
  readonly heightRule: 'auto' | 'atLeast' | 'exact';
  /** Not DocxCompatProfile.rowMinimumInsideCellMargins: the least height
   * counts once for a row that is cut, not for each of its parts. */
  readonly minimumOfWholeRow?: true;
  /** Effective §17.4.43/.44/.45 dxa spacing for this row. */
  readonly cellSpacingPt: number;
  /** §17.4.39 table-level border exception for this row, if authored. */
  readonly exceptionBorders: TableEdgeInputs | null;
  /** WORD_TABLE_CELL_SPACING_GEOMETRY, selected before acquisition. Independent
   * cell borders occupy this width inside each cell box. */
  readonly spacingGeometry?: Readonly<{ borderPt: number }>;

  /** Effective §17.4.27/.26 row alignment. */
  readonly alignment: 'left' | 'center' | 'right';
  /** Signed leading-axis origin translation after first-row tblPrEx and the
   * measured margin-hang rule. In an adjacent
   * §17.4.37 group this is re-oriented into the group frame by the union
   * builder, so no separate physical-indent field is retained here. */
  readonly indentPt: number;
  readonly cells: readonly TableCellLayoutInput[];
  readonly repeatedHeader: boolean;
  /** The first paragraph of the first cell has keepNext (WORD_KEEP_NEXT_ROW). */
  readonly keepNext?: true;
  /** Cell-owner row carrier (table-owner-runs.ts): a plain snapshot
   * of the leading logical-cell paragraph's parsed framePr and its source,
   * present only on rows of a body, header or footer root table
   * (tableRowsElectCarriers). A source fact only; owner runs and placement
   * are resolved downstream. */
  readonly ownerCarrier?: TableRowOwnerCarrier;
}

/** The framePr of a row's leading logical-cell paragraph and that paragraph's
 * complete source. The paragraph itself remains ordinary cell content. */
export interface TableRowOwnerCarrier {
  readonly framePr: FramePr;
  readonly source: SourceRef;
}

export interface TableLayoutInput {
  readonly kind: 'table';
  readonly id: LayoutNodeId;
  readonly source: SourceRef;
  readonly flowDomainId: string;
  readonly ordinaryFlow: boolean;
  readonly alignment: 'left' | 'center' | 'right';
  readonly indentPt: number;
  readonly bidiVisual: boolean;
  readonly columnWidthsPt: readonly number[];
  /** Exact grid topology; numeric widths remain the Canvas paint coordinate. */
  readonly columnWidthKeys?: readonly (string | null)[];
  readonly borders: TableEdgeInputs;
  readonly rows: readonly TableRowLayoutInput[];
  /** Cell-owner host segment (table-owner-runs.ts): the carrier shared by
   * the owner run these rows form. Present only on a projected
   * host segment, which its owning domain places out of ordinary flow. */
  readonly ownerHost?: TableRowOwnerCarrier;
  /** Cell-owner segment projection (table-owner-runs.ts ownerSegmentInput):
   * the `logicalRowIndex` of a segment's first own row when that row, after
   * the source table's first row, holds a vMerge continuation. In this input's
   * grid such a continuation with no merged cell above it opens its merge
   * region as an empty owner (table.ts gridMergeRole). The logical row index,
   * not the row id, names it: every occurrence input pagination derives from
   * the row (a cut fragment with its own fragment id, a page-dependent
   * reacquisition, a bounded track window) keeps the source logical index,
   * which is unique within one input. Absent on every other input. */
  readonly segmentOpeningLogicalRowIndex?: number;
}

export type FlowBlockInput = ParagraphLayoutInput | TableLayoutInput;

export interface FlowContainer {
  readonly id: string;
  readonly kind: FlowDomainKind;
  /** Acquisition-local logical bounds; never retained physical page bounds. */
  readonly bounds: LayoutRect;
  /** Text boxes lay out complete overflow before applying bodyPr clipping or
   * spAutoFit to the outer frame. Other stories remain capacity-bounded. */
  readonly capacity?: 'bounded' | 'unbounded';
  /** Authored DrawingML inline wrapping policy for text-box paragraphs. */
  readonly noWrap?: boolean;
  /** With `noWrap`: ParagraphPlacement.noWrapMaximumWidthPt of its paragraphs. */
  readonly noWrapMaximumWidthPt?: number;
  /** Upright inline math in a quarter-turn DrawingML WordArt frame. */
  readonly quarterTurnMath?: boolean;
  /** The story is laid out in a quarter-turned (vertical bodyPr) text box. */
  readonly quarterTurned?: boolean;
  /** A horizontal text box inside a quarter-turned frame (its host's story is
   * rotated), so its lines are physically turned though it is not. */
  readonly withinRotatedFrame?: boolean;
  /** The bodyPr frame's line metrics (WORD_VERTICAL_LINE_CENTRED_BOX).
   * Stacked WordArt uses a quarter turn for projection only. */
  readonly verticalFrameLines?: 'rotated' | 'upright';
}

export interface FlowCursor extends PointPt {}

export interface FlowBlockPlacement {
  readonly container: FlowContainer;
  readonly cursor: FlowCursor;
  readonly availableBounds: LayoutRect;
}

export interface BlockLayoutResult<T extends ParagraphLayout | TableLayout> {
  readonly layout: T;
  readonly nextCursor: FlowCursor;
}

export interface FlowLayoutInput {
  readonly blocks: readonly FlowBlockInput[];
  readonly container: FlowContainer;
  readonly cursor: FlowCursor;
  readonly source: SourceRef;
}

export interface FlowLayout extends FlowOwnership {
  readonly source: SourceRef;
  readonly container: FlowContainer;
  readonly blocks: readonly (ParagraphLayout | TableLayout)[];
  readonly nextCursor: FlowCursor;
}

export interface BlockLayoutAlgorithms {
  layoutParagraph(
    input: ParagraphLayoutInput,
    placement: FlowBlockPlacement,
    services: LayoutServices,
  ): BlockLayoutResult<ParagraphLayout>;
  layoutTable(
    input: TableLayoutInput,
    placement: FlowBlockPlacement,
    services: LayoutServices,
  ): BlockLayoutResult<TableLayout>;
}

/** Effective private VML parser facts, projected before layout acquisition. */
/** Parser-private DrawingML text-body facts of a shape, carried to layout
 * beside the public ShapeRun (not part of the public model). */
export interface ShapeTextBodyAcquisitionFacts {
  /** ECMA-376 §21.1.2.1.1 bodyPr@horzOverflow (§20.1.10.69 "overflow" |
   *  "clip"); absent ⇒ "overflow". */
  readonly textHorzOverflow?: string | null;
  /** ECMA-376 §21.1.2.1.1 bodyPr@vertOverflow (§20.1.10.84 "overflow" |
   *  "ellipsis" | "clip"); absent ⇒ "overflow". */
  readonly textVertOverflow?: string | null;
}

export interface VmlShapeAcquisitionFacts {
  /** Cumulative group vector effect in points relative to the leaf origin. */
  readonly vmlGroupTransform?: readonly [number, number, number, number, number, number];
  readonly vmlSkew?: Readonly<{
    offset: NonNullable<import('../types.js').ShapeRun['vmlShadow']>['offset'];
    origin: readonly [number, number];
    matrix: readonly [number, number, number, number, number, number];
    absolutePerspective: boolean;
  }>;
  readonly vmlEdgeStrokes?: readonly Readonly<{
    edge: 'left' | 'top' | 'right' | 'bottom' | 'column';
    color: string;
    widthPt: number;
    dash?: string | null;
    cap?: 'butt' | 'square' | 'round' | null;
    join: 'miter' | 'bevel' | 'round';
    miterLimit: number;
    compound?: string | null;
    image?: Extract<import('../types.js').ShapeFill, { fillType: 'image' }> | null;
    pattern?: import('@silurus/ooxml-core').Duotone | null;
  }>[];
  readonly vmlStrokeFill?: Extract<import('../types.js').ShapeFill, { fillType: 'image' }>;
  readonly vmlStrokePattern?: import('@silurus/ooxml-core').Duotone;
  readonly vmlInsetPen?: boolean;
  readonly vmlConcentricGradient?: boolean;
  readonly vmlTextRects?: Array<[number, number, number, number]>;
  /** The text body is a legacy `<v:textbox>` (Part 4 §19.1.2.22), not `<wps:txbx>`. */
  readonly vmlTextBox?: boolean;
}
