/** What every slide painter shares: the render context, the text-run callback and the EMU scale. */
import {
  type CjkLang, type OwningFamily, hexToRgba as hexToRgbaCore, type SymbolFaceOracle, type SentinelControls,
  type FontSubstituteScript, type MathRenderer, type SvgImageSource, type HyperlinkTarget,
} from '@silurus/ooxml-core';
import type { MediaElement, TableElement, TableRowHeightRule, ChartElement } from '../types';
import type { TileNaturalSize } from './image-fill.js';
import type { PowerPointFaceMetricsCache } from '../powerpoint-line-metrics.js';

/** Table cell text-column policy (RenderContext.tableCellTextColumns). */
export type TableCellTextColumns = 'single';

/** Theme font context threaded through the render call chain. */
export interface RenderContext {
  cjkFallback?: CjkLang;
  /** Row sizing for every table of the slide, whatever the table carries
   *  (renderTable). Set by source admission from the option that claimed
   *  the input, not by the model. */
  tableRowHeightRule?: TableRowHeightRule;
  /** Text columns of table cells (renderTable). 'single' lays every cell
   *  out as one column at its full width whatever its bodyPr@numCol, as
   *  PowerPoint does; set by source admission for this package's own PPTX
   *  parser input only. Absent, a cell keeps its authored columns. */
  tableCellTextColumns?: TableCellTextColumns;
  /** PowerPoint lone-tab wrapping, enabled for input admitted by the PPTX parser. */
  loneTabAtLeftStop?: boolean;
  /** Normalized authored families an installed face paints under their own
   *  name (presence probes; office-family-presence.ts). */
  officeInstalledFamilies?: readonly string[];
  /** What this presentation's font sources (`LoadOptions.fonts`) loaded:
   *  the substitutions whose served face loaded, and the private families
   *  its faces are registered under. Absent without sources. */
  fontSources?: PptxLoadedFontSources;
  /** The engine that prepared the equations of this render (math.ts). Absent,
   *  equations are left out. */
  math?: MathRenderer;
  themeMajorFont: string | null;
  themeMinorFont: string | null;
  /** Lower-cased authored family → this presentation's isolated FontFace alias. */
  embeddedFontAliases?: ReadonlyMap<string, string>;
  /** Isolated FontFace alias → lower-cased authored family for fallback policy. */
  embeddedFontAuthoredFamilies?: ReadonlyMap<string, string>;
  /** Symbol-font faces of this render (core symbol-face.ts), judged in the
   *  painting context. Absent: the 0.89 conversion subset. */
  symbolFaces?: SymbolFaceOracle;
  /** The body in layout takes the natural boxes of its faces
   *  (compatLnSpc="0"), so their Far East class is asked (lineMetricFor).
   *  `fitted`: PowerPoint chose the size of the text, as SmartArt's, so that
   *  these lines fill its box. */
  naturalLines?: true | 'fitted';
  /** Line-metric answers of this render (lineMetricFor): which family of a
   *  stack paints a text, and the measured box of that face. Both depend on
   *  the faces of the painting canvas's document at render time. Created by
   *  renderSlide, or on first use. */
  lineFaces?: RenderLineFaces;
  /** The painting realm's font faces, as an object that stays the same while
   *  they do (core symbol-face-cache.ts `faces`): answers that name a family
   *  are kept under it, across the presentation's renders. */
  realmFaces?: () => object | undefined;
  /** Canvas fonts built for this render (buildFont), for the font sources and
   *  embedded-font aliases they were built with. Created on first use. */
  fontStrings?: {
    readonly sources: RenderContext['fontSources'];
    readonly aliases: RenderContext['embeddedFontAliases'];
    readonly authored: RenderContext['embeddedFontAuthoredFamilies'];
    readonly fonts: Map<string, string>;
  };
  /** Theme hyperlink colour as a 6-char hex (no leading #), or null. */
  themeHlinkColor?: string | null;
  /**
   * Device-pixel ratio the slide is being drawn at (the `dpr` passed to
   * `ctx.scale(dpr, dpr)` in the top render fn). Threaded so axis-aligned
   * thin line strokes (table grid borders, text underline / strike-through)
   * can apply {@link crispOffset} and render crisp on a DPR=1 display.
   * Always set — `renderSlide` populates it from the real dpr; the in-module
   * default literals use 1. Required so the crisp-line call sites need no
   * `?? 1` fallback (aligns with docx's required `RenderState.dpr`).
   */
  dpr: number;
  /** The grid that those lines are aligned to where it is not `dpr`: the page of
   *  a vector file (`InternalSlideRenderOptions.vectorGrid`). */
  lineDpr?: number;
  /**
   * Contrast-aware default text colour for THIS slide's synthetic SmartArt
   * fallback shape (issue #805), pre-derived by `renderSlide` from the
   * slide-background luminance via {@link smartArtFallbackTextColor}, else the
   * theme default text colour. Null / absent = the hard default. Consumed only by
   * {@link shapeDefaultTextColor} for shapes matching
   * {@link isSmartArtFallbackShape}; every other shape ignores it.
   */
  smartArtFallbackTextColor?: string | null;
  /**
   * Picture-bullet image sources prepared for this render pass. Display-sized
   * bitmap decodes use a resolution-specific core cache key, so synchronous
   * text paint consumes the exact prefetch result rather than peeking only the
   * native-resolution key. The render-pass lease owns bitmap lifetime; Window
   * SVG bullets remain count-bounded HTMLImageElements in the SVG cache.
   */
  pictureBulletImages?: ReadonlyMap<string, SvgImageSource | null>;
  /** Shape blip-fill sources settled before synchronous shape/text painting. */
  shapeFillImages?: ReadonlyMap<string, PreparedShapeFill | null>;
}

/** Information about a rendered text segment for building a transparent selection overlay. */
export interface PptxTextRunInfo {
  /** Paint-order index for distinguishing displayed text containers, including
   * recovery previews. This is not a source-model locator for hit testing. */
  renderElementIndex?: number;
  /** Original slide-model element index. Absent for recovery-preview text,
   * which has no element in the source tree used by hit testing. */
  elementIndex?: number;
  /** Provenance of that rendered element. */
  origin?: import('../types.js').SlideElementOrigin;
  /**
   * Source shape's DrawingML `cNvPr@id`. The identifier is stable and unique
   * within its slide. Absent for parser-synthesized shapes that have no cNvPr.
   */
  shapeId?: string;
  text: string;
  /** X position in CSS px, relative to the shape's top-left corner. */
  inShapeX: number;
  /** Y position (top of line box) in CSS px, relative to the shape's top-left corner. */
  inShapeY: number;
  /** Measured text width in CSS px. */
  w: number;
  /** Line height in CSS px. */
  h: number;
  /** Font size in CSS px. */
  fontSize: number;
  /** CSS `font` shorthand used for canvas drawing (e.g. `"bold 16px Arial"`). */
  font: string;
  /** Shape's left edge in canvas CSS px. */
  shapeX: number;
  /** Shape's top edge in canvas CSS px. */
  shapeY: number;
  /** Shape's width in canvas CSS px. */
  shapeW: number;
  /** Shape's height in canvas CSS px. */
  shapeH: number;
  /** Shape rotation in degrees (clockwise). */
  rotation: number;
  /** Mirror the selection frame horizontally before any text-body rotation. */
  shapeFlipH?: boolean;
  /** Mirror the selection frame vertically before any text-body rotation. */
  shapeFlipV?: boolean;
  /**
   * Zero-based logical grid address when this run belongs to a DrawingML table cell.
   * This is semantic identity only; consumers decide how cell boundaries affect
   * selection, search, or serialization.
   */
  tableCell?: Readonly<{ row: number; column: number }>;
  /** Cell-owned physical x-axis overflow, normalized so an omitted
   * `horzOverflow` is `clip`. Present only for table-cell runs of an effective
   * horizontal body (so never with textBodyRotation); its absence never implies
   * clipping, even with tableCell. shapeX/Y/W/H describe the same cell paint
   * frame. Logical text remains complete, so worker/search consumers clip
   * visible geometry without losing it.
   */
  cellHorzOverflow?: 'clip' | 'overflow';
  /**
   * Additional rotation from a vertical text body (`vert="vert"` → 90,
   * `vert="vert270"` → -90). The CSS overlay must add this to `rotation`.
   */
  textBodyRotation?: number;
  /**
   * Resolved hyperlink target for this run (IX1), classified into the shared
   * {@link HyperlinkTarget} shape. Present only for runs whose `<a:rPr>` carried
   * an `<a:hlinkClick>`; the overlay makes such spans clickable. The glyph
   * drawing (colour + underline) is unaffected — this is metadata for the
   * transparent overlay only.
   */
  hyperlink?: HyperlinkTarget;
}

/** `__upright`: digits side by side across a line of turned text, which take
 *  `w` along it whatever their widths. Only the overlays read it.
 *  `__rtl`: the text is drawn with the direction 'rtl'. Its letters have their own.
 *  `__afterGap`: the text does not go on from the run before: a tab, an
 *  equation, a manual line break, a paragraph end or a space that wrapping
 *  dropped stands between them. Only find reads it.
 *  `__order`: of a line with a right-to-left part, whose runs are listed from
 *  left to right, where the run comes in the text: line, then part of it. */
export type InternalTextRunInfo = PptxTextRunInfo & Readonly<{ __upright?: true; __rtl?: true; __afterGap?: true; __order?: number }>;

export type TextRunCallback = (run: PptxTextRunInfo) => void;

/**
 * Convert EMU to canvas pixels.
 * scale = canvasWidthPx / slideWidthEMU  (so that slideWidth EMU == canvasWidth px)
 */
export function emuToPx(emu: number, scale: number): number {
  return emu * scale;
}

export const hexToRgba = hexToRgbaCore;

/** Lower-cased authored family → the family a font source served for it
 *  (`LoadedFontSources.substitutions`: only substitutions with a loaded face). */
export type LoadedFontSubstitutions = ReadonlyMap<string, { readonly family: string; readonly script?: FontSubstituteScript }>;

/** The parts of a font-source snapshot (core `LoadedFontSources`) PPTX
 *  stacks read: substitutions, and served family → its private family
 *  (core `scopeServedFontFamilies`). */
export interface PptxLoadedFontSources {
  readonly substitutions: LoadedFontSubstitutions;
  readonly families: ReadonlyMap<string, string>;
}

/** Line-metric caches of one render, or of one state of a realm's font faces
 *  (font-stack.ts keptLineFaces). Keyed by document content, and so bounded. */
export interface RenderLineFaces {
  /** Per Canvas font as painted, the owners of its family list (one entry
   *  for all sizes of a list). */
  readonly fonts: Map<string, FontOwners>;
  readonly lists: Map<string, FontOwners>;
  readonly metrics: PowerPointFaceMetricsCache;
  /** Whether a face draws East Asian letters, by its Canvas font. */
  readonly farEast: Map<string, boolean>;
  /** The route sentinels' own drawing of those letters. */
  readonly farEastControls: SentinelControls;
  /** What each owning family is to an authored one (font-stack faceRole). */
  readonly roles: Map<string, Map<string, 'authored' | 'substitute' | 'other'>>;
  /** Whether these faces can judge ownership at all (core sentinelsWork),
   *  once asked. */
  judgeable?: boolean;
  /** Entries of `fonts` and of every list's `texts`. */
  size: number;
}

/** Which family of one list paints a text. */
export interface FontOwners {
  /** The list at the face-metrics probe size. */
  readonly font: string;
  /** The answer for every printable-ASCII text, once asked. */
  ascii?: OwningFamily | null | 'mixed';
  readonly texts: Map<string, OwningFamily | null>;
}

export interface PreparedShapeFill {
  image: SvgImageSource;
  intrinsicSize?: TileNaturalSize;
  /** The document's picture cache owner, for surfaces composed while painting. */
  owner?: object;
}

// The lazy image-byte source closure (one stable identity per Presentation, so
// it namespaces the shared decoded-bitmap cache per deck).
export type FetchImage = (path: string, mime: string) => Promise<Blob>;

export function applyFrameTransform(
  ctx: CanvasRenderingContext2D,
  el: Pick<TableElement | ChartElement | MediaElement, 'x' | 'y' | 'width' | 'height' | 'rotation' | 'flipH' | 'flipV'>,
  scale: number,
): void {
  if (el.rotation === 0 && !el.flipH && !el.flipV) return;
  const x = emuToPx(el.x, scale);
  const y = emuToPx(el.y, scale);
  const w = emuToPx(el.width, scale);
  const h = emuToPx(el.height, scale);
  ctx.translate(x + w / 2, y + h / 2);
  ctx.rotate((el.rotation * Math.PI) / 180);
  if (el.flipH) ctx.scale(-1, 1);
  if (el.flipV) ctx.scale(1, -1);
  ctx.translate(-(x + w / 2), -(y + h / 2));
}
