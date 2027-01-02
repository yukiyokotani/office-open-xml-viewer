import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import { parseFamilyList, quoteCssFontFamily } from '@silurus/ooxml-core/internal/css-font-family';
import { inheritCellFontLanguage } from './internal/cell-font-language.js';
import { drawShapeStackedText } from './shape-stacked-text.js';
import { cellXfAt, effectiveCellStyleIndex } from './internal/cell-style.js';
import type { CjkLang } from '@silurus/ooxml-core';
import {
  breakDrawingMlText, drawingMlTextRect, drawingMlLineHeight,
  drawingMlSpacedLineBox, drawingMlParagraphSpacing, drawingMlBlockTop, drawingMlEquationX, drawingMlFirstLine, drawingMlHangingSpace, drawingMlLineX, drawingMlListLabel, justifyLine, paintDrawingMlLine,
  type DrawingMlInputRun, type DrawingMlListNumbers, type DrawingMlTabStop,
} from '@silurus/ooxml-core/internal/drawingml-text';
import { graphemeClusterOffsets, justifiedPiecePositions, measurePaintBounds } from '@silurus/ooxml-core';
import { chartFontSubstitutions, withChartFontSubstitutions } from '@silurus/ooxml-core/internal/chart-font-sources';
import { buildStructuredStyleMap, type StructuredCellFormat } from './pivot-style.js';
import { buildMergeCoverageIndex } from './merge-coverage-index.js';
import type {
  Worksheet, Styles, Cell, CellFont, CellFill, Border, BorderEdge, CellXf, ViewportRange,
  RenderViewportOptions, Dxf, GradientFillSpec, ShapeInfo, ShapeHatchFill, ShapeImageFill,
  ShapeAnchor, ImageAnchor, ChartAnchor, SlicerItem, SlicerStyle, SlicerElementStyle, Duotone,
  PathInfo, XlsxLoadedFontSources, MergeCell,
} from './types.js';
import type {
  Stroke,
  ChartThreeDRenderer,
  ChartRegionMapRenderer,
  ChartExRenderer,
} from '@silurus/ooxml-core';
import { blipEffectsMayExtendCoverage, blipPixelEffectsKey, imageEffectFrame, stretchedSourceFrame, type BlipEffect, type BlipPixelEffects } from '@silurus/ooxml-core';
import { usesPathShade, trackPaintPath, currentStrokeBounds, chartImageFillStoreLookup, paintOptionalImagePlaceholder, pathFillModeOverlay, withDrawingMLShapeTransform, buildPresetGeometryFillPath } from '@silurus/ooxml-core';
import {
  resolveRegionalFormat, crispOffset, renderChart, renderSparkline, renderPresetShape,
  createAuxCanvas, MATH_LEADING_EM, PT_TO_PX, EMU_PER_INCH, EMU_PER_PX, mathToMathML, rasterizeMathSvg, drawMathRaster,
  cachedTintedMathRaster, isCjkBreakChar, xlsxBorderDashArray, drawImageCropped, hexRgb,
  hexToRgba, drawEaVertRun, eaVertRunAdvance,
  applyStroke, resolveFill, getConnectorAnchors, getCustGeomEndpoints, lineEndPaintExtent,
  lineEndRetract, traceTrimmedPath, planPresetLeader, tracePlannedPresetLeader, getPresetTextRect,
  drawPresetLineEndArrows, EMU_PER_PT, type LineEndAnchors, type PathCmd as CorePathCmd,
  type SparklineModel, type MathNode, type MathRenderer, type RasterizedMathSvg,
} from '@silurus/ooxml-core';
import {
  canvasPaintingFaceBox, canvasShapeFontBoxProbe, excelShapeSpacing, shapePaintingFaces, shapeRunLineRatios,
  type ShapeRunLineRatios,
} from './shape-office-line.js';
import {
  formatCellValueWithColor, indexStyleNumFmts, type FormattedCell, type StyleNumFmtIndex,
} from './number-format.js';
import { symbolPaint, type SymbolPaint } from './symbol-paint.js';
import { isSymbolFontFamily } from '@silurus/ooxml-core';
import { beginCfPass, type CfContext, type CfResult, compileCf, evaluateCf, formulaCellsChanged, textRules } from './conditional-format.js';
import { cellBaseRtl, resolveCellBidi, segmentsHaveRtl } from './bidi-line.js';
import { computeSegmentLineVisualOrder, resolveSegmentNativeLevelUnits } from '@silurus/ooxml-core/internal/bidi-line';
import { formatA1, parseA1 } from './a1.js';
import {
  addCoordinateIndexEntry,
  assertCoordinateRangeArea,
  buildCellCoordinateIndex,
  setCoordinateIndexValue,
  type CoordinateIndexIdentity,
} from './renderer-coordinate-index.js';
import { GridGeometry, MAX_WORKSHEET_COL } from './internal/grid-geometry.js';
import { rowResizeRanges, rowResizeContains } from './internal/worksheet-size-context.js';
import type { GridAxisGeometry } from './internal/grid-axis-geometry.js';
import { resolveWorksheetAnchorRect } from './internal/initial-anchor-sizes.js';
import { drawingPanes, type DrawingPane } from './internal/drawing-panes.js';
import { isOptionalImageUnavailable } from './internal/optional-image-fallback.js';
import { getWorksheetPolicy, inheritWorksheetPolicy } from './worksheet-policy-context.js';
import { rotatedImageBounds, type ImageTransformRect } from './internal/image-anchor-transform.js';
import {
  colWidthToPx,
  pxToColWidth,
  rowHeightToPx,
  pxToRowHeight,
} from './internal/grid-metrics.js';
import type { RenderContext } from './render/context.js';
import {
  DEFAULT_FONT_FAMILY, installedFamiliesByContext, fontSourcesByContext, themeCellFontByContext,
  bindXlsxCanvasFonts, symbolOracle, contextRegularAlias, contextSubstitutions, contextScoped,
  pinXlsxGridGeometry, XlsxTextCoverage, fontStackFor, DEFAULT_FONT_SIZE,
  getGridGeometryForWorksheet, cachedThemeCellFont, buildFont, cellFontFamilies,
  SYMBOL_UNICODE_FAMILIES, cellIndentPx, cellInsets,
} from './render/cell-fonts.js';
import {
  vMetricPx, cellSymbolPaint, symbolRichRuns, richRunSegments, paintedSlots, plainSlots, phoneticSlotMeasure,
  drawPhoneticBand, measureInFont, drawTextDecoLine, applyRunFont, cellBreaksLines,
  unwrappedLineText, paintedCellRuns, wrapTextLines, layoutRichTextLines,
  generalHorizontalAlignment, type RichCellGeom, breaksAtLineFeedsOnly, singleLineVerticalAnchor,
  drawResolvedRichLine, fitNumberToCell, condenseToCell, numberPaintRoom, drawHashFill,
  drawNonWrapRichText, drawWrappedPlainText, drawWrappedRichText,
  cellHorizontalAlignment, shrinksToFit, shrinkToCell, scriptShiftPx,
} from './render/cell-text.js';
import {
  drawStackedText, stackedAutoHeightPx, stackedBreaks, stackedIndentPx, stackedSlots,
} from './render/stacked-text.js';
import {
  tableRunFontColor, styleFontColor, richRunsWithTableColor, layeredCellFont,
} from './render/table-style.js';
import { paintDataBar, cellIconPad, paintCellIcon } from './render/conditional-format-visuals.js';
import { drawCommentMarker } from './render/comment-marker.js';

export {
  bindXlsxCanvasFonts, bindXlsxWorksheetFonts, pinXlsxGridGeometry, type XlsxFontData,
  XlsxTextCoverage, cssTailFor, fontStackFor, computeMdw, getMdwForWorksheet,
  getGridGeometryForWorksheet, resolvedThemeCellFont,
} from './render/cell-fonts.js';
export {
  drawPhoneticBand, wrapParagraphLines, layoutRichTextLines, generalHorizontalAlignment,
  type RichCellGeom, drawResolvedRichLine, drawNonWrapRichText, drawWrappedPlainText,
  drawWrappedRichText,
} from './render/cell-text.js';

export { colWidthToPx, pxToColWidth, rowHeightToPx, pxToRowHeight };

/** Cache key for a decoded image in the shared `loadedImages` map. A plain
 *  picture is keyed by its zip `imagePath`; a picture carrying a `<a:duotone>`
 *  effect (ECMA-376 §20.1.8.23) is keyed by the path PLUS both resolved endpoint
 *  colours, so a recoloured bitmap is cached and looked up separately from the
 *  raw blip. The render-orchestrator's `prefetchImages` stores each decoded
 *  source under this exact key, and the renderer computes it per anchor for the
 *  synchronous lookup. Kept here (not in the orchestrator) so both the
 *  synchronous renderer and the async orchestrator share one definition without
 *  a circular import. */
/** Painted extent of an effect-grown source drawn into a frame rectangle,
 *  or null when the source has no effect outset. */
function effectOutsetRect(
  img: CanvasImageSource, x: number, y: number, w: number, h: number,
): { x: number; y: number; width: number; height: number } | null {
  const frame = imageEffectFrame(img);
  if (!frame || !(frame.width > 0) || !(frame.height > 0)) return null;
  const size = img as { width: number; height: number };
  const sx = w / frame.width, sy = h / frame.height;
  return { x: x - frame.x * sx, y: y - frame.y * sy, width: size.width * sx, height: size.height * sy };
}

/** Axis-aligned bounds of `rect` after the picture's flips and rotation
 *  about the authored frame centre (cx, cy) — the transform paint applies,
 *  so an asymmetric effect outset is culled where it is actually painted. */
function transformedBoundsAbout(
  rect: { x: number; y: number; width: number; height: number },
  cx: number, cy: number, rotationDeg: number, flipH: boolean, flipV: boolean,
): { x: number; y: number; width: number; height: number } {
  const r = rotationDeg * Math.PI / 180, cos = Math.cos(r), sin = Math.sin(r);
  let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
  for (const [px, py] of [[rect.x, rect.y], [rect.x + rect.width, rect.y],
    [rect.x, rect.y + rect.height], [rect.x + rect.width, rect.y + rect.height]] as const) {
    const dx = (px - cx) * (flipH ? -1 : 1), dy = (py - cy) * (flipV ? -1 : 1);
    const x = cx + dx * cos - dy * sin, y = cy + dx * sin + dy * cos;
    minX = Math.min(minX, x); minY = Math.min(minY, y);
    maxX = Math.max(maxX, x); maxY = Math.max(maxY, y);
  }
  return { x: minX, y: minY, width: maxX - minX, height: maxY - minY };
}

export function imageCacheKey(
  imagePath: string,
  transform?: Duotone | BlipPixelEffects | null,
  frame?: XlsxPictureEffectFrame,
): string {
  if (!transform) return imagePath;
  // An ordered CT_Blip chain (§20.1.8.13) is keyed by an unambiguous tuple of
  // the path, the shared structural effect key (which includes the host
  // orientation) and the physical frame, because spatial effects such as blur
  // (§20.1.8.15) are measured in EMUs. A lone duotone keeps its established
  // colour-suffixed key.
  if ('effects' in transform) {
    const { widthPt, heightPt } = blipEffectFramePt(frame);
    return JSON.stringify(['blip', imagePath, blipPixelEffectsKey(transform), widthPt, heightPt]);
  }
  return `${imagePath}|duo:${transform.clr1}:${transform.clr2}`;
}

/** Authored geometry of a worksheet picture that its CT_Blip effects are
 *  evaluated against: the picture's own extent in EMUs and its host
 *  rotation/flips (§20.1.8.45/.49 rotWithShape semantics in core). */
export interface XlsxPictureEffectFrame {
  readonly cx: number;
  readonly cy: number;
  readonly srcRect?: Readonly<{ l: number; t: number; r: number; b: number }> | null;
  readonly rotation?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}

/** Physical effect frame in points. Library policy: the frame is the
 *  authored picture extent (`a:xfrm/a:ext`, else the anchor `xdr:ext`), not
 *  the zoom-dependent display rectangle, so a radius in EMUs covers the same
 *  share of the picture at every zoom and the cache identity stays stable.
 *  Without an authored extent the core falls back to 96 DPI source pixels. */
export function blipEffectFramePt(frame?: XlsxPictureEffectFrame): { widthPt: number; heightPt: number } {
  if (!(frame && Number.isFinite(frame.cx) && Number.isFinite(frame.cy) && frame.cx > 0 && frame.cy > 0)) {
    return { widthPt: 0, heightPt: 0 };
  }
  // The srcRect window is stretched over the picture, so the full source
  // frame is the picture extent divided by the visible source fraction.
  const full = stretchedSourceFrame(frame.cx / EMU_PER_PT, frame.cy / EMU_PER_PT, frame.srcRect, null);
  return { widthPt: full.width, heightPt: full.height };
}

/** Effect frame of a top-level picture anchor. */
export function imageAnchorEffectFrame(anchor: ImageAnchor): XlsxPictureEffectFrame {
  const native = anchor.nativeExtCx > 0 && anchor.nativeExtCy > 0;
  return {
    cx: native ? anchor.nativeExtCx : anchor.anchorExtCx ?? 0,
    cy: native ? anchor.nativeExtCy : anchor.anchorExtCy ?? 0,
    srcRect: anchor.srcRect ?? null,
    rotation: anchor.rotation ?? 0,
    flipH: anchor.flipH ?? false,
    flipV: anchor.flipV ?? false,
  };
}

/** Effect frame of a picture leaf inside a group: its normalized share of the
 *  group's authored extent, with the leaf's own rotation/flips. */
export function groupLeafEffectFrame(
  group: { readonly nativeExtCx: number; readonly nativeExtCy: number },
  shape: ShapeInfo,
): XlsxPictureEffectFrame {
  return {
    cx: group.nativeExtCx * shape.w,
    cy: group.nativeExtCy * shape.h,
    srcRect: shape.geom.type === 'image' ? shape.geom.srcRect ?? null : null,
    rotation: shape.rot,
    flipH: shape.flipH,
    flipV: shape.flipV,
  };
}

/** Decode-time pixel transform of a worksheet picture: its ordered CT_Blip
 *  effects (each duotone with its own palette, alpha effects in place) when it
 *  carries any, otherwise just the lone duotone. Shared by the synchronous
 *  lookup and the async decoder so both compute the same cache key. */
export function imagePixelTransform(image: {
  readonly duotone?: Duotone | null;
  readonly blipEffects?: readonly BlipEffect[] | null;
}, frame?: XlsxPictureEffectFrame): Duotone | BlipPixelEffects | null {
  return image.blipEffects?.length
    ? {
        effects: image.blipEffects,
        duotone: image.duotone ?? null,
        hostRotation: frame?.rotation ?? 0,
        hostFlipH: frame?.flipH ?? false,
        hostFlipV: frame?.flipV ?? false,
      }
    : image.duotone ?? null;
}
export type { XlsxLoadedFontSources };
// Fallback Max Digit Width when the workbook's default font isn't known.
// Calibri 11 pt at 96 DPI ≈ 8 px (Canvas2D measurement), matching the EMU
// offsets Excel 365 writes into <xdr:twoCellAnchor>. ECMA-376 §18.3.1.13
// defines MDW as the maximum rendered width among the digits 0-9 of the
// workbook's default font; measured in Excel, that is `<fonts>[0]`, not the
// Normal cell style's font (which only sets the automatic row-height
// baseline). The value depends on that font and size (e.g. Meiryo UI 10 pt
// yields MDW ≈ 6 px).
export const HEADER_W = 50;
export const HEADER_H = 22;

/**
 * Sheet-level right-to-left horizontal mirror (ECMA-376 §18.3.1.87
 * `<sheetView rightToLeft>`). The grid is always laid out left-to-right
 * internally; an RTL sheet is produced by mirroring every horizontal extent
 * about the canvas width. A left-anchored rect `[x, x + w]` maps to
 * `[canvasW - x - w, canvasW - x]`.
 *
 * Because the LTR layout puts the row-header strip at `[0, HEADER_W]` and the
 * cell area at `[HEADER_W, canvasW]`, mirroring moves the header strip to the
 * right edge and the cell area to `[0, canvasW - HEADER_W]`, matching Excel.
 *
 * This is the SINGLE source of truth for the RTL x transform. The Canvas
 * renderer, the selection overlay, and pointer hit-testing must all use it so
 * that a cell drawn at screen-x is the same cell a click at screen-x resolves
 * to, at every scroll offset. `canvasW` is the CSS-pixel width of the drawing
 * surface (`canvasArea.clientWidth`), identical to `ctx.canvas.width / dpr`.
 *
 * The transform is an involution: applying it to a screen point recovers the
 * logical-LTR point (`rtlMirrorX(rtlMirrorX(x, w, W), w, W) === x`), so the
 * same function serves both cell→px (draw) and px→cell (hit-test, with w = 0
 * for a point).
 */
export function rtlMirrorX(x: number, w: number, canvasW: number): number {
  return canvasW - x - w;
}

/** Map a logical-LTR anchored-object rectangle into sheet display space.
 * Sheet RTL mirrors placement only; the object contents and width stay intact. */
export function sheetAnchoredRectX(
  x: number,
  width: number,
  canvasWidth: number,
  rtl: boolean,
): number {
  return rtl ? rtlMirrorX(x, width, canvasWidth) : x;
}

// Thin line drawn between frozen and scrollable areas
const FREEZE_LINE_COLOR = '#7a7a7a';

/**
 * Fractional fg coverage for an ECMA-376 ST_PatternType (§18.8.22). Values are
 * derived from the spec's verbal descriptions — gray125 = 12.5% fg on bg,
 * gray0625 = 6.25%, mediumGray ≈ 50%, darkGray ≈ 75%, lightGray ≈ 25%. Hatch
 * variants (darkHorizontal etc.) approximate their average ink density.
 * Unknown values default to 1 so they render as solid fg.
 */
function patternCoverage(pt: string): number {
  switch (pt) {
    case 'solid':         return 1;
    case 'darkGray':      return 0.75;
    case 'mediumGray':    return 0.50;
    case 'lightGray':     return 0.25;
    case 'gray125':       return 0.125;
    case 'gray0625':      return 0.0625;
    // Directional hatches: visual ink ratio is roughly 50/50 at default cell
    // sizes; without a true hatch tile we blend at 50% so the cell reads as a
    // middle-tone fill rather than a solid fg block.
    case 'darkHorizontal':
    case 'darkVertical':
    case 'darkDown':
    case 'darkUp':
    case 'darkGrid':
    case 'darkTrellis':   return 0.5;
    case 'lightHorizontal':
    case 'lightVertical':
    case 'lightDown':
    case 'lightUp':
    case 'lightGrid':
    case 'lightTrellis':  return 0.25;
    default:              return 1;
  }
}

/**
 * Cache of (pattern, fg, bg, ctx scale) → CanvasPattern. Keyed by a compound
 * string so the same pattern across thousands of cells only builds the tile
 * once *for a given destination scale*. The ctx scale is part of the key
 * because pat.setTransform() pre-bakes the inverse-scale transform into the
 * pattern, and we don't want a Storybook scale=1.5 cell to reuse a cached
 * pattern from a previous scale=2 render.
 */
const PATTERN_CACHE = new Map<string, CanvasPattern | null>();

/** Forget every cached pattern. The cache is keyed by document colours, so a
 *  recycled render worker clears it before serving the next workbook (core
 *  worker/recycling-pool.ts); otherwise it would grow across workbooks. */
export function clearPatternCache(): void {
  PATTERN_CACHE.clear();
}

/**
 * Bitmaps for ECMA-376 ST_PatternType (§18.8.22). Each entry is a square tile
 * — the row count (rows.length) is the tile size in pixels, and bit
 * (size - 1) of each row is the leftmost pixel. A `1` bit places fg on the
 * tile, `0` leaves bg.
 *
 * Mixing tile sizes lets us pick the smallest square that exactly fits each
 * pattern's natural pitch: gray and diagonal families fit in 8×8, but the
 * horizontal / vertical / grid families need a 12×12 tile so dark and light
 * variants can share the same line pitch (3 px) while differing only in
 * stroke thickness (2 px vs 1 px). At 8×8 this would have forced a 4-px
 * pitch on dark vs 2-px on light — visibly different line counts instead of
 * the matched-count, different-thickness pair Excel renders.
 *
 * Values follow the long-standing Office pattern set; the spec only names
 * the patterns, never their pixel geometry.
 *
 * Coverage targets:
 *   gray125    12.5%   sparse dot  (1 dot per 8 pixels)
 *   gray0625    6.25%   very sparse (1 dot per 16 pixels)
 *   lightGray  25%      checker dot (1 in 4)
 *   mediumGray 50%      full checker
 *   darkGray   75%      inverse of lightGray
 */
const PATTERN_BITMAPS: Record<string, number[]> = {
  // ── 8×8 — gray-family dot patterns ────────────────────────────────────
  // Constructed as a single dot motif scaled up tier-by-tier — each pattern
  // is the previous one with extra dots interleaved at the same 4-row pitch.
  // gray0625 is the reference seed (4 dots / 64 ≈ 6%) and the cascade roughly
  // doubles density at each step, so all five tiers read as the same stipple
  // texture at progressively higher coverage. Some moiré at intermediate
  // zooms is acceptable per user preference; the visual continuity wins.
  gray0625:   [0b10000000, 0b00000000, 0b00001000, 0b00000000, 0b10000000, 0b00000000, 0b00001000, 0b00000000], // ≈ 6%
  gray125:    [0b10001000, 0b00000000, 0b00100010, 0b00000000, 0b10001000, 0b00000000, 0b00100010, 0b00000000], // ≈ 12%
  lightGray:  [0b10101010, 0b00000000, 0b01010101, 0b00000000, 0b10101010, 0b00000000, 0b01010101, 0b00000000], // ≈ 25%
  mediumGray: [0b10101010, 0b01010101, 0b10101010, 0b01010101, 0b10101010, 0b01010101, 0b10101010, 0b01010101], // ≈ 50%
  // 75% — distribute the empty pixels evenly across rows so the cell reads
  // as a solid darker grey instead of alternating bands.
  darkGray:   [0b01110111, 0b11011101, 0b01110111, 0b11011101, 0b01110111, 0b11011101, 0b01110111, 0b11011101], // ≈ 75%

  // ── 12×12 — horizontal / vertical (matched line count) ───────────────
  // dark* and light* share the same 4-line-per-tile count and 3-px pitch;
  // they differ only in stroke thickness — dark uses a 2-px bar and a
  // 1-px gap, light uses a 1-px line and a 2-px gap. Per user feedback
  // the visual rule is "B19 has the same number of horizontal lines as
  // B18, just thinner", so the matched-count construction is restored
  // here. The earlier "more lines in light" 8×8 attempt was Excel-wrong.
  darkHorizontal: [
    0b111111111111, 0b111111111111, 0b000000000000,
    0b111111111111, 0b111111111111, 0b000000000000,
    0b111111111111, 0b111111111111, 0b000000000000,
    0b111111111111, 0b111111111111, 0b000000000000,
  ],
  lightHorizontal: [
    0b111111111111, 0b000000000000, 0b000000000000,
    0b111111111111, 0b000000000000, 0b000000000000,
    0b111111111111, 0b000000000000, 0b000000000000,
    0b111111111111, 0b000000000000, 0b000000000000,
  ],
  // darkVertical: 2-col bars at cols 0,1 / 3,4 / 6,7 / 9,10
  //   bits set per row: 11,10 + 8,7 + 5,4 + 2,1 = 0b110110110110 = 0xDB6
  darkVertical:   Array(12).fill(0xDB6),
  // lightVertical: 1-col lines at cols 0 / 3 / 6 / 9
  //   bits set per row: 11 + 8 + 5 + 2 = 0b100100100100 = 0x924
  lightVertical:  Array(12).fill(0x924),

  // darkGrid: Excel renders this as a fine 2×2 checkerboard, not a thick
  // horizontal+vertical lattice. Each black/white "cell" is 2×2 source
  // pixels, so the cell reads as a clear "市松模様" rather than a solid
  // 50% gray (the 1×1 checkerboard mediumGray we already ship).
  darkGrid:  [0b11001100, 0b11001100, 0b00110011, 0b00110011, 0b11001100, 0b11001100, 0b00110011, 0b00110011],
  // lightGrid: a sparse grid with 4-px pitch — horizontal lines at rows
  // 0 and 4, vertical lines at cols 0 and 4. Grid cells (white squares
  // between the lines) are 3×3 source pixels, matching Excel's rendering
  // of lightGrid where the lattice is clearly larger than the dense
  // version and a true "格子" pattern is recognisable.
  lightGrid: [0b11111111, 0b10001000, 0b10001000, 0b10001000, 0b11111111, 0b10001000, 0b10001000, 0b10001000],

  // ── 8×8 — diagonals & trellis ─────────────────────────────────────────
  // darkDown / darkUp: 2-px-wide diagonal stripes every 4 cells.
  // lightDown / lightUp: 1-px-wide diagonal stripes at the same 4-cell pitch.
  darkDown:   [0b11001100, 0b01100110, 0b00110011, 0b10011001, 0b11001100, 0b01100110, 0b00110011, 0b10011001],
  lightDown:  [0b10001000, 0b01000100, 0b00100010, 0b00010001, 0b10001000, 0b01000100, 0b00100010, 0b00010001],
  darkUp:     [0b00110011, 0b01100110, 0b11001100, 0b10011001, 0b00110011, 0b01100110, 0b11001100, 0b10011001],
  lightUp:    [0b00010001, 0b00100010, 0b01000100, 0b10001000, 0b00010001, 0b00100010, 0b01000100, 0b10001000],
  // darkTrellis = darkDown | darkUp.
  darkTrellis:  [0b11111111, 0b01100110, 0b11111111, 0b10011001, 0b11111111, 0b01100110, 0b11111111, 0b10011001],
  // lightTrellis = lightDown | lightUp.
  lightTrellis: [0b10011001, 0b01100110, 0b01100110, 0b10011001, 0b10011001, 0b01100110, 0b01100110, 0b10011001],
};

/**
 * Build a repeating 8x8 tile for an ECMA-376 preset pattern. Returns null
 * for unknown pattern names so the caller can fall back to a flat colour.
 */
function hatchPattern(
  ctx: CanvasRenderingContext2D,
  pt: string,
  fgHex: string,
  bgHex: string,
): CanvasPattern | null {
  // Read the destination context's effective scale so the offscreen tile is
  // sized at the destination's device-pixel resolution. Drawing the source
  // pre-scaled keeps each "1 bit" at exactly one destination *device* pixel
  // when the rendering context is doing ctx.scale(dpr * cs) for hi-DPI /
  // Storybook zoom — without this the crisp 1-px source bits get linearly
  // resampled to 1.5–2 device px and either chunky (integer scale) or
  // blurred-out-of-existence (non-integer scale, the prior pat.setTransform
  // approach lost lightHorizontal entirely at scale=1.5).
  const t = ctx.getTransform();
  const sx = Math.max(1, Math.round(Math.hypot(t.a, t.b)));
  const sy = Math.max(1, Math.round(Math.hypot(t.c, t.d)));
  const key = `${pt}|${fgHex}|${bgHex}|${sx}|${sy}`;
  if (PATTERN_CACHE.has(key)) return PATTERN_CACHE.get(key)!;

  const rows = ownValue(PATTERN_BITMAPS, pt);
  if (!rows) {
    PATTERN_CACHE.set(key, null);
    return null;
  }

  // Square tile — size inferred from the row count. Bit (size-1) is
  // leftmost so the binary literals read left-to-right at any tile width.
  // The offscreen canvas is sized at sx × tileSize device pixels so each
  // "1 bit" becomes a sx × sy rect when the destination context's scale
  // multiplies it back. Result: the source bit lands on exactly one
  // destination device pixel regardless of the user's CSS zoom.
  const tile = rows.length;
  const off = createAuxCanvas(tile, tile);
  if (!off) { PATTERN_CACHE.set(key, null); return null; }
  const octx = off.getContext('2d') as
    | CanvasRenderingContext2D
    | OffscreenCanvasRenderingContext2D
    | null;
  if (!octx) { PATTERN_CACHE.set(key, null); return null; }

  octx.fillStyle = hexToRgba(bgHex);
  octx.fillRect(0, 0, tile, tile);
  octx.fillStyle = hexToRgba(fgHex);
  for (let y = 0; y < tile; y++) {
    const row = rows[y];
    for (let x = 0; x < tile; x++) {
      if (row & (1 << (tile - 1 - x))) octx.fillRect(x, y, 1, 1);
    }
  }

  const pat = ctx.createPattern(off, 'repeat');
  // Pre-bake an inverse-scale matrix only when the scale rounds to an
  // integer (1, 2, 3, …). Fractional inverses (e.g. 1/1.5 ≈ 0.67) trigger
  // the canvas's bilinear pattern resampler and smear 1-px features into
  // a uniform half-tone — which is exactly what wiped out lightHorizontal
  // at Storybook scale=1.5. For non-integer ctx scales we leave the tile
  // unscaled and accept ~1.5-device-px bits (slightly chunky but crisp).
  if (pat && typeof DOMMatrix !== 'undefined' && (sx >= 2 || sy >= 2)) {
    const m = new DOMMatrix();
    m.scaleSelf(1 / sx, 1 / sy);
    pat.setTransform(m);
  }
  PATTERN_CACHE.set(key, pat);
  return pat;
}

/**
 * Paint a cell background according to its <patternFill> / <gradientFill>.
 *
 * ECMA-376 §18.8.20 / §18.8.22 specifies fg/bg defaults: when the colour
 * children are absent, fg defaults to the system foreground (black) and bg
 * to the system background (white). Without those defaults the directional
 * hatches that Excel emits with no explicit colours (`<patternFill
 * patternType="darkHorizontal"/>` etc.) would render as nothing because
 * the prior gate required a non-null fgColor.
 *
 * Returns true when the cell was painted so the caller can short-circuit
 * the Table / PivotTable style fill beneath it.
 */
function paintCellPatternFill(
  ctx: CanvasRenderingContext2D,
  fill: CellFill,
  x: number, y: number, w: number, h: number,
): boolean {
  if (fill.gradient && fill.gradient.stops.length > 0) {
    ctx.fillStyle = buildGradientFill(ctx, fill.gradient, x, y, w, h);
    ctx.fillRect(x, y, w, h);
    return true;
  }
  const pt = fill.patternType;
  if (!pt || pt === 'none') return false;
  const fg = fill.fgColor ?? '000000';
  const bg = fill.bgColor ?? 'FFFFFF';
  if (pt === 'solid') {
    ctx.fillStyle = hexToRgba(fg);
    ctx.fillRect(x, y, w, h);
    return true;
  }
  const hatch = hatchPattern(ctx, pt, fg, bg);
  if (hatch) {
    ctx.fillStyle = hatch;
  } else {
    const coverage = patternCoverage(pt);
    ctx.fillStyle = coverage >= 1
      ? hexToRgba(fg)
      : blendHex(fg, bg, coverage);
  }
  ctx.fillRect(x, y, w, h);
  return true;
}

/**
 * Build a Canvas gradient object for an xlsx `<gradientFill>`. Linear uses
 * the degree attribute (0° = left→right, 90° = top→bottom). Path gradients
 * radiate from a rectangular inner bounds defined by left/right/top/bottom
 * as fractions of the cell.
 */
function buildGradientFill(
  ctx: CanvasRenderingContext2D,
  g: GradientFillSpec,
  x: number, y: number, w: number, h: number,
): CanvasGradient {
  let grad: CanvasGradient;
  if (g.gradientType === 'path') {
    // Use the inner rectangle's center as the radial origin; radius spans to
    // the farthest cell corner so stop=1 always reaches a cell edge.
    const cxg = x + w * (g.left + (1 - g.right - g.left) / 2);
    const cyg = y + h * (g.top + (1 - g.bottom - g.top) / 2);
    const r = Math.hypot(Math.max(cxg - x, x + w - cxg), Math.max(cyg - y, y + h - cyg));
    grad = ctx.createRadialGradient(cxg, cyg, 0, cxg, cyg, r);
  } else {
    // Linear: rotate around the cell's center and extend to the bounds.
    const rad = (g.degree * Math.PI) / 180;
    const cxg = x + w / 2;
    const cyg = y + h / 2;
    const ext = (Math.abs(Math.cos(rad)) * w + Math.abs(Math.sin(rad)) * h) / 2;
    grad = ctx.createLinearGradient(
      cxg - Math.cos(rad) * ext, cyg - Math.sin(rad) * ext,
      cxg + Math.cos(rad) * ext, cyg + Math.sin(rad) * ext,
    );
  }
  for (const stop of g.stops) {
    const pos = Math.min(1, Math.max(0, stop.position));
    grad.addColorStop(pos, hexToRgba(stop.color));
  }
  return grad;
}

/** Parse an A1-style cell reference to 1-based row/col. Aliased to the shared
 *  {@link parseA1} so the renderer, data-validation and the comment popup all
 *  agree on ref parsing (the shared form also tolerates `$`-absolute markers). */
const parseA1Ref = parseA1;

/** Linear-interpolate two #RRGGBB values in RGB space at coverage fg weight. */
function blendHex(fgHex: string, bgHex: string, fgCoverage: number): string {
  const fh = fgHex.replace('#', '');
  const bh = bgHex.replace('#', '');
  const [fr, fg, fb] = hexRgb(fh);
  const [br, bg, bb] = hexRgb(bh);
  const c = Math.min(1, Math.max(0, fgCoverage));
  const r = Math.round(fr * c + br * (1 - c));
  const g = Math.round(fg * c + bg * (1 - c));
  const b = Math.round(fb * c + bb * (1 - c));
  return `rgb(${r},${g},${b})`;
}

function resolveXf(styles: Styles, styleIndex: number): { font: CellFont; fill: CellFill; border: Border; xf: CellXf } {
  const xf: CellXf = cellXfAt(styles, styleIndex) ?? {
    fontId: 0, fillId: 0, borderId: 0, numFmtId: 0, alignH: null, alignV: null, wrapText: false,
  };
  const font: CellFont = styles.fonts[xf.fontId] ?? { bold: false, italic: false, underline: false, strike: false, size: DEFAULT_FONT_SIZE, color: null, name: null };
  const fill: CellFill = styles.fills[xf.fillId] ?? { patternType: 'none', fgColor: null, bgColor: null };
  const border: Border = styles.borders[xf.borderId] ?? { left: null, right: null, top: null, bottom: null };
  return { font, fill, border, xf };
}

function colToLetter(col: number): string {
  let result = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    col = Math.floor((col - 1) / 26);
  }
  return result;
}

function drawAutoFilterArrow(ctx: CanvasRenderingContext2D, cx: number, cy: number, cw: number, ch: number): void {
  const sz = Math.max(6, Math.round(Math.min(cw, ch) * 0.45));
  const x = cx + cw - sz - 1;
  const y = cy + ch - sz - 1;
  ctx.save();
  ctx.fillStyle = '#D0D0D0';
  ctx.fillRect(x, y, sz, sz);
  ctx.fillStyle = '#444444';
  const tri = sz * 0.55;
  const tx = x + (sz - tri) / 2;
  const ty = y + (sz - tri * 0.5) / 2;
  ctx.beginPath();
  ctx.moveTo(tx, ty);
  ctx.lineTo(tx + tri, ty);
  ctx.lineTo(tx + tri / 2, ty + tri * 0.5);
  ctx.closePath();
  ctx.fill();
  ctx.restore();
}

/** Flatten the worksheet's parsed `sparklineGroups` into a per-cell render
 *  model. Each Sparkline inherits its group's formatting; min/max are
 *  computed from the values when the group's `*AxisType` is `individual`,
 *  shared across the group when `group`, or taken from `manualMin/Max` when
 *  `custom`. The renderer can then look up `row:col` and call core's
 *  `renderSparkline` without further work. */
function buildSparklineMap(worksheet: Worksheet): Map<string, SparklineModel> {
  const map = new Map<string, SparklineModel>();
  const identity = coordinateIndexIdentity(
    worksheet,
    'worksheet-sparkline-index',
    'index-sparkline-coordinates',
  );
  for (const g of worksheet.sparklineGroups ?? []) {
    // Group-wide min/max if needed.
    let groupMin = Infinity, groupMax = -Infinity;
    if (g.minAxisType === 'group' || g.maxAxisType === 'group') {
      for (const sl of g.sparklines) {
        for (const v of sl.values) {
          if (typeof v === 'number') {
            if (v < groupMin) groupMin = v;
            if (v > groupMax) groupMax = v;
          }
        }
      }
      if (!isFinite(groupMin) || !isFinite(groupMax)) {
        groupMin = 0; groupMax = 1;
      }
    }
    for (const sl of g.sparklines) {
      const numeric = sl.values.filter((v): v is number => typeof v === 'number');
      const indMin = numeric.length ? Math.min(...numeric) : 0;
      const indMax = numeric.length ? Math.max(...numeric) : 1;
      const min = g.minAxisType === 'custom' && typeof g.manualMin === 'number'
        ? g.manualMin
        : g.minAxisType === 'group' ? groupMin : indMin;
      const max = g.maxAxisType === 'custom' && typeof g.manualMax === 'number'
        ? g.manualMax
        : g.maxAxisType === 'group' ? groupMax : indMax;
      setCoordinateIndexValue(map, `${sl.row}:${sl.col}`, {
        kind: g.kind,
        values: sl.values,
        min,
        max,
        displayEmptyCellsAs: (g.displayEmptyCellsAs === 'zero' || g.displayEmptyCellsAs === 'span')
          ? g.displayEmptyCellsAs
          : 'gap',
        displayXAxis: g.displayXAxis,
        lineWeight: g.lineWeight,
        markers: g.markers,
        high: g.high,
        low: g.low,
        first: g.first,
        last: g.last,
        negative: g.negative,
        colorSeries: g.colorSeries,
        colorNegative: g.colorNegative,
        colorAxis: g.colorAxis,
        colorMarkers: g.colorMarkers,
        colorFirst: g.colorFirst,
        colorLast: g.colorLast,
        colorHigh: g.colorHigh,
        colorLow: g.colorLow,
      }, identity);
    }
  }
  return map;
}

// ────────────────────────────────────────────────────────────────
// Render one rectangular region of cells
// ────────────────────────────────────────────────────────────────
function renderQuadrant(
  ctx: CanvasRenderingContext2D,
  rc: RenderContext,
  startRow: number, startCol: number,
  colWidths: number[], rowHeights: number[],
  colIndices: readonly number[], rowIndices: readonly number[],
  pixOffsetX: number, pixOffsetY: number,
  originX: number, originY: number,
  clipX: number, clipY: number, clipW: number, clipH: number,
  cjkFallback?: CjkLang,
): void {
  if (clipW <= 0 || clipH <= 0) return;

  const { styles, cellMap, mergeAnchorMap, mergeSkipSet, cfOf, cs, dpr } = rc;
  // One numFmt index, built at the first formatted cell, for the rest of
  // this pass (`styles` is library-owned parsed data; see indexStyleNumFmts).
  let numFmtIndex: StyleNumFmtIndex | undefined;
  const numCols = colWidths.length;
  const numRows = rowHeights.length;
  const visibleRows = new Set(rowIndices);
  const visibleCols = new Set(colIndices);

  // RTL grid mirror (ECMA-376 §18.3.1.87). Maps a left-anchored cell rect
  // [x, x+w] to its mirror [canvasW - x - w, canvasW - x] within the
  // cell-area band. Because the LTR cell area is [hw, canvasW] and the RTL
  // cell area is [0, canvasW - hw] (header strip moves to the right), the
  // transform for any cell/quadrant collapses to `canvasW - x - w`. Applied
  // to every column x (so fills, borders, gridlines, text positions, merge
  // spans and the clip rect all mirror) while leaving glyphs un-flipped and
  // cell-level left/right alignment physical.
  const mirrorX = (x: number, w: number): number => rc.rtl ? rtlMirrorX(x, w, rc.canvasW) : x;

  // Canvas x for each column
  const colXs: number[] = [];
  let x = -pixOffsetX;
  for (let ci = 0; ci < numCols; ci++) {
    colXs.push(x);
    x += colWidths[ci];
  }

  // Canvas y for each row
  const rowYs: number[] = [];
  let y = -pixOffsetY;
  for (let ri = 0; ri < numRows; ri++) {
    rowYs.push(y);
    y += rowHeights[ri];
  }

  ctx.save();
  ctx.beginPath();
  ctx.rect(mirrorX(clipX, clipW), clipY, clipW, clipH);
  ctx.clip();

  // Deferred text drawing. Excel renders cell text on top of *all* cell
  // backgrounds, so a left-aligned overflow into an adjacent empty cell with
  // a white fill stays visible. If we drew fill+text per cell in one pass,
  // the next cell's fill would overpaint the previous cell's overflow.
  const textTasks: Array<() => void> = [];

  // Deferred merged-cell border drawing. Cell gridlines (#d0d0d0) are stroked
  // interleaved with cell borders inside the grid loop, at each cell's right +
  // bottom edge. For a 1×1 cell that ordering is harmless (within a row the
  // left neighbour is visited — and draws its right gridline — before the cell
  // strokes its own left border over it). A merged anchor, however, draws its
  // border ONCE at full span height/width during the anchor's row, while the
  // cells in the column to the left of the covered rows are visited in LATER
  // rows and stroke their right gridline over the merge's already-drawn left
  // border — shaving a device column off it (sample-30 B14:B23 left edge read
  // thinner/greyer below the anchor). Excel treats an explicit cell border as
  // replacing the gridline on that edge, so the merge perimeter must sit above
  // every gridline. Defer it to a pass flushed after the whole grid loop (but
  // before text, which stays on top — same z-order as the per-cell path).
  const mergeBorderTasks: Array<() => void> = [];

  // Deferred NON-merged cell borders + table-style overlays. Two-pass painting:
  // every cell fill (and the gray sheet gridlines) is laid down in the main
  // loop (pass 1); all styled cell borders run here (pass 2), AFTER every fill.
  // This removes the latent "a neighbour's fill over-paints a shared border"
  // bug structurally — once borders are deferred past all fills, no fill can
  // erase them — so the old `invertedTop`/`invertedLeft` inherit-and-repair
  // mechanism is gone (only genuine conflict resolution via `pickStrongerEdge`
  // remains). Mirrors docx PR #545 and the pptx renderer's two-pass order.
  const borderTasks: Array<() => void> = [];

  // Conditional formats that give or clear an edge; the dxfs are asked first,
  // as few have a border at all.
  const formatsEdges = (styles.dxfs ?? []).some(({ border: b }) =>
    b && (b.left?.style || b.right?.style || b.top?.style || b.bottom?.style));

  const weighsFormats = formatsEdges && (rc.worksheet.conditionalFormats ?? []).some(cf => cf.firstMatch);
  const ownEdge = (row: number, col: number, side: 'left' | 'right' | 'top' | 'bottom'): BorderEdge | null => {
    const cell = cellMap.get(`${row}:${col}`);
    return cell ? resolveXf(styles, effectiveCellStyleIndex(rc.worksheet, cell, col)).border[side] ?? null : null;
  };

  /** A cell's edge as the neighbour across it leaves it. A conditional format
   *  that gives or clears the edge of either cell stands above the own edges of
   *  both, whatever their weight, and one that gives it above one that clears
   *  it (Windows Excel PDFs of 22 cases on all four sides). Two given edges,
   *  and two own ones where the neighbour would not draw its own (`adopts`),
   *  leave the stronger. A hidden neighbour takes no part.
   *
   *  Where only the first matching format of a block applies (`firstMatch`),
   *  an edge that a format gives is weighed like an own one. */
  const sharedEdge = (
    own: BorderEdge | null | undefined, format: BorderEdge | null | undefined,
    row: number, col: number, facingSide: 'left' | 'right' | 'top' | 'bottom', adopts: boolean,
  ): BorderEdge | null => {
    const edge = own ?? null;
    if (!(facingSide === 'top' || facingSide === 'bottom' ? rc.rowAxis.sizeOf(row) : rc.colAxis.sizeOf(col))) {
      return edge;
    }
    const over = formatsEdges ? cfOf(row, col).border?.[facingSide] : undefined;
    if (weighsFormats) {
      if (!adopts) return edge;
      const facing = over?.style ? over : ownEdge(row, col, facingSide);
      return facing?.style ? pickStrongerEdge(edge, facing) : edge;
    }
    const given = over?.style && over.style !== 'none' ? over : null;
    const givenHere = format?.style && format.style !== 'none';
    // The neighbour draws the edge it is given; here it only hides this one.
    if (given && !givenHere) return adopts ? given : null;
    if (over?.style && !given && !givenHere) return null;
    if (given) return pickStrongerEdge(edge, given);
    if (format?.style || !adopts) return edge;
    const facing = ownEdge(row, col, facingSide);
    return facing?.style ? pickStrongerEdge(own, facing) : edge;
  };

  // Pre-pass: merge cells whose anchor lies outside this viewport quadrant but whose
  // span overlaps it (e.g. scrolled past the anchor row/col, or the anchor is in a
  // frozen quadrant while we are rendering the scrollable quadrant).
  for (const mc of rc.worksheet.mergeCells ?? []) {
    const aRow = mc.top, aCol = mc.left;
    // If anchor is within the main loop range, skip — handled normally below.
    if (visibleRows.has(aRow) && visibleCols.has(aCol)) continue;
    // Skip if merge span has no overlap with this viewport.
    if (!rowIndices.some((row) => row >= mc.top && row <= mc.bottom)) continue;
    if (!colIndices.some((col) => col >= mc.left && col <= mc.right)) continue;

    const info = rc.mergeAnchorMap.get(`${aRow}:${aCol}`);
    if (!info) continue;

    // Sparse cumulative axes keep far off-screen anchors O(log custom bands)
    // instead of walking every intervening row/column.
    let aCx = originX - pixOffsetX
      + rc.colAxis.offsetOf(aCol) - rc.colAxis.offsetOf(startCol);
    let aCy = originY - pixOffsetY
      + rc.rowAxis.offsetOf(aRow) - rc.rowAxis.offsetOf(startRow);

    const cW = info.totalW, cH = info.totalH;
    // Cull by the full merge rectangle, as the main loop culls merge anchors.
    // A merge wholly outside the clip contributes nothing visible; its shared
    // edge is left to the first-column edge handling of the visible cell.
    if (aCx + cW <= clipX || aCx >= clipX + clipW || aCy + cH <= clipY || aCy >= clipY + clipH) {
      continue;
    }
    aCx = mirrorX(aCx, cW);
    const key = `${aRow}:${aCol}`;
    const cell = rc.cellMap.get(key);
    const { font, fill, border, xf } = resolveXf(
      styles, effectiveCellStyleIndex(rc.worksheet, cell, aCol),
    );
    const cf = cfOf(aRow, aCol);
    const effectiveFill = cf.fill ?? fill;
    // Same layers as the main path's merged anchor: the Table / PivotTable
    // style fill under the cell's own fill, and its font beneath CF.
    const styleFormat = rc.structuredStyleMap.get(key);

    if (!paintCellPatternFill(ctx, effectiveFill, aCx, aCy, cW, cH) && styleFormat?.fill) {
      paintCellPatternFill(ctx, styleFormat.fill, aCx, aCy, cW, cH);
    }
    paintDataBar(ctx, cf.dataBar, aCx, aCy, cW, cH);
    // Defer this off-screen-anchored merge's border too: its in-viewport span
    // is exposed to the same gridline overpaint (left-column cells in the
    // covered rows stroke their right gridline over it in the main loop). Note
    // this pre-pass draws its own text *inline* below (the main loop defers
    // text via `textTasks`), so the deferred border ends up above this cell's
    // text rather than below it — visible only if a *thick* border grazed the
    // padding-inset, clipped text of an off-screen-anchored merge. Routing this
    // pre-pass text through `textTasks` for full gridline<border<text parity is
    // a follow-up; the current order is visually inert.
    const mergedBorder = resolveMergeBorder(border, aRow, aCol, info.right, info.bottom, rc.cellMap, styles);
    const preBorder = mergeBorders(mergedBorder, cf.border);
    mergeBorderTasks.push(() => renderBorder(ctx, preBorder, aCx, aCy, cW, cH, dpr));

    if (!cell) continue;
    const unfitted = formatCellValueWithColor(cell, styles, cf.numFmt, rc.worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), rc.regionalFormat);
    if (!unfitted.text || (unfitted.text === '0' && rc.worksheet.showZeros === false)) continue;
    if (cf.hideValue) {
      paintCellIcon(ctx, cf.iconSet, aCx, aCy, cW, cH, cellIconPad(cf.iconSet, font.size, cs), xf, true);
      continue;
    }

    const fontForDraw = layeredCellFont(font, cf, styleFormat);
    const fontCss = ctx.font = buildFont(ctx, fontForDraw, cs, cjkFallback, unfitted.text);
    const hyperlinkUrl = rc.hyperlinkMap.get(key);
    // Colour precedence (as the main path): hyperlink theme colour >
    // conditional-formatting font colour > number-format section colour
    // ([Red] etc., §18.8.30) > Table / PivotTable style colour > the cell's
    // own font colour (a cell's own colour beats the style's; see
    // styleFontColor).
    const tableFontColor = styleFontColor(styleFormat, xf);
    const textColor = hyperlinkUrl
      ? '#0563C1'
      : (cf.fontColor ?? unfitted.color ?? tableFontColor ?? font.color);
    ctx.fillStyle = textColor ? hexToRgba(textColor) : '#000000';

    const paddingX = 3, paddingY = 2;
    const alignH = cellHorizontalAlignment(cell, xf, unfitted);
    const alignV = xf.alignV ?? 'bottom';
    const indent = cellInsets(ctx, xf, alignH, cellIndentPx(ctx, rc.worksheet, xf, cs), unfitted);
    // The icon of an icon set is painted and its width reserved as in the
    // main loop, so neither the icon nor the text changes when the anchor
    // scrolls out of view.
    const iconW = cellIconPad(cf.iconSet, font.size, cs);
    paintCellIcon(ctx, cf.iconSet, aCx, aCy, cW, cH, iconW, xf);
    const leftPad = paddingX + indent.left + iconW;
    // The cell less the indent of a right-aligned value: what its text is
    // placed in.
    const textCellW = cW - indent.right;
    // A General number shortens to the merged width (issue #2179) exactly as
    // in the main loop.
    const fit = fitNumberToCell(ctx, rc, cell, unfitted, xf, fontForDraw, fontCss, alignH, cW, iconW, indent.authored, cjkFallback);
    const formatted = fit.formatted;
    // The value as it paints: one line unless it breaks lines, in its painted
    // form (symbol-encoded faces, symbol-paint.ts).
    const breaksLines = cellBreaksLines(cell, xf);
    const isStacked = xf.textRotation === 255;
    const keepsLineFeeds = breaksLines || isStacked;
    const text = keepsLineFeeds ? formatted.text : unwrappedLineText(formatted.text);
    const painted = cellSymbolPaint(ctx, fontForDraw, text, cs, cjkFallback);
    if (painted.font !== fontForDraw) ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);

    ctx.save();
    ctx.beginPath();
    ctx.rect(aCx, aCy, cW, cH);
    ctx.clip();

    if (formatted.fill) {
      drawHashFill(ctx, aCx, aCy, cW, cH, alignV, fontForDraw, cs, rc.canvasW, cjkFallback, fit.hashCount === undefined
        ? undefined : { count: fit.hashCount, x: aCx, width: cW, iconW });
      ctx.restore();
      continue;
    }

    let textX: number;
    if (alignH === 'right') { textX = aCx + textCellW - paddingX; ctx.textAlign = 'right'; }
    else if (alignH === 'center') { textX = aCx + cW / 2; ctx.textAlign = 'center'; }
    else { textX = aCx + leftPad; ctx.textAlign = 'left'; }
    if (!isStacked && !text.includes('\n')) {
      condenseToCell(ctx, fit.shownAdvance, numberPaintRoom(alignH, textCellW, leftPad - paddingX, paddingX), textX);
    }

    // Text layout mirrors the main loop's merged-anchor path (see the
    // `breaksLines` branches below): such cells split into lines via
    // wrapTextLines / layoutRichTextLines and flow vertically per alignV.
    // Using the same code keeps the off-screen-anchor pre-pass and the
    // in-viewport-anchor path identical, so a merged cell renders the same
    // text whether or not its top-left anchor cell is scrolled out of view.
    // Rich runs take the table style's font color by the measured run rule
    // (richRunsWithTableColor); runs without <rPr> through the base font.
    const tableRunColor = tableRunFontColor(styleFormat, xf);
    const rawRuns = paintedCellRuns(cell, keepsLineFeeds);
    const richBaseFont = tableRunColor != null ? { ...fontForDraw, color: tableRunColor } : fontForDraw;
    const colouredRuns = rawRuns && richRunsWithTableColor(rawRuns, tableRunColor);
    // A plain value in two faces paints as runs (symbolRichRuns), as in the
    // main loop.
    const symbolRuns = symbolRichRuns(ctx, colouredRuns, richBaseFont, cs, cjkFallback, painted);
    const runBase = symbolRuns && !colouredRuns?.length
      ? { ...fontForDraw, color: textColor, underline: fontForDraw.underline || !!hyperlinkUrl } : richBaseFont;
    const runs = symbolRuns ?? colouredRuns;
    const hasRichText = runs && runs.length > 0;

    if (isStacked) {
      drawStackedText(
        ctx, stackedSlots(ctx, hasRichText ? paintedSlots(runs, runBase) : plainSlots(text, painted, textColor)),
        stackedBreaks(cell, xf),
        { x: aCx, y: aCy, width: cW, height: cH, alignH: xf.alignH ?? 'general', alignV,
          leftPad: paddingX + iconW, paddingX, paddingY,
          ...stackedRoom(ctx, rc.worksheet, xf, cs, aRow, mc.bottom) },
        cs, hasRichText ? cf.fontColor : undefined, cjkFallback,
      );
      ctx.restore();
      continue;
    }

    const geom: RichCellGeom = {
      alignH, alignV, cx: aCx, cy: aCy, cellW: textCellW, cellH: cH, leftPad, paddingX, paddingY,
      lineFeedsOnly: breaksAtLineFeedsOnly(cell, xf),
    };
    if (shrinksToFit(cell, xf)) {
      const width = symbolRuns
        ? richRunSegments(ctx, symbolRuns, runBase, cs, cjkFallback).reduce((sum, seg) => sum + seg.width, 0)
        : ctx.measureText(painted.text).width;
      ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);
      shrinkToCell(ctx, width, textCellW - leftPad - paddingX, textX, geom);
    }
    if (breaksLines && hasRichText) {
      // Same helper as the in-viewport wrap path so an off-screen-anchored merge
      // renders identical wrapped rich text — per-run fonts, super/subscript,
      // underline/strike, and bidi (previously this pre-pass drew only plain
      // per-segment fonts).
      drawWrappedRichText(
        ctx, runs, runBase,
        geom,
        cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
      );
    } else if (breaksLines) {
      drawWrappedPlainText(
        ctx,
        painted.text,
        textX,
        painted.font,
        geom,
        cs,
      );
    } else if (hasRichText) {
      // Non-wrap rich text — same helper as the in-viewport path so an
      // off-screen-anchored merge renders identical per-run text on one line
      // instead of joined base-font text.
      drawNonWrapRichText(
        ctx, runs, runBase,
        geom,
        cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
      );
    } else {
      const { baseline, textY } = singleLineVerticalAnchor(geom);
      ctx.textBaseline = baseline;
      ctx.fillText(painted.text, textX, textY);
    }
    ctx.restore();
  }

  for (let ri = 0; ri < numRows; ri++) {
    const rowIndex = rowIndices[ri];
    const cy = originY + rowYs[ri];
    const ch = rowHeights[ri];
    const rowOutsideClip = cy + ch <= clipY || cy >= clipY + clipH;
    if (rowOutsideClip) {
      // A merge anchor can remain in the materialized row-band list after its
      // own row rectangle has scrolled behind the header. Keep that row alive
      // when the full merged height still intersects the pane; the per-cell
      // cull below performs the corresponding exact rectangle check.
      const mergedRowIntersects = colIndices.some((colIndex) => {
        const merge = mergeAnchorMap.get(`${rowIndex}:${colIndex}`);
        return merge != null && cy + merge.totalH > clipY && cy < clipY + clipH;
      });
      if (!mergedRowIntersects) continue;
    }

    // Pre-compute centerContinuous ranges in this row. ECMA-376 §18.18.40:
    // a contiguous run of cells whose alignment is `centerContinuous` is
    // treated as a single visual span — Excel hides the default gridlines
    // *and* the explicit cell borders inside the run, so the run reads as
    // one merged-looking span with only the outer perimeter visible.
    //
    // A run is bounded by either (a) a non-centerContinuous cell, or
    // (b) another centerContinuous cell that itself carries a value —
    // the spec says spanned cells reference the same style id while only
    // the anchor holds the displayed value. Two anchors in a row therefore
    // mean two adjacent runs, with the border between them visible.
    const suppressRightGridCol = new Set<number>();
    const suppressLeftGridCol = new Set<number>();
    let runStart = -1;
    const closeRun = (endExclusive: number) => {
      if (runStart >= 0 && endExclusive - runStart >= 2) {
        for (let k = runStart; k < endExclusive - 1; k++) suppressRightGridCol.add(k);
        for (let k = runStart + 1; k < endExclusive; k++) suppressLeftGridCol.add(k);
      }
      runStart = -1;
    };
    for (let ci = 0; ci <= numCols; ci++) {
      let isCC = false;
      let hasValue = false;
      if (ci < numCols && colIndices[ci] <= rc.selectionLastCol) {
        const ckey = `${rowIndex}:${colIndices[ci]}`;
        if (!mergeSkipSet.has(ckey) && !mergeAnchorMap.has(ckey)) {
          const c = cellMap.get(ckey);
          const cXf = resolveXf(
            styles, effectiveCellStyleIndex(rc.worksheet, c, colIndices[ci]),
          ).xf;
          isCC = cXf.alignH === 'centerContinuous';
          hasValue = !!(c && c.value && c.value.type !== 'empty');
        }
      }
      if (!isCC) {
        closeRun(ci);
      } else if (hasValue && runStart >= 0 && ci > runStart) {
        // New anchor: close previous run [runStart, ci) and start a fresh one.
        closeRun(ci);
        runStart = ci;
      } else if (runStart < 0) {
        runStart = ci;
      }
    }

    // Measured overflow overscan can prepend columns before the pane's first
    // viewport column (off-screen anchors, or frozen-column anchors drawn in
    // the scrollable pane). That first column keeps its first-column edge
    // handling unless the prepended column beside it is painted, in which
    // case that cell strokes the shared edge itself.
    let leftNeighbourCulled = true;
    for (let ci = 0; ci < numCols; ci++) {
      const colIndex = colIndices[ci];
      const ltrCx = originX + colXs[ci];
      const cw = colWidths[ci];
      const leftCulled = colIndex === rc.firstViewportCol && leftNeighbourCulled;
      // Cull against the (un-mirrored) clip band — visibility is preserved
      // by the mirror, so the LTR test is correct for both directions.
      const key = `${rowIndex}:${colIndex}`;
      if (mergeSkipSet.has(key)) {
        // A covered cell is painted (by its anchor or the pre-pass) only
        // where its own band reaches the clip.
        leftNeighbourCulled = ltrCx + cw <= clipX || ltrCx >= clipX + clipW;
        continue;
      }

      // Use the authored merge rectangle for virtualization. A merge anchor's
      // own row/column band may remain materialized while that single band is
      // already fully clipped; Excel keeps painting the anchor until the full
      // merged range has left the pane.
      const mergeInfo = mergeAnchorMap.get(key);
      const cellW = mergeInfo ? mergeInfo.totalW : cw;
      const cellH = mergeInfo ? mergeInfo.totalH : ch;
      const horizontallyOutside = ltrCx + cellW <= clipX || ltrCx >= clipX + clipW;
      const verticallyOutside = cy + cellH <= clipY || cy >= clipY + clipH;
      if (
        verticallyOutside ||
        (horizontallyOutside && !rc.overflowTextAnchors.has(key))
      ) {
        leftNeighbourCulled = true;
        continue;
      }
      leftNeighbourCulled = false;
      // Mirror the cell's canvas x for RTL. Uses the *full* drawn width
      // (merge span included) so the rect lands at the correct mirror band.
      const cx = mirrorX(ltrCx, cellW);

      const cell = cellMap.get(key);
      const styleIndex = effectiveCellStyleIndex(rc.worksheet, cell, colIndex);
      const { font, fill, border, xf } = resolveXf(styles, styleIndex);
      const cf = cfOf(rowIndex, colIndex);
      const effectiveFill = cf.fill ?? fill;
      // Background fill (base or CF override). ECMA-376 §18.8.22 ST_PatternType.
      // - solid/gray*: blend fgColor with bgColor at the pattern's fg coverage.
      // - directional hatches (dark/light Horizontal/Vertical/Down/Up/Grid/
      //   Trellis): render via a small repeating tile using createPattern so
      //   the hatch actually shows, rather than approximating as a blend.
      let hasCellBackground = paintCellPatternFill(ctx, effectiveFill, cx, cy, cellW, cellH);
      // Table / PivotTable style fill (§18.8.41) under the cell's own fill.
      const styleFormat = rc.structuredStyleMap.get(key);
      if (!hasCellBackground && styleFormat?.fill) {
        hasCellBackground = paintCellPatternFill(ctx, styleFormat.fill, cx, cy, cellW, cellH);
      }

      // Comment indicator triangle — drawn above fill but below borders so
      // borders still read cleanly around the cell edge.
      if (rc.commentCells.has(key)) {
        drawCommentMarker(ctx, cx, cy, cellW, cellH);
      }

      paintDataBar(ctx, cf.dataBar, cx, cy, cellW, cellH);

      // Sparkline (Office 2010 x14:sparklineGroup). Drawn after the cell
      // background but before borders / text so borders frame the sparkline
      // and any cell text overlays it (matches Excel's z-order, and lets
      // a label like "Trend" share the same cell as the sparkline).
      const sparkModel = rc.sparklineMap.get(key);
      if (sparkModel) {
        renderSparkline(ctx, { x: cx, y: cy, w: cellW, h: cellH }, sparkModel);
      }

      // Grid lines – draw only right + bottom edges once per cell (avoids double-drawing at
      // shared cell boundaries). crispOffset snaps each line onto the device
      // pixel grid so we get a crisp 1-device-pixel result at any dpr (a fixed
      // 0.5/dpr offset blurs at even device widths, e.g. dpr=3).
      // Skipped when the sheet has `<sheetView showGridLines="0">` (View →
      // Gridlines unchecked; ECMA-376 §18.3.1.83).
      if (rc.worksheet.isChartSheet !== true
          && rc.worksheet.showGridlines !== false
          && !hasCellBackground) {
        ctx.strokeStyle = '#d0d0d0';
        ctx.lineWidth = 0.5;
        ctx.beginPath();
        if (!suppressRightGridCol.has(ci)) {
          const rx = cx + cellW + crispOffset(cx + cellW, 0.5, dpr);  // right edge
          ctx.moveTo(rx, cy);
          ctx.lineTo(rx, cy + cellH);
        }
        const by = cy + cellH + crispOffset(cy + cellH, 0.5, dpr);    // bottom edge
        ctx.moveTo(cx, by);
        ctx.lineTo(cx + cellW, by);
        if (ri === 0) {                            // top edge for first row
          const ty = cy + crispOffset(cy, 0.5, dpr);
          ctx.moveTo(cx, ty);
          ctx.lineTo(cx + cellW, ty);
        }
        if (leftCulled) {                          // left edge for first column
          const lx = cx + crispOffset(cx, 0.5, dpr);
          ctx.moveTo(lx, cy);
          ctx.lineTo(lx, cy + cellH);
        }
        ctx.stroke();
      }

      // Cell borders (base + any CF borders overlaid via per-edge merge).
      // For merged anchors, combine the anchor's border with the right/bottom
      // edges from the constituent cells on those edges (ECMA-376 §18.3.1.55).
      const baseBorder = mergeInfo
        ? resolveMergeBorder(border, rowIndex, colIndex, mergeInfo.right, mergeInfo.bottom, cellMap, styles)
        : border;
      let mergedBorder = mergeBorders(baseBorder, cf.border);
      // Table / PivotTable style edges (§18.8.41) fill the edges the cell
      // leaves unset.
      if (styleFormat) {
        mergedBorder = {
          ...mergedBorder,
          top: mergedBorder.top?.style ? mergedBorder.top : (styleFormat.top ?? mergedBorder.top),
          bottom: mergedBorder.bottom?.style ? mergedBorder.bottom : (styleFormat.bottom ?? mergedBorder.bottom),
          left: mergedBorder.left?.style ? mergedBorder.left : (styleFormat.left ?? mergedBorder.left),
          right: mergedBorder.right?.style ? mergedBorder.right : (styleFormat.right ?? mergedBorder.right),
        };
      }
      // An edge that a conditional format clears (`none`) has now hidden the
      // cell's and the table style's edge; from here on it is simply absent.
      if (cf.border) {
        const drawn = (edge: BorderEdge | null | undefined) => (edge?.style === 'none' ? null : edge ?? null);
        mergedBorder = {
          ...mergedBorder,
          left: drawn(mergedBorder.left), right: drawn(mergedBorder.right),
          top: drawn(mergedBorder.top), bottom: drawn(mergedBorder.bottom),
        };
      }
      // centerContinuous: hide internal vertical borders so the run reads as
      // one visual span (matches Excel — see precompute block above).
      if (suppressRightGridCol.has(ci) || suppressLeftGridCol.has(ci)) {
        mergedBorder = {
          ...mergedBorder,
          left: suppressLeftGridCol.has(ci) ? null : mergedBorder.left,
          right: suppressRightGridCol.has(ci) ? null : mergedBorder.right,
        };
      }
      // Shared-edge conflict resolution (ECMA-376 §18.18.3). Two adjacent cells
      // share the boundary along their common row / column edge. In the two-pass
      // order each cell's border closure runs after every fill, so the upper
      // cell's `bottom` (and the left cell's `right`) is never erased — it is
      // always drawn by that neighbour. So for an INTERIOR cell we only touch our
      // own top / left when *we* also define an edge there that conflicts, and
      // render the stronger of the two. Adopting a neighbour's edge we don't
      // define would double-stroke it (two strokes compounding to an over-dark
      // rule — sample-27) or paint a spurious line over a fill-less cell
      // (sample-6). This replaces the old fill-repair (`paintedFill` gate +
      // `invertedTop` / `invertedLeft`), which is gone.
      //
      // EXCEPTION — the quadrant's first rendered row/column (`ri === 0` /
      // `leftCulled`):
      // the upper / left neighbour lies OUTSIDE this quadrant (the viewport has
      // no top/left overscan — viewer.ts walks forward from startRow/startCol
      // with a +2 buffer only at the bottom/right), so when scrolled it is never
      // iterated and never strokes its own facing edge. There we adopt the
      // neighbour's edge even when our own side is unset, so a boundary authored
      // only as the neighbour's bottom/right still shows at the viewport edge.
      if (ri === 0 || mergedBorder.top?.style) {
        mergedBorder = {
          ...mergedBorder, top: sharedEdge(mergedBorder.top, cf.border?.top, rowIndex - 1, colIndex, 'bottom', true),
        };
      }
      // Skip when the left edge was deliberately suppressed for a
      // centerContinuous run (ECMA-376 §18.18.40) — otherwise the
      // neighbour's xf.right re-introduces the internal vertical we just hid.
      if (!suppressLeftGridCol.has(ci) && (leftCulled || mergedBorder.left?.style)) {
        mergedBorder = {
          ...mergedBorder, left: sharedEdge(mergedBorder.left, cf.border?.left, rowIndex, colIndex - 1, 'right', true),
        };
      }
      // The neighbours to the right and below draw their own edges; only what a
      // conditional format gives or clears there reaches this cell's. Those
      // that a scrolled frozen pane leaves out draw none.
      const right = mergeInfo?.right ?? colIndex, bottom = mergeInfo?.bottom ?? rowIndex;
      if (formatsEdges && mergedBorder.right?.style) {
        mergedBorder = {
          ...mergedBorder,
          right: sharedEdge(
            mergedBorder.right, cf.border?.right, rowIndex, right + 1, 'left', right >= colIndices[numCols - 1]),
        };
      }
      if (formatsEdges && mergedBorder.bottom?.style) {
        mergedBorder = {
          ...mergedBorder,
          bottom: sharedEdge(
            mergedBorder.bottom, cf.border?.bottom, bottom + 1, colIndex, 'top', bottom >= rowIndices[numRows - 1]),
        };
      }
      const drawArrow = rc.autoFilterCells.has(key);
      // The AutoFilter arrow paints above the cell border, whether this runs
      // deferred (non-merged) or inline (merged anchor).
      const paintArrow = () => {
        if (drawArrow) drawAutoFilterArrow(ctx, cx, cy, cw, cellH);
      };

      if (mergeInfo) {
        // Merged anchors draw their (full-span) border above all gridlines —
        // see `mergeBorderTasks`. Snapshot the per-iteration `let` binding
        // (`mergedBorder` is reassigned by the conflict-resolution above) so
        // the deferred closure draws the value as of *this* anchor; cx/cy/cellW/
        // cellH are already block `const` and safe to capture directly. The
        // arrow paints inline (pass 1) here, below the deferred merge border.
        const mb = mergedBorder;
        mergeBorderTasks.push(() => renderBorder(ctx, mb, cx, cy, cellW, cellH, dpr));
        paintArrow();
      } else {
        // Non-merged borders are deferred to pass 2 (after every fill) so a
        // later neighbour's fill can never over-paint this cell's edges. The
        // arrow rides in the SAME closure, after the border.
        const mb = mergedBorder;
        borderTasks.push(() => {
          renderBorder(ctx, mb, cx, cy, cellW, cellH, dpr);
          paintArrow();
        });
      }

      if (!cell) continue;
      const unfitted = formatCellValueWithColor(cell, styles, cf.numFmt, rc.worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), rc.regionalFormat);
      if (!unfitted.text || (unfitted.text === '0' && rc.worksheet.showZeros === false)) continue;
      if (cf.hideValue) {
        textTasks.push(() => paintCellIcon(ctx, cf.iconSet, cx, cy, cellW, cellH, cellIconPad(cf.iconSet, font.size, cs), xf, true));
        continue;
      }

      textTasks.push(() => {
      // CF is the top layer: a matched rule's toggle, on or off, overrides
      // the cell, table and PivotTable formatting beneath it (CfResult).
      const fontForDraw = layeredCellFont(font, cf, styleFormat);
      const fontCss = ctx.font = buildFont(ctx, fontForDraw, cs, cjkFallback, unfitted.text);
      const hyperlinkUrl = rc.hyperlinkMap.get(key);
      // Colour precedence: hyperlink > conditional-formatting font colour >
      // number-format section colour ([Red] etc., §18.8.30) > Table /
      // PivotTable style colour > the cell's own font colour (a cell's own
      // colour beats the style's; see styleFontColor).
      const tableFontColor = styleFontColor(styleFormat, xf);
      const textColor = hyperlinkUrl
        ? '#0563C1'
        : (cf.fontColor ?? unfitted.color ?? tableFontColor ?? font.color);
      ctx.fillStyle = textColor ? hexToRgba(textColor) : '#000000';

      const paddingX = 3;
      const paddingY = 2;
      const isNumeric = cell.value.type === 'number';
      const alignH = cellHorizontalAlignment(cell, xf, unfitted);
      const alignV = xf.alignV ?? 'bottom';
      const indent = cellInsets(ctx, xf, alignH, cellIndentPx(ctx, rc.worksheet, xf, cs), unfitted);
      // IconSet: reserve space on the left for the icon
      const iconPad = cellIconPad(cf.iconSet, font.size, cs);
      const leftPad = paddingX + indent.left + iconPad;
      // The cell less the indent of a right-aligned value: what its text is
      // placed in.
      const textCellW = cellW - indent.right;

      // ECMA-376 §18.18.40 ST_HorizontalAlignment value `centerContinuous`:
      // text is centered across the **selection range** — the leftmost cell
      // with content + adjacent empty cells to the right that also carry
      // `centerContinuous`. Cells stay independent (unlike merge), but the
      // centering uses the combined width. Walk right collecting empty
      // centerContinuous neighbours so we know how wide to center over.
      let centerContinuousW = cellW;
      let centerContinuousLastCi = ci;
      if (alignH === 'centerContinuous' && !mergeInfo) {
        for (let oci = ci + 1; oci < numCols && colIndices[oci] <= rc.selectionLastCol; oci++) {
          const adjKey = `${rowIndex}:${colIndices[oci]}`;
          if (mergeSkipSet.has(adjKey) || mergeAnchorMap.has(adjKey)) break;
          const adjCell = cellMap.get(adjKey);
          if (adjCell && adjCell.value.type !== 'empty') break;
          const adjStyleIndex = effectiveCellStyleIndex(
            rc.worksheet, adjCell, colIndices[oci],
          );
          const adjXf = resolveXf(styles, adjStyleIndex).xf;
          if (adjXf.alignH !== 'centerContinuous') break;
          centerContinuousW += colWidths[oci];
          centerContinuousLastCi = oci;
        }
      }
      const centerContinuousX = rc.rtl
        ? cx - (centerContinuousW - cellW)
        : cx;

      // A General number shortens to the width its alignment gives the text
      // (merged cells use the merged width, centerContinuous its range) rather
      // than being clipped (issue #2179).
      const fit = fitNumberToCell(
        ctx, rc, cell, unfitted, xf, fontForDraw, fontCss, alignH,
        alignH === 'centerContinuous' ? centerContinuousW : cellW, iconPad, indent.authored,
        cjkFallback,
      );
      const formatted = fit.formatted;
      // The value as it paints: one line unless it breaks lines. Every
      // measurement below and every paint use this one form and font
      // (symbol-encoded faces, symbol-paint.ts).
      const breaksLines = cellBreaksLines(cell, xf);
      const isStacked = xf.textRotation === 255;
      const keepsLineFeeds = breaksLines || isStacked;
      const text = keepsLineFeeds ? formatted.text : unwrappedLineText(formatted.text);
      const painted = cellSymbolPaint(ctx, fontForDraw, text, cs, cjkFallback);
      const paintFont = painted.font;
      const paintText = painted.text;
      if (paintFont !== fontForDraw) ctx.font = buildFont(ctx, paintFont, cs, cjkFallback, paintText);
      // Rich runs take the table style's font color by the measured run rule
      // (richRunsWithTableColor), in their painted form; runs in a
      // symbol-encoded face are measured run by run (symbolRichRuns).
      const tableRunColor = tableRunFontColor(styleFormat, xf);
      const rawRuns = paintedCellRuns(cell, keepsLineFeeds);
      const richBaseFont = tableRunColor != null ? { ...fontForDraw, color: tableRunColor } : fontForDraw;
      const colouredRuns = rawRuns && richRunsWithTableColor(rawRuns, tableRunColor);
      // A plain value in two faces paints as runs of the cell font, in the
      // value's colour, a hyperlink underlined as the plain path draws it.
      const plainRunBase: CellFont = { ...fontForDraw, color: textColor,
        underline: fontForDraw.underline || !!hyperlinkUrl };
      const symbolRuns = symbolRichRuns(ctx, colouredRuns, richBaseFont, cs, cjkFallback, painted);
      const runBase = symbolRuns && !colouredRuns?.length ? plainRunBase : richBaseFont;
      let runs = symbolRuns ?? colouredRuns;
      const symbolSegments = symbolRuns && richRunSegments(ctx, symbolRuns, runBase, cs, cjkFallback);
      const valueWidth = () => symbolSegments
        ? symbolSegments.reduce((sum, seg) => sum + seg.width, 0)
        : ctx.measureText(paintText).width;

      // Text overflow into adjacent empty cells is observed Excel display
      // behavior when `wrapText=false`; OOXML persists the cell's alignment
      // and wrapping state but does not specify this paint-time spill rule.
      // Left-aligned text flows rightward, right-aligned flows leftward, and
      // centered text splits evenly. We only extend the clip rect; the text
      // itself is still drawn once.
      // Stops at merge-cell boundaries, non-empty cells, and iconSet-left
      // overrun (since an icon sits inside this cell's left padding).
      let drawX = alignH === 'centerContinuous' ? centerContinuousX : cx;
      let drawW = alignH === 'centerContinuous' ? centerContinuousW : cellW;
      // Excel only overflows text into adjacent empty cells; numeric values
      // that don't fit are rendered as "####" (they never spill). A value
      // that breaks lines stays in its cell.
      // centerContinuous overflows symmetrically across the
      // selection range — text stays centered on the original range, but the
      // clip rect extends into adjacent empty cells when the text is wider.
      if (!mergeInfo && !breaksLines && !xf.textRotation && !isNumeric) {
        const textW = valueWidth();
        const isCenterCont = alignH === 'centerContinuous';
        const textPx = isCenterCont ? textW + paddingX * 2 : textW + leftPad + paddingX + indent.right;
        const containerW = isCenterCont ? centerContinuousW : cellW;
        if (textPx > containerW) {
          const overflow = textPx - containerW;
          let extendRight = 0;
          let extendLeft = 0;
          if (alignH === 'right') {
            extendLeft = overflow;
          } else if (alignH === 'center' || isCenterCont) {
            extendLeft = overflow / 2;
            extendRight = overflow / 2;
          } else {
            extendRight = overflow;
          }
          // Resolve the logical range to its physical outside neighbours once.
          // In an RTL sheet (§18.3.1.87), increasing column indices move left,
          // so the range's physical right edge is `ci` and its physical left
          // edge is `centerContinuousLastCi`.
          const physicalRightStep = rc.rtl ? -1 : 1;
          const physicalRightStartOci = rc.rtl
            ? ci - 1
            : centerContinuousLastCi + 1;
          const physicalLeftStep = rc.rtl ? 1 : -1;
          const physicalLeftStartOci = rc.rtl
            ? centerContinuousLastCi + 1
            : ci - 1;
          if (extendRight > 0) {
            let budget = extendRight;
            for (let oci = physicalRightStartOci;
              oci >= 0 && oci < numCols && budget > 0;
              oci += physicalRightStep) {
              const adjKey = `${rowIndex}:${colIndices[oci]}`;
              if (mergeSkipSet.has(adjKey) || mergeAnchorMap.has(adjKey)) break;
              const adjCell = cellMap.get(adjKey);
              if (adjCell && adjCell.value.type !== 'empty') break;
              drawW += colWidths[oci];
              budget -= colWidths[oci];
            }
          }
          if (extendLeft > 0) {
            let budget = extendLeft;
            for (let oci = physicalLeftStartOci;
              oci >= 0 && oci < numCols && budget > 0;
              oci += physicalLeftStep) {
              const adjKey = `${rowIndex}:${colIndices[oci]}`;
              if (mergeSkipSet.has(adjKey) || mergeAnchorMap.has(adjKey)) break;
              const adjCell = cellMap.get(adjKey);
              if (adjCell && adjCell.value.type !== 'empty') break;
              drawX -= colWidths[oci];
              drawW += colWidths[oci];
              budget -= colWidths[oci];
            }
          }
        }
      }

      // ECMA-376 §18.18.40 horizontal alignment:
      // - `fill`: repeat the cell content until the cell fills horizontally.
      //   We resolve to the repeated string here; layout is then standard
      //   left-aligned.
      // - `distributed`: distribute characters evenly across the cell width
      //   so the first char hugs the left edge and the last hugs the right.
      //   Implemented via Canvas `letterSpacing` (a string CSS length).
      // - `justify`: full-line justification. Multi-line distribution would
      //   need the wrap engine; for the single-line case we fall back to
      //   `distributed` if the text is short, else left-aligned (matches
      //   what Excel does when justify cannot expand a one-line string).
      // Anything we don't recognise falls through to left-align (general).
      let drawText = text;
      let letterSpacingPx = 0;
      if (alignH === 'fill' && !isNumeric && text.length > 0) {
        const innerW = Math.max(1, cellW - paddingX * 2);
        const oneW = valueWidth();
        if (oneW > 0 && oneW < innerW) {
          const reps = Math.max(1, Math.floor(innerW / oneW));
          drawText = text.repeat(reps);
          if (symbolRuns) runs = Array.from({ length: reps }, () => symbolRuns).flat();
        }
      }
      if (alignH === 'distributed' || (alignH === 'justify' && !breaksLines)) {
        const innerW = Math.max(1, cellW - paddingX * 2);
        const naturalW = symbolSegments ? valueWidth() : ctx.measureText(painted.paint(drawText)).width;
        // One gap per authored character: a converted symbol may carry VS15.
        const gaps = Math.max(1, [...drawText].length - 1);
        if (naturalW < innerW) {
          letterSpacingPx = Math.max(0, (innerW - naturalW) / gaps);
        }
      }

      let textX: number;
      let textAlign: CanvasTextAlign;
      if (alignH === 'right') {
        textX = cx + textCellW - paddingX;
        textAlign = 'right';
      } else if (alignH === 'center') {
        textX = cx + cellW / 2;
        textAlign = 'center';
      } else if (alignH === 'centerContinuous') {
        // Center on the original selection range; drawX/drawW already covers
        // the range (and any overflow extension into empty neighbours).
        textX = centerContinuousX + centerContinuousW / 2;
        textAlign = 'center';
      } else if (alignH === 'distributed' || (alignH === 'justify' && !breaksLines)) {
        // Distribute characters evenly: first hugs left edge, last hugs right.
        textX = cx + paddingX;
        textAlign = 'left';
      } else {
        textX = cx + leftPad;
        textAlign = 'left';
      }

      const rotation = xf.textRotation ?? 0;
      const isRotated = rotation > 0 && !isStacked;

      const reportTextRun = (): void => {
        if (formatted.text && rc.textRuns) {
          const owned = colIndex >= rc.textRunPane.first && colIndex <= rc.textRunPane.last;
          const runs = owned ? rc.textRuns.owned : rc.textRuns.foreign;
          if (!runs.has(key)) {
            runs.set(key, {
              sheetName: rc.worksheet.name,
              cellRef: formatA1(rowIndex, colIndex),
              // The value keeps the line feeds that an unwrapped cell does not paint.
              text: formatted.text,
              x: owned ? cx : mirrorX(ltrCx + rc.textRunPane.ownerShiftX, cellW),
              y: cy,
              width: cellW,
              height: cellH,
              row: rowIndex,
              col: colIndex,
            });
          }
        }
      };

      // Draw icon set icon (before text clip block)
      paintCellIcon(ctx, cf.iconSet, cx, cy, cellW, cellH, iconPad, xf);

      ctx.save();
      ctx.beginPath();
      ctx.rect(drawX, cy, drawW, cellH);
      ctx.clip();

      if (formatted.fill) {
        drawHashFill(ctx, cx, cy, cellW, cellH, alignV, fontForDraw, cs, rc.canvasW, cjkFallback, fit.hashCount === undefined
          ? undefined : { count: fit.hashCount, x: drawX, width: drawW, iconW: iconPad });
        ctx.restore();
        // A number too wide for its cell is still the cell's text.
        if (!unfitted.fill) reportTextRun();
        return;
      }

      // Stacked text (textRotation=255), stacked-text.ts
      if (isStacked) {
        const stackedRuns = symbolRuns ?? colouredRuns;
        const rich = stackedRuns !== undefined && stackedRuns.length > 0;
        drawStackedText(
          ctx, stackedSlots(ctx, rich ? paintedSlots(stackedRuns, runBase) : plainSlots(text, painted, textColor)),
          stackedBreaks(cell, xf),
          { x: alignH === 'centerContinuous' ? centerContinuousX : cx, y: cy,
            width: alignH === 'centerContinuous' ? centerContinuousW : cellW, height: cellH,
            alignH: xf.alignH ?? 'general', alignV, leftPad: paddingX + iconPad, paddingX, paddingY,
            ...stackedRoom(ctx, rc.worksheet, xf, cs, rowIndex, mergeInfo?.bottom ?? rowIndex) },
          cs, rich ? cf.fontColor : undefined, cjkFallback,
        );
        ctx.restore();
        return;
      }

      // Rotated text: translate to cell center, rotate, draw, restore
      if (isRotated) {
        const angleRad = rotation <= 90
          ? -(rotation * Math.PI / 180)
          : ((rotation - 90) * Math.PI / 180);
        ctx.translate(cx + cellW / 2, cy + cellH / 2);
        ctx.rotate(angleRad);
        if (symbolSegments) {
          const total = symbolSegments.reduce((sum, seg) => sum + seg.width, 0);
          const { needBidi, baseRtl } = resolveCellBidi(xf.readingOrder, symbolSegments.map((seg) => seg.text).join(''));
          drawResolvedRichLine(ctx, symbolSegments, -total / 2, 0, 'middle', cs, dpr,
            { fontColor: cf.fontColor, needBidi, baseRtl }, cjkFallback);
          ctx.restore();
          return;
        }
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(paintText, 0, 0);
        ctx.restore();
        return;
      }

      const cellGeom: RichCellGeom = {
        alignH, alignV, cx, cy, cellW: textCellW, cellH, leftPad, paddingX, paddingY,
        lineFeedsOnly: breaksAtLineFeedsOnly(cell, xf),
      };
      let shrunk = false;
      if (shrinksToFit(cell, xf)) {
        shrunk = shrinkToCell(ctx, valueWidth(), textCellW - leftPad - paddingX, textX, cellGeom);
      } else if (!text.includes('\n')) {
        // A number the width test shows, painted wider than its cell.
        condenseToCell(ctx, fit.shownAdvance, numberPaintRoom(alignH, drawW - indent.right, leftPad - paddingX, paddingX), textX);
      }

      ctx.textAlign = textAlign;
      // ECMA-376 §18.18.39 distributed / §18.18.40 readingOrder. Canvas
      // `letterSpacing` (CSS length string, supported in modern browsers)
      // implements distributed by stretching the gap between glyphs;
      // `direction` flips the writing direction for RTL languages.
      if (letterSpacingPx > 0) {
        try { (ctx as CanvasRenderingContext2D & { letterSpacing: string }).letterSpacing = `${letterSpacingPx}px`; } catch { /* ignore */ }
      }
      // §18.8.1 readingOrder: 1 = LTR, 2 = RTL, 0/absent = Context (first
      // strong character decides). Always set the direction explicitly — the
      // previous explicit-only ladder leaked the prior cell's direction into
      // Context cells.
      try {
        (ctx as CanvasRenderingContext2D & { direction: 'ltr' | 'rtl' }).direction =
          cellBaseRtl(xf.readingOrder, paintText) ? 'rtl' : 'ltr';
      } catch { /* ignore */ }

      // Rich text: draw each run with its own font.
      const richRuns = runs?.length ? runs : undefined;
      // A value painted as runs because of a symbol face keeps the plain
      // path's centerContinuous geometry: centred across its selection range.
      const runGeom = symbolRuns && alignH === 'centerContinuous'
        ? { ...cellGeom, alignH: 'center', cx: centerContinuousX, cellW: centerContinuousW }
        : cellGeom;

      if (breaksLines && richRuns) {
        // Rich text with wrapping — shared with the off-screen pre-pass.
        drawWrappedRichText(
          ctx, richRuns, runBase,
          runGeom,
          cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
        );
      } else if (xf.wrapText) {
        drawWrappedPlainText(
          ctx,
          paintText,
          textX,
          paintFont,
          cellGeom,
          cs,
        );
      } else if (richRuns) {
        // Non-wrap rich text: per-run fonts on one alignV-anchored line. The
        // shared helper keeps this in-viewport path and the off-screen-anchor
        // pre-pass identical.
        drawNonWrapRichText(
          ctx, richRuns, runBase,
          runGeom,
          cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
        );
      } else {
        // ECMA-376 §18.4.14 vertAlign / ST_VerticalAlignRun §22.9.2.17 —
        // cell-level super/subscript: render the glyphs at ~65% size, shifted
        // off the baseline. §18.4.14 mandates the size reduction; the exact
        // ratio/offset is implementation-defined.
        const cellVertAlign = paintFont.vertAlign;
        const drawFont: CellFont = cellVertAlign
          ? { ...paintFont, size: paintFont.size * 0.65 }
          : paintFont;
        if (cellVertAlign) {
          ctx.font = buildFont(ctx, drawFont, cs, cjkFallback, paintText);
        }
        const lineFeeds = breaksLines && paintText.includes('\n');
        const { baseline, textY } = singleLineVerticalAnchor(cellGeom);
        ctx.textBaseline = lineFeeds ? 'top' : baseline;
        const vaYShift = scriptShiftPx(ctx, cellVertAlign, vMetricPx(font.size, cs));

        // Measure once for both underline and strike
        let overlayMetrics: TextMetrics | null = null;
        const measureOverlay = () => overlayMetrics ??= ctx.measureText(paintText);
        const overlayX = () => {
          const tW = shrunk ? measureOverlay().width
            : Math.min(measureOverlay().width, drawW - indent.right - leftPad - paddingX);
          return {
            x: alignH === 'right' ? cx + textCellW - paddingX - tW
              : alignH === 'center' ? cx + cellW / 2 - tW / 2
              : cx + leftPad,
            width: tW,
          };
        };
        const sizePx = vMetricPx(drawFont.size, cs);

        if (fontForDraw.underline || hyperlinkUrl) {
          const { x: ux, width: tW } = overlayX();
          const uy = (alignV === 'top'
            ? cy + paddingY + sizePx + 1
            : alignV === 'center'
              ? cy + cellH / 2 + Math.round(sizePx * 0.55)
              : cy + cellH - paddingY + 1) + vaYShift;
          const stroke = hyperlinkUrl ? '#0563C1' : (textColor ? hexToRgba(textColor) : '#000000');
          const dbl = fontForDraw.underlineStyle === 'double' || fontForDraw.underlineStyle === 'doubleAccounting';
          drawTextDecoLine(ctx, ux, ux + tW, uy, stroke, dbl, dpr);
        }
        if (fontForDraw.strike) {
          const { x: sx, width: tW } = overlayX();
          // Strike line sits roughly at the x-height mid-line (~45% up from baseline)
          const syBase = (alignV === 'top'
            ? cy + paddingY + Math.round(sizePx * 0.5)
            : alignV === 'center'
              ? cy + cellH / 2
              : cy + cellH - paddingY - Math.round(sizePx * 0.35)) + vaYShift;
          const sy = syBase + crispOffset(syBase, 0.5, dpr);
          ctx.save();
          ctx.strokeStyle = textColor ? hexToRgba(textColor) : '#000000';
          ctx.lineWidth = 0.5;
          ctx.beginPath(); ctx.moveTo(sx, sy); ctx.lineTo(sx + tW, sy); ctx.stroke();
          ctx.restore();
        }
        if (lineFeeds) {
          // A plain text of explicit breaks without Wrap Text (an
          // OpenDocument cell of paragraphs): its lines, in the cell's font
          // as resolved above. The cell-level super/subscript size and
          // shift apply to every line; the underline and strike above are
          // drawn once, as for one line.
          const lines = paintText.split('\n');
          const lineH = vMetricPx(font.size, cs, 1.2);
          const totalTextH = lines.length * lineH;
          const startY = alignV === 'top' ? cy + paddingY
            : alignV === 'center' ? cy + (cellH - totalTextH) / 2
            : cy + cellH - totalTextH - paddingY;
          for (let li = 0; li < lines.length; li++) {
            ctx.fillText(lines[li], textX, startY + li * lineH + vaYShift);
          }
        } else {
          ctx.fillText(painted.paint(drawText), textX, textY + vaYShift);
        }
      }

      // ECMA-376 §18.4.6 / §18.4.3 furigana: when the cell opts in (`ph="1"`)
      // and its String Item carries phonetic runs, stamp the reading across the
      // top of the cell over the base glyphs. Drawn inside the cell clip (so an
      // over-tall reading clips like Excel) and skipped for stacked/rotated
      // text (which return early above) and values with a line feed
      // (furigana over wrapped lines is not a shape Excel produces for
      // phonetic cells, and the phonetic runs index the value with its line
      // feeds). `baseLeftX` follows where the base text is drawn:
      // left/general anchors at the text start; center/right shift by the
      // measured base width.
      const phRuns = cell.value.type === 'text' ? cell.value.phoneticRuns : undefined;
      if (cell.showPhonetic && phRuns && phRuns.length > 0 && !formatted.text.includes('\n')) {
        const baseFontStr = buildFont(ctx, paintFont, cs, cjkFallback, paintText);
        const baseTextW = symbolSegments ? valueWidth() : measureInFont(ctx, paintText, baseFontStr);
        let baseLeftX: number;
        if (alignH === 'right') baseLeftX = cx + textCellW - paddingX - baseTextW;
        else if (alignH === 'center') baseLeftX = cx + cellW / 2 - baseTextW / 2;
        else baseLeftX = cx + leftPad;
        const phColor = textColor ? hexToRgba(textColor) : '#000000';
        drawPhoneticBand(
          ctx,
          phRuns,
          cell.value.type === 'text' ? cell.value.phoneticPr : undefined,
          text,
          baseFontStr,
          styles,
          baseLeftX,
          cy,
          cs,
          phColor, cjkFallback,
          symbolRuns ? phoneticSlotMeasure(ctx, symbolRuns, runBase, cs, cjkFallback)
            : (value) => measureInFont(ctx, painted.paint(value), baseFontStr),
        );
      }

      ctx.restore();

      reportTextRun();
      });
    }
  }

  // Two-pass flush. Pass 1 (the grid loop above) laid down every cell fill and
  // the gray sheet gridlines; pass 2 paints all styled borders on top, so no
  // fill can ever over-paint a neighbour's shared edge (the bug this removes).
  // Order within pass 2: non-merged borders first (they were inline = earlier
  // in the old per-cell path), then merged-anchor borders (always deferred =
  // later), then text last (stays on top of every border). This preserves the
  // prior gridline < non-merged border < merged border < text z-order.
  for (const task of borderTasks) task();

  for (const task of mergeBorderTasks) task();

  for (const task of textTasks) task();

  ctx.restore();
}

// ────────────────────────────────────────────────────────────────
// Main render function
// ────────────────────────────────────────────────────────────────
/** Viewport-independent lookups derived purely from a Worksheet. The workbook
 *  caches one Worksheet object per sheet, so this WeakMap hits on every scroll
 *  frame and only misses on a sheet switch / re-parse — avoiding a full-sheet
 *  cell-Map rebuild and a conditional-formatting recompile per frame. */
interface SheetRenderCache {
  rowCount: number;
  /** Workbook dxfs the structured style map resolved legacy table fields
   *  against (undefined when built without styles). */
  styleDxfs: readonly Dxf[] | undefined;
  /** Bound per-index entry limit these indexes were built under. */
  coordinateIndexLimit: number;
  cellMap: Map<string, Cell>;
  nonEmptyColsByRow: Map<number, readonly number[]>;
  cfContext: CfContext;
  mergeAnchorSet: Set<string>;
  mergeSkipSet: Set<string>;
  autoFilterCells: Set<string>;
  hyperlinkMap: Map<string, string>;
  commentCells: Set<string>;
  structuredStyleMap: Map<string, StructuredCellFormat>;
  sparklineMap: Map<string, SparklineModel>;
}
const sheetRenderCache = new WeakMap<Worksheet, SheetRenderCache>();
/** Worksheets whose current entry was shared from a source by
 * {@link inheritSheetRenderCache} rather than built from their own fields. */
const inheritedRenderCache = new WeakSet<Worksheet>();

/** @internal A provisional row graph grows between renders; its coordinate
 * indexes must be rebuilt after every accepted chunk. */
export function invalidateSheetRenderCache(worksheet: Worksheet): void {
  sheetRenderCache.delete(worksheet);
  inheritedRenderCache.delete(worksheet);
}

function coordinateIndexIdentity(
  worksheet: Worksheet,
  resource: string,
  operation: string,
): CoordinateIndexIdentity {
  return {
    resource,
    operation,
    limit: getWorksheetPolicy(worksheet).maxCoordinateIndexEntries,
  };
}

export function getSheetRenderCache(worksheet: Worksheet, styles?: Styles): SheetRenderCache {
  const coordinateIndexLimit = getWorksheetPolicy(worksheet).maxCoordinateIndexEntries;
  const cached = sheetRenderCache.get(worksheet);
  if (
    cached &&
    cached.rowCount === worksheet.rows.length &&
    cached.coordinateIndexLimit === coordinateIndexLimit &&
    !formulaCellsChanged(cached.cfContext) &&
    (styles === undefined || cached.styleDxfs === styles.dxfs)
  ) {
    return cached;
  }
  if (cached) sheetRenderCache.delete(worksheet);
  inheritedRenderCache.delete(worksheet);

  const cellIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-cell-index',
    'index-worksheet-cells',
  );
  const cellMap = buildCellCoordinateIndex(worksheet.rows, cellIdentity);
  const nonEmptyColsByRow = new Map<number, readonly number[]>();
  for (const row of worksheet.rows) {
    const cols = row.cells
      .filter((cell) => cell.value.type !== 'empty')
      .map((cell) => cell.col)
      .sort((a, b) => a - b);
    if (cols.length > 0) nonEmptyColsByRow.set(row.index, cols);
  }

  // Merge skip-set is pure topology (no scaled sizes) so it is cacheable; the
  // anchor map's pixel sizes depend on cellScale and stay per-frame.
  const mergeAnchorIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-merge-anchor-index',
    'index-merge-anchor-coordinates',
  );
  const mergeIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-merge-skip-index',
    'expand-merged-cell-coordinates',
  );
  const { anchors: mergeAnchorSet, continuations: mergeSkipSet } = buildMergeCoverageIndex(
    worksheet.mergeCells ?? [],
    mergeAnchorIdentity,
    mergeIdentity,
  );

  const autoFilterCells = new Set<string>();
  if (worksheet.autoFilter) {
    const af = worksheet.autoFilter;
    const filterIdentity = coordinateIndexIdentity(
      worksheet,
      'worksheet-auto-filter-index',
      'expand-auto-filter-coordinates',
    );
    assertCoordinateRangeArea(
      { top: af.top, bottom: af.top, left: af.left, right: af.right },
      filterIdentity,
    );
    for (let c = af.left; c <= af.right; c++) {
      addCoordinateIndexEntry(autoFilterCells, `${af.top}:${c}`, filterIdentity);
    }
  }

  const hyperlinkMap = new Map<string, string>();
  const hyperlinkIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-hyperlink-index',
    'index-hyperlink-coordinates',
  );
  for (const hl of worksheet.hyperlinks ?? []) {
    if (hl.url) setCoordinateIndexValue(hyperlinkMap, `${hl.row}:${hl.col}`, hl.url, hyperlinkIdentity);
  }

  const commentCells = new Set<string>();
  const commentIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-comment-index',
    'index-comment-coordinates',
  );
  for (const ref of worksheet.commentRefs ?? []) {
    const parsed = parseA1Ref(ref);
    if (parsed) addCoordinateIndexEntry(commentCells, `${parsed.row}:${parsed.col}`, commentIdentity);
  }

  const entry: SheetRenderCache = {
    rowCount: worksheet.rows.length,
    coordinateIndexLimit,
    cellMap,
    nonEmptyColsByRow,
    cfContext: compileCf(worksheet, cellMap, styles?.dxfs),
    mergeAnchorSet,
    mergeSkipSet,
    autoFilterCells,
    hyperlinkMap,
    commentCells,
    structuredStyleMap: buildStructuredStyleMap(worksheet, styles?.dxfs),
    styleDxfs: styles?.dxfs,
    sparklineMap: buildSparklineMap(worksheet),
  };
  sheetRenderCache.set(worksheet, entry);
  return entry;
}

/** The indent of a stacked value in rows `top` to `bottom`, and the height its
 *  columns have room in (drawStackedText). */
function stackedRoom(
  ctx: CanvasRenderingContext2D, worksheet: Worksheet, xf: CellXf, cs: number, top: number, bottom: number,
): { indent: number; unzoomedHeight: number } {
  const indent = stackedIndentPx(xf, cellIndentPx(ctx, worksheet, xf, 1));
  const { row } = getGridGeometryForWorksheet(worksheet);
  return { indent: indent * cs, unzoomedHeight: row.offsetOf(bottom + 1) - row.offsetOf(top) - indent };
}

/** Worksheets whose absent row heights have already been resolved against the
 * loaded document fonts and effective column widths. Kept outside the public
 * model: parsed `row.height` / `rowHeights` continue to mean authored OOXML,
 * while viewer-owned projections may carry the derived display heights. */
interface AutoRowHeightState {
  /** Derived point heights keyed by 1-based row. Used to distinguish an
   * automatic value from a later user resize when column widths change. */
  derived: Map<number, number>;
}

const autoRowHeightState = new WeakMap<Worksheet, AutoRowHeightState>();

function requiredAutoCellHeightPx(
  ctx: CanvasRenderingContext2D,
  cell: Cell,
  formatted: FormattedCell,
  font: CellFont,
  xf: CellXf,
  cellWidthPx: number,
  indentPx: number,
  breaksLines: boolean,
  cjkFallback?: CjkLang,
): number {
  const paddingX = 3;
  const paddingY = 2;
  const alignH = xf.alignH ?? generalHorizontalAlignment(cell.value.type);
  const rotation = xf.textRotation ?? 0;
  const keepsLineFeeds = breaksLines || rotation === 255;
  const rawRuns = paintedCellRuns(cell, keepsLineFeeds);
  // Measured exactly as paint measures: the painted form and font of the
  // value and of each rich run (symbol-paint.ts), on one line unless the
  // value breaks lines (cellBreaksLines) or is stacked.
  const text = keepsLineFeeds ? formatted.text : unwrappedLineText(formatted.text);
  const painted = cellSymbolPaint(ctx, font, text, 1, cjkFallback);
  const symbolRuns = symbolRichRuns(ctx, rawRuns, font, 1, cjkFallback, painted);
  const runs = symbolRuns ?? rawRuns;

  ctx.font = buildFont(ctx, painted.font, 1, cjkFallback, painted.text);
  // The wrapping width of paint. An icon-set icon narrows only a number's
  // text area, and a number is one line (below).
  const indent = cellInsets(ctx, xf, alignH, indentPx, formatted);
  const availableWidth = Math.max(1, cellWidthPx - indent.left - indent.right - paddingX * 2);
  if (rotation === 255) {
    const slots = stackedSlots(ctx, runs?.length ? paintedSlots(runs, font) : plainSlots(text, painted, font.color));
    return stackedAutoHeightPx(slots, stackedBreaks(cell, xf), cellWidthPx, paddingY) + stackedIndentPx(xf, indentPx);
  }
  if (rotation > 0) {
    const angle = rotation <= 90
      ? rotation * Math.PI / 180
      : (rotation - 90) * Math.PI / 180;
    // A value painted as runs is one line of its runs (the rotated rich
    // paint), as tall as its largest run.
    const segments = symbolRuns && richRunSegments(ctx, symbolRuns, font, 1, cjkFallback);
    const lineHeight = segments
      ? Math.max(...segments.map((seg) => vMetricPx(seg.font.size, 1, 1.2)))
      : vMetricPx(font.size, 1, 1.2);
    const textWidth = segments
      ? segments.reduce((sum, seg) => sum + seg.width, 0)
      : ctx.measureText(painted.text.replace(/\n/g, ' ')).width;
    return Math.abs(Math.sin(angle)) * textWidth
      + Math.abs(Math.cos(angle)) * lineHeight
      + paddingY * 2;
  }

  let lineHeights: number[];
  // The lines paint lays out. A wrapped number has those of its format's
  // line feeds and no other. (Excel keeps the row of such a number one line
  // high and shows one of the two lines; which one is not yet measured, so
  // the row is fitted to both, issue #2592.)
  const maxWidth = breaksAtLineFeedsOnly(cell, xf) ? Infinity : availableWidth;
  if (!breaksLines) {
    // One line, as tall as the largest font. The cell's own counts also where
    // every run is smaller (PDF of Windows Excel).
    lineHeights = [vMetricPx(largestFontSize(cell, font), 1, 1.2)];
  } else if (runs?.length) {
    lineHeights = layoutRichTextLines(ctx, runs, font, 1, maxWidth, cjkFallback)
      .map((line) => vMetricPx(line.maxFontSize, 1, 1.2));
  } else {
    ctx.font = buildFont(ctx, painted.font, 1, cjkFallback, painted.text);
    const lineHeight = vMetricPx(font.size, 1, 1.2);
    lineHeights = wrapTextLines(ctx, painted.text, maxWidth).map(() => lineHeight);
  }

  const textHeight = lineHeights.reduce((sum, height) => sum + height, 0);
  // One ordinary 11pt line fits Excel's 15pt default row: its design line box
  // plus the bottom inset is exactly 20 CSS px. Multi-line blocks need both
  // top and bottom insets because they use the wrapped top-baseline painter.
  return textHeight + (lineHeights.length > 1 ? paddingY * 2 : paddingY);
}

/** The largest font size in a cell, its own or that of a run, in points. (Not
 *  `Math.max(...sizes)`: a value can have more runs than a call takes
 *  arguments.) */
function largestFontSize(cell: Cell, font: CellFont): number {
  let sizePt = font.size;
  if (cell.value.type === 'text') {
    for (const run of cell.value.runs ?? []) sizePt = Math.max(sizePt, applyRunFont(font, run).size);
  }
  return sizePt;
}

function cellCanGrowAutomaticRow(
  cell: Cell,
  font: CellFont,
  xf: CellXf,
  defaultFontLineHeightPx: number,
): boolean {
  if (cellBreaksLines(cell, xf) || (xf.textRotation ?? 0) > 0) return true;
  // Excel's authored/default row height already accommodates a Normal-style
  // single line. Comparing that design line box with the rounded CSS-pixel row
  // height can spuriously grow every ordinary row by one pixel (for example a
  // 14.25pt default row rounds to 19px while Calibri 11pt plus cell inset is
  // 20px). Only a font whose design line box exceeds the workbook Normal font
  // can make an otherwise unwrapped, single-line cell eligible for auto-fit.
  return vMetricPx(largestFontSize(cell, font), 1, 1.2) > defaultFontLineHeightPx;
}

/**
 * Resolve Excel's display-time row auto-fit for rows that omit `row@ht`.
 *
 * ECMA-376 Part 1 §18.3.1.73 defines `customHeight` only as the fact that a row
 * was manually sized and defines `ht` as the point height; it does not specify
 * an auto-fit formula. Office behavior therefore supplies the limited
 * compatibility contract here: explicit/hidden heights win, and unmerged cells use
 * the exact same Canvas wrapping, rich-run line metrics, font fallback, and
 * rotation geometry as cell paint. Only text that breaks lines
 * (cellBreaksLines) has more than one: a number is one line. A cell without a
 * value counts with its font.
 *
 * Each cell of a merge within one row, covered or not, counts one horizontal
 * line of its largest font, its own or that of a run, whatever its wrapping or
 * rotation; the cells of a merge over several rows do not count. Controls in
 * PDFs of Windows Excel: text of 14 to 28 pt, empty cells, numbers, larger and
 * smaller runs, wrapped, rotated and stacked text, and merges over two rows. The
 * heights stored in public workbooks that Excel saved, nearly all of them .xls,
 * agree: in rows not marked as sized by hand whose largest font is in a merge, by
 * 1.5pt or more and without rotated, rich or other wrapped text, that font set
 * the height in 2943 of 2948 rows for a merge within the row, and in 4 of 1070
 * for a merge over rows.
 *
 * A manually set default (`sheetFormatPr@customHeight`) is the height of the
 * rows without a `<row>` element only. Excel fits the others to their cells, one
 * line of the Normal font at least, be the default lower or higher (PDFs of
 * Windows Excel with defaults of 12 and 24 pt, and of the chart specimens
 * xlsx-009 and xlsx-016 on both systems).
 * The function mutates only a viewer/render-owned worksheet projection.
 * Standalone calls default to the calling realm’s regional format.
 */
export function applyAutoRowHeights(
  ctx: CanvasRenderingContext2D,
  worksheet: Worksheet,
  styles: Styles,
  cjkFallback?: CjkLang,
  regionalFormat = resolveRegionalFormat(),
): boolean {
  if (autoRowHeightState.has(worksheet) || worksheet.isChartSheet) return false;
  // One numFmt index, built at the first formatted cell, for the rest of
  // this pass (`styles` is library-owned parsed data; see indexStyleNumFmts).
  let numFmtIndex: StyleNumFmtIndex | undefined;

  const geometry = getGridGeometryForWorksheet(worksheet);
  const defaultHeightPx = rowHeightToPx(worksheet.defaultRowHeight);
  // Row auto-fit compares against the Normal style's font; column MDW uses
  // the default font (`<fonts>[0]`), which may differ.
  const defaultFontLineHeightPx = vMetricPx(
    worksheet.normalFontSize ?? worksheet.defaultFontSize ?? DEFAULT_FONT_SIZE,
    1,
    1.2,
  );
  // A default that is not manual is kept unless it is lower than the text.
  const leastHeightPx = worksheet.defaultRowHeightCustom === true || defaultHeightPx < defaultFontLineHeightPx
    ? defaultFontLineHeightPx + 2 : defaultHeightPx;
  const { cfContext, mergeAnchorSet, mergeSkipSet, structuredStyleMap } =
    getSheetRenderCache(worksheet, styles);
  const mergesWithinRow = new Map<number, MergeCell[]>();
  for (const merge of worksheet.mergeCells ?? []) {
    if (merge.top !== merge.bottom) continue;
    const merges = mergesWithinRow.get(merge.top);
    if (merges) merges.push(merge); else mergesWithinRow.set(merge.top, [merge]);
  }
  beginCfPass(cfContext);
  const heightRules = textRules(cfContext, styles.dxfs ?? []);
  const derived = new Map<number, number>();
  let changed = false;
  ctx.save();
  try {
    for (const row of worksheet.rows) {
      // `height !== null` is the parser-preserved `row@ht` fact. A pre-existing
      // view override on an otherwise automatic row (resize/worker projection)
      // is also authoritative for this projection.
      if (
        row.hidden ||
        row.customHeight === true ||
        row.height !== null ||
        rowResizeContains(rowResizeRanges(worksheet), row.index) ||
        Object.hasOwn(worksheet.rowHeights, row.index)
      ) continue;
      let requiredPx = leastHeightPx;
      for (const cell of row.cells) {
        const key = `${row.index}:${cell.col}`;
        const merged = mergeAnchorSet.has(key) || mergeSkipSet.has(key);
        const { font, xf } = resolveXf(styles, cell.styleIndex ?? 0);
        if (merged || cell.value.type === 'empty') {
          const lineHeightPx = vMetricPx(largestFontSize(cell, font), 1, 1.2);
          if (lineHeightPx <= defaultFontLineHeightPx || lineHeightPx + 2 <= requiredPx) continue;
          if (merged && !mergesWithinRow.get(row.index)?.some(
            ({ left, right }) => left <= cell.col && cell.col <= right,
          )) continue;
          requiredPx = lineHeightPx + 2;
          continue;
        }
        // The common spreadsheet case (ordinary unwrapped default-font cells)
        // cannot exceed the default row. Avoid number formatting, CF lookup,
        // and Canvas measurement for those cells so one-time auto-fit remains
        // O(cells) with a small constant even on a dense virtualized sheet.
        if (!cellCanGrowAutomaticRow(cell, font, xf, defaultFontLineHeightPx)) continue;
        const cf = evaluateCf(cell, row.index, cell.col, cfContext, styles.dxfs ?? [], heightRules);
        const measuredFont = layeredCellFont(font, cf, structuredStyleMap.get(key));
        const formatted = formatCellValueWithColor(cell, styles, cf.numFmt, worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), regionalFormat);
        const text = formatted.text;
        if (!text || (text === '0' && worksheet.showZeros === false)) continue;
        const cellWidthPx = geometry.col.sizeOf(cell.col);
        requiredPx = Math.max(requiredPx, requiredAutoCellHeightPx(
          ctx, cell, formatted, measuredFont, xf, cellWidthPx, cellIndentPx(ctx, worksheet, xf, 1),
          cellBreaksLines(cell, xf), cjkFallback,
        ));
      }
      const roundedPx = Math.ceil(requiredPx);
      if (roundedPx !== defaultHeightPx) {
        const pointHeight = pxToRowHeight(roundedPx);
        worksheet.rowHeights[row.index] = pointHeight;
        derived.set(row.index, pointHeight);
        changed = true;
      }
    }
  } finally {
    ctx.restore();
  }
  autoRowHeightState.set(worksheet, { derived });
  if (changed) GridGeometry.invalidate(worksheet);
  return changed;
}

export function hasPreparedAutoRowHeights(worksheet: Worksheet): boolean {
  return autoRowHeightState.has(worksheet);
}

/** @internal Viewer/worker transport of display-derived heights. The returned
 * map is immutable by convention; authored/manual row sizes are deliberately
 * absent so they remain a separate override class. */
export function derivedAutoRowHeights(worksheet: Worksheet): ReadonlyMap<number, number> {
  return autoRowHeightState.get(worksheet)?.derived ?? new Map();
}

/** @internal Mark a render-local worker projection whose derived row heights
 * were already supplied by its owning viewer. */
export function markAutoRowHeightsPrepared(worksheet: Worksheet): void {
  if (!autoRowHeightState.has(worksheet)) {
    autoRowHeightState.set(worksheet, { derived: new Map() });
  }
}

/** Drop display-derived row heights before refitting after a view-only column
 * resize. A row manually resized after auto-fit is intentionally preserved:
 * its current value no longer equals the derived value recorded here. */
export function invalidateAutoRowHeights(
  worksheet: Worksheet,
  preserveRows: Iterable<number> = [],
): void {
  const state = autoRowHeightState.get(worksheet);
  if (!state) return;
  const preserved = new Set(preserveRows);
  let changed = false;
  for (const [row, derived] of state.derived) {
    if (rowResizeContains(rowResizeRanges(worksheet), row)) continue;
    if (preserved.has(row)) continue;
    if (worksheet.rowHeights[row] !== derived) continue;
    delete worksheet.rowHeights[row];
    changed = true;
  }
  autoRowHeightState.delete(worksheet);
  if (changed) GridGeometry.invalidate(worksheet);
}

interface OverflowColumnOverscan {
  startCol: number;
  endCol: number;
  anchorKeys: Set<string>;
}

// Paint walks only materialized (non-hidden) column bands, so a value in a
// hidden column neither paints nor blocks a neighbour's spill. The overscan
// search skips hidden columns the same way. A row's visible value columns
// depend only on the (memoized, per-scale) axis, so they are filtered once per
// row and axis and only when the nearest value is actually hidden.
const visibleValueColsByAxis = new WeakMap<
  GridAxisGeometry,
  WeakMap<readonly number[], readonly number[]>
>();

function visibleValueCols(
  cols: readonly number[],
  colAxis: GridAxisGeometry,
): readonly number[] {
  let byRow = visibleValueColsByAxis.get(colAxis);
  if (!byRow) {
    byRow = new WeakMap();
    visibleValueColsByAxis.set(colAxis, byRow);
  }
  let visible = byRow.get(cols);
  if (!visible) {
    visible = cols.filter((col) => colAxis.sizeOf(col) > 0);
    byRow.set(cols, visible);
  }
  return visible;
}

function precedingIndex(cols: readonly number[], boundary: number): number {
  let low = 0;
  let high = cols.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (cols[middle] < boundary) low = middle + 1;
    else high = middle;
  }
  return low - 1;
}

function followingIndex(cols: readonly number[], boundary: number): number {
  let low = 0;
  let high = cols.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (cols[middle] <= boundary) low = middle + 1;
    else high = middle;
  }
  return low;
}

function precedingColumn(
  cols: readonly number[],
  boundary: number,
  colAxis: GridAxisGeometry,
): number | undefined {
  const nearest = cols[precedingIndex(cols, boundary)];
  if (nearest == null || colAxis.sizeOf(nearest) > 0) return nearest;
  const visible = visibleValueCols(cols, colAxis);
  return visible[precedingIndex(visible, boundary)];
}

function followingColumn(
  cols: readonly number[],
  boundary: number,
  colAxis: GridAxisGeometry,
): number | undefined {
  const nearest = cols[followingIndex(cols, boundary)];
  if (nearest == null || colAxis.sizeOf(nearest) > 0) return nearest;
  const visible = visibleValueCols(cols, colAxis);
  return visible[followingIndex(visible, boundary)];
}

function mergeBlocksOverflow(
  worksheet: Worksheet,
  row: number,
  left: number,
  right: number,
  colAxis: GridAxisGeometry,
): boolean {
  return (worksheet.mergeCells ?? []).some((merge) => {
    if (row < merge.top || row > merge.bottom) return false;
    const first = Math.max(left, merge.left);
    const last = Math.min(right, merge.right);
    // A merge blocks only where it covers a visible column.
    return first <= last && colAxis.offsetOf(last + 1) > colAxis.offsetOf(first);
  });
}

/**
 * Find off-screen text anchors whose authored, unwrapped display text still
 * intersects the visible column band.
 *
 * OOXML stores alignment and wrapping (§18.8.1), but Excel's spill into empty
 * neighbours is a paint-time behavior. Virtualization must therefore cull by
 * the resulting text paint bounds rather than by the value cell's bounds. We
 * inspect only the nearest non-empty cell on each side of each visible row:
 * any earlier cell is necessarily blocked by that nearer value. A candidate is
 * admitted only when its measured overflow crosses the sheet-space viewport
 * boundary, so this does not introduce an arbitrary overscan column count.
 *
 * The band is one pane's column band. Excel paints each freeze pane as its own
 * window onto the sheet (observed in Excel 16.114 with frozen columns, both
 * unscrolled and scrolled): the frozen pane shows columns 1..xSplit at their
 * sheet offsets, the scrollable pane shows the sheet from its first scrolled
 * column, and in each pane a value spills through empty neighbours in that
 * pane's sheet coordinates regardless of which side of the freeze line the
 * value lies on. A frozen-column value therefore continues into the
 * scrollable pane (and moves with its scroll), and a right-aligned or centred
 * value right of the freeze line spills into the frozen pane, even after its
 * own column has scrolled out of view.
 */
function virtualizedTextOverflowOverscan(
  ctx: CanvasRenderingContext2D,
  worksheet: Worksheet,
  styles: Styles,
  cellMap: Map<string, Cell>,
  nonEmptyColsByRow: Map<number, readonly number[]>,
  cfOf: RenderContext['cfOf'],
  structuredStyleMap: Map<string, StructuredCellFormat>,
  mergeAnchorMap: Map<string, { totalW: number; totalH: number; right: number; bottom: number }>,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  rowIndices: readonly number[],
  visibleStartCol: number,
  visibleEndCol: number,
  cs: number,
  rtl: boolean,
  cjkFallback?: CjkLang,
  regionalFormat?: string,
): OverflowColumnOverscan {
  let startCol = visibleStartCol;
  let endCol = visibleEndCol;
  // One numFmt index, built at the first formatted cell, for the rest of
  // this pass (`styles` is library-owned parsed data; see indexStyleNumFmts).
  let numFmtIndex: StyleNumFmtIndex | undefined;
  const anchorKeys = new Set<string>();

  const reaches = (
    row: number,
    col: number,
    logicalDirection: 'lower' | 'higher',
    distanceToViewport: number,
  ): boolean => {
    const key = `${row}:${col}`;
    const cell = cellMap.get(key);
    if (!cell || cell.value.type === 'empty' || mergeAnchorMap.has(key)) return false;

    // Resolve the style exactly as paint does (a cell without its own `s`
    // inherits the column style, §18.3.1.13).
    const { font, xf } = resolveXf(styles, effectiveCellStyleIndex(worksheet, cell, col));
    const cf = cfOf(row, col);
    const formatted = formatCellValueWithColor(cell, styles, cf.numFmt, worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), regionalFormat);
    // Only a value of one line spills (unwrappedLineText), as paint draws it.
    const text = unwrappedLineText(formatted.text);
    if (
      !formatted.text ||
      (text === '0' && worksheet.showZeros === false) ||
      cell.value.type === 'number' ||
      cellBreaksLines(cell, xf) ||
      !!xf.textRotation
    ) return false;

    const styleFormat = structuredStyleMap.get(key);
    const effectiveBold = cf.fontBold ?? (font.bold || !!styleFormat?.bold);
    const effectiveItalic = cf.fontItalic ?? (font.italic || !!styleFormat?.italic);
    const effectiveFont = (effectiveBold !== font.bold || effectiveItalic !== font.italic)
      ? { ...font, bold: effectiveBold, italic: effectiveItalic }
      : font;
    const painted = cellSymbolPaint(ctx, effectiveFont, text, cs, cjkFallback);
    ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);

    const alignH = xf.alignH ?? generalHorizontalAlignment(cell.value.type);
    const paddingX = 3;
    const indent = cellInsets(ctx, xf, alignH, cellIndentPx(ctx, worksheet, xf, cs), formatted);
    const cellW = colAxis.sizeOf(col);
    const cellH = rowAxis.sizeOf(row);
    const iconPad = cellIconPad(cf.iconSet, font.size, cs);
    const leftPad = paddingX + indent.left + iconPad;
    const symbolRuns = symbolRichRuns(ctx, paintedCellRuns(cell, false), effectiveFont, cs, cjkFallback, painted);
    const textPx = (symbolRuns
      ? richRunSegments(ctx, symbolRuns, effectiveFont, cs, cjkFallback).reduce((sum, seg) => sum + seg.width, 0)
      : ctx.measureText(painted.text).width) + leftPad + paddingX + indent.right;
    const overflow = Math.max(0, textPx - cellW);
    if (overflow <= 0) return false;

    const physicalDirection = rtl
      ? (logicalDirection === 'higher' ? 'left' : 'right')
      : (logicalDirection === 'higher' ? 'right' : 'left');
    const extension = alignH === 'center' || alignH === 'centerContinuous'
      ? overflow / 2
      : (physicalDirection === 'left' ? alignH === 'right' : alignH !== 'right')
        ? overflow
        : 0;
    return extension > distanceToViewport;
  };

  for (const row of rowIndices) {
    const nonEmptyCols = nonEmptyColsByRow.get(row);
    if (!nonEmptyCols) continue;

    const before = precedingColumn(nonEmptyCols, visibleStartCol, colAxis);
    const visibleStartCell = cellMap.get(`${row}:${visibleStartCol}`);
    if (
      before != null &&
      (!visibleStartCell || visibleStartCell.value.type === 'empty') &&
      !mergeBlocksOverflow(worksheet, row, before + 1, visibleStartCol, colAxis) &&
      reaches(
        row,
        before,
        'higher',
        colAxis.offsetOf(visibleStartCol) - colAxis.offsetOf(before + 1),
      )
    ) {
      startCol = Math.min(startCol, before);
      anchorKeys.add(`${row}:${before}`);
    }

    const after = followingColumn(nonEmptyCols, visibleEndCol, colAxis);
    const visibleEndCell = cellMap.get(`${row}:${visibleEndCol}`);
    if (
      after != null &&
      after <= MAX_WORKSHEET_COL &&
      (!visibleEndCell || visibleEndCell.value.type === 'empty') &&
      !mergeBlocksOverflow(worksheet, row, visibleEndCol, after - 1, colAxis) &&
      reaches(
        row,
        after,
        'lower',
        colAxis.offsetOf(after) - colAxis.offsetOf(visibleEndCol + 1),
      )
    ) {
      endCol = Math.max(endCol, after);
      anchorKeys.add(`${row}:${after}`);
    }
  }

  return { startCol, endCol, anchorKeys };
}

/** Worksheet fields a render-local size projection replaces
 * (createSizeOverriddenWorksheet, worksheetWithAutoRowHeights). None of them is
 * an input of {@link getSheetRenderCache}. */
const PROJECTION_SIZE_FIELDS: ReadonlySet<string> = new Set(['rowHeights', 'colWidths', 'colCollapsed']);

/** Whether `projection` holds exactly the source's render-index inputs: every
 * own field other than the size maps is the same value. A viewer-owned view
 * (copied rows, filtered comments) is not such a projection. */
function sharesRenderIndexInputs(source: Worksheet, projection: Worksheet): boolean {
  const a = source as unknown as Record<string, unknown>;
  const b = projection as unknown as Record<string, unknown>;
  for (const key of Object.keys(a)) {
    if (!PROJECTION_SIZE_FIELDS.has(key) && a[key] !== b[key]) return false;
  }
  for (const key of Object.keys(b)) {
    if (!PROJECTION_SIZE_FIELDS.has(key) && !Object.hasOwn(a, key)) return false;
  }
  return true;
}

/** Reuse viewport-independent indexes for a render-local worksheet projection.
 * Only a projection that differs from `source` in its size maps alone shares
 * the source index; any other worksheet keeps (or builds once) its own, which
 * then persists across frames like any other worksheet's.
 *
 * `styles` must be the workbook styles the projection is painted with: the
 * source entry is validated (and, when absent, built) against their `dxfs`,
 * exactly as {@link renderViewport} validates it. Without them the inherited
 * entry would carry no dxfs, fail that check and be rebuilt (a full-sheet
 * cell index) on every frame that re-inherits it. */
export function inheritSheetRenderCache(source: Worksheet, projection: Worksheet, styles: Styles): void {
  inheritCellFontLanguage(source, projection);
  inheritWorksheetPolicy(source, projection);
  if (sharesRenderIndexInputs(source, projection)) {
    sheetRenderCache.set(projection, getSheetRenderCache(source, styles));
    inheritedRenderCache.add(projection);
  } else if (inheritedRenderCache.delete(projection)) {
    sheetRenderCache.delete(projection);
  }
}

export function renderViewport(
  ctx: CanvasRenderingContext2D,
  worksheet: Worksheet,
  styles: Styles,
  viewport: ViewportRange,
  opts: RenderViewportOptions = {},
  cjkFallback?: CjkLang,
): void {
  const regionalFormat = opts.regionalFormat ?? resolveRegionalFormat();
  bindXlsxCanvasFonts(ctx, worksheet, opts.installedFontFamilies, opts.fontSources, opts.symbolFaces);
  pinXlsxGridGeometry(worksheet, opts.authoritativeMdw);
  const dpr = opts.dpr ?? 1;
  const cs = opts.cellScale ?? 1;
  const chartSheet = worksheet.isChartSheet === true;
  // Resolve MDW once per render — workbook-wide value derived from the
  // default font, `<fonts>[0]` (ECMA-376 §18.3.1.13).
  const geometry = getGridGeometryForWorksheet(worksheet);
  const mdw = geometry.maximumDigitWidth;
  const canvasW = ctx.canvas.width / dpr;
  const canvasH = ctx.canvas.height / dpr;

  ctx.clearRect(0, 0, canvasW, canvasH);
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvasW, canvasH);

  // Scaled pixel helper: apply cellScale to all cell/header dimensions
  const sp = (px: number) => Math.round(px * cs);
  // Chart sheets have no worksheet grid or row/column headers. Their DrawingML
  // absolute anchors are measured from the chart-sheet canvas origin.
  const hw = chartSheet ? 0 : sp(HEADER_W);  // scaled header column width
  const hh = chartSheet ? 0 : sp(HEADER_H);  // scaled header row height

  // Viewport rows and columns are 1-based. The grid bands already clamp a
  // start below 1 to the first row/column; clamp it once here so anchored
  // drawings (positioned from the same start) stay registered with the grid
  // instead of shifting by one default column width / row height.
  const { rows: numRows, cols: numCols } = viewport;
  const startRow = Math.max(1, Math.trunc(viewport.row) || 1);
  const startCol = Math.max(1, Math.trunc(viewport.col) || 1);
  const scrollOffsetX = (opts.scrollOffsetX ?? 0) * cs;
  const scrollOffsetY = (opts.scrollOffsetY ?? 0) * cs;
  const { col: colAxis, row: rowAxis } = geometry.axesAtScale(cs);
  // A freeze count may legally cover the entire worksheet. Only materialize
  // bands that can reach this canvas; the last one may extend past the edge and
  // naturally reduces the scrollable quadrant to zero.
  const frozenColBands = colAxis.bandsToCover(
    1,
    chartSheet ? 0 : (opts.freezeCols ?? 0),
    Math.max(0, canvasW - hw),
  );
  const frozenRowBands = rowAxis.bandsToCover(
    1,
    chartSheet ? 0 : (opts.freezeRows ?? 0),
    Math.max(0, canvasH - hh),
  );
  const freezeRows = frozenRowBands.at(-1)?.index ?? 0;
  const freezeCols = frozenColBands.at(-1)?.index ?? 0;

  // ── Compute frozen area pixel sizes (scaled) ─────────────────
  const frozenColIndices = frozenColBands.map(({ index }) => index);
  const frozenRowIndices = frozenRowBands.map(({ index }) => index);
  const frozenColWidths = frozenColBands.map(({ size }) => size);
  const frozenRowHeights = frozenRowBands.map(({ size }) => size);
  const frozenW = frozenColWidths.reduce((s, w) => s + w, 0);
  const frozenH = frozenRowHeights.reduce((s, h) => s + h, 0);

  // ── Scrollable col/row pixel widths (scaled) ─────────────────
  const scrollColBands = colAxis.bandsToCover(
    startCol,
    Math.min(16_384, startCol + numCols - 1),
  );
  const scrollRowBands = rowAxis.bandsToCover(
    startRow,
    Math.min(1_048_576, startRow + numRows - 1),
  );
  const scrollColIndices = scrollColBands.map(({ index }) => index);
  const scrollRowIndices = scrollRowBands.map(({ index }) => index);
  const scrollColWidths = scrollColBands.map(({ size }) => size);
  const scrollRowHeights = scrollRowBands.map(({ size }) => size);

  // ── Viewport-independent lookups (memoized per Worksheet) ────
  const {
    cellMap, cfContext, mergeSkipSet, autoFilterCells,
    hyperlinkMap, commentCells, structuredStyleMap, sparklineMap,
    nonEmptyColsByRow,
  } = getSheetRenderCache(worksheet, styles);
  beginCfPass(cfContext);
  // A cell is asked for its format as itself, as the neighbour of an edge, as
  // the source of spilling text and in each pane it reaches.
  const cfResults = new Map<string, CfResult>();
  const cfOf = (row: number, col: number): CfResult => {
    const key = `${row}:${col}`;
    let result = cfResults.get(key);
    if (!result) cfResults.set(key, result = evaluateCf(cellMap.get(key), row, col, cfContext, styles.dxfs ?? []));
    return result;
  };

  // Merge anchor sizes are cellScale-scaled, so they stay per-frame.
  const mergeAnchorMap = new Map<string, { totalW: number; totalH: number; right: number; bottom: number }>();
  const mergeAnchorIdentity = coordinateIndexIdentity(
    worksheet,
    'worksheet-merge-anchor-index',
    'index-merge-anchor-coordinates',
  );
  for (const mc of worksheet.mergeCells ?? []) {
    const totalW = colAxis.offsetOf(mc.right + 1) - colAxis.offsetOf(mc.left);
    const totalH = rowAxis.offsetOf(mc.bottom + 1) - rowAxis.offsetOf(mc.top);
    setCoordinateIndexValue(
      mergeAnchorMap,
      `${mc.top}:${mc.left}`,
      { totalW, totalH, right: mc.right, bottom: mc.bottom },
      mergeAnchorIdentity,
    );
  }

  // Keep off-screen value cells alive only when their actual unwrapped text
  // paint bounds cross into the visible scrollable band. The ordinary
  // scrollColBands remain unchanged for headers and viewport bookkeeping;
  // renderScrollColBands add only the measured spill anchors and the empty
  // columns through which they paint.
  const visibleStartCol = scrollColIndices[0] ?? startCol;
  const visibleEndCol = scrollColIndices.at(-1) ?? Math.min(16_384, startCol + numCols - 1);
  const overflowRows = [...new Set([...frozenRowIndices, ...scrollRowIndices])];
  const overflowOverscan = virtualizedTextOverflowOverscan(
    ctx,
    worksheet,
    styles,
    cellMap,
    nonEmptyColsByRow,
    cfOf,
    structuredStyleMap,
    mergeAnchorMap,
    colAxis,
    rowAxis,
    overflowRows,
    visibleStartCol,
    visibleEndCol,
    cs,
    worksheet.rightToLeft === true, cjkFallback, regionalFormat
  );
  // The frozen pane has the same rule on its own fixed band 1..freezeCols:
  // only values to its right can reach it, through leftward or centred spill.
  const frozenOverflowOverscan = freezeCols > 0
    ? virtualizedTextOverflowOverscan(
      ctx,
      worksheet,
      styles,
      cellMap,
      nonEmptyColsByRow,
      cfOf,
      structuredStyleMap,
      mergeAnchorMap,
      colAxis,
      rowAxis,
      overflowRows,
      1,
      freezeCols,
      cs,
      worksheet.rightToLeft === true, cjkFallback, regionalFormat
    )
    : { startCol: 1, endCol: 0, anchorKeys: new Set<string>() };
  const renderFrozenColBands = frozenOverflowOverscan.endCol > freezeCols
    ? colAxis.bandsToCover(1, frozenOverflowOverscan.endCol)
    : frozenColBands;
  const renderFrozenColIndices = renderFrozenColBands.map(({ index }) => index);
  const renderFrozenColWidths = renderFrozenColBands.map(({ size }) => size);
  const renderScrollColBands = colAxis.bandsToCover(
    overflowOverscan.startCol,
    overflowOverscan.endCol,
  );
  const renderScrollColIndices = renderScrollColBands.map(({ index }) => index);
  const renderScrollColWidths = renderScrollColBands.map(({ size }) => size);
  const renderScrollOffsetX = scrollOffsetX
    + colAxis.offsetOf(visibleStartCol)
    - colAxis.offsetOf(overflowOverscan.startCol);

  const rc: RenderContext = {
    regionalFormat,
    worksheet, styles, cellMap, mergeAnchorMap, mergeSkipSet, cfOf,
    colWidths: renderScrollColWidths,
    rowHeights: scrollRowHeights,
    colAxis,
    rowAxis,
    frozenColWidths, frozenRowHeights,
    frozenW, frozenH,
    startRow, startCol,
    cs,
    dpr,
    autoFilterCells,
    hyperlinkMap,
    commentCells,
    structuredStyleMap,
    sparklineMap,
    overflowTextAnchors: overflowOverscan.anchorKeys,
    textRunPane: { first: freezeCols + 1, last: Number.POSITIVE_INFINITY, ownerShiftX: 0 },
    firstViewportCol: visibleStartCol,
    selectionLastCol: Number.POSITIVE_INFINITY,
    textRuns: opts.onTextRun ? { owned: new Map(), foreign: new Map() } : undefined,
    mdw,
    numberFonts: new Map(),
    rtl: worksheet.rightToLeft === true,
    canvasW,
    threeD: opts.threeD,
  };

  // Canvas areas for each quadrant
  const cellAreaX = hw;
  const cellAreaY = hh;
  const scrollAreaX = cellAreaX + frozenW;
  const scrollAreaY = cellAreaY + frozenH;
  const scrollAreaW = Math.max(0, canvasW - scrollAreaX);
  const scrollAreaH = Math.max(0, canvasH - scrollAreaY);

  // Un-mirrored canvas x of sheet offset 0 in each pane; their difference maps
  // a cell painted as cross-pane overflow back to its owning pane.
  const frozenPaneOrigin = cellAreaX - colAxis.offsetOf(1);
  const scrollPaneOrigin = scrollAreaX - scrollOffsetX - colAxis.offsetOf(visibleStartCol);
  // Ownership follows the authored freeze: columns frozen but beyond the
  // canvas still belong to the frozen pane.
  const authoredFreezeCols = chartSheet ? 0 : Math.max(0, Math.trunc(opts.freezeCols ?? 0));
  const scrollRc: RenderContext = {
    ...rc,
    textRunPane: {
      first: authoredFreezeCols + 1,
      last: Number.POSITIVE_INFINITY,
      ownerShiftX: frozenPaneOrigin - scrollPaneOrigin,
    },
  };
  const frozenRc: RenderContext = {
    ...rc,
    overflowTextAnchors: frozenOverflowOverscan.anchorKeys,
    textRunPane: {
      first: 1,
      last: authoredFreezeCols,
      ownerShiftX: scrollPaneOrigin - frozenPaneOrigin,
    },
    firstViewportCol: frozenColIndices[0] ?? 1,
    selectionLastCol: freezeCols,
  };

  // ── Q1: frozen rows × frozen cols ───────────────────────────
  if (freezeRows > 0 && freezeCols > 0) {
    renderQuadrant(ctx, frozenRc,
      1, 1, renderFrozenColWidths, frozenRowHeights,
      renderFrozenColIndices, frozenRowIndices,
      0, 0,
      cellAreaX, cellAreaY,
      cellAreaX, cellAreaY, frozenW, frozenH, cjkFallback
    );
  }

  // ── Q2: frozen rows × scrollable cols ───────────────────────
  if (freezeRows > 0) {
    renderQuadrant(ctx, scrollRc,
      1, overflowOverscan.startCol, renderScrollColWidths, frozenRowHeights,
      renderScrollColIndices, frozenRowIndices,
      renderScrollOffsetX, 0,
      scrollAreaX, cellAreaY,
      scrollAreaX, cellAreaY, scrollAreaW, frozenH, cjkFallback
    );
  }

  // ── Q3: scrollable rows × frozen cols ───────────────────────
  if (freezeCols > 0) {
    renderQuadrant(ctx, frozenRc,
      startRow, 1, renderFrozenColWidths, scrollRowHeights,
      renderFrozenColIndices, scrollRowIndices,
      0, scrollOffsetY,
      cellAreaX, scrollAreaY,
      cellAreaX, scrollAreaY, frozenW, scrollAreaH, cjkFallback
    );
  }

  // ── Q4: scrollable rows × scrollable cols (main area) ───────
  if (!chartSheet) {
    renderQuadrant(ctx, scrollRc,
      startRow, overflowOverscan.startCol, renderScrollColWidths, scrollRowHeights,
      renderScrollColIndices, scrollRowIndices,
      renderScrollOffsetX, scrollOffsetY,
      scrollAreaX, scrollAreaY,
      scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH, cjkFallback
    );
  }

  // Report each painted value once: owned runs in paint order, then values
  // painted only as cross-pane overflow (their owning pane culled them).
  if (rc.textRuns && opts.onTextRun) {
    for (const run of rc.textRuns.owned.values()) opts.onTextRun(run);
    for (const [key, run] of rc.textRuns.foreign) {
      if (!rc.textRuns.owned.has(key)) opts.onTextRun(run);
    }
  }

  // ── Anchored DrawingML objects, in authored z-order ───────────
  const panes = drawingPanes({
    startRow, startCol, scrollOffsetX, scrollOffsetY,
    headerW: hw, headerH: hh, frozenW, frozenH, canvasW, canvasH,
  });
  drawingPassFaces = shapePaintingFaces();
  try {
    renderAnchoredDrawings(
      ctx, worksheet, colAxis, rowAxis, opts.loadedImages, cs, panes,
      worksheet.rightToLeft === true, canvasW, opts.threeD, opts.regionMap, opts.chartEx, cjkFallback, regionalFormat
    );
  } finally {
    drawingPassFaces = undefined;
  }

  // ── Anchored slicers (Office 2010+ pivot/table filter buttons) ──
  if (!chartSheet && worksheet.slicers && worksheet.slicers.length > 0) {
    for (const pane of panes) {
      renderSlicers(
        ctx, worksheet, colAxis, rowAxis, cs,
        pane.startRow, pane.startCol,
        pane.scrollOffsetX, pane.scrollOffsetY,
        pane.scrollAreaX, pane.scrollAreaY,
        pane.scrollAreaW, pane.scrollAreaH,
        worksheet.rightToLeft === true, canvasW, cjkFallback,
      );
    }
  }

  // ── Row/col headers (drawn last, always on top) ──────────────
  if (!chartSheet) {
    renderHeaders(ctx, canvasW, canvasH,
      startRow, startCol, numRows, numCols,
      scrollColWidths, scrollRowHeights,
      scrollColIndices, scrollRowIndices,
      scrollOffsetX, scrollOffsetY,
      frozenColWidths, frozenRowHeights,
      frozenColIndices, frozenRowIndices,
      frozenW, frozenH,
      hw, hh, cs, dpr,
      opts.selectedRowRange ?? null,
      opts.selectedColRange ?? null,
      worksheet.rightToLeft === true,
      opts.chromeColors,
    );
  }

  // ── Freeze pane separator lines ──────────────────────────────
  // RTL mirrors the vertical freeze divider to the left edge of the frozen
  // band (which now anchors at the right). The horizontal divider is
  // unaffected by the x-mirror but its row-header end moves to the right.
  const rtl = worksheet.rightToLeft === true;
  // crispOffset snaps the 0.5-px divider onto the device grid (same convention
  // as gridlines/headers). A fixed 0.5/dpr offset blurred at even device
  // widths (e.g. dpr=3).
  if (freezeRows > 0) {
    ctx.save();
    ctx.strokeStyle = FREEZE_LINE_COLOR;
    ctx.lineWidth = 0.5;
    ctx.beginPath();
    const dy = scrollAreaY + crispOffset(scrollAreaY, 0.5, dpr);
    // Excel carries the separator through the row-number header so the frozen
    // boundary stays visible at the left (LTR) or right (RTL) edge as well as
    // across the cell area.
    ctx.moveTo(0, dy);
    ctx.lineTo(canvasW, dy);
    ctx.stroke();
    ctx.restore();
  }
  if (freezeCols > 0) {
    ctx.save();
    ctx.strokeStyle = FREEZE_LINE_COLOR;
    ctx.lineWidth = 0.5;
    ctx.beginPath();
    // Divider sits between the frozen band and the scroll band. In LTR that
    // is at scrollAreaX = hw + frozenW; mirrored that becomes
    // canvasW - scrollAreaX.
    const dividerBase = rtl ? canvasW - scrollAreaX : scrollAreaX;
    const dividerX = dividerBase + crispOffset(dividerBase, 0.5, dpr);
    ctx.moveTo(dividerX, hh);
    ctx.lineTo(dividerX, canvasH);
    ctx.stroke();
    ctx.restore();
  }
}

// ────────────────────────────────────────────────────────────────
// Headers
// ────────────────────────────────────────────────────────────────
function renderHeaders(
  ctx: CanvasRenderingContext2D,
  canvasW: number, canvasH: number,
  startRow: number, startCol: number,
  numRows: number, numCols: number,
  scrollColWidths: number[], scrollRowHeights: number[],
  scrollColIndices: readonly number[], scrollRowIndices: readonly number[],
  scrollOffsetX: number, scrollOffsetY: number,
  frozenColWidths: number[], frozenRowHeights: number[],
  frozenColIndices: readonly number[], frozenRowIndices: readonly number[],
  frozenW: number, frozenH: number,
  hw: number, hh: number, cs: number, dpr: number,
  selectedRowRange: { start: number; end: number; strong: boolean } | null,
  selectedColRange: { start: number; end: number; strong: boolean } | null,
  rtl: boolean,
  chromeColors: import('./types.js').XlsxChromeColors | undefined,
): void {
  const HEADER_BG = chromeColors?.surface ?? '#f8f9fa';
  const HEADER_BG_SUBTLE = chromeColors?.mutedSurface ?? '#e8eaed';
  const HEADER_BG_STRONG = chromeColors?.selectedSurface ?? '#caddf6';
  const HEADER_BORDER = chromeColors?.border ?? '#c8ccd0';
  const HEADER_BORDER_STRONG = chromeColors?.accent ?? '#5b9bd5';
  const HEADER_TEXT = chromeColors?.text ?? '#444';

  const colBg = (col: number): string => {
    if (!selectedColRange || col < selectedColRange.start || col > selectedColRange.end) return HEADER_BG;
    return selectedColRange.strong ? HEADER_BG_STRONG : HEADER_BG_SUBTLE;
  };
  const colBorder = (col: number): string => {
    if (!selectedColRange || col < selectedColRange.start || col > selectedColRange.end) return HEADER_BORDER;
    return selectedColRange.strong ? HEADER_BORDER_STRONG : HEADER_BORDER;
  };
  const rowBg = (row: number): string => {
    if (!selectedRowRange || row < selectedRowRange.start || row > selectedRowRange.end) return HEADER_BG;
    return selectedRowRange.strong ? HEADER_BG_STRONG : HEADER_BG_SUBTLE;
  };
  const rowBorder = (row: number): string => {
    if (!selectedRowRange || row < selectedRowRange.start || row > selectedRowRange.end) return HEADER_BORDER;
    return selectedRowRange.strong ? HEADER_BORDER_STRONG : HEADER_BORDER;
  };
  const headerFontSize = Math.max(1, Math.round(11 * cs));
  const HEADER_FONT = `${headerFontSize}px ${contextScoped(ctx, DEFAULT_FONT_FAMILY)}`;
  const scrollAreaX = hw + frozenW;
  const scrollAreaY = hh + frozenH;
  const hp = 0.5 / dpr;  // half device-pixel offset for 1dp crisp lines

  // RTL grid mirror (ECMA-376 §18.3.1.87). The cell-area band mirrors about
  // canvasW: a left-anchored col-header rect [x, x+w] maps to its mirror.
  // The corner box and the row-number strip move from the left edge
  // ([0, hw]) to the right edge ([canvasW - hw, canvasW]).
  const mirrorX = (x: number, w: number): number => rtl ? rtlMirrorX(x, w, canvasW) : x;
  const cornerX = rtl ? canvasW - hw : 0;  // x-origin of the corner / row-header strip

  // Corner — draw only the edges that belong to the spreadsheet grid. The
  // canvas perimeter is deliberately left unpainted: framing the viewer is the
  // host container's responsibility, so an app-supplied border never doubles
  // up with renderer chrome.
  ctx.fillStyle = HEADER_BG;
  ctx.fillRect(cornerX, 0, hw, hh);
  ctx.strokeStyle = HEADER_BORDER;
  ctx.lineWidth = 0.5;
  ctx.beginPath();
  const cornerGridX = rtl
    ? cornerX + crispOffset(cornerX, 0.5, dpr)
    : cornerX + hw - hp;
  ctx.moveTo(cornerGridX, 0); ctx.lineTo(cornerGridX, hh);            // row-header / grid divider
  ctx.moveTo(cornerX, hh - hp); ctx.lineTo(cornerX + hw, hh - hp);    // bottom
  ctx.stroke();

  ctx.font = HEADER_FONT;
  ctx.fillStyle = HEADER_TEXT;

  // Helper: draw one column header cell.
  // The inter-column separator is the LEADING (left) edge at +hp, so it lands on
  // the SAME device pixel as the data grid's vertical column boundary (gridlines
  // and cell borders draw the shared boundary at cx+hp). Drawing it as this
  // cell's own left edge — rather than the previous cell's trailing right edge at
  // cx+cw-hp — both aligns it with the data column line (the strip used to sit 1
  // device px to the left) AND survives the next cell's fillRect (which starts at
  // cx+cw and never touches cx+hp), so no separate fill/stroke pass is needed.
  // The bottom line stays as the grid-facing header boundary. The canvas-top
  // perimeter is owned by the host and is not painted here.
  const drawColHeader = (col: number, ltrCx: number, cw: number) => {
    const cx = mirrorX(ltrCx, cw);
    ctx.fillStyle = colBg(col);
    ctx.fillRect(cx, 0, cw, hh);
    ctx.strokeStyle = colBorder(col);
    ctx.lineWidth = 0.5;
    ctx.beginPath();
    const colSepX = cx + crispOffset(cx, 0.5, dpr);  // column boundary, aligns with data grid
    ctx.moveTo(colSepX, 0);           ctx.lineTo(colSepX, hh);       // left = column boundary (aligns with data grid)
    ctx.moveTo(cx, hh - hp);          ctx.lineTo(cx + cw, hh - hp);  // bottom (strip perimeter, inset -hp kept literal)
    ctx.stroke();
    ctx.fillStyle = HEADER_TEXT;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(colToLetter(col), cx + cw / 2, hh / 2);
  };

  // Helper: draw one row header cell.
  // The inter-row separator is the LEADING (top) edge at +hp, so it lands on the
  // SAME device pixel as the data grid's horizontal row boundary (gridlines and
  // cell borders draw the shared boundary at cy+hp). Drawing it as this cell's
  // own top edge — rather than the previous cell's trailing bottom edge at
  // cy+ch-hp — aligns it with the data row line (the strip used to sit 1 device
  // px above) AND survives the next cell's fillRect (which starts at cy+ch and
  // never touches cy+hp), so no separate fill/stroke pass is needed. The
  // Only the grid-facing vertical edge remains. The outer vertical canvas edge
  // is framing chrome and therefore belongs to the host container.
  const drawRowHeader = (row: number, cy: number, ch: number) => {
    const rx = cornerX;  // left edge of the row-header strip (mirrors to the right in RTL)
    ctx.fillStyle = rowBg(row);
    ctx.fillRect(rx, cy, hw, ch);
    ctx.strokeStyle = rowBorder(row);
    ctx.lineWidth = 0.5;
    ctx.beginPath();
    const rowSepY = cy + crispOffset(cy, 0.5, dpr);   // row boundary, aligns with data grid
    const rowGridX = rtl
      ? rx + crispOffset(rx, 0.5, dpr)
      : rx + hw - hp;
    ctx.moveTo(rowGridX, cy);      ctx.lineTo(rowGridX, cy + ch);       // row-header / grid divider
    ctx.moveTo(rx, rowSepY);       ctx.lineTo(rx + hw, rowSepY);         // top = row boundary (aligns with data grid)
    ctx.stroke();
    ctx.fillStyle = HEADER_TEXT;
    ctx.textBaseline = 'middle';
    const pad = Math.max(2, Math.round(4 * cs));
    if (rtl) {
      // Strip is on the right; the grid sits to its left, so anchor the
      // number toward the grid-facing (left) edge.
      ctx.textAlign = 'left';
      ctx.fillText(String(row), rx + pad, cy + ch / 2);
    } else {
      ctx.textAlign = 'right';
      ctx.fillText(String(row), rx + hw - pad, cy + ch / 2);
    }
  };

  // Frozen col headers (no h-scroll, fixed positions)
  if (frozenColWidths.length > 0) {
    ctx.save();
    ctx.beginPath();
    ctx.rect(mirrorX(hw, frozenW), 0, frozenW, hh);
    ctx.clip();
    let cx = hw;
    for (let ci = 0; ci < frozenColWidths.length; ci++) {
      drawColHeader(frozenColIndices[ci], cx, frozenColWidths[ci]);
      cx += frozenColWidths[ci];
    }
    ctx.restore();
  }

  // Scrollable col headers
  ctx.save();
  ctx.beginPath();
  ctx.rect(mirrorX(scrollAreaX, canvasW - scrollAreaX), 0, canvasW - scrollAreaX, hh);
  ctx.clip();
  let cx = scrollAreaX - scrollOffsetX;
  for (let ci = 0; ci < scrollColWidths.length; ci++) {
    const cw = scrollColWidths[ci];
    if (cx + cw > scrollAreaX && cx < canvasW) {
      drawColHeader(scrollColIndices[ci], cx, cw);
    }
    cx += cw;
  }
  ctx.restore();

  // Frozen row headers (no v-scroll)
  if (frozenRowHeights.length > 0) {
    ctx.save();
    ctx.beginPath();
    ctx.rect(cornerX, hh, hw, frozenH);
    ctx.clip();
    let cy = hh;
    for (let ri = 0; ri < frozenRowHeights.length; ri++) {
      drawRowHeader(frozenRowIndices[ri], cy, frozenRowHeights[ri]);
      cy += frozenRowHeights[ri];
    }
    ctx.restore();
  }

  // Scrollable row headers
  ctx.save();
  ctx.beginPath();
  ctx.rect(cornerX, scrollAreaY, hw, canvasH - scrollAreaY);
  ctx.clip();
  let cy = scrollAreaY - scrollOffsetY;
  for (let ri = 0; ri < scrollRowHeights.length; ri++) {
    const ch = scrollRowHeights[ri];
    if (cy + ch > scrollAreaY && cy < canvasH) {
      drawRowHeader(scrollRowIndices[ri], cy, ch);
    }
    cy += ch;
  }
  ctx.restore();

}

// ────────────────────────────────────────────────────────────────
// Image anchors  (ECMA-376 §20.5, <xdr:twoCellAnchor>)
// ────────────────────────────────────────────────────────────────

type AnchoredDrawing =
  | { kind: 'image'; zOrder: number; fallbackOrder: number; anchor: ImageAnchor }
  | { kind: 'shape'; zOrder: number; fallbackOrder: number; anchor: ShapeAnchor; shape: ShapeInfo }
  | { kind: 'chart'; zOrder: number; fallbackOrder: number; anchor: ChartAnchor };

/** The painting faces of the shapes of one drawing pass. The pass is
 * synchronous, so the faces of the document cannot change during it. */
let drawingPassFaces: ReturnType<typeof shapePaintingFaces> | undefined;

/** Paint worksheet drawing objects in their DrawingML document order.
 *
 * ECMA-376 §20.5.2.35 defines the worksheet drawing as an ordered sequence;
 * later objects are visually above earlier objects. A grouped chart can contain
 * a chart frame followed by title/footer text boxes, so rendering by object type
 * (all shapes, then all charts) incorrectly covered those text boxes with the
 * chart background. Parser-emitted `zOrder` values are byte positions in the
 * selected drawing-part XML and therefore preserve that authored order. */
function renderAnchoredDrawings(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  loadedImages: Map<string, CanvasImageSource | null> | undefined,
  cs: number,
  panes: readonly DrawingPane[],
  rtl: boolean,
  canvasW: number,
  threeD?: ChartThreeDRenderer,
  regionMap?: ChartRegionMapRenderer,
  chartEx?: ChartExRenderer,
  cjkFallback?: CjkLang,
  regionalFormat?: string,
): void {
  const drawings: AnchoredDrawing[] = [];
  let fallbackOrder = 0;
  if (loadedImages) {
    for (const anchor of ws.images ?? []) {
      drawings.push({ kind: 'image', zOrder: anchor.zOrder ?? Number.MAX_SAFE_INTEGER, fallbackOrder: fallbackOrder++, anchor });
    }
  }
  for (const anchor of ws.shapeGroups ?? []) {
    for (const shape of anchor.shapes) {
      drawings.push({ kind: 'shape', zOrder: shape.zOrder ?? Number.MAX_SAFE_INTEGER, fallbackOrder: fallbackOrder++, anchor, shape });
    }
  }
  for (const anchor of ws.charts ?? []) {
    drawings.push({ kind: 'chart', zOrder: anchor.zOrder ?? Number.MAX_SAFE_INTEGER, fallbackOrder: fallbackOrder++, anchor });
  }
  drawings.sort((a, b) => a.zOrder - b.zOrder || a.fallbackOrder - b.fallbackOrder);

  for (const drawing of drawings) {
    if (drawing.kind === 'shape') {
      renderShape(
        ctx, ws, colAxis, rowAxis, cs, panes,
        loadedImages, rtl, canvasW,
        drawing.anchor, drawing.shape, cjkFallback,
      );
      continue;
    }
    for (const pane of panes) {
      const {
        startRow, startCol, scrollOffsetX, scrollOffsetY,
        scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH,
      } = pane;
      if (drawing.kind === 'image') {
        renderImages(
          ctx, ws, colAxis, rowAxis, loadedImages as Map<string, CanvasImageSource | null>, cs,
          startRow, startCol, scrollOffsetX, scrollOffsetY,
          scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH, rtl, canvasW,
          [drawing.anchor],
        );
      } else {
        renderCharts(
          ctx, ws, colAxis, rowAxis, cs,
          startRow, startCol, scrollOffsetX, scrollOffsetY,
          scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH, rtl, canvasW,
          loadedImages,
          [drawing.anchor],
          threeD,
          regionMap,
          chartEx,
          regionalFormat,
        );
      }
    }
  }
}

/** Sum scaled column widths for cols 1..n-1 (sheet-space X of col n in scaled px). */
function sheetXForCol(
  axis: GridAxisGeometry,
  col1: number, // 1-indexed column number
): number {
  return axis.offsetOf(col1);
}

/** Sum scaled row heights for rows 1..n-1 (sheet-space Y of row n in scaled px). */
function sheetYForRow(
  axis: GridAxisGeometry,
  row1: number, // 1-indexed row number
): number {
  return axis.offsetOf(row1);
}


function renderImages(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  loadedImages: Map<string, CanvasImageSource | null>,
  cs: number,
  startRow: number,
  startCol: number,
  scrollOffsetX: number,
  scrollOffsetY: number,
  scrollAreaX: number,
  scrollAreaY: number,
  scrollAreaW: number,
  scrollAreaH: number,
  rtl: boolean,
  canvasW: number,
  anchors: readonly ImageAnchor[] = ws.images,
): void {
  if (scrollAreaW <= 0 || scrollAreaH <= 0) return;

  // Sheet-space origin of the current scroll viewport's first visible cell
  const scrollOriginSheetX = sheetXForCol(colAxis, startCol);
  const scrollOriginSheetY = sheetYForRow(rowAxis, startRow);

  ctx.save();
  ctx.beginPath();
  const clipX = sheetAnchoredRectX(scrollAreaX, scrollAreaW, canvasW, rtl);
  ctx.rect(clipX, scrollAreaY, scrollAreaW, scrollAreaH);
  ctx.clip();

  for (const anchor of anchors) {
    // A `<a:duotone>` picture was recoloured at decode time and cached under a
    // colour-suffixed key (§20.1.8.23); look it up with the same key.
    const effectFrame = imageAnchorEffectFrame(anchor);
    const lookupKey = imageCacheKey(anchor.imagePath, imagePixelTransform(anchor, effectFrame), effectFrame);
    const img = loadedImages.get(lookupKey);
    const tiffUnavailable = isOptionalImageUnavailable(loadedImages, lookupKey, 'tiff');
    if (!img && !tiffUnavailable) continue;

    // One resolver owns the display rectangle for paint, hit-testing and
    // culling/decode. The normative anchor facts and the library policies
    // (tagged initial rect, untagged compatibility) are documented in
    // internal/cell-anchor-geometry.ts.
    const {
      x: imgSheetX1, y: imgSheetY1, width: imgW, height: imgH,
    } = resolveWorksheetAnchorRect(ws, anchor, colAxis, rowAxis, cs);
    if (imgW <= 0 || imgH <= 0) continue;

    // Translate to canvas coordinates of the scrollable viewport
    const logicalCanvasX = scrollAreaX + (imgSheetX1 - scrollOriginSheetX) - scrollOffsetX;
    const canvasX = sheetAnchoredRectX(logicalCanvasX, imgW, canvasW, rtl);
    const canvasY = scrollAreaY + (imgSheetY1 - scrollOriginSheetY) - scrollOffsetY;

    // A rotated rectangle can intersect the viewport even when its unrotated
    // box does not. Flips preserve the same axis-aligned bounds.
    // A prepared CT_Blip effect can extend beyond the authored frame (blur
    // grow, glow, shadow); cull by the painted extent, not the frame alone.
    const outset = img && !anchor.srcRect ? effectOutsetRect(img, canvasX, canvasY, imgW, imgH) : null;
    const bounds = outset
      ? transformedBoundsAbout(outset, canvasX + imgW / 2, canvasY + imgH / 2,
        anchor.rotation ?? 0, anchor.flipH ?? false, anchor.flipV ?? false)
      : rotatedImageBounds({ x: canvasX, y: canvasY, width: imgW, height: imgH }, anchor.rotation);
    if (bounds.x + bounds.width <= clipX || bounds.x >= clipX + scrollAreaW) continue;
    if (bounds.y + bounds.height <= scrollAreaY || bounds.y >= scrollAreaY + scrollAreaH) continue;

    // ECMA-376 §20.1.8.6 `<a:alphaModFix>`: scale the picture's opacity so it
    // composites over the cells beneath it. Saved/restored so it never leaks
    // into a later anchor's draw.
    const paint = () => {
      if (img) {
        drawImageCropped(ctx, img, anchor.srcRect, canvasX, canvasY, imgW, imgH);
      } else {
        paintOptionalImagePlaceholder(ctx, 'tiff', {
          x: canvasX, y: canvasY, width: imgW, height: imgH,
        });
      }
    };
    const paintWithAlpha = () => {
      if (anchor.alpha != null && anchor.alpha < 1) {
        ctx.save();
        try {
          ctx.globalAlpha = anchor.alpha;
          paint();
        } finally {
          ctx.restore();
        }
      } else {
        paint();
      }
    };
    const rotation = anchor.rotation ?? 0;
    const flipH = anchor.flipH ?? false;
    const flipV = anchor.flipV ?? false;
    if (rotation === 0 && !flipH && !flipV) {
      paintWithAlpha();
    } else {
      withDrawingMLShapeTransform(ctx, {
        rect: { x: canvasX, y: canvasY, w: imgW, h: imgH },
        geometry: { kind: 'preset', name: 'rect', adjustments: [] },
        fill: null,
        stroke: null,
        transform: { rotationDeg: rotation, flipH, flipV },
      }, paintWithAlpha);
    }
  }

  ctx.restore();
}

/** Extent of a shape's outline and stroke, from the top left of its box. */
const shapeInk = new WeakMap<ShapeInfo, { width: number; height: number; cs: number; ink: ImageTransformRect | null }>();

/** The tail of a callout, a bent connector, a line end or a custom path can
 * leave the box by any distance, so run the painter and take its bounds. They
 * are kept for the size and zoom, as every frame asks for them. Only the
 * outline counts, so a plain fill stands in for the shape's own, which may be
 * a picture that is not loaded. Text is left out: measuring it lays it out once
 * more. So text that overflows its shape is cut at a freeze line that the shape
 * itself does not reach. */
function shapeInkBounds(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo, width: number, height: number, cs: number,
): ImageTransformRect | null {
  const kept = shapeInk.get(shape);
  if (kept && kept.width === width && kept.height === height && kept.cs === cs) return kept.ink;
  const bounds = measurePaintBounds(ctx, (target) =>
    drawShape(target, { ...shape, text: undefined, fill: undefined, fillColor: '#000000', strokeFill: undefined }, 0, 0, width, height, cs));
  const ink = bounds ? { x: bounds.x, y: bounds.y, width: bounds.w, height: bounds.h } : null;
  shapeInk.set(shape, { width, height, cs, ink });
  return ink;
}

/** Paint one leaf of a shape anchor in the panes that show part of it. */
function renderShape(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  cs: number,
  panes: readonly DrawingPane[],
  loadedImages: Map<string, CanvasImageSource | null> | undefined,
  rtl: boolean,
  canvasW: number,
  // The worksheet's own object: retained initial sizes are keyed by identity.
  anchor: ShapeAnchor,
  shape: ShapeInfo,
  cjkFallback?: CjkLang,
): void {
  // Same resolver as renderImages. Normalized child transforms below are
  // raw and only scale into this rectangle.
  const { x: x1, y: y1, width: w, height: h } = resolveWorksheetAnchorRect(
    ws, anchor, colAxis, rowAxis, cs,
  );
  // A box without area along one edge is a horizontal or vertical line
  // (its stroke is all there is to draw); one without any extent, or with
  // a negative one, is nothing.
  if (!(w >= 0 && h >= 0 && (w > 0 || h > 0))) return;
  const sw = shape.w * w;
  const sh = shape.h * h;
  if (!(sw >= 0 && sh >= 0 && (sw > 0 || sh > 0))) return;
  // Only a stroked line (preset or custom geometry) is drawn without area.
  if ((sw === 0 || sh === 0)
    && !((shape.geom?.type === 'preset' || shape.geom?.type === 'custom') && shape.strokeColor && shape.strokeWidth > 0)) return;

  const placed = panes.map((pane) => {
    const logicalX = pane.scrollAreaX + (x1 - sheetXForCol(colAxis, pane.startCol)) - pane.scrollOffsetX;
    const x = sheetAnchoredRectX(logicalX, w, canvasW, rtl);
    const y = pane.scrollAreaY + (y1 - sheetYForRow(rowAxis, pane.startRow)) - pane.scrollOffsetY;
    const clipX = sheetAnchoredRectX(pane.scrollAreaX, pane.scrollAreaW, canvasW, rtl);
    const meets = (rect: ImageTransformRect): boolean =>
      rect.x + rect.width >= clipX && rect.x <= clipX + pane.scrollAreaW
      && rect.y + rect.height >= pane.scrollAreaY && rect.y <= pane.scrollAreaY + pane.scrollAreaH;
    const leaf = { x: x + shape.x * w, y: y + shape.y * h };
    // The leaf alone is turned, and by any angle: part of it can be in view
    // while the group rectangle is not.
    const near = meets({ x, y, width: w, height: h })
      || meets(rotatedImageBounds({ ...leaf, width: sw, height: sh }, shape.rot));
    return { pane, clipX, ...leaf, meets, near };
  });
  // A picture leaf with a CT_Blip chain may paint an effect outset beyond
  // these rectangles; such leaves are not culled by them.
  const effectLeaf = shape.geom?.type === 'image' && blipEffectsMayExtendCoverage(shape.geom.blipEffects ?? []);
  if (!effectLeaf && !placed.some(({ near }) => near)) return;
  const ink = panes.length > 1 && shape.geom?.type !== 'image' ? shapeInkBounds(ctx, shape, sw, sh, cs) : null;
  for (const { pane, clipX, x, y, meets, near } of placed) {
    if (!effectLeaf && !near
      && !(ink && meets({ ...ink, x: x + ink.x, y: y + ink.y }))) continue;
    ctx.save();
    ctx.beginPath();
    ctx.rect(clipX, pane.scrollAreaY, pane.scrollAreaW, pane.scrollAreaH);
    ctx.clip();
    drawShape(ctx, shape, x, y, sw, sh, cs, loadedImages, cjkFallback, anchor);
    ctx.restore();
  }
}

// XLSX custom coordinates remain path-local until this format boundary.
// Both ordinary painting and gradient outlines use the same arc/Bezier rules.
function appendSpreadsheetCustomPath(
  ctx: PathSink, path: PathInfo,
  x: number, y: number, w: number, h: number,
): void {
  if (path.w <= 0 || path.h <= 0) return;
  const kx = w / path.w;
  const ky = h / path.h;
  // Track pen position for arcTo center computation.
  let penX = x, penY = y;
  // Track subpath start for close lineTo.
  let subX = x, subY = y;
  for (const cmd of path.commands) {
    switch (cmd.op) {
      case 'moveTo': {
        const px = x + cmd.x * kx, py = y + cmd.y * ky;
        ctx.moveTo(px, py);
        penX = subX = px; penY = subY = py;
        break;
      }
      case 'lineTo': {
        const px = x + cmd.x * kx, py = y + cmd.y * ky;
        ctx.lineTo(px, py);
        penX = px; penY = py;
        break;
      }
      case 'cubicBezTo': {
        const ex = x + cmd.x3 * kx, ey = y + cmd.y3 * ky;
        ctx.bezierCurveTo(
          x + cmd.x1 * kx, y + cmd.y1 * ky,
          x + cmd.x2 * kx, y + cmd.y2 * ky,
          ex, ey,
        );
        penX = ex; penY = ey;
        break;
      }
      case 'quadBezTo': {
        const ex = x + cmd.x2 * kx, ey = y + cmd.y2 * ky;
        ctx.quadraticCurveTo(x + cmd.x1 * kx, y + cmd.y1 * ky, ex, ey);
        penX = ex; penY = ey;
        break;
      }
      case 'arcTo': {
        // ECMA-376 §20.1.9.3: pen lies on ellipse at stAng;
        // derive center from pen + stAng, then sweep swAng.
        const rx = cmd.wr * kx, ry = cmd.hr * ky;
        if (rx <= 0 || ry <= 0) break;
        const stRad = (cmd.stAng / 60000) * (Math.PI / 180);
        const swRad = (cmd.swAng / 60000) * (Math.PI / 180);
        const cx = penX - Math.cos(stRad) * rx;
        const cy = penY - Math.sin(stRad) * ry;
        const endRad = stRad + swRad;
        ctx.ellipse(cx, cy, rx, ry, 0, stRad, endRad, swRad < 0);
        penX = cx + Math.cos(endRad) * rx;
        penY = cy + Math.sin(endRad) * ry;
        break;
      }
      case 'close':
        ctx.closePath();
        penX = subX; penY = subY;
        break;
    }
  }
}

function appendSpreadsheetShapeOutline(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo,
  x: number, y: number, w: number, h: number,
): void {
  if (shape.geom.type === 'custom') {
    for (const path of shape.geom.paths) {
      if (path.fill !== 'none') appendSpreadsheetCustomPath(ctx, path, x, y, w, h);
    }
  } else if (shape.geom.type !== 'preset'
    || !buildPresetGeometryFillPath(ctx, shape.geom.name, x, y, w, h, shape.geom.adj ?? [])) {
    ctx.rect(x, y, w, h);
  }
}

type PathSink = Parameters<typeof traceTrimmedPath>[0];

/** Split a command list into subpaths, each starting at its `moveTo`. */
function splitSubpaths(commands: CorePathCmd[]): CorePathCmd[][] {
  const out: CorePathCmd[][] = [];
  for (const cmd of commands) {
    if (cmd.cmd === 'moveTo' || out.length === 0) out.push([]);
    out[out.length - 1].push(cmd);
  }
  return out;
}

const decoratedEnd = (end: Stroke['headEnd']): boolean => !!end && end.type !== 'none';

/** Head / tail anchors of custom-geometry paths drawn into (0,0)-(w,h): the
 *  shared core endpoint rule, fed with the subpaths of every path (split at
 *  each `moveTo`, so a closed subpath does not hide an open one's end),
 *  normalized to their path's own coordinate box (arc angles in degrees). */
function customLineEndAnchors(paths: readonly PathInfo[], w: number, h: number): LineEndAnchors | null {
  if (paths.length === 0) return null;
  const normalized = paths.flatMap(path => splitSubpaths(path.commands.map((cmd): CorePathCmd => {
    const nx = (v: number) => v / path.w, ny = (v: number) => v / path.h;
    switch (cmd.op) {
      case 'moveTo': case 'lineTo': return { cmd: cmd.op, x: nx(cmd.x), y: ny(cmd.y) };
      case 'cubicBezTo': return { cmd: 'cubicBezTo', x1: nx(cmd.x1), y1: ny(cmd.y1), x2: nx(cmd.x2), y2: ny(cmd.y2), x: nx(cmd.x3), y: ny(cmd.y3) };
      case 'quadBezTo': return { cmd: 'quadBezTo', x1: nx(cmd.x1), y1: ny(cmd.y1), x: nx(cmd.x2), y: ny(cmd.y2) };
      case 'arcTo': return { cmd: 'arcTo', wr: nx(cmd.wr), hr: ny(cmd.hr), stAng: cmd.stAng / 60000, swAng: cmd.swAng / 60000 };
      case 'close': return { cmd: 'close' };
    }
  })));
  const ends = getCustGeomEndpoints(normalized);
  // A decoration belongs to its line: a path with `stroke="0"` (§20.1.9.15)
  // draws no line, so its end takes no decoration either.
  const start = paths[0].stroke === false ? null : ends.start;
  const end = paths[paths.length - 1].stroke === false ? null : ends.end;
  const anchor = (p: typeof start) => p && { x: p.x * w, y: p.y * h, angle: Math.atan2(p.dy * h, p.dx * w) };
  return start || end ? { start: anchor(start), end: anchor(end) } : null;
}

function drawShape(
  ctx: CanvasRenderingContext2D,
  shape: ShapeInfo,
  sx: number, sy: number, sw: number, sh: number,
  cs: number,
  loadedImages?: Map<string, CanvasImageSource | null>,
  cjkFallback?: CjkLang,
  group?: { readonly nativeExtCx: number; readonly nativeExtCy: number },
  hitStroke?: (lineEnds?: LineEndAnchors) => void,
): void {
  if (!hitStroke && usesPathShade(shape.strokeFill)) ctx = trackPaintPath(ctx);
  // Line width and line-end sizes use the same zoomed scale as the geometry
  // (see shapeStrokeScale), so the body stroke and its decorations agree.
  const strokeScale = shapeStrokeScale(cs);
  const strokePath = hitStroke ?? (() => strokeShapePath(ctx, shape, sw, sh, cs));
  ctx.save();
  if (!hitStroke && (shape.rot !== 0 || shape.flipH || shape.flipV)) {
    ctx.translate(sx + sw / 2, sy + sh / 2);
    ctx.rotate((shape.rot * Math.PI) / 180);
    ctx.scale(shape.flipH ? -1 : 1, shape.flipV ? -1 : 1);
    ctx.translate(-sw / 2, -sh / 2);
  } else if (!hitStroke) {
    ctx.translate(sx, sy);
  }

  if (shape.geom.type === 'custom') {
    const fill = hitStroke ? null : resolveSpreadsheetShapeFill(ctx, shape, sw, sh, cs, loadedImages);
    const paths = shape.geom.paths.filter(path => path.w > 0 && path.h > 0);
    // ECMA-376 §20.1.8.38 / §20.1.8.57: a custom-geometry line (an
    // `xdr:cxnSp` / `xdr:sp` with `a:custGeom`, or an OpenDocument connector
    // path) takes its head on the first path's open start and its tail on
    // the last path's open end; those paths stop where the decoration
    // starts, as for the preset leaders.
    const stroke = shapeStroke(shape);
    const lineEnds = stroke && (decoratedEnd(stroke.headEnd) || decoratedEnd(stroke.tailEnd))
      ? customLineEndAnchors(paths, sw, sh) : null;
    const headTrim = lineEnds?.start && stroke?.headEnd ? lineEndRetract(stroke.headEnd, stroke, strokeScale, EMU_PER_PT) : 0;
    const tailTrim = lineEnds?.end && stroke?.tailEnd ? lineEndRetract(stroke.tailEnd, stroke, strokeScale, EMU_PER_PT) : 0;
    paths.forEach((path, index) => {
      ctx.beginPath();
      appendSpreadsheetCustomPath(ctx, path, 0, 0, sw, sh);
      // ECMA-376 §20.1.9.15: each custom path carries its own fill mode and
      // stroke flag. `fill="none"` leaves the path unfilled and `stroke="0"`
      // unstroked. The lighten/darken modes shade the fill by the amounts
      // measured from PowerPoint's output (shared with the preset engine).
      const fillRule = (path as { __evenOdd?: boolean }).__evenOdd ? 'evenodd' : 'nonzero';
      if (!hitStroke && path.fill !== 'none' && fillShape(ctx, shape, sw, sh, cs, fill, fillRule)) {
        const overlay = pathFillModeOverlay(path.fill);
        if (overlay) {
          ctx.fillStyle = overlay;
          ctx.fill(fillRule);
        }
      }
      if (path.stroke === false) return;
      const head = index === 0 ? headTrim : 0;
      const tail = index === paths.length - 1 ? tailTrim : 0;
      if (head > 0 || tail > 0) {
        ctx.beginPath();
        traceTrimmedPath(ctx, sink => appendSpreadsheetCustomPath(sink, path, 0, 0, sw, sh), head, tail);
      }
      strokePath();
    });
    if (lineEnds && stroke) {
      if (hitStroke) hitStroke(lineEnds);
      else drawPresetLineEndArrows(ctx, lineEnds, stroke, strokeScale, EMU_PER_PT,
        { x: 0, y: 0, w: sw, h: sh }, shape.rot, PT_TO_PX * cs,
        { hostFrame: true, patternCoordinateTransform: axisAlignedPatternTransform(shape, sw, sh) });
    }
  } else if (shape.geom.type === 'preset') {
    // Drive the shape off the ECMA-376 §20.1.9 spec-driven preset engine
    // (presets.json from presetShapeDefinitions.xml). It honours each path's
    // own fill/stroke attributes, so a parallelogram / rtTriangle / callout
    // renders with its true outline instead of the old rect fallback. The
    // engine returns false for presets it doesn't carry; only then do we fall
    // back to a plain rectangle.
    const baseFill = hitStroke ? null : resolveSpreadsheetShapeFill(ctx, shape, sw, sh, cs, loadedImages);
    const applyAndStroke = shape.strokeColor && shape.strokeWidth > 0
      ? strokePath
      : null;
    // ECMA-376 §20.1.8.38 / §20.1.8.57 `a:headEnd` / `a:tailEnd` on a
    // connector or callout leader (an `xdr:cxnSp`, a line `xdr:sp`, or an
    // OpenDocument line/connector): the shared core policy decides whether the
    // leader is re-stroked trimmed at the decorated ends, in which case the
    // preset engine must not stroke the full-length leader underneath.
    const stroke = shapeStroke(shape);
    const geomName = shape.geom.name.toLowerCase();
    const leader = planPresetLeader(geomName, stroke, strokeScale, EMU_PER_PT);
    const lineEnds = leader?.decorated ? leader : null;
    const skipTrailingStroke = lineEnds?.restroke != null;
    // Hatches, staggered picture tiles and translucent pictures are painted,
    // not set as a fill style: the preset engine hands its path to the same
    // painter.
    const paintFill = !hitStroke && (shape.fill?.fillType === 'hatch'
      || (shape.fill?.fillType === 'image' && (shape.fill.shift || shape.fill.alpha !== undefined)))
      ? (target: CanvasRenderingContext2D) => fillShape(target, shape, sw, sh, cs, baseFill)
      : undefined;
    const adj = shape.geom.adj ?? [];
    const drawn = renderPresetShape(
      ctx,
      shape.geom.name,
      0,
      0,
      sw,
      sh,
      adj,
      baseFill,
      applyAndStroke,
      // xlsx shapes carry no drop shadow on the body, so there's nothing to
      // clear between the engine's fill and stroke passes.
      () => {},
      skipTrailingStroke || paintFill
        ? { ...(skipTrailingStroke ? { skipTrailingStroke: true } : {}), ...(paintFill ? { paintFill } : {}) }
        : undefined,
    );
    if (drawn && lineEnds && stroke) {
      const anchors = getConnectorAnchors(geomName, 0, 0, sw, sh, adj);
      if (anchors) {
        // The trimmed leader goes through the body's stroke host, so a
        // gradient / pattern `a:ln` resolves against the leader's own coverage.
        ctx.beginPath();
        if (tracePlannedPresetLeader(ctx, lineEnds, geomName, anchors, 0, 0, sw, sh, adj)) {
          strokePath();
        }
        // Gradient / pattern decorations continue the leader's brush: the
        // same shade frame, pattern transform and host CTM as strokeShapePath.
        if (hitStroke) hitStroke(anchors);
        else drawPresetLineEndArrows(ctx, anchors, stroke, strokeScale, EMU_PER_PT,
          { x: 0, y: 0, w: sw, h: sh }, shape.rot, PT_TO_PX * cs,
          { hostFrame: true, patternCoordinateTransform: axisAlignedPatternTransform(shape, sw, sh) });
      }
    }
    if (!drawn) {
      ctx.beginPath();
      ctx.rect(0, 0, sw, sh);
      if (!hitStroke) fillShape(ctx, shape, sw, sh, cs, baseFill);
      strokePath();
    }
  } else if (!hitStroke && shape.geom.type === 'image') {
    // Image leaf inside a group (e.g. a sun-emoji clip-art nested in the
    // calendar header). The caller pre-decodes every image path seen in
    // `ws.shapeGroups[*].shapes[*].geom` via XlsxWorkbook.renderViewport,
    // so we should normally have it in `loadedImages` (keyed by imagePath).
    // Missing ordinary sources remain a silent skip. A recognized TIFF that the
    // optional codec cannot provide carries an explicit frame-local placeholder
    // mark.
    const imageGeom = shape.geom;
    const effectFrame = group ? groupLeafEffectFrame(group, shape) : undefined;
    const lookupKey = imageCacheKey(imageGeom.imagePath, imagePixelTransform(imageGeom, effectFrame), effectFrame);
    const img = loadedImages?.get(lookupKey);
    const tiffUnavailable = isOptionalImageUnavailable(loadedImages, lookupKey, 'tiff');
    if (img || tiffUnavailable) {
      // Honor an `<a:srcRect>` crop on the leaf pic (oneCellAnchor / grpSp leaf),
      // same as the top-level anchor path (ECMA-376 §20.1.8.55). Apply the leaf's
      // `<a:alphaModFix>` opacity (§20.1.8.6) via globalAlpha, saved/restored.
      const leafAlpha = imageGeom.alpha;
      const paint = () => {
        if (img) {
          drawImageCropped(ctx, img, imageGeom.srcRect, 0, 0, sw, sh);
        } else {
          paintOptionalImagePlaceholder(ctx, 'tiff', { x: 0, y: 0, width: sw, height: sh });
        }
      };
      if (leafAlpha != null && leafAlpha < 1) {
        ctx.save();
        ctx.globalAlpha = leafAlpha;
        paint();
        ctx.restore();
      } else {
        paint();
      }
    }
  }
  // Shape text body (ECMA-376 §20.5.2.34 `<xdr:txBody>`). Drawn after
  // fill/stroke so it sits on top of the shape's background.
  // Insets that leave no room set the text at their midpoint
  // (drawingMlTextRect), as Excel does. A source that does not state the
  // overflow shows none there, as it would cover the cells around the box.
  const text = shape.text;
  const room = text && !text.vertOverflow ? drawingMlTextRect(sw, sh, text, cs / EMU_PER_PX) : null;
  if (!hitStroke && text && (!room || (room.width > 0 && room.height > 0))) {
    // The preset's own text rectangle (§20.1.9.22 `rect`) holds the text, the
    // insets within it (Excel's PDFs of preset shapes).
    const [left, top, right, bottom] = (shape.geom.type === 'preset'
      && getPresetTextRect(shape.geom.name, sw, sh, shape.geom.adj)) || [0, 0, sw, sh];
    const drawText = (mirrored: boolean) => {
      const tw = Math.max(0, right - left);
      ctx.save();
      // Excel cuts text at the box, not at its insets, where `horzOverflow`
      // is `clip` (§20.1.10.69) or `vertOverflow` is not `overflow`
      // (§20.1.10.84); drawShapeText leaves out whole lines before that.
      const clipX = text.horzOverflow === 'clip' && !shapeTextIsFitted(text);
      const clipY = shapeTextCutsLines(text);
      if (clipX || clipY) {
        const open = 1e5; // px, beyond any canvas
        ctx.beginPath();
        ctx.rect(clipX ? 0 : -open, clipY ? 0 : -open,
          clipX ? sw : 2 * open, clipY ? sh : 2 * open);
        ctx.clip();
      }
      ctx.translate(mirrored ? sw - right : left, top);
      drawShapeText(ctx, text, tw, Math.max(0, bottom - top), cs, cjkFallback);
      ctx.restore();
    };
    if (shape.flipH || shape.flipV) {
      // ECMA-376 §20.1.7.6 flips the geometry; it says nothing of the text.
      // Excel never mirrors a text body: flipH leaves it as unflipped, and
      // flipV turns it 180 degrees about the frame centre (anchor and insets
      // turn with it), so both flips equal flipV. Observed in Excel for Mac
      // exports of the stacked WordArt controls (#1668) and of the public
      // specimen xlsx-030 (#2533: horz, vert, vert270 and eaVert, each with
      // flipH, flipV, both, and rot 30 with flipH). The angle rot + 180·flipV
      // is the same for both decompositions of one reflected matrix
      // (rot θ + flipH equals rot θ+180 + flipV), so the parser's flattened
      // group flips apply as they are. This differs from PowerPoint's
      // readable-half-plane rule (pptx shapeTextRotation). Cancel the shape
      // mirror, keeping the authored rotation, then turn for flipV.
      ctx.save();
      ctx.translate(sw / 2, sh / 2);
      ctx.scale(shape.flipH ? -1 : 1, shape.flipV ? -1 : 1);
      if (shape.flipV) ctx.rotate(Math.PI);
      ctx.translate(-sw / 2, -sh / 2);
      // The rectangle flips with the outline (§20.1.7.6). In this turned frame
      // its height is where flipV put it, and its side is mirrored when just
      // one of the flips applies.
      drawText(shape.flipH !== shape.flipV);
      ctx.restore();
    } else {
      drawText(false);
    }
  }
  ctx.restore();
}

/** Hit the solid leader and its decorations with two extra logical pixels per side. */
export function hitSpreadsheetShapeStroke(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo,
  width: number, height: number, scale: number, x: number, y: number,
): boolean {
  if (!(width >= 0 && height >= 0 && (width > 0 || height > 0))) return false;
  const stroke = shapeStroke(shape);
  if (!stroke) return false;
  const tolerance = 2;
  const strokeScale = shapeStrokeScale(scale);
  applyStroke(ctx, stroke, strokeScale);
  ctx.setLineDash([]);
  ctx.lineWidth += 2 * tolerance;
  const hitsEnd = (tip: LineEndAnchors['start'], end: Stroke['headEnd']): boolean => {
    if (!tip || !end) return false;
    const extent = lineEndPaintExtent(end, stroke, strokeScale, EMU_PER_PT);
    return extent > 0 && Math.hypot(x - tip.x, y - tip.y) <= extent + tolerance;
  };
  let hit = false;
  drawShape(ctx, shape, 0, 0, width, height, scale, undefined, undefined, undefined, lineEnds => {
    hit ||= lineEnds
      ? hitsEnd(lineEnds.start, stroke.headEnd) || hitsEnd(lineEnds.end, stroke.tailEnd)
      : ctx.isPointInStroke(x, y);
  });
  ctx.beginPath();
  return hit;
}

/**
 * Render a shape's `<xdr:txBody>` content into the local (already-translated)
 * coordinate system spanning [0..sw, 0..sh].
 *
 * Handles only the subset that real-world Excel files exercise heavily —
 * single column of paragraphs, per-run bold/italic/size/color/font, paragraph
 * align (`l`/`ctr`/`r`), body anchor (`t`/`ctr`/`b`). Text wrapping uses
 * canvas measurements when `bodyPr@wrap="square"` (the default), and the
 * inset is taken from `<a:bodyPr>` (the OOXML defaults are 91440 EMU left/right
 * and 45720 EMU top/bottom). Only independently verified single-resource,
 * single-line shapes receive the Office-observed natural line projection.
 */
// ── Math (OMML) rendering in shapes ─────────────────────────────────────────
// Equations are converted to SVG by MathJax once, cached by their MathNode[]
// reference (stable from parse through render), then drawn as images inside
// shape text. Mirrors the pptx/docx pipeline so typesetting is identical; the
// engine is opt-in (injected once at XlsxWorkbook.load via LoadOptions.math,
// stored on the instance) and tree-shakes out otherwise.
interface MathRender {
  /** The equation rasterized as opaque black glyphs on transparent. */
  raster: RasterizedMathSvg;
  /** baseline-relative extents in em (1em = the equation's font size in px). */
  widthEm: number;
  ascentEm: number;
  descentEm: number;
  /** Per-colour tinted copies (the black `img` recoloured via source-in). */
  tinted: Map<string, CanvasImageSource | null>;
}
const mathRenders = new WeakMap<MathNode[], MathRender>();

/** Gather every math run reachable from a worksheet's shapes. Equations live
 *  only in shape text bodies (ECMA-376 §22.1) — never in cell values. */
function collectWorksheetMath(ws: Worksheet): { nodes: MathNode[]; display: boolean }[] {
  const found: { nodes: MathNode[]; display: boolean }[] = [];
  for (const anchor of ws.shapeGroups ?? []) {
    for (const shape of anchor.shapes) {
      for (const p of shape.text?.paragraphs ?? []) {
        for (const run of p.runs) {
          if (run.type === 'math') found.push({ nodes: run.nodes, display: run.display });
        }
      }
    }
  }
  return found;
}

/** True iff the worksheet has at least one equation not yet rasterized. Lets
 *  the caller keep steady-state scroll/zoom frames fully synchronous (no await)
 *  — only the first frame that reveals new equations pays the async cost. */
export function worksheetHasUncachedMath(ws: Worksheet): boolean {
  for (const anchor of ws.shapeGroups ?? []) {
    for (const shape of anchor.shapes) {
      for (const p of shape.text?.paragraphs ?? []) {
        for (const run of p.runs) {
          if (run.type === 'math' && !mathRenders.has(run.nodes)) return true;
        }
      }
    }
  }
  return false;
}

/** Pre-rasterize every equation in the worksheet (async). Idempotent: skips
 *  already-rasterized equations and only loads MathJax when math is present.
 *  MUST be awaited BEFORE the canvas resize (off the synchronous draw path), so
 *  the old frame stays visible until the new one is ready (no white flash). */
export async function prepareWorksheetMath(ws: Worksheet, math: MathRenderer): Promise<void> {
  const uncached = collectWorksheetMath(ws).filter((r) => !mathRenders.has(r.nodes));
  if (uncached.length === 0) return;
  await math.loadMathJax();
  // Equal equations of a sheet share one conversion and one picture.
  const equal = new Map<string, MathRender>();
  for (const r of uncached) {
    if (mathRenders.has(r.nodes)) continue;
    try {
      const mathml = mathToMathML(r.nodes, r.display);
      let render = equal.get(mathml);
      if (!render) {
        const out = await math.mathMLToSvg(mathml);
        render = {
          raster: await rasterizeMathSvg(out, '#000000'),
          widthEm: out.widthEm,
          ascentEm: out.ascentEm,
          descentEm: out.descentEm,
          tinted: new Map(),
        };
        equal.set(mathml, render);
      }
      mathRenders.set(r.nodes, render);
    } catch {
      // Conversion failure: leave the equation unrendered rather than throw.
    }
  }
}

type ShapeTextRunPiece = Extract<import('./types.js').ShapeTextRun, { type: 'text' }> & {
  /** The piece converted from a symbol encoding: it paints in
   *  {@link SYMBOL_UNICODE_FAMILIES} (symbol-paint.ts). Renderer-internal. */
  readonly symbolUnicode?: true;
  /** The authored run a symbol piece was split from: it owns the piece's line
   *  box. Renderer-internal. */
  readonly symbolSource?: Extract<import('./types.js').ShapeTextRun, { type: 'text' }>;
};

/**
 * Shape text runs in their painted form. ECMA-376 §21.1.2.3.10: `a:sym` is
 * the face of the run's F0-shifted symbol codes, so a run splits where its
 * codes change face: F0-shifted codes paint in the `a:sym` face (else in a
 * symbol-encoded `a:latin` face), the rest in `a:latin` (§21.1.2.3.7). A piece
 * in a symbol-encoded face is judged by symbol-paint.ts with the Canvas font
 * `fontOf` builds for it. The body itself is returned when nothing changes.
 */
function symbolPaintShapeText(
  ctx: CanvasRenderingContext2D,
  body: import('./types.js').ShapeText,
  fontOf: (run: ShapeTextRunPiece) => string,
): import('./types.js').ShapeText {
  let changed = false;
  const paragraphs = body.paragraphs.map((paragraph) => {
    let runs: import('./types.js').ShapeTextRun[] | undefined;
    paragraph.runs.forEach((run, index) => {
      const pieces = run.type === 'text' ? symbolShapeRunPieces(ctx, run, fontOf) : undefined;
      if (!pieces) {
        runs?.push(run);
        return;
      }
      runs ??= paragraph.runs.slice(0, index);
      runs.push(...pieces);
    });
    if (!runs) return paragraph;
    changed = true;
    return { ...paragraph, runs };
  });
  return changed ? { ...body, paragraphs } : body;
}

/**
 * A right-to-left paragraph in Excel's order: a number whose next letter is a
 * left-to-right one reads with it, so "12 abc" stands as one block (Excel's
 * PDF), where UAX #9 rule W7 looks at the letter before the number only and
 * puts "abc" to its left. A left-to-right mark before the number is that
 * letter.
 */
function excelNumbersBeforeLatin(paragraph: import('./types.js').ShapeParagraph): import('./types.js').ShapeParagraph {
  const text = paragraph.runs.map((run) => run.type === 'text' ? run.text : '\n').join('');
  const marks: number[] = [];
  // Every stretch ends in a letter, a break or the end, so the scan is linear.
  for (const { 0: stretch, 1: letter, index } of text.matchAll(/[^\p{L}\n]+(\p{L}|\n|$)/gu)) {
    // A sign that touches the number stays with it (rule W5).
    const digit = stretch.search(/[\p{Sc}#%‰°±]*\d/u);
    if (digit >= 0 && letter.trim() && !segmentsHaveRtl([{ text: letter }])) marks.push(index + digit);
  }
  if (marks.length === 0) return paragraph;
  let end = text.length;
  const runs = [...paragraph.runs];
  for (let i = runs.length - 1; i >= 0; i--) {
    const run = runs[i];
    if (run.type !== 'text') { end--; continue; }
    const start = end - run.text.length;
    let marked = run.text;
    while (marks.length > 0 && marks[marks.length - 1] >= start) {
      const at = marks.pop()! - start;
      marked = `${marked.slice(0, at)}\u200E${marked.slice(at)}`;
    }
    if (marked !== run.text) runs[i] = { ...run, text: marked };
    end = start;
  }
  return { ...paragraph, runs };
}

function symbolShapeRunPieces(
  ctx: CanvasRenderingContext2D,
  run: Extract<import('./types.js').ShapeTextRun, { type: 'text' }>,
  fontOf: (run: ShapeTextRunPiece) => string,
): ShapeTextRunPiece[] | undefined {
  if (!run.text) return undefined;
  const latinSymbol = isSymbolFontFamily(run.fontFace);
  const sym = run.fontFaceSym?.trim() || undefined;
  if (!latinSymbol && !(sym && /[\uF020-\uF0FF]/u.test(run.text))) return undefined;
  const slotOf = (ch: string) => {
    const cp = ch.codePointAt(0) ?? 0;
    return cp >= 0xf020 && cp <= 0xf0ff && sym ? sym : run.fontFace;
  };
  const pieces: ShapeTextRunPiece[] = [];
  let text = '';
  let face: string | undefined;
  const flush = () => {
    if (!text) return;
    const piece: ShapeTextRunPiece = { ...run, text, fontFace: face, symbolSource: run };
    const painted = symbolPaint(symbolOracle(ctx), text, face, fontOf(piece),
      () => fontOf({ ...piece, size: 24, symbolUnicode: true }));
    for (const segment of painted.segments) {
      const value = painted.paint(segment.authored);
      pieces.push(segment.unicode ? { ...piece, text: value, symbolUnicode: true } : { ...piece, text: value });
    }
  };
  for (const ch of run.text) {
    // A combining mark, variation selector or joiner keeps its base's face.
    const next = text && /^[\p{M}\u200C\u200D]$/u.test(ch) ? face : slotOf(ch);
    if (text && next !== face) { flush(); text = ''; }
    face = next;
    text += ch;
  }
  flush();
  const unchanged = pieces.length === 1 && pieces[0].text === run.text && !pieces[0].symbolUnicode
    && pieces[0].fontFace === run.fontFace;
  return unchanged ? undefined : pieces;
}

/** Whether the box was fitted to its text or the text to its box, by measures
 * that are not repeated here: `spAutoFit`, or a stored `fontScale`, which is
 * not applied. Such text crosses the box only here, so none of it is cut. */
function shapeTextIsFitted(txt: import('./types.js').ShapeText): boolean {
  return txt.autoFit === 'sp' || (txt.autoFit === 'norm' && (txt.fontScale ?? 1) < 1);
}

/** Whether lines past the box are left out (`a:bodyPr@vertOverflow`,
 * ECMA-376 §20.1.10.84). */
function shapeTextCutsLines(txt: import('./types.js').ShapeText): boolean {
  return !shapeTextIsFitted(txt) && (txt.vertOverflow === 'clip' || txt.vertOverflow === 'ellipsis');
}

export function drawShapeText(
  ctx: CanvasRenderingContext2D,
  txt: import('./types.js').ShapeText,
  sw: number, sh: number,
  cs: number,
  cjkFallback?: CjkLang,
  eaVertUpright = false,
  linesReflected = false,
): void {
  if (sw <= 0 || sh <= 0 || txt.paragraphs.length === 0) return;
  // ECMA-376 §20.1.10.83: `vert` turns all text 90 degrees clockwise and
  // `vert270` 270 degrees. The body is laid out horizontally in the box
  // turned with it (width and height swapped; anchor and alignment turn with
  // the text), as the PPTX renderer does. `eaVert` takes the clockwise frame
  // and stands each East Asian glyph back up by its UAX #50 orientation (core
  // drawEaVertRun). Windows Excel's export of the public specimen xlsx-022
  // shows these placements, with CJK upright and Latin and digits sideways;
  // an unequal-inset variant of it shows that Excel keeps each inset on its
  // own physical side (lIns left, tIns top, ...), so the insets are handed to
  // the turned frame by the side they land on. `mongolianVert` is eaVert
  // whose lines advance left to right instead of right to left (§20.1.10.83);
  // the same specimen's export shows eaVert's line placement mirrored across
  // the box (anchor t at the left inset, b at the right; glyphs, alignment
  // along the line and insets as eaVert), so it paints the eaVert frame with
  // each line box reflected across the inset rectangle's line axis.
  if (txt.vert === 'vert' || txt.vert === 'vert270' || txt.vert === 'eaVert' || txt.vert === 'mongolianVert') {
    const clockwise = txt.vert !== 'vert270';
    const { lIns, tIns, rIns, bIns } = txt;
    const insets = clockwise
      // Turned frame: left = top, top = right, right = bottom, bottom = left.
      ? { lIns: tIns, tIns: rIns, rIns: bIns, bIns: lIns }
      // Turned frame: left = bottom, top = left, right = top, bottom = right.
      : { lIns: bIns, tIns: lIns, rIns: tIns, bIns: rIns };
    ctx.save();
    ctx.translate(sw / 2, sh / 2);
    ctx.rotate(clockwise ? Math.PI / 2 : -Math.PI / 2);
    ctx.translate(-sh / 2, -sw / 2);
    const upright = txt.vert === 'eaVert' || txt.vert === 'mongolianVert';
    // The overflow axes are read as the box's own, not the text's, so the
    // turned frame swaps them. Excel's reading is not measured: its own shapes
    // state `clip` on both.
    drawShapeText(ctx, { ...txt, ...insets, vert: 'horz', vertOverflow: txt.horzOverflow }, sh, sw, cs, cjkFallback, upright,
      txt.vert === 'mongolianVert');
    ctx.restore();
    return;
  }
  // The shape box (sw,sh) is already cellScale-scaled by the caller, but font
  // sizes are authored in points. Multiply every px size (padding, text, math)
  // by `cs` so the contents grow/shrink with the box on Excel's zoom slider —
  // matching how cell text scales via buildFont(font, cs). Without this the box
  // would zoom while the glyphs stayed fixed, drifting out of alignment.
  // Text insets from `<a:bodyPr>` (ECMA-376 §21.1.2.1.1), EMU → px, scaled by
  // `cs` like every other px size here. The parser always emits them (spec
  // default 91440 EMU L/R = 9.6 px, 45720 EMU T/B = 4.8 px). This replaces the
  // former empirical padX=7 / padY=4 constants with the real, per-side insets —
  // the box is inset asymmetrically when the shape authors distinct lIns/rIns or
  // tIns/bIns.
  const rect = drawingMlTextRect(sw, sh, {
    lIns: txt.lIns, rIns: txt.rIns, tIns: txt.tIns, bIns: txt.bIns,
  }, cs / EMU_PER_PX);
  const padLeft = rect.left;
  const innerW = rect.width;

  // Font string + px size for a text run (math runs have no run-level font).
  /** The CSS family list of a run: its face with the fallbacks for the
   *  scripts of `text` (the run's own text unless a caller supplies the
   *  fallback context it paints in). */
  const textFamily = (run: ShapeTextRunPiece, text: string | XlsxTextCoverage = run.text): string => run.symbolUnicode
    ? contextScoped(ctx, SYMBOL_UNICODE_FAMILIES)
    : contextScoped(ctx, fontStackFor(run.fontFace, cjkFallback, text,
      contextSubstitutions(ctx), contextRegularAlias(ctx, run.fontFace), { charset: run.fontCharset }));
  const textFont = (run: ShapeTextRunPiece, fontScale = 1, family = textFamily(run)): { font: string; px: number } => {
    const size = run.size > 0 ? run.size : DEFAULT_FONT_SIZE;
    const px = size * PT_TO_PX * cs * fontScale;
    return { font: `${run.italic ? 'italic ' : ''}${run.bold ? 'bold ' : ''}${px}px ${family}`, px };
  };
  // Every text run in its painted form (symbol-encoded faces): measured,
  // broken and painted, horizontal and stacked alike.
  txt = symbolPaintShapeText(ctx, txt, (run) => textFont(run).font);

  if (txt.vert === 'wordArtVert' || txt.vert === 'wordArtVertRtl') {
    if (innerW <= 0 || rect.height <= 0) return;
    // ECMA-376 §21.1.2.1.3: scale each run's original font size before
    // measuring its stacked cell. An omitted scale means 100%.
    const fontScale = txt.autoFit === 'norm' ? txt.fontScale ?? 1 : 1;
    if (fontScale === 0) return; // A zero font scale has no glyph ink.
    drawShapeStackedText(ctx, txt, txt.vert, rect, PT_TO_PX * cs, (run, text) => {
      const face = isCjkBreakChar(text.codePointAt(0) ?? 0)
        ? run.fontFaceEa ?? run.fontFace : run.fontFace;
      // `fontCharset` is the record of `a:latin` alone.
      const fontCharset = face === run.fontFace ? run.fontCharset : undefined;
      return { ...textFont({ ...run, text, fontFace: face, fontCharset }, fontScale), face };
    }, (run, precedingSizePt) => {
      const render = mathRenders.get(run.nodes);
      // Match horizontal input: optional/failed equations contribute neither
      // ink nor a display break; preparation deliberately leaves them uncached.
      if (!render) return undefined;
      const pxSize = (run.fontSize ?? precedingSizePt) * PT_TO_PX * cs * fontScale;
      const width = render.widthEm * pxSize;
      const height = (render.ascentEm + render.descentEm) * pxSize;
      return { width, height, draw: (x, y) => {
        if (width > 0 && height > 0) drawMathRaster(ctx, cachedTintedMathRaster(render, run.color ?? '#000000'), x, y, width, height);
      } };
    });
    return;
  }

  // Excel's natural line box follows each run's face (shapeRunLineRatios,
  // core excelMeasuredLineRatios): the face's own box, 1.3 × that box for a
  // face the document records in the Far East class, instead of a flat
  // 1.2 em. Each broken line uses the metric box when every run stretch it
  // holds is painted by faces the realm proves (canvasPaintingFaceBox), so the
  // measured box is theirs; a line holding a stretch painted by a generic or
  // browser fallback face (or an ambiguous one) keeps the ordinary 1.2 em
  // Canvas line box, and only that line. A body with an equation keeps the
  // ordinary model throughout, as equations size themselves by it.
  const metricBody = !txt.paragraphs.some((p) => p.runs.some((run) => run.type === 'math'))
    && txt.paragraphs.some((p) => p.runs.some((run) => run.type === 'text'));
  const installed = installedFamiliesByContext.get(ctx);
  const fontBoxProbe = canvasShapeFontBoxProbe(ctx);
  const paintingFaces = drawingPassFaces ?? shapePaintingFaces();
  // The names a face itself paints under in textFamily: its own, the private
  // name of a served one, or its loaded regular alias.
  const ownNames = new Map<string, readonly string[]>();
  const ownNamesOf = (face: string): readonly string[] => {
    let names = ownNames.get(face);
    if (!names) {
      const own = [face.trim(), contextRegularAlias(ctx, face)].flatMap((name) => name ? [quoteCssFontFamily(name)] : []);
      names = (parseFamilyList(contextScoped(ctx, own.join(', '))) ?? []).map((entry) => entry.name);
      ownNames.set(face, names);
    }
    return names;
  };
  // The line box of `text` painted with a run's style. A symbol piece keeps
  // the line box of its authored run, as converted cell text keeps its cell
  // font's line metrics (symbolPaintShapeText). When the realm cannot judge
  // which faces paint, the authored face's box when it is installed.
  const textLineRatios = (source: ShapeTextRunPiece | undefined, font: string, text: string): ShapeRunLineRatios | undefined => {
    if (!metricBody || !source) return undefined;
    const authored = source.symbolSource ?? source;
    if (!authored.fontFace) return undefined;
    const own = ownNamesOf(authored.fontFace);
    const painting = source.symbolSource
      ? canvasPaintingFaceBox(ctx, textFont(authored as ShapeTextRunPiece).font, authored.text, paintingFaces, own)
      : canvasPaintingFaceBox(ctx, font, text || ' ', paintingFaces, own);
    return shapeRunLineRatios(authored, installed, fontBoxProbe, painting);
  };

  // A laid-out segment: measured text or a rasterized equation. `w` is the
  // advance width (px); math also carries baseline-relative ascent/descent.
  type Seg =
    | { kind: 'text'; text: string; font: string; color: string; w: number; rtl?: boolean }
    | { kind: 'tab'; w: number }
    | { kind: 'math'; render: MathRender; color: string; w: number; ascent: number; descent: number };
  // `leftInset` = px from padLeft to this line's left edge (paragraph left
  // margin, plus the first-line indent on a paragraph's first line). `availW` = the
  // width of the alignment region for this line (paraW, minus the first-line
  // indent on the first line). ECMA-376 §21.1.2.2.7 (marL/marR/indent).
  // `height`/`ascent` are the spaced line box. `gapBefore` is the paragraph
  // spacing (spcAft of the previous paragraph plus spcBef of this one) that
  // precedes a paragraph's first line.
  type Line = {
    segs: Seg[]; align: string; height: number; ascent: number; hasMath: boolean;
    leftInset: number; availW: number; gapBefore: number; rtl: boolean;
    /** Sized by Excel's metric line box (one alphabetic baseline at `ascent`),
     * not the ordinary 1.2 em box. */
    metric?: boolean;
    /** The list marker of a paragraph's first line, `gap` px before the text. */
    marker?: { segs: Seg[]; width: number; gap: number };
  };

  // Real font ascent for a line's alphabetic baseline (used on lines that mix
  // text with an inline/display equation, where text and math share a baseline
  // = lineTop + ascent). Mirrors the pptx renderer: measure the rendered glyphs'
  // `actualBoundingBoxAscent` rather than the old flat 0.85×em heuristic, which
  // over-/under-estimated for CJK and tall fonts. `font` must already be a valid
  // CSS font string (measureText keys off `ctx.font`). Falls back to 0.85×px
  // when the metric is unavailable (0), matching the prior constant.
  const measuredAscent = (font: string, px: number): number => {
    const prev = ctx.font;
    ctx.font = font;
    const a = ctx.measureText('M').actualBoundingBoxAscent;
    ctx.font = prev;
    return a > 0 ? a : px * 0.85;
  };

  // Offset from a 'middle' paint position to that run's alphabetic baseline.
  const middleToAlphabetic = (seg: { font: string; text: string }): number => {
    const prevFont = ctx.font;
    const prevBaseline = ctx.textBaseline;
    ctx.font = seg.font;
    ctx.textBaseline = 'alphabetic';
    const alphabetic = ctx.measureText(seg.text).actualBoundingBoxAscent;
    ctx.textBaseline = 'middle';
    const middle = ctx.measureText(seg.text).actualBoundingBoxAscent;
    ctx.font = prevFont;
    ctx.textBaseline = prevBaseline;
    const offset = alphabetic - middle;
    return Number.isFinite(offset) ? offset : 0;
  };

  const hangingWidth = (segs: Seg[]): number => drawingMlHangingSpace(segs,
    (seg) => seg.kind === 'text' ? seg.text : undefined, (seg, text) => {
      ctx.font = (seg as Extract<Seg, { kind: 'text' }>).font;
      return ctx.measureText(text).width;
    });
  /** The segments of a line stretched to `width`, cut where a gap widens. */
  const justifySegs = (segs: Seg[], width: number): Seg[] => {
    const natural = segs.reduce((w, seg) => w + seg.w, 0) - hangingWidth(segs);
    return justifyLine<Seg & { text?: string }>(segs, width, natural, 'just', false)?.flatMap((seg): Seg[] => {
      // An equation is painted at its own width: the gap after it stands alone.
      if (seg.kind !== 'text') return [seg, { kind: 'tab', w: seg.jext }];
      if (!seg.splitBefore) return [{ ...seg, w: seg.w + seg.jext }];
      ctx.font = seg.font;
      const gap = seg.perGap ?? 0;
      const pieces = justifiedPiecePositions([...seg.text], seg.splitBefore, gap, (text) => ctx.measureText(text).width);
      const end = seg.w + seg.splitBefore.length * gap + seg.jext;
      return pieces.map((piece, i) => ({ ...seg, text: piece.text, w: (pieces[i + 1]?.dx ?? end) - piece.dx }));
    }) ?? segs;
  };

  /** The segments of a right-to-left line in visual order (UAX #9; a tab is
   * class S), cut where the embedding level changes, so that every piece reads
   * in one direction and the spaces and marks between two pieces stay there. */
  const visualSegs = (segs: Seg[]): Seg[] => {
    const options = { isTab: (seg: unknown) => (seg as Seg).kind === 'tab' };
    const units = resolveSegmentNativeLevelUnits(segs, true, options) ?? [];
    const pieces = segs.flatMap((seg, index): Seg[] => {
      if (seg.kind !== 'text') return [seg];
      const own = units.filter((unit) => unit.parentIndex === index);
      if (own.length < 2) return [seg];
      ctx.font = seg.font;
      let start = 0;
      return own.map((unit, i) => {
        const end = i === own.length - 1 ? seg.w : ctx.measureText(seg.text.slice(0, unit.endUTF16)).width;
        const piece = { ...seg, text: seg.text.slice(unit.startUTF16, unit.endUTF16), w: end - start };
        start = end;
        return piece;
      });
    });
    const { order, rtl } = computeSegmentLineVisualOrder(pieces, true, options);
    return order.map((index) => {
      const seg = pieces[index];
      return seg.kind === 'text' ? { ...seg, rtl: rtl[index] } : seg;
    });
  };

  // Wrap each paragraph into lines (segments preserve run order).
  const wrap = txt.wrap !== 'none';
  const lines: Line[] = [];
  // Natural (unspaced) height of each line, indexed like `lines`.
  const naturalHeights: number[] = [];
  let previousParagraph: { spaceAfter: import('./types.js').ShapeParagraph['spaceAfter']; lastNaturalHeight: number } | undefined;
  // eaVert span and cell advances for this body, one table per font keyed by
  // text: the break phase probes many prefixes of the same text.
  const eaVertFonts = new Map<string, Map<string, number>>();
  let eaVertCells = new Map<string, number>();
  const eaVertCell = (cell: string): number => {
    let width = eaVertCells.get(cell);
    if (width === undefined) {
      width = ctx.measureText(cell).width;
      eaVertCells.set(cell, width);
    }
    return width;
  };
  const listNumbers: DrawingMlListNumbers = new Map();
  /** The list marker of a paragraph (§21.1.2.4). It takes the size, colour and
   * face of the first text run where it states none, a number also its weight
   * and slant, and does not raise the line (Excel's PDF). */
  const listMarker = (p: import('./types.js').ShapeParagraph): Seg[] => {
    const { bullet } = p;
    const lvl = bullet?.lvl ?? 0;
    const hasContent = p.runs.some((run) => run.type === 'text' ? run.text !== '' : run.type === 'math' && mathRenders.has(run.nodes));
    const text = drawingMlListLabel(bullet, lvl, hasContent, listNumbers);
    if (!text || (bullet?.type !== 'char' && bullet?.type !== 'autoNum')) return [];
    const first = p.runs.find((run) => run.type === 'text' && run.text !== '') as ShapeTextRunPiece | undefined;
    const own = first?.symbolSource ?? first;
    const size = first && first.size > 0 ? first.size : DEFAULT_FONT_SIZE;
    const run: ShapeTextRunPiece = {
      type: 'text', text,
      bold: bullet.type === 'autoNum' && first?.bold === true, italic: bullet.type === 'autoNum' && first?.italic === true,
      size: bullet.sizePts ?? size * (bullet.sizePct ?? 100) / 100,
      color: bullet.color ?? first?.color,
      ...(bullet.fontFamily ? { fontFace: bullet.fontFamily } : { fontFace: own?.fontFace, fontCharset: own?.fontCharset }),
    };
    const pieces = symbolShapeRunPieces(ctx, run, (piece) => textFont(piece).font) ?? [run];
    return pieces.map((piece): Seg => {
      const { font } = textFont(piece);
      ctx.font = font;
      return { kind: 'text', text: piece.text, font, color: piece.color ?? '#000000', w: ctx.measureText(piece.text).width,
        ...(p.rtl ? { rtl: true } : {}) };
    });
  };
  // The shared DrawingML break phase owns every soft opportunity. Excel keeps
  // the resource resolver, equation raster, line-box policy, and paint here.
  for (const paragraph of txt.paragraphs) {
    const p = paragraph.rtl ? excelNumbersBeforeLatin(paragraph) : paragraph;
    const align = p.align || 'l';
    const marLpx = ((p.marL ?? 0) / EMU_PER_PX) * cs;
    const marRpx = ((p.marR ?? 0) / EMU_PER_PX) * cs;
    const indentPx = ((p.indent ?? 0) / EMU_PER_PX) * cs;
    const markerSegs = listMarker(p);
    const markerWidth = markerSegs.reduce((w, seg) => w + seg.w, 0);
    // A positive indent moves the marker, and the text follows it (Excel's PDF).
    const markerIndent = markerSegs.length > 0 ? Math.max(0, indentPx) : 0;
    const firstLine = drawingMlFirstLine(marLpx + markerIndent, indentPx - markerIndent, markerSegs.length > 0 ? markerWidth : undefined);
    const firstLineIndent = firstLine.text - marLpx;
    const rtl = p.rtl === true;
    const tabStops: DrawingMlTabStop[] = (p.tabStops ?? []).map((tab) => ({
      pos: tab.pos / EMU_PER_PX * cs, algn: tab.algn,
    }));
    // A hanging first line tabs to the left margin (Excel's PDF).
    if (firstLineIndent < 0) tabStops.push({ pos: marLpx, algn: 'l', implicit: true });
    const paraW = Math.max(0, innerW - marLpx - marRpx);
    type ShapeStyle = {
      kind: 'text' | 'math';
      font: string;
      color: string;
      pxSize: number;
      render?: MathRender;
      ascent?: number;
      descent?: number;
      /** m:oMathPara display equation (own line, no first-line indent). */
      display?: boolean;
      /** Its `m:jc`. */
      jc?: string;
      /** Authored face of a text run, for an empty line's fallback ascent. */
      face?: string;
      /** The text run, for its line box (textLineRatios). Not compared when
       * runs coalesce: runs differing only in it shape as one segment, and
       * the segment's sources give each stretch its run. */
      source?: ShapeTextRunPiece;
    };
    // The line box of one stretch of a broken line, from its own run.
    const lineRatios = (style: ShapeStyle, text: string): ShapeRunLineRatios | undefined =>
      textLineRatios(style.source, style.font, text);
    const input: DrawingMlInputRun<ShapeStyle>[] = [];
    /** Px size of each a:br that states one, by its index in `input`. */
    const breakSizes = new Map<number, number>();
    // The fallback stack follows the scripts of the text a run paints
    // (fontStackFor). UAX #29 puts the extenders that open a run (combining
    // marks, variation selectors, joiners: GB9-GB9b, GB11) into the previous
    // run's last cluster, and the shared breaker keeps that cluster whole. So
    // that leading fragment is resolved with the fallback context of the run
    // stretch holding its base and joins it in one painted segment when the
    // run properties agree; the rest of the run is resolved on its own text.
    // Both pieces keep the run as their source. Clusters are segmented once
    // per stretch of adjacent text runs; an a:br or an equation ends a
    // stretch, as in the breaker.
    const leadLength: number[] = [];
    /** The run whose remaining text holds the base of each leading fragment. */
    const leadBase: number[] = [];
    let stretch: number[] = [];
    const segmentStretch = (): void => {
      if (stretch.length === 0) return;
      const starts: number[] = [];
      let joined = '';
      for (const index of stretch) {
        starts.push(joined.length);
        joined += (p.runs[index] as Extract<import('./types.js').ShapeTextRun, { type: 'text' }>).text;
      }
      const bounds = graphemeClusterOffsets(joined);
      let bound = 0;
      // The latest run whose remaining text opens a cluster: its text is the
      // fallback context of every fragment that continues that cluster.
      let base = -1;
      stretch.forEach((index, k) => {
        const text = (p.runs[index] as Extract<import('./types.js').ShapeTextRun, { type: 'text' }>).text;
        const start = starts[k];
        if (!text) return;
        while (bound < bounds.length && bounds[bound] < start) bound++;
        const lead = start === 0 || bounds[bound] === start
          ? 0 : Math.min(bound < bounds.length ? bounds[bound] : joined.length, start + text.length) - start;
        leadLength[index] = lead;
        leadBase[index] = base;
        if (lead < text.length) base = index;
      });
      stretch = [];
    };
    p.runs.forEach((run, index) => {
      if (run.type === 'text') stretch.push(index);
      else if (run.type === 'break' || mathRenders.has(run.nodes)) segmentStretch();
    });
    segmentStretch();
    // The family list of each run's remaining text, by face. Script
    // detection scans the whole text, so each run's remaining text is scanned
    // once (XlsxTextCoverage) and every face of every fragment that continues
    // it reuses that coverage.
    const restCoverage: XlsxTextCoverage[] = [];
    const restFamilies = new Map<string, string>();
    const restFamily = (index: number, face: ShapeTextRunPiece): string => {
      const key = `${index}\u0000${face.symbolUnicode ? 1 : 0}\u0000${face.fontCharset ?? ''}\u0000${face.fontFace ?? ''}`;
      let family = restFamilies.get(key);
      if (family === undefined) {
        const base = p.runs[index] as ShapeTextRunPiece;
        const coverage = restCoverage[index] ??= new XlsxTextCoverage(base.text.slice(leadLength[index] ?? 0));
        family = textFamily(face, coverage);
        restFamilies.set(key, family);
      }
      return family;
    };
    p.runs.forEach((run, index) => {
      if (run.type === 'break') {
        if (run.fontSize) breakSizes.set(input.length, run.fontSize * PT_TO_PX * cs);
        input.push({ type: 'break' });
        return;
      }
      if (run.type === 'math') {
        const render = mathRenders.get(run.nodes);
        if (!render) return;
        if ((run as { __continues?: boolean }).__continues && input.at(-1)?.type === 'object') input.push({ type: 'break' });
        const pxSize = (run.fontSize ?? DEFAULT_FONT_SIZE) * PT_TO_PX * cs;
        const ascent = render.ascentEm * pxSize;
        const descent = render.descentEm * pxSize;
        const style: ShapeStyle = {
          kind: 'math', font: '', color: run.color ?? '#000000', pxSize,
          render, ascent, descent, display: run.display === true,
          jc: (run as { __jc?: string }).__jc,
        };
        input.push({ type: 'object', width: render.widthEm * pxSize, style, payload: style });
        return;
      }
      const piece = (text: string, family: string): void => {
        const { font, px } = textFont(run, 1, family);
        input.push({ type: 'text', text,
          style: { kind: 'text', font, color: run.color ?? '#000000', pxSize: px, face: run.fontFace,
            source: run as ShapeTextRunPiece } });
      };
      const lead = leadLength[index] ?? 0;
      if (lead > 0) piece(run.text.slice(0, lead), restFamily(leadBase[index], run));
      if (lead < run.text.length || run.text === '') piece(run.text.slice(lead), restFamily(index, run));
    });
    // A break after a display equation ends its line and opens no empty one.
    const beforeLast = input.at(-2);
    if (input.at(-1)?.type === 'break' && beforeLast?.type === 'object' && beforeLast.style.display) input.pop();
    const broken = breakDrawingMlText(input, {
      maxWidth: wrap ? paraW : Infinity,
      firstLineIndent,
      keepTerminalSpaces: !wrap && (align === 'ctr' || align === 'r'),
      measureText(text, style) {
        ctx.font = style.font;
        if (!eaVertUpright) return ctx.measureText(text).width;
        // An eaVert line advances by what its painter draws (sideways runs
        // whole, every upright cell on its own).
        let cells = eaVertFonts.get(style.font);
        if (cells === undefined) eaVertFonts.set(style.font, cells = new Map());
        eaVertCells = cells;
        return eaVertRunAdvance(ctx, text, eaVertCell);
      },
      sameStyle: (left, right) => left.kind === right.kind
        && left.font === right.font && left.color === right.color
        && left.pxSize === right.pxSize,
      tabStops,
      defaultTabSize: (p.defTabSz ?? EMU_PER_INCH) / EMU_PER_PX * cs,
      tabStartPen: (index) => marLpx + (index === 0 ? firstLineIndent : 0),
    });
    // Empty lines take the nearest preceding text run's size and face.
    const runIndexOf = new Map<ShapeStyle, number>();
    input.forEach((item, idx) => { if (item.type === 'text') runIndexOf.set(item.style, idx); });
    let fallback: ShapeStyle | undefined;
    let fallbackIndex = -1;
    const noteText = (style: ShapeStyle): void => {
      const idx = runIndexOf.get(style) ?? -1;
      if (idx >= fallbackIndex) { fallback = style; fallbackIndex = idx; }
    };
    const fallbackFont = (pxSize: number): string => `${pxSize}px ${contextScoped(ctx,
      fontStackFor(fallback?.face, undefined, '', contextSubstitutions(ctx), contextRegularAlias(ctx, fallback?.face)))}`;
    const emptyLineBox = (breakSize?: number): { height: number; ascent: number } => {
      const pxSize = breakSize ?? fallback?.pxSize ?? DEFAULT_FONT_SIZE * PT_TO_PX * cs;
      const ratios = fallback ? lineRatios(fallback, ' ') : undefined;
      if (ratios) {
        return {
          height: pxSize * (ratios.ascentRatio + ratios.descentRatio),
          ascent: pxSize * ratios.ascentRatio,
        };
      }
      return { height: pxSize * 1.2, ascent: measuredAscent(fallbackFont(pxSize), pxSize) };
    };
    const reduction = txt.autoFit === 'norm' ? txt.lnSpcReduction ?? 0 : 0;
    const spaceLine = excelShapeSpacing(p.spaceLine);
    const lineHeightOf = (natural: number): number => drawingMlLineHeight(
      natural, spaceLine, PT_TO_PX * cs, reduction,
    );
    // A metric line box keeps its natural ascent/descent split, which
    // a:lnSpc then re-divides (drawingMlSpacedLineBox).
    const metricLine = (ascent: number, descent: number): { height: number; ascent: number } => {
      const box = drawingMlSpacedLineBox({ ascent, descent }, spaceLine, PT_TO_PX * cs, reduction);
      return { height: box.ascent + box.descent, ascent: box.ascent };
    };
    const firstLineIndex = lines.length;
    const equationGroup: Line[] = [];
    let displayFirst = false;
    for (const [index, brokenLine] of broken.entries()) {
      let segs: Seg[] = [];
      // A line that holds only an a:br is as tall as the break (Excel's PDF).
      const breakSize = breakSizes.get(brokenLine.endBreakRun ?? -1);
      let naturalHeight = 0;
      let ascent = 0;
      let metricAscent = 0;
      let metricDescent = 0;
      // The line box of a line with an equation. Its text stands where the
      // ordinary line box seats it, and the equation claims the text line of
      // its size and the leading Office keeps above it (Excel's PDF).
      let mathAscent = 0;
      let mathDescent = 0;
      const addText = (font: string, pxSize: number): void => {
        const textAscent = pxSize * 0.6 + middleToAlphabetic({ font, text: 'M' });
        mathAscent = Math.max(mathAscent, textAscent);
        mathDescent = Math.max(mathDescent, pxSize * 1.2 - textAscent);
      };
      let display: ShapeStyle | undefined;
      const hasMath = brokenLine.segments.some((part) => part.type === 'object');
      // A stretch without a metric box puts this line on the ordinary model.
      let ordinaryLine = false;
      const addMetric = (style: ShapeStyle, text: string): void => {
        const ratios = lineRatios(style, text);
        if (!ratios) { ordinaryLine = true; return; }
        metricAscent = Math.max(metricAscent, style.pxSize * ratios.ascentRatio);
        metricDescent = Math.max(metricDescent, style.pxSize * ratios.descentRatio);
      };
      for (const part of brokenLine.segments) {
        if (part.type === 'tab') {
          segs.push({ kind: 'tab', w: part.width });
          continue;
        }
        if (part.type === 'object') {
          const style = part.style;
          if (!style.render) continue;
          const equation = { ascent: style.ascent ?? 0, descent: style.descent ?? 0 };
          segs.push({ kind: 'math', render: style.render, color: style.color, w: part.width, ...equation });
          addText(fallbackFont(style.pxSize), style.pxSize);
          mathAscent = Math.max(mathAscent, equation.ascent + style.pxSize * MATH_LEADING_EM);
          mathDescent = Math.max(mathDescent, equation.descent);
          if (style.display) display ??= style;
          continue;
        }
        const style = part.style;
        segs.push({ kind: 'text', text: part.text, font: style.font,
          color: style.color, w: part.width });
        naturalHeight = Math.max(naturalHeight, style.pxSize * 1.2);
        if (hasMath) addText(style.font, style.pxSize);
        // Coalesced runs share the paint font; each stretch is sized by its
        // own run (its authored face's Far East class, say).
        if (metricBody) {
          for (const source of part.sources ?? [{ run: -1, start: 0, end: part.text.length }]) {
            const item = input[source.run];
            addMetric(item?.type === 'text' ? item.style : style, part.text.slice(source.start, source.end));
          }
        }
        noteText(style);
      }
      // Runs that paint nothing (trimmed or wrapped spaces) still size their line.
      for (const idx of brokenLine.hiddenRuns ?? []) {
        const item = input[idx];
        if (item.type !== 'text') continue;
        naturalHeight = Math.max(naturalHeight, item.style.pxSize * 1.2);
        if (hasMath) addText(item.style.font, item.style.pxSize);
        // It paints nothing here: the face that paints a space (the first
        // face of its stack) sizes it.
        if (metricBody) addMetric(item.style, ' ');
        noteText(item.style);
      }
      let height: number;
      const metric = metricBody && !ordinaryLine;
      if (hasMath) {
        naturalHeight = mathAscent + mathDescent;
        ({ height, ascent } = metricLine(mathAscent, mathDescent));
      } else if (metric) {
        // Office shares one baseline across the runs of a line and unions their
        // ascents and descents (#1604 controls: Arial+Meiryo, Arial+MS Gothic,
        // 11+40 pt runs in one line).
        if (metricAscent + metricDescent === 0) {
          const blank = emptyLineBox(breakSize);
          metricAscent = blank.ascent;
          metricDescent = blank.height - blank.ascent;
        }
        naturalHeight = metricAscent + metricDescent;
        ({ height, ascent } = metricLine(metricAscent, metricDescent));
      } else {
        if (naturalHeight === 0) ({ height: naturalHeight, ascent } = emptyLineBox(breakSize));
        height = lineHeightOf(naturalHeight);
      }
      // Classify this line by its own equation: an inline equation on a
      // paragraph's first line keeps the first-line indent even when a later
      // equation in the paragraph is display math.
      const indent = !display && index === 0 ? firstLineIndent : 0;
      // Excel fills every line but the last one, also before an a:br.
      if (wrap && !eaVertUpright && (align === 'just' || align === 'justLow') && index < broken.length - 1 && !rtl
        && !segs.some((seg) => seg.kind === 'tab') && !segmentsHaveRtl(segs)) segs = justifySegs(segs, paraW - indent);
      const line: Line = {
        segs, align: display ? 'l' : rtl && align !== 'l' && align !== 'ctr' ? 'r' : align, height, ascent, hasMath, metric,
        // The leading edge of a right-to-left line is its right one.
        leftInset: rtl ? marRpx : marLpx + indent, availW: paraW - indent, gapBefore: 0, rtl,
        marker: index === 0 && markerSegs.length > 0
          ? { segs: markerSegs, width: markerWidth, gap: firstLine.text - firstLine.marker } : undefined,
      };
      if (display) {
        line.leftInset = drawingMlEquationX(display.jc, innerW, marLpx, segs.reduce((w, seg) => w + seg.w, 0));
        if (index === 0) displayFirst = true;
        if (display.jc === undefined || display.jc === 'centerGroup') equationGroup.push(line);
      }
      lines.push(line);
      naturalHeights.push(naturalHeight);
    }
    // The equations of a paragraph start together, the widest one centred
    // (Excel's PDF, with an a:br or in one m:oMathPara).
    const groupInset = equationGroup.reduce((inset, line) => Math.min(inset, line.leftInset), Infinity);
    for (const line of equationGroup) line.leftInset = groupInset;
    // §21.1.2.2.10 spcBef / §21.1.2.2.9 spcAft. Excel adds the previous
    // paragraph's spcAft and this paragraph's spcBef (#1604: 12 + 18 pt gave
    // 30 pt), and ignores spcBef on the body's first paragraph. A percentage
    // refers to the natural single-line height of the adjacent line. Each
    // value is first rounded to a whole unit (excelShapeSpacing). A paragraph
    // that starts with a display equation has no space before (Excel's PDF).
    if (lines.length > firstLineIndex) {
      if (previousParagraph && firstLineIndex > 0) {
        lines[firstLineIndex].gapBefore = drawingMlParagraphSpacing(
          excelShapeSpacing(previousParagraph.spaceAfter), previousParagraph.lastNaturalHeight, PT_TO_PX * cs,
        ) + (displayFirst ? 0 : drawingMlParagraphSpacing(excelShapeSpacing(p.spaceBefore), naturalHeights[firstLineIndex], PT_TO_PX * cs));
      }
      previousParagraph = { spaceAfter: p.spaceAfter, lastNaturalHeight: naturalHeights[lines.length - 1] };
    }
  }

  // Canvas px size of a CSS font string built by textFont.
  const fontPx = (font: string): number => Number(/(\d+(?:\.\d+)?)px/u.exec(font)?.[1] ?? 0);

  // Excel leaves out the lines that do not fit between the insets, keeps at
  // least the first one, and anchors the rest; `ellipsis` marks the last one
  // (Excel's PDFs of five lines in boxes of 30 to 66 pt, every anchor). It
  // wants the whole line inside. Here half of it is enough, so that a slightly
  // taller substitute font does not lose a line that Excel shows.
  if (shapeTextCutsLines(txt)) {
    let used = 0;
    const kept = lines.findIndex((line, i) => {
      used += line.gapBefore + line.height;
      return i > 0 && used - line.height / 2 > rect.height;
    });
    if (kept > 0) {
      lines.length = kept;
      const last = lines[kept - 1].segs.at(-1);
      if (txt.vertOverflow === 'ellipsis' && last?.kind === 'text') {
        ctx.font = last.font;
        const w = ctx.measureText(`${last.text}\u2026`).width;
        // Without room for it the mark is left out (Excel's PDF of a box whose
        // insets leave no width).
        if (w <= rect.width) Object.assign(last, { text: `${last.text}\u2026`, w });
      }
    }
  }

  // Total text block height
  const blockH = lines.reduce((s, l) => s + l.gapBefore + l.height, 0);

  // Vertical anchor — ECMA-376 §20.1.7.2 <a:bodyPr anchor>.
  // For 'ctr' we intentionally skip Math.max(0,...) so the block stays
  // visually centered even when blockH exceeds innerH (text clips at edge).
  const y0 = drawingMlBlockTop(txt.anchor, rect, blockH);

  // One text segment at an alphabetic baseline; in an eaVert frame each glyph
  // takes its UAX #50 orientation over the same advance.
  const paintText = (seg: Extract<Seg, { kind: 'text' }>, penX: number, baseline: number): void => {
    if (eaVertUpright) drawEaVertRun(ctx, seg.text, penX, baseline, fontPx(seg.font), 0, 'fill', true);
    else if (seg.rtl === undefined) ctx.fillText(seg.text, penX, baseline);
    else {
      const { direction, textAlign } = ctx;
      ctx.direction = seg.rtl ? 'rtl' : 'ltr';
      ctx.textAlign = 'left';
      ctx.fillText(seg.text, penX, baseline);
      ctx.direction = direction;
      ctx.textAlign = textAlign;
    }
  };

  let lineTop = y0;
  for (const line of lines) {
    lineTop += line.gapBefore;
    // The painted line box: in place, or (mongolianVert) reflected across the
    // inset rectangle, which also reflects the anchored block.
    const boxTop = linesReflected ? 2 * rect.top + rect.height - lineTop - line.height : lineTop;
    const totalW = line.segs.reduce((s, seg) => s + seg.w, 0);
    // Per-line region: the left edge is padLeft + the paragraph's left inset
    // (marL, plus first-line indent on the first line), and alignment happens
    // within the line's available width (paraW). ECMA-376 §21.1.2.2.7.
    const base = padLeft + line.leftInset;
    const hangingSpace = wrap && (line.rtl || line.align === 'ctr' || line.align === 'r')
      && !line.segs.some((seg) => seg.kind === 'tab') ? hangingWidth(line.segs) : 0;
    // A line wider than its box keeps its alignment (Excel's PDF of
    // wrap="none"); a wrapped one is wider only by a glyph that has no room.
    const x = drawingMlLineX(line.align, base, line.availW, totalW - hangingSpace, false, !wrap || innerW === 0)
      - (line.rtl ? hangingSpace : 0);
    const ordered = line.rtl ? visualSegs(line.segs) : line.segs;
    const paintSegments = ordered.map((seg) => ({ type: 'object' as const, style: seg, width: seg.w }));
    /** The marker keeps its distance to the text wherever the text stands. */
    const paintMarker = (baseline: number): void => {
      if (!line.marker) return;
      const { segs, width, gap } = line.marker;
      let penX = line.rtl ? x + totalW + gap - width : x - gap;
      ctx.textBaseline = 'alphabetic';
      for (const seg of segs) {
        if (seg.kind !== 'text') continue;
        ctx.font = seg.font;
        ctx.fillStyle = seg.color;
        paintText(seg, penX, baseline);
        penX += seg.w;
      }
    };

    if (line.hasMath) {
      // A line containing an equation aligns text AND the math raster to a
      // shared alphabetic baseline (= lineTop + ascent), so the equation sits
      // on the same baseline as adjacent text. (Pure-text lines keep the
      // simpler 'middle' baseline below.)
      //
      // A size residual of the equation itself is NOT fixable here: it is a
      // construct-specific difference between the
      // two math typesetting systems (MathJax + STIX Two Math vs Office +
      // Cambria Math MATH-table constants — display-operator variant ladders,
      // limit/fraction shift minima). Measured Office/ours ink-height ratios
      // even flip sign per construct (~1.17x for a display sum with limits,
      // ~0.89x for display fractions + radicals, ~1.0x for plain scripts), so
      // no font-metrics-derived scale factor exists and emulating Cambria
      // Math's constants is out of policy. Adjudicated won't-fix in #877 — see
      // the measurement comment there before re-litigating.
      ctx.textBaseline = 'alphabetic';
      const baseline = boxTop + line.ascent;
      paintDrawingMlLine(paintSegments, x, baseline, (part, penX) => {
        const seg = part.style;
        if (seg.kind === 'text') {
          ctx.font = seg.font;
          ctx.fillStyle = seg.color;
          paintText(seg, penX, baseline);
        } else if (seg.kind === 'math') {
          const img = cachedTintedMathRaster(seg.render, seg.color);
          drawMathRaster(ctx, img, penX, baseline - seg.ascent, seg.w, seg.ascent + seg.descent);
        }
      });
      paintMarker(baseline);
    } else if (line.metric) {
      // Excel's metric line box: one alphabetic baseline at the line ascent.
      ctx.textBaseline = 'alphabetic';
      const baseline = boxTop + line.ascent;
      paintDrawingMlLine(paintSegments, x, baseline, (part, penX) => {
        const seg = part.style;
        if (seg.kind === 'text') {
          ctx.font = seg.font;
          ctx.fillStyle = seg.color;
          paintText(seg, penX, baseline);
        }
      });
      paintMarker(baseline);
    } else {
      // Ordinary 1.2 em line box, centred on the line's largest run. Office
      // puts every run of a line on one baseline (#1604 mixed-run controls),
      // so runs in another font or size share that run's alphabetic baseline
      // instead of each being centred on its own em box.
      const drawY = boxTop + line.height / 2;
      const textSegs = line.segs.filter((seg): seg is Extract<Seg, { kind: 'text' }> => seg.kind === 'text');
      const lead = textSegs.reduce<Extract<Seg, { kind: 'text' }> | undefined>((best, seg) => (
        !best || fontPx(seg.font) > fontPx(best.font) ? seg : best), undefined);
      const shared = lead && textSegs.some((seg) => seg.font !== lead.font)
        ? drawY + middleToAlphabetic(lead) : undefined;
      ctx.textBaseline = shared === undefined ? 'middle' : 'alphabetic';
      const y = shared ?? drawY;
      paintDrawingMlLine(paintSegments, x, y, (part, penX) => {
        const seg = part.style;
        if (seg.kind === 'text') {
          ctx.font = seg.font;
          ctx.fillStyle = seg.color;
          if (eaVertUpright && shared === undefined) {
            // The eaVert painter takes the alphabetic baseline of the
            // run's middle-centred line box.
            ctx.textBaseline = 'alphabetic';
            paintText(seg, penX, y + middleToAlphabetic(seg));
            ctx.textBaseline = 'middle';
          } else paintText(seg, penX, y);
        }
      });
      paintMarker(shared ?? drawY + (lead ? middleToAlphabetic(lead) : 0));
    }
    lineTop += line.height;
  }
}


/** Excel's printed DrawingML pattern stays on the page axes through shape
 * rotation, reflection and a rotated group. The fill itself is phased from
 * the unrotated shape anchor. Counter-transform only the pattern coordinates;
 * the shape geometry continues to follow the authored transform. The six
 * baseline/rotation/flip/group controls all exported an axis-aligned 8 pt PDF
 * tile, including the rotated and reflected cases. */
function axisAlignedPatternTransform(
  shape: ShapeInfo,
  width: number,
  height: number,
): DOMMatrix2DInit | undefined {
  if (shape.rot === 0 && !shape.flipH && !shape.flipV) return undefined;
  const angle = shape.rot * Math.PI / 180;
  const cosine = Math.cos(angle);
  const sine = Math.sin(angle);
  const fx = shape.flipH ? -1 : 1;
  const fy = shape.flipV ? -1 : 1;
  // Inverse of the local centre rotation/reflection used by drawShape.
  const a = fx * cosine;
  const b = -fy * sine;
  const c = fx * sine;
  const d = fy * cosine;
  const cx = width / 2;
  const cy = height / 2;
  return { a, b, c, d, e: cx - a * cx - c * cy, f: cy - b * cx - d * cy };
}

/** Resolve once per shape, including all fill-bearing custom subpaths. */
function resolveSpreadsheetShapeFill(
  ctx: CanvasRenderingContext2D,
  shape: ShapeInfo,
  width: number,
  height: number,
  cs: number,
  loadedImages?: Map<string, CanvasImageSource | null>,
): ReturnType<typeof resolveFill> {
  // A hatch has no fill style: `fillShape` strokes its lines in the path.
  if (shape.fill?.fillType === 'hatch') return null;
  if (shape.fill?.fillType === 'image') {
    return resolveImageShapeFill(ctx, shape.fill, width, height, cs, loadedImages);
  }
  const fill = shape.fill ?? (shape.fillColor
    ? { fillType: 'solid' as const, color: shape.fillColor }
    : null);
  // Excel's direct PDF export uses the same 8 pt tile artwork and cell size
  // as PowerPoint, but its print pattern matrix starts at each shape's X and
  // an 8 pt grid measured from the PDF page bottom. The sheet viewer has no
  // print-page origin, so its phase is anchored to this local shape frame.
  // One point is 4/3 CSS pixels at native zoom; cellScale changes the sheet
  // coordinate system without an additional canvas scale for shape painting.
  return resolveFill(
    fill, ctx, 0, 0, width, height, shape.rot, PT_TO_PX * cs,
    axisAlignedPatternTransform(shape, width, height),
    (target, x, y, w, h) => appendSpreadsheetShapeOutline(target, shape, x, y, w, h),
  );
}

/** Hatch lines closer than this many device pixels merge into one tone. */
const HATCH_MIN_DEVICE_SPACING = 2;
/** Guard on the lines of one hatch family where the context cannot report
 *  its transform (then the shape box, not the visible canvas, is covered). */
const MAX_HATCH_LINES = 16_384;

/** The part of the local box `[0, width] × [0, height]` on the canvas, in
 *  local coordinates, and the context's device pixels per local unit. */
function visibleLocalBox(
  ctx: CanvasRenderingContext2D,
  width: number,
  height: number,
): { box: [number, number, number, number]; unit: number } {
  const box: [number, number, number, number] = [Math.min(0, width), Math.min(0, height), Math.max(0, width), Math.max(0, height)];
  const transform = typeof ctx.getTransform === 'function' ? ctx.getTransform() : null;
  const canvas = ctx.canvas as { width?: number; height?: number } | undefined;
  if (!transform || !canvas?.width || !canvas.height) return { box, unit: 1 };
  const { a, b, c, d, e, f } = transform;
  const det = a * d - b * c;
  const unit = Math.sqrt(Math.abs(det));
  if (!Number.isFinite(unit) || unit === 0) return { box, unit: 1 };
  // Device corners mapped back through the inverse 2D affine transform.
  const corners = [[0, 0], [canvas.width, 0], [0, canvas.height], [canvas.width, canvas.height]]
    .map(([x, y]) => ({
      x: (d * (x - e) - c * (y - f)) / det,
      y: (a * (y - f) - b * (x - e)) / det,
    }));
  const xs = corners.map(p => p.x);
  const ys = corners.map(p => p.y);
  return {
    box: [
      Math.max(box[0], Math.min(...xs)), Math.max(box[1], Math.min(...ys)),
      Math.min(box[2], Math.max(...xs)), Math.min(box[3], Math.max(...ys)),
    ],
    unit,
  };
}

/**
 * Paint an OpenDocument hatch (ODF 1.3 Part 3 §16.42 `draw:hatch`) into
 * the current path: the optional background, then line families
 * `distancePt` apart, the first rotated `angle` degrees counter-clockwise
 * from the horizontal, a `double` hatch adding the perpendicular family
 * and a `triple` hatch also the family 45° further counter-clockwise: the
 * geometry LibreOffice draws (the reader records how it differs from the
 * wording of §19.209 / §19.218.3). The lines are stroked directly inside the path's clip, over
 * the visible part of the shape only, and never closer than
 * {@link HATCH_MIN_DEVICE_SPACING} device pixels: the work and memory are
 * bounded by the canvas size, whatever the authored spacing and zoom. The
 * current path is left intact for the stroke that follows.
 */
function paintHatchFill(
  ctx: CanvasRenderingContext2D,
  fill: ShapeHatchFill,
  width: number,
  height: number,
  cs: number,
  fillRule: CanvasFillRule,
): boolean {
  if (fill.background) {
    ctx.fillStyle = fill.background;
    ctx.fill(fillRule);
  }
  const { box: [x0, y0, x1, y1], unit } = visibleLocalBox(ctx, width, height);
  if (!(x1 > x0 && y1 > y0)) return true;
  const authored = fill.distancePt * PT_TO_PX * cs;
  const extent = Math.hypot(x1 - x0, y1 - y0);
  const period = Math.max(
    Number.isFinite(authored) && authored > 0 ? authored : 0,
    HATCH_MIN_DEVICE_SPACING / unit,
    extent / MAX_HATCH_LINES,
  );
  const axis = (-fill.angle * Math.PI) / 180;
  const families = [axis];
  if (fill.lines >= 2) families.push(axis + Math.PI / 2);
  if (fill.lines >= 3) families.push(axis - Math.PI / 4);
  const corners = [[x0, y0], [x1, y0], [x0, y1], [x1, y1]];
  const lineWidth = Math.max(1, cs);
  ctx.save();
  ctx.clip(fillRule);
  ctx.fillStyle = fill.color;
  for (const angle of families) {
    const dx = Math.cos(angle);
    const dy = Math.sin(angle);
    // In the family's frame (x along the lines), line k lies at y = k ·
    // period; x spans the visible box. Each line is a thin filled rect:
    // `fillRect` leaves the current path intact for the stroke after.
    const along = corners.map(([x, y]) => x * dx + y * dy);
    const across = corners.map(([x, y]) => -x * dy + y * dx);
    const tMin = Math.min(...along);
    const tMax = Math.max(...along);
    const first = Math.ceil(Math.min(...across) / period);
    const last = Math.floor(Math.max(...across) / period);
    ctx.save();
    ctx.rotate(angle);
    for (let k = first; k <= last; k++) {
      ctx.fillRect(tMin, k * period - lineWidth / 2, tMax - tMin, lineWidth);
    }
    ctx.restore();
  }
  ctx.restore();
  return true;
}

/**
 * Paint a hatch at `alpha` into the current path. The opacity is of the
 * whole fill (ODF §20.152), not of each line: crossings and the background
 * under the lines must not show through twice, so the hatch is painted
 * opaque on a layer the size of the shape's visible part and the layer is
 * drawn once at `alpha`. Returns false where no layer can be made (the
 * caller then paints the lines at `alpha` directly); the current path is
 * left intact.
 */
function paintTranslucentHatchFill(
  ctx: CanvasRenderingContext2D,
  fill: ShapeHatchFill,
  width: number,
  height: number,
  cs: number,
  alpha: number,
  fillRule: CanvasFillRule,
): boolean {
  const transform = typeof ctx.getTransform === 'function' ? ctx.getTransform() : null;
  if (!transform || typeof ctx.drawImage !== 'function') return false;
  const { box: [x0, y0, x1, y1] } = visibleLocalBox(ctx, width, height);
  if (!(x1 > x0 && y1 > y0)) return true;
  const { a, b, c, d, e, f } = transform;
  const corners = [[x0, y0], [x1, y0], [x0, y1], [x1, y1]]
    .map(([x, y]) => [a * x + c * y + e, b * x + d * y + f]);
  const left = Math.floor(Math.min(...corners.map(p => p[0])));
  const top = Math.floor(Math.min(...corners.map(p => p[1])));
  const layerWidth = Math.ceil(Math.max(...corners.map(p => p[0]))) - left;
  const layerHeight = Math.ceil(Math.max(...corners.map(p => p[1]))) - top;
  if (![left, top, layerWidth, layerHeight].every(Number.isFinite)) return false;
  if (!(layerWidth > 0 && layerHeight > 0)) return true;
  const layer = createAuxCanvas(layerWidth, layerHeight);
  const layerCtx = layer?.getContext('2d') as CanvasRenderingContext2D | null | undefined;
  if (!layer || !layerCtx) return false;
  layerCtx.setTransform(a, b, c, d, e - left, f - top);
  layerCtx.beginPath();
  layerCtx.rect(x0, y0, x1 - x0, y1 - y0);
  paintHatchFill(layerCtx, fill, width, height, cs, fillRule);
  ctx.save();
  ctx.clip(fillRule);
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.globalAlpha *= alpha;
  ctx.drawImage(layer, left, top);
  ctx.restore();
  return true;
}

/** The natural size of the image behind each picture-fill pattern, for the
 *  staggered painter (a pattern does not expose its image). */
const imageFillNaturalSize = new WeakMap<CanvasPattern, { iw: number; ih: number }>();

/** The placement of a picture fill in a `width` × `height` box: the size
 *  of the picture (one tile) and the origin of the tile `align` and
 *  `offset` place. */
function imageFillGeometry(
  fill: ShapeImageFill, iw: number, ih: number, width: number, height: number, cs: number,
): { tileW: number; tileH: number; x: number; y: number } {
  if (fill.layout === 'stretch') return { tileW: width, tileH: height, x: 0, y: 0 };
  const edge = (size: ShapeImageFill['width'], natural: number, box: number): number =>
    size === undefined ? natural * cs : 'pt' in size ? size.pt * PT_TO_PX * cs : size.fraction * box;
  const tileW = edge(fill.width, iw, width);
  const tileH = edge(fill.height, ih, height);
  const tiled = fill.layout === 'tile';
  return {
    tileW, tileH,
    x: (width - tileW) * fill.align[0] + (tiled ? fill.offset[0] * tileW : 0),
    y: (height - tileH) * fill.align[1] + (tiled ? fill.offset[1] * tileH : 0),
  };
}

/**
 * A picture fill (OpenDocument `draw:fill-image`, §16.41): stretched over
 * the shape box, or at its own size (the image's natural size at 96 DPI
 * where an edge is not authored) repeated or drawn once, placed in the box
 * by `align` and, when repeated, moved by `offset`. The image is
 * pre-decoded by the render orchestrator under its package path. A
 * staggered repetition is painted by {@link paintStaggeredImageFill}.
 */
function resolveImageShapeFill(
  ctx: CanvasRenderingContext2D,
  fill: ShapeImageFill,
  width: number,
  height: number,
  cs: number,
  loadedImages?: Map<string, CanvasImageSource | null>,
): CanvasPattern | null {
  const image = loadedImages?.get(fill.imagePath);
  if (!image) return null;
  const natural = image as { width?: number; height?: number };
  const iw = Number(natural.width) || 0;
  const ih = Number(natural.height) || 0;
  if (iw <= 0 || ih <= 0) return null;
  const { tileW, tileH, x, y } = imageFillGeometry(fill, iw, ih, width, height, cs);
  // A picture without a finite, positive size or place paints nothing.
  if (!(tileW > 0 && tileH > 0) || ![tileW, tileH, x, y].every(Number.isFinite)) return null;
  const pattern = ctx.createPattern(image, fill.layout === 'tile' ? 'repeat' : 'no-repeat');
  if (!pattern) return null;
  if (typeof pattern.setTransform === 'function') {
    pattern.setTransform({ a: tileW / iw, b: 0, c: 0, d: tileH / ih, e: x, f: y });
  }
  imageFillNaturalSize.set(pattern, { iw, ih });
  return pattern;
}

/**
 * Paint a repeated picture whose every second row or column of tiles is
 * moved (`shift`, ODF §20.175 `draw:tile-repeat-offset`) into the current
 * path: one band per visible row (or column) of tiles, each filled with the
 * pattern at that band's position. A canvas pattern cannot stagger itself.
 * The bands cover the visible part of the shape only, and tiles under one
 * device pixel are not staggered (the stagger could not be seen), so the
 * work is bounded by the canvas size. Returns false when there is nothing
 * to stagger; the current path is left intact.
 */
function paintStaggeredImageFill(
  ctx: CanvasRenderingContext2D,
  fill: ShapeImageFill,
  pattern: CanvasPattern,
  width: number,
  height: number,
  cs: number,
  fillRule: CanvasFillRule,
): boolean {
  const shift = fill.shift;
  const natural = imageFillNaturalSize.get(pattern);
  if (!shift || fill.layout !== 'tile' || !natural || typeof pattern.setTransform !== 'function') return false;
  const { iw, ih } = natural;
  const { tileW, tileH, x, y } = imageFillGeometry(fill, iw, ih, width, height, cs);
  const { box: [x0, y0, x1, y1], unit } = visibleLocalBox(ctx, width, height);
  if (!(x1 > x0 && y1 > y0)) return true;
  const rows = 'rows' in shift;
  const across = rows ? tileH : tileW;
  if (!(across * unit >= 1) || !Number.isFinite(tileW) || !Number.isFinite(tileH)) return false;
  const start = rows ? y : x;
  const [from, to] = rows ? [y0, y1] : [x0, x1];
  const amount = (rows ? shift.rows * tileW : shift.columns * tileH);
  // The bands over the visible extent, counted: an origin so far away that
  // band numbers lose integer precision has no parity to stagger by, and
  // the count (the visible extent in tiles) bounds the loop by itself.
  const first = Math.floor((from - start) / across);
  const count = Math.ceil((to - start) / across) - first;
  if (!Number.isSafeInteger(first) || !Number.isSafeInteger(count) || !Number.isFinite(amount)) return false;
  ctx.save();
  ctx.clip(fillRule);
  ctx.fillStyle = pattern;
  for (let k = 0; k < count; k++) {
    const band = first + k;
    const moved = band % 2 === 0 ? 0 : amount;
    pattern.setTransform({
      a: tileW / iw, b: 0, c: 0, d: tileH / ih,
      e: x + (rows ? moved : 0), f: y + (rows ? 0 : moved),
    });
    // `fillRect` leaves the current path intact for the stroke after.
    if (rows) ctx.fillRect(x0, start + band * across, x1 - x0, across);
    else ctx.fillRect(start + band * across, y0, across, y1 - y0);
  }
  ctx.restore();
  return true;
}

/** Fill the current path; reuse one raster across a custom shape's subpaths. */
function fillShape(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo,
  width: number, height: number, cs: number,
  paint = resolveSpreadsheetShapeFill(ctx, shape, width, height, cs),
  fillRule: CanvasFillRule = 'nonzero',
): boolean {
  // The opacity of a hatch or picture fill (colours carry their own alpha).
  const fill = shape.fill;
  const alpha = (fill?.fillType === 'hatch' || fill?.fillType === 'image') && fill.alpha !== undefined
    && Number.isFinite(fill.alpha) ? Math.min(1, Math.max(0, fill.alpha)) : 1;
  if (alpha >= 1) return fillShapeOpaque(ctx, shape, width, height, cs, paint, fillRule);
  if (fill?.fillType === 'hatch' && paintTranslucentHatchFill(ctx, fill, width, height, cs, alpha, fillRule)) return true;
  const previous = ctx.globalAlpha;
  ctx.globalAlpha = previous * alpha;
  try {
    return fillShapeOpaque(ctx, shape, width, height, cs, paint, fillRule);
  } finally {
    ctx.globalAlpha = previous;
  }
}

function fillShapeOpaque(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo,
  width: number, height: number, cs: number,
  paint: ReturnType<typeof resolveSpreadsheetShapeFill>,
  fillRule: CanvasFillRule,
): boolean {
  if (shape.fill?.fillType === 'hatch') return paintHatchFill(ctx, shape.fill, width, height, cs, fillRule);
  if (!paint) return false;
  if (shape.fill?.fillType === 'image' && shape.fill.shift && typeof paint === 'object' && 'setTransform' in paint
      && paintStaggeredImageFill(ctx, shape.fill, paint, width, height, cs, fillRule)) return true;
  ctx.fillStyle = paint;
  ctx.fill(fillRule);
  return true;
}

function shapeStroke(shape: ShapeInfo): Stroke | null {
  if (!shape.strokeColor || shape.strokeWidth <= 0) return null;
  return {
    color: shape.strokeColor,
    width: shape.strokeWidth,
    ...(shape.strokeFill ? { fill: shape.strokeFill } : {}),
    ...(shape.strokeDashStyle ? { dashStyle: shape.strokeDashStyle } : {}),
    ...(shape.strokeCustomDash?.length ? { customDash: shape.strokeCustomDash } : {}),
    ...(shape.strokeLineCap ? { lineCap: shape.strokeLineCap } : {}),
    ...(shape.strokeLineJoin ? { lineJoin: shape.strokeLineJoin } : {}),
    ...(shape.strokeMiterLimit !== undefined ? { miterLimit: shape.strokeMiterLimit } : {}),
    ...(shape.strokeAlignment ? { alignment: shape.strokeAlignment } : {}),
    ...(shape.strokeCmpd ? { cmpd: shape.strokeCmpd } : {}),
    ...(shape.strokeHeadEnd ? { headEnd: shape.strokeHeadEnd } : {}),
    ...(shape.strokeTailEnd ? { tailEnd: shape.strokeTailEnd } : {}),
  };
}

/**
 * EMU → canvas-unit factor for a drawing's outline (`a:ln@w`, ECMA-376
 * §20.1.2.2.24, an EMU length) and the line-end sizes derived from it
 * (§20.1.8.38 / §20.1.8.57 `a:headEnd` / `a:tailEnd`, multiples of the line
 * width). Shape geometry is laid out in zoomed CSS px (anchor EMU × `cs` /
 * EMU_PER_PX), so the outline takes the same factor and scales with the sheet
 * zoom like the shape it outlines; dash patterns are multiples of the
 * resolved width and follow it. Device pixel ratio stays in the canvas
 * transform and is not folded in here. Hairline policy (shared with PPTX, which
 * passes its render scale the same way): core's stroke resolver floors the
 * painted width at 0.5 canvas units, independent of zoom, so a thin line stays
 * visible when zoomed out. Line-end sizes keep core's absolute 2 pt base,
 * which scales with zoom through this factor. Cell borders and grid lines
 * follow their own zoom-independent policy and do not use this.
 */
function shapeStrokeScale(cs: number): number {
  return cs / EMU_PER_PX;
}

function strokeShapePath(
  ctx: CanvasRenderingContext2D,
  shape: ShapeInfo,
  width: number,
  height: number,
  cs: number,
): void {
  const stroke = shapeStroke(shape);
  if (!stroke) return;
  applyStroke(ctx, stroke, shapeStrokeScale(cs));
  // Match DOCX/PPTX stroke hosts: use the authored box, not the fill-bearing
  // silhouette (which excludes decorative paths that may still be stroked).
  // Shade coordinates use that host box; raster coverage comes from the
  // recorded stroke path, including its actual transformed caps and joins.
  if (stroke.fill) {
    const paint = resolveFill(
      stroke.fill, ctx, 0, 0, width, height, shape.rot, PT_TO_PX * cs,
      axisAlignedPatternTransform(shape, width, height),
      undefined, currentStrokeBounds(ctx),
    );
    if (paint) ctx.strokeStyle = paint;
  }
  ctx.stroke();
}

// ────────────────────────────────────────────────────────────────
// Border drawing
// ────────────────────────────────────────────────────────────────
/**
 * Overlay any CF-rule border edges on top of the cell's base border. CF
 * borders win per-edge where they set a style (e.g. a red left+right for a
 * "today" column marker replaces the underlying edge only, leaving top/bottom
 * from the base style intact).
 */
/**
 * Resolve the outer border of a merged range. Excel keeps each constituent
 * cell's own style; the merged rectangle's outer edges come from the cells
 * on those edges (e.g. the right edge from the rightmost column's `right`),
 * not from the anchor cell alone. Without this the right border of an
 * `E2:F2` merge — stored on F2 — goes missing.
 */
function resolveMergeBorder(
  anchorBorder: Border,
  anchorRow: number,
  anchorCol: number,
  rightCol: number,
  bottomRow: number,
  cellMap: Map<string, Cell>,
  styles: Styles,
): Border {
  if (rightCol === anchorCol && bottomRow === anchorRow) return anchorBorder;
  const edgeBorder = (r: number, c: number): Border | null => {
    if (r === anchorRow && c === anchorCol) return null;
    const cell = cellMap.get(`${r}:${c}`);
    if (!cell) return null;
    return resolveXf(styles, cell.styleIndex ?? 0).border;
  };
  const rightB  = edgeBorder(anchorRow, rightCol);
  const bottomB = edgeBorder(bottomRow, anchorCol);
  const cornerB = edgeBorder(bottomRow, rightCol);
  const pick = (primary: BorderEdge | null | undefined, ...rest: Array<BorderEdge | null | undefined>): BorderEdge | null => {
    if (primary?.style) return primary;
    for (const r of rest) if (r?.style) return r;
    return primary ?? null;
  };
  return {
    left:         anchorBorder.left,
    top:          anchorBorder.top,
    right:        pick(rightB?.right,   cornerB?.right,   anchorBorder.right),
    bottom:       pick(bottomB?.bottom, cornerB?.bottom,  anchorBorder.bottom),
    diagonalUp:   anchorBorder.diagonalUp ?? null,
    diagonalDown: anchorBorder.diagonalDown ?? null,
  };
}

function mergeBorders(base: Border, overlay: Border | undefined): Border {
  if (!overlay) return base;
  const pick = (a: BorderEdge | null | undefined, b: BorderEdge | null | undefined): BorderEdge | null =>
    (b && b.style) ? b : (a ?? null);
  return {
    left:         pick(base.left,         overlay.left),
    right:        pick(base.right,        overlay.right),
    top:          pick(base.top,          overlay.top),
    bottom:       pick(base.bottom,       overlay.bottom),
    diagonalUp:   pick(base.diagonalUp,   overlay.diagonalUp),
    diagonalDown: pick(base.diagonalDown, overlay.diagonalDown),
  };
}

/**
 * Endpoint offsets for the two rails of an OOXML `double` cell border.
 *
 * Excel only extends/trims a rail at a corner that actually has a
 * perpendicular border to join.  A standalone bottom border, for example,
 * keeps both rails at the full cell width; applying the boxed-cell corner
 * treatment there makes the inner (upper) rail visibly too short.
 */
export function doubleBorderRailEndpoints(
  start: number,
  end: number,
  startJoined: boolean,
  endJoined: boolean,
  off = 1,
): { outerStart: number; outerEnd: number; innerStart: number; innerEnd: number } {
  return {
    outerStart: startJoined ? start - off : start,
    outerEnd: endJoined ? end + off : end,
    innerStart: startJoined ? start + off : start,
    innerEnd: endJoined ? end - off : end,
  };
}

function renderBorder(
  ctx: CanvasRenderingContext2D,
  border: Border,
  x: number, y: number, w: number, h: number,
  dpr = 1,
): void {
  type EdgeRef = {
    edge: BorderEdge | null | undefined;
    x1: number; y1: number; x2: number; y2: number;
    /** 'h' = horizontal (top/bottom), 'v' = vertical (left/right),
     *  'd' = diagonal (no doubling support). */
    kind: 'h' | 'v' | 'd';
  };
  const edges: EdgeRef[] = [
    { edge: border.top,         x1: x,     y1: y,     x2: x + w, y2: y,     kind: 'h' },
    { edge: border.bottom,      x1: x,     y1: y + h, x2: x + w, y2: y + h, kind: 'h' },
    { edge: border.left,        x1: x,     y1: y,     x2: x,     y2: y + h, kind: 'v' },
    { edge: border.right,       x1: x + w, y1: y,     x2: x + w, y2: y + h, kind: 'v' },
    { edge: border.diagonalUp,  x1: x,     y1: y + h, x2: x + w, y2: y,     kind: 'd' },
    { edge: border.diagonalDown,x1: x,     y1: y,     x2: x + w, y2: y + h, kind: 'd' },
  ];
  for (const { edge, x1, y1, x2, y2, kind } of edges) {
    if (!edge || !edge.style || edge.style === 'none') continue;
    const color = edge.color ? hexToRgba(edge.color) : '#000000';
    // ECMA-376 §18.18.3 ST_BorderStyle "double": two parallel thin lines
    // with a small gap. Drawn as a 1-px line on either side of the cell
    // edge so the pair reads as a ~3-px-thick double rule, matching Excel.
    // The outer line extends past the cell corners by `off` so adjacent
    // doubled edges close cleanly; the inner line is *shortened* by `off`
    // on each end so the two perpendicular inner lines meet exactly at the
    // inner corner (without the trim they cross past the corner forming a
    // small "+" overhang). Diagonals are handled separately further down.
    if (edge.style === 'double' && kind === 'd') {
      // Two parallel diagonal lines offset perpendicular to the diagonal
      // direction. Excel renders <diagonal style="double"/> the same way it
      // does horizontal/vertical doubles — two thin lines with a small gap.
      ctx.strokeStyle = color;
      ctx.lineWidth = 1;
      ctx.setLineDash([]);
      const dx = x2 - x1;
      const dy = y2 - y1;
      const len = Math.hypot(dx, dy);
      // Perpendicular unit vector. ±off shifts the line ~1 logical px to either side.
      const off = 1;
      const px = (-dy / len) * off;
      const py = (dx / len) * off;
      ctx.beginPath();
      ctx.moveTo(x1 + px, y1 + py); ctx.lineTo(x2 + px, y2 + py);
      ctx.moveTo(x1 - px, y1 - py); ctx.lineTo(x2 - px, y2 - py);
      ctx.stroke();
      continue;
    }
    if (edge.style === 'double' && kind !== 'd') {
      // NB: core's `fillDoubleBorder` (used by docx) is intentionally NOT used
      // here. Excel's double is two symmetric 1px strokes at ±1px with corner
      // extension/trim so a double BOX closes cleanly; the core fill helper's
      // floored-thirds band has a +0.5-device centring bias and no corner
      // handling, which measured ~0.3% further from the Excel references
      // (sample-11) when trialled. These are different conventions, not
      // duplicated math — keep the Excel-faithful stroke model. The rails
      // snap to device pixels like the single lines (crispOffset).
      ctx.strokeStyle = color;
      ctx.lineWidth = 1;
      ctx.setLineDash([]);
      const off = 1;
      ctx.beginPath();
      if (kind === 'h') {
        const isTop = y1 === y;
        // Outer line extends past the corners by `off` so adjacent doubled
        // edges close; the inner line is shortened by `off` on each end so
        // perpendicular inner lines meet exactly at the inner corner. In the
        // two-pass order each side draws its own double fully (no fill erases
        // it), so no inherited-redraw "swap" is needed.
        const outerY = (isTop ? y - off : y + h + off) + crispOffset(y1, 1, dpr);
        const innerY = (isTop ? y + off : y + h - off) + crispOffset(y1, 1, dpr);
        const rails = doubleBorderRailEndpoints(
          x + crispOffset(x, 1, dpr),
          x + w + crispOffset(x + w, 1, dpr),
          !!border.left?.style && border.left.style !== 'none',
          !!border.right?.style && border.right.style !== 'none',
          off,
        );
        ctx.moveTo(rails.outerStart, outerY); ctx.lineTo(rails.outerEnd, outerY);
        ctx.moveTo(rails.innerStart, innerY); ctx.lineTo(rails.innerEnd, innerY);
      } else {
        const isLeft = x1 === x;
        const outerX = (isLeft ? x - off : x + w + off) + crispOffset(x1, 1, dpr);
        const innerX = (isLeft ? x + off : x + w - off) + crispOffset(x1, 1, dpr);
        const rails = doubleBorderRailEndpoints(
          y + crispOffset(y, 1, dpr),
          y + h + crispOffset(y + h, 1, dpr),
          !!border.top?.style && border.top.style !== 'none',
          !!border.bottom?.style && border.bottom.style !== 'none',
          off,
        );
        ctx.moveTo(outerX, rails.outerStart); ctx.lineTo(outerX, rails.outerEnd);
        ctx.moveTo(innerX, rails.innerStart); ctx.lineTo(innerX, rails.innerEnd);
      }
      ctx.stroke();
      continue;
    }
    ctx.beginPath();
    ctx.strokeStyle = color;
    // Logical-px width (thin=1, medium=2, thick=3). ctx.scale(dpr,dpr) scales it
    // to device px, so a thin border is 2 device px at dpr=2 — matching Excel's
    // measured on-screen weight. Do NOT divide by dpr (that halved it to 1 px).
    const lw = borderStyleWidth(edge.style);
    ctx.lineWidth = lw;
    const dash = borderStyleDash(edge.style);
    ctx.setLineDash(dash);
    // Crispness snap (see crispOffset): snap the stroke to the nearest crisp
    // device position derived from its own coordinate — the x of a vertical
    // edge, the y of a horizontal edge. An odd device-width stroke lands on a
    // pixel midpoint; an even device width snaps to an integer boundary (0 when
    // already aligned). Diagonals can't be pixel-aligned, so no offset.
    const dpx = kind === 'v' ? crispOffset(x1, lw, dpr) : 0;
    const dpy = kind === 'h' ? crispOffset(y1, lw, dpr) : 0;
    ctx.moveTo(x1 + dpx, y1 + dpy);
    ctx.lineTo(x2 + dpx, y2 + dpy);
    ctx.stroke();
    ctx.setLineDash([]);
  }
}

function borderStyleWidth(style: string): number {
  // Widths follow Excel's pt convention so medium and thick read as visibly
  // distinct from thin (and from each other) — thin=1pt, medium=2pt, thick=3pt.
  // Earlier values (1.5 / 2) compressed medium and thick to roughly the same
  // 2-row antialiased band, which made e.g. sample-27 row 9 appear to have
  // top (medium) and bottom (thick) of equal weight.
  switch (style) {
    case 'thick': return 3;
    case 'medium': case 'mediumDashed': case 'mediumDashDot': case 'mediumDashDotDot': case 'slantDashDot': return 2;
    case 'hair': return 0.5;
    default: return 1;
  }
}

/**
 * ECMA-376 §18.18.3 ST_BorderStyle dash families → a static-pixel `setLineDash`
 * pattern. Thin wrapper over core's shared `xlsxBorderDashArray` (which owns the
 * §18.18.3 relative table); Excel cell borders use a constant pixel cadence
 * regardless of the (sub-pixel) hairline width, so unlike docx/pptx this does
 * NOT scale with the stroked width. Returns `[]` for solid styles.
 */
function borderStyleDash(style: string): number[] {
  return xlsxBorderDashArray(style);
}

/**
 * Visual precedence per ECMA-376 ST_BorderStyle. Higher = stronger / more
 * visually prominent. Excel's behaviour at a shared edge between two adjacent
 * cells that both define a border is to render the stronger one — this lets
 * the renderer pick a single edge to draw instead of stacking two strokes
 * (which compounds antialiasing and visually thickens the line).
 */
function borderPrecedence(style: string | null | undefined): number {
  switch (style) {
    case 'double': return 13;
    case 'thick': return 12;
    case 'medium': return 11;
    case 'mediumDashed': return 10;
    case 'mediumDashDot': return 9;
    case 'slantDashDot': return 8;
    case 'mediumDashDotDot': return 7;
    case 'thin': return 6;
    case 'dashed': return 5;
    case 'dashDot': return 4;
    case 'dashDotDot': return 3;
    case 'dotted': return 2;
    case 'hair': return 1;
    default: return 0;
  }
}

function pickStrongerEdge(
  a: BorderEdge | null | undefined,
  b: BorderEdge | null | undefined,
): BorderEdge | null {
  const aP = borderPrecedence(a?.style);
  const bP = borderPrecedence(b?.style);
  if (aP === 0 && bP === 0) return null;
  if (aP >= bP) return a ?? null;
  return b ?? null;
}

// ═══════════════════════════════════════════════════════════════════════════
// Chart rendering — delegated to @silurus/ooxml-core's unified renderer.
//
// The parser now emits the canonical `ChartModel` directly (see the Rust
// `From<ChartData> for ChartModel`), so there is no TS adapter here anymore —
// `anchor.chart` is passed straight to `renderChart`.
// ═══════════════════════════════════════════════════════════════════════════

// ── renderCharts ────────────────────────────────────────────────────────────

function renderCharts(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  cs: number,
  startRow: number,
  startCol: number,
  scrollOffsetX: number,
  scrollOffsetY: number,
  scrollAreaX: number,
  scrollAreaY: number,
  scrollAreaW: number,
  scrollAreaH: number,
  rtl: boolean,
  canvasW: number,
  loadedImages?: Map<string, CanvasImageSource | null>,
  anchors: readonly ChartAnchor[] = ws.charts,
  threeD?: ChartThreeDRenderer,
  regionMap?: ChartRegionMapRenderer,
  chartEx?: ChartExRenderer,
  regionalFormat?: string,
): void {
  if (scrollAreaW <= 0 || scrollAreaH <= 0) return;

  const scrollOriginSheetX = sheetXForCol(colAxis, startCol);
  const scrollOriginSheetY = sheetYForRow(rowAxis, startRow);
  const clipX = sheetAnchoredRectX(scrollAreaX, scrollAreaW, canvasW, rtl);

  for (const anchor of anchors) {
    const fromCol1 = anchor.fromCol + 1;
    const fromRow1 = anchor.fromRow + 1;
    const toCol1   = anchor.toCol   + 1;
    const toRow1   = anchor.toRow   + 1;

    const shX1 = sheetXForCol(colAxis, fromCol1) + (anchor.fromColOff * cs) / EMU_PER_PX;
    const shY1 = sheetYForRow(rowAxis, fromRow1) + (anchor.fromRowOff * cs) / EMU_PER_PX;
    const shX2 = sheetXForCol(colAxis, toCol1) + (anchor.toColOff * cs) / EMU_PER_PX;
    const shY2 = sheetYForRow(rowAxis, toRow1) + (anchor.toRowOff * cs) / EMU_PER_PX;

    const cw = shX2 - shX1;
    const ch = shY2 - shY1;
    if (cw <= 0 || ch <= 0) continue;

    const logicalCx = scrollAreaX + (shX1 - scrollOriginSheetX) - scrollOffsetX;
    const cx = sheetAnchoredRectX(logicalCx, cw, canvasW, rtl);
    const cy = scrollAreaY + (shY1 - scrollOriginSheetY) - scrollOffsetY;

    // A chart that begins or ends at the freeze line has no part in the pane
    // beyond it; painting it there would double its cost for nothing.
    if (cx + cw <= clipX || cx >= clipX + scrollAreaW) continue;
    if (cy + ch <= scrollAreaY || cy >= scrollAreaY + scrollAreaH) continue;

    ctx.save();
    ctx.beginPath();
    ctx.rect(clipX, scrollAreaY, scrollAreaW, scrollAreaH);
    ctx.clip();

    // Render the chart in its natural 96-DPI coordinate space, then let Canvas
    // scale the complete paint by the worksheet zoom. Passing a smaller rect
    // and only shrinking `ptToPx` leaves renderer-owned gaps/padding at fixed
    // screen pixels; that can repack or entirely suppress a manual legend at a
    // zoom step even though Excel scales the chart as one proportional object.
    ctx.save();
    if (cs !== 1) ctx.scale(cs, cs);
    // `anchor.chart` is already the canonical ChartModel emitted by the Rust
    // parser (`ooxml_common::chart::ChartModel`) — the former `adaptChartData`
    // default/mapping logic now lives in the parser's `From<ChartData>`.
    // Chart text paints the unscoped substitutions this realm's font sources
    // loaded (ChartModel.fontSubstitutions), as cell text does.
    renderChart(
      ctx,
      withChartFontSubstitutions(anchor.chart, chartFontSubstitutions(fontSourcesByContext.get(ctx))),
      cs === 1
        ? { x: cx, y: cy, w: cw, h: ch }
        : { x: cx / cs, y: cy / cs, w: cw / cs, h: ch / cs },
      PT_TO_PX,
      0,
      threeD,
      regionMap,
      loadedImages ? chartImageFillStoreLookup(loadedImages) : undefined,
      chartEx,
      regionalFormat,
      // Excel PDF controls at 75/100/200% view zoom and two scroll positions
      // retain the same page-grid tile matrix. Moving the chart 5 pt moves its
      // fill rectangle but leaves that matrix fixed. Keep the chart pattern on
      // the viewport grid (the existing main policy), while the CTM above
      // scales each cell with worksheet zoom on screen.
    );
    ctx.restore();
    ctx.restore();
  }
}

// ── renderSlicers ───────────────────────────────────────────────────────────
//
// Office 2010+ pivot / table slicer. We don't own a slicer engine, so this
// renders a static button bank: header with the slicer caption, then one
// button per saved item using the selection flags from the slicerCache. The
// visual language (pale blue outline, white "selected" buttons on a darker
// background, gray "deselected" buttons) intentionally mirrors Excel's
// default slicer style. Custom styles resolve from the workbook's standard
// table-style dxfs (frame/header) plus x14 slicer-style dxfs (item states).

// Text of a slicer style element without a font (§18.8.40 dxf; a built-in or
// absent style) paints in the workbook's default font, `<fonts>[0]`, as a
// cell font naming no face does: SpreadsheetML names no other slicer face,
// and the application's own slicer faces are not document data. The library's
// default size and weight for that text are drawing policy.
const SLICER_HEADER_FONT = { weight: 600, sizePx: 12 } as const;
const SLICER_ITEM_FONT   = { weight: 400, sizePx: 11 } as const;
const SLICER_BG           = '#FFFFFF';
const SLICER_BORDER       = '#BFBFBF';
const SLICER_HEADER_BG    = '#F2F2F2';
const SLICER_HEADER_FG    = '#404040';
const SLICER_ITEM_SEL_BG  = '#FFFFFF';
const SLICER_ITEM_SEL_FG  = '#000000';
const SLICER_ITEM_SEL_BD  = '#A5A5A5';
const SLICER_ITEM_OFF_BG  = '#E7E6E6';
const SLICER_ITEM_OFF_FG  = '#A6A6A6';
const SLICER_ITEM_OFF_BD  = '#C6C6C6';

function renderSlicers(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  cs: number,
  startRow: number,
  startCol: number,
  scrollOffsetX: number,
  scrollOffsetY: number,
  scrollAreaX: number,
  scrollAreaY: number,
  scrollAreaW: number,
  scrollAreaH: number,
  rtl: boolean,
  canvasW: number,
  cjkFallback?: CjkLang,
): void {
  if (scrollAreaW <= 0 || scrollAreaH <= 0) return;
  const slicers = ws.slicers;
  if (!slicers) return;

  const scrollOriginSheetX = sheetXForCol(colAxis, startCol);
  const scrollOriginSheetY = sheetYForRow(rowAxis, startRow);
  const clipX = sheetAnchoredRectX(scrollAreaX, scrollAreaW, canvasW, rtl);

  for (const anchor of slicers) {
    const fromCol1 = anchor.fromCol + 1;
    const fromRow1 = anchor.fromRow + 1;
    const toCol1   = anchor.toCol   + 1;
    const toRow1   = anchor.toRow   + 1;

    const shX1 = sheetXForCol(colAxis, fromCol1) + (anchor.fromColOff * cs) / EMU_PER_PX;
    const shY1 = sheetYForRow(rowAxis, fromRow1) + (anchor.fromRowOff * cs) / EMU_PER_PX;
    const shX2 = sheetXForCol(colAxis, toCol1) + (anchor.toColOff * cs) / EMU_PER_PX;
    const shY2 = sheetYForRow(rowAxis, toRow1) + (anchor.toRowOff * cs) / EMU_PER_PX;

    const w = shX2 - shX1;
    const h = shY2 - shY1;
    if (w <= 0 || h <= 0) continue;

    const logicalX = scrollAreaX + (shX1 - scrollOriginSheetX) - scrollOffsetX;
    const x = sheetAnchoredRectX(logicalX, w, canvasW, rtl);
    const y = scrollAreaY + (shY1 - scrollOriginSheetY) - scrollOffsetY;

    if (x + w <= clipX || x >= clipX + scrollAreaW) continue;
    if (y + h <= scrollAreaY || y >= scrollAreaY + scrollAreaH) continue;

    ctx.save();
    ctx.beginPath();
    ctx.rect(clipX, scrollAreaY, scrollAreaW, scrollAreaH);
    ctx.clip();

    drawSlicerFrame(ctx, anchor.caption, anchor.items, x, y, w, h, cs, anchor.style, cjkFallback);

    ctx.restore();
  }
}

export function drawSlicerFrame(
  ctx: CanvasRenderingContext2D,
  caption: string,
  items: SlicerItem[],
  x: number,
  y: number,
  w: number,
  h: number,
  cs: number,
  style?: SlicerStyle,
  cjkFallback?: CjkLang,
): void {
  const custom = style != null;
  // Outer frame. For a custom style, an absent border/fill contributes no
  // formatting (§18.5.1.2); do not invent the fallback gray hairline.
  ctx.fillStyle = style?.whole?.fillColor ?? SLICER_BG;
  ctx.fillRect(x, y, w, h);
  const outerBorder = custom ? style.whole?.borderColor : SLICER_BORDER;
  if (outerBorder) {
    ctx.strokeStyle = outerBorder;
    ctx.lineWidth = 1;
    ctx.strokeRect(x + 0.5, y + 0.5, w - 1, h - 1);
  }

  // Header band with caption.
  const headerH = Math.max(20 * cs, 14);
  const headerFill = custom ? style.header?.fillColor : SLICER_HEADER_BG;
  if (headerFill) {
    ctx.fillStyle = headerFill;
    ctx.fillRect(x + 1, y + 1, w - 2, headerH);
  }
  ctx.fillStyle = style?.header?.fontColor ?? SLICER_HEADER_FG;
  ctx.font = slicerFont(ctx, style?.header, SLICER_HEADER_FONT, cs, caption, cjkFallback);
  const captionPaint = slicerSymbolPaint(ctx, style?.header, SLICER_HEADER_FONT, cs, caption);
  ctx.textBaseline = 'middle';
  ctx.textAlign = 'left';
  const headerPad = 6 * cs;
  drawClippedText(ctx, caption, x + headerPad, y + headerH / 2 + 1, w - 2 * headerPad, captionPaint);

  // Item buttons. Items expand to fill the available height (up to a
  // minimum button size) and are clipped by the slicer rect. We don't
  // implement scroll arrows because this renderer is non-interactive.
  if (items.length === 0) return;
  const gap = Math.max(1, Math.round(2 * cs));
  const innerPad = 4 * cs;
  const listX = x + innerPad;
  const listY = y + headerH + innerPad;
  const listW = w - 2 * innerPad;
  const listH = h - headerH - 2 * innerPad;
  if (listW <= 0 || listH <= 0) return;

  // Prefer Excel's rough row height (~20 sheet-px) but compress if the
  // slicer is shallow so at least the first items fit.
  const preferredItemH = Math.max(18 * cs, 16);
  const maxVisibleByH = Math.max(1, Math.floor((listH + gap) / (preferredItemH + gap)));
  const visible = Math.min(items.length, maxVisibleByH);
  const itemH = Math.min(preferredItemH, (listH - gap * (visible - 1)) / visible);
  if (itemH <= 0) return;

  const itemPad = 8 * cs;
  for (let i = 0; i < visible; i++) {
    const item = items[i];
    const iy = listY + i * (itemH + gap);
    const selected = item.selected;
    const itemStyle = selected
      ? style?.selectedItemWithData
      : style?.unselectedItemWithData;
    const fill = itemStyle?.fillColor ??
      (selected ? SLICER_ITEM_SEL_BG : SLICER_ITEM_OFF_BG);
    const border = custom
      ? itemStyle?.borderColor
      : (selected ? SLICER_ITEM_SEL_BD : SLICER_ITEM_OFF_BD);
    ctx.fillStyle = fill;
    if (custom) {
      roundedRectPath(ctx, listX, iy, listW, itemH, Math.min(4 * cs, itemH / 4));
      ctx.fill();
      if (border) {
        ctx.strokeStyle = border;
        ctx.lineWidth = 1;
        ctx.stroke();
      }
    } else {
      ctx.fillRect(listX, iy, listW, itemH);
      if (border) {
        ctx.strokeStyle = border;
        ctx.lineWidth = 1;
        ctx.strokeRect(listX + 0.5, iy + 0.5, listW - 1, itemH - 1);
      }
    }
    ctx.font = slicerFont(ctx, itemStyle, SLICER_ITEM_FONT, cs, item.name, cjkFallback);
    const itemPaint = slicerSymbolPaint(ctx, itemStyle, SLICER_ITEM_FONT, cs, item.name);
    ctx.fillStyle = itemStyle?.fontColor ??
      (selected ? SLICER_ITEM_SEL_FG : SLICER_ITEM_OFF_FG);
    drawClippedText(ctx, item.name, listX + itemPad, iy + itemH / 2 + 1, listW - 2 * itemPad, itemPaint);
  }
}

function roundedRectPath(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  radius: number,
): void {
  const r = Math.max(0, Math.min(radius, w / 2, h / 2));
  ctx.beginPath();
  ctx.moveTo(x + r, y);
  ctx.lineTo(x + w - r, y);
  ctx.quadraticCurveTo(x + w, y, x + w, y + r);
  ctx.lineTo(x + w, y + h - r);
  ctx.quadraticCurveTo(x + w, y + h, x + w - r, y + h);
  ctx.lineTo(x + r, y + h);
  ctx.quadraticCurveTo(x, y + h, x, y + h - r);
  ctx.lineTo(x, y + r);
  ctx.quadraticCurveTo(x, y, x + r, y);
  ctx.closePath();
}

/** A slicer label in an authored symbol-encoded face (§18.8.22 font names in
 *  the slicer style's dxfs) as it paints (symbol-paint.ts): its stretches,
 *  each with the Canvas font it paints in (the context's current font, from
 *  slicerFont, or the Unicode fallback face). */
interface SlicerPaint {
  readonly paint: SymbolPaint['paint'];
  readonly segments: readonly { readonly authored: string; readonly font: string }[];
}

function slicerSymbolPaint(
  ctx: CanvasRenderingContext2D, style: SlicerElementStyle | undefined,
  fallback: typeof SLICER_HEADER_FONT | typeof SLICER_ITEM_FONT, cs: number, text: string,
): SlicerPaint {
  const kept = ctx.font;
  // The face the label paints with (slicerFont): the authored one, or with
  // none the workbook default font.
  const family = slicerFaceFamily(ctx, style);
  if (!family || !isSymbolFontFamily(family)) {
    return { paint: (value) => value, segments: [{ authored: text, font: kept }] };
  }
  const painted = symbolPaint(symbolOracle(ctx), text, family, kept,
    () => slicerFont(ctx, { ...style, fontSize: 24 }, fallback, 1, '', undefined, true));
  const unicode = slicerFont(ctx, style, fallback, cs, text, undefined, true);
  return {
    paint: painted.paint,
    segments: painted.segments.map((segment) => ({ authored: segment.authored, font: segment.unicode ? unicode : kept })),
  };
}

/** The family slicer text in `style` paints with: its own face, or with none
 *  the workbook default font's (as {@link cellFontFamilies} selects it). */
function slicerFaceFamily(ctx: CanvasRenderingContext2D, style: SlicerElementStyle | undefined): string | null {
  return cachedThemeCellFont(slicerCellFont(style, SLICER_ITEM_FONT), themeCellFontByContext.get(ctx)).family ?? null;
}

/** The cell font slicer text in `style` paints as (slicerFont). */
function slicerCellFont(
  style: SlicerElementStyle | undefined,
  fallback: { readonly weight: number; readonly sizePx: number },
): CellFont {
  const weightValue = style ? (style.fontBold ? 700 : 400) : fallback.weight;
  return {
    name: style?.fontFamily ?? null, bold: weightValue >= 700, italic: false,
    underline: false, strike: false, size: style?.fontSize ?? fallback.sizePx, color: null,
  };
}

function slicerFont(
  ctx: CanvasRenderingContext2D,
  style: SlicerElementStyle | undefined,
  fallback: { readonly weight: number; readonly sizePx: number },
  cs: number,
  text: string,
  cjkFallback?: CjkLang,
  symbolUnicode = false,
): string {
  const size = Math.round((style ? style.fontSize ?? 11 : fallback.sizePx) * cs);
  const weightValue = style ? (style.fontBold ? 700 : 400) : fallback.weight;
  const weight = !style ? (weightValue === 400 ? '' : `${weightValue} `) : style.fontBold ? 'bold ' : '';
  if (symbolUnicode) return `${weight}${size}px ${contextScoped(ctx, SYMBOL_UNICODE_FAMILIES)}`;
  // An authored slicer face, or with none the workbook default font, takes
  // the stack a cell font takes (its loaded substitute, script fallbacks and
  // class from its own records), so no named face is chosen in its place.
  return `${weight}${size}px ${cellFontFamilies(ctx, slicerCellFont(style, fallback), cjkFallback, text)}`;
}

function drawClippedText(
  ctx: CanvasRenderingContext2D,
  text: string,
  x: number,
  y: number,
  maxWidth: number,
  painted: SlicerPaint = { paint: (value) => value, segments: [{ authored: text, font: ctx.font }] },
): void {
  if (maxWidth <= 0) return;
  // Clipped on the authored code points; measured and painted stretch by
  // stretch in their painted form and font, the ellipsis in the font of the
  // stretch it follows. Full stretches are painted and measured once, and a
  // candidate prefix measures only its last, partial stretch.
  const stretches = painted.segments.map((segment) => ({ chars: [...segment.authored], font: segment.font }));
  const measure = (value: string, font: string) => {
    ctx.font = font;
    return ctx.measureText(value).width;
  };
  const fullText = stretches.map((stretch) => painted.paint(stretch.chars.join('')));
  /** Widths of the full stretches before each stretch, filled on demand. */
  const before: number[] = [0];
  const widthBefore = (index: number) => {
    for (let i = before.length; i <= index; i++) before[i] = before[i - 1]! + measure(fullText[i - 1]!, stretches[i - 1]!.font);
    return before[index]!;
  };
  /** The stretch holding authored code point `count - 1`, and how many of
   *  its code points the first `count` take. */
  const starts: number[] = [];
  stretches.reduce((sum, stretch) => { starts.push(sum); return sum + stretch.chars.length; }, 0);
  const locate = (count: number): { index: number; take: number } => {
    // The last stretch starting before code point `count` (binary search).
    let low = 0;
    let high = stretches.length - 1;
    while (low < high) {
      const mid = (low + high + 1) >> 1;
      if (starts[mid]! < count) low = mid;
      else high = mid - 1;
    }
    return { index: low, take: count - starts[low]! };
  };
  const tailOf = (index: number, take: number, ellipsis: string) => (take === stretches[index]!.chars.length
    ? fullText[index]! : painted.paint(stretches[index]!.chars.slice(0, take).join(''))) + ellipsis;
  /** Width of the first `count` code points plus `ellipsis`: one partial
   *  stretch measured, the full ones before it from the cache. */
  const widthOf = (count: number, ellipsis: string) => {
    const { index, take } = locate(count);
    return widthBefore(index) + measure(tailOf(index, take, ellipsis), stretches[index]!.font);
  };
  const partsOf = (count: number, ellipsis: string) => {
    const { index, take } = locate(count);
    return [...stretches.slice(0, index).map((full, i) => ({ text: fullText[i]!, font: full.font })),
      { text: tailOf(index, take, ellipsis), font: stretches[index]!.font }];
  };
  const chars = stretches.reduce((sum, stretch) => sum + stretch.chars.length, 0);
  if (stretches.length === 0 || chars === 0) return;
  let parts = partsOf(chars, '');
  if (widthOf(chars, '') > maxWidth) {
    let count = chars;
    while (count > 0 && widthOf(count, '…') > maxWidth) count--;
    parts = count > 0 ? partsOf(count, '…') : [];
  }
  let pen = x;
  for (const part of parts) {
    ctx.font = part.font;
    ctx.fillText(part.text, pen, y);
    pen += ctx.measureText(part.text).width;
  }
}
