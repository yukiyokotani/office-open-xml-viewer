import {
  wrapSpreadsheetCellParagraph, layoutSpreadsheetCellRichLines,
  type SpreadsheetCellRichSeg, type SpreadsheetCellRichLine,
} from './spreadsheet-cell.js';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import { inheritCellFontLanguage, usesJapaneseCellFonts } from './internal/cell-font-language.js';
import { drawShapeStackedText } from './shape-stacked-text.js';
import { cellXfAt, effectiveCellStyleIndex } from './internal/cell-style.js';
import type { CjkLang } from '@silurus/ooxml-core';
import { quoteCssFontFamily, scopeServedFontFamilies } from '@silurus/ooxml-core/internal/css-font-family';
import { arabicFallbackGroup, containsArabicFallbackText } from '@silurus/ooxml-core/internal/font-stack';
import {
  breakDrawingMlText, drawingMlTextRect, drawingMlLineHeight,
  drawingMlSpacedLineBox, drawingMlParagraphSpacing, drawingMlBlockTop, drawingMlLineX, paintDrawingMlLine,
  type DrawingMlInputRun,
} from '@silurus/ooxml-core/internal/drawingml-text';
import { containsCjkScript, fallbackFamilyList, fallbackScriptsOf, nonCjkFallbackGroups, type ScriptFallbackGroup } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import { activeFontSet, graphemeClusterOffsets, isHTMLCanvas, substituteEntryCoversText, type FontSubstituteScript } from '@silurus/ooxml-core';
import { fontFamilyKey } from '@silurus/ooxml-core/internal/font-sources';
import { chartFontSubstitutions, withChartFontSubstitutions } from '@silurus/ooxml-core/internal/chart-font-sources';
import { buildStructuredStyleMap, type StructuredCellFormat } from './pivot-style.js';
import { buildMergeCoverageIndex } from './merge-coverage-index.js';
import type {
  Worksheet, Styles, Cell, CellValue, CellFont, CellFill, Border, BorderEdge, CellXf,
  ViewportRange, RenderViewportOptions, XlsxTextRunInfo,
  Dxf,
  Run, GradientFillSpec, ShapeInfo, ShapeHatchFill, ShapeImageFill, ShapeAnchor, ImageAnchor, ChartAnchor,
  SlicerItem, SlicerStyle, SlicerElementStyle,
  PhoneticRun, PhoneticProperties, PhoneticAlignment, Duotone, PathInfo,
  XlsxLoadedFontSources,
} from './types.js';
import type {
  Stroke,
  ChartThreeDRenderer,
  ChartRegionMapRenderer,
  ChartExRenderer,
} from '@silurus/ooxml-core';
import { blipEffectsMayExtendCoverage, blipPixelEffectsKey, imageEffectFrame, stretchedSourceFrame, type BlipEffect, type BlipPixelEffects } from '@silurus/ooxml-core';
import { usesPathShade, trackPaintPath, currentStrokeBounds, chartImageFillStoreLookup, paintOptionalImagePlaceholder, pathFillModeOverlay, withDrawingMLShapeTransform, buildPresetGeometryFillPath } from '@silurus/ooxml-core';
import { placePhoneticRuns } from './phonetic.js';
import { resolveRegionalFormat, crispOffset, renderChart, renderSparkline, renderPresetShape, createAuxCanvas, PT_TO_PX, EMU_PER_PX, mathToMathML, rasterizeMathSvg, cachedTintedMathRaster, cjkLangFromCharset, genericClassFromSpreadsheetFamily, cjkFallbackChain, NON_CJK_SANS_FALLBACKS, isCjkBreakChar, xlsxBorderDashArray, drawImageCropped, hexToRgba, verticalTrLongMark, verticalVertGlyphReachable, drawEaVertRun, eaVertRunAdvance, applyStroke, resolveFill, getConnectorAnchors, getCustGeomEndpoints, lineEndPaintExtent, lineEndRetract, traceTrimmedPath, planPresetLeader, tracePlannedPresetLeader, drawPresetLineEndArrows, EMU_PER_PT, type LineEndAnchors, type PathCmd as CorePathCmd, type SparklineModel, type MathNode, type MathRenderer, type RasterizedMathSvg } from '@silurus/ooxml-core';
import {
  canvasPaintingFaceBox, canvasShapeFontBoxProbe, excelShapeSpacing, shapePaintingFaces, shapeRunLineRatios,
  type ShapeRunLineRatios,
} from './shape-office-line.js';
import { fitGeneralNumber, formatCellValueWithColor, refitClippedNumber, indexStyleNumFmts, type FormattedCell, type StyleNumFmtIndex } from './number-format.js';
import { symbolPaint, type SymbolPaint } from './symbol-paint.js';
import { createSymbolFaceOracle, hasStrongRtl, isSymbolFontFamily, type SymbolFaceOracle, type SymbolFaceOracleCache } from '@silurus/ooxml-core';
import { beginCfPass, type CfContext, type CfResult, compileCf, evaluateCf } from './conditional-format.js';
import { computeLineVisualOrder, cellBaseRtl, resolveCellBidi } from './bidi-line.js';
import { formatA1, parseA1 } from './a1.js';
import { drawStackedVerticalChar } from './vertical-text.js';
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
import { isOptionalImageUnavailable } from './internal/optional-image-fallback.js';
import { getWorksheetPolicy, inheritWorksheetPolicy } from './worksheet-policy-context.js';
import { rotatedImageBounds } from './internal/image-anchor-transform.js';
import {
  MDW_FALLBACK,
  colWidthToPx,
  pxToColWidth,
  rowHeightToPx,
  pxToRowHeight,
} from './internal/grid-metrics.js';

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
  const full = stretchedSourceFrame(frame.cx / 12700, frame.cy / 12700, frame.srcRect, null);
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

// A cell font naming no face paints the generic sans chain; no named face is
// chosen in its place. The generic class of a named face comes from its
// `<font><family>` record (§18.8.18), its CJK language from `<charset>`.
// A family that an application font source (`LoadOptions.fonts`) actually
// loaded for the authored face (Calibri → Carlito, …) follows it; that
// optional route is threaded per worksheet/canvas below. No named face
// inherits a substitute merely because its authored font is unavailable.
// Arabic fallbacks enter a run's stack only when its text contains Arabic;
// Noto Naskh Arabic also carries Latin glyphs, so putting it in every sans
// stack would change the fallback class of ordinary Latin text.
// The trailing non-CJK Noto faces (Hebrew / Thai / Devanagari, plus "Noto Sans"
// for Cyrillic) extend the same per-glyph fallback idea to the other
// non-Latin, non-CJK scripts: any such codepoint resolves to a real web font
// (loaded opt-in from a font source) instead of an OS face or tofu. CJK is NOT
// appended here — shared Han glyphs differ in shape per language, so the
// correct Noto CJK is chosen per cell from the cell's font name; see
// fontStackFor() / cssTailFor().
// Viewer labels and standalone Unicode symbols keep their own sans stack.
// They do not use the workbook's column metrics.
const NON_CJK_SANS_TAIL = `"${NON_CJK_SANS_FALLBACKS[0]}", sans-serif, ${
  NON_CJK_SANS_FALLBACKS.slice(1).map((n) => `"${n}"`).join(', ')}`;
const DEFAULT_FONT_FAMILY = NON_CJK_SANS_TAIL;
/** Shape-text families proven present in a canvas's realm
 * (RenderViewportOptions.installedFontFamilies). */
const installedFamiliesByContext = new WeakMap<object, ReadonlySet<string>>();
type NormalFontBinding = {
  family: string | null;
  hasDeclaredFace: boolean;
  canvasMdw?: number;
};
const normalFontBindingByWorksheet = new WeakMap<Worksheet, NormalFontBinding>();
export type { XlsxLoadedFontSources };
type LoadedSubstitutions = XlsxLoadedFontSources['substitutions'];
const NO_ALIASES: ReadonlyMap<string, string> = new Map();
const fontSourcesByContext = new WeakMap<object, XlsxLoadedFontSources>();
const fontSourcesByWorksheet = new WeakMap<Worksheet, XlsxLoadedFontSources>();
const fontSourceFingerprints = new WeakMap<XlsxLoadedFontSources, string>();
const fontSourceKeyByWorksheet = new WeakMap<Worksheet, string>();

/** Content identity of a loaded snapshot: every ensure publishes a new
 *  snapshot object, so geometry invalidates only when the substitutions or
 *  aliases that stacks read actually changed. */
function fontSourceFingerprint(sources: XlsxLoadedFontSources | undefined): string {
  if (!sources) return '';
  let key = fontSourceFingerprints.get(sources);
  if (key === undefined) {
    key = JSON.stringify([
      [...sources.substitutions].map(([family, sub]) => [family, sub.family, sub.script ?? '']).sort(),
      [...sources.regularAliases].sort(),
      [...sources.families].sort(),
    ]);
    fontSourceFingerprints.set(sources, key);
  }
  return key;
}

function bindFontSources(worksheet: Worksheet, sources: XlsxLoadedFontSources | undefined): boolean {
  const key = fontSourceFingerprint(sources);
  const changed = (fontSourceKeyByWorksheet.get(worksheet) ?? '') !== key;
  fontSourceKeyByWorksheet.set(worksheet, key);
  if (sources) fontSourcesByWorksheet.set(worksheet, sources);
  else fontSourcesByWorksheet.delete(worksheet);
  return changed;
}

function regularAliasOf(sources: XlsxLoadedFontSources | undefined, name: string | null | undefined): string | undefined {
  return name ? (sources?.regularAliases ?? NO_ALIASES).get(name.trim().toLocaleLowerCase('en-US')) : undefined;
}
type ResolvedThemeCellFont = {
  family: string | null; weight: number;
  /** The records of `family` when it is not the cell font's own name. */
  fontData?: XlsxFontData;
};
/** The workbook's default font, `<fonts>[0]` (§18.8.23): a cell font naming
 *  no face paints with it, so its own records travel with its name. */
type WorkbookDefaultFace = { readonly name: string; readonly data: XlsxFontData };
type ThemeCellFontState = Pick<Worksheet, 'themeJapaneseMajorFont' | 'themeJapaneseMinorFont'> & {
  japanese: boolean;
  defaultFace?: WorkbookDefaultFace;
  cache: Map<string, ResolvedThemeCellFont>;
};
// A live caller-owned canvas must not retain a worksheet's cell/resource graph
// after workbook destruction or cache eviction. Bind only two theme names, the
// session language snapshot, and at most eight resolved style combinations.
const themeCellFontByContext = new WeakMap<object, ThemeCellFontState>();
const themeCellFontByWorksheet = new WeakMap<Worksheet, ThemeCellFontState>();

function bindThemeCellFontState(ctx: CanvasRenderingContext2D, worksheet: Worksheet): void {
  const japanese = usesJapaneseCellFonts(worksheet);
  let state = themeCellFontByWorksheet.get(worksheet);
  const defaultName = worksheet.defaultFontFamily?.trim() || undefined;
  if (!state || state.japanese !== japanese
      || state.themeJapaneseMajorFont !== worksheet.themeJapaneseMajorFont
      || state.themeJapaneseMinorFont !== worksheet.themeJapaneseMinorFont
      || state.defaultFace?.name !== defaultName
      || state.defaultFace?.data.family !== worksheet.defaultFontFamilyClass
      || state.defaultFace?.data.charset !== worksheet.defaultFontCharset) {
    state = { themeJapaneseMajorFont: worksheet.themeJapaneseMajorFont,
      themeJapaneseMinorFont: worksheet.themeJapaneseMinorFont, japanese, cache: new Map(),
      ...(defaultName ? { defaultFace: { name: defaultName, data: defaultFontData(worksheet) } } : {}) };
    inheritCellFontLanguage(worksheet, state);
    themeCellFontByWorksheet.set(worksheet, state);
  }
  themeCellFontByContext.set(ctx, state);
}

function bindNormalFontState(
  worksheet: Worksheet,
  fontSet: FontFaceSet | null, sources: XlsxLoadedFontSources | undefined,
  measureCtx?: CanvasRenderingContext2D,
): void {
  const family = worksheet.defaultFontFamily
    ? `${worksheet.defaultFontFamily.trim().toLocaleLowerCase('en-US')}:${
      worksheet.defaultFontBold ? 700 : 400}:${worksheet.defaultFontItalic ? 'italic' : 'normal'}`
    : null;
  const hasDeclaredFace = worksheet.defaultFontFamily
    ? hasDeclaredFamilyFace(worksheet.defaultFontFamily, fontSet) : false;
  // A default font naming no face (a stylesheet that names none) still
  // paints cells with its stack: MDW measures that stack too.
  const canvasMdw = measureCtx && worksheet.defaultFontSize
    ? computeMdw(worksheet.defaultFontFamily ?? '', worksheet.defaultFontSize,
      sources?.substitutions, worksheet.defaultFontBold ? 700 : 400,
      worksheet.defaultFontItalic ? 'italic' : 'normal', measureCtx,
      regularAliasOf(sources, worksheet.defaultFontFamily), sources?.families,
      defaultFontData(worksheet))
    : undefined;
  const next = { family, hasDeclaredFace, canvasMdw };
  const old = normalFontBindingByWorksheet.get(worksheet);
  // A popup can use another FontFaceSet for the same worksheet, and loaded
  // faces can change. Either change can alter MDW while the worksheet's
  // cached grid geometry still has the previous column widths.
  if (!old || old.family !== next.family || old.hasDeclaredFace !== next.hasDeclaredFace
      || old.canvasMdw !== next.canvasMdw) GridGeometry.invalidate(worksheet);
  normalFontBindingByWorksheet.set(worksheet, next);
}

/** Bind a canvas's font state for a worksheet: its realm's font sources,
 * symbol oracle and shape-face presence are scoped to the canvas, not the
 * process: popups and workers have distinct FontFaceSets. */
export function bindXlsxCanvasFonts(
  ctx: CanvasRenderingContext2D,
  worksheet: Worksheet,
  installedFamilies?: ReadonlySet<string>,
  fontSources?: XlsxLoadedFontSources,
  symbolFaces?: SymbolFaceOracleCache,
): void {
  bindThemeCellFontState(ctx, worksheet);
  // Symbol-font codes are judged in this context's realm: by the workbook's
  // oracle, kept while the realm's faces are unchanged, or by one of this
  // bind alone (core symbol-face.ts, symbol-face-cache.ts).
  symbolFacesByContext.set(ctx, symbolFaces ? symbolFaces.oracleFor(ctx) : createSymbolFaceOracle(ctx));
  if (bindFontSources(worksheet, fontSources)) GridGeometry.invalidate(worksheet);
  if (fontSources) fontSourcesByContext.set(ctx, fontSources);
  else fontSourcesByContext.delete(ctx);
  const fontSet = (isHTMLCanvas(ctx.canvas) ? ctx.canvas.ownerDocument?.fonts : undefined)
    ?? activeFontSet();
  bindNormalFontState(worksheet, fontSet, fontSources, ctx);
  if (installedFamilies) installedFamiliesByContext.set(ctx, installedFamilies);
  else installedFamiliesByContext.delete(ctx);
}

const symbolFacesByContext = new WeakMap<object, SymbolFaceOracle>();

/** The symbol oracle bound to `ctx` (bindXlsxCanvasFonts), or one of
 *  this context alone when it was never bound. */
function symbolOracle(ctx: CanvasRenderingContext2D): SymbolFaceOracle {
  let oracle = symbolFacesByContext.get(ctx);
  if (!oracle) {
    oracle = createSymbolFaceOracle(ctx);
    symbolFacesByContext.set(ctx, oracle);
  }
  return oracle;
}

function contextRegularAlias(ctx: CanvasRenderingContext2D, name: string | null | undefined): string | undefined {
  return regularAliasOf(fontSourcesByContext.get(ctx), name);
}

function contextSubstitutions(ctx: CanvasRenderingContext2D): LoadedSubstitutions | undefined {
  return fontSourcesByContext.get(ctx)?.substitutions;
}

/** A font-family list bound to `ctx` with this realm's served families
 *  scoped: font sources register their faces under the workbook session's
 *  private families (core source-session.ts), never under the real names,
 *  so another open document's faces are never selected for this one. */
function contextScoped(ctx: CanvasRenderingContext2D, families: string): string {
  return scopeServedFontFamilies(families, fontSourcesByContext.get(ctx)?.families);
}

/** Bind a worksheet's font sources without a canvas (main-realm geometry). */
export function bindXlsxWorksheetFonts(
  worksheet: Worksheet, fontSources?: XlsxLoadedFontSources,
): void {
  if (bindFontSources(worksheet, fontSources)) GridGeometry.invalidate(worksheet);
  bindNormalFontState(worksheet, activeFontSet(), fontSources);
}

/** Keep a viewer-owned column metric after local font binding. The main realm
 * owns hit testing; a worker may have a different FontFaceSet and must not
 * silently replace the scalar while rendering the same worksheet. */
export function pinXlsxGridGeometry(worksheet: Worksheet, mdw?: number): void {
  if (mdw === undefined) return;
  if (!Number.isFinite(mdw) || mdw <= 0) {
    throw new Error('XLSX maximum digit width must be a finite positive number');
  }
  GridGeometry.forWorksheet(worksheet, mdw);
}

/** The font data a SpreadsheetML `<font>` records for its face: `<family>`
 * (§18.8.18, ST_FontFamily §18.18.94) and `<charset>`. The stack is chosen
 * from these, never from the face name; a font without them takes the sans
 * class and the workbook's CJK fallback. */
export interface XlsxFontData {
  readonly family?: number;
  readonly charset?: number;
}

/**
 * The script coverage of a text that chooses its font stack: which fallback
 * scripts it holds and whether a script-scoped substitute may paint it. It
 * does not depend on the face, so one text resolved under several faces (the
 * base context of a cluster continued by runs in other faces) is scanned once.
 * Each answer is computed on first use.
 */
export class XlsxTextCoverage {
  #cjk?: boolean;
  #arabic?: boolean;
  #greekCyrillic?: boolean;
  #scripts?: ReturnType<typeof fallbackScriptsOf>;
  readonly #substitute = new Map<FontSubstituteScript, boolean>();
  constructor(readonly text: string) {}
  get cjk(): boolean { return this.#cjk ??= containsCjkScript(this.text); }
  get arabic(): boolean { return this.#arabic ??= containsArabicFallbackText(this.text); }
  get greekCyrillic(): boolean {
    return this.#greekCyrillic ??= /[\p{Script=Greek}\p{Script=Cyrillic}]/u.test(this.text);
  }
  get scripts(): ReturnType<typeof fallbackScriptsOf> { return this.#scripts ??= fallbackScriptsOf(this.text); }
  /** Whether a loaded substitute (script-scoped or not) may paint this text. */
  substituteCovers(entry: Readonly<{ script?: FontSubstituteScript }>): boolean {
    if (!entry.script) return true;
    let covers = this.#substitute.get(entry.script);
    if (covers === undefined) {
      covers = substituteEntryCoversText(entry, this.text, 'any');
      this.#substitute.set(entry.script, covers);
    }
    return covers;
  }
}

/**
 * CSS font-family TAIL (everything after the cell's named face) for an xlsx
 * cell. A cell font naming no face paints with the workbook's default font
 * (cachedThemeCellFont); with none here, it takes the generic sans chain. A
 * family that a font source loaded for the authored face
 * (`substitutions`, keyed per authored family; a script-scoped substitute only
 * for text of its script) leads the generic fallback of the face's class; no
 * other named face is substituted. For a CJK face the matching Noto CJK
 * leads so shared Han glyphs take the document language's shapes; see
 * core/fonts/scripts.ts. Exported for unit testing.
 */
export function cssTailFor(
  name: string | null | undefined,
  fallback?: CjkLang,
  substitutions?: LoadedSubstitutions,
  text: string | XlsxTextCoverage = '',
  fontData?: XlsxFontData,
): string {
  const coverage = typeof text === 'string' ? new XlsxTextCoverage(text) : text;
  const authored = name?.trim() || null;
  const cjk = authored ? cjkLangFromCharset(fontData?.charset) : null;
  const generic = authored ? genericClassFromSpreadsheetFamily(fontData?.family) : null;
  // The stack is assembled from tokens, never by splicing a joined string.
  // The authored face's loaded substitute (design §3.6: data from loaded
  // faces, no vendor table). A cell font naming no face has none.
  const loaded = authored ? substitutions?.get(fontFamilyKey(authored)) : undefined;
  const substitute = loaded && coverage.substituteCovers(loaded) ? loaded.family : undefined;
  const serif = generic === 'serif';
  const families: string[] = [];
  if (cjk) {
    // CJK Noto leads for the authored region (a native Noto CJK name a source
    // serves under its distribution name leads it); Latin glyphs a CJK face
    // lacks fall back by the matching generic class, never to an unrelated
    // Office substitute.
    if (substitute) families.push(substitute);
    families.push(...cjkFallbackChain(cjk, serif ? 'serif' : 'sans').filter((family) => family !== substitute));
  } else {
    if (substitute) families.push(substitute);
  }
  // A CJK face's own region chain already precedes; the workbook's Han
  // fallback joins only a non-CJK face.
  const regional = !cjk && fallback ? cjkFallbackChain(fallback, serif ? 'serif' : 'sans') : [];
  const classGroups = generic === 'mono' && !cjk ? [] : nonCjkFallbackGroups(serif ? 'serif' : 'sans');
  const arabic: ScriptFallbackGroup[] = coverage.arabic ? [arabicFallbackGroup(serif)] : [];
  const keyword = generic === 'mono' && !cjk ? 'monospace' : serif ? 'serif' : 'sans-serif';
  // Use the host generic for the recorded class after the authored face
  // and any loaded substitute. A script fallback installed for coverage
  // can have wider digits, changing both the default font’s maximum digit width and
  // which values fit in fixed columns. Promote only scripts in this cell.
  const regionalGroup: ScriptFallbackGroup[] = regional.length ? [{ script: 'cjk', families: regional }] : [];
  // The first group is also the Greek and Cyrillic coverage requested
  // by ScriptPreloadAccumulator. Retain it ahead of the generic there.
  const promote = !cjk && classGroups.length > 0 && coverage.greekCyrillic;
  if (promote) families.push(...classGroups[0]!.families);
  const rest = [...(promote ? classGroups.slice(1) : classGroups), ...regionalGroup, ...arabic];
  // Each family appears once, at its first place.
  const seen = new Set<string>();
  const once = (names: readonly string[]) => names.filter((name) => !seen.has(name) && !!seen.add(name));
  return fallbackFamilyList({
    lead: once(families),
    generic: keyword,
    after: rest.map((group) => ({ script: group.script, families: once(group.families) })),
  }, coverage.scripts);
}

/** Full CSS font-family list for a cell font name (named face first). The
 * consumer-selected region is relevant only to Han glyphs; authored CJK font
 * names remain authoritative for every string. */
export function fontStackFor(
  name: string | null | undefined,
  cjkFallback?: CjkLang,
  text: string | XlsxTextCoverage = '',
  substitutions?: LoadedSubstitutions,
  regularAlias?: string,
  fontData?: XlsxFontData,
): string {
  const normalized = name?.trim();
  const coverage = typeof text === 'string' ? new XlsxTextCoverage(text) : text;
  const fallback = coverage.cjk ? cjkFallback : undefined;
  const regularPart = regularAlias && regularAlias.toLocaleLowerCase('en-US') !== normalized?.toLocaleLowerCase('en-US')
    ? `${quoteCssFontFamily(regularAlias)}, ` : '';
  return normalized
    ? `${quoteCssFontFamily(normalized)}, ${regularPart}${cssTailFor(normalized, fallback, substitutions, coverage, fontData)}`
    : cssTailFor(null, fallback, substitutions, coverage);
}

const DEFAULT_FONT_SIZE = 11;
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

/** Measure the Max Digit Width (ECMA-376 §18.3.1.13) for an arbitrary font
 *  using Canvas2D. The maximum of `measureText('0'..'9').width` is taken.
 *  Round to integer CSS pixels, using Windows Excel as the layout reference
 *  independently of the viewer OS.
 *
 *  A bound worksheet caches the measured scalar for its current owner; each
 *  rebind refreshes it after font preflight, without retaining that Canvas.
 *  Direct calls measure afresh in the current realm. */
export function computeMdw(
  family: string, sizePt: number,
  substitutions?: LoadedSubstitutions,
  weight: 400 | 700 = 400,
  style: 'normal' | 'italic' = 'normal',
  ownerCtx?: CanvasRenderingContext2D,
  regularAlias?: string,
  servedFamilies?: ReadonlyMap<string, string>,
  fontData?: XlsxFontData,
): number {
  const sizePx = sizePt * PT_TO_PX;
  // A viewer-owned context resolves CSS faces in its own Document (which may
  // be a popup). Direct calls without an owner use an off-DOM canvas.
  const canvas = ownerCtx ? null : (typeof OffscreenCanvas !== 'undefined')
    ? new OffscreenCanvas(1, 1)
    : (typeof document !== 'undefined' ? document.createElement('canvas') : null);
  const ctx = ownerCtx ?? canvas?.getContext('2d');
  if (!ctx) return MDW_FALLBACK;
  // Quote the family so multi-word names like "Meiryo UI" parse as one face.
  const stylePrefix = weight !== 400 || style !== 'normal' ? `${style} ${weight} ` : '';
  if (ownerCtx) ctx.save();
  try {
    ctx.font = `${stylePrefix}${sizePx}px ${scopeServedFontFamilies(
      fontStackFor(family, undefined, '', substitutions, regularAlias, fontData),
      servedFamilies)}`;
    let mdw = 0;
    for (const d of '0123456789') {
      const w = ctx.measureText(d).width;
      if (w > mdw) mdw = w;
    }
    return quantizeMdw(mdw);
  } finally {
    // The caller may continue measuring or painting with this same context.
    if (ownerCtx) ctx.restore();
  }
}

function quantizeMdw(widthPx: number): number {
  return Math.round(widthPx) || MDW_FALLBACK;
}

function hasDeclaredFamilyFace(family: string, fontSet: FontFaceSet | null): boolean {
  if (!fontSet || typeof fontSet[Symbol.iterator] !== 'function') return false;
  const requested = family.trim().toLocaleLowerCase('en-US');
  for (const face of fontSet) {
    if (face.family.trim().replace(/^(['"])(.*)\1$/u, '$2').toLocaleLowerCase('en-US') === requested) return true;
  }
  return false;
}

/** Resolve the Max Digit Width from the workbook's default font face
 *  (`<fonts>[0]`, as Excel sizes columns). ECMA-376 §18.3.1.13 defines the
 *  source digit metric, measured on the face Canvas paints the cells with
 *  (the installed face, or an application font source's face), so column
 *  widths and painted text never disagree. A default font naming no face measures the stack its cells paint with; without a default
 *  font size (or a measuring context), use the conventional 8 px fallback. */
export function getMdwForWorksheet(ws: Pick<Worksheet,
  'defaultFontFamily' | 'defaultFontSize' | 'defaultFontBold' | 'defaultFontItalic'
  | 'defaultFontFamilyClass' | 'defaultFontCharset'>): number {
  if (!ws.defaultFontSize) return MDW_FALLBACK;
  const weight = ws.defaultFontBold ? 700 : 400;
  const style = ws.defaultFontItalic ? 'italic' : 'normal';
  const boundFont = normalFontBindingByWorksheet.get(ws as Worksheet);
  return boundFont?.canvasMdw ?? computeMdw(
    ws.defaultFontFamily ?? '', ws.defaultFontSize,
    fontSourcesByWorksheet.get(ws as Worksheet)?.substitutions,
    weight,
    style,
    undefined,
    regularAliasOf(fontSourcesByWorksheet.get(ws as Worksheet), ws.defaultFontFamily),
    fontSourcesByWorksheet.get(ws as Worksheet)?.families,
    defaultFontData(ws),
  );
}

/** `<fonts>[0]`'s own font data: MDW measures the fallback cells paint with. */
function defaultFontData(ws: Pick<Worksheet, 'defaultFontFamilyClass' | 'defaultFontCharset'>): XlsxFontData {
  return { family: ws.defaultFontFamilyClass, charset: ws.defaultFontCharset };
}

/** Worksheet-lifetime geometry snapshot. Font loading completes before a
 * worksheet reaches paint; explicit model mutations invalidate this snapshot. */
export function getGridGeometryForWorksheet(ws: Worksheet): GridGeometry {
  return GridGeometry.forWorksheetMeasured(ws, () => getMdwForWorksheet(ws));
}

/** Convert a stored column-width value (ECMA-376 §18.3.1.13 `<col width>`, in
 *  "number of characters" = max digit widths) to CSS pixels.
 *
 *  This is the spec's file→pixel formula verbatim:
 *    `Truncate(((256 * width + Truncate(128 / MDW)) / 256) * MDW)`
 *  Note both truncations: the `Truncate(128 / MDW)` constant is computed and
 *  truncated *before* it is folded into the numerator (§18.3.1.13), then the
 *  whole expression is truncated to an integer pixel. Excel stores integer
 *  pixel column widths, so this yields exactly the width Excel renders. */
/**
 * Fill a data-bar rectangle. Excel 2010+ dataBars default to a horizontal
 * gradient (`x14:dataBar@gradient="1"`): solid color on the left, fading
 * to an ~85%-tinted-to-white version on the right. We render with alpha
 * stops rather than literally mixing toward white so underlying cell
 * background (including zebra-striping or fills) shows through. With
 * `gradient="0"` the bar is drawn as a flat solid color.
 */
function fillDataBar(
  ctx: CanvasRenderingContext2D,
  color: string,
  x: number, y: number, w: number, h: number,
  gradient: boolean,
): void {
  if (w <= 0 || h <= 0) return;
  if (gradient) {
    const grad = ctx.createLinearGradient(x, y, x + w, y);
    grad.addColorStop(0, hexToRgba(color, 0.85));
    grad.addColorStop(1, hexToRgba(color, 0.15));
    ctx.fillStyle = grad;
  } else {
    ctx.fillStyle = hexToRgba(color);
  }
  ctx.fillRect(x, y, w, h);
}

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

/**
 * Draw Excel's comment marker — a small filled triangle in the top-right
 * corner of the cell — coloured like Excel's default red indicator. Scales
 * with cell size but is clamped so it stays legible at small zoom.
 */
function drawCommentMarker(
  ctx: CanvasRenderingContext2D,
  x: number, y: number, w: number, h: number,
): void {
  const size = Math.max(4, Math.min(8, Math.min(w, h) * 0.18));
  ctx.save();
  ctx.fillStyle = '#D40000';
  ctx.beginPath();
  ctx.moveTo(x + w - size, y);
  ctx.lineTo(x + w, y);
  ctx.lineTo(x + w, y + size);
  ctx.closePath();
  ctx.fill();
  ctx.restore();
}

/** Linear-interpolate two #RRGGBB values in RGB space at coverage fg weight. */
function blendHex(fgHex: string, bgHex: string, fgCoverage: number): string {
  const fh = fgHex.replace('#', '');
  const bh = bgHex.replace('#', '');
  const fr = parseInt(fh.slice(0, 2), 16);
  const fg = parseInt(fh.slice(2, 4), 16);
  const fb = parseInt(fh.slice(4, 6), 16);
  const br = parseInt(bh.slice(0, 2), 16);
  const bg = parseInt(bh.slice(2, 4), 16);
  const bb = parseInt(bh.slice(4, 6), 16);
  const c = Math.min(1, Math.max(0, fgCoverage));
  const r = Math.round(fr * c + br * (1 - c));
  const g = Math.round(fg * c + bg * (1 - c));
  const b = Math.round(fb * c + bb * (1 - c));
  return `rgb(${r},${g},${b})`;
}

/** Vertical pixel metric for cell text: point size → device px at the current
 *  cell scale `cs`. `factor` is the line-height / char-height multiplier (1.2
 *  for wrapped lines, 1.1 for stacked chars, 1.0 for decoration/baseline
 *  offsets). Centralizes the `* cs` factor so a new vertical-metric draw site
 *  can't silently omit it. (Glyph SIZE uses buildFont's floored variant.)
 *
 *  An authored family name cannot establish the selected face's font tables.
 *  Keep cell sizing independent of the former family-keyed correction table
 *  until Excel resource identity and line allocation are established. */
function vMetricPx(sizePt: number, cs: number, factor = 1): number {
  return Math.round(sizePt * PT_TO_PX * factor * cs);
}

/** Excel for Mac 16.113.2 and Windows Excel 16.0.20430 (Japanese UI,
 * with Japanese editing enabled on Windows) select the theme's Jpan face for
 * the whole scheme-marked cell, including Latin glyphs. Controlled Excel PDFs
 * covered minor/major, Calibri/Arial authored names, Latin/Japanese/mixed text,
 * regular/bold/italic, Gothic/Mincho themes, absent Jpan, and absent scheme.
 * Missing scheme or Jpan retained the authored name; major Light/Demibold
 * retained their named weight even with bold. Italic retained the theme family.
 *
 * SpreadsheetML name/scheme (§18.8.29/§18.8.35) and DrawingML's supplemental
 * font (CT_SupplementalFont) encode the choices, not Excel's UI/editing language.
 * This is observed Office behavior, not a normative rule for every locale.
 * Snapshot navigator.language starting with 'ja' when opening the workbook as
 * the declared proxy on every OS. Layout and paint keep that choice until the
 * workbook is re-opened, including sheets loaded later and worker projections.
 * Non-Japanese Windows UI remains unverified. Keeping the authored name for
 * non-ja viewers is library policy: default Office themes commonly include
 * Jpan. The proxy cannot recover a producer's different UI/editing language
 * from the workbook. */
export function resolvedThemeCellFont(
  font: Pick<CellFont, 'name' | 'scheme' | 'bold' | 'italic'>,
  worksheet?: Pick<Worksheet, 'themeJapaneseMajorFont' | 'themeJapaneseMinorFont'>,
): ResolvedThemeCellFont {
  const fallback = { family: font.name, weight: font.bold ? 700 : 400 };
  if (!usesJapaneseCellFonts(worksheet)) return fallback;
  const themeFace = themeFaceForCellFont(font, worksheet);
  if (!themeFace) return fallback;

  // Library policy: the theme face takes the cell's requested weight, and
  // CSS font matching picks the installed face of that weight or synthesizes
  // it, the same for every face. Excel keeps a theme face's own Light or
  // Regular weight for a bold cell and strokes it (Windows Excel 16.0.20430
  // PDF controls: 2 Tr, em / 35); which weights a face has is not knowable
  // from the document, so that rule is not reproduced.
  return { family: themeFace, weight: fallback.weight };
}

function themeFaceForCellFont(
  font: Pick<CellFont, 'scheme'>,
  worksheet?: Pick<Worksheet, 'themeJapaneseMajorFont' | 'themeJapaneseMinorFont'>,
): string | undefined {
  return font.scheme === 'major' ? worksheet?.themeJapaneseMajorFont
    : font.scheme === 'minor' ? worksheet?.themeJapaneseMinorFont : undefined;
}

function cachedThemeCellFont(font: CellFont, state?: ThemeCellFontState): ResolvedThemeCellFont {
  const themeFace = state?.japanese && themeFaceForCellFont(font, state);
  if (!state || !themeFace) {
    // A font naming no face paints with the workbook's default font (CSV and
    // a workbook whose font 0 names none keep the generic chain).
    const unnamed = !font.name?.trim() ? state?.defaultFace : undefined;
    return unnamed
      ? { family: unnamed.name, weight: font.bold ? 700 : 400, fontData: unnamed.data }
      : { family: font.name, weight: font.bold ? 700 : 400 };
  }
  // Two theme faces × four requested bold/italic combinations. Neither the
  // cached values nor the state contain a reference back to the worksheet.
  const key = `${font.scheme}:${font.bold ? 1 : 0}:${font.italic ? 1 : 0}`;
  let selected = state.cache.get(key);
  if (!selected) {
    selected = resolvedThemeCellFont(font, state);
    if (state.cache.size < 8) state.cache.set(key, selected);
  }
  return selected;
}

function buildFont(ctx: CanvasRenderingContext2D, font: CellFont, cs = 1, cjkFallback?: CjkLang, text = ''): string {
  const style = font.italic ? 'italic ' : '';
  const sizePx = Math.max(1, Math.round(font.size * PT_TO_PX * cs));
  const selected = cachedThemeCellFont(font, themeCellFontByContext.get(ctx));
  const weight = selected.weight === 400 ? '' : `${selected.weight} `;
  if ((font as SymbolCellFont).symbolUnicode) return `${style}${weight}${sizePx}px ${contextScoped(ctx, SYMBOL_UNICODE_FAMILIES)}`;
  return `${style}${weight}${sizePx}px ${cellFontFamilies(ctx, font, cjkFallback, text)}`;
}

/** The CSS family list `font` paints `text` with in `ctx`: its face, or for a
 *  font naming no face the workbook default font (cachedThemeCellFont). */
function cellFontFamilies(ctx: CanvasRenderingContext2D, font: CellFont, cjkFallback?: CjkLang, text = ''): string {
  const selected = cachedThemeCellFont(font, themeCellFontByContext.get(ctx));
  return contextScoped(ctx, fontStackFor(
    selected.family, cjkFallback, text,
    contextSubstitutions(ctx),
    contextRegularAlias(ctx, selected.family),
    // The style font's records describe its own face only.
    selected.fontData
      ?? (selected.family?.trim() === font.name?.trim() ? { family: font.family, charset: font.charset } : undefined),
  ));
}

/** A cell or run font whose text converted from a symbol encoding
 *  (symbol-paint.ts): it keeps the authored face's size and line metrics but
 *  paints in {@link SYMBOL_UNICODE_FAMILIES}. Renderer-internal. */
type SymbolCellFont = CellFont & { readonly symbolUnicode?: true };
/** A rich run whose text is already in its painted form, flagged when that
 *  form paints in the Unicode fallback face. Renderer-internal. */
type SymbolRun = Run & {
  readonly symbolUnicode?: true;
  /** The painted form of each authored code point of the run, in order (a
   *  conversion may add VS15; an authored VS15 is its own code point). */
  readonly slots?: readonly string[];
};

/** The Unicode fallback face of converted symbol text: the sans class tail
 *  without the authored symbol family or its substitute (a symbol cmap would
 *  re-read a converted U+0020..U+00FF target as its own code). */
const SYMBOL_UNICODE_FAMILIES = DEFAULT_FONT_FAMILY;

/** A cell value (or any text authored in one cell font) as it paints
 *  (symbol-paint.ts). In one face: `text` in `font`, and `paint` gives the
 *  painted form of any substring. In two faces (a partial symbol face):
 *  `runs` are its stretches in painted form, each inheriting `font` and
 *  flagged where it paints in the Unicode face; `text`/`font` then describe
 *  the joined text only for logic that does not measure (hard breaks, bidi). */
interface CellPaint {
  readonly text: string;
  readonly font: CellFont;
  readonly paint: SymbolPaint['paint'];
  readonly runs?: Run[];
}

function cellSymbolPaint(
  ctx: CanvasRenderingContext2D, font: CellFont, text: string, cs = 1, cjkFallback?: CjkLang,
): CellPaint {
  // Only a symbol-encoded face (never an already converted font) is judged;
  // every other cell pays one family test.
  const family = cachedThemeCellFont(font, themeCellFontByContext.get(ctx)).family;
  if (!text || (font as SymbolCellFont).symbolUnicode || !isSymbolFontFamily(family)) {
    return { text, font, paint: (value) => value };
  }
  const painted = symbolPaint(symbolOracle(ctx), text, family, buildFont(ctx, font, cs, cjkFallback, text),
    () => buildFont(ctx, { ...font, size: 24, symbolUnicode: true } as SymbolCellFont, 1));
  const { segments, paint } = painted;
  if (segments.length === 1) {
    return {
      text: paint(text),
      font: segments[0]!.unicode ? { ...font, symbolUnicode: true } as SymbolCellFont : font,
      paint,
    };
  }
  return {
    text: paint(text), font, paint,
    runs: segments.map((segment): SymbolRun => {
      const slots = [...segment.authored].map(paint);
      return segment.unicode ? { text: slots.join(''), symbolUnicode: true, slots } : { text: slots.join(''), slots };
    }),
  };
}

/** Rich runs in their painted form (cellSymbolPaint per run, in the run's
 *  resolved font; a run needing two faces splits); the input array itself
 *  when no run changes. */
function symbolPaintRuns(
  ctx: CanvasRenderingContext2D, runs: Run[], baseFont: CellFont, cs = 1, cjkFallback?: CjkLang,
): Run[] {
  let out: Run[] | undefined;
  runs.forEach((run, index) => {
    const font = applyRunFont(baseFont, run);
    const painted = cellSymbolPaint(ctx, font, run.text, cs, cjkFallback);
    if (!painted.runs && painted.text === run.text && painted.font === font) {
      out?.push(run);
      return;
    }
    out ??= runs.slice(0, index);
    if (painted.runs) {
      for (const piece of painted.runs as SymbolRun[]) {
        out.push({ ...run, text: piece.text, slots: piece.slots,
          ...(piece.symbolUnicode ? { symbolUnicode: true } : {}) } as SymbolRun);
      }
      return;
    }
    const slots = [...run.text].map(painted.paint);
    const next: SymbolRun = painted.font === font
      ? { ...run, text: painted.text, slots }
      : { ...run, text: painted.text, symbolUnicode: true, slots };
    out.push(next);
  });
  return out ?? runs;
}

/**
 * A cell value that paints in more than one face because of a symbol-encoded
 * face, as painted runs; undefined for any other value. That is a rich value
 * with a run in a symbol-encoded face (its codes are judged against its own
 * face), or a plain value in a partial symbol face (`plain.runs`). Such a
 * value is measured and painted run by run on every path: overflow,
 * shrink-to-fit, fill and distributed alignment, rotated and stacked text,
 * wrapping, the automatic row height, the virtualized overflow pre-pass and
 * the phonetic band. Other rich values keep the established measurement of
 * their joined text in the cell font (library simplification).
 */
function symbolRichRuns(
  ctx: CanvasRenderingContext2D, runs: Run[] | undefined, baseFont: CellFont, cs = 1, cjkFallback?: CjkLang,
  plain?: CellPaint,
): Run[] | undefined {
  if (!runs?.length) return plain?.runs;
  const state = themeCellFontByContext.get(ctx);
  const symbolic = runs.some((run) => isSymbolFontFamily(cachedThemeCellFont(applyRunFont(baseFont, run), state).family));
  return symbolic ? symbolPaintRuns(ctx, runs, baseFont, cs, cjkFallback) : undefined;
}

/** Painted runs as measured segments of one line (line breaks read as spaces). */
function richRunSegments(
  ctx: CanvasRenderingContext2D, runs: readonly Run[], baseFont: CellFont, cs: number, cjkFallback?: CjkLang,
): RichSeg[] {
  const previous = ctx.font;
  const segs = runs.map((run) => {
    const font = applyRunFont(baseFont, run);
    const text = run.text.replace(/\n/gu, ' ');
    ctx.font = buildFont(ctx, vertAlignDrawFont(font), cs, cjkFallback, text);
    return { text, font, width: ctx.measureText(text).width };
  });
  ctx.font = previous;
  return segs;
}

/** The painted slots of runs, one per authored code point (as recorded
 *  when the run was painted; an unchanged run is its own code points), with
 *  their fonts. */
function paintedSlots(runs: readonly Run[], baseFont: CellFont): { text: string; font: CellFont }[] {
  return runs.flatMap((run) => {
    const font = applyRunFont(baseFont, run);
    return ((run as SymbolRun).slots ?? [...run.text]).map((text) => ({ text, font }));
  });
}

/** Width of the authored code points `start .. start + [...text].length` of
 *  a value painted as `runs`, each stretch in its own font. */
function slotRangeWidth(
  ctx: CanvasRenderingContext2D, slots: readonly { text: string; font: CellFont }[],
  start: number, count: number, cs: number, cjkFallback?: CjkLang,
): number {
  const previous = ctx.font;
  let width = 0;
  let index = start;
  const end = Math.min(slots.length, start + count);
  while (index < end) {
    const font = slots[index]!.font;
    let text = '';
    while (index < end && slots[index]!.font === font) text += slots[index++]!.text;
    ctx.font = buildFont(ctx, vertAlignDrawFont(font), cs, cjkFallback, text);
    width += ctx.measureText(text).width;
  }
  ctx.font = previous;
  return width;
}

/** The phonetic base-span measure of a value painted as runs: a span of
 *  authored code points measured slot by slot in their own fonts. */
function phoneticSlotMeasure(
  ctx: CanvasRenderingContext2D, runs: readonly Run[], baseFont: CellFont, cs: number, cjkFallback?: CjkLang,
): (text: string, start: number) => number {
  const slots = paintedSlots(runs, baseFont);
  return (text, start) => slotRangeWidth(ctx, slots, start, [...text].length, cs, cjkFallback);
}

/** Width of `text` painted in `font` (in its painted form, in one or more
 *  faces), restoring the context font. */
function measureCellText(
  ctx: CanvasRenderingContext2D, font: CellFont, text: string, cs: number, cjkFallback?: CjkLang,
): number {
  const painted = cellSymbolPaint(ctx, font, text, cs, cjkFallback);
  if (painted.runs) {
    return richRunSegments(ctx, painted.runs, font, cs, cjkFallback).reduce((sum, seg) => sum + seg.width, 0);
  }
  const previous = ctx.font;
  ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);
  const width = ctx.measureText(painted.text).width;
  ctx.font = previous;
  return width;
}

/**
 * Draw the furigana (phonetic-hint) band across the top of a cell
 * (ECMA-376 §18.4.6 `<rPh>` / §18.4.3 `<phoneticPr>`).
 *
 * The caller must have already set the clip to the cell rect and drawn the base
 * text; this stamps the small reading glyphs ABOVE the base text, sitting in the
 * top strip Excel reserves when a phonetic row is auto-fitted (that expanded
 * height is already stored in the row's `ht`, so we never grow the row here —
 * we draw within the existing rectangle, which clips an over-tall reading the
 * same way Excel clips when a manual height is too small).
 *
 * `phoneticPr.fontId` (§18.18.32) selects the reading font from the style sheet;
 * out of bounds falls back to font 0 (§18.4.3). `alignment` (§18.18.56) and
 * `type` (§18.18.57) default to `left` / `fullwidthKatakana` when absent.
 * `baseLeftX` is the sheet-x of the base text's first glyph — the phonetic
 * band is positioned relative to the base glyphs it annotates.
 */
export function drawPhoneticBand(
  ctx: CanvasRenderingContext2D,
  runs: readonly PhoneticRun[],
  pr: PhoneticProperties | undefined,
  baseText: string,
  baseFontStr: string,
  styles: Styles,
  baseLeftX: number,
  cellTopY: number,
  cs: number,
  color: string,
  cjkFallback?: CjkLang,
  /** Width of a base-text span (its code-point offset `start`) as it
   *  paints (symbol-paint.ts); default: the span in `baseFontStr`. */
  baseMeasure?: (text: string, start: number) => number,
): void {
  if (runs.length === 0) return;
  // §18.4.3: fontId selects the reading font; out of bounds → font 0.
  const fontId = pr?.fontId ?? 0;
  const phFont: CellFont | undefined = styles.fonts[fontId] ?? styles.fonts[0];
  if (!phFont) return;
  const alignment: PhoneticAlignment = pr?.alignment ?? 'left';

  ctx.save();
  ctx.textBaseline = 'top';
  ctx.textAlign = 'left';
  ctx.fillStyle = color;
  // Each reading paints in the reading font like any cell text, in its
  // painted form and, in a partial symbol face, stretch by stretch
  // (symbol-paint.ts): measured and painted piece by piece.
  const pieces = (text: string): { text: string; font: CellFont }[] => {
    const painted = cellSymbolPaint(ctx, phFont, text, cs, cjkFallback);
    return painted.runs
      ? painted.runs.map((run) => ({ text: run.text, font: applyRunFont(painted.font, run) }))
      : [{ text: painted.text, font: painted.font }];
  };
  const widthOf = (parts: readonly { text: string; font: CellFont }[]) => parts.reduce((sum, part) => {
    ctx.font = buildFont(ctx, part.font, cs, cjkFallback, part.text);
    return sum + ctx.measureText(part.text).width;
  }, 0);
  /** Paints the pieces from `x`, returning the pen after them. */
  const paintPieces = (parts: readonly { text: string; font: CellFont }[], x: number, yy: number): number => {
    let pen = x;
    for (const part of parts) {
      ctx.font = buildFont(ctx, part.font, cs, cjkFallback, part.text);
      ctx.fillText(part.text, pen, yy);
      pen += ctx.measureText(part.text).width;
    }
    return pen;
  };

  // Sit the reading just below the cell's top padding.
  const y = cellTopY + Math.round(2 * cs);

  if (alignment === 'noControl') {
    // §18.18.56 noControl: NOT per word — lay the readings out left-to-right
    // from the base text's left edge, each at its own natural (reading-font)
    // width, in run order.
    let cursor = baseLeftX;
    for (const run of runs) cursor = paintPieces(pieces(run.text), cursor, y);
    ctx.restore();
    return;
  }

  // Per-word (left / center / distributed): position each hint over its base
  // span using BASE-font advances (so the band lines up with the glyphs it
  // annotates). `baseFontStr` is the font string the base text was drawn with.
  const placed = placePhoneticRuns(runs, baseText, baseLeftX, alignment, (s, start) =>
    baseMeasure ? baseMeasure(s, start) : measureInFont(ctx, s, baseFontStr),
  );

  for (const p of placed) {
    // Gaps per authored reading character; widths of the painted form.
    const cps = [...p.text];
    const parts = pieces(p.text);
    const naturalW = widthOf(parts);
    if (p.spread === 'distribute' && cps.length > 1 && naturalW < p.width) {
      // §18.18.56 distributed: spread the reading glyphs so the first hugs the
      // left edge and the last the right edge of the base span.
      const extra = (p.width - naturalW) / (cps.length - 1);
      try { (ctx as CanvasRenderingContext2D & { letterSpacing: string }).letterSpacing = `${extra}px`; } catch { /* ignore */ }
      paintPieces(parts, p.x, y);
      try { (ctx as CanvasRenderingContext2D & { letterSpacing: string }).letterSpacing = '0px'; } catch { /* ignore */ }
    } else if (p.spread === 'center') {
      // §18.18.56 center: centre the natural reading width over the base span.
      paintPieces(parts, p.x + (p.width - naturalW) / 2, y);
    } else {
      // §18.18.56 left: left-justified at the base span's left edge.
      paintPieces(parts, p.x, y);
    }
  }
  ctx.restore();
}

/** Measure `s` under `fontStr`, restoring the caller's current font afterward. */
function measureInFont(ctx: CanvasRenderingContext2D, s: string, fontStr: string): number {
  const prev = ctx.font;
  ctx.font = fontStr;
  const w = ctx.measureText(s).width;
  ctx.font = prev;
  return w;
}

/**
 * Stroke a single or double horizontal text-decoration line
 * (underline / strikethrough). ECMA-376 §18.4.13 ST_UnderlineValues
 * "double" / "doubleAccounting" both render as two parallel lines with a
 * small gap. The two strokes straddle the requested baseline ±1px so the
 * pair reads as a ~3px-thick rule and the visual centre matches Excel.
 */
function drawTextDecoLine(
  ctx: CanvasRenderingContext2D,
  x1: number, x2: number, y: number,
  color: string, double: boolean,
  dpr = 1,
): void {
  ctx.save();
  ctx.strokeStyle = color;
  ctx.lineWidth = 0.5;
  ctx.beginPath();
  // crispOffset snaps each horizontal stroke onto the device pixel grid so the
  // 0.5-px rule renders crisp at any dpr (matches docx/pptx underline/strike).
  if (double) {
    const yUp = y - 1, yDn = y + 1;
    const yu = yUp + crispOffset(yUp, 0.5, dpr);
    const yd = yDn + crispOffset(yDn, 0.5, dpr);
    ctx.moveTo(x1, yu); ctx.lineTo(x2, yu);
    ctx.moveTo(x1, yd); ctx.lineTo(x2, yd);
  } else {
    const ys = y + crispOffset(y, 0.5, dpr);
    ctx.moveTo(x1, ys); ctx.lineTo(x2, ys);
  }
  ctx.stroke();
  ctx.restore();
}

/**
 * Resolve a Run's font against a base Font. Per ECMA-376, a run's <rPr>
 * completely specifies bold/italic/underline/strike for that run, while
 * size/name fall back to the base when omitted. A run with no <rPr>
 * (run.font undefined) inherits the base entirely. An <rPr> without a
 * <color> is automatic (black) rather than the cell's color: Excel draws
 * such a run black even in a red cell.
 */
function applyRunFont(base: CellFont, run: Run): CellFont {
  const font = authoredRunFont(base, run);
  return (run as SymbolRun).symbolUnicode ? { ...font, symbolUnicode: true } as SymbolCellFont : font;
}

function authoredRunFont(base: CellFont, run: Run): CellFont {
  const rf = run.font;
  if (!rf) return base;
  return {
    bold: rf.bold,
    italic: rf.italic,
    underline: rf.underline,
    underlineStyle: rf.underlineStyle,
    strike: rf.strike,
    size: rf.size ?? base.size,
    color: rf.color ?? null,
    name: rf.name ?? base.name,
    // A run naming its own face carries that face's records; one without
    // `<rFont>` keeps the cell face and its records.
    ...(rf.name
      ? { family: rf.family, charset: rf.charset }
      : { family: base.family, charset: base.charset }),
    vertAlign: rf.vertAlign,
  };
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

function wrapTextLines(
  ctx: CanvasRenderingContext2D, text: string, maxWidth: number,
  measureWidth?: (value: string) => number,
): string[] {
  const lines: string[] = [];
  // Hard line breaks (\n from Alt+Enter) always split regardless of wrapText.
  for (const paragraph of text.split('\n')) {
    lines.push(...wrapParagraphLines(ctx, paragraph, maxWidth, measureWidth));
  }
  return lines;
}

/** SpreadsheetML `wrapText` uses the shared cell host hook. It retains cell
 * overflow and terminal-space policy; DrawingML text boxes use the distinct
 * `a:txBody` break phase below in `drawShapeText`. */
export function wrapParagraphLines(
  ctx: CanvasRenderingContext2D, paragraph: string, maxWidth: number,
  measureWidth: (value: string) => number = (value) => ctx.measureText(value).width,
): string[] {
  return wrapSpreadsheetCellParagraph(paragraph, maxWidth, measureWidth);
}

type RichSeg = SpreadsheetCellRichSeg<CellFont>;
type RichLine = SpreadsheetCellRichLine<CellFont>;

/** Font-resolving adapter for SpreadsheetML rich shared-string lines. */
export function layoutRichTextLines(
  ctx: CanvasRenderingContext2D,
  runs: Run[],
  baseFont: CellFont,
  cs: number,
  maxWidth: number,
  cjkFallback?: CjkLang,
): RichLine[] {
  return layoutSpreadsheetCellRichLines(
    ctx, runs, baseFont, maxWidth, applyRunFont,
    (font, text) => {
      ctx.font = buildFont(ctx, vertAlignDrawFont(font), cs, cjkFallback, text);
    },
    DEFAULT_FONT_SIZE,
  );
}

/** ECMA-376 §18.18.40 `general` horizontal alignment: text is left-aligned,
 *  numbers (including dates and times) right-aligned, and booleans centered.
 *  Parsers represent `general` as an absent `alignH`. */
export function generalHorizontalAlignment(type: CellValue['type']): 'left' | 'right' | 'center' {
  if (type === 'number') return 'right';
  if (type === 'bool') return 'center';
  return 'left';
}

/** Cell geometry + alignment shared by the rich-text draw helpers (wrap and
 *  non-wrap). `alignH`/`alignV` accept the raw `xf` strings; any value other
 *  than `right`/`center` anchors left, and other than `top`/`center` anchors
 *  bottom (matching the legacy single-line path's handling of `justify` /
 *  `centerContinuous` / etc.). */
export interface RichCellGeom {
  alignH: string;
  alignV: string;
  /** Cell top-left in canvas px (merge span included). */
  cx: number;
  cy: number;
  cellW: number;
  cellH: number;
  /** Left text inset (paddingX + indent) and the symmetric paddings. */
  leftPad: number;
  paddingX: number;
  paddingY: number;
}

/** Underline / strike decoration y for a run on a line, given the line's text
 *  baseline and its `textY`. With a `'top'` baseline `textY` is the line top, so
 *  the underline sits a full text height below it and the strike near mid-height;
 *  `'middle'` / `'bottom'` shift relative to the centre / bottom baseline. The
 *  caller adds any super/subscript `yShift`. One function so the single-line and
 *  multi-line paths place decorations identically.
 *
 *  The 0.55 / 0.35 / 0.5 font-size fractions (repeated by the single-run cell
 *  path in renderQuadrant) are library policy dating from the initial xlsx
 *  underline/strike support: SpreadsheetML `<u>` / `<strike>` (§18.4.13 /
 *  §18.4.10) give no geometry and no Excel measurement is recorded. The
 *  face's own OpenType post.underlinePosition / OS/2.yStrikeoutPosition are
 *  not observable through Canvas, so every face takes this geometry. */
function decoYForBaseline(baseline: CanvasTextBaseline, textY: number, rSizePx: number): { underline: number; strike: number } {
  if (baseline === 'middle') return { underline: textY + Math.round(rSizePx * 0.55), strike: textY };
  if (baseline === 'bottom') return { underline: textY + 1, strike: textY - Math.round(rSizePx * 0.35) };
  return { underline: textY + rSizePx + 1, strike: textY + Math.round(rSizePx * 0.5) };
}

/** Resolve the vertical anchor for content that lays out as exactly one line.
 *  ECMA-376 Part 1 §18.8.1 makes wrapText a line-wrapping switch, while
 *  §18.18.88 defines vertical alignment over the cell height. A wrap-enabled
 *  value that still fits on one line therefore uses the same top/middle/bottom
 *  anchor as an unwrapped value; only a genuinely multi-line result owns a
 *  line-box block. */
function singleLineVerticalAnchor(geom: RichCellGeom): {
  baseline: CanvasTextBaseline;
  textY: number;
} {
  const { alignV, cy, cellH, paddingY } = geom;
  if (alignV === 'top') return { baseline: 'top', textY: cy + paddingY };
  if (alignV === 'center') return { baseline: 'middle', textY: cy + cellH / 2 };
  return { baseline: 'bottom', textY: cy + cellH - paddingY };
}

/** The draw font for a run/segment: super/subscript renders at ~65% size
 *  (ECMA-376 §18.4.14 vertAlign / ST_VerticalAlignRun §22.9.2.17); everything
 *  else keeps its declared size. The *base* size still governs line height and
 *  the baseline shift — only the glyph (and the width it occupies) shrinks. */
function vertAlignDrawFont(font: CellFont): CellFont {
  return (font.vertAlign === 'superscript' || font.vertAlign === 'subscript')
    ? { ...font, size: font.size * 0.65 } : font;
}

/**
 * Draw a sequence of already-resolved, already-measured rich segments on one
 * line at `textY` under `baseline`, in bidi visual order (UAX#9 rule L2). The
 * caller supplies whether the cell needs the bidi pass and its base direction —
 * a wrapped cell's display lines share one paragraph direction, while hard-break
 * lines are independent paragraphs. Each segment draws with its own font/color,
 * ~65%-size super/subscript baseline shift (§18.4.14 vertAlign / §22.9.2.17), and
 * underline / strike decoration. `startX` is the line's left edge (the caller
 * resolves alignH from the line's measured width). The single shared per-segment
 * drawer for every rich path — non-wrap (via {@link drawRichLine}) and wrap.
 */
export function drawResolvedRichLine(
  ctx: CanvasRenderingContext2D,
  segs: RichSeg[],
  startX: number,
  textY: number,
  baseline: CanvasTextBaseline,
  cs: number,
  dpr: number,
  opts: { fontColor?: string | null; needBidi?: boolean; baseRtl?: boolean },
  cjkFallback?: CjkLang,
): void {
  ctx.textAlign = 'left';
  ctx.textBaseline = baseline;
  const vis = opts.needBidi ? computeLineVisualOrder(segs, opts.baseRtl ?? false) : null;
  const dctx = ctx as CanvasRenderingContext2D & { direction: 'ltr' | 'rtl' };
  let x = startX;
  for (let vi = 0; vi < segs.length; vi++) {
    const i = vis ? vis.order[vi] : vi;
    if (vis) { try { dctx.direction = vis.rtl[i] ? 'rtl' : 'ltr'; } catch { /* ignore */ } }
    const seg = segs[i];
    const drawFont = vertAlignDrawFont(seg.font);
    ctx.font = buildFont(ctx, drawFont, cs, cjkFallback, seg.text);
    const segColor = opts.fontColor ?? seg.font.color;
    ctx.fillStyle = segColor ? hexToRgba(segColor) : '#000000';
    // Baseline shift for super/subscript, relative to the run's *base* size: up
    // for super, slightly down for sub so each sits at the right vertical band.
    const yShift = vertAlignShift(seg.font, cs);
    ctx.fillText(seg.text, x, textY + yShift);
    const rSizePx = vMetricPx(drawFont.size, cs);
    if (seg.font.underline || seg.font.strike) {
      const deco = decoYForBaseline(baseline, textY, rSizePx);
      if (seg.font.underline) {
        const stroke = segColor ? hexToRgba(segColor) : '#000000';
        const dbl = seg.font.underlineStyle === 'double' || seg.font.underlineStyle === 'doubleAccounting';
        drawTextDecoLine(ctx, x, x + seg.width, deco.underline + yShift, stroke, dbl, dpr);
      }
      if (seg.font.strike) {
        const syBase = deco.strike + yShift;
        const sy = syBase + crispOffset(syBase, 0.5, dpr);
        ctx.save();
        ctx.strokeStyle = segColor ? hexToRgba(segColor) : '#000000';
        ctx.lineWidth = 0.5;
        ctx.beginPath(); ctx.moveTo(x, sy); ctx.lineTo(x + seg.width, sy); ctx.stroke();
        ctx.restore();
      }
    }
    x += seg.width;
  }
  // Defensive reset (the per-cell ctx.restore() also restores direction).
  if (vis) { try { dctx.direction = 'ltr'; } catch { /* ignore */ } }
}

/**
 * Draw one already-grouped line of rich-text RUNS at `textY` under `baseline`,
 * positioned horizontally by `geom.alignH` over its measured width. Resolves each
 * run's font (super/subscript at ~65% size, §18.4.14) into a measured segment —
 * the segment keeps the run's *full* size (line height + baseline shift) but its
 * width is measured at the draw font, so a super/subscript run reserves its
 * reduced glyph width — then delegates the painting to {@link drawResolvedRichLine}.
 * Used by the non-wrap rich paths; the wrap path drives `drawResolvedRichLine`
 * directly from its laid-out segments.
 */
function drawRichSegments(
  ctx: CanvasRenderingContext2D,
  segs: RichSeg[],
  geom: RichCellGeom,
  cs: number,
  dpr: number,
  opts: { fontColor?: string | null; readingOrder?: number },
  textY: number,
  baseline: CanvasTextBaseline,
  cjkFallback?: CjkLang,
): void {
  const { alignH, cx, cellW, leftPad, paddingX } = geom;
  const totalWidth = segs.reduce((a, s) => a + s.width, 0);
  let startX: number;
  if (alignH === 'right') startX = cx + cellW - paddingX - totalWidth;
  else if (alignH === 'center') startX = cx + cellW / 2 - totalWidth / 2;
  else startX = cx + leftPad;
  const { needBidi, baseRtl } = resolveCellBidi(opts.readingOrder, segs.map((s) => s.text).join(''));
  drawResolvedRichLine(ctx, segs, startX, textY, baseline, cs, dpr, { fontColor: opts.fontColor, needBidi, baseRtl }, cjkFallback);
}

function drawRichLine(
  ctx: CanvasRenderingContext2D,
  lineRuns: Run[],
  baseFont: CellFont,
  geom: RichCellGeom,
  cs: number,
  dpr: number,
  opts: { fontColor?: string | null; readingOrder?: number },
  textY: number,
  baseline: CanvasTextBaseline,
  cjkFallback?: CjkLang,
): void {
  const segs: RichSeg[] = lineRuns.map((r) => {
    const font = applyRunFont(baseFont, r);
    ctx.font = buildFont(ctx, vertAlignDrawFont(font), cs, cjkFallback, r.text);
    return { text: r.text, font, width: ctx.measureText(r.text).width };
  });
  drawRichSegments(ctx, segs, geom, cs, dpr, opts, textY, baseline, cjkFallback);
}

/**
 * Draw a single line of rich text (no hard break) with per-run fonts, anchored
 * by the cell's alignV-dependent baseline — `'top'` at the top padding,
 * `'middle'` at the cell centre, `'bottom'` at the bottom padding — exactly how
 * Excel paints a one-line rich cell. Shared by the in-viewport draw path and the
 * off-screen-anchor merge pre-pass so a merged rich cell renders identically
 * whether or not its anchor is scrolled out of view.
 */
function drawSingleLineRichText(
  ctx: CanvasRenderingContext2D,
  runs: Run[],
  baseFont: CellFont,
  geom: RichCellGeom,
  cs: number,
  dpr: number,
  opts: { fontColor?: string | null; readingOrder?: number } = {},
  cjkFallback?: CjkLang,
): void {
  const { baseline, textY } = singleLineVerticalAnchor(geom);
  drawRichLine(ctx, runs, baseFont, geom, cs, dpr, opts, textY, baseline, cjkFallback);
}

/**
 * Lay out and draw rich text with hard line breaks (LF / Alt+Enter) in a
 * non-wrapped cell. Runs are split at every LF into lines; a blank line from
 * consecutive / leading / trailing breaks reserves one single-line height (the
 * cell analog of PR #585 / docx #582), sized from the nearest preceding text
 * run. Each line is drawn at a `'top'` baseline (matching the wrap rich path)
 * and the whole block is anchored vertically by `alignV` over its summed height.
 */
function drawMultiLineRichText(
  ctx: CanvasRenderingContext2D,
  runs: Run[],
  baseFont: CellFont,
  geom: RichCellGeom,
  cs: number,
  dpr: number,
  opts: { fontColor?: string | null; readingOrder?: number } = {},
  cjkFallback?: CjkLang,
): void {
  const { alignV, cy, cellH, paddingY } = geom;

  const lines = richHardBreakLineMetrics(runs, baseFont, cs);
  const totalH = lines.reduce((sum, line) => sum + line.heightPx, 0);

  let yy: number;
  if (alignV === 'top') yy = cy + paddingY;
  else if (alignV === 'center') yy = cy + (cellH - totalH) / 2;
  else yy = cy + cellH - totalH - paddingY;

  for (const line of lines) {
    // A blank line draws nothing but still reserves its height.
    if (line.runs.length > 0) drawRichLine(ctx, line.runs, baseFont, geom, cs, dpr, opts, yy, 'top', cjkFallback);
    yy += line.heightPx;
  }
}

/** ECMA-376 §18.3.1.13 col@width: a column's pixel width is its text area plus
 *  "4 pixels of margin padding (two on each side), plus 1 pixel padding for
 *  the gridlines". */
const COLUMN_TEXT_PADDING_PX = 5;

/** Records the text a cell shows for `onTextRun`, once per frame, in the pane
 *  that owns its column. */
function reportCellTextRun(
  rc: RenderContext, row: number, col: number, text: string,
  ltrX: number, y: number, width: number, height: number,
  mirrorX: (x: number, width: number) => number,
): void {
  if (!text || !rc.textRuns) return;
  const owned = col >= rc.textRunPane.first && col <= rc.textRunPane.last;
  const runs = owned ? rc.textRuns.owned : rc.textRuns.foreign;
  const key = `${row}:${col}`;
  if (runs.has(key)) return;
  runs.set(key, {
    sheetName: rc.worksheet.name, cellRef: formatA1(row, col), text,
    x: mirrorX(owned ? ltrX : ltrX + rc.textRunPane.ownerShiftX, width), y, width, height, row, col,
  });
}

/** Where a paint path draws a number's text against the clip of its cell. */
interface NumberClip {
  /** The horizontal anchor, and the clip's extent from it (across it, when
   *  centred). */
  align: 'left' | 'right' | 'center';
  width: number;
  /** The clip's extent for a value painted as runs (symbolRichRuns), where
   *  that path anchors it elsewhere. */
  runsWidth?: number;
  /** The clip's height and the vertical alignment lines are stacked by. */
  height: number;
  alignV: string;
  /** The width a wrapped value breaks its lines at. */
  wrapWidth: number;
  /** The off-screen-anchor pre-pass of a merge: it draws rotated and
   *  shrink-to-fit text as plain horizontal text, a hard line break of a
   *  plain value as one line, and a super/subscript cell font at full size. */
  prePass: boolean;
  /** The base direction the main loop paints a plain value in (§18.8.1
   *  readingOrder); the pre-pass leaves the context's direction. */
  rtl?: (text: string) => boolean;
  /** The width a distributed plain value is spread to with letter spacing
   *  (§18.18.40), which its wrapped lines are broken under. */
  spreadWidth?: number;
  dpr: number;
  font: CellFont;
  cs: number;
  cjkFallback?: CjkLang;
}

/** The baseline shift a super/subscript font is painted with (§18.4.14),
 *  relative to its base size. */
function vertAlignShift(font: CellFont, cs: number): number {
  const basePx = vMetricPx(font.size, cs);
  return font.vertAlign === 'superscript' ? -Math.round(basePx * 0.35)
    : font.vertAlign === 'subscript' ? Math.round(basePx * 0.10) : 0;
}

/** The ink of one drawn line from the left end and the top of its line box
 *  (`left > right`: blank), with its advance and the box height it stacks by.
 *  `literal`: the line holds no part of the number (FormattedCell.roles). */
interface LineInk { text: string; advance: number; left: number; right: number; top: number; bottom: number; height: number; literal?: boolean }

/** {@link LineInk} of `line` in the current font and direction, measured
 *  from the glyph bounds: side bearings and blank space show nothing a clip
 *  could cut, so the advance alone would reject text that shows whole. A
 *  canvas without glyph bounds reads the advance and the em box. `shift`
 *  moves the line down. Expects `textAlign` left and `textBaseline` top. */
function textInk(ctx: CanvasRenderingContext2D, line: string, emPx: number, height: number, shift = 0): LineInk {
  const text = line.trim();
  const metrics = ctx.measureText(text);
  const advance = text === line ? metrics.width : ctx.measureText(line).width;
  const lead = line.trimStart() === line ? 0 : advance - ctx.measureText(line.trimStart()).width;
  // Blank space at the end of the text leads it visually in a right-to-left line.
  const before = ctx.direction === 'rtl' ? advance - lead - metrics.width : lead;
  return {
    text, advance, height,
    left: text ? before - (metrics.actualBoundingBoxLeft ?? 0) : Infinity,
    right: text ? before + (metrics.actualBoundingBoxRight ?? metrics.width) : -Infinity,
    top: shift - (metrics.actualBoundingBoxAscent ?? 0),
    bottom: shift + (metrics.actualBoundingBoxDescent ?? emPx),
  };
}

/** {@link LineInk} of a line painted as measured segments (drawResolvedRichLine). */
function segmentsInk(
  ctx: CanvasRenderingContext2D, segs: readonly RichSeg[], height: number, cs: number, cjkFallback?: CjkLang,
): LineInk {
  const line: LineInk = { text: '', advance: 0, left: Infinity, right: -Infinity, top: Infinity, bottom: -Infinity, height };
  for (const seg of segs) {
    const drawFont = vertAlignDrawFont(seg.font);
    ctx.font = buildFont(ctx, drawFont, cs, cjkFallback, seg.text);
    const ink = textInk(ctx, seg.text, vMetricPx(drawFont.size, cs), height, vertAlignShift(seg.font, cs));
    if (ink.text) {
      line.left = Math.min(line.left, line.advance + ink.left);
      line.right = Math.max(line.right, line.advance + ink.right);
      line.top = Math.min(line.top, ink.top);
      line.bottom = Math.max(line.bottom, ink.bottom);
    }
    line.text += seg.text;
    line.advance += seg.width;
  }
  return line;
}

/** The lines `text` is drawn in on the path of `clip`, broken and measured
 *  with the helpers that path paints with: drawWrappedRichText /
 *  drawWrappedPlainText for a wrapped value, drawNonWrapRichText for a value
 *  painted as runs (only a symbol-encoded face does that to a number), else
 *  the plain path of the main loop or of the pre-pass. */
function numberLines(
  ctx: CanvasRenderingContext2D, text: string, wrapText: boolean, symbolFace: boolean, clip: NumberClip,
): { lines: LineInk[]; asRuns: boolean; plain: boolean; source: string } {
  const { font, cs, cjkFallback } = clip;
  const painted = symbolFace || wrapText || font.vertAlign ? cellSymbolPaint(ctx, font, text, cs, cjkFallback) : undefined;
  const runs = painted?.runs as Run[] | undefined;
  if (runs) {
    const lines = wrapText
      ? layoutRichTextLines(ctx, runs, font, cs, clip.wrapWidth, cjkFallback)
        .map((line) => segmentsInk(ctx, line.segments, vMetricPx(line.maxFontSize, cs, 1.2), cs, cjkFallback))
      : (runs.some((run) => run.text.includes('\n')) ? richHardBreakLineMetrics(runs, font, cs) : [{ runs, heightPx: 0 }])
        .map((line) => segmentsInk(ctx, richRunSegments(ctx, line.runs, font, cs, cjkFallback), line.heightPx, cs, cjkFallback));
    return { lines, asRuns: !wrapText, plain: false, source: runs.map((run) => run.text).join('') };
  }
  // The main loop draws an unwrapped super/subscript cell font reduced and
  // shifted (§18.4.14).
  const reduced = !!painted?.font.vertAlign && !wrapText && !clip.prePass;
  const drawFont = painted && (reduced ? vertAlignDrawFont(painted.font) : painted.font);
  if (painted && drawFont) ctx.font = buildFont(ctx, drawFont, cs, cjkFallback, painted.text);
  const paintText = painted?.text ?? text;
  if (clip.rtl) ctx.direction = clip.rtl(paintText) ? 'rtl' : 'ltr';
  if (clip.spreadWidth !== undefined) {
    const spare = clip.spreadWidth - ctx.measureText(paintText).width;
    ctx.letterSpacing = `${spare > 0 ? spare / Math.max(1, [...text].length - 1) : 0}px`;
  }
  const emPx = vMetricPx((drawFont ?? font).size, cs);
  const shift = reduced ? vertAlignShift(font, cs) : 0;
  const lines = wrapText ? wrapTextLines(ctx, paintText, clip.wrapWidth) : clip.prePass ? [paintText] : paintText.split('\n');
  return { lines: lines.map((line) => textInk(ctx, line, emPx, vMetricPx(font.size, cs, 1.2), shift)), asRuns: false, plain: true, source: paintText };
}

/** Lays the token roles of `source` (FormattedCell.roles; absent: no literal
 *  in it) over the lines cut from it, which keep its order with only blank
 *  space between them. A line of literals alone is marked. With `narrow`, a
 *  line that holds both keeps the ink of its number alone: the clip cuts a
 *  label as it cuts text, and only a cut number shows another value. Returns
 *  false where that ink is not known: the roles do not lie over the painted
 *  text (a symbol face converts it), the line is drawn as runs, or it holds
 *  a right-to-left character or a bidi control, which place its number
 *  where only a bidi run analysis could tell. */
const BIDI_CONTROL = /[\u200E\u202A-\u202E\u2066-\u2069]/u;
function markLiteralLines(
  ctx: CanvasRenderingContext2D, lines: LineInk[], source: string, roles: string | undefined, plain: boolean,
  narrow: NumberClip['align'] | undefined,
): boolean {
  if (!roles) return true;
  if (roles.length !== source.length) return false;
  let cursor = 0;
  for (const line of lines) {
    const at = source.indexOf(line.text, cursor);
    if (at < 0) return false;
    cursor = at + line.text.length;
    const span = roles.slice(at, cursor);
    line.literal = !span.includes('n');
    if (!narrow || line.literal || !span.includes('l')) continue;
    if (!plain || hasStrongRtl(line.text) || BIDI_CONTROL.test(line.text)) return false;
    const first = span.indexOf('n');
    const whole = ctx.measureText(line.text);
    const part = ctx.measureText(line.text.slice(first, span.lastIndexOf('n') + 1));
    const inkLeft = part.actualBoundingBoxLeft ?? 0, inkRight = part.actualBoundingBoxRight ?? part.width;
    // Bidi reordering places the number anywhere in a right-to-left line:
    // it is taken where the anchor shows the most of it.
    const rtl = ctx.direction === 'rtl';
    const x = rtl
      ? inkLeft + (narrow === 'left' ? 0 : (line.advance - inkLeft - inkRight) / (narrow === 'center' ? 2 : 1))
      : line.left + (whole.actualBoundingBoxLeft ?? 0) + (first ? ctx.measureText(line.text.slice(0, first)).width : 0);
    const y = line.top + (whole.actualBoundingBoxAscent ?? 0);
    line.left = rtl ? x - inkLeft : Math.max(line.left, x - inkLeft);
    line.right = rtl ? x + inkRight : Math.min(line.right, x + inkRight);
    line.top = Math.max(line.top, y - (part.actualBoundingBoxAscent ?? 0));
    line.bottom = Math.min(line.bottom, y + (part.actualBoundingBoxDescent ?? Infinity));
  }
  return true;
}

/** Whether the lines show whole in `clip`. Each must hold its ink within the
 *  clip's extent from the anchor, to the device pixel: an outline less than
 *  half a device pixel over the edge loses no pixel. Of several stacked
 *  lines, one that carries a part of the number must also keep the middle of
 *  its ink inside the clip's height: a row too short for the block hides
 *  whole lines of it, which shows another number, while a shaved edge does
 *  not. A line of literals alone is not checked: no part of the number is on
 *  it, and the clip cuts a label as it cuts text. */
function linesShow(lines: readonly LineInk[], clipWidth: number, clip: NumberClip): boolean {
  const total = lines.reduce((sum, line) => sum + line.height, 0);
  const paddingY = 2;
  const halfPixel = 0.5 / clip.dpr;
  let y = clip.alignV === 'top' ? paddingY
    : clip.alignV === 'center' ? (clip.height - total) / 2 : clip.height - total - paddingY;
  for (const line of lines) {
    // Ink that crosses an edge is hidden once its middle is within half a
    // device pixel of that edge: a thin stroke snaps to one pixel row.
    const top = y + line.top, bottom = y + line.bottom, middle = (top + bottom) / 2;
    const hidden = (top < 0 && middle < halfPixel) || (bottom > clip.height && middle > clip.height - halfPixel);
    if (line.left <= line.right && !line.literal) {
      // From the anchor to the far ink edge, against the clip's extent on that side.
      const reach = clip.align === 'left' ? line.right : clip.align === 'right' ? line.advance - line.left
        : Math.max(line.advance / 2 - line.left, line.right - line.advance / 2);
      if (reach > (clip.align === 'center' ? clipWidth / 2 : clipWidth) + halfPixel) return false;
      if (lines.length > 1 && hidden) return false;
    }
    y += line.height;
  }
  return true;
}

/** Shortens a General number to the column's text area (§18.3.1.13, less
 *  `reservedW` for indent or an icon-set icon), measured in the cell's current
 *  `ctx.font` (§18.8.30, issue #2179; see {@link fitGeneralNumber}). Every other
 *  number format keeps its text there, as do shrink-to-fit cells (they scale
 *  instead), rotated or stacked text (no horizontal width to fit) and wrapped
 *  cells (the text their automatic row height was measured with).
 *
 *  The resulting text is then checked once against `clip`, line by line as
 *  its path draws it (issue #2592). Text that shows whole is returned
 *  untouched, so the paint of every number that fits is unchanged. Only a
 *  number the clip would cut, where a lost digit or sign would show another
 *  number, is refitted (see {@link refitClippedNumber}): a section of
 *  literals alone is left to the clip, like text. Text the main loop scales,
 *  rotates or stacks is never cut this way and is not checked. */
function fitNumberToCell(
  ctx: CanvasRenderingContext2D,
  cell: Cell,
  formatted: FormattedCell,
  xf: CellXf,
  cellW: number,
  reservedW: number,
  symbolMeasure: ((text: string) => number) | undefined,
  regionalFormat: string | undefined,
  clip: NumberClip,
): FormattedCell {
  const measure = symbolMeasure ?? ((text: string) => ctx.measureText(text).width);
  const ownLayout = !!(xf.shrinkToFit || xf.textRotation);
  if (ownLayout && !clip.prePass) return formatted;
  const availableW = cellW - reservedW - COLUMN_TEXT_PADDING_PX;
  const fitted = ownLayout || xf.wrapText ? formatted
    : fitGeneralNumber(cell, formatted, (text) => measure(text) <= availableW, regionalFormat);
  if (cell.value.type !== 'number' || fitted.fill || fitted.literal) return fitted;
  const shows = (text: string, roles?: string, narrow = false): boolean => {
    const { font, textAlign, textBaseline, direction } = ctx;
    ctx.textAlign = 'left';
    ctx.textBaseline = 'top';
    const { lines, asRuns, plain, source } = numberLines(ctx, text, !!xf.wrapText, !!symbolMeasure, clip);
    const known = markLiteralLines(ctx, lines, source, roles, plain, narrow ? clip.align : undefined);
    ctx.font = font;
    ctx.textAlign = textAlign;
    ctx.textBaseline = textBaseline;
    ctx.direction = direction;
    if (clip.spreadWidth !== undefined) ctx.letterSpacing = '0px';
    // Without the roles of its lines the text is left to the clip, as text is.
    return !known || linesShow(lines, asRuns ? clip.runsWidth ?? clip.width : clip.width, clip);
  };
  return shows(fitted.text, fitted.roles, true) ? fitted : refitClippedNumber(cell, fitted, shows, regionalFormat);
}

/** How a candidate cell text (a General number shortening) is measured: in
 *  the context's current font, or, for a symbol-encoded face, in its painted
 *  form and font (symbol-paint.ts). */
function cellTextMeasure(
  ctx: CanvasRenderingContext2D, font: CellFont, cs: number, cjkFallback?: CjkLang,
): ((text: string) => number) | undefined {
  return isSymbolFontFamily(cachedThemeCellFont(font, themeCellFontByContext.get(ctx)).family)
    ? (text) => measureCellText(ctx, font, text, cs, cjkFallback) : undefined;
}

/** Invalid date/time display follows Excel's hash fill (issue #1710).
 * Formatting APIs expose only '#'; painting repeats it in the visible cell
 * width. Bound the allocation by the target canvas, including huge/offscreen
 * merges, and keep the marker horizontal even for wrapped/rotated cells.
 */
function drawHashFill(
  ctx: CanvasRenderingContext2D,
  cx: number, cy: number, cellW: number, cellH: number,
  alignV: string, font: CellFont, cs: number, cjkFallback?: CjkLang,
): void {
  const padding = 3;
  const left = Math.max(0, cx) + padding;
  const available = Math.min(cx + cellW, ctx.canvas.width) - padding - left;
  if (available <= 0) return;
  // The marker is text in the cell font like any value (symbol-paint.ts).
  const painted = cellSymbolPaint(ctx, font, '#', cs, cjkFallback);
  if (painted.font !== font) ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);
  const hashWidth = ctx.measureText(painted.text).width;
  const count = hashWidth > 0 ? Math.max(1, Math.floor(available / hashWidth)) : 1;
  ctx.textAlign = 'left';
  const { baseline, textY } = singleLineVerticalAnchor({
    alignH: 'left', alignV, cx, cy, cellW, cellH,
    leftPad: padding, paddingX: padding, paddingY: 2,
  });
  ctx.textBaseline = baseline;
  ctx.fillText(painted.paint('#'.repeat(count)), left, textY);
}

/**
 * Draw rich text (mixed-font runs, ECMA-376 §18.4.4 r) in a NON-wrapped cell.
 * A break-free value is one alignV-anchored line ({@link drawSingleLineRichText});
 * a value with a hard break is laid out as multiple lines
 * ({@link drawMultiLineRichText}).
 *
 * §18.8.1 (CT_CellAlignment @wrapText) governs only soft-wrapping; it says
 * nothing about hard breaks. Rendering a literal LF (Alt+Enter, preserved in the
 * run text via §18.4.12 t @xml:space) as a line break even when wrapText is off
 * is undocumented Excel runtime behavior — matched here for parity with the
 * plain-text non-wrap path and the wrap rich-text path (#585).
 */
export function drawNonWrapRichText(
  ctx: CanvasRenderingContext2D,
  runs: Run[],
  baseFont: CellFont,
  geom: RichCellGeom,
  cs: number,
  dpr: number,
  opts: { fontColor?: string | null; readingOrder?: number } = {},
  cjkFallback?: CjkLang,
): void {
  if (runs.some((r) => r.text.includes('\n'))) {
    drawMultiLineRichText(ctx, runs, baseFont, geom, cs, dpr, opts, cjkFallback);
  } else {
    drawSingleLineRichText(ctx, runs, baseFont, geom, cs, dpr, opts, cjkFallback);
  }
}

/** Lay out and draw a plain wrap-enabled cell value. A value that does not
 *  actually wrap remains a single line and uses the ordinary cell-height
 *  anchor; only two or more produced lines use the design line-box block. This
 *  helper is shared by visible cells and off-screen merged anchors so scrolling
 *  cannot select a different vertical-placement algorithm. */
export function drawWrappedPlainText(
  ctx: CanvasRenderingContext2D,
  text: string,
  textX: number,
  font: CellFont,
  geom: RichCellGeom,
  cs: number,
): void {
  const { alignV, cy, cellH, leftPad, paddingX, paddingY } = geom;
  const available = geom.cellW - leftPad - paddingX;
  // Wrap and paint with the same resolved Canvas face. A fixed-height cell
  // may clip lines when a substitute is wider, as it would with any wider
  // installed face; narrowing glyphs to an unrelated font's advances makes
  // the substitute itself look distorted and can conceal overflow.
  const lines = wrapTextLines(ctx, text, available);
  if (lines.length === 1) {
    const { baseline, textY } = singleLineVerticalAnchor(geom);
    ctx.textBaseline = baseline;
    ctx.fillText(lines[0], textX, textY);
    return;
  }

  const lineH = vMetricPx(font.size, cs, 1.2);
  const totalTextH = lines.length * lineH;
  let startY: number;
  if (alignV === 'top') startY = cy + paddingY;
  else if (alignV === 'center') startY = cy + (cellH - totalTextH) / 2;
  else startY = cy + cellH - totalTextH - paddingY;
  ctx.textBaseline = 'top';
  for (let li = 0; li < lines.length; li++) {
    ctx.fillText(lines[li], textX, startY + li * lineH);
  }
}

/**
 * Lay out and draw WRAP-mode rich text (mixed-font runs, §18.8.1 wrapText on).
 * `layoutRichTextLines` soft-wraps at word / CJK boundaries (and hard breaks),
 * and each resulting line is painted by the shared {@link drawResolvedRichLine}
 * (super/subscript §18.4.14, underline/strike, bidi).
 *
 * Base direction (§18.8.1 readingOrder) is resolved PER LF-delimited paragraph,
 * not once for the whole cell: a soft wrap continues the same bidi paragraph (its
 * display lines share a direction), but a hard break (Alt+Enter LF) starts a new
 * paragraph that, under Context reading order (0/absent), resolves its OWN base
 * direction from its OWN first strong character (UAX#9 P1–P3). Explicit LTR/RTL
 * (1/2) is cell-wide, so only Context varies between paragraphs. Each line carries
 * its paragraph index ({@link RichLine.para}) to pick the matching direction.
 *
 * Drives both the in-viewport draw path and the off-screen-anchor merge pre-pass
 * so a merged wrapped cell renders identically regardless of anchor visibility.
 */
export function drawWrappedRichText(
  ctx: CanvasRenderingContext2D,
  runs: Run[],
  baseFont: CellFont,
  geom: RichCellGeom,
  cs: number,
  dpr: number,
  opts: { fontColor?: string | null; readingOrder?: number } = {},
  cjkFallback?: CjkLang,
): void {
  const { alignH, alignV, cx, cy, cellW, cellH, leftPad, paddingX, paddingY } = geom;
  const rLines = layoutRichTextLines(ctx, runs, baseFont, cs, cellW - leftPad - paddingX, cjkFallback);
  // layoutRichTextLines preserves leading, trailing, and consecutive hard-break
  // regions, so exactly one produced line also proves there was no hard break.
  if (rLines.length === 1) {
    const { baseline, textY } = singleLineVerticalAnchor(geom);
    drawRichSegments(ctx, rLines[0].segments, geom, cs, dpr, opts, textY, baseline, cjkFallback);
    return;
  }
  const totalH = rLines.reduce((s, l) => s + vMetricPx(l.maxFontSize, cs, 1.2), 0);
  let yy: number;
  if (alignV === 'top') yy = cy + paddingY;
  else if (alignV === 'center') yy = cy + (cellH - totalH) / 2;
  else yy = cy + cellH - totalH - paddingY;
  // Resolve the bidi base direction for each LF-delimited paragraph from its own
  // text (Context = first-strong; explicit 1/2 = cell-wide). `line.para` indexes
  // this, so soft-wrapped lines share their paragraph's direction while a hard
  // break gets its own. `resolveCellBidi` gates each so pure-LTR paragraphs keep
  // the exact pre-bidi path — the same gate the non-wrap path uses per line.
  const paraTexts = runs.map((r) => r.text).join('').split('\n');
  const paraBidi = paraTexts.map((t) => resolveCellBidi(opts.readingOrder, t));
  for (const line of rLines) {
    const totalW = line.segments.reduce((s, seg) => s + seg.width, 0);
    let xx: number;
    if (alignH === 'right') xx = cx + cellW - paddingX - totalW;
    else if (alignH === 'center') xx = cx + cellW / 2 - totalW / 2;
    else xx = cx + leftPad;
    const { needBidi, baseRtl } = paraBidi[line.para];
    drawResolvedRichLine(ctx, line.segments, xx, yy, 'top', cs, dpr, { fontColor: opts.fontColor, needBidi, baseRtl }, cjkFallback);
    yy += vMetricPx(line.maxFontSize, cs, 1.2);
  }
}

/**
 * Stacked text (`textRotation="255"`, §18.8.1) of a value painted as runs
 * (symbolRichRuns): one slot per authored code point, each painted in its
 * run's font and colour, its height the compact 1.1 em slot of that font
 * (as the plain stacked path and stackedRunsHeight), with the same UAX #50
 * orientation as the plain stacked path.
 */
function drawStackedRichRuns(
  ctx: CanvasRenderingContext2D, runs: readonly Run[], baseFont: CellFont,
  centerX: number, cy: number, cellH: number, alignV: string, paddingY: number,
  cs: number, fontColor: string | null | undefined, cjkFallback?: CjkLang,
): void {
  const slots = paintedSlots(runs, baseFont);
  const totalH = stackedRunsHeight(slots, cs);
  let charY = alignV === 'top' ? cy + paddingY
    : alignV === 'center' ? cy + (cellH - totalH) / 2
    : cy + cellH - totalH - paddingY;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'top';
  let current: CellFont | undefined;
  for (const { text: ch, font } of slots) {
    if (font !== current) {
      current = font;
      ctx.font = buildFont(ctx, font, cs, cjkFallback, ch);
      const color = fontColor ?? font.color;
      ctx.fillStyle = color ? hexToRgba(color) : '#000000';
    }
    const charH = vMetricPx(font.size, cs, 1.1);
    const cp = ch.codePointAt(0) ?? 0;
    const vertCapable = verticalTrLongMark(cp) && verticalVertGlyphReachable(ctx, cp);
    drawStackedVerticalChar(ctx, ch, centerX, charY, charH, vertCapable,
      (value, x, y) => ctx.fillText(value, x, y));
    charY += charH;
  }
}

/** Total height of stacked slots, each the 1.1 em slot of its own font. */
function stackedRunsHeight(slots: readonly { font: CellFont }[], cs: number): number {
  return slots.reduce((sum, slot) => sum + vMetricPx(slot.font.size, cs, 1.1), 0);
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

interface TextRunBuffer {
  /** Runs reported by the pane that owns the cell, in paint order. */
  owned: Map<string, XlsxTextRunInfo>;
  /** Runs painted only as cross-pane overflow so far. */
  foreign: Map<string, XlsxTextRunInfo>;
}

interface RenderContext {
  regionalFormat: string;
  worksheet: Worksheet;
  styles: Styles;
  cellMap: Map<string, Cell>;
  mergeAnchorMap: Map<string, { totalW: number; totalH: number; right: number; bottom: number }>;
  mergeSkipSet: Set<string>;
  cfContext: CfContext;
  colWidths: number[];
  rowHeights: number[];
  colAxis: GridAxisGeometry;
  rowAxis: GridAxisGeometry;
  frozenColWidths: number[];
  frozenRowHeights: number[];
  frozenW: number;
  frozenH: number;
  startRow: number;
  startCol: number;
  cs: number;
  dpr: number;
  autoFilterCells: Set<string>;
  hyperlinkMap: Map<string, string>;
  /** row:col keys for cells that carry a comment; renderer draws a small
   *  red triangle in the top-right corner (ECMA-376 §18.7.3 commentList). */
  commentCells: Set<string>;
  /** row:col → table-style overlay (bold header, banded rows, borders). */
  structuredStyleMap: Map<string, StructuredCellFormat>;
  /** row:col → render-ready SparklineModel for cells that host an
   *  `x14:sparkline`. Built once at viewport start by flattening the
   *  parser's SparklineGroup + per-cell Sparkline pair. */
  sparklineMap: Map<string, SparklineModel>;
  /** Off-screen cells whose unwrapped text reaches this viewport through empty
   *  neighbours. These anchors bypass the ordinary cell-rectangle cull so the
   *  existing overflow clip can paint the still-visible portion of the text. */
  overflowTextAnchors: Set<string>;
  /** Text-run reporting for this pane. Each pane paints the sheet in its own
   *  coordinates, so a value can also be painted as overflow into the other
   *  pane across the freeze line. `first..last` is the inclusive logical
   *  column range this pane owns; `ownerShiftX` converts this pane's un-mirrored
   *  canvas x into the owning pane's for any other column. */
  textRunPane: { first: number; last: number; ownerShiftX: number };
  /** Per-frame `onTextRun` buffer shared by all panes, so every painted value
   *  is reported once with its owning pane's cell geometry. */
  textRuns?: TextRunBuffer;
  /** This pane's first viewport column, before any overflow overscan. */
  firstViewportCol: number;
  /** Last column a `centerContinuous` selection (§18.18.40) may span in this
   *  pane. The frozen pane keeps its selections inside its own band whatever
   *  overflow overscan another row adds to its column list. */
  selectionLastCol: number;
  /** Max Digit Width resolved for the workbook's default font, `<fonts>[0]`
   *  (ECMA-376 §18.3.1.13). Used by `colWidthToPx` to convert character-
   *  unit column widths into pixels. */
  mdw: number;
  /** Sheet-level right-to-left grid mirror (ECMA-376 §18.3.1.87
   *  `<sheetView rightToLeft>`). When true the whole grid is mirrored:
   *  column A sits at the right edge, columns flow right-to-left, and the
   *  row-number header strip sits on the right of the canvas. Implemented
   *  by remapping each cell's canvas x to `canvasW - cx - cellW` (mirror
   *  about the cell-area band) — glyphs themselves are NOT flipped, and
   *  cell-level left/right alignment stays physical (Excel behavior). */
  rtl: boolean;
  /** Logical canvas width (device-independent px). Needed by the RTL
   *  mirror; identical to the value the top-level render fn computes. */
  canvasW: number;
  threeD?: ChartThreeDRenderer;
  regionMap?: ChartRegionMapRenderer;
}

// ────────────────────────────────────────────────────────────────
// Icon Set drawing
// ────────────────────────────────────────────────────────────────
const ICON_COLORS_3 = ['#FF0000', '#FFFF00', '#00B050'];
const ICON_COLORS_4 = ['#FF0000', '#FF6600', '#FFFF00', '#00B050'];
const ICON_COLORS_5 = ['#FF0000', '#FF6600', '#FFFF00', '#92D050', '#00B050'];

function drawCfIcon(ctx: CanvasRenderingContext2D, name: string, index: number, x: number, y: number, sz: number): void {
  if (name === 'NoIcons') return;
  const safeName = name || '3TrafficLights1';
  const nIcons = parseInt(safeName[0]) || 3;
  const palette = nIcons === 5 ? ICON_COLORS_5 : nIcons === 4 ? ICON_COLORS_4 : ICON_COLORS_3;
  const color = palette[Math.max(0, Math.min(index, palette.length - 1))];
  ctx.save();
  ctx.fillStyle = color;
  if (safeName.includes('Arrow')) {
    const half = sz / 2;
    ctx.beginPath();
    if (index === nIcons - 1) {
      ctx.moveTo(x + half, y); ctx.lineTo(x + sz, y + sz); ctx.lineTo(x, y + sz);
    } else if (index === 0) {
      ctx.moveTo(x, y); ctx.lineTo(x + sz, y); ctx.lineTo(x + half, y + sz);
    } else {
      ctx.moveTo(x, y + sz * 0.3); ctx.lineTo(x + sz, y + half); ctx.lineTo(x, y + sz * 0.7);
    }
    ctx.closePath();
    ctx.fill();
  } else if (safeName === '3Signs' && index < 2) {
    // ECMA-376 §18.18.42 3Signs: Excel draws a red diamond, a yellow
    // triangle and a green circle (observed in Excel's PDF output).
    ctx.beginPath();
    if (index === 0) {
      ctx.moveTo(x + sz / 2, y); ctx.lineTo(x + sz, y + sz / 2);
      ctx.lineTo(x + sz / 2, y + sz); ctx.lineTo(x, y + sz / 2);
    } else {
      ctx.moveTo(x + sz / 2, y); ctx.lineTo(x + sz, y + sz); ctx.lineTo(x, y + sz);
    }
    ctx.closePath();
    ctx.fill();
  } else if (safeName.includes('Flag')) {
    ctx.beginPath();
    ctx.moveTo(x, y); ctx.lineTo(x + sz, y); ctx.lineTo(x, y + sz);
    ctx.closePath();
    ctx.fill();
  } else {
    ctx.beginPath();
    ctx.arc(x + sz / 2, y + sz / 2, sz / 2, 0, Math.PI * 2);
    ctx.fill();
  }
  ctx.restore();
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

  const { styles, cellMap, mergeAnchorMap, mergeSkipSet, cfContext, cs, dpr } = rc;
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
    const ltrACx = aCx;
    aCx = mirrorX(aCx, cW);
    const key = `${aRow}:${aCol}`;
    const cell = rc.cellMap.get(key);
    const { font, fill, border, xf } = resolveXf(
      styles, effectiveCellStyleIndex(rc.worksheet, cell, aCol),
    );
    const cf = evaluateCf(cell, aRow, aCol, cfContext, styles.dxfs ?? []);
    const effectiveFill = cf.fill ?? fill;
    // Same layers as the main path's merged anchor: the Table / PivotTable
    // style fill under the cell's own fill, and its font beneath CF.
    const styleFormat = rc.structuredStyleMap.get(key);

    if (!paintCellPatternFill(ctx, effectiveFill, aCx, aCy, cW, cH) && styleFormat?.fill) {
      paintCellPatternFill(ctx, styleFormat.fill, aCx, aCy, cW, cH);
    }
    if (cf.dataBar && cf.dataBar.ratio > 0) {
      const bInset = 2;
      const bW = Math.max(0, (cW - bInset * 2) * cf.dataBar.ratio);
      fillDataBar(ctx, cf.dataBar.color, aCx + bInset, aCy + bInset, bW, cH - bInset * 2, cf.dataBar.gradient);
    }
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

    const fontForDraw = layeredCellFont(font, cf, styleFormat);
    ctx.font = buildFont(ctx, fontForDraw, cs, cjkFallback, unfitted.text);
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
    const alignH = xf.alignH ?? generalHorizontalAlignment(cell.value.type);
    const alignV = xf.alignV ?? 'bottom';
    // Indent: ECMA-376 §18.8.1 alignment@indent — one level indents by 3
    // character widths (MDW) of the workbook's normal-style font.
    const indentPx = xf.indent ? Math.round(xf.indent * 3 * rc.mdw) : 0;
    const leftPad = paddingX + (alignH === 'left' || !xf.alignH ? indentPx : 0);
    // A General number shortens to the merged width (issue #2179) exactly as
    // in the main loop, icon-set reservation included, so the value does not
    // change when the anchor scrolls out of view.
    const iconReserve = cf.iconSet ? Math.max(8, Math.round(Math.min(cW, cH) * 0.55)) + 4 : 0;
    // The anchors and clip this pre-pass draws the value with (below).
    const formatted = fitNumberToCell(ctx, cell, unfitted, xf, cW, leftPad - paddingX + iconReserve,
      cellTextMeasure(ctx, fontForDraw, cs, cjkFallback), rc.regionalFormat,
      {
        ...(alignH === 'right' ? { align: 'right', width: cW - paddingX }
          : alignH === 'center' ? { align: 'center', width: cW }
          : { align: 'left', width: cW - leftPad }),
        height: cH, alignV, wrapWidth: cW - leftPad - paddingX, prePass: true, dpr, font: fontForDraw, cs, cjkFallback,
      });
    const text = formatted.text;
    // The value as it paints (symbol-encoded faces, symbol-paint.ts).
    const painted = cellSymbolPaint(ctx, fontForDraw, text, cs, cjkFallback);
    if (painted.font !== fontForDraw) ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);

    ctx.save();
    ctx.beginPath();
    ctx.rect(aCx, aCy, cW, cH);
    ctx.clip();

    if (formatted.fill) {
      drawHashFill(ctx, aCx, aCy, cW, cH, alignV, fontForDraw, cs, cjkFallback);
      ctx.restore();
      // The hashes of a refitted number stand for its formatted text, as in
      // the main loop.
      if (!unfitted.fill) reportCellTextRun(rc, aRow, aCol, text, ltrACx, aCy, cW, cH, mirrorX);
      continue;
    }

    let textX: number;
    if (alignH === 'right') { textX = aCx + cW - paddingX; ctx.textAlign = 'right'; }
    else if (alignH === 'center') { textX = aCx + cW / 2; ctx.textAlign = 'center'; }
    else { textX = aCx + leftPad; ctx.textAlign = 'left'; }

    // Text layout mirrors the main loop's merged-anchor path (see the
    // `xf.wrapText` branches below): wrapped cells split into lines via
    // wrapTextLines / layoutRichTextLines and flow vertically per alignV.
    // Using the same code keeps the off-screen-anchor pre-pass and the
    // in-viewport-anchor path identical, so a merged cell renders the same
    // text whether or not its top-left anchor cell is scrolled out of view.
    // Rich runs take the table style's font color by the measured run rule
    // (richRunsWithTableColor); runs without <rPr> through the base font.
    const tableRunColor = tableRunFontColor(styleFormat, xf);
    const rawRuns = cell.value.type === 'text' ? cell.value.runs : undefined;
    const richBaseFont = tableRunColor != null ? { ...fontForDraw, color: tableRunColor } : fontForDraw;
    const colouredRuns = rawRuns && richRunsWithTableColor(rawRuns, tableRunColor);
    // A plain value in two faces paints as runs (symbolRichRuns), as in the
    // main loop.
    const symbolRuns = symbolRichRuns(ctx, colouredRuns, richBaseFont, cs, cjkFallback, painted);
    const runBase = symbolRuns && !colouredRuns?.length
      ? { ...fontForDraw, color: textColor, underline: fontForDraw.underline || !!hyperlinkUrl } : richBaseFont;
    const runs = symbolRuns ?? colouredRuns;
    const hasRichText = runs && runs.length > 0;

    if (xf.wrapText && hasRichText) {
      // Same helper as the in-viewport wrap path so an off-screen-anchored merge
      // renders identical wrapped rich text — per-run fonts, super/subscript,
      // underline/strike, and bidi (previously this pre-pass drew only plain
      // per-segment fonts).
      drawWrappedRichText(
        ctx, runs, runBase,
        { alignH, alignV, cx: aCx, cy: aCy, cellW: cW, cellH: cH, leftPad, paddingX, paddingY },
        cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
      );
    } else if (xf.wrapText) {
      drawWrappedPlainText(
        ctx,
        painted.text,
        textX,
        painted.font,
        { alignH, alignV, cx: aCx, cy: aCy, cellW: cW, cellH: cH, leftPad, paddingX, paddingY },
        cs,
      );
    } else if (hasRichText) {
      // Non-wrap rich text — same helper as the in-viewport path so an
      // off-screen-anchored merge renders identical per-run text (single line, or
      // multiple lines on a hard break) instead of joined base-font text.
      drawNonWrapRichText(
        ctx, runs, runBase,
        { alignH, alignV, cx: aCx, cy: aCy, cellW: cW, cellH: cH, leftPad, paddingX, paddingY },
        cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
      );
    } else {
      const { baseline, textY } = singleLineVerticalAnchor({
        alignH, alignV, cx: aCx, cy: aCy, cellW: cW, cellH: cH, leftPad, paddingX, paddingY,
      });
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
      const cf = evaluateCf(cell, rowIndex, colIndex, cfContext, styles.dxfs ?? []);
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

      // DataBar (drawn inside the cell, left-anchored). Excel 2010+ renders
      // these with a horizontal gradient by default.
      if (cf.dataBar && cf.dataBar.ratio > 0) {
        const barInset = 2;
        const barW = Math.max(0, (cellW - barInset * 2) * cf.dataBar.ratio);
        fillDataBar(ctx, cf.dataBar.color, cx + barInset, cy + barInset, barW, cellH - barInset * 2, cf.dataBar.gradient);
      }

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
      const aboveCell = cellMap.get(`${rowIndex - 1}:${colIndex}`);
      const aboveBottom = aboveCell
        ? resolveXf(
            styles, effectiveCellStyleIndex(rc.worksheet, aboveCell, colIndex),
          ).border.bottom
        : null;
      if (aboveBottom?.style && (ri === 0 || mergedBorder.top?.style)) {
        mergedBorder = { ...mergedBorder, top: pickStrongerEdge(mergedBorder.top, aboveBottom) };
      }
      if (!suppressLeftGridCol.has(ci)) {
        // Skip when the left edge was deliberately suppressed for a
        // centerContinuous run (ECMA-376 §18.18.40) — otherwise the
        // neighbour's xf.right re-introduces the internal vertical we just hid.
        const leftCell = cellMap.get(`${rowIndex}:${colIndex - 1}`);
        const leftRight = leftCell
          ? resolveXf(
              styles, effectiveCellStyleIndex(rc.worksheet, leftCell, colIndex - 1),
            ).border.right
          : null;
        if (leftRight?.style && (leftCulled || mergedBorder.left?.style)) {
          mergedBorder = { ...mergedBorder, left: pickStrongerEdge(mergedBorder.left, leftRight) };
        }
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

      textTasks.push(() => {
      // CF is the top layer: a matched rule's toggle, on or off, overrides
      // the cell, table and PivotTable formatting beneath it (CfResult).
      const fontForDraw = layeredCellFont(font, cf, styleFormat);
      ctx.font = buildFont(ctx, fontForDraw, cs, cjkFallback, unfitted.text);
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
      const alignH = xf.alignH ?? generalHorizontalAlignment(cell.value.type);
      const alignV = xf.alignV ?? 'bottom';
      // Indent: ECMA-376 §18.8.1 alignment@indent — one level indents by 3
      // character widths (MDW) of the workbook's normal-style font.
      const indentPx = xf.indent ? Math.round(xf.indent * 3 * rc.mdw) : 0;
      // IconSet: reserve space on the left for the icon
      const iconSz = cf.iconSet ? Math.max(8, Math.round(Math.min(cellW, cellH) * 0.55)) : 0;
      const iconPad = iconSz > 0 ? iconSz + 4 : 0;
      const leftPad = paddingX + (alignH === 'left' || !xf.alignH ? indentPx : 0) + iconPad;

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
      // The anchors and clip a number is drawn with below (a number never
      // spills into its neighbours).
      const spreadsFromLeft = alignH === 'distributed'
        || (alignH === 'justify' && !xf.wrapText && !unfitted.text.includes('\n'));
      const formatted = fitNumberToCell(
        ctx, cell, unfitted, xf,
        alignH === 'centerContinuous' ? centerContinuousW : cellW, leftPad - paddingX,
        cellTextMeasure(ctx, fontForDraw, cs, cjkFallback),
        rc.regionalFormat,
        {
          ...(alignH === 'right' ? { align: 'right', width: cellW - paddingX }
            : alignH === 'center' ? { align: 'center', width: cellW }
            : alignH === 'centerContinuous' ? { align: 'center', width: centerContinuousW }
            // Runs spread from the left padding, the plain path from the inset.
            : { align: 'left', width: cellW - (spreadsFromLeft ? paddingX : leftPad), runsWidth: cellW - leftPad }),
          height: cellH, alignV, wrapWidth: cellW - leftPad - paddingX, prePass: false,
          rtl: (value) => cellBaseRtl(xf.readingOrder, value),
          spreadWidth: spreadsFromLeft ? Math.max(1, cellW - paddingX * 2) : undefined,
          dpr, font: fontForDraw, cs, cjkFallback,
        },
      );
      const text = formatted.text;
      // The value as it paints: every measurement below and every paint use
      // this one form and font (symbol-encoded faces, symbol-paint.ts).
      const painted = cellSymbolPaint(ctx, fontForDraw, text, cs, cjkFallback);
      const paintFont = painted.font;
      const paintText = painted.text;
      if (paintFont !== fontForDraw) ctx.font = buildFont(ctx, paintFont, cs, cjkFallback, paintText);
      // Rich runs take the table style's font color by the measured run rule
      // (richRunsWithTableColor), in their painted form; runs in a
      // symbol-encoded face are measured run by run (symbolRichRuns).
      const tableRunColor = tableRunFontColor(styleFormat, xf);
      const rawRuns = cell.value.type === 'text' ? cell.value.runs : undefined;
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
      // that don't fit are rendered as "####" (they never spill). Cells
      // containing hard line breaks render multi-line in place, so they don't
      // overflow either. centerContinuous overflows symmetrically across the
      // selection range — text stays centered on the original range, but the
      // clip rect extends into adjacent empty cells when the text is wider.
      const hasHardBreak = text.includes('\n');
      if (!mergeInfo && !xf.wrapText && !xf.textRotation && !isNumeric && !hasHardBreak) {
        const textW = valueWidth();
        const isCenterCont = alignH === 'centerContinuous';
        const textPx = isCenterCont ? textW + paddingX * 2 : textW + leftPad + paddingX;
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
      if (alignH === 'distributed' || (alignH === 'justify' && !xf.wrapText && !hasHardBreak)) {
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
        textX = cx + cellW - paddingX;
        textAlign = 'right';
      } else if (alignH === 'center') {
        textX = cx + cellW / 2;
        textAlign = 'center';
      } else if (alignH === 'centerContinuous') {
        // Center on the original selection range; drawX/drawW already covers
        // the range (and any overflow extension into empty neighbours).
        textX = centerContinuousX + centerContinuousW / 2;
        textAlign = 'center';
      } else if (alignH === 'distributed' || (alignH === 'justify' && !xf.wrapText && !hasHardBreak)) {
        // Distribute characters evenly: first hugs left edge, last hugs right.
        textX = cx + paddingX;
        textAlign = 'left';
      } else {
        textX = cx + leftPad;
        textAlign = 'left';
      }

      const rotation = xf.textRotation ?? 0;
      const isStacked = rotation === 255;
      const isRotated = rotation > 0 && rotation !== 255;

      // Draw icon set icon (before text clip block)
      if (cf.iconSet && iconSz > 0) {
        ctx.save();
        ctx.beginPath();
        ctx.rect(cx, cy, cellW, cellH);
        ctx.clip();
        drawCfIcon(ctx, cf.iconSet.name, cf.iconSet.index, cx + 2, cy + (cellH - iconSz) / 2, iconSz);
        ctx.restore();
      }

      ctx.save();
      ctx.beginPath();
      ctx.rect(drawX, cy, drawW, cellH);
      ctx.clip();

      if (formatted.fill) {
        drawHashFill(ctx, cx, cy, cellW, cellH, alignV, fontForDraw, cs, cjkFallback);
        ctx.restore();
        // A number too wide for its cell still reports its formatted value.
        if (!unfitted.fill) reportTextRun();
        return;
      }

      // Stacked text (textRotation=255): draw each character on its own line
      if (isStacked) {
        const charH = vMetricPx(font.size, cs, 1.1);
        // One stacked slot per CODE POINT (the draw loop iterates code points), so
        // an astral character reserves one slot, keeping center/bottom anchoring
        // correct (issue #790 codex review, finding 3).
        const stackedCount = [...text].length;
        if (symbolRuns) {
          drawStackedRichRuns(ctx, symbolRuns, runBase, cx + cellW / 2, cy, cellH, alignV,
            paddingY, cs, cf.fontColor, cjkFallback);
          ctx.restore();
          return;
        }
        const totalH = stackedCount * charH;
        let charY = alignV === 'top' ? cy + paddingY
          : alignV === 'center' ? cy + (cellH - totalH) / 2
          : cy + cellH - totalH - paddingY;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'top';
        const paintStacked = (value: string, x: number, y: number) =>
          ctx.fillText(value, x, y);
        for (const authored of text) {
          // UAX#50 per-glyph orientation (issue #790): CJK/Latin stay upright,
          // 、。 substitute their vertical form, fullwidth brackets substitute
          // their U+FE3x form, and ー rotates 90° to a vertical bar. One slot
          // per authored code point, painted in its painted form.
          const ch = painted.paint(authored);
          const cp = ch.codePointAt(0) ?? 0;
          const vertCapable =
            verticalTrLongMark(cp) && verticalVertGlyphReachable(ctx, cp);
          drawStackedVerticalChar(ctx, ch, cx + cellW / 2, charY, charH, vertCapable, paintStacked);
          charY += charH;
        }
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

      // shrinkToFit: scale context horizontally if text is wider than cell
      if (xf.shrinkToFit) {
        const textW = valueWidth();
        const availW = cellW - leftPad - paddingX;
        if (textW > availW && textW > 0) {
          const scale = availW / textW;
          const pivotX = alignH === 'right' ? cx + cellW - paddingX
            : alignH === 'center' ? cx + cellW / 2
            : cx + leftPad;
          ctx.transform(scale, 0, 0, 1, pivotX * (1 - scale), 0);
        }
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
        ? { alignH: 'center', alignV, cx: centerContinuousX, cy, cellW: centerContinuousW, cellH, leftPad, paddingX, paddingY }
        : { alignH, alignV, cx, cy, cellW, cellH, leftPad, paddingX, paddingY };

      if (xf.wrapText && richRuns) {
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
          { alignH, alignV, cx, cy, cellW, cellH, leftPad, paddingX, paddingY },
          cs,
        );
      } else if (richRuns) {
        // Non-wrap rich text: per-run fonts, honoring hard breaks (Alt+Enter LF;
        // ECMA-376 §18.8.1 — Excel renders breaks even with wrapText off). The
        // shared helper draws a break-free value as a single alignV-anchored line
        // and a value with breaks as multiple lines, keeping this in-viewport
        // path and the off-screen-anchor pre-pass identical.
        drawNonWrapRichText(
          ctx, richRuns, runBase,
          runGeom,
          cs, dpr, { fontColor: cf.fontColor, readingOrder: xf.readingOrder }, cjkFallback
        );
      } else {
        // ECMA-376 §18.4.14 vertAlign / ST_VerticalAlignRun §22.9.2.17 —
        // cell-level super/subscript: render the glyphs at ~65% size, shifted
        // off the baseline so the cell still reads at the right vertical band.
        // §18.4.14 mandates the size reduction; the exact ratio/offset is
        // implementation-defined (ratios match Office's visual output).
        const cellVertAlign = paintFont.vertAlign;
        const baseSizePxOrig = vMetricPx(font.size, cs);
        let vaYShift = 0;
        if (cellVertAlign === 'superscript') vaYShift = -Math.round(baseSizePxOrig * 0.35);
        else if (cellVertAlign === 'subscript') vaYShift = Math.round(baseSizePxOrig * 0.10);
        const drawFont: CellFont = cellVertAlign
          ? { ...paintFont, size: paintFont.size * 0.65 }
          : paintFont;
        if (cellVertAlign) {
          ctx.font = buildFont(ctx, drawFont, cs, cjkFallback, paintText);
        }

        // Measure once for both underline and strike
        let overlayMetrics: TextMetrics | null = null;
        const measureOverlay = () => overlayMetrics ??= ctx.measureText(paintText);
        const overlayX = () => {
          const tW = Math.min(measureOverlay().width, drawW - leftPad - paddingX);
          return {
            x: alignH === 'right' ? cx + cellW - paddingX - tW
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
        // Hard line breaks (\n from Alt+Enter) render as multiple lines even
        // when wrapText is false — this matches Excel's behavior.
        if (paintText.includes('\n')) {
          const lines = paintText.split('\n');
          const lineH = vMetricPx(font.size, cs, 1.2);
          const totalTextH = lines.length * lineH;
          let startY: number;
          if (alignV === 'top') { startY = cy + paddingY; ctx.textBaseline = 'top'; }
          else if (alignV === 'center') { startY = cy + (cellH - totalTextH) / 2; ctx.textBaseline = 'top'; }
          else { startY = cy + cellH - totalTextH - paddingY; ctx.textBaseline = 'top'; }
          for (let li = 0; li < lines.length; li++) {
            ctx.fillText(lines[li], textX, startY + li * lineH + vaYShift);
          }
        } else {
          const { baseline, textY } = singleLineVerticalAnchor({
            alignH, alignV, cx, cy, cellW, cellH, leftPad, paddingX, paddingY,
          });
          ctx.textBaseline = baseline;
          ctx.fillText(painted.paint(drawText), textX, textY + vaYShift);
        }
      }

      // ECMA-376 §18.4.6 / §18.4.3 furigana: when the cell opts in (`ph="1"`)
      // and its String Item carries phonetic runs, stamp the reading across the
      // top of the cell over the base glyphs. Drawn inside the cell clip (so an
      // over-tall reading clips like Excel) and skipped for stacked/rotated
      // text (which return early above) and hard-break multi-line values
      // (furigana over wrapped lines is not a shape Excel produces for
      // phonetic cells). `baseLeftX` follows where the base text is drawn:
      // left/general anchors at the text start; center/right shift by the
      // measured base width.
      const phRuns = cell.value.type === 'text' ? cell.value.phoneticRuns : undefined;
      if (cell.showPhonetic && phRuns && phRuns.length > 0 && !text.includes('\n')) {
        const baseFontStr = buildFont(ctx, paintFont, cs, cjkFallback, paintText);
        const baseTextW = symbolSegments ? valueWidth() : measureInFont(ctx, paintText, baseFontStr);
        let baseLeftX: number;
        if (alignH === 'right') baseLeftX = cx + cellW - paddingX - baseTextW;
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

      function reportTextRun(): void {
        reportCellTextRun(rc, rowIndex, colIndex, text, ltrCx, cy, cellW, cellH, mirrorX);
      }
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
    cfContext: compileCf(worksheet, cellMap),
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

/** The Table style font color rich-text runs take (`richRunsWithTableColor`),
 *  unless the cell's font color is its own formatting (`ownFontColor`,
 *  resolved by the parser against the Normal style): Excel draws that color
 *  over the table style's. The run rule was measured for Tables only. */
function tableRunFontColor(format: StructuredCellFormat | undefined, xf: CellXf): string | null {
  if (xf.ownFontColor || !format?.fontColorFromTable) return null;
  return format.fontColorAuto ? AUTOMATIC_FONT_COLOR : format.fontColor ?? null;
}

/** The automatic font color (ECMA-376 §18.3.1.15 auto), the system window
 *  text color, which Excel draws black. */
const AUTOMATIC_FONT_COLOR = '#000000';

/** The table or PivotTable style font color for a cell, or null when the
 *  cell's font color is its own formatting. Measured in Excel for both: a
 *  PivotTable cell given Automatic, RGB black or red keeps that color, while
 *  one given the theme "Black, Text 1" (authored like Normal) shows the
 *  PivotTable style's color. */
function styleFontColor(
  format: StructuredCellFormat | undefined,
  xf: CellXf,
): string | null {
  if (xf.ownFontColor) return null;
  return format?.fontColorAuto ? AUTOMATIC_FONT_COLOR : format?.fontColor ?? null;
}

/** Rich-text runs as Excel draws them under a table style font color
 *  (measured): a run whose <rPr> color is confirmed to be authored like the
 *  Normal style's (`normalColor`) takes the table color; any other run with
 *  <rPr> keeps its own color (automatic when it has none). Runs without <rPr>
 *  take the base font, whose color the caller sets to the table color.
 *  `tableColor` null (no table color, or the cell's font color is its own)
 *  leaves the runs unchanged. */
function richRunsWithTableColor(runs: Run[], tableColor: string | null): Run[] {
  if (tableColor == null) return runs;
  return runs.map((run) => (run.font?.normalColor
    ? { ...run, font: { ...run.font, color: tableColor } }
    : run));
}

/** The cell font with its bold/italic/underline/strike composed from every
 *  formatting layer: cell style, table style and PivotTable style beneath,
 *  and conditional formatting on top, whose defined toggle (on or off) wins
 *  (CfResult). Matches the main paint path. */
function layeredCellFont(
  base: CellFont,
  cf: CfResult,
  styleFormat: StructuredCellFormat | undefined,
): CellFont {
  const bold = cf.fontBold ?? (base.bold || !!styleFormat?.bold);
  const italic = cf.fontItalic ?? (base.italic || !!styleFormat?.italic);
  const underline = cf.fontUnderline ?? (base.underline || !!styleFormat?.underline);
  const strike = cf.fontStrike ?? (base.strike || !!styleFormat?.strike);
  return bold === base.bold && italic === base.italic &&
    underline === base.underline && strike === base.strike
    ? base
    : { ...base, bold, italic, underline, strike };
}

function richHardBreakLineMetrics(
  runs: Run[],
  baseFont: CellFont,
  cs: number,
): Array<{ runs: Run[]; heightPx: number }> {
  const lineRuns: Run[][] = [[]];
  for (const run of runs) {
    const parts = run.text.split('\n');
    for (let index = 0; index < parts.length; index++) {
      if (index > 0) lineRuns.push([]);
      if (parts[index] !== '') lineRuns[lineRuns.length - 1].push({ ...run, text: parts[index] });
    }
  }

  let lastTextPt = baseFont.size;
  return lineRuns.map((line) => {
    if (line.length === 0) {
      return {
        runs: line,
        heightPx: vMetricPx(lastTextPt || DEFAULT_FONT_SIZE, cs, 1.2),
      };
    }
    let maxPt = 0;
    for (const run of line) {
      const font = applyRunFont(baseFont, run);
      if (font.size > maxPt) {
        maxPt = font.size;
      }
      lastTextPt = font.size;
    }
    return {
      runs: line,
      heightPx: vMetricPx(maxPt, cs, 1.2),
    };
  });
}

function requiredAutoCellHeightPx(
  ctx: CanvasRenderingContext2D,
  cell: Cell,
  text: string,
  font: CellFont,
  xf: CellXf,
  cellWidthPx: number,
  mdw: number,
  iconSet: CfResult['iconSet'],
  currentRowHeightPx: number,
  cjkFallback?: CjkLang,
): number {
  const paddingX = 3;
  const paddingY = 2;
  const alignH = xf.alignH ?? generalHorizontalAlignment(cell.value.type);
  const indentPx = xf.indent ? Math.round(xf.indent * 3 * mdw) : 0;
  // Keep the wrapping width identical to paint: icon-set cells reserve their
  // current icon square plus 4px. The icon itself scales with the row height,
  // so the row solver below iterates this monotonic dependency to a fixed point.
  const iconSize = iconSet
    ? Math.max(8, Math.round(Math.min(cellWidthPx, currentRowHeightPx) * 0.55))
    : 0;
  const iconPad = iconSize > 0 ? iconSize + 4 : 0;
  const leftPad = paddingX + (alignH === 'left' || !xf.alignH ? indentPx : 0) + iconPad;
  const availableWidth = Math.max(1, cellWidthPx - leftPad - paddingX);
  const rawRuns = cell.value.type === 'text' ? cell.value.runs : undefined;
  const rotation = xf.textRotation ?? 0;
  // Measured exactly as paint measures: the painted form and font of the
  // value and of each rich run (symbol-paint.ts).
  const painted = cellSymbolPaint(ctx, font, text, 1, cjkFallback);
  const symbolRuns = symbolRichRuns(ctx, rawRuns, font, 1, cjkFallback, painted);
  const runs = symbolRuns ?? rawRuns;

  ctx.font = buildFont(ctx, painted.font, 1, cjkFallback, painted.text);
  if (rotation === 255) {
    // Paint deliberately uses the compact 1.1 slot without a document-family
    // design-line floor for stacked glyphs; auto-fit must use the same metric
    // (per run for a value painted as runs, drawStackedRichRuns).
    if (symbolRuns) return stackedRunsHeight(paintedSlots(symbolRuns, font), 1) + paddingY * 2;
    return [...text].length * vMetricPx(font.size, 1, 1.1) + paddingY * 2;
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
  if (xf.wrapText && runs?.length) {
    lineHeights = layoutRichTextLines(ctx, runs, font, 1, availableWidth, cjkFallback)
      .map((line) => vMetricPx(line.maxFontSize, 1, 1.2));
  } else if (xf.wrapText) {
    ctx.font = buildFont(ctx, painted.font, 1, cjkFallback, painted.text);
    const lineHeight = vMetricPx(font.size, 1, 1.2);
    lineHeights = wrapTextLines(ctx, painted.text, availableWidth).map(() => lineHeight);
  } else if (runs?.length) {
    lineHeights = richHardBreakLineMetrics(runs, font, 1).map((line) => line.heightPx);
  } else {
    const lineCount = Math.max(1, text.split('\n').length);
    const lineHeight = vMetricPx(font.size, 1, 1.2);
    lineHeights = Array.from({ length: lineCount }, () => lineHeight);
  }

  const textHeight = lineHeights.reduce((sum, height) => sum + height, 0);
  // One ordinary 11pt line fits Excel's 15pt default row: its design line box
  // plus the bottom inset is exactly 20 CSS px. Multi-line blocks need both
  // top and bottom insets because they use the wrapped top-baseline painter.
  return textHeight + (lineHeights.length > 1 ? paddingY * 2 : paddingY);
}

function cellCanGrowAutomaticRow(
  cell: Cell,
  font: CellFont,
  xf: CellXf,
  defaultFontLineHeightPx: number,
): boolean {
  if (xf.wrapText || (xf.textRotation ?? 0) > 0) return true;
  if (cell.value.type === 'text') {
    if (cell.value.text.includes('\n')) return true;
    for (const run of cell.value.runs ?? []) {
      const runFont = applyRunFont(font, run);
      if (vMetricPx(runFont.size, 1, 1.2) > defaultFontLineHeightPx) {
        return true;
      }
    }
  }
  // Excel's authored/default row height already accommodates a Normal-style
  // single line. Comparing that design line box with the rounded CSS-pixel row
  // height can spuriously grow every ordinary row by one pixel (for example a
  // 14.25pt default row rounds to 19px while Calibri 11pt plus cell inset is
  // 20px). Only a font whose design line box exceeds the workbook Normal font
  // can make an otherwise unwrapped, single-line cell eligible for auto-fit.
  return vMetricPx(font.size, 1, 1.2) > defaultFontLineHeightPx;
}

/**
 * Resolve Excel's display-time row auto-fit for rows that omit `row@ht`.
 *
 * ECMA-376 Part 1 §18.3.1.73 defines `customHeight` only as the fact that a row
 * was manually sized and defines `ht` as the point height; it does not specify
 * an auto-fit formula. Office behavior therefore supplies the limited
 * compatibility contract here: explicit/hidden heights and a manually set
 * sheet default win, merged cells do not drive auto-fit, and unmerged cells use
 * the exact same Canvas wrapping, rich-run line metrics, font fallback, and
 * rotation geometry as cell paint. The sheet-default distinction was verified
 * with an Office boundary workbook that varied only sheetFormatPr@customHeight.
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
  if (worksheet.defaultRowHeightCustom === true) {
    autoRowHeightState.set(worksheet, { derived: new Map() });
    return false;
  }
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
  const { cfContext, mergeAnchorSet, mergeSkipSet, structuredStyleMap } =
    getSheetRenderCache(worksheet, styles);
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
      let requiredPx = defaultHeightPx;
      const iconMeasurements: Array<{
        cell: Cell;
        text: string;
        font: CellFont;
        xf: CellXf;
        cellWidthPx: number;
        iconSet: CfResult['iconSet'];
      }> = [];
      for (const cell of row.cells) {
        const key = `${row.index}:${cell.col}`;
        if (
          cell.value.type === 'empty' ||
          mergeAnchorSet.has(key) ||
          mergeSkipSet.has(key)
        ) continue;
        const { font, xf } = resolveXf(styles, cell.styleIndex ?? 0);
        // The common spreadsheet case (ordinary unwrapped default-font cells)
        // cannot exceed the default row. Avoid number formatting, CF lookup,
        // and Canvas measurement for those cells so one-time auto-fit remains
        // O(cells) with a small constant even on a dense virtualized sheet.
        if (!cellCanGrowAutomaticRow(cell, font, xf, defaultFontLineHeightPx)) continue;
        // A whole-sheet sweep: each cell gets a fresh CF pass, so the cached
        // height uses the same CF result a viewport paint of the cell does.
        beginCfPass(cfContext);
        const cf = evaluateCf(cell, row.index, cell.col, cfContext, styles.dxfs ?? []);
        const measuredFont = layeredCellFont(font, cf, structuredStyleMap.get(key));
        const formatted = formatCellValueWithColor(cell, styles, cf.numFmt, worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), regionalFormat);
        const text = formatted.text;
        if (!text || (text === '0' && worksheet.showZeros === false)) continue;
        const cellWidthPx = geometry.col.sizeOf(cell.col);
        requiredPx = Math.max(requiredPx, requiredAutoCellHeightPx(
          ctx,
          cell,
          text,
          measuredFont,
          xf,
          cellWidthPx,
          geometry.maximumDigitWidth,
          cf.iconSet,
          Math.ceil(requiredPx), cjkFallback
        ));
        if (cf.iconSet) {
          iconMeasurements.push({ cell, text, font: measuredFont, xf, cellWidthPx, iconSet: cf.iconSet });
        }
      }
      // Icon size depends on the final row height used by paint. Re-evaluate
      // icon-bearing cells until their reserved width and row height agree.
      // The relation is monotonic and saturates once the icon reaches the cell
      // width. The hard bound prevents malformed input from creating an
      // unbounded loop; the final conservative pass uses that saturated width.
      let converged = iconMeasurements.length === 0;
      for (let iteration = 0; !converged && iteration < 32; iteration++) {
        // Paint receives the integer CSS-pixel row size reconstructed from the
        // derived point height. Resolve every icon against that same candidate,
        // not the pre-rounded floating measurement, or a 0.1px difference can
        // cross the icon's round() boundary and add an unmeasured wrap line.
        const candidateHeightPx = Math.ceil(requiredPx);
        let nextRequiredPx = requiredPx;
        for (const measurement of iconMeasurements) {
          nextRequiredPx = Math.max(nextRequiredPx, requiredAutoCellHeightPx(
            ctx,
            measurement.cell,
            measurement.text,
            measurement.font,
            measurement.xf,
            measurement.cellWidthPx,
            geometry.maximumDigitWidth,
            measurement.iconSet,
            candidateHeightPx, cjkFallback
          ));
        }
        requiredPx = nextRequiredPx;
        converged = Math.ceil(requiredPx) === candidateHeightPx;
      }
      if (!converged) {
        for (const measurement of iconMeasurements) {
          requiredPx = Math.max(requiredPx, requiredAutoCellHeightPx(
            ctx,
            measurement.cell,
            measurement.text,
            measurement.font,
            measurement.xf,
            measurement.cellWidthPx,
            geometry.maximumDigitWidth,
            measurement.iconSet,
            measurement.cellWidthPx, cjkFallback
          ));
        }
      }
      const roundedPx = Math.ceil(requiredPx);
      if (roundedPx > defaultHeightPx) {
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
  cfContext: CfContext,
  structuredStyleMap: Map<string, StructuredCellFormat>,
  mergeAnchorMap: Map<string, { totalW: number; totalH: number; right: number; bottom: number }>,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  rowIndices: readonly number[],
  visibleStartCol: number,
  visibleEndCol: number,
  cs: number,
  mdw: number,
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
    const cf = evaluateCf(cell, row, col, cfContext, styles.dxfs ?? []);
    const formatted = formatCellValueWithColor(cell, styles, cf.numFmt, worksheet.date1904, numFmtIndex ??= indexStyleNumFmts(styles.numFmts), regionalFormat);
    const text = formatted.text;
    if (
      !text ||
      (text === '0' && worksheet.showZeros === false) ||
      cell.value.type === 'number' ||
      xf.wrapText ||
      !!xf.textRotation ||
      text.includes('\n')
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
    const indentPx = xf.indent ? Math.round(xf.indent * 3 * mdw) : 0;
    const cellW = colAxis.sizeOf(col);
    const cellH = rowAxis.sizeOf(row);
    const iconSize = cf.iconSet ? Math.max(8, Math.round(Math.min(cellW, cellH) * 0.55)) : 0;
    const iconPad = iconSize > 0 ? iconSize + 4 : 0;
    const leftPad = paddingX + (alignH === 'left' || !xf.alignH ? indentPx : 0) + iconPad;
    const symbolRuns = symbolRichRuns(ctx, cell.value.type === 'text' ? cell.value.runs : undefined,
      effectiveFont, cs, cjkFallback, painted);
    const textPx = (symbolRuns
      ? richRunSegments(ctx, symbolRuns, effectiveFont, cs, cjkFallback).reduce((sum, seg) => sum + seg.width, 0)
      : ctx.measureText(painted.text).width) + leftPad + paddingX;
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
    cfContext,
    structuredStyleMap,
    mergeAnchorMap,
    colAxis,
    rowAxis,
    overflowRows,
    visibleStartCol,
    visibleEndCol,
    cs,
    mdw,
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
      cfContext,
      structuredStyleMap,
      mergeAnchorMap,
      colAxis,
      rowAxis,
      overflowRows,
      1,
      freezeCols,
      cs,
      mdw,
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
    worksheet, styles, cellMap, mergeAnchorMap, mergeSkipSet, cfContext,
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
  renderAnchoredDrawings(
    ctx, worksheet, colAxis, rowAxis, opts.loadedImages, cs,
    startRow, startCol, scrollOffsetX, scrollOffsetY,
    scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH,
    worksheet.rightToLeft === true, canvasW, opts.threeD, opts.regionMap, opts.chartEx, cjkFallback, regionalFormat
  );

  // ── Anchored slicers (Office 2010+ pivot/table filter buttons) ──
  if (!chartSheet && worksheet.slicers && worksheet.slicers.length > 0) {
    renderSlicers(
      ctx, worksheet, colAxis, rowAxis, cs,
      startRow, startCol,
      scrollOffsetX, scrollOffsetY,
      scrollAreaX, scrollAreaY,
      scrollAreaW, scrollAreaH,
      worksheet.rightToLeft === true, canvasW, cjkFallback,
    );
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
    if (drawing.kind === 'image') {
      renderImages(
        ctx, ws, colAxis, rowAxis, loadedImages as Map<string, CanvasImageSource | null>, cs,
        startRow, startCol, scrollOffsetX, scrollOffsetY,
        scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH, rtl, canvasW,
        [drawing.anchor],
      );
    } else if (drawing.kind === 'shape') {
      renderShapeGroups(
        ctx, ws, colAxis, rowAxis, cs,
        startRow, startCol, scrollOffsetX, scrollOffsetY,
        scrollAreaX, scrollAreaY, scrollAreaW, scrollAreaH,
        loadedImages, rtl, canvasW,
        [drawing.anchor], cjkFallback, drawing.shape,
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
    if (bounds.x + bounds.width < clipX || bounds.x > clipX + scrollAreaW) continue;
    if (bounds.y + bounds.height < scrollAreaY || bounds.y > scrollAreaY + scrollAreaH) continue;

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

function renderShapeGroups(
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
  loadedImages: Map<string, CanvasImageSource | null> | undefined,
  rtl: boolean,
  canvasW: number,
  anchors: readonly ShapeAnchor[] = ws.shapeGroups ?? [],
  cjkFallback?: CjkLang,
  // Paint only this leaf of the (single) anchor. The anchor itself must stay
  // the worksheet's own object: retained initial sizes are keyed by identity.
  onlyShape?: ShapeInfo,
): void {
  if (scrollAreaW <= 0 || scrollAreaH <= 0) return;
  if (anchors.length === 0) return;

  const scrollOriginSheetX = sheetXForCol(colAxis, startCol);
  const scrollOriginSheetY = sheetYForRow(rowAxis, startRow);

  ctx.save();
  ctx.beginPath();
  const clipX = sheetAnchoredRectX(scrollAreaX, scrollAreaW, canvasW, rtl);
  ctx.rect(clipX, scrollAreaY, scrollAreaW, scrollAreaH);
  ctx.clip();

  for (const anchor of anchors) {
    // Same resolver as renderImages. Normalized child transforms below are
    // raw and only scale into this rectangle.
    const { x: x1, y: y1, width: w, height: h } = resolveWorksheetAnchorRect(
      ws, anchor, colAxis, rowAxis, cs,
    );
    // A box without area along one edge is a horizontal or vertical line
    // (its stroke is all there is to draw); one without any extent, or with
    // a negative one, is nothing.
    if (!(w >= 0 && h >= 0 && (w > 0 || h > 0))) continue;

    const logicalCanvasX = scrollAreaX + (x1 - scrollOriginSheetX) - scrollOffsetX;
    const canvasX = sheetAnchoredRectX(logicalCanvasX, w, canvasW, rtl);
    const canvasY = scrollAreaY + (y1 - scrollOriginSheetY) - scrollOffsetY;

    // A picture leaf with a CT_Blip chain may paint an effect outset beyond
    // the group rectangle; such groups are not culled by that rectangle.
    const shapes = onlyShape ? [onlyShape] : anchor.shapes;
    const effectLeaf = shapes.some(shape => shape.geom?.type === 'image' && blipEffectsMayExtendCoverage(shape.geom.blipEffects ?? []));
    if (!effectLeaf && (canvasX + w < clipX || canvasX > clipX + scrollAreaW)) continue;
    if (!effectLeaf && (canvasY + h < scrollAreaY || canvasY > scrollAreaY + scrollAreaH)) continue;

    for (const shape of shapes) {
      const sx = canvasX + shape.x * w;
      const sy = canvasY + shape.y * h;
      const sw = shape.w * w;
      const sh = shape.h * h;
      if (!(sw >= 0 && sh >= 0 && (sw > 0 || sh > 0))) continue;
      // Only a stroked line (preset or custom geometry) is drawn without area.
      if ((sw === 0 || sh === 0)
        && !((shape.geom?.type === 'preset' || shape.geom?.type === 'custom') && shape.strokeColor && shape.strokeWidth > 0)) continue;
      drawShape(ctx, shape, sx, sy, sw, sh, cs, loadedImages, cjkFallback, anchor);
    }
  }

  ctx.restore();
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
      if (!hitStroke && path.fill !== 'none' && fillShape(ctx, shape, sw, sh, cs, fill)) {
        const overlay = pathFillModeOverlay(path.fill);
        if (overlay) {
          ctx.fillStyle = overlay;
          ctx.fill();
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
  if (!hitStroke && shape.text) {
    const stacked = shape.text.vert === 'wordArtVert' || shape.text.vert === 'wordArtVertRtl';
    if (stacked && (shape.flipH || shape.flipV)) {
      // Issue #1668 Excel controls: WordArt stays readable under flipH;
      // flipV turns its unmirrored frame 180 degrees. Cancel the shape mirror
      // first, keeping the authored rotation and physical text insets.
      ctx.save();
      ctx.translate(sw / 2, sh / 2);
      ctx.scale(shape.flipH ? -1 : 1, shape.flipV ? -1 : 1);
      if (shape.flipV) ctx.rotate(Math.PI);
      ctx.translate(-sw / 2, -sh / 2);
      drawShapeText(ctx, shape.text, sw, sh, cs, cjkFallback);
      ctx.restore();
    } else {
      drawShapeText(ctx, shape.text, sw, sh, cs, cjkFallback);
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
  for (const r of uncached) {
    if (mathRenders.has(r.nodes)) continue;
    try {
      const out = await math.mathMLToSvg(mathToMathML(r.nodes, r.display));
      const raster = await rasterizeMathSvg(out, '#000000');
      mathRenders.set(r.nodes, {
        raster,
        widthEm: out.widthEm,
        ascentEm: out.ascentEm,
        descentEm: out.descentEm,
        tinted: new Map(),
      });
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
    drawShapeText(ctx, { ...txt, ...insets, vert: 'horz' }, sh, sw, cs, cjkFallback, upright,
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
  const innerH = rect.height;
  if (innerW <= 0 || innerH <= 0) return;

  // Font string + px size for a text run (math runs have no run-level font).
  /** The CSS family list of a run: its face with the fallbacks for the
   *  scripts of `text` (the run's own text unless a caller supplies the
   *  fallback context it paints in). */
  const textFamily = (run: ShapeTextRunPiece, text: string | XlsxTextCoverage = run.text): string => run.symbolUnicode
    ? contextScoped(ctx, SYMBOL_UNICODE_FAMILIES)
    : contextScoped(ctx, fontStackFor(run.fontFace, cjkFallback, text,
      contextSubstitutions(ctx), contextRegularAlias(ctx, run.fontFace)));
  const textFont = (run: ShapeTextRunPiece, fontScale = 1, family = textFamily(run)): { font: string; px: number } => {
    const size = run.size > 0 ? run.size : DEFAULT_FONT_SIZE;
    const px = size * PT_TO_PX * cs * fontScale;
    return { font: `${run.italic ? 'italic ' : ''}${run.bold ? 'bold ' : ''}${px}px ${family}`, px };
  };
  // Every text run in its painted form (symbol-encoded faces): measured,
  // broken and painted, horizontal and stacked alike.
  txt = symbolPaintShapeText(ctx, txt, (run) => textFont(run).font);

  if (txt.vert === 'wordArtVert' || txt.vert === 'wordArtVertRtl') {
    // ECMA-376 §21.1.2.1.3: scale each run's original font size before
    // measuring its stacked cell. An omitted scale means 100%.
    const fontScale = txt.autoFit === 'norm' ? txt.fontScale ?? 1 : 1;
    if (fontScale === 0) return; // A zero font scale has no glyph ink.
    drawShapeStackedText(ctx, txt, txt.vert, rect, PT_TO_PX * cs, (run, text) => {
      const face = isCjkBreakChar(text.codePointAt(0) ?? 0)
        ? run.fontFaceEa ?? run.fontFace : run.fontFace;
      return { ...textFont({ ...run, text, fontFace: face }, fontScale), face };
    }, (run, precedingSizePt) => {
      const render = mathRenders.get(run.nodes);
      // Match horizontal input: optional/failed equations contribute neither
      // ink nor a display break; preparation deliberately leaves them uncached.
      if (!render) return undefined;
      const pxSize = (run.fontSize ?? precedingSizePt) * PT_TO_PX * cs * fontScale;
      const width = render.widthEm * pxSize;
      const height = (render.ascentEm + render.descentEm) * pxSize;
      return { width, height, draw: (x, y) => {
        if (width > 0 && height > 0) ctx.drawImage(cachedTintedMathRaster(render, run.color ?? '#000000'), x, y, width, height);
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
  const paintingFaces = shapePaintingFaces();
  // The line box of `text` painted with a run's style. A symbol piece keeps
  // the line box of its authored run, as converted cell text keeps its cell
  // font's line metrics (symbolPaintShapeText). When the realm cannot judge
  // which faces paint, the authored face's box when it is installed.
  const textLineRatios = (source: ShapeTextRunPiece | undefined, font: string, text: string): ShapeRunLineRatios | undefined => {
    if (!metricBody || !source) return undefined;
    const authored = source.symbolSource ?? source;
    if (!authored.fontFace) return undefined;
    const painting = source.symbolSource
      ? canvasPaintingFaceBox(ctx, textFont(authored as ShapeTextRunPiece).font, authored.text, paintingFaces)
      : canvasPaintingFaceBox(ctx, font, text || ' ', paintingFaces);
    return shapeRunLineRatios(authored, installed, fontBoxProbe, painting);
  };

  // A laid-out segment: measured text or a rasterized equation. `w` is the
  // advance width (px); math also carries baseline-relative ascent/descent.
  type Seg =
    | { kind: 'text'; text: string; font: string; color: string; w: number }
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
    leftInset: number; availW: number; gapBefore: number;
    /** Sized by Excel's metric line box (one alphabetic baseline at `ascent`),
     * not the ordinary 1.2 em box. */
    metric?: boolean;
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
  // The shared DrawingML break phase owns every soft opportunity. Excel keeps
  // the resource resolver, equation raster, line-box policy, and paint here.
  for (const p of txt.paragraphs) {
    const align = p.align || 'l';
    const marLpx = ((p.marL ?? 0) / EMU_PER_PX) * cs;
    const marRpx = ((p.marR ?? 0) / EMU_PER_PX) * cs;
    const firstLineIndent = Math.max(0, ((p.indent ?? 0) / EMU_PER_PX) * cs);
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
    let lastTextPt = 0;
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
      const key = `${index}\u0000${face.symbolUnicode ? 1 : 0}\u0000${face.fontFace ?? ''}`;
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
      if (run.type === 'break') { input.push({ type: 'break' }); return; }
      if (run.type === 'math') {
        const render = mathRenders.get(run.nodes);
        if (!render) return;
        const pxSize = (run.fontSize ?? (lastTextPt || DEFAULT_FONT_SIZE)) * PT_TO_PX * cs;
        const ascent = render.ascentEm * pxSize;
        const descent = render.descentEm * pxSize;
        const style: ShapeStyle = {
          kind: 'math', font: '', color: run.color ?? '#000000', pxSize,
          render, ascent, descent, display: run.display === true,
        };
        input.push({ type: 'object', width: render.widthEm * pxSize, style, payload: style, display: run.display });
        return;
      }
      lastTextPt = run.size > 0 ? run.size : DEFAULT_FONT_SIZE;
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
    const broken = breakDrawingMlText(input, {
      maxWidth: wrap ? paraW : Infinity,
      firstLineIndent,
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
      tabStops: p.tabStops?.map((tab) => ({
        pos: tab.pos / EMU_PER_PX * cs, algn: tab.algn,
      })),
      defaultTabSize: (p.defTabSz ?? 914400) / EMU_PER_PX * cs,
      tabStartPen: (index) => marLpx + (index === 0 ? firstLineIndent : 0),
    });
    // A display equation always closes the pending line first. When nothing
    // is pending (paragraph start, after <a:br>, a line feed or another display
    // equation) that closed line is empty but still reserves one line height.
    // An empty run is already a (blank) line of its own in the break phase.
    const blankBeforeDisplay: boolean[] = [];
    let pending = false;
    for (const item of input) {
      if (item.type === 'break') { pending = false; continue; }
      if (item.type === 'object') {
        if (item.display) { blankBeforeDisplay.push(!pending); pending = false; } else pending = true;
        continue;
      }
      if (item.text === '') { pending = true; continue; }
      item.text.split('\n').forEach((piece, s) => {
        if (s > 0) pending = false;
        if (piece.replace(/\r/gu, '') !== '') pending = true;
      });
    }
    let displayIndex = 0;
    // Empty lines take the nearest preceding text run's size and face.
    const runIndexOf = new Map<ShapeStyle, number>();
    input.forEach((item, idx) => { if (item.type === 'text') runIndexOf.set(item.style, idx); });
    let fallback: ShapeStyle | undefined;
    let fallbackIndex = -1;
    const noteText = (style: ShapeStyle): void => {
      const idx = runIndexOf.get(style) ?? -1;
      if (idx >= fallbackIndex) { fallback = style; fallbackIndex = idx; }
    };
    const emptyLineBox = (): { height: number; ascent: number } => {
      const pxSize = fallback?.pxSize ?? DEFAULT_FONT_SIZE * PT_TO_PX * cs;
      const face = fallback?.face;
      const ratios = fallback ? lineRatios(fallback, ' ') : undefined;
      if (ratios) {
        return {
          height: pxSize * (ratios.ascentRatio + ratios.descentRatio),
          ascent: pxSize * ratios.ascentRatio,
        };
      }
      return {
        height: pxSize * 1.2,
        ascent: measuredAscent(`${pxSize}px ${contextScoped(ctx, fontStackFor(face, undefined, '',
          contextSubstitutions(ctx), contextRegularAlias(ctx, face)))}`, pxSize),
      };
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
    for (const [index, brokenLine] of broken.entries()) {
      const segs: Seg[] = [];
      let naturalHeight = 0;
      let ascent = 0;
      let metricAscent = 0;
      let metricDescent = 0;
      let hasMath = false;
      let displayMath = false;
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
          const mathAscent = style.ascent ?? 0;
          const mathDescent = style.descent ?? 0;
          segs.push({ kind: 'math', render: style.render, color: style.color,
            w: part.width, ascent: mathAscent, descent: mathDescent });
          naturalHeight = Math.max(naturalHeight, mathAscent + mathDescent);
          ascent = Math.max(ascent, mathAscent);
          hasMath = true;
          if (style.display) displayMath = true;
          continue;
        }
        const style = part.style;
        segs.push({ kind: 'text', text: part.text, font: style.font,
          color: style.color, w: part.width });
        naturalHeight = Math.max(naturalHeight, style.pxSize * 1.2);
        ascent = Math.max(ascent, measuredAscent(style.font, style.pxSize));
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
      if (displayMath && blankBeforeDisplay[displayIndex++]) {
        const blank = emptyLineBox();
        lines.push({ segs: [], align, height: lineHeightOf(blank.height), ascent: blank.ascent,
          hasMath: false, leftInset: marLpx, availW: paraW, gapBefore: 0 });
        naturalHeights.push(blank.height);
      }
      // Runs that paint nothing (trimmed or wrapped spaces) still size their line.
      for (const idx of brokenLine.hiddenRuns ?? []) {
        const item = input[idx];
        if (item.type !== 'text') continue;
        naturalHeight = Math.max(naturalHeight, item.style.pxSize * 1.2);
        ascent = Math.max(ascent, measuredAscent(item.style.font, item.style.pxSize));
        // It paints nothing here: the face that paints a space (the first
        // face of its stack) sizes it.
        if (metricBody) addMetric(item.style, ' ');
        noteText(item.style);
      }
      let height: number;
      const metric = metricBody && !ordinaryLine;
      if (metric) {
        // Office shares one baseline across the runs of a line and unions their
        // ascents and descents (#1604 controls: Arial+Meiryo, Arial+MS Gothic,
        // 11+40 pt runs in one line).
        if (metricAscent + metricDescent === 0) {
          const blank = emptyLineBox();
          metricAscent = blank.ascent;
          metricDescent = blank.height - blank.ascent;
        }
        naturalHeight = metricAscent + metricDescent;
        ({ height, ascent } = metricLine(metricAscent, metricDescent));
      } else {
        if (naturalHeight === 0) ({ height: naturalHeight, ascent } = emptyLineBox());
        height = lineHeightOf(naturalHeight);
      }
      // Classify this line by its own equation: an inline equation on a
      // paragraph's first line keeps the first-line indent even when a later
      // equation in the paragraph is display math.
      const isDisplayMath = displayMath;
      lines.push({
        segs, align, height, ascent, hasMath, metric,
        leftInset: isDisplayMath ? marLpx : marLpx + (index === 0 ? firstLineIndent : 0),
        availW: isDisplayMath ? paraW : paraW - (index === 0 ? firstLineIndent : 0),
        gapBefore: 0,
      });
      naturalHeights.push(naturalHeight);
    }
    // §21.1.2.2.10 spcBef / §21.1.2.2.9 spcAft. Excel adds the previous
    // paragraph's spcAft and this paragraph's spcBef (#1604: 12 + 18 pt gave
    // 30 pt), and ignores spcBef on the body's first paragraph. A percentage
    // refers to the natural single-line height of the adjacent line. Each
    // value is first rounded to a whole unit (excelShapeSpacing).
    if (lines.length > firstLineIndex) {
      if (previousParagraph && firstLineIndex > 0) {
        lines[firstLineIndex].gapBefore = drawingMlParagraphSpacing(
          excelShapeSpacing(previousParagraph.spaceAfter), previousParagraph.lastNaturalHeight, PT_TO_PX * cs,
        ) + drawingMlParagraphSpacing(excelShapeSpacing(p.spaceBefore), naturalHeights[firstLineIndex], PT_TO_PX * cs);
      }
      previousParagraph = { spaceAfter: p.spaceAfter, lastNaturalHeight: naturalHeights[lines.length - 1] };
    }
  }

  // Canvas px size of a CSS font string built by textFont.
  const fontPx = (font: string): number => Number(/(\d+(?:\.\d+)?)px/u.exec(font)?.[1] ?? 0);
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
    else ctx.fillText(seg.text, penX, baseline);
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
    const x = drawingMlLineX(line.align, base, line.availW, totalW);
    const paintSegments = line.segs.map((seg) => ({ type: 'object' as const, style: seg, width: seg.w }));

    if (line.hasMath) {
      // A line containing an equation aligns text AND the math raster to a
      // shared alphabetic baseline (= lineTop + ascent), so the equation sits
      // on the same baseline as adjacent text. (Pure-text lines keep the
      // simpler 'middle' baseline below.)
      //
      // For a lone display equation in a top-anchored box (anchor="t", tIns=0),
      // line.ascent === seg.ascent, so `baseline - seg.ascent === lineTop` and
      // the raster is drawn TOP-FLUSH to the box — matching how Excel autofits
      // the box to the equation and top-anchors it (issue #877). Any size
      // residual against the authored spAutoFit box is NOT a downward shift and
      // is NOT fixable here: it is a construct-specific difference between the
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
          ctx.drawImage(img, penX, baseline - seg.ascent, seg.w, seg.ascent + seg.descent);
        }
      });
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
): boolean {
  if (fill.background) {
    ctx.fillStyle = fill.background;
    ctx.fill();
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
  ctx.clip();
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
  paintHatchFill(layerCtx, fill, width, height, cs);
  ctx.save();
  ctx.clip();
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
  ctx.clip();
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
): boolean {
  // The opacity of a hatch or picture fill (colours carry their own alpha).
  const fill = shape.fill;
  const alpha = (fill?.fillType === 'hatch' || fill?.fillType === 'image') && fill.alpha !== undefined
    && Number.isFinite(fill.alpha) ? Math.min(1, Math.max(0, fill.alpha)) : 1;
  if (alpha >= 1) return fillShapeOpaque(ctx, shape, width, height, cs, paint);
  if (fill?.fillType === 'hatch' && paintTranslucentHatchFill(ctx, fill, width, height, cs, alpha)) return true;
  const previous = ctx.globalAlpha;
  ctx.globalAlpha = previous * alpha;
  try {
    return fillShapeOpaque(ctx, shape, width, height, cs, paint);
  } finally {
    ctx.globalAlpha = previous;
  }
}

function fillShapeOpaque(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo,
  width: number, height: number, cs: number,
  paint: ReturnType<typeof resolveSpreadsheetShapeFill>,
): boolean {
  if (shape.fill?.fillType === 'hatch') return paintHatchFill(ctx, shape.fill, width, height, cs);
  if (!paint) return false;
  if (shape.fill?.fillType === 'image' && shape.fill.shift && typeof paint === 'object' && 'setTransform' in paint
      && paintStaggeredImageFill(ctx, shape.fill, paint, width, height, cs)) return true;
  ctx.fillStyle = paint;
  ctx.fill();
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
      // duplicated math — keep the Excel-faithful stroke model.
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
        const outerY = isTop ? y - off : y + h + off;
        const innerY = isTop ? y + off : y + h - off;
        const rails = doubleBorderRailEndpoints(
          x,
          x + w,
          !!border.left?.style && border.left.style !== 'none',
          !!border.right?.style && border.right.style !== 'none',
          off,
        );
        ctx.moveTo(rails.outerStart, outerY); ctx.lineTo(rails.outerEnd, outerY);
        ctx.moveTo(rails.innerStart, innerY); ctx.lineTo(rails.innerEnd, innerY);
      } else {
        const isLeft = x1 === x;
        const outerX = isLeft ? x - off : x + w + off;
        const innerX = isLeft ? x + off : x + w - off;
        const rails = doubleBorderRailEndpoints(
          y,
          y + h,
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

    if (cx + cw < clipX || cx > clipX + scrollAreaW) continue;
    if (cy + ch < scrollAreaY || cy > scrollAreaY + scrollAreaH) continue;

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

    if (x + w < clipX || x > clipX + scrollAreaW) continue;
    if (y + h < scrollAreaY || y > scrollAreaY + scrollAreaH) continue;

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
