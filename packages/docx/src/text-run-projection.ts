import { canvasFontString, PT_TO_PX, referenceTextFont } from '@silurus/ooxml-core';
import type { TextAdvanceLookup } from '@silurus/ooxml-core';
import type { DocxTextRunInfo } from './renderer.js';
import {
  composeAffine,
  mapAffinePoint,
  scaleAffine,
} from './layout/affine.js';
import type { LayoutSourceStore } from './layout/layout-source-store.js';
import { layoutSourceStoreOf } from './layout/runtime-state.js';
import { selectDocumentLayoutPage } from './layout/document-layout-variants.js';
import { textRunGeometryForPage } from './layout/text-index.js';
import type { TextRunGeometry } from './layout/text-index.js';
import type { DocumentLayout, LayoutServices, Matrix2DData, SourceRef } from './layout/types.js';
import { cssTransformFor } from './paint/affine.js';

export interface TextRunsForPageOptions {
  readonly scale: number;
  /** Layout measurement's reference-advance decisions (core
   * reference-advances.ts). A run whose shorthand layout planned at the
   * reference em is projected with `referenceFont`; absent, runs keep the
   * plain `font` contract. */
  readonly textAdvances?: TextAdvanceLookup;
  /** The blocks that `layout` shows, for the paragraphs that the parser split
   * at a page or column break. */
  readonly blocks?: LayoutSourceStore['blocks'];
}

export interface SelectedTextRunsForPageOptions {
  readonly defaultCurrentDateMs: number;
  readonly currentDate?: Date | number;
  /** ECMA-376 §17.13.5 tracked-change view — selects the same keyed layout
   *  variant as paint (see RenderPageOptions.showTrackedChanges). */
  readonly showTrackedChanges?: boolean;
  readonly width?: number;
  readonly textAdvances?: TextAdvanceLookup;
}

/** What a run of the package's own readers has besides the public fields. */
export interface InternalTextRunInfo {
  /** The number of a footnote or endnote (find.ts). */
  readonly __noteReference?: true;
  /** Of the text of a paragraph: where the run starts in its block
   * (text-places.ts). Runs of a line are listed from left to right. */
  readonly __textStart?: number;
  /** How many blocks back the paragraph goes on from: none where it has text
   * before this page or column, more where the parser split it. */
  readonly __textFollows?: number;
}

/** The blocks between a part of a paragraph and the part before it, which a
 * marker of the break can stand between. */
function blocksBack(source: SourceRef, blocks: LayoutSourceStore['blocks'] | undefined): number | undefined {
  const block = blocks?.find(source);
  if (block?.type !== 'paragraph' || block.continuesParagraph !== true) return undefined;
  const at = source.path.at(-1)!;
  for (let back = 1; back <= at; back++) {
    if (blocks!.find({ ...source, path: [...source.path.slice(0, -1), at - back] })) return back;
  }
  return undefined;
}

function projectTextRun(
  // A text run, or a tab or inline object of its line (text-index.ts).
  geometry: TextRunGeometry | ReturnType<typeof textRunGeometryForPage>[number],
  pointToCss: Matrix2DData,
  textAdvances: TextAdvanceLookup | undefined,
  displayScale: Matrix2DData,
  blocks: LayoutSourceStore['blocks'] | undefined,
): DocxTextRunInfo {
  const inlineScale = Math.hypot(pointToCss.a, pointToCss.b);
  const blockScale = Math.hypot(pointToCss.c, pointToCss.d);
  const transform = cssTransformFor(pointToCss);
  // Every paint clip, placed like highlightBounds with its own orientation.
  const clips = Object.freeze(geometry.clips.map((paintClip) => {
    const clipToCss = composeAffine(displayScale, paintClip.pointToPage);
    const clipCorner = mapAffinePoint(clipToCss, paintClip.bounds);
    const clipTransform = cssTransformFor(clipToCss);
    const clipInline = Math.hypot(clipToCss.a, clipToCss.b);
    const clipBlock = Math.hypot(clipToCss.c, clipToCss.d);
    return Object.freeze({
      x: clipCorner.xPt,
      y: clipCorner.yPt,
      width: paintClip.bounds.widthPt * clipInline,
      height: paintClip.bounds.heightPt * clipBlock,
      ...(clipTransform ? { transform: clipTransform } : {}),
      // A union clip's rectangles, as offsets along its axes from its corner.
      ...(paintClip.rects ? {
        rects: Object.freeze(paintClip.rects.map((rect) => Object.freeze({
          x: (rect.xPt - paintClip.bounds.xPt) * clipInline,
          y: (rect.yPt - paintClip.bounds.yPt) * clipBlock,
          width: rect.widthPt * clipInline,
          height: rect.heightPt * clipBlock,
        }))),
      } : {}),
    });
  }));
  if (!('placement' in geometry)) {
    // A tab or inline object as a run without text: the box it occupies on
    // its line, for readers that mark a range of source runs.
    const corner = mapAffinePoint(pointToCss, geometry.bounds);
    const height = geometry.bounds.heightPt * blockScale;
    return {
      ...(geometry.source ? { source: { ...geometry.source, path: [...geometry.source.path] } } : {}),
      ...(geometry.paragraphId !== undefined ? { paragraphId: geometry.paragraphId } : {}),
      ...(geometry.sourceRunIndex !== undefined ? { sourceRunIndex: geometry.sourceRunIndex } : {}),
      inlineContent: geometry.inlineContent,
      text: '',
      x: corner.xPt,
      y: corner.yPt,
      w: geometry.bounds.widthPt * inlineScale,
      h: height,
      fontSize: height,
      font: `normal 400 ${height}px sans-serif`,
      ...(transform ? { transform } : {}),
      ...(clips.length > 0 ? { clips } : {}),
    };
  }
  const { placement } = geometry;
  const origin = mapAffinePoint(pointToCss, placement.bounds);
  const highlightOrigin = placement.highlightBounds
    ? mapAffinePoint(pointToCss, placement.highlightBounds)
    : undefined;
  const letterSpacingPt = placement.letterSpacingPt;
  const font = canvasFontString(
    placement.fontRoute,
    placement.fontSizePt * blockScale,
    placement.fontWeight,
    placement.fontStyle,
  );
  // A run layout measured and paint drew at the reference em (core
  // reference-advances.ts) is laid out by overlays at that em too: the host
  // grid-fits this face, so the browser's own layout of `font` would not
  // follow the drawn advances. Other runs keep the plain `font` contract.
  const reference = textAdvances?.planned(canvasFontString(
    placement.fontRoute,
    placement.fontSizePt,
    placement.fontWeight,
    placement.fontStyle,
  )) ? referenceTextFont(font) : null;
  const run: DocxTextRunInfo & InternalTextRunInfo = {
    ...(placement.noteReference ? { __noteReference: true as const }
      // List labels belong to no run; Word generates the numbers of notes.
      : geometry.source && placement.sourceRunIndex !== undefined ? {
        __textStart: placement.range.start,
        __textFollows: geometry.continues ? 0 : blocksBack(geometry.source, blocks),
      } : {}),
    ...(geometry.source ? { source: { ...geometry.source, path: [...geometry.source.path] } } : {}),
    ...(geometry.paragraphId !== undefined
      ? { paragraphId: geometry.paragraphId }
      : {}),
    ...(placement.sourceRunIndex !== undefined
      ? { sourceRunIndex: placement.sourceRunIndex }
      : {}),
    direction: placement.direction,
    // ECMA-376 §17.3.3.29: the conditional glyph is a layout opportunity,
    // not an added source character. Preserve its owner/geometry for callers
    // while copy/find receive logical text. Ordinary '-' remains unchanged.
    ...(placement.optionalHyphenGlyph ? { optionalHyphenGlyph: true as const } : {}),
    text: placement.optionalHyphenGlyph ? '' : placement.text,
    x: origin.xPt,
    y: origin.yPt,
    w: placement.bounds.widthPt * inlineScale,
    ...(placement.trailingSpaceCompressionPt !== undefined ? {
      trailingSpaceCompressionPx: placement.trailingSpaceCompressionPt * inlineScale,
    } : {}),
    h: placement.bounds.heightPt * blockScale,
    ...(placement.highlightBounds && highlightOrigin ? {
      highlightBounds: Object.freeze({
        x: highlightOrigin.xPt,
        y: highlightOrigin.yPt,
        width: placement.highlightBounds.widthPt * inlineScale,
        height: placement.highlightBounds.heightPt * blockScale,
      }),
    } : {}),
    fontSize: placement.fontSizePt * blockScale,
    font,
    ...(reference ? { referenceFont: reference } : {}),
    ...(letterSpacingPt !== 0
      ? { letterSpacingPx: letterSpacingPt * inlineScale }
      : {}),
    ...(placement.optionalHyphenGlyph ? {} : {
      clusterBoxes: geometry.clusterBoxes.map((box) => ({
        start: box.start, end: box.end, x: box.xPt * inlineScale, width: box.widthPt * inlineScale, rtl: box.rtl,
        ...(box.trackingExcluded ? { trackingExcluded: true as const } : {}),
        // The glyph box, where it is not the advance box.
        ...(Math.abs(box.glyphXPt - box.xPt) > 1e-9 || Math.abs(box.glyphWidthPt - box.widthPt) > 1e-9
          ? { glyphX: box.glyphXPt * inlineScale, glyphWidth: box.glyphWidthPt * inlineScale } : {}),
        ...(box.crossPt !== undefined && box.crossWidthPt !== undefined
          ? { y: box.crossPt * blockScale, height: box.crossWidthPt * blockScale } : {}),
        // The glyph's interval across the run, where it is neither the
        // advance box's nor the run's font box.
        ...(box.glyphCrossPt !== undefined && box.glyphCrossWidthPt !== undefined
          && (box.crossPt === undefined || Math.abs(box.glyphCrossPt - box.crossPt) > 1e-9
            || Math.abs(box.glyphCrossWidthPt - box.crossWidthPt!) > 1e-9)
          ? { glyphY: box.glyphCrossPt * blockScale, glyphHeight: box.glyphCrossWidthPt * blockScale } : {}),
      })),
    }),
    ...(transform ? { transform } : {}),
    ...(placement.hyperlink ? { hyperlink: placement.hyperlink } : {}),
    ...(placement.tateChuYoko ? { eastAsianVert: true } : {}),
    ...(clips.length > 0 ? { clips } : {}),
  };
  // (The Canvas language the run was drawn in, only where one was applied.)
  if (placement.fontRoute.lang !== undefined) run.lang = placement.fontRoute.lang;
  return run;
}

export function textRunsForPage(
  layout: DocumentLayout,
  pageIndex: number,
  options: TextRunsForPageOptions,
): DocxTextRunInfo[] {
  if (!Number.isFinite(options.scale) || options.scale <= 0) {
    throw new RangeError(`Text projection scale must be positive: ${options.scale}`);
  }
  const displayScale = scaleAffine(options.scale);
  return textRunGeometryForPage(layout, pageIndex, 'line-content').map((geometry) => (
    projectTextRun(
      geometry,
      composeAffine(displayScale, geometry.pointToPage),
      options.textAdvances,
      displayScale,
      options.blocks,
    )
  ));
}

/** Select the same keyed layout variant as paint, then project its retained text. */
export function textRunsForSelectedPage(
  services: LayoutServices,
  pageIndex: number,
  options: SelectedTextRunsForPageOptions,
): DocxTextRunInfo[] {
  const selected = selectDocumentLayoutPage(services, {
    currentDate: options.currentDate,
    defaultCurrentDateMs: options.defaultCurrentDateMs,
    showTrackedChanges: options.showTrackedChanges,
  }, pageIndex);
  const scale = (
    options.width ?? selected.page.geometry.widthPt * PT_TO_PX
  ) / selected.page.geometry.widthPt;
  return textRunsForPage(selected.layout, pageIndex, {
    scale,
    blocks: layoutSourceStoreOf(services)?.blocks,
    ...(options.textAdvances ? { textAdvances: options.textAdvances } : {}),
  });
}
