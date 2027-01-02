// Stacked vertical text, `a:bodyPr@vert` `wordArtVert` / `wordArtVertRtl`
// (ECMA-376 §20.1.10.83). Layout lives in core (`layoutStackedText`, with the
// face and character data in `stacked-faces.ts`); this module turns PowerPoint
// segments into measured glyphs and paints the placed glyphs.
//
// Glyph classes (issue #1626 controls, PowerPoint reference PDF export):
//   upright        — every character outside the sideways set: stands upright,
//                    centred on the column axis, in a cell of 7/6 × face box ×
//                    size; its baseline sits the face box descent × size
//                    above the cell bottom.
//   verticalGlyph  — a sideways character the drawing face has a vertical
//                    glyph for: a 1 em cell, baseline face-box ascent below
//                    the cell top, the face box centred on the axis.
//   rotated        — a sideways character without one: turned 90° clockwise,
//                    advancing by its horizontal advance, face box centred on
//                    the axis (ascent to the page right).
// Canvas cannot select a face's `vert` glyph, so a sideways character is a
// vertical glyph exactly when it has a Unicode vertical presentation form
// (、。 and the fullwidth brackets) and the drawing face draws that form
// (core stacked-faces.ts `stackedFontDrawsVerticalForm`); it is drawn as that
// form. Every other sideways character is rotated.
//
// §20.1.10.82 names decoration styles but does not place them in stacked text.
// PowerPoint electronic PDF controls (Arial 18/24/32pt, both modes, mixed sizes
// and wrapped columns) put one underline on the LEFT of each column, independently
// of its progression; strikes cross each upright glyph in its own frame.
// Character/number markers are upright stacked prefixes (including punctuation),
// consuming cells only at paragraph start. marL + indent moves the whole prefix;
// continuation columns start at marL (§21.1.2.2.7). These controls establish the
// frames, not new per-face decoration metrics: offsets/weights and dash/wave
// shapes reuse the horizontal painter's policy in the font-derived cell frame.

import {
  layoutStackedText,
  paintStackedRotated,
  paintStackedVerticalForm,
  STACKED_CELL_FACTOR,
  stackedClusters,
  stackedFaceBox,
  stackedFontDrawsVerticalForm,
  stackedUprightBaseline,
  stackedVerticalGlyphText,
  type DrawingMlInputRun,
  type DrawingMlLineSpacing,
  type DrawingMlTextRect,
  type StackedGlyph,
  type StackedParagraph,
} from '@silurus/ooxml-core/internal/drawingml-text';
import type { HyperlinkTarget } from '@silurus/ooxml-core';

/** The segment fields stacked layout and paint read (renderer's LayoutSegment). */
export interface StackedSegmentStyle {
  math?: { width: number; ascent: number; descent: number };
  font: string;
  sizePx: number;
  color: string;
  noFill?: boolean;
  strikethrough?: boolean;
  letterSpacingPx?: number;
  faceFamily?: string;
  faceFamilyLatin?: string;
  /** The Canvas font of the run's latin face (renderer LayoutSegment). */
  fontLatin?: string;
  /** The run's resolved hyperlink, handed to the selection overlay per glyph. */
  hyperlink?: HyperlinkTarget;
}

export interface StackedParagraphInput<T extends StackedSegmentStyle> {
  runs: readonly DrawingMlInputRun<T>[];
  alignment?: string;
  marginStart?: number;
  marginEnd?: number;
  firstLineIndent?: number;
  lineSpacing?: DrawingMlLineSpacing;
  spaceBefore?: DrawingMlLineSpacing;
  spaceAfter?: DrawingMlLineSpacing;
  /** Style of the paragraph mark (sizes an empty column). */
  markStyle: T;
  /** Explicit endParaRPr; absent inherits the last visible run's decoration. */
  endMarkStyle?: T;
  eastAsianLineBreak?: boolean;
  marker?: { text: string; style: T } | { advance: number; thickness: number };
}

/** A column's natural box in body coordinates. Advance runs down the page. */
export interface StackedPaintFrame {
  right: number;
  top: number;
  length: number;
  thickness: number;
}

export interface StackedBodyInput<T extends StackedSegmentStyle> {
  vert: 'wordArtVert' | 'wordArtVertRtl';
  rect: DrawingMlTextRect;
  anchor?: string;
  anchorCtr?: boolean;
  wrap: boolean;
  spcFirstLastPara?: boolean;
  pxPerPt: number;
  paragraphs: readonly StackedParagraphInput<T>[];
  /** Existing equation painter, supplied by the renderer's math-resource owner. */
  drawObject?(style: T, x: number, y: number): void;
  /** Underlines use the common +90° column frame and column font size. */
  drawUnderline?(style: T, width: number, columnSizePx: number,
    frame: StackedPaintFrame | undefined, baselineX: number, top: number): void;
  sameUnderline?(a: T, b: T): boolean;
  /** Strikes use each glyph's own frame, baseline and measured width. */
  drawStrike?(style: T, x: number, baseline: number, width: number, target?: Ctx2D): void;
  hasColumnPaint?(style: T): boolean;
  paintInColumn?(style: T, frame: StackedPaintFrame, draw: (target: Ctx2D) => void): void;
  drawMarker?(paragraph: number, axisX: number, top: number): void;
  markerPaint?(paragraph: number, axisX: number, baseline: number): string | CanvasGradient | CanvasPattern;
  sameStyle?(a: T, b: T): boolean;
}

export interface StackedGlyphRun {
  text: string;
  font: string;
  fontSize: number;
  /** Glyph cell in body coordinates. */
  x: number;
  y: number;
  w: number;
  h: number;
  hyperlink?: HyperlinkTarget;
  /** The text does not go on from the glyph before: an equation, a manual
   *  break or a paragraph end stands between them. */
  afterGap?: true;
}

type Ctx2D = CanvasRenderingContext2D;

/** The face box in em where Canvas reports none for the painting face. */
const DEFAULT_FACE_BOX = { ascent: 0.9, descent: 0.25 };

interface Measured<T> extends StackedGlyph<T> {
  box: { ascent: number; descent: number };
  cell: number;
}

/** `texts`: the body's text per Canvas font. One box serves all of it, so the
 * cells of a word are even whichever part of a split family draws each letter. */
function makeMeasurer<T extends StackedSegmentStyle>(ctx: Ctx2D, texts: ReadonlyMap<string, string>) {
  const boxes = new Map<string, { ascent: number; descent: number }>();
  // Whether a Canvas font draws a vertical presentation form, per font and
  // form: one sentinel proof per pair for the whole body.
  const forms = new Map<string, boolean>();
  return (text: string, style: T, upright = false): Measured<T>[] => {
    // Face box of a font in em: the measured Canvas font box of the face that
    // paints it (core `stackedFaceBox`), the same measurement for every face.
    const boxOf = (font: string) => {
      let measured = boxes.get(font);
      if (!measured) {
        measured = stackedFaceBox(ctx, font, texts.get(font) ?? ' ') ?? DEFAULT_FACE_BOX;
        boxes.set(font, measured);
      }
      return measured;
    };
    const box = boxOf(style.font);
    const family = style.faceFamily ?? '';
    const cellEm = box.ascent + box.descent;
    const cell = STACKED_CELL_FACTOR * cellEm * style.sizePx;
    // The run's latin face also sizes the column (Far East glyphs of a run
    // whose latin face is a Latin face sit in a column as thick as the latin
    // face's cell, wordartvert slides 10-11), as it sizes a horizontal line
    // (#1610). Its box is the measured box of the latin face's Canvas font.
    const latinFamily = style.faceFamilyLatin ?? family;
    const latinBox = latinFamily === family || !style.fontLatin ? box : boxOf(style.fontLatin);
    const latinEm = latinBox.ascent + latinBox.descent;
    const thickness = Math.max(cell, STACKED_CELL_FACTOR * latinEm * style.sizePx);
    const spc = style.letterSpacingPx ?? 0;
    const face = {
      drawsVerticalForm: (form: string, original: string) => {
        const key = `${form}\0${original}\0${style.font}`;
        let draws = forms.get(key);
        if (draws === undefined) {
          draws = stackedFontDrawsVerticalForm(ctx, style.font, form, original);
          forms.set(key, draws);
        }
        return draws;
      },
    };
    return stackedClusters(text, face, {
      upright: cell,
      verticalGlyph: style.sizePx,
      rotated: (ch) => {
        ctx.font = style.font;
        return ctx.measureText(ch).width;
      },
    }, upright).map(({ text: ch, kind, advance }) => (
      { text: ch, style, kind, advance: advance + spc, thickness, space: ch === ' ', box, cell }));
  };
}

/**
 * Lay out and paint a stacked body. `ctx` is in slide coordinates; the body
 * rectangle has already been placed by the caller (shape rotation and flips
 * are applied outside, as for horizontal text). Returns one run per glyph for
 * the selection overlay.
 */
export function renderStackedText<T extends StackedSegmentStyle>(
  ctx: Ctx2D,
  body: StackedBodyInput<T>,
): StackedGlyphRun[] {
  const texts = new Map<string, string>();
  const addText = (font: string, text: string) => texts.set(font, (texts.get(font) ?? '') + text);
  for (const { runs, marker } of body.paragraphs) {
    for (const run of runs) if (run.type === 'text') addText(run.style.font, run.text);
    if (marker && 'text' in marker) addText(marker.style.font, marker.text);
  }
  const measure = makeMeasurer<T>(ctx, texts);
  const markers = body.paragraphs.map(p => p.marker && 'text' in p.marker
    ? measure(p.marker.text, p.marker.style, true) : []);
  const paragraphs: StackedParagraph<T>[] = body.paragraphs.map((p, index) => ({
    // Upright OMML's height is the advance along a stacked column; the
    // horizontal equation width remains its cross-column extent.
    runs: p.runs.map((run) => run.type === 'object' && run.style.math
      ? { ...run, width: run.style.math.ascent + run.style.math.descent } : run),
    alignment: p.alignment,
    marginStart: p.marginStart,
    marginEnd: p.marginEnd,
    firstLineIndent: p.firstLineIndent,
    firstLinePrefix: p.marker && ('text' in p.marker ? {
      advance: markers[index].reduce((sum, g) => sum + g.advance, 0),
      thickness: markers[index].reduce((max, g) => Math.max(max, g.thickness), 0),
    } : p.marker),
    lineSpacing: p.lineSpacing,
    spaceBefore: p.spaceBefore,
    spaceAfter: p.spaceAfter,
    emptyThickness: measure('M', p.markStyle)[0].thickness,
    eastAsianLineBreak: p.eastAsianLineBreak,
  }));
  const layout = layoutStackedText<T, Measured<T>>(paragraphs, {
    direction: body.vert,
    rect: body.rect,
    anchor: body.anchor,
    anchorCtr: body.anchorCtr,
    wrap: body.wrap,
    spcFirstLastPara: body.spcFirstLastPara,
    pxPerPt: body.pxPerPt,
    glyphs: measure,
    sameStyle: body.sameStyle,
    objectGlyph: ({ style }) => {
      if (!style.math || !body.drawObject) throw new Error('Missing stacked equation adapter');
      const height = style.math.ascent + style.math.descent;
      return { text: '', style, kind: 'upright', advance: height, thickness: style.math.width,
        space: false, box: { ascent: 0, descent: 0 }, cell: height };
    },
  });
  // One pass gathers column metrics; painting below never scans the document
  // again per column. Keep the stacked cell's extra leading on the ascent side:
  // rotated baseline = column left + face descent, not the raw face-box centre.
  // Omitting that leading moves uniform underlines right by half (cell-faceBox).
  const columnMetrics = layout.columns.map(() => ({ descent: 0, size: 0 }));
  const frames = body.hasColumnPaint ? layout.columns.map(column => ({
    right: column.axisX + column.thickness / 2,
    top: column.prefixTop ?? Infinity,
    length: 0,
    thickness: column.thickness,
  })) : undefined;
  for (const g of layout.glyphs) {
    const frame = frames?.[g.column];
    if (frame) {
      frame.top = Math.min(frame.top, g.cellTop);
      if (g.style.math || g.text.trimEnd()) frame.length = g.cellTop + g.advance - frame.top;
    }
    if (g.style.math) continue;
    const metric = columnMetrics[g.column];
    metric.descent = Math.max(metric.descent, g.box.descent * g.style.sizePx);
    metric.size = Math.max(metric.size, g.style.sizePx);
  }
  if (body.drawUnderline) {
    let span: { style: T; column: number; top: number; bottom: number } | undefined;
    const flush = () => {
      if (!span) return;
      const column = layout.columns[span.column];
      const metric = columnMetrics[span.column];
      ctx.save();
      const baselineX = column.axisX - column.thickness / 2 + metric.descent;
      ctx.translate(baselineX, span.top);
      ctx.rotate(Math.PI / 2);
      body.drawUnderline!(span.style, span.bottom - span.top, metric.size, frames?.[span.column], baselineX, span.top);
      ctx.restore();
    };
    for (const g of layout.glyphs) {
      if (g.style.math) { flush(); span = undefined; continue; }
      if (span && span.column === g.column && (body.sameUnderline?.(span.style, g.style) ?? span.style === g.style)) {
        span.bottom = g.cellTop + g.advance;
      } else {
        flush();
        span = { style: g.style, column: g.column, top: g.cellTop, bottom: g.cellTop + g.advance };
      }
    }
    flush();
  }
  const runs: StackedGlyphRun[] = [];
  let afterGap = false;
  const prevAlign = ctx.textAlign;
  const prevBaseline = ctx.textBaseline;
  const paintGlyph = (g: Measured<T>, axisX: number, cellTop: number, column: number, markerParagraph?: number) => {
    const marker = markerParagraph !== undefined;
    const { style, box } = g;
    if (style.math) {
      afterGap = true;
      body.drawObject!(style, axisX - g.thickness / 2, cellTop);
      return;
    }
    const size = style.sizePx;
    if (!marker) {
      runs.push({
        text: g.text, font: style.font, fontSize: size,
        x: axisX - g.thickness / 2, y: cellTop, w: g.thickness, h: g.advance,
        ...(style.hyperlink ? { hyperlink: style.hyperlink } : {}),
        ...(afterGap ? { afterGap } : {}),
      });
      afterGap = false;
    }
    if (style.noFill) return;
    ctx.font = style.font;
    const useColumnPaint = body.hasColumnPaint?.(style);
    const draw = (target: Ctx2D) => {
      target.font = style.font;
      const strike = (text: string, x: number, baseline: number, centered = false) => {
        if (marker || !style.strikethrough || !body.drawStrike) return;
        const width = target.measureText(text).width;
        body.drawStrike(style, centered ? x - width / 2 : x, baseline, width, useColumnPaint ? target : undefined);
      };
      if (!useColumnPaint) target.fillStyle = marker && body.markerPaint
        ? body.markerPaint(markerParagraph, axisX, cellTop + g.cell - box.descent * size) : style.color;
      if (g.kind === 'upright') {
        target.textAlign = 'center';
        target.textBaseline = 'alphabetic';
        const baseline = stackedUprightBaseline(cellTop, g.cell, box, size);
        strike(g.text, axisX, baseline, true);
        if (!g.space) target.fillText(g.text, axisX, baseline);
      } else if (g.kind === 'verticalGlyph') {
        // stackedClusters admits a vertical glyph only for a lone character
        // with a presentation form the face draws.
        const form = stackedVerticalGlyphText(g) ?? g.text;
        paintStackedVerticalForm(target, form, axisX, cellTop, box, size, (left, baseline) => strike(form, left, baseline));
      } else {
        paintStackedRotated(target, g.text, axisX, cellTop, box, size, () => strike(g.text, 0, 0));
      }
    };
    if (useColumnPaint && frames) body.paintInColumn?.(style, frames[column], draw);
    else draw(ctx);
  };
  let glyphIndex = 0;
  for (const [columnIndex, column] of layout.columns.entries()) {
    afterGap ||= column.afterBreak === true
      || (columnIndex > 0 && layout.columns[columnIndex - 1].paragraph !== column.paragraph);
    if (column.prefixTop !== undefined) {
      let top = column.prefixTop;
      for (const g of markers[column.paragraph]) {
        paintGlyph(g, column.axisX, top, columnIndex, column.paragraph);
        top += g.advance;
      }
      body.drawMarker?.(column.paragraph, column.axisX, column.prefixTop);
    }
    let last: typeof layout.glyphs[number] | undefined;
    while (glyphIndex < layout.glyphs.length && layout.glyphs[glyphIndex].column === columnIndex) {
      const g = layout.glyphs[glyphIndex++];
      paintGlyph(g, g.axisX, g.cellTop, columnIndex);
      last = g;
    }
    // The same uniform/mixed-size Office controls strike the invisible final
    // paragraph mark too. Use endParaRPr when authored, otherwise the last
    // run's face; a measured space supplies the invisible mark's width.
    // It paints after the last cell but adds no glyph, wrap or selection cell.
    const endStyle = body.paragraphs[column.paragraph].endMarkStyle ?? last?.style;
    if (last && endStyle && !endStyle.math && endStyle.strikethrough && body.drawStrike
      && layout.columns[columnIndex + 1]?.paragraph !== column.paragraph) {
      const mark = measure(' ', endStyle)[0];
      ctx.font = endStyle.font;
      const width = ctx.measureText(' ').width;
      const x = column.axisX - width / 2;
      const baseline = last.cellTop + last.advance + mark.cell - mark.box.descent * endStyle.sizePx;
      if (frames && body.hasColumnPaint?.(endStyle)) {
        body.paintInColumn?.(endStyle, frames[columnIndex], target => body.drawStrike!(endStyle, x, baseline, width, target));
      } else body.drawStrike(endStyle, x, baseline, width);
    }
  }
  ctx.textAlign = prevAlign;
  ctx.textBaseline = prevBaseline;
  return runs;
}
