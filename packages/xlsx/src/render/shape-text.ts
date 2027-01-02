/** Text of shapes and text boxes. */
import { parseFamilyList, quoteCssFontFamily } from '@silurus/ooxml-core/internal/css-font-family';
import { drawShapeStackedText } from '../shape-stacked-text.js';
import {
  type CjkLang, graphemeClusterOffsets, justifiedPiecePositions, MATH_LEADING_EM, PT_TO_PX,
  EMU_PER_INCH, EMU_PER_PX, drawMathRaster, cachedTintedMathRaster, isCjkBreakChar, drawEaVertRun,
  eaVertRunAdvance, isSymbolFontFamily,
} from '@silurus/ooxml-core';
import {
  breakDrawingMlText, drawingMlTextRect, drawingMlLineHeight, drawingMlSpacedLineBox,
  drawingMlParagraphSpacing, drawingMlBlockTop, drawingMlEquationX, drawingMlFirstLine,
  drawingMlHangingSpace, drawingMlLineX, drawingMlListLabel, justifyLine, paintDrawingMlLine,
  type DrawingMlInputRun, type DrawingMlListNumbers, type DrawingMlTabStop,
} from '@silurus/ooxml-core/internal/drawingml-text';
import {
  canvasPaintingFaceBox, canvasShapeFontBoxProbe, excelShapeSpacing, shapePaintingFaces,
  shapeRunLineRatios, type ShapeRunLineRatios,
} from '../shape-office-line.js';
import { symbolPaint } from '../symbol-paint.js';
import { segmentsHaveRtl } from '../bidi-line.js';
import {
  computeSegmentLineVisualOrder, resolveSegmentNativeLevelUnits,
} from '@silurus/ooxml-core/internal/bidi-line';
import {
  installedFamiliesByContext, symbolOracle, contextRegularAlias, contextSubstitutions,
  contextScoped, XlsxTextCoverage, fontStackFor, DEFAULT_FONT_SIZE, SYMBOL_UNICODE_FAMILIES,
} from './cell-fonts.js';
import { type MathRender, mathRenders } from './shape-math.js';

/** The painting faces of the shapes of one drawing pass. The pass is
 * synchronous, so the faces of the document cannot change during it. */
let drawingPassFaces: ReturnType<typeof shapePaintingFaces> | undefined;

/** An importer cannot assign the variable itself. */
export function setDrawingPassFaces(faces: ReturnType<typeof shapePaintingFaces> | undefined): void {
  drawingPassFaces = faces;
}

type ShapeTextRunPiece = Extract<import('../types.js').ShapeTextRun, { type: 'text' }> & {
  /** The piece converted from a symbol encoding: it paints in
   *  {@link SYMBOL_UNICODE_FAMILIES} (symbol-paint.ts). Renderer-internal. */
  readonly symbolUnicode?: true;
  /** The authored run a symbol piece was split from: it owns the piece's line
   *  box. Renderer-internal. */
  readonly symbolSource?: Extract<import('../types.js').ShapeTextRun, { type: 'text' }>;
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
  body: import('../types.js').ShapeText,
  fontOf: (run: ShapeTextRunPiece) => string,
): import('../types.js').ShapeText {
  let changed = false;
  const paragraphs = body.paragraphs.map((paragraph) => {
    let runs: import('../types.js').ShapeTextRun[] | undefined;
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
function excelNumbersBeforeLatin(paragraph: import('../types.js').ShapeParagraph): import('../types.js').ShapeParagraph {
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
  run: Extract<import('../types.js').ShapeTextRun, { type: 'text' }>,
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
export function shapeTextIsFitted(txt: import('../types.js').ShapeText): boolean {
  return txt.autoFit === 'sp' || (txt.autoFit === 'norm' && (txt.fontScale ?? 1) < 1);
}

/** Whether lines past the box are left out (`a:bodyPr@vertOverflow`,
 * ECMA-376 §20.1.10.84). */
export function shapeTextCutsLines(txt: import('../types.js').ShapeText): boolean {
  return !shapeTextIsFitted(txt) && (txt.vertOverflow === 'clip' || txt.vertOverflow === 'ellipsis');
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
export function drawShapeText(
  ctx: CanvasRenderingContext2D,
  txt: import('../types.js').ShapeText,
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
  let previousParagraph: { spaceAfter: import('../types.js').ShapeParagraph['spaceAfter']; lastNaturalHeight: number } | undefined;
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
  const listMarker = (p: import('../types.js').ShapeParagraph): Seg[] => {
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
        joined += (p.runs[index] as Extract<import('../types.js').ShapeTextRun, { type: 'text' }>).text;
      }
      const bounds = graphemeClusterOffsets(joined);
      let bound = 0;
      // The latest run whose remaining text opens a cluster: its text is the
      // fallback context of every fragment that continues that cluster.
      let base = -1;
      stretch.forEach((index, k) => {
        const text = (p.runs[index] as Extract<import('../types.js').ShapeTextRun, { type: 'text' }>).text;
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
