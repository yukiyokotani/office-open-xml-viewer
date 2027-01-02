/** Cell text: symbol and rich runs, wrapping, number fit, phonetic bands and painting. */
import {
  wrapSpreadsheetCellParagraph, layoutSpreadsheetCellRichLines, type SpreadsheetCellRichSeg,
  type SpreadsheetCellRichLine,
} from '../spreadsheet-cell.js';
import {
  type CjkLang, crispOffset, PT_TO_PX, hexToRgba,
  isSymbolFontFamily,
} from '@silurus/ooxml-core';
import type {
  Styles, Cell, CellValue, CellFont, CellXf, Run, PhoneticRun, PhoneticProperties,
  PhoneticAlignment,
} from '../types.js';
import { placePhoneticRuns } from '../phonetic.js';
import {
  generalCharBudget, hashFillCount, numberCellMetric, numberTextFits, type NumberCellMetric,
  type NumberTextAdvance,
} from '../internal/number-cell-width.js';
import { fitGeneralNumber, type FormattedCell } from '../number-format.js';
import { symbolPaint, type SymbolPaint } from '../symbol-paint.js';
import { computeLineVisualOrder, resolveCellBidi } from '../bidi-line.js';
import { COLUMN_PADDING_PX } from '../internal/grid-metrics.js';
import type { RenderContext } from './context.js';
import {
  themeCellFontByContext, symbolOracle, DEFAULT_FONT_SIZE, cachedThemeCellFont, buildFont,
  cellFontPx, cellLinePx, exactDigitAdvance, maxDigitAdvance, printsText,
  type SymbolCellFont,
} from './cell-fonts.js';

/** Vertical pixel metric for cell text: point size → device px at the current
 *  cell scale `cs`. `factor` is the line-height / char-height multiplier (1.2
 *  for wrapped lines, 1.1 for stacked chars, 1.0 for decoration/baseline
 *  offsets). Centralizes the `* cs` factor so a new vertical-metric draw site
 *  can't silently omit it. (Glyph SIZE uses buildFont's floored variant.)
 *
 *  An authored family name cannot establish the selected face's font tables.
 *  Keep cell sizing independent of the former family-keyed correction table
 *  until Excel resource identity and line allocation are established. */
export function vMetricPx(sizePt: number, cs: number, factor = 1): number {
  return Math.round(sizePt * PT_TO_PX * factor * cs);
}
/** A rich run whose text is already in its painted form, flagged when that
 *  form paints in the Unicode fallback face. Renderer-internal. */
type SymbolRun = Run & {
  readonly symbolUnicode?: true;
  /** The painted form of each authored code point of the run, in order (a
   *  conversion may add VS15; an authored VS15 is its own code point). */
  readonly slots?: readonly string[];
};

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

export function cellSymbolPaint(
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
export function symbolRichRuns(
  ctx: CanvasRenderingContext2D, runs: Run[] | undefined, baseFont: CellFont, cs = 1, cjkFallback?: CjkLang,
  plain?: CellPaint,
): Run[] | undefined {
  if (!runs?.length) return plain?.runs;
  const state = themeCellFontByContext.get(ctx);
  const symbolic = runs.some((run) => isSymbolFontFamily(cachedThemeCellFont(applyRunFont(baseFont, run), state).family));
  return symbolic ? symbolPaintRuns(ctx, runs, baseFont, cs, cjkFallback) : undefined;
}

/** Painted runs as measured segments of one line (line breaks read as spaces). */
export function richRunSegments(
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
export function paintedSlots(runs: readonly Run[], baseFont: CellFont): { text: string; font: CellFont }[] {
  return runs.flatMap((run) => {
    const font = applyRunFont(baseFont, run);
    return ((run as SymbolRun).slots ?? [...run.text]).map((text) => ({ text, font }));
  });
}

/** {@link paintedSlots} of a plain value, in its painted font and colour. */
export function plainSlots(
  text: string, painted: CellPaint, color: string | null | undefined,
): { text: string; font: CellFont }[] {
  const font = { ...painted.font, color: color ?? null };
  return [...text].map((ch) => ({ text: painted.paint(ch), font }));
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
export function phoneticSlotMeasure(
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
export function measureInFont(ctx: CanvasRenderingContext2D, s: string, fontStr: string): number {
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
export function drawTextDecoLine(
  ctx: CanvasRenderingContext2D,
  x1: number, x2: number, y: number,
  color: string, double: boolean,
  dpr = 1,
): void {
  ctx.save();
  ctx.strokeStyle = color;
  // Never thinner than a device pixel, which a canvas would paint grey.
  const width = Math.max(0.5, 1 / dpr);
  ctx.lineWidth = width;
  ctx.beginPath();
  // crispOffset snaps each horizontal stroke onto the device pixel grid so the
  // rule renders crisp at any dpr (matches docx/pptx underline/strike).
  if (double) {
    const yUp = y - 1, yDn = y + 1;
    const yu = yUp + crispOffset(yUp, width, dpr);
    const yd = yDn + crispOffset(yDn, width, dpr);
    ctx.moveTo(x1, yu); ctx.lineTo(x2, yu);
    ctx.moveTo(x1, yd); ctx.lineTo(x2, yd);
  } else {
    const ys = y + crispOffset(y, width, dpr);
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
export function applyRunFont(base: CellFont, run: Run): CellFont {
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

/**
 * Whether a cell value is laid out in lines: under Wrap Text (§18.8.1), which
 * is what lets a SpreadsheetML value break at all, or as a text whose line
 * feeds are the boundaries of its content (`explicitBreaks`: the paragraphs
 * and line breaks of an OpenDocument cell). Every other value is one line
 * ({@link unwrappedLineText}).
 */
export function cellBreaksLines(cell: Cell, xf: CellXf): boolean {
  return xf.wrapText || (cell.value.type === 'text' && cell.value.explicitBreaks === true);
}

/**
 * The text of a value that is one line ({@link cellBreaksLines}) as it is
 * painted: a line feed neither breaks the line nor takes room. Excel paints
 * the text "top<LF>bottom" without Wrap Text as "topbottom" and the format
 * `"USD"<LF>0` as "USD12345", whatever the row height and vertical alignment
 * (control workbooks, issue #2592). The value itself, as `onTextRun` reports
 * it, keeps its line feeds.
 */
export function unwrappedLineText(text: string): string {
  return withoutControls(text).replaceAll('\n', '');
}

/**
 * The text less its control characters, line feeds excepted. In plain text
 * Excel gives a carriage return and a tab neither a glyph nor room, and none of
 * these characters starts a line (control workbook, issue #2985). For a few
 * others, such as U+0007, Excel leaves a gap that is not reproduced. They reach
 * a cell as `_x000D_` and the like (ST_Xstring, §22.9.2.19) and stay in its
 * value.
 */
export function withoutControls(text: string): string {
  return text.replace(/[\0-\x09\x0b-\x1f]/g, '');
}

/** {@link unwrappedLineText} for rich runs; a run left empty goes. */
function unwrappedLineRuns(runs: Run[]): Run[] {
  if (!runs.some((run) => unwrappedLineText(run.text) !== run.text)) return runs;
  return runs.map((run) => ({ ...run, text: unwrappedLineText(run.text) })).filter((run) => run.text !== '');
}

/** The rich runs a cell paints: those of its text, on one line unless the
 *  value breaks lines ({@link cellBreaksLines}). */
export function paintedCellRuns(cell: Cell, breaksLines: boolean): Run[] | undefined {
  const runs = cell.value.type === 'text' ? cell.value.runs : undefined;
  return runs && !breaksLines ? unwrappedLineRuns(runs) : runs;
}

/** The lines of a value that breaks lines: each line feed starts a line, and
 *  a line too wide for `maxWidth` breaks again. */
export function wrapTextLines(
  ctx: CanvasRenderingContext2D, text: string, maxWidth: number,
  measureWidth?: (value: string) => number,
): string[] {
  text = withoutControls(text);
  // No width to break at: the lines are those the line feeds make. Fitting
  // them to an unbounded width would measure every prefix of every line.
  if (maxWidth === Infinity) return text.split('\n');
  const lines: string[] = [];
  for (const paragraph of text.split('\n')) {
    lines.push(...wrapParagraphLines(ctx, paragraph, maxWidth, measureWidth));
  }
  return lines;
}

/** SpreadsheetML `wrapText` uses the shared cell host hook. It retains cell
 * overflow and terminal-space policy; DrawingML text boxes use the distinct
 * `a:txBody` break phase in `drawShapeText` (shape-text.ts). */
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
    ctx, runs.map((run) => ({ ...run, text: withoutControls(run.text) })), baseFont, maxWidth, applyRunFont,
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

/** The horizontal alignment a cell paints with. A number whose format has a
 *  text section alone is displayed as text (ECMA-376 §18.8.30 `@`), so under
 *  `general` it is left-aligned: Windows Excel paints the number 12345.678
 *  under `@`, built-in 49 and `"ID "@` at the left padding, where the string
 *  "12345.678" starts, and under General at the right (control workbook of
 *  issue #2592; public specimen xlsx-024). */
export function cellHorizontalAlignment(cell: Cell, xf: CellXf, formatted: FormattedCell): string {
  return xf.alignH ?? (formatted.textFormat ? 'left' : generalHorizontalAlignment(cell.value.type));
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
  /** The value breaks only at its line feeds, never at the cell width (see
   *  {@link breaksAtLineFeedsOnly}). */
  lineFeedsOnly?: boolean;
}

/**
 * Whether a value that breaks lines ({@link cellBreaksLines}) does so only at
 * its line feeds. A number does not wrap: Excel shows `00" "000`, a long date
 * and `"Total amount: "0` on one line with Wrap Text on, and the two lines of
 * `"USD"<LF>0` (control workbooks, issue #2592). A text of explicit breaks
 * without Wrap Text is the other case.
 */
export function breaksAtLineFeedsOnly(cell: Cell, xf: CellXf): boolean {
  return cell.value.type === 'number' || !xf.wrapText;
}

/** The width a value that breaks lines breaks them at. */
function wrapWidth(geom: RichCellGeom): number {
  return geom.lineFeedsOnly ? Infinity : geom.cellW - geom.leftPad - geom.paddingX;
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
  if (baseline === 'alphabetic') return { underline: textY + rSizePx * 0.12, strike: textY - rSizePx * 0.28 };
  return { underline: textY + rSizePx + 1, strike: textY + Math.round(rSizePx * 0.5) };
}

/** Resolve the vertical anchor for content that lays out as exactly one line.
 *  ECMA-376 Part 1 §18.8.1 makes wrapText a line-wrapping switch, while
 *  §18.18.88 defines vertical alignment over the cell height. A wrap-enabled
 *  value that still fits on one line therefore uses the same top/middle/bottom
 *  anchor as an unwrapped value; only a genuinely multi-line result owns a
 *  line-box block. */
export function singleLineVerticalAnchor(geom: RichCellGeom): {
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
    ? { ...font, size: font.size * SCRIPT_SIZE } : font;
}

const SCRIPT_SIZE = 0.65;

/**
 * Downward shift of a super/subscript whose reduced font and `textBaseline`
 * are set on `ctx`. Excel moves the alphabetic baseline: 0.20 of the base size
 * down with 11 pt Calibri and 12 pt Yu Gothic, 0.51 and 0.41 up (Windows PDFs).
 * A reduced font drawn at the same top, middle or bottom anchor already has
 * another baseline than the full-size text, so that difference is added.
 */
export function scriptShiftPx(
  ctx: CanvasRenderingContext2D, vertAlign: string | null | undefined, baseSizePx: number,
): number {
  if (vertAlign !== 'superscript' && vertAlign !== 'subscript') return 0;
  const anchor = ctx.textBaseline;
  const anchored = ctx.measureText('').fontBoundingBoxAscent;
  ctx.textBaseline = 'alphabetic';
  const baselineBelowAnchor = ctx.measureText('').fontBoundingBoxAscent - anchored;
  ctx.textBaseline = anchor;
  return Math.round((Number.isFinite(baselineBelowAnchor) ? baselineBelowAnchor : 0) * (1 / SCRIPT_SIZE - 1)
    + baseSizePx * (vertAlign === 'subscript' ? 0.2 : -0.45));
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
    const yShift = scriptShiftPx(ctx, seg.font.vertAlign, vMetricPx(seg.font.size, cs));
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

/** The horizontal alignments Excel's width test was measured under (general,
 *  left, right, center and center across selection; control workbooks, issue
 *  #2592). A number under any other alignment (fill, justify, distributed) is
 *  fitted as before that test: General by its measured advance against the
 *  §18.3.1.13 padding, any other format unchanged, never a `#` fill. */
const HASH_FILL_ALIGNMENTS: ReadonlySet<string> = new Set(['left', 'right', 'center', 'centerContinuous']);

const DIGITS = /\d/g;
const NON_DIGITS = /\D/g;

/** A number cell after the width test of `internal/number-cell-width.ts`. */
interface NumberCellFit {
  formatted: FormattedCell;
  /** The `#` a hash fill paints, when the cell was tested: none leaves the
   *  cell empty. */
  hashCount?: number;
  /** The measured one-line advance of a text the test accepted, when it can be
   *  wider than the cell paints ({@link condenseToCell}). */
  shownAdvance?: number;
}

/** What a render measures of a font number cells paint in. */
export interface NumberCellFont {
  readonly metric: NumberCellMetric;
  /** The widest digit as it paints. */
  readonly paintedDigit: number;
  /** Painted advances of the texts beside the digits, which few differ in a
   *  sheet: separators, signs, currency and unit literals, the `#`. */
  readonly rests: Map<string, number>;
}

/** The font a number cell is measured in, `css` as the caller set it on the
 *  context: reading `ctx.font` back for every number cell took a fifth of the
 *  paint of a sheet of numbers. Its metric is measured once per render: the
 *  digits at the painted size and at the exact size the column grid measures
 *  the normal font at ({@link computeMdw}). A symbol-encoded face, measured
 *  through `measure`, scales its painted digits to the exact size instead. */
function numberCellFont(
  ctx: CanvasRenderingContext2D, fonts: Map<string, NumberCellFont>,
  font: CellFont, css: string, cs: number, cjkFallback: CjkLang | undefined, normalDigitWidth: number,
  pixel: number, measure?: (text: string) => number,
): NumberCellFont {
  const key = `${font.size}|${css}`;
  let entry = fonts.get(key);
  if (!entry) {
    const paintedDigit = measure ? Math.max(...[...'0123456789'].map(measure)) : maxDigitAdvance(ctx);
    const exactPx = font.size * PT_TO_PX;
    const exactOverPaintedSize = exactPx * cs / cellFontPx(ctx, font.size, cs);
    const metric = numberCellMetric({
      exactDigitAdvance: measure ? paintedDigit * exactOverPaintedSize / cs
        : exactDigitAdvance(ctx, font, cjkFallback, paintedDigit),
      paintedDigitAdvance: paintedDigit, exactOverPaintedSize, normalDigitWidth, cs, pixel,
    });
    entry = { metric, paintedDigit, rests: new Map() };
    fonts.set(key, entry);
  }
  return entry;
}

/** No font kerns or joins digits to a quarter more than the widest of them
 *  each, so digits that fit at this allowance fit. */
const DIGIT_ALLOWANCE = 1.25;

/**
 * Tests a number against its cell (`internal/number-cell-width.ts`; issues
 * #2179 and #2592): a General number takes the first of its forms that fits
 * ({@link fitGeneralNumber}), and a number whose text does not fit is marked
 * for the `#` fill. The cell is `cellW` wide less `iconW` for an icon-set icon
 * and `indentW` for its indent, and the text is measured as one line in `font`, the
 * cell's font at the size it paints (a super- or subscript cell at its
 * reduced size, as Excel measures it).
 *
 * Shrink-to-fit cells scale instead and rotated or stacked text has no
 * horizontal width to fit, so those keep their text. Wrap Text changes
 * nothing: a number does not wrap ({@link breaksAtLineFeedsOnly}).
 */
export function fitNumberToCell(
  ctx: CanvasRenderingContext2D,
  rc: Pick<RenderContext, 'numberFonts' | 'cs' | 'regionalFormat' | 'mdw' | 'pixel'>,
  cell: Cell,
  formatted: FormattedCell,
  xf: CellXf,
  font: CellFont,
  /** `font` as set on the context. */
  fontCss: string,
  alignH: string,
  cellW: number,
  iconW: number,
  indentW: number,
  cjkFallback?: CjkLang,
): NumberCellFit {
  if (cell.value.type !== 'number' || xf.shrinkToFit || xf.textRotation) return { formatted };
  if (!HASH_FILL_ALIGNMENTS.has(alignH)) {
    const measure = cellTextMeasure(ctx, font, rc.cs, cjkFallback) ?? ((text: string) => ctx.measureText(text).width);
    const availableW = cellW - iconW - indentW - COLUMN_PADDING_PX;
    return { formatted: fitGeneralNumber(cell, formatted, (text) => measure(unwrappedLineText(text)) <= availableW, rc.regionalFormat) };
  }
  const fitFont = vertAlignDrawFont(font);
  let fitCss = fontCss;
  if (fitFont !== font) ctx.font = fitCss = buildFont(ctx, fitFont, rc.cs, cjkFallback, formatted.text);
  const symbolMeasure = cellTextMeasure(ctx, fitFont, rc.cs, cjkFallback);
  const measure = symbolMeasure ?? ((text: string) => ctx.measureText(text).width);
  const { metric, paintedDigit, rests } =
    numberCellFont(ctx, rc.numberFonts, fitFont, fitCss, rc.cs, cjkFallback, rc.mdw, rc.pixel, symbolMeasure);
  const measureRest = (text: string): number => {
    let width = rests.get(text);
    if (width === undefined) rests.set(text, width = measure(text));
    return width;
  };
  const availableW = cellW - iconW - indentW - metric.padding;
  // The fill does not keep the indent: Excel paints the same marks at the
  // same place under every indent (control workbook of issue #2592).
  // A plain General number keeps at least one character in every width, over
  // an icon if need be. Any other format, General between literals and `@`
  // included, leaves the cell empty where not one `#` fits (Windows Excel PDFs
  // of columns with and without icon sets).
  const plainGeneral = formatted.general === true && !formatted.generalComposed;
  const hashCount = () =>
    Math.max(plainGeneral ? 1 : 0, hashFillCount(measureRest('#'), metric, availableW + indentW));
  let fit: NumberCellFit;
  if (formatted.fill) {
    fit = { formatted, hashCount: hashCount() };
  } else {
    let advance: number | undefined;
    // The digits of a text and the rest of it are measured apart: Excel
    // gives them different widths (excelAdvance).
    const measureDigits = (line: string, rest: string): number =>
      rest.length === line.length ? 0 : measure(rest ? line.replace(NON_DIGITS, '') : line);
    const advanceOf = (line: string): NumberTextAdvance => {
      const rest = line.replace(DIGITS, '');
      return { digits: measureDigits(line, rest), rest: rest ? measureRest(rest) : 0 };
    };
    const fits = (text: string): boolean => {
      // One line, as it paints; its line feeds still take room in the test.
      const line = unwrappedLineText(text);
      const rest = line.replace(DIGITS, '');
      const measured: NumberTextAdvance = {
        digits: (line.length - rest.length) * paintedDigit * DIGIT_ALLOWANCE,
        rest: rest ? measureRest(rest) : 0,
        lineFeeds: text.length - line.length,
      };
      // Most numbers have room to spare: theirs need not be measured. They also
      // paint inside the insets of numberPaintRoom, so nothing is narrowed.
      if (paintedDigit > 0 && measured.digits + measured.rest <= availableW - PAINT_INSETS_PX
          && numberTextFits(measured, metric, availableW)) {
        advance = undefined;
        return true;
      }
      measured.digits = measureDigits(line, rest);
      advance = measured.digits + measured.rest;
      return numberTextFits(measured, metric, availableW);
    };
    let shown: boolean;
    let fitted = formatted;
    if (formatted.general) {
      let budget: number | undefined;
      shown = false;
      fitted = fitGeneralNumber(cell, formatted, (text, numberChars, affixes) => {
        budget ??= generalCharBudget(advanceOf(affixes), metric, availableW);
        return shown = numberChars <= budget && fits(text);
      }, rc.regionalFormat);
    } else {
      shown = fits(formatted.text);
      // The repeat character of `*x` is no part of what the cell must hold.
      if (!shown && formatted.required !== undefined && (shown = fits(formatted.required))) {
        fitted = { ...formatted, text: formatted.required };
      }
    }
    if (!shown && plainGeneral && fitted.text.length === 1) {
      shown = true;
      advance = undefined;
    }
    if (shown) fit = { formatted: fitted, shownAdvance: advance };
    // The value stays the cell's text (`onTextRun` reports it); paint fills
    // the cell with '#'.
    else fit = { formatted: { ...formatted, fill: true }, hashCount: hashCount() };
  }
  if (fitFont !== font) ctx.font = fontCss;
  return fit;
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

/**
 * Narrows the context horizontally about `pivotX` so that a text of the
 * measured `advance` takes `room` px. The width test of a number is in
 * Excel's whole-pixel digit widths, and Canvas paints the same digits a few
 * percent wider (`internal/number-cell-width.ts`): a number Excel shows in a
 * column sized to it would otherwise be cut by the cell's clip. The scale is
 * bounded below by about the ratio of the two digit widths.
 */
export function condenseToCell(ctx: CanvasRenderingContext2D, advance: number | undefined, room: number, pivotX: number): void {
  if (advance === undefined || !(room > 0) || advance <= room) return;
  const scale = room / advance;
  ctx.transform(scale, 0, 0, 1, pivotX * (1 - scale), 0);
}

/**
 * Shrink to fit (ECMA-376 §18.8.1 `shrinkToFit`: the text is "shrunk to fit
 * the cell width"): scales the context so that a text of the measured
 * `advance` takes `room` px. Returns whether it did.
 *
 * Windows Excel lowers the font size: `12345` in a column of 1 to 9 characters
 * prints at 0.6 to 10.4 pt with its proportions kept, and at one baseline
 * whatever the size under the default bottom alignment (control workbook of
 * issue #2592, public specimen xlsx-026). So both axes scale, about the
 * baseline of a bottom-aligned line and the anchor of any other. The context
 * must hold the font the text paints in.
 */
export function shrinkToCell(
  ctx: CanvasRenderingContext2D, advance: number, room: number, pivotX: number, geom: RichCellGeom,
): boolean {
  if (!(advance > room) || !(room > 0)) return false;
  const scale = room / advance;
  const { baseline, textY } = singleLineVerticalAnchor(geom);
  let pivotY = textY;
  if (baseline === 'bottom') {
    ctx.textBaseline = 'alphabetic';
    pivotY -= ctx.measureText('0').fontBoundingBoxDescent || 0;
  }
  ctx.transform(scale, 0, 0, scale, pivotX * (1 - scale), pivotY * (1 - scale));
  return true;
}

/** Whether Shrink to fit applies: §18.8.1 "Not applicable when a cell contains
 *  multiple lines of text". A number is one line under Wrap Text too. */
export function shrinksToFit(cell: Cell, xf: CellXf): boolean {
  return !!xf.shrinkToFit && (!xf.wrapText || cell.value.type === 'number');
}

/** The widest insets {@link numberPaintRoom} takes from a cell: the padding
 *  of a cell and one pixel. */
const PAINT_INSETS_PX = 4;

/** The width a one-line number may paint in a cell `cellW` wide: to one
 *  pixel from the edge it runs toward (both edges when centred). */
export function numberPaintRoom(alignH: string, cellW: number, reservedW: number, paddingX: number): number {
  return alignH === 'center' || alignH === 'centerContinuous' ? cellW - 2 : cellW - reservedW - paddingX - 1;
}

/** The `#` fill of a number that does not show: an invalid date or time
 * (issue #1710) or a text wider than its cell (issue #2592).
 * Formatting APIs expose only '#'; painting repeats it in the cell and keeps
 * the marker horizontal even for wrapped or rotated cells.
 *
 * With `counted`, the marks the width test counted are centred in its span,
 * whatever the alignment, indent or icon of the cell: Windows Excel centres
 * them under left, right, center and General alignment, under indents of 1 to
 * 3 and beside an icon (control workbooks of issue #2592; public specimens
 * xlsx-024 and xlsx-026). They are narrowed into the span less `iconW` where
 * Canvas paints them wider; a count of none leaves the cell empty.
 *
 * Without it (a cell the width test does not cover: shrink-to-fit, rotated,
 * fill, justify or distributed), as many marks as the cell's own `cellW`
 * holds inside its padding, from `cx` plus the padding, as before the width
 * test.
 *
 * Either way the count, origin and spacing of the marks do not depend on the
 * canvas, which only bounds the marks that are drawn: `canvasW` is its width
 * in the pixels of `x` (CSS pixels, not the backing store's
 * `ctx.canvas.width`, which is narrower below a device pixel ratio of 1;
 * issue #2613).
 */
export function drawHashFill(
  ctx: CanvasRenderingContext2D,
  cx: number, cy: number, cellW: number, cellH: number,
  alignV: string, font: CellFont, cs: number, canvasW: number, cjkFallback?: CjkLang,
  counted?: { count: number; x: number; width: number; iconW: number },
): void {
  if (counted?.count === 0) return;
  const padding = 3;
  if (!counted && !(cellW - 2 * padding > 0)) return;
  // The marker is text in the cell font like any value (symbol-paint.ts).
  const painted = cellSymbolPaint(ctx, font, '#', cs, cjkFallback);
  if (painted.font !== font) ctx.font = buildFont(ctx, painted.font, cs, cjkFallback, painted.text);
  const hashWidth = ctx.measureText(painted.text).width;
  if (!(hashWidth > 0)) return;
  let count: number;
  let origin: number;
  let step = hashWidth;
  if (counted) {
    count = counted.count;
    const beside = counted.width - counted.iconW;
    const span = beside < hashWidth ? counted.width : beside;
    if (!(span > 0)) return;
    // The inset the span has room for, and one pixel from its right edge.
    const inset = Math.min(padding, span / 4);
    const room = span - inset - Math.min(1, inset);
    step = Math.min(hashWidth, room / count);
    origin = counted.x + (counted.width - count * step) / 2;
    condenseToCell(ctx, count * hashWidth, room, origin);
  } else {
    count = Math.max(1, Math.floor((cellW - 2 * padding) / hashWidth));
    origin = cx + padding;
  }
  const first = Math.max(0, Math.floor(-origin / step));
  const marks = Math.min(count, Math.ceil((canvasW - origin) / step)) - first;
  if (!(marks > 0)) return;
  const left = origin + first * hashWidth;
  ctx.textAlign = 'left';
  const { baseline, textY } = singleLineVerticalAnchor({
    alignH: 'left', alignV, cx, cy, cellW, cellH,
    leftPad: padding, paddingX: padding, paddingY: 2,
  });
  ctx.textBaseline = baseline;
  ctx.fillText(painted.paint('#'.repeat(marks)), left, textY);
}

/**
 * Draw rich text (mixed-font runs, ECMA-376 §18.4.4 r) in a NON-wrapped cell:
 * one line with per-run fonts, line feeds included ({@link unwrappedLineRuns}),
 * anchored by the cell's alignV-dependent baseline (`'top'` at the top padding,
 * `'middle'` at the cell centre, `'bottom'` at the bottom padding).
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
  const { baseline, textY } = singleLineVerticalAnchor(geom);
  drawRichLine(ctx, unwrappedLineRuns(runs), baseFont, geom, cs, dpr, opts, textY, baseline, cjkFallback);
}

/** Lay out and draw a plain wrap-enabled cell value. A value that does not
 *  actually wrap remains a single line and uses the ordinary cell-height
 *  anchor; only two or more produced lines use the design line-box block. */
export function drawWrappedPlainText(
  ctx: CanvasRenderingContext2D,
  text: string,
  textX: number,
  font: CellFont,
  geom: RichCellGeom,
  cs: number,
): void {
  const { alignV, cy, cellH, paddingY } = geom;
  // Wrap and paint with the same resolved Canvas face. A fixed-height cell
  // may clip lines when a substitute is wider, as it would with any wider
  // installed face; narrowing glyphs to an unrelated font's advances makes
  // the substitute itself look distorted and can conceal overflow.
  const lines = wrapTextLines(ctx, text, wrapWidth(geom));
  const lineH = cellLinePx(ctx, font, cs);
  if (lines.length === 1) {
    const { baseline, textY } = singleLineVerticalAnchor(geom);
    ctx.textBaseline = baseline;
    ctx.fillText(lines[0], textX, textY);
    return;
  }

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

/** Height in px of a line of rich text, that of its highest font. */
export function richLinePx(
  ctx: CanvasRenderingContext2D, line: { readonly segments: readonly { readonly font: CellFont }[]; readonly maxFontSize: number },
  baseFont: CellFont, cs: number,
): number {
  return printsText(ctx) && line.segments.length > 0
    ? line.segments.reduce((most, { font }) => Math.max(most, cellLinePx(ctx, font, cs)), 0)
    : cellLinePx(ctx, { ...baseFont, size: line.maxFontSize }, cs);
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
  const rLines = layoutRichTextLines(ctx, runs, baseFont, cs, wrapWidth(geom), cjkFallback);
  // A value that did not break (layoutRichTextLines keeps every hard-break
  // region as a line) is placed as any single line is.
  if (rLines.length === 1) {
    const { baseline, textY } = singleLineVerticalAnchor(geom);
    drawRichSegments(ctx, rLines[0].segments, geom, cs, dpr, opts, textY, baseline, cjkFallback);
    return;
  }
  const totalH = rLines.reduce((s, l) => s + richLinePx(ctx, l, baseFont, cs), 0);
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
    yy += richLinePx(ctx, line, baseFont, cs);
  }
}
