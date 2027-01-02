/** Paragraph runs, advances and line breaking. */
import { containsArabicFallbackText } from '@silurus/ooxml-core/internal/font-stack';
import { FONT_TRACKING_SENTINEL } from '@silurus/ooxml-core/internal/font-measurement-sentinels';
import { preparedPowerPointText } from '../font-display-text.js';
import { fallbackScriptsOf } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import { type TextBody, type Paragraph, asBullet } from '../types';
import {
  EMU_PER_INCH, EMU_PER_PT as PT_TO_EMU, isCjkBreakChar, isComplexScriptCodePoint,
  graphemeClusterOffsets, isSymbolFontFamily, type HyperlinkTarget,
} from '@silurus/ooxml-core';
import { classifyPptxHyperlink } from '../hyperlink';
import { convertedSymbolMetrics, type PowerPointFaceMetrics } from '../powerpoint-line-metrics.js';
import { emptyEastAsianSlotCjkLang, isEastAsianSlotSymbol } from '../east-asian-default.js';
import { runTextFontData, type PptxFontSlot, type PptxTextFontData } from '../run-font-data.js';
import {
  breakDrawingMlText, drawingMlFirstLine, measureDrawingMlAdvance, type DrawingMlInputRun, type DrawingMlTabStop,
} from '@silurus/ooxml-core/internal/drawingml-text';
import { type RenderContext, emuToPx, hexToRgba } from './context.js';
import type { LayoutSegment, LayoutLine } from './text-model.js';
import {
  normalizeFontFamily, buildFont, lineMetricFor, symbolFaceSegments, authoredFamilyOf,
} from './font-stack.js';
import { preparedMath } from './math.js';

/**
 * Stable string key for a {@link HyperlinkTarget} so adjacent same-format runs
 * that carry the SAME link still merge into one segment (classification mints a
 * fresh object per run, so identity comparison would over-split). `undefined`
 * (no link) and any two links with the same kind + destination compare equal.
 */
function hyperlinkKey(t: HyperlinkTarget | undefined): string {
  if (!t) return '';
  return t.kind === 'external' ? `e:${t.url}` : `i:${t.ref}`;
}

/**
 * Lay out a paragraph into display lines.
 * Handles:
 *  - Explicit line breaks (TextRun type='break')
 *  - Space-based word wrap (Latin text)
 *  - Character-level wrap fallback for CJK / words wider than container
 *  - Tab stops (right-aligned and left-aligned)
 *
 * @param marLPx  Paragraph left margin in canvas px (used for tab stop position calculation)
 */
/** True when the paragraph carries a leading marker (char / autoNum / picture
 *  bullet) that occupies the hanging gutter. A picture (`blip`) bullet lives on
 *  the PPTX-widened {@link Bullet}, so narrow via {@link asBullet} rather than
 *  comparing the raw union member. */
export function paragraphHasBullet(para: Paragraph): boolean {
  return (
    para.bullet.type === 'char' ||
    para.bullet.type === 'autoNum' ||
    asBullet(para.bullet).type === 'blip'
  );
}

/** Start of a paragraph's first line (core `drawingMlFirstLine`) in px:
 *  `markerPx` from the leading text edge, `indentPx` for the text from marL.
 *  The indent is shared by the spAutoFit measurement
 *  ({@link naturalWidthExceedsBbox}), the wrap budget ({@link layoutParagraph})
 *  and the draw-side `textXOffset`, so the three paths can never disagree.
 *  Computed in EMU, so that an ordinary hanging gutter leaves exactly 0. */
export function paragraphFirstLine(
  para: Paragraph, markerWidthPx: number, scale: number,
): { markerPx: number; indentPx: number } {
  const start = drawingMlFirstLine(para.marL, para.indent,
    paragraphHasBullet(para) ? markerWidthPx / scale : undefined);
  return { markerPx: emuToPx(start.marker, scale), indentPx: emuToPx(start.text - para.marL, scale) };
}

// The core predicate covers the RTL cs axis. DrawingML also routes Indic and
// Southeast Asian shaping scripts through a:cs when that font slot is present.
const INDIC_CS_GLYPH_RE = /[\p{Script=Devanagari}\p{Script=Thai}\p{Script=Bengali}\p{Script=Tamil}\p{Script=Telugu}\p{Script=Kannada}\p{Script=Malayalam}\p{Script=Gujarati}\p{Script=Gurmukhi}\p{Script=Oriya}\p{Script=Sinhala}\p{Script=Khmer}\p{Script=Lao}\p{Script=Myanmar}\p{Script=Tibetan}]/u;

/** Whether a laid-out line's advance exceeds its text width (a non-wrapping
 * body's line; the first-line indent shift included). */
export function lineOverflowsWidth(
  ctx: CanvasRenderingContext2D,
  entry: { line: LayoutLine; textMaxW: number; textXOffset: number },
): boolean {
  let width = entry.textXOffset;
  for (const seg of entry.line.segments) {
    if (seg.isTab) {
      width += seg.tabWidthPx ?? 0;
    } else if (seg.math) {
      width += (seg.leadingLetterSpacingPx ?? 0) + seg.math.width;
    } else if (seg.text) {
      ctx.font = seg.font;
      width += (seg.leadingLetterSpacingPx ?? 0)
        + measureTextAdvance(ctx, seg.text, seg.letterSpacingPx ?? 0);
    }
  }
  return width > entry.textMaxW + 0.5;
}

/** PowerPoint paints non-zero DrawingML baseline runs at about 65% of their
 * authored size. The authored size still owns line height and baseline offset;
 * this helper is only for the glyph font used by measure and paint. */
function baselineDrawSizePx(authoredSizePx: number, baseline: number | undefined): number {
  return baseline != null && baseline !== 0 ? authoredSizePx * 0.65 : authoredSizePx;
}

/**
 * Decide whether `<a:spAutoFit/>` should let text wrap based on the paragraphs'
 * natural single-line width. Returns true when at least one paragraph would
 * exceed the available text width if rendered without wrapping — that's the
 * cue PowerPoint uses to switch from "grow shape horizontally" to "wrap and
 * grow shape vertically" mode (ECMA-376 §20.1.10.5).
 *
 * The measurement is intentionally conservative: it sums all run widths in a
 * paragraph at the run's own font size, ignoring tab stops and explicit
 * `\t` runs. That matches what PowerPoint compares — "one continuous line
 * of glyphs" — and avoids over-eager wrap when a paragraph is barely wider
 * than the bbox due to font-measurement drift.
 *
 * Known limitation (issue #1006): because tab jumps are ignored here, a tab-led
 * paragraph inside a `spAutoFit` shape whose raw glyph sum fits the box will
 * take the grow-not-wrap path even if its tab-jumped extent would overflow. The
 * adjudicated fixtures use `noAutofit`; spAutoFit + tab is unadjudicated and left
 * as documented behaviour rather than guessed.
 */
export function naturalWidthExceedsBbox(
  ctx: CanvasRenderingContext2D,
  body: TextBody,
  bw: number,
  lPad: number,
  rPad: number,
  scale: number,
  rc: RenderContext,
  slideNumber?: number,
  /** Advance of a paragraph's list marker, px. */
  markerWidth: (para: Paragraph) => number = () => 0,
): boolean {
  const bodyDefaultFontPx = (body.defaultFontSize ?? 18) * PT_TO_EMU * scale;
  for (const para of body.paragraphs) {
    const marLPx = emuToPx(para.marL, scale);
    const marRPx = emuToPx(para.marR, scale);
    // The amount the wrap and draw passes use, so the measurement can't
    // disagree with what actually renders.
    const firstLineIndent = paragraphFirstLine(para, markerWidth(para), scale).indentPx;
    const textMaxW = bw - lPad - rPad - marLPx - marRPx - firstLineIndent;
    // Measure the input runs that layoutParagraph breaks and paint draws, so
    // each character is measured in its own font slot (ea/cs/sym faces and
    // their application defaults), not in the run's Latin face.
    const { input } = paragraphInputRuns(
      para,
      para.defFontSize != null ? para.defFontSize * PT_TO_EMU * scale : bodyDefaultFontPx,
      '', scale, body.defaultBold ?? false, body.defaultItalic ?? false, 1, slideNumber, rc, false, ctx,
    );
    let lineW = 0;
    const withinRun = rc.tableRowHeightRule === 'fixedUnlessSlack';
    let previous: LayoutSegment | undefined;
    for (const item of input) {
      if (item.type !== 'text') {
        previous = undefined;
        continue;
      }
      ctx.font = item.style.font;
      const letterSpacingPx = item.style.letterSpacingPx ?? 0;
      lineW += measureTextAdvance(ctx, item.text, letterSpacingPx);
      // As in layoutParagraph's fit.
      if (!withinRun) lineW += Math.min(0, letterSpacingPx) + Math.max(0, previous?.letterSpacingPx ?? 0);
      else if (previous?.sourceRunId === item.style.sourceRunId) lineW += letterSpacingPx;
      previous = item.style;
      if (lineW > textMaxW) return true;
    }
  }
  return false;
}

/** Number of Unicode code points in `s` (NOT UTF-16 code units). Used only by
 *  text paths that deliberately paint per code point (WordArt / vertical text)
 *  and by the fallback for Canvas implementations without native
 *  `letterSpacing`. Native horizontal text uses {@link measureTextAdvance} so
 *  the browser's shaping-cluster boundaries remain authoritative. */
export function codePointCount(s: string): number {
  let n = 0;
  for (const _ of s) n++;
  return n;
}

const nativeLetterSpacingSupport = new WeakMap<CanvasRenderingContext2D, boolean>();

/** Detect real Canvas letter-spacing support, rather than accepting an expando
 * or an inert test-double property. The result is stable for a context and is
 * shared by measurement and paint so their fallback choice cannot diverge. */
export function hasNativeLetterSpacing(ctx: CanvasRenderingContext2D): boolean {
  const cached = nativeLetterSpacingSupport.get(ctx);
  if (cached != null) return cached;

  const spacingCtx = ctx as CanvasRenderingContext2D & { letterSpacing?: string };
  const previous = spacingCtx.letterSpacing;
  if (typeof previous !== 'string') {
    nativeLetterSpacingSupport.set(ctx, false);
    return false;
  }

  let supported = false;
  try {
    spacingCtx.letterSpacing = '0px';
    const natural = ctx.measureText(FONT_TRACKING_SENTINEL).width;
    spacingCtx.letterSpacing = '1px';
    const tracked = ctx.measureText(FONT_TRACKING_SENTINEL).width;
    supported = Number.isFinite(natural) && Number.isFinite(tracked) && tracked !== natural;
  } catch {
    supported = false;
  } finally {
    try { spacingCtx.letterSpacing = previous || '0px'; } catch { /* inert implementation */ }
  }
  nativeLetterSpacingSupport.set(ctx, supported);
  return supported;
}

/** Measure the Canvas advance with the tracking derived from DrawingML
 * `rPr@spc`. Native `measureText()` uses the same shaping clusters as paint,
 * which matters for combining sequences, emoji ZWJ runs, flags, and Indic
 * conjuncts. Canvas includes one trailing spacing unit in its reported width;
 * DrawingML spacing is only between characters in the run, so remove that
 * terminal unit. Older/inert implementations use the same n-1 code-point
 * approximation as the manual paint fallback. */
export function measureTextAdvance(
  ctx: CanvasRenderingContext2D,
  text: string,
  letterSpacingPx: number,
): number {
  const spacingCtx = ctx as CanvasRenderingContext2D & { letterSpacing?: string };
  const previous = spacingCtx.letterSpacing;
  if (letterSpacingPx !== 0 && hasNativeLetterSpacing(ctx)) {
    try {
      spacingCtx.letterSpacing = `${letterSpacingPx}px`;
      const tracked = ctx.measureText(text).width;
      if (Number.isFinite(tracked)) {
        return text.length > 0 ? tracked - letterSpacingPx : tracked;
      }
    } finally {
      try { spacingCtx.letterSpacing = previous || '0px'; } catch { /* inert implementation */ }
    }
  }
  const internalBoundaries = Math.max(0, codePointCount(text) - 1);
  return ctx.measureText(text).width + letterSpacingPx * internalBoundaries;
}

/** The advance of a laid-out segment, or of `text`, a part of it. */
export function segmentAdvance(ctx: CanvasRenderingContext2D, seg: LayoutSegment, text = seg.text): number {
  return seg.uprightDigits
    ? seg.uprightDigits.ascent + seg.uprightDigits.descent
    : measureTextAdvance(ctx, text, seg.letterSpacingPx ?? 0);
}

/** The digit extent of the current font in a line of vertical table text. */
function digitExtent(ctx: CanvasRenderingContext2D, sizePx: number): { ascent: number; descent: number } {
  const metrics = ctx.measureText('0');
  const ascent = metrics.fontBoundingBoxAscent;
  const descent = metrics.fontBoundingBoxDescent;
  return ascent > 0 && descent >= 0 ? { ascent, descent } : { ascent: sizePx, descent: 0 };
}

/**
 * Upright digits, two at a time from the start of `text`, and what is between.
 * A digit that carries a mark (a keycap emoji, say) is no digit here.
 */
function digitPieces(text: string): string[] {
  return text.match(/(?:[0-9](?!\p{M})){1,2}|(?:[^0-9]|[0-9](?=\p{M}))+/gu) ?? [text];
}
const isDigitPiece = (text: string): boolean => /^[0-9]{1,2}$/.test(text);

/** The styles of the runs whose first digit follows a digit of the run before:
 * a pair never spans two runs, so such a run opens its own segment. */
function digitSeams(input: readonly DrawingMlInputRun<LayoutSegment>[]): Set<LayoutSegment> {
  const seams = new Set<LayoutSegment>();
  let afterDigit = false;
  for (const run of input) {
    if (run.type !== 'text') afterDigit = false;
    else if (run.text) {
      if (afterDigit && /^[0-9]/.test(run.text)) seams.add(run.style);
      afterDigit = /[0-9]$/.test(run.text);
    }
  }
  return seams;
}

/**
 * A partly measured face (PowerPointFaceMetrics.partial) sizes a paragraph's
 * text in one Canvas font only when the measured part paints all of it. With
 * one uncovered cluster all of that text keeps the ordinary line model, as an
 * unmeasured face does: runs merge, justify, highlight and seat their lines
 * alike whichever letters the measured part happens to hold.
 */
function wholeFontMetrics(input: readonly DrawingMlInputRun<LayoutSegment>[]): void {
  if (!input.some((run) => run.type === 'text' && run.style.lineMetric?.partial)) return;
  const metrics = new Map<string, PowerPointFaceMetrics | undefined>();
  for (const run of input) {
    if (run.type !== 'text') continue;
    const { font, lineMetric } = run.style;
    if (!metrics.has(font)) metrics.set(font, lineMetric);
    else if (metrics.get(font) !== lineMetric) metrics.set(font, undefined);
  }
  for (const run of input) {
    if (run.type === 'text' && run.style.lineMetric?.partial) run.style.lineMetric = metrics.get(run.style.font);
  }
}

/**
 * PowerPoint's input phase for the shared DrawingML text phases: resolves the
 * presentation theme, run formatting, fields, symbols and equation rasters
 * into core input runs. Horizontal layout (`layoutParagraph`) and stacked
 * vertical layout (`stacked-text.ts`) break the same runs.
 */
export function paragraphInputRuns(
  para: Paragraph,
  defaultFontSizePx: number,
  defaultColor: string,
  scale: number,
  defaultBold: boolean,
  defaultItalic: boolean,
  fontScale: number,
  slideNumber: number | undefined,
  rc: RenderContext,
  /** Horizontal layout only: see {@link powerPointKinsokuAcrossRuns}. */
  quoteSeams = false,
  measureCtx?: CanvasRenderingContext2D,
): {
  input: DrawingMlInputRun<LayoutSegment>[];
  sameStyle: (a: LayoutSegment, b: LayoutSegment) => boolean;
  /** Line-metric mark of each a:br, keyed by its input index. */
  breakMarks: Map<number, LayoutSegment>;
} {
  const input: DrawingMlInputRun<LayoutSegment>[] = [];
  // Grapheme clusters are segmented once over the paragraph's text, not per
  // run, so an extender (combining mark, variation selector, ZWJ, trailing
  // jamo) that opens a run joins its base in the previous run's last segment.
  // A cluster is one glyph and can carry only one format, so the carried
  // extenders take the base run's formatting (font slot, colour, link,
  // spacing). A line break or equation (an LF in the joined text) ends a
  // cluster. The boundary list is walked with one forward pointer, so the
  // phase stays linear in the paragraph length however the runs are cut.
  const runTexts = para.runs.map((run) => {
    if (run.type !== 'text') return null;
    return preparedPowerPointText(run, slideNumber);
  });
  const runStarts: number[] = [];
  let joinedText = '';
  for (const text of runTexts) {
    runStarts.push(joinedText.length);
    joinedText += text ?? '\n';
  }
  const clusterBounds = graphemeClusterOffsets(joinedText);
  clusterBounds.push(joinedText.length);
  let boundIndex = 0;
  /** The first cluster boundary at or after `pos`; the pointer only moves forward. */
  const boundaryFrom = (pos: number): number => {
    while (boundIndex < clusterBounds.length && clusterBounds[boundIndex] < pos) boundIndex++;
    return boundIndex < clusterBounds.length ? clusterBounds[boundIndex] : joinedText.length;
  };
  // The previous text run's last emitted segment, the base of a carried cluster.
  let seam: { text: string } | null = null;
  // The line-metric mark of every a:br, keyed by its input index (see
  // `followingMark` in layoutParagraph).
  const breakMarks = new Map<number, LayoutSegment>();
  const equations = rc.math && preparedMath(rc.math);
  // Runtime recovery is library policy; Part 3 §§9.3–9.4 defines a complete
  // MCE alternative, never a per-equation preview. Prefix counts make nested
  // branch failure checks linear. The outermost failed range wins (the parser
  // emits inner alternatives first, including equal ranges), suppressing
  // even successfully converted Choice equations, without rewriting the model
  // or shifting the source run IDs of surrounding text. Both horizontal and
  // stacked layout consume this same projection.
  let previews: Map<number, { end: number; text: string }> | undefined;
  if (para.mathFallbacks?.length) {
    previews = new Map();
    const failures = [0];
    for (const run of para.runs) {
      failures.push(failures[failures.length - 1]
        + (run.type === 'math' && equations?.failed.has(run.nodes) ? 1 : 0));
    }
    for (const fallback of para.mathFallbacks) {
      const { start, end } = fallback;
      if (Number.isInteger(start) && Number.isInteger(end) && start >= 0
        && end <= para.runs.length && end > start && para.runs[start].type === 'math'
        && failures[end] > failures[start] && end >= (previews.get(start)?.end ?? start)) {
        previews.set(start, fallback);
      }
    }
  }
  let previewEnd = 0;
  for (const [sourceRunId, run] of para.runs.entries()) {
    if (sourceRunId < previewEnd) continue;
    const preview = previews?.get(sourceRunId);
    if (preview) previewEnd = preview.end;
    if (run.type !== 'text') seam = null;
    if (run.type === 'break') {
      const sizePx = run.fontSize != null
        ? run.fontSize * PT_TO_EMU * scale * fontScale : defaultFontSizePx;
      const family = normalizeFontFamily(run.fontFamily ?? para.defFontFamily ?? null, rc);
      const bold = run.bold ?? para.defBold ?? defaultBold;
      const italic = run.italic ?? para.defItalic ?? defaultItalic;
      const breakFontData = runTextFontData(run.characterChildAttributes, 'latin', run.fontFamily ?? para.defFontFamily);
      const style: LayoutSegment | undefined = run.fontSize != null || run.fontFamily != null
        || run.bold != null || run.italic != null
        ? {
            text: '', sizePx, color: defaultColor,
            font: buildFont(bold, italic, sizePx, family, rc, ''),
            underline: false, strikethrough: false,
            lineMetric: lineMetricFor(family, bold, italic, rc, measureCtx, breakFontData),
          }
        : undefined;
      breakMarks.set(input.length, {
        text: '', sizePx, color: defaultColor,
        font: buildFont(bold, italic, sizePx, family, rc, ''),
        underline: false, strikethrough: false,
        lineMetric: lineMetricFor(family, bold, italic, rc, measureCtx, breakFontData),
        markFace: { family, bold, italic },
      });
      input.push({ type: 'break', style });
      continue;
    }
    if (run.type === 'math') {
      // Each m:oMath of one m:oMathPara stands on its own line.
      const continues = (run as { __continues?: true }).__continues;
      if (continues) input.push({ type: 'break' });
      const render = preview ? undefined : equations?.renders.get(run.nodes);
      const emPx = run.fontSize != null
        ? run.fontSize * PT_TO_EMU * scale * fontScale : defaultFontSizePx;
      const unavailable = !!preview || (!render && !!equations?.failed.has(run.nodes));
      const fallbackText = preview?.text ?? (unavailable ? run.fallbackText : undefined);
      if (measureCtx) measureCtx.font = `${emPx}px sans-serif`;
      const width = render ? render.widthEm * emPx : unavailable
        ? measureCtx?.measureText(fallbackText ?? 'Equation unavailable').width ?? 0 : 0;
      const style: LayoutSegment = {
        text: '', font: `${emPx}px sans-serif`, sizePx: emPx,
        color: run.color ? hexToRgba(run.color) : defaultColor,
        underline: false, strikethrough: false,
        math: {
          nodes: run.nodes, render, display: run.display, width,
          jc: (run as { __jc?: string }).__jc,
          continues,
          ascent: render ? render.ascentEm * emPx : unavailable ? emPx : 0,
          descent: render ? render.descentEm * emPx : 0,
          fallbackText, unavailable,
        },
      };
      input.push({ type: 'object', width, style, display: run.display });
      continue;
    }

    const sizePx = run.fontSize != null
      ? run.fontSize * PT_TO_EMU * scale * fontScale : defaultFontSizePx;
    const drawSizePx = baselineDrawSizePx(sizePx, run.baseline ?? undefined);
    const family = normalizeFontFamily(run.fontFamily ?? para.defFontFamily ?? null, rc);
    const familySym = run.fontFamilySym ? normalizeFontFamily(run.fontFamilySym, rc) : null;
    const bold = run.bold ?? para.defBold ?? defaultBold;
    const italic = run.italic ?? para.defItalic ?? defaultItalic;
    let rawText = runTexts[sourceRunId] ?? '';
    // The parser resolves the ea/cs faces, theme script fonts included. An
    // empty slot takes PowerPoint's application default, never the Latin
    // face (issue #1627). The default tier is chosen from the run's whole
    // East Asian text, before any leading cluster joins the previous seam.
    // An empty East Asian slot names no face: its text paints with the Latin
    // stack, whose CJK chain follows the run's lang, its Kana, or the
    // presentation fallback (east-asian-default.ts; the preload resolves the
    // same language).
    const familyEa = run.fontFamilyEa ? normalizeFontFamily(run.fontFamilyEa, rc) : family;
    const emptyEaLang = run.fontFamilyEa ? null : emptyEastAsianSlotCjkLang(
      [...rawText].filter((ch) => isCjkBreakChar(ch.codePointAt(0) ?? 0)).join(''),
      run.lang, rc.cjkFallback,
    );
    const familyCs = run.fontFamilyCs ? normalizeFontFamily(run.fontFamilyCs, rc) : null;
    // Offset of rawText's first code unit in the joined paragraph text.
    let runOffset = runStarts[sourceRunId];
    const runEnd = runOffset + rawText.length;
    if (seam && rawText) {
      const firstEnd = Math.min(boundaryFrom(runOffset), runEnd);
      if (firstEnd > runOffset) {
        seam.text += rawText.slice(0, firstEnd - runOffset);
        rawText = rawText.slice(firstEnd - runOffset);
        runOffset = firstEnd;
      }
    }
    // Each slot reads only its own element's data (a:latin / a:ea / a:cs):
    // one face named by two slots still takes each slot's own charset. The
    // data is the authored face's: a deck-embedded face's private alias
    // (normalizeFontFamily) only measures and paints, so the record is read
    // under the authored typeface.
    const childAttributes = run.characterChildAttributes;
    // Asked for every cluster: one answer per slot and face of the run.
    const fontData = new Map<string, PptxTextFontData | undefined>();
    const fontDataFor = (slot: PptxFontSlot, face: string | null | undefined): PptxTextFontData | undefined => {
      if (!childAttributes?.[slot] || !face) return undefined;
      const key = `${slot}\0${face}`;
      if (!fontData.has(key)) fontData.set(key, runTextFontData(childAttributes, slot, authoredFamilyOf(face, rc)));
      return fontData.get(key);
    };
    const eaSlot: PptxFontSlot = run.fontFamilyEa ? 'ea' : 'latin';
    // One face for both slots keeps one stack, so mixed text stays one segment.
    const ownEaFace = eaSlot === 'ea' && familyEa !== family;
    const eaRc = emptyEaLang ? { ...rc, cjkFallback: emptyEaLang } : rc;
    const eaFont = buildFont(bold, italic, drawSizePx, familyEa, eaRc, rawText, fontDataFor(eaSlot, familyEa),
      ownEaFace);
    // Font stacks whose visual substitute is script-scoped must be resolved
    // from the grapheme cluster they paint, not the whole source run. A mixed
    // Arabic/Latin DrawingML run is still one authored run, but Noto Arabic is
    // only a substitute for its Arabic glyphs; letting the Arabic half enable
    // that face for the whole run also paints and measures the Latin half in
    // Noto Arabic. The cluster loop below is already the font-slot boundary, so
    // caching by the resulting stack preserves clusters without inventing a
    // second text segmentation policy.
    const stackFonts = new Map<string, string>();
    const stackFontFor = (slot: PptxFontSlot, face: string, text: string) => {
      // `buildFont` depends on text only through these script predicates. Keep
      // cache cardinality bounded by face/script class, not grapheme count.
      const key = `${slot}\0${face}\0${fallbackScriptsOf(text).join(',')}`
        + `\0${containsArabicFallbackText(text) ? 1 : 0}`;
      const cached = stackFonts.get(key);
      if (cached !== undefined) return cached;
      const built = buildFont(bold, italic, drawSizePx, face, rc, text, fontDataFor(slot, face), slot === 'ea' && ownEaFace);
      stackFonts.set(key, built);
      return built;
    };
    // An empty cs slot names no face: its text paints with the run's Latin
    // face and that face's own data (east-asian-default.ts), whose script
    // fallbacks reach the library face of the text's script.
    const csSlot: PptxFontSlot = run.fontFamilyCs ? 'cs' : 'latin';
    const csFontFor = (face: string, text: string) =>
      stackFontFor(csSlot, face, text);
    const letterSpacingPx = (run.letterSpacing ?? 0) * PT_TO_EMU * scale;
    // [MS-ODRAWXML] a14:hlinkClr val="tx": the hyperlink keeps the text colour
    // its run inherits instead of the theme hlink colour.
    const hyperlinkMasksFill = run.hyperlink && !run.hyperlinkUsesTextFill;
    const gradientFill = !hyperlinkMasksFill && !run.noFill && run.glyphFill?.fillType === 'gradient'
      ? run.glyphFill : undefined;
    const fallbackStop = gradientFill?.stops[0];
    const color = run.color ? hexToRgba(run.color)
      : fallbackStop ? hexToRgba(fallbackStop.color)
      : hyperlinkMasksFill && rc.themeHlinkColor
        ? hexToRgba(rc.themeHlinkColor) : defaultColor;
    const baseStyle: LayoutSegment = {
      // `emitGroup` installs the cluster-scoped resolved font.
      text: '', font: '', sizePx, drawSizePx, color,
      // PowerPoint's default hyperlink theme colour masks the authored fill.
      // Reapplying the text fill writes hlinkClr="tx".
      patternFill: hyperlinkMasksFill ? undefined : run.patternFill,
      gradientFill,
      noFill: run.noFill,
      underline: run.underline || run.hyperlink !== undefined,
      underlineStyle: run.underlineStyle,
      underlineColor: run.underlineColor ? hexToRgba(run.underlineColor) : undefined,
      underlineFill: run.underlineFill,
      underlineLine: run.underlineLine,
      underlineLineNoFill: run.underlineLineNoFill,
      strikethrough: run.strikethrough,
      strikeDouble: run.strikeDouble === true,
      letterSpacingPx: letterSpacingPx || undefined,
      sourceRunId,
      lang: run.lang,
      baseline: run.baseline ?? undefined,
      shadow: run.shadow,
      reflection: run.reflection,
      outline: run.outline,
      highlight: run.highlight ? hexToRgba(run.highlight) : undefined,
      hyperlink: classifyPptxHyperlink(run.hyperlink),
    };
    // rPr/ea and rPr/sym are presentation-only font slots. Split solely where
    // the selected font changes, leaving run seams and break policy to core.
    let group = '';
    let groupFont = '';
    let groupShare: PowerPointFaceMetrics | undefined;
    // A partly measured face never splits a run: its segments break where they
    // would without a metric (wholeFontMetrics settles which metric they keep).
    const splitShare = (share: PowerPointFaceMetrics | undefined) => share?.partial ? undefined : share;
    let groupFamily = family;
    let groupSymbol = false;
    const latinShare = lineMetricFor(family, bold, italic, rc, measureCtx, fontDataFor('latin', family)) ?? null;
    const emitGroup = () => {
      if (group) {
        input.push({ type: 'text', text: group,
          style: { ...baseStyle, font: groupFont, lineMetric: groupShare,
            ...(groupSymbol ? { lineMetricMark: latinShare ?? undefined } : { lineMetricLatin: latinShare }), faceFamily: groupFamily, faceFamilyLatin: family,
            fontLatin: stackFontFor('latin', family, '') } });
      }
      group = '';
    };
    // Slots are chosen per grapheme cluster from its base character, so a
    // combining mark, variation selector, ZWJ or other extender stays in its
    // base's font segment and a cluster never straddles two segments (one
    // stacked cell, one shaped horizontal glyph). An empty ea/cs slot draws
    // in PowerPoint's application default (issue #1627).
    // Whether the run's Latin face is symbol-encoded: one answer per run.
    const runLatinSymbol = isSymbolFontFamily(authoredFamilyOf(family, rc));
    let clusterStart = 0;
    let emitted = false;
    let lastCluster = '';
    const runQuoteSeams = quoteSeams && QUOTE_SEAM_LANG_RE.test(run.lang ?? '');
    while (clusterStart < rawText.length) {
      const clusterEnd = Math.min(boundaryFrom(runOffset + clusterStart + 1), runEnd) - runOffset;
      const cluster = rawText.slice(clusterStart, clusterEnd);
      const within = { run: rawText, at: clusterStart };
      clusterStart = clusterEnd;
      emitted = true;
      const ch = String.fromCodePoint(cluster.codePointAt(0) ?? 0);
      let glyph = cluster;
      const cp = ch.codePointAt(0) ?? 0;
      // An East Asian-slot symbol resolves its stack from its own cluster, so
      // the run's other scripts never pick its fallback face.
      const eaSymbol = !isCjkBreakChar(cp) && !!run.fontFamilyEa && isEastAsianSlotSymbol(cp, run.lang);
      const eaGlyph = eaSymbol || isCjkBreakChar(cp);
      const csGlyph = isComplexScriptCodePoint(cp) || INDIC_CS_GLYPH_RE.test(ch);
      const csFace = csGlyph ? familyCs ?? family : family;
      let font = eaSymbol ? stackFontFor('ea', familyEa, cluster)
        : eaGlyph ? eaFont : csGlyph ? csFontFor(csFace, cluster) : stackFontFor('latin', family, cluster);
      let face = eaGlyph ? familyEa : csFace;
      let symbolGlyph = false;
      // Measured in the stack that paints the cluster (`font` above).
      let share = lineMetricFor(face, bold, italic, eaGlyph ? eaRc : rc, measureCtx,
        fontDataFor(eaGlyph ? eaSlot : csGlyph ? csSlot : 'latin', face), cluster, font, within);
      // ECMA-376 §21.1.2.3.10: a:sym draws the F0-shifted symbol codes; a
      // symbol Latin face (§21.1.2.3.7) draws them and its bare codes. Each
      // is judged against the face this render selects (symbolFaceSegments).
      const puaCode = cp >= 0xf020 && cp <= 0xf0ff;
      const latinSymbol = !eaGlyph && !csGlyph && runLatinSymbol;
      const symbolFamily = puaCode ? familySym ?? (latinSymbol ? family : null)
        : latinSymbol && cp > 0x20 && cp <= 0xff ? family : null;
      if (symbolFamily) {
        // Kept, a PUA code paints in the symbol family's own stack and a bare
        // code in the run's.
        const keptFont = puaCode ? buildFont(bold, italic, drawSizePx, symbolFamily, rc, ch) : font;
        const segments = symbolFaceSegments(ch, symbolFamily, bold, italic, rc, keptFont, !puaCode);
        const converted = segments.some((part) => part.mapped);
        if (converted || puaCode) {
          glyph = segments.map((part) => part.text).join('') + cluster.slice(ch.length);
          font = buildFont(bold, italic, drawSizePx,
            converted ? 'sans-serif' : symbolFamily, rc, glyph);
          symbolGlyph = true;
          // The symbol font sizes the line, whether the host paints it or its
          // converted text, and the run's latin face does not beside it
          // (PowerPoint's PDFs of 20 and 32 pt symbols of five fonts between
          // runs of 20 pt Arial).
          share = converted ? convertedSymbolMetrics(authoredFamilyOf(symbolFamily, rc))
            : lineMetricFor(symbolFamily, bold, italic, rc, measureCtx, undefined, glyph, font);
          face = converted ? 'sans-serif' : symbolFamily;
        } else if (segments[0]!.text !== ch) {
          // A kept bare code written F0-shifted (core symbol-font.ts): the
          // same glyph in this very font, which no direction mirrors.
          glyph = segments[0]!.text + cluster.slice(ch.length);
        }
      }
      // A Latin-slot curly quote next to an ideograph is a slot seam even when
      // both slots resolve to this font, in the measured en-US/ja-JP runs only
      // (see QUOTE_SEAM_LANG_RE). The pieces keep one style, so measure and
      // paint coalesce them; only the break phase sees the seam.
      const quoteSeam = runQuoteSeams && (
        (isKinsokuQuote(cluster) && isKinsokuIdeograph(lastCluster))
        || (isKinsokuQuote(lastCluster) && isKinsokuIdeograph(cluster)));
      if (group && (font !== groupFont || splitShare(share) !== splitShare(groupShare) || quoteSeam)) emitGroup();
      groupShare = !group || groupShare === share ? share : undefined;
      group += glyph;
      groupFont = font;
      groupSymbol = symbolGlyph;
      groupFamily = face;
      lastCluster = cluster;
    }
    emitGroup();
    if (emitted) {
      const last = input[input.length - 1];
      seam = last?.type === 'text' ? last : null;
    }
  }

  wholeFontMetrics(input);

  const sameStyle = (a: LayoutSegment, b: LayoutSegment): boolean =>
    a.font === b.font && a.color === b.color && a.patternFill === b.patternFill && a.gradientFill === b.gradientFill
    && a.noFill === b.noFill && a.sizePx === b.sizePx
    && a.drawSizePx === b.drawSizePx && a.underline === b.underline
    && a.underlineStyle === b.underlineStyle
    && a.underlineColor === b.underlineColor
    && a.underlineFill === b.underlineFill
    && a.underlineLine === b.underlineLine
    && a.underlineLineNoFill === b.underlineLineNoFill
    && a.strikethrough === b.strikethrough && a.strikeDouble === b.strikeDouble
    && a.letterSpacingPx === b.letterSpacingPx && a.baseline === b.baseline
    && a.shadow === b.shadow && a.reflection === b.reflection
    && a.outline === b.outline && a.highlight === b.highlight
    && hyperlinkKey(a.hyperlink) === hyperlinkKey(b.hyperlink)
    && (!a.letterSpacingPx || a.sourceRunId === b.sourceRunId)
    // Every face that sizes the PowerPoint line box is part of the key: two
    // runs drawn in the same face but carrying different latin slots must
    // stay apart, or the merged segment would drop one slot's share and a
    // purely visual difference (colour) would decide the line height.
    && a.lineMetric === b.lineMetric
    && a.lineMetricLatin === b.lineMetricLatin && a.lineMetricMark === b.lineMetricMark;
  return { input, sameStyle, breakMarks };
}

/**
 * Whether kinsoku continues across an input-run seam (authored runs, or the
 * font-slot segments of one run). DrawingML specifies no kinsoku rule beyond
 * a:pPr@eaLnBrk (§21.1.2.2.7), and rPr@lang (§21.1.2.3.9) only names the run
 * language. Observed PowerPoint behavior (issue #1653, controls K00–K23):
 * Arial in every slot, eaLnBrk="1", 20 pt, boxes 24/30/40 pt wide, with a
 * curly quote next to ideographs in one run and split over two runs. Each
 * two-run case breaks like its one-run twin. Under ja-JP, an opening quote
 * never ends a line and a closing quote never starts one, even at the seam.
 * Under en-US, neither rule applies to the quotes. Under en-US our curly
 * quotes paint in the Latin slot; under ja/ko/zh with a resolved East Asian
 * face they paint in the East Asian slot (isEastAsianSlotSymbol). The
 * horizontal input adapter keeps a seam in both measured languages even when
 * the quote and the ideograph share one font, so the language alone decides
 * it. Limits: only
 * the observed curly-quote/ideograph seams where both runs are Japanese join;
 * other punctuation keeps its old boundary. Retraction never crosses another
 * seam unless that seam meets this same rule. Mixed-language seams and runs
 * without lang keep the seam boundary, as C08 observed; a ko/zh quote that
 * shares the ideographs' East Asian face has no seam and keeps in-run kinsoku. Vertical (stacked) text and XLSX shapes have no such controls and
 * are not wired.
 */
const JAPANESE_LANG_RE = /^ja(?:[-_]|$)/i;
/** The one-face quote seam is added only for the two run languages the
 * controls measured, compared case-insensitively. Any other or absent lang
 * keeps one segment, so its quotes keep the in-run kinsoku they had before. */
const QUOTE_SEAM_LANG_RE = /^(?:en-US|ja-JP)$/i;
function isKinsokuQuote(text: string): boolean {
  return text === '“' || text === '”';
}
function isKinsokuIdeograph(text: string): boolean {
  return /^\p{Script=Han}/u.test(text);
}
function powerPointKinsokuAcrossRuns(
  left: LayoutSegment, right: LayoutSegment, leftText: string, rightText: string,
): boolean {
  return JAPANESE_LANG_RE.test(left.lang ?? '') && JAPANESE_LANG_RE.test(right.lang ?? '')
    && ((isKinsokuQuote(leftText) && isKinsokuIdeograph(rightText))
      || (isKinsokuIdeograph(leftText) && isKinsokuQuote(rightText)));
}

/**
 * A paragraph's tab stops in px from the leading text-inset edge: its
 * `a:tabLst` (ECMA-376 §21.1.2.2.13) and marL, where PowerPoint and Excel stop
 * a first line that hangs before it, whatever the list holds; a stop authored
 * at that position keeps its alignment. In a right-to-left paragraph the
 * distances run from the right edge, and `algn` l and r still name the
 * physical side of the text that meets the stop (their PDFs). These rules are
 * Office's, so only input admitted by the PPTX parser has them, like the
 * lone-tab rule. Another producer states such a stop in the model
 * instead; there it is as implicit as here, so the wrapping of an authored tab
 * cell does not apply to it either.
 */
export function paragraphTabStops(para: Paragraph, scale: number, rc: RenderContext): DrawingMlTabStop[] {
  const mirrored = para.rtl && rc.loneTabAtLeftStop ? { l: 'r', r: 'l' } as Record<string, string> : undefined;
  const stops: DrawingMlTabStop[] = (para.tabStops ?? []).map((stop) => ({
    pos: emuToPx(stop.pos, scale), algn: mirrored?.[stop.algn] ?? stop.algn,
  }));
  if (para.indent < 0 && para.marL > 0) {
    const margin = emuToPx(para.marL, scale);
    if (rc.loneTabAtLeftStop) {
      if (!stops.some((stop) => stop.pos === margin)) stops.push({ pos: margin, algn: 'l', implicit: true });
    } else if (!para.rtl && stops.length === 1 && stops[0].pos === margin && stops[0].algn === 'l') {
      stops[0].implicit = true;
    }
  }
  return stops;
}

/**
 * PowerPoint adapter for the shared DrawingML text phases. It resolves the
 * presentation theme, run formatting, fields, symbols, and equation rasters;
 * the core owns all soft break decisions. The resulting LayoutLine retains
 * PowerPoint's paint metadata for renderTextBody.
 */
export function layoutParagraph(
  ctx: CanvasRenderingContext2D,
  para: Paragraph,
  maxWidthPx: number,
  defaultFontSizePx: number,
  defaultColor: string,
  scale: number,
  marLPx: number,
  defaultBold: boolean = false,
  defaultItalic: boolean = false,
  fontScale: number = 1.0,
  slideNumber?: number,
  rc: RenderContext = { themeMajorFont: null, themeMinorFont: null, dpr: 1 },
  firstLineIndentPx: number = 0,
  keepTerminalSpaces: boolean = false,
  // Vertical (`eaVert`, `mongolianVert`) table text: ASCII digits stand
  // upright, two side by side in one position of the line, as long as the
  // font's line is high. Pairs start with the digits of a run, and no rule
  // breaks a line inside one. Letters and punctuation stay sideways, and a
  // shape's vertical text lays its digits on their side too (PowerPoint's
  // PDFs of both).
  uprightDigits: boolean = false,
): LayoutLine[] {
  const { input, sameStyle, breakMarks } = paragraphInputRuns(
    para, defaultFontSizePx, defaultColor, scale, defaultBold, defaultItalic, fontScale, slideNumber, rc, true, ctx,
  );
  // A break after a display equation ends its line and opens no empty one
  // (PowerPoint's PDF, a:br last in the paragraph).
  let last = input.length - 1;
  if (input[last]?.type === 'break') {
    let item: (typeof input)[number] | undefined;
    do item = input[--last]; while (item?.type === 'text' && !item.text);
    if (item?.type === 'object' && item.display) input.length = last + 1;
  }
  // Two display equations beside each other share a line (PDF: two m:oMathPara
  // in one paragraph), so neither opens its own. Stacked text is not measured
  // and keeps a column for each.
  for (const item of input) if (item.type === 'object') item.display = false;
  // rPr@spc follows every glyph with its own run's value, at the end of a run
  // and of a line as well, and PowerPoint fits the line with it, positive or
  // negative (its PDFs). The fit here deliberately leaves out a positive one
  // after the last glyph: host fonts are often a fraction wider than the
  // authored one, and a title that just fits would break inside a word.
  // The application whose table rows follow their own rule spaces only between
  // the characters of one run.
  const withinRun = rc.tableRowHeightRule === 'fixedUnlessSlack';
  const seams = uprightDigits ? digitSeams(input) : undefined;
  const broken = breakDrawingMlText(input, {
    maxWidth: maxWidthPx,
    firstLineIndent: firstLineIndentPx,
    measureText(text, style) {
      ctx.font = style.font;
      const spacing = style.letterSpacingPx ?? 0;
      const trailing = withinRun || !text ? 0 : Math.min(0, spacing);
      if (!uprightDigits || !/[0-9]/.test(text)) return measureDrawingMlAdvance(ctx, text, spacing) + trailing;
      const { ascent, descent } = digitExtent(ctx, style.sizePx);
      const pieces = digitPieces(text);
      return pieces.reduce((sum, piece) => sum + (isDigitPiece(piece)
        ? ascent + descent : measureDrawingMlAdvance(ctx, piece, spacing)), (pieces.length - 1) * spacing) + trailing;
    },
    sameStyle: seams?.size ? (a, b) => sameStyle(a, b) && (a === b || !seams.has(b)) : sameStyle,
    ...(uprightDigits ? { joinClusters: (left, right) => /^[0-9]{2}$/.test(left + right) } : {}),
    boundaryAdvance: (left, right) => !withinRun ? Math.max(0, left.letterSpacingPx ?? 0)
      : left.sourceRunId === right.sourceRunId ? right.letterSpacingPx ?? 0 : 0,
    tabStops: paragraphTabStops(para, scale, rc),
    defaultTabSize: emuToPx(para.defTabSz ?? EMU_PER_INCH, scale),
    zeroAdvanceForUnstoppedTab: para.defTabSz === 0,
    loneTabAtLeftStop: rc.loneTabAtLeftStop,
    keepTerminalSpaces,
    tabStartPen: (lineIndex) => marLPx + (lineIndex === 0 ? firstLineIndentPx : 0),
    nonMonotoneMeasure: input.some((item) => item.type === 'text' && (item.style.letterSpacingPx ?? 0) < 0),
    eastAsianLineBreak: para.eaLnBrk !== false,
    kinsokuAcrossRuns: powerPointKinsokuAcrossRuns,
  });
  const end = para.endRunProperties;
  const endSizePx = end?.fontSize != null
    ? end.fontSize * PT_TO_EMU * scale * fontScale : defaultFontSizePx;
  const endFamily = normalizeFontFamily(end?.fontFamily ?? para.defFontFamily ?? null, rc);
  const endBold = end?.bold ?? para.defBold ?? defaultBold;
  const endItalic = end?.italic ?? para.defItalic ?? defaultItalic;
  const endFontData = runTextFontData(end?.characterChildAttributes, 'latin', end?.fontFamily ?? para.defFontFamily);
  const endStyle: LayoutSegment | undefined = end && (
    end.fontSize != null || end.fontFamily != null || end.bold != null || end.italic != null)
    ? {
        text: '', sizePx: endSizePx, color: defaultColor,
        font: buildFont(endBold, endItalic, endSizePx, endFamily, rc, ''),
        underline: false, strikethrough: false,
        lineMetric: lineMetricFor(endFamily, endBold, endItalic, rc, ctx, endFontData),
      }
    : undefined;
  const endMark: LayoutSegment | undefined = end
    ? {
        text: '', sizePx: endSizePx, color: defaultColor,
        font: buildFont(endBold, endItalic, endSizePx, endFamily, rc, ''),
        underline: false, strikethrough: false,
        lineMetric: lineMetricFor(endFamily, endBold, endItalic, rc, ctx, endFontData),
        markFace: { family: endFamily, bold: endBold, italic: endItalic },
      }
    : undefined;
  // A line-break or end-of-paragraph mark after text sizes its line with its
  // face at the size of the run it follows, never at its own size (PowerPoint
  // reference-export controls, both line models and fontAlgn base / t / b):
  // - #1636: a:br and endParaRPr authoring a face, at 16 / 40 / 80 pt after
  //   24 pt and 60 pt runs, in the run's face or another;
  // - #1663: the same marks without a face of their own (a:br without rPr,
  //   lang-only or size-only rPr / endParaRPr) contribute the face they
  //   inherit from the list style. An omitted endParaRPr contributes the
  //   latin face of the last run, which shows after a symbol only (pptx-037).
  // A mark alone on its line keeps its own size (the empty-line rules above).
  const followingMark = (mark: LayoutSegment, lineSegments: readonly LayoutSegment[]): LayoutSegment => {
    const previous = lineSegments[lineSegments.length - 1];
    if (!previous || !mark.markFace || previous.sizePx === mark.sizePx) return { ...mark, text: '' };
    const { family, bold, italic } = mark.markFace;
    return {
      ...mark, text: '', sizePx: previous.sizePx,
      font: buildFont(bold, italic, previous.sizePx, family, rc, ''),
    };
  };
  return broken.map((line, lineIndex): LayoutLine => {
    const isLastLine = lineIndex === broken.length - 1;
    const content: LayoutSegment[] = [
      // endParaRPr formats only the empty insertion line after the final
      // character/break (§21.1.2.2.2); it never replaces existing run paint.
      ...(isLastLine && line.segments.length === 0 && endStyle
        ? [endStyle] : []),
      // Office L07/L08: an empty line opened by a line feed inside a run keeps
      // that run's size; a zero-width segment carries it to the line metrics.
      ...(line.segments.length === 0 && line.lineFeedRun !== undefined
      && !(isLastLine && endStyle)
      && input[line.lineFeedRun]?.type === 'text'
      ? [{ ...(input[line.lineFeedRun] as { style: LayoutSegment }).style, text: '' }]
      : line.segments.flatMap((part, index): LayoutSegment | LayoutSegment[] => {
      if (part.type === 'tab') return { ...part.style, text: '', isTab: true, tabWidthPx: part.width };
      const previous = line.segments[index - 1];
      const leadingLetterSpacingPx = previous?.type === 'text'
        && (!withinRun || previous.style.sourceRunId === part.style.sourceRunId)
        ? previous.style.letterSpacingPx : undefined;
      const segment = { ...part.style, text: part.type === 'text' ? part.text : '', leadingLetterSpacingPx };
      if (!uprightDigits || !/[0-9]/.test(segment.text)) return segment;
      ctx.font = segment.font;
      const extent = digitExtent(ctx, segment.sizePx);
      return digitPieces(segment.text).map((text, piece) => ({
        ...segment, text,
        ...(piece > 0 ? { leadingLetterSpacingPx: segment.letterSpacingPx } : {}),
        ...(isDigitPiece(text) ? { uprightDigits: extent } : {}),
      }));
    })),
    ];
    const endsInBreak = line.endBreakRun !== undefined && input[line.endBreakRun]?.type === 'break';
    const breakStyle = endsInBreak ? (input[line.endBreakRun!] as { style?: LayoutSegment }).style : undefined;
    const breakMark = endsInBreak ? breakMarks.get(line.endBreakRun!) : undefined;
    const hasText = line.segments.length > 0;
    const last = content[content.length - 1];
    const metricMarks = hasText
      ? [
          ...(breakMark ? [followingMark(breakMark, content)] : []),
          ...(isLastLine && endMark ? [followingMark(endMark, content)] : []),
          ...(isLastLine && !endMark && last?.lineMetricMark ? [{ ...last, text: '', lineMetric: last.lineMetricMark }] : []),
        ]
      : [];
    return {
      segments: [...content, ...(!hasText && breakStyle ? [{ ...breakStyle, text: '' }] : [])],
      ...(metricMarks.length > 0 ? { metricMarks } : {}),
      ...(line.endsWithBreak ? { endsWithBreak: true } : {}),
      ...(line.continues ? { continues: true } : {}),
      ...(line.droppedSpaces ? { droppedSpaces: line.droppedSpaces } : {}),
    };
  });
}
