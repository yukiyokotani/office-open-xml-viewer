import { canvasFontFaceBox, convertedSymbolLineBox, fontBoxCoverage, SYNTHETIC_ASCENT_EM, SYNTHETIC_DESCENT_EM, type CanvasFontBoxProbeContext } from '@silurus/ooxml-core';
import { excelMeasuredLineRatios } from '@silurus/ooxml-core/internal/office-auto-line';

/**
 * PowerPoint's split of a text line at its baseline (observed behaviour; the
 * DrawingML text model in ECMA-376 §21.1.2 does not say where the baseline
 * sits inside a line).
 *
 * PowerPoint for Mac 16.113.2 PDF controls (#1610). Two decks with 432
 * boxes, every face verified from the embedded PDF fonts. Windows PowerPoint
 * 16.0.20430 re-exports of all four #1610 decks (#1896) place every baseline
 * within 0.96 pt of the Mac export (median 0.18 pt):
 * - The line box is 1.2 × the largest run size for every face.
 * - A run's ascent share of that box is the ascent share of the face's
 *   Windows line box: usWinAscent / (usWinAscent + usWinDescent), or
 *   (sTypoAscender + sTypoLineGap) / (sTypoAscender − sTypoDescender +
 *   sTypoLineGap) for a face that sets fsSelection USE_TYPO_METRICS. Faces
 *   whose usWin, typo and hhea tables disagree confirmed that PowerPoint
 *   reads the Windows box, not hhea.
 * - Unlike Excel, there is no Far East 1.3× leading.
 * - PowerPoint lays a run out with the face it really draws, which may not
 *   be the named one (it substitutes some faces a Mac provides only in its
 *   system folder). The library likewise follows the face that paints.
 *
 * Library policy: the share and the glyph box come from the Canvas font box
 * of the face that paints the run on this host (`fontBoundingBoxAscent` /
 * `fontBoundingBoxDescent` of the run's Canvas font, measured at a large
 * size), the same measurement for every face. Canvas reports the usWin (or
 * typo) box on Windows and the hhea or typo box on macOS; where a face's
 * tables differ, the macOS share differs from PowerPoint's, an accepted
 * font-data difference (core beliefs, Fonts). The renderer measures only a
 * family proven to paint, including a CSS generic when the route sentinels
 * establish ownership. Unattributed browser fallback keeps the ordinary
 * line model, as does a text drawn by another file of a family that a web
 * font service serves in unicode-range parts than the one with the space (core
 * `fontBoxCoverage`: the box is that one's).
 */

/** A face's line box as em ratios. */
export interface ExcelLineBox {
  ascent: number;
  descent: number;
}

/**
 * Everything PowerPoint's two line models need from one face. Instances are
 * interned per Canvas font and Far East class, so two segments compare equal
 * exactly when they size a line with the same face.
 */
export interface PowerPointFaceMetrics {
  /** #1610 ascent share of the 1.2 × size line box. */
  readonly share: number;
  /** The measured face box the share is taken from; fontAlgn t / ctr / b
   * position each run by it in the default line model
   * (`powerPointFontAlgnOffset`). */
  readonly glyph: ExcelLineBox;
  /** #1604 natural box (`excelMeasuredLineRatios`), used under an explicit
   * compatLnSpc="0" (see `powerPointCompatOffNaturalLine`). */
  readonly excel: ExcelLineBox | undefined;
  /** The same face standing in for one whose natural box is not known: its
   * line is 1.2 × size under compatLnSpc="0" too. */
  readonly unknown?: PowerPointFaceMetrics;
  /** This is such a stand-in (`powerPointCompatOffNaturalLine`). */
  readonly standIn?: true;
  /** The box is that of one unicode-range part of the family, so it stands for
   * a text only when that part paints all of it (core fontBoxCoverage). */
  readonly partial?: true;
}

/** The probe size: Canvas font boxes are whole pixels on some engines, so a
 * large em keeps rounding below a thousandth of an em. */
export const FACE_METRICS_PROBE_PX = 1000;

/**
 * Measured metrics keyed by Canvas font and class, kept by the caller while
 * the font faces of the painting canvas's realm are unchanged (renderer.ts
 * RenderContext.realmFaces), or for one render when it cannot follow them
 * or the font is a generic.
 * Font strings come from document content, so the cache is a bounded LRU: at
 * most SHARE_CACHE_LIMIT entries, the least recently used evicted first.
 */
export const SHARE_CACHE_LIMIT = 256;

export type PowerPointFaceMetricsCache = Map<string, {
  readonly metrics: PowerPointFaceMetrics;
  /** The texts the measured box is the painting face's for (core fontBoxCoverage). */
  readonly covers: true | ((text: string) => boolean);
} | null>;

/**
 * The line metrics of the face that paints the Canvas font `font` (a CSS
 * font shorthand at {@link FACE_METRICS_PROBE_PX}), or undefined when the
 * engine reports no usable font box or the box is not that of the face that
 * paints `text` (the caller then keeps the ordinary line model). `farEast` is the Far East class of the
 * painting face from the document's record of it (core far-east-class.ts); it
 * selects the #1604 Far East leading of the compatLnSpc="0" box only.
 * `cache` is the caller's, for one state of the realm's faces.
 */
export function powerPointFaceMetrics(
  context: CanvasFontBoxProbeContext,
  font: string,
  farEast: boolean,
  cache: PowerPointFaceMetricsCache = new Map(),
  text = ' ',
): PowerPointFaceMetrics | undefined {
  const key = `${farEast ? 1 : 0}\0${font}`;
  let entry = cache.get(key);
  if (entry !== undefined) {
    cache.delete(key);
  } else {
    const covers = fontBoxCoverage(context, font);
    const metrics = covers ? measureFaceMetrics(context, font, farEast) : null;
    entry = !covers || !metrics ? null
      : { metrics: covers === true ? metrics : { ...metrics, unknown: { ...metrics.unknown!, partial: true }, partial: true }, covers };
  }
  cache.set(key, entry);
  if (cache.size > SHARE_CACHE_LIMIT) {
    const oldest = cache.keys().next().value;
    if (oldest !== undefined) cache.delete(oldest);
  }
  return entry && (entry.covers === true || entry.covers(text)) ? entry.metrics : undefined;
}

function measureFaceMetrics(
  context: CanvasFontBoxProbeContext,
  font: string,
  farEast: boolean,
): PowerPointFaceMetrics | null {
  const glyph = canvasFontFaceBox(context, font, ' ');
  if (!glyph || !(glyph.ascent > 0 && glyph.descent >= 0)) return null;
  return metricsOfBox(glyph, farEast);
}

function metricsOfBox(glyph: ExcelLineBox, farEast: boolean): PowerPointFaceMetrics | null {
  const share = glyph.ascent / (glyph.ascent + glyph.descent);
  if (!(share > 0 && share < 1)) return null;
  const ratios = excelMeasuredLineRatios(glyph, farEast);
  const face = { share, glyph: Object.freeze(glyph) };
  return Object.freeze({
    ...face,
    unknown: Object.freeze({ ...face, standIn: true, excel: Object.freeze({ ascent: 1.2 * share, descent: 1.2 * (1 - share) }) }),
    excel: ratios ? Object.freeze({ ascent: ratios.ascentRatio, descent: ratios.descentRatio }) : undefined,
  });
}

const convertedSymbols = new Map<string, PowerPointFaceMetrics | null>();

/** The metrics of symbol-font text painted converted, in a face the document
 *  does not name: those of the symbol font (core convertedSymbolLineBox). */
export function convertedSymbolMetrics(family: string): PowerPointFaceMetrics | undefined {
  const box = convertedSymbolLineBox(family);
  if (!box) return undefined;
  const key = `${box.designAscentRatio} ${box.designDescentRatio}`;
  let metrics = convertedSymbols.get(key);
  if (metrics === undefined) {
    metrics = metricsOfBox({ ascent: box.designAscentRatio, descent: box.designDescentRatio }, false);
    convertedSymbols.set(key, metrics);
  }
  return metrics ?? undefined;
}

/** One run's contribution to a line: its authored size and ascent share. */
export interface PowerPointLineRun {
  sizePx: number;
  share: number;
}

/**
 * The natural line box of one line. Each run claims 1.2 × its own size,
 * split by its share. The line unions the runs' ascent and descent parts and
 * rescales them into 1.2 × the largest size.
 *
 * Measured on mixed-face lines (Arial+Meiryo in both orders, Arial+MS Gothic,
 * Calibri+Yu Gothic, Arial+Gabriola) and mixed sizes (40+100 pt): all exact.
 * Taking the largest descent instead is off by up to 5 px (1/100 in), and the
 * largest ascent by 13 px.
 */
export function powerPointNaturalLine(runs: readonly PowerPointLineRun[]): { ascent: number; descent: number } {
  let maxSize = 0;
  let ascent = 0;
  let descent = 0;
  for (const run of runs) {
    maxSize = Math.max(maxSize, run.sizePx);
    ascent = Math.max(ascent, 1.2 * run.sizePx * run.share);
    descent = Math.max(descent, 1.2 * run.sizePx * (1 - run.share));
  }
  const height = 1.2 * maxSize;
  if (!(ascent + descent > 0)) return { ascent: height * SYNTHETIC_ASCENT_EM, descent: height * SYNTHETIC_DESCENT_EM };
  const a = height * ascent / (ascent + descent);
  return { ascent: a, descent: height - a };
}

/**
 * PowerPoint rounds `spcPts` to whole points before laying out the line
 * (#1610 controls: 40.5 → 41, 45.25 → 45, 48.33 → 48, 49.25 → 49 and
 * 50.75 → 51 pt, each over eight lines). Font sizes stay exact: 10.5, 11.5,
 * 13.33, 40.5 and 55.5 pt keep a 1.2 × size line.
 */
export function powerPointExactLinePoints(points: number): number {
  return Math.floor(points + 0.5);
}

/**
 * The natural line box when the effective `a:bodyPr@compatLnSpc` is an
 * explicit 0 (ECMA-376 §21.1.2.1.1 gives no algorithm, only "decided in a
 * simplistic manner using the font scene").
 *
 * Observed with PowerPoint's reference (Windows-style) PDF export, #1619
 * controls: every left/right pair differing only in compatLnSpc 0/1, over
 * Arial, Calibri, Times New Roman, Gabriola, Meiryo, Yu Gothic, MS Gothic and
 * Aptos at 18-100 pt, lnSpc omitted / 60-150 % / 30-100 pt, spcBef/spcAft in
 * points and percent with and without spcFirstLastPara, anchors t/ctr/b and
 * mixed sizes and faces:
 * - compatLnSpc="1" renders exactly like an omitted compatLnSpc (the #1610
 *   model), whether it is authored on the slide, the layout or the master.
 * - An explicit 0 selects Excel's #1604 model instead: each run claims its
 *   own natural box (`PowerPointFaceMetrics.excel` × size), the line is the
 *   largest ascent over the largest descent (no rescale to 1.2 × size),
 *   lnSpc goes through the same `drawingMlSpacedLineBox` rule, and a
 *   percentage spcBef/spcAft is a fraction of that natural line.
 * All 546 baselines with fontAlgn omitted/auto/base, in both models, land on
 * the export's 1/100 in unit (3 sit within 0.005 unit of a rounding tie).
 * fontAlgn t/ctr/b are outside this rule (tracked separately).
 *
 * A face that stands in for an absent one tells the line where its glyphs
 * reach, not how high the line of the absent face is. So such runs share a
 * line of 1.2 × the largest of their sizes, as in `powerPointNaturalLine`, and
 * beside known boxes the line is as high as the higher of the two, not as
 * their union.
 *
 * `raised` is the part of each descent that counts above the reference the
 * boxes are aligned at: none on a baseline, half for fontAlgn b.
 */
export function powerPointCompatOffNaturalLine(runs: readonly PowerPointAlignedRun[], raised = 0): {
  ascent: number;
  descent: number;
} {
  let ascent = 0;
  let descent = 0;
  let knownAscent = 0;
  let knownDescent = 0;
  let assumed = 0;
  for (const { sizePx, face } of runs) {
    const above = (face.excel!.ascent + raised * face.excel!.descent) * sizePx;
    const below = (1 - raised) * face.excel!.descent * sizePx;
    ascent = Math.max(ascent, above);
    descent = Math.max(descent, below);
    if (face.standIn) {
      assumed = Math.max(assumed, 1.2 * sizePx);
    } else {
      knownAscent = Math.max(knownAscent, above);
      knownDescent = Math.max(knownDescent, below);
    }
  }
  if (assumed === 0) return { ascent, descent };
  const scale = Math.max(knownAscent + knownDescent, assumed) / (ascent + descent);
  return { ascent: ascent * scale, descent: descent * scale };
}

/** `a:pPr@fontAlgn` values that move runs off the baseline (ST_TextFontAlignType,
 * ECMA-376 §20.1.10.62). Omitted, `auto` and `base` lay out identically. */
export type PowerPointFontAlgn = 't' | 'ctr' | 'b';

/**
 * PowerPoint's reference PDF export positions a run off its fontAlgn
 * reference by a whole number of 1/100 in (0.72 pt; see the export note
 * below). Keeping these offsets continuous misses 73 of the 203 t text boxes
 * and 80 of the 196 ctr boxes of the #1619/#1636 controls; rounding each
 * offset matches them.
 */
export const POWERPOINT_FONT_ALGN_UNIT_PT = 0.72;

/** One run (or a break / end-of-paragraph mark) contributing to a fontAlgn line. */
export interface PowerPointAlignedRun {
  sizePx: number;
  face: PowerPointFaceMetrics;
}

function runBox(run: PowerPointAlignedRun, compatOff: boolean): ExcelLineBox | undefined {
  return compatOff ? run.face.excel : run.face.glyph;
}

/**
 * The line box of a fontAlgn t / ctr / b line, split at the line's alignment
 * reference instead of at a baseline. ECMA-376 §21.1.2.2.7 names the values
 * but gives no algorithm; this is PowerPoint's behaviour in its reference
 * ("electronic distribution") PDF export, #1619 and #1636 controls:
 * t / ctr / b on Arial, Meiryo, Yu Gothic, Gabriola and MS Gothic at
 * 16-100 pt, single-size and mixed-size / mixed-face lines, lnSpc omitted,
 * 60-150 % (1 % steps over 90-110 %) and spcPts across both models' natural
 * height (1 pt steps), with compatLnSpc 0 and 1.
 *
 * - Default model: the line is the usual 1.2 × largest size (L).
 *   t references its top, ctr its middle. b references the midpoint between
 *   the line's #1610 baseline, rounded to the export unit, and its bottom.
 * - compatLnSpc="0": every run's #1604 natural box is aligned at the
 *   reference (t: tops, ctr: centres, b: descent midpoints) and the line is
 *   their union, or for stand-in faces that of `powerPointCompatOffNaturalLine`.
 *
 * lnSpc then re-divides this box with the shared DrawingML rule
 * (`drawingMlSpacedLineBox`), so a reference at the top gets
 * −0.75 (L − H) below 100 % and all extra space above it, one at the bottom
 * the reverse. The line pitch is the spaced height as for baseline lines.
 * Runs are placed off the reference by `powerPointFontAlgnOffset`.
 * Undefined when a run's face has no box for the model.
 */
export function powerPointFontAlgnReference(
  fontAlgn: PowerPointFontAlgn,
  runs: readonly PowerPointAlignedRun[],
  compatOff: boolean,
  unitPx: number,
): { ascent: number; descent: number } | undefined {
  if (runs.length === 0) return undefined;
  const boxes: ExcelLineBox[] = [];
  for (const run of runs) {
    const box = runBox(run, compatOff);
    if (!box) return undefined;
    boxes.push({ ascent: box.ascent * run.sizePx, descent: box.descent * run.sizePx });
  }
  if (!compatOff) {
    // Iterative maxima: a long run can contribute 10^5 entries, too many to
    // spread into Math.max.
    let largest = 0;
    for (const run of runs) largest = Math.max(largest, run.sizePx);
    const height = 1.2 * largest;
    if (fontAlgn === 't') return { ascent: 0, descent: height };
    if (fontAlgn === 'ctr') return { ascent: height / 2, descent: height / 2 };
    const natural = powerPointNaturalLine(runs.map((r) => ({ sizePx: r.sizePx, share: r.face.share })));
    const half = (height - Math.round(natural.ascent / unitPx) * unitPx) / 2;
    return { ascent: height - half, descent: half };
  }
  if (fontAlgn === 'b') return powerPointCompatOffNaturalLine(runs, 0.5);
  let height = 0;
  for (const b of boxes) height = Math.max(height, b.ascent + b.descent);
  return fontAlgn === 't' ? { ascent: 0, descent: height } : { ascent: height / 2, descent: height / 2 };
}

/**
 * A run's baseline relative to its line's fontAlgn reference
 * (`powerPointFontAlgnReference`), positive downwards: t puts the run's box
 * top on the reference, ctr its centre, b the midpoint of its descent. The box
 * is the measured glyph box (`PowerPointFaceMetrics.glyph`) in the default model and the #1604
 * natural box under compatLnSpc="0". Each offset is a whole export unit.
 */
export function powerPointFontAlgnOffset(
  fontAlgn: PowerPointFontAlgn,
  run: PowerPointAlignedRun,
  compatOff: boolean,
  unitPx: number,
): number | undefined {
  const box = runBox(run, compatOff);
  if (!box) return undefined;
  const ascent = box.ascent * run.sizePx;
  const descent = box.descent * run.sizePx;
  if (fontAlgn === 'b') return -Math.round(descent / 2 / unitPx) * unitPx;
  const offset = fontAlgn === 't' ? ascent : (ascent - descent) / 2;
  return Math.round(offset / unitPx) * unitPx;
}

/*
 * PDF exports quantize: each baseline lands on a whole device unit counted
 * from the anchored text top (1/100 in in the #1610 controls; 1/150 in in a
 * corpus export whose 12 pt lines alternate 13.92/14.88 pt). The unit belongs
 * to the export device, not to the slide, so layout keeps continuous
 * positions; the controls match to within half a unit.
 */
