import type { MeasurementTextContext, VerticalGlyphMeasurementService } from '../layout/measurement-capabilities.js';
import { textAdvanceWidth } from './advance.js';
import { verticalRunInkExtra } from './vertical-text.js';

/** Numerical tolerance of every line-fit admission in a band of `available`
 * device px. Line bands are differences of authored twip geometry carried as
 * binary64 pt values (e.g. 595.3 - 56.7 - 56.7 - 361.9 = 119.99999999999994),
 * and Canvas gives the advance of a glyph with an error of its own: Chromium
 * measures an ideograph of a 9px web font as 9.00006px, and fifty of them no
 * longer fit in fifty cells of a character grid. Its error stays below 1/65536
 * of the advance at 8px and above; twice that is the slack, which is less than
 * one twip on the widest page Word makes (22in). An exact fit fits (issue
 * #2102); this is round-off slack only, never an Office width allowance. */
export function lineFitSlackPx(available: number): number {
  return Math.max(1e-9, available / 32768);
}

/** The one line-fit predicate: `used` fits `available` at exact equality. */
export function fitsLineWidth(used: number, available: number): boolean {
  return used <= available + lineFitSlackPx(available);
}

/** What a line of `available` px leaves after `used` px, for a search of the
 * longest text that fits there. The slack is that of the whole line: the
 * advances already on it carry their error into the remainder, which is too
 * narrow to give it. */
export function remainingLineWidth(available: number, used: number): number {
  const remaining = available - used;
  return remaining > 0 ? remaining + lineFitSlackPx(available) - lineFitSlackPx(remaining) : remaining;
}

export function fitCJKPrefix(
  ctx: MeasurementTextContext,
  text: string,
  maxWidth: number,
  // ECMA-376 §17.6.5 character-grid delta (px per EA glyph, 0 when inactive).
  // The fit must compare the same advance model as the line box / draw so the
  // grid's char count and run character metrics land on the same split.
  gridDeltaPx = 0,
  // WD4 — the run's §17.3.2.43 horizontal glyph scale (1 = 100%) and §17.3.2.35
  // per-code-point character-spacing pitch in px. Threaded so a CJK run that is
  // scaled/spaced splits at the SAME cell boundary the whole-segment advance
  // model uses (measure==paint). Default (1, 0) reproduces the prior behaviour.
  charScale = 1,
  charSpacingPx = 0,
  // issue #1014 — a vertical (tbRl) run whose segment is flagged `verticalRun`:
  // fold the vo=Tr rotate-fallback ink deficit into the fit predicate too, so the
  // wrap chooses a prefix whose CORRECTED advance (the same the line box measures)
  // fits — not one that only fits by the under-reported raw width. 0 for horizontal
  // / non-under-reporting runs, so the split is byte-identical there.
  verticalRun = false,
  verticalGlyphMeasurement?: VerticalGlyphMeasurementService,
  /** Optional caller-owned advance authority. Production layout supplies the
   * same substring measurement used by whole-segment fit so every prefix uses
   * the canonical selected-face and OOXML pitch model. */
  measureAdvance?: (text: string) => number,
  /** WORD_IDEOGRAPHIC_SPACE_LINE_END: false where w:wordWrap is off. */
  trailingSpacesHang = true,
): string {
  const chars = [...text]; // spread handles surrogate pairs
  const advanceOf = (prefix: string): number => measureAdvance?.(prefix) ?? (() => {
    const verticalExtraPx = verticalRunInkExtra(prefix, verticalRun, verticalGlyphMeasurement);
    return textAdvanceWidth(
      ctx.measureText(prefix).width + verticalExtraPx,
      prefix,
      gridDeltaPx,
      charScale,
      charSpacingPx,
    );
  })();
  // Trailing IDEOGRAPHIC SPACE (U+3000) line-end allowance: a candidate that
  // overflows ONLY because it ends in fullwidth spaces still fits — those spaces
  // hang past the line end (JLReq line-end ideographic-space handling; Word
  // does the same, which is what keeps a "char + U+3000" form label at one
  // visible glyph per line instead of alternating glyph/space lines). The
  // accepted range KEEPS the trailing spaces, so the next line starts at the
  // following visible character. Scope: trailing U+3000 in the candidate only —
  // leading/interior fullwidth spaces stay width-bearing (authored indents),
  // and ASCII-space handling is a separate, untouched mechanism. The predicate
  // stays monotone in the candidate length (appending a U+3000 never changes
  // the visible advance; appending a visible char only grows it), so the
  // binary search remains valid.
  const fitsWithHang = (endExclusive: number): boolean => {
    let visibleEnd = endExclusive;
    while (trailingSpacesHang && visibleEnd > 0 && chars[visibleEnd - 1] === '\u3000') visibleEnd--;
    const prefix = chars.slice(0, visibleEnd).join('');
    return fitsLineWidth(advanceOf(prefix), maxWidth);
  };
  let lo = 0, hi = chars.length;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (fitsWithHang(mid)) lo = mid;
    else hi = mid - 1;
  }
  return chars.slice(0, lo).join('');
}
