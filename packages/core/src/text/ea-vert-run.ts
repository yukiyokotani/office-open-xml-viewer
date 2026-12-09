// ECMA-376 §20.1.10.83 ST_TextVerticalType `eaVert` ("East Asian Vertical") —
// per-glyph orientation for a text body laid out in the +90°-rotated frame.
// Shared by the PPTX and XLSX shape-text painters.
//
// The renderer draws an eaVert body by rotating the whole context +90° clockwise
// and re-running the HORIZONTAL layout inside that rotated frame: a plain
// `ctx.fillText` then advances DOWN the column (logical +x → physical +y), which
// is the character progression a vertical line wants — but every glyph is left
// lying on its right side (rotated with the page). Which glyphs must be stood
// back UP is decided by the Unicode UAX#50 Vertical_Orientation (vo) property
// (`verticalOrientation`), NOT an ad-hoc CJK-vs-Latin guess:
//   • vo=U  (upright): CJK ideographs, kana, Hangul, fullwidth forms/digits. Drawn
//     with a local −90° counter-rotation about the cell centre, cancelling the
//     page rotation so the glyph stands upright while still advancing down.
//   • vo=Tu (transform, fallback upright): the corner-hanging comma/full stop
//     、。， are SUBSTITUTED with their U+FE10–FE12 vertical form (core
//     `verticalFormSubstitute`) and drawn upright, so the font supplies the
//     designed upper-right placement; ！？ and small kana have no form and draw
//     upright unchanged.
//   • vo=Tr (transform, fallback rotate): the fullwidth brackets （「」〈〉【】… and
//     the white lenticular brackets 〖〗 have a U+FE1x/FE3x vertical presentation
//     form (core `verticalBracketFormSubstitute`) present in the substitute fonts;
//     UAX#50 §5 makes Tr "substitute a vertical glyph, ROTATE only as fallback", so
//     we substitute and draw them upright (Word/PowerPoint-verified, #969). Tr code
//     points with no substituted form take a geometric fallback: plain ROTATE (the
//     quotes, colon, and unreachable long marks ー 〜 ～), or UPRIGHT (the semicolon
//     ；→ FE14's dot-over-comma; issue #969 follow-up, core
//     `verticalTrUprightFallback`) — FE13/FE14 are absent from most render fonts, so
//     those take the geometric path.
//   • vo=R  (rotated): Latin letters, Western digits, Latin punctuation stay
//     SIDEWAYS (rotated with the page) — the conventional "縦中横 not applied" look.
//
// PowerPoint and Excel draw eaVert this way (CJK upright, Latin sideways; the
// Windows Excel export of the public specimen xlsx-022 shows the same), so both
// packages paint through this helper. The DOCX tbRl draw is the same geometry
// and classifier; the XLSX stacked (wordArtVert / textRotation 255) path is a
// different geometry and keeps its own helper.

import {
  verticalOrientation,
  verticalFormSubstitute,
  verticalBracketFormSubstitute,
  verticalTrUprightFallback,
  verticalTrLongMark,
} from './vertical-orientation';
import { verticalVertGlyphReachable, withVertFeature } from './vertical-vert-feature';
import { emBoxCenterAboveBaseline } from './em-box-center';
import { inkCenterAboveMiddlePx } from './vertical-glyph-metrics';
import { graphemeClusterOffsets } from './sea-break';

type Ctx2D = CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D;
type VertCapability = (cp: number) => boolean;
const NO_VERT_CAPABILITY: VertCapability = () => false;

/**
 * Paint one run's glyphs for an `eaVert` text body. The context is assumed to be
 * in the page's +90°-rotated frame already (installed by `renderTextBody`), so an
 * ordinary `fillText` advances DOWN the column. Each glyph occupies a cell of
 * width = its horizontal advance (`ctx.measureText`) plus `letterSpacingPx`, so
 * the total advance equals the run's measured width (measure == draw). The glyph
 * is stood upright / substituted / rotated / left sideways per its UAX#50 class.
 *
 * Glyphs are painted one code point at a time (as in docx's `drawVerticalRun`):
 * each upright cell needs its own counter-rotation, and a uniform per-glyph
 * advance keeps measure==draw at the segment boundary. Contextual shaping of a
 * consecutive SIDEWAYS (Latin) run — kerning / ligatures — is therefore not
 * preserved; an accepted tradeoff for vertical East-Asian text, where Latin runs
 * are short and their advances are context-free enough at these sizes. A caller
 * whose layout measures with {@link eaVertRunAdvance} passes `shaped` and
 * keeps that shaping and its grapheme clusters.
 *
 * @param ctx              2D context, already in the rotated eaVert frame.
 *                         `ctx.font`/`ctx.fillStyle`/`ctx.strokeStyle` are the
 *                         caller's.
 * @param text             The run's text.
 * @param x                Along-column left edge of the run (px; logical +x).
 * @param baseline         Along-column ALPHABETIC baseline y of the line (px) —
 *                         the same value the horizontal draw path uses.
 * @param fontPx           Effective font size in px (for cell centring).
 * @param letterSpacingPx  Per-glyph extra advance (rPr @spc pitch); 0 for the
 *                         common path.
 * @param paint            `'fill'` or `'stroke'` (run outline, rPr > a:ln).
 * @param vertCapability   Whether a long mark's `vert` glyph is reachable.
 * @param shaped           Paint by grapheme cluster (a base with its combining
 *                         marks, variation selectors or ZWJ sequence stays one
 *                         glyph, oriented by its first code point) and each
 *                         maximal run of sideways (vo=R) clusters in one call, so
 *                         it keeps its kerning and ligatures. The caller then
 *                         measures the layout with {@link eaVertRunAdvance}.
 *                         Needs letterSpacingPx 0.
 */
export function drawEaVertRunWithCapability(
  ctx: Ctx2D,
  text: string,
  x: number,
  baseline: number,
  fontPx: number,
  letterSpacingPx: number,
  paint: 'fill' | 'stroke' = 'fill',
  vertCapability: VertCapability = NO_VERT_CAPABILITY,
  shaped = false,
): void {
  const prevAlign = ctx.textAlign;
  const prevBaseline = ctx.textBaseline;
  const draw = paint === 'stroke' ? ctx.strokeText.bind(ctx) : ctx.fillText.bind(ctx);
  // Cross-axis (column-thickness) centre of the column, measured once per run.
  // The alphabetic `baseline` sits this many px BELOW the em-box centre; the
  // sideways (Latin) glyphs already centre their ink there, so the upright cells
  // centre on the same line by drawing at `crossCenterY`.
  const emBoxCenterPx = emBoxCenterAboveBaseline(ctx, text, fontPx);
  const crossCenterY = baseline - emBoxCenterPx;
  let ax = 0; // cumulative advance from the run's left (logical +x)
  const grouped = shaped && letterSpacingPx === 0;
  const chars = grouped ? graphemeUnits(text) : [...text];
  for (let index = 0; index < chars.length; index++) {
    const ch = chars[index];
    const cp = ch.codePointAt(0) ?? 0;
    const vo = grouped ? clusterOrientation(ch) : verticalOrientation(cp);
    // Only a lone code point takes a substituted vertical form or `vert` glyph.
    const single = !grouped || ch.length === String.fromCodePoint(cp).length;
    if (grouped && vo === 'R') {
      // A sideways run keeps its shaping: one draw, one measured advance.
      const end = sidewaysRunEnd(chars, index);
      const run = chars.slice(index, end).join('');
      ctx.textAlign = prevAlign;
      ctx.textBaseline = 'alphabetic';
      draw(run, x + ax, baseline);
      ax += ctx.measureText(run).width;
      index = end - 1;
      continue;
    }
    // Advance/width uses the ORIGINAL code point (measure == draw; the text model,
    // selection and find keep the original character — substitution is glyph-only).
    const adv = ctx.measureText(ch).width + letterSpacingPx;
    // A vo=Tr code point with a Unicode vertical presentation form — brackets （「」…
    // and the white-lenticular 〖〗 (#969) — is substituted and drawn UPRIGHT
    // (UAX#50 §5 substitute-first). Tr code points with NO substituted form take a
    // fallback: ROTATE (ー, quotes, colon ： → FE13's side-by-side dots) or, for the
    // semicolon ；(FF1B), UPRIGHT (its FE14 form is upright dot-over-comma, not a
    // rotation). The colon/semicolon FE13/FE14 substitution was dropped in core —
    // those forms are absent from most render fonts (issue #969 follow-up).
    const bracketCp = single && vo === 'Tr' ? verticalBracketFormSubstitute(cp) : null;
    const uprightFallback = vo === 'Tr' && bracketCp === null && verticalTrUprightFallback(cp);
    const upright = vo === 'U' || vo === 'Tu' || bracketCp !== null || uprightFallback;
    const vertGlyphSupported = single && verticalTrLongMark(cp) && vertCapability(cp);
    if (vertGlyphSupported) {
      const cx = x + ax + adv / 2;
      ctx.save();
      ctx.translate(cx, crossCenterY);
      ctx.rotate(-Math.PI / 2);
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      withVertFeature(ctx, () => draw(ch, 0, 0));
      ctx.restore();
    } else if (upright) {
      // vo=U / vo=Tu, or a substituted Tr bracket. Counter-rotate −90° about the
      // cell centre so the glyph (which the page rotation would lay on its side)
      // stands upright. Corner-hanging Tu punctuation (、。， → U+FE10–FE12) and Tr
      // brackets (（）「」… → U+FE35–FE44) are drawn as their vertical form so the
      // font supplies the vertical shape; ！？ and small kana draw upright unchanged.
      const puncCp = bracketCp !== null || !single ? null : (vo === 'Tu' ? verticalFormSubstitute(cp) : null);
      const drawCp = bracketCp !== null ? bracketCp : puncCp;
      const drawStr = drawCp !== null ? String.fromCodePoint(drawCp) : ch;
      const cx = x + ax + adv / 2;
      // Along-column ink re-centring: an upright glyph's VERTICAL ink extent maps to
      // the column axis. ≈0 for an ideograph/kana (cells unchanged); the needed
      // correction for a substituted bracket whose ink hugs one cell end. NOT applied
      // to a substituted comma/full stop (FE10–FE12): those are DESIGNED with their
      // ink in the cell's upper-right corner, so em-box-centring preserves it.
      const isPunctSubstitute = puncCp !== null;
      const alongEm = isPunctSubstitute ? 0 : inkCenterAboveMiddlePx(ctx, drawStr) / fontPx;
      ctx.save();
      ctx.translate(cx, crossCenterY);
      ctx.rotate(-Math.PI / 2);
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      draw(drawStr, 0, alongEm * fontPx);
      ctx.restore();
    } else if (vo === 'Tr') {
      // vo=Tr with NO substituted vertical form and NOT the upright-fallback
      // semicolon: ー (U+30FC), the wave dash / tilde 〜 ～, quotes “”, and the colon
      // ：(FF1A). The Tr fallback is to ROTATE 90° CW — a plain draw in the +90° page
      // frame IS that rotation; centre it on the column. For the colon this reproduces
      // FE13's design (the vertically-stacked dots become side by side) and for the
      // quotes it matches the font's designed vertical form, both Word-verified (#969).
      //
      // Unreachable `ー〜～` deliberately use the same plain rotation. Their DOM
      // `vert` design cannot be inferred portably in worker/skia environments.
      const cx = x + ax + adv / 2;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      draw(ch, cx, crossCenterY);
    } else {
      // vo=R (Latin/digits): stay SIDEWAYS (rotated with the page). Draw at the
      // alphabetic baseline; its ink already centres on the column centreline the
      // upright cells use (crossCenterY = baseline − emBoxCenterPx), so no cross-axis
      // shift is needed — byte-identical to the horizontal path's per-glyph draw.
      ctx.textAlign = prevAlign;
      ctx.textBaseline = 'alphabetic';
      draw(ch, x + ax, baseline);
    }
    ax += adv;
  }
  ctx.textAlign = prevAlign;
  ctx.textBaseline = prevBaseline;
}

export function drawEaVertRun(
  ctx: Ctx2D,
  text: string,
  x: number,
  baseline: number,
  fontPx: number,
  letterSpacingPx: number,
  paint: 'fill' | 'stroke' = 'fill',
  shaped = false,
): void {
  drawEaVertRunWithCapability(
    ctx,
    text,
    x,
    baseline,
    fontPx,
    letterSpacingPx,
    paint,
    (cp) => verticalVertGlyphReachable(ctx, cp),
    shaped,
  );
}

/**
 * The grapheme clusters of `text` (UAX #29). Where the runtime has no
 * `Intl.Segmenter`, `graphemeClusterOffsets` splits code points; the pass below
 * then rejoins a mark, variation selector, emoji modifier or tag to the
 * cluster before it, and the code point after a ZWJ, so the orientation rule
 * still sees whole clusters.
 */
function graphemeUnits(text: string): string[] {
  const units: string[] = [];
  let start = 0;
  for (const end of [...graphemeClusterOffsets(text), text.length]) {
    if (end > start) {
      const unit = text.slice(start, end);
      const last = units.length - 1;
      if (last >= 0 && (EXTENDS_CLUSTER.test(unit) || units[last].endsWith('\u200D'))) units[last] += unit;
      else units.push(unit);
    }
    start = end;
  }
  return units;
}

/** A code point that extends the cluster before it (UAX #29 Extend / ZWJ). */
const EXTENDS_CLUSTER = /^[\p{M}\u200D\u{1F3FB}-\u{1F3FF}\u{E0020}-\u{E007F}]/u;

/**
 * A grapheme cluster's orientation (UAX #50 §3.2.1): its base's, except that a
 * cluster with an enclosing mark (keycap, enclosing circle) stands upright.
 */
function clusterOrientation(unit: string): ReturnType<typeof verticalOrientation> {
  return /\p{Me}/u.test(unit) ? 'U' : verticalOrientation(unit.codePointAt(0) ?? 0);
}

/** End (exclusive) of the maximal sideways (vo=R) run starting at `start`. */
function sidewaysRunEnd(units: readonly string[], start: number): number {
  let end = start + 1;
  while (end < units.length && clusterOrientation(units[end]) === 'R') end++;
  return end;
}

/**
 * The advance {@link drawEaVertRun} paints `text` over when `shaped` (letter
 * spacing 0): each maximal sideways run measured whole, every other grapheme
 * cluster on its own. A layout that measures eaVert text with this keeps
 * measure == draw. `measureCell` measures one such span or cluster in the current font
 * (default: `ctx.measureText`), so a line breaker probing many prefixes can
 * cache it.
 */
export function eaVertRunAdvance(
  ctx: Ctx2D,
  text: string,
  measureCell: (cell: string) => number = (cell) => ctx.measureText(cell).width,
): number {
  const units = graphemeUnits(text);
  let advance = 0;
  for (let index = 0; index < units.length;) {
    // A sideways span (shaped whole) and an upright cell are each bounded by
    // a break in orientation, so their advances are context-free: the caller
    // may cache them.
    const end = clusterOrientation(units[index]) === 'R' ? sidewaysRunEnd(units, index) : index + 1;
    advance += measureCell(units.slice(index, end).join(''));
    index = end;
  }
  return advance;
}
