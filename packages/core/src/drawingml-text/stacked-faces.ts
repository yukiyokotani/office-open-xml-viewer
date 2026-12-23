import type { CanvasFontBoxProbeContext } from '../fonts/canvas-font-box.js';
import { fontFamilyOwningText } from '../fonts/route-sentinels.js';
import { parseUnicodeRange } from '../fonts/unicode-range.js';
import { canvasFontFaceBox, contextFontSet, fontFacesForTuple } from '../fonts/face-box.js';

/**
 * Face and character data for stacked vertical text, `a:bodyPr@vert`
 * `wordArtVert` / `wordArtVertRtl` (ECMA-376 §20.1.10.83 ST_TextVerticalType:
 * "one letter on top of another"). The standard defines no cell metrics.
 * Library policy: a cell is 7/6 × the face box × size, where the face box is
 * the Canvas font box of the face that paints the run on this host
 * ({@link stackedFaceBox}), the same measurement for every face.
 *
 * Evidence boundary: issue #1626 Mac PowerPoint 16.x PDF controls (12–48 pt,
 * regular/bold) supported this factor over the faces' usWin (or typo under
 * USE_TYPO_METRICS) box for 58 of 63 measured faces; the rest had larger
 * measured cells with no common metric explanation. Canvas reports the box
 * the host engine selects (hhea or typo on macOS, usWin on Windows), so the
 * cell follows the painting face's own data; where the tables differ, the
 * result differs from PowerPoint, which is an accepted font-data difference.
 */

/** 7/6: the ratio of a stacked cell to the face box. */
export const STACKED_CELL_FACTOR = 7 / 6;

/**
 * The face box (em) of the face that paints the Canvas font `font` (core
 * face-box.ts `canvasFontFaceBox`: its Canvas font box at a large size, under
 * the alphabetic baseline whatever the caller set). `font` is a CSS font
 * shorthand whose size is its first `<number>px` token. Undefined when the
 * engine reports no font box or the box may belong to another face of a split
 * family than one that paints some of `text`; the caller then keeps its
 * default cell box. The context's state is restored.
 */
export function stackedFaceBox(
  context: CanvasFontBoxProbeContext,
  font: string,
  text?: string,
): { ascent: number; descent: number } | undefined {
  return canvasFontFaceBox(context, font, text);
}

/**
 * Characters PowerPoint turns sideways in stacked text. It is not UAX #50: of
 * about 150 characters measured (ASCII and Latin-1 punctuation, general
 * punctuation, arrows, CJK punctuation, brackets, fullwidth forms, small kana),
 * exactly these are handled differently; every other character stands upright
 * in its cell, including ，．：；？！, small kana, 〜, – — and « ».
 * Characters outside the measured set are treated as upright.
 */
export const STACKED_SIDEWAYS: ReadonlySet<number> = new Set(
  [...'()<>[]{}…‥‐←→↑↓―∥、。ー～＝＿￣｜（）〔〕［］｛｝〈〉《》「」『』【】〖〗'].map((c) => c.codePointAt(0)!),
);

export function stackedSidewaysCharacter(cp: number): boolean {
  return STACKED_SIDEWAYS.has(cp);
}

/**
 * Whether the Canvas font `font` paints `original` (a sideways character) and
 * its Unicode vertical presentation form `form` with one and the same face on
 * this host, proven with the route sentinels (route-sentinels.ts
 * `fontFamilyOwningText`). PowerPoint draws a sideways character that its face
 * covers in GSUB `vert` as that vertical glyph (#1626, #1827 controls). Canvas
 * cannot select a `vert` glyph, and the painting face's GSUB coverage is not
 * observable, so a sideways character stands as a vertical glyph exactly when
 * it has a vertical presentation form and the face that owns the character
 * also owns that form in the same family list; a form some other face of the
 * list would draw is not the character's vertical glyph. False when the realm
 * cannot judge either owner: the character then rotates, the rule for a face
 * without vertical forms.
 */
export function stackedFontDrawsVerticalForm(
  context: CanvasFontBoxProbeContext,
  font: string,
  form: string,
  original: string,
): boolean {
  const owner = fontFamilyOwningText(context, font, original);
  if (!owner) return false;
  const formOwner = fontFamilyOwningText(context, font, form);
  return !!formOwner && formOwner.font === owner.font
    && oneFaceOwnsBoth(context, owner.family, font, original, form);
}

/**
 * Whether one registered face of `family` (the owning family of both glyphs)
 * supplies both `original` and `form`. A family registered as several
 * FontFaces for the requested style and weight (unicode-range subsets, say)
 * draws each character from the face whose range covers it, and the sentinel
 * proof only shows that the family draws both: the faces are told apart only
 * by their declared ranges, and the form is that face's own only when exactly
 * one face covers each character and it is the same face. A family with at
 * most one such face (or not registered in the set: a system family) owns
 * both glyphs with that face.
 */
function oneFaceOwnsBoth(
  context: CanvasFontBoxProbeContext,
  family: string,
  font: string,
  original: string,
  form: string,
): boolean {
  const set = contextFontSet(context);
  if (!set) return true;
  const faces = fontFacesForTuple(set, family, font);
  if (faces.length <= 1) return true;
  const covering = (text: string) => {
    const cp = text.codePointAt(0) ?? 0;
    return faces.filter((face) => {
      const ranges = parseUnicodeRange(face.unicodeRange);
      return !ranges || ranges.some(([low, high]) => cp >= low && cp <= high);
    });
  };
  const forOriginal = covering(original);
  const forForm = covering(form);
  return forOriginal.length === 1 && forForm.length === 1 && forOriginal[0] === forForm[0];
}
