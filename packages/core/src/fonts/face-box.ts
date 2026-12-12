import type { CanvasFontBoxProbeContext } from './canvas-font-box.js';
import { withProbeTextState } from './route-sentinels.js';
import { parseFamilyList } from '../internal/css-font-family.js';
import { fontFamilyKey } from './substitutions.js';

/** The FontFaceSet the context's canvas resolves families against: its
 * canvas element's document, else this realm's set (`document.fonts`, a
 * worker's `self.fonts`). */
export function contextFontSet(context: CanvasFontBoxProbeContext): FontFaceSet | null {
  const element = (context as { canvas?: { ownerDocument?: Document } }).canvas;
  if (element?.ownerDocument?.fonts) return element.ownerDocument.fonts;
  const scope = globalThis as { document?: Document; fonts?: FontFaceSet };
  return scope.document?.fonts ?? scope.fonts ?? null;
}

/** The italic/normal style a CSS font shorthand requests. */
export function fontShorthandStyle(font: string): 'italic' | 'normal' {
  return /(^|\s)(italic|oblique)(\s|$)/u.test(font.split(/\d*\.?\d+px/u)[0] ?? '') ? 'italic' : 'normal';
}

/** The numeric weight a CSS font shorthand requests. */
export function fontShorthandWeight(font: string): number {
  const prefix = font.split(/\d*\.?\d+px/u)[0] ?? '';
  const numeric = /(^|\s)([1-9]\d{0,2})(\s|$)/u.exec(prefix);
  if (numeric) return Number(numeric[2]);
  return /(^|\s)bold(\s|$)/u.test(prefix) ? 700 : 400;
}

function faceWeightCovers(value: string, weight: number): boolean {
  const parts = value.trim().split(/\s+/u).map((part) => (part === 'bold' ? 700 : part === 'normal' ? 400 : Number(part)));
  if (parts.some((part) => !Number.isFinite(part))) return true;
  const [low, high = low] = parts as [number, number?];
  return weight >= low! && weight <= high!;
}

/**
 * The FontFaces of `set` that CSS font matching (CSS Fonts 4 §5.2) chooses
 * among for `family` in the style and weight of the shorthand `font`: the
 * faces matching that style and covering that weight, or every face of the
 * family when none matches exactly. Empty for a family the set does not
 * register (an installed system family, or an absent one).
 */
export function fontFacesForTuple(set: FontFaceSet, family: string, font: string): FontFace[] {
  const key = fontFamilyKey(family);
  const style = fontShorthandStyle(font);
  const weight = fontShorthandWeight(font);
  const ofFamily: FontFace[] = [];
  set.forEach((face) => { if (fontFamilyKey(face.family) === key) ofFamily.push(face); });
  const tuple = ofFamily.filter((face) => (face.style === 'normal' ? 'normal' : 'italic') === style
    && faceWeightCovers(face.weight, weight));
  return tuple.length > 0 ? tuple : ofFamily;
}

/**
 * Whether the Canvas font box of `font` cannot be attributed to one face.
 * Canvas reports the box of the first available face of the list. The first
 * entry the context's FontFaceSet registers decides it when an installed
 * entry does not come first: a family registered as several FontFaces for the
 * requested style and weight (unicode-range subsets, or any other split)
 * reports the box of whichever face the engine took first, which need not be
 * the face that paints a given character. Such a box is ambiguous, and
 * callers keep their ordinary line model. Entries before it that the set
 * does not register are installed or absent; an installed one would own the
 * box unambiguously, so treating the later split family as ambiguous only
 * declines a measurement. The same rule holds for every family.
 */
export function fontBoxAmbiguous(context: CanvasFontBoxProbeContext, font: string): boolean {
  const set = contextFontSet(context);
  if (!set || typeof set.forEach !== 'function') return false;
  const split = /^(.*?\d*\.?\d+px\s+)(.+)$/su.exec(font);
  const entries = split ? parseFamilyList(split[2]!) : null;
  if (!entries) return true;
  for (const entry of entries) {
    if (entry.generic) return false;
    const faces = fontFacesForTuple(set, entry.name, font);
    if (faces.length > 0) return faces.length > 1;
  }
  return false;
}

/** Canvas font boxes are whole pixels on some engines; at 1000 px that
 * rounding stays below a thousandth of an em. */
export const FONT_BOX_PROBE_PX = 1000;

/**
 * The Canvas font box (`fontBoundingBoxAscent` / `fontBoundingBoxDescent`, em
 * ratios) of the face that paints the CSS font shorthand `font`, measured at
 * {@link FONT_BOX_PROBE_PX} under the alphabetic baseline and default text
 * state (the box follows textBaseline), whatever state the caller left set;
 * that state and the font are restored. Undefined when the engine reports no
 * usable box or the box is ambiguous ({@link fontBoxAmbiguous}).
 */
export function canvasFontFaceBox(
  context: CanvasFontBoxProbeContext,
  font: string,
): { ascent: number; descent: number } | undefined {
  return canvasClusterFontBox(context, font, 'M');
}

/** A generic family can resolve to different faces for different scripts.
 * Probe the cluster whose ownership the caller established. */
export function canvasClusterFontBox(
  context: CanvasFontBoxProbeContext,
  font: string,
  cluster: string,
): { ascent: number; descent: number } | undefined {
  if (fontBoxAmbiguous(context, font)) return undefined;
  const sized = font.replace(/\d*\.?\d+px(?=\s)/u, `${FONT_BOX_PROBE_PX}px`);
  return withProbeTextState(context, () => {
    context.font = sized;
    const measured = context.measureText(cluster);
    const ascent = measured.fontBoundingBoxAscent;
    const descent = measured.fontBoundingBoxDescent;
    if (!(Number.isFinite(ascent) && Number.isFinite(descent) && ascent + descent > 0)) return undefined;
    return { ascent: ascent / FONT_BOX_PROBE_PX, descent: descent / FONT_BOX_PROBE_PX };
  });
}
