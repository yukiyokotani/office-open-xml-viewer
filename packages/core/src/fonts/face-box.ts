import type { CanvasFontBoxProbeContext } from './canvas-font-box.js';
import { fontDrawsAny, withProbeTextState, type SentinelControls } from './route-sentinels.js';
import { parseFamilyList } from '../internal/css-font-family.js';
import { fontFamilyKey } from './substitutions.js';
import { parseUnicodeRangePairs } from './unicode-range.js';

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

const inPairs = (pairs: Uint32Array | null, scalar: number): boolean => {
  if (!pairs) return true;
  for (let i = 0; i < pairs.length; i += 2) if (scalar >= pairs[i]! && scalar <= pairs[i + 1]!) return true;
  return false;
};

/**
 * The texts a composite face (CSS Fonts 4 §4.5: FontFaces that differ only in
 * their unicode-range, as web font services deliver a font) draws with the
 * very face whose box Canvas reports. That box is the one of the first
 * available font, the face that U+0020 selects (§5.2), whatever text is
 * measured; of overlapping ranges the last declared face wins (§4.5).
 * Chrome, WebKit and Firefox agree. The files behind the other ranges may be
 * other designs, so a text any of them draws is not covered. False when no
 * loaded face holds the space or the faces are not one composite face.
 */
function compositeCoverage(faces: readonly FontFace[]): false | ((text: string) => boolean) {
  const [first] = faces;
  if (faces.some((face) => face.weight !== first!.weight || face.style !== first!.style || face.stretch !== first!.stretch)) return false;
  const later: (Uint32Array | null)[] = [];
  for (let i = faces.length - 1; i >= 0; i--) {
    const face = faces[i]!;
    const range = parseUnicodeRangePairs(face.unicodeRange);
    if (!inPairs(range, 0x20)) { later.push(range); continue; }
    if (face.status !== undefined && face.status !== 'loaded') return false;
    return (text) => {
      for (const character of text) {
        const scalar = character.codePointAt(0)!;
        if (!inPairs(range, scalar) || later.some((other) => inPairs(other, scalar))) return false;
      }
      return true;
    };
  }
  return false;
}

/**
 * The texts whose painting face the Canvas font box of `font` belongs to:
 * true for every text, false for none that can be told, else a test.
 * Canvas reports the box of the first available face of the list. The first
 * entry the context's FontFaceSet registers decides it when an installed
 * entry does not come first: a family registered as several FontFaces for the
 * requested style and weight reports the box of the one that holds the space
 * (compositeCoverage). Entries before it that the set does not register are
 * installed or absent; an installed one would own the box, so treating the
 * later split family as ambiguous only declines a measurement. The same rule
 * holds for every family.
 */
export function fontBoxCoverage(context: CanvasFontBoxProbeContext, font: string): boolean | ((text: string) => boolean) {
  const set = contextFontSet(context);
  if (!set || typeof set.forEach !== 'function') return true;
  const split = /^(.*?\d*\.?\d+px\s+)(.+)$/su.exec(font);
  const entries = split ? parseFamilyList(split[2]!) : null;
  if (!entries) return false;
  for (const entry of entries) {
    if (entry.generic) return true;
    const faces = fontFacesForTuple(set, entry.name, font);
    if (faces.length > 0) return faces.length === 1 || compositeCoverage(faces);
  }
  return true;
}

/** Answers of {@link faceDrawsAny} for installed faces, by font and text. An
 * installed face does not change while the page lives, so they outlast the
 * presentations that ask; only families the host has are kept. */
const installedDraws = new Map<string, boolean>();

/**
 * Whether the face of the one family `family` that the Canvas font `font`
 * names draws any of `characters`, which have ink. Registered FontFaces that
 * declare ranges are judged by them: measuring would make the browser fetch
 * the part that holds the character. Other faces are measured
 * ({@link fontDrawsAny}; `controls` is the caller's). False when the realm
 * cannot judge.
 */
export function faceDrawsAny(
  context: CanvasFontBoxProbeContext, family: string, font: string, characters: string, controls: SentinelControls,
): boolean {
  const set = contextFontSet(context);
  const faces = set && typeof set.forEach === 'function' ? fontFacesForTuple(set, family, font) : undefined;
  if (faces?.length) {
    const ranges = faces.map((face) => parseUnicodeRangePairs(face.unicodeRange));
    const stated = ranges.filter((range) => range && !(range[0] === 0 && range[1] === 0x10ffff));
    if (stated.some((range) => [...characters].some((character) => inPairs(range, character.codePointAt(0)!)))) return true;
    if (stated.length === ranges.length) return false;
  }
  // Without a font set (a Node canvas) a family may be registered unseen.
  const installed = faces?.length === 0;
  const key = `${font}\0${characters}`;
  const known = installed ? installedDraws.get(key) : undefined;
  if (known !== undefined) return known;
  const draws = fontDrawsAny(context, font, characters, controls);
  if (installed && draws !== undefined) installedDraws.set(key, draws);
  return draws ?? false;
}

/** Whether the Canvas font box of `font` cannot be attributed to the one face
 * that paints `text`; without a text, to one face for every text. */
export function fontBoxAmbiguous(context: CanvasFontBoxProbeContext, font: string, text?: string): boolean {
  const covers = fontBoxCoverage(context, font);
  return typeof covers === 'boolean' ? !covers : text === undefined || !covers(text);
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
 * usable box or the box is ambiguous for `text` ({@link fontBoxAmbiguous}).
 */
export function canvasFontFaceBox(
  context: CanvasFontBoxProbeContext,
  font: string,
  text?: string,
): { ascent: number; descent: number } | undefined {
  if (fontBoxAmbiguous(context, font, text)) return undefined;
  const sized = font.replace(/\d*\.?\d+px(?=\s)/u, `${FONT_BOX_PROBE_PX}px`);
  return withProbeTextState(context, () => {
    context.font = sized;
    const measured = context.measureText('M');
    const ascent = measured.fontBoundingBoxAscent;
    const descent = measured.fontBoundingBoxDescent;
    if (!(Number.isFinite(ascent) && Number.isFinite(descent) && ascent + descent > 0)) return undefined;
    return { ascent: ascent / FONT_BOX_PROBE_PX, descent: descent / FONT_BOX_PROBE_PX };
  });
}
