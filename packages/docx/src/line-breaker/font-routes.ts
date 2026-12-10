import type { CjkLang } from '@silurus/ooxml-core';
import { quoteCssFontFamily } from '@silurus/ooxml-core/internal/css-font-family';
import { quoteCssFontFamilies } from '@silurus/ooxml-core/internal/font-stack';
import type { DocxTextRun, FieldRun } from '../types';
import type { CanvasFontRoute } from '@silurus/ooxml-core';
import { cjkLangFromCharset, genericClassFromFontData, isArabicCharset, normalizeFontMetricFamily, canvasFontRouteFaces, canvasFontString } from '@silurus/ooxml-core';
import { cjkFallbackGroup, fallbackFamilyList, nonCjkFallbackGroups, type FallbackFamilyStack, type ScriptFallbackGroup } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import type { ParagraphLayoutSource } from '../layout/text.js';
import { type LayoutTextSeg } from './model.js';
import { fontFamilyAlternates, type FontFamilyAltNames } from '../font-alt-names.js';

export { fontFamilyAlternates, type FontFamilyAltNames };

// -- Math (OMML) rendering via MathJax ---------------------------------------
// Each equation is converted OMML AST -> MathML -> MathJax SVG, then rasterized
// to an auxiliary Canvas once (async, before pagination). Layout reads cached
// em-extents synchronously; drawing blits the Canvas. Skipped entirely for
// math-free documents.

/** Quote each family for a CSS font-family list. */
export const quoteAll = quoteCssFontFamilies;


/** Generic Arabic fallback families (loaded when a font source serves them). */
export const ARABIC_TAIL_SANS = ['Noto Naskh Arabic', 'Noto Sans Arabic'] as const;
const ARABIC_TAIL_GROUP: ScriptFallbackGroup = { script: 'arabic', families: ARABIC_TAIL_SANS };


/**
 * Fallback TAIL (everything after the requested face) for a Latin/CJK run of
 * the `variant` class, as a stack (core fallbackFamilyList).
 *
 * - `cjk`: the face's CJK language from its font-table charset (§17.8.3.2,
 *   `cjkLangFromCharset`), or `null` when the document records none. The tail
 *   then follows the document/viewer `fallback` language (default `jp`), so
 *   shared Han glyphs take that language's shapes (see core/fonts/scripts.ts).
 *   Only library fallback families appear: no named platform face is chosen
 *   for any authored face.
 *
 * Order: a non-CJK face is followed by the Latin/Cyrillic/Greek Noto, a CJK
 * face by its CJK chain; then the generic keyword; then the remaining script
 * fallbacks, each tagged with its script. The generic keyword sits right
 * after the families that may draw the face's own text, and every
 * script-specific fallback follows it. CSS per-glyph fallback continues past a
 * generic family (CSS Fonts 4 §5.1), so those faces still draw the glyphs of
 * their script that earlier faces lack, but none of them can become the list's
 * first available face. The first available face draws the run's Latin text
 * and sets its line box (the Canvas font box, the strut of a native route), so
 * a script fallback a host happens to provide (an Arabic, Hebrew or CJK face)
 * must never draw or size the lines of a face whose script it is not. With
 * every family before the generic absent, the generic draws and sizes the run.
 * These are the lists for Latin text: the font resolver moves the groups of
 * each script the resolved text holds ahead of the generic (core
 * fallbackFamilyList), so CJK or Arabic text still reaches the library face
 * before a browser's generic family can paint it.
 */
function tailStack(variant: 'sans' | 'serif', cjk: CjkLang | null, fallback?: CjkLang): FallbackFamilyStack {
  const generic = variant === 'serif' ? 'serif' : 'sans-serif';
  const cjkGroup = cjkFallbackGroup(cjk ?? fallback ?? 'jp', variant);
  const [latin, ...scripts] = nonCjkFallbackGroups(variant);
  if (cjk == null) return { lead: latin!.families, generic, after: [...scripts, cjkGroup, ARABIC_TAIL_GROUP] };
  return { lead: cjkGroup.families, generic, after: [ARABIC_TAIL_GROUP, latin!, ...scripts] };
}


/** Sans fallback tail; see {@link tailStack}. */
export function sansTail(cjk: CjkLang | null, fallback?: CjkLang): string {
  return fallbackFamilyList(tailStack('sans', cjk, fallback));
}


/** Serif counterpart of {@link sansTail}. */
export function serifTail(cjk: CjkLang | null, fallback?: CjkLang): string {
  return fallbackFamilyList(tailStack('serif', cjk, fallback));
}


/** Resolve a requested font-family name to a CSS font-family string with
 *  appropriate fallback chain.
 *
 *  Every face is classified by the same rule over `word/fontTable.xml` data,
 *  never by its name:
 *  - generic class: `<w:family>` (§17.8.3.10, ST_FontFamily §17.18.30) with
 *    `<w:pitch>` (§17.8.3.14): `roman` -> serif, `swiss` -> sans-serif, a
 *    `fixed` pitch -> monospace; anything else (script, decorative, auto,
 *    variable-pitch modern, or a face absent from the table) -> sans-serif.
 *  - CJK language: `<w:charset>` (§17.8.3.2; JIS/Hangul/Johab/GB2312/Big5),
 *    else the document/viewer CJK fallback.
 *  - Arabic charset (0xB2): the Arabic Noto fallbacks lead the tail.
 */
/**
 * Per-document memo for {@link normalizeFontFamily}. The regex/classifier work
 * inside is a pure function of `(family, fontFamilyClasses)`, and
 * `fontFamilyClasses` is a stable per-document object (body acquisition threads
 * `doc.fontFamilyClasses` — one identity per render). Keying the outer WeakMap on
 * that object identity gives per-doc caching with zero call-site churn (both
 * callers already pass `fontFamilyClasses`) and no leak: the inner
 * family→result Map is collected with the document's classes object. Same idiom
 * as `sheetAxisCache`. Chosen over threading an explicit cache
 * param through buildFont because both call sites already carry the classes
 * object, so identity-keying needs no signature changes anywhere.
 */
export const fontFamilyNormalizeCache = new WeakMap<Record<string, string>, Map<string, string>>();


/** Companion to {@link fontFamilyNormalizeCache}: maps a `fontFamilyClasses`
 *  object (stable per-document identity) to the sibling per-font PITCH map
 *  (ECMA-376 §17.8.3.14 `<w:pitch>`: font name → "fixed" | "variable" |
 *  "default"). `normalizeFontFamily` reads it to decide whether a
 *  `family="modern"` (§17.8.3.10) face is genuinely monospace: only "fixed"
 *  (§17.18.66 Fixed Width) is. Keyed on the classes object so the pitch threads
 *  for free through every existing `fontFamilyClasses` call site — exactly like
 *  the normalize cache — with no second map plumbed through the renderer. */
export const fontFamilyPitchesByClasses = new WeakMap<
  Record<string, string>,
  Record<string, string>
>();


/** Companion to {@link fontFamilyPitchesByClasses} for the §17.8.3.2
 *  `<w:charset>` map (font name -> hex charset byte), bound by
 *  {@link fontClassesWithPitches}. */
export const fontFamilyCharsetsByClasses = new WeakMap<
  Record<string, string>,
  Record<string, string>
>();

/** Companion for the §17.8.3.13 `<w:panose1>` map (font name -> 20 hex
 *  digits), bound by {@link fontClassesWithPitches}. */
export const fontFamilyPanosesByClasses = new WeakMap<
  Record<string, string>,
  Readonly<Record<string, string>>
>();


/** Companion for the §17.8.3.1 `<w:altName>` lists (primary font name -> its
 *  alternate names in authored order), bound by {@link fontClassesWithPitches}. */
export const fontFamilyAltNamesByClasses = new WeakMap<
  Record<string, string>,
  FontFamilyAltNames
>();

// fontTable names and run names refer to the same family regardless of casing.
// Normalize each immutable per-document facts map once rather than scanning it
// for every glyph's fallback chain. This uses the same key as metric resolution.
export const normalizedFontTableFacts = new WeakMap<Record<string, string>, Map<string, string | null>>();


export function fontTableFact(facts: Record<string, string>, family: string): string | undefined {
  let normalized = normalizedFontTableFacts.get(facts);
  if (!normalized) {
    normalized = new Map<string, string | null>();
    for (const [name, value] of Object.entries(facts)) {
      const key = normalizeFontMetricFamily(name);
      if (!normalized.has(key)) normalized.set(key, value);
      // Conflicting records for one case-insensitive family do not establish
      // an authoritative classification or pitch; use the ordinary fallback.
      else if (normalized.get(key) !== value) normalized.set(key, null);
    }
    normalizedFontTableFacts.set(facts, normalized);
  }
  return normalized.get(normalizeFontMetricFamily(family)) ?? undefined;
}


/** Bind the §17.8.3.14 pitch map to the §17.8.3.10 classes object and return the
 *  classes object (defaulting to `{}`). Call at each renderer site that
 *  materializes a document's `fontFamilyClasses` for threading, so the classifier
 *  can read a `modern` face's pitch without a second map plumbed through. */
export function fontClassesWithPitches(
  classes: Record<string, string> | undefined,
  pitches: Record<string, string> | undefined,
  charsets?: Record<string, string>,
  panoses?: Readonly<Record<string, string>>,
  altNames?: FontFamilyAltNames,
): Record<string, string> {
  const c = classes ?? {};
  if (altNames && Object.keys(altNames).length > 0) {
    fontFamilyAltNamesByClasses.set(c, altNames);
  }
  if (panoses && Object.keys(panoses).length > 0) {
    fontFamilyPanosesByClasses.set(c, panoses);
  }
  if (pitches && Object.keys(pitches).length > 0) {
    fontFamilyPitchesByClasses.set(c, pitches);
  }
  if (charsets && Object.keys(charsets).length > 0) {
    fontFamilyCharsetsByClasses.set(c, charsets);
  }
  return c;
}


export function normalizeFontFamily(
  family: string | null,
  fontFamilyClasses: Record<string, string> = {},
): string {
  const perDoc =
    fontFamilyNormalizeCache.get(fontFamilyClasses) ??
    (() => {
      const m = new Map<string, string>();
      fontFamilyNormalizeCache.set(fontFamilyClasses, m);
      return m;
    })();
  // `family` may be null; use a distinct sentinel key so a null lookup never
  // collides with a real family named "null".
  const key = family ?? '\0null';
  const cached = perDoc.get(key);
  if (cached !== undefined) return cached;
  // The pitch map is registered once against this stable per-document classes
  // identity, so the result remains a pure function of the memo key.
  const result = normalizeFontFamilyUncached(
    family,
    fontFamilyClasses,
    fontFamilyPitchesByClasses.get(fontFamilyClasses),
    undefined,
    fontFamilyCharsetsByClasses.get(fontFamilyClasses),
    fontFamilyPanosesByClasses.get(fontFamilyClasses),
    fontFamilyAltNamesByClasses.get(fontFamilyClasses),
  );
  perDoc.set(key, result);
  return result;
}


export function normalizeFontFamilyUncached(
  family: string | null,
  fontFamilyClasses: Record<string, string>,
  fontFamilyPitches: Record<string, string> = {},
  cjkFallback?: CjkLang,
  fontFamilyCharsets: Record<string, string> = {},
  fontFamilyPanoses: Readonly<Record<string, string>> = {},
  fontFamilyAltNames: FontFamilyAltNames = {},
): string {
  return fallbackFamilyList(normalizeFontFamilyStack(
    family, fontFamilyClasses, fontFamilyPitches, cjkFallback, fontFamilyCharsets, fontFamilyPanoses,
    fontFamilyAltNames,
  ));
}


/** {@link normalizeFontFamilyUncached} as a stack, before it is joined for
 * the text a route paints (core fallbackFamilyList). */
export function normalizeFontFamilyStack(
  family: string | null,
  fontFamilyClasses: Record<string, string>,
  fontFamilyPitches: Record<string, string> = {},
  cjkFallback?: CjkLang,
  fontFamilyCharsets: Record<string, string> = {},
  fontFamilyPanoses: Readonly<Record<string, string>> = {},
  fontFamilyAltNames: FontFamilyAltNames = {},
): FallbackFamilyStack {
  if (!family || family === 'sans-serif') return tailStack('sans', null, cjkFallback);
  if (family === 'serif') return tailStack('serif', null, cjkFallback);
  const monoTail = (cjk: CjkLang | null): FallbackFamilyStack => {
    // A CJK face's own chain may draw and size it; the CJK chain of a non-CJK
    // face follows the generic until CJK text promotes it.
    const chain = cjkFallbackGroup(cjk ?? cjkFallback ?? 'jp', 'sans');
    return cjk
      ? { lead: chain.families, generic: 'monospace', after: [] }
      : { lead: [], generic: 'monospace', after: [chain] };
  };
  if (family === 'monospace') return monoTail(null);
  // §17.8.3.1: the alternate names locate the same font when the primary
  // name is unavailable, so they follow it in authored order and precede
  // every fallback. CSS first-available matching then tries them in order.
  const alternates = fontFamilyAlternates(fontFamilyAltNames, family);
  const withHead = (stack: FallbackFamilyStack, lead: readonly string[] = []): FallbackFamilyStack =>
    ({ ...stack, lead: [family, ...alternates, ...lead, ...stack.lead] });

  const charset = fontTableFact(fontFamilyCharsets, family);
  const cjk = cjkLangFromCharset(charset);
  // §17.18.30 `modern` is a monospace family and §17.18.66 `fixed` a fixed
  // pitch; an explicit `variable` pitch overrides `modern`, so a proportional
  // modern face (e.g. a condensed CJK sans) never measures as monospace
  // (issue #855). One rule for every face: core font-class.ts.
  // §17.8.3.13 PANOSE fills the class when the family is absent or `auto`.
  const generic = genericClassFromFontData({
    familyClass: fontTableFact(fontFamilyClasses, family),
    pitch: fontTableFact(fontFamilyPitches, family),
    panose: fontTableFact(fontFamilyPanoses as Record<string, string>, family),
  });
  if (generic === 'mono') return withHead(monoTail(cjk));

  // An Arabic face keeps Arabic and Latin/digits in one script-compatible
  // fallback: the Arabic Notos lead (Naskh first for a serif face), then the
  // class's ordinary tail. A face is Arabic by its §17.8.3.2 charset (0xB2)
  // alone, never by its name.
  const serif = generic === 'serif';
  if (isArabicCharset(charset)) {
    const arabic = serif
      ? ['Noto Naskh Arabic', 'Noto Sans Arabic']
      : ['Noto Sans Arabic', 'Noto Naskh Arabic'];
    return withHead(tailStack(serif ? 'serif' : 'sans', null, cjkFallback), arabic);
  }
  return withHead(tailStack(serif ? 'serif' : 'sans', cjk, cjkFallback));
}


export function buildFont(
  bold: boolean,
  italic: boolean,
  sizePx: number,
  family: string | null,
  fontFamilyClasses: Record<string, string> = {},
  fontRoute?: CanvasFontRoute,
): string {
  if (fontRoute) return canvasFontString(fontRoute, sizePx, bold ? 700 : 400, italic ? 'italic' : 'normal');
  const w = bold ? 'bold' : 'normal';
  const s = italic ? 'italic' : 'normal';
  const f = normalizeFontFamily(family, fontFamilyClasses);
  return `${s} ${w} ${sizePx}px ${f}`;
}


/** Selected-resource or native-reference design single-line floor. */
export function segmentIntendedSingleLinePx(
  segment: LayoutTextSeg,
  emPx: number,
  eastAsian = false,
): number {
  const resourceRatio = eastAsian
    ? segment.resolvedEastAsianLineHeightRatio ?? segment.resolvedLineHeightRatio ?? 0
    : segment.resolvedLineHeightRatio ?? 0;
  return resourceRatio * emPx;
}


export function segmentEastAsiaFloorSingleLinePx(
  segment: LayoutTextSeg,
  emPx: number,
  eastAsian = false,
): number {
  const resourceRatio = eastAsian
    ? segment.resolvedEaFloorEastAsianLineHeightRatio
      ?? segment.resolvedEaFloorLineHeightRatio
      ?? 0
    : segment.resolvedEaFloorLineHeightRatio ?? 0;
  return resourceRatio * emPx;
}


export function getDefaultFontSize(para: ParagraphLayoutSource): number {
  for (const run of para.runs) {
    if (run.type === 'text') {
      return (run as unknown as DocxTextRun).fontSize;
    }
    if (run.type === 'field') {
      return (run as unknown as FieldRun).fontSize;
    }
  }
  if (typeof para.defaultFontSize === 'number') return para.defaultFontSize;
  return 10; // pt fallback
}


/** First text/field run's font family. Empty paragraphs fall back to the
 * paragraph's style-resolved default family. */
export function getDefaultFontFamily(
  para: ParagraphLayoutSource,
  eastAsian = false,
): string | null {
  for (const run of para.runs) {
    if (run.type === 'text') return (run as unknown as DocxTextRun).fontFamily;
    if (run.type === 'field') return (run as unknown as FieldRun).fontFamily;
  }
  if (eastAsian && para.defaultFontFamilyEastAsia) return para.defaultFontFamilyEastAsia;
  return para.defaultFontFamily ?? null;
}

/** Whether two segments' routes resolve to the same faces, whatever language
 * each shapes in (core canvasFontRouteFaces). The rules that read a face's
 * own metrics (line geometry, the average-width space floor) compare faces;
 * every measured or shaped comparison uses the route fingerprint itself. */
export function sameRouteFaces(
  left: Readonly<CanvasFontRoute> | undefined,
  right: Readonly<CanvasFontRoute> | undefined,
): boolean {
  // Callers compare fingerprints first (the comparison before languages)
  // and call this only where they differ; routes without a language differ
  // in faces then.
  return left === right
    || (left !== undefined && right !== undefined && (left.lang !== undefined || right.lang !== undefined)
      && canvasFontRouteFaces(left).fingerprint === canvasFontRouteFaces(right).fingerprint);
}
