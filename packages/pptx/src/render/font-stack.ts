/** CSS font strings and line metrics of a text run on the viewing host. */
import { scopeServedFontFamilies } from '@silurus/ooxml-core/internal/css-font-family';
import {
  arabicFallbackGroup, containsArabicFallbackText,
} from '@silurus/ooxml-core/internal/font-stack';
import { fontFamilyKey } from '@silurus/ooxml-core/internal/font-sources';
import {
  type CjkLang, type FontGenericClass, normalizeLocalFontMetricFamily, farEastClassFromCharset,
  faceDrawsAny, fontFamilyOwningAscii, fontFamilyOwningEach, fontFamilyOwningText, sentinelsWork,
  type CanvasFontBoxProbeContext, type OwningFamily, cjkFallbackChain, cjkLangFromCharset,
  cssGenericFamily, genericClassFromFontData, isArabicCharset, symbolTextToUnicodeSegments,
  type SymbolTextSegment, substituteEntryCoversText,
} from '@silurus/ooxml-core';
import {
  containsCjkScript, fallbackFamilyList, fallbackScriptsOf, nonCjkFallbackGroups,
  type ScriptFallbackGroup,
} from '@silurus/ooxml-core/internal/script-preload-accumulator';
import {
  powerPointFaceMetrics, FACE_METRICS_PROBE_PX, type PowerPointFaceMetrics,
} from '../powerpoint-line-metrics.js';
import { parseFontDataByte, type PptxTextFontData } from '../run-font-data.js';
import type { RenderContext, LoadedFontSubstitutions, RenderLineFaces, FontOwners } from './context.js';

/**
 * Resolve OOXML theme font references (e.g. "+mn-ea", "+mj-lt") to CSS-safe font names.
 * Canvas will silently ignore an invalid CSS font string, keeping whatever font was set before —
 * leading to wrong text size. Map theme references to generic families as a safe fallback.
 */
export function normalizeFontFamily(family: string | null, rc: RenderContext): string {
  const isolated = (name: string): string =>
    rc.embeddedFontAliases?.get(name.trim().toLowerCase()) ?? name;
  if (!family) return isolated(rc.themeMinorFont ?? 'sans-serif');
  if (family.startsWith('+')) {
    // +mn-lt = minor Latin, +mj-lt = major Latin, +mn-ea = minor East Asian, +mj-ea = major East Asian
    if (family === '+mj-lt' || family === '+mj-ea' || family === '+mj-cs') {
      return isolated(rc.themeMajorFont ?? 'sans-serif');
    }
    // +mn-lt, +mn-ea, +mn-cs, or any other + prefix → minor font
    return isolated(rc.themeMinorFont ?? 'sans-serif');
  }
  // OOXML typeface sometimes appends ",<generic>" hint (e.g. "Wingdings,Sans-Serif").
  // Strip it so the CSS font name resolves to the actual named font.
  const primary = family.split(',')[0].trim();
  if (!primary) return rc.themeMinorFont ?? 'sans-serif';
  return isolated(primary);
}

/** CSS generic font families — must NOT be quoted in a canvas font string. */
const CSS_GENERIC_FAMILIES = new Set([
  'serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui',
]);

/** The generic class of each CSS keyword that has one (core
 * LATIN_GENERIC_FACES); `cursive`, `fantasy` and `system-ui` have none. */
const GENERIC_CLASS: Readonly<Record<string, FontGenericClass | undefined>> = Object.freeze({
  'serif': 'serif', 'sans-serif': 'sans', 'monospace': 'mono',
});

/** CSS generic for a face from its recorded data (core font-class.ts). */
function genericFallback(data: PptxTextFontData | undefined): string {
  return cssGenericFamily(genericClassFromFontData(data
    ? { pitchFamily: parseFontDataByte(data.pitchFamily), panose: data.panose }
    : undefined));
}

/**
 * Build the CSS font-family LIST for a (already-normalized, non-generic) face:
 * named face + loaded substitute + script Noto fallbacks +
 * inferred generic. The script fallbacks are:
 *
 * - Arabic runs: matching-class Arabic Notos enter only that run's stack.
 * - CJK faces (Noto KR/SC/TC/JP, ordered by the document's CJK language so
 *   shared Han glyphs take the right shapes — see core/fonts/scripts.ts).
 * - Non-CJK scripts (Cyrillic via Noto Sans/Serif, Thai, Devanagari, Hebrew)
 *   appended unconditionally — no Han collision, browser picks per glyph.
 *
 * Exported for unit testing the fallback ordering.
 */
/** The family a font source served for `authoredFamily` that joins the stack
 * of `text` (cssFontStack), when its face loaded and its script scope covers
 * the text. */
function loadedSubstitute(
  authoredFamily: string,
  text: string,
  substitutions: LoadedFontSubstitutions | undefined,
): string | undefined {
  const loaded = substitutions?.get(fontFamilyKey(authoredFamily));
  return loaded && substituteEntryCoversText(loaded, text, 'any') ? loaded.family : undefined;
}

export function cssFontStack(
  normalized: string,
  authoredFamily = normalized,
  fallback?: CjkLang,
  text = '',
  substitutions?: LoadedFontSubstitutions,
  fontData?: PptxTextFontData,
  eastAsianText = false,
): string {
  const generic = genericFallback(fontData);
  const arabicText = containsArabicFallbackText(text);
  // A family a font source served for the authored family (Calibri → Carlito,
  // a native Noto CJK name → its distribution name, …) enters the stack only
  // when its face actually loaded (design §3.6: data from loaded faces, no
  // vendor table); the authored family stays first, so an installed authored
  // face still wins. Script-scoped visual substitutes (core
  // substitute-script.ts) join only a run that contains their script: a CSS
  // stack cannot split a run.
  const sub = loadedSubstitute(authoredFamily, text, substitutions);
  // Arabic fallbacks join only runs that contain Arabic text. A face whose
  // recorded charset is Arabic (0xB2), and only such a face, leads with them,
  // so the run's Latin/digits stay with the Arabic fallback.
  const variant: 'sans' | 'serif' = generic === 'serif' ? 'serif' : 'sans';
  const authoredCjk = cjkLangFromCharset(parseFontDataByte(fontData?.charset));
  const [latin, ...otherScripts] = nonCjkFallbackGroups(variant);
  const arabic: ScriptFallbackGroup[] = arabicText ? [arabicFallbackGroup(generic === 'serif')] : [];
  // Only the families that may draw the face's own text precede the generic:
  // its substitute, then the Arabic Notos of an Arabic face, the CJK chain of
  // a CJK face, or the Latin Noto. The Latin Noto is proportional, so a face
  // recorded as monospaced (font-class.ts) goes to the generic's own Latin face
  // and keeps the Noto after it. Every other script's fallback follows the
  // generic, and fallbackFamilyList moves those of the scripts this run
  // holds ahead of it again, so a host's script face never draws or sizes a
  // Latin run while a script run still reaches the library face first.
  let lead: readonly string[];
  let after: ScriptFallbackGroup[];
  const latinClass = authoredCjk ? undefined : GENERIC_CLASS[generic];
  if (arabicText && isArabicCharset(parseFontDataByte(fontData?.charset))) {
    lead = arabic[0]!.families;
    after = fallback ? [{ script: 'cjk', families: cjkFallbackChain(fallback, 'sans') }] : [];
  } else {
    const cjk = authoredCjk ?? fallback;
    const cjkFamilies = cjk ? cjkFallbackChain(cjk, variant).filter((name) => name !== sub) : [];
    const cjkGroup: ScriptFallbackGroup = { script: 'cjk', families: cjkFamilies };
    const latinLeads = !authoredCjk && latinClass !== 'mono';
    lead = authoredCjk ? cjkFamilies : latinLeads ? latin!.families : [];
    after = [
      ...(latinLeads ? [] : [latin!]), ...otherScripts,
      ...(authoredCjk ? [] : [cjkGroup]), ...arabic,
    ];
  }
  return fallbackFamilyList(
    { lead: [normalized, ...(sub ? [sub] : []), ...lead], latin: latinClass, generic, after },
    fallbackScriptsOf(text),
    eastAsianText,
  );
}

/**
 * Map weight words in a face name to the OpenType OS/2.usWeightClass name
 * classes: https://learn.microsoft.com/en-us/typography/opentype/spec/os2#usweightclass
 * This name-based substitution policy reads no font data: a named
 * weight can be a separate RIBBI family whose regular face is recorded as 400
 * (e.g. Franklin Gothic Medium), which loses the design weight on substitution.
 * Names without a weight word keep the run's regular/bold selection; explicit
 * run bold takes precedence in buildFont. Never tune for a substitute's stroke.
 */
function namedFaceWeight(family: string): number | null {
  const name = family.toLowerCase();
  if (/\bthin\b/.test(name)) return 100;
  if (/\b(extra[- ]?light|ultra[- ]?light)\b/.test(name)) return 200;
  if (/\blight\b/.test(name)) return 300;
  if (/\b(black|heavy)\b/.test(name)) return 900;
  if (/\b(extra[- ]?bold|ultra[- ]?bold)\b/.test(name)) return 800;
  if (/\b(semi[- ]?bold|demi[- ]?bold)\b/.test(name)) return 600;
  if (/\bbold\b/.test(name)) return 700;
  if (/\bmedium\b/.test(name)) return 500;
  if (/\b(normal|regular)\b/.test(name)) return 400;
  return null;
}

const FONT_STRING_LIMIT = 4096;

/**
 * The Canvas font of a run (composeFont), kept for one render. A run's text
 * enters the font only through the scripts it holds and whether a
 * script-scoped served substitute covers it, so runs that agree on those share
 * one entry: a paragraph of many short runs builds each distinct stack once,
 * not once per run (stacked-text.test.ts, 80,000 one-mark runs).
 */
export function buildFont(
  bold: boolean,
  italic: boolean,
  sizePx: number,
  family: string,
  rc: RenderContext,
  text = '',
  fontData?: PptxTextFontData,
  eastAsianText = false,
): string {
  // The entries hold for one set of font sources and embedded-font aliases:
  // a context that carries other ones (replaced, or a spread copy) starts
  // over. A derived context (`{ ...rc, cjkFallback }`) shares the entries, so
  // the scalar context fields composeFont reads join the key.
  let store = rc.fontStrings;
  if (!store || store.sources !== rc.fontSources || store.aliases !== rc.embeddedFontAliases
    || store.authored !== rc.embeddedFontAuthoredFamilies) {
    store = {
      sources: rc.fontSources,
      aliases: rc.embeddedFontAliases,
      authored: rc.embeddedFontAuthoredFamilies,
      fonts: new Map(),
    };
    rc.fontStrings = store;
  }
  const normalized = normalizeFontFamily(family, rc);
  // A generic family's font is cheaper to compose than to look up.
  if (CSS_GENERIC_FAMILIES.has(normalized)) return composeFont(bold, italic, sizePx, family, rc, text, fontData, eastAsianText);
  const substitute = rc.fontSources?.substitutions.get(fontFamilyKey(authoredFamilyOf(normalized, rc)));
  // JSON keeps null apart from '' and every string whole; the size is keyed
  // as the font prints it (JSON would turn every non-finite size into null).
  const key = JSON.stringify([
    rc.cjkFallback ?? null, rc.themeMajorFont ?? null, rc.themeMinorFont ?? null,
    bold, italic, String(sizePx), family, eastAsianText,
    fontData?.charset ?? null, fontData?.pitchFamily ?? null, fontData?.panose ?? null,
    containsCjkScript(text), containsArabicFallbackText(text), fallbackScriptsOf(text),
    substitute && substituteEntryCoversText(substitute, text, 'any') ? substitute.family : null,
  ]);
  const cached = store.fonts.get(key);
  if (cached !== undefined) return cached;
  const font = composeFont(bold, italic, sizePx, family, rc, text, fontData, eastAsianText);
  if (store.fonts.size >= FONT_STRING_LIMIT) store.fonts.clear();
  store.fonts.set(key, font);
  return font;
}

function composeFont(
  bold: boolean,
  italic: boolean,
  sizePx: number,
  family: string,
  rc: RenderContext,
  text: string,
  fontData?: PptxTextFontData,
  eastAsianText = false,
): string {
  const style  = italic ? 'italic ' : '';
  const normalized = normalizeFontFamily(family, rc);
  const authoredFamily = authoredFamilyOf(normalized, rc);
  const inferredWeight = namedFaceWeight(authoredFamily);
  const weight = bold ? 'bold ' : inferredWeight ? `${inferredWeight} ` : '';
  // Shared Han takes the presentation's CJK fallback (resolved from its text
  // scripts and the viewer language), never a language read from a face name.
  const fallback = containsCjkScript(text) ? rc.cjkFallback ?? undefined : undefined;
  if (CSS_GENERIC_FAMILIES.has(normalized)) {
    // A generic family (an authored one, or the DrawingML hard default when
    // every font slot is empty, text.rs HARD_DEFAULT_LATIN_FACE) paints its
    // Latin text with the host's generic face (its Latin face first, core
    // LATIN_GENERIC_FACES), and takes the library fallback
    // groups of its class after it: each script's group (and the CJK chain)
    // moves ahead of the generic only for text of its script, so none of them
    // becomes the first available face that draws the Latin text and sizes
    // the line box. Text with a CJK chain keeps the class's Latin face ahead
    // of the generic instead, so a host's CJK generic never draws its Latin.
    // A monospace
    // generic has no non-CJK library groups.
    const variant = normalized === 'serif' ? 'serif' : 'sans';
    const [latin, ...otherScripts] = normalized === 'monospace' ? [] : nonCjkFallbackGroups(variant);
    const cjk = fallback ? cjkFallbackChain(fallback, variant) : [];
    const latinLeads = latin !== undefined && cjk.length > 0;
    const after: ScriptFallbackGroup[] = [
      ...(latin && !latinLeads ? [latin] : []),
      ...otherScripts,
      ...(cjk.length ? [{ script: 'cjk' as const, families: cjk }] : []),
      ...(latin && containsArabicFallbackText(text) ? [arabicFallbackGroup(variant === 'serif')] : []),
    ];
    const list = fallbackFamilyList(
      { lead: latinLeads ? latin.families : [], latin: GENERIC_CLASS[normalized], generic: normalized, after },
      fallbackScriptsOf(text), eastAsianText,
    );
    return `${style}${weight}${sizePx}px ${scopeServedFontFamilies(list, rc.fontSources?.families)}`;
  }
  const stack = cssFontStack(
    normalized, authoredFamily, fallback, text,
    rc.fontSources?.substitutions, fontData, eastAsianText,
  );
  // Served faces are registered under this presentation's private families
  // (core source-session.ts): every family of the stack a source served is
  // preceded by its private family, so measurement and painting select this
  // presentation's faces and never another document's.
  return `${style}${weight}${sizePx}px ${scopeServedFontFamilies(stack, rc.fontSources?.families)}`;
}

const OWNING_FACE_LIMIT = 4096;
const PRINTABLE_ASCII_RE = /^[ -~]+$/u;

/** A presentation's answers by the realm's font faces
 *  (RenderContext.realmFaces). Only a family named before every generic of
 *  its list is kept: a generic is another face in another language, which a
 *  canvas inherits from where it is attached or was made, so answers that
 *  asked one stay with their render, as does a generic's box. */
const lineFacesByRealm = new WeakMap<object, RenderLineFaces>();

export const createLineFaces = (): RenderLineFaces => ({ fonts: new Map(), lists: new Map(), metrics: new Map(), farEast: new Map(), farEastControls: new Map(), roles: new Map(), size: 0 });

function renderLineFaces(rc: RenderContext): RenderLineFaces {
  return rc.lineFaces ??= createLineFaces();
}

function keptLineFaces(rc: RenderContext): RenderLineFaces {
  const faces = rc.realmFaces?.();
  if (!faces) return renderLineFaces(rc);
  let kept = lineFacesByRealm.get(faces);
  if (!kept) lineFacesByRealm.set(faces, kept = createLineFaces());
  return kept;
}

function countOwner(caches: RenderLineFaces): void {
  if (caches.size >= OWNING_FACE_LIMIT) {
    caches.fonts.clear();
    caches.lists.clear();
    caches.size = 0;
  }
  caches.size += 1;
}

function fontOwners(caches: RenderLineFaces, font: string): FontOwners {
  const cached = caches.fonts.get(font);
  if (cached) return cached;
  countOwner(caches);
  // Ownership does not depend on the size.
  const probe = atProbeSize(font);
  let owners = caches.lists.get(probe);
  if (!owners) caches.lists.set(probe, owners = { font: probe, texts: new Map() });
  caches.fonts.set(font, owners);
  return owners;
}

/** Characters that are a grapheme cluster of their own beside each other and
 *  always have ink: kana, ideographs and Hangul syllables. */
const LONE_CJK_RE = /[\u3041-\u3096\u30a1-\u30fa\u30fc\u3400-\u4dbf\u4e00-\u9fff\uac00-\ud7a3]/u;
/** How far ahead of an asked character its run is read for others. */
const OWNER_LOOKAHEAD = 256;

/** The run that holds an asked text, at offset `at`. */
export interface TextInRun { readonly run: string; readonly at: number }

/** Texts are asked cluster by cluster, so the printable-ASCII ones, most of
 *  a Latin deck, share one proof per list, and the East Asian letters of a
 *  run share theirs (`within`). */
function owningFace(
  ctx: CanvasFontBoxProbeContext,
  render: RenderLineFaces,
  kept: RenderLineFaces,
  font: string,
  text: string,
  within?: TextInRun,
): OwningFamily | null | undefined {
  // Sentinels that load later are another state of the realm's faces, and so
  // another `kept`. A realm without them (a Node canvas) is asked once.
  if (!(kept.judgeable ??= sentinelsWork(ctx))) return undefined;
  const [here, across] = [fontOwners(render, font), fontOwners(kept, font)];
  const store = (owner: OwningFamily | null | 'mixed') =>
    owner && owner !== 'mixed' && !owner.pastGeneric ? across : here;
  if (PRINTABLE_ASCII_RE.test(text)) {
    let owner = across.ascii ?? here.ascii;
    if (owner === undefined) {
      owner = fontFamilyOwningAscii(ctx, here.font, true);
      if (owner === undefined) return undefined;
      store(owner).ascii = owner;
    }
    if (owner !== 'mixed') return owner;
  }
  const known = (asked: string) => across.texts.get(asked) ?? here.texts.get(asked);
  const cached = known(text);
  if (cached !== undefined) return cached;
  const keep = (asked: string, owner: OwningFamily | null) => {
    countOwner(store(owner) === here ? render : kept);
    store(owner).texts.set(asked, owner);
  };
  if (within && text.length === 1 && LONE_CJK_RE.test(text)) {
    const letters = new Set(text);
    for (const letter of within.run.slice(within.at, within.at + OWNER_LOOKAHEAD)) {
      if (LONE_CJK_RE.test(letter) && known(letter) === undefined) letters.add(letter);
    }
    const settle = (asked: readonly string[]): void => {
      const owner = fontFamilyOwningEach(ctx, here.font, asked.join(''), true);
      if (owner === 'mixed' && asked.length > 1) {
        const half = asked.length >> 1;
        settle(asked.slice(0, half));
        settle(asked.slice(half));
      } else if (owner !== 'mixed' && owner !== undefined) {
        for (const letter of asked) keep(letter, owner);
      }
    };
    settle([...letters]);
    const settled = known(text);
    if (settled !== undefined) return settled;
  }
  const owner = fontFamilyOwningText(ctx, here.font, text, true);
  if (owner !== undefined) keep(text, owner);
  return owner;
}

/** Whether the owning face draws the ideograph or the Hangul syllable that
 *  every East Asian code page of its script has. */
function drawsFarEast(ctx: CanvasFontBoxProbeContext, owner: OwningFamily, faces: RenderLineFaces): boolean {
  let draws = faces.farEast.get(owner.font);
  if (draws === undefined) {
    draws = faceDrawsAny(ctx, owner.family, owner.font, '\u4e00\uac00', faces.farEastControls);
    faces.farEast.set(owner.font, draws);
  }
  return draws;
}

/** What `owner` is to the authored `family`: the face itself, or the private
 *  one a source serves it under; the face a font source declares as the
 *  substitute of the absent family for every script; or neither. Asked for
 *  every cluster of a body of natural lines, so kept with the render, whose
 *  sources do not change. */
function faceRole(owner: string, family: string, rc: RenderContext): 'authored' | 'substitute' | 'other' {
  const { roles } = renderLineFaces(rc);
  let byOwner = roles.get(family);
  if (!byOwner) roles.set(family, byOwner = new Map());
  let role = byOwner.get(owner);
  if (!role) {
    const owns = (name: string): boolean => {
      const key = fontFamilyKey(normalizeFontFamily(name, rc));
      return fontFamilyKey(owner) === key || owner === rc.fontSources?.families.get(key);
    };
    if (owns(family)) {
      role = 'authored';
    } else {
      const substitute = rc.fontSources?.substitutions
        .get(fontFamilyKey(authoredFamilyOf(normalizeFontFamily(family, rc), rc)));
      role = substitute && !substitute.script && owns(substitute.family) ? 'substitute' : 'other';
    }
    byOwner.set(owner, role);
  }
  return role;
}

/** A one-family Canvas font re-sized to the face-metrics probe size. */
function atProbeSize(font: string): string {
  return font.replace(/\d*\.?\d+px(?=\s)/u, `${FACE_METRICS_PROBE_PX}px`);
}

/**
 * The PowerPoint line metrics of a run's text (powerPointFaceMetrics): the
 * Canvas font box of the face that paints `text` in the stack buildFont
 * selects for it (script fallbacks, served substitutes, deck-embedded
 * aliases), proven with the route sentinels (core fontFamilyOwningText). An
 * empty text (a break or end mark) asks which face paints a space: the first
 * face of the stack the realm has. A generic entry can own the text too:
 * the hard default uses one, and discarding its measured ascent share
 * changes the baseline even with unchanged a:spcPct (§21.1.2.2.11).
 * Unattributed browser fallback keeps the ordinary line model. A realm that cannot judge ownership measures
 * only a face proven to paint the authored family itself (a deck-embedded
 * face, or an authored family installed on this host).
 *
 * `within` is the run `text` is one cluster of, whose other clusters are asked
 * next with the same arguments.
 *
 * `fontData` is the slot's DrawingML record of the AUTHORED face
 * (run-font-data.ts); its charset gives the #1604 Far East class (core
 * far-east-class.ts), only when that face paints. PowerPoint takes the class
 * from the face itself: its PDFs give a face without a charset, as a theme
 * font, the same line, also for Latin text alone. So a face without a record
 * has the class when it draws East Asian letters; a canvas that cannot judge
 * its faces goes by the text.
 *
 * Fitted text (SmartArt) takes the height of a line from the authored face or
 * its declared substitute only: with the line of a taller stand-in it leaves
 * the box it was fitted to, so there any other face keeps 1.2 × size. An
 * ordinary body takes the line of the face that paints, which is nearer than
 * 1.2 where an East Asian face with a taller line is absent.
 */
export function lineMetricFor(
  family: string,
  bold: boolean,
  italic: boolean,
  rc: RenderContext,
  ctx: CanvasFontBoxProbeContext | undefined,
  fontData?: PptxTextFontData,
  text = '',
  paintFont?: string,
  within?: TextInRun,
): PowerPointFaceMetrics | undefined {
  if (!ctx) return undefined;
  const charset = parseFontDataByte(fontData?.charset);
  const recorded = farEastClassFromCharset(charset);
  const farEast = recorded ?? rc.naturalLines !== undefined;
  const font = paintFont ?? buildFont(bold, italic, FACE_METRICS_PROBE_PX, family, rc, text, fontData);
  const [render, kept] = [renderLineFaces(rc), keptLineFaces(rc)];
  const owner = owningFace(ctx, render, kept, font, text || ' ', within);
  if (owner !== undefined) {
    if (!owner) return undefined;
    // A served or embedded alias identifies the same face. A generic or
    // substitute owns its measured box but has no claim to this charset.
    const fitted = rc.naturalLines === 'fitted';
    const role = (farEast || fitted) && !owner.generic ? faceRole(owner.family, family, rc) : 'other';
    const ownerFarEast = farEast && role === 'authored' && (recorded ?? (containsCjkScript(text) || drawsFarEast(ctx, owner, kept)));
    const metrics = powerPointFaceMetrics(ctx, owner.font, ownerFarEast, (owner.generic ? render : kept).metrics, text || ' ');
    return fitted && role === 'other' ? metrics?.unknown : metrics;
  }
  if (CSS_GENERIC_FAMILIES.has(family)) return undefined;
  const normalized = normalizeFontFamily(family, rc);
  const embedded = rc.embeddedFontAuthoredFamilies?.has(normalized) === true;
  if (!embedded && !familyInstalled(authoredFamilyOf(normalized, rc), rc)) return undefined;
  return powerPointFaceMetrics(ctx, buildFont(bold, italic, FACE_METRICS_PROBE_PX, family, rc, ''),
    recorded ?? (farEast && containsCjkScript(text)), render.metrics, text || ' ');
}

/**
 * Symbol-encoded text (core symbol-font.ts; ECMA-376 §21.1.2.3.10 `a:sym`,
 * §21.1.2.3.7 `a:latin`, §21.1.2.4.3 `a:buFont`) as this render paints it
 * when kept: `keptFont` is the Canvas font the kept text is drawn with, and
 * the core oracle asks this render's painting context which codes that very
 * font draws itself (core symbol-face.ts). `bare`: `text` is one bare code
 * 0x20..0xFF of a Latin symbol face; it is left alone when the font could
 * not be judged, as in 0.89.
 */
export function symbolFaceSegments(
  text: string,
  family: string,
  bold: boolean,
  italic: boolean,
  rc: RenderContext,
  keptFont: string,
  bare = false,
): SymbolTextSegment[] {
  const authoredFamily = authoredFamilyOf(family, rc);
  if (!rc.symbolFaces) return bare ? [{ text, mapped: false }] : symbolTextToUnicodeSegments(text, authoredFamily);
  if (bare && rc.symbolFaces.draws(text, keptFont) === undefined) return [{ text, mapped: false }];
  // Converted text paints in the generic sans-serif stack (paragraphInputRuns,
  // paragraphBullet); its colour proof is made in that stack.
  return rc.symbolFaces.segments(text, authoredFamily, keptFont,
    (converted) => buildFont(bold, italic, 32, 'sans-serif', rc, converted));
}

/** The authored family behind a normalized one (an embedded alias). */
export function authoredFamilyOf(family: string, rc: RenderContext): string {
  return rc.embeddedFontAuthoredFamilies?.get(family) ?? family;
}

/** Whether an installed face of the family paints the authored name
 * (office-family-presence.ts): CSS font matching then paints that installed
 * family, synthesizing weight/style. */
function familyInstalled(family: string, rc: RenderContext): boolean {
  return rc.officeInstalledFamilies?.includes(normalizeLocalFontMetricFamily(family)) === true;
}
