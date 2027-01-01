/**
 * Shared script → Noto fallback definitions used by the docx / pptx / xlsx
 * renderers and their font-source demand (library fallback families).
 *
 * The library ships NO font binaries; these Noto families are loaded on demand
 * from the application's font sources (`LoadOptions.fonts`) only when one is
 * configured and serves them. The renderers append the relevant Noto family names
 * to the CSS font stack so the browser's per-glyph fallback resolves CJK /
 * Cyrillic / Thai / Devanagari / Hebrew glyphs to a real web font instead of an
 * oversized OS face or tofu.
 *
 * ## Why CJK is handled differently from the other scripts
 *
 * KR / SC / TC / HK / JP share the Han (漢字) block but render those shared
 * codepoints with DIFFERENT glyph shapes (e.g. 直/海/骨 differ between
 * Japanese, Simplified Chinese, Traditional Chinese, Korean conventions).
 * Canvas text falls back PER GLYPH down the font-family chain, so whichever
 * Noto CJK comes first in the chain decides the shape of every shared Han
 * glyph. We therefore cannot just append all four — we must put the Noto CJK
 * matching the document's CJK language FIRST. That language comes from the
 * document's own data (font charset, language tags) and the text's scripts —
 * never from a family name (font-class.ts). The other available CJK Notos still follow, so a stray
 * codepoint missing from the primary face (rare) resolves to a sibling rather
 * than tofu.
 *
 * The non-CJK scripts (Cyrillic, Thai, Devanagari, Hebrew) do NOT share glyphs
 * with Latin or with each other, so the browser's per-glyph fallback picks the
 * right face no matter the order. They are appended unconditionally to the
 * generic sans / serif tails ({@link NON_CJK_SANS_FALLBACKS} /
 * {@link NON_CJK_SERIF_FALLBACKS}).
 *
 * Hebrew is RTL; only the FONT is supplied here — bidi/visual ordering is
 * handled by the existing bidi line logic in each package.
 */

import { quoteCssFontFamily } from '../internal/css-font-family.js';

export type CjkLang = 'kr' | 'sc' | 'tc' | 'hk' | 'jp';
export type FontVariant = 'sans' | 'serif';

/** CSS generic class of a font face, from the font data a document records
 * (font-class.ts). */
export type FontGenericClass = 'serif' | 'sans' | 'mono';

/**
 * True when a code point belongs to a complex-script (RTL/`cs`) Unicode block —
 * Hebrew, Arabic (incl. supplements / extended / presentation forms), Syriac,
 * Thaana, NKo, Samaritan, Mandaic, and the Plane-1 RTL / Arabic-math blocks.
 * Single source of truth for ECMA-376 §17.3.2.26's per-character complex-script
 * (`cs`) font-axis split: Word routes such characters to the run's cs formatting
 * (`w:szCs`/`w:rFonts w:cs`/`w:bCs`/`w:iCs`) instead of the Latin (`ascii`/
 * `hAnsi`) formatting. Latin, European digits, punctuation and CJK are NOT cs.
 *
 * Distinct from {@link scriptPreloadNamesForText}'s ranges, which decide WHICH
 * Noto web font to load (Arabic vs Hebrew separately, only the scripts we ship)
 * — a narrower, different-purpose set. This is the broad "is this a cs-axis
 * glyph" predicate, exported so any renderer can apply the same split.
 */
export function isComplexScriptCodePoint(cp: number): boolean {
  return (
    (cp >= 0x0590 && cp <= 0x05ff) || // Hebrew
    (cp >= 0x0600 && cp <= 0x06ff) || // Arabic
    (cp >= 0x0700 && cp <= 0x074f) || // Syriac
    (cp >= 0x0750 && cp <= 0x077f) || // Arabic Supplement
    (cp >= 0x0780 && cp <= 0x07bf) || // Thaana
    (cp >= 0x07c0 && cp <= 0x07ff) || // NKo
    (cp >= 0x0800 && cp <= 0x083f) || // Samaritan
    (cp >= 0x0840 && cp <= 0x085f) || // Mandaic
    (cp >= 0x0860 && cp <= 0x08ff) || // Syriac Supp. / Arabic Extended-A/B
    (cp >= 0xfb1d && cp <= 0xfb4f) || // Hebrew presentation forms
    (cp >= 0xfb50 && cp <= 0xfdff) || // Arabic Presentation Forms-A
    (cp >= 0xfe70 && cp <= 0xfeff) || // Arabic Presentation Forms-B
    (cp >= 0x10800 && cp <= 0x10fff) || // Plane-1 RTL blocks
    (cp >= 0x1e800 && cp <= 0x1efff)    // Mende/Adlam/Arabic Math
  );
}

/**
 * Ordered Noto CJK family names for a given language, primary face first so the
 * browser resolves shared Han glyphs to that language's shapes. Other available
 * regional faces follow as a last resort. The library fallback set has no HK
 * serif family, so the HK serif chain is intentionally empty instead of
 * silently substituting TC (an authored "Noto Serif CJK HK" still leads).
 */
export function cjkFallbackChain(lang: CjkLang, variant: FontVariant): string[] {
  if (lang === 'hk' && variant === 'serif') return [];
  const prefix = variant === 'serif' ? 'Noto Serif' : 'Noto Sans';
  const order: Record<CjkLang, CjkLang[]> = {
    // Primary language first; the rest in a stable order. The trailing list is
    // a tofu safety net only — shared Han glyphs are already taken by the head.
    jp: ['jp', 'sc', 'tc', 'kr'],
    sc: ['sc', 'tc', 'jp', 'kr'],
    tc: ['tc', 'sc', 'jp', 'kr'],
    hk: ['hk', 'tc', 'sc', 'jp', 'kr'],
    kr: ['kr', 'jp', 'sc', 'tc'],
  };
  const suffix: Record<CjkLang, string> = {
    kr: 'KR', sc: 'SC', tc: 'TC', hk: 'HK', jp: 'JP',
  };
  return order[lang].map((candidate) => `${prefix} ${suffix[candidate]}`);
}

/**
 * Noto faces appended to a SANS generic tail so non-CJK, non-Latin scripts
 * resolve to a real web font via per-glyph fallback. Cyrillic is covered by the
 * un-suffixed "Noto Sans"; Thai / Devanagari / Hebrew need their script-specific
 * Noto family because "Noto Sans" does not embed those scripts.
 *
 * No glyph-shape collision with Latin or with each other, so order is
 * immaterial and these are safe to append unconditionally. Each face is
 * defined with the fallback script it is for (`null`: the class's Latin face,
 * which stays after the generic whatever the text); the tag travels with the
 * face into every stack ({@link nonCjkFallbackGroups}), so a stack never
 * reads a family name back to learn its script.
 */
export const NON_CJK_SANS_FALLBACKS = [
  'Noto Sans',          // Latin + Cyrillic + Greek
  'Noto Sans Hebrew',   // Hebrew (RTL; bidi handled separately)
  'Noto Sans Thai',
  'Noto Sans Devanagari',
] as const;

/** The fallback script of each {@link NON_CJK_SANS_FALLBACKS} face, by
 *  position (`null`: the Latin face). */
const NON_CJK_SANS_SCRIPTS = [null, 'hebrew', 'thai', 'devanagari'] as const satisfies
  readonly (FallbackScript | null)[] & { length: typeof NON_CJK_SANS_FALLBACKS['length'] };

/** Serif counterpart of {@link NON_CJK_SANS_FALLBACKS}. Devanagari/Thai ship
 *  primarily as sans in Office serif contexts; Cyrillic + Hebrew get serif
 *  Noto faces. (Noto Serif Thai/Devanagari are omitted to keep the serif tail
 *  small — sans coverage above still prevents tofu for those scripts.) */
export const NON_CJK_SERIF_FALLBACKS = [
  'Noto Serif',         // Latin + Cyrillic + Greek
  'Noto Serif Hebrew',  // Hebrew (RTL; bidi handled separately)
] as const;

/** The fallback script of each {@link NON_CJK_SERIF_FALLBACKS} face. */
const NON_CJK_SERIF_SCRIPTS = [null, 'hebrew'] as const satisfies
  readonly (FallbackScript | null)[] & { length: typeof NON_CJK_SERIF_FALLBACKS['length'] };

/** A run of library fallback families a stack places after its generic
 * keyword, tagged with the fallback script they are for. `null` marks faces
 * that stay after the generic whatever the text (the Latin Noto behind a CJK
 * face). The tag is set where the library builds the group, from the
 * definition the families come from; no family name is ever read back. */
export interface ScriptFallbackGroup {
  readonly script: FallbackScript | null;
  readonly families: readonly string[];
}

/**
 * The Latin face named ahead of each CSS generic keyword.
 *
 * A generic keyword is not a Latin face. A browser resolves it by the language
 * of the canvas, or without one by the language of the browser itself: under
 * Japanese, `sans-serif` is Hiragino Kaku Gothic in Chrome and Firefox on a Mac,
 * and its Latin glyphs are about 15 % wider than those of the Latin
 * `sans-serif`. A canvas in the page and a detached or offscreen one can also
 * resolve it differently (a page with a `lang`, Safari included), so lines
 * would break by one face and be drawn in another. Canvas `lang` selects the
 * Latin generic, but Safari does not have it.
 *
 * So text that is not East Asian names a Latin face first. It is one face per
 * class, the same for every authored font: this is the value of the generic for
 * Latin text, not a substitute for a particular family. Browsers resolve these
 * names on every platform (Linux and Android map them to the face installed
 * for the class), and a host without them still reaches the generic.
 */
export const LATIN_GENERIC_FACES: Readonly<Record<FontGenericClass, string>> = {
  sans: 'Arial',
  serif: 'Times New Roman',
  mono: 'Courier New',
};

/** A font stack before it is joined for the text it paints: `lead`, the
 * families that may draw the face's own text (authored face, its loaded
 * substitute, the class's own fallback); `latin`, the class whose
 * {@link LATIN_GENERIC_FACES} face stands for the generic in Latin text (absent
 * for a face the document records as East Asian, whose Latin glyphs keep the
 * generic of its script); the generic keyword; and the script fallback groups
 * after it. */
export interface FallbackFamilyStack {
  readonly lead: readonly string[];
  readonly latin?: FontGenericClass;
  readonly generic: string;
  readonly after: readonly ScriptFallbackGroup[];
}

/** The {@link NON_CJK_SANS_FALLBACKS} or {@link NON_CJK_SERIF_FALLBACKS}
 * faces as one group each, tagged from their script definitions, Latin face
 * (script `null`) first. */
export function nonCjkFallbackGroups(variant: FontVariant): ScriptFallbackGroup[] {
  const [families, scripts]: readonly [readonly string[], readonly (FallbackScript | null)[]] = variant === 'serif'
    ? [NON_CJK_SERIF_FALLBACKS, NON_CJK_SERIF_SCRIPTS]
    : [NON_CJK_SANS_FALLBACKS, NON_CJK_SANS_SCRIPTS];
  return families.map((family, index) => ({ script: scripts[index]!, families: [family] }));
}

/** {@link cjkFallbackChain} as a CJK fallback group. */
export function cjkFallbackGroup(lang: CjkLang, variant: FontVariant): ScriptFallbackGroup {
  return { script: 'cjk', families: cjkFallbackChain(lang, variant) };
}

/** Shared scalar predicate for the ambiguous Han policy. Kept internal to the
 * workspace packages so preload, measurement, and paint cannot drift. */
export function containsHanScript(text: string): boolean {
  return /\p{Script=Han}/u.test(text);
}

/** True when `text` holds a code point the Noto CJK faces paint: Han, Kana
 * or Hangul (the scripts {@link ScriptPreloadAccumulator} routes to CJK). */
export function containsCjkScript(text: string): boolean {
  return /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u.test(text);
}

/** A script whose library fallback families (the CJK chains, the Arabic,
 * Hebrew, Thai and Devanagari Notos) a font stack names. */
export type FallbackScript = 'cjk' | 'arabic' | 'hebrew' | 'thai' | 'devanagari';

/** Code points of each fallback script by their Unicode Script property
 * (UAX #24). Combining marks shared across scripts (Script=Inherited, such as
 * the Arabic harakat) belong to their base, so they select nothing here. */
const FALLBACK_SCRIPT_TEXT: ReadonlyArray<readonly [FallbackScript, RegExp]> = [
  ['cjk', /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u],
  ['arabic', /\p{Script=Arabic}/u],
  ['hebrew', /\p{Script=Hebrew}/u],
  ['thai', /\p{Script=Thai}/u],
  ['devanagari', /\p{Script=Devanagari}/u],
];

/** The fallback scripts present in `text`, in a fixed order. */
export function fallbackScriptsOf(text: string): FallbackScript[] {
  if (!text) return [];
  return FALLBACK_SCRIPT_TEXT.filter(([, pattern]) => pattern.test(text)).map(([script]) => script);
}

/**
 * Join a font stack for the text it paints. A stack keeps every script
 * fallback after its generic keyword, so for Latin text no fallback a host
 * happens to provide becomes the first available face, which draws the Latin
 * text and sizes the line box. Text that holds a fallback script needs that
 * script's library faces before the generic instead: a browser's generic
 * family can carry the script itself (a host CJK face for Han, say), and it
 * would then paint those glyphs in place of the library face. The groups of
 * each script in `scripts` therefore join the lead, just before the generic,
 * keeping their order; every other group stays after it. Membership comes
 * from the groups' own tags ({@link ScriptFallbackGroup}), never from a
 * family name.
 *
 * The stack's Latin face ({@link LATIN_GENERIC_FACES}) comes after the promoted
 * groups of the other scripts, whose glyphs it can hold itself, and before the
 * promoted CJK chain: a CJK face has Latin glyphs and would draw the Latin part
 * of a mixed text, while the Latin face has no CJK glyphs to take. Text that is
 * East Asian by its own font slot (`eastAsianText`) names no Latin face, so its
 * quotation marks and dashes stay in the East Asian face.
 */
export function fallbackFamilyList(
  stack: FallbackFamilyStack,
  scripts: readonly FallbackScript[] = [],
  eastAsianText = false,
): string {
  const wanted = new Set(scripts);
  const moves = (group: ScriptFallbackGroup) => group.script !== null && wanted.has(group.script);
  const promoted = stack.after.filter(moves);
  const latin = stack.latin && !eastAsianText ? LATIN_GENERIC_FACES[stack.latin] : undefined;
  const familiesOf = (groups: readonly ScriptFallbackGroup[]) => groups.flatMap((group) => group.families);
  const before = [
    ...stack.lead,
    ...familiesOf(promoted.filter((group) => group.script !== 'cjk')),
    ...(latin && !stack.lead.includes(latin) ? [latin] : []),
    ...familiesOf(promoted.filter((group) => group.script === 'cjk')),
  ];
  const rest = stack.after.filter((group) => !moves(group)).flatMap((group) => group.families);
  return [...before.map(quoteCssFontFamily), stack.generic, ...rest.map(quoteCssFontFamily)].join(', ');
}

const KANA_RE = /[\p{Script=Hiragana}\p{Script=Katakana}]/u;
const HANGUL_RE = /\p{Script=Hangul}/u;

/**
 * The library CJK faces that paint `text` in a stack whose CJK chain is
 * `lang`'s ({@link cjkFallbackChain}): each variant's chain head, which takes
 * every Han, Kana and Hangul glyph it reaches. Each format passes the language
 * its own paint stack uses for the face and text (the face's recorded
 * charset, its language tag, the document fallback), so preload fetches the
 * face paint selects rather than one inferred from the text's script alone
 * (Kana in a face recorded as GB2312 paints with the SC face, not JP).
 * Both variants are named, as the script preload does: the stack's generic
 * class decides which one paints.
 *
 * Kana and Hangul also name the face of their own language after the heads: a
 * font source may not serve the head, and the Korean face alone holds Hangul.
 * The same chain reaches that face later, so the text still paints.
 */
export function cjkPaintFaceNames(lang: CjkLang | null | undefined, text: string): string[] {
  if (!lang || !containsCjkScript(text)) return [];
  const langs = [lang];
  if (lang !== 'jp' && KANA_RE.test(text)) langs.push('jp');
  if (lang !== 'kr' && HANGUL_RE.test(text)) langs.push('kr');
  return langs.flatMap((each) => (['sans', 'serif'] as const)
    .map((variant) => cjkFallbackChain(each, variant)[0])
    .filter((name): name is string => name !== undefined));
}

/**
 * Decide WHICH of the script Noto families above actually need force-loading for
 * a document, by scanning its rendered text for the Unicode scripts that require
 * a script-specific web font.
 *
 * Why scan the text rather than always demand every script family: the
 * CJK Noto families have no `text=` subset (the full multi-MB family is fetched),
 * so eagerly loading all eight CJK faces for a pure-Latin document blocks first
 * paint on megabytes of fonts that will never paint a glyph. We force-load only
 * the families whose script appears in the text. The renderer still APPENDS the
 * full Noto fallback chain to the canvas font stack — preloading is purely about
 * which faces are fetched up front before first paint; an un-preloaded face that
 * later proves needed simply loads lazily via the FontFaceSet on its first use.
 *
 * Detection is by objective Unicode block membership (no name/heuristic guessing
 * — see root AGENTS.md). Ranges scanned per codepoint:
 *   - Hangul     U+1100–11FF (Jamo), U+3130–318F (Compat Jamo), U+AC00–D7AF
 *                (Syllables)                                   → CJK, lang 'kr'
 *   - Hira/Kana  U+3040–30FF                                   → CJK, lang 'jp'
 *   - Han        U+3400–4DBF, U+4E00–9FFF, U+F900–FAFF,
 *                U+20000–2FA1F (via codePointAt)               → CJK, shared
 *   - Arabic     U+0600–06FF, U+0750–077F, U+08A0–08FF,
 *                U+FB50–FDFF, U+FE70–FEFF      → 'Noto Naskh Arabic','Noto Sans Arabic'
 *   - Thai       U+0E00–0E7F                  → 'Noto Sans Thai'
 *   - Hebrew     U+0590–05FF, U+FB1D–FB4F      → 'Noto Sans Hebrew','Noto Serif Hebrew'
 *   - Devanagari U+0900–097F                   → 'Noto Sans Devanagari'
 *   - Cyrillic   U+0400–04FF / Greek U+0370–03FF → 'Noto Sans','Noto Serif'
 *                (the un-suffixed Latin Notos embed these)
 *   - Basic Latin / Latin-1 / everything else  → nothing
 *
 * CJK language resolution: a Hangul codepoint forces 'kr' and a Kana codepoint
 * forces 'jp' (those scripts are language-exclusive); shared Han codepoints adopt
 * the document's `cjkLang` hint (derived by the caller from the document's
 * font charsets and language tags), defaulting to 'jp' when no hint and no Hangul/Kana is
 * present. For each detected CJK language BOTH the Sans and Serif face are
 * emitted (the renderer may pick either depending on the run's serif-ness). When
 * multiple CJK languages appear (e.g. Hangul + Kana), each contributes its pair.
 *
 * The result is a deduplicated, deterministically-ordered array, so the
 * main-thread `load()` and the render worker — given the same parsed model —
 * derive an IDENTICAL preload set (required for worker/main pixel equivalence).
 *
 * Incremental collection is exposed internally through
 * {@link ScriptPreloadAccumulator}. Format-owned pull pipelines use it to
 * discard each parsed unit after contributing its script facts, while
 * {@link scriptPreloadNamesForText} preserves the one-shot contract.
 *
 * Kept off the package root API.
 */
export class ScriptPreloadAccumulator {
  private hasHan = false;
  private hasHangul = false;
  private hasKana = false;
  private hasArabic = false;
  private hasThai = false;
  private hasHebrew = false;
  private hasDevanagari = false;
  private hasCyrGreek = false;

  constructor(private readonly cjkLang: CjkLang | null) {}

  scriptCjkLanguage(): CjkLang | null {
    return this.hasHangul ? 'kr' : this.hasKana ? 'jp' : null;
  }

  /** Strong script evidence for ambiguous Han, shared with format font stacks. */
  preferredCjkLanguage(): CjkLang {
    return this.scriptCjkLanguage() ?? this.cjkLang ?? 'jp';
  }

  clone(): ScriptPreloadAccumulator {
    const copy = new ScriptPreloadAccumulator(this.cjkLang);
    copy.hasHan = this.hasHan;
    copy.hasHangul = this.hasHangul;
    copy.hasKana = this.hasKana;
    copy.hasArabic = this.hasArabic;
    copy.hasThai = this.hasThai;
    copy.hasHebrew = this.hasHebrew;
    copy.hasDevanagari = this.hasDevanagari;
    copy.hasCyrGreek = this.hasCyrGreek;
    return copy;
  }

  addText(text: Iterable<string>): void {
    const allFound = (): boolean =>
      (this.hasHan && this.hasHangul && this.hasKana) &&
      this.hasArabic &&
      this.hasThai &&
      this.hasHebrew &&
      this.hasDevanagari &&
      this.hasCyrGreek;

    outer: for (const chunk of text) {
      if (!chunk) continue;
      for (const ch of chunk) {
        const cp = ch.codePointAt(0);
        if (cp === undefined) continue;

        // Fast path: ASCII / Latin-1 / Latin Extended need no script font.
        if (cp <= 0x024f) continue;

        if (
          (cp >= 0x1100 && cp <= 0x11ff) ||
          (cp >= 0x3130 && cp <= 0x318f) ||
          (cp >= 0xac00 && cp <= 0xd7af)
        ) {
          this.hasHangul = true;
        } else if (cp >= 0x3040 && cp <= 0x30ff) {
          this.hasKana = true;
        } else if (containsHanScript(ch)) {
          this.hasHan = true;
        } else if (
          (cp >= 0x0600 && cp <= 0x06ff) ||
          (cp >= 0x0750 && cp <= 0x077f) ||
          (cp >= 0x08a0 && cp <= 0x08ff) ||
          (cp >= 0xfb50 && cp <= 0xfdff) ||
          (cp >= 0xfe70 && cp <= 0xfeff)
        ) {
          this.hasArabic = true;
        } else if (cp >= 0x0e00 && cp <= 0x0e7f) {
          this.hasThai = true;
        } else if (
          (cp >= 0x0590 && cp <= 0x05ff) ||
          (cp >= 0xfb1d && cp <= 0xfb4f)
        ) {
          this.hasHebrew = true;
        } else if (cp >= 0x0900 && cp <= 0x097f) {
          this.hasDevanagari = true;
        } else if (
          (cp >= 0x0400 && cp <= 0x04ff) ||
          (cp >= 0x0370 && cp <= 0x03ff)
        ) {
          this.hasCyrGreek = true;
        }

        if (allFound()) break outer;
      }
    }
  }

  names(explicitCjkHint = false): string[] {
    const names: string[] = [];

    // CJK: each detected language contributes its available Sans+Serif faces.
    // HK contributes only Sans. Hangul → 'kr', Kana → 'jp', shared Han → the
    // language hint (or 'jp' default) UNLESS Hangul or Kana already pinned a CJK
    // language, in which case Han resolves to one of those faces and needs no
    // extra family.
    const cjkLangs = new Set<CjkLang>();
    if (this.hasHangul) cjkLangs.add('kr');
    if (this.hasKana) cjkLangs.add('jp');
    if (this.hasHan && (cjkLangs.size === 0 || explicitCjkHint)) {
      cjkLangs.add(this.cjkLang ?? 'jp');
    }
    // Stable order: kr, sc, tc, hk, jp. HK is sans-only: the library fallback
    // set has no HK serif family (cjkFallbackChain).
    for (const lang of ['kr', 'sc', 'tc', 'hk', 'jp'] as const) {
      if (cjkLangs.has(lang)) {
        const suffix = { kr: 'KR', sc: 'SC', tc: 'TC', hk: 'HK', jp: 'JP' }[lang];
        names.push(`Noto Sans ${suffix}`);
        if (lang !== 'hk') names.push(`Noto Serif ${suffix}`);
      }
    }

    if (this.hasCyrGreek) names.push('Noto Sans', 'Noto Serif');
    if (this.hasArabic) names.push('Noto Naskh Arabic', 'Noto Sans Arabic');
    if (this.hasThai) names.push('Noto Sans Thai');
    if (this.hasHebrew) names.push('Noto Sans Hebrew', 'Noto Serif Hebrew');
    if (this.hasDevanagari) names.push('Noto Sans Devanagari');

    return names;
  }
}

export function scriptPreloadNamesForText(
  text: Iterable<string>,
  cjkLang: CjkLang | null,
  explicitCjkHint = false,
): string[] {
  const accumulator = new ScriptPreloadAccumulator(cjkLang);
  accumulator.addText(text);
  return accumulator.names(explicitCjkHint);
}


/** Resolve a bounded format-owned text stream using the preloader's script facts. */
export function cjkFallbackForText(text: Iterable<string>, fallback: CjkLang): CjkLang {
  const scripts = new ScriptPreloadAccumulator(fallback);
  scripts.addText(text);
  return scripts.preferredCjkLanguage();
}
