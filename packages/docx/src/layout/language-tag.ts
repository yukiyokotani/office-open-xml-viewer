/**
 * The Canvas language tag of a §17.3.2.20 w:lang value.
 *
 * A well-formed BCP 47 language tag (RFC 5646 §2.1 shape: an alphabetic
 * primary subtag, then alphanumeric subtags of at most eight characters),
 * bounded in length. Canvas `lang` takes such a tag; anything else names no
 * language and never enters a route identity or cache key.
 *
 * This is the one tag function of DOCX layout, in a module of its own:
 * layout/text.ts (which re-exports it) calls it through this module like
 * every other consumer, so text that names no language can be shown to make
 * no call at all.
 */
/** Longest tag admitted: bounds what enters route fingerprints and keys. */
const MAX_LANGUAGE_TAG_UNITS = 64;
const canonicalTags = new Map<string, string | null>();
/** RFC 5646 §2.2.8 grandfathered tags (irregular and regular): well-formed
 * BCP 47 outside the ECMA-402 locale grammar, kept as written. */
const GRANDFATHERED_TAGS = new Set([
  'en-gb-oed', 'i-ami', 'i-bnn', 'i-default', 'i-enochian', 'i-hak', 'i-klingon', 'i-lux', 'i-mingo',
  'i-navajo', 'i-pwn', 'i-tao', 'i-tay', 'i-tsu', 'sgn-be-fr', 'sgn-be-nl', 'sgn-ch-de',
  'art-lojban', 'cel-gaulish', 'no-bok', 'no-nyn', 'zh-guoyu', 'zh-hakka', 'zh-min', 'zh-min-nan', 'zh-xiang',
]);
/** RFC 5646 §2.1 privateuse: "x" 1*("-" (1*8alphanum)). */
const PRIVATE_USE_TAG = /^x(?:-[a-z0-9]{1,8})+$/u;
/** The RFC 5646 §2.1 alphabet: ASCII ALPHA, DIGIT and "-". */
const ASCII_TAG_CHARS = /^[A-Za-z0-9-]+$/u;
/** A tag with an extended language subtag (RFC 5646 §2.2.2) after its prefix
 * `zh`. The IANA Language Subtag Registry (File-Date 2025-08-25) gives each
 * of these extlangs the Prefix `zh` and itself as Preferred-Value, so §4.5
 * canonicalizes the tag by dropping the prefix: `zh-yue-HK` is `yue-hk`.
 *
 * Only these are listed because only they change what Canvas draws: a shaper
 * takes each for a Chinese language system, so a face with Simplified,
 * Traditional or Hong Kong `locl` forms leaves its default ones (measured in
 * Chromium 159 for all nineteen). The registry's other extlang
 * prefixes (ar, kok, lv, ms, sgn, sw, uz) have no language system in the Noto
 * Sans faces this repository tests with, so mapping them would draw nothing
 * else; those tags name no language and shape as untagged text. */
const CHINESE_EXTLANG_TAG = /^zh-(?=(?:c(?:do|jy|mn|np|px|sp|zh|zo)|gan|h(?:ak|nm|sn)|l(?:uh|zh)|mnp|nan|sjc|wuu|yue)(?:-|$))/u;

/** Results by the tag as written: a document spells few tags, and every shape
 * key and request asks for them, so a repeated tag is one lookup. */
const writtenTags = new Map<string, string | undefined>();

/** `tag` as a lower-case BCP 47 tag, or undefined when it names no language:
 * Word's `x-none`, the Canvas keyword `inherit`, or an ill-formed (RFC 5646
 * §2.1) or oversized value. Language tags are canonicalized by ECMA-402
 * Intl.getCanonicalLocales; grandfathered (§2.2.8) and private-use tags,
 * which its locale grammar does not cover, are kept as written. */
export function canvasLanguageTag(tag: string | undefined): string | undefined {
  if (!tag || tag.length > MAX_LANGUAGE_TAG_UNITS) return undefined;
  const known = writtenTags.get(tag);
  if (known !== undefined || writtenTags.has(tag)) return known;
  const result = canonicalCanvasLanguageTag(tag);
  if (writtenTags.size >= 256) writtenTags.clear();
  writtenTags.set(tag, result);
  return result;
}

function canonicalCanvasLanguageTag(tag: string): string | undefined {
  // RFC 5646 §2.1 tags are ASCII letters, digits and hyphens. The written
  // spelling is checked before case folding: Unicode lowering maps
  // non-ASCII letters (U+212A KELVIN SIGN → "k") onto ASCII ones and would
  // admit a malformed tag.
  if (!ASCII_TAG_CHARS.test(tag)) return undefined;
  const lower = tag.toLowerCase();
  if (lower === 'x-none' || lower === 'inherit') return undefined;
  if (GRANDFATHERED_TAGS.has(lower) || PRIVATE_USE_TAG.test(lower)) return lower;
  let canonical = canonicalTags.get(lower);
  if (canonical === undefined) {
    const canonicalize = (candidate: string): string | null => {
      try {
        return typeof Intl !== 'undefined' && typeof Intl.getCanonicalLocales === 'function'
          ? Intl.getCanonicalLocales(candidate)[0]?.toLowerCase() ?? null : null;
      } catch {
        return null;
      }
    };
    // ECMA-402's grammar has no extlang, so it is mapped first and any other
    // extlang tag is rejected.
    canonical = canonicalize(lower.replace(CHINESE_EXTLANG_TAG, ''));
    if (canonicalTags.size >= 256) canonicalTags.clear();
    canonicalTags.set(lower, canonical);
  }
  return canonical ?? undefined;
}
