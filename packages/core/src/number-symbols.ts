// Decimal and digit-group separators painted by spreadsheet number formats.
//
// ECMA-376 §18.8.30 defines `.` and `,` in a format code as the decimal
// point and the thousands separator tokens. [MS-OI29500] §2.1.712 states that
// grammar for en-US and has Office adjust it for international settings, with
// INTL-CHAR-DECIMAL-SEP as the fractional-seconds marker. The document's
// resolved regionalFormat is the single locale source for separators,
// built-in 14, system date/time formats and names in untagged date codes.
// The loading realm sends the same tag to workers for paint and font demand.
// A raw numeric chart category gets the same decimal symbol through
// localizedCategoryText, keyed by the parser's categoriesNumeric provenance.
//
// Library policy and its limits:
// - For numeric separators, projected ODF section locales take precedence
//   over the document’s regional format. Digits stay ASCII and groups stay
//   three digits wide: the symbols come from the locale's Latin-digit
//   numbering system (`numberingSystem: 'latn'`), so ar-EG paints `1,234.5`
//   rather than Arabic separators between ASCII digits, and en-IN keeps
//   `1,234,567` rather than lakh grouping.
// - The symbols are Intl's, as is: fr-FR groups with U+202F NARROW NO-BREAK
//   SPACE (CLDR), where some Windows builds use U+00A0 or U+0020; the
//   difference is one space glyph. Font demand collects the painted
//   symbols (`numberSymbolTexts`).

import { MAX_CACHED_REGIONAL_FORMATS, resolveRegionalFormat } from './regional-format.js';

export interface NumberSymbols {
  readonly decimal: string;
  readonly group: string;
}

/** en-US separators: what a format code stores, and today's default. */
export const INVARIANT_NUMBER_SYMBOLS: NumberSymbols = Object.freeze({ decimal: '.', group: ',' });

const symbolCache = new Map<string, NumberSymbols>();
/** The decimal and group separators of a concrete locale. */
export function hostNumberSymbols(locale: string): NumberSymbols {
  return numberFormatSymbols(undefined, locale);
}

function numberSymbols(key: string): NumberSymbols {
  const cached = symbolCache.get(key);
  if (cached) return cached;
  let symbols = INVARIANT_NUMBER_SYMBOLS;
  try {
    // A structurally valid tag may have no Intl data. Use a stable fallback
    // across realms for the same concrete tag.
    const parts = new Intl.NumberFormat([key, 'en-US'], { numberingSystem: 'latn', useGrouping: true })
      .formatToParts(1234567.5);
    const decimal = parts.find((part) => part.type === 'decimal')?.value;
    const group = parts.find((part) => part.type === 'group')?.value;
    // A locale that names the same symbol for both would make the output
    // ambiguous; keep the invariant pair then.
    if (decimal && group && decimal !== group) {
      symbols = decimal === '.' && group === ',' ? INVARIANT_NUMBER_SYMBOLS : Object.freeze({ decimal, group });
    }
  } catch {
    // An invalid tag (RangeError) keeps the invariant separators.
  }
  if (symbolCache.size === MAX_CACHED_REGIONAL_FORMATS) symbolCache.clear();
  symbolCache.set(key, symbols);
  return symbols;
}

type SectionLocales = readonly (string | null)[];

/** Internal parser metadata carried alongside a format's author-facing code. */
export function formatSectionLocales(
  owner: object | null | undefined,
  key = '__sectionLocales',
): SectionLocales | undefined {
  const locales = (owner as Record<string, unknown> | null | undefined)?.[key];
  return Array.isArray(locales) ? locales : undefined;
}

let localeParts: { key: string; language: string } | undefined;

/** A country-only ODF style uses the document's language (ODF Part 3 §19.351).
 * Intl resolves a bare language using that language's default region. */
export function resolveFormatSectionLocale(locale: string | null | undefined, fallback: string): string {
  if (!locale) return fallback;
  if (!locale.startsWith('-')) return locale;
  if (!localeParts || localeParts.key !== fallback) {
    let language = 'en';
    try {
      language = new Intl.Locale(fallback).language ?? language;
    } catch {
      // Use the default language for an invalid fallback tag.
    }
    localeParts = { key: fallback, language };
  }
  return localeParts.language + locale;
}

/** Standalone calls default to the calling realm’s regional format. */
export function numberFormatSymbols(locale?: string | null, fallback = resolveRegionalFormat()): NumberSymbols {
  return numberSymbols(resolveFormatSectionLocale(locale, fallback));
}

/** Group an ASCII integer digit run in threes with `group`. */
export function groupDigits(intDigits: string, group: string): string {
  return intDigits.replace(/\B(?=(\d{3})+(?!\d))/g, group);
}

/** The separator texts a number format can paint under `symbols`, for font
 * demand: the invariant pair needs no entry beyond the format's own text. */
export function numberSymbolTexts(symbols: NumberSymbols): readonly string[] {
  return symbols === INVARIANT_NUMBER_SYMBOLS ? [] : [symbols.decimal + symbols.group];
}
