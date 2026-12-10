import { normalizeFontMetricFamily } from '@silurus/ooxml-core';

// Its own module: the load-time font plan (font-plan.ts) and the layout font
// routes (line-breaker/font-routes.ts) both read the lists.

/** §17.8.3.1 alternate names per primary font-table name. */
export type FontFamilyAltNames = Readonly<Record<string, readonly string[]>>;

const normalizedFontAltNames = new WeakMap<FontFamilyAltNames, Map<string, readonly string[]>>();

/**
 * The §17.8.3.1 `<w:altName>` names of `family`, in authored order: the names
 * to locate the font by when its primary name is unavailable. Matched like
 * every other font-table fact ({@link fontTableFact}); the first declaration
 * of a case-insensitive name owns the list.
 */
export function fontFamilyAlternates(altNames: FontFamilyAltNames, family: string): readonly string[] {
  // The three names the renderer routes as CSS generic keywords
  // (font-routes.ts normalizeFontFamilyStack) are not font-table fonts.
  const key = normalizeFontMetricFamily(family);
  if (key === 'serif' || key === 'sans-serif' || key === 'monospace') return NO_ALTERNATES;
  let normalized = normalizedFontAltNames.get(altNames);
  if (!normalized) {
    normalized = new Map();
    for (const [name, names] of Object.entries(altNames)) {
      const key = normalizeFontMetricFamily(name);
      if (!normalized.has(key)) normalized.set(key, names);
    }
    normalizedFontAltNames.set(altNames, normalized);
  }
  return normalized.get(normalizeFontMetricFamily(family)) ?? NO_ALTERNATES;
}

const NO_ALTERNATES: readonly string[] = Object.freeze([]);
