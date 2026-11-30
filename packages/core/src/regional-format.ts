import type { RegionalFormat } from './types/load-options.js';

// Concrete load options and authored date codes can name arbitrarily many
// tags over a realm’s lifetime. Keep derived Intl data caches bounded.
export const MAX_CACHED_REGIONAL_FORMATS = 64;

function canonicalTag(value: unknown): string | undefined {
  if (typeof value !== 'string' || value === '') return undefined;
  try {
    return Intl.getCanonicalLocales(value)[0];
  } catch {
    return undefined;
  }
}

/** Snapshot the regional format on the loading realm before starting async work. */
export function resolveRegionalFormat(option?: RegionalFormat): string {
  if (option !== undefined && option !== 'auto') {
    const tag = canonicalTag(option);
    if (!tag) throw new TypeError('regionalFormat must be "auto" or a BCP 47 language tag');
    return tag;
  }

  // HTML lang describes the page's content, which guides CJK font fallback.
  // Browser language preferences approximate the reader's regional settings
  // and preserve built-in format 14's browser-language default.
  if (typeof navigator !== 'undefined') {
    for (const language of navigator.languages ?? []) {
      const tag = canonicalTag(language);
      if (tag) return tag;
    }
    const tag = canonicalTag(navigator.language);
    if (tag) return tag;
  }
  return Intl.DateTimeFormat().resolvedOptions().locale;
}
